# SMTP engine used by send-email.bat. Reads settings from environment variables.
$ErrorActionPreference = 'Stop'

function Test-Flag([string]$Value) {
    if ([string]::IsNullOrWhiteSpace($Value)) { return $false }
    return $Value.Trim() -match '^(1|true|yes|on)$'
}

function Split-List([string]$Value) {
    if ([string]::IsNullOrWhiteSpace($Value)) { return @() }
    return @(
        $Value -split '[,;]' |
            ForEach-Object { $_.Trim() } |
            Where-Object { $_ }
    )
}

function Add-Addresses($Collection, [string]$Value, [string]$Label) {
    foreach ($Address in (Split-List $Value)) {
        try {
            $Collection.Add($Address) | Out-Null
        }
        catch {
            throw "Invalid $Label address: $Address"
        }
    }
}

function Read-Required([string]$Name) {
    $Value = [Environment]::GetEnvironmentVariable($Name)
    if ([string]::IsNullOrWhiteSpace($Value)) {
        throw "$Name is not set."
    }
    return $Value.Trim()
}

try {
    $Server = Read-Required 'MAIL_SMTP_SERVER'
    $PortText = [Environment]::GetEnvironmentVariable('MAIL_SMTP_PORT')
    if ([string]::IsNullOrWhiteSpace($PortText)) { $PortText = '587' }
    $Port = 0
    if (-not [int]::TryParse($PortText.Trim(), [ref]$Port) -or $Port -lt 1 -or $Port -gt 65535) {
        throw "MAIL_SMTP_PORT must be a number from 1 to 65535."
    }

    $UseSsl = Test-Flag ([Environment]::GetEnvironmentVariable('MAIL_SMTP_SSL'))
    if ([string]::IsNullOrWhiteSpace([Environment]::GetEnvironmentVariable('MAIL_SMTP_SSL'))) {
        $UseSsl = $true
    }

    $User = [Environment]::GetEnvironmentVariable('MAIL_SMTP_USER')
    $Pass = [Environment]::GetEnvironmentVariable('MAIL_SMTP_PASS')
    $From = Read-Required 'MAIL_FROM'
    $FromName = [Environment]::GetEnvironmentVariable('MAIL_FROM_NAME')
    $To = Read-Required 'MAIL_TO'
    $Cc = [Environment]::GetEnvironmentVariable('MAIL_CC')
    $Bcc = [Environment]::GetEnvironmentVariable('MAIL_BCC')
    $Subject = [Environment]::GetEnvironmentVariable('MAIL_SUBJECT')
    if ($null -eq $Subject) { $Subject = '' }
    $BodyFile = Read-Required 'MAIL_BODYFILE'
    $Html = Test-Flag ([Environment]::GetEnvironmentVariable('MAIL_HTML'))
    $Attach = [Environment]::GetEnvironmentVariable('MAIL_ATTACH')
    $DryRun = Test-Flag ([Environment]::GetEnvironmentVariable('MAIL_DRYRUN'))

    if (-not (Test-Path -LiteralPath $BodyFile)) {
        throw "Message body file was not found: $BodyFile"
    }

    $Body = [System.IO.File]::ReadAllText($BodyFile, [System.Text.Encoding]::UTF8)

    $Message = New-Object System.Net.Mail.MailMessage
    try {
        if ([string]::IsNullOrWhiteSpace($FromName)) {
            $Message.From = New-Object System.Net.Mail.MailAddress($From)
        }
        else {
            $Message.From = New-Object System.Net.Mail.MailAddress($From, $FromName.Trim())
        }

        Add-Addresses $Message.To $To 'To'
        Add-Addresses $Message.CC $Cc 'CC'
        Add-Addresses $Message.Bcc $Bcc 'BCC'

        if ($Message.To.Count -lt 1) {
            throw 'At least one To recipient is required.'
        }

        $Message.Subject = $Subject
        $Message.SubjectEncoding = [System.Text.Encoding]::UTF8
        $Message.Body = $Body
        $Message.BodyEncoding = [System.Text.Encoding]::UTF8
        $Message.IsBodyHtml = $Html

        $AttachmentObjects = New-Object System.Collections.Generic.List[System.Net.Mail.Attachment]
        foreach ($Path in (Split-List $Attach)) {
            if (-not (Test-Path -LiteralPath $Path)) {
                throw "Attachment was not found: $Path"
            }
            $Item = New-Object System.Net.Mail.Attachment($Path)
            $Message.Attachments.Add($Item)
            $AttachmentObjects.Add($Item)
        }

        if ($DryRun) {
            Write-Output 'DRY RUN: message was not sent.'
            Write-Output ("Server : {0}:{1}  SSL={2}" -f $Server, $Port, $UseSsl)
            Write-Output ("From   : {0}" -f $Message.From.ToString())
            Write-Output ("To     : {0}" -f (($Message.To | ForEach-Object { $_.Address }) -join ', '))
            if ($Message.CC.Count -gt 0) {
                Write-Output ("CC     : {0}" -f (($Message.CC | ForEach-Object { $_.Address }) -join ', '))
            }
            if ($Message.Bcc.Count -gt 0) {
                Write-Output ("BCC    : {0}" -f (($Message.Bcc | ForEach-Object { $_.Address }) -join ', '))
            }
            Write-Output ("Subject: {0}" -f $Message.Subject)
            Write-Output ("HTML   : {0}" -f $Message.IsBodyHtml)
            Write-Output ("Attach : {0}" -f $Message.Attachments.Count)
            return
        }

        $Client = New-Object System.Net.Mail.SmtpClient($Server, $Port)
        try {
            $Client.EnableSsl = $UseSsl
            $Client.DeliveryMethod = [System.Net.Mail.SmtpDeliveryMethod]::Network
            $Client.Timeout = 60000
            $Client.UseDefaultCredentials = $false
            if (-not [string]::IsNullOrWhiteSpace($User)) {
                $Client.Credentials = New-Object System.Net.NetworkCredential($User.Trim(), $Pass)
            }

            $Client.Send($Message)
            Write-Output ("Email sent to {0}" -f (($Message.To | ForEach-Object { $_.Address }) -join ', '))
        }
        finally {
            $Client.Dispose()
        }
    }
    finally {
        if ($AttachmentObjects) {
            foreach ($Item in $AttachmentObjects) { $Item.Dispose() }
        }
        $Message.Dispose()
    }
}
catch {
    $Detail = $_.Exception.Message
    if ($_.Exception.InnerException -and $_.Exception.InnerException.Message) {
        $Detail = $Detail + ' ' + $_.Exception.InnerException.Message
    }
    [Console]::Error.WriteLine("Send failed: $Detail")
    exit 1
}
