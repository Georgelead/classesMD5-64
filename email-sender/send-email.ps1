# Mail engine used by send-email.bat. Reads settings from environment variables.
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

function Read-Optional([string]$Name) {
    $Value = [Environment]::GetEnvironmentVariable($Name)
    if ($null -eq $Value) { return '' }
    return $Value.Trim()
}

function Read-Required([string]$Name) {
    $Value = Read-Optional $Name
    if ([string]::IsNullOrWhiteSpace($Value)) {
        throw "$Name is not set."
    }
    return $Value
}

function Get-TokenPath {
    $Root = $env:LOCALAPPDATA
    if ([string]::IsNullOrWhiteSpace($Root)) {
        $Root = Join-Path $HOME '.local/share'
    }
    $Dir = Join-Path $Root 'send-email'
    if (-not (Test-Path -LiteralPath $Dir)) {
        New-Item -ItemType Directory -Path $Dir | Out-Null
    }
    return (Join-Path $Dir 'outlook-oauth.json')
}

function Save-Token($Token) {
    $Path = Get-TokenPath
    $Json = $Token | ConvertTo-Json -Compress
    [System.IO.File]::WriteAllText($Path, $Json, (New-Object System.Text.UTF8Encoding $false))
}

function Read-Token {
    $Path = Get-TokenPath
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    try {
        return (Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json)
    }
    catch {
        return $null
    }
}

function Invoke-FormPost([string]$Url, [hashtable]$Fields) {
    $Pairs = foreach ($Key in $Fields.Keys) {
        '{0}={1}' -f [uri]::EscapeDataString([string]$Key), [uri]::EscapeDataString([string]$Fields[$Key])
    }
    $Body = [string]::Join('&', $Pairs)
    try {
        return Invoke-RestMethod -Method Post -Uri $Url -ContentType 'application/x-www-form-urlencoded' -Body $Body
    }
    catch {
        $Text = $null
        if ($_.ErrorDetails -and $_.ErrorDetails.Message) {
            $Text = $_.ErrorDetails.Message
        }
        elseif ($_.Exception.Response) {
            $Response = $_.Exception.Response
            if ($Response -is [System.Net.Http.HttpResponseMessage]) {
                $Text = $Response.Content.ReadAsStringAsync().Result
            }
            elseif ($Response.PSObject.Methods.Name -contains 'GetResponseStream') {
                $Stream = $Response.GetResponseStream()
                if ($Stream) {
                    $Reader = New-Object System.IO.StreamReader($Stream)
                    $Text = $Reader.ReadToEnd()
                }
            }
        }
        if ($Text) {
            try { return ($Text | ConvertFrom-Json) } catch { throw $Text }
        }
        throw
    }
}

function Get-OutlookAccessToken([string]$ClientId, [switch]$ForceLogin) {
    $Override = Read-Optional 'MAIL_ACCESS_TOKEN'
    if ($Override) { return $Override }

    if ([string]::IsNullOrWhiteSpace($ClientId)) {
        throw @"
Outlook no longer accepts a mailbox password for SMTP.
Create a Microsoft app registration, put its Application (client) ID in email.cfg as CLIENT_ID, then run:
  send-email.bat /login
See README.md for the app registration steps.
"@
    }

    $Scope = 'https://outlook.office.com/SMTP.Send offline_access openid email'
    $TokenUrl = 'https://login.microsoftonline.com/common/oauth2/v2.0/token'
    $Cached = Read-Token

    if (-not $ForceLogin -and $Cached -and $Cached.refresh_token) {
        $Refreshed = Invoke-FormPost $TokenUrl @{
            client_id     = $ClientId
            grant_type    = 'refresh_token'
            refresh_token = [string]$Cached.refresh_token
            scope         = $Scope
        }
        if ($Refreshed.access_token) {
            if (-not $Refreshed.refresh_token) { $Refreshed | Add-Member -NotePropertyName refresh_token -NotePropertyValue $Cached.refresh_token -Force }
            Save-Token $Refreshed
            return [string]$Refreshed.access_token
        }
    }

    $Device = Invoke-FormPost 'https://login.microsoftonline.com/common/oauth2/v2.0/devicecode' @{
        client_id = $ClientId
        scope     = $Scope
    }
    if (-not $Device.device_code) {
        $Message = $Device.error_description
        if (-not $Message) { $Message = 'Microsoft did not start device login. Check CLIENT_ID and that public client flows are enabled.' }
        throw $Message
    }

    Write-Output ''
    Write-Output 'Sign in to Microsoft to allow this program to send mail.'
    Write-Output ("Open: {0}" -f $Device.verification_uri)
    Write-Output ("Code: {0}" -f $Device.user_code)
    Write-Output ''

    $Interval = 5
    if ($Device.interval) { $Interval = [int]$Device.interval }
    $Deadline = (Get-Date).AddSeconds([int]$Device.expires_in)
    while ((Get-Date) -lt $Deadline) {
        Start-Sleep -Seconds $Interval
        $Poll = Invoke-FormPost $TokenUrl @{
            grant_type  = 'urn:ietf:params:oauth:grant-type:device_code'
            client_id   = $ClientId
            device_code = [string]$Device.device_code
        }
        if ($Poll.access_token) {
            Save-Token $Poll
            Write-Output 'Microsoft sign-in completed.'
            return [string]$Poll.access_token
        }
        if ($Poll.error -eq 'authorization_pending') { continue }
        if ($Poll.error -eq 'slow_down') {
            $Interval += 5
            continue
        }
        $Message = $Poll.error_description
        if (-not $Message) { $Message = [string]$Poll.error }
        throw "Microsoft sign-in failed: $Message"
    }
    throw 'Microsoft sign-in timed out. Run send-email.bat /login again.'
}

function Read-SmtpResponse($Reader) {
    $Lines = New-Object System.Collections.Generic.List[string]
    while ($true) {
        $Line = $Reader.ReadLine()
        if ($null -eq $Line) { throw 'SMTP server closed the connection.' }
        $Lines.Add($Line)
        if ($Line.Length -ge 4 -and $Line[3] -eq ' ') { break }
        if ($Line.Length -eq 3) { break }
    }
    return ($Lines -join ' ')
}

function Send-SmtpLine($Writer, [string]$Line) {
    $Writer.Write($Line + "`r`n")
    $Writer.Flush()
}

function Assert-SmtpCode([string]$Response, [string[]]$Codes, [string]$Action) {
    foreach ($Code in $Codes) {
        if ($Response.StartsWith($Code)) { return }
    }
    throw ("SMTP {0} failed: {1}" -f $Action, $Response)
}

function Send-OutlookOAuthMessage {
    param(
        [string]$Server,
        [int]$Port,
        [string]$User,
        [string]$AccessToken,
        [string]$From,
        [string[]]$Recipients,
        [string]$RawMessage
    )

    $Client = New-Object System.Net.Sockets.TcpClient
    $Ssl = $null
    try {
        $Client.ReceiveTimeout = 60000
        $Client.SendTimeout = 60000
        $Client.Connect($Server, $Port)
        $Network = $Client.GetStream()
        $Reader = New-Object System.IO.StreamReader($Network, [System.Text.Encoding]::ASCII, $false, 1024, $true)
        $Writer = New-Object System.IO.StreamWriter($Network, [System.Text.Encoding]::ASCII, 1024, $true)
        $Writer.NewLine = "`r`n"
        $Writer.AutoFlush = $true

        Assert-SmtpCode (Read-SmtpResponse $Reader) @('220') 'connect'
        Send-SmtpLine $Writer 'EHLO localhost'
        Assert-SmtpCode (Read-SmtpResponse $Reader) @('250') 'EHLO'
        Send-SmtpLine $Writer 'STARTTLS'
        Assert-SmtpCode (Read-SmtpResponse $Reader) @('220') 'STARTTLS'

        $Ssl = New-Object System.Net.Security.SslStream($Network, $false)
        $Ssl.AuthenticateAsClient($Server)
        $Reader = New-Object System.IO.StreamReader($Ssl, [System.Text.Encoding]::ASCII, $false, 1024, $true)
        $Writer = New-Object System.IO.StreamWriter($Ssl, [System.Text.Encoding]::ASCII, 1024, $true)
        $Writer.NewLine = "`r`n"
        $Writer.AutoFlush = $true

        Send-SmtpLine $Writer 'EHLO localhost'
        Assert-SmtpCode (Read-SmtpResponse $Reader) @('250') 'EHLO after STARTTLS'

        $Sep = [char]1
        $AuthBytes = [System.Text.Encoding]::ASCII.GetBytes(("user={0}{1}auth=Bearer {2}{1}{1}" -f $User, $Sep, $AccessToken))
        $Auth = [Convert]::ToBase64String($AuthBytes)
        Send-SmtpLine $Writer 'AUTH XOAUTH2'
        $Challenge = Read-SmtpResponse $Reader
        if ($Challenge.StartsWith('334')) {
            Send-SmtpLine $Writer $Auth
            $AuthResult = Read-SmtpResponse $Reader
        }
        else {
            Send-SmtpLine $Writer ("AUTH XOAUTH2 {0}" -f $Auth)
            $AuthResult = Read-SmtpResponse $Reader
            if (-not $AuthResult.StartsWith('235')) {
                # Some servers want the token on the next line even if the first reply was not 334.
                if ($AuthResult.StartsWith('334')) {
                    Send-SmtpLine $Writer $Auth
                    $AuthResult = Read-SmtpResponse $Reader
                }
            }
        }
        Assert-SmtpCode $AuthResult @('235') 'AUTH XOAUTH2'

        Send-SmtpLine $Writer ("MAIL FROM:<{0}>" -f $From)
        Assert-SmtpCode (Read-SmtpResponse $Reader) @('250') 'MAIL FROM'
        foreach ($Recipient in $Recipients) {
            Send-SmtpLine $Writer ("RCPT TO:<{0}>" -f $Recipient)
            Assert-SmtpCode (Read-SmtpResponse $Reader) @('250', '251') 'RCPT TO'
        }

        Send-SmtpLine $Writer 'DATA'
        Assert-SmtpCode (Read-SmtpResponse $Reader) @('354') 'DATA'

        $Normalized = $RawMessage -replace "`r`n", "`n" -replace "`r", "`n"
        foreach ($Line in ($Normalized -split "`n")) {
            if ($Line.StartsWith('.')) { $Line = '.' + $Line }
            $Writer.Write($Line + "`r`n")
        }
        $Writer.Write(".`r`n")
        $Writer.Flush()
        Assert-SmtpCode (Read-SmtpResponse $Reader) @('250') 'message body'

        Send-SmtpLine $Writer 'QUIT'
        [void](Read-SmtpResponse $Reader)
    }
    finally {
        if ($Ssl) { $Ssl.Dispose() }
        $Client.Close()
    }
}

function Export-RawMessage($Message) {
    $Pickup = Join-Path ([System.IO.Path]::GetTempPath()) ('send-email-pickup-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $Pickup | Out-Null
    $Client = New-Object System.Net.Mail.SmtpClient
    try {
        $Client.DeliveryMethod = [System.Net.Mail.SmtpDeliveryMethod]::SpecifiedPickupDirectory
        $Client.PickupDirectoryLocation = $Pickup
        $Client.Send($Message)
        $File = Get-ChildItem -LiteralPath $Pickup -Filter '*.eml' | Select-Object -First 1
        if (-not $File) { throw 'Could not build the outgoing message.' }
        $Raw = [System.IO.File]::ReadAllText($File.FullName)
        $Lines = $Raw -replace "`r`n", "`n" -split "`n"
        $Kept = New-Object System.Collections.Generic.List[string]
        $Skipping = $false
        foreach ($Line in $Lines) {
            if ($Skipping) {
                if ($Line.StartsWith(' ') -or $Line.StartsWith("`t")) { continue }
                $Skipping = $false
            }
            if ($Line -match '^(?i)(Bcc|X-Sender|X-Receiver):') {
                $Skipping = $true
                continue
            }
            $Kept.Add($Line)
        }
        return ($Kept -join "`r`n")
    }
    finally {
        $Client.Dispose()
        Remove-Item -LiteralPath $Pickup -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Test-OutlookServer([string]$Server) {
    if ([string]::IsNullOrWhiteSpace($Server)) { return $false }
    return $Server -match '(?i)(outlook\.com|office365\.com|outlook\.office365\.com)'
}

try {
    $Method = (Read-Optional 'MAIL_METHOD').ToLowerInvariant()
    $Server = Read-Optional 'MAIL_SMTP_SERVER'
    $ClientId = Read-Optional 'MAIL_CLIENT_ID'
    $LoginOnly = Test-Flag (Read-Optional 'MAIL_LOGIN')

    if ($LoginOnly) {
        [void](Get-OutlookAccessToken -ClientId $ClientId -ForceLogin)
        exit 0
    }

    if (-not $Method) {
        if (Test-OutlookServer $Server) { $Method = 'oauth' } else { $Method = 'smtp' }
    }

    $PortText = Read-Optional 'MAIL_SMTP_PORT'
    if ([string]::IsNullOrWhiteSpace($PortText)) { $PortText = '587' }
    $Port = 0
    if (-not [int]::TryParse($PortText, [ref]$Port) -or $Port -lt 1 -or $Port -gt 65535) {
        throw 'MAIL_SMTP_PORT must be a number from 1 to 65535.'
    }

    $UseSsl = Test-Flag (Read-Optional 'MAIL_SMTP_SSL')
    if ([string]::IsNullOrWhiteSpace((Read-Optional 'MAIL_SMTP_SSL'))) {
        $UseSsl = $true
    }

    $User = Read-Optional 'MAIL_SMTP_USER'
    $Pass = [Environment]::GetEnvironmentVariable('MAIL_SMTP_PASS')
    $From = Read-Required 'MAIL_FROM'
    $FromName = Read-Optional 'MAIL_FROM_NAME'
    $To = Read-Required 'MAIL_TO'
    $Cc = Read-Optional 'MAIL_CC'
    $Bcc = Read-Optional 'MAIL_BCC'
    $Subject = [Environment]::GetEnvironmentVariable('MAIL_SUBJECT')
    if ($null -eq $Subject) { $Subject = '' }
    $BodyFile = Read-Required 'MAIL_BODYFILE'
    $Html = Test-Flag (Read-Optional 'MAIL_HTML')
    $Attach = Read-Optional 'MAIL_ATTACH'
    $DryRun = Test-Flag (Read-Optional 'MAIL_DRYRUN')

    if ($Method -eq 'smtp' -and -not $Server) {
        throw 'MAIL_SMTP_SERVER is not set.'
    }
    if ($Method -eq 'oauth' -and -not $Server) {
        $Server = 'smtp-mail.outlook.com'
    }
    if ($Method -eq 'oauth' -and -not $User) {
        $User = $From
    }

    if (-not (Test-Path -LiteralPath $BodyFile)) {
        throw "Message body file was not found: $BodyFile"
    }

    $Body = [System.IO.File]::ReadAllText($BodyFile, [System.Text.Encoding]::UTF8)

    $Message = New-Object System.Net.Mail.MailMessage
    $AttachmentObjects = $null
    try {
        if ([string]::IsNullOrWhiteSpace($FromName)) {
            $Message.From = New-Object System.Net.Mail.MailAddress($From)
        }
        else {
            $Message.From = New-Object System.Net.Mail.MailAddress($From, $FromName)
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
            Write-Output ("Method : {0}" -f $Method)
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

        if ($Method -eq 'oauth') {
            if (-not $UseSsl) {
                throw 'Outlook sign-in sending requires TLS on port 587.'
            }
            $Token = Get-OutlookAccessToken -ClientId $ClientId
            $Recipients = @()
            $Recipients += @($Message.To | ForEach-Object { $_.Address })
            $Recipients += @($Message.CC | ForEach-Object { $_.Address })
            $Recipients += @($Message.Bcc | ForEach-Object { $_.Address })
            $Raw = Export-RawMessage $Message
            Send-OutlookOAuthMessage -Server $Server -Port $Port -User $User -AccessToken $Token -From $From -Recipients $Recipients -RawMessage $Raw
            Write-Output ("Email sent to {0}" -f (($Message.To | ForEach-Object { $_.Address }) -join ', '))
            return
        }

        $Client = New-Object System.Net.Mail.SmtpClient($Server, $Port)
        try {
            $Client.EnableSsl = $UseSsl
            $Client.DeliveryMethod = [System.Net.Mail.SmtpDeliveryMethod]::Network
            $Client.Timeout = 60000
            $Client.UseDefaultCredentials = $false
            if (-not [string]::IsNullOrWhiteSpace($User)) {
                $Client.Credentials = New-Object System.Net.NetworkCredential($User, $Pass)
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
    if ($Detail -match '5\.7\.139|basic authentication is disabled|5\.7\.57') {
        $Detail = $Detail + ' Outlook rejected the mailbox password. Use Microsoft sign-in instead: put CLIENT_ID in email.cfg, then run send-email.bat /login.'
    }
    [Console]::Error.WriteLine("Send failed: $Detail")
    exit 1
}
