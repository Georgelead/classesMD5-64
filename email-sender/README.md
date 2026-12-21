# Send Email (Windows Batch)

A Windows command-line program that sends email from your own mailbox.
`send-email.bat` collects the message, then sends it with Windows PowerShell.

Gmail and similar providers use SMTP with an app password.
Outlook.com, Hotmail, and Microsoft 365 reject mailbox passwords. Those accounts
use Microsoft sign-in and SMTP XOAUTH2.

## Outlook, Hotmail, and Microsoft 365

Microsoft returns `535 5.7.139` and `basic authentication is disabled` when a
program signs in with the mailbox password or an app password. That password
login is turned off.

The app list starts empty. Create one registration. A personal Outlook.com
account cannot register an app until it has a free Microsoft Entra directory.
On a Chinese portal the button is **新增註冊**, not "New registration".

1. Open [Microsoft Entra app registrations](https://portal.azure.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade) and sign in.
2. If **New registration** / **新增註冊** is missing, the personal account has no directory. Create a free Azure account at [azure.microsoft.com/free](https://azure.microsoft.com/free/). That creates a Default Directory. A paid plan is not required for this registration. Then open the app registrations page again and switch to that directory from the account menu.
3. Select **New registration** or **新增註冊**.
4. Choose **Accounts in any organizational directory and personal Microsoft accounts**.
5. Leave the redirect URI empty, then select **Register**.
6. After the app is created, open **Authentication** and set **Allow public client flows** to **Yes**.
7. Open **API permissions**, add a delegated permission for **Office 365 Exchange Online**, and select **SMTP.Send**. If that API is not listed, continue anyway: Microsoft asks for `SMTP.Send` during sign-in.
8. Copy the **Application (client) ID**.
9. Copy `email.cfg.example` to `email.cfg`, then set `FROM`, `SMTP_USER`, and `CLIENT_ID`.
10. Sign in once:

```bat
send-email.bat /login
```

Open the printed Microsoft page, enter the code, and approve sending mail.
Later sends reuse that sign-in.

## Gmail and other password SMTP servers

1. Copy `email.cfg.example` to `email.cfg`.
2. Set `METHOD=smtp`, the SMTP server, username, and From address.
3. Leave `SMTP_PASS` empty if you want the program to ask for the password.

```bat
send-email.bat /setup
```

| Provider | Server | Port | SSL | Method |
| --- | --- | --- | --- | --- |
| Gmail | smtp.gmail.com | 587 | true | smtp |
| Outlook.com / Hotmail | smtp-mail.outlook.com | 587 | true | oauth |
| Microsoft 365 | smtp.office365.com | 587 | true | oauth |

## Usage

```bat
send-email.bat
send-email.bat /to friend@example.com /subject "Hello" /body "Message text"
send-email.bat /to a@example.com;b@example.com /cc c@example.com /subject "Report" /bodyfile message.txt /attach report.pdf
send-email.bat /preset gmail /to friend@example.com /subject "Hello" /bodyfile note.txt
send-email.bat /to friend@example.com /subject "Preview" /body "Check only" /dryrun
```

### Options

| Option | Meaning |
| --- | --- |
| `/to` | Recipient address, or several separated by `;` or `,` |
| `/cc` | Carbon-copy addresses |
| `/bcc` | Blind carbon-copy addresses |
| `/subject` | Message subject |
| `/body` | Message text |
| `/bodyfile` | Read the body from a UTF-8 text file |
| `/html` | Treat the body as HTML |
| `/attach` | File to attach; repeat the option for more files |
| `/from` | Override the From address |
| `/fromname` | Override the From display name |
| `/server` | Override the SMTP server |
| `/port` | Override the SMTP port |
| `/ssl` | `true` or `false` |
| `/user` | SMTP username |
| `/preset` | `gmail`, `outlook`, or `office365` |
| `/method` | `smtp` or `oauth` |
| `/clientid` | Microsoft app client ID |
| `/config` | Use a different config file |
| `/dryrun` | Validate and print the message without sending |
| `/login` | Sign in to Microsoft for Outlook sending |
| `/setup` | Create or replace `email.cfg` |
| `/help` | Show help |

## Notes

- Use port 587 with SSL/TLS. Port 465 implicit TLS is not supported.
- Keep `email.cfg` private. The Microsoft sign-in token is stored in your local app data folder, not in the repository.
- This program sends mail with the account you configure.
