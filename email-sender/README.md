# Send Email (Windows Batch)

A Windows command-line program that sends email through your own SMTP account.
`send-email.bat` collects the message details, then hands the send to the built-in
Windows PowerShell/.NET mail client. Nothing extra needs to be installed on
Windows 7 or later.

## Setup

1. Copy `email.cfg.example` to `email.cfg`.
2. Edit `email.cfg` with your SMTP server, username, and From address.
3. Leave `SMTP_PASS` empty if you want the program to ask for the password.

Or run the setup wizard:

```bat
send-email.bat /setup
```

Common SMTP servers:

| Provider | Server | Port | SSL |
| --- | --- | --- | --- |
| Gmail | smtp.gmail.com | 587 | true |
| Outlook.com / Hotmail | smtp-mail.outlook.com | 587 | true |
| Microsoft 365 | smtp.office365.com | 587 | true |

Gmail and many other providers require an app password, and the mailbox must
allow SMTP AUTH.

## Usage

Interactive:

```bat
send-email.bat
```

Command line:

```bat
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
| `/config` | Use a different config file |
| `/dryrun` | Validate and print the message without sending |
| `/setup` | Create or replace `email.cfg` |
| `/help` | Show help |

The password can also come from the `MAIL_SMTP_PASS` environment variable so it
does not need to sit in `email.cfg`.

## Notes

- Use port 587 with SSL/TLS (`SMTP_SSL=true`). The built-in .NET client speaks
  STARTTLS on 587. Port 465 implicit TLS is not supported.
- `email.cfg` can contain a password. Keep that file private and out of source
  control.
- This program sends mail with the account you configure. It is meant for your
  own notifications and messages.
