<p align="center">
  <img src="https://raw.githubusercontent.com/fardinbarashi/PstoDoOnPremEdition/refs/heads/main/img/pstodologo.png" alt="psToDo On-prem" width="360">
</p>

<h3 align="center">Expiry-date alerts for IT teams using on-premises Exchange</h3>

<p align="center">
  <img src="https://img.shields.io/badge/PowerShell-5.1%20%7C%207.x-5391FE?logo=powershell&logoColor=white" alt="PowerShell 5.1 | 7.x">
  <img src="https://img.shields.io/badge/platform-Windows%20Server-0078D4?logo=windows&logoColor=white" alt="Windows Server">
  <img src="https://img.shields.io/badge/Exchange-on--prem%20SMTP-0078D4" alt="Exchange on-prem">
  <img src="https://img.shields.io/badge/version-1.0-2EA44F" alt="Version 1.0">
</p>

The on-premises edition of [psToDo](https://github.com/fardinbarashi/psToDo). It watches expiry dates in one JSON file, warns the right people by mail **before** something runs out and publishes the data as an HTML dashboard on IIS. Mail goes through **your own Exchange server** over SMTP. The main script and the dashboard need no Microsoft Graph, app registration or PowerShell Gallery downloads.

![Dashboard overview](https://raw.githubusercontent.com/fardinbarashi/psToDo/refs/heads/main/githubRepoContentDeleteIfYouWant/IMG/1.jpg)

---

## Contents

| Get started | How-to guides | Reference |
|---|---|---|
| [Features](#features) | [Add an object](#add-an-object-to-monitor) | [SMTP authentication modes](#smtp-authentication-modes) |
| [Differences from the cloud edition](#differences-from-the-cloud-edition) | [Edit in the browser](#edit-objects-in-the-browser) | [Repository layout](#repository-layout) |
| [Requirements](#requirements) | [Tools for editors](#tools-for-editors) | [Final checklist](#final-checklist) |
| [Setup](#setup) | [Plugins](#plugins) | |

---

## Features

| Feature | What you get |
|---|---|
| **Alerts per object** | Three alert windows, an expiry-day alert and a reminder every 7 days after expiry. Each window alerts once. |
| **Mail through Exchange** | SMTP with STARTTLS. Stored credential, Windows sign-in or anonymous relay. |
| **Dashboard** | Static HTML page on IIS, limited to an AD group, with your organisation name and logo. |
| **Edit in the browser** | Editors change, add and remove objects. Saves are version-checked, backed up and logged. |
| **Tools** | Editors run importers, preview alerts, send test mail, run a health check or restore a backup. |
| **Plugins** | Import Exchange certificates and AD account expiry. Optional Entra and Message Center importers for hybrid setups. |

---

## Differences from the cloud edition

| Area | Cloud edition | On-prem edition |
|---|---|---|
| Mail | Microsoft Graph with app registration | SMTP to on-prem Exchange |
| Settings | `MsGraphSettings.json` | `ExchangeOnpremSettings.json` |
| Teams | Workflows webhook | Not available, mail only |
| Modules | `Microsoft.Graph.*` | None for the main script and dashboard |
| Importers | Entra, Message Center | The same two, plus Exchange certificates and AD account expiry |

Trigger windows, state file, backups, status and JSON layout are the same, so an existing `monitorobjects.json` from the cloud edition works as it is.

---

## Requirements

| Component | Requirement |
|---|---|
| **Server** | Domain-joined Windows Server with Task Scheduler |
| **PowerShell** | Windows PowerShell 5.1 or PowerShell 7.x |
| **Exchange** | Exchange 2016, 2019 or Subscription Edition |
| **Network** | SMTP port 587 or 25 to Exchange |
| **Dashboard** | IIS with Windows Authentication and URL Authorization |
| **Access** | AD security groups, for example `psToDo-Viewers` and `psToDo-Editors` |

---

## Setup

The examples use `CONTOSO`, `contoso.com`, `ex01.contoso.local` and `D:\Automation\psToDo`.

**1. Create the service account mailbox**

```powershell
Enable-Mailbox -Identity "CONTOSO\svc-pstodo"
Get-Mailbox svc-pstodo | Format-List PrimarySmtpAddress
```

The PrimarySmtpAddress is the value for `mailSender`.

**2. Copy and unblock the files**

```powershell
Get-ChildItem "D:\Automation\psToDo" -Recurse -Filter *.ps1 | Unblock-File
icacls "D:\Automation\psToDo" /grant "CONTOSO\svc-pstodo:(OI)(CI)M"
```

**3. Configure SMTP** in `Settings\Config\ExchangeOnpremSettings.json`

```json
"SmtpServer": "mail.contoso.com",
"SmtpPort": 587,
"UseTls": true,
"AuthMode": "Credential",
"CredentialXmlPath": "Settings\\Config\\smtp-credential.xml",
"ExchangePowerShellUri": "http://ex01.contoso.local/PowerShell/"
```

> `SmtpServer` must match a name on the Exchange TLS certificate.

**4. Store the password and test mail** (as the service account, on the psToDo server)

```powershell
runas /user:CONTOSO\svc-pstodo powershell.exe
# in the new window:
.\Install-help\New-SmtpCredentialFile.ps1 -UserName CONTOSO\svc-pstodo
.\Install-help\Test-OnpremSmtp.ps1 -To you@contoso.com -From svc-pstodo@contoso.com
```

The password is encrypted with DPAPI and can only be read by the same account on the same machine.

**5. Add objects and test without sending**

```powershell
.\psToDo-Onprem-v1.0.ps1 -WhatIf
.\psToDo-HTML-Report-Onprem-v1.0.ps1
```

**6. Schedule the scripts** as the service account

| Task | Script | When |
|---|---|---|
| Import | The plugins you use | Weekly, before alerts |
| Alerts | `psToDo-Onprem-v1.0.ps1` | Daily |
| Dashboard | `psToDo-HTML-Report-Onprem-v1.0.ps1` | Daily, after alerts |

```text
Program:   C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe
Arguments: -NoLogo -NoProfile -File "D:\Automation\psToDo\psToDo-Onprem-v1.0.ps1"
Start in:  D:\Automation\psToDo
```

**7. Publish the dashboard**

```powershell
New-ADGroup -Name "psToDo-Viewers" -GroupScope Global -GroupCategory Security
.\Install-help\Setup-IisReportSecurity.ps1 -SiteName psToDo -Group "CONTOSO\psToDo-Viewers" -CreateSite -Port 8080
```

Add an https binding before you use it in production.

---

## How-to guides

### Add an object to monitor

Use **Edit** in the dashboard, or add an entry to `Files\db\monitorobjects.json`. Set `mailSender`, `mailRecipients` and `notifyMethodbyMail: true` in every object. The format is the same as in [psToDo](https://github.com/fardinbarashi/psToDo#add-an-object-to-monitor).

![Monitored objects](https://raw.githubusercontent.com/fardinbarashi/psToDo/refs/heads/main/githubRepoContentDeleteIfYouWant/IMG/2.jpg)

### Edit objects in the browser

```powershell
New-ADGroup -Name "psToDo-Editors" -GroupScope Global -GroupCategory Security
.\Install-help\Setup-IisReportEditor.ps1 -SiteName psToDo -EditorsGroup "CONTOSO\psToDo-Editors"
.\psToDo-HTML-Report-Editable-Onprem-v1.0.ps1
```

Editors get an **Edit** menu item in the dashboard. Everyone else sees the page read-only. Every save is checked against the loaded version, backed up and logged.

![Completed objects](https://raw.githubusercontent.com/fardinbarashi/psToDo/refs/heads/main/githubRepoContentDeleteIfYouWant/IMG/3.jpg)

### Tools for editors

```powershell
.\Install-help\Setup-ToolsRunner.ps1 -Credential (Get-Credential CONTOSO\svc-pstodo)
```

| Tool | What it does |
|---|---|
| Import plugins | Runs an importer, then rebuilds the dashboard |
| Update dashboard now | Rebuilds the dashboard |
| Preview today's alerts | Runs the alert script with `-WhatIf` |
| Send test message | Sends one object's alert marked `[TEST]` |
| Send alert again | Clears one object's alert history |
| Health check | SMTP, credential file, data files, last runs and scheduled tasks |
| Backups | Restores an earlier `monitorobjects.json` |

The web page only writes a request file to `Files\queue`. The scheduled task **psToDo Tools** runs the job within a minute from a fixed list. The web server gets no new rights.

![Tools](https://raw.githubusercontent.com/fardinbarashi/psToDo/refs/heads/main/githubRepoContentDeleteIfYouWant/IMG/4.jpg)

### Plugins

| Plugin | Extra setup |
|---|---|
| Exchange certificates | Exchange role *View-Only Configuration* for the service account |
| AD account expiry | `RSAT-AD-PowerShell`, OUs and groups in `adaccount-defaults.json` |
| Entra / Message Center | Internet access and an app registration, as in the [cloud edition](https://github.com/fardinbarashi/psToDo) |

Set `mailSender` and `mailRecipients` in each plugin's defaults file and run it with `-WhatIf` the first time.

---

## Reference

### SMTP authentication modes

| `AuthMode` | Port | When to use |
|---|---|---|
| `Credential` (recommended) | 587 | The account has a mailbox. External recipients allowed |
| `Anonymous` | 25 | Fixed IP and internal recipients, through a relay connector |
| `CurrentUser` | 587 | Kerberos or NTLM works against `SmtpServer` |

### Repository layout

<details>
<summary><b>Show folders and files</b></summary>

```text
psToDo-Onprem-v1.0.ps1                       Alerts (daily)
psToDo-HTML-Report-Onprem-v1.0.ps1           Dashboard index.html
psToDo-HTML-Report-Editable-Onprem-v1.0.ps1  Editor edit.html
psToDo-Tools-v1.0.ps1                        Tools runner (every minute)

Install-help\     Credential file, SMTP test, IIS setup, Tools runner
Settings\
  Config\         ExchangeOnpremSettings.json, report-settings.json
  Functions\      Shared functions
  plugin\         Importers and their defaults
  Tools\          Test message, send again, health check
  Web\            Dashboard and editor templates
Files\
  db\             monitorobjects.json
  state\          sent-state.json
  report\         index.html, edit.html
  queue\          Tools requests and runs
  backup\         Automatic backups
Logs\             Run logs and edit log
```
</details>

### Final checklist

- [ ] The test mail arrived
- [ ] `-WhatIf` lists the expected objects
- [ ] The alert log ends with `Mail: n of n sent`
- [ ] The dashboard opens for group members and returns 401 for others
- [ ] `monitorobjects.json` and `*-credential.xml` are not under a web root or in git

---

<p align="center">
  Made by <a href="https://www.linkedin.com/in/fardin-barashi-a56310a2/">Fardin Barashi</a> · <a href="LICENSE">License</a>
</p>
