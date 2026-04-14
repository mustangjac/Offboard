# M365 Offboarding Tool

A cross-platform command-line tool for IT administrators to offboard Microsoft 365 users via the Microsoft Graph API.

## Features

| Task | Description |
|---|---|
| Block sign-in | Disables the account so the user cannot authenticate |
| Reset password | Sets a cryptographically random 32-character password |
| Revoke sessions | Invalidates all active tokens and refresh tokens |
| Hide from GAL | Removes the user from the Exchange Global Address List |
| Remove manager | Clears the manager relationship in the directory |
| Remove from groups | Removes the user from all removable group memberships |
| Remove licenses | Strips all assigned Microsoft 365 licenses |
| Remove MFA methods | Clears registered authenticators, phone numbers, FIDO2 keys, etc. |
| Set out-of-office | Enables an auto-reply on the user's mailbox |
| Update attributes | Optionally overwrites job title / department fields |

---

## Requirements

- Python 3.9 or later
- An Azure AD app registration with the permissions listed below

---

## Azure AD App Registration

### 1. Create the app

1. Open [Azure Portal → App registrations](https://portal.azure.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade)
2. Click **New registration** → give it a name (e.g. `M365 Offboard Tool`)
3. Note the **Application (client) ID** and **Directory (tenant) ID**

### 2. Grant API permissions

Under **API permissions → Add a permission → Microsoft Graph**, add the following **Application permissions** (for unattended/service-principal use) or **Delegated permissions** (for device code / interactive use):

| Permission | Used for |
|---|---|
| `User.ReadWrite.All` | Read user info, disable account, reset password, update attributes |
| `Group.ReadWrite.All` | Remove user from group memberships |
| `Directory.ReadWrite.All` | Remove manager, hide from GAL |
| `MailboxSettings.ReadWrite` | Set out-of-office auto-reply |
| `UserAuthenticationMethod.ReadWrite.All` | Remove MFA methods |

Click **Grant admin consent** after adding permissions.

### 3. Create a client secret (service principal / unattended only)

Under **Certificates & secrets → New client secret**, create a secret and copy the value immediately.

---

## Installation

```bash
# Clone the repo
git clone https://github.com/mustangjac/offboard.git
cd offboard

# Create and activate a virtual environment (recommended)
python -m venv .venv

# Linux / macOS
source .venv/bin/activate

# Windows (PowerShell)
.venv\Scripts\Activate.ps1

# Install dependencies
pip install -r requirements.txt

# (Optional) install as a command
pip install -e .
```

---

## Configuration

Copy `.env.example` to `.env` and fill in your Azure AD credentials:

```bash
cp .env.example .env
```

```env
AZURE_TENANT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
AZURE_CLIENT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
AZURE_CLIENT_SECRET=your-secret-here   # only needed for --auth client
```

Alternatively, export the variables in your shell before running the tool.

---

## Usage

### Basic offboarding (interactive sign-in)

```bash
# You will be prompted to authenticate in your browser
offboard --auth device

# Or via python module
python -m offboard --auth device
```

### Unattended / service principal

```bash
offboard --auth client --user jsmith@contoso.com --yes
```

### Skip specific tasks

```bash
offboard -u jsmith@contoso.com --skip-licenses --skip-ooo
```

### Dry run (preview tasks only)

```bash
offboard -u jsmith@contoso.com --dry-run
```

### Custom out-of-office message

```bash
offboard -u jsmith@contoso.com \
  --ooo-message "Jane is no longer with Contoso. Please contact hr@contoso.com."
```

### Overwrite job title / department

```bash
offboard -u jsmith@contoso.com \
  --job-title "Former Employee" \
  --department "Terminated"
```

### Save a report

```bash
offboard -u jsmith@contoso.com --report
# Writes: offboard_report_jsmith_20260414_143022.txt

offboard -u jsmith@contoso.com --report-path /var/log/offboard/jsmith.txt
```

---

## All Options

```
Options:
  -u, --user UPN_OR_EMAIL      Target user UPN or email address
  -a, --auth [client|device]   Auth method (default: client)
      --ooo-message TEXT        Custom out-of-office reply text
      --job-title TEXT          Overwrite job title
      --department TEXT         Overwrite department field
      --skip-groups             Skip removing from groups
      --skip-licenses           Skip removing licenses
      --skip-mfa                Skip removing MFA methods
      --skip-ooo                Skip setting out-of-office
      --skip-hide-gal           Skip hiding user from GAL
      --skip-manager            Skip removing manager relationship
      --dry-run                 Preview tasks without making changes
  -y, --yes                    Skip confirmation prompts
      --report                  Save a text report after completion
      --report-path PATH        Path for the report file (implies --report)
  -V, --version                 Show version and exit
  -h, --help                    Show this message and exit
```

---

## Notes

- **Passwords**: The generated password is shown once in the terminal and included in any saved report. Store it securely or discard it immediately.
- **Dynamic groups**: Membership in dynamic groups is managed by Azure AD rules and cannot be removed manually — these are automatically skipped.
- **Mailbox licensing**: Out-of-office configuration requires the user to have an active Exchange Online mailbox. If the user has no mailbox (or it's been removed already), that task will fail gracefully.
- **Admin consent**: All application permissions listed above require admin consent in your Azure AD tenant.
