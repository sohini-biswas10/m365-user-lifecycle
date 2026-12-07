# M365 User Lifecycle Automation

PowerShell scripts that onboard and offboard Microsoft 365 users through **Microsoft Graph**. They're safe to re-run, every step is logged, and each one can be previewed with `-WhatIf` before anything changes.

Joiners and leavers are where small manual mistakes become security problems: a leaver who can still sign in, a licence nobody removed, a mailbox deleted before anyone saved it. These scripts make the process consistent, auditable and fast.

## What it does

### Onboarding (`Invoke-UserOnboarding.ps1`)
Reads a CSV of new hires. For each person, it:

1. **Skips existing users.** It checks by UPN first, so re-running the script never creates duplicates.
2. **Creates the account** with a random temporary password, and requires a change at first sign-in.
3. **Assigns a licence**, but only after confirming a seat is free. It sets the usage location first, because Microsoft 365 requires it.
4. **Adds group memberships.** It skips dynamic groups and groups synced from AD, explaining why in the log.
5. **Sets the manager**, so approvals and org charts work from day one.

### Offboarding (`Invoke-UserOffboarding.ps1`)
Runs in a deliberate order:

| Step | Action | Why this order |
|---|---|---|
| 1 | **Snapshot** groups and licences to JSON | Audit trail, and a reference if something needs restoring |
| 2 | **Block sign-in** | Stops new logins straight away |
| 3 | **Revoke sessions** | Ends logins that are already active (blocking sign-in alone doesn't) |
| 4 | **Convert mailbox to shared** (optional) | Must happen *before* licence removal, so no mail is lost |
| 5 | **Remove group memberships** | Removes access to Teams, SharePoint and apps |
| 6 | **Remove direct licences** | Frees the seat; licences assigned through groups drop out on their own |

### Hybrid-aware
In a hybrid environment, where on-prem AD is synced to Entra ID, some objects can only be changed on-prem. The scripts detect synced users and groups, leave them alone, and log exactly what an admin must do in AD instead. They never try a cloud change that the next sync would overwrite.

## Quick start

```powershell
Install-Module Microsoft.Graph -Scope CurrentUser
Install-Module ExchangeOnlineManagement -Scope CurrentUser   # only for -ConvertMailboxToShared

cd src

# Preview first: nothing is changed
./Invoke-UserOnboarding.ps1 -CsvPath ../samples/new-hires.csv -WhatIf

# Run it
./Invoke-UserOnboarding.ps1 -CsvPath ../samples/new-hires.csv

# Offboard a leaver
Connect-ExchangeOnline
./Invoke-UserOffboarding.ps1 -UserPrincipalName alex.chen@contoso.onmicrosoft.com -ConvertMailboxToShared -WhatIf
```

### Unattended (app-only) mode
For scheduled or automated runs, use an app registration that signs in with a **certificate**, never a client secret:

```powershell
./Invoke-UserOnboarding.ps1 -CsvPath ./hires.csv -TenantId <tenant-id> -ClientId <app-id> -CertificateThumbprint <thumbprint>
```

## Permissions (least privilege)

| Microsoft Graph permission | Used for |
|---|---|
| `User.ReadWrite.All` | Create and disable users, set the manager, assign licences, revoke sessions |
| `GroupMember.ReadWrite.All` | Add and remove group members, without being able to edit the groups themselves |
| `Group.Read.All` | Look up groups and check their type |
| `Organization.Read.All` | Read licence SKUs and free seats |

To convert mailboxes, the account also needs an Exchange Online role that can run `Set-Mailbox`, such as Recipient Management.

## Logging

Each run writes `logs/<operation>-<timestamp>.csv`, with a timestamp, level, user, step and message for every action. Offboarding also writes a JSON snapshot.
**Temporary passwords are never logged.** They're shown on screen once, so they can be passed on through a secure channel.

## CSV format

See [`samples/new-hires.csv`](samples/new-hires.csv). `FirstName`, `LastName`, `UserPrincipalName`, `Department` and `JobTitle` are required. `UsageLocation`, `License` (the SKU part number, for example `SPE_E5`), `Groups` (separated by semicolons) and `ManagerUPN` are optional.

## Design decisions

- **Idempotent.** It checks before it acts, so a partial failure can be fixed by simply running it again.
- **`-WhatIf` everywhere.** Every change goes through `ShouldProcess`.
- **Explains why it skips something.** When a step is skipped, the log says why and what to do instead. Nothing fails silently.
- **No secrets in code or logs.** Unattended runs use certificate auth, and `.gitignore` blocks certificates and real data files.

## Testing

Run it in a lab or trial tenant first, and always start with `-WhatIf`. All names in the samples are fictitious.

---
Built by **Sohini Biswas** · Microsoft 365 Administrator
