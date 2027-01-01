# tools

PowerShell scripts for Microsoft 365 and Microsoft Entra admins. They belong to the free tools on [tools.derdecker.at](https://tools.derdecker.at).

| Script | What it does | Changes the tenant? | Role you need | Page |
|---|---|---|---|---|
| [Get-AdminActivity.ps1](Get-AdminActivity.ps1) | Counts per month what an admin has done, from the Microsoft Purview audit log | No | Exchange Online role "View-Only Audit Logs", included in Exchange Administrator | [Which roles does my admin user need?](https://tools.derdecker.at/roles/my-admin) |
| [Get-ConditionalAccessPolicies.ps1](Get-ConditionalAccessPolicies.ps1) | Exports the Conditional Access policies with the names of groups, users, roles and apps, the named locations and the number of group members to a JSON file. The page turns it into an Excel file | No | Global Reader. An admin may have to consent to the permissions first | [Conditional Access documentation](https://tools.derdecker.at/conditional-access) |
| [Get-EntraRoleAssignments.ps1](Get-EntraRoleAssignments.ps1) | Exports who has which Entra roles, active and eligible, directly or through a group. Can pseudonymize users and groups | No | Global Reader. An admin may have to consent to the permissions first | [Role assignments in your tenant](https://tools.derdecker.at/roles/assignments) |
| [Get-LabelUsageReport.ps1](Get-LabelUsageReport.ps1) | Reports how many items carry each sensitivity label, what changed since an earlier month, and the label activity of the last 29 days | No | Purview role group Data Explorer List Viewer, and Security Reader | [Sensitivity label usage report](https://tools.derdecker.at/label-usage) |
| [New-EntraRoleGroup.ps1](New-EntraRoleGroup.ps1) | Creates a role-assignable group and assigns the roles you selected in the role tree | **Yes.** Try it with `-WhatIf` first | Privileged Role Administrator, and Entra ID P1 (P2 for PIM) | [How to use with PIM](https://tools.derdecker.at/roles/pim) |

## How to run a script

1. Open the script here, read it and download it ("Download raw file").
2. If Windows blocks the file, run `Unblock-File .\Get-AdminActivity.ps1`.
3. `Get-Help .\Get-AdminActivity.ps1 -Full` shows all parameters and examples.

The scripts run in Windows PowerShell 5.1 and PowerShell 7. If a module is missing or too old (`ExchangeOnlineManagement` or `Microsoft.Graph.Authentication`), they ask and install it only for your user.

The scripts only talk to Microsoft and, if you agree to install a module, to the PowerShell Gallery. Results are only written to your computer. Please check a file for names and tenant data before you share it.

Every change is checked with PSScriptAnalyzer and a few [tests](tests/Scripts.Tests.ps1), in Windows PowerShell 5.1 and PowerShell 7.

## License

[MIT](LICENSE). Use at your own risk. This is a private project and not affiliated with Microsoft.
