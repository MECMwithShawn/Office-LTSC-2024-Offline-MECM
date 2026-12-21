![MECM with Shawn — Update Office LTSC offline with MECM](.github/office-ltsc-offline.png)

Scripts from the MECM with Shawn video on updating Click-to-Run Office on a network with no internet. The video uses Office LTSC 2024; the file names still say 2024, but the scripts work with other Click-to-Run Office versions.

## Tested

| Office | Channel | Update tested (64-bit, en-us) |
|---|---|---|
| Office LTSC 2024 | PerpetualVL2024 | 16.0.17932.21140 to 16.0.17932.21216, through MECM |
| Office LTSC 2021 | PerpetualVL2021 | 16.0.14334.21048 to 16.0.14334.21116 |
| Microsoft 365 Apps | MonthlyEnterprise | 16.0.20625.20204 to 16.0.20625.20232 |

The 2021 and Microsoft 365 Apps runs were lab tests of `Update-Office2024-FromLocalRepo.cmd /force` as SYSTEM, not through MECM. Other channels (Semi-Annual, Current) should work the same way but were not tested.

MECM sends these scripts as an application. They point Office at a share on your network, and Office pulls the new build from there, not from ccmcache.

| File | What it does |
|---|---|
| `Run-Office2024Update-IfNoUser.cmd` | The installation program in the MECM deployment type. |
| `Run-Office2024Update-Now.cmd` | Installation program for a second, forced application. Skips the user check: open Office apps close. |
| `Check-Session.ps1` | Returns 1618 while someone is signed in, so MECM retries later. |
| `Update-Office2024-FromLocalRepo.cmd` | Checks the share, sets the Office update policy, starts Click-to-Run and waits for the new build. |
| `Commands.txt` | The commands shown in the video. |
| `Get-OfficeBuild.ps1` | Monthly helper, connected side: downloads a build and packs it with a hash list. |
| `Publish-OfficeBuild.ps1` | Monthly helper, offline side: checks the build, swaps `Current`, makes the scripts and the MECM applications. |
| `Notify\` | Optional third application: tells signed-in users an update is waiting. |
| `download-update.xml` | Office Deployment Tool file for downloading a build on a connected machine. |

## Two applications

- **Signed-out:** `Run-Office2024Update-IfNoUser.cmd` returns 1618 while anyone is signed in, and MECM retries later.
- **Forced:** `Run-Office2024Update-Now.cmd` runs now. Open Office apps close with no warning. Use an after-hours deadline.

Both use the same share, update script and detection rule.

## Optional: Office Update Notify

A third application that shows signed-in users a notification when the **forced** application is deployed to their computer and not installed yet. It reads the deadline from the MECM client, so you don't change it each month.

| Button | What it does |
|---|---|
| Update now | Opens the forced application in Software Center, where the user can pick **Install** or **Schedule**. |
| When I sign out | Closes the notification. About a minute after sign-out, MECM runs the signed-out application. |
| Remind me later | Shows it again in 1 hour, 4 hours or tomorrow. |

It shows 5 minutes after sign-in and every day at 10:00. Change the words at the top of `Show-OfficeUpdateToast.ps1`. Change the sender name and the times in `Install-OfficeUpdateNotify.ps1`.

**Set it up:** put the three files from `Notify` in one folder on the share and make an application with them.

- Install: `powershell.exe -NoProfile -ExecutionPolicy Bypass -File Install-OfficeUpdateNotify.ps1`
- Uninstall: the same, with `-Uninstall` at the end
- Detection rule: registry, `HKLM\SOFTWARE\OfficeUpdateNotify`, value `Version`, Version, greater than or equal to `1.0.0`, 64-bit
- Install for system, whether or not a user is logged on

**Turn it on:** deploy it as Required. **Turn it off:** delete that deployment and deploy it with the Uninstall action.

- Deploy both update applications too: the forced one with a deadline a few days out, and the signed-out one.
- The sign-out task runs after every sign-out, whichever button the user picked.
- Do Not Disturb, or notifications turned off in Windows, can hide it. The deadline still applies.
- Tested with an administrator signed in. Not tested: a standard user, clicking Install from the page Update now opens, and shutting down while the update runs after a sign-out.

## Before you use it

1. Set `TargetVersion`, `Repo1` and `AllowedProducts` at the top of `Update-Office2024-FromLocalRepo.cmd`. `AllowedProducts` lists the Office products the script may update (for example `ProPlus2021Volume` or `O365ProPlusRetail`); anything else is left alone.
2. Give Domain Computers read access to the share. The update runs as SYSTEM.
3. Detection rule: registry, `HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration`, value `VersionToReport`, Version, greater than or equal to your target, 64-bit.
4. Set 1618 as a retry exit code on the deployment type.

## New build each month

The video does these steps by hand. These two scripts do the same steps for you.

**One time:** set `Repo1` and `AllowedProducts` in the copy of `Update-Office2024-FromLocalRepo.cmd` next to `Publish-OfficeBuild.ps1`. Every new build starts from that copy, and only `TargetVersion` changes.

**1. Connected machine,** with `setup.exe` from the Office Deployment Tool next to the script:

```powershell
.\Get-OfficeBuild.ps1 -Office LTSC2024 -OutputPath D:\OfficeBuilds
```

It downloads the newest build and reads the build number from the files. Add `-Version` for an exact build. `-Office` also takes `LTSC2021`, `M365MonthlyEnterprise`, `M365SemiAnnual` and `M365Current`. Take the finished `v<build>` folder to the offline side.

**2. MECM side,** in an elevated PowerShell on a machine with the console. Run it with `-WhatIf` first:

```powershell
.\Publish-OfficeBuild.ps1 -BuildPath E:\v16.0.17932.21222 -Share \\SERVER\Software\Office2024 `
    -SiteCode ABC -SiteServer SERVER.example.com -DistributionPointGroup 'All DPs' -WhatIf
```

- Checks every file against the hashes, and stops if one is missing or changed.
- Copies the build to `Archive`, and makes `Update Trigger\v<build>`.
- Makes two new applications, signed-out and forced, with the detection rule and content, and distributes them.
- Swaps `Current` last. The old build is kept.
- If a client has a file open, the swap stops and `Current` stays as it was. Run it again later; finished steps are skipped.

**Optional: find the computers.** Add `-CollectionName 'Office LTSC 2024 - Production'` (Office LTSC 2021 and 2024 only).

- If the collection isn't there, it's made with a query for every computer that has this Office.
- If it is there, its members are left alone.
- Every run lists the computers on an older build, and marks the ones that are **NOT in** the collection.
- That list comes from hardware inventory, which can be days old. Turn on the **Office 365 ProPlus Configurations** class in hardware inventory first.
- Add `-LiveCheck` to also ask the computers that are online now, with CMPivot. You need CMPivot rights, and Windows must trust the certificate of the MECM administration service. If it can't connect, you get the inventory list.
- `-LimitingCollection` sets where it looks. The default is All Systems.

Careful with a query collection and the forced application: a computer that joins after the deadline gets the update right away, and open Office apps close.

**It doesn't deploy anything.** It makes new applications instead of changing the old ones, because a changed application goes out at once when its deadline has already passed. Test the new ones on one machine, deploy them, then retire the old ones. Use a separate share folder for each Office version.

After the swap, an old deployment can't update machines that still need the old build, because `Current` no longer has it. Deploy the new application soon after.

Tested with Office LTSC 2024, 16.0.17932.21216 to 16.0.17932.21222, through MECM. The helper's other `-Office` choices were not tested. The collection check was tested with Office LTSC 2024 on one computer.

## Warnings

- The update closes open Office apps (`forceappshutdown=true`). The scripts check for signed-in users first, but someone can still sign in while it runs. Set your deadline after hours.
- A disconnected session older than `MaxDisconnectedMinutes` (default 4 days) doesn't block the update. Use 0 to block on every disconnected session.
- The Click-to-Run switches used here are my own method, not documented by Microsoft. Test on one machine first and follow your change process.

Logs: `C:\Windows\Logs\Office2024Update`.
