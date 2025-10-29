# M365 Teams & SharePoint Backup (PnP.PowerShell)

A robust **PowerShell** script to back up **Microsoft Teams** and **SharePoint** document libraries — including **Private/Shared channel sites (TEAMCHANNEL#0)** — using **PnP.PowerShell**. It performs **incremental downloads** (size + timestamp), has **retry with exponential backoff**, handles **Windows long paths**, and can **auto‑grant Site Collection Admin** on 403 to unblock access (PnP first, with a SharePoint Online Management Shell fallback).

---

## 1) Requirements (READ FIRST)

> **You must run the script with an account that is BOTH:**  
> **(a) Microsoft 365 Global Administrator**, **and**  
> **(b) Site Admin (a.k.a. Site Collection Administrator) on every SharePoint site** you plan to back up.

Why so strict? The script enumerates team sites and channel sites and may need to **assign Site Admin** automatically on access errors. Ensuring the account is a **Global Administrator** and **site admin on each target site** avoids permission roadblocks.

**Where to verify / grant these permissions:**

- **Global Administrator (Microsoft Entra):**  
  Microsoft Learn — *Assign Microsoft Entra roles* (role assignment in the Entra admin center).  
  https://learn.microsoft.com/en-us/entra/identity/role-based-access-control/manage-roles-portal

- **Site Admin (Site Collection Administrator) per SharePoint site:**  
  Microsoft Learn — *Manage site admins – SharePoint in Microsoft 365*.  
  https://learn.microsoft.com/en-us/sharepoint/manage-site-collection-administrators

- **Find & manage sites (SharePoint Admin Center → Sites → Active sites):**  
  Microsoft Learn — *Manage sites in the SharePoint admin center*.  
  https://learn.microsoft.com/en-us/sharepoint/manage-sites-in-new-admin-center

**Platform / tooling:**

- **PowerShell** 7.5+ (Core) — works on Windows/macOS/Linux.  
- **PnP.PowerShell** 3.x (auto‑install if missing).  
- (Windows optional fallback) **Microsoft.Online.SharePoint.PowerShell** for `Set-SPOUser`.

> **macOS/Linux note:** The SPO fallback module is Windows‑only. If you hit 403 on macOS/Linux, ensure your account already has the required access or ask a SharePoint admin (on Windows) to grant Site Admin first, then re‑run the script.

---

## 2) Setup Guide

### Step A — Sign in to Entra ID and register the PnP app (MANDATORY FIRST STEP)

Run this in **PowerShell 7** (replace `[yourtenant]` with your tenant name):

```powershell
Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "PnP.PowerShell" -Tenant [yourtenant].onmicrosoft.com
```

- Complete the device login flow in your browser.
- When the command finishes, **copy the `ClientId`** (GUID) from the output.
- You will **paste this ClientId** into the script usage in Step C (parameter `-ClientId`).
  Docs: https://pnp.github.io/powershell/cmdlets/Register-PnPEntraIDAppForInteractiveLogin.html

### Step B — Verify permissions

1. Confirm your user is a **Global Administrator** (see the Microsoft Learn link above).  
2. In **SharePoint Admin Center → Sites → Active sites**, open each site and ensure your user is listed as **Site admin (Site collection administrator)**. If not, add it.

### Step C — Run the script

Base command (replace the path placeholder with your actual file path):
#### Before running the script please fill up all required parametrs in it.

#### Script parametrs:

[→ Go to Script Parameters](#script-parameters--what-each-does-and-how-to-set)

```powershell
pwsh -NoLogo -ExecutionPolicy Bypass -File "[PATH OF SCRIPT]"
```

> `[PATH OF SCRIPT]` = full path to your `AllTeams_Backup_Script.ps1`, e.g. `D:\M365-Backups\AllTeams_Backup_Script.ps1` (Windows).

I do **NOT RECOMEND** to use long path or a path with spaces. 

---

## Script Parameters — what each does and how to set

**Legend:** ✅ Required

> Tip: Parameters with type **switch** are on/off flags. `-Flag` turns it **on**; omit it (or use `:$false`) to keep it **off**.

- **`-Tenant`** *(string)* — **✅ REQUIRED**  
  Your Microsoft 365 tenant domain, e.g. `contoso.onmicrosoft.com`.  
  Used to construct the admin URL and register/authenticate the PnP app.

- **`-BackupRoot`** *(string)* — **✅ REQUIRED**  
  Local directory where the backup is stored. The script creates subfolders per team and channel.  
  Example: `D:\M365-Backups` or `/mnt/backups/m365`.

- **`-ClientId`** *(string)* — **✅ REQUIRED**   
  The **GUID** returned by `Register-PnPEntraIDAppForInteractiveLogin`. Passing it avoids re‑registering and ensures you always authenticate with the same app.  
  Alternatively, save it in `<BackupRoot>\_config\clientid.txt` and omit the parameter.

- **`-AdminUPN`** *(string)*  
  Your UPN (email) to **auto‑add as Site Admin** when a site returns **403**. The script first tries **PnP** (`Set-PnPTenantSite -Owners`), then falls back to **SPO** (`Set-SPOUser`) on Windows.  
  Example: `you@contoso.com`.

- **`-IncludePrivateChannels`** *(switch, default: `true`)*  
  If on, the script discovers **Private/Shared channel sites** (template `TEAMCHANNEL#0`) and backs up their **Documents** library.

- **`-AllLibraries`** *(switch, default: `false`)*  
  If on, backs up **all visible document libraries** on each site (e.g., `SiteAssets`, `SitePages`) instead of only **Documents**.

- **`-FullScan`** *(switch, default: `false`)*  
  If on, performs a **pre‑scan** to compute an accurate “Remaining” count (slower start). If off, uses a faster incremental approach.

- **`-OnlySiteContains`** *(string)*  
  Filters the sites by **Title/URL substring** for targeted runs.  
  Example: `-OnlySiteContains "Finance"` backs up only sites that match “Finance”.

- **`-MaxRetries`** *(int, default: `4`)*  
  Per‑file download retries with **exponential backoff**. Increase in throttled or unstable networks.

---

## How it works (short explanation)

1. Connects to **SharePoint Admin** (`https://<tenant>-admin.sharepoint.com`) via **PnP.PowerShell**.  
2. Enumerates **Teams (GROUP#0)** and optionally **channel sites (TEAMCHANNEL#0)**.  
3. Backs up the **Documents** library (or **all libraries** with `-AllLibraries`).  
4. Performs an **incremental download**: if local **size** and **LastWriteTimeUtc** match the server’s file, the file is skipped.  
5. Shows a live status line: **Downloaded / Remaining / Speed**.  
6. On **403**, attempts to **add `-AdminUPN` as Site Admin** automatically to continue.

**What this does *not* do:**  
- It’s **not** a bi‑directional sync (no local deletes).  
- It does **not** export **version history** or list metadata; only the **latest file version** is downloaded.  
- It does **not** back up Teams chats, messages, tabs, or Planner — only **SharePoint document libraries**.

---

## Troubleshooting

- **403 / Access Denied** → Ensure your user is **Global Admin** and **Site Admin** on the site. Provide `-AdminUPN` so the script can add you as Site Admin automatically.  
- **429 / Throttling** → Increase `-MaxRetries`, run off‑peak, or scope with `-OnlySiteContains`.  
- **Module install blocked** → Pre‑install modules in an elevated shell.  
- **Long paths** → On Windows, the script enables `LongPathsEnabled=1`. Use Group Policy if your org blocks registry edits.

---

## Security Notes

- Uses **Device Login**; no secrets stored in the script.  
- The **ClientId** is stored locally in `_config\clientid.txt` when you choose to save it. Protect this directory appropriately.  
- Logs are written to `_logs` with timestamps — review and secure as needed.

---

## Links / Docs

- Assign Microsoft Entra roles (Global Administrator):  
  https://learn.microsoft.com/en-us/entra/identity/role-based-access-control/manage-roles-portal

- Manage site admins (Site Collection Admin):  
  https://learn.microsoft.com/en-us/sharepoint/manage-site-collection-administrators

- Manage sites (Active sites page):  
  https://learn.microsoft.com/en-us/sharepoint/manage-sites-in-new-admin-center

- Register PnP app for interactive login:  
  https://pnp.github.io/powershell/cmdlets/Register-PnPEntraIDAppForInteractiveLogin.html

---

## License

MIT
