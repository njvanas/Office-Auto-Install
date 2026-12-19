# Office Auto Install

**Office-Auto-Install** is a PowerShell automation layer for deploying **Microsoft 365 Apps** using **Microsoft’s supported tools**. The **Office Deployment Tool (`setup.exe`)** is downloaded at install time from **Microsoft’s official Office CDN** (this repo does not ship Microsoft binaries). **All ODT configuration XML** is **built from your choices** in the GUI, console wizard, or deploy parameters—**`M365AppsCore.ps1`** generates retail profiles, custom product mixes, Visio + Project bundles, and uninstall XML. The repo also ships **one-command** bootstrap plus separate **GUI** and **console** installers.

## One command (recommended)

**Graphical installer** — open **PowerShell as Administrator**, paste, Enter:

```powershell
irm "https://njvanas.github.io/Office-Auto-Install/office.ps1" | iex
```

That fetches **`M365AppsCore.ps1`** and the chosen installer script into `%TEMP%`, then starts the installer.

### Modes (`office.ps1`)

Set **`OFFICE_AUTO_INSTALL_MODE`** before `irm ... | iex` (or use defaults):

| Who | Mode | What happens |
|-----|------|----------------|
| **Standard user** | `gui` (default) | WPF installer. |
| **Terminal prompts** | `console` | `Install-Office.ps1`. |
| **IT automation** | `deploy` | Downloads **`Deploy-Microsoft365Apps.ps1`**, then silent ODT install. **Elevated** PowerShell required. |

**Examples:**

```powershell
$env:OFFICE_AUTO_INSTALL_MODE = "gui"
irm "https://njvanas.github.io/Office-Auto-Install/office.ps1" | iex
```

```powershell
$env:OFFICE_AUTO_INSTALL_MODE = "console"
irm "https://njvanas.github.io/Office-Auto-Install/office.ps1" | iex
```

```powershell
$env:OFFICE_AUTO_INSTALL_MODE = "deploy"
$env:OFFICE_AUTO_INSTALL_RETAIL_PROFILE = "EnterpriseVDI"
$env:OFFICE_AUTO_INSTALL_LANGUAGE = "en-us"
irm "https://njvanas.github.io/Office-Auto-Install/office.ps1" | iex
```

**Backward compatibility:** `OFFICE_AUTO_INSTALL_USE_CONSOLE=1` selects **console** if `MODE` is unset.

**Deploy mode — optional environment variables**

| Variable | Purpose |
|----------|---------|
| `OFFICE_AUTO_INSTALL_RETAIL_PROFILE` | `EnterprisePhysical`, `EnterpriseVDI`, `BusinessPhysical`, or `BusinessVDI` (default `EnterprisePhysical`). |
| `OFFICE_AUTO_INSTALL_BUNDLE` | Optional: Visio+Project bundle name (e.g. `O365ProPlusVisioProject-VDI`) instead of retail profile. |
| `OFFICE_AUTO_INSTALL_PRESET` | **Legacy:** old names such as `O365ProPlus-VDI` map to retail profiles; `O365ProPlusVisioProject*` selects a bundle. |
| `OFFICE_AUTO_INSTALL_LANGUAGE` / `OFFICE_AUTO_INSTALL_LANGUAGEID` | e.g. `en-us`. |
| `OFFICE_AUTO_INSTALL_CHANNEL` | e.g. `MonthlyEnterprise`, `Current`. |
| `OFFICE_AUTO_INSTALL_ARCH` | `32` or `64`. |
| `OFFICE_AUTO_INSTALL_UNINSTALL` | `1` removes Microsoft 365 Apps (Click-to-Run). |
| `OFFICE_AUTO_INSTALL_WORKING_DIRECTORY` | Working folder for ODT/setup. |
| `OFFICE_AUTO_INSTALL_SKIP_PREREQ` | `1` skips disk/network checks (testing). |
| `OFFICE_AUTO_INSTALL_SKIP_ADMIN` | `1` skips admin check (testing only). |
| `OFFICE_AUTO_INSTALL_EXCLUDE_APPS` | Comma-separated ODT `ExcludeApp` IDs (e.g. `Teams,OneDrive,Access`) merged into the suite product for retail or bundle deploys. |

**Forks:** `OFFICE_AUTO_INSTALL_REPO`, `OFFICE_AUTO_INSTALL_BRANCH`.

**Raw GitHub** (if Pages is blocked):  
`irm "https://raw.githubusercontent.com/njvanas/Office-Auto-Install/main/office.ps1" | iex`

---

## Offline / cloned repository

Primary languages match **Microsoft 365 Apps** (ODT culture IDs). After dot-sourcing **`M365AppsCore.ps1`**, run `Get-M365AppsSupportedLanguages`.

```text
powershell -NoProfile -ExecutionPolicy Bypass -File ".\Install-Office-GUI-WPF.ps1"
powershell -NoProfile -ExecutionPolicy Bypass -File ".\Install-Office.ps1"
powershell -NoProfile -ExecutionPolicy Bypass -File ".\Deploy-Microsoft365Apps.ps1" -RetailProfile EnterpriseVDI -LanguageId en-us
```

## Automation (direct script use)

```powershell
.\Deploy-Microsoft365Apps.ps1 -RetailProfile EnterpriseVDI -LanguageId en-us
.\Deploy-Microsoft365Apps.ps1 -RetailProfile EnterprisePhysical -Channel MonthlyEnterprise -LanguageId en-us
.\Deploy-Microsoft365Apps.ps1 -RetailProfile EnterprisePhysical -LanguageId en-us -ExcludeApp Teams,OneDrive
.\Deploy-Microsoft365Apps.ps1 -Bundle O365ProPlusVisioProject-VDI -LanguageId en-us
.\Deploy-Microsoft365Apps.ps1 -Uninstall
```

**Parameters:** `-RetailProfile` (default `EnterprisePhysical`), `-Bundle`, `-Uninstall`, `-OfficeClientEdition`, `-Channel`, `-LanguageId`, `-ExcludeApp`, `-WorkingDirectory`, `-SkipPrerequisiteTest`, `-SkipAdministratorCheck`.

**Excluding apps:** The GUI and console installers offer optional exclusions. For automation, pass `-ExcludeApp` (repeatable or comma-separated) or set `OFFICE_AUTO_INSTALL_EXCLUDE_APPS`. IDs are the same as ODT `<ExcludeApp ID="…"/>` (for example `Access`, `Excel`, `Groove`, `Lync`, `OneDrive`, `OneNote`, `Outlook`, `OutlookForWindows`, `PowerPoint`, `Publisher`, `Teams`, `Word`). Merges apply to **suite** products in the generated XML; standalone Visio/Project products in multi-product bundles are left unchanged. See [configuration options](https://learn.microsoft.com/microsoft-365-apps/deploy/office-deployment-tool-configuration-options).

### Multi-product deploy (`-Bundle`) and uninstall

**GUI / console:** The four **retail profiles** build installation XML in memory (enterprise/business × physical/VDI), merging **baseline excludes** with your checkboxes. **Visio** and **Project** are optional add-ons on any profile. **Custom** offers Office 2024 / LTSC / M365 retail or **Visio and/or Project only**. **`Deploy-Microsoft365Apps.ps1`** uses **`-RetailProfile`** for suite XML, **`-Bundle`** for M365 + Visio + Project multi-product scenarios, or **`-Uninstall`** for remove-all XML.

| `-Bundle` value | Scenario |
|-----------------|----------|
| `O365ProPlusVisioProject` / `…-VDI` | M365 Apps + **Visio LTSC 2021** + **Project LTSC 2021** (volume); `-VDI` adds shared licensing |
| `O365ProPlusVisioProject-Retail` / `…-Retail-VDI` | M365 + **VisioProRetail** + **ProjectProRetail** |
| `O365ProPlusVisioProject-2024` / `…-2024-VDI` | M365 + **Visio/Project LTSC 2024** (volume) |

**Visio / Project product IDs:** Microsoft’s ODT uses **`VisioProRetail`** / **`ProjectProRetail`** for subscription-style Click-to-Run, and **`VisioPro2024Volume`** / **`ProjectPro2024Volume`** (or **`*2024Retail`**) for Office LTSC 2024–aligned perpetual licenses. **`VisioPro2021Volume`** / **`ProjectPro2021Volume`** match LTSC 2021 volume. See [supported product IDs](https://learn.microsoft.com/office365/troubleshoot/installation/product-ids-supported-office-deployment-click-to-run) and the [configuration options](https://learn.microsoft.com/microsoft-365-apps/deploy/office-deployment-tool-configuration-options) Product element.

Standard retail profiles include a baseline **`OutlookForWindows`** exclude on physical machines and additional VDI excludes (Teams, OneDrive, etc.); your **ExcludeApp** choices are merged into the generated XML before setup runs.

### Shared engine (`M365AppsCore.ps1`)

Dot-sourced by the installers (not run directly). Provides `Save-M365AppsOfficeDeploymentTool` (official CDN), `Start-M365AppsSetup`, `Get-M365AppsSupportedLanguages`, and configuration helpers.

### Official Microsoft references

| Topic | Link |
|-------|------|
| Office Deployment Tool (download) | https://www.microsoft.com/download/details.aspx?id=49117 |
| ODT overview | https://learn.microsoft.com/microsoft-365-apps/deploy/overview-office-deployment-tool |
| **ODT configuration options** (valid XML elements, attributes, `Channel` values, examples) | https://learn.microsoft.com/microsoft-365-apps/deploy/office-deployment-tool-configuration-options |
| Win32 app packaging for Intune (optional) | https://github.com/microsoft/Microsoft-Win32-Content-Prep-Tool |
| Microsoft license terms | https://www.microsoft.com/licensing/terms |

## Files

| Path | Role |
|------|------|
| `office.ps1` | Bootstrap (`irm \| iex`): downloads core + installer script. |
| `M365AppsCore.ps1` | Shared engine (languages + ODT helpers); dot-sourced by other scripts. |
| `Install-Office-GUI-WPF.ps1` | Graphical installer (Windows PowerShell 5.1). |
| `Install-Office.ps1` | Console wizard. |
| `Deploy-Microsoft365Apps.ps1` | Silent / automation entry. |
| `configs\` | Optional empty folder (e.g. for your own XML); not required for built-in flows. |
| `NOTICES.md` | License notices. |

## Requirements

- Valid **Microsoft 365 / Office license** for what you install.  
- **Administrator** rights to install or remove Office.  
- Network access to **Microsoft** endpoints for ODT and Office content.

## Language compatibility (built-in rules)

Deployments that include **Visio and/or Project** (volume) cannot use **en-gb**, **fr-ca**, or **es-mx** as the **primary** language in the same install — this matches Microsoft’s documented limitation for those apps. The GUI language list is **filtered** for Visio/Project profiles; `Assert-M365AppsLanguageCompatibleWithDeployment` in **`M365AppsCore.ps1`** blocks invalid combos in the GUI, console wizard, and deploy script.

## Troubleshooting: “language is not available”

1. **Blocked by this project** — Incompatible Visio/Project + language pairs fail early with a clear error (see above).

2. **Unknown / free-form culture** — **Unknown Office language** means the string was not recognized. Use a culture such as `en-us`, or pick from the GUI. Valid-looking `xx-yy` tags not yet in the catalog may pass through with a warning, then **Assert** still applies for Visio/Project.

3. **Microsoft setup (`setup.exe`)** — Other “language not available” messages come from **Microsoft’s CDN** for your **product/channel** combo. See [Overview of deploying languages for Microsoft 365 Apps](https://learn.microsoft.com/deployoffice/overview-deploying-languages-microsoft-365-apps).

## Branches and testing before release

| Branch | Role | Who runs it |
|--------|------|-------------|
| `dev`  | QA. All changes land here first through a pull request. | Test machines only |
| `main` | Production. GitHub Pages and the one-liner serve from here. | Everyone |

1. Branch from `dev`, open a pull request into `dev`. CI (`.github/workflows/ci.yml`) parses every script, runs PSScriptAnalyzer and checks the ODT signature verification against the real Microsoft download.
2. After merging into `dev`, test on a disposable Hyper-V VM (restore a checkpoint afterwards) **as Administrator**, pointing the bootstrap at `dev`. Windows Sandbox is only good for a smoke test: the Software Protection service (`sppsvc`) cannot start there, so Office files install but setup.exe always ends with exit code 17002 at the licensing step.
   ```powershell
   $env:OFFICE_AUTO_INSTALL_BRANCH = "dev"
   irm "https://raw.githubusercontent.com/njvanas/Office-Auto-Install/dev/office.ps1" | iex
   ```
   Minimum test pass: GUI install, `console` mode install, `deploy` mode with `EnterpriseVDI`, and `-Uninstall`. Check Word opens and activation state is what you expect.
3. When QA passes, open a pull request from `dev` into `main`. Merging it publishes to Pages.
4. Optionally tag the merge commit on `main` (`v1.2.3`) to cut a release with `SHA256SUMS`.

Never push straight to `main`: protect it in **Settings > Rules > Rulesets** with "Require a pull request" and "Require status checks: CI".

## Safety

Uses **Microsoft’s** supported installation mechanisms only. **No** licensing bypass. **Use at your own risk.**

The Office Deployment Tool (`setup.exe`) is checked before it runs: it must carry a valid Authenticode signature from Microsoft Corporation, otherwise it is deleted and the install stops. Each tagged release publishes `SHA256SUMS` for its scripts and packages.

## License

[MIT License](./LICENSE)
