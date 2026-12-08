# Running QuotaRecon in Azure Cloud Shell

[Azure Cloud Shell](https://learn.microsoft.com/azure/cloud-shell/overview)
is the quickest way to run QuotaRecon. There's nothing to install on your
PC, you're already signed in to Azure, and `Az.Accounts` and `git` are
already there (don't install `Az.Accounts` yourself in Cloud Shell). The
one module Cloud Shell doesn't have, `ImportExcel`, the
script offers to install for you the first time you run it.

← Back to the main [README](../README.md)

<!--
  SCREENSHOT SLOTS: each one below is an HTML comment, so it won't show
  until you add the image. Save the PNG under graphics/ using the file
  name shown, then delete the comment markers around that image line.
-->

---

## 1. Open Cloud Shell in PowerShell mode

1. Go to <https://shell.azure.com>, or click the **Cloud Shell** icon
   (`>_`) in the Azure portal toolbar.
2. If the shell opens in **Bash**, click **Switch to PowerShell** on the
   toolbar.
3. The first time, Cloud Shell asks about storage:
   - **Mount storage account**: your home folder (`~`) is kept between
     sessions. The `ImportExcel` install, the cloned repo, your input CSVs,
     and the output workbooks are all still there next time. **Recommended.**
   - **No storage account (ephemeral)**: everything is deleted when you
     close the window. That's fine for a one-off run, but you have to
     clone the repo (step 2) and answer the ImportExcel install question
     every time, and download the workbook before you close the tab.

<!-- ![Cloud Shell toolbar: Switch to PowerShell, Manage files, Editor](../graphics/cloudshell-toolbar-01.png) -->

## 2. One-time setup

```powershell
# Get the script into your home folder.
cd ~
git clone https://github.com/MS-mikeo/QuotaRecon.git
cd ~/QuotaRecon
```

> **Seeing `fatal: destination path 'QuotaRecon' already exists`?** You
> already have a copy from an earlier session. You don't need to clone
> again. Follow [Updating QuotaRecon](#updating-quotarecon) instead.

Check that it works:

```powershell
./Invoke-QuotaRecon.ps1 -Version
```

The first time you do a real run (step 4), the script notices that
`ImportExcel` is missing and asks:

```
[QuotaRecon] The ImportExcel module (used to write the .xlsx workbook) isn't installed.
Install it now from the PowerShell Gallery, for your user only? [Y/n]:
```

Press **Enter** (or type `Y`). It installs and the run carries on. With
mounted storage you only see this once.

<!-- ![ImportExcel install prompt on first run](../graphics/cloudshell-importexcel-prompt-01.png) -->

If you'd rather install it yourself up front, run
`Install-Module ImportExcel -Scope CurrentUser -Force`.

## 3. Provide your inputs

Pick whichever option is easiest for you.

### Option A: Pass values inline (no files to edit)

**Your own SKU list** (one or more subscriptions, regions, and SKUs):

```powershell
./Invoke-QuotaRecon.ps1 `
    -SubscriptionIds '11111111-1111-1111-1111-111111111111','22222222-2222-2222-2222-222222222222' `
    -Regions         'eastus2','westus3' `
    -Skus            'Ddsv6','Ddsv5','Standard_E8ds_v5'
```

**Every VM family in one region** (one subscription, one region, no SKU
list needed):

```powershell
./Invoke-QuotaRecon.ps1 `
    -SubscriptionIds '11111111-1111-1111-1111-111111111111' `
    -Regions         'eastus2' `
    -IncludeAllSKUs
```

`-IncludeAllSKUs` checks every VM family Azure offers in that region, so
you don't need `-Skus`. Keeping it to one subscription and one region
makes it quick and keeps the workbook easy to read.

If you leave out the subscriptions, regions, and SKUs, the script prompts
you for each one.

### Option B: Upload CSVs from your PC

Use **Manage files → Upload** on the Cloud Shell toolbar, or drag the
files into the Cloud Shell window. The file formats are described under
[Input formats](../README.md#input-formats) in the README. Uploaded files
go to your home folder (`~`), so give the full path when you run the
script:

```powershell
./Invoke-QuotaRecon.ps1 `
    -SubscriptionsCsv ~/subscriptions.local.csv `
    -RegionsCsv       ~/regions.csv `
    -SkusCsv          ~/skus.csv
```

<!-- ![Manage files menu with Upload highlighted](../graphics/cloudshell-upload-01.png) -->

> **File names are case-sensitive in Cloud Shell.** `Regions.csv` and
> `regions.csv` are two different files. Always use `/`, not `\`, in
> paths.

## 4. Run it

Run the command from the option you picked in step 3, from the
`~/QuotaRecon` folder. For example, with uploaded CSVs:

```powershell
cd ~/QuotaRecon
./Invoke-QuotaRecon.ps1 `
    -SubscriptionsCsv ~/subscriptions.local.csv `
    -RegionsCsv       ~/regions.csv `
    -SkusCsv          ~/skus.csv
```

Every switch from the README works the same way here, for example
`-IncludeVmInventory`, `-IncludeSqlQuota`, or `-OnlyContainerAppsQuota`.

## 5. Download the workbook to your PC

The last lines of the run print the full path, for example:

```
  Output             : /home/<you>/QuotaRecon/output/QuotaRecon-20261130-154512Z.xlsx
```

<!-- ![End of a run showing the Output path line](../graphics/cloudshell-output-path-01.png) -->

To download it:

1. On the Cloud Shell toolbar, click **Manage files → Download**.

   <!-- ![Manage files menu with Download highlighted](../graphics/cloudshell-download-01.png) -->

2. Paste the full path from the `Output` line and click **Download**.
   The path is case-sensitive.

   <!-- ![Download dialog with the workbook path filled in](../graphics/cloudshell-download-02.png) -->

3. Your browser saves the `.xlsx` to your normal **Downloads** folder.
   Open it in Excel from there.

   <!-- ![Browser download bar or Downloads folder showing the workbook](../graphics/cloudshell-download-03.png) -->

The Download dialog only takes one file at a time. To list the workbooks
you've created so far and copy their full paths:

```powershell
Get-ChildItem ~/QuotaRecon/output/*.xlsx | Select-Object FullName, LastWriteTime
```

If you mounted storage, `~/clouddrive` is your Azure file share. Copy a
workbook there if you want to get it later from the portal
(**Manage files → Open file share**) or Storage Explorer:

```powershell
Copy-Item ~/QuotaRecon/output/QuotaRecon-*.xlsx ~/clouddrive/
```

## Updating QuotaRecon

If you cloned QuotaRecon in an earlier session (mounted storage keeps
it), get the latest version with:

```powershell
cd ~/QuotaRecon
git pull
./Invoke-QuotaRecon.ps1 -Version
```

The version number should match the top entry in the
[CHANGELOG](../CHANGELOG.md). Your uploaded CSVs in `~` and your
workbooks in `output/` aren't touched.

**If `git pull` fails** (usually because a file in the folder was changed
locally), set the old copy aside and start fresh. Nothing is deleted:

```powershell
cd ~
Rename-Item ~/QuotaRecon QuotaRecon-old
git clone https://github.com/MS-mikeo/QuotaRecon.git
```

Your old workbooks are still in `~/QuotaRecon-old/output/`. When you
don't need them anymore, remove the old copy with
`Remove-Item ~/QuotaRecon-old -Recurse -Force`.

> `rmdir` won't work here because it only removes empty folders. Use
> `Rename-Item` (above) or `Remove-Item -Recurse -Force`.

## Things to know

- **20-minute idle timeout.** Cloud Shell ends sessions after 20 minutes
  without keyboard activity, even if a command is still running. Most runs
  finish well within that time. For very large runs (many subscriptions ×
  regions × SKUs, or `-IncludeAllSKUs`), split them into smaller batches,
  use an `-Only…` switch, or run QuotaRecon on your own PC.
- **Ephemeral sessions lose everything** when you close the tab:
  `ImportExcel`, the repo, and your workbooks. Download the workbook first.
- **`WARNING: ImportExcel Module Cannot Autosize`.** You'll see this in
  Cloud Shell because it runs on Linux. It's harmless: the workbook is
  still complete, you'll just need to widen the columns in Excel. Ignore
  the `apt-get` command the warning suggests, because Cloud Shell doesn't
  allow installing system packages.
- **Azure Government works the same way.** Open Cloud Shell from the
  Government portal (<https://portal.azure.us>). The script detects the
  cloud automatically and prints it near the top of the run, e.g.
  `Azure cloud: AzureUSGovernment`. Use Government region names such as
  `usgovvirginia` or `usgovarizona`.
- **`-DiagnosticLog`** writes a `.log` next to the workbook. It contains
  subscription GUIDs, so redact it before you share it, and delete it when
  you're done.
- **Clean up** old output when you're finished:

  ```powershell
  Remove-Item ~/QuotaRecon/output/* -Force
  ```

## Troubleshooting

| Message | Fix |
|---|---|
| `The ImportExcel module is required` | You answered `n` to the install question. Re-run and press **Enter**, or run `Install-Module ImportExcel -Scope CurrentUser -Force`. |
| `Could not install ImportExcel: ...` | The PowerShell Gallery couldn't be reached. Wait a minute and try again, or run the `Install-Module` command shown in the message. |
| `No Az context. Run Connect-AzAccount ...` | Your Cloud Shell sign-in expired. Click **Restart** on the Cloud Shell toolbar and run the script again. |
| `Cannot find path ...csv` | Check the case of the file name and use `/` in paths. Run `Get-ChildItem` to see the exact name. |
| Download fails or says file not found | The path is case-sensitive and must be the full path. Copy it from the `Output` line or from `Get-ChildItem` (above). |
| Subscription shows `(inaccessible: ...)` | Your account doesn't have `Reader` on that subscription, or the subscription is in a different tenant. Check the subscription ID or ask for access. |
| Session closed during a long run | That's the idle timeout. Re-run with fewer subscriptions/regions, or run on your PC. |
| `AudienceNotSupported ... https://management.azure.com/` (Azure Government) | You're on a version older than 1.9.1. Update (see [Updating QuotaRecon](#updating-quotarecon)) and run again. |
| `Could not load file or assembly 'Microsoft.Azure.PowerShell.AssemblyLoading' ... Assembly with same name is already loaded` | You're on a version older than 1.9.2. Update (see [Updating QuotaRecon](#updating-quotarecon)) and run again. |
