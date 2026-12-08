# Changelog

All notable changes to **QuotaRecon** are tracked here. Format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and versions follow
[Semantic Versioning](https://semver.org/) (`MAJOR.MINOR.PATCH`).

The current version is also printed at the top of every script run and is
available via:

```powershell
./Invoke-QuotaRecon.ps1 -Version
```

---

## [1.9.2] - 2026-12-08

### Fixed

- **Cloud Shell: `Assembly with same name is already loaded` on start-up.**
  Cloud Shell already loads `Az.Accounts` to sign you in. If a different
  version was also installed in your home folder, the script tried to
  load that second copy and failed. It now reuses the copy that's already
  loaded.

---

## [1.9.1] - 2026-11-30

### Fixed

- **Azure Government (and other sovereign clouds) now work.** The script
  always talked to public Azure (`management.azure.com`), so in a
  Government tenant, Cloud Shell refused to sign in with
  `AudienceNotSupported`. It now uses the Azure endpoint of the cloud
  you're signed in to, and prints that cloud at the start of every run
  (e.g. `Azure cloud: AzureUSGovernment`).

### Added

- Cloud Shell guide: steps for updating an existing copy, a note on the
  harmless `ImportExcel Module Cannot Autosize` warning, and Azure
  Government notes. The README has a short "Updating to a new release"
  section.

---

## [1.9.0] - 2026-11-30

### Added

- **Offers to install ImportExcel if it's missing.** If the module isn't
  installed, the script now asks `Install it now ...? [Y/n]` and installs
  it for your user only (no admin needed). Answer `n` and it stops with
  the install command as before. Runs started with `-NonInteractive` skip
  the question and stop with the same message.
- **Azure Cloud Shell guide** — new [docs/CLOUDSHELL.md](docs/CLOUDSHELL.md)
  with step-by-step instructions for running QuotaRecon in Cloud Shell
  (setup, providing inputs, downloading the workbook, timeouts, cleanup).
  Linked from the README.

### Fixed

- The script now builds its internal file paths (the `src/` helpers and
  the default `output/` workbook path) without Windows-style backslashes,
  so it doesn't depend on PowerShell translating them on Linux / Cloud
  Shell.

---

## [1.8.0] - 2026-11-11

### Added

- **`-IncludeSqlQuota` / `-OnlySqlQuota` switches** — the fourth service
  onboarded onto the `-Include<Service>` / `-Only<Service>` pattern,
  covering both Azure SQL Database and Azure SQL Managed Instance. Adds
  three sheets:
  - `SqlQuota` — server count, regional SQL DB/DW vCore quota, and
    Managed Instance vCore quota per hardware series. Free-tier counters
    are left out.
  - `SqlDbCapabilities` — one row per SQL Database edition / hardware
    family / compute model, showing whether it can actually be
    provisioned in that region for that subscription (`None` / `Partial`
    / `Yes`, colour-coded green / amber / red), whether it supports zone
    redundancy, and Azure's restriction message.
  - `SqlMiCapabilities` — the same for Managed Instance editions and
    hardware families.
- Reads the native `Microsoft.Sql` usages and capabilities endpoints
  (Microsoft.Sql isn't available through the Microsoft.Quota provider).
  If SQL Database or Managed Instance isn't offered in a region at all,
  that's noted on the `Errors` sheet rather than failing the run.
- `-OnlySqlQuota` follows the same fast-path contract as the other
  `-Only<Service>` switches and trims the workbook to `SqlQuota`,
  `SqlDbCapabilities`, `SqlMiCapabilities`, `Inputs`, `Errors`.

## [1.7.1] - 2026-10-15

### Fixed

- **Opt-in service sheets (`VMInventory`, `ContainerAppsQuota`,
  `ContainerAppsEnvQuota`, `CognitiveServicesQuota`, `AppServiceQuota`)
  were always being written to the workbook, even when their
  `-Include<Service>` switch was never passed.** `Write-QRWorkbook`'s
  `-OnlySheets` filter only restricts sheets down to an explicit allow-list
  when a `-Only<Service>` switch is active; it never gated whether a
  sheet should exist at all when no `-Only` switch was in play (which is
  the common case). As a result, every run - even a plain VM-quota-only
  run with no opt-in switches - produced a workbook with empty
  `ContainerAppsQuota` / `ContainerAppsEnvQuota` / `CognitiveServicesQuota`
  / `AppServiceQuota` tabs. `Write-QRWorkbook` now takes an explicit
  `-Include<Service>Sheet` switch per opt-in sheet group (mirroring the
  `-IncludeQuotaGroupSheets` gate that `QuotaGroupLimits` /
  `QuotaGroupAllocations` already had correctly), and `Invoke-QuotaRecon.ps1`
  passes the actual "was this requested" value for each
  (`-IncludeVmInventory`, `-IncludeContainerAppsQuota` `-or`
  `-OnlyContainerAppsQuota`, etc). Sheets now only appear when genuinely
  requested, matching the behavior the script's own `.DESCRIPTION` already
  documented.

## [1.7.0] - 2026-10-13

### Added

- **`-IncludeAppServiceQuota` / `-OnlyAppServiceQuota` switches** — the
  third service onboarded onto the `-Include<Service>` / `-Only<Service>`
  pattern. Adds an `AppServiceQuota` sheet with Azure App Service quota
  for every target Sub x Region: one row per App Service plan pricing
  tier (F1, D1, B1, B2, B3, S1, S2, S3, P1v3, etc) with its
  instance-count limit and current usage. Like Container Apps, App
  Service has no native per-region usages endpoint (confirmed live:
  `Microsoft.Web/locations/{region}/usages` returns `405 Method Not
  Allowed`), so quota is read from the generic Microsoft.Quota provider
  under the Microsoft.Web namespace. Unlike Container Apps, App Service
  quota is purely subscription/region scoped with no per-resource
  discovery step, making it the simplest service onboarded so far.
  `-OnlyAppServiceQuota` follows the same fast-path contract as the other
  `-Only<Service>` switches.
- The `$anyOnlyModeActive` / `-OnlySheets` generalization introduced in
  1.5.0/1.6.0 now covers three services with zero per-switch duplication
  in the skip-gates — confirms the pattern scales cleanly.

## [1.6.0] - 2026-10-12

### Added

- **`-IncludeCognitiveServicesQuota` / `-OnlyCognitiveServicesQuota`
  switches** — the second service onboarded onto the `-Include<Service>` /
  `-Only<Service>` pattern. Adds a `CognitiveServicesQuota` sheet with
  Azure Cognitive Services / Azure OpenAI / AI Foundry quota for every
  target Sub x Region: account limits plus every per-model-family quota
  item (provisioned throughput units, global provisioned throughput,
  fine-tuned deployment counts, etc). Reads the native
  `Microsoft.CognitiveServices/locations/{region}/usages` endpoint, which
  is the same row shape `Microsoft.Compute/usages` uses, so it reuses the
  existing `Convert-QRUsageRow` helper directly rather than needing a
  Microsoft.Quota merge like Container Apps. `-OnlyCognitiveServicesQuota`
  follows the same fast-path contract: implies the Include switch, skips
  every unrelated subsystem, and trims the workbook to
  `CognitiveServicesQuota`, `Inputs`, `Errors`.
- Multiple `-Only<Service>` switches can now be combined in one run (e.g.
  `-OnlyContainerAppsQuota -OnlyCognitiveServicesQuota`) — the workbook is
  trimmed to the union of each service's sheets, and everything unrelated
  to any of them is still skipped.

## [1.5.0] - 2026-10-12

### Added

- **`-OnlyContainerAppsQuota` switch** — fast-path mode that implies
  `-IncludeContainerAppsQuota` and skips everything unrelated: SKU
  resolution/prompt, Microsoft.Compute provider checks, the zone map,
  Group Quotas, VM Inventory, and the Summary/Quota/Restrictions
  collection. Only Subscriptions and Regions are needed.
- **Output workbook trimming for `-Only<Service>` switches** —
  `Write-QRWorkbook` now accepts an `-OnlySheets` list; when non-empty,
  every sheet not in that list (other than the always-present
  `Inputs`/`Errors`) is omitted entirely rather than written out empty.
  `-OnlyContainerAppsQuota` uses this to produce a minimal 4-sheet
  workbook: `ContainerAppsQuota`, `ContainerAppsEnvQuota`, `Inputs`,
  `Errors`. This is the template mechanism for future `-Only<Service>`
  switch additions — see `.github/copilot-instructions.md`.

### Changed

- **`QuotaGroupLimits` and `QuotaGroupAllocations` sheets are now omitted
  entirely** from the output workbook when quota groups weren't collected
  (`-IncludeQuotaGroups` / `-QuotaGroupMgIds` not passed), instead of being
  included empty with no header row. No change when those switches are
  used — both sheets are populated as before.

## [1.4.0] - 2026-10-12

### Changed

- **`-IncludeContainerAppsQuota` now collects BOTH Container Apps quota
  sheets** — subscription/region-scoped quota (`ContainerAppsQuota`) and
  per-managed-environment workload-profile core quota
  (`ContainerAppsEnvQuota`: Consumption, General Purpose/D-series, Memory
  Optimized/E-series, GPU cores), discovered via one Azure Resource Graph
  query (same approach as `-IncludeVmInventory`) plus one usages call per
  environment found. This is what actually answers "how many D-series
  cores are available" — that number lives on a specific managed
  environment, not the subscription or region. One switch now covers the
  whole feature instead of splitting it across two opt-ins, since users
  think of "Container Apps quota" as one thing.
- If no managed environments exist for the specified
  subscriptions/regions, that's now noted as a row on the `Errors` sheet
  (not just a console message) so it's visible to anyone who only opens
  the workbook. `ContainerAppsQuota` is still collected regardless; no
  error is raised.

## [1.3.0] - 2026-10-12

### Added

- **`-IncludeContainerAppsQuota` switch** — adds a `ContainerAppsQuota`
  sheet with Azure Container Apps subscription/region-scoped quota
  (Managed Environment Count, Session Pools, Subscription NCA100 GPUs) for
  every target Sub x Region. Reads the Microsoft.Quota provider under the
  Microsoft.App namespace — no new module or CLI dependency. Does **not**
  cover per-managed-environment workload-profile core quota (Consumption,
  General Purpose/D-series, Memory Optimized/E-series, GPU); those require
  enumerating Container Apps environments and are planned for a future
  release.

## [1.2.0] - 2026-10-01

### Added

- **`-IncludeAllSKUs` switch** — enumerates every virtualMachine family
  present in the union of the target regions' `Microsoft.Compute/skus`
  catalogs, so the Summary sheet covers everything Azure offers in those
  regions without needing a manual SKU list. Catalog-enumerated rows show
  `SampleSizeSource = catalog` on the Inputs sheet. When mixed with
  user-supplied SKUs, the user's entries keep their sample size on
  overlapping families.

## [1.1.2] - 2026-10-01

### Fixed

- **Summary zone cells now distinguish "not offered" from "unrestricted".**
  Previously, logical zones that weren't in a SKU's `locationInfo[].zones`
  were shown as `None` (green), implying availability. They now read `N/A`
  (uncoloured). Example: `Standard_DC2s_v3` in `southeastasia` is only
  offered in zone 1 — AZ1 shows `None`, AZ2 and AZ3 now show `N/A`.

## [1.1.1] - 2026-10-01

### Fixed

- **Null-array crash** on the first `(Sub × Region × Family)` iteration
  caused by the v1.1.0 refactor dropping the `$azStatus = @{}` initializer.

### Changed

- **Family-aware probe for the Summary sheet.** For each
  `(Sub × Region × Family)` the script now enumerates every size in the
  family that's offered in that region's catalog, not just the pre-picked
  sample. Added two new Summary columns:
  - `OfferedSizesInRegion` — count of family sizes in the region's catalog
    (`0` means the family isn't offered there at all).
  - `ProbeSampleUsed` — the actual size used for the restriction probe.
    If the pre-picked sample isn't offered in the region, QuotaRecon falls
    back to the smallest sibling that is offered and notes the swap.

## [1.1.0] - 2026-10-01

### Added

- **Script versioning.** `$script:QRVersion` constant printed at the top of
  every run and exposed via a new `-Version` switch.
- **Invalid-input callouts.** Unresolved subscription GUIDs, regions, and
  SKUs/families are listed to the console as a `WARNING` before collection
  begins, in addition to the `Inputs` sheet. Prevents silent typos.

### Changed

- **Group Quotas are now opt-in** via `-IncludeQuotaGroups`
  (or `-QuotaGroupMgIds` which implies opt-in). Previously enabled by
  default. `-SkipQuotaGroups` is retained as a no-op for backward
  compatibility.
- **Summary restriction cells show `N/A`** (uncoloured) instead of `None`
  (green) when the sample size isn't offered in a specific region — so a
  green cell always reflects real catalog data.

## [1.0.0] - 2026-09

### Added

- Initial public release.
- Cross-subscription Azure compute quota, SKU-restriction, and
  availability-zone-mapping audit, output as a single `.xlsx`.
- Modular script layout under `src/` (Auth, Input, Skus, Quota, Zones,
  QuotaGroups, Inventory, Excel).
- Opt-in VM inventory (`-IncludeVmInventory`) via Azure Resource Graph.
- Opt-in diagnostic transcript (`-DiagnosticLog`).
- Templates under `templates/` and read-only reference catalogs under
  `references/`.

[1.7.1]: https://github.com/MS-mikeo/QuotaRecon/releases/tag/v1.7.1
[1.7.0]: https://github.com/MS-mikeo/QuotaRecon/releases/tag/v1.7.0
[1.6.0]: https://github.com/MS-mikeo/QuotaRecon/releases/tag/v1.6.0
[1.5.0]: https://github.com/MS-mikeo/QuotaRecon/releases/tag/v1.5.0
[1.4.0]: https://github.com/MS-mikeo/QuotaRecon/releases/tag/v1.4.0
[1.3.0]: https://github.com/MS-mikeo/QuotaRecon/releases/tag/v1.3.0
[1.2.0]: https://github.com/MS-mikeo/QuotaRecon/releases/tag/v1.2.0
[1.1.2]: https://github.com/MS-mikeo/QuotaRecon/releases/tag/v1.1.2
[1.1.1]: https://github.com/MS-mikeo/QuotaRecon/releases/tag/v1.1.1
[1.1.0]: https://github.com/MS-mikeo/QuotaRecon/releases/tag/v1.1.0
[1.0.0]: https://github.com/MS-mikeo/QuotaRecon/releases/tag/v1.0.0
