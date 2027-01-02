<#
.SYNOPSIS
    Builds DepGraphFixture.xlsm: a large 130-module, 528-edge, 5-cycle workbook for exercising
    the Module Dependency Graph at real-world enterprise scale.

.DESCRIPTION
    Small fixtures with 5-10 modules never reveal the layout, zoom, dense-edge, or neighborhood
    filtering problems that appear in large VBA projects with 100+ modules. This generator creates
    a compiling macro workbook with the classic three-tier enterprise topology:

      Tier 0 (70 modules)   Entry points / form controllers calling mid-tier services and shared
                            utilities (420 outbound cross-module calls).
      Tier 1 (30 modules)   Mid-tier services calling shared utilities (98 outbound calls) plus
                            5 mutual circular dependency pairs (10 cycle edges, guarded by a
                            depth counter so procedures remain safe and compilable).
      Tier 2 (22 modules)   Shared utility leaf modules (including high-fan-in hubs such as
                            U_CommonSub).
      Isolated (8 modules)  Standalone modules with no cross-module calls (plus Sheet1 and
                            ThisWorkbook) so the Hide isolated toggle has realistic data.

    Total: 122 connected modules, 528 cross-module dependencies, 5 circular dependency groups,
    plus isolated modules. Every module declares Option Explicit and compiles cleanly in VBA.

    Deliberately NOT part of the fast gate: creating 130 components through the add-in takes
    roughly half a minute. Run this script once before running live dependency graph checks.

.EXAMPLE
    tools\New-DepGraphFixture.ps1
    tools\New-DepGraphFixture.ps1 -Quiet
#>
[CmdletBinding()]
param(
    [string] $Path,
    [switch] $Quiet
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot

if (-not $Path) {
    $Path = Join-Path $repoRoot 'artifacts\fixtures\DepGraphFixture.xlsm'
}

if (-not [System.IO.Path]::IsPathRooted($Path)) {
    $Path = Join-Path $repoRoot $Path
}

$StandardModule = 1

$tier0Names = @(
    'MainCustOrder', 'MainOutSource', 'MainSalaryMgt', 'MainStorageSearch', 'MainReconcile',
    'SubBatchLoad', 'SubEditPartOwn', 'SubEditPartPur', 'SubAutoSchedule', 'SubEditDrillPur',
    'SubEditDrillScr', 'SubEditExpItem', 'SubEditFood', 'SubEditPartReq', 'SubEditBuffer',
    'SubHouseFund', 'SubManualSchedA', 'SubManualSchedB', 'SubSetPerm', 'SubEditDispatch',
    'SubEditPartInfo', 'SubMapping', 'SubSocialInfo', 'MainConfig', 'MainDashboard',
    'SubBasicInfo', 'SubAuditTrail', 'SubVendorList', 'SubOrderExport', 'SubOrderImport',
    'SubInvoiceGen', 'SubInvoiceMail', 'SubStockCheck', 'SubStockAlert', 'SubShipTrack',
    'SubReturnFlow', 'SubQualityLog', 'SubDefectForm', 'SubShiftPlan', 'SubOvertimeCalc',
    'SubLeaveForm', 'SubBonusCalc', 'SubTaxReport', 'SubCostCenter', 'SubBudgetPlan',
    'SubAssetReg', 'SubAssetDeprec', 'SubMaintLog', 'SubSupplierEval', 'SubQuoteCompare',
    'SubContractView', 'SubContractEdit', 'SubPriceMatrix', 'SubDiscountRule', 'SubPromoBatch',
    'SubClientPortal', 'SubCRMNote', 'SubLeadTrack', 'SubSalesTarget', 'SubRegionMap',
    'SubWarehouseA', 'SubWarehouseB', 'SubDockSched', 'SubFleetLog', 'SubFuelReport',
    'SubSafetyAudit', 'SubEnvMonitor', 'SubEnergyLog', 'SubBackupTool', 'SubArchiveTool'
)

$tier1Names = @(
    'MainBasicInfo', 'MainPurchase', 'MainAttendance', 'MainDrill', 'MainDispatchCar',
    'MainFoodRegist', 'MainProduction', 'C_Sub_Outbound', 'M_Event_Schedule', 'C_Sub_Pickup_Ctrl',
    'C_Sub_Storage_Ctrl', 'C_SystemLogin', 'M_AutoSchedule', 'C_DimVariant', 'C_Sub_Outsource',
    'U_System', 'C_PersonSet', 'C_SetChineseCap', 'M_SendWinMsg', 'MouseOverControl',
    'CLS_C_ButtonEvent', 'CLS_C_DropDown', 'CLS_C_FrameEvent', 'U_GetBtnPerm', 'M_ApprovalFlow',
    'M_BatchRunner', 'M_CacheManager', 'M_NotifyQueue', 'M_ReportEngine', 'M_SyncWorker'
)

$tier2Names = @(
    'U_CommonSub', 'U_CtrlEvents', 'U_DBControl', 'C_ListViewInit', 'U_String',
    'U_BasicInfo', 'U_DBConfig', 'U_Logger', 'C_MainWindowCfg', 'U_DateUtil',
    'U_FilesUtil', 'C_CommonExcel', 'M_EnableMinMax', 'U_Validation', 'M_DataLoadSql',
    'M_MouseScroll', 'C_MaximizeInit', 'M_UpdateStock', 'U_Number', 'C_GlobalInit',
    'U_Worksheet', 'U_DateTrans'
)

$isolatedNames = @(
    'IsoArchiveNote', 'IsoAuditTemplate', 'IsoBackupStub', 'IsoExportDraft',
    'IsoImportDraft', 'IsoLegacyStub', 'IsoMigrationNote', 'IsoReportStub'
)

# Build deterministic outbound adjacency map matching 528 unique cross-module edges + 5 cycles.
$targets = @{}
foreach ($name in @($tier0Names + $tier1Names + $tier2Names + $isolatedNames)) {
    $targets[$name] = New-Object System.Collections.Generic.List[string]
}

function Add-DepEdge {
    param([string] $From, [string] $To)
    if ($From -eq $To) { return }
    $list = $targets[$From]
    if (-not $list.Contains($To)) {
        [void]$list.Add($To)
    }
}

# 5 mutual circular dependency pairs inside Tier 1 (10 cycle edges).
for ($c = 0; $c -lt 5; $c++) {
    $a = $tier1Names[$c * 2]
    $b = $tier1Names[$c * 2 + 1]
    Add-DepEdge -From $a -To $b
    Add-DepEdge -From $b -To $a
}

# Tier 0 -> Tier 1 (4 each) and Tier 0 -> Tier 2 (2 each) = 420 edges.
for ($i = 0; $i -lt $tier0Names.Count; $i++) {
    $from = $tier0Names[$i]
    for ($k = 0; $k -lt 4; $k++) {
        Add-DepEdge -From $from -To $tier1Names[($i * 3 + $k * 7) % $tier1Names.Count]
    }
    for ($k = 0; $k -lt 2; $k++) {
        Add-DepEdge -From $from -To $tier2Names[($i * 5 + $k * 3) % $tier2Names.Count]
    }
}

# Tier 1 -> Tier 2 (3 each + 8 extra) = 98 edges (528 total cross-module edges).
for ($i = 0; $i -lt $tier1Names.Count; $i++) {
    $from = $tier1Names[$i]
    for ($k = 0; $k -lt 3; $k++) {
        Add-DepEdge -From $from -To $tier2Names[($i * 2 + $k * 5) % $tier2Names.Count]
    }
}
for ($i = 0; $i -lt 8; $i++) {
    Add-DepEdge -From $tier1Names[$i] -To $tier2Names[($i * 3 + 11) % $tier2Names.Count]
}

function New-DepModuleCode {
    param(
        [string] $Name,
        [int] $Seed,
        [System.Collections.Generic.List[string]] $Callees
    )

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('Option Explicit')
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine("Public Function Run_$Name(ByVal depth As Long) As Long")
    [void]$sb.AppendLine('    Dim acc As Long')
    [void]$sb.AppendLine("    acc = depth + $Seed")
    if ($Callees.Count -gt 0) {
        [void]$sb.AppendLine('    If depth > 0 Then')
        foreach ($callee in $Callees) {
            [void]$sb.AppendLine("        acc = acc + $callee.Run_$callee(depth - 1)")
        }
        [void]$sb.AppendLine('    End If')
    }
    [void]$sb.AppendLine("    Run_$Name = acc")
    [void]$sb.AppendLine('End Function')
    return $sb.ToString().TrimEnd() + "`r`n"
}

$modules = [ordered]@{}
$seedIndex = 1
foreach ($name in @($tier2Names + $tier1Names + $tier0Names + $isolatedNames)) {
    $modules[$name] = @{
        Kind = $StandardModule
        Code = (New-DepModuleCode -Name $name -Seed $seedIndex -Callees $targets[$name])
    }
    $seedIndex++
}

$sheetCode = @'
Option Explicit

' Empty on purpose. DepGraphFixture exercises large-scale cross-module call graphs.
'@

# ---------------------------------------------------------------- building it

. (Join-Path $PSScriptRoot 'FixtureDriver.ps1')
Invoke-FixtureBuild -Path $Path -Modules $modules -SheetCode $sheetCode -OpenAtEnd 'MainPurchase'

if ($Quiet) {
    if ($env:XLIDE_PID) { Stop-Process -Id ([int] $env:XLIDE_PID) -Force -ErrorAction SilentlyContinue }
}
else {
    Write-Host ''
    Write-Host "Fixture written to $Path"
    Write-Host ''
    Write-Host '  122 connected modules (70 Tier-0, 30 Tier-1, 22 Tier-2), 528 cross-module'
    Write-Host '  dependencies, 5 circular dependency groups, plus 8 isolated modules.'
    Write-Host ''
}
