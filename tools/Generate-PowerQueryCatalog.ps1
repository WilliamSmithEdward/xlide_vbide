<#
.SYNOPSIS
    Generates ui/editor/src/powerquery/mCatalogData.ts from the factual API surface
    of Excel's installed Microsoft Power Query engine (symbol names, parameter
    names/types/optionality, return types, enum bindings, and constant values).
    No proprietary documentation prose is copied.
#>
[CmdletBinding()]
param(
    [string] $PowerQueryBin = 'C:\Program Files\Microsoft Office\root\Office16\ADDINS\Microsoft Power Query for Excel Integrated\bin',
    [string] $OutPath = ''
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if (-not $OutPath) {
    $OutPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'ui\editor\src\powerquery\mCatalogData.ts'
}

$engineDll = Join-Path $PowerQueryBin 'Microsoft.MashupEngine.dll'
if (-not (Test-Path $engineDll)) {
    throw "Microsoft.MashupEngine.dll not found at $engineDll."
}

$loaded = @{}
[AppDomain]::CurrentDomain.add_AssemblyResolve({
    param($s, $e)
    $base = ($e.Name -split ',')[0]
    if ($base.EndsWith('.resources') -or $loaded.ContainsKey($base)) { return $null }
    $loaded[$base] = $true
    $p = Join-Path $PowerQueryBin ($base + '.dll')
    if (Test-Path $p) { return [System.Reflection.Assembly]::LoadFrom($p) }
    return $null
})

$asm = [System.Reflection.Assembly]::LoadFrom($engineDll)
$envObj = [Activator]::CreateInstance($asm.GetType('Microsoft.Mashup.Engine.Host.EngineHost+EmptyHostEnvironment'), $true)
$modulesType = $asm.GetType('Microsoft.Mashup.Engine1.Library.Modules')
$rec = $modulesType.GetMethod('GetLibrary', [System.Reflection.BindingFlags]'Public,NonPublic,Static').Invoke($null, @($envObj, $null))

function Format-MType([object] $typeVal) {
    if ($null -eq $typeVal) { return 'any' }
    $kind = [string]$typeVal.TypeKind
    $name = switch ($kind) {
        'Any' { 'any' }
        'AnyNonNull' { 'anynonnull' }
        'None' { 'none' }
        'Null' { 'null' }
        'Logical' { 'logical' }
        'Number' { 'number' }
        'Time' { 'time' }
        'Date' { 'date' }
        'DateTime' { 'datetime' }
        'DateTimeZone' { 'datetimezone' }
        'Duration' { 'duration' }
        'Text' { 'text' }
        'Binary' { 'binary' }
        'Type' { 'type' }
        'List' { 'list' }
        'Record' { 'record' }
        'Table' { 'table' }
        'Function' { 'function' }
        'Action' { 'action' }
        default { $kind.ToLowerInvariant() }
    }
    if ($typeVal.IsNullable -and $name -ne 'any' -and $name -ne 'null' -and $name -ne 'none') {
        return "nullable $name"
    }
    return $name
}

function Get-MetaString([object] $meta, [string] $key) {
    if ($null -eq $meta) { return '' }
    try {
        if ($meta.Keys -contains $key) {
            $item = $meta[$key]
            if ($null -ne $item -and $item.IsText) {
                return [string]$item.Value
            }
        }
    } catch { }
    return ''
}

$allKeys = @($rec.Keys | Sort-Object)

# Identify enum namespaces (e.g. JoinKind has JoinKind.Type plus numeric members JoinKind.*).
$typeNamespaces = @{}
foreach ($k in $allKeys) {
    if ($k.EndsWith('.Type')) {
        $ns = $k.Substring(0, $k.Length - 5)
        $typeNamespaces[$ns] = $true
    }
}

$enumMemberCount = @{}
foreach ($k in $allKeys) {
    $dot = $k.IndexOf('.')
    if ($dot -gt 0 -and -not $k.EndsWith('.Type')) {
        $ns = $k.Substring(0, $dot)
        $v = $rec[$k]
        if ($typeNamespaces.ContainsKey($ns) -and $null -ne $v -and -not $v.Type.IsFunctionType -and -not $v.IsType) {
            $enumMemberCount[$ns] = 1 + [int]$enumMemberCount[$ns]
        }
    }
}

$functions = New-Object System.Collections.Generic.List[object]
$constants = New-Object System.Collections.Generic.List[object]

foreach ($k in $allKeys) {
    $v = $rec[$k]
    if ($null -eq $v) { continue }
    $vt = $v.Type
    if ($vt.IsFunctionType) {
        $cat = Get-MetaString $vt.MetaValue 'Documentation.Category'
        $ret = Format-MType $vt.ReturnType
        $minArgs = [int]$vt.Min
        $params = New-Object System.Collections.Generic.List[object]
        $idx = 0
        if ($null -ne $vt.Parameters) {
            foreach ($pk in $vt.Parameters.Keys) {
                $pt = $vt.Parameters[$pk]
                $isOpt = $idx -ge $minArgs
                $isNullable = [bool]$pt.IsNullable
                $baseType = Format-MType $pt
                if ($baseType.StartsWith('nullable ')) {
                    $baseType = $baseType.Substring(9)
                }
                $flags = 0
                if ($isOpt) { $flags = $flags -bor 1 }
                if ($isNullable) { $flags = $flags -bor 2 }

                $enumNs = ''
                $docName = Get-MetaString $pt.MetaValue 'Documentation.Name'
                if ($docName.EndsWith('.Type')) {
                    $cand = $docName.Substring(0, $docName.Length - 5)
                    if ($enumMemberCount.ContainsKey($cand)) {
                        $enumNs = $cand
                    }
                }
                if ($enumNs) {
                    $params.Add(@($pk, $baseType, $flags, $enumNs))
                } else {
                    $params.Add(@($pk, $baseType, $flags))
                }
                $idx++
            }
        }
        $functions.Add(@($k, $cat, $ret, $minArgs, $params.ToArray()))
    } elseif ($v.IsType) {
        $underlying = Format-MType $v
        $constants.Add(@($k, 'type', "type $underlying", 'type'))
    } else {
        $dot = $k.IndexOf('.')
        $ns = if ($dot -gt 0) { $k.Substring(0, $dot) } else { '' }
        $kind = if ($ns -and $enumMemberCount.ContainsKey($ns)) { 'enum' } else { 'const' }
        $valStr = ''
        if ($v.IsNumber) { $valStr = [string]$v.Value }
        elseif ($v.IsText) { $valStr = '"' + ([string]$v.Value).Replace('"', '""') + '"' }
        elseif ($v.IsLogical) { $valStr = ([string]$v.Value).ToLowerInvariant() }
        elseif ($v.IsNull) { $valStr = 'null' }
        else { $valStr = Format-MType $vt }
        $typeName = if ($kind -eq 'enum') { "$ns.Type" } else { Format-MType $vt }
        $constants.Add(@($k, $kind, $valStr, $typeName))
    }
}

$fnJson = ConvertTo-Json -InputObject $functions.ToArray() -Depth 8 -Compress
$constJson = ConvertTo-Json -InputObject $constants.ToArray() -Depth 6 -Compress

$header = @'
// Generated by tools/Generate-PowerQueryCatalog.ps1 from Excel's Power Query M runtime surface.
// Contains only factual API signatures (names, parameter names/types/optionality, return types,
// enum bindings, and constant values).

export type RawMParam = readonly [
  name: string,
  type: string,
  /** Bitmask: 1 = optional, 2 = nullable */
  flags: number,
  enumNamespace?: string,
];

export type RawMFunction = readonly [
  name: string,
  category: string,
  returnType: string,
  minArgs: number,
  params: readonly RawMParam[],
];

export type RawMConstant = readonly [
  name: string,
  kind: "enum" | "type" | "const",
  value: string,
  typeName: string,
];

'@

$content = $header +
    "export const RAW_M_FUNCTIONS: readonly RawMFunction[] = " + $fnJson + ";`n`n" +
    "export const RAW_M_CONSTANTS: readonly RawMConstant[] = " + $constJson + ";`n"

$outDir = Split-Path -Parent $OutPath
if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir -Force | Out-Null }
[System.IO.File]::WriteAllText($OutPath, $content, (New-Object System.Text.UTF8Encoding $false))

Write-Host "Generated $OutPath ($($functions.Count) functions, $($constants.Count) types/enums/constants, $([Math]::Round($content.Length / 1KB, 1)) KB)"
