param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string[]]$InputPath,

    [ValidateSet("check", "fix")]
    [string]$Command = "fix",

    [string]$OutputRoot,

    [switch]$RenderPdf,
    [switch]$NoBuild,
    [switch]$NoBackup
)

$ErrorActionPreference = "Stop"

$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$repoRoot = Split-Path -Parent (Split-Path -Parent $scriptRoot)

if ([string]::IsNullOrWhiteSpace($OutputRoot)) {
    $stamp = Get-Date -Format "yyyyMMdd-HHmmss"
    $OutputRoot = Join-Path $repoRoot "private\documents\test-runs\$stamp-$Command"
}

if (-not $NoBuild) {
    & (Join-Path $scriptRoot "build.ps1")
}

$tool = Join-Path $repoRoot "dist\FormulaTool\formula-tool.exe"
if (-not (Test-Path -LiteralPath $tool)) {
    throw "Tool executable not found: $tool"
}

New-Item -ItemType Directory -Force -Path $OutputRoot | Out-Null
$summary = New-Object System.Collections.Generic.List[object]
$inputDocuments = @(
    foreach ($item in $InputPath) {
        foreach ($part in ($item -split ",")) {
            $trimmed = $part.Trim()
            if (-not [string]::IsNullOrWhiteSpace($trimmed)) {
                $trimmed
            }
        }
    }
)

foreach ($path in $inputDocuments) {
    $resolved = Resolve-Path -LiteralPath $path
    $docPath = $resolved.Path
    $stem = [IO.Path]::GetFileNameWithoutExtension($docPath)
    $outDir = Join-Path $OutputRoot $stem
    New-Item -ItemType Directory -Force -Path $outDir | Out-Null

    $report = Join-Path $outDir "$Command.md"
    $log = Join-Path $outDir "$Command.json"
    $workDir = Join-Path $outDir "work"

    $args = @(
        $Command,
        $docPath,
        "--report", $report,
        "--log", $log,
        "--work-dir", $workDir
    )

    if ($Command -eq "fix") {
        $output = Join-Path $outDir "$stem`_fixed.docx"
        $args += @("--out", $output)
    }
    if ($RenderPdf) {
        $args += "--render-pdf"
    }
    if ($NoBackup) {
        $args += "--no-backup"
    }

    Write-Host "=== $Command $docPath ==="
    & $tool @args
    $exitCode = $LASTEXITCODE

    $jsonText = Get-Content -Raw -LiteralPath $log
    function Read-JsonString([string]$Name) {
        $pattern = '"' + [regex]::Escape($Name) + '"\s*:\s*(null|"((?:\\.|[^"\\])*)")'
        $match = [regex]::Match($jsonText, $pattern)
        if (-not $match.Success -or $match.Groups[1].Value -eq "null") {
            return $null
        }
        return [regex]::Unescape($match.Groups[2].Value)
    }
    function Read-JsonInt([string]$Name) {
        $pattern = '"' + [regex]::Escape($Name) + '"\s*:\s*(-?\d+)'
        $match = [regex]::Match($jsonText, $pattern)
        if (-not $match.Success) {
            throw "Missing numeric JSON property '$Name' in $log"
        }
        return [int]$match.Groups[1].Value
    }

    $summary.Add([PSCustomObject]@{
        Document = [IO.Path]::GetFileName($docPath)
        Command = $Command
        ExitCode = $exitCode
        OriginalOmml = Read-JsonInt "originalOmmlCount"
        RemainingOmml = Read-JsonInt "remainingOmmlCount"
        OleObjects = Read-JsonInt "oleObjectCount"
        SpecialSpaces = Read-JsonInt "specialSpaceCount"
        ReplacementChars = Read-JsonInt "replacementCharCount"
        AutoFixes = Read-JsonInt "autoFixCount"
        BackupCreated = -not [string]::IsNullOrWhiteSpace((Read-JsonString "backupPath"))
        Report = $report
        Log = $log
    }) | Out-Null
}

$summaryPath = Join-Path $OutputRoot "summary.csv"
$summary | Export-Csv -LiteralPath $summaryPath -NoTypeInformation -Encoding UTF8
$summary | Format-Table -AutoSize
Write-Host "Summary: $summaryPath"
