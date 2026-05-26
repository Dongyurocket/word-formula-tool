param(
    [string]$Configuration = "Release"
)

$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$repo = Split-Path -Parent (Split-Path -Parent $root)
$dist = Join-Path $repo "dist\FormulaTool"
$src = Join-Path $root "src"
$csc = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"

if (!(Test-Path -LiteralPath $csc)) {
    $csc = Join-Path $env:WINDIR "Microsoft.NET\Framework\v4.0.30319\csc.exe"
}
if (!(Test-Path -LiteralPath $csc)) {
    throw "csc.exe not found. Install .NET Framework 4.x developer tools."
}

New-Item -ItemType Directory -Force -Path $dist | Out-Null
$outExe = Join-Path $dist "formula-tool.exe"

$sources = @(
    (Join-Path $src "MathTypeNativeSdk.cs"),
    (Join-Path $src "MathTypeEquationAdapter.cs"),
    (Join-Path $src "FormulaTool.cs")
)

$refs = @(
    "System.dll",
    "System.Core.dll",
    "System.Data.dll",
    "System.Drawing.dll",
    "System.Windows.Forms.dll",
    "System.Xml.dll",
    "System.Xml.Linq.dll",
    "System.IO.Compression.dll",
    "System.IO.Compression.FileSystem.dll"
)

& $csc `
    /nologo `
    /target:exe `
    /platform:x64 `
    /optimize+ `
    /utf8output `
    "/out:$outExe" `
    ($refs | ForEach-Object { "/reference:$_" }) `
    $sources

Copy-Item -LiteralPath (Join-Path $root "formula-rules.json") -Destination (Join-Path $dist "formula-rules.json") -Force
Copy-Item -LiteralPath (Join-Path $root "third_party\omml2mml\OMML2MML.XSL") -Destination (Join-Path $dist "OMML2MML.XSL") -Force
Copy-Item -LiteralPath (Join-Path $repo "LICENSE") -Destination (Join-Path $dist "LICENSE.txt") -Force
Copy-Item -LiteralPath (Join-Path $repo "NOTICE") -Destination (Join-Path $dist "NOTICE.txt") -Force
Copy-Item -LiteralPath (Join-Path $root "third_party\omml2mml\LICENSE") -Destination (Join-Path $dist "LICENSE-omml2mml.txt") -Force
Copy-Item -LiteralPath (Join-Path $root "third_party\MathML2MathTypeEquation\LICENSE") -Destination (Join-Path $dist "LICENSE-MathML2MathTypeEquation.txt") -Force

Write-Host "Built $dist\formula-tool.exe"
