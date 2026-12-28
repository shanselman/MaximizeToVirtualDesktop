[CmdletBinding()]
param([string]$RepositoryPath = (Split-Path -Parent $PSScriptRoot))
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ($env:OS -ne 'Windows_NT') { throw 'Use Windows with the .NET 10 SDK installed.' }
$null = Get-Command dotnet -ErrorAction Stop
$repo = (Resolve-Path -LiteralPath $RepositoryPath).Path
function Invoke-DotNet {
    param([string[]]$Arguments)
    & dotnet @Arguments
    if ($LASTEXITCODE -ne 0) { throw "dotnet failed: $($Arguments -join ' ')" }
}
$app = Join-Path $repo 'src\MaximizeToVirtualDesktop\MaximizeToVirtualDesktop.csproj'
$probe = Join-Path $repo 'tools\WindowLifecycleProbe\WindowLifecycleProbe.csproj'
$tests = @('PolicyTests', 'CleanupTests', 'AdmissionTests', 'SnapTests', 'NativeTests') | ForEach-Object {
    Join-Path $repo "tests\MaximizeToVirtualDesktop.$_\MaximizeToVirtualDesktop.$_.csproj"
}
foreach ($project in (@($app, $probe) + $tests)) {
    if (-not (Test-Path -LiteralPath $project)) { throw "Missing project: $project" }
}
$log = Join-Path ([IO.Path]::GetTempPath()) ('MVD-validation-{0}.txt' -f [Guid]::NewGuid())
Start-Transcript -Path $log | Out-Null
try {
    Invoke-DotNet -Arguments @('--info')
    Invoke-DotNet -Arguments @('build', $app, '-c', 'Release')
    Invoke-DotNet -Arguments @('build', $probe, '-c', 'Release')
    foreach ($project in $tests) {
        Invoke-DotNet -Arguments @('run', '--project', $project, '-c', 'Release')
    }
    Write-Output 'Build and managed tests finished. Real Windows UI/Shell testing is still required.'
}
finally {
    Stop-Transcript | Out-Null
    Write-Output "Validation transcript: $log"
}
