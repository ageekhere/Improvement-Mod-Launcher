$ErrorActionPreference = 'Stop'
$env:IML_UPDATE_FAILURE = $null
$setup = $env:IML_SETUP
$app = $env:IML_APP
$folder = Split-Path -LiteralPath $app
try {
    $launcher = Get-Process -Id $env:IML_PID -ErrorAction SilentlyContinue
    if ($launcher -and !$launcher.WaitForExit(30000)) { throw 'The launcher is still running.' }
    if ((Get-FileHash -LiteralPath $setup -Algorithm SHA256).Hash -ne $env:IML_HASH) {
        throw 'Installer checksum mismatch.'
    }
    $arguments = '/SILENT /NORESTART /SUPPRESSMSGBOXES /DIR="' + $folder + '"'
    $result = Start-Process -FilePath $setup -ArgumentList $arguments -Wait -PassThru
    if ($result.ExitCode -ne 0) { throw "Setup exited with code $($result.ExitCode)." }
} catch {
    $env:IML_UPDATE_FAILURE = $_.Exception.Message
    if (!(Test-Path -LiteralPath $app)) {
        Add-Type -AssemblyName PresentationFramework
        [System.Windows.MessageBox]::Show($_.Exception.Message, 'Launcher update failed') | Out-Null
    }
} finally {
    Remove-Item -LiteralPath $setup -ErrorAction SilentlyContinue
    try { [System.IO.Directory]::Delete([System.IO.Path]::GetDirectoryName($setup)) } catch {}
    if (Test-Path -LiteralPath $app) { Start-Process -FilePath $app -WorkingDirectory $folder }
}

