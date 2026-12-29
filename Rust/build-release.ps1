param([string]$CodeSigningThumbprint,[switch]$RequireSignedGame,[switch]$Unsigned)
$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
if (!$Unsigned -and !$CodeSigningThumbprint){throw 'Supply -CodeSigningThumbprint or explicitly choose -Unsigned'}
if ($Unsigned -and $CodeSigningThumbprint){throw 'Choose one signing mode'}
if ($RequireSignedGame) {
    $env:IML_GAME_MODULUS=(Get-Content .\game-public.hex -Raw).Trim()
    if ($env:IML_GAME_MODULUS -notmatch '^[A-Fa-f0-9]{768}$'){throw 'Invalid game verification key'}
} else {Remove-Item Env:IML_GAME_MODULUS -ErrorAction SilentlyContinue}
function Protect-ReleaseFile([string]$Path) {
    if ($Unsigned){return}
    $cert=Get-Item -LiteralPath "Cert:\CurrentUser\My\$CodeSigningThumbprint"
    $sig=Set-AuthenticodeSignature -LiteralPath $Path -Certificate $cert -HashAlgorithm SHA256 -TimestampServer http://timestamp.digicert.com
    if ($sig.Status -ne 'Valid' -or !$sig.TimeStamperCertificate){throw "Signing failed for $Path"}
}
cargo test --offline --release --quiet
if ($LASTEXITCODE){throw 'Tests failed'}
cargo build --offline --release --quiet
if ($LASTEXITCODE){throw 'Build failed'}
$exe='target\release\improvement-mod-launcher.exe'
$asset='Improvement.Mod.Launcher.exe'
Copy-Item -LiteralPath $exe -Destination $asset -Force
Protect-ReleaseFile $asset
Get-FileHash -Algorithm SHA256 $asset | Select-Object -ExpandProperty Hash
