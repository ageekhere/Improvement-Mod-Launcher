# Run on the publishing PC with verified inputs. Publish game.signed as a
# GitHub release asset under tag game-checksums (mark as prerelease).
param([Parameter(Mandatory)][string]$ServerFolder,
      [Parameter(Mandatory)][string]$DriveZip,
      [Parameter(Mandatory)][string]$CertificateThumbprint)
$ErrorActionPreference='Stop'
$cert=Get-Item -LiteralPath "Cert:\CurrentUser\My\$CertificateThumbprint"
$key=[Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
if (!$key -or $key.KeySize -ne 3072 -or [BitConverter]::ToString($key.ExportParameters($false).Exponent) -ne '01-00-01'){throw 'Use a dedicated RSA 3072 game signing certificate with exponent 65537'}
$root=(Get-Item -LiteralPath $ServerFolder).FullName.TrimEnd('\')
$files=@{'drive.zip'=(Get-FileHash -LiteralPath $DriveZip -Algorithm SHA256).Hash}
Get-ChildItem -LiteralPath $root -File -Recurse -Force | ForEach-Object {
    if ($_.Attributes -band [IO.FileAttributes]::ReparsePoint){throw 'Unexpected link in game folder'}
    $files['server'+$_.FullName.Substring($root.Length).Replace('\','/')]=(Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash
}
if ($files.Count -lt 2){throw 'Empty server folder'}
$data=[Text.Encoding]::UTF8.GetBytes(($files | ConvertTo-Json -Compress))
$sig=$key.SignData($data,[Security.Cryptography.HashAlgorithmName]::SHA256,[Security.Cryptography.RSASignaturePadding]::Pkcs1)
[IO.File]::WriteAllBytes("$PSScriptRoot\game.signed",[byte[]]($sig+$data))
[BitConverter]::ToString($key.ExportParameters($false).Modulus).Replace('-','') | Set-Content "$PSScriptRoot\game-public.hex" -Encoding ascii
$key.Dispose()
