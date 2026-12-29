use anyhow::{Context, Result, ensure};
use ring::signature::{RSA_PKCS1_2048_8192_SHA256, RsaPublicKeyComponents};
use sha2::{Digest, Sha256};
use std::{collections::HashMap, fs, path::Path};

pub struct Manifest(HashMap<String, String>);
impl Manifest {
    pub fn load() -> Result<Option<Self>> {
        let Some(key) = option_env!("IML_GAME_MODULUS") else {
            return Ok(None);
        };
        let file = tempfile::NamedTempFile::new()?;
        crate::powershell(
            "Invoke-WebRequest -UseBasicParsing -TimeoutSec 45 -Uri 'https://github.com/ageekhere/Improvement-Mod-Launcher/releases/download/game-checksums/game.signed' -OutFile $env:IML_FILE",
            &[("IML_FILE",&file.path().to_string_lossy())],
        ).context("Cannot retrieve signed game checksums")?;
        Ok(Some(Self::parse(
            &hex::decode(key)?,
            &fs::read(file.path())?,
        )?))
    }
    fn parse(n: &[u8], data: &[u8]) -> Result<Self> {
        ensure!(n.len() == 384 && data.len() > 384, "Invalid game manifest");
        let (signature, body) = data.split_at(384);
        RsaPublicKeyComponents {
            n,
            e: &[1, 0, 1][..],
        }
        .verify(&RSA_PKCS1_2048_8192_SHA256, body, signature)
        .map_err(|_| anyhow::anyhow!("Game manifest signature invalid"))?;
        Ok(Self(serde_json::from_slice(body)?))
    }
    pub fn expected(&self, name: &str) -> Result<[u8; 32]> {
        let mut out = [0; 32];
        hex::decode_to_slice(
            self.0
                .get(name)
                .with_context(|| format!("Missing signed checksum for {name}"))?,
            &mut out,
        )?;
        Ok(out)
    }
}
pub fn hash(path: &Path) -> Result<[u8; 32]> {
    let mut h = Sha256::new();
    std::io::copy(&mut fs::File::open(path)?, &mut h)?;
    Ok(h.finalize().into())
}
pub fn verify(path: &Path, expected: [u8; 32]) -> Result<()> {
    ensure!(
        hash(path)? == expected,
        "Game checksum mismatch. Update stopped. Cancel the saved download before retrying."
    );
    Ok(())
}

#[test]
fn signed_game_manifest() -> Result<()> {
    use std::process::Command;
    let result=Command::new(crate::system::powershell_path()?).args(["-NoProfile","-NonInteractive","-Command",r#"
 $ErrorActionPreference='Stop'
 $k=[Security.Cryptography.RSACng]::new(3072)
 $data=[Text.Encoding]::UTF8.GetBytes((@{'drive.zip'=('ab'*32)}|ConvertTo-Json -Compress))
 $sig=$k.SignData($data,[Security.Cryptography.HashAlgorithmName]::SHA256,[Security.Cryptography.RSASignaturePadding]::Pkcs1)
 [BitConverter]::ToString([byte[]]($k.ExportParameters($false).Modulus+$sig+$data)).Replace('-','')
 "#]).output()?;
    ensure!(
        result.status.success(),
        "{}",
        String::from_utf8_lossy(&result.stderr)
    );
    let mut bytes = hex::decode(String::from_utf8(result.stdout)?.trim())?;
    let (n, data) = bytes.split_at_mut(384);
    let manifest = Manifest::parse(n, data)?;
    assert_eq!(manifest.expected("drive.zip")?, [0xab; 32]);
    assert!(manifest.expected("server/unknown").is_err());
    data[390] ^= 1;
    assert!(Manifest::parse(n, data).is_err());
    Ok(())
}
