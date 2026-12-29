use crate::{
    system::powershell,
    update::{self, Event},
};
use anyhow::{Context, Result, ensure};
use std::{
    fs,
    path::{Path, PathBuf},
    sync::mpsc::Sender,
};

pub const NAMES: [&str; 4] = ["DirectPlay", "DirectX 9", "MSXML4", "Visual C++"];
const FILES: [&str; 4] = [
    "",
    "directx_Jun2010_redist.exe",
    "msxmlenu.msi",
    "VC_redist.x86.exe",
];
const MSXML: &[u8] = include_bytes!("../msxmlenu.msi");

fn verify(path: &Path, i: usize) -> Result<()> {
    if i == 2 {
        ensure!(fs::read(path)? == MSXML, "Unrecognized MSXML4 installer");
    } else {
        powershell(
            r#"$sig=Get-AuthenticodeSignature -LiteralPath $env:IML_FILE
    if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch '^CN=Microsoft Corporation,') {throw 'Invalid Microsoft installer signature'}"#,
            &[("IML_FILE", &path.to_string_lossy())],
        )?;
    }
    Ok(())
}

fn prepare(
    home: &Path,
    dir: &Path,
    temp: &Path,
    i: usize,
    status: &impl Fn(&str),
    tx: &Sender<Event>,
) -> Result<PathBuf> {
    let name = FILES[i];
    for base in [dir, home] {
        let file = base.join(name);
        if file.is_file() {
            status("Verifying local installer…");
            verify(&file, i).context(format!("Cannot verify {}", file.display()))?;
            return Ok(file);
        }
    }
    let file = temp.join(name);
    if i == 2 {
        status("Downloading MSXML4 from the mod server…");
        match update::download_msxml(home, tx) {
            Ok(data) if data == MSXML => fs::write(&file, data)?,
            _ => {
                status(
                    "MSXML4 download unavailable or unrecognized. Using the bundled game installer.",
                );
                fs::write(&file, MSXML)?;
            }
        }
    } else {
        status("Downloading from Microsoft…");
        let url = if i == 1 {
            "https://download.microsoft.com/download/8/4/a/84a35bf1-dafe-4ae8-82af-ad2ae20b6b14/directx_Jun2010_redist.exe"
        } else {
            "https://aka.ms/vc14/vc_redist.x86.exe"
        };
        powershell(
            "$ProgressPreference='SilentlyContinue';Invoke-WebRequest -UseBasicParsing -TimeoutSec 600 -Uri $env:IML_URL -OutFile $env:IML_FILE",
            &[("IML_URL", url), ("IML_FILE", &file.to_string_lossy())],
        )?;
    }
    status("Verifying download…");
    verify(&file, i)?;
    Ok(file)
}

pub fn install(home: &Path, dir: &Path, i: usize, tx: &Sender<Event>) -> Result<bool> {
    let status = |s: &str| {
        let _ = tx.send(Event::RequirementStatus(format!("{} · {s}", NAMES[i])));
    };
    let temp = tempfile::tempdir()?;
    let file = if i == 0 {
        PathBuf::new()
    } else {
        prepare(home, dir, temp.path(), i, &status, tx)?
    };
    status(if i == 0 {
        "Enabling Windows feature…"
    } else {
        "Installing… Approve the Windows prompt if requested."
    });
    let script = match i {
        0 => {
            "Start-Process dism.exe -ArgumentList '/Online /Enable-Feature /FeatureName:DirectPlay /All /NoRestart' -Verb RunAs -Wait -PassThru"
        }
        1 => {
            r#"$d=New-Item -Type Directory -Path (Join-Path $env:TEMP ([Guid]::NewGuid()));try{$r=Start-Process $env:SETUP_FILE -ArgumentList ('/Q /T:"'+$d.FullName+'"') -Wait -PassThru;if($r.ExitCode){throw 'Extraction failed'};Start-Process (Join-Path $d.FullName 'DXSETUP.exe') -ArgumentList '/silent' -Verb RunAs -Wait -PassThru}finally{Remove-Item -LiteralPath $d.FullName -Recurse -Force}"#
        }
        2 => {
            r#"Start-Process msiexec.exe -ArgumentList ('/i "'+$env:SETUP_FILE+'" /passive /norestart') -Verb RunAs -Wait -PassThru"#
        }
        _ => {
            "Start-Process $env:SETUP_FILE -ArgumentList '/install /passive /norestart' -Verb RunAs -Wait -PassThru"
        }
    };
    let code = powershell(
        &format!(
            "$p=& {{ {script} }};if($p.ExitCode -notin 0,3010){{throw ('Installer exited with '+$p.ExitCode)}};$p.ExitCode"
        ),
        &[("SETUP_FILE", &file.to_string_lossy())],
    )?;
    Ok(code == "3010")
}
#[cfg(test)]
#[test]
fn reject_modified_msi() -> Result<()> {
    let temp = tempfile::tempdir()?;
    let file = temp.path().join(FILES[2]);
    fs::write(&file, MSXML)?;
    assert_eq!(
        prepare(
            temp.path(),
            temp.path(),
            temp.path(),
            2,
            &|_| {},
            &std::sync::mpsc::channel().0
        )?,
        file
    );
    fs::write(&file, b"invalid")?;
    assert!(verify(&file, 2).is_err());
    Ok(())
}
#[cfg(test)]
#[test]
#[ignore = "Downloads Microsoft packages without installing them"]
fn verify_downloads() -> Result<()> {
    for i in [1, 3] {
        let d = tempfile::tempdir()?;
        prepare(
            d.path(),
            d.path(),
            d.path(),
            i,
            &|_| {},
            &std::sync::mpsc::channel().0,
        )?;
    }
    Ok(())
}
