use crate::powershell;
use anyhow::{Context, Result, ensure};
use serde_json::Value;
use std::{fs, io, path::Path, process::Command};

const SETUP: &str = "Improvement.Mod.Launcher.Setup.exe";
#[derive(Clone)]
pub struct Release {
    pub tag: String,
    url: String,
    digest: String,
    archive: bool,
    installer: bool,
}

fn version(tag: &str) -> Option<[u32; 3]> {
    let mut v = [0; 3];
    let mut parts = tag
        .trim_start_matches("version")
        .trim_start_matches('v')
        .split('.');
    v[0] = parts.next()?.parse().ok()?;
    v[1] = parts.next()?.parse().ok()?;
    if let Some(p) = parts.next() {
        v[2] = p.parse().ok()?
    }
    parts.next().is_none().then_some(v)
}
fn launcher(name: &str) -> bool {
    name.to_ascii_lowercase().replace([' ', '-', '_'], ".") == "improvement.mod.launcher.exe"
}
fn parse(data: &Value) -> Result<Option<Release>> {
    let tag = data["tag_name"].as_str().context("Missing release tag")?;
    if version(tag).context("Unknown release version")?
        <= version(env!("CARGO_PKG_VERSION")).unwrap()
    {
        return Ok(None);
    }
    let assets = data["assets"]
        .as_array()
        .context("Missing release assets")?;
    let name = |a: &Value| a["name"].as_str().unwrap_or("").to_owned();
    let a = assets
        .iter()
        .find(|a| launcher(&name(a)))
        .or_else(|| assets.iter().find(|a| name(a).eq_ignore_ascii_case(SETUP)))
        .or_else(|| {
            assets
                .iter()
                .find(|a| name(a).eq_ignore_ascii_case("Improvement.Mod.Launcher.7z"))
        })
        .context("No compatible launcher in latest release")?;
    let url = a["browser_download_url"]
        .as_str()
        .context("Missing release URL")?;
    ensure!(
        url.starts_with("https://github.com/ageekhere/Improvement-Mod-Launcher/releases/download/"),
        "Unexpected release URL"
    );
    let digest = a["digest"]
        .as_str()
        .and_then(|s| s.strip_prefix("sha256:"))
        .context("Missing GitHub checksum")?;
    ensure!(
        digest.len() == 64 && digest.bytes().all(|b| b.is_ascii_hexdigit()),
        "Invalid checksum"
    );
    Ok(Some(Release {
        tag: tag.into(),
        url: url.into(),
        digest: digest.into(),
        archive: name(a).ends_with(".7z") || name(a).ends_with(".7Z"),
        installer: name(a).eq_ignore_ascii_case(SETUP),
    }))
}
pub fn check() -> Result<Option<Release>> {
    let json = powershell(
        "Invoke-RestMethod -TimeoutSec 15 'https://api.github.com/repos/ageekhere/Improvement-Mod-Launcher/releases/latest' | ConvertTo-Json -Depth 6 -Compress",
        &[],
    )?;
    parse(&serde_json::from_str(&json)?)
}
fn extract(src: &Path, dest: &Path) -> Result<()> {
    sevenz_rust::decompress_file_with_extract_fn(
        src,
        dest.parent().unwrap(),
        |entry, reader, _| {
            if !entry.is_directory()
                && launcher(entry.name().rsplit(['/', '\\']).next().unwrap_or(""))
            {
                let mut file = fs::File::create_new(dest).map_err(sevenz_rust::Error::io)?;
                io::copy(reader, &mut file).map_err(sevenz_rust::Error::io)?;
            } else {
                io::copy(reader, &mut io::sink()).map_err(sevenz_rust::Error::io)?;
            }
            Ok(true)
        },
    )?;
    ensure!(dest.is_file(), "Launcher missing from archive");
    Ok(())
}
pub fn install(release: Release) -> Result<()> {
    let dir = tempfile::tempdir()?;
    let exe = dir.path().join(if release.installer {
        SETUP
    } else {
        "launcher.exe"
    });
    let download = if release.archive {
        dir.path().join("release.7z")
    } else {
        exe.clone()
    };
    let hash = powershell(
        "$ProgressPreference='SilentlyContinue';Invoke-WebRequest -UseBasicParsing -TimeoutSec 180 -Uri $env:IML_URL -OutFile $env:IML_FILE;(Get-FileHash -LiteralPath $env:IML_FILE -Algorithm SHA256).Hash",
        &[
            ("IML_URL", &release.url),
            ("IML_FILE", &download.to_string_lossy()),
        ],
    )?;
    ensure!(
        hash.eq_ignore_ascii_case(&release.digest),
        "GitHub checksum mismatch"
    );
    if release.archive {
        extract(&download, &exe)?
    }
    use io::{Read, Seek, SeekFrom};
    let mut f = fs::File::open(&exe)?;
    let mut header = [0; 64];
    f.read_exact(&mut header)?;
    ensure!(&header[..2] == b"MZ", "Invalid executable");
    f.seek(SeekFrom::Start(
        u32::from_le_bytes(header[60..].try_into()?) as u64,
    ))?;
    f.read_exact(&mut header)?;
    ensure!(
        &header[..4] == b"PE\0\0"
            && matches!(&header[4..6], [0x64, 0x86] | [0x4c, 1])
            && header[23] & 0x20 == 0,
        "Invalid Windows application"
    );
    drop(f);
    let current = std::env::current_exe()?;
    if release.installer {
        use std::os::windows::process::CommandExt;
        Command::new(crate::system::powershell_path()?)
            .creation_flags(0x08000000)
            .args([
                "-NoProfile",
                "-NonInteractive",
                "-Command",
                include_str!("install-update.ps1"),
            ])
            .env("IML_SETUP", &exe)
            .env(
                "IML_APP",
                current.with_file_name("Improvement Mod Launcher.exe"),
            )
            .env("IML_PID", std::process::id().to_string())
            .env("IML_HASH", release.digest)
            .spawn()
            .context("Could not start installer helper")?;
        let _ = dir.keep();
        return Ok(());
    }
    self_replace::self_replace(&exe)?;
    Command::new(current)
        .spawn()
        .context("Updated. Please reopen the launcher manually")?;
    Ok(())
}
#[test]
fn release_selection() {
    let mut data = serde_json::json!({"tag_name":"version1.06","assets":[{"name":"Improvement.Mod.Launcher.7z","browser_download_url":"https://github.com/ageekhere/Improvement-Mod-Launcher/releases/download/version1.08/Improvement.Mod.Launcher.7z","digest":format!("sha256:{}","a".repeat(64))}]});
    assert!(parse(&data).unwrap().is_none());
    data["tag_name"] = "version1.07".into();
    assert!(parse(&data).unwrap().is_none());
    data["tag_name"] = "version1.08".into();
    assert!(parse(&data).unwrap().unwrap().archive);
    let mut setup = data["assets"][0].clone();
    setup["name"] = SETUP.into();
    setup["browser_download_url"]=format!("https://github.com/ageekhere/Improvement-Mod-Launcher/releases/download/version1.08/{SETUP}").into();
    data["assets"].as_array_mut().unwrap().push(setup);
    let r = parse(&data).unwrap().unwrap();
    assert!(r.installer && !r.archive);
    let mut exe = data["assets"][0].clone();
    exe["name"] = "Improvement.Mod.Launcher.exe".into();
    exe["browser_download_url"] = "https://github.com/ageekhere/Improvement-Mod-Launcher/releases/download/version1.08/Improvement.Mod.Launcher.exe".into();
    data["assets"].as_array_mut().unwrap().push(exe.clone());
    let r = parse(&data).unwrap().unwrap();
    assert!(!r.installer && !r.archive && r.url.ends_with("Improvement.Mod.Launcher.exe"));
    data["assets"] = serde_json::json!([exe]);
    let r = parse(&data).unwrap().unwrap();
    assert!(!r.installer && !r.archive);
    data["assets"][0]["digest"] = Value::Null;
    assert!(parse(&data).is_err());
}
#[test]
fn archive_extraction() -> Result<()> {
    if let Some(src) = std::env::var_os("IML_TEST_ARCHIVE") {
        let d = tempfile::tempdir()?;
        let dest = d.path().join("launcher.exe");
        extract(Path::new(&src), &dest)?;
        assert_eq!(fs::read(dest)?, fs::read("Improvement Mod Launcher.exe")?);
    }
    Ok(())
}
