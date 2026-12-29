use crate::{ai, update::Event};
use anyhow::{Context, Result, ensure};
use std::{
    fs::{self, File},
    io::{self, Read},
    os::windows::process::CommandExt,
    path::{Path, PathBuf},
    process::{Command, Stdio},
    sync::{
        atomic::{AtomicBool, Ordering},
        mpsc::Sender,
    },
    thread,
    time::Duration,
};

const URL: &str = "https://drive.usercontent.google.com/download?id=1j86x2wbghqdf9SX46YJl4Q2hy88cjfBA&export=download&confirm=t";
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Package {
    pub modified: i64,
    pub bytes: u64,
}
impl Package {
    pub fn recommended(self, server_bytes: u64) -> bool {
        self.bytes > 0 && u128::from(server_bytes) * 5 >= u128::from(self.bytes) * 4
    }
    pub fn key(self) -> String {
        format!("{}-{}", self.modified, self.bytes)
    }
    pub fn size(self) -> String {
        download_size(self.bytes)
    }
}
pub fn download_size(bytes: u64) -> String {
    match bytes {
        0..=999 => format!("{bytes} B"),
        1000..=999_999 => format!("{:.1} KB", bytes as f64 / 1e3),
        1_000_000..=999_999_999 => format!("{:.2} MB", bytes as f64 / 1e6),
        _ => format!("{:.2} GB", bytes as f64 / 1e9),
    }
}
pub fn date(secs: i64) -> String {
    chrono::DateTime::from_timestamp(secs, 0)
        .map(|v| v.format("%d %b %Y").to_string())
        .unwrap_or_default()
}
fn headers(s: &str) -> Result<Package> {
    response_headers(s, 0)
}
fn response_headers(s: &str, offset: u64) -> Result<Package> {
    let last = s.rsplit("\nHTTP/").next().unwrap_or_default();
    let field = |k: &str| {
        last.lines()
            .filter_map(|l| l.split_once(':'))
            .find(|(name, _)| name.eq_ignore_ascii_case(k))
            .map(|(_, v)| v.trim())
            .with_context(|| format!("Missing Google Drive {k} header"))
    };
    ensure!(
        last.split_whitespace().nth(1) == Some(if offset == 0 { "200" } else { "206" })
            && field("content-disposition")?
                .to_lowercase()
                .contains(".zip"),
        "Google Drive did not return a public ZIP. Check sharing or download quota."
    );
    let modified = chrono::DateTime::parse_from_rfc2822(field("last-modified")?)?.timestamp();
    let bytes = offset
        .checked_add(field("content-length")?.parse()?)
        .context("Invalid download size")?;
    if offset > 0 {
        ensure!(
            field("content-range")? == format!("bytes {offset}-{}/{bytes}", bytes - 1),
            "Google Drive returned a different range"
        );
    }
    ensure!(bytes > 0, "Empty Drive package");
    Ok(Package { modified, bytes })
}
fn curl() -> Result<Command> {
    let system =
        PathBuf::from(std::env::var_os("SystemRoot").context("Missing Windows directory")?);
    let mut c = Command::new(system.join("System32/curl.exe"));
    c.creation_flags(0x08000000).args([
        "-q",
        "-fsSL",
        "--proto",
        "=https",
        "--connect-timeout",
        "12",
        "--speed-limit",
        "1",
        "--speed-time",
        "25",
        "-H",
        "Cache-Control: no-cache",
        URL,
    ]);
    Ok(c)
}
fn curl_result(code: Option<i32>, message: &str) -> Result<()> {
    let reason = format!("Google Drive: {}", message.trim());
    match code {
        Some(0) => Ok(()),
        // DNS, connection, partial transfer, timeout and stream failures.
        Some(5 | 6 | 7 | 16 | 18 | 28 | 52 | 55 | 56 | 92 | 95 | 96) => {
            Err(io::Error::new(io::ErrorKind::ConnectionAborted, reason).into())
        }
        _ => anyhow::bail!(reason),
    }
}

fn wait_curl(
    mut child: std::process::Child,
    cancel: &AtomicBool,
    mut tick: impl FnMut(),
) -> Result<()> {
    loop {
        if cancel.load(Ordering::Relaxed) {
            let _ = child.kill();
            let _ = child.wait();
            anyhow::bail!("Cancelled")
        }
        if let Some(status) = child.try_wait()? {
            let mut err = String::new();
            child.stderr.take().unwrap().read_to_string(&mut err)?;
            return curl_result(status.code(), &err);
        }
        tick();
        thread::sleep(Duration::from_millis(200));
    }
}
pub fn check() -> Result<Package> {
    let result = curl()?.args(["--head", "--max-time", "25"]).output()?;
    ensure!(
        result.status.success(),
        "Google Drive: {}",
        String::from_utf8_lossy(&result.stderr)
    );
    headers(&String::from_utf8_lossy(&result.stdout))
}
fn cancelled(cancel: &AtomicBool) -> Result<()> {
    ensure!(!cancel.load(Ordering::Relaxed), "Cancelled");
    Ok(())
}
pub fn cached(dir: &Path, package: Package) -> PathBuf {
    crate::resume::folder(dir, crate::resume::DRIVE).join(format!("iml-{}.part", package.key()))
}
pub fn install(
    dir: &Path,
    package: Package,
    tx: &Sender<Event>,
    cancel: &AtomicBool,
) -> Result<usize> {
    let temp = tempfile::Builder::new()
        .prefix(".iml-drive-")
        .tempdir_in(dir)?;
    let expected = crate::checksums::Manifest::load()?
        .map(|m| m.expected("drive.zip"))
        .transpose()?;
    let zip = cached(dir, package);
    crate::update::reject_link(&zip)?;
    let offset = File::options()
        .create(true)
        .append(true)
        .open(&zip)?
        .metadata()?
        .len();
    ensure!(
        offset <= package.bytes,
        "Partial ZIP exceeds expected download size"
    );
    if offset > 0 {
        let head = temp.path().join("current-headers");
        let child = curl()?
            .args(["--head", "--max-time", "25", "--output"])
            .arg(&head)
            .stderr(Stdio::piped())
            .spawn()?;
        wait_curl(child, cancel, || {})?;
        ensure!(
            headers(&String::from_utf8_lossy(&fs::read(head)?))? == package,
            "The Google Drive ZIP has changed. Check again before downloading."
        );
    }
    if offset < package.bytes {
        fetch(package, offset, &zip, temp.path(), tx, cancel)?;
    }
    cancelled(cancel)?;
    let _ = tx.send(Event::Progress("Verifying ZIP…".into()));
    if let Some(sum) = expected {
        crate::checksums::verify(&zip, sum)?;
    }
    unpack(dir, temp, &zip, tx, cancel)
}
fn fetch(
    package: Package,
    offset: u64,
    zip: &Path,
    temp: &Path,
    tx: &Sender<Event>,
    cancel: &AtomicBool,
) -> Result<()> {
    let header = temp.join("headers");
    let report = |bytes| {
        let _ = tx.send(Event::Transfer(crate::progress::Download {
            bytes,
            total: package.bytes,
            files: None,
            at: std::time::Instant::now(),
        }));
    };
    report(offset);
    let child = curl()?
        .args(["--continue-at", "-"])
        .arg("--max-filesize")
        .arg(package.bytes.to_string())
        .arg("--dump-header")
        .arg(&header)
        .arg("--output")
        .arg(&zip)
        .stderr(Stdio::piped())
        .spawn()?;
    let transfer = wait_curl(child, cancel, || {
        if let Ok(meta) = fs::metadata(zip) {
            report(meta.len());
        }
    });
    let size = fs::metadata(zip).map(|m| m.len()).unwrap_or_default();
    if size > offset {
        let valid = fs::read(header)
            .ok()
            .and_then(|raw| response_headers(&String::from_utf8_lossy(&raw), offset).ok())
            == Some(package);
        if !valid || size > package.bytes {
            fs::OpenOptions::new()
                .write(true)
                .open(zip)?
                .set_len(offset)?;
            transfer?;
            anyhow::bail!("Drive returned an unexpected file or range. Check for updates again.");
        }
    }
    cancelled(cancel)?;
    transfer?;
    if size != package.bytes {
        return Err(io::Error::new(
            io::ErrorKind::ConnectionAborted,
            "Incomplete Google Drive download",
        )
        .into());
    }
    Ok(())
}
fn unpack(
    dir: &Path,
    temp: tempfile::TempDir,
    zip: &Path,
    tx: &Sender<Event>,
    cancel: &AtomicBool,
) -> Result<usize> {
    let mut z = zip::ZipArchive::new(File::open(zip)?)?;
    ensure!(
        z.index_for_name("age3m.exe").is_some() && z.index_for_name("ImpMod.bar").is_some(),
        "Unexpected mod ZIP layout"
    );
    let total = z.len();
    let mut files = Vec::new();
    let mut expanded = 0u64;
    let mut seen = std::collections::HashSet::new();
    let mut buf = [0u8; 65536];
    for i in 0..total {
        cancelled(cancel)?;
        let mut item = z.by_index(i)?;
        if item.is_dir() {
            continue;
        }
        let name = item.name().to_owned();
        ensure!(
            !item.is_symlink()
                && name.split('/').all(ai::valid)
                && seen.insert(name.to_lowercase()),
            "Invalid or duplicate ZIP entry: {name}"
        );
        let mut dest = dir.to_owned();
        for part in name.split('/') {
            dest.push(part);
            crate::update::reject_link(&dest)?;
        }
        if crate::update::protected(dir, &name) {
            continue;
        }
        expanded = expanded
            .checked_add(item.size())
            .context("Invalid ZIP size")?;
        ensure!(expanded <= 12_000_000_000, "ZIP expands beyond 12 GB");
        let staged = temp.path().join(format!("file-{i}"));
        let mut output = File::create_new(&staged)?;
        let mut received = 0;
        loop {
            cancelled(cancel)?;
            let n = item.read(&mut buf)?;
            if n == 0 {
                break;
            }
            use io::Write;
            output.write_all(&buf[..n])?;
            received += n as u64;
        }
        ensure!(received == item.size(), "Incomplete file {name}");
        files.push((staged, dest));
        if i % 20 == 0 {
            let _ = tx.send(Event::Progress(format!("Verifying ZIP · {i}/{total}")));
        }
    }
    cancelled(cancel)?;
    let _ = tx.send(Event::Progress("Installing verified files…".into()));
    let mut applied = Vec::new();
    let result: Result<()> = (|| {
        for (i, (file, dest)) in files.iter().enumerate() {
            cancelled(cancel)?;
            fs::create_dir_all(dest.parent().unwrap())?;
            let old = if dest.try_exists()? {
                ensure!(dest.is_file(), "Cannot replace {}", dest.display());
                let backup = temp.path().join(format!("backup-{i}"));
                fs::rename(dest, &backup).with_context(|| {
                    format!("Close the game before updating {}", dest.display())
                })?;
                Some(backup)
            } else {
                None
            };
            applied.push((file, dest, old));
            fs::rename(file, dest)?;
        }
        Ok(())
    })();
    if let Err(err) = result {
        let mut failed = false;
        for (file, dest, old) in applied.into_iter().rev() {
            if !file.exists() && fs::rename(dest, file).is_err() {
                failed = true;
                continue;
            }
            if let Some(old) = old {
                failed |= fs::rename(old, dest).is_err();
            }
        }
        if failed {
            anyhow::bail!("{err}. Recovery files saved at {}", temp.keep().display())
        }
        return Err(err);
    }
    Ok(files.len())
}
pub fn today() -> String {
    date(
        std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .unwrap_or_default()
            .as_secs() as i64,
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;
    #[test]
    fn metadata() -> Result<()> {
        let s = "HTTP/2 200 OK\r\nContent-Disposition: attachment; filename=\"AoE3ImpMod_New.zip\"\r\nContent-Length: 1214775335\r\nLast-Modified: Tue, 22 Dec 2026 23:57:31 GMT\r\n";
        let pkg = headers(s)?;
        assert_eq!(date(pkg.modified), "22 Dec 2026");
        assert_ne!(pkg.key(), headers(&s.replace("23:57", "23:58"))?.key());
        assert!(headers("HTTP/2 200 OK\r\ncontent-type: text/html").is_err());
        Ok(())
    }
    #[test]
    fn staged_update() -> Result<()> {
        for extra in ["Data/file.txt", "../escape", "conflict"] {
            let base = tempfile::tempdir()?;
            let dir = base.path();
            fs::write(dir.join("age3m.exe"), "old")?;
            fs::create_dir(dir.join("conflict"))?;
            fs::create_dir(dir.join("AIM"))?;
            fs::write(dir.join("AIM/custom"), "keep")?;
            fs::write(dir.join(ai::SETTING), "custom")?;
            let temp = tempfile::tempdir_in(dir)?;
            let zip = temp.path().join("test.zip");
            let mut w = zip::ZipWriter::new(File::create(&zip)?);
            for n in ["age3m.exe", "ImpMod.bar", "AIM/custom", ai::SETTING, extra] {
                w.start_file(n, zip::write::SimpleFileOptions::default())?;
                w.write_all(b"new")?;
            }
            drop(w.finish()?);
            let r = unpack(
                dir,
                temp,
                &zip,
                &std::sync::mpsc::channel().0,
                &AtomicBool::new(false),
            );
            let good = extra == "Data/file.txt";
            assert_eq!(r.is_ok(), good, "{r:?}");
            assert_eq!(
                fs::read_to_string(dir.join("age3m.exe"))?,
                if good { "new" } else { "old" }
            );
            assert_eq!(fs::read_to_string(dir.join("AIM/custom"))?, "keep");
            assert_eq!(fs::read_to_string(dir.join(ai::SETTING))?, "custom");
        }
        Ok(())
    }
    #[test]
    #[ignore = "Live Drive metadata only"]
    fn public_file() -> Result<()> {
        let p = check()?;
        println!("{} {}", date(p.modified), p.size());
        Ok(())
    }
}

#[test]
fn recommendation_threshold() {
    let mut zip = Package {
        modified: 0,
        bytes: 1000,
    };
    assert!(!zip.recommended(799));
    assert!(zip.recommended(800));
    assert!(zip.recommended(1500));
    zip.bytes = 1001;
    assert!(!zip.recommended(800));
    assert!(zip.recommended(801));
    zip.bytes = 0;
    assert!(!zip.recommended(900));
}

#[test]
fn resumed_headers() -> Result<()> {
    let s = "HTTP/1.1 206 Partial Content\r\nContent-Disposition: attachment; filename=mod.zip\r\nContent-Length: 600\r\nContent-Range: bytes 400-999/1000\r\nLast-Modified: Tue, 22 Dec 2026 23:57:31 GMT\r\n";
    assert_eq!(response_headers(s, 400)?.bytes, 1000);
    assert!(response_headers(s, 401).is_err());
    assert!(response_headers(&s.replace("206", "200"), 400).is_err());
    Ok(())
}

#[test]
fn retry_only_interrupted_downloads() {
    for code in [6, 7, 18, 28, 56] {
        assert!(crate::update::transient(
            &curl_result(Some(code), "offline").unwrap_err()
        ));
    }
    for code in [22, 23, 33, 60] {
        assert!(!crate::update::transient(
            &curl_result(Some(code), "permanent").unwrap_err()
        ));
    }
}
