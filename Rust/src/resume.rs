use crate::update::{Event, reject_link, transient};
use anyhow::ensure;
use anyhow::{Context, Result};
use std::{
    fs::{self, File},
    path::{Path, PathBuf},
};
use std::{
    sync::{
        atomic::{AtomicBool, Ordering},
        mpsc::Sender,
    },
    time::Duration,
};

pub const ROOT: &str = ".iml-downloads";
pub const SERVER: &str = "server";
pub const DRIVE: &str = "drive";
pub fn folder(dir: &Path, source: &str) -> PathBuf {
    dir.join(ROOT).join(source)
}
pub fn pending(dir: &Path, source: &str) -> bool {
    folder(dir, source).join("pending").is_file()
}

fn lock(dir: &Path, source: &str) -> Result<File> {
    let base = dir.join(ROOT);
    reject_link(&base)?;
    let path = base.join(source);
    reject_link(&path)?;
    fs::create_dir_all(&path)?;
    let guard = base.join("active.lock");
    reject_link(&guard)?;
    let f = File::options()
        .create(true)
        .truncate(false)
        .read(true)
        .write(true)
        .open(guard)?;
    f.try_lock()
        .context("Another launcher is updating this game folder")?;
    Ok(f)
}
fn clear(path: &Path) -> Result<()> {
    for entry in fs::read_dir(path)? {
        let entry = entry?;
        let name = entry.file_name();
        let name = name.to_string_lossy();
        if name.starts_with("iml-") && name.ends_with(".part") && entry.file_type()?.is_file() {
            fs::remove_file(entry.path())?;
        }
    }
    let marker = path.join("pending");
    if marker.is_file() {
        fs::remove_file(marker)?;
    }
    Ok(())
}
pub fn discard(dir: &Path, source: &str) -> Result<()> {
    let _guard = lock(dir, source)?;
    clear(&folder(dir, source))
}
pub fn run(
    dir: &Path,
    source: &str,
    tx: &Sender<Event>,
    cancel: &AtomicBool,
    mut work: impl FnMut(usize) -> Result<usize>,
) -> Result<usize> {
    let _guard = lock(dir, source)?;
    let path = folder(dir, source);
    let marker = path.join("pending");
    reject_link(&marker)?;
    File::options().create(true).append(true).open(marker)?;
    let mut attempt = 0usize;
    let count = loop {
        ensure!(!cancel.load(Ordering::Relaxed), "Cancelled");
        match work(attempt) {
            Ok(n) => break n,
            Err(e) if transient(&e) => {
                let delay = [2, 4, 8, 15][attempt.min(3)];
                for seconds in (1..=delay).rev() {
                    ensure!(!cancel.load(Ordering::Relaxed), "Cancelled");
                    let _ = tx.send(Event::Progress(format!(
                        "Connection lost · retrying in {seconds}s"
                    )));
                    for _ in 0..10 {
                        ensure!(!cancel.load(Ordering::Relaxed), "Cancelled");
                        std::thread::sleep(Duration::from_millis(100));
                    }
                }
                attempt = attempt.saturating_add(1);
                let _ = tx.send(Event::Progress("Reconnecting…".into()));
            }
            Err(e) => return Err(e),
        }
    };
    clear(&path)?;
    Ok(count)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::sync::mpsc;
    #[test]
    fn pause_during_reconnect() -> Result<()> {
        let dir = tempfile::tempdir()?;
        let (tx, rx) = mpsc::channel();
        let cancel = std::sync::Arc::new(AtomicBool::new(false));
        let signal = cancel.clone();
        let pause = std::thread::spawn(move || {
            if rx.recv_timeout(Duration::from_secs(3)).is_ok() {
                signal.store(true, Ordering::Relaxed);
            }
        });
        let result = run(dir.path(), DRIVE, &tx, &cancel, |attempt| {
            assert_eq!(attempt, 0);
            Err(std::io::Error::from(std::io::ErrorKind::NetworkUnreachable).into())
        });
        pause.join().unwrap();
        assert_eq!(result.unwrap_err().to_string(), "Cancelled");
        assert!(pending(dir.path(), DRIVE));
        Ok(())
    }
}
