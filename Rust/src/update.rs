use crate::ai;
use anyhow::{Context, Result, ensure};
use futures::{
    StreamExt, TryStreamExt,
    stream::{self, FuturesUnordered},
};
use russh::client;
use russh_sftp::client::SftpSession;
use std::{cell::Cell, io::SeekFrom, time::Instant};
use std::{
    fs,
    io::Write,
    path::PathBuf,
    sync::{
        Arc,
        atomic::{AtomicBool, Ordering},
        mpsc::Sender,
    },
    time::Duration,
};
use tokio::{
    io::{AsyncReadExt, AsyncSeekExt},
    sync::Semaphore,
};

const SERVER: (&str, u16) = ("abyssia.fr", 1417);
const REMOTE_DIR: &str = "/data/impmod/bin";
pub fn server_url() -> String {
    format!("sftp://{}:{}{REMOTE_DIR}", SERVER.0, SERVER.1)
}
struct Host(PathBuf, Sender<Event>);
impl client::Handler for Host {
    type Error = russh::Error;
    async fn check_server_key(
        &mut self,
        key: &russh::keys::PublicKey,
    ) -> Result<bool, Self::Error> {
        let id = key.fingerprint(russh::keys::HashAlg::Sha256).to_string();
        if let Ok(saved) = fs::read_to_string(&self.0) {
            return Ok(saved.trim() == id);
        }
        let (answer, reply) = std::sync::mpsc::channel();
        if self.1.send(Event::Trust(id.clone(), answer)).is_err() || reply.recv() != Ok(true) {
            return Ok(false);
        }
        fs::write(&self.0, id)?;
        Ok(true)
    }
}
pub enum Event {
    Trust(String, Sender<bool>),
    Progress(String),
    Transfer(crate::progress::Download),
    Done(Result<usize>),
    Profile,
    Drive(Result<crate::drive::Package>),
    DriveDone(crate::drive::Package, Result<usize>),
    ServerDate(PathBuf, i64),
    Estimate(PathBuf, Arc<AtomicBool>, u64),
    Quick(PathBuf, Arc<AtomicBool>, Result<usize>),
    RequirementStatus(String),
    RequirementDone(usize, Result<bool>),
    Release(Result<Option<crate::release::Release>>),
    Installed(Result<()>),
}
#[derive(Clone, Copy, PartialEq)]
pub enum Mode {
    Quick,
    Check,
    Install(usize),
}
pub fn run(
    dir: PathBuf,
    home: PathBuf,
    mode: Mode,
    tx: Sender<Event>,
    cancel: Arc<AtomicBool>,
) -> Result<usize> {
    tokio::runtime::Builder::new_current_thread()
        .enable_all()
        .build()?
        .block_on(async {
            let scan = async {
                // Only checks have a fixed retry count. Active installs retry under
                // the download lock, reopening the session and saved chunks.
                let limits: &[usize] = match mode {
                    Mode::Quick | Mode::Install(0) => &[READ_SLOTS],
                    Mode::Install(1) => &[12],
                    Mode::Install(_) => &[4],
                    Mode::Check => &[READ_SLOTS, 12, 4],
                };
                for (attempt, &limit) in limits.iter().enumerate() {
                    if attempt > 0 {
                        let _ = tx.send(Event::Progress(format!(
                            "Reconnecting · retry {attempt} of 2"
                        )));
                        tokio::time::sleep(Duration::from_secs(2 * attempt as u64)).await;
                    }
                    let result = sync_files(
                        dir.clone(),
                        home.clone(),
                        mode,
                        tx.clone(),
                        cancel.clone(),
                        limit,
                    )
                    .await;
                    match result {
                        Err(e) if attempt + 1 < limits.len() && transient(&e) => continue,
                        other => return other,
                    }
                }
                unreachable!()
            };
            tokio::pin!(scan);
            let start = Instant::now();
            loop {
                ensure!(!cancel.load(Ordering::Relaxed), "Cancelled");
                ensure!(
                    mode != Mode::Quick || start.elapsed() < Duration::from_secs(60),
                    "Game update check timed out"
                );
                if let Ok(result) =
                    tokio::time::timeout(Duration::from_millis(100), scan.as_mut()).await
                {
                    return result;
                }
            }
        })
}
async fn connect(
    home: &std::path::Path,
    tx: &Sender<Event>,
) -> Result<(client::Handle<Host>, SftpSession)> {
    let mut session = tokio::time::timeout(
        Duration::from_secs(120),
        client::connect(
            Arc::new(client::Config {
                keepalive_interval: Some(Duration::from_secs(10)),
                keepalive_max: 3,
                ..Default::default()
            }),
            SERVER,
            Host(home.join("ImprovementModLauncher.host"), tx.clone()),
        ),
    )
    .await??;
    ensure!(
        session
            .authenticate_password("anonimpmod", include_str!("../updater.password"))
            .await?
            .success(),
        "Server authentication failed"
    );
    let channel = session.channel_open_session().await?;
    channel.request_subsystem(true, "sftp").await?;
    let config = russh_sftp::client::Config {
        request_timeout_secs: 45,
        ..Default::default()
    };
    let sftp = SftpSession::new_with_config(channel.into_stream(), config).await?;
    Ok((session, sftp))
}

pub fn download_msxml(home: &std::path::Path, tx: &Sender<Event>) -> Result<Vec<u8>> {
    tokio::runtime::Builder::new_current_thread()
        .enable_all()
        .build()?
        .block_on(async {
            let (_session, sftp) = connect(home, tx).await?;
            let input = sftp.open(format!("{REMOTE_DIR}/msxmlenu.msi")).await?;
            let mut data = Vec::new();
            input.take(1126401).read_to_end(&mut data).await?;
            Ok(data)
        })
}

pub fn reject_link(path: &std::path::Path) -> Result<()> {
    use std::os::windows::fs::MetadataExt;
    match path.symlink_metadata() {
        Ok(m) => ensure!(
            m.file_attributes() & 0x400 == 0,
            "Linked update path: {}",
            path.display()
        ),
        Err(e) if e.kind() == std::io::ErrorKind::NotFound => (),
        Err(e) => return Err(e.into()),
    }
    Ok(())
}
pub fn protected(dir: &std::path::Path, relative: &str) -> bool {
    let first = relative
        .split(['/', char::from(92)])
        .next()
        .unwrap_or_default();
    [
        crate::resume::ROOT,
        "ImpMod_AI_Backups",
        "ImprovementModLauncher.ini",
        "ImprovementModLauncher.host",
        "Improvement Mod Launcher.exe",
        ai::SETTING,
    ]
    .iter()
    .any(|x| first.eq_ignore_ascii_case(x))
        || (first.eq_ignore_ascii_case("AIM")
            && dir.join("AIM").is_dir()
            && dir.join(ai::SETTING).is_file())
        || (first.eq_ignore_ascii_case("D3D9.dll_DXVK") && crate::system::renderer(dir) == 1)
        || (first.eq_ignore_ascii_case("D3D9.dll_DX11") && crate::system::renderer(dir) == 2)
}
pub fn transient(error: &anyhow::Error) -> bool {
    use russh::Error as SshError;
    use russh_sftp::{client::error::Error as SftpError, protocol::StatusCode};
    use std::io::ErrorKind::*;
    if let Some(err) = error.downcast_ref::<SftpError>() {
        if let SftpError::Status(status) = err {
            return matches!(
                status.status_code,
                StatusCode::NoConnection | StatusCode::ConnectionLost
            );
        }
        return matches!(
            err,
            SftpError::Timeout | SftpError::IO(_) | SftpError::UnexpectedBehavior(_)
        );
    }
    if let Some(err) = error.downcast_ref::<SshError>() {
        if let SshError::IO(io) = err {
            return !matches!(
                io.kind(),
                PermissionDenied
                    | InvalidData
                    | InvalidInput
                    | NotFound
                    | StorageFull
                    | ReadOnlyFilesystem
            );
        }
        return matches!(
            err,
            SshError::Disconnect
                | SshError::HUP
                | SshError::ConnectionTimeout
                | SshError::KeepaliveTimeout
                | SshError::InactivityTimeout
                | SshError::SendError
        );
    }
    if let Some(err) = error.downcast_ref::<std::io::Error>() {
        // SFTP reads wrap transport failures in io::ErrorKind::Other.
        let text = err.to_string();
        return matches!(
            err.kind(),
            TimedOut
                | ConnectionReset
                | ConnectionAborted
                | BrokenPipe
                | ConnectionRefused
                | NotConnected
                | NetworkDown
                | NetworkUnreachable
                | HostUnreachable
        ) || matches!(err.raw_os_error(), Some(11001..=11004))
            || (err.kind() == Other
                && (matches!(text.as_str(), "Timeout" | "sender dropped")
                    || text.starts_with("No connection:")
                    || text.starts_with("Connection lost:")
                    || text.starts_with("SendError:")
                    || text.starts_with("RecvError:")
                    || text.starts_with("I/O: ")));
    }
    error.is::<tokio::time::error::Elapsed>()
}
async fn sync_files(
    dir: PathBuf,
    home: PathBuf,
    mode: Mode,
    tx: Sender<Event>,
    cancel: Arc<AtomicBool>,
    limit: usize,
) -> Result<usize> {
    let (_session, sftp) = connect(&home, &tx).await?;
    let manifest = if matches!(mode, Mode::Install(_)) {
        crate::checksums::Manifest::load()?
    } else {
        None
    };
    let cache = crate::resume::folder(&dir, crate::resume::SERVER);
    let mut queue = vec![(String::from(REMOTE_DIR), dir.clone())];
    let mut pending = Vec::new();
    let mut bytes = 0u64;
    let mut latest = None;
    let mut scans = FuturesUnordered::new();
    loop {
        while scans.len() < 4 {
            let Some((remote, local)) = queue.pop() else {
                break;
            };
            let listing = sftp.read_dir(remote.clone());
            scans.push(async move { (remote, local, listing.await) });
        }
        let Some((remote, local, listing)) = scans.next().await else {
            break;
        };
        ensure!(!cancel.load(Ordering::Relaxed), "Cancelled");
        let previous = pending.len();
        for entry in listing.with_context(|| format!("Scanning {remote}"))? {
            let n = entry.file_name();
            if n == "." || n == ".." {
                continue;
            }
            ensure!(ai::valid(&n), "Unsafe update path");
            if local == dir && protected(&dir, &n) {
                continue;
            }
            let dest = local.join(&n);
            reject_link(&dest)?;
            let src = format!("{remote}/{n}");
            let meta = entry.metadata();
            if meta.is_dir() {
                queue.push((src, dest))
            } else if meta.is_regular() {
                latest = latest.max(meta.mtime);
                let len = meta.size.context("Missing remote size")?;
                let expected = manifest
                    .as_ref()
                    .map(|m| m.expected(&format!("server{}", &src[REMOTE_DIR.len()..])))
                    .transpose()?;
                if fs::metadata(&dest).map(|m| m.len()).ok() != Some(len)
                    || expected.is_some_and(|sum| crate::checksums::hash(&dest).ok() != Some(sum))
                {
                    let mut file = Download::new(src, dest, len, meta.mtime, &cache)?;
                    file.expected = expected;
                    bytes = bytes
                        .checked_add(len - file.saved())
                        .context("Update size overflow")?;
                    pending.push(file)
                }
            }
        }
        if !matches!(mode, Mode::Install(_)) && pending.len() != previous {
            let _ = tx.send(Event::Estimate(dir.clone(), cancel.clone(), bytes));
        }
    }
    let count = pending.len();
    if let Some(t) = latest {
        let _ = tx.send(Event::ServerDate(dir.clone(), t as i64));
    }
    if !matches!(mode, Mode::Install(_)) {
        return Ok(count);
    }
    download(&sftp, pending, &tx, &cancel, limit).await?;
    Ok(count)
}

const FILES_IN_FLIGHT: usize = 32;
const READ_SLOTS: usize = 32;
const RANGE_SIZE: u64 = 2 * 1024 * 1024;
#[derive(Clone)]
struct Part {
    path: PathBuf,
    start: u64,
    end: u64,
    saved: u64,
}
#[derive(Clone)]
struct Download {
    expected: Option<[u8; 32]>,
    src: String,
    dest: PathBuf,
    len: u64,
    parts: Vec<Part>,
}
impl Download {
    fn new(
        src: String,
        dest: PathBuf,
        len: u64,
        modified: Option<u32>,
        cache: &std::path::Path,
    ) -> Result<Self> {
        use sha2::{Digest, Sha256};
        let count = len.div_ceil(RANGE_SIZE).clamp(1, 8);
        let width = len.div_ceil(count);
        let id = Sha256::digest(format!("{src}\n{len}\n{modified:?}\n{count}"));
        let mut parts = Vec::new();
        for i in 0..count {
            let start = i * width;
            let end = ((i + 1) * width).min(len);
            let path = cache.join(format!("iml-{id:x}-{i}.part"));
            reject_link(&path)?;
            let saved = fs::metadata(&path).map(|m| m.len()).unwrap_or_default();
            let saved = if modified.is_some() && saved <= end - start {
                saved
            } else {
                0
            };
            parts.push(Part {
                path,
                start,
                end,
                saved,
            });
        }
        Ok(Self {
            expected: None,
            src,
            dest,
            len,
            parts,
        })
    }
    fn saved(&self) -> u64 {
        self.parts.iter().map(|p| p.saved).sum()
    }
}

// All futures run on the same runtime thread. Only network I/O overlaps.
struct Transfers<'a> {
    sftp: &'a SftpSession,
    tx: &'a Sender<Event>,
    cancel: &'a AtomicBool,
    slots: Semaphore,
    archive_slots: Semaphore,
    count: usize,
    total: u64,
    finished: Cell<usize>,
    bytes: Cell<u64>,
    last: Cell<Instant>,
}
impl Transfers<'_> {
    fn progress(&self, n: u64) {
        let bytes = self.bytes.get() + n;
        self.bytes.set(bytes);
        if self.last.get().elapsed() >= Duration::from_millis(400)
            || self.finished.get() == self.count
        {
            self.last.set(Instant::now());
            self.send_progress();
        }
    }
    fn send_progress(&self) {
        let _ = self.tx.send(Event::Transfer(crate::progress::Download {
            total: self.total,
            bytes: self.bytes.get(),
            files: Some((self.finished.get(), self.count)),
            at: self.last.get(),
        }));
    }

    async fn range(&self, src: &str, part: &Part, len: u64) -> Result<()> {
        let start = part.start + part.saved;
        let end = part.end;
        // Leave room for small files even when several large archives start together.
        let _archive = if len > RANGE_SIZE {
            Some(self.archive_slots.acquire().await?)
        } else {
            None
        };
        let _permit = self.slots.acquire().await?;
        let mut output = fs::OpenOptions::new()
            .create(true)
            .write(true)
            .truncate(part.saved == 0)
            .open(&part.path)?;
        std::io::Seek::seek(&mut output, SeekFrom::Start(part.saved))?;
        ensure!(
            output.metadata()?.len() == part.saved,
            "Partial file changed during resume"
        );
        if start == end && end != len {
            return Ok(());
        }
        let mut input = self.sftp.open(src).await?;
        if start != 0 {
            input.seek(SeekFrom::Start(start)).await?;
        }
        let mut buf = vec![0u8; (end - start).min(128 * 1024) as usize];
        let mut retried = false;
        let mut pos = start;
        while pos < end {
            ensure!(!self.cancel.load(Ordering::Relaxed), "Cancelled");
            let size = (end - pos).min(buf.len() as u64) as usize;
            let n = match input.read(&mut buf[..size]).await {
                Ok(n) => n,
                Err(e) if !retried && e.to_string() == "Timeout" => {
                    retried = true;
                    let _ = self
                        .tx
                        .send(Event::Progress("Retrying stalled download…".into()));
                    drop(input);
                    input = self.sftp.open(src).await?;
                    input.seek(SeekFrom::Start(pos)).await?;
                    continue;
                }
                Err(e) => return Err(e.into()),
            };
            ensure!(n != 0, "Incomplete download of {src}");
            output.write_all(&buf[..n])?;
            pos += n as u64;
            self.progress(n as u64);
        }
        if end == len {
            ensure!(
                input.read(&mut [0; 1]).await? == 0,
                "Remote file changed during download: {src}"
            );
        }
        Ok(())
    }

    async fn file(&self, job: Download) -> Result<()> {
        let Download {
            expected,
            src,
            dest,
            len,
            parts,
        } = job;
        let parent = dest.parent().context("Missing destination folder")?;
        fs::create_dir_all(parent)?;
        stream::iter(&parts)
            .map(|part| self.range(&src, part, len))
            .buffer_unordered(parts.len())
            .try_collect::<Vec<_>>()
            .await
            .with_context(|| format!("Downloading {src}"))?;
        ensure!(!self.cancel.load(Ordering::Relaxed), "Cancelled");
        if parts.len() == 1 {
            let file = &parts[0].path;
            ensure!(
                fs::metadata(file)?.len() == len,
                "Incomplete download of {src}"
            );
            if let Some(sum) = expected {
                crate::checksums::verify(file, sum)?;
            }
            fs::rename(file, &dest).with_context(|| format!("Updating {}", dest.display()))?;
        } else {
            let mut temp = tempfile::Builder::new()
                .prefix(".iml-")
                .tempfile_in(parent)?;
            let mut buffer = vec![0; 256 * 1024];
            for part in &parts {
                let mut input = fs::File::open(&part.path)?;
                loop {
                    ensure!(!self.cancel.load(Ordering::Relaxed), "Cancelled");
                    let n = std::io::Read::read(&mut input, &mut buffer)?;
                    if n == 0 {
                        break;
                    }
                    temp.write_all(&buffer[..n])?;
                }
            }
            ensure!(
                temp.as_file().metadata()?.len() == len,
                "Unexpected size for {src}"
            );
            temp.as_file().sync_all()?;
            if let Some(sum) = expected {
                crate::checksums::verify(temp.path(), sum)?;
            }
            temp.persist(&dest)
                .with_context(|| format!("Updating {}", dest.display()))?;
            for part in parts {
                let _ = fs::remove_file(part.path);
            }
        }
        self.finished.set(self.finished.get() + 1);
        self.progress(0);
        Ok(())
    }
}

async fn download(
    sftp: &SftpSession,
    mut pending: Vec<Download>,
    tx: &Sender<Event>,
    cancel: &AtomicBool,
    limit: usize,
) -> Result<()> {
    // Start large archives early to avoid a long single-file tail.
    pending.sort_unstable_by_key(|file| std::cmp::Reverse(file.len));
    let transfers = Transfers {
        sftp,
        tx,
        cancel,
        slots: Semaphore::new(limit),
        archive_slots: Semaphore::new((limit / 2).clamp(1, 8)),
        count: pending.len(),
        total: pending.iter().map(|file| file.len).sum(),
        finished: Cell::new(0),
        bytes: Cell::new(pending.iter().map(Download::saved).sum()),
        last: Cell::new(Instant::now()),
    };
    transfers.send_progress();
    stream::iter(pending)
        .map(|file| transfers.file(file))
        .buffer_unordered(FILES_IN_FLIGHT.min(limit))
        .try_collect::<Vec<_>>()
        .await?;
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use russh_sftp::{
        protocol::{Data, FileAttributes, Handle, OpenFlags, Status, StatusCode},
        server,
    };
    use tokio::io::AsyncWriteExt;
    #[derive(Default)]
    struct TestServer {
        stall_once: bool,
        disconnect: bool,
    }
    impl server::Handler for TestServer {
        type Error = StatusCode;
        fn unimplemented(&self) -> StatusCode {
            StatusCode::OpUnsupported
        }
        async fn open(
            &mut self,
            id: u32,
            filename: String,
            _: OpenFlags,
            _: FileAttributes,
        ) -> Result<Handle, StatusCode> {
            Ok(Handle {
                id,
                handle: filename,
            })
        }
        async fn read(
            &mut self,
            id: u32,
            handle: String,
            offset: u64,
            len: u32,
        ) -> Result<Data, StatusCode> {
            if self.disconnect && offset > 0 {
                return Err(StatusCode::ConnectionLost);
            }
            if self.stall_once && offset > 0 {
                self.stall_once = false;
                tokio::time::sleep(Duration::from_millis(1150)).await;
            }
            let size = handle.parse::<u64>().unwrap();
            if offset >= size {
                return Err(StatusCode::Eof);
            }
            let data = (offset..size.min(offset + len.min(65536) as u64))
                .map(|x| (x % 251) as u8)
                .collect();
            Ok(Data { id, data })
        }
        async fn close(&mut self, _: u32, _: String) -> Result<Status, StatusCode> {
            Err(StatusCode::Ok)
        }
    }

    #[test]
    fn resume_after_lost_session() -> Result<()> {
        use crate::resume;
        let dir = tempfile::tempdir()?;
        let path = dir.path().join("reconnected");
        let (tx, rx) = std::sync::mpsc::channel();
        let cancel = AtomicBool::new(false);
        let len = 200_000u64;
        resume::run(dir.path(), resume::SERVER, &tx, &cancel, |attempt| {
            assert!(attempt < 2);
            tokio::runtime::Builder::new_current_thread()
                .enable_all()
                .build()?
                .block_on(async {
                    let (client, server) = tokio::io::duplex(1024 * 1024);
                    server::run(
                        server,
                        TestServer {
                            disconnect: attempt == 0,
                            ..Default::default()
                        },
                    )
                    .await;
                    let session = SftpSession::new(client).await?;
                    let job = Download::new(
                        len.to_string(),
                        path.clone(),
                        len,
                        Some(1),
                        &resume::folder(dir.path(), resume::SERVER),
                    )?;
                    assert_eq!(job.saved(), if attempt == 0 { 0 } else { 65536 });
                    download(&session, vec![job], &tx, &cancel, READ_SLOTS).await?;
                    Ok(1)
                })
        })?;
        assert!(
            rx.try_iter()
                .any(|e| matches!(e,Event::Progress(msg) if msg.contains("retrying")))
        );
        let data = fs::read(path)?;
        assert_eq!(data.len(), len as usize);
        assert!(data.iter().enumerate().all(|(i, &b)| b == (i % 251) as u8));
        assert!(!resume::pending(dir.path(), resume::SERVER));
        Ok(())
    }
    #[test]
    fn stalled_read_resumes() -> Result<()> {
        tokio::runtime::Builder::new_current_thread()
            .enable_all()
            .build()?
            .block_on(async {
                let (client, server) = tokio::io::duplex(1024 * 1024);
                server::run(
                    server,
                    TestServer {
                        stall_once: true,
                        ..Default::default()
                    },
                )
                .await;
                let session = SftpSession::new(client).await?;
                session.set_timeout(1);
                let dir = tempfile::tempdir()?;
                let path = dir.path().join("resumed");
                let (tx, rx) = std::sync::mpsc::channel();
                let len = 200_000;
                download(
                    &session,
                    vec![Download::new(
                        len.to_string(),
                        path.clone(),
                        len,
                        Some(1),
                        dir.path(),
                    )?],
                    &tx,
                    &AtomicBool::new(false),
                    READ_SLOTS,
                )
                .await?;
                assert!(rx.try_iter().any(
                    |msg| matches!(msg, Event::Progress(status) if status.contains("Retrying"))
                ));
                let data = fs::read(path)?;
                assert_eq!(data.len(), len as usize);
                assert!(data.iter().enumerate().all(|(i, &b)| b == (i % 251) as u8));
                Ok(())
            })
    }

    #[test]
    fn parallel_sftp() -> Result<()> {
        tokio::runtime::Builder::new_current_thread()
            .enable_all()
            .build()?
            .block_on(async {
                let (client, proxy) = tokio::io::duplex(1024 * 1024);
                let (relay, server) = tokio::io::duplex(1024 * 1024);
                server::run(server, TestServer::default()).await;
                let (mut requests, mut client_out) = tokio::io::split(proxy);
                let (mut responses, mut server_out) = tokio::io::split(relay);
                tokio::spawn(async move {
                    let _ = tokio::io::copy(&mut requests, &mut server_out).await;
                });
                // Batch responses with a simulated 12 ms network delay.
                tokio::spawn(async move {
                    let mut buf = vec![0; 1024 * 1024];
                    loop {
                        tokio::time::sleep(Duration::from_millis(12)).await;
                        let Ok(n) = responses.read(&mut buf).await else {
                            break;
                        };
                        if n == 0 || client_out.write_all(&buf[..n]).await.is_err() {
                            break;
                        }
                    }
                });
                let session = SftpSession::new(client).await?;
                let dir = tempfile::tempdir()?;
                let jobs: Vec<_> = (0..FILES_IN_FLIGHT as u64)
                    .map(|i| {
                        Download::new(
                            (i * 100).to_string(),
                            dir.path().join(i.to_string()),
                            i * 100,
                            Some(1),
                            dir.path(),
                        )
                        .unwrap()
                    })
                    .collect();
                let (tx, _rx) = std::sync::mpsc::channel();
                let cancel = AtomicBool::new(false);
                let before = Instant::now();
                for job in jobs.clone() {
                    download(&session, vec![job], &tx, &cancel, READ_SLOTS).await?;
                }
                let serial = before.elapsed();
                let before = Instant::now();
                download(&session, jobs.clone(), &tx, &cancel, READ_SLOTS).await?;
                println!(
                    "{FILES_IN_FLIGHT} small files: serial {serial:?}, parallel {:?}",
                    before.elapsed()
                );
                for Download {
                    dest: file, len, ..
                } in jobs
                {
                    assert_eq!(fs::metadata(file)?.len(), len);
                }
                let file = dir.path().join("large");
                let size = 2 * RANGE_SIZE + 83;
                let job = Download::new(size.to_string(), file.clone(), size, Some(1), dir.path())?;
                download(&session, vec![job.clone()], &tx, &cancel, READ_SLOTS).await?;
                assert!(
                    fs::read(&file)?
                        .iter()
                        .enumerate()
                        .all(|(i, b)| *b == (i % 251) as u8)
                );
                fs::write(&file, b"original")?;
                let short = Download::new(
                    size.to_string(),
                    file.clone(),
                    size + 1,
                    Some(1),
                    dir.path(),
                )?;
                assert!(
                    download(&session, vec![short], &tx, &cancel, READ_SLOTS)
                        .await
                        .is_err()
                );
                let stop = async {
                    tokio::time::sleep(Duration::from_millis(45)).await;
                    cancel.store(true, Ordering::Relaxed);
                };
                let (r, ()) = futures::join!(
                    download(&session, vec![job], &tx, &cancel, READ_SLOTS),
                    stop
                );
                assert!(r.is_err());
                assert_eq!(fs::read(&file)?, b"original");
                let resumed =
                    Download::new(size.to_string(), file.clone(), size, Some(1), dir.path())?;
                assert!(resumed.saved() > 0 && resumed.saved() < size);
                assert_eq!(
                    Download::new(size.to_string(), file.clone(), size, Some(2), dir.path())?
                        .saved(),
                    0
                );
                download(
                    &session,
                    vec![resumed],
                    &tx,
                    &AtomicBool::new(false),
                    READ_SLOTS,
                )
                .await?;
                let data = fs::read(file)?;
                assert_eq!(data.len(), size as usize);
                assert!(data.iter().enumerate().all(|(i, b)| *b == (i % 251) as u8));
                Ok(())
            })
    }
}
