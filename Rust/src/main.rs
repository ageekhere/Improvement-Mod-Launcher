#![windows_subsystem = "windows"]
mod ai;
mod checksums;
mod dialog;
use dialog::Question;
mod drive;
mod progress;
mod release;
mod requirements;
mod resume;
mod system;
mod update;
use anyhow::Result;
use eframe::egui::{self, Color32 as C, *};
use std::{
    fs,
    path::PathBuf,
    sync::{
        Arc,
        atomic::{AtomicBool, Ordering},
        mpsc::{self, Receiver, Sender},
    },
    thread,
    time::Duration,
};
use system::*;
use update::Event;
const DX11_HINT: &str = "If you see the dgVoodoo logo in the game, the DirectX 11 configuration failed. Choose DirectX 9 or Vulkan in Settings.";
const GOLD: C = C::from_rgb(246, 206, 111);
const BROWN: C = C::from_rgb(45, 28, 18);
const RED: C = C::from_rgb(104, 6, 10);
fn rect(x: f32, y: f32, w: f32, h: f32) -> Rect {
    Rect::from_min_size(pos2(x, y), vec2(w, h))
}
fn hit(ui: &mut Ui, r: Rect, key: &str) -> Response {
    let response = ui
        .interact(r, Id::new(key), Sense::click())
        .on_hover_cursor(CursorIcon::PointingHand);
    if response.hovered() {
        ui.painter().rect_filled(r, 2., C::from_white_alpha(24));
    }
    response
}
fn button(ui: &mut Ui, r: Rect, label: &str) -> bool {
    ui.put(
        r,
        Button::new(RichText::new(label).size(16.).color(C::WHITE))
            .fill(RED)
            .stroke(Stroke::new(1_f32, GOLD)),
    )
    .clicked()
}
fn label(ui: &Ui, x: f32, y: f32, s: &str, size: f32, color: C) {
    ui.painter().text(
        pos2(x, y),
        Align2::CENTER_CENTER,
        s,
        FontId::proportional(size),
        color,
    );
}
fn title(n: &str) -> (&str, &str) {
    if n.contains("Improved_AI") {
        (
            "The Improved AI (ImpMod)",
            "Advanced tactics, kiting and build templates.",
        )
    } else if n.contains("Alistair_AI") {
        ("Alistair’s AI", "Balanced play with less aggression.")
    } else if n.contains("Draugur_AI") {
        (
            "Draugur AI",
            "A faster, more aggressive adaptation of the original AI.",
        )
    } else if n.contains("N3O_AI") {
        ("N3O AI", "Murdilator’s expanded version of Draugur AI.")
    } else if n.contains("Asian_Dynasties_AI") {
        (
            "The Asian Dynasties AI",
            "The campaign AI adapted for Improvement Mod.",
        )
    } else {
        (n, "")
    }
}
fn launcher_art(ctx: &Context, requirements: &[bool; 4]) -> TextureHandle {
    let mut img = image::load_from_memory(include_bytes!("../interface.png"))
        .unwrap()
        .to_rgba8();
    // The requirement names are baked into the artwork. Tint their bright
    // lettering while keeping the shadow and dark panel texture intact.
    for (i, installed) in requirements.iter().enumerate() {
        let tint = if *installed {
            [115, 239, 131]
        } else {
            [255, 104, 94]
        };
        let top = 366 + 38 * i as u32;
        for y in top..top + 28 {
            for x in 84..398 {
                let pixel = img.get_pixel_mut(x, y);
                let light = u32::from(pixel[0].max(pixel[1]).max(pixel[2]));
                if light > 75 {
                    for (channel, value) in tint.iter().enumerate() {
                        pixel[channel] = (light * value / 255) as u8;
                    }
                }
            }
        }
    }
    ctx.load_texture(
        "launcher",
        ColorImage::from_rgba_unmultiplied([876, 579], &img),
        TextureOptions::LINEAR,
    )
}
fn load_banner(ctx: &Context) -> TextureHandle {
    let img = image::load_from_memory(include_bytes!("../artwork/Support-AOEnew/Support-AOEnew.png"))
        .unwrap()
        .thumbnail(740, 340)
        .to_rgba8();
    ctx.load_texture(
        "Improvement Mod",
        ColorImage::from_rgba_unmultiplied([img.width() as usize, img.height() as usize], &img),
        TextureOptions::LINEAR,
    )
}
struct App {
    banner: TextureHandle,
    art: TextureHandle,
    home: PathBuf,
    dir: PathBuf,
    names: Vec<String>,
    selected: String,
    requirements: [bool; 4],
    active_renderer: usize,
    ip: String,
    ips: Vec<String>,
    port: String,
    settings: bool,
    logs: bool,
    unread: usize,
    log: Vec<String>,
    status: String,
    stamp: String,
    package: Option<drive::Package>,
    drive_checking: bool,
    drive_installing: bool,
    drive_new: bool,
    drive_installed: String,
    server_installed: String,
    drive_key: String,
    tx: Sender<Event>,
    rx: Receiver<Event>,
    busy: bool,
    pausing: bool,
    closing: bool,
    server_paused: bool,
    drive_paused: bool,
    drive_saved: u64,
    meter: progress::Meter,
    scanning: bool,
    scan_cancel: Arc<AtomicBool>,
    apply: bool,
    pending: bool,
    server_bytes: Option<u64>,
    cancel: Arc<AtomicBool>,
    release: Option<release::Release>,
    prompt: bool,
    installing: bool,
    setup: Option<String>,
    checking: bool,
    check_status: String,
    error: String,
    questions: std::collections::VecDeque<Question>,
}
impl App {
    fn new(ctx: &Context) -> Self {
        let mut style = (*ctx.style()).clone();
        let v = &mut style.visuals;
        let parchment = C::from_rgb(255, 240, 210);
        let bronze = C::from_rgb(170, 126, 63);
        let walnut = C::from_rgb(73, 40, 19);
        v.window_fill = BROWN;
        v.window_stroke = Stroke::new(1.5_f32, GOLD);
        v.window_corner_radius = CornerRadius::same(5);
        v.panel_fill = BROWN;
        v.extreme_bg_color = C::from_rgb(26, 16, 11);
        v.faint_bg_color = C::from_rgb(58, 34, 18);
        v.code_bg_color = v.extreme_bg_color;
        v.override_text_color = Some(parchment);
        v.hyperlink_color = GOLD;
        v.selection.bg_fill = RED;
        v.selection.stroke = Stroke::new(1_f32, GOLD);
        v.text_cursor.stroke.color = GOLD;
        let w = &mut v.widgets;
        for (widget, fill, edge, ink) in [
            (&mut w.noninteractive, BROWN, bronze, parchment),
            (&mut w.inactive, walnut, bronze, parchment),
            (&mut w.hovered, C::from_rgb(131, 36, 20), GOLD, GOLD),
            (&mut w.active, RED, GOLD, parchment),
            (&mut w.open, C::from_rgb(91, 42, 16), GOLD, GOLD),
        ] {
            widget.bg_fill = fill;
            // egui also uses the open widget's weak fill for window title bars.
            widget.weak_bg_fill = fill;
            widget.bg_stroke = Stroke::new(1_f32, edge);
            widget.fg_stroke = Stroke::new(1.5_f32, ink);
            widget.corner_radius = CornerRadius::same(3);
        }
        style.spacing.item_spacing = vec2(9., 9.);
        ctx.set_style(style);
        let requirements = checks();
        let art = launcher_art(ctx, &requirements);
        let home = home();
        let dir = get(&home, "gamepath")
            .map(PathBuf::from)
            .filter(|p| p.is_dir())
            .unwrap_or_else(|| home.clone());
        let (tx, rx) = mpsc::channel();
        let sender = tx.clone();

        thread::spawn(move || {
            if let Ok(path) = powershell("[Environment]::GetFolderPath('MyDocuments')", &[]) {
                if !PathBuf::from(path)
                    .join(r"My Games\Age of Empires 3\Users3\LastProfile3.dat")
                    .exists()
                {
                    sender.send(Event::Profile).ok();
                }
            }
            sender.send(Event::Release(release::check())).ok();
        });
        let mut app = Self {
            banner: load_banner(ctx),
            art,
            logs: false,
            unread: 0,
            home,
            dir,
            names: vec![],
            selected: String::new(),
            requirements,
            active_renderer: 0,
            ip: String::new(),
            ips: if_addrs::get_if_addrs()
                .unwrap_or_default()
                .into_iter()
                .filter(|i| i.ip().is_ipv4() && !i.is_loopback())
                .map(|i| i.ip().to_string())
                .collect(),
            port: "2300".into(),
            settings: false,
            log: vec![],
            status: String::new(),
            stamp: String::new(),
            package: None,
            drive_checking: false,
            drive_installing: false,
            drive_new: false,
            drive_installed: String::new(),
            server_installed: String::new(),
            drive_key: String::new(),
            tx,
            rx,
            busy: false,
            pausing: false,
            closing: false,
            server_paused: false,
            drive_paused: false,
            drive_saved: 0,
            meter: Default::default(),
            scanning: false,
            scan_cancel: Arc::default(),
            apply: false,
            pending: false,
            server_bytes: None,
            cancel: Arc::default(),
            release: None,
            prompt: false,
            installing: false,
            setup: None,
            checking: true,
            check_status: "Checking GitHub…".into(),
            error: String::new(),
            questions: Default::default(),
        };
        if let Ok(message) = std::env::var("IML_UPDATE_FAILURE") {
            app.error = format!("Launcher update failed. {message}");
            app.issue(app.error.clone());
        }
        app.refresh();
        app.quick_check();
        app
    }
    fn record(&mut self, msg: impl Into<String>) {
        self.log.push(msg.into())
    }
    fn issue(&mut self, msg: impl AsRef<str>) {
        if !self.logs {
            self.unread += 1;
        }
        self.record(format!("Error: {}", msg.as_ref()));
    }
    fn report(&mut self, r: Result<()>) {
        if let Err(e) = r {
            self.error = format!("{e:#}");
            self.issue(self.error.clone());
        }
    }
    fn saved_downloads(&mut self) {
        self.server_paused = resume::pending(&self.dir, resume::SERVER);
        self.drive_saved = self
            .package
            .and_then(|p| {
                fs::metadata(drive::cached(&self.dir, p))
                    .ok()
                    .map(|m| m.len().min(p.bytes))
            })
            .unwrap_or_default();
        self.drive_paused = resume::pending(&self.dir, resume::DRIVE)
            && self
                .package
                .is_some_and(|p| drive::cached(&self.dir, p).is_file());
    }
    fn stop_download(&mut self, pause: bool) {
        if self.cancel.load(Ordering::Relaxed) {
            return;
        }
        self.pausing = pause;
        self.cancel.store(true, Ordering::Relaxed);
        self.meter = Default::default();
        self.status = if pause {
            "Saving download progress…"
        } else {
            "Cancelling…"
        }
        .into();
    }
    fn request_exit(&mut self, ctx: &Context) {
        if self.busy {
            self.closing = true;
            self.stop_download(true);
            self.questions.clear();
            ctx.send_viewport_cmd(ViewportCommand::CancelClose);
        } else {
            ctx.send_viewport_cmd(ViewportCommand::Close);
        }
    }
    fn finish_download(&mut self, source: &str, failed: bool) {
        if failed && !self.pausing && self.cancel.load(Ordering::Relaxed) {
            self.report(resume::discard(&self.dir, source));
        }
        self.saved_downloads();
    }
    fn refresh(&mut self) {
        self.saved_downloads();
        self.active_renderer = renderer(&self.dir);
        self.record(format!("Game folder: {}", self.dir.display()));
        if !self.dir.join("age3m.exe").is_file() {
            self.issue("Missing age3m.exe. Choose your game folder.")
        }
        self.names = ai::choices(&self.dir).unwrap_or_else(|e| {
            self.issue(format!("{e:#}"));
            vec![]
        });
        self.selected = fs::read_to_string(self.dir.join(ai::SETTING))
            .unwrap_or_default()
            .trim()
            .into();
        self.pending = false;
        self.status = "Ready to check for mod updates".into();
        self.stamp.clear();
        self.drive_installed = self.history("drive_installed");
        self.server_installed = self.history("server_installed");
        self.drive_key = self.history("drive_version");
    }
    fn history(&self, key: &str) -> String {
        get(&self.home, key)
            .and_then(|s| serde_json::from_str::<(PathBuf, String)>(&s).ok())
            .filter(|(dir, _)| dir == &self.dir)
            .map(|(_, s)| s)
            .unwrap_or_default()
    }
    fn remember(&mut self, key: &str, value: &str) {
        let encoded = serde_json::json!([self.dir, value]).to_string();
        self.report(save(&self.home, key, &encoded));
    }
    fn check_drive(&mut self) {
        if self.drive_checking {
            return;
        }
        self.drive_checking = true;
        let tx = self.tx.clone();
        thread::spawn(move || {
            let _ = tx.send(Event::Drive(drive::check()));
        });
    }
    fn full_download(&mut self, package: drive::Package) {
        self.scan_cancel.store(true, Ordering::Relaxed);
        self.scanning = false;
        self.meter = Default::default();
        self.busy = true;
        self.pausing = false;
        self.drive_installing = true;
        self.apply = false;
        self.status = "Starting Google Drive download…".into();
        self.cancel = Arc::default();
        let (dir, tx, cancel) = (self.dir.clone(), self.tx.clone(), self.cancel.clone());
        thread::spawn(move || {
            let result = resume::run(&dir, resume::DRIVE, &tx, &cancel, |_| {
                drive::install(&dir, package, &tx, &cancel)
            });
            let _ = tx.send(Event::DriveDone(package, result));
        });
    }
    fn quick_check(&mut self) {
        self.check_drive();
        self.pending = false;
        self.server_bytes = None;
        self.scanning = true;
        self.scan_cancel = Arc::default();
        let token = self.scan_cancel.clone();
        self.status = "Checking for game updates…".into();
        let (dir, home, tx) = (self.dir.clone(), self.home.clone(), self.tx.clone());
        thread::spawn(move || {
            let result = update::run(
                dir.clone(),
                home,
                update::Mode::Quick,
                tx.clone(),
                token.clone(),
            );
            let _ = tx.send(Event::Quick(dir, token, result));
        });
    }
    fn server_choice(&mut self) {
        if self.pending && !self.dir.join("age3m.exe").exists() {
            self.questions.push_back(Question::Server);
        } else {
            self.start();
        }
    }
    fn start(&mut self) {
        self.scan_cancel.store(true, Ordering::Relaxed);
        self.scanning = false;
        self.meter = Default::default();
        self.busy = true;
        self.pausing = false;
        self.apply = self.pending;
        if !self.apply {
            self.server_bytes = None;
        }
        self.status = "Connecting to abyssia.fr…".into();
        self.cancel = Arc::default();
        let (dir, home, apply, tx, cancel) = (
            self.dir.clone(),
            self.home.clone(),
            self.apply,
            self.tx.clone(),
            self.cancel.clone(),
        );
        thread::spawn(move || {
            let result = if apply {
                resume::run(&dir, resume::SERVER, &tx, &cancel, |attempt| {
                    update::run(
                        dir.clone(),
                        home.clone(),
                        update::Mode::Install(attempt),
                        tx.clone(),
                        cancel.clone(),
                    )
                })
            } else {
                update::run(dir, home, update::Mode::Check, tx.clone(), cancel)
            };
            tx.send(Event::Done(result)).ok();
        });
    }
    fn check_launcher(&mut self) {
        if self.checking {
            return;
        }
        self.checking = true;
        self.check_status = "Checking GitHub…".into();
        let tx = self.tx.clone();
        thread::spawn(move || {
            tx.send(Event::Release(release::check())).ok();
        });
    }
    fn events(&mut self, ctx: &Context) {
        while let Ok(ev) = self.rx.try_recv() {
            match ev {
                Event::Trust(id, answer) => {
                    if self.closing {
                        let _ = answer.send(false);
                    } else {
                        self.questions.push_back(Question::Trust(id, answer))
                    }
                }
                Event::RequirementStatus(msg) => {
                    self.record(msg.clone());
                    self.setup = Some(msg);
                }
                Event::RequirementDone(i, result) => {
                    self.setup = None;
                    self.requirements = checks();
                    self.art = launcher_art(ctx, &self.requirements);
                    let name = requirements::NAMES[i];
                    match result {
                        Err(e) => self.report(Err(e.context(format!("{name} setup failed")))),
                        Ok(true) => {
                            self.error = format!("Restart Windows to finish installing {name}.");
                            self.record(self.error.clone());
                        }
                        Ok(false) if self.requirements[i] => {
                            self.record(format!("{name} installed"))
                        }
                        Ok(false) => self.report(Err(anyhow::anyhow!(
                            "{name} setup finished but the requirement was not detected."
                        ))),
                    }
                }
                Event::Profile => self.issue("Run age3y.exe first to create your game profile."),

                Event::Release(result) => {
                    self.checking = false;
                    self.check_status = match result {
                        Ok(Some(r)) => {
                            let msg = format!("Launcher {} available", r.tag);
                            self.release = Some(r);
                            self.prompt = true;
                            msg
                        }
                        Ok(None) => {
                            self.release = None;
                            "Launcher is up to date".into()
                        }
                        Err(e) => {
                            self.issue(format!("GitHub: {e:#}"));
                            "GitHub check failed · see Logs".into()
                        }
                    };
                    self.record(self.check_status.clone());
                }
                Event::Installed(result) => {
                    self.installing = false;
                    match result {
                        Ok(()) => std::process::exit(0),
                        Err(e) => self.report(Err(e)),
                    }
                }
                Event::Transfer(sample) => {
                    if !self.cancel.load(Ordering::Relaxed) {
                        self.meter.push(sample);
                    }
                }
                Event::Progress(msg) => {
                    if self.cancel.load(Ordering::Relaxed) {
                        continue;
                    }
                    self.meter = Default::default();
                    self.status = msg;
                }
                Event::Estimate(dir, token, bytes) => {
                    if dir == self.dir && !token.load(Ordering::Relaxed) {
                        self.server_bytes = Some(bytes);
                        if self.busy {
                            continue;
                        }
                        self.pending = true;
                        self.status = "Game update available".into();
                    }
                }
                Event::ServerDate(dir, t) => {
                    if dir == self.dir {
                        self.stamp = drive::date(t);
                    }
                }
                Event::Drive(result) => {
                    self.drive_checking = false;
                    match result {
                        Ok(package) => {
                            let key = package.key();
                            self.drive_new = if self.drive_key.is_empty() {
                                get(&self.home, "drive_seen").is_some_and(|last| last != key)
                            } else {
                                self.drive_key != key
                            };
                            self.package = Some(package);
                            self.saved_downloads();
                            if get(&self.home, "drive_seen").is_none() {
                                self.report(save(&self.home, "drive_seen", &key));
                            }
                            self.record(format!(
                                "Google Drive: {} · {}",
                                drive::date(package.modified),
                                package.size()
                            ));
                        }
                        Err(e) => {
                            self.package = None;
                            self.issue(format!("Google Drive: {e:#}"))
                        }
                    }
                }
                Event::DriveDone(package, result) => {
                    self.busy = false;
                    self.drive_installing = false;
                    self.finish_download(resume::DRIVE, result.is_err());
                    match result {
                        Ok(n) => {
                            self.remember("drive_version", &package.key());
                            self.report(save(&self.home, "drive_seen", &package.key()));
                            self.remember("drive_installed", &drive::today());
                            self.drive_new = false;
                            self.record(format!("Google Drive installed {n} files"));
                            self.refresh();
                            if !self.scanning {
                                self.quick_check();
                            }
                        }
                        Err(e)
                            if self.cancel.load(Ordering::Relaxed)
                                && e.to_string() == "Cancelled" =>
                        {
                            self.record(if self.pausing {
                                "Drive download paused"
                            } else {
                                "Drive installation cancelled"
                            });
                            self.quick_check();
                        }
                        Err(e) => {
                            self.report(Err(e));
                            self.quick_check();
                        }
                    }
                }
                Event::Quick(folder, token, result) => {
                    if token.load(Ordering::Relaxed) {
                        continue;
                    }
                    self.scanning = false;
                    if self.drive_installing {
                        continue;
                    }
                    if self.dir != folder {
                        self.quick_check();
                        continue;
                    }
                    if result.is_err() {
                        self.server_bytes = None;
                        self.pending = false;
                    }
                    if matches!(result, Ok(0)) {
                        self.server_bytes = Some(0);
                    }
                    self.status = match result {
                        Ok(0) => "Your mod is up to date".into(),
                        Ok(_) => {
                            self.pending = true;
                            "Game update available".into()
                        }
                        Err(e) => {
                            self.issue(format!("Game update check: {e:#}"));
                            "Couldn’t check · try again".into()
                        }
                    };
                    self.record(self.status.clone());
                }
                Event::Done(result) => {
                    if self.apply {
                        self.finish_download(resume::SERVER, result.is_err());
                    }
                    self.busy = false;
                    if result.is_err() {
                        self.server_bytes = None;
                        self.pending = false;
                    } else if self.apply || matches!(result, Ok(0)) {
                        self.server_bytes = Some(0);
                    }
                    self.status = match result {
                        Ok(n) if self.apply => {
                            if n > 0 {
                                self.remember("server_installed", &drive::today());
                            }
                            let date = self.stamp.clone();
                            self.refresh();
                            self.stamp = date;
                            format!("Update complete · {n} files installed")
                        }
                        Ok(0) => {
                            self.pending = false;
                            "Your mod is up to date".into()
                        }
                        Ok(n) => {
                            self.pending = true;
                            format!("Update available · {n} files")
                        }
                        Err(e) => {
                            if self.cancel.load(Ordering::Relaxed) {
                                if self.pausing {
                                    "Server download paused"
                                } else {
                                    "Cancelled · completed files kept"
                                }
                                .into()
                            } else {
                                self.issue(format!("{e:#}"));
                                "Update failed · see Logs".into()
                            }
                        }
                    };
                    self.record(self.status.clone());
                    if self.pausing && !self.closing && self.server_paused {
                        self.quick_check();
                    }
                }
            }
        }
    }
    fn dialogs(&mut self, ctx: &Context) {
        let art = self.art.id();
        if let Some(question) = self.questions.front() {
            let answer = match question {
                Question::Recommend(package, bytes, partial) => {
                    let (package, bytes, partial) = (*package, *bytes, *partial);
                    let amount = if partial { "at least " } else { "" };
                    let message = format!(
                        "The server needs to download {amount}{} of changed files. The full Google Drive ZIP is {}.\n\nFor an update this large, Google Drive is usually faster. The server is best for smaller changes.\n\nChoose a download method or press Esc to cancel.",
                        drive::download_size(bytes),
                        package.size()
                    );
                    if let Some(choice) = dialog::choose(
                        ctx,
                        art,
                        "Google Drive recommended",
                        &message,
                        Some(("Google Drive", Some("Use server"))),
                    ) {
                        self.questions.pop_front();
                        match choice {
                            dialog::Choice::Primary => {
                                self.questions.push_back(Question::Drive(package))
                            }
                            dialog::Choice::Secondary => self.server_choice(),
                            dialog::Choice::Dismiss => {}
                        }
                    }
                    return;
                }

                Question::Trust(id, _) => dialog::show(
                    ctx,
                    art,
                    "Trust the update server?",
                    &format!(
                        "Before connecting to abyssia.fr, verify this fingerprint with the mod publisher.\n\n{id}\n\nOnly continue if it matches. The launcher will remember this server."
                    ),
                    Some(("Trust server", Some("Cancel"))),
                ),
                Question::Drive(package) => dialog::show(
                    ctx,
                    art,
                    "Google Drive download",
                    &format!(
                        "Download the full {} ZIP dated {} and replace matching mod files in this folder?\n\n{}\n\nClose the game first and allow about 3 GB of free space. Your AI selection and launcher settings will be kept.",
                        package.size(),
                        drive::date(package.modified),
                        self.dir.display()
                    ),
                    Some(("Download ZIP", Some("Cancel"))),
                ),
                Question::Server => dialog::show(
                    ctx,
                    art,
                    "Install Improvement Mod",
                    &format!(
                        "Download the mod files to this folder?\n\n{}",
                        self.dir.display()
                    ),
                    Some(("Install", Some("Cancel"))),
                ),
            };
            if let Some(allowed) = answer {
                match self.questions.pop_front().unwrap() {
                    Question::Trust(_, sender) => {
                        let _ = sender.send(allowed);
                    }
                    Question::Drive(package) if allowed => self.full_download(package),
                    Question::Server if allowed => self.start(),
                    _ => {}
                }
            }
        } else if let Some(message) = &self.setup {
            dialog::show(ctx, art, "System requirements", message, None);
        } else if self.installing {
            dialog::show(
                ctx,
                art,
                "Updating launcher",
                "The launcher will restart after the update is installed.",
                None,
            );
        } else if !self.error.is_empty() {
            let title = if self.error.starts_with("Restart Windows") {
                "Restart required"
            } else {
                "Launcher warning"
            };
            if dialog::show(ctx, art, title, &self.error, Some(("Close", None))).is_some() {
                self.error.clear();
            }
        } else if self.prompt && !self.busy && !self.closing {
            if let Some(r) = self.release.clone() {
                if let Some(approved) = dialog::show(
                    ctx,
                    art,
                    "Launcher update available",
                    &format!(
                        "Download {} from GitHub, install it and restart the launcher?",
                        r.tag
                    ),
                    Some(("Update now", Some("Later"))),
                ) {
                    self.prompt = false;
                    if approved {
                        self.installing = true;
                        let tx = self.tx.clone();
                        thread::spawn(move || {
                            tx.send(Event::Installed(release::install(r))).ok();
                        });
                    }
                }
            }
        }
    }
    fn main_ui(&mut self, ui: &mut Ui) {
        ui.painter().image(
            self.art.id(),
            rect(0., 0., 876., 579.),
            rect(0., 0., 1., 1.),
            C::WHITE,
        );
        // Use the blank panel texture behind the transparent high-resolution logo.
        let area = rect(42., 111., 369., 172.);
        ui.painter().image(
            self.art.id(),
            rect(57., 125., 345., 159.),
            rect(42. / 876., 125. / 579., 18. / 876., 159. / 579.),
            C::WHITE,
        );
        let size = self.banner.size_vec2();
        let scale = (area.width() / size.x).min(area.height() / size.y);
        ui.painter().image(
            self.banner.id(),
            Rect::from_center_size(area.center(), size * scale),
            rect(0., 0., 1., 1.),
            C::WHITE,
        );
        if ui
            .interact(rect(216., 10., 444., 61.), Id::new("drag"), Sense::drag())
            .drag_started()
        {
            ui.ctx().send_viewport_cmd(ViewportCommand::StartDrag)
        }
        let playable = self.dir.join("age3m.exe").is_file() && !self.busy;
        if !playable {
            ui.painter()
                .rect_filled(rect(32., 32., 175., 40.), 0., C::from_black_alpha(140));
        }
        if hit(ui, rect(30., 30., 179., 44.), "play")
            .on_hover_text(if playable {
                "Launch age3m.exe"
            } else {
                "Requires age3m.exe and no active update"
            })
            .clicked()
            && playable
        {
            match launch(&self.dir, &self.ip, &self.port) {
                Ok(()) => ui.ctx().send_viewport_cmd(ViewportCommand::Close),
                Err(e) => self.report(Err(e)),
            }
        }
        if hit(ui, rect(667., 30., 179., 44.), "exit").clicked() {
            self.request_exit(ui.ctx());
        }
        for i in 0..4 {
            let y = 366. + 38. * i as f32;
            let row = rect(49., y - 2., 345., 30.);
            if self.requirements[i] {
                ui.painter()
                    .rect_filled(rect(55., y + 4., 18., 18.), 1., C::from_gray(199));
                ui.painter().add(Shape::line(
                    vec![pos2(56., y + 12.), pos2(62., y + 18.), pos2(72., y + 6.)],
                    Stroke::new(3_f32, C::from_gray(85)),
                ));
                ui.interact(row, Id::new(("installed", i)), Sense::hover())
                    .on_hover_text("Installed");
                continue;
            }
            if hit(ui, row, &format!("req{i}"))
                .on_hover_text(if i == 0 {
                    "Click to enable DirectPlay"
                } else {
                    "Click to install. Missing setup files will be downloaded automatically."
                })
                .clicked()
                && !self.busy
            {
                self.setup = Some(format!("Preparing {}…", requirements::NAMES[i]));
                let (home, dir, tx) = (self.home.clone(), self.dir.clone(), self.tx.clone());
                thread::spawn(move || {
                    let result = requirements::install(&home, &dir, i, &tx);
                    let _ = tx.send(Event::RequirementDone(i, result));
                });
            }
        }
        let link = ui
            .scope_builder(
                UiBuilder::new()
                    .max_rect(rect(88., 510., 307., 25.))
                    .layout(Layout::left_to_right(Align::Center)),
                |ui| {
                    ui.add(egui::Link::new(
                        RichText::new(format!("Renderer: {}", RENDER[self.active_renderer]))
                            .color(GOLD)
                            .size(15.)
                            .underline(),
                    ))
                },
            )
            .inner;
        let hint = if self.active_renderer == 2 {
            format!("Click to change renderer in Settings.\n\n{DX11_HINT}")
        } else {
            "Click to change renderer in Settings.".to_owned()
        };
        if link.on_hover_text(hint).clicked() {
            self.settings = true;
        }
        ui.painter()
            .rect_filled(rect(473., 186., 325., 30.), 0., C::from_rgb(220, 193, 165));
        let current = if self.names.is_empty() {
            "AI archive missing"
        } else if self.selected.is_empty() {
            "Select an AI"
        } else {
            title(&self.selected).0
        };
        ui.painter().text(
            pos2(483., 201.),
            Align2::LEFT_CENTER,
            current,
            FontId::proportional(17.),
            BROWN,
        );
        let response =
            hit(ui, rect(473., 186., 353., 30.), "ai").on_hover_text(title(&self.selected).1);
        let popup = Id::new("ai-list");
        if response.clicked() && !self.busy {
            ui.memory_mut(|m| m.toggle_popup(popup))
        }
        egui::popup_below_widget(
            ui,
            popup,
            &response,
            egui::PopupCloseBehavior::CloseOnClickOutside,
            |ui| {
                ui.set_min_width(337.);
                for name in self.names.clone() {
                    let (display, info) = title(&name);
                    if ui
                        .selectable_label(self.selected == name, display)
                        .on_hover_text(format!("{name}\n{info}"))
                        .clicked()
                    {
                        ui.memory_mut(|m| m.close_popup());
                        match ai::switch(&self.dir, &name) {
                            Ok(()) => {
                                self.record(format!("Active AI: {name}"));
                                self.selected = name
                            }
                            Err(e) => self.report(Err(e)),
                        }
                    }
                }
                if self.names.is_empty() {
                    ui.label("Select a folder with ImpMod_AIs.zip.");
                }
            },
        );
        let panel = rect(483., 324., 334., 125.);
        ui.painter().image(
            self.art.id(),
            panel,
            rect(478. / 876., 320. / 579., 344. / 876., 20. / 579.),
            C::WHITE,
        );
        if self.busy {
            self.meter.draw(ui, &self.status);
            if !self.drive_installing {
                ui.interact(
                    rect(483., 324., 334., 62.),
                    Id::new("sftp-status"),
                    Sense::hover(),
                )
                .on_hover_text(update::server_url());
            }
            if !self.cancel.load(Ordering::Relaxed) {
                let can_pause = self.apply || self.drive_installing;
                if can_pause && button(ui, rect(495., 388., 145., 31.), "Pause") {
                    self.stop_download(true);
                }
                if button(
                    ui,
                    rect(if can_pause { 660. } else { 577. }, 388., 145., 31.),
                    "Cancel",
                ) {
                    self.stop_download(false);
                }
            }
        } else {
            let cached_date = self.stamp.clone();
            let latest = if cached_date.is_empty() {
                if self.scanning {
                    "Checking…"
                } else {
                    "Date unavailable"
                }
            } else {
                &cached_date
            };
            let drive_date = if self.drive_checking {
                "Checking…".to_owned()
            } else {
                self.package
                    .map(|p| drive::date(p.modified))
                    .unwrap_or("Unavailable".into())
            };
            let installed = |s: &str| {
                if s.is_empty() {
                    "No recorded install".into()
                } else {
                    format!("Last installed: {s} UTC")
                }
            };
            let server_size = match self.server_bytes {
                Some(bytes) if self.scanning => format!("At least {}", drive::download_size(bytes)),
                Some(bytes) => drive::download_size(bytes),
                None if self.scanning => "Calculating…".into(),
                None => "—".into(),
            };
            let drive_size = if self.drive_checking {
                "Checking…".into()
            } else {
                self.package
                    .map(|p| drive::download_size(p.bytes.saturating_sub(self.drive_saved)))
                    .unwrap_or_else(|| "—".into())
            };
            for (x, title, date, size, tip) in [
                (
                    564.,
                    "Server",
                    latest,
                    server_size,
                    format!(
                        "Changed files only. {}\n{}\nClick to recheck.",
                        self.status,
                        installed(&self.server_installed)
                    ),
                ),
                (
                    736.,
                    "Google Drive",
                    drive_date.as_str(),
                    drive_size,
                    format!(
                        "Full ZIP {}. {}\nClick to recheck.",
                        self.package.map(|p| p.size()).unwrap_or_default(),
                        installed(&self.drive_installed)
                    ),
                ),
            ] {
                label(ui, x, 335., title, 16., GOLD);
                label(ui, x, 353., date, 14., C::WHITE);
                label(ui, x, 370., &size, 14., GOLD);
                if hit(ui, rect(x - 78., 324., 156., 55.), title)
                    .on_hover_text(tip)
                    .clicked()
                {
                    if title == "Google Drive" {
                        self.check_drive()
                    } else if !self.scanning {
                        self.quick_check()
                    }
                }
            }
            ui.painter().line_segment(
                [pos2(650., 330.), pos2(650., 413.)],
                Stroke::new(1_f32, GOLD.gamma_multiply(0.45)),
            );
            let recommendation = self.package.filter(|p| {
                self.pending
                    && !self.drive_checking
                    && self.server_bytes.is_some_and(|bytes| p.recommended(bytes))
            });
            if !self.server_paused
                && ((self.scanning
                    && (!self.pending || (self.package.is_some() && recommendation.is_none())))
                    || (self.pending && self.drive_checking))
            {
                ui.put(
                    rect(490., 383., 148., 33.),
                    Spinner::new().size(20.).color(GOLD),
                );
            } else if button(
                ui,
                rect(490., 383., 148., 33.),
                if self.server_paused {
                    "Resume"
                } else if self.pending {
                    "Update game"
                } else if self.status.contains("up to date") || self.status.contains("complete") {
                    "Up to date"
                } else {
                    "Check again"
                },
            ) {
                if self.server_paused {
                    self.pending = true;
                    self.start();
                } else if let Some(package) = recommendation {
                    self.questions.push_back(Question::Recommend(
                        package,
                        self.server_bytes.unwrap_or_default(),
                        self.scanning,
                    ));
                } else {
                    self.server_choice();
                }
            }
            if self.drive_checking {
                ui.put(
                    rect(662., 383., 148., 33.),
                    Spinner::new().size(20.).color(GOLD),
                );
            } else if button(
                ui,
                rect(662., 383., 148., 33.),
                if self.package.is_none() {
                    "Retry check"
                } else if self.drive_paused {
                    "Resume"
                } else if recommendation.is_some() {
                    "Recommended"
                } else if self.drive_new {
                    "New ZIP"
                } else if self.dir.join("age3m.exe").is_file()
                    && self.package.is_some_and(|p| p.key() == self.drive_key)
                {
                    "Reinstall ZIP"
                } else {
                    "Full download"
                },
            ) {
                if let Some(package) = self.package {
                    if self.drive_paused {
                        self.full_download(package);
                    } else {
                        self.questions.push_back(Question::Drive(package));
                    }
                } else {
                    self.check_drive();
                }
            }
        }
        ui.painter().line_segment(
            [pos2(492., 424.), pos2(808., 424.)],
            Stroke::new(1_f32, GOLD.gamma_multiply(0.48)),
        );
        let version = concat!("Launcher v", env!("LAUNCHER_VERSION"));
        let status = &self.check_status;
        let link = ui.put(
            rect(478., 429., 344., 25.),
            egui::Link::new(
                RichText::new(format!("{version}  ·  {status}"))
                    .size(14.)
                    .color(GOLD)
                    .underline(),
            ),
        );
        if link
            .on_hover_text("Check GitHub for launcher updates")
            .clicked()
        {
            self.check_launcher();
        }
        if button(ui, rect(456., 489., 145., 36.), "Game folder") && !self.busy {
            if let Some(folder) = rfd::FileDialog::new()
                .set_directory(&self.dir)
                .pick_folder()
            {
                self.dir = folder;
                self.report(save(&self.home, "gamepath", &self.dir.to_string_lossy()));
                self.refresh();
                if !self.scanning {
                    self.quick_check();
                }
            }
        }
        if button(ui, rect(611., 489., 122., 36.), "Settings") {
            self.settings = true
        }

        let badge = if self.unread == 0 {
            "Logs".to_owned()
        } else if self.unread > 99 {
            "Logs 99+".into()
        } else {
            format!("Logs ({})", self.unread)
        };
        let bounds = rect(743., 489., 100., 36.);
        if button(ui, bounds, &badge) {
            self.logs = !self.logs;
            self.unread = 0;
        }
        if self.unread > 0 {
            ui.painter().circle(
                pos2(833., 495.),
                5.,
                C::from_rgb(255, 63, 49),
                Stroke::new(1_f32, C::WHITE),
            );
        }
        let path = self.dir.to_string_lossy();
        let area = rect(456., 528., 387., 40.);
        let mut job = egui::text::LayoutJob::simple(
            path.to_string(),
            FontId::proportional(13.),
            GOLD,
            area.width(),
        );
        job.halign = Align::Center;
        job.wrap.max_rows = 2;
        let layout = ui.painter().layout_job(job);
        let origin = area.center() - layout.rect.center().to_vec2();
        ui.painter().galley(origin, layout, GOLD);
        ui.interact(area, Id::new("game-path"), Sense::hover())
            .on_hover_text(path.as_ref());
    }
}
impl eframe::App for App {
    fn update(&mut self, ctx: &Context, _: &mut eframe::Frame) {
        self.events(ctx);
        if self.closing && !self.busy {
            ctx.send_viewport_cmd(ViewportCommand::Close);
            return;
        }
        if self.busy && ctx.input(|i| i.viewport().close_requested()) {
            self.request_exit(ctx);
        }

        if self.setup.is_some() || self.installing {
            ctx.request_repaint_after(Duration::from_millis(150));
            ctx.send_viewport_cmd(ViewportCommand::CancelClose);
        }
        ctx.request_repaint_after(Duration::from_millis(
            if self.busy || self.scanning || self.drive_checking {
                100
            } else {
                700
            },
        ));
        CentralPanel::default()
            .frame(Frame::NONE)
            .show(ctx, |ui| self.main_ui(ui));
        let mut open = self.settings;
        Window::new(
            RichText::new(concat!("Launcher settings · v", env!("LAUNCHER_VERSION")))
                .color(GOLD)
                .strong(),
        )
        .open(&mut open)
        .default_pos(pos2(212., 110.))
        .resizable(false)
        .show(ctx, |ui| {
            ui.set_min_width(400.);
            ui.colored_label(GOLD, "Rendering");
            ui.add_enabled_ui(!self.busy, |ui| {
                ui.horizontal(|ui| {
                    for (i, name) in RENDER.iter().enumerate() {
                        let option = ui.selectable_label(self.active_renderer == i, *name);
                        let option = if i == 2 {
                            option.on_hover_text(DX11_HINT)
                        } else {
                            option
                        };
                        if option.clicked() {
                            let r = render(&self.dir, i).and_then(|_| {
                                save(
                                    &self.home,
                                    "advanced_rendering",
                                    if i == 0 { "0" } else { "1" },
                                )?;
                                if i > 0 {
                                    save(&self.home, "d3d9_renderer", name)?
                                }
                                Ok(())
                            });
                            self.active_renderer = renderer(&self.dir);
                            self.report(r);
                        }
                    }
                })
            });
            ui.separator();
            ui.colored_label(GOLD, "Multiplayer address override");
            ui.horizontal(|ui| {
                ComboBox::from_id_salt("ip")
                    .selected_text(if self.ip.is_empty() {
                        "Automatic"
                    } else {
                        &self.ip
                    })
                    .show_ui(ui, |ui| {
                        ui.selectable_value(&mut self.ip, String::new(), "Automatic");
                        for addr in &self.ips {
                            ui.selectable_value(&mut self.ip, addr.clone(), addr);
                        }
                    });
                ui.label("Port");
                ui.add_enabled(
                    !self.ip.is_empty(),
                    TextEdit::singleline(&mut self.port)
                        .desired_width(65.)
                        .char_limit(5),
                );
            });
            ui.separator();

            ui.label(&self.check_status);
            if ui
                .add_enabled(!self.checking, Button::new("Check for launcher updates"))
                .clicked()
            {
                self.check_launcher();
            }
            if self.release.is_some() && ui.button("Update launcher").clicked() {
                self.prompt = true;
            }
            ui.hyperlink_to(
                "Launcher releases",
                "https://github.com/ageekhere/Improvement-Mod-Launcher/releases",
            );
            ui.label(self.dir.to_string_lossy().as_ref());
        });
        self.settings = open;
        let mut logs = self.logs;
        Window::new(RichText::new("Launcher logs").color(GOLD).strong())
            .open(&mut logs)
            .default_pos(pos2(55., 90.))
            .default_width(560.)
            .show(ctx, |ui| {
                ScrollArea::vertical()
                    .max_height(300.)
                    .stick_to_bottom(true)
                    .show(ui, |ui| {
                        for line in &self.log {
                            if line.starts_with("Error: ") {
                                ui.colored_label(C::from_rgb(255, 139, 119), line);
                            } else {
                                ui.label(line);
                            }
                        }
                    });
            });
        self.logs = logs;
        self.dialogs(ctx);
    }
}
fn main() -> eframe::Result {
    let img = image::load_from_memory(include_bytes!("../icon.ico"))
        .unwrap()
        .to_rgba8();
    let icon = IconData {
        width: img.width(),
        height: img.height(),
        rgba: img.into_raw(),
    };
    let options = eframe::NativeOptions {
        viewport: ViewportBuilder::default()
            .with_inner_size([876., 579.])
            .with_resizable(false)
            .with_decorations(false)
            .with_icon(icon),
        centered: true,
        ..Default::default()
    };
    eframe::run_native(
        "Improvement Mod Launcher",
        options,
        Box::new(|cc| Ok(Box::new(App::new(&cc.egui_ctx)))),
    )
}
