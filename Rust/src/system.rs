use anyhow::{Result, bail, ensure};
use std::{
    env, fs,
    os::windows::process::CommandExt,
    path::{Path, PathBuf},
    process::Command,
};
pub fn powershell_path() -> Result<PathBuf> {
    let root =
        env::var_os("SystemRoot").ok_or_else(|| anyhow::anyhow!("Missing Windows directory"))?;
    Ok(PathBuf::from(root).join("System32/WindowsPowerShell/v1.0/powershell.exe"))
}
pub fn powershell(script: &str, vars: &[(&str, &str)]) -> Result<String> {
    let mut cmd = Command::new(crate::system::powershell_path()?);
    cmd.env_remove("PSModulePath").creation_flags(0x08000000).args(["-NoProfile","-NonInteractive","-Command",&format!("$ErrorActionPreference='Stop';[Console]::OutputEncoding=[Text.UTF8Encoding]::new();{script}")]);
    for (k, v) in vars {
        cmd.env(k, v);
    }
    let out = cmd.output()?;
    ensure!(
        out.status.success(),
        "{}",
        String::from_utf8_lossy(&out.stderr).trim()
    );
    Ok(String::from_utf8_lossy(&out.stdout).trim().to_owned())
}
pub fn home() -> PathBuf {
    let exe = env::current_exe().unwrap();
    let base = exe.parent().unwrap();
    base.ancestors()
        .take(4)
        .find(|p| p.join("ImprovementModLauncher.ini").exists() || p.join("age3m.exe").exists())
        .unwrap_or(base)
        .to_owned()
}
pub fn get(home: &Path, key: &str) -> Option<String> {
    let s = fs::read_to_string(home.join("ImprovementModLauncher.ini")).ok()?;
    s.lines()
        .filter_map(|l| l.split_once('='))
        .find(|(k, _)| k.trim().eq_ignore_ascii_case(key))
        .map(|(_, v)| v.trim().to_owned())
}
pub fn save(home: &Path, key: &str, value: &str) -> Result<()> {
    let path = home.join("ImprovementModLauncher.ini");
    let s = if path.try_exists()? {
        fs::read_to_string(&path)?
    } else {
        "[USERINFO]\n".into()
    };
    let mut lines: Vec<_> = s.lines().map(String::from).collect();
    let row = format!("{key} = {value}");
    if let Some(l) = lines.iter_mut().find(|l| {
        l.split_once('=')
            .is_some_and(|(k, _)| k.trim().eq_ignore_ascii_case(key))
    }) {
        *l = row
    } else {
        lines.push(row)
    }
    fs::write(path, lines.join("\r\n") + "\r\n")?;
    Ok(())
}
pub fn launch(dir: &Path, ip: &str, port: &str) -> Result<()> {
    let exe = dir.join("age3m.exe");
    ensure!(exe.is_file(), "Select the folder containing age3m.exe");
    let args = if ip.is_empty() {
        "arg1".into()
    } else {
        let p = port.parse::<u16>()?;
        ensure!(p > 0, "Port must be 1–65535");
        format!(
            "OverrideAddress=\"{}\" OverridePort=\"{p}\"",
            ip.parse::<std::net::Ipv4Addr>()?
        )
    };
    powershell(
        "Start-Process -FilePath $env:GAME_EXE -WorkingDirectory $env:GAME_DIR -ArgumentList $env:GAME_ARGS -Verb RunAs",
        &[
            ("GAME_EXE", &exe.to_string_lossy()),
            ("GAME_DIR", &dir.to_string_lossy()),
            ("GAME_ARGS", &args),
        ],
    )?;
    Ok(())
}
pub const RENDER: [&str; 3] = ["DirectX 9", "Vulkan", "DirectX 11"];
const DLL: [&str; 3] = ["D3D9.dll", "D3D9.dll_DXVK", "D3D9.dll_DX11"];
pub fn renderer(dir: &Path) -> usize {
    if dir.join(DLL[0]).exists() {
        for i in 1..3 {
            if !dir.join(DLL[i]).exists() && dir.join(DLL[3 - i]).exists() {
                return i;
            }
        }
    }
    0
}
pub fn render(dir: &Path, choice: usize) -> Result<()> {
    let active = dir.join(DLL[0]);
    let old = renderer(dir);
    if old == 0 && active.exists() {
        bail!("Unrecognized D3D9.dll. Left it unchanged.")
    }
    if old == choice {
        return Ok(());
    }
    let target = dir.join(DLL[choice]);
    if choice != 0 {
        ensure!(target.is_file(), "Missing {}", DLL[choice]);
    }
    let parked = dir.join(DLL[old]);
    if old != 0 {
        fs::rename(&active, &parked)?
    }
    if choice != 0 {
        if let Err(err) = fs::rename(target, &active) {
            if old != 0 {
                fs::rename(parked, active)?
            }
            return Err(err.into());
        }
    }
    Ok(())
}
pub fn checks() -> [bool; 4] {
    let w = PathBuf::from(env::var_os("WINDIR").unwrap_or_default());
    let sys = w.join("SysWOW64");
    let all = |names: &[&str]| names.iter().all(|n| sys.join(n).is_file());
    [
        sys.join("dplayx.dll").exists() && sys.join("dpnet.dll").exists(),
        all(&["d3dx9_25.dll", "d3dx9_43.dll"]),
        all(&["msxml4.dll", "msxml4r.dll"]),
        all(&["msvcp140.dll", "vcruntime140.dll"]),
    ]
}
#[cfg(test)]
#[test]
fn renderer_round_trip() -> Result<()> {
    let dir = env::temp_dir().join(format!(
        "render-{}",
        std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)?
            .as_nanos()
    ));
    fs::create_dir(&dir)?;
    for name in &DLL[1..] {
        fs::write(dir.join(name), name)?;
    }
    for i in [1, 2, 0] {
        render(&dir, i)?;
        assert_eq!(renderer(&dir), i);
    }
    for name in &DLL[1..] {
        assert_eq!(fs::read_to_string(dir.join(name))?, *name);
    }
    fs::remove_dir_all(dir)?;
    Ok(())
}
