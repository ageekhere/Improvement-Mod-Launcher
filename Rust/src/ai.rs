use anyhow::{Context, Result, ensure};
use std::{
    fs::{self, File},
    io,
    path::Path,
};
use zip::ZipArchive;

pub const SETTING: &str = "ImpMod_AISetting";
pub fn valid(s: &str) -> bool {
    !s.is_empty()
        && !s.ends_with(['.', ' '])
        && !s.contains(['\\', '/', ':', '*', '?', '"', '<', '>', '|'])
        && !s.chars().any(char::is_control)
}
fn archive(dir: &Path) -> Result<ZipArchive<File>> {
    Ok(ZipArchive::new(
        File::open(dir.join("ImpMod_AIs.zip")).context("Cannot open ImpMod_AIs.zip")?,
    )?)
}
pub fn choices(dir: &Path) -> Result<Vec<String>> {
    let z = archive(dir)?;
    let mut names: Vec<_> = z
        .file_names()
        .filter_map(|n| n.split_once('/'))
        .filter(|(a, b)| valid(a) && !b.ends_with('/') && !b.is_empty())
        .map(|(a, _)| a.to_owned())
        .collect();
    names.sort();
    names.dedup();
    ensure!(!names.is_empty(), "No AI folders in archive");
    Ok(names)
}
pub fn switch(dir: &Path, name: &str) -> Result<()> {
    let names = choices(dir)?;
    ensure!(names.iter().any(|n| n == name), "Unknown AI");
    let setting = dir.join(SETTING);
    let old = match fs::read_to_string(&setting) {
        Ok(s) => s.trim().to_owned(),
        Err(e) if e.kind() == io::ErrorKind::NotFound => String::new(),
        Err(e) => return Err(e.into()),
    };
    let live = dir.join("AIM");
    if live.is_dir() && old == name {
        return Ok(());
    }
    let store = dir.join("ImpMod_AI_Backups");
    fs::create_dir_all(&store)?;
    ensure!(
        !store.symlink_metadata()?.is_symlink() && !setting.is_symlink(),
        "Unexpected link in AI paths"
    );
    let mut parked = store.join(if names.contains(&old) {
        &old
    } else {
        "_original"
    });
    for i in 1.. {
        if !parked.try_exists()? {
            break;
        }
        parked = store.join(format!("_saved_{i}"))
    }
    let mut next = store.join(name);
    if !next.try_exists()? {
        let mut z = archive(dir)?;
        for i in 1.. {
            next = store.join(format!("_extract_{i}"));
            if !next.try_exists()? {
                break;
            }
        }
        fs::create_dir(&next)?;
        let mut count = 0;
        for i in 0..z.len() {
            let mut item = z.by_index(i)?;
            if item.is_dir() {
                continue;
            }
            let Some(rel) = item.name().strip_prefix(&format!("{name}/")) else {
                continue;
            };
            let mut parts = rel.split('/').peekable();
            if parts.peek().is_some_and(|s| s.eq_ignore_ascii_case("AIM")) {
                parts.next();
            }
            let mut out = next.clone();
            for part in parts {
                ensure!(valid(part), "Unsafe AI archive path");
                out.push(part)
            }
            ensure!(out != next, "Empty file name");
            fs::create_dir_all(out.parent().unwrap())?;
            let mut file = File::create_new(out)?;
            io::copy(&mut item, &mut file)?;
            count += 1;
        }
        ensure!(count > 0, "Empty AI package");
    }
    ensure!(
        next.is_dir() && !next.is_symlink(),
        "Invalid saved AI folder"
    );
    let had = live.try_exists()?;
    if had {
        ensure!(live.is_dir() && !live.is_symlink(), "Unexpected AIM path");
        fs::rename(&live, &parked)?
    }
    if let Err(e) = fs::rename(&next, &live) {
        if had {
            fs::rename(&parked, &live)?
        }
        return Err(e.into());
    }
    if let Err(e) = fs::write(&setting, name) {
        fs::rename(&live, &next)?;
        if had {
            fs::rename(&parked, &live)?
        }
        return Err(e.into());
    }
    Ok(())
}

#[cfg(test)]
#[test]
fn round_trip() -> Result<()> {
    let dir = std::env::temp_dir().join(format!(
        "iml-test-{}",
        std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)?
            .as_nanos()
    ));
    fs::create_dir(&dir)?;
    fs::copy("../ImpMod_AIs.zip", dir.join("ImpMod_AIs.zip"))?;
    let list = choices(&dir)?;
    for n in &list {
        switch(&dir, n)?;
        fs::write(dir.join("AIM/custom.txt"), n)?;
    }
    for n in &list {
        switch(&dir, n)?;
        assert_eq!(fs::read_to_string(dir.join("AIM/custom.txt"))?, *n);
    }
    assert!(switch(&dir, "../escape").is_err());
    fs::remove_dir_all(dir)?;
    Ok(())
}
