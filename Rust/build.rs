fn main() {
    let major = env!("CARGO_PKG_VERSION_MAJOR");
    let minor = env!("CARGO_PKG_VERSION_MINOR");
    let patch = env!("CARGO_PKG_VERSION_PATCH");
    let version = format!("{major}.{minor:0>2}");
    println!("cargo:rustc-env=LAUNCHER_VERSION={version}");
    println!("cargo:rerun-if-changed=icon.ico");
    if std::env::var("CARGO_CFG_TARGET_ENV").as_deref() == Ok("gnu") {
        use std::{
            io::Write,
            process::{Command, Stdio},
        };
        let out = std::path::PathBuf::from(std::env::var_os("OUT_DIR").unwrap()).join("icon.o");
        let mut child = Command::new("windres")
            .args(["-J", "rc", "-O", "coff", "-o"])
            .arg(&out)
            .stdin(Stdio::piped())
            .spawn()
            .unwrap();
        writeln!(
            child.stdin.take().unwrap(),
            r#"1 ICON "icon.ico"
1 VERSIONINFO
FILEVERSION {major},{minor},{patch},0
PRODUCTVERSION {major},{minor},{patch},0
FILEOS 0x40004
FILETYPE 1
BEGIN
 BLOCK "StringFileInfo"
 BEGIN
  BLOCK "040904B0"
  BEGIN
   VALUE "FileDescription", "Improvement Mod Launcher\0"
   VALUE "ProductName", "Improvement Mod Launcher\0"
   VALUE "FileVersion", "{version}\0"
   VALUE "ProductVersion", "{version}\0"
   VALUE "OriginalFilename", "Improvement Mod Launcher.exe\0"
  END
 END
 BLOCK "VarFileInfo"
 BEGIN
  VALUE "Translation", 0x409, 1200
 END
END"#
        )
        .unwrap();
        assert!(child.wait().unwrap().success());
        println!("cargo:rustc-link-arg={}", out.display());
        return;
    }
    let mut resource = winresource::WindowsResource::new();
    resource
        .set_icon("icon.ico")
        .set("FileVersion", &version)
        .set("ProductVersion", &version)
        .set("ProductName", "Improvement Mod Launcher")
        .set("FileDescription", "Improvement Mod Launcher");
    resource.compile().expect("Failed to embed Windows icon");
}
