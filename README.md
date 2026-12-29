# Improvement-Mod-Launcher
Launcher for Age of Empires III: Improvement Mod (rewritten in Rust)

<img width="883" height="593" alt="image" src="https://github.com/user-attachments/assets/b653701b-943e-4f17-9299-dcf3c9c186f2" />

Age of Empires III: Improvement Mod Launcher — Command Your Empire with Ease!  
Step into a world of strategic mastery with the Age of Empires III: Improvement Mod Launcher, your all-in-one command center for managing the ultimate Age of Empires III Improvement Mod experience. Now rebuilt in **Rust** for faster startup, lower overhead, and fewer false-positive antivirus flags, this launcher empowers you to shape the battlefield before the first shot is fired.

Seamlessly check, download, and update the mod with a single click, ensuring you’re always at the cutting edge of enhancements. Customize your strategy by switching between different AI opponents, fine-tuning the challenge to your preference. Whether you seek performance boosts or compatibility tweaks, the launcher gives you full control—toggle the DirectX 12 wrapper, enable DirectPlay, install DirectX 9, MSXML4, and essential VC++ redistributables to optimize your game.

And when all is set, march into battle effortlessly: launch Age of Empires III directly from the launcher and witness history unfold with the best improvements at your command.

Take charge. Customize your empire. Conquer with confidence. The Age of Empires III: Improvement Mod Launcher is your gateway to the most refined AoE3 Improvement Mod experience yet!

## How to use
1. Install **Age of Empires III** (Asian Dynasties or Gold Edition). If you already have the game installed and want a separate copy, duplicate the game folder and rename it to `Age of Empires III Improvement Mod`.
2. Run `age3y.exe` once, then exit.
3. Download the latest archive from [Releases](https://github.com/ageekhere/Improvement-Mod-Launcher/releases) and extract the `.exe` into the same directory as `age3y.exe`.

> **Note:** Legacy Python / `auto-py-to-exe` builds are superseded by the Rust remake. If your antivirus still flags a custom or unsigned build, you can add a folder [exclusion](https://nitratine.net/blog/post/issues-when-using-auto-py-to-exe/#my-antivirus-detected-the-exe-as-a-virus) after verifying the release checksum.

## How to build for development
1. Clone or pull the repository (you can use [GitHub Desktop](https://desktop.github.com/download)).
2. Install the [Rust toolchain](https://rustup.rs/) (`rustc` and `cargo`) and ensure it is in your [Environment Variables](https://www.liquidweb.com/help-docs/adding-python-path-to-windows-10-or-11-path-environment-variable).
3. Run the launcher in development mode:
   ```bash
   cargo run
