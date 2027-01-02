# Shortcuterie

A Windows shortcut (.lnk) creation tool that can embed custom icons directly inside shortcut files using **NTFS Alternate Data Streams**.
> **How does it work?** See the [Documentation](Documentation.md)

![Windows 7](https://img.shields.io/badge/Windows-7%2B-blue?logo=windows)
![PowerShell 2.0](https://img.shields.io/badge/PowerShell-2.0%2B-blue?logo=powershell)

<img width="840" height="540" alt="Capture d&#39;écran 2026-07-07 191829" src="https://github.com/user-attachments/assets/6993fdbe-2454-4453-a131-5d7173271734" />

## Features

- **ADS Icon Embedding** - Icon stored __inside__ the .lnk
- **Standard Icon Reference** - Traditional mode pointing to an .ico/.exe/.dll on disk
- **Special Targets Support** - Create shortcuts to UWP apps, .cpl, .msc, URL, with their correct (or custom) icon
- **Drag & Drop Zones** - Drag & drop files onto specific zones with visual highlighting
- **Taskbar Pinning** - Pin any shortcut directly to the taskbar
- **Run as Administrator** - One box for programs, scripts, consoles and apps
- **Auto Target/Args Split** - Paste a full command line and it splits target from arguments automatically
- **Single .bat File** - No installation, no dependencies.

## Requirements

- Windows 7+
- PowerShell 2.0+
- NTFS or ReFS filesystem (for injected icons)

## Usage

1. Download `Shortcuterie.bat`
2. Double-click to run
3. Set your icon source (drag a file, paste Base64, or keep the target's default icon)
4. Fill in the target path and optional fields
5. Choose where to save the .lnk (*shortcut location*)
6. Click **Create Shortcut**

### Drag & Drop

The entire window is a drop target with zone-based routing:

| Drop Zone | Behavior |
|-----------|----------|
| **Left panel** (Icon Source) | Choose an icon from any file |
| **Target field** | Sets the target path. Dropping a .lnk extracts its target, args, working dir, description and AUMID; a .url gives its URL |
| **Working Directory field** | Sets the working directory from the dropped file/folder location |
| **Shortcut Location field** | Sets the save path. A dropped folder receives the shortcut, named after the target. Dropping an existing .lnk or .url imports all its fields for editing |

### Icon Embedding Modes

| Mode | How it works | Trade-off |
|------|-------------|-----------|
| **Embed (ADS)** | Icon binary stored inside the .lnk as an NTFS Alternate Data Stream | Lost if copied to FAT32/exFAT/cloud storage |
| **Standard Path** | Shortcut points to an .ico/.exe/.dll on disk | Breaks if the referenced file is moved or deleted |
| **Target Default** | No custom icon - Windows assigns based on the target type | Same behavior as a normal Explorer-created shortcut |

### Taskbar Pinning

Click **Pin to Taskbar** to add the shortcut into the taskbar. This works for executables, UWP apps, Control Panel applets, consoles, documents, scripts, folders and URLs. When the shortcut is already pinned, the button reads **Update Pin** and updates the pinned item in place, icon included, and keeps what was set on it (shortcut key, window size...). It pins what the fields show, whether or not the shortcut was saved. A program Windows replaces with a Store app (Notepad, Calculator) is pinned as that app: one button, lit when it runs.

### Run as Administrator

Tick **Run as admin** and Windows starts the target as administrator, from the shortcut as well as from its pin. This works for programs, `.bat`, `.cmd`, `.msc`, `.cpl` and many apps (Terminal, Paint...). The box is greyed out for what Windows cannot run as administrator: documents, pictures, `.ps1` files, folders, web addresses. For these, choose a program as the target and the file as its argument.

### Updates

A blue dot on **About** tells that a new version is available: the **Update** button of that window installs it in place of the file you use, and starts it again. Your shortcuts and your pin go on working.

You can also open a new `Shortcuterie.bat` from any folder: the older one that your Start Menu shortcut or your pin opens is then replaced too. If it is gone or cannot be written, they open the new file instead.

Shortcuterie asks GitHub for its latest version once a day at most, and sends nothing about you. Only a file signed by the author is installed.

## Limitations

- ADS icon embedding requires NTFS (or ReFS). Icons are silently broken when copying to FAT32, exFAT, or most cloud-synced folders.
- Normal copy/cut-paste of a shortcut will preserve injected icon. But if a tool handles the operation, the icon can break depending on how this tool works.

## License

Partially open source - enterprise or commercial usage of the Taskbar Pinning Module requires a paid license. See [LICENSE](LICENSE) for details.
