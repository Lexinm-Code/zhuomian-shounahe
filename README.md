# Desktop Organizer v1.0.12

A floating desktop icon box for Windows. Double-click the desktop, the box pops up, drop your icons in.

| Feature | Description |
|---|---|
| 🎯 Double-click desktop to show | Global mouse hook. Double-click any empty desktop area (not an icon) to open the box |
| ⚡ Edge activation | Stick the window to a screen edge and only that edge triggers it. Stays quiet in fullscreen games |
| 🖱️ Auto hide | The box hides itself after the mouse leaves |
| 📌 Pin window | Pin button in the title bar keeps the box visible while dragging icons |
| 🗂️ Single-column categories | All / Documents / Images / Videos / Music / Software / Archives / Others. Create your own from the "+ New" entry |
| 🌐 "All" overview | See every category on one page. Dropped files are sorted automatically |
| 🤖 Auto classify by type | Dropped files go into an existing category by extension. No categories are created silently |
| 🔍 Search filter | Type in the search box to filter icons instantly |
| 🖼️ Image thumbnails | Image files show their real content. System icons are normalized to the same size |
| 💬 Hover details | Hover an icon to see file information |
| ↕️ Drag to reorder | Drag icons to reorder them. Drop on empty space to move to the end |
| 🧲 Drop to collect | Icons dragged in from the desktop disappear from it (the file is moved). Restore with the right-click menu |
| 🗑️ Right-click delete | Deletes go to the recycle bin and can be restored |
| 📐 8-way resize | Drag any edge or corner. Size is remembered |
| 🖱️ Drag anywhere | Hold any empty area of the window to move it |
| 🎨 Five themes | Dark / Light / Glass / Celadon / Warm Sand |
| 📏 Spacing slider | Adjust icon spacing (0-30 px) in settings with live preview |
| 🧹 Desktop auto-collect | When enabled, loose desktop files are moved into the box and sorted by type. Folders and the launcher itself are never touched |
| 🔊 Sound feedback | Click / double-click / drop sounds, can be turned off |
| ⚙️ Settings dialog | Open from the tray menu or the gear button. Window size, spacing, theme, autostart, auto-collect |
| 🖥️ Context menu | Open / Open file location / Open install folder / Properties / Restore position / Delete |
| 🚀 Autostart | Registry `HKCU\Run`, no admin rights required |
| ℹ️ About | Version info and contact from the tray menu |
| ☕ Support | WeChat / Alipay from the tray menu or the coffee button |

## Run from source

```bat
start.bat
```

Requires Python 3 with PySide6 (or PyQt6, depending on your environment).

## Build

```bat
pyinstaller --noconsole --icon assets/icons/app.ico src/desk_organizer.py
```

## License

GPL-3.0
