# pi-word

A Windows 11 style word processor for the Raspberry Pi (built for the Pi 5, works on other Pis running Raspberry Pi OS). It opens and saves real **.docx** files, which open in Microsoft Office, Google Docs/Sheets/Slides and LibreOffice. Native GTK app with the Windows 11 dark look, like the other Pi apps.

![Word](screenshots/word.png)

## Features

- **Ribbon** with Home, Insert, Layout and View tabs, plus Save, Undo and Redo in the title bar
- **Fonts and sizes**, bold, italic, underline, strikethrough, text color, highlight and clear formatting
- **Styles**: Normal, Title, Heading 1-3 and Quote (headings show up as headings in Office too)
- **Bullets and numbering** (Enter on an empty item ends the list), left, center, right and justified alignment
- **Pictures**, **tables** and **page breaks** (Ctrl+Enter), date and time, symbols
- **Page setup**: Letter, A4 or Legal, with normal, narrow or wide margins, shown as a white page
- **Find and replace** (Ctrl+F, Ctrl+H), **word count**, page count and zoom in the status bar
- **Export as PDF**, and plain .txt open/save
- Calibri and Cambria documents use the matching free fonts (Carlito and Caladea), so the layout looks the same as in Office

![insert](screenshots/insert.png)

## Install

In a terminal on the Pi (as your normal user, not with sudo):

```
git clone https://github.com/wvfouram/pi-word.git && bash pi-word/install.sh
```

Then open **Word** from the menu, or run `pi-word`.

Becomes the default app for .docx files. Uninstalling puts the previous app back.

To update later:

```
cd ~/pi-word && git pull && bash install.sh
```

## Keyboard shortcuts

| Keys | Action |
|---|---|
| Ctrl+N / Ctrl+O | New / Open |
| Ctrl+S / Ctrl+Shift+S | Save / Save as |
| Ctrl+P | Export as PDF |
| Ctrl+B / I / U | Bold / Italic / Underline |
| Ctrl+L / E / R / J | Align left / center / right / justify |
| Ctrl+Enter | Page break |
| Ctrl+F / Ctrl+H | Find / Replace |
| Ctrl+Z / Ctrl+Y | Undo / Redo |
| Ctrl+Plus / Minus | Zoom |

## Uninstall

```
bash pi-word/uninstall.sh
```

## License

MIT

This is an independent hobby project. It is not made by, affiliated with or endorsed by Microsoft. Word, Excel and PowerPoint are trademarks of Microsoft.
