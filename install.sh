#!/bin/bash
# Installer for Word (Windows 11 style) on Raspberry Pi
set -e
SRC="$(cd "$(dirname "$0")" && pwd)"
if [ "$(id -u)" = "0" ]; then
  echo "Run this as your normal user (not with sudo). It will ask for sudo when needed."
  exit 1
fi

echo "==> Installing packages"
sudo apt-get update || echo "   (apt update had errors, continuing)"
if ! sudo apt-get install -y python3-gi python3-gi-cairo gir1.2-gtk-3.0 gir1.2-gtksource-4 python3-docx fonts-crosextra-carlito fonts-crosextra-caladea fonts-liberation xdg-utils; then
  for p in python3-gi python3-gi-cairo gir1.2-gtk-3.0 gir1.2-gtksource-4 python3-docx fonts-crosextra-carlito fonts-crosextra-caladea fonts-liberation xdg-utils; do
    sudo apt-get install -y "$p" || echo "   (could not install $p)"
  done
fi
sudo apt-get install -y fonts-open-sans || echo "   (Open Sans font not available, using system font)"
for p in ; do
  sudo apt-get install -y "$p" || echo "   ($p not available, skipping)"
done

echo "==> Installing app"
sudo install -d /opt/pi-word
sudo install -m 644 "$SRC/pi_word.py" /opt/pi-word/pi_word.py
printf '#!/bin/sh\nexec /usr/bin/python3 /opt/pi-word/pi_word.py "$@"\n' | sudo tee /usr/local/bin/pi-word >/dev/null
sudo chmod 755 /usr/local/bin/pi-word

echo "==> Adding menu entry and icon"
sudo install -D -m 644 "$SRC/pi-word.svg" /usr/share/icons/hicolor/scalable/apps/pi-word.svg
sudo gtk-update-icon-cache -f -t /usr/share/icons/hicolor >/dev/null 2>&1 || true
sudo tee /usr/share/applications/pi-word.desktop >/dev/null <<'DESK'
[Desktop Entry]
Type=Application
Name=Word
GenericName=Word processor
Comment=Write documents and save them as .docx
Exec=pi-word %F
Icon=pi-word
Terminal=false
Categories=Office;WordProcessor;GTK;
MimeType=application/vnd.openxmlformats-officedocument.wordprocessingml.document;
StartupWMClass=pi-word
StartupNotify=true
DESK
sudo update-desktop-database -q /usr/share/applications 2>/dev/null || true

echo "==> Making Word the default app for its file types"
mkdir -p "$HOME/.config/pi-word"
for t in application/vnd.openxmlformats-officedocument.wordprocessingml.document; do
  old=$(xdg-mime query default "$t" 2>/dev/null || true)
  if [ -n "$old" ] && [ "$old" != "pi-word.desktop" ]; then
    echo "$t $old" >> "$HOME/.config/pi-word/old-defaults"
  fi
  xdg-mime default pi-word.desktop "$t" 2>/dev/null || true
done

# the file library comes from apt when Raspberry Pi OS has it, otherwise from pip
if ! /usr/bin/python3 -c "import docx" 2>/dev/null; then
  echo "==> Installing python-docx with pip (not available from apt)"
  sudo apt-get install -y python3-pip || true
  sudo /usr/bin/python3 -m pip install --break-system-packages python-docx || echo "   (could not install python-docx)"
fi

echo
echo "Done. Open Word from the menu or run: pi-word"
