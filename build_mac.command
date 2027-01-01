#!/bin/bash
set -euo pipefail
cd "$(dirname "$0")"
ICON=""
if [ -f icon.png ]; then ICON="--icon icon.png"; fi
python3 -m venv .build-env
source .build-env/bin/activate
pip install --upgrade pip
pip install PySide6 Pillow pillow-heif imageio-ffmpeg python-docx mammoth striprtf pyinstaller
pyinstaller --noconfirm --clean --windowed --name Converter $ICON \
  --add-data "locales:locales" --add-data "LICENSE.txt:." --collect-all imageio_ffmpeg --collect-all pillow_heif --collect-all docx --collect-all mammoth \
  --osx-bundle-identifier local.tools.converter converter.py
rm -rf dmg Converter.dmg
mkdir dmg
cp -R dist/Converter.app dmg/
if [ -f LICENSE.txt ]; then cp LICENSE.txt dmg/; fi
ln -s /Applications dmg/Applications
hdiutil create -volname Converter -srcfolder dmg -ov -format UDZO Converter.dmg
rm -rf dmg
echo "Готово: $(pwd)/Converter.dmg"
open -R Converter.dmg
