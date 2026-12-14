"""Build a clean standalone .vsix package for PowerPoint Native Viewer."""

import json
import os
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
PKG = json.loads((ROOT / "package.json").read_text(encoding="utf-8"))

DIST_DIR = ROOT / "dist"
DIST_DIR.mkdir(parents=True, exist_ok=True)
VSIX_PATH = DIST_DIR / f"{PKG['name']}-{PKG['version']}.vsix"

INCLUDE_FILES = [
    "package.json",
    "README.md",
    "LICENSE",
    "extension.js",
]
INCLUDE_DIRS = [
    "lib",
    "media",
]

CONTENT_TYPES_XML = """<?xml version="1.0" encoding="utf-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension=".json" ContentType="application/json" />
  <Default Extension=".js" ContentType="application/javascript" />
  <Default Extension=".css" ContentType="text/css" />
  <Default Extension=".png" ContentType="image/png" />
  <Default Extension=".svg" ContentType="image/svg+xml" />
  <Default Extension=".md" ContentType="text/markdown" />
  <Default Extension=".vsixmanifest" ContentType="text/xml" />
  <Override PartName="/extension/LICENSE" ContentType="text/plain" />
</Types>"""

MANIFEST_XML = f"""<?xml version="1.0" encoding="utf-8"?>
<PackageManifest Version="2.0.0" xmlns="http://schemas.microsoft.com/developer/vsx-schema/2011" xmlns:d="http://schemas.microsoft.com/developer/vsx-schema-design/2011">
  <Metadata>
    <Identity Language="en-US" Id="{escape(PKG['name'])}" Version="{escape(PKG['version'])}" Publisher="{escape(PKG['publisher'])}" />
    <DisplayName>{escape(PKG['displayName'])}</DisplayName>
    <Description xml:space="preserve">{escape(PKG['description'])}</Description>
    <Categories>Visualization,Other</Categories>
    <Icon>extension/media/icon.png</Icon>
    <License>extension/LICENSE</License>
  </Metadata>
  <Installation>
    <InstallationTarget Id="Microsoft.VisualStudio.Code" />
  </Installation>
  <Dependencies />
  <Assets>
    <Asset Type="Microsoft.VisualStudio.Code.Manifest" Path="extension/package.json" Addressable="true" />
    <Asset Type="Microsoft.VisualStudio.Services.Icons.Default" Path="extension/media/icon.png" Addressable="true" />
    <Asset Type="Microsoft.VisualStudio.Services.Content.Details" Path="extension/README.md" Addressable="true" />
    <Asset Type="Microsoft.VisualStudio.Services.Content.License" Path="extension/LICENSE" Addressable="true" />
  </Assets>
</PackageManifest>"""


def build_vsix() -> Path:
    with zipfile.ZipFile(VSIX_PATH, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES_XML)
        zf.writestr("extension.vsixmanifest", MANIFEST_XML)

        for rel in INCLUDE_FILES:
            src = ROOT / rel
            if src.is_file():
                zf.write(src, f"extension/{rel}")

        for folder in INCLUDE_DIRS:
            base = ROOT / folder
            if not base.is_dir():
                continue
            for dirpath, _, filenames in os.walk(base):
                for fn in sorted(filenames):
                    full = Path(dirpath) / fn
                    rel = full.relative_to(ROOT).as_posix()
                    zf.write(full, f"extension/{rel}")

    print(f"Built VSIX: {VSIX_PATH} ({VSIX_PATH.stat().st_size} bytes)")
    return VSIX_PATH


if __name__ == "__main__":
    build_vsix()
