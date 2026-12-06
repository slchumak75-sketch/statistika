"""Генерирует ресурс версии для PyInstaller из общей версии Statistika."""

from pathlib import Path
import sys

from statistika.version import VERSION


def write_version_info(path: Path) -> None:
    file_version = VERSION + ".0"
    parts = tuple(int(part) for part in file_version.split("."))
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(f"""VSVersionInfo(
    ffi=FixedFileInfo(filevers={parts}, prodvers={parts},
                      mask=0x3f, flags=0, OS=0x40004, fileType=1, subtype=0, date=(0, 0)),
    kids=[StringFileInfo([StringTable('040904B0', [
        StringStruct('FileDescription', 'Statistika'),
        StringStruct('FileVersion', '{file_version}'),
        StringStruct('OriginalFilename', 'Statistika.exe'),
        StringStruct('ProductName', 'Statistika'),
        StringStruct('ProductVersion', '{VERSION}')
    ])]), VarFileInfo([VarStruct('Translation', [1033, 1200])])]
)
""", encoding="utf-8")


if __name__ == "__main__":
    write_version_info(Path(sys.argv[1]))
