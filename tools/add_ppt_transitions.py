from __future__ import annotations

import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path


TRANSITION = '<p:transition spd="med" advClick="1"><p:fade/></p:transition>'


def natural_slide_key(name: str) -> int:
    match = re.search(r"slide(\d+)\.xml$", name)
    return int(match.group(1)) if match else 0


def insert_transition(xml: str) -> str:
    xml = re.sub(r"\s*<p:transition\b[^>]*(?:/>|>.*?</p:transition>)", "", xml, flags=re.DOTALL)
    if "</p:clrMapOvr>" in xml:
        return xml.replace("</p:clrMapOvr>", f"</p:clrMapOvr>{TRANSITION}", 1)
    if "</p:cSld>" in xml:
        return xml.replace("</p:cSld>", f"</p:cSld>{TRANSITION}", 1)
    raise ValueError("slide xml does not contain p:cSld or p:clrMapOvr")


def patch_pptx(pptx_path: Path) -> int:
    if not pptx_path.exists():
        raise FileNotFoundError(pptx_path)

    slide_names: list[str] = []
    with zipfile.ZipFile(pptx_path, "r") as src:
        slide_names = sorted(
            [name for name in src.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", name)],
            key=natural_slide_key,
        )

    if not slide_names:
        raise ValueError("no slide xml files found in pptx")

    with tempfile.NamedTemporaryFile(delete=False, suffix=".pptx") as tmp_file:
        tmp_path = Path(tmp_file.name)

    try:
        with zipfile.ZipFile(pptx_path, "r") as src, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as dst:
            for item in src.infolist():
                data = src.read(item.filename)
                if item.filename in slide_names:
                    xml = data.decode("utf-8")
                    data = insert_transition(xml).encode("utf-8")
                dst.writestr(item, data)
        shutil.move(str(tmp_path), pptx_path)
    finally:
        if tmp_path.exists():
            tmp_path.unlink()

    return len(slide_names)


def main() -> None:
    if len(sys.argv) != 2:
        raise SystemExit("usage: python add_ppt_transitions.py <deck.pptx>")
    count = patch_pptx(Path(sys.argv[1]))
    print(f"patched {count} slides with fade transitions")


if __name__ == "__main__":
    main()
