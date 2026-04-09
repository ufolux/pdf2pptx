from __future__ import annotations

import re
import shutil
from copy import deepcopy
from pathlib import Path
from typing import Iterable

from pptx import Presentation


def _pick_layout(dest_prs: Presentation, preferred_index: int = 6):
    """Pick a usable slide layout, preferring blank-like index when available."""
    layouts = dest_prs.slide_layouts
    if len(layouts) == 0:
        raise ValueError("Destination presentation has no slide layouts.")

    if preferred_index < len(layouts):
        return layouts[preferred_index]

    return layouts[0]


def _copy_slide(source_slide, dest_prs: Presentation, layout_index: int = 6) -> None:
    """Copy one slide's shapes into a new slide in destination presentation.

    Notes:
    - Prefers blank layout index 6 when available, otherwise falls back safely.
    - Deep-copies shape XML elements to avoid mutating source presentation.
    """
    dest_layout = _pick_layout(dest_prs, preferred_index=layout_index)
    dest_slide = dest_prs.slides.add_slide(dest_layout)
    for shape in source_slide.shapes:
        new_el = deepcopy(shape.element)
        dest_slide.shapes._spTree.insert_element_before(new_el, "p:extLst")


def _safe_stem(name: str) -> str:
    name = re.sub(r"[^\w\-. ]+", "_", name).strip()
    return name or "slide"


def _remove_default_first_slide_if_present(prs: Presentation) -> None:
    """Remove the first default slide if one exists."""
    if len(prs.slides) == 0:
        return

    slide_id = prs.slides._sldIdLst[0]
    prs.part.drop_rel(slide_id.rId)
    prs.slides._sldIdLst.remove(slide_id)


def _remove_slide_by_index(prs: Presentation, idx: int) -> None:
    """Remove slide by index while keeping package relationships consistent."""
    slide_id = prs.slides._sldIdLst[idx]
    prs.part.drop_rel(slide_id.rId)
    prs.slides._sldIdLst.remove(slide_id)


def split_pptx(input_path: str | Path, output_dir: str | Path) -> list[Path]:
    """Split input PPTX into N single-slide PPTX files.

    Strategy: copy original PPTX and remove non-target slides,
    so slide masters/themes/layouts are preserved.
    """
    input_path = Path(input_path)
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    source = Presentation(str(input_path))
    slide_count = len(source.slides)
    base = _safe_stem(input_path.stem)

    generated: list[Path] = []
    for keep_idx in range(slide_count):
        out_path = output_dir / f"{base}_{keep_idx + 1:03d}.pptx"
        shutil.copy2(input_path, out_path)

        prs = Presentation(str(out_path))
        for idx in range(len(prs.slides) - 1, -1, -1):
            if idx != keep_idx:
                _remove_slide_by_index(prs, idx)

        prs.save(str(out_path))
        generated.append(out_path)

    return generated


def merge_pptx_files(
    input_files: Iterable[str | Path],
    output_path: str | Path,
    sort_by_name: bool = True,
) -> Path:
    """Merge multiple PPTX files into one PPTX.

    Slides are merged by filename order when sort_by_name=True.

    To preserve style as much as possible, the first input file is used as
    the merge base (instead of a brand-new Presentation template).
    """
    files = [Path(f) for f in input_files]
    files = [f for f in files if f.suffix.lower() == ".pptx"]

    if sort_by_name:
        files.sort(key=lambda p: p.name)

    if not files:
        raise ValueError("No PPTX input files found.")

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    # Use first file as merge base to keep original theme/master/styles.
    shutil.copy2(files[0], output_path)
    merged = Presentation(str(output_path))

    for file in files[1:]:
        prs = Presentation(str(file))
        for slide in prs.slides:
            _copy_slide(slide, merged)

    merged.save(str(output_path))
    return output_path
