# -*- coding: utf-8 -*-

from __future__ import annotations

from pathlib import Path
from typing import Iterable


def paths_same_location(a: Path, b: Path) -> bool:
    try:
        return a.resolve() == b.resolve()
    except OSError:
        return False


def validate_output_dir(output_dir: Path, input_paths: Iterable[Path]) -> None:
    out = output_dir.resolve()
    for p in input_paths:
        pr = p.resolve()
        if paths_same_location(out, pr):
            raise ValueError("输出地址不能与输入文件地址相同")
        if paths_same_location(out, pr.parent):
            raise ValueError("输出地址不能与输入文件所在目录相同")
