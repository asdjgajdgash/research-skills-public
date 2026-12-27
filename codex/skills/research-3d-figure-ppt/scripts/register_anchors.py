"""登记无字 PNG 与画布，输出具名锚点及底图校验值。运行环境为 Python 3.12 与 Pillow。"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
from pathlib import Path

from PIL import Image


def read_json(path: Path) -> dict:
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict):
        raise ValueError(f"{path.name} 必须包含一个 JSON 对象")
    return data


def number(value, label: str, *, positive: bool = False) -> float:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(f"{label} 必须为数值")
    if not math.isfinite(value) or (positive and value <= 0):
        raise ValueError(f"{label} 超出有效范围")
    return float(value)


def coordinates(value, size: int, label: str) -> list[float]:
    if not isinstance(value, (list, tuple)) or len(value) != size:
        raise ValueError(f"{label} 必须包含 {size} 个坐标值")
    return [number(component, label) for component in value]


def target_path(config: Path, location: str) -> Path:
    return (config.parent / location).resolve()


def digest(path: Path) -> str:
    with path.open("rb") as file:
        return hashlib.file_digest(file, "sha256").hexdigest()


def project(xyz, view: dict) -> list[float]:
    """正交投影。方位角从 x 轴起算，画布 y 轴向下。"""
    x, y, z = coordinates(xyz, 3, "世界坐标")
    ox, oy = coordinates(view["origin"], 2, "相机原点")
    scale = number(view["scale"], "投影比例", positive=True)
    azimuth = math.radians(number(view["azimuth_deg"], "方位角"))
    altitude = math.radians(number(view["altitude_deg"], "仰角"))
    right = math.cos(azimuth) * x + math.sin(azimuth) * y
    up = (-math.sin(azimuth) * x + math.cos(azimuth) * y) * math.sin(altitude)
    up += math.cos(altitude) * z
    return [ox + scale * right, oy - scale * up]


def png_size(path: Path) -> tuple[int, int]:
    with Image.open(path) as image:
        if image.format != "PNG":
            raise ValueError(f"{path.name} 必须是 PNG")
        size = image.size
        image.verify()
    return size


def register(spec_path: Path, output_path: Path) -> dict:
    spec = read_json(spec_path)
    if spec.get("version") != 1:
        raise ValueError("坐标登记配置 version 必须为 1")
    canvas = spec["canvas"]
    width, height = (number(canvas[key], key, positive=True) for key in ("width", "height"))
    width_in = number(canvas["width_in"], "印刷宽度", positive=True)
    dpi = number(canvas["dpi"], "dpi", positive=True)
    if not dpi.is_integer():
        raise ValueError("dpi 必须为整数")
    if min(round(width_in * dpi), round(width_in * height / width * dpi)) < 1:
        raise ValueError("指定的印刷宽度和分辨率无法生成有效像素")
    background = target_path(spec_path, spec["background"])
    image_width, image_height = png_size(background)
    if abs(image_width * height / width - image_height) > 0.51:
        raise ValueError("底图与画布宽高比不符。请先按预期裁切或补边，再登记坐标")

    views = spec.get("views", {})
    anchors = {}
    for name, point in spec.get("anchors", {}).items():
        if not name.strip() or ("xy" in point) == ("xyz" in point):
            raise ValueError(f"锚点 {name!r} 必须具有唯一名称及一种坐标")
        xy = (coordinates(point["xy"], 2, name) if "xy" in point
              else project(point["xyz"], views[point["view"]]))
        if not (0 <= xy[0] <= width and 0 <= xy[1] <= height):
            raise ValueError(f"锚点 {name!r} 投影后落在画布外：{xy}")
        anchors[name] = xy
    try:
        image_path = Path(os.path.relpath(background, output_path.parent)).as_posix()
    except ValueError:  # Windows 跨卷
        image_path = background.as_posix()
    return {
        "version": 1,
        "canvas": {"width": width, "height": height, "width_in": width_in, "dpi": int(dpi)},
        "background": {"path": image_path, "pixels": [image_width, image_height],
                       "sha256": digest(background)},
        "anchors": anchors,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("scene", type=Path, help="场景 JSON")
    parser.add_argument("output", type=Path, help="生成的锚点 JSON")
    args = parser.parse_args()
    output = args.output.resolve()
    try:
        result = register(args.scene.resolve(), output)
        with output.open("x", encoding="utf-8", newline="\n") as stream:
            json.dump(result, stream, ensure_ascii=False, indent=2)
            stream.write("\n")
    except (OSError, KeyError, ValueError, TypeError) as exc:
        parser.exit(1, f"登记失败：{exc}\n")
    print(f"{len(result['anchors'])} 个锚点 | {output}")


if __name__ == "__main__":
    main()
