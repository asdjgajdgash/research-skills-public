"""按登记坐标用 Windows PowerPoint 生成可编辑 PPTX 和出版 PNG。"""

from __future__ import annotations

import argparse
from copy import deepcopy
import json
from pathlib import Path
from shutil import copyfileobj
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree
from PIL import Image
import pywintypes
import win32com.client as win32

from register_anchors import coordinates, digest, number, png_size, read_json, target_path


NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}


def tag(prefix: str, name: str) -> str:
    return f"{{{NS[prefix]}}}{name}"


def color(code: str) -> int:
    code = code.removeprefix("#")
    if len(code) != 6:
        raise ValueError(f"应使用 6 位 RGB 色值：{code}")
    return int.from_bytes(bytes.fromhex(code), "little")


def parse_omml(source: str):
    parser = etree.XMLParser(resolve_entities=False, load_dtd=False, no_network=True)
    node = etree.fromstring(source.encode("utf-8"), parser)
    if (node.getroottree().docinfo.doctype
            or node.tag not in (tag("m", "oMath"), tag("m", "oMathPara"))
            or not node.findall(".//m:t", NS)):
        raise ValueError("原生公式须为包含数学文本的 m:oMath 或 m:oMathPara")
    return node


def add_math(source: Path, target: Path, equations: dict) -> None:
    """在原文本框的位置写入原生 OMML，并保留旧阅读器的文本回退。"""
    slide_name = "ppt/slides/slide1.xml"
    with ZipFile(source) as package:
        slide = etree.fromstring(package.read(slide_name))
        inserted = set()
        for shape in slide.findall(".//p:sp", NS):
            name = shape.find("p:nvSpPr/p:cNvPr", NS).get("name")
            if name not in equations:
                continue
            paragraph = shape.find("p:txBody/a:p", NS)
            fallback = deepcopy(shape)
            for run in paragraph.findall("a:r", NS):
                paragraph.remove(run)
            wrapper = etree.Element(tag("mc", "AlternateContent"), nsmap={"mc": NS["mc"], "a14": NS["a14"]})
            choice = etree.SubElement(wrapper, tag("mc", "Choice"), Requires="a14")
            etree.SubElement(wrapper, tag("mc", "Fallback")).append(fallback)
            shape.getparent().replace(shape, wrapper)
            choice.append(shape)
            math = etree.Element(tag("a14", "m"))
            math.append(equations[name])
            end = paragraph.find("a:endParaRPr", NS)
            paragraph.insert(len(paragraph) if end is None else paragraph.index(end), math)
            inserted.add(name)
        if inserted != equations.keys():
            raise ValueError(f"原生公式未找到对应文本框：{equations.keys() - inserted}")
        data = etree.tostring(slide, encoding="UTF-8", xml_declaration=True)
        with ZipFile(target, "w") as modified:
            for entry in package.infolist():
                modified.writestr(entry, data if entry.filename == slide_name else package.read(entry))


class Figure:
    def __init__(self, spec: dict, registration: dict):
        self.spec = spec
        canvas = registration["canvas"]
        self.width = canvas["width"]
        self.height = canvas["height"]
        self.scale = canvas["width_in"] * 72 / self.width
        self.dpi = canvas["dpi"]
        self.pixels = (round(canvas["width_in"] * self.dpi),
                       round(canvas["width_in"] * self.dpi * self.height / self.width))
        self.anchors = registration["anchors"]
        self.latin = spec.get("fonts", {}).get("latin", "Times New Roman")
        self.chinese = spec.get("fonts", {}).get("chinese", "SimSun")
        self.seq = 0
        self.equations = {}

    def point(self, value) -> list[float]:
        if isinstance(value, dict):
            x, y = coordinates(self.anchors[value["anchor"]], 2, "锚点")
            dx, dy = coordinates(value.get("offset", [0, 0]), 2, "锚点偏移")
            x, y = x + dx, y + dy
        else:
            x, y = coordinates(value, 2, "画布位置")
        if not (0 <= x <= self.width and 0 <= y <= self.height):
            raise ValueError(f"标注位置越出画布：{x:g}, {y:g}")
        return [x, y]

    def box(self, item) -> tuple:
        x, y = self.point(item["at"])
        w, h = coordinates(item["wh"], 2, "标注宽高")
        if min(w, h) <= 0 or x + w > self.width or y + h > self.height:
            raise ValueError(f"文本框或形状超出画布：{item.get('name', item['kind'])}")
        return (x * self.scale, y * self.scale, w * self.scale, h * self.scale)

    def named(self, shape, name: str):
        self.seq += 1
        shape.Name = f"{self.seq:03d} {name}"
        return shape

    def font(self, font, size, fg, bold, italic=False):
        font.Name = self.latin
        font.NameAscii = self.latin
        font.NameOther = self.latin
        font.NameComplexScript = self.latin
        font.NameFarEast = self.chinese
        font.Size = size * self.scale
        font.Color.RGB = color(fg)
        font.Bold = -1 if bold else 0
        font.Italic = -1 if italic else 0

    def text(self, slide, item):
        runs = item.get("runs", [{"text": item.get("text", "")}])
        content = "".join(run["text"] for run in runs)
        if not content or any(c in content for c in ("\n", "\r")):
            raise ValueError("每个文本框须为一行非空文本")
        name = item.get("name", content)
        x, y, w, h = self.box(item)
        shape = self.named(slide.Shapes.AddTextbox(1, x, y, w, h), name)
        frame = shape.TextFrame
        frame.MarginLeft = frame.MarginTop = frame.MarginRight = frame.MarginBottom = 0
        frame.AutoSize = frame.WordWrap = 0
        frame.VerticalAnchor = 3
        tr = frame.TextRange
        tr.Text = content
        tr.ParagraphFormat.Alignment = {"left": 1, "center": 2, "right": 3}[item.get("align", "left")]
        tr.ParagraphFormat.SpaceBefore = tr.ParagraphFormat.SpaceAfter = 0
        size = number(item.get("size", 20), "字高", positive=True)
        fg, bold = item.get("color", "202F3E"), item.get("bold", False)
        self.font(tr.Font, size, fg, bold)
        position = 1
        for run in runs:
            # Office 的文本范围使用 UTF-16 单元，组合重音和非 BMP 字符也可定位。
            count = len(run["text"].encode("utf-16-le")) // 2
            if not count:
                continue
            override = set(run) - {"text"}
            if override:
                f = tr.Characters(position, count).Font
                self.font(f, size * number(run.get("size_scale", 1), "字高比例", positive=True),
                          run.get("color", fg), run.get("bold", bold), run.get("italic", False))
                baseline = run.get("baseline", "normal")
                if baseline == "sub":
                    f.Subscript = -1
                elif baseline == "sup":
                    f.Superscript = -1
                elif baseline != "normal":
                    f.BaselineOffset = number(baseline, "基线偏移")
            position += count
        shape.TextFrame2.AutoSize = 0
        shape.Height, shape.Width = h, w
        bounds = shape.TextFrame2.TextRange
        if bounds.BoundWidth > w + 1.2 * self.scale or bounds.BoundHeight > h + 1.8 * self.scale:
            raise ValueError(f"文本超出文本框：{name}")
        if "omml" in item:
            self.equations[shape.Name] = parse_omml(item["omml"])

    def line(self, slide, start, end, item):
        a, b = self.point(start), self.point(end)
        shape = self.named(slide.Shapes.AddLine(*(d * self.scale for d in a + b)),
                           item.get("name", "引线"))
        line = shape.Line
        line.ForeColor.RGB = color(item.get("color", "647B91"))
        line.Weight = number(item.get("width", 1.1), "线宽", positive=True) * self.scale
        if item.get("dash"):
            line.DashStyle = 4
        arrows = item.get("arrow", "none")
        if arrows not in {"none", "start", "end", "both"}:
            raise ValueError(f"未知箭头样式：{arrows}")
        if arrows in ("end", "both"):
            line.EndArrowheadStyle = 3
        if arrows in ("start", "both"):
            line.BeginArrowheadStyle = 3

    def shape(self, slide, item):
        kind = item["kind"]
        if kind == "text":
            self.text(slide, item)
        elif kind in ("rect", "ellipse"):
            shape = self.named(slide.Shapes.AddShape({"rect": 1, "ellipse": 9}[kind],
                                                      *self.box(item)), item.get("name", kind))
            if item.get("fill"):
                shape.Fill.Solid()
                shape.Fill.ForeColor.RGB = color(item["fill"])
            else:
                shape.Fill.Visible = 0
            if item.get("edge"):
                shape.Line.ForeColor.RGB = color(item["edge"])
                shape.Line.Weight = number(item.get("edge_pt", 0.7), "边框磅数", positive=True)
            else:
                shape.Line.Visible = 0
        elif kind == "line":
            self.line(slide, item["start"], item["end"], item)
        elif kind == "group":
            self.group(slide, item["name"], item["items"])
        else:
            raise ValueError(f"未知标注类型：{kind}")

    def group(self, slide, name, items=None, *, first=None):
        if first is None:
            first = slide.Shapes.Count + 1
            for item in items:
                self.shape(slide, item)
        names = tuple(slide.Shapes(i).Name for i in range(first, slide.Shapes.Count + 1))
        if len(names) < 2:
            raise ValueError(f"组合至少需要两个对象：{name}")
        self.named(slide.Shapes.Range(names).Group(), name)

    def create_slide(self, deck, background: Path):
        deck.PageSetup.SlideWidth = self.width * self.scale
        deck.PageSetup.SlideHeight = self.height * self.scale
        slide = deck.Slides.Add(1, 12)
        slide.Name = self.spec.get("title", "三维机理图")
        slide.FollowMasterBackground = 0
        slide.Background.Fill.Solid()
        slide.Background.Fill.ForeColor.RGB = color("FFFFFF")
        picture = slide.Shapes.AddPicture(str(background), False, True, 0, 0,
                                          self.width * self.scale, self.height * self.scale)
        picture.Name = "无字三维底图"
        picture.AlternativeText = self.spec.get("background_alt", "")
        for item in self.spec["items"]:
            self.shape(slide, item)
        self.group(slide, self.spec.get("group_name", "三维机理图"), first=1)
        if self.spec.get("notes"):
            slide.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = self.spec["notes"]
        return slide


def build(spec_path: Path, pptx: Path, png: Path) -> dict:
    if pptx == png or pptx.suffix.lower() != ".pptx" or png.suffix.lower() != ".png":
        raise ValueError("分别指定 .pptx 及 .png 输出文件")
    for output in (pptx, png):
        if output.exists():
            raise FileExistsError(f"输出已存在，请指定新文件：{output}")
        if not output.parent.is_dir():
            raise FileNotFoundError(f"输出目录不存在：{output.parent}")
    spec = read_json(spec_path)
    registration_path = target_path(spec_path, spec["registration"])
    registration = read_json(registration_path)
    if spec.get("version") != 1 or registration.get("version") != 1:
        raise ValueError("PPT 叠加配置和锚点登记的 version 必须为 1")
    entry = registration["background"]
    background = target_path(registration_path, entry["path"])
    if digest(background) != entry["sha256"] or list(png_size(background)) != entry["pixels"]:
        raise ValueError("底图与登记时的文件不一致，请重新登记锚点")
    figure = Figure(spec, registration)
    with TemporaryDirectory(prefix="figure-ppt-", dir=pptx.parent) as work:
        temp = Path(work)
        draft = temp / "draft.pptx"
        staged = temp / "native.pptx"
        exported = temp / "export.png"
        try:
            active = win32.GetActiveObject("PowerPoint.Application")
        except pywintypes.com_error:
            active = None
        app = win32.gencache.EnsureDispatch("PowerPoint.Application" if active is None else active)
        owned = active is None and app.Presentations.Count == 0
        deck = None
        try:
            deck = app.Presentations.Add(False)
            slide = figure.create_slide(deck, background)
            deck.SaveAs(str(draft), 24)
            if figure.equations:
                deck.Close()
                deck = None
                add_math(draft, staged, figure.equations)
                deck = app.Presentations.Open(str(staged), False, False, False)
                slide = deck.Slides(1)
                deck.Save()
                with ZipFile(staged) as package:
                    xml = etree.fromstring(package.read("ppt/slides/slide1.xml"))
                if len(xml.findall(".//a14:m", NS)) != len(figure.equations):
                    raise ValueError("PowerPoint 保存重开后原生公式数量变化")
            else:
                staged = draft
            slide.Export(str(exported), "PNG", *figure.pixels)
        finally:
            try:
                if deck is not None:
                    deck.Saved = True
                    deck.Close()
            finally:
                if owned and app.Presentations.Count == 0:
                    app.Quit()
        with Image.open(exported) as image:
            if image.size != figure.pixels:
                raise ValueError(f"PowerPoint 导出尺寸为 {image.size}，预期为 {figure.pixels}")
            rgb = image.convert("RGB")
        # COM 负责像素内容，Pillow 只补写 PNG 分辨率元数据。
        final_png = temp / "print.png"
        rgb.save(final_png, dpi=(figure.dpi, figure.dpi), optimize=True)
        created = []
        try:
            for source, output in ((staged, pptx), (final_png, png)):
                with source.open("rb") as contents, output.open("xb") as destination:
                    created.append(output)
                    copyfileobj(contents, destination)
        except OSError:
            for output in created:
                output.unlink(missing_ok=True)
            raise
    return {"pptx": str(pptx), "png": str(png), "pixels": figure.pixels,
            "dpi": figure.dpi, "native_equations": len(figure.equations)}


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("overlay", type=Path, help="PPT 标注布局 JSON")
    parser.add_argument("pptx", type=Path, help="输出 PPTX")
    parser.add_argument("png", type=Path, help="输出 PNG")
    args = parser.parse_args()
    try:
        result = build(args.overlay.resolve(), args.pptx.resolve(), args.png.resolve())
    except (OSError, KeyError, ValueError, TypeError, pywintypes.com_error, etree.XMLSyntaxError) as exc:
        parser.exit(1, f"PPT 生成失败：{exc}\n")
    print(json.dumps(result, ensure_ascii=False))


if __name__ == "__main__":
    main()
