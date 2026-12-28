"""Render verified question records into a new Word handout."""
import json
import sys
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor


def local_figure(base, name):
    # Only use staged assets. Reject network paths, drive paths and links.
    from pathlib import PureWindowsPath
    path = PureWindowsPath(name)
    if path.anchor or ".." in path.parts or ":" in name:
        raise ValueError("插图须使用输入目录内的相对路径")
    current = base.resolve()
    for part in path.parts:
        current = current / part
        if current.is_symlink() or getattr(current, "is_junction", lambda: False)():
            raise ValueError("插图不能经过链接目录")
    if not current.resolve().is_relative_to(base.resolve()):
        raise ValueError("插图超出输入目录")
    return current


def render(src, dest):
    if dest.suffix.lower() != ".docx":
        raise ValueError("请输出 .docx 文件")
    data = json.loads(src.read_text(encoding="utf-8-sig"))
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.left_margin = section.right_margin = Mm(21)
    section.top_margin = section.bottom_margin = Mm(20)

    def line(text, size=12, style="Normal", keep=False, color="183244"):
        if not isinstance(text, str) or not text.strip():
            raise ValueError("内容不能为空")
        p = doc.add_paragraph(style=style)
        fmt = p.paragraph_format
        fmt.keep_with_next = keep
        fmt.keep_together = len(text) < 180
        fmt.line_spacing = 1.28
        fmt.space_after = Pt(5)
        if style == "Heading 2":
            bg = OxmlElement("w:shd")
            bg.set(qn("w:fill"), "E6F2F0")
            p._p.get_or_add_pPr().append(bg)
        for i, part in enumerate(text.split("**")):
            run = p.add_run(part)
            run.font.name = "Times New Roman"
            run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
            run.font.size = Pt(size)
            run.bold = bool(i % 2 or style != "Normal")
            run.font.color.rgb = RGBColor.from_string("11645B" if i % 2 else color)
        return p

    def recap():
        if prompts:
            line("闭卷自测", 13, "Heading 3", True)
            for prompt in prompts:
                line(prompt, 11)
            prompts.clear()

    if not data["items"]:
        raise ValueError("缺少题目")
    line(data["title"], 20, "Title", True)
    prompts, seen, chapter = [], set(), None
    for item in data["items"]:
        key = (item["chapter"], str(item["id"]))
        if key in seen or not key[1].strip() or not item["question"].strip():
            raise ValueError(f"检查题号和题干 {key}")
        seen.add(key)
        if chapter != key[0]:
            recap()
            chapter = key[0]
            line(chapter, 18, "Heading 1", True)
        line(key[1] + "　" + item["question"], 14, "Heading 2", True)
        answers = item["answer"]
        if not isinstance(answers, list) or not answers or not item["source"].strip():
            raise ValueError(f"检查答案和出处 {key}")
        for n, point in enumerate(answers, 1):
            prefix = f"（{n}）" if len(answers) > 1 else ""
            line(prefix + point if point.strip() else "", keep=n == len(answers) and not item.get("figure"))
        if bool(item.get("figure")) != bool(item.get("caption")):
            raise ValueError(f"图片和图注须成对提供 {key}")
        if item.get("figure"):
            image = doc.add_picture(str(local_figure(src.parent, item["figure"])))
            scale = min(Mm(160) / image.width, Mm(115) / image.height, 1)
            image.width, image.height = int(image.width * scale), int(image.height * scale)
            p = doc.paragraphs[-1]
            p.alignment = 1
            p.paragraph_format.keep_with_next = True
            line(item["caption"], 10, keep=True)
        if item.get("cue"):
            line("**记忆提示**　" + item["cue"], 11, keep=True)
        line("依据　" + item["source"], 10, color="506574")
        if item.get("test"):
            prompts.append(key[1] + "　" + item["test"])
    recap()
    # Check the finished package in memory, without starting desktop Office.
    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    check = Document(buf)
    if ([p.text for p in check.paragraphs] != [p.text for p in doc.paragraphs]
            or len(check.inline_shapes) != sum(bool(i.get("figure")) for i in data["items"])):
        raise ValueError("Word 正文或插图校验失败")
    with dest.open("xb") as out:
        out.write(buf.getbuffer())


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit("python render.py input.json output.docx")
    render(Path(sys.argv[1]), Path(sys.argv[2]))
