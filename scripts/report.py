"""Create an editable PCB review from the verified findings for one batch."""

import argparse
import json
from copy import deepcopy
from dataclasses import dataclass
from datetime import date
from io import BytesIO
from os import link
from pathlib import Path
from tempfile import NamedTemporaryFile
from urllib.parse import urlsplit

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.image.image import Image
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Mm, Pt, RGBColor
from docx.table import Table

TEMPLATE = Path(__file__).resolve().parents[1] / "assets" / "report.docx"
ITEMS = ("铜层数", "有效网络数", "最细封装", "最快接口", "电源设计", "模拟／射频")
RULES = "按《PCB 六项复杂度评分标准》逐板评分。每项 0 至 2 分，满分 12 分。"
PROOF_FIELDS = {
    "最细封装": ("part", "geometry"),
    "最快接口": ("endpoints", "signal"),
    "电源设计": ("stage", "output"),
    "模拟／射频": ("path", "function"),
}


@dataclass(frozen=True)
class Result:
    points: int
    grade: str = ""
    top_items: tuple[str, ...] = ()

    @property
    def all_ones(self):
        return self.points == 6 and self.grade == "标准档"

    @property
    def grade_detail(self):
        return "标准档（六项各 1 分）" if self.all_ones else self.grade

    @property
    def label(self):
        if self.grade:
            return f"{self.points} 分，{self.grade_detail}"
        return f"{self.points} 分（最低）"


def require_text(record, *keys):
    for key in keys:
        if not isinstance(record.get(key), str) or not record[key].strip():
            raise ValueError(f"请填写 {key}")


def net_score(count):
    if type(count) is not int or count < 0:
        raise ValueError("有效网络数须为非负整数")
    return 2 if count >= 150 else int(count >= 51)


def check_evidence(label, item):
    """Check the submitted facts for consistency. The reviewer verifies the board."""
    score = item["score"]
    fields = ("basis", *PROOF_FIELDS.get(label, ()))
    if item.get("need") or any(
        flag in str(item.get(field, ""))
        for field in fields for flag in ("待核", "待确认", "待验证")
    ):
        raise ValueError("计分条件仍有缺口时填写 null。其他工程疑点写入 quality")
    count = item.get("count")
    if label == "铜层数":
        if type(count) is not int or (count not in (2, 4) and count < 6):
            raise ValueError("请填写标准覆盖的物理铜层数 count（2、4 或至少 6）")
        expected = 2 if count >= 6 else int(count == 4)
    elif label == "有效网络数":
        if isinstance(count, list) and len(count) == 2:
            low, high = count
            expected = net_score(low)
            ceiling = 2 if high is None else net_score(high)
            if high is not None and high < low:
                raise ValueError("有效网络数上限小于下限")
            if expected != ceiling:
                raise ValueError("有效网络数范围跨档，请复查端点或将 score 设为 null")
        else:
            expected = net_score(count)
    else:
        if score > 0:
            first, second = PROOF_FIELDS[label]
            require_text(item, first, second)
            if item[first].strip() == item[second].strip():
                raise ValueError(f"请分别填写 {first} 和 {second}")
        return
    if score != expected:
        raise ValueError(f"按 count={count} 应得 {expected} 分，填报了 {score} 分")


def evaluate(board, *, strict=False):
    require_text(board, "id", "name", "scope", "files", "nets", "source", "quality")
    items = board["items"]
    for alias in ("模拟 / 射频", "模拟/射频"):
        if alias in items and "模拟／射频" not in items:
            items["模拟／射频"] = items.pop(alias)
    if set(items) != set(ITEMS):
        raise ValueError(f"{board['id']} 需要完整的六项记录，请核对评分项名称")
    scores = []
    for label in ITEMS:
        item = items[label]
        if not isinstance(item, dict) or "score" not in item:
            raise ValueError(f"{label} 缺证时将 score 设为 null，保留 basis 和 need")
        require_text(item, "basis")
        score = item["score"]
        if score is None:
            require_text(item, "need")
        elif type(score) is not int or score not in (0, 1, 2):
            raise ValueError(f"{label} 仅接受整数 0、1、2 或 null")
        elif strict:
            try:
                check_evidence(label, item)
            except ValueError as exc:
                raise ValueError(f"{board['id']} {label}：{exc}") from exc
        scores.append(score)
    known = [s for s in scores if s is not None]
    total = sum(known)
    if len(known) < 6:
        return Result(total)
    if total <= 2:
        grade = "简单档"
    elif total <= 5 or 2 not in known:
        grade = "标准档"
    else:
        grade = "复杂档"
    return Result(total, grade, tuple(k for k in ITEMS if items[k]["score"] == 2))


def insert_table(doc, prototype, rows):
    """Clone only the sample formatting. Each new table owns its cells."""
    element = deepcopy(prototype)
    doc._element.body.insert_element_before(element, "w:sectPr")
    table = Table(element, doc)
    count = len(rows[0])
    if count < len(table.columns):
        grid = element.tblGrid
        for column in list(grid.gridCol_lst)[count:]:
            grid.remove(column)
        for row in element.tr_lst:
            for cell in list(row.tc_lst)[count:]:
                row.remove(cell)
        width = Mm(123 / (count - 1))
        for column in list(table.columns)[1:]:
            column.width = width
            for cell in column.cells:
                cell.width = width
    for i, values in enumerate(rows):
        for cell, text in zip(table.rows[i].cells, values, strict=True):
            paragraph = cell.paragraphs[0]
            paragraph.runs[0].text = str(text)
            paragraph.paragraph_format.keep_with_next = i in (0, len(rows) - 2)
    return table


def mark_link(paragraph, run, attribute, destination):
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn(attribute), destination)
    run.font.color.rgb = RGBColor.from_string("255571")
    run.underline = True
    hyperlink.append(run._r)
    paragraph._p.append(hyperlink)


def title(doc, text, metadata, new_page):
    heading = doc.add_paragraph(text, style="Title")
    heading.paragraph_format.page_break_before = new_page
    heading.paragraph_format.keep_with_next = True
    line = doc.add_paragraph()
    line.add_run(metadata).font.size = Pt(10)
    line.paragraph_format.keep_with_next = True
    return heading


def score_text(item):
    return "待核实" if item["score"] is None else str(item["score"])


def summary(doc, prototype, batch, day, boards, results):
    pending = sum(not result.grade for result in results)
    count = len(boards)
    pages = (count + 3) // 4
    for page in range(pages):
        start = page * count // pages
        end = (page + 1) * count // pages
        group = boards[start:end]
        group_results = results[start:end]
        title(doc, f"{batch} PCB 难度评分报告", day, page > 0)
        heading = "评分汇总" if pages == 1 else f"评分汇总（{page + 1}/{pages}）"
        doc.add_heading(heading, level=1)
        doc.add_paragraph(f"本批共 {count} 款独立设计，{count - pending} 款已完成评分，"
                          f"{pending} 款待核实。")
        rows = [["评分项", *[b["id"] for b in group]]]
        for label in ITEMS:
            rows.append([label, *[score_text(b["items"][label]) for b in group]])
        rows.append(["最低分", *[r.points if not r.grade else "" for r in group_results]])
        rows.append(["正式总分", *[r.points if r.grade else "" for r in group_results]])
        rows.append(["档位", *["标准档\n六项各 1 分" if r.all_ones else r.grade
                              for r in group_results]])
        matrix = insert_table(doc, prototype, rows)
        if all(r.grade for r in group_results):
            matrix._tbl.remove(matrix.rows[7]._tr)
        for index, cell in enumerate(matrix.rows[0].cells[1:], start + 1):
            paragraph = cell.paragraphs[0]
            mark_link(paragraph, paragraph.runs[0], "w:anchor", f"Board_{index}")
        doc.add_heading("评分口径", level=1)
        doc.add_paragraph(RULES + "六项齐备后确定总分和档位。最低分只计已确认的分项。")
        doc.add_paragraph("0 至 2 分为简单档，3 至 5 分为标准档。六项各得 1 分时为标准档。"
                          "总分至少 6 分且有一项得 2 分时为复杂档。")


def add_figures(doc, board, folder):
    figures = board.get("figures", [])
    if not figures:
        return
    require_text(board, "image_source")
    heading = doc.add_heading(f"{board['id']} 板图", level=1)
    heading.paragraph_format.page_break_before = True
    doc.add_paragraph(board["image_source"]).paragraph_format.keep_with_next = True
    for figure in figures:
        require_text(figure, "path", "caption")
    # Square front/back pairs share a row. Wide boards use the full page width.
    pair = len(figures) >= 2
    for figure in figures[:2]:
        image = Image.from_file(str(folder / figure["path"]))
        if image.px_width > 1.35 * image.px_height:
            pair = False
    if pair:
        table = doc.add_table(rows=1, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
    for i, figure in enumerate(figures, 1):
        paired = pair and i <= 2
        if paired:
            cell = table.cell(0, i - 1)
            paragraph = cell.paragraphs[0]
            caption = cell.add_paragraph()
        else:
            paragraph = doc.add_paragraph()
            caption = doc.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.line_spacing = 1.0
        paragraph.paragraph_format.keep_with_next = True
        shape = paragraph.add_run().add_picture(str(folder / figure["path"]))
        max_width = 77 if paired else 161
        max_height = 130 if len(figures) == 1 else 90
        scale = min(Mm(max_width) / shape.width, Mm(max_height) / shape.height)
        shape.width = round(shape.width * scale)
        shape.height = round(shape.height * scale)
        shape._inline.docPr.set("descr", figure["caption"])
        caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
        caption.paragraph_format.line_spacing = Pt(14)
        caption.add_run(f"图 {i}　{figure['caption']}").font.size = Pt(10)


def evidence_text(name, item):
    basis = item["basis"]
    if item["score"] is None:
        return basis + " " + item["need"]
    if name in PROOF_FIELDS and item["score"] > 0:
        first, second = PROOF_FIELDS[name]
        if item.get(first) and item.get(second):
            return f"{item[first]}，{item[second]}。{basis}"
    if name in ITEMS[:2] and "count" in item:
        count = item["count"]
        if isinstance(count, list):
            low, high = count
            count = f"至少 {low}" if high is None else f"{low}～{high}"
        unit = "层铜" if name == "铜层数" else "个有效网络"
        return f"{count} {unit}。{basis}"
    return basis


def detail(doc, prototype, board, result, day, folder, board_number):
    heading = title(doc, f"{board['id']} PCB 难度评分报告", day, bool(board_number))
    if board_number:
        start = OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"), str(board_number))
        start.set(qn("w:name"), f"Board_{board_number}")
        end = OxmlElement("w:bookmarkEnd")
        end.set(qn("w:id"), str(board_number))
        heading.runs[0]._r.addprevious(start)
        heading._p.append(end)
    doc.add_heading(f"{board['name']}　{result.label}", level=1)
    doc.add_paragraph(board["scope"])
    if not board_number:
        doc.add_paragraph(RULES)
    rows = [["评分项", "计分", "事实及计分依据"]]
    confirmed = []
    for name in ITEMS:
        item = board["items"][name]
        if item["score"] is not None:
            confirmed.append(name)
        rows.append([name, score_text(item), evidence_text(name, item)])
    if result.grade:
        reason = f"{result.points} / 12，{result.grade_detail}。"
        if result.top_items:
            reason += f"{'、'.join(result.top_items)}得 2 分。"
        rows.append(["合计", result.points, reason])
    else:
        reason = "六项均待核实。"
        if confirmed:
            reason = f"已确认{'、'.join(confirmed)}，另有 {6 - len(confirmed)} 项待核实。"
        rows.append(["最低分", result.points, reason])
    insert_table(doc, prototype, rows)
    if board.get("review"):
        doc.add_paragraph("复核结论　" + board["review"])
    doc.add_heading("网络统计", level=1)
    doc.add_paragraph(board["nets"])
    doc.add_paragraph("核对资料　" + board["files"])
    add_figures(doc, board, folder)
    doc.add_heading("来源与工程核查", level=1)
    doc.add_paragraph(board["source"])
    if board.get("links"):
        paragraph = doc.add_paragraph("核对来源　")
        for i, source in enumerate(board["links"]):
            require_text(source, "label", "url")
            parts = urlsplit(source["url"])
            if parts.scheme not in ("https", "http") or not parts.hostname:
                raise ValueError(f"请核实公开来源链接 {source['label']}")
            if i:
                paragraph.add_run("、")
            target = paragraph.part.relate_to(source["url"], RT.HYPERLINK, is_external=True)
            mark_link(paragraph, paragraph.add_run(source["label"]), "r:id", target)
    doc.add_paragraph(board["quality"])
    if board.get("note"):
        doc.add_paragraph(board["note"])


def generate(data, folder, *, strict=False):
    boards = data["boards"]
    if not boards:
        raise ValueError("请先核对本批次的独立板款")
    results = [evaluate(board, strict=strict) for board in boards]
    if len({b["id"].strip() for b in boards}) != len(boards):
        raise ValueError("板号重复。同款归并视图和补件，异款在编号后加板名")
    when = date.fromisoformat(data["date"])
    day = f"{when.year} 年 {when.month} 月 {when.day} 日"
    doc = Document(TEMPLATE)
    matrix, scorecard = [table._tbl for table in doc.tables]
    for table in (matrix, scorecard):
        doc._element.body.remove(table)
    multiple = len(boards) > 1
    if multiple:
        summary(doc, matrix, data.get("batch") or f"{len(boards)} 款", day, boards, results)
    for index, (board, result) in enumerate(zip(boards, results, strict=True), 1):
        detail(doc, scorecard, board, result, day, folder, index if multiple else None)
    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    Document(buffer)
    return buffer.getvalue()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--strict", action="store_true", help="检查计数与分值、逐项证据字段")
    args = parser.parse_args()
    if args.output.suffix.lower() != ".docx":
        parser.error("输出文件应使用 .docx 扩展名")
    data = json.loads(args.input.read_text(encoding="utf-8"))
    try:
        content = generate(data, args.input.parent, strict=args.strict)
    except ValueError as exc:
        parser.error(str(exc))
    args.output.parent.mkdir(parents=True, exist_ok=True)
    # Publish only the finished document, and never replace a previous report.
    with NamedTemporaryFile(dir=args.output.parent) as target:
        target.write(content)
        target.flush()
        try:
            link(target.name, args.output)
        except FileExistsError:
            parser.error("同名报告已存在，请在文件名末尾追加版本号")
    print(args.output.resolve())


if __name__ == "__main__":
    main()
