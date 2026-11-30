
import sys
import os
import csv
import json
import copy
import re
from datetime import datetime

from openpyxl import load_workbook, Workbook
from PySide6.QtWidgets import (
    QApplication, QWidget, QLabel, QLineEdit, QPushButton,
    QFileDialog, QMessageBox, QGridLayout, QVBoxLayout,
    QHBoxLayout, QFrame, QProgressBar, QSizePolicy,
    QScrollArea, QSpacerItem
)
from PySide6.QtCore import Qt, QThread, Signal, QUrl
from PySide6.QtGui import QFont, QDesktopServices


# ============================================================
# 1. 配置管理
# ============================================================

CONFIG_FILE = os.path.expanduser("~/.fai_mapping_config.json")


def load_config():
    defaults = {
        "template_path": "",
        "title_path": "",
        "insert_path": "",
        "output_dir": "",
        "template_anchor": "",
        "title_anchor": ""
    }

    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                config = json.load(f)

            for key, value in defaults.items():
                if key not in config:
                    config[key] = value

            # 兼容之前版本的配置
            if not config["output_dir"]:
                old_path = config.get("output_path", "")
                if old_path:
                    config["output_dir"] = os.path.dirname(old_path)

            return config

        except Exception:
            pass

    return defaults


def save_config(config):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(config, f, ensure_ascii=False, indent=2)


# ============================================================
# 2. Excel列号转换
# ============================================================

def col_num_to_letter(n):
    if n is None or n <= 0:
        return None

    result = ""

    while n:
        n, remainder = divmod(n - 1, 26)
        result = chr(65 + remainder) + result

    return result


def col_letter_to_num(letter):
    letter = str(letter).strip().upper()

    if not re.fullmatch(r"[A-Z]+", letter):
        raise ValueError("无效的Excel列号")

    result = 0

    for char in letter:
        result = result * 26 + ord(char) - 64

    return result


# ============================================================
# 3. CSV读取
# ============================================================

def read_csv_file(path):
    last_error = None

    for encoding in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            with open(path, "r", encoding=encoding, newline="") as f:
                return list(csv.reader(f))
        except UnicodeDecodeError as e:
            last_error = e

    raise Exception(f"CSV文件编码无法识别：{last_error}")


def read_insert_names(path):
    rows = read_csv_file(path)

    if not rows:
        raise Exception("插入内容文件为空！")

    names = []

    for row in rows:
        if row and str(row[0]).strip():
            names.append(str(row[0]).strip())

    # 自动识别常见字段标题
    headers = {
        "FAI#ROW",
        "FAI",
        "TITLE",
        "NAME",
        "FAI名称",
        "名称",
        "字段名称"
    }

    if names and names[0].upper() in headers:
        names = names[1:]

    if not names:
        raise Exception("没有读取到有效的新增FAI名称！")

    if len(names) != len(set(names)):
        raise Exception("新增清单存在重复名称，请检查CSV文件！")

    return names


# ============================================================
# 4. 查找Template中的FAI#ROW列
# ============================================================

def find_fai_column(ws):
    for row in range(1, min(ws.max_row, 20) + 1):
        for col in range(1, ws.max_column + 1):
            value = ws.cell(row, col).value

            if value is not None and str(value).strip() == "FAI#ROW":
                return col, row

    raise Exception("Template的前20行中没有找到FAI#ROW！")


# ============================================================
# 5. 查找唯一定位名称
# ============================================================

def find_unique_value(values, target, description):
    target = str(target).strip()

    matches = []

    for index, value in enumerate(values):
        if value is not None and str(value).strip() == target:
            matches.append(index)

    if not matches:
        raise Exception(
            f"{description}中没有找到定位名称：{target}"
        )

    if len(matches) > 1:
        raise Exception(
            f"{description}中定位名称'{target}'出现了"
            f"{len(matches)}次，无法确定插入位置！"
        )

    return matches[0]


# ============================================================
# 6. Template插入功能
# ============================================================

def copy_row_style(ws, source_row, target_row):

    for col in range(1, ws.max_column + 1):

        source = ws.cell(source_row, col)
        target = ws.cell(target_row, col)

        if source.has_style:
            target._style = copy.copy(source._style)

        if source.number_format:
            target.number_format = source.number_format

        if source.alignment:
            target.alignment = copy.copy(source.alignment)

        if source.protection:
            target.protection = copy.copy(source.protection)

        if source.fill:
            target.fill = copy.copy(source.fill)

        if source.font:
            target.font = copy.copy(source.font)

        if source.border:
            target.border = copy.copy(source.border)


def expand_template(
    template_path,
    names,
    anchor_name,
    output_dir,
    timestamp
):

    wb = load_workbook(template_path)

    try:

        if "CPK" not in wb.sheetnames:
            raise Exception("Template中没有CPK工作表！")

        ws = wb["CPK"]

        fai_col, header_row = find_fai_column(ws)

        # 只在FAI#ROW这一列查找定位名称
        values = [
            ws.cell(row, fai_col).value
            for row in range(header_row + 1, ws.max_row + 1)
        ]

        relative_index = find_unique_value(
            values,
            anchor_name,
            "Template的FAI#ROW列"
        )

        anchor_row = header_row + 1 + relative_index

        # 在定位名称所在行后面插入
        insert_start = anchor_row + 1

        # 使用定位行作为新行的样式来源
        ws.insert_rows(insert_start, len(names))

        for i, name in enumerate(names):

            target_row = insert_start + i

            copy_row_style(
                ws,
                anchor_row,
                target_row
            )

            # 仅在FAI#ROW列写入新增名称
            ws.cell(
                row=target_row,
                column=fai_col
            ).value = name

        output_path = os.path.join(
            output_dir,
            f"Template_扩展_{timestamp}.xlsx"
        )

        wb.save(output_path)

        return output_path

    finally:
        wb.close()


# ============================================================
# 7. Title插入功能
# ============================================================

def resolve_title_anchor(header, anchor):
    """
    Title定位规则：
    1. 优先按照第一行实际标题名称查找。
    2. 如果没有找到，再按照Excel列号查找。
    """

    anchor = str(anchor).strip()

    # 优先按照实际标题名称查找
    matches = [
        i for i, value in enumerate(header)
        if value is not None and str(value).strip() == anchor
    ]

    if len(matches) > 1:
        raise Exception(
            f"Title第一行中定位名称'{anchor}'出现多次！"
        )

    if len(matches) == 1:
        return matches[0]

    # 如果不是标题名称，则尝试识别Excel列号
    try:
        col_num = col_letter_to_num(anchor)
    except ValueError:
        raise Exception(
            f"Title第一行中没有找到定位名称'{anchor}'，"
            "并且它不是有效的Excel列号！"
        )

    if col_num > len(header):
        raise Exception(
            f"Title目前只有{len(header)}列，"
            f"无法定位到{anchor}列！"
        )

    return col_num - 1


def expand_title(
    title_path,
    names,
    anchor,
    output_dir,
    timestamp
):

    rows = read_csv_file(title_path)

    if not rows:
        raise Exception("Title文件为空！")

    header = rows[0]

    insert_index = resolve_title_anchor(
        header,
        anchor
    )

    existing_names = [
        str(value).strip()
        for value in header
        if value is not None
    ]

    duplicates = [
        name for name in names
        if name in existing_names
    ]

    if duplicates:
        raise Exception(
            "以下新增名称已经存在于Title中：\n\n"
            + "\n".join(duplicates)
        )

    new_rows = []

    for row_index, row in enumerate(rows):

        # 保证原始行长度至少到插入位置
        while len(row) <= insert_index:
            row.append("")

        if row_index == 0:
            insert_values = names
        else:
            insert_values = [""] * len(names)

        new_row = (
            row[:insert_index + 1]
            + insert_values
            + row[insert_index + 1:]
        )

        new_rows.append(new_row)

    output_path = os.path.join(
        output_dir,
        f"Title_扩展_{timestamp}.csv"
    )

    with open(
        output_path,
        "w",
        encoding="utf-8-sig",
        newline=""
    ) as f:

        writer = csv.writer(f)
        writer.writerows(new_rows)

    return output_path


# ============================================================
# 8. 原有FAI对应关系生成逻辑
# ============================================================

def run_mapping(template_path, title_path, output_path):

    wb = load_workbook(
        template_path,
        read_only=True,
        data_only=True
    )

    try:

        if "CPK" not in wb.sheetnames:
            raise Exception("Template中没有CPK工作表！")

        ws = wb["CPK"]

        all_rows = list(
            ws.iter_rows(values_only=True)
        )

    finally:
        wb.close()

    if len(all_rows) < 9:
        raise Exception("Template不足9行，无法执行原有固定映射！")

    fai_col_idx = None
    header_row_idx = None

    # 在前20行寻找FAI#ROW
    for row_idx, row in enumerate(all_rows[:20]):

        for col_idx, value in enumerate(row):

            if value is not None and str(value).strip() == "FAI#ROW":
                fai_col_idx = col_idx
                header_row_idx = row_idx
                break

        if fai_col_idx is not None:
            break

    if fai_col_idx is None:
        raise Exception("Template前20行没有找到FAI#ROW！")

    # 读取Title第一行
    title_rows = read_csv_file(title_path)

    if not title_rows:
        raise Exception("Title文件为空！")

    title_header = title_rows[0]

    # 原有固定规则：Template第9行对应Title的A列
    result_rows = []

    row9 = all_rows[8]

    fixed_value = (
        row9[fai_col_idx]
        if fai_col_idx < len(row9)
        else None
    )

    result_rows.append([
        str(fixed_value) if fixed_value is not None else "",
        9,
        "A",
        1
    ])

    # 从FAI#ROW标题下一行开始匹配
    for row_idx in range(header_row_idx + 1, len(all_rows)):

        row = all_rows[row_idx]

        value = (
            row[fai_col_idx]
            if fai_col_idx < len(row)
            else None
        )

        if value is None or not str(value).strip():
            continue

        fai_name = str(value).strip()

        matches = [
            i for i, title in enumerate(title_header)
            if title is not None and str(title).strip() == fai_name
        ]

        if len(matches) > 1:
            raise Exception(
                f"Title中FAI名称'{fai_name}'出现多次！"
            )

        if len(matches) == 1:
            col_idx = matches[0] + 1
            col_letter = col_num_to_letter(col_idx)
        else:
            col_idx = None
            col_letter = None

        result_rows.append([
            fai_name,
            row_idx + 1,
            col_letter,
            col_idx
        ])

    # 输出对应关系表
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "对应关系表"

    ws_out.append([
        "template_FAI#",
        "template_excel_row",
        "title_column_letter",
        "title_column_index"
    ])

    for result in result_rows:
        ws_out.append(result)

    wb_out.save(output_path)
    wb_out.close()

    return len(result_rows)


# ============================================================
# 9. 后台工作线程
# ============================================================

class MappingWorker(QThread):

    completed = Signal(int, str, str, str)
    failed = Signal(str)

    def __init__(
        self,
        template_path,
        title_path,
        output_path,
        insert_path,
        template_anchor,
        title_anchor,
        output_dir
    ):

        super().__init__()

        self.template_path = template_path
        self.title_path = title_path
        self.output_path = output_path
        self.insert_path = insert_path
        self.template_anchor = template_anchor
        self.title_anchor = title_anchor
        self.output_dir = output_dir

    def run(self):

        try:

            working_template = self.template_path
            working_title = self.title_path

            template_output = ""
            title_output = ""

            # 有插入文件时执行同步扩展
            if self.insert_path:

                names = read_insert_names(
                    self.insert_path
                )

                timestamp = datetime.now().strftime(
                    "%Y%m%d%H%M%S"
                )

                # Template独立定位
                template_output = expand_template(
                    self.template_path,
                    names,
                    self.template_anchor,
                    self.output_dir,
                    timestamp
                )

                # Title独立定位
                title_output = expand_title(
                    self.title_path,
                    names,
                    self.title_anchor,
                    self.output_dir,
                    timestamp
                )

                working_template = template_output
                working_title = title_output

            # 执行原有对应关系生成
            total = run_mapping(
                working_template,
                working_title,
                self.output_path
            )

            self.completed.emit(
                total,
                self.output_path,
                template_output,
                title_output
            )

        except Exception as e:

            self.failed.emit(str(e))


# ============================================================
# 10. 卡片组件
# ============================================================

class SectionCard(QFrame):

    def __init__(self, title, description=""):

        super().__init__()

        self.setObjectName("sectionCard")

        self.setSizePolicy(
            QSizePolicy.Policy.Expanding,
            QSizePolicy.Policy.Minimum
        )

        self.main_layout = QVBoxLayout(self)

        self.main_layout.setContentsMargins(
            20, 17, 20, 17
        )

        self.main_layout.setSpacing(12)

        title_label = QLabel(title)
        title_label.setObjectName("sectionTitle")
        title_label.setWordWrap(True)

        self.main_layout.addWidget(title_label)

        if description:

            desc = QLabel(description)
            desc.setObjectName("sectionDescription")
            desc.setWordWrap(True)

            self.main_layout.addWidget(desc)

        self.content = QVBoxLayout()
        self.content.setSpacing(12)

        self.main_layout.addLayout(self.content)


# ============================================================
# 11. 主界面
# ============================================================

class App(QWidget):

    def __init__(self, config):

        super().__init__()

        self.config = config
        self.worker = None

        self.init_ui()

    def init_ui(self):

        self.setWindowTitle("FAI对应关系生成工具 V2.2")

        self.resize(1050, 850)
        self.setMinimumSize(720, 600)

        self.setObjectName("App")

        outer = QVBoxLayout(self)

        outer.setContentsMargins(22, 18, 22, 18)
        outer.setSpacing(12)

        # ====================================================
        # 顶部标题
        # ====================================================

        header = QHBoxLayout()

        title_layout = QVBoxLayout()
        title_layout.setSpacing(5)

        main_title = QLabel("FAI 对应关系生成工具")
        main_title.setObjectName("mainTitle")

        subtitle = QLabel(
            "Template 与 Title 自动匹配  ·  Excel 对应关系表生成"
        )
        subtitle.setObjectName("mainSubtitle")

        title_layout.addWidget(main_title)
        title_layout.addWidget(subtitle)

        header.addLayout(title_layout)
        header.addStretch()

        version = QLabel("PySide6 V2.2")
        version.setObjectName("versionLabel")
        version.setAlignment(Qt.AlignmentFlag.AlignCenter)
        version.setFixedSize(115, 48)

        header.addWidget(version)

        outer.addLayout(header)

        # ====================================================
        # 滚动区域
        # ====================================================

        self.scroll = QScrollArea()

        self.scroll.setWidgetResizable(True)

        self.scroll.setFrameShape(
            QFrame.Shape.NoFrame
        )

        self.scroll.setHorizontalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAlwaysOff
        )

        self.scroll.setVerticalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAsNeeded
        )

        self.content_widget = QWidget()

        content_layout = QVBoxLayout(
            self.content_widget
        )

        content_layout.setContentsMargins(2, 2, 8, 12)
        content_layout.setSpacing(14)

        # ====================================================
        # 01 输入文件
        # ====================================================

        card1 = SectionCard(
            "01  输入文件",
            "选择需要参与FAI对应关系匹配的原始文件。"
        )

        grid1 = QGridLayout()

        grid1.setHorizontalSpacing(12)
        grid1.setVerticalSpacing(12)

        grid1.setColumnMinimumWidth(0, 105)
        grid1.setColumnMinimumWidth(2, 105)
        grid1.setColumnStretch(1, 1)

        self.input_template = self.create_input(
            self.config.get("template_path", ""),
            "请选择Template Excel文件"
        )

        self.input_title = self.create_input(
            self.config.get("title_path", ""),
            "请选择Title CSV文件"
        )

        self.btn_template = self.create_button(
            "浏览文件", "browseButton"
        )

        self.btn_title = self.create_button(
            "浏览文件", "browseButton"
        )

        self.btn_template.clicked.connect(
            self.select_template
        )

        self.btn_title.clicked.connect(
            self.select_title
        )

        grid1.addWidget(
            self.create_label("Template文件"), 0, 0
        )

        grid1.addWidget(
            self.input_template, 0, 1
        )

        grid1.addWidget(
            self.btn_template, 0, 2
        )

        grid1.addWidget(
            self.create_label("Title文件"), 1, 0
        )

        grid1.addWidget(
            self.input_title, 1, 1
        )

        grid1.addWidget(
            self.btn_title, 1, 2
        )

        card1.content.addLayout(grid1)

        content_layout.addWidget(card1)

        # ====================================================
        # 02 Template / Title同步扩展
        # ====================================================

        card2 = SectionCard(
            "02  Template / Title 同步扩展",
            "可选功能：使用同一份新增FAI清单，分别在Template和Title中指定位置插入。"
        )

        grid2 = QGridLayout()

        grid2.setHorizontalSpacing(12)
        grid2.setVerticalSpacing(12)

        grid2.setColumnMinimumWidth(0, 125)
        grid2.setColumnMinimumWidth(2, 170)
        grid2.setColumnStretch(1, 1)

        # 插入内容文件
        self.input_insert = self.create_input(
            self.config.get("insert_path", ""),
            "请选择新增FAI清单CSV文件"
        )

        self.btn_insert = self.create_button(
            "选择文件", "browseButton"
        )

        self.btn_insert.clicked.connect(
            self.select_insert
        )

        grid2.addWidget(
            self.create_label("新增内容文件"), 0, 0
        )

        grid2.addWidget(
            self.input_insert, 0, 1
        )

        grid2.addWidget(
            self.btn_insert, 0, 2
        )

        # Template定位名称
        self.input_template_anchor = self.create_input(
            self.config.get("template_anchor", ""),
            "例如：AAA"
        )

        grid2.addWidget(
            self.create_label("Template定位名称"), 1, 0
        )

        grid2.addWidget(
            self.input_template_anchor, 1, 1
        )

        hint1 = QLabel(
            "在CPK工作表的FAI#ROW列中查找"
        )

        hint1.setObjectName("hintLabel")
        hint1.setWordWrap(True)

        grid2.addWidget(hint1, 1, 2)

        # Title定位名称
        self.input_title_anchor = self.create_input(
            self.config.get("title_anchor", ""),
            "例如：BBB 或 AX"
        )

        grid2.addWidget(
            self.create_label("Title定位名称"), 2, 0
        )

        grid2.addWidget(
            self.input_title_anchor, 2, 1
        )

        hint2 = QLabel(
            "在Title第一行中查找，也支持Excel列号"
        )

        hint2.setObjectName("hintLabel")
        hint2.setWordWrap(True)

        grid2.addWidget(hint2, 2, 2)

        card2.content.addLayout(grid2)

        # 提示信息
        notice = QLabel(
            "说明：Template在定位名称所在行下方插入；"
            "Title在定位名称所在列右侧插入。"
            "新增数量和名称均由CSV文件自动读取。"
        )

        notice.setObjectName("noticeLabel")
        notice.setWordWrap(True)

        card2.content.addWidget(notice)

        self.insert_count_label = QLabel(
            "当前新增数量：未选择文件"
        )

        self.insert_count_label.setObjectName(
            "countLabel"
        )

        card2.content.addWidget(
            self.insert_count_label
        )

        content_layout.addWidget(card2)

        # ====================================================
        # 03 输出设置
        # ====================================================

        card3 = SectionCard(
            "03  输出设置",
            "选择保存文件夹，文件名由程序自动生成。"
        )

        grid3 = QGridLayout()

        grid3.setHorizontalSpacing(12)
        grid3.setVerticalSpacing(12)

        grid3.setColumnMinimumWidth(0, 105)
        grid3.setColumnMinimumWidth(2, 105)
        grid3.setColumnStretch(1, 1)

        self.input_output = self.create_input(
            self.config.get("output_dir", ""),
            "请选择输出文件夹"
        )

        self.btn_output = self.create_button(
            "选择文件夹", "browseButton"
        )

        self.btn_output.clicked.connect(
            self.select_output
        )

        grid3.addWidget(
            self.create_label("保存位置"), 0, 0
        )

        grid3.addWidget(
            self.input_output, 0, 1
        )

        grid3.addWidget(
            self.btn_output, 0, 2
        )

        card3.content.addLayout(grid3)

        preview = QFrame()
        preview.setObjectName("previewFrame")

        preview_layout = QVBoxLayout(preview)

        preview_layout.setContentsMargins(
            12, 9, 12, 9
        )

        preview_layout.setSpacing(4)

        preview_title = QLabel("自动生成的文件名")
        preview_title.setObjectName("previewTitle")

        self.filename_label = QLabel()
        self.filename_label.setObjectName(
            "previewFilename"
        )

        preview_layout.addWidget(preview_title)
        preview_layout.addWidget(self.filename_label)

        card3.content.addWidget(preview)

        content_layout.addWidget(card3)

        # ====================================================
        # 04 原有处理规则
        # ====================================================

        card4 = SectionCard(
            "04  原有处理规则",
            "新增扩展功能不会改变原有匹配方向和固定映射规则。"
        )

        rules = [
            ("01", "查找表头",
             "扫描CPK工作表前20行，定位FAI#ROW。"),

            ("02", "固定映射",
             "Template第9行固定映射Title的A列。"),

            ("03", "过滤空值",
             "自动跳过空白FAI#ROW数据。"),

            ("04", "自动匹配",
             "根据FAI#ROW内容匹配Title CSV第一行。")
        ]

        rule_grid = QGridLayout()
        rule_grid.setSpacing(9)

        for i, (number, name, desc) in enumerate(rules):

            item = QFrame()
            item.setObjectName("ruleItem")

            item_layout = QHBoxLayout(item)

            item_layout.setContentsMargins(
                10, 8, 10, 8
            )

            item_layout.setSpacing(8)

            num = QLabel(number)
            num.setObjectName("ruleNumber")

            name_label = QLabel(name)
            name_label.setObjectName("ruleName")

            desc_label = QLabel(desc)
            desc_label.setObjectName(
                "ruleDescription"
            )

            desc_label.setWordWrap(True)

            item_layout.addWidget(num)
            item_layout.addWidget(name_label)
            item_layout.addWidget(desc_label, 1)

            rule_grid.addWidget(
                item, i // 2, i % 2
            )

        card4.content.addLayout(rule_grid)

        content_layout.addWidget(card4)

        content_layout.addItem(
            QSpacerItem(
                10, 10,
                QSizePolicy.Policy.Minimum,
                QSizePolicy.Policy.Expanding
            )
        )

        self.scroll.setWidget(
            self.content_widget
        )

        outer.addWidget(self.scroll, 1)

        # ====================================================
        # 固定底部操作栏
        # ====================================================

        footer = QFrame()
        footer.setObjectName("footer")

        footer_layout = QVBoxLayout(footer)

        footer_layout.setContentsMargins(
            0, 5, 0, 0
        )

        footer_layout.setSpacing(9)

        status_layout = QHBoxLayout()

        self.status_dot = QLabel("●")
        self.status_dot.setObjectName("statusDot")

        self.status_label = QLabel(
            "准备就绪，请选择文件并开始生成。"
        )

        self.status_label.setObjectName("statusText")
        self.status_label.setWordWrap(True)

        status_layout.addWidget(self.status_dot)
        status_layout.addWidget(self.status_label, 1)

        footer_layout.addLayout(status_layout)

        self.progress = QProgressBar()

        self.progress.setObjectName("progressBar")
        self.progress.setFixedHeight(7)
        self.progress.setTextVisible(False)
        self.progress.setRange(0, 1)
        self.progress.setValue(0)

        footer_layout.addWidget(self.progress)

        button_layout = QHBoxLayout()

        self.btn_open_folder = self.create_button(
            "打开输出文件夹",
            "secondaryButton"
        )

        self.btn_open_folder.clicked.connect(
            self.open_output_folder
        )

        self.btn_generate = self.create_button(
            "生成对应关系表",
            "primaryButton"
        )

        self.btn_generate.setMinimumWidth(200)

        self.btn_generate.clicked.connect(
            self.do_generate
        )

        button_layout.addWidget(
            self.btn_open_folder
        )

        button_layout.addStretch()

        button_layout.addWidget(
            self.btn_generate
        )

        footer_layout.addLayout(button_layout)

        outer.addWidget(footer)

        # ====================================================
        # 样式
        # ====================================================

        self.setStyleSheet("""

            QWidget#App {
                background-color: #f3f6fb;
                color: #263247;
                font-family: "PingFang SC",
                             "Microsoft YaHei", Arial;
                font-size: 13px;
            }

            QWidget {
                background-color: transparent;
            }

            QScrollArea {
                background-color: transparent;
                border: none;
            }

            QLabel#mainTitle {
                color: #1d2d46;
                font-size: 25px;
                font-weight: 700;
            }

            QLabel#mainSubtitle {
                color: #8491a5;
                font-size: 13px;
            }

            QLabel#versionLabel {
                color: #2676d2;
                background-color: #e6f0ff;
                border-radius: 9px;
                font-weight: 700;
            }

            QFrame#sectionCard {
                background-color: #ffffff;
                border: 1px solid #e0e7f1;
                border-radius: 11px;
            }

            QLabel#sectionTitle {
                color: #253650;
                font-size: 16px;
                font-weight: 700;
            }

            QLabel#sectionDescription {
                color: #8793a5;
                font-size: 12px;
            }

            QLabel#fieldLabel {
                color: #48566b;
                font-weight: 600;
            }

            QLabel#hintLabel {
                color: #8491a5;
                font-size: 11px;
            }

            QLabel#noticeLabel {
                color: #3478d4;
                background-color: #edf4ff;
                border-radius: 6px;
                padding: 9px;
                font-size: 12px;
            }

            QLabel#countLabel {
                color: #3478d4;
                font-size: 12px;
                font-weight: 600;
            }

            QLineEdit {
                background-color: #fbfcfe;
                border: 1px solid #dce2eb;
                border-radius: 7px;
                padding: 7px 10px;
                color: #34435a;
                min-width: 0px;
            }

            QLineEdit:focus {
                background-color: #ffffff;
                border: 1px solid #4387e3;
            }

            QPushButton {
                border-radius: 7px;
                padding: 8px 12px;
            }

            QPushButton#browseButton {
                background-color: #edf4ff;
                color: #3478d4;
                border: 1px solid #dce7f7;
                font-weight: 600;
            }

            QPushButton#browseButton:hover {
                background-color: #dfeeff;
            }

            QFrame#previewFrame {
                background-color: #edf4ff;
                border: 1px solid #dce9fc;
                border-radius: 7px;
            }

            QLabel#previewTitle {
                color: #7488a5;
                font-size: 11px;
            }

            QLabel#previewFilename {
                color: #2467b8;
                font-size: 14px;
                font-weight: 700;
            }

            QFrame#ruleItem {
                background-color: #f8fafd;
                border: 1px solid #edf0f5;
                border-radius: 7px;
            }

            QLabel#ruleNumber {
                color: #3478d4;
                font-weight: 700;
            }

            QLabel#ruleName {
                color: #34435a;
                font-weight: 600;
                font-size: 12px;
            }

            QLabel#ruleDescription {
                color: #7d899b;
                font-size: 11px;
            }

            QLabel#statusDot {
                color: #24a36a;
                font-size: 15px;
            }

            QLabel#statusText {
                color: #69788e;
                font-size: 12px;
            }

            QProgressBar#progressBar {
                background-color: #e7ebf2;
                border: none;
                border-radius: 3px;
            }

            QProgressBar#progressBar::chunk {
                background-color: #3478d4;
                border-radius: 3px;
            }

            QPushButton#primaryButton {
                background-color: #087bd7;
                color: white;
                border: none;
                font-size: 14px;
                font-weight: 700;
                min-height: 32px;
            }

            QPushButton#primaryButton:hover {
                background-color: #0668bb;
            }

            QPushButton#primaryButton:disabled {
                background-color: #aabbd1;
            }

            QPushButton#secondaryButton {
                background-color: #ffffff;
                color: #53647c;
                border: 1px solid #dce2eb;
                min-height: 32px;
            }

            QPushButton#secondaryButton:hover {
                background-color: #f1f5fb;
            }

            QScrollBar:vertical {
                background-color: #edf1f6;
                width: 9px;
                border-radius: 4px;
                margin: 2px;
            }

            QScrollBar::handle:vertical {
                background-color: #bdc9d9;
                border-radius: 4px;
                min-height: 30px;
            }

            QScrollBar::handle:vertical:hover {
                background-color: #91a6c0;
            }

            QScrollBar::add-line:vertical,
            QScrollBar::sub-line:vertical {
                height: 0px;
            }

        """)

        self.update_filename()

        self.update_insert_count()

    # ========================================================
    # 控件创建
    # ========================================================

    def create_label(self, text):

        label = QLabel(text)
        label.setObjectName("fieldLabel")

        label.setAlignment(
            Qt.AlignmentFlag.AlignVCenter |
            Qt.AlignmentFlag.AlignLeft
        )

        return label

    def create_input(self, value="", placeholder=""):

        edit = QLineEdit(value)

        edit.setPlaceholderText(placeholder)
        edit.setFixedHeight(40)
        edit.setClearButtonEnabled(True)

        edit.setSizePolicy(
            QSizePolicy.Policy.Expanding,
            QSizePolicy.Policy.Fixed
        )

        return edit

    def create_button(self, text, style_name):

        button = QPushButton(text)

        button.setObjectName(style_name)
        button.setFixedHeight(40)

        button.setSizePolicy(
            QSizePolicy.Policy.Fixed,
            QSizePolicy.Policy.Fixed
        )

        return button

    # ========================================================
    # 文件选择
    # ========================================================

    def select_template(self):

        current = self.input_template.text().strip()

        start = (
            os.path.dirname(current)
            if os.path.isfile(current)
            else ""
        )

        path, _ = QFileDialog.getOpenFileName(
            self,
            "选择Template文件",
            start,
            "Excel Files (*.xlsx)"
        )

        if path:
            self.input_template.setText(path)

    def select_title(self):

        current = self.input_title.text().strip()

        start = (
            os.path.dirname(current)
            if os.path.isfile(current)
            else ""
        )

        path, _ = QFileDialog.getOpenFileName(
            self,
            "选择Title文件",
            start,
            "CSV Files (*.csv)"
        )

        if path:
            self.input_title.setText(path)

    def select_insert(self):

        current = self.input_insert.text().strip()

        start = (
            os.path.dirname(current)
            if os.path.isfile(current)
            else ""
        )

        path, _ = QFileDialog.getOpenFileName(
            self,
            "选择新增FAI清单",
            start,
            "CSV Files (*.csv)"
        )

        if path:

            self.input_insert.setText(path)

            try:

                names = read_insert_names(path)

                self.insert_count_label.setText(
                    f"当前新增数量：{len(names)} 个FAI"
                )

                self.set_status(
                    f"新增清单读取成功，共{len(names)}个FAI。",
                    "ready"
                )

            except Exception as e:

                self.insert_count_label.setText(
                    "当前新增数量：读取失败"
                )

                QMessageBox.warning(
                    self,
                    "读取失败",
                    str(e)
                )

    def select_output(self):

        current = self.input_output.text().strip()

        if not os.path.isdir(current):
            current = ""

        path = QFileDialog.getExistingDirectory(
            self,
            "选择输出文件夹",
            current
        )

        if path:
            self.input_output.setText(path)

    # ========================================================
    # 新增数量显示
    # ========================================================

    def update_insert_count(self):

        path = self.input_insert.text().strip()

        if not path or not os.path.isfile(path):

            self.insert_count_label.setText(
                "当前新增数量：未选择文件"
            )

            return

        try:

            names = read_insert_names(path)

            self.insert_count_label.setText(
                f"当前新增数量：{len(names)} 个FAI"
            )

        except Exception:

            self.insert_count_label.setText(
                "当前新增数量：读取失败"
            )

    # ========================================================
    # 输出文件名
    # ========================================================

    def update_filename(self):

        timestamp = datetime.now().strftime(
            "%Y%m%d%H%M"
        )

        self.filename_label.setText(
            f"对应关系表{timestamp}.xlsx"
        )

    # ========================================================
    # 状态显示
    # ========================================================

    def set_status(self, message, state="ready"):

        self.status_label.setText(message)

        colors = {
            "ready": "#24a36a",
            "running": "#3478d4",
            "success": "#24a36a",
            "error": "#e05252"
        }

        color = colors.get(
            state,
            "#24a36a"
        )

        self.status_dot.setStyleSheet(
            f"color: {color}; font-size: 15px;"
        )

    # ========================================================
    # 打开输出文件夹
    # ========================================================

    def open_output_folder(self):

        path = self.input_output.text().strip()

        if not path or not os.path.isdir(path):

            QMessageBox.warning(
                self,
                "提示",
                "请先选择有效的输出文件夹！"
            )

            return

        QDesktopServices.openUrl(
            QUrl.fromLocalFile(path)
        )

    # ========================================================
    # 运行状态
    # ========================================================

    def set_running_state(self, running):

        widgets = [
            self.input_template,
            self.input_title,
            self.input_insert,
            self.input_output,
            self.input_template_anchor,
            self.input_title_anchor,
            self.btn_template,
            self.btn_title,
            self.btn_insert,
            self.btn_output,
            self.btn_open_folder
        ]

        for widget in widgets:
            widget.setEnabled(not running)

        self.btn_generate.setEnabled(not running)

        if running:

            self.btn_generate.setText("正在处理...")

            self.progress.setRange(0, 0)

            self.set_status(
                "正在处理文件，请稍候...",
                "running"
            )

        else:

            self.btn_generate.setText(
                "生成对应关系表"
            )

            self.progress.setRange(0, 1)
            self.progress.setValue(0)

    # ========================================================
    # 开始生成
    # ========================================================

    def do_generate(self):

        template_path = self.input_template.text().strip()
        title_path = self.input_title.text().strip()
        insert_path = self.input_insert.text().strip()
        output_dir = self.input_output.text().strip()

        template_anchor = (
            self.input_template_anchor.text().strip()
        )

        title_anchor = (
            self.input_title_anchor.text().strip()
        )

        # 基本文件检查
        if not template_path or not os.path.isfile(template_path):

            QMessageBox.warning(
                self,
                "文件错误",
                "请选择有效的Template文件！"
            )

            return

        if not title_path or not os.path.isfile(title_path):

            QMessageBox.warning(
                self,
                "文件错误",
                "请选择有效的Title CSV文件！"
            )

            return

        if not output_dir or not os.path.isdir(output_dir):

            QMessageBox.warning(
                self,
                "路径错误",
                "请选择有效的输出文件夹！"
            )

            return

        # 如果选择了新增文件，则必须填写两个独立定位点
        if insert_path:

            if not os.path.isfile(insert_path):

                QMessageBox.warning(
                    self,
                    "文件错误",
                    "新增内容文件不存在！"
                )

                return

            if not template_anchor:

                QMessageBox.warning(
                    self,
                    "参数错误",
                    "请输入Template定位名称！"
                )

                return

            if not title_anchor:

                QMessageBox.warning(
                    self,
                    "参数错误",
                    "请输入Title定位名称或列号！"
                )

                return

            try:

                names = read_insert_names(insert_path)

                if not names:
                    raise Exception("新增清单为空！")

            except Exception as e:

                QMessageBox.critical(
                    self,
                    "新增清单错误",
                    str(e)
                )

                return

        # 保存用户配置
        config = {
            "template_path": template_path,
            "title_path": title_path,
            "insert_path": insert_path,
            "output_dir": output_dir,
            "template_anchor": template_anchor,
            "title_anchor": title_anchor
        }

        try:
            save_config(config)

        except Exception as e:

            QMessageBox.warning(
                self,
                "配置提醒",
                f"配置保存失败：{e}"
            )

        timestamp = datetime.now().strftime(
            "%Y%m%d%H%M"
        )

        output_path = os.path.join(
            output_dir,
            f"对应关系表{timestamp}.xlsx"
        )

        # 防止覆盖已有文件
        if os.path.exists(output_path):

            timestamp = datetime.now().strftime(
                "%Y%m%d%H%M%S"
            )

            output_path = os.path.join(
                output_dir,
                f"对应关系表{timestamp}.xlsx"
            )

        self.set_running_state(True)

        self.worker = MappingWorker(
            template_path,
            title_path,
            output_path,
            insert_path,
            template_anchor,
            title_anchor,
            output_dir
        )

        self.worker.completed.connect(
            self.on_completed
        )

        self.worker.failed.connect(
            self.on_failed
        )

        self.worker.start()

    # ========================================================
    # 生成成功
    # ========================================================

    def on_completed(
        self,
        total,
        output_path,
        template_output,
        title_output
    ):

        self.set_running_state(False)

        self.set_status(
            f"生成成功！共输出{total}行记录。",
            "success"
        )

        message = (
            f"对应关系表生成成功！\n\n"
            f"输出记录：{total}行\n\n"
            f"输出文件：\n{output_path}"
        )

        if template_output and title_output:

            message += (
                "\n\n========== 同步扩展结果 ==========\n\n"
                f"Template扩展文件：\n{template_output}\n\n"
                f"Title扩展文件：\n{title_output}\n\n"
                "两个定位名称独立使用。\n"
                "原始文件没有被修改。"
            )

        QMessageBox.information(
            self,
            "生成成功",
            message
        )

    # ========================================================
    # 生成失败
    # ========================================================

    def on_failed(self, error):

        self.set_running_state(False)

        self.set_status(
            "处理失败，请检查错误信息。",
            "error"
        )

        QMessageBox.critical(
            self,
            "生成失败",
            f"执行过程中出现异常：\n\n{error}"
        )

    # ========================================================
    # 关闭程序
    # ========================================================

    def closeEvent(self, event):

        if self.worker is not None and self.worker.isRunning():

            reply = QMessageBox.question(
                self,
                "确认退出",
                "当前仍在处理文件，确定退出吗？",

                QMessageBox.StandardButton.Yes |
                QMessageBox.StandardButton.No,

                QMessageBox.StandardButton.No
            )

            if reply == QMessageBox.StandardButton.No:

                event.ignore()
                return

            self.worker.wait()

        event.accept()


# ============================================================
# 12. 主程序
# ============================================================

def main():

    app = QApplication(sys.argv)

    app.setStyle("Fusion")

    app.setFont(
        QFont("PingFang SC", 13)
    )

    config = load_config()

    window = App(config)

    window.show()

    sys.exit(app.exec())


if __name__ == "__main__":
    main()
