
import sys
import os
import csv
import json
import copy
import re
import hashlib
import logging
from datetime import datetime

from openpyxl import load_workbook, Workbook

from PySide6.QtWidgets import (
    QApplication, QWidget, QLabel, QLineEdit, QPushButton,
    QFileDialog, QGridLayout, QVBoxLayout, QHBoxLayout,
    QFrame, QProgressBar, QSizePolicy, QScrollArea,
    QSpacerItem, QComboBox, QDialog, QTextEdit
)
from PySide6.QtCore import Qt, QThread, Signal, QUrl
from PySide6.QtGui import QFont, QDesktopServices, QPalette, QColor


CONFIG_FILE = os.path.expanduser('~/.fai_mapping_config.json')
LOG_DIR = os.path.expanduser('~/.fai_mapping_logs')
LOG_FILE = os.path.join(LOG_DIR, 'FAI_Mapping_Tool.log')


# ============================================================
# 日志
# ============================================================

def get_logger():
    os.makedirs(LOG_DIR, exist_ok=True)

    logger = logging.getLogger('FAI_Mapping_Tool')
    logger.setLevel(logging.INFO)

    if not logger.handlers:
        handler = logging.FileHandler(
            LOG_FILE,
            mode='a',
            encoding='utf-8'
        )
        handler.setFormatter(
            logging.Formatter(
                '%(asctime)s | %(levelname)s | %(message)s',
                datefmt='%Y-%m-%d %H:%M:%S'
            )
        )
        logger.addHandler(handler)

    return logger


LOGGER = get_logger()


def log_operation(action, details='', level='info'):
    message = f'操作={action} | {details}'

    if level == 'exception':
        LOGGER.exception(message)
    elif level == 'warning':
        LOGGER.warning(message)
    else:
        LOGGER.info(message)


# ============================================================
# 自定义粉色弹窗
# 不再使用 QMessageBox / QInputDialog
# ============================================================

DIALOG_STYLE = """
QDialog {
    background-color: #FFFFFF;
    color: #59434C;
    font-family: "Microsoft YaHei", "PingFang SC", Arial;
    font-size: 13px;
}

QLabel {
    background-color: transparent;
    color: #59434C;
}

QLabel#dialogTitle {
    color: #503744;
    font-size: 17px;
    font-weight: 700;
}

QLabel#dialogMessage {
    color: #69545D;
    font-size: 13px;
    background-color: transparent;
}

QLabel#dialogIcon {
    color: #C96F91;
    font-size: 28px;
    font-weight: 700;
    background-color: #FFF0F4;
    border-radius: 25px;
    min-width: 50px;
    max-width: 50px;
    min-height: 50px;
    max-height: 50px;
}

QLineEdit {
    background-color: #FFFAFB;
    color: #59434C;
    border: 1px solid #EAD9DF;
    border-radius: 8px;
    padding: 9px 11px;
    min-height: 22px;
    selection-background-color: #F7D5E1;
    selection-color: #59434C;
}

QLineEdit:focus {
    background-color: #FFFFFF;
    border: 1px solid #D98BA8;
}

QTextEdit {
    background-color: #FFFAFB;
    color: #59434C;
    border: 1px solid #EAD9DF;
    border-radius: 8px;
    padding: 8px;
    selection-background-color: #F7D5E1;
    selection-color: #59434C;
}

QPushButton {
    background-color: #FFF0F4;
    color: #A95778;
    border: 1px solid #F2D3DE;
    border-radius: 8px;
    padding: 8px 20px;
    min-width: 75px;
    min-height: 20px;
    font-weight: 600;
}

QPushButton:hover {
    background-color: #F9DCE6;
    border: 1px solid #E7B8C9;
}

QPushButton:pressed {
    background-color: #F2C8D7;
}

QPushButton#primaryDialogButton {
    background-color: #C96F91;
    color: #FFFFFF;
    border: 1px solid #C96F91;
}

QPushButton#primaryDialogButton:hover {
    background-color: #B65C7E;
    border: 1px solid #B65C7E;
}

QPushButton#primaryDialogButton:pressed {
    background-color: #A94F70;
}

QPushButton#cancelDialogButton {
    background-color: #FFFFFF;
    color: #795D68;
    border: 1px solid #EAD9DF;
}

QPushButton#cancelDialogButton:hover {
    background-color: #FFF1F5;
}

QScrollBar:vertical {
    background-color: #FFF5F8;
    width: 9px;
    border-radius: 4px;
    margin: 2px;
}

QScrollBar::handle:vertical {
    background-color: #D9B9C5;
    border-radius: 4px;
    min-height: 25px;
}

QScrollBar::handle:vertical:hover {
    background-color: #C58FA2;
}

QScrollBar::add-line:vertical,
QScrollBar::sub-line:vertical {
    height: 0px;
}
"""


class PinkMessageDialog(QDialog):
    """
    自定义消息弹窗：
    information / warning / critical / question
    """

    def __init__(
        self,
        parent,
        title,
        message,
        level='info',
        question=False
    ):
        super().__init__(parent)

        self.setWindowTitle(title)
        self.setWindowFlags(
            Qt.WindowType.Dialog |
            Qt.WindowType.WindowTitleHint |
            Qt.WindowType.CustomizeWindowHint |
            Qt.WindowType.WindowCloseButtonHint
        )
        self.setModal(True)
        self.setMinimumWidth(430)
        self.setMaximumWidth(650)
        self.setStyleSheet(DIALOG_STYLE)

        self.result_yes = False

        icon_map = {
            'info': '✓',
            'success': '✓',
            'warning': '!',
            'critical': '×',
            'question': '?'
        }

        icon_text = icon_map.get(level, '✓')

        main_layout = QVBoxLayout(self)
        main_layout.setContentsMargins(25, 23, 25, 22)
        main_layout.setSpacing(17)

        header_layout = QHBoxLayout()
        header_layout.setSpacing(14)

        icon_label = QLabel(icon_text)
        icon_label.setObjectName('dialogIcon')
        icon_label.setAlignment(Qt.AlignmentFlag.AlignCenter)

        title_label = QLabel(title)
        title_label.setObjectName('dialogTitle')
        title_label.setWordWrap(True)

        header_layout.addWidget(icon_label)
        header_layout.addWidget(title_label, 1)

        main_layout.addLayout(header_layout)

        message_label = QLabel(str(message))
        message_label.setObjectName('dialogMessage')
        message_label.setWordWrap(True)
        message_label.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextSelectableByMouse
        )
        message_label.setMinimumWidth(350)
        message_label.setMaximumWidth(590)

        main_layout.addWidget(message_label)

        button_layout = QHBoxLayout()
        button_layout.addStretch()

        if question:
            cancel_button = QPushButton('取消')
            cancel_button.setObjectName('cancelDialogButton')
            cancel_button.clicked.connect(self.reject)

            yes_button = QPushButton('确定')
            yes_button.setObjectName('primaryDialogButton')
            yes_button.clicked.connect(self.accept)

            button_layout.addWidget(cancel_button)
            button_layout.addWidget(yes_button)

            yes_button.setDefault(True)
        else:
            ok_button = QPushButton('知道了')
            ok_button.setObjectName('primaryDialogButton')
            ok_button.clicked.connect(self.accept)

            button_layout.addWidget(ok_button)
            ok_button.setDefault(True)

        main_layout.addLayout(button_layout)

        self.adjustSize()

    @staticmethod
    def information(parent, title, message):
        dialog = PinkMessageDialog(
            parent, title, message, 'info'
        )
        dialog.exec()

    @staticmethod
    def warning(parent, title, message):
        dialog = PinkMessageDialog(
            parent, title, message, 'warning'
        )
        dialog.exec()

    @staticmethod
    def critical(parent, title, message):
        dialog = PinkMessageDialog(
            parent, title, message, 'critical'
        )
        dialog.exec()

    @staticmethod
    def question(parent, title, message):
        dialog = PinkMessageDialog(
            parent,
            title,
            message,
            level='question',
            question=True
        )
        return dialog.exec() == QDialog.DialogCode.Accepted


class PinkPasswordDialog(QDialog):
    """自定义密码输入弹窗，替代 QInputDialog。"""

    def __init__(self, parent, title, message):
        super().__init__(parent)

        self.setWindowTitle(title)
        self.setWindowFlags(
            Qt.WindowType.Dialog |
            Qt.WindowType.WindowTitleHint |
            Qt.WindowType.CustomizeWindowHint |
            Qt.WindowType.WindowCloseButtonHint
        )
        self.setModal(True)
        self.setMinimumWidth(420)
        self.setStyleSheet(DIALOG_STYLE)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(25, 23, 25, 22)
        layout.setSpacing(16)

        title_label = QLabel(title)
        title_label.setObjectName('dialogTitle')

        message_label = QLabel(message)
        message_label.setWordWrap(True)
        message_label.setObjectName('dialogMessage')

        self.password_input = QLineEdit()
        self.password_input.setEchoMode(
            QLineEdit.EchoMode.Password
        )
        self.password_input.setPlaceholderText('请输入密码')
        self.password_input.setMinimumHeight(42)

        layout.addWidget(title_label)
        layout.addWidget(message_label)
        layout.addWidget(self.password_input)

        buttons = QHBoxLayout()
        buttons.addStretch()

        cancel_button = QPushButton('取消')
        cancel_button.setObjectName('cancelDialogButton')
        cancel_button.clicked.connect(self.reject)

        confirm_button = QPushButton('确定')
        confirm_button.setObjectName('primaryDialogButton')
        confirm_button.clicked.connect(self.accept)

        buttons.addWidget(cancel_button)
        buttons.addWidget(confirm_button)

        layout.addLayout(buttons)

        self.password_input.returnPressed.connect(self.accept)
        self.password_input.setFocus()

    @staticmethod
    def get_text(parent, title, message):
        dialog = PinkPasswordDialog(parent, title, message)

        if dialog.exec() == QDialog.DialogCode.Accepted:
            return dialog.password_input.text(), True

        return '', False


# ============================================================
# 配置与密码
# ============================================================

def password_hash(password):
    return hashlib.sha256(
        password.encode('utf-8')
    ).hexdigest()


def load_config():
    defaults = {
        'template_path': '',
        'title_path': '',
        'insert_path': '',
        'output_dir': '',
        'template_anchor': '',
        'title_anchor': ''
    }

    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                config = json.load(f)

            for key, value in defaults.items():
                if key not in config:
                    config[key] = value

            if not config.get('output_dir'):
                old_path = config.get('output_path', '')
                if old_path:
                    config['output_dir'] = os.path.dirname(old_path)

            return config

        except Exception:
            pass

    return defaults


def save_config(config):
    with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
        json.dump(
            config,
            f,
            ensure_ascii=False,
            indent=2
        )


# ============================================================
# Excel / CSV 基础处理
# ============================================================

def col_num_to_letter(n):
    if n is None or n <= 0:
        return None

    result = ''

    while n:
        n, remainder = divmod(n - 1, 26)
        result = chr(65 + remainder) + result

    return result


def col_letter_to_num(letter):
    letter = str(letter).strip().upper()

    if not re.fullmatch('[A-Z]+', letter):
        raise ValueError('无效的Excel列号')

    result = 0

    for char in letter:
        result = result * 26 + ord(char) - 64

    return result


def read_csv_file(path):
    last_error = None

    for encoding in ('utf-8-sig', 'utf-8', 'gb18030'):
        try:
            with open(
                path,
                'r',
                encoding=encoding,
                newline=''
            ) as f:
                return list(csv.reader(f))

        except UnicodeDecodeError as e:
            last_error = e

    raise Exception(f'CSV文件编码无法识别：{last_error}')


def read_insert_names(path):
    ext = os.path.splitext(path)[1].lower()

    if ext == '.csv':
        rows = read_csv_file(path)
        values = [row[0] for row in rows if row]

    elif ext == '.xlsx':
        wb = load_workbook(
            path,
            read_only=True,
            data_only=True
        )

        try:
            ws = wb[wb.sheetnames[0]]

            values = [
                row[0]
                for row in ws.iter_rows(
                    min_col=1,
                    max_col=1,
                    values_only=True
                )
            ]

        finally:
            wb.close()

    else:
        raise Exception('清单格式仅支持CSV或XLSX文件！')

    names = []

    for value in values:
        if value is not None and str(value).strip():
            names.append(str(value).strip())

    headers = {
        'FAI#ROW',
        'FAI',
        'TITLE',
        'NAME',
        'FAI名称',
        '名称',
        '字段名称'
    }

    if names and names[0].upper() in headers:
        names = names[1:]

    if not names:
        raise Exception('清单中没有读取到有效的FAI名称！')

    if len(names) != len(set(names)):
        raise Exception('清单中存在重复名称，请检查文件！')

    return names


def find_fai_column(ws):
    for row in range(1, min(ws.max_row, 20) + 1):
        for col in range(1, ws.max_column + 1):
            value = ws.cell(row, col).value

            if value is not None and str(value).strip() == 'FAI#ROW':
                return col, row

    raise Exception('Template的前20行中没有找到FAI#ROW！')


def find_unique_value(values, target, description):
    target = str(target).strip()
    matches = []

    for index, value in enumerate(values):
        if value is not None and str(value).strip() == target:
            matches.append(index)

    if not matches:
        raise Exception(
            f'{description}中没有找到定位名称：{target}'
        )

    if len(matches) > 1:
        raise Exception(
            f"{description}中定位名称'{target}'出现了{len(matches)}次，无法确定位置！"
        )

    return matches[0]


# ============================================================
# Excel 样式复制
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


# ============================================================
# Template 新增
# ============================================================

def expand_template(
    template_path,
    names,
    anchor_name,
    output_dir,
    timestamp
):
    wb = load_workbook(template_path)

    try:
        if 'CPK' not in wb.sheetnames:
            raise Exception('Template中没有CPK工作表！')

        ws = wb['CPK']

        fai_col, header_row = find_fai_column(ws)

        values = [
            ws.cell(row, fai_col).value
            for row in range(header_row + 1, ws.max_row + 1)
        ]

        relative_index = find_unique_value(
            values,
            anchor_name,
            'Template的FAI#ROW列'
        )

        anchor_row = header_row + 1 + relative_index
        insert_start = anchor_row + 1

        ws.insert_rows(insert_start, len(names))

        for i, name in enumerate(names):
            target_row = insert_start + i

            copy_row_style(
                ws,
                anchor_row,
                target_row
            )

            ws.cell(
                row=target_row,
                column=fai_col
            ).value = name

        output_path = os.path.join(
            output_dir,
            f'Template_扩展_{timestamp}.xlsx'
        )

        wb.save(output_path)

        return output_path

    finally:
        wb.close()


# ============================================================
# Title 定位及新增
# ============================================================

def resolve_title_anchor(header, anchor):
    anchor = str(anchor).strip()

    matches = [
        i
        for i, value in enumerate(header)
        if value is not None and str(value).strip() == anchor
    ]

    if len(matches) > 1:
        raise Exception(
            f"Title第一行中定位名称'{anchor}'出现多次！"
        )

    if len(matches) == 1:
        return matches[0]

    try:
        col_num = col_letter_to_num(anchor)

    except ValueError:
        raise Exception(
            f"Title第一行中没有找到定位名称'{anchor}'，并且它不是有效的Excel列号！"
        )

    if col_num > len(header):
        raise Exception(
            f'Title目前只有{len(header)}列，无法定位到{anchor}列！'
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
        raise Exception('Title文件为空！')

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
        name
        for name in names
        if name in existing_names
    ]

    if duplicates:
        raise Exception(
            '以下新增名称已经存在于Title中：\n\n' +
            '\n'.join(duplicates)
        )

    new_rows = []

    for row_index, row in enumerate(rows):
        while len(row) <= insert_index:
            row.append('')

        if row_index == 0:
            insert_values = names
        else:
            insert_values = [''] * len(names)

        new_row = (
            row[:insert_index + 1] +
            insert_values +
            row[insert_index + 1:]
        )

        new_rows.append(new_row)

    output_path = os.path.join(
        output_dir,
        f'Title_扩展_{timestamp}.csv'
    )

    with open(
        output_path,
        'w',
        encoding='utf-8-sig',
        newline=''
    ) as f:
        writer = csv.writer(f)
        writer.writerows(new_rows)

    return output_path


# ============================================================
# Template 删除
# ============================================================

def delete_template_items(
    template_path,
    names,
    output_dir,
    timestamp
):
    wb = load_workbook(template_path)

    try:
        if 'CPK' not in wb.sheetnames:
            raise Exception('Template中没有CPK工作表！')

        ws = wb['CPK']

        fai_col, header_row = find_fai_column(ws)

        targets = set(names)
        matched_rows = []
        matched_names = set()

        for row in range(header_row + 1, ws.max_row + 1):
            value = ws.cell(row, fai_col).value

            if value is None:
                continue

            name = str(value).strip()

            if name in targets:
                matched_rows.append(row)
                matched_names.add(name)

        for row in reversed(matched_rows):
            ws.delete_rows(row, 1)

        output_path = os.path.join(
            output_dir,
            f'Template_删除_{timestamp}.xlsx'
        )

        wb.save(output_path)

        missing = sorted(targets - matched_names)

        return output_path, len(matched_rows), missing

    finally:
        wb.close()


# ============================================================
# Title 删除
# ============================================================

def delete_title_items(
    title_path,
    names,
    output_dir,
    timestamp
):
    rows = read_csv_file(title_path)

    if not rows:
        raise Exception('Title文件为空！')

    header = rows[0]
    targets = set(names)

    matched_indexes = [
        i
        for i, value in enumerate(header)
        if value is not None and str(value).strip() in targets
    ]

    matched_names = {
        str(header[i]).strip()
        for i in matched_indexes
    }

    matched_index_set = set(matched_indexes)

    keep_indexes = [
        i
        for i in range(len(header))
        if i not in matched_index_set
    ]

    new_rows = []

    for row in rows:
        new_row = [
            row[i] if i < len(row) else ''
            for i in keep_indexes
        ]

        new_rows.append(new_row)

    output_path = os.path.join(
        output_dir,
        f'Title_删除_{timestamp}.csv'
    )

    with open(
        output_path,
        'w',
        encoding='utf-8-sig',
        newline=''
    ) as f:
        writer = csv.writer(f)
        writer.writerows(new_rows)

    missing = sorted(targets - matched_names)

    return output_path, len(matched_indexes), missing


# ============================================================
# 原有对应关系生成逻辑
# ============================================================

def run_mapping(template_path, title_path, output_path):
    wb = load_workbook(
        template_path,
        read_only=True,
        data_only=True
    )

    try:
        if 'CPK' not in wb.sheetnames:
            raise Exception('Template中没有CPK工作表！')

        ws = wb['CPK']

        all_rows = list(
            ws.iter_rows(values_only=True)
        )

    finally:
        wb.close()

    if len(all_rows) < 9:
        raise Exception(
            'Template不足9行，无法执行原有固定映射！'
        )

    fai_col_idx = None
    header_row_idx = None

    for row_idx, row in enumerate(all_rows[:20]):
        for col_idx, value in enumerate(row):
            if value is not None and str(value).strip() == 'FAI#ROW':
                fai_col_idx = col_idx
                header_row_idx = row_idx
                break

        if fai_col_idx is not None:
            break

    if fai_col_idx is None:
        raise Exception(
            'Template前20行没有找到FAI#ROW！'
        )

    title_rows = read_csv_file(title_path)

    if not title_rows:
        raise Exception('Title文件为空！')

    title_header = title_rows[0]

    result_rows = []

    row9 = all_rows[8]

    fixed_value = (
        row9[fai_col_idx]
        if fai_col_idx < len(row9)
        else None
    )

    result_rows.append([
        str(fixed_value) if fixed_value is not None else '',
        9,
        'A',
        1
    ])

    for row_idx in range(
        header_row_idx + 1,
        len(all_rows)
    ):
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
            i
            for i, title in enumerate(title_header)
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

    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = '对应关系表'

    ws_out.append([
        'template_FAI#',
        'template_excel_row',
        'title_column_letter',
        'title_column_index'
    ])

    for result in result_rows:
        ws_out.append(result)

    wb_out.save(output_path)
    wb_out.close()

    return len(result_rows)


# ============================================================
# 后台工作线程
# ============================================================

class MappingWorker(QThread):

    completed = Signal(int, str, str, str, str)
    failed = Signal(str)

    def __init__(
        self,
        template_path,
        title_path,
        output_path,
        list_path,
        operation,
        template_anchor,
        title_anchor,
        output_dir
    ):
        super().__init__()

        self.template_path = template_path
        self.title_path = title_path
        self.output_path = output_path
        self.list_path = list_path
        self.operation = operation
        self.template_anchor = template_anchor
        self.title_anchor = title_anchor
        self.output_dir = output_dir

    def run(self):
        try:
            working_template = self.template_path
            working_title = self.title_path

            template_output = ''
            title_output = ''

            action_count = 0

            if self.list_path:
                names = read_insert_names(self.list_path)

                timestamp = datetime.now().strftime(
                    '%Y%m%d%H%M%S'
                )

                action_count = len(names)

                if self.operation == '新增':
                    template_output = expand_template(
                        self.template_path,
                        names,
                        self.template_anchor,
                        self.output_dir,
                        timestamp
                    )

                    title_output = expand_title(
                        self.title_path,
                        names,
                        self.title_anchor,
                        self.output_dir,
                        timestamp
                    )

                elif self.operation == '删除':
                    (
                        template_output,
                        template_count,
                        template_missing
                    ) = delete_template_items(
                        self.template_path,
                        names,
                        self.output_dir,
                        timestamp
                    )

                    (
                        title_output,
                        title_count,
                        title_missing
                    ) = delete_title_items(
                        self.title_path,
                        names,
                        self.output_dir,
                        timestamp
                    )

                    missing = sorted(
                        set(template_missing) |
                        set(title_missing)
                    )

                    log_operation(
                        '删除明细',
                        f'清单={self.list_path} | '
                        f'清单数量={len(names)} | '
                        f'Template删除行数={template_count} | '
                        f'Title删除列数={title_count} | '
                        f'未匹配名称={missing}'
                    )

                working_template = template_output
                working_title = title_output

            total = run_mapping(
                working_template,
                working_title,
                self.output_path
            )

            log_operation(
                self.operation,
                f'Template={self.template_path} | '
                f'Title={self.title_path} | '
                f'清单={self.list_path or "无"} | '
                f'清单数量={action_count} | '
                f'对应关系输出行数={total} | '
                f'结果=成功 | '
                f'输出={self.output_path}'
            )

            self.completed.emit(
                total,
                self.output_path,
                template_output,
                title_output,
                self.operation
            )

        except Exception as e:
            log_operation(
                self.operation,
                f'Template={self.template_path} | '
                f'Title={self.title_path} | '
                f'清单={self.list_path or "无"} | '
                f'结果=失败 | 异常={e}',
                'exception'
            )

            self.failed.emit(str(e))


# ============================================================
# 主界面卡片
# ============================================================

class SectionCard(QFrame):

    def __init__(self, title, description=''):
        super().__init__()

        self.setObjectName('sectionCard')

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
        title_label.setObjectName('sectionTitle')
        title_label.setWordWrap(True)

        self.main_layout.addWidget(title_label)

        if description:
            desc = QLabel(description)
            desc.setObjectName('sectionDescription')
            desc.setWordWrap(True)

            self.main_layout.addWidget(desc)

        self.content = QVBoxLayout()
        self.content.setSpacing(12)

        self.main_layout.addLayout(self.content)


# ============================================================
# 主程序界面
# ============================================================

class App(QWidget):

    def __init__(self, config):
        super().__init__()

        self.config = config
        self.worker = None

        self.init_ui()

    def init_ui(self):
        self.setWindowTitle('FAI对应关系生成工具 V7')

        self.resize(1050, 850)
        self.setMinimumSize(720, 600)
        self.setObjectName('App')

        outer = QVBoxLayout(self)

        outer.setContentsMargins(
            22, 18, 22, 18
        )

        outer.setSpacing(12)

        # 顶部标题
        header = QHBoxLayout()

        title_layout = QVBoxLayout()
        title_layout.setSpacing(5)

        main_title = QLabel('FAI 对应关系生成工具')
        main_title.setObjectName('mainTitle')

        subtitle = QLabel(
            'Template 与 Title 自动匹配  ·  Excel 对应关系表生成'
        )
        subtitle.setObjectName('mainSubtitle')

        title_layout.addWidget(main_title)
        title_layout.addWidget(subtitle)

        header.addLayout(title_layout)
        header.addStretch()

        version = QLabel('PySide6 V7')
        version.setObjectName('versionLabel')
        version.setAlignment(Qt.AlignmentFlag.AlignCenter)
        version.setFixedSize(115, 48)

        header.addWidget(version)

        outer.addLayout(header)

        # 滚动区域
        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.Shape.NoFrame)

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

        content_layout.setContentsMargins(
            2, 2, 8, 12
        )

        content_layout.setSpacing(14)

        # ----------------------------------------------------
        # 01 输入文件
        # ----------------------------------------------------

        card1 = SectionCard(
            '01  输入文件',
            '选择需要参与FAI对应关系匹配的原始文件。'
        )

        grid1 = QGridLayout()

        grid1.setHorizontalSpacing(12)
        grid1.setVerticalSpacing(12)

        grid1.setColumnMinimumWidth(0, 105)
        grid1.setColumnMinimumWidth(2, 105)
        grid1.setColumnStretch(1, 1)

        self.input_template = self.create_input(
            self.config.get('template_path', ''),
            '请选择Template Excel文件'
        )

        self.input_title = self.create_input(
            self.config.get('title_path', ''),
            '请选择Title CSV文件'
        )

        self.btn_template = self.create_button(
            '浏览文件',
            'browseButton'
        )

        self.btn_title = self.create_button(
            '浏览文件',
            'browseButton'
        )

        self.btn_template.clicked.connect(
            self.select_template
        )

        self.btn_title.clicked.connect(
            self.select_title
        )

        grid1.addWidget(
            self.create_label('Template文件'),
            0, 0
        )

        grid1.addWidget(
            self.input_template,
            0, 1
        )

        grid1.addWidget(
            self.btn_template,
            0, 2
        )

        grid1.addWidget(
            self.create_label('Title文件'),
            1, 0
        )

        grid1.addWidget(
            self.input_title,
            1, 1
        )

        grid1.addWidget(
            self.btn_title,
            1, 2
        )

        card1.content.addLayout(grid1)
        content_layout.addWidget(card1)

        # ----------------------------------------------------
        # 02 Template / Title 同步处理
        # ----------------------------------------------------

        card2 = SectionCard(
            '02  Template / Title 同步处理',
            '选择新增或删除操作，使用同一份CSV/XLSX清单同步处理Template与Title。'
        )

        grid2 = QGridLayout()

        grid2.setHorizontalSpacing(12)
        grid2.setVerticalSpacing(12)

        grid2.setColumnMinimumWidth(0, 125)
        grid2.setColumnMinimumWidth(2, 170)
        grid2.setColumnStretch(1, 1)

        self.input_insert = self.create_input(
            self.config.get('insert_path', ''),
            '请选择新增/删除FAI清单CSV或XLSX文件'
        )

        self.btn_insert = self.create_button(
            '选择文件',
            'browseButton'
        )

        self.btn_insert.clicked.connect(
            self.select_insert
        )

        self.operation_combo = QComboBox()

        self.operation_combo.addItems([
            '新增',
            '删除'
        ])

        self.operation_combo.setFixedHeight(40)

        self.operation_combo.setStyleSheet("""
            QComboBox {
                background-color: #FFFAFB;
                color: #59434C;
                border: 1px solid #EAD9DF;
                border-radius: 7px;
                padding: 6px 10px;
                selection-background-color: #F7D5E1;
                selection-color: #59434C;
            }

            QComboBox:hover {
                border: 1px solid #D98BA8;
                background-color: #FFF5F8;
                color: #59434C;
            }

            QComboBox:focus {
                border: 1px solid #D98BA8;
                background-color: #FFFFFF;
                color: #59434C;
            }

            QComboBox::drop-down {
                subcontrol-origin: padding;
                subcontrol-position: top right;
                width: 30px;
                border-left: 1px solid #F2D3DE;
                border-top-right-radius: 7px;
                border-bottom-right-radius: 7px;
                background-color: #FCE8EF;
            }

            QComboBox::drop-down:hover {
                background-color: #F7D5E1;
            }

            QComboBox QAbstractItemView {
                background-color: #FFFFFF;
                color: #59434C;
                border: 1px solid #EAD9DF;
                outline: 0;
                selection-background-color: #F7D5E1;
                selection-color: #59434C;
            }

            QComboBox QAbstractItemView::item {
                min-height: 34px;
                padding: 6px 10px;
                color: #59434C;
                background-color: #FFFFFF;
            }

            QComboBox QAbstractItemView::item:hover {
                color: #59434C;
                background-color: #FCE8EF;
            }

            QComboBox QAbstractItemView::item:selected {
                color: #59434C;
                background-color: #F7D5E1;
            }
        """)

        grid2.addWidget(
            self.create_label('操作类型'),
            0, 0
        )

        grid2.addWidget(
            self.operation_combo,
            0, 1
        )

        grid2.addWidget(
            self.create_label('清单文件'),
            1, 0
        )

        grid2.addWidget(
            self.input_insert,
            1, 1
        )

        grid2.addWidget(
            self.btn_insert,
            1, 2
        )

        self.input_template_anchor = self.create_input(
            self.config.get('template_anchor', ''),
            '例如：AAA'
        )

        grid2.addWidget(
            self.create_label('Template定位名称'),
            2, 0
        )

        grid2.addWidget(
            self.input_template_anchor,
            2, 1
        )

        hint1 = QLabel(
            '在CPK工作表的FAI#ROW列中查找'
        )

        hint1.setObjectName('hintLabel')
        hint1.setWordWrap(True)

        grid2.addWidget(hint1, 2, 2)

        self.input_title_anchor = self.create_input(
            self.config.get('title_anchor', ''),
            '例如：BBB 或 AX'
        )

        grid2.addWidget(
            self.create_label('Title定位名称'),
            3, 0
        )

        grid2.addWidget(
            self.input_title_anchor,
            3, 1
        )

        hint2 = QLabel(
            '在Title第一行中查找，也支持Excel列号'
        )

        hint2.setObjectName('hintLabel')
        hint2.setWordWrap(True)

        grid2.addWidget(hint2, 3, 2)

        card2.content.addLayout(grid2)

        notice = QLabel(
            '新增：Template在定位名称所在行下方插入，Title在定位名称所在列右侧插入。\n'
            '删除：按清单名称同时删除Template中对应整行，以及Title第一行中对应整列。\n'
            '新增和删除清单均支持CSV、XLSX，读取第一个工作表或文件的第一列。'
        )

        notice.setObjectName('noticeLabel')
        notice.setWordWrap(True)

        card2.content.addWidget(notice)

        self.insert_count_label = QLabel(
            '当前清单数量：未选择文件'
        )

        self.insert_count_label.setObjectName('countLabel')

        card2.content.addWidget(
            self.insert_count_label
        )

        content_layout.addWidget(card2)

        # ----------------------------------------------------
        # 03 输出设置
        # ----------------------------------------------------

        card3 = SectionCard(
            '03  输出设置',
            '选择保存文件夹，文件名由程序自动生成。'
        )

        grid3 = QGridLayout()

        grid3.setHorizontalSpacing(12)
        grid3.setVerticalSpacing(12)

        grid3.setColumnMinimumWidth(0, 105)
        grid3.setColumnMinimumWidth(2, 105)
        grid3.setColumnStretch(1, 1)

        self.input_output = self.create_input(
            self.config.get('output_dir', ''),
            '请选择输出文件夹'
        )

        self.btn_output = self.create_button(
            '选择文件夹',
            'browseButton'
        )

        self.btn_output.clicked.connect(
            self.select_output
        )

        grid3.addWidget(
            self.create_label('保存位置'),
            0, 0
        )

        grid3.addWidget(
            self.input_output,
            0, 1
        )

        grid3.addWidget(
            self.btn_output,
            0, 2
        )

        card3.content.addLayout(grid3)

        preview = QFrame()
        preview.setObjectName('previewFrame')

        preview_layout = QVBoxLayout(preview)

        preview_layout.setContentsMargins(
            12, 9, 12, 9
        )

        preview_layout.setSpacing(4)

        preview_title = QLabel('自动生成的文件名')
        preview_title.setObjectName('previewTitle')

        self.filename_label = QLabel()
        self.filename_label.setObjectName('previewFilename')

        preview_layout.addWidget(preview_title)
        preview_layout.addWidget(self.filename_label)

        card3.content.addWidget(preview)

        content_layout.addWidget(card3)

        # ----------------------------------------------------
        # 04 原有处理规则
        # ----------------------------------------------------

        card4 = SectionCard(
            '04  原有处理规则',
            '新增和删除功能不会改变原有匹配方向和固定映射规则。'
        )

        rules = [
            ('01', '查找表头', '扫描CPK工作表前20行，定位FAI#ROW。'),
            ('02', '固定映射', 'Template第9行固定映射Title的A列。'),
            ('03', '过滤空值', '自动跳过空白FAI#ROW数据。'),
            ('04', '自动匹配', '根据FAI#ROW内容匹配Title CSV第一行。')
        ]

        rule_grid = QGridLayout()
        rule_grid.setSpacing(9)

        for i, (number, name, desc) in enumerate(rules):
            item = QFrame()
            item.setObjectName('ruleItem')

            item_layout = QHBoxLayout(item)

            item_layout.setContentsMargins(
                10, 8, 10, 8
            )

            item_layout.setSpacing(8)

            num = QLabel(number)
            num.setObjectName('ruleNumber')

            name_label = QLabel(name)
            name_label.setObjectName('ruleName')

            desc_label = QLabel(desc)
            desc_label.setObjectName('ruleDescription')
            desc_label.setWordWrap(True)

            item_layout.addWidget(num)
            item_layout.addWidget(name_label)
            item_layout.addWidget(desc_label, 1)

            rule_grid.addWidget(
                item,
                i // 2,
                i % 2
            )

        card4.content.addLayout(rule_grid)

        content_layout.addWidget(card4)

        content_layout.addItem(
            QSpacerItem(
                10,
                10,
                QSizePolicy.Policy.Minimum,
                QSizePolicy.Policy.Expanding
            )
        )

        self.scroll.setWidget(self.content_widget)

        outer.addWidget(self.scroll, 1)

        # ----------------------------------------------------
        # 底部区域
        # ----------------------------------------------------

        footer = QFrame()
        footer.setObjectName('footer')

        footer_layout = QVBoxLayout(footer)

        footer_layout.setContentsMargins(
            0, 5, 0, 0
        )

        footer_layout.setSpacing(9)

        status_layout = QHBoxLayout()

        self.status_dot = QLabel('●')
        self.status_dot.setObjectName('statusDot')

        self.status_label = QLabel(
            '准备就绪，请选择文件并开始生成。'
        )

        self.status_label.setObjectName('statusText')
        self.status_label.setWordWrap(True)

        status_layout.addWidget(self.status_dot)
        status_layout.addWidget(self.status_label, 1)

        footer_layout.addLayout(status_layout)

        self.progress = QProgressBar()
        self.progress.setObjectName('progressBar')
        self.progress.setFixedHeight(7)
        self.progress.setTextVisible(False)
        self.progress.setRange(0, 1)
        self.progress.setValue(0)

        footer_layout.addWidget(self.progress)

        button_layout = QHBoxLayout()

        self.btn_logs = self.create_button(
            '查看后台记录',
            'secondaryButton'
        )

        self.btn_logs.clicked.connect(
            self.view_logs
        )

        self.btn_open_folder = self.create_button(
            '打开输出文件夹',
            'secondaryButton'
        )

        self.btn_open_folder.clicked.connect(
            self.open_output_folder
        )

        self.btn_generate = self.create_button(
            '生成对应关系表',
            'primaryButton'
        )

        self.btn_generate.setMinimumWidth(200)

        self.btn_generate.clicked.connect(
            self.do_generate
        )

        button_layout.addWidget(self.btn_logs)
        button_layout.addWidget(self.btn_open_folder)
        button_layout.addStretch()
        button_layout.addWidget(self.btn_generate)

        footer_layout.addLayout(button_layout)

        outer.addWidget(footer)

        # ----------------------------------------------------
        # 主界面粉色样式
        # ----------------------------------------------------

        self.setStyleSheet("""
            QWidget#App {
                background-color: #FFF5F8;
                color: #263247;
                font-family: "PingFang SC", "Microsoft YaHei", Arial;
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
                color: #503744;
                font-size: 25px;
                font-weight: 700;
            }

            QLabel#mainSubtitle {
                color: #A88D98;
                font-size: 13px;
            }

            QLabel#versionLabel {
                color: #C96F91;
                background-color: #FCE8EF;
                border-radius: 9px;
                font-weight: 700;
            }

            QFrame#sectionCard {
                background-color: #FFFFFF;
                border: 1px solid #F0DDE4;
                border-radius: 11px;
            }

            QLabel#sectionTitle {
                color: #59404B;
                font-size: 16px;
                font-weight: 700;
            }

            QLabel#sectionDescription {
                color: #A88D98;
                font-size: 12px;
            }

            QLabel#fieldLabel {
                color: #59434C;
                font-weight: 600;
            }

            QLabel#hintLabel {
                color: #A88D98;
                font-size: 11px;
            }

            QLabel#noticeLabel {
                color: #C96F91;
                background-color: #FFF0F4;
                border-radius: 6px;
                padding: 9px;
                font-size: 12px;
            }

            QLabel#countLabel {
                color: #C96F91;
                font-size: 12px;
                font-weight: 600;
            }

            QLineEdit {
                background-color: #FFFAFB;
                border: 1px solid #EAD9DF;
                border-radius: 7px;
                padding: 7px 10px;
                color: #59434C;
                min-width: 0px;
            }

            QLineEdit:focus {
                background-color: #FFFFFF;
                border: 1px solid #D98BA8;
            }

            QComboBox {
                background-color: #FFFAFB;
                color: #59434C;
                border: 1px solid #EAD9DF;
                border-radius: 7px;
                padding: 7px 10px;
                min-height: 24px;
            }

            QComboBox:hover,
            QComboBox:focus {
                background-color: #FFF5F8;
                color: #59434C;
                border: 1px solid #D98BA8;
            }

            QComboBox QAbstractItemView {
                background-color: #FFFFFF;
                color: #59434C;
                border: 1px solid #EAD9DF;
                selection-background-color: #F7D5E1;
                selection-color: #59434C;
                outline: 0;
            }

            QComboBox QAbstractItemView::item {
                color: #59434C;
                background-color: #FFFFFF;
                min-height: 34px;
                padding: 6px 10px;
            }

            QComboBox QAbstractItemView::item:hover,
            QComboBox QAbstractItemView::item:selected {
                color: #59434C;
                background-color: #F7D5E1;
            }

            QPushButton {
                border-radius: 7px;
                padding: 8px 12px;
            }

            QPushButton#browseButton {
                background-color: #FFF0F4;
                color: #C96F91;
                border: 1px solid #F2D3DE;
                font-weight: 600;
            }

            QPushButton#browseButton:hover {
                background-color: #F9DCE6;
            }

            QFrame#previewFrame {
                background-color: #FFF0F4;
                border: 1px solid #F2D3DE;
                border-radius: 7px;
            }

            QLabel#previewTitle {
                color: #A88D98;
                font-size: 11px;
            }

            QLabel#previewFilename {
                color: #B85F80;
                font-size: 14px;
                font-weight: 700;
            }

            QFrame#ruleItem {
                background-color: #FFFAFB;
                border: 1px solid #F3E4E9;
                border-radius: 7px;
            }

            QLabel#ruleNumber {
                color: #C96F91;
                font-weight: 700;
            }

            QLabel#ruleName {
                color: #59434C;
                font-weight: 600;
                font-size: 12px;
            }

            QLabel#ruleDescription {
                color: #A88D98;
                font-size: 11px;
            }

            QLabel#statusDot {
                color: #24A36A;
                font-size: 15px;
            }

            QLabel#statusText {
                color: #69788E;
                font-size: 12px;
            }

            QProgressBar#progressBar {
                background-color: #F2E6EA;
                border: none;
                border-radius: 3px;
            }

            QProgressBar#progressBar::chunk {
                background-color: #C96F91;
                border-radius: 3px;
            }

            QPushButton#primaryButton {
                background-color: #C96F91;
                color: white;
                border: none;
                font-size: 14px;
                font-weight: 700;
                min-height: 32px;
            }

            QPushButton#primaryButton:hover {
                background-color: #B65C7E;
            }

            QPushButton#primaryButton:disabled {
                background-color: #D8B8C4;
            }

            QPushButton#secondaryButton {
                background-color: #FFFFFF;
                color: #795D68;
                border: 1px solid #EAD9DF;
                min-height: 32px;
            }

            QPushButton#secondaryButton:hover {
                background-color: #FFF1F5;
            }

            QScrollBar:vertical {
                background-color: #FFF0F4;
                width: 9px;
                border-radius: 4px;
                margin: 2px;
            }

            QScrollBar::handle:vertical {
                background-color: #D9B9C5;
                border-radius: 4px;
                min-height: 30px;
            }

            QScrollBar::handle:vertical:hover {
                background-color: #C58FA2;
            }

            QScrollBar::add-line:vertical,
            QScrollBar::sub-line:vertical {
                height: 0px;
            }
        """)

        self.update_filename()
        self.update_insert_count()

    # ========================================================
    # 通用界面组件
    # ========================================================

    def create_label(self, text):
        label = QLabel(text)

        label.setObjectName('fieldLabel')

        label.setAlignment(
            Qt.AlignmentFlag.AlignVCenter |
            Qt.AlignmentFlag.AlignLeft
        )

        return label

    def create_input(self, value='', placeholder=''):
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
            else ''
        )

        path, _ = QFileDialog.getOpenFileName(
            self,
            '选择Template文件',
            start,
            'Excel Files (*.xlsx)'
        )

        if path:
            self.input_template.setText(path)

            log_operation(
                '选择Template',
                path
            )

    def select_title(self):
        current = self.input_title.text().strip()

        start = (
            os.path.dirname(current)
            if os.path.isfile(current)
            else ''
        )

        path, _ = QFileDialog.getOpenFileName(
            self,
            '选择Title文件',
            start,
            'CSV Files (*.csv)'
        )

        if path:
            self.input_title.setText(path)

            log_operation(
                '选择Title',
                path
            )

    def select_insert(self):
        current = self.input_insert.text().strip()

        start = (
            os.path.dirname(current)
            if os.path.isfile(current)
            else ''
        )

        path, _ = QFileDialog.getOpenFileName(
            self,
            '选择新增/删除FAI清单',
            start,
            'Supported Files (*.csv *.xlsx);;CSV Files (*.csv);;Excel Files (*.xlsx)'
        )

        if path:
            self.input_insert.setText(path)

            try:
                names = read_insert_names(path)

                self.insert_count_label.setText(
                    f'当前清单数量：{len(names)} 个FAI'
                )

                self.set_status(
                    f'清单读取成功，共{len(names)}个FAI。',
                    'ready'
                )

                log_operation(
                    '选择清单',
                    f'文件={path} | 数量={len(names)}'
                )

            except Exception as e:
                self.insert_count_label.setText(
                    '当前清单数量：读取失败'
                )

                PinkMessageDialog.warning(
                    self,
                    '读取失败',
                    str(e)
                )

    def select_output(self):
        current = self.input_output.text().strip()

        if not os.path.isdir(current):
            current = ''

        path = QFileDialog.getExistingDirectory(
            self,
            '选择输出文件夹',
            current
        )

        if path:
            self.input_output.setText(path)

            log_operation(
                '选择输出目录',
                path
            )

    # ========================================================
    # 文件信息更新
    # ========================================================

    def update_insert_count(self):
        path = self.input_insert.text().strip()

        if not path or not os.path.isfile(path):
            self.insert_count_label.setText(
                '当前清单数量：未选择文件'
            )
            return

        try:
            names = read_insert_names(path)

            self.insert_count_label.setText(
                f'当前清单数量：{len(names)} 个FAI'
            )

        except Exception:
            self.insert_count_label.setText(
                '当前清单数量：读取失败'
            )

    def update_filename(self):
        timestamp = datetime.now().strftime(
            '%Y%m%d%H%M'
        )

        self.filename_label.setText(
            f'对应关系表{timestamp}.xlsx'
        )

    def set_status(self, message, state='ready'):
        self.status_label.setText(message)

        colors = {
            'ready': '#24A36A',
            'running': '#C96F91',
            'success': '#24A36A',
            'error': '#E05252'
        }

        color = colors.get(state, '#24A36A')

        self.status_dot.setStyleSheet(
            f'color: {color}; font-size: 15px;'
        )

    # ========================================================
    # 查看后台日志
    # ========================================================

    def view_logs(self):
        config = load_config()

        saved_hash = config.get(
            'log_password_hash',
            ''
        )

        if not saved_hash:
            password, ok = PinkPasswordDialog.get_text(
                self,
                '首次设置日志密码',
                '请设置查看后台记录的密码：'
            )

            if not ok:
                return

            if len(password) < 4:
                PinkMessageDialog.warning(
                    self,
                    '密码过短',
                    '密码至少需要4位。'
                )
                return

            confirm, ok = PinkPasswordDialog.get_text(
                self,
                '确认日志密码',
                '请再次输入密码：'
            )

            if not ok:
                return

            if password != confirm:
                PinkMessageDialog.warning(
                    self,
                    '密码不一致',
                    '两次输入的密码不一致。'
                )
                return

            config['log_password_hash'] = password_hash(
                password
            )

            try:
                save_config(config)

            except Exception as e:
                PinkMessageDialog.critical(
                    self,
                    '保存失败',
                    f'日志密码保存失败：{e}'
                )
                return

            log_operation(
                '设置日志密码',
                '首次设置完成'
            )

        else:
            password, ok = PinkPasswordDialog.get_text(
                self,
                '验证日志密码',
                '请输入日志查看密码：'
            )

            if not ok:
                return

            if password_hash(password) != saved_hash:
                log_operation(
                    '查看日志',
                    '密码验证失败',
                    'warning'
                )

                PinkMessageDialog.warning(
                    self,
                    '密码错误',
                    '密码不正确，无法查看后台记录。'
                )

                return

        if os.path.exists(LOG_FILE):
            try:
                with open(
                    LOG_FILE,
                    'r',
                    encoding='utf-8'
                ) as f:
                    content = f.read()

            except Exception as e:
                PinkMessageDialog.critical(
                    self,
                    '读取失败',
                    str(e)
                )
                return

        else:
            content = '暂无后台记录。'

        log_operation(
            '查看日志',
            '密码验证通过'
        )

        dialog = QDialog(self)

        dialog.setWindowTitle('后台操作记录')
        dialog.resize(900, 600)
        dialog.setStyleSheet(DIALOG_STYLE)

        layout = QVBoxLayout(dialog)

        layout.setContentsMargins(
            20, 18, 20, 18
        )

        layout.setSpacing(12)

        path_label = QLabel(
            f'日志保存位置：{LOG_FILE}'
        )

        path_label.setWordWrap(True)
        path_label.setStyleSheet(
            'color: #A66F83; font-size: 12px;'
        )

        text_edit = QTextEdit()
        text_edit.setReadOnly(True)
        text_edit.setPlainText(content)

        layout.addWidget(path_label)
        layout.addWidget(text_edit, 1)

        close_button = QPushButton('关闭')
        close_button.setObjectName(
            'primaryDialogButton'
        )

        close_button.clicked.connect(
            dialog.accept
        )

        button_layout = QHBoxLayout()
        button_layout.addStretch()
        button_layout.addWidget(close_button)

        layout.addLayout(button_layout)

        dialog.exec()

    # ========================================================
    # 打开输出目录
    # ========================================================

    def open_output_folder(self):
        path = self.input_output.text().strip()

        if not path or not os.path.isdir(path):
            PinkMessageDialog.warning(
                self,
                '提示',
                '请先选择有效的输出文件夹！'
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
            self.operation_combo,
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
            self.btn_generate.setText('正在处理...')

            self.progress.setRange(0, 0)

            self.set_status(
                '正在处理文件，请稍候...',
                'running'
            )

        else:
            self.btn_generate.setText(
                '生成对应关系表'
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

        operation = self.operation_combo.currentText()

        if not template_path or not os.path.isfile(template_path):
            PinkMessageDialog.warning(
                self,
                '文件错误',
                '请选择有效的Template文件！'
            )
            return

        if not title_path or not os.path.isfile(title_path):
            PinkMessageDialog.warning(
                self,
                '文件错误',
                '请选择有效的Title文件！'
            )
            return

        if not output_dir or not os.path.isdir(output_dir):
            PinkMessageDialog.warning(
                self,
                '路径错误',
                '请选择有效的输出文件夹！'
            )
            return

        if operation == '删除' and not insert_path:
            PinkMessageDialog.warning(
                self,
                '缺少删除清单',
                '请选择需要删除的FAI清单文件！'
            )
            return

        if insert_path:
            if not os.path.isfile(insert_path):
                PinkMessageDialog.warning(
                    self,
                    '文件错误',
                    '清单文件不存在！'
                )
                return

            if operation == '新增':
                if not template_anchor:
                    PinkMessageDialog.warning(
                        self,
                        '参数错误',
                        '请输入Template定位名称！'
                    )
                    return

                if not title_anchor:
                    PinkMessageDialog.warning(
                        self,
                        '参数错误',
                        '请输入Title定位名称或列号！'
                    )
                    return

            try:
                names = read_insert_names(insert_path)

                if not names:
                    raise Exception('清单为空！')

            except Exception as e:
                PinkMessageDialog.critical(
                    self,
                    '清单错误',
                    str(e)
                )
                return

            if operation == '删除':
                reply = PinkMessageDialog.question(
                    self,
                    '确认删除',
                    f'本次清单共包含 {len(names)} 个名称。\n\n'
                    '程序将同时执行：\n'
                    '1. 删除Template的CPK工作表中对应的整行；\n'
                    '2. 删除Title第一行中对应的整列。\n\n'
                    '原始Template和Title不会被覆盖。\n\n'
                    '是否继续？'
                )

                if not reply:
                    return

        config = load_config()

        config.update({
            'template_path': template_path,
            'title_path': title_path,
            'insert_path': insert_path,
            'output_dir': output_dir,
            'template_anchor': template_anchor,
            'title_anchor': title_anchor
        })

        try:
            save_config(config)

        except Exception as e:
            PinkMessageDialog.warning(
                self,
                '配置提醒',
                f'配置保存失败：{e}'
            )

        timestamp = datetime.now().strftime(
            '%Y%m%d%H%M'
        )

        output_path = os.path.join(
            output_dir,
            f'对应关系表{timestamp}.xlsx'
        )

        if os.path.exists(output_path):
            timestamp = datetime.now().strftime(
                '%Y%m%d%H%M%S'
            )

            output_path = os.path.join(
                output_dir,
                f'对应关系表{timestamp}.xlsx'
            )

        self.set_running_state(True)

        log_operation(
            '开始执行',
            f'操作={operation} | '
            f'Template={template_path} | '
            f'Title={title_path} | '
            f'清单={insert_path or "无"} | '
            f'输出目录={output_dir}'
        )

        self.worker = MappingWorker(
            template_path,
            title_path,
            output_path,
            insert_path,
            operation,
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
    # 运行完成
    # ========================================================

    def on_completed(
        self,
        total,
        output_path,
        template_output,
        title_output,
        operation
    ):
        self.set_running_state(False)

        self.set_status(
            f'处理成功！共输出{total}行记录。',
            'success'
        )

        message = (
            f'处理完成！操作类型：{operation}\n\n'
            f'输出记录：{total}行\n\n'
            f'输出文件：\n{output_path}'
        )

        if template_output and title_output:
            if operation == '新增':
                label = '扩展'
            else:
                label = '删除'

            message += (
                f'\n\n========== {label}处理结果 ==========\n\n'
                f'Template处理文件：\n{template_output}\n\n'
                f'Title处理文件：\n{title_output}\n\n'
                '原始文件没有被修改。'
            )

        PinkMessageDialog.information(
            self,
            '处理成功',
            message
        )

    # ========================================================
    # 运行失败
    # ========================================================

    def on_failed(self, error):
        self.set_running_state(False)

        self.set_status(
            '处理失败，请检查错误信息。',
            'error'
        )

        PinkMessageDialog.critical(
            self,
            '处理失败',
            f'执行过程中出现异常：\n\n{error}'
        )

    # ========================================================
    # 关闭程序
    # ========================================================

    def closeEvent(self, event):
        if self.worker is not None and self.worker.isRunning():
            reply = PinkMessageDialog.question(
                self,
                '确认退出',
                '当前仍在处理文件，确定退出吗？'
            )

            if not reply:
                event.ignore()
                return

            self.worker.wait()

        event.accept()


# ============================================================
# 全局应用主题
# ============================================================

def set_application_theme(app):
    app.setStyle('Fusion')

    palette = QPalette()

    palette.setColor(
        QPalette.ColorRole.Window,
        QColor('#FFF5F8')
    )

    palette.setColor(
        QPalette.ColorRole.WindowText,
        QColor('#59434C')
    )

    palette.setColor(
        QPalette.ColorRole.Base,
        QColor('#FFFFFF')
    )

    palette.setColor(
        QPalette.ColorRole.AlternateBase,
        QColor('#FFFAFB')
    )

    palette.setColor(
        QPalette.ColorRole.ToolTipBase,
        QColor('#FFFFFF')
    )

    palette.setColor(
        QPalette.ColorRole.ToolTipText,
        QColor('#59434C')
    )

    palette.setColor(
        QPalette.ColorRole.Text,
        QColor('#59434C')
    )

    palette.setColor(
        QPalette.ColorRole.Button,
        QColor('#FFF0F4')
    )

    palette.setColor(
        QPalette.ColorRole.ButtonText,
        QColor('#59434C')
    )

    palette.setColor(
        QPalette.ColorRole.Highlight,
        QColor('#F7D5E1')
    )

    palette.setColor(
        QPalette.ColorRole.HighlightedText,
        QColor('#59434C')
    )

    palette.setColor(
        QPalette.ColorGroup.Disabled,
        QPalette.ColorRole.Text,
        QColor('#BBAAB1')
    )

    palette.setColor(
        QPalette.ColorGroup.Disabled,
        QPalette.ColorRole.ButtonText,
        QColor('#BBAAB1')
    )

    app.setPalette(palette)

    app.setFont(
        QFont('Microsoft YaHei', 10)
    )


# ============================================================
# 主入口
# ============================================================

def main():
    app = QApplication(sys.argv)

    set_application_theme(app)

    config = load_config()

    log_operation(
        '程序启动',
        f'日志文件={LOG_FILE}'
    )

    window = App(config)

    window.show()

    sys.exit(app.exec())


if __name__ == '__main__':
    main()
