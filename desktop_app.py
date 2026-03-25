from __future__ import annotations

import sys
import tempfile
from pathlib import Path
from typing import Dict, Optional

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from src.content_parser import (
    extract_text_from_uploaded_file,
    infer_fields_from_plain_text,
    parse_kv_markdown,
)
from src.ppt_builder import PptTemplateEngine


class DesktopPptAssistant(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("PPT制作助手 - 桌面版")
        self.resize(1200, 760)

        self.template_bytes: Optional[bytes] = None
        self.engine: PptTemplateEngine | None = None
        self.text_tokens: list[str] = []
        self.image_tokens: list[str] = []

        self.text_fields: Dict[str, QTextEdit] = {}
        self.image_paths: Dict[str, Path] = {}
        self.image_path_labels: Dict[str, QLabel] = {}

        self._build_ui()

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root = QHBoxLayout(central)

        left = QVBoxLayout()
        right = QVBoxLayout()
        root.addLayout(left, 3)
        root.addLayout(right, 2)

        template_box = QGroupBox("1) 模板设置")
        template_layout = QHBoxLayout(template_box)
        self.btn_select_template = QPushButton("选择模板 PPTX")
        self.btn_select_template.clicked.connect(self.select_template)
        self.lbl_template = QLabel("未加载模板")
        self.lbl_template.setWordWrap(True)
        template_layout.addWidget(self.btn_select_template)
        template_layout.addWidget(self.lbl_template, 1)
        left.addWidget(template_box)

        content_box = QGroupBox("2) 文案输入")
        content_layout = QVBoxLayout(content_box)
        top_row = QHBoxLayout()
        self.btn_import_content = QPushButton("导入文案文件 (txt/md/docx)")
        self.btn_import_content.clicked.connect(self.import_content_file)
        self.btn_parse = QPushButton("解析文案到字段")
        self.btn_parse.clicked.connect(self.parse_content_to_fields)
        top_row.addWidget(self.btn_import_content)
        top_row.addWidget(self.btn_parse)
        content_layout.addLayout(top_row)

        self.editor = QTextEdit()
        self.editor.setPlaceholderText(
            "project_name: 示例项目\nproject_challenge: 第一条\n第二条\n第三条"
        )
        content_layout.addWidget(self.editor, 1)
        left.addWidget(content_box, 1)

        self.btn_generate = QPushButton("3) 生成并保存 PPT")
        self.btn_generate.setMinimumHeight(46)
        self.btn_generate.clicked.connect(self.generate_ppt)
        left.addWidget(self.btn_generate)

        fields_box = QGroupBox("动态字段")
        fields_layout = QVBoxLayout(fields_box)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.fields_host = QWidget()
        self.fields_form = QFormLayout(self.fields_host)
        self.fields_form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)
        self.scroll.setWidget(self.fields_host)

        fields_layout.addWidget(self.scroll)
        right.addWidget(fields_box, 1)

    def select_template(self) -> None:
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "选择模板 PPTX",
            "",
            "PowerPoint (*.pptx)",
        )
        if not file_path:
            return

        try:
            self.template_bytes = Path(file_path).read_bytes()
            self.engine = PptTemplateEngine(self.template_bytes)
            scan = self.engine.scan_tokens()
            self.text_tokens = scan.text_tokens
            self.image_tokens = scan.image_tokens
            self.lbl_template.setText(
                f"已加载: {Path(file_path).name} | 页数: {scan.slide_count} | 文本字段: {len(self.text_tokens)} | 图片字段: {len(self.image_tokens)}"
            )
            self._refresh_dynamic_fields()
        except Exception as exc:
            QMessageBox.critical(self, "模板加载失败", str(exc))

    def import_content_file(self) -> None:
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "导入文案文件",
            "",
            "Text/Markdown/Word (*.txt *.md *.docx)",
        )
        if not file_path:
            return

        try:
            raw = Path(file_path).read_bytes()
            content, warnings = extract_text_from_uploaded_file(Path(file_path).name, raw)
            self.editor.setPlainText(content)
            if warnings:
                QMessageBox.warning(self, "导入提示", "\n".join(warnings))
        except Exception as exc:
            QMessageBox.critical(self, "导入失败", str(exc))

    def parse_content_to_fields(self) -> None:
        if not self.text_tokens:
            QMessageBox.warning(self, "提示", "请先加载模板。")
            return

        raw = self.editor.toPlainText().strip()
        if not raw:
            QMessageBox.warning(self, "提示", "文案内容为空。")
            return

        parsed = parse_kv_markdown(raw)
        if not parsed.fields:
            parsed = infer_fields_from_plain_text(raw, self.text_tokens)

        for token, widget in self.text_fields.items():
            widget.setPlainText(parsed.fields.get(token, ""))

        if parsed.warnings:
            QMessageBox.information(self, "解析提示", "\n".join(parsed.warnings))

    def _refresh_dynamic_fields(self) -> None:
        while self.fields_form.rowCount() > 0:
            self.fields_form.removeRow(0)

        self.text_fields.clear()
        self.image_paths.clear()
        self.image_path_labels.clear()

        if self.text_tokens:
            section = QLabel("文本字段")
            section.setStyleSheet("font-weight: bold;")
            self.fields_form.addRow(section)

        for token in self.text_tokens:
            edit = QTextEdit()
            edit.setFixedHeight(78)
            self.text_fields[token] = edit
            self.fields_form.addRow(token, edit)

        if self.image_tokens:
            section = QLabel("图片字段")
            section.setStyleSheet("font-weight: bold;")
            self.fields_form.addRow(section)

        for token in self.image_tokens:
            row = QWidget()
            row_layout = QHBoxLayout(row)
            row_layout.setContentsMargins(0, 0, 0, 0)

            btn = QPushButton("选择图片")
            btn.clicked.connect(lambda _=False, t=token: self.select_image_for_token(t))
            lbl = QLabel("未选择")
            lbl.setWordWrap(True)
            self.image_path_labels[token] = lbl

            row_layout.addWidget(btn)
            row_layout.addWidget(lbl, 1)
            self.fields_form.addRow(token, row)

    def select_image_for_token(self, token: str) -> None:
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            f"选择图片: {token}",
            "",
            "Image (*.png *.jpg *.jpeg *.webp)",
        )
        if not file_path:
            return

        path = Path(file_path)
        self.image_paths[token] = path
        self.image_path_labels[token].setText(path.name)

    def generate_ppt(self) -> None:
        if self.engine is None:
            QMessageBox.warning(self, "提示", "请先加载模板。")
            return

        save_path, _ = QFileDialog.getSaveFileName(
            self,
            "保存生成结果",
            "generated_output.pptx",
            "PowerPoint (*.pptx)",
        )
        if not save_path:
            return

        text_values = {token: widget.toPlainText() for token, widget in self.text_fields.items()}

        try:
            with tempfile.TemporaryDirectory() as tmpdir:
                image_map: Dict[str, Path] = {}
                for token, src in self.image_paths.items():
                    dst = Path(tmpdir) / src.name
                    dst.write_bytes(src.read_bytes())
                    image_map[token] = dst

                output_bytes, warnings = self.engine.render(text_values=text_values, image_paths=image_map)

            Path(save_path).write_bytes(output_bytes)
            if warnings:
                QMessageBox.information(
                    self,
                    "生成完成（含提示）",
                    "文件已生成。\n\n" + "\n".join(warnings),
                )
            else:
                QMessageBox.information(self, "生成完成", f"文件已保存到:\n{save_path}")
        except Exception as exc:
            QMessageBox.critical(self, "生成失败", str(exc))


def main() -> int:
    app = QApplication(sys.argv)
    window = DesktopPptAssistant()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
