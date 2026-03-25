from __future__ import annotations

import tempfile
from pathlib import Path
from typing import Dict

import streamlit as st

from src.content_parser import (
    extract_text_from_uploaded_file,
    infer_fields_from_plain_text,
    parse_kv_markdown,
)
from src.ppt_builder import PptTemplateEngine

st.set_page_config(page_title="PPT制作助手", page_icon="📊", layout="wide")

st.title("PPT制作助手（MVP）")
st.caption("上传模板PPT，填充文本与图片，占位符保持模板版式不变。")

with st.expander("占位符规范", expanded=False):
    st.markdown(
        """
- 文本占位符：`{{project_name}}`
- 图片占位符：`{{image:hero_photo}}`
- 建议在模板中为每个字段放置独立文本框，便于稳定替换
        """
    )

uploaded_template = st.file_uploader("1) 上传模板PPT", type=["pptx"])

if not uploaded_template:
    st.info("请先上传一个模板PPT文件。")
    st.stop()

engine = PptTemplateEngine(uploaded_template.read())
scan_result = engine.scan_tokens()

st.success(f"模板解析完成：共 {scan_result.slide_count} 页")
if not scan_result.text_tokens:
    st.warning("当前模板未检测到文本占位符（例如 {{project_name}}），文本自动映射将不可用。")

left, right = st.columns([2, 1])

with left:
    st.subheader("2) 文本内容输入")

    if "markdown_text" not in st.session_state:
        st.session_state["markdown_text"] = ""
    if "file_extract_warnings" not in st.session_state:
        st.session_state["file_extract_warnings"] = []

    uploaded_content_file = st.file_uploader(
        "可上传文案文件（txt / md / docx）",
        type=["txt", "md", "docx"],
        key="uploaded_content_file",
    )

    if uploaded_content_file and st.button("从文件导入文本", key="load_text_from_file"):
        extracted_text, extract_warnings = extract_text_from_uploaded_file(
            uploaded_content_file.name,
            uploaded_content_file.read(),
        )
        st.session_state["markdown_text"] = extracted_text
        st.session_state["file_extract_warnings"] = extract_warnings
        if extracted_text:
            st.success("文件识别完成，已填充到下方文本框。")

    for warning in st.session_state.get("file_extract_warnings", []):
        st.warning(warning)

    markdown_text = st.text_area(
        "可粘贴 Word/Markdown 文案（支持 key:value 或自然段自动识别）",
        key="markdown_text",
        height=220,
        placeholder="""project_name: 2026年度市场计划
summary: 核心策略是稳增长与提效率
owner: 运营管理部
""",
    )

    parsed = None
    if markdown_text.strip():
        kv_parsed = parse_kv_markdown(markdown_text)
        if kv_parsed.fields:
            parsed = kv_parsed
        else:
            parsed = infer_fields_from_plain_text(markdown_text, scan_result.text_tokens)
            st.info("已启用自然段自动识别模式：系统会按关键词和字段顺序尝试匹配。")

    if parsed and parsed.warnings:
        for warning in parsed.warnings:
            st.warning(warning)

    text_values: Dict[str, str] = {}

    for token in scan_result.text_tokens:
        default_value = ""
        if parsed and token in parsed.fields:
            default_value = parsed.fields[token]
        text_values[token] = st.text_area(
            f"字段: {token}",
            value=default_value,
            height=90,
            key=f"field_{token}",
        )

with right:
    st.subheader("3) 图片上传")
    image_files = {}
    for token in scan_result.image_tokens:
        image_files[token] = st.file_uploader(
            f"图片字段: {token}",
            type=["png", "jpg", "jpeg", "webp"],
            key=f"image_{token}",
        )

st.divider()

if st.button("生成新PPT", type="primary"):
    with tempfile.TemporaryDirectory() as tmpdir:
        image_paths: Dict[str, Path] = {}
        for token, file_obj in image_files.items():
            if file_obj is None:
                continue
            suffix = Path(file_obj.name).suffix or ".png"
            out_path = Path(tmpdir) / f"{token}{suffix}"
            out_path.write_bytes(file_obj.read())
            image_paths[token] = out_path

        output_bytes, warnings = engine.render(text_values=text_values, image_paths=image_paths)

        if warnings:
            st.warning("生成完成，但存在以下提示：")
            for warning in warnings:
                st.write(f"- {warning}")
        else:
            st.success("生成完成。")

        st.download_button(
            "下载生成结果",
            data=output_bytes,
            file_name="generated_output.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        )
