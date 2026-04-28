import os
import time
import requests
import json
import re
import shutil
import tempfile
import zipfile
from difflib import SequenceMatcher
from flask import Flask, request, jsonify, send_file, send_from_directory
from datetime import datetime
import uuid
import xml.etree.ElementTree as ET
try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    has_openpyxl = True
except ImportError:
    print("警告: openpyxl库未安装，将无法生成格式化Excel文件")
    has_openpyxl = False

# 尝试导入pandas
try:
    import pandas as pd
    has_pandas = True
except ImportError:
    print("警告: pandas库未安装，将无法处理Excel文件")
    has_pandas = False

try:
    from docx import Document as DocxDocument
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table as DocxTable
    from docx.shared import RGBColor
    from docx.text.paragraph import Paragraph as DocxParagraph
    has_docx = True
except ImportError:
    print("警告: python-docx库未安装，将无法处理Word文件")
    has_docx = False

# 配置项
app = Flask(__name__)
app.config['JSON_AS_ASCII'] = False

# 上传文件存储路径
UPLOAD_FOLDER = "./uploads"
EXPORT_FOLDER = "./exports"
OUTPUT_FOLDER = "./outputs"
SHARED_UPLOAD_FOLDER = os.getenv("DECRYPT_SHARED_UPLOAD_FOLDER", "/mnt/shared/yst/fastgpt/httq")
DECRYPT_SERVICE_VISIBLE_FOLDER = os.getenv("DECRYPT_SERVICE_VISIBLE_FOLDER", "/home/cutserve/shared/fastgpt/httq")
DECRYPT_API_URL = os.getenv("DECRYPT_API_URL", "http://192.168.100.15:8082/EstDecryptLockFile")
ENABLE_UPLOAD_DECRYPT = os.getenv("ENABLE_UPLOAD_DECRYPT", "1" if os.name != "nt" else "0").lower() not in {"0", "false", "no", "off"}
DECRYPT_TIMEOUT_SECONDS = int(os.getenv("DECRYPT_TIMEOUT_SECONDS", "60"))

# 确保目录存在
try:
    print(f"创建目录: {UPLOAD_FOLDER}")
    os.makedirs(UPLOAD_FOLDER, exist_ok=True)
    print(f"创建目录: {EXPORT_FOLDER}")
    os.makedirs(EXPORT_FOLDER, exist_ok=True)
    print(f"创建目录: {OUTPUT_FOLDER}")
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    print(f"目录创建成功")
except Exception as e:
    print(f"创建目录失败: {str(e)}")

# 打印当前工作目录
try:
    print(f"当前工作目录: {os.getcwd()}")
    print(f"UPLOAD_FOLDER 绝对路径: {os.path.abspath(UPLOAD_FOLDER)}")
    print(f"EXPORT_FOLDER 绝对路径: {os.path.abspath(EXPORT_FOLDER)}")
    print(f"UPLOAD_FOLDER 存在: {os.path.exists(UPLOAD_FOLDER)}")
    print(f"EXPORT_FOLDER 存在: {os.path.exists(EXPORT_FOLDER)}")
except Exception as e:
    print(f"获取目录信息失败: {str(e)}")

# MiniMax Anthropic 兼容接口配置
QWEN_API_URL = "http://192.168.100.74:8003/v1/chat/completions"
QWEN_API_KEY = "sk-GFHkNmwYSfdfkE2fboW8CBQXReSTM61rxWgQ5LfNN82K4ksuqMDd"
QWEN_MODEL_NAME = "Qwen3-32B-bf16"
WORD_MAIN_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WORD_NS = {"w": WORD_MAIN_NS}
WORD_XML_PART_PREFIX = "/word/"

# 模拟数据（实际生产环境建议用数据库）
mock_standard_doc = [
    {"id": 1, "content": "设备需支持220V交流电输入"},
    {"id": 2, "content": "防护等级需达到IP65"},
    {"id": 3, "content": "工作温度范围-10℃~60℃"}
]                                     

mock_params = {
    "similarity_threshold": 0.8,
    "output_granularity": "细粒度",
    "loyalty_to_original": 0.9
}

mock_history = [
    {
        "id": 1,
        "time": "2024-05-20 14:30:00",
        "action": "文档比对",
        "document_name": "需求文档V1.docx",
        "result": "成功"
    }
]

# 存储已上传的文件信息
uploaded_files = {
    'new': [],  # 新需求文档
    'standard': []  # 标准文档
}


STANDARD_LIBRARY_FILE = "./standard_doc_library.json"
DEFAULT_STANDARD_MODEL = "默认机型"
DEFAULT_STANDARD_VERSION = "v1"
RESULT_COLUMNS = [
    "序号",
    "需求项内容",
    "判断结果",
    "备注",
    "标准文档对应内容",
    "新需求文档具体内容"
]


def now_str():
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def sanitize_upload_filename(filename):
    filename = os.path.basename(str(filename or '').replace('\\', '/')).strip()
    return filename or f"upload_{uuid.uuid4()}"


def get_upload_target_folder():
    return UPLOAD_FOLDER


def get_shared_upload_filepath(filename):
    return os.path.join(SHARED_UPLOAD_FOLDER, filename)


def build_decrypt_service_path(filename):
    return f"{DECRYPT_SERVICE_VISIBLE_FOLDER.rstrip('/')}/{filename}"


def decrypt_uploaded_file(filename):
    service_path = build_decrypt_service_path(filename)
    print(f"调用文件解密服务: {DECRYPT_API_URL}, pFileName={service_path}")

    response = requests.get(
        DECRYPT_API_URL,
        params={"pFileName": service_path},
        timeout=DECRYPT_TIMEOUT_SECONDS,
        allow_redirects=True
    )
    response.raise_for_status()
    result = response.text.strip()
    print(f"文件解密服务返回: {result}")

    if result != "1":
        raise RuntimeError(f"文件解密失败，服务返回: {result or '<empty>'}")

    return {
        "success": True,
        "decrypt_service_path": service_path,
        "decrypt_response": result
    }


def get_minimax_api_key():
    return os.getenv("MINIMAX_API_KEY", "").strip()


def ensure_llm_config():
    if not get_minimax_api_key():
        raise RuntimeError("未配置 MINIMAX_API_KEY 环境变量，无法调用 MiniMax 接口")


def build_llm_headers():
    ensure_llm_config()
    return {
        "x-api-key": get_minimax_api_key(),
        "anthropic-version": MINIMAX_API_VERSION,
        "content-type": "application/json"
    }


def extract_llm_text_output(api_response):
    if not isinstance(api_response, dict):
        raise ValueError(f"API响应根节点不是字典: {str(api_response)[:100]}")

    content_blocks = api_response.get("content")
    if not isinstance(content_blocks, list):
        raise ValueError(f"API响应缺少content数组: {str(api_response)[:100]}")

    text_blocks = []
    for block in content_blocks:
        if not isinstance(block, dict):
            continue
        if block.get("type") == "text":
            text = str(block.get("text") or "").strip()
            if text:
                text_blocks.append(text)

    if not text_blocks:
        raise ValueError(f"API响应未返回文本内容: {str(api_response)[:100]}")

    return "\n".join(text_blocks).strip()


def call_llm_messages_api(system_prompt, user_prompt, max_tokens, timeout, params=None):
    headers = build_llm_headers()
    payload = {
        "model": MINIMAX_MODEL_NAME,
        "max_tokens": int(max_tokens),
        "system": str(system_prompt or ""),
        "messages": [
            {
                "role": "user",
                "content": [
                    {
                        "type": "text",
                        "text": str(user_prompt or "")
                    }
                ]
            }
        ]
    }

    if params and "temperature" in params:
        payload["temperature"] = float(params.get("temperature", 0.1))

    response = requests.post(
        f"{MINIMAX_BASE_URL}/v1/messages",
        headers=headers,
        json=payload,
        timeout=timeout
    )
    response.raise_for_status()
    return response.json()


def split_standard_content(content):
    content = str(content or '').strip()
    if not content:
        return '', ''

    if ': ' in content:
        tech_item, requirement = content.split(': ', 1)
        return tech_item.strip(), requirement.strip()

    if ':' in content:
        tech_item, requirement = content.split(':', 1)
        return tech_item.strip(), requirement.strip()

    if '：' in content:
        tech_item, requirement = content.split('：', 1)
        return tech_item.strip(), requirement.strip()

    return '', content


def normalize_standard_items(raw_items):
    normalized_items = []

    if not isinstance(raw_items, list):
        return normalized_items

    for raw_item in raw_items:
        if isinstance(raw_item, str):
            content = raw_item.strip()
            tech_item, requirement = split_standard_content(content)
        elif isinstance(raw_item, dict):
            content = str(raw_item.get('content', '')).strip()
            tech_item = str(
                raw_item.get('tech_item')
                or raw_item.get('技术项目')
                or raw_item.get('鎶€鏈」鐩?')
                or ''
            ).strip()
            requirement = str(
                raw_item.get('requirement')
                or raw_item.get('指标要求及解释定义')
                or raw_item.get('鎸囨爣瑕佹眰鍙婅В閲婂畾涔?')
                or ''
            ).strip()

            if not content:
                if tech_item and requirement:
                    content = f"{tech_item}: {requirement}"
                else:
                    content = requirement or tech_item

            if not tech_item or not requirement:
                parsed_tech_item, parsed_requirement = split_standard_content(content)
                tech_item = tech_item or parsed_tech_item
                requirement = requirement or parsed_requirement
        else:
            continue

        content = content.strip()
        if not content:
            continue

        normalized_items.append({
            "id": len(normalized_items) + 1,
            "content": content,
            "tech_item": tech_item,
            "requirement": requirement
        })

    return normalized_items


def build_standard_doc_record(model, version, items, source_file='', synced_at='', updated_at=''):
    timestamp = now_str()
    return {
        "model": str(model or DEFAULT_STANDARD_MODEL).strip() or DEFAULT_STANDARD_MODEL,
        "version": str(version or DEFAULT_STANDARD_VERSION).strip() or DEFAULT_STANDARD_VERSION,
        "source_file": str(source_file or '').strip(),
        "synced_at": synced_at or timestamp,
        "updated_at": updated_at or timestamp,
        "items": normalize_standard_items(items)
    }



def build_requirement_text(tech_item, requirement):
    tech_item = str(tech_item or '').strip()
    requirement = str(requirement or '').strip()

    if tech_item and requirement:
        return f"{tech_item}: {requirement}"

    return tech_item or requirement


def build_standard_lookup(standard_items):
    lookup = {}
    for item in normalize_standard_items(standard_items):
        tech_item = str(item.get('tech_item') or '').strip()
        content = str(item.get('content') or '').strip()
        if tech_item and content:
            lookup.setdefault(tech_item, []).append(content)
    return lookup


def parse_json_list(text):
    try:
        data = json.loads(text)
        return data if isinstance(data, list) else []
    except Exception:
        return []


def parse_standard_items_from_text(text):
    parsed_items = parse_json_list(text)
    if parsed_items:
        return normalize_standard_items(parsed_items)

    lines = []
    for line in str(text or '').splitlines():
        line = str(line or '').strip()
        if line:
            lines.append(line)
    return normalize_standard_items(lines)


def extract_requirement_content(item):
    item = item or {}
    tech_item = str(item.get("技术项目") or item.get("tech_item") or '').strip()
    requirement = str(item.get("指标要求及解释定义") or item.get("requirement") or '').strip()
    content = str(item.get("content") or '').strip()
    source_location = str(item.get("source_location") or '').strip()

    combined_text = build_requirement_text(tech_item, requirement)
    if combined_text:
        return combined_text
    if content:
        return content
    return source_location


def compute_text_similarity(left_text, right_text):
    left = normalize_word_text(left_text)
    right = normalize_word_text(right_text)
    if not left or not right:
        return 0.0

    if left in right or right in left:
        return 1.0

    left_preview = left[:500]
    right_preview = right[:500]
    ratio = SequenceMatcher(None, left_preview, right_preview).ratio()

    left_tokens = set(re.findall(r'[\u4e00-\u9fff]{1,4}|[A-Za-z0-9_.-]+', left_preview))
    right_tokens = set(re.findall(r'[\u4e00-\u9fff]{1,4}|[A-Za-z0-9_.-]+', right_preview))
    if left_tokens and right_tokens:
        overlap = len(left_tokens & right_tokens) / max(len(left_tokens), 1)
        ratio = max(ratio, overlap)

    return ratio


def build_standard_excerpt_for_chunk(standard_items, chunk_reqs, max_candidates=18, per_requirement_limit=3):
    normalized_standard_items = normalize_standard_items(standard_items or [])
    if not normalized_standard_items:
        return []

    chosen_indexes = set()
    for req in chunk_reqs:
        req_text = extract_requirement_content(req)
        scored_candidates = []
        for standard_index, standard_item in enumerate(normalized_standard_items):
            standard_text = extract_requirement_content(standard_item)
            score = compute_text_similarity(req_text, standard_text)
            if score > 0:
                scored_candidates.append((score, standard_index))

        scored_candidates.sort(key=lambda item: item[0], reverse=True)
        for _, standard_index in scored_candidates[:per_requirement_limit]:
            chosen_indexes.add(standard_index)
            if len(chosen_indexes) >= max_candidates:
                break
        if len(chosen_indexes) >= max_candidates:
            break

    if not chosen_indexes:
        chosen_indexes = set(range(min(len(normalized_standard_items), max_candidates)))

    excerpt = []
    for standard_index in sorted(chosen_indexes)[:max_candidates]:
        standard_item = normalized_standard_items[standard_index]
        excerpt.append({
            "standard_index": standard_index,
            "tech_item": str(standard_item.get("tech_item") or '').strip(),
            "content": str(standard_item.get("content") or '').strip()
        })
    return excerpt


def strip_markdown_json_fence(text):
    if not isinstance(text, str):
        return ''

    cleaned = text.strip()
    if cleaned.startswith("```json"):
        cleaned = cleaned[7:]
    if cleaned.startswith("```"):
        cleaned = cleaned[3:]
    if cleaned.endswith("```"):
        cleaned = cleaned[:-3]
    return cleaned.strip()


def extract_compare_result_entries(payload):
    if isinstance(payload, dict):
        result = payload.get("result", [])
        return result if isinstance(result, list) else []
    if isinstance(payload, list):
        return payload
    return []


def try_parse_compare_result_output(raw_text):
    cleaned_output = strip_markdown_json_fence(raw_text)
    if not cleaned_output:
        return None

    try:
        return json.loads(cleaned_output)
    except json.JSONDecodeError:
        start_index = cleaned_output.find('{')
        end_index = cleaned_output.rfind('}')
        if start_index != -1 and end_index != -1 and end_index > start_index:
            try:
                return json.loads(cleaned_output[start_index:end_index + 1])
            except json.JSONDecodeError:
                pass

        object_matches = re.findall(
            r'\{[^{}]*"(?:chunk_index|index)"\s*:\s*\d+[^{}]*\}',
            cleaned_output,
            flags=re.S
        )
        repaired_entries = []
        for object_text in object_matches:
            try:
                repaired_entries.append(json.loads(object_text))
            except json.JSONDecodeError:
                continue

        if repaired_entries:
            return {"result": repaired_entries}

    return None


def normalize_judgement(raw_item):
    judgement = str(raw_item.get("判断结果") or '').strip()
    if judgement in {"响应", "偏离", "澄清"}:
        return judgement

    deviation_flag = str(raw_item.get("是否偏离") or '').strip()
    if deviation_flag in {"是", "偏离"}:
        return "偏离"
    if deviation_flag in {"否", "响应"}:
        return "响应"

    return judgement or "响应"


def normalize_judgement_v2(raw_item):
    judgement = normalize_judgement(raw_item)
    if judgement in {"鍝嶅簲", "鍋忕", "婢勬竻"}:
        return judgement

    english_judgement = str(raw_item.get("judgement") or raw_item.get("result") or '').strip().lower()
    if english_judgement in {"response", "matched", "match", "pass"}:
        return "鍝嶅簲"
    if english_judgement in {"deviation", "deviated", "mismatch", "fail"}:
        return "鍋忕"
    if english_judgement in {"clarify", "clarification", "needs_clarification", "unclear"}:
        return "婢勬竻"

    return judgement


def normalize_compare_result_rows(result, standard_items=None, new_items=None):
    standard_lookup = build_standard_lookup(standard_items or [])
    normalized_rows = []

    for index, raw_item in enumerate(result or []):
        raw_item = raw_item or {}
        source_new_item = new_items[index] if new_items and index < len(new_items) else {}

        tech_item = str(
            source_new_item.get("技术项目")
            or source_new_item.get("tech_item")
            or ''
        ).strip()
        requirement = str(
            source_new_item.get("指标要求及解释定义")
            or source_new_item.get("requirement")
            or ''
        ).strip()
        new_doc_content = build_requirement_text(tech_item, requirement)

        requirement_text = str(raw_item.get("需求项内容") or '').strip() or new_doc_content
        standard_content = str(raw_item.get("标准文档对应内容") or '').strip()
        if not standard_content and tech_item:
            standard_content = "\n".join(standard_lookup.get(tech_item, []))

        normalized_rows.append({
            "序号": index + 1,
            "需求项内容": requirement_text,
            "判断结果": normalize_judgement(raw_item),
            "备注": str(raw_item.get("偏离备注") or raw_item.get("备注") or '').strip(),
            "标准文档对应内容": standard_content,
            "新需求文档具体内容": str(raw_item.get("新需求文档具体内容") or '').strip() or new_doc_content or requirement_text,
            "source_type": str(source_new_item.get("source_type") or '').strip(),
            "source_location": str(source_new_item.get("source_location") or '').strip(),
            "part_type": str(source_new_item.get("part_type") or '').strip(),
            "owner_part_type": str(source_new_item.get("owner_part_type") or '').strip(),
            "section_index": source_new_item.get("section_index"),
            "part_name": source_new_item.get("part_name"),
            "paragraph_index": source_new_item.get("paragraph_index"),
            "table_index": source_new_item.get("table_index"),
            "row_index": source_new_item.get("row_index"),
            "textbox_index": source_new_item.get("textbox_index"),
            "textbox_paragraph_index": source_new_item.get("textbox_paragraph_index"),
            "textbox_table_index": source_new_item.get("textbox_table_index"),
            "textbox_row_index": source_new_item.get("textbox_row_index"),
            "source_refs": [dict(ref) for ref in source_new_item.get("source_refs", []) if isinstance(ref, dict)]
        })

    return normalized_rows


def normalize_word_text(text):
    return ' '.join(str(text or '').replace('\r', '\n').split())


def strip_auto_compare_annotations(text):
    text = str(text or '').replace('\r', '')
    if not text:
        return ''

    marker = text.find('【自动比对')
    if marker != -1:
        text = text[:marker]

    return normalize_word_text(text)


def iter_docx_blocks(document):
    for child in document.element.body.iterchildren():
        if isinstance(child, CT_P):
            yield DocxParagraph(child, document)
        elif isinstance(child, CT_Tbl):
            yield DocxTable(child, document)


def iter_docx_container_blocks(container):
    for child in container._element.iterchildren():
        if isinstance(child, CT_P):
            yield DocxParagraph(child, container)
        elif isinstance(child, CT_Tbl):
            yield DocxTable(child, container)


def normalize_part_name(part_name):
    part_name = str(part_name or '').strip()
    if not part_name:
        return ''
    return part_name if part_name.startswith('/') else f'/{part_name}'


def build_source_ref(
    source_type,
    source_location,
    part_type,
    section_index=0,
    part_name='',
    paragraph_index=None,
    table_index=None,
    row_index=None,
    textbox_index=None,
    textbox_paragraph_index=None,
    textbox_table_index=None,
    textbox_row_index=None,
    owner_part_type=''
):
    return {
        "source_type": source_type,
        "source_location": source_location,
        "part_type": part_type,
        "owner_part_type": owner_part_type or part_type,
        "section_index": section_index,
        "part_name": normalize_part_name(part_name),
        "paragraph_index": paragraph_index,
        "table_index": table_index,
        "row_index": row_index,
        "textbox_index": textbox_index,
        "textbox_paragraph_index": textbox_paragraph_index,
        "textbox_table_index": textbox_table_index,
        "textbox_row_index": textbox_row_index
    }


def append_word_requirement_item(items, tech_item, content, source_ref):
    source_ref = dict(source_ref)
    items.append({
        "tech_item": str(tech_item or source_ref.get("source_location") or '').strip(),
        "requirement": content,
        "content": content,
        "source_type": str(source_ref.get("source_type") or '').strip(),
        "source_location": str(source_ref.get("source_location") or '').strip(),
        "part_type": str(source_ref.get("part_type") or '').strip(),
        "owner_part_type": str(source_ref.get("owner_part_type") or source_ref.get("part_type") or '').strip(),
        "section_index": source_ref.get("section_index"),
        "part_name": source_ref.get("part_name"),
        "paragraph_index": source_ref.get("paragraph_index"),
        "table_index": source_ref.get("table_index"),
        "row_index": source_ref.get("row_index"),
        "textbox_index": source_ref.get("textbox_index"),
        "textbox_paragraph_index": source_ref.get("textbox_paragraph_index"),
        "textbox_table_index": source_ref.get("textbox_table_index"),
        "textbox_row_index": source_ref.get("textbox_row_index"),
        "source_refs": [source_ref]
    })


def extract_requirements_from_container(items, container, part_type, section_index, part_name, location_prefix):
    paragraph_index = 0
    table_index = 0

    for block in iter_docx_container_blocks(container):
        if isinstance(block, DocxParagraph):
            text = strip_auto_compare_annotations(block.text)
            if text:
                append_word_requirement_item(
                    items,
                    f"{location_prefix}段落{paragraph_index + 1}",
                    text,
                    build_source_ref(
                        "paragraph",
                        f"{location_prefix}段落 {paragraph_index + 1}",
                        part_type,
                        section_index=section_index,
                        part_name=part_name,
                        paragraph_index=paragraph_index
                    )
                )
            paragraph_index += 1
            continue

        row_index = 0
        for row in block.rows:
            cell_texts = []
            for cell in row.cells:
                paragraph_texts = []
                for paragraph in cell.paragraphs:
                    paragraph_text = strip_auto_compare_annotations(paragraph.text)
                    if paragraph_text:
                        paragraph_texts.append(paragraph_text)

                cell_text = normalize_word_text('\n'.join(paragraph_texts))
                if cell_text and cell_text not in cell_texts:
                    cell_texts.append(cell_text)

            row_text = ' | '.join(cell_texts).strip()
            if row_text:
                append_word_requirement_item(
                    items,
                    f"{location_prefix}表格{table_index + 1}行{row_index + 1}",
                    row_text,
                    build_source_ref(
                        "table_row",
                        f"{location_prefix}表格 {table_index + 1} 第 {row_index + 1} 行",
                        part_type,
                        section_index=section_index,
                        part_name=part_name,
                        table_index=table_index,
                        row_index=row_index
                    )
                )
            row_index += 1

        table_index += 1


def extract_xml_paragraph_text(paragraph_element):
    text_parts = []
    for text_element in paragraph_element.findall('.//w:t', WORD_NS):
        text = text_element.text or ''
        if text:
            text_parts.append(text)
    return strip_auto_compare_annotations(''.join(text_parts))


def extract_xml_table_rows(table_element):
    rows = []
    for row_index, row_element in enumerate(table_element.findall('./w:tr', WORD_NS)):
        cell_texts = []
        for cell_element in row_element.findall('./w:tc', WORD_NS):
            paragraph_texts = []
            for paragraph_element in cell_element.findall('./w:p', WORD_NS):
                paragraph_text = extract_xml_paragraph_text(paragraph_element)
                if paragraph_text:
                    paragraph_texts.append(paragraph_text)
            cell_text = normalize_word_text('\n'.join(paragraph_texts))
            if cell_text and cell_text not in cell_texts:
                cell_texts.append(cell_text)
        row_text = ' | '.join(cell_texts).strip()
        if row_text:
            rows.append((row_index, row_text))
    return rows


def extract_textbox_requirement_items(file_path, part_contexts):
    textbox_items = []
    try:
        with zipfile.ZipFile(file_path, 'r') as package:
            for part_name, context in part_contexts.items():
                archive_name = normalize_part_name(part_name).lstrip('/')
                if not archive_name or archive_name not in package.namelist():
                    continue

                xml_root = ET.fromstring(package.read(archive_name))
                textbox_elements = xml_root.findall('.//w:txbxContent', WORD_NS)
                for textbox_index, textbox_element in enumerate(textbox_elements):
                    paragraph_index = 0
                    table_index = 0
                    for child in list(textbox_element):
                        tag_name = child.tag.rsplit('}', 1)[-1]
                        if tag_name == 'p':
                            text = extract_xml_paragraph_text(child)
                            if text:
                                location = (
                                    f"{context['label']}文本框 {textbox_index + 1} 段落 {paragraph_index + 1}"
                                )
                                append_word_requirement_item(
                                    textbox_items,
                                    location.replace(' ', ''),
                                    text,
                                    build_source_ref(
                                        "paragraph",
                                        location,
                                        "textbox",
                                        section_index=context["section_index"],
                                        part_name=part_name,
                                        paragraph_index=paragraph_index,
                                        textbox_index=textbox_index,
                                        textbox_paragraph_index=paragraph_index,
                                        owner_part_type=context["part_type"]
                                    )
                                )
                            paragraph_index += 1
                            continue

                        if tag_name != 'tbl':
                            continue

                        for row_index, row_text in extract_xml_table_rows(child):
                            location = (
                                f"{context['label']}文本框 {textbox_index + 1} 表格 {table_index + 1} 第 {row_index + 1} 行"
                            )
                            append_word_requirement_item(
                                textbox_items,
                                location.replace(' ', ''),
                                row_text,
                                build_source_ref(
                                    "table_row",
                                    location,
                                    "textbox",
                                    section_index=context["section_index"],
                                    part_name=part_name,
                                    table_index=table_index,
                                    row_index=row_index,
                                    textbox_index=textbox_index,
                                    textbox_table_index=table_index,
                                    textbox_row_index=row_index,
                                    owner_part_type=context["part_type"]
                                )
                            )
                        table_index += 1
    except Exception as exc:
        print(f"读取Word文本框失败: {exc}")

    return textbox_items


def extract_word_requirement_items(file_path):
    if not has_docx:
        raise RuntimeError("python-docx库未安装，无法读取Word文件")

    document = DocxDocument(file_path)
    items = []
    part_contexts = {
        normalize_part_name(document.part.partname): {
            "part_type": "body",
            "section_index": 0,
            "label": "正文"
        }
    }

    paragraph_index = 0
    table_index = 0
    for block in iter_docx_blocks(document):
        if isinstance(block, DocxParagraph):
            text = strip_auto_compare_annotations(block.text)
            if text:
                append_word_requirement_item(
                    items,
                    f"正文段落{paragraph_index + 1}",
                    text,
                    build_source_ref(
                        "paragraph",
                        f"正文段落 {paragraph_index + 1}",
                        "body",
                        section_index=0,
                        part_name=document.part.partname,
                        paragraph_index=paragraph_index
                    )
                )
            paragraph_index += 1
            continue

        row_index = 0
        for row in block.rows:
            cell_texts = []
            for cell in row.cells:
                paragraph_texts = []
                for paragraph in cell.paragraphs:
                    paragraph_text = strip_auto_compare_annotations(paragraph.text)
                    if paragraph_text:
                        paragraph_texts.append(paragraph_text)
                cell_text = normalize_word_text('\n'.join(paragraph_texts))
                if cell_text and cell_text not in cell_texts:
                    cell_texts.append(cell_text)

            row_text = ' | '.join(cell_texts).strip()
            if row_text:
                append_word_requirement_item(
                    items,
                    f"正文表格{table_index + 1}行{row_index + 1}",
                    row_text,
                    build_source_ref(
                        "table_row",
                        f"正文表格 {table_index + 1} 第 {row_index + 1} 行",
                        "body",
                        section_index=0,
                        part_name=document.part.partname,
                        table_index=table_index,
                        row_index=row_index
                    )
                )
            row_index += 1
        table_index += 1

    visited_part_names = {normalize_part_name(document.part.partname)}
    for section_index, section in enumerate(document.sections):
        for part_type, container, label in [
            ("header", section.header, f"页眉{section_index + 1}"),
            ("footer", section.footer, f"页脚{section_index + 1}")
        ]:
            part_name = normalize_part_name(container.part.partname)
            if not part_name or part_name in visited_part_names:
                continue

            visited_part_names.add(part_name)
            part_contexts[part_name] = {
                "part_type": part_type,
                "section_index": section_index,
                "label": label
            }
            extract_requirements_from_container(
                items,
                container,
                part_type=part_type,
                section_index=section_index,
                part_name=part_name,
                location_prefix=label
            )

    items.extend(extract_textbox_requirement_items(file_path, part_contexts))

    return items


def is_low_information_heading(text):
    text = normalize_word_text(text)
    if not text:
        return False

    if (
        len(text) <= 30
        and re.match(r'^\d+(?:\.\d+){1,}(?:\s*[-.、:：]?\s*.{0,24})?$', text)
        and not any(flag in text for flag in ['。', '；', ';'])
    ):
        return True

    if len(text) <= 12 and re.match(r'^[\u4e00-\u9fffA-Za-z0-9（）()_-]+$', text):
        return True

    return False


def build_merged_word_item(items):
    merged_items = [item for item in items if item]
    merged_content = '\n'.join(
        str(item.get("content") or '').strip()
        for item in merged_items
        if str(item.get("content") or '').strip()
    ).strip()
    merged_locations = []
    merged_refs = []

    for item in merged_items:
        for ref in item.get("source_refs", []):
            merged_refs.append(dict(ref))
            location = str(ref.get("source_location") or '').strip()
            if location and location not in merged_locations:
                merged_locations.append(location)

    primary_item = merged_items[0] if merged_items else {}
    return {
        "tech_item": str(primary_item.get("tech_item") or primary_item.get("source_location") or '').strip(),
        "requirement": merged_content,
        "content": merged_content,
        "source_type": "merged" if len(merged_refs) > 1 else str(primary_item.get("source_type") or '').strip(),
        "source_location": "；".join(merged_locations),
        "part_type": primary_item.get("part_type"),
        "owner_part_type": primary_item.get("owner_part_type"),
        "section_index": primary_item.get("section_index"),
        "part_name": primary_item.get("part_name"),
        "paragraph_index": primary_item.get("paragraph_index"),
        "table_index": primary_item.get("table_index"),
        "row_index": primary_item.get("row_index"),
        "textbox_index": primary_item.get("textbox_index"),
        "textbox_paragraph_index": primary_item.get("textbox_paragraph_index"),
        "textbox_table_index": primary_item.get("textbox_table_index"),
        "textbox_row_index": primary_item.get("textbox_row_index"),
        "source_refs": merged_refs or list(primary_item.get("source_refs", []))
    }


def heuristic_segment_word_items(items):
    segmented_items = []
    index = 0

    while index < len(items):
        current_item = items[index]
        current_text = str(current_item.get("content") or '').strip()

        if (
            current_item.get("source_type") == "paragraph"
            and is_low_information_heading(current_text)
            and index + 1 < len(items)
        ):
            segmented_items.append(build_merged_word_item([current_item, items[index + 1]]))
            index += 2
            continue

        segmented_items.append(build_merged_word_item([current_item]))
        index += 1

    return segmented_items


def try_parse_group_json_output(raw_text):
    if not isinstance(raw_text, str):
        return None

    if '"groups"' not in raw_text:
        return None

    group_matches = re.findall(r'\[\s*\d+(?:\s*,\s*\d+)*\s*\]', raw_text)
    groups = []
    for group_text in group_matches:
        indexes = [int(item) for item in re.findall(r'\d+', group_text)]
        if indexes:
            groups.append(indexes)

    if not groups:
        return None

    return {"groups": groups}


def request_llm_json(system_prompt, user_prompt, params=None, max_tokens=4000, timeout=90, max_retries=2):
    last_error = None
    for retry in range(max_retries):
        try:
            headers = {
                "Content-Type": "application/json",
                "Authorization": f"Bearer {QWEN_API_KEY}"
            }
            payload = {
                "model": QWEN_MODEL_NAME,
                "messages": [
                    {"role": "system", "content": str(system_prompt or "")},
                    {"role": "user", "content": str(user_prompt or "")}
                ],
                "temperature": float((params or {}).get("temperature", 0.1)),
                "max_tokens": int(max_tokens),
                "response_format": {"type": "json_object"},
                "stream": False
            }
            response = requests.post(QWEN_API_URL, headers=headers, json=payload, timeout=timeout)
            response.raise_for_status()
            api_response = response.json()
            choices = api_response.get("choices") or []
            if not choices or not isinstance(choices, list):
                raise ValueError(f"API响应缺少choices列表: {str(api_response)[:100]}")
            message = choices[0].get("message") or {}
            cleaned_output = strip_markdown_json_fence(str(message.get("content") or "").strip())
            try:
                return json.loads(cleaned_output)
            except json.JSONDecodeError:
                start_index = cleaned_output.find('{')
                end_index = cleaned_output.rfind('}')
                if start_index != -1 and end_index != -1 and end_index > start_index:
                    try:
                        return json.loads(cleaned_output[start_index:end_index + 1])
                    except json.JSONDecodeError:
                        pass

                repaired_groups = try_parse_group_json_output(cleaned_output)
                if repaired_groups:
                    return repaired_groups
                raise
        except Exception as exc:
            last_error = exc
            print(f"LLM JSON请求失败（尝试 {retry + 1}/{max_retries}）: {type(exc).__name__} - {exc}")
            time.sleep(1)

    raise last_error or RuntimeError("LLM JSON请求失败")


def build_semantic_block_payload(items, preview_limit=220):
    payload = []
    for index, item in enumerate(items):
        content = str(item.get("content") or '').strip()
        if len(content) > preview_limit:
            content = f"{content[:preview_limit - 3]}..."
        payload.append({
            "index": index,
            "source_type": item.get("source_type"),
            "source_location": item.get("source_location"),
            "content_preview": content
        })
    return payload


def semantic_segment_word_items(items, params=None):
    base_items = [build_merged_word_item([item]) for item in items if item and str(item.get("content") or '').strip()]
    if len(base_items) <= 1:
        return base_items

    fallback_items = heuristic_segment_word_items(base_items)
    block_payload = build_semantic_block_payload(base_items)

    system_prompt = (
        "你是需求文档语义分段助手。"
        "你的任务是把连续的Word段落/表格行合并成真正有信息量的需求单元。"
        "像“1.2.1”“3.4 功能说明”这类弱信息标题，应该和后续解释性内容合并，不要单独成段。"
        "必须保持原顺序、不能遗漏、不能重复。"
        "不要改写原文，不要输出任何解释，只输出JSON对象。"
    )
    user_prompt = """请对下面按顺序提取出的Word内容块做语义分组。

规则：
1. 每个块必须且只能出现在一个分组中。
2. 结果必须保持原始顺序。
3. 短标题、编号标题、目录式标题要和其后真正描述内容合并。
4. 表格行如果只是承接前面标题，也可以并入同一组。
5. 如果某块本身已经是完整需求，则单独一组。
6. 不要返回合并后的正文内容，只返回分组索引。

输入块：
{blocks}

请返回如下JSON：
{{
  "groups": [[0, 1], [2], [3, 4]]
}}""".format(blocks=json.dumps(block_payload, ensure_ascii=False, indent=2))

    try:
        model_result = request_llm_json(system_prompt, user_prompt, params=params, max_tokens=1200, timeout=120, max_retries=2)
        groups = model_result.get("groups", []) if isinstance(model_result, dict) else []
        if not isinstance(groups, list) or not groups:
            return fallback_items

        used_indexes = []
        segmented_items = []
        for group in groups:
            item_indexes = group
            if not isinstance(item_indexes, list) or not item_indexes:
                return fallback_items

            normalized_indexes = []
            for item_index in item_indexes:
                if not isinstance(item_index, int) or item_index < 0 or item_index >= len(base_items):
                    return fallback_items
                normalized_indexes.append(item_index)

            if normalized_indexes != sorted(normalized_indexes):
                return fallback_items

            if len(normalized_indexes) > 1:
                first_item = base_items[normalized_indexes[0]]
                first_text = str(first_item.get("content") or '').strip()
                group_items = [base_items[item_index] for item_index in normalized_indexes]
                table_row_count = sum(1 for item in group_items if item.get("source_type") == "table_row")

                if not (
                    first_item.get("source_type") == "paragraph"
                    and is_low_information_heading(first_text)
                ):
                    return fallback_items

                if len(normalized_indexes) > 3 or table_row_count > 0:
                    return fallback_items

            used_indexes.extend(normalized_indexes)
            merged_item = build_merged_word_item([base_items[item_index] for item_index in normalized_indexes])
            segmented_items.append(merged_item)

        if used_indexes != list(range(len(base_items))):
            return fallback_items

        min_allowed_groups = max(int(len(fallback_items) * 0.7), 1)
        if len(segmented_items) < min_allowed_groups:
            print(
                f"Word语义分段结果过度合并，模型分段 {len(segmented_items)} 条，"
                f"回退规则分段 {len(fallback_items)} 条。"
            )
            return fallback_items

        return segmented_items
    except Exception as exc:
        print(f"Word语义分段失败，回退到规则分段: {exc}")
        return fallback_items


def get_word_annotation_color(judgement):
    judgement = str(judgement or '').strip()
    if judgement == "响应":
        return RGBColor(22, 163, 74)
    if judgement == "偏离":
        return RGBColor(220, 38, 38)
    return RGBColor(217, 119, 6)


def get_word_annotation_fill(judgement):
    judgement = str(judgement or '').strip()
    if judgement == "偏离":
        return "FECACA"
    if judgement == "澄清":
        return "FDE68A"
    return ""


def build_word_annotation_text(result_row):
    judgement = str(
        result_row.get("判断结果")
        or result_row.get("judgement")
        or result_row.get("result")
        or ''
    ).strip() or "待确认"
    note = str(
        result_row.get("备注")
        or result_row.get("note")
        or ''
    ).strip()
    standard_content = str(
        result_row.get("标准文档对应内容")
        or result_row.get("standard_content")
        or ''
    ).strip()
    source_location = str(result_row.get("source_location") or '').strip()
    if not source_location:
        source_locations = []
        for ref in result_row.get("source_refs", []):
            if not isinstance(ref, dict):
                continue
            ref_location = str(ref.get("source_location") or '').strip()
            if ref_location and ref_location not in source_locations:
                source_locations.append(ref_location)
        source_location = "；".join(source_locations)

    parts = [f"【自动比对{source_location or ''}】结果：{judgement}"]
    if note:
        parts.append(f"备注：{note}")
    if standard_content:
        short_standard = standard_content if len(standard_content) <= 120 else f"{standard_content[:117]}..."
        parts.append(f"标准参考：{short_standard}")
    return '\n'.join(parts)


def set_paragraph_shading(paragraph, fill_color):
    if not fill_color:
        return

    p_pr = paragraph._p.get_or_add_pPr()
    for existing_shading in p_pr.findall(qn('w:shd')):
        p_pr.remove(existing_shading)

    shading = OxmlElement('w:shd')
    shading.set(qn('w:fill'), fill_color)
    p_pr.append(shading)


def set_cell_shading(cell, fill_color):
    if not fill_color:
        return

    tc_pr = cell._tc.get_or_add_tcPr()
    for existing_shading in tc_pr.findall(qn('w:shd')):
        tc_pr.remove(existing_shading)

    shading = OxmlElement('w:shd')
    shading.set(qn('w:fill'), fill_color)
    tc_pr.append(shading)


def find_row_comment_anchor(row):
    for cell in row.cells:
        for paragraph in cell.paragraphs:
            if normalize_word_text(paragraph.text):
                return paragraph

    if row.cells:
        return row.cells[0].paragraphs[0]
    return None


def ensure_paragraph_has_comment_runs(paragraph):
    if paragraph.runs:
        return list(paragraph.runs)
    return [paragraph.add_run(" ")]


def add_native_word_comment(document, paragraph, text):
    runs = ensure_paragraph_has_comment_runs(paragraph)
    document.add_comment(runs, text=text, author="DocCompare", initials="DC")


def export_annotated_word(new_doc_path, result_rows):
    if not has_docx:
        raise RuntimeError("python-docx库未安装，无法生成Word标注文档")

    document = DocxDocument(new_doc_path)
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    original_name = os.path.splitext(os.path.basename(new_doc_path))[0]
    output_name = f"{original_name}_annotated_{timestamp}.docx"
    output_path = os.path.join(EXPORT_FOLDER, output_name)

    paragraph_notes = {}
    table_row_notes = {}
    unmatched_notes = []

    for row in result_rows or []:
        judgement = normalize_judgement(row)
        if judgement == "响应":
            continue

        annotation_text = build_word_annotation_text(row)
        note_payload = {
            "text": annotation_text,
            "fill": get_word_annotation_fill(judgement),
            "judgement": judgement
        }

        row_source_refs = [ref for ref in row.get("source_refs", []) if isinstance(ref, dict)]
        if not row_source_refs:
            row_source_refs = [{
                "source_type": row.get("source_type"),
                "source_location": row.get("source_location"),
                "paragraph_index": row.get("paragraph_index"),
                "table_index": row.get("table_index"),
                "row_index": row.get("row_index")
            }]

        matched = False
        for source_ref in row_source_refs:
            source_type = str(source_ref.get("source_type") or '').strip()
            if source_type == "paragraph" and source_ref.get("paragraph_index") is not None:
                paragraph_notes.setdefault(int(source_ref.get("paragraph_index")), []).append(note_payload)
                matched = True
            elif (
                source_type == "table_row"
                and source_ref.get("table_index") is not None
                and source_ref.get("row_index") is not None
            ):
                key = (int(source_ref.get("table_index")), int(source_ref.get("row_index")))
                table_row_notes.setdefault(key, []).append(note_payload)
                matched = True

        if not matched:
            unmatched_notes.append(note_payload)

    for paragraph_index, notes in paragraph_notes.items():
        if paragraph_index >= len(document.paragraphs):
            unmatched_notes.extend(notes)
            continue

        paragraph = document.paragraphs[paragraph_index]
        for note in notes:
            set_paragraph_shading(paragraph, note["fill"])
            add_native_word_comment(document, paragraph, note["text"])

    for table_index, table in enumerate(document.tables):
        for row_index, row in enumerate(table.rows):
            notes = table_row_notes.get((table_index, row_index), [])
            if not notes:
                continue

            for note in notes:
                for cell in row.cells:
                    set_cell_shading(cell, note["fill"])

                anchor = find_row_comment_anchor(row)
                if not anchor:
                    unmatched_notes.append(note)
                    continue

                add_native_word_comment(document, anchor, note["text"])

    if unmatched_notes:
        document.add_page_break()
        summary_heading = document.add_paragraph()
        heading_run = summary_heading.add_run("自动比对批注汇总")
        heading_run.bold = True
        heading_run.font.color.rgb = RGBColor(37, 99, 235)

        for note in unmatched_notes:
            paragraph = document.add_paragraph()
            run = paragraph.add_run(note["text"])
            run.bold = True
            run.font.color.rgb = get_word_annotation_color(note.get("judgement"))

    document.save(output_path)
    return {
        "filename": output_name,
        "filepath": output_path,
        "download_path": f"download/exports/{output_name}"
    }


def build_word_part_container_map(document):
    part_map = {
        normalize_part_name(document.part.partname): {
            "container": document,
            "part_type": "body",
            "section_index": 0
        }
    }
    for section_index, section in enumerate(document.sections):
        for part_type, container in (("header", section.header), ("footer", section.footer)):
            part_name = normalize_part_name(container.part.partname)
            if part_name not in part_map:
                part_map[part_name] = {
                    "container": container,
                    "part_type": part_type,
                    "section_index": section_index
                }
    return part_map


def get_part_container_context(part_map, source_ref):
    part_name = normalize_part_name(source_ref.get("part_name"))
    if part_name and part_name in part_map:
        return part_map[part_name]

    target_part_type = str(source_ref.get("part_type") or '').strip()
    target_section_index = source_ref.get("section_index")
    for context in part_map.values():
        if context.get("part_type") != target_part_type:
            continue
        if target_section_index is not None and context.get("section_index") != target_section_index:
            continue
        return context
    return None


def resolve_word_source_anchor(part_map, source_ref):
    if not isinstance(source_ref, dict):
        return None
    if str(source_ref.get("part_type") or '').strip() == "textbox":
        return None

    context = get_part_container_context(part_map, source_ref)
    if not context:
        return None

    source_type = str(source_ref.get("source_type") or '').strip()
    container = context["container"]
    if source_type == "paragraph":
        paragraph_index = source_ref.get("paragraph_index")
        if paragraph_index is None:
            return None
        paragraphs = list(container.paragraphs)
        if 0 <= int(paragraph_index) < len(paragraphs):
            return {"kind": "paragraph", "paragraph": paragraphs[int(paragraph_index)]}
        return None

    if source_type == "table_row":
        table_index = source_ref.get("table_index")
        row_index = source_ref.get("row_index")
        if table_index is None or row_index is None:
            return None
        tables = list(container.tables)
        if not (0 <= int(table_index) < len(tables)):
            return None
        table = tables[int(table_index)]
        if not (0 <= int(row_index) < len(table.rows)):
            return None
        return {"kind": "table_row", "row": table.rows[int(row_index)]}

    return None


def add_unmatched_word_summary(document, unmatched_notes):
    if not unmatched_notes:
        return

    document.add_page_break()
    heading = document.add_paragraph()
    run = heading.add_run("自动比对批注汇总")
    run.bold = True
    run.font.color.rgb = RGBColor(37, 99, 235)

    for note in unmatched_notes:
        paragraph = document.add_paragraph()
        note_run = paragraph.add_run(note["text"])
        note_run.bold = True
        note_run.font.color.rgb = get_word_annotation_color(note.get("judgement"))


def export_annotated_word_v2(new_doc_path, result_rows):
    if not has_docx:
        raise RuntimeError("python-docx is required for annotated Word export")

    document = DocxDocument(new_doc_path)
    part_map = build_word_part_container_map(document)
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    original_name = os.path.splitext(os.path.basename(new_doc_path))[0]
    output_name = f"{original_name}_annotated_{timestamp}.docx"
    output_path = os.path.join(EXPORT_FOLDER, output_name)
    unmatched_notes = []

    for row in result_rows or []:
        judgement = normalize_judgement_v2(row)
        if judgement == "鍝嶅簲":
            continue

        note_payload = {
            "text": build_word_annotation_text(row),
            "fill": get_word_annotation_fill(judgement),
            "judgement": judgement
        }
        row_source_refs = [ref for ref in row.get("source_refs", []) if isinstance(ref, dict)]
        if not row_source_refs:
            row_source_refs = [{
                "source_type": row.get("source_type"),
                "source_location": row.get("source_location"),
                "paragraph_index": row.get("paragraph_index"),
                "table_index": row.get("table_index"),
                "row_index": row.get("row_index"),
                "part_type": row.get("part_type"),
                "owner_part_type": row.get("owner_part_type"),
                "section_index": row.get("section_index"),
                "part_name": row.get("part_name"),
                "textbox_index": row.get("textbox_index"),
                "textbox_paragraph_index": row.get("textbox_paragraph_index"),
                "textbox_table_index": row.get("textbox_table_index"),
                "textbox_row_index": row.get("textbox_row_index")
            }]

        matched = False
        for source_ref in row_source_refs:
            anchor = resolve_word_source_anchor(part_map, source_ref)
            if not anchor:
                continue

            matched = True
            if anchor["kind"] == "paragraph":
                set_paragraph_shading(anchor["paragraph"], note_payload["fill"])
                add_native_word_comment(document, anchor["paragraph"], note_payload["text"])
                continue

            if anchor["kind"] == "table_row":
                for cell in anchor["row"].cells:
                    set_cell_shading(cell, note_payload["fill"])
                comment_anchor = find_row_comment_anchor(anchor["row"])
                if comment_anchor:
                    add_native_word_comment(document, comment_anchor, note_payload["text"])
                else:
                    matched = False

        if not matched:
            unmatched_notes.append(note_payload)

    add_unmatched_word_summary(document, unmatched_notes)
    document.save(output_path)
    return {
        "filename": output_name,
        "filepath": output_path,
        "download_path": f"download/exports/{output_name}"
    }


def append_control_variant_run(paragraph, marker_text):
    if paragraph.runs:
        paragraph.runs[-1].add_text(marker_text)
    else:
        paragraph.add_run(marker_text)


def patch_docx_textboxes(docx_path, marker_prefix=" [控制版文本框变更", max_changes=2):
    temp_dir = tempfile.mkdtemp(prefix="doc_compare_textbox_")
    changed_count = 0
    changed_parts = False

    try:
        with zipfile.ZipFile(docx_path, 'r') as package:
            package.extractall(temp_dir)

        ET.register_namespace('w', WORD_MAIN_NS)
        word_dir = os.path.join(temp_dir, "word")
        if not os.path.isdir(word_dir):
            return 0

        candidate_files = []
        for name in os.listdir(word_dir):
            if name == "document.xml" or (name.startswith("header") and name.endswith(".xml")) or (name.startswith("footer") and name.endswith(".xml")):
                candidate_files.append(os.path.join(word_dir, name))

        for xml_path in sorted(candidate_files):
            if changed_count >= max_changes:
                break
            tree = ET.parse(xml_path)
            root = tree.getroot()
            xml_changed = False
            for text_element in root.findall('.//w:txbxContent//w:t', WORD_NS):
                text = text_element.text or ''
                if not strip_auto_compare_annotations(text):
                    continue
                changed_count += 1
                text_element.text = f"{text}{marker_prefix}{changed_count}]"
                xml_changed = True
                if changed_count >= max_changes:
                    break
            if xml_changed:
                tree.write(xml_path, encoding="utf-8", xml_declaration=True)
                changed_parts = True

        if changed_parts:
            rebuilt_path = os.path.join(temp_dir, "rebuilt.docx")
            with zipfile.ZipFile(rebuilt_path, 'w', zipfile.ZIP_DEFLATED) as package:
                for root_dir, _, filenames in os.walk(temp_dir):
                    for filename in filenames:
                        abs_path = os.path.join(root_dir, filename)
                        if abs_path == rebuilt_path:
                            continue
                        archive_name = os.path.relpath(abs_path, temp_dir)
                        package.write(abs_path, archive_name)
            shutil.move(rebuilt_path, docx_path)

        return changed_count
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


def generate_control_variant_word(file_path):
    if not has_docx:
        raise RuntimeError("python-docx is required for control-variant generation")
    if not os.path.exists(file_path):
        raise FileNotFoundError(file_path)
    if os.path.splitext(file_path)[1].lower() != ".docx":
        raise ValueError("Only .docx files are supported for control-variant generation")

    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    original_name = os.path.splitext(os.path.basename(file_path))[0]
    output_name = f"{original_name}_control_variant_{timestamp}.docx"
    output_path = os.path.join(EXPORT_FOLDER, output_name)
    shutil.copyfile(file_path, output_path)

    document = DocxDocument(output_path)
    summary = {
        "body_changes": 0,
        "table_changes": 0,
        "header_footer_changes": 0,
        "textbox_changes": 0
    }

    for paragraph in document.paragraphs:
        if not normalize_word_text(paragraph.text):
            continue
        summary["body_changes"] += 1
        append_control_variant_run(paragraph, f" [控制版正文变更{summary['body_changes']}]")
        if summary["body_changes"] >= 3:
            break

    for table in document.tables:
        if summary["table_changes"] >= 3:
            break
        for row in table.rows:
            row_modified = False
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    if not normalize_word_text(paragraph.text):
                        continue
                    summary["table_changes"] += 1
                    append_control_variant_run(paragraph, f" [控制版表格变更{summary['table_changes']}]")
                    row_modified = True
                    break
                if row_modified:
                    break
            if row_modified and summary["table_changes"] >= 3:
                break

    visited_parts = set()
    for section in document.sections:
        for container in (section.header, section.footer):
            part_name = normalize_part_name(container.part.partname)
            if part_name in visited_parts:
                continue
            visited_parts.add(part_name)
            for paragraph in container.paragraphs:
                if not normalize_word_text(paragraph.text):
                    continue
                summary["header_footer_changes"] += 1
                append_control_variant_run(paragraph, f" [控制版页眉页脚变更{summary['header_footer_changes']}]")
                break
            if summary["header_footer_changes"] >= 2:
                break
        if summary["header_footer_changes"] >= 2:
            break

    document.save(output_path)
    summary["textbox_changes"] = patch_docx_textboxes(output_path, max_changes=2)

    return {
        "filename": output_name,
        "filepath": output_path,
        "download_path": f"download/exports/{output_name}",
        "summary": summary
    }


def write_result_excel(result_rows, excel_file):
    if not has_openpyxl:
        raise RuntimeError("openpyxl未安装，无法生成格式化Excel文件")

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "比对结果"

    header_fill = PatternFill(fill_type="solid", fgColor="F3F4F6")
    header_font = Font(bold=True, color="374151")
    center_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    wrap_alignment = Alignment(vertical="top", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin", color="E5E7EB"),
        right=Side(style="thin", color="E5E7EB"),
        top=Side(style="thin", color="E5E7EB"),
        bottom=Side(style="thin", color="E5E7EB")
    )
    result_fill_map = {
        "响应": PatternFill(fill_type="solid", fgColor="ECFDF5"),
        "偏离": PatternFill(fill_type="solid", fgColor="FEF2F2"),
        "澄清": PatternFill(fill_type="solid", fgColor="FFFBEB")
    }
    column_widths = {
        "A": 8,
        "B": 34,
        "C": 12,
        "D": 34,
        "E": 34,
        "F": 34
    }

    worksheet.append(RESULT_COLUMNS)
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_alignment
        cell.border = thin_border

    for row in result_rows:
        worksheet.append([row.get(column, '') for column in RESULT_COLUMNS])

    for row in worksheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = wrap_alignment
            cell.border = thin_border
        judgement = str(row[2].value or '').strip()
        if judgement in result_fill_map:
            row[2].fill = result_fill_map[judgement]

    for column, width in column_widths.items():
        worksheet.column_dimensions[column].width = width

    worksheet.freeze_panes = 'A2'
    worksheet.auto_filter.ref = worksheet.dimensions
    workbook.save(excel_file)


def save_result_payload(result_rows, standard_reference, new_path, json_file):
    summary = {
        "total_items": len(result_rows),
        "response_items": len([item for item in result_rows if item.get("判断结果") == "响应"]),
        "deviated_items": len([item for item in result_rows if item.get("判断结果") == "偏离"]),
        "clarify_items": len([item for item in result_rows if item.get("判断结果") == "澄清"])
    }

    payload = {
        "timestamp": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        "standard_document": standard_reference,
        "new_document": new_path,
        "result": result_rows,
        "summary": summary
    }

    with open(json_file, 'w', encoding='utf-8', errors='ignore') as file:
        json.dump(payload, file, ensure_ascii=False, indent=2)


def create_default_standard_library():
    default_doc = build_standard_doc_record(
        DEFAULT_STANDARD_MODEL,
        DEFAULT_STANDARD_VERSION,
        mock_standard_doc,
        source_file='',
        synced_at='',
        updated_at=now_str()
    )
    return {
        "active_model": default_doc["model"],
        "active_version": default_doc["version"],
        "documents": [default_doc]
    }


def normalize_standard_library(data):
    if not isinstance(data, dict):
        data = {}

    normalized_docs = []
    seen_keys = set()

    for raw_doc in data.get('documents', []):
        if not isinstance(raw_doc, dict):
            continue

        model = str(raw_doc.get('model') or DEFAULT_STANDARD_MODEL).strip() or DEFAULT_STANDARD_MODEL
        version = str(raw_doc.get('version') or DEFAULT_STANDARD_VERSION).strip() or DEFAULT_STANDARD_VERSION
        key = (model, version)
        if key in seen_keys:
            continue

        doc = build_standard_doc_record(
            model=model,
            version=version,
            items=raw_doc.get('items', []),
            source_file=raw_doc.get('source_file', ''),
            synced_at=raw_doc.get('synced_at', ''),
            updated_at=raw_doc.get('updated_at', '')
        )
        normalized_docs.append(doc)
        seen_keys.add(key)

    if not normalized_docs:
        return create_default_standard_library()

    normalized_docs.sort(key=lambda item: (item['model'], item['version']))

    active_model = str(data.get('active_model') or '').strip()
    active_version = str(data.get('active_version') or '').strip()
    active_exists = any(
        doc['model'] == active_model and doc['version'] == active_version
        for doc in normalized_docs
    )

    if not active_exists:
        active_model = normalized_docs[0]['model']
        active_version = normalized_docs[0]['version']

    return {
        "active_model": active_model,
        "active_version": active_version,
        "documents": normalized_docs
    }


def load_standard_library():
    if not os.path.exists(STANDARD_LIBRARY_FILE):
        return create_default_standard_library()

    try:
        with open(STANDARD_LIBRARY_FILE, 'r', encoding='utf-8') as file:
            return normalize_standard_library(json.load(file))
    except Exception as exc:
        print(f"加载标准文档库失败: {exc}")
        return create_default_standard_library()


def save_standard_library():
    try:
        with open(STANDARD_LIBRARY_FILE, 'w', encoding='utf-8') as file:
            json.dump(standard_library, file, ensure_ascii=False, indent=2)
    except Exception as exc:
        print(f"保存标准文档库失败: {exc}")


def get_standard_doc_record(model=None, version=None):
    target_model = str(model or standard_library.get('active_model') or '').strip()
    target_version = str(version or standard_library.get('active_version') or '').strip()

    for doc in standard_library.get('documents', []):
        if doc['model'] == target_model and doc['version'] == target_version:
            return doc

    if standard_library.get('documents'):
        return standard_library['documents'][0]

    return None


def sync_mock_standard_doc():
    global mock_standard_doc
    active_doc = get_standard_doc_record()
    mock_standard_doc = [dict(item) for item in (active_doc or {}).get('items', [])]


def list_standard_doc_summaries():
    active_doc = get_standard_doc_record()
    active_key = None
    if active_doc:
        active_key = (active_doc['model'], active_doc['version'])

    summaries = []
    for doc in standard_library.get('documents', []):
        summaries.append({
            "model": doc['model'],
            "version": doc['version'],
            "item_count": len(doc.get('items', [])),
            "source_file": doc.get('source_file', ''),
            "synced_at": doc.get('synced_at', ''),
            "updated_at": doc.get('updated_at', ''),
            "is_active": (doc['model'], doc['version']) == active_key
        })

    summaries.sort(key=lambda item: (item['model'], item['version']))
    return summaries


def set_active_standard_doc(model, version):
    target_model = str(model or '').strip()
    target_version = str(version or '').strip()
    target_doc = get_standard_doc_record(target_model, target_version)

    if not target_doc:
        return None

    standard_library['active_model'] = target_doc['model']
    standard_library['active_version'] = target_doc['version']
    sync_mock_standard_doc()
    save_standard_library()
    return target_doc


def upsert_standard_doc(model, version, items, source_file=''):
    target_model = str(model or DEFAULT_STANDARD_MODEL).strip() or DEFAULT_STANDARD_MODEL
    target_version = str(version or DEFAULT_STANDARD_VERSION).strip() or DEFAULT_STANDARD_VERSION
    existing_doc = get_standard_doc_record(target_model, target_version)
    timestamp = now_str()

    synced_at = ''
    if existing_doc and existing_doc['model'] == target_model and existing_doc['version'] == target_version:
        synced_at = existing_doc.get('synced_at', '')
    if source_file:
        synced_at = timestamp

    new_doc = build_standard_doc_record(
        model=target_model,
        version=target_version,
        items=items,
        source_file=source_file or (existing_doc.get('source_file', '') if existing_doc else ''),
        synced_at=synced_at,
        updated_at=timestamp
    )

    updated = False
    for index, doc in enumerate(standard_library.get('documents', [])):
        if doc['model'] == target_model and doc['version'] == target_version:
            standard_library['documents'][index] = new_doc
            updated = True
            break

    if not updated:
        standard_library.setdefault('documents', []).append(new_doc)

    normalized_library = normalize_standard_library(standard_library)
    standard_library['documents'] = normalized_library['documents']
    standard_library['active_model'] = target_model
    standard_library['active_version'] = target_version
    sync_mock_standard_doc()
    save_standard_library()
    return get_standard_doc_record(target_model, target_version)


standard_library = load_standard_library()
sync_mock_standard_doc()


def extract_numbers(text):
    """从文本中提取数字"""
    import re
    numbers = re.findall(r'\d+\.?\d*', text)
    return [float(num) for num in numbers]

def compare_numbers(standard_text, new_text):
    """比较标准文档和新需求文档中的数字"""
    standard_numbers = extract_numbers(standard_text)
    new_numbers = extract_numbers(new_text)
    
    if not standard_numbers or not new_numbers:
        return None, ""
    
    # 假设第一个数字是关键数值
    standard_num = standard_numbers[0]
    new_num = new_numbers[0]
    
    # 检查是否有比较运算符
    import re
    standard_ops = re.findall(r'(≥|≤|>|<|=)', standard_text)
    new_ops = re.findall(r'(≥|≤|>|<|=)', new_text)
    
    # 检查是否有多个数字，可能导致判断困难
    if len(standard_numbers) > 1 or len(new_numbers) > 1:
        return "澄清", "存在多个数字，难以判断具体比较对象"
    
    # 默认比较逻辑
    if '≥' in standard_ops or '>' in standard_ops:
        if new_num >= standard_num:
            return "响应", f"标准要求≥{standard_num}，新需求为{new_num}，符合要求"
        else:
            return "偏离", f"标准要求≥{standard_num}，新需求为{new_num}，不符合要求"
    elif '≤' in standard_ops or '<' in standard_ops:
        if new_num <= standard_num:
            return "响应", f"标准要求≤{standard_num}，新需求为{new_num}，符合要求"
        else:
            return "偏离", f"标准要求≤{standard_num}，新需求为{new_num}，不符合要求"
    else:
        # 没有明确运算符，默认认为是等于
        if abs(new_num - standard_num) < 0.001:
            return "响应", f"标准要求为{standard_num}，新需求为{new_num}，符合要求"
        else:
            return "偏离", f"标准要求为{standard_num}，新需求为{new_num}，不符合要求"

def compare_documents(standard_content, new_content, params):
    """调用模型API进行文档比对"""
    try:
        # 解析新需求文档的JSON数组
        new_content_list = json.loads(new_content)
        print(f"新需求文档包含 {len(new_content_list)} 个需求项")
        
        # 解析标准文档的JSON数组
        standard_content_list = json.loads(standard_content)
        print(f"标准文档包含 {len(standard_content_list)} 个需求项")
        
        # 构建技术项目到标准内容的映射
        standard_tech_map = {}
        for item in standard_content_list:
            tech_item = item.get('技术项目', '')
            if tech_item not in standard_tech_map:
                standard_tech_map[tech_item] = []
            standard_tech_map[tech_item].append(item.get('指标要求及解释定义', ''))
        
        # 逐个处理每个需求项
        result = []
        for i, item in enumerate(new_content_list):
            print(f"处理第 {i+1} 个需求项...")
            
            tech_item = item.get('技术项目', '')
            new_requirement = item.get('指标要求及解释定义', '')
            
            # 构建结果对象
            item_result = {
                "需求项内容": f"{tech_item}: {new_requirement}",
                "判断结果": "响应",  # 默认为响应
                "偏离备注": "",
                "标准文档对应内容": "",
                "新需求文档具体内容": f"{tech_item}: {new_requirement}"
            }
            
            # 检查标准文档中是否有对应技术项目
            if tech_item in standard_tech_map:
                # 构建标准文档对应内容
                standard_content_match = []
                for standard_req in standard_tech_map[tech_item]:
                    standard_content_match.append(f"{tech_item}: {standard_req}")
                item_result['标准文档对应内容'] = '; '.join(standard_content_match)
                
                # 比较数字
                standard_text = '; '.join(standard_tech_map[tech_item])
                compare_result, compare_note = compare_numbers(standard_text, new_requirement)
                if compare_result:
                    item_result['判断结果'] = compare_result
                    item_result['偏离备注'] = compare_note
                else:
                    # 无法提取数字，默认为响应
                    pass
            else:
                # 标准文档中没有对应技术项目，默认为响应
                pass
            
            result.append(item_result)
            print(f"第 {i+1} 个需求项处理完成，判断结果: {item_result['判断结果']}")
        
        # 检查新需求中有但标准文档中没有的技术项目
        for i, item in enumerate(new_content_list):
            tech_item = item.get('技术项目', '')
            if tech_item not in standard_tech_map:
                # 新需求中有但标准文档中没有的技术项目，判定为偏离
                item_result = result[i]
                item_result['判断结果'] = "偏离"
                item_result['偏离备注'] = "标准文档中不存在该技术项目，但新需求中存在"
                print(f"更新技术项目: {tech_item}，判断结果: 偏离")
        
        print(f"所有需求项处理完成，共 {len(result)} 个需求项")
        return result
    
    except json.JSONDecodeError as e:
        print(f"解析新需求文档JSON失败: {str(e)}")
        return [{
            "需求项内容": "解析失败",
            "判断结果": "澄清",
            "偏离备注": "JSON解析失败",
            "标准文档对应内容": "",
            "新需求文档具体内容": ""
        }]
    except Exception as e:
        print(f"其他错误: {str(e)}")
        return [{
            "需求项内容": "处理失败",
            "判断结果": "澄清",
            "偏离备注": f"处理错误: {str(e)}",
            "标准文档对应内容": "",
            "新需求文档具体内容": ""
        }]

def save_result(result, standard_path, new_path):
    """??????"""
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    result_file = os.path.join(OUTPUT_FOLDER, f"comparison_result_{timestamp}.json")
    excel_file = os.path.join(OUTPUT_FOLDER, f"comparison_result_{timestamp}.xlsx")

    try:
        save_result_payload(result, standard_path, new_path, result_file)
        print(f"????????: {result_file}")
    except Exception as e:
        print(f"??JSON????: {str(e)}")

    try:
        write_result_excel(result, excel_file)
        print(f"????????: {excel_file}")
    except Exception as e:
        print(f"??Excel????: {str(e)}")

    return result_file

# 1. 文件上传接口
@app.route('/api/upload', methods=['POST'])
def upload_file():
    print("=== 开始处理文件上传请求 ===")
    try:
        file_type = request.form.get('type')
        print(f"文件类型: {file_type}")
        
        if 'file' not in request.files:
            print("未选择文件")
            return jsonify({"success": False, "error": "未选择文件"})

        file = request.files['file']
        print(f"文件名: {file.filename}")
        
        if file.filename == '':
            print("文件名不能为空")
            return jsonify({"success": False, "error": "文件名不能为空"})

        # 保存文件
        original_filename = sanitize_upload_filename(file.filename)
        filename = f"{uuid.uuid4()}_{original_filename}"
        target_folder = get_upload_target_folder()
        os.makedirs(target_folder, exist_ok=True)
        local_filepath = os.path.join(target_folder, filename)
        shared_filepath = ""
        filepath = local_filepath
        print(f"保存路径: {filepath}")
        
        file.save(local_filepath)
        print("文件保存成功")

        # 检查文件是否存在
        if os.path.exists(local_filepath):
            print(f"文件已存在，大小: {os.path.getsize(local_filepath)} 字节")
        else:
            print("文件保存失败，文件不存在")
            return jsonify({"success": False, "error": "文件保存失败"})

        # 记录上传的文件
        decrypt_info = {
            "enabled": ENABLE_UPLOAD_DECRYPT,
            "decrypt_service_path": "",
            "decrypt_response": ""
        }
        if ENABLE_UPLOAD_DECRYPT:
            try:
                os.makedirs(SHARED_UPLOAD_FOLDER, exist_ok=True)
                shared_filepath = get_shared_upload_filepath(filename)
                shutil.copy2(local_filepath, shared_filepath)
                filepath = shared_filepath
                print(f"文件已复制到共享目录: {shared_filepath}")
                decrypt_result = decrypt_uploaded_file(filename)
                decrypt_info.update(decrypt_result)
            except Exception as decrypt_error:
                print(f"文件解密失败: {decrypt_error}")
                return jsonify({
                    "success": False,
                    "error": f"文件上传成功但解密失败: {str(decrypt_error)}",
                    "filename": file.filename,
                    "saved_filename": filename,
                    "filepath": filepath,
                    "local_filepath": local_filepath,
                    "shared_filepath": shared_filepath,
                    "decrypt_enabled": True,
                    "decrypt_service_path": build_decrypt_service_path(filename)
                })

        if file_type in uploaded_files:
            uploaded_files[file_type].append({
                'filename': file.filename,
                'filepath': filepath,
                'local_filepath': local_filepath,
                'shared_filepath': shared_filepath,
                'saved_filename': filename,
                'decrypt_enabled': ENABLE_UPLOAD_DECRYPT,
                'decrypt_service_path': decrypt_info.get("decrypt_service_path", ""),
                'upload_time': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            })
            print(f"文件已添加到 {file_type} 列表")

        response = jsonify({
            "success": True,
            "filename": file.filename,
            "saved_filename": filename,
            "filepath": filepath,
            "local_filepath": local_filepath,
            "shared_filepath": shared_filepath,
            "decrypt_enabled": ENABLE_UPLOAD_DECRYPT,
            "decrypt_service_path": decrypt_info.get("decrypt_service_path", ""),
            "decrypt_response": decrypt_info.get("decrypt_response", "")
        })
        print("返回上传成功响应")
        return response
    except Exception as e:
        print(f"上传异常: {str(e)}")
        return jsonify({"success": False, "error": str(e)})

def read_file(file_path):
    """读取文件内容，支持Excel、Word和文本文件"""
    try:
        # 检查文件扩展名
        ext = os.path.splitext(file_path)[1].lower()
        
        if ext in ['.xlsx', '.xls']:
            if not has_pandas:
                print("错误: 处理Excel文件需要pandas库")
                return None
            
            # 读取Excel文件
            print(f"读取Excel文件: {file_path}")
            df = pd.read_excel(file_path)
            
            # 打印DataFrame信息
            print(f"Excel文件行数: {len(df)}")
            print(f"Excel文件列名: {list(df.columns)}")
            
            # 检查列名
            if '技术项目' in df.columns and '指标要求及解释定义' in df.columns:
                # 构建内容为JSON数组
                df['技术项目'] = df['技术项目'].ffill()
                content = []
                count = 0
                invalid_count = 0
                split_count = 0
                
                for index, row in df.iterrows():
                    tech_item = str(row['技术项目']).strip()
                    requirement = str(row['指标要求及解释定义']).strip()
                    
                    # 检查是否为有效数据
                    if tech_item and requirement and tech_item != 'nan' and requirement != 'nan':
                        # 检查是否包含多个要求（通过换行符或编号识别）
                        if '\n' in requirement or any(f"{i}、" in requirement for i in range(1, 10)):
                            # 尝试拆分多个要求
                            requirements = []
                            
                            # 按换行符拆分
                            lines = requirement.split('\n')
                            
                            for line in lines:
                                line = line.strip()
                                if line:
                                    # 检查是否以数字+顿号开头
                                    import re
                                    match = re.match(r'^\d+、', line)
                                    if match:
                                        # 提取要求内容
                                        req_content = line[match.end():].strip()
                                        if req_content:
                                            requirements.append(req_content)
                                            split_count += 1
                                    else:
                                        # 非编号行，作为单独要求
                                        requirements.append(line)
                                        split_count += 1
                            
                            # 如果拆分成功，添加多个需求项
                            if requirements:
                                for req in requirements:
                                    content.append({
                                        "技术项目": tech_item,
                                        "指标要求及解释定义": req
                                    })
                                    count += 1
                            else:
                                # 拆分失败，作为单个需求项
                                content.append({
                                    "技术项目": tech_item,
                                    "指标要求及解释定义": requirement
                                })
                                count += 1
                        else:
                            # 单个要求，直接添加
                            content.append({
                                "技术项目": tech_item,
                                "指标要求及解释定义": requirement
                            })
                            count += 1
                    else:
                        invalid_count += 1
                        print(f"第 {index+1} 行数据无效: 技术项目='{tech_item}', 指标要求及解释定义='{requirement}'")
                
                print(f"有效数据行数: {count}")
                print(f"无效数据行数: {invalid_count}")
                print(f"拆分的需求项数: {split_count}")
                return json.dumps(content, ensure_ascii=False)
            else:
                print("错误: Excel文件缺少必要的列名")
                return None
        elif ext == '.docx':
            print(f"读取Word文件: {file_path}")
            word_items = extract_word_requirement_items(file_path)
            print(f"Word文件提取到 {len(word_items)} 个正文/表格需求项")
            return json.dumps(word_items, ensure_ascii=False)
        else:
            # 读取文本文件
            with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                content = f.read()
            return content
    except Exception as e:
        print(f"读取文件失败: {str(e)}")
        return None

# 2. 解密文件接口（直接读取文件内容）
@app.route('/api/decrypt-file', methods=['POST'])
def decrypt_file():
    try:
        data = request.get_json()
        file_path = data.get('file_path')
        file_type = data.get('file_type')

        # 校验文件是否存在
        if not os.path.exists(file_path):
            return jsonify({"success": False, "error": "文件不存在"})

        # 直接读取文件内容
        try:
            with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                file_content = f.read()
            
            # 检查文件内容是否为二进制数据（如PK开头的zip文件）
            if file_content.startswith('PK\x03\x04'):
                return jsonify({"success": False, "error": "文件为二进制格式，无法直接读取"})
                
            # 存储文件内容到日志，便于排查问题
            log_file = os.path.join(EXPORT_FOLDER, f"decrypt_content_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt")
            with open(log_file, 'w', encoding='utf-8', errors='ignore') as f:
                f.write(f"文件路径: {file_path}\n")
                f.write(f"文件大小: {len(file_content)} 字符\n")
                f.write("文件内容:\n")
                f.write(file_content)
                
            print(f"解密文件内容已存储到: {log_file}")
            
        except Exception as e:
            return jsonify({"success": False, "error": f"读取文件失败：{str(e)}"})

        # 返回文件内容
        return jsonify({
            "success": True,
            "filename": os.path.basename(file_path),
            "file_content": file_content
        })
    except Exception as e:
        return jsonify({"success": False, "error": f"服务器内部错误：{str(e)}"})

# 3. 标准文档管理接口
@app.route('/api/standard-doc', methods=['GET', 'POST'])
def standard_doc():
    if request.method == 'GET':
        model = request.args.get('model')
        version = request.args.get('version')
        include_meta = request.args.get('include_meta') == '1'
        doc = get_standard_doc_record(model, version)

        if not doc:
            if include_meta:
                return jsonify({"success": False, "error": "标准文档不存在"})
            return jsonify([])

        set_active_standard_doc(doc['model'], doc['version'])

        if include_meta:
            return jsonify({
                "success": True,
                "model": doc['model'],
                "version": doc['version'],
                "items": doc.get('items', []),
                "source_file": doc.get('source_file', ''),
                "synced_at": doc.get('synced_at', ''),
                "updated_at": doc.get('updated_at', ''),
                "documents": list_standard_doc_summaries(),
                "active_model": standard_library.get('active_model'),
                "active_version": standard_library.get('active_version')
            })

        return jsonify(doc.get('items', []))
    elif request.method == 'POST':
        try:
            data = request.get_json()
            if not data:
                return jsonify({"success": False, "error": "无数据"})
            # 校验数据
            for item in data:
                if 'content' not in item or not item['content'].strip():
                    return jsonify({"success": False, "error": "需求项内容不能为空"})
            # 更新标准文档
            mock_standard_doc = data
            # 记录操作历史
            mock_history.append({
                "id": len(mock_history) + 1,
                "time": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                "action": "更新标准文档",
                "document_name": "标准文档",
                "result": "成功"
            })
            return jsonify({"success": True})
        except Exception as e:
            return jsonify({"success": False, "error": str(e)})

# 4. 同步标准文档接口（从Excel文件读取）
@app.route('/api/sync-standard-doc', methods=['POST'])
def sync_standard_doc():
    print("\n=== 开始处理标准文档同步请求 ===")
    try:
        data = request.get_json()
        print(f"前端传来的同步请求参数: {data}")
        
        if not data or 'file_path' not in data:
            print("❌ 错误：缺少文件路径参数")
            return jsonify({"success": False, "error": "缺少文件路径"})
        
        file_path = data['file_path']
        print(f"目标文件路径: {file_path}")
        
        if not os.path.exists(file_path):
            print("❌ 错误：文件在硬盘上不存在")
            return jsonify({"success": False, "error": f"文件不存在: {file_path}"})
        
        print("开始读取并解析 Excel 文件内容...")
        # 调用复用的 read_file 函数
        content = read_file(file_path)
        
        if not content:
            print("❌ 错误：读取文件失败。请检查该Excel是否精确包含 '技术项目' 和 '指标要求及解释定义' 两列！")
            return jsonify({"success": False, "error": "读取文件失败，请确保Excel包含'技术项目'和'指标要求及解释定义'列"})
        
        print("文件读取成功，准备转换为标准表格格式...")
        try:
            content_list = json.loads(content)
            print(f"共解析到 {len(content_list)} 条需求项")
            
            standard_items = []
            for i, item in enumerate(content_list):
                tech_item = item.get('技术项目', '')
                requirement = item.get('指标要求及解释定义', '')
                if tech_item and requirement:
                    standard_items.append({
                        "id": i + 1,
                        "content": f"{tech_item}: {requirement}"
                    })
            
            print(f"成功将 {len(standard_items)} 条有效条目更新至系统内存...")
            
            # 更新全局的标准文档变量
            global mock_standard_doc
            mock_standard_doc = standard_items
            
            # 记录操作历史
            mock_history.append({
                "id": len(mock_history) + 1,
                "time": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                "action": "同步标准文档",
                "document_name": os.path.basename(file_path),
                "result": "成功"
            })
            
            print("=== 标准文档同步完美完成 ===\n")
            return jsonify({"success": True, "data": standard_items})
            
        except json.JSONDecodeError as e:
            print(f"❌ JSON解析异常: {e}")
            return jsonify({"success": False, "error": f"解析文件内容失败: {str(e)}"})
            
    except Exception as e:
        print(f"❌ 同步过程发生未知异常: {e}")
        return jsonify({"success": False, "error": str(e)})

# 4. 参数管理接口
@app.route('/api/params', methods=['GET', 'POST'])
def params():
    global mock_params
    if request.method == 'GET':
        return jsonify(mock_params)
    elif request.method == 'POST':
        try:
            data = request.get_json()
            if not data:
                return jsonify({"success": False, "error": "无数据"})
            # 更新参数
            mock_params.update(data)
            return jsonify({"success": True})
        except Exception as e:
            return jsonify({"success": False, "error": str(e)})

# 5. 文档对比接口
@app.route('/api/compare', methods=['POST'])
def compare():
    print("=== 开始处理文档比对请求 ===")
    try:
        # 1. 解析请求数据
        try:
            data = request.get_json()
            print(f"请求数据: {data}")
            
            if not data or 'new_doc_path' not in data or 'standard_doc_path' not in data:
                print("缺少必要参数")
                return jsonify({"success": False, "error": "缺少必要参数"})

            new_doc_path = data['new_doc_path']
            standard_doc_path = data['standard_doc_path']
            params = data.get('params', mock_params)
            print(f"新文档路径: {new_doc_path}")
            print(f"标准文档路径: {standard_doc_path}")
        except Exception as e:
            print(f"解析请求数据失败: {str(e)}")
            return jsonify({"success": False, "error": f"解析请求数据失败：{str(e)}"})

        # 2. 检查文件是否存在
        try:
            if not os.path.exists(new_doc_path):
                print(f"文件不存在: {new_doc_path}")
                return jsonify({"success": False, "error": "新需求文档不存在"})
            if not os.path.exists(standard_doc_path):
                print(f"文件不存在: {standard_doc_path}")
                return jsonify({"success": False, "error": "标准文档不存在"})
        except Exception as e:
            print(f"检查文件存在性失败: {str(e)}")
            return jsonify({"success": False, "error": f"检查文件存在性失败：{str(e)}"})

        # 3. 读取文件内容
        try:
            print("读取标准文档内容...")
            standard_content = read_file(standard_doc_path)
            if not standard_content:
                print("读取标准文档失败")
                return jsonify({"success": False, "error": "读取标准文档失败"})
            
            print("读取新需求文档内容...")
            new_content = read_file(new_doc_path)
            if not new_content:
                print("读取新需求文档失败")
                return jsonify({"success": False, "error": "读取新需求文档失败"})
            
            print(f"标准文档长度: {len(standard_content)} 字符")
            print(f"新需求文档长度: {len(new_content)} 字符")
        except Exception as e:
            print(f"读取文件失败: {str(e)}")
            return jsonify({"success": False, "error": f"读取文件失败：{str(e)}"})

        # 4. 调用比对函数
        try:
            print("开始文档比对...")
            comparison_result = call_qwen_model(standard_content, new_content, params)
            print(f"比对结果数量: {len(comparison_result)}")
        except Exception as e:
            print(f"比对失败: {str(e)}")
            return jsonify({"success": False, "error": f"比对失败：{str(e)}"})

        # 5. 保存结果
        try:
            result_file = save_result(comparison_result, standard_doc_path, new_doc_path)
            if result_file:
                print(f"结果已保存到: {result_file}")
            else:
                print("保存结果失败")
        except Exception as e:
            print(f"保存结果失败: {str(e)}")
            # 继续执行，不中断流程

        # 6. 记录操作历史
        try:
            mock_history.append({
                "id": len(mock_history) + 1,
                "time": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                "action": "文档比对",
                "document_name": os.path.basename(new_doc_path),
                "result": "成功"
            })
        except Exception as e:
            print(f"记录历史失败: {str(e)}")
            # 继续执行，不中断流程

        # 7. 返回响应
        try:
            response = jsonify({
                "success": True,
                "result": comparison_result
            })
            print("返回成功响应")
            return response
        except Exception as e:
            print(f"返回响应失败: {str(e)}")
            return jsonify({"success": False, "error": f"返回响应失败：{str(e)}"})
    except Exception as e:
        print(f"处理异常: {str(e)}")
        # 记录失败历史
        try:
            mock_history.append({
                "id": len(mock_history) + 1,
                "time": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                "action": "文档比对",
                "document_name": os.path.basename(data.get('new_doc_path', '未知文件')),
                "result": "失败"
            })
        except Exception:
            pass
        # 返回错误响应
        try:
            response = jsonify({"success": False, "error": str(e)})
            print("返回错误响应")
            return response
        except Exception:
            # 极端情况下返回简单的错误响应
            return "{\"success\": false, \"error\": \"处理失败\"}", 500

# 调用Qwen模型进行文档比对（修改后的真实API调用）
def legacy_qwen_compare_unused(standard_content, new_content, params):
    """
    调用Qwen模型进行文档比对（加入智能分段处理，解决长文档超时问题）
    超强容错与安全防御解析版
    """
    print("开始进行分段解析准备...")
    
    # 1. 解析前端传来的新需求
    try:
        new_req_list = json.loads(new_content)
    except Exception as e:
        print(f"解析新需求文档JSON失败: {e}")
        return [{"需求项内容": "系统错误", "是否偏离": "是", "偏离备注": "无法解析新需求文档以进行分段处理。"}]

    standard_req_list = parse_standard_items_from_text(standard_content)

    # 每批次 15 条
    CHUNK_SIZE = 15  
    total_chunks = (len(new_req_list) + CHUNK_SIZE - 1) // CHUNK_SIZE
    print(f"新需求文档共 {len(new_req_list)} 条需求，将分为 {total_chunks} 批次处理...")

    all_results = []
    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {QWEN_API_KEY}"
    }

    for i in range(total_chunks):
        chunk_reqs = new_req_list[i*CHUNK_SIZE : (i+1)*CHUNK_SIZE]
        chunk_inputs = []
        for local_index, req in enumerate(chunk_reqs):
            chunk_inputs.append({
                "chunk_index": local_index,
                "source_location": str(req.get("source_location") or '').strip(),
                "source_type": str(req.get("source_type") or '').strip(),
                "content": extract_requirement_content(req)
            })
        chunk_content_str = json.dumps(chunk_inputs, ensure_ascii=False)
        standard_excerpt = build_standard_excerpt_for_chunk(standard_req_list, chunk_reqs)
        standard_excerpt_index_map = {
            local_index: int(item.get("standard_index"))
            for local_index, item in enumerate(standard_excerpt)
            if str(item.get("standard_index", '')).strip().isdigit()
        }
        excerpt_standard_indexes = {
            int(item.get("standard_index"))
            for item in standard_excerpt
            if str(item.get("standard_index", '')).strip().isdigit()
        }
        standard_excerpt_str = json.dumps(standard_excerpt, ensure_ascii=False)
        
        print(f"--- 正在处理第 {i+1}/{total_chunks} 批次 ({len(chunk_reqs)} 条需求) ---")

        user_prompt = """你是一个智能文档比对助手。请严格按照以下要求完成文档比对：

## 标准文档候选片段（只允许从这里选择匹配项）
{standard_content}

## 当前批次待比对的新需求
{chunk_content}

## 比对规则
1. 【强制】必须逐一遍历“当前批次待比对的新需求”中的每一个需求项，输出结果数量必须与当前批次项目数一致。
2. 每个结果都必须保留原始 chunk_index，且 chunk_index 不能重复、不能遗漏。
3. 只能从“标准文档候选片段”里选择 matched_standard_indexes；如果没有明显对应项，则返回空数组。
   matched_standard_indexes 必须优先返回候选片段中的 standard_index 字段值，不要返回数组位置。
4. 每个需求项与标准文档对应内容比对，相似度阈值为{similarity_threshold}；
5. 忠于原文程度需达到{loyalty_to_original}；
6. 判断结果只能是：响应、偏离、澄清。
7. 【强制】仅返回合法的JSON对象，必须包含 "result" 数组，绝对不要返回任何解释性文本或Markdown代码块标记(如 ```json)。

## JSON格式要求：
{{
    "result": [
        {{
            "chunk_index": 0,
            "judgement": "响应/偏离/澄清",
            "note": "偏离或澄清说明，无则留空字符串",
            "matched_standard_indexes": [0, 3]
        }}
    ]
}}""".format(
            standard_content=standard_excerpt_str,
            chunk_content=chunk_content_str,
            similarity_threshold=params.get('similarity_threshold', 0.8),
            loyalty_to_original=params.get('loyalty_to_original', 0.9)
        )

        payload = {
            "model": QWEN_MODEL_NAME,
            "messages": [
                {"role": "system", "content": "你是文档比对助手，仅输出包含 'result' 数组的JSON对象，不要带任何Markdown格式。"},
                {"role": "user", "content": user_prompt}
            ],
            "temperature": float(params.get('temperature', 0.1)),
            "max_tokens": 3000, 
            "response_format": {"type": "json_object"},
            "stream": False
        }

        max_retries = 2
        chunk_success = False
        
        for retry in range(max_retries):
            try:
                response = requests.post(QWEN_API_URL, headers=headers, json=payload, timeout=90)
                response.raise_for_status()
                api_response = response.json()
                
                # 2. 【核心修复】安全防御式解析，不再连环用 [] 提取
                if not isinstance(api_response, dict):
                    raise ValueError(f"API响应根节点不是字典: {str(api_response)[:100]}")
                
                choices = api_response.get('choices')
                if not choices or not isinstance(choices, list):
                    raise ValueError(f"API响应缺少choices列表: {str(api_response)[:100]}")
                    
                first_choice = choices[0]
                if not isinstance(first_choice, dict):
                    raise ValueError(f"首个choice不是字典: {str(first_choice)[:100]}")
                    
                message = first_choice.get('message')
                if not isinstance(message, dict):
                    raise ValueError(f"缺少message字典: {str(first_choice)[:100]}")
                
                model_output = message.get('content')
                if not isinstance(model_output, str):
                    raise ValueError(f"content不是字符串: {str(message)[:100]}")

                comparison_result = try_parse_compare_result_output(model_output)
                chunk_list = extract_compare_result_entries(comparison_result)
                normalized_chunk_results = {}
                for item in chunk_list:
                    if not isinstance(item, dict):
                        continue

                    chunk_index = item.get("chunk_index", item.get("index"))
                    try:
                        chunk_index = int(chunk_index)
                    except (TypeError, ValueError):
                        continue

                    if chunk_index < 0 or chunk_index >= len(chunk_reqs):
                        continue

                    matched_indexes = item.get("matched_standard_indexes", item.get("standard_indexes", []))
                    if not isinstance(matched_indexes, list):
                        matched_indexes = []

                    matched_contents = []
                    seen_contents = set()
                    for standard_index in matched_indexes:
                        try:
                            standard_index = int(standard_index)
                        except (TypeError, ValueError):
                            continue

                        if standard_index not in excerpt_standard_indexes and standard_index in standard_excerpt_index_map:
                            standard_index = standard_excerpt_index_map[standard_index]
                        if standard_index < 0 or standard_index >= len(standard_req_list):
                            continue

                        standard_text = extract_requirement_content(standard_req_list[standard_index])
                        if standard_text and standard_text not in seen_contents:
                            matched_contents.append(standard_text)
                            seen_contents.add(standard_text)

                    normalized_chunk_results[chunk_index] = {
                        "需求项内容": chunk_inputs[chunk_index]["content"],
                        "判断结果": normalize_judgement({
                            "判断结果": item.get("judgement") or item.get("判断结果"),
                            "是否偏离": item.get("是否偏离")
                        }),
                        "偏离备注": str(item.get("note") or item.get("偏离备注") or item.get("备注") or '').strip(),
                        "标准文档对应内容": '\n'.join(matched_contents),
                        "新需求文档具体内容": chunk_inputs[chunk_index]["content"]
                    }

                if normalized_chunk_results:
                    if len(normalized_chunk_results) < len(chunk_inputs) and retry < max_retries - 1:
                        print(
                            f"第 {i+1} 批次仅返回 {len(normalized_chunk_results)}/{len(chunk_inputs)} 条有效结果，"
                            "准备重试以补全缺失项..."
                        )
                        time.sleep(1)
                        continue

                    missing_count = 0
                    for local_index, chunk_input in enumerate(chunk_inputs):
                        if local_index in normalized_chunk_results:
                            all_results.append(normalized_chunk_results[local_index])
                            continue

                        missing_count += 1
                        all_results.append({
                            "需求项内容": chunk_input["content"],
                            "判断结果": "澄清",
                            "偏离备注": "模型返回结果缺失该需求项，已保留原文并请人工复核。",
                            "标准文档对应内容": "",
                            "新需求文档具体内容": chunk_input["content"]
                        })

                    chunk_success = True
                    print(
                        f"第 {i+1} 批次处理成功，解析到 {len(normalized_chunk_results)} 条结果，"
                        f"补齐 {missing_count} 条缺失结果。"
                    )
                    break

                print(f"第 {i+1} 批次解析结果为空或无有效索引，准备重试...")
                    
            except Exception as e:
                # 打印具体的报错类型，不再一头雾水
                print(f"第 {i+1} 批次出错 (尝试 {retry+1}/{max_retries}): {type(e).__name__} - {str(e)}")
                time.sleep(2)
        
        # 5. 兜底策略：就算当前批次死活不成功，也要填入安全数据，绝不影响后续批次
        if not chunk_success:
            if auth_failed:
                raise RuntimeError("MiniMax 鉴权失败，HTTP 401/403，请检查 MINIMAX_API_KEY 是否可用")
            if auth_failed:
                raise RuntimeError("MiniMax 鉴权失败，HTTP 401/403，请检查 MINIMAX_API_KEY 是否可用")
            if isinstance(last_error, requests.HTTPError):
                status_code = getattr(getattr(last_error, "response", None), "status_code", None)
                if status_code in {401, 403}:
                    raise RuntimeError(f"MiniMax 鉴权失败，HTTP {status_code}，请检查 MINIMAX_API_KEY 是否可用")
            print(f"警告：第 {i+1} 批次多次尝试均失败，已生成兜底错误报告。")
            if auth_failed:
                raise RuntimeError("MiniMax 鉴权失败，HTTP 401/403，请检查 MINIMAX_API_KEY 是否可用")
            if auth_failed:
                raise RuntimeError("MiniMax 鉴权失败，HTTP 401/403，请检查 MINIMAX_API_KEY 是否可用")
            for req in chunk_reqs:
                # 再次防御：以防 req 结构异常
                req_content = extract_requirement_content(req) if isinstance(req, dict) else "未知需求"
                all_results.append({
                    "需求项内容": req_content,
                    "判断结果": "澄清",
                    "偏离备注": "系统提示：该批次大模型API接口返回结构异常，无法自动比对，需人工介入核对。",
                    "标准文档对应内容": "",
                    "新需求文档具体内容": req_content
                })

    print(f"所有批次处理完成，共汇总 {len(all_results)} 条结果。")
    return all_results

# 6. 导出接口
def call_llm_compare(standard_content, new_content, params):
    print("开始按批次调用 LLM 进行文档比对...")

    try:
        new_req_list = json.loads(new_content)
    except Exception as exc:
        print(f"解析新需求 JSON 失败: {exc}")
        return [{
            "闇€姹傞」鍐呭": "系统错误",
            "鍒ゆ柇缁撴灉": "婢勬竻",
            "鍋忕澶囨敞": "无法解析新需求文档内容，未进入比对流程",
            "鏍囧噯鏂囨。瀵瑰簲鍐呭": "",
            "鏂伴渶姹傛枃妗ｅ叿浣撳唴瀹?": ""
        }]

    standard_req_list = parse_standard_items_from_text(standard_content)
    chunk_size = 15
    total_chunks = (len(new_req_list) + chunk_size - 1) // chunk_size if new_req_list else 0
    print(f"新需求共 {len(new_req_list)} 条，将分为 {total_chunks} 批处理")
    all_results = []

    for chunk_offset in range(total_chunks):
        chunk_reqs = new_req_list[chunk_offset * chunk_size:(chunk_offset + 1) * chunk_size]
        chunk_inputs = []
        for local_index, req in enumerate(chunk_reqs):
            chunk_inputs.append({
                "chunk_index": local_index,
                "source_location": str(req.get("source_location") or '').strip(),
                "source_type": str(req.get("source_type") or '').strip(),
                "content": extract_requirement_content(req)
            })

        standard_excerpt = build_standard_excerpt_for_chunk(standard_req_list, chunk_reqs)
        standard_excerpt_str = json.dumps(standard_excerpt, ensure_ascii=False, indent=2)
        chunk_content_str = json.dumps(chunk_inputs, ensure_ascii=False, indent=2)
        excerpt_standard_indexes = {
            int(item.get("standard_index"))
            for item in standard_excerpt
            if str(item.get("standard_index", "")).strip().isdigit()
        }
        standard_excerpt_index_map = {
            local_index: int(item.get("standard_index"))
            for local_index, item in enumerate(standard_excerpt)
            if str(item.get("standard_index", "")).strip().isdigit()
        }

        print(f"--- 处理批次 {chunk_offset + 1}/{total_chunks}，当前 {len(chunk_inputs)} 条 ---")
        user_prompt = (
            "You are comparing requirement statements to standard-document excerpts.\n"
            "Return only valid JSON with a top-level `result` array.\n"
            "Each result item must preserve `chunk_index` and include:\n"
            "- `judgement`: one of 响应 / 偏离 / 澄清\n"
            "- `note`: short reason, can be empty\n"
            "- `matched_standard_indexes`: array of standard_index values chosen only from the candidate excerpts\n"
            "Rules:\n"
            "1. Cover every chunk item exactly once.\n"
            "2. Do not omit any chunk_index.\n"
            "3. If nothing matches, return an empty array for matched_standard_indexes.\n"
            "4. Prefer the exact `standard_index` field, not the excerpt position.\n\n"
            f"Candidate standard excerpts:\n{standard_excerpt_str}\n\n"
            f"Chunk requirements:\n{chunk_content_str}\n\n"
            "Return JSON like:\n"
            "{\n"
            '  "result": [\n'
            '    {"chunk_index": 0, "judgement": "澄清", "note": "", "matched_standard_indexes": [2]}\n'
            "  ]\n"
            "}"
        )

        max_retries = 2
        chunk_success = False
        last_error = None
        auth_failed = False
        for retry in range(max_retries):
            try:
                api_response = call_llm_messages_api(
                    system_prompt="You are a document comparison assistant. Output JSON only.",
                    user_prompt=user_prompt,
                    max_tokens=3000,
                    timeout=90,
                    params=params
                )
                model_output = extract_llm_text_output(api_response)
                comparison_result = try_parse_compare_result_output(model_output)
                chunk_list = extract_compare_result_entries(comparison_result)
                normalized_chunk_results = {}

                for item in chunk_list:
                    if not isinstance(item, dict):
                        continue

                    chunk_index = item.get("chunk_index", item.get("index"))
                    try:
                        chunk_index = int(chunk_index)
                    except (TypeError, ValueError):
                        continue
                    if chunk_index < 0 or chunk_index >= len(chunk_reqs):
                        continue

                    matched_indexes = item.get("matched_standard_indexes", item.get("standard_indexes", []))
                    if not isinstance(matched_indexes, list):
                        matched_indexes = []

                    matched_contents = []
                    seen_contents = set()
                    for standard_index in matched_indexes:
                        try:
                            standard_index = int(standard_index)
                        except (TypeError, ValueError):
                            continue
                        if standard_index not in excerpt_standard_indexes and standard_index in standard_excerpt_index_map:
                            standard_index = standard_excerpt_index_map[standard_index]
                        if standard_index < 0 or standard_index >= len(standard_req_list):
                            continue
                        standard_text = extract_requirement_content(standard_req_list[standard_index])
                        if standard_text and standard_text not in seen_contents:
                            matched_contents.append(standard_text)
                            seen_contents.add(standard_text)

                    normalized_chunk_results[chunk_index] = {
                        "闇€姹傞」鍐呭": chunk_inputs[chunk_index]["content"],
                        "鍒ゆ柇缁撴灉": normalize_judgement_v2({
                            "judgement": item.get("judgement") or item.get("result"),
                            "鍒ゆ柇缁撴灉": item.get("鍒ゆ柇缁撴灉"),
                            "鏄惁鍋忕": item.get("鏄惁鍋忕")
                        }),
                        "鍋忕澶囨敞": str(item.get("note") or item.get("鍋忕澶囨敞") or item.get("澶囨敞") or "").strip(),
                        "鏍囧噯鏂囨。瀵瑰簲鍐呭": "\n".join(matched_contents),
                        "鏂伴渶姹傛枃妗ｅ叿浣撳唴瀹?": chunk_inputs[chunk_index]["content"]
                    }

                if normalized_chunk_results:
                    if len(normalized_chunk_results) < len(chunk_inputs) and retry < max_retries - 1:
                        print(f"批次 {chunk_offset + 1} 仅返回 {len(normalized_chunk_results)}/{len(chunk_inputs)} 条，准备重试")
                        time.sleep(1)
                        continue

                    missing_count = 0
                    for local_index, chunk_input in enumerate(chunk_inputs):
                        if local_index in normalized_chunk_results:
                            all_results.append(normalized_chunk_results[local_index])
                            continue
                        missing_count += 1
                        all_results.append({
                            "闇€姹傞」鍐呭": chunk_input["content"],
                            "鍒ゆ柇缁撴灉": "婢勬竻",
                            "鍋忕澶囨敞": "模型未返回该需求项的有效结果，已保留原文并建议人工复核",
                            "鏍囧噯鏂囨。瀵瑰簲鍐呭": "",
                            "鏂伴渶姹傛枃妗ｅ叿浣撳唴瀹?": chunk_input["content"]
                        })

                    chunk_success = True
                    print(f"批次 {chunk_offset + 1} 成功，解析 {len(normalized_chunk_results)} 条，补齐 {missing_count} 条")
                    break

                print(f"批次 {chunk_offset + 1} 返回为空，准备重试")
            except Exception as exc:
                print(f"批次 {chunk_offset + 1} 出错（尝试 {retry + 1}/{max_retries}）: {type(exc).__name__} - {exc}")
                last_error = exc
                if isinstance(exc, requests.HTTPError):
                    status_code = getattr(getattr(exc, "response", None), "status_code", None)
                    if status_code in {401, 403}:
                        auth_failed = True
                time.sleep(1)

        if not chunk_success:
            print(f"警告：批次 {chunk_offset + 1} 多次尝试失败，生成兜底结果")
            for req in chunk_reqs:
                req_content = extract_requirement_content(req) if isinstance(req, dict) else "未知需求"
                all_results.append({
                    "闇€姹傞」鍐呭": req_content,
                    "鍒ゆ柇缁撴灉": "婢勬竻",
                    "鍋忕澶囨敞": "LLM 接口返回异常，当前批次已回退为人工复核提示",
                    "鏍囧噯鏂囨。瀵瑰簲鍐呭": "",
                    "鏂伴渶姹傛枃妗ｅ叿浣撳唴瀹?": req_content
                })

    print(f"所有批次处理完成，共 {len(all_results)} 条结果")
    return all_results


def call_qwen_model(standard_content, new_content, params):
    return legacy_qwen_compare_unused(standard_content, new_content, params)


@app.route('/api/export', methods=['POST'])
def export():
    try:
        data = request.get_json()
        if not data or 'result' not in data:
            return jsonify({"success": False, "error": "缺少必要参数"})

        result = data['result']
        format = data.get('format', 'xlsx')
        filename = f"偏离响应表_{datetime.now().strftime('%Y%m%d_%H%M%S')}.{format}"
        filepath = os.path.join(EXPORT_FOLDER, filename)
        standard_reference = data.get('standard_reference', '')
        new_document = data.get('new_document', '')
        result_rows = normalize_compare_result_rows(result)

        if format == 'json':
            save_result_payload(result_rows, standard_reference, new_document, filepath)
        elif format == 'xlsx':
            write_result_excel(result_rows, filepath)
        else:
            return jsonify({"success": False, "error": "不支持的导出格式"})

        return jsonify({
            "success": True,
            "filename": filename,
            "filepath": f"download/exports/{filename}"
        })
    except Exception as e:
        return jsonify({"success": False, "error": str(e)})

# 7. 历史记录接口
@app.route('/api/history', methods=['GET'])
def history():
    return jsonify(mock_history)


@app.route('/download/<folder>/<path:filename>')
def download_file(folder, filename):
    directory_map = {
        'exports': EXPORT_FOLDER,
        'outputs': OUTPUT_FOLDER
    }
    directory = directory_map.get(folder)
    if not directory:
        return 'File not found', 404
    return send_from_directory(directory, filename, as_attachment=True)

# 8. 静态文件服务
@app.route('/api/standard-library', methods=['GET'])
def standard_library_api():
    active_doc = get_standard_doc_record()
    return jsonify({
        "success": True,
        "active_model": standard_library.get('active_model'),
        "active_version": standard_library.get('active_version'),
        "documents": list_standard_doc_summaries(),
        "current_items": (active_doc or {}).get('items', []),
        "current_document": active_doc or {}
    })


@app.route('/api/standard-library/select', methods=['POST'])
def select_standard_library_doc():
    try:
        data = request.get_json() or {}
        model = data.get('model')
        version = data.get('version')
        if not model or not version:
            return jsonify({"success": False, "error": "缺少机型或版本参数"})

        doc = set_active_standard_doc(model, version)
        if not doc:
            return jsonify({"success": False, "error": "未找到对应标准版本"})

        return jsonify({
            "success": True,
            "model": doc['model'],
            "version": doc['version'],
            "items": doc.get('items', [])
        })
    except Exception as e:
        return jsonify({"success": False, "error": str(e)})


def standard_doc_v2():
    if request.method == 'GET':
        model = request.args.get('model')
        version = request.args.get('version')
        include_meta = request.args.get('include_meta') == '1'
        doc = get_standard_doc_record(model, version)

        if not doc:
            if include_meta:
                return jsonify({"success": False, "error": "标准文档不存在"})
            return jsonify([])

        set_active_standard_doc(doc['model'], doc['version'])

        if include_meta:
            return jsonify({
                "success": True,
                "model": doc['model'],
                "version": doc['version'],
                "items": doc.get('items', []),
                "source_file": doc.get('source_file', ''),
                "synced_at": doc.get('synced_at', ''),
                "updated_at": doc.get('updated_at', ''),
                "documents": list_standard_doc_summaries(),
                "active_model": standard_library.get('active_model'),
                "active_version": standard_library.get('active_version')
            })

        return jsonify(doc.get('items', []))

    try:
        data = request.get_json()
        if not data:
            return jsonify({"success": False, "error": "无数据"})

        model = standard_library.get('active_model', DEFAULT_STANDARD_MODEL)
        version = standard_library.get('active_version', DEFAULT_STANDARD_VERSION)
        source_file = ''
        items = data

        if isinstance(data, dict):
            model = str(data.get('model') or model).strip() or DEFAULT_STANDARD_MODEL
            version = str(data.get('version') or version).strip() or DEFAULT_STANDARD_VERSION
            source_file = str(data.get('source_file') or '').strip()
            items = data.get('items', [])

        normalized_items = normalize_standard_items(items)
        if not normalized_items:
            return jsonify({"success": False, "error": "标准需求项不能为空"})

        saved_doc = upsert_standard_doc(model, version, normalized_items, source_file=source_file)
        mock_history.append({
            "id": len(mock_history) + 1,
            "time": now_str(),
            "action": "更新标准文档",
            "document_name": f"{saved_doc['model']} / {saved_doc['version']}",
            "result": "成功"
        })
        return jsonify({
            "success": True,
            "model": saved_doc['model'],
            "version": saved_doc['version'],
            "data": saved_doc.get('items', [])
        })
    except Exception as e:
        return jsonify({"success": False, "error": str(e)})


def sync_standard_doc_v2():
    print("\n=== 开始处理标准文档同步请求（v2）===")
    try:
        data = request.get_json() or {}
        if 'file_path' not in data:
            return jsonify({"success": False, "error": "缺少文件路径"})

        file_path = data['file_path']
        if not os.path.exists(file_path):
            return jsonify({"success": False, "error": f"文件不存在: {file_path}"})

        content = read_file(file_path)
        if not content:
            return jsonify({"success": False, "error": "读取文件失败，请检查 Excel 列名或文件格式"})

        content_list = json.loads(content)
        target_model = str(
            data.get('model')
            or standard_library.get('active_model')
            or DEFAULT_STANDARD_MODEL
        ).strip() or DEFAULT_STANDARD_MODEL
        target_version = str(
            data.get('version')
            or standard_library.get('active_version')
            or DEFAULT_STANDARD_VERSION
        ).strip() or DEFAULT_STANDARD_VERSION

        standard_items = normalize_standard_items(content_list)
        if not standard_items:
            return jsonify({"success": False, "error": "未识别到可同步的标准条目"})

        saved_doc = upsert_standard_doc(
            target_model,
            target_version,
            standard_items,
            source_file=file_path
        )
        mock_history.append({
            "id": len(mock_history) + 1,
            "time": now_str(),
            "action": "同步标准文档",
            "document_name": f"{saved_doc['model']} / {saved_doc['version']}",
            "result": "成功"
        })
        return jsonify({
            "success": True,
            "model": saved_doc['model'],
            "version": saved_doc['version'],
            "data": saved_doc.get('items', []),
            "documents": list_standard_doc_summaries()
        })
    except json.JSONDecodeError as e:
        return jsonify({"success": False, "error": f"解析文件内容失败: {str(e)}"})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)})


def compare_v2():
    print("=== 开始处理文档比对请求（v2）===")
    try:
        data = request.get_json() or {}
        new_doc_path = data.get('new_doc_path')
        params = data.get('params', mock_params)

        if not new_doc_path:
            return jsonify({"success": False, "error": "缺少新需求文档路径"})
        if not os.path.exists(new_doc_path):
            return jsonify({"success": False, "error": "新需求文档不存在"})

        use_managed_standard = bool(data.get('use_managed_standard'))
        standard_doc_path = data.get('standard_doc_path')
        standard_content = None
        standard_reference = ''
        standard_items = []

        if use_managed_standard or not standard_doc_path:
            target_model = data.get('standard_model') or standard_library.get('active_model')
            target_version = data.get('standard_version') or standard_library.get('active_version')
            managed_doc = get_standard_doc_record(target_model, target_version)

            if not managed_doc or not managed_doc.get('items'):
                return jsonify({"success": False, "error": "当前标准版本没有可用于比对的内容"})

            set_active_standard_doc(managed_doc['model'], managed_doc['version'])
            standard_items = managed_doc.get('items', [])
            standard_content = json.dumps(standard_items, ensure_ascii=False)
            standard_reference = f"{managed_doc['model']} / {managed_doc['version']}"
        else:
            if not os.path.exists(standard_doc_path):
                return jsonify({"success": False, "error": "标准文档不存在"})
            standard_content = read_file(standard_doc_path)
            standard_reference = standard_doc_path
            standard_items = parse_json_list(standard_content)

        if not standard_content:
            return jsonify({"success": False, "error": "读取标准文档失败"})

        if os.path.splitext(new_doc_path)[1].lower() == '.docx':
            new_items = semantic_segment_word_items(
                extract_word_requirement_items(new_doc_path),
                params=params
            )
            new_content = json.dumps(new_items, ensure_ascii=False)
        else:
            new_content = read_file(new_doc_path)
            if not new_content:
                return jsonify({"success": False, "error": "读取新需求文档失败"})
            new_items = parse_json_list(new_content)

        if not new_content:
            return jsonify({"success": False, "error": "读取新需求文档失败"})

        comparison_result = call_qwen_model(standard_content, new_content, params)
        comparison_result = normalize_compare_result_rows(
            comparison_result,
            standard_items=standard_items,
            new_items=new_items
        )
        save_result(comparison_result, standard_reference, new_doc_path)
        annotated_doc = None
        if os.path.splitext(new_doc_path)[1].lower() == '.docx':
            try:
                annotated_doc = export_annotated_word(new_doc_path, comparison_result)
            except Exception as export_error:
                print(f"生成Word标注文档失败: {export_error}")

        mock_history.append({
            "id": len(mock_history) + 1,
            "time": now_str(),
            "action": "文档比对",
            "document_name": os.path.basename(new_doc_path),
            "result": "成功"
        })

        return jsonify({
            "success": True,
            "result": comparison_result,
            "standard_reference": standard_reference,
            "annotated_docx_filename": annotated_doc.get("filename") if annotated_doc else "",
            "annotated_docx_path": annotated_doc.get("filepath") if annotated_doc else "",
            "annotated_docx_download": annotated_doc.get("download_path") if annotated_doc else ""
        })
    except Exception as e:
        try:
            mock_history.append({
                "id": len(mock_history) + 1,
                "time": now_str(),
                "action": "文档比对",
                "document_name": os.path.basename((request.get_json() or {}).get('new_doc_path', '未知文档')),
                "result": "失败"
            })
        except Exception:
            pass
        return jsonify({"success": False, "error": str(e)})


@app.route('/api/generate-control-variant', methods=['POST'])
def generate_control_variant_api():
    try:
        data = request.get_json() or {}
        file_path = data.get('file_path')
        if not file_path:
            return jsonify({"success": False, "error": "缺少 file_path 参数"})

        variant_doc = generate_control_variant_word(file_path)
        return jsonify({
            "success": True,
            "filename": variant_doc.get("filename"),
            "filepath": variant_doc.get("filepath"),
            "download_path": variant_doc.get("download_path"),
            "summary": variant_doc.get("summary", {})
        })
    except Exception as e:
        return jsonify({"success": False, "error": str(e)})


app.view_functions['standard_doc'] = standard_doc_v2
app.view_functions['sync_standard_doc'] = sync_standard_doc_v2
app.view_functions['compare'] = compare_v2


@app.route('/')
@app.route('/')
def index():
    return send_file('static/index.html')

@app.route('/<path:path>')
def static_files(path):
    try:
        return send_file(f'static/{path}')
    except FileNotFoundError:
        return "File not found", 404

if __name__ == '__main__':
    print('Starting Flask application...')
    print('Debug mode: True')
    print('Current directory:', os.getcwd())
    print('Uploads directory exists:', os.path.exists(UPLOAD_FOLDER))
    print('Exports directory exists:', os.path.exists(EXPORT_FOLDER))
    try:
        print('Attempting to start server...')
        # 使用默认的host和port
        app.run(host='0.0.0.0', port=5000, debug=True)
    except Exception as e:
        print(f'Error starting application: {e}')
        import traceback
        traceback.print_exc()
