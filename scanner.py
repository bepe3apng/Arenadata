#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDN scanner tuned for the hackathon case.

Key differences from the baseline:
1. Multi-format extraction (pdf, images, html, docx, xlsx, csv, json, txt, rtf, doc, mp4)
2. PyMuPDF-first PDF parsing; OCR only when needed
3. Context-aware PDN detection:
   - phone/email are NOT PD on their own
   - generic company emails are ignored
   - repeated values are counted uniquely
4. Validation for cards, SNILS, INN
5. Batch processing with concurrent workers
6. CSV + JSON + Markdown reports

The script is intentionally defensive:
- optional dependencies are used when available
- broken files are logged, not fatal
- raw values are NOT stored in the report by default
"""
from __future__ import annotations

import argparse
import base64
import csv
import hashlib
import io
import json
import logging
import os
import re
import shutil
import subprocess
import sys
import traceback
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter, defaultdict
from concurrent.futures import ProcessPoolExecutor, as_completed
from dataclasses import dataclass, field, asdict
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

import pandas as pd

try:
    import fitz  # PyMuPDF
except Exception:  # pragma: no cover
    fitz = None

try:
    from PyPDF2 import PdfReader
except Exception:  # pragma: no cover
    PdfReader = None

try:
    from PIL import Image, ImageOps, ImageSequence
except Exception:  # pragma: no cover
    Image = None
    ImageOps = None
    ImageSequence = None

try:
    import pytesseract
except Exception:  # pragma: no cover
    pytesseract = None

try:
    from bs4 import BeautifulSoup
except Exception:  # pragma: no cover
    BeautifulSoup = None

try:
    from docx import Document
except Exception:  # pragma: no cover
    Document = None

try:
    import openpyxl
except Exception:  # pragma: no cover
    openpyxl = None

# =========================
# CONFIG / CONSTANTS
# =========================

SUPPORTED_EXTENSIONS = {
    ".pdf", ".jpg", ".jpeg", ".png", ".tif", ".tiff", ".gif",
    ".docx", ".xlsx", ".xls", ".csv", ".json",
    ".parquet", ".rtf", ".doc", ".txt", ".md", ".mp4",
}

TEXT_FILE_EXTENSIONS = {".txt", ".md", ""}
IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".gif"}
EXCEL_EXTENSIONS = {".xlsx", ".xls"}

# Generic local parts that usually belong to a company/department/role mailbox.
GENERIC_EMAIL_LOCALPARTS = {
    "info", "hello", "mail", "contact", "support", "sales", "admin", "office",
    "booking", "events", "event", "centr", "center", "reception", "hr", "jobs",
    "career", "careers", "pr", "press", "media", "marketing", "corp", "company",
    "inbox", "team", "noreply", "no-reply", "robot", "service", "help", "zakaz",
}

BUSINESS_CONTEXT_KEYWORDS = {
    "ооо", "пао", "зао", "ао", "компания", "отдел", "департамент", "support",
    "sales", "marketing", "press", "pr", "для связи", "подробной информацией",
    "свободности залов", "центр событий", "гардероб", "переговорная", "бизнес гостиная",
    "вся площадка", "стоимость", "цены", "аренда", "зал", "сайт", "website",
}

PERSON_CONTEXT_KEYWORDS = {
    "фио", "фамилия", "имя", "отчество", "контактное лицо", "сотрудник", "работник",
    "клиент", "пациент", "получатель", "заемщик", "владелец", "пользователь",
    "абонент", "проживает", "зарегистрирован", "дата рождения", "место рождения",
    "паспорт", "снилс", "инн", "водительское удостоверение", "requester",
    "customer_name", "customer_type", "контакт", "заявитель", "физическое лицо",
}

PERSON_FIELD_KEYWORDS = {
    "fio", "full_name", "fullname", "full name", "фио", "requester", "employee",
    "employee_name", "customer_name", "client_name", "recipient_name", "owner_name",
    "contact_name", "person_name", "заявитель", "получатель", "контактное лицо",
    "сотрудник", "работник", "клиент", "владелец",
}

CONTACT_FIELD_KEYWORDS = {
    "contact", "phone", "email", "e-mail", "телефон", "контакт",
    "контактный телефон", "мобильный телефон", "основной контакт",
    "запасной контакт", "контактный номер", "электронная почта",
}

ADDRESS_FIELD_KEYWORDS = {
    "address", "destination_address", "home_address", "registration_address",
    "residential_address", "postal_address", "адрес", "адрес доставки",
    "адрес выезда", "адрес регистрации", "адрес проживания",
}

PERSON_VALUE_HINTS = {"физическое лицо", "individual", "natural person"}

PERSON_INN_CONTEXT_KEYWORDS = {
    "фио", "фамилия", "имя", "отчество", "физическ", "самозанят", "паспорт", "снилс",
    "дата рождения", "место рождения", "адрес", "проживает", "зарегистрирован",
    "сотрудник", "работник", "клиент", "получатель",
}

CARD_CONTEXT_KEYWORDS = {
    "банковская карта", "номер карты", "card number", "cardholder", "visa",
    "mastercard", "master card", "cvv", "cvc", "срок действия", "valid thru", "expiry",
}

DOC_BINARY_CONTEXT_PATTERNS = [
    re.compile(r"(?i)\bрегистрац\w*"),
    re.compile(r"(?i)\bпаспорт\w*"),
    re.compile(r"(?i)\bснилс\b"),
    re.compile(r"(?i)\bинн\b"),
    re.compile(r"(?i)\bдата рождения\b"),
    re.compile(r"(?i)\bместо рождения\b"),
    re.compile(r"(?i)\bтелефон\w*"),
    re.compile(r"(?i)\bмобильн\w*"),
    re.compile(r"(?i)\b(?:email|e-mail)\b"),
    re.compile(r"(?i)\bпочт\w*"),
    re.compile(r"(?i)\bbank\b"),
    re.compile(r"(?i)\baccount\b"),
    re.compile(r"(?i)\bcard\b"),
    re.compile(r"(?i)\bкарта?\b"),
    re.compile(r"(?i)\bбик\b"),
    re.compile(r"(?i)\bсч[её]т\b"),
]

BIOMETRIC_PATTERNS = [
    re.compile(r"(?i)\bбиометр\w*"),
    re.compile(r"(?i)\bотпечат(?:ок|ки)\s+паль"),
    re.compile(r"(?i)\bрадужн\w*\s+оболочк"),
    re.compile(r"(?i)\biris\b"),
    re.compile(r"(?i)\bface\s*id\b"),
    re.compile(r"(?i)\bface\s*recognition\b"),
    re.compile(r"(?i)\bvoice\s*print\b"),
    re.compile(r"(?i)\bголосов\w*\s+образ"),
    re.compile(r"(?i)\bраспознаван\w+\s+лица\b"),
]

SPECIAL_PD_PATTERNS = [
    re.compile(r"(?i)\bсостояни[ея]\s+здоров"),
    re.compile(r"(?i)\bдиагноз\b"),
    re.compile(r"(?i)\bмедицинск\w+\s+(?:данн\w*|заключен\w*|карт\w*|справк\w*|анамнез\w*|диагноз\w*)"),
    re.compile(r"(?i)\bинвалидност\w*"),
    re.compile(r"(?i)\breligion\b"),
    re.compile(r"(?i)\breligious\s+(?:beliefs|views)\b"),
    re.compile(r"(?i)\bрелигиозн\w+\s+(?:убежден\w*|взгляд\w*|принадлежност\w*)"),
    re.compile(r"(?i)\bполитическ\w+\s+(?:убежден\w*|взгляд\w*|предпочтен\w*)"),
    re.compile(r"(?i)\bpolitical\s+(?:views|beliefs|opinions)\b"),
    re.compile(r"(?i)\bрасов\w+\s+принадлежност\w*"),
    re.compile(r"(?i)\bracial\s+origin\b"),
    re.compile(r"(?i)\bэтническ\w+\s+принадлежност\w*"),
    re.compile(r"(?i)\bethnic\s+origin\b"),
    re.compile(r"(?i)\bнациональн\w+\s+принадлежност\w*"),
    re.compile(r"(?i)\bnationality\b"),
]

SENSITIVE_SPEC_HINTS = {
    "специальные категории пдн", "биометрические данные", "обычные персональные данные",
    "государственные идентификаторы", "платежная информация", "решение должно выявлять",
    "классификация уровня защищенности", "требования 152-фз", "формат выходных данных",
}



ADDRESS_HINTS = {
    "адрес", "зарегистрирован", "проживает", "место жительства", "регистрация",
    "ул.", "улица", "проспект", "д.", "дом", "кв.", "квартира",
}

BIRTH_HINTS = {"дата рождения", "родился", "родилась", "место рождения"}

RECOMMENDATIONS = {
    "УЗ-1": "Нужна приоритетная ручная проверка, ограничение доступа и усиленные меры защиты.",
    "УЗ-2": "Нужны усиленные меры защиты и ручная валидация контекста для найденных идентификаторов/платежных данных.",
    "УЗ-3": "Нужна маркировка файла, контроль доступа и выборочная ручная проверка.",
    "УЗ-4": "Базовый уровень: файл стоит пометить как содержащий обычные ПДн и проверить права доступа.",
    "none": "ПДн не обнаружены или сигнал недостаточно надежен.",
}

COMMON_RUS_FIRST_NAMES = {
    # male
    "александр", "алексей", "андрей", "анатолий", "антон", "артем", "арсений", "борис",
    "вадим", "валентин", "валерий", "василий", "виктор", "виталий", "владимир", "владислав",
    "вячеслав", "геннадий", "георгий", "глеб", "даниил", "денис", "дмитрий", "евгений",
    "егор", "иван", "игорь", "илья", "кирилл", "константин", "леонид", "максим",
    "матвей", "михаил", "никита", "николай", "олег", "павел", "петр", "роман",
    "сергей", "станислав", "тимофей", "федор", "юрий", "ярослав",
    # female
    "александра", "алена", "анастасия", "анна", "валентина", "валерия", "вера", "вероника",
    "виктория", "галина", "дарья", "диана", "екатерина", "елена", "елизавета", "жанна",
    "зоя", "инна", "ирина", "карина", "кристина", "ксения", "лариса", "любовь",
    "людмила", "маргарита", "марина", "мария", "наталья", "нина", "оксана", "ольга",
    "полина", "светлана", "софия", "таисия", "татьяна", "ульяна", "юлия", "яна",
}

PATRONYMIC_ENDINGS = (
    "ович", "евич", "ич", "оглы", "улы", "кызы", "овна", "евна", "ична", "кызы"
)

# Regexes are intentionally permissive; validators / context filtering do the real work.
EMAIL_RE = re.compile(r"\b[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[A-Za-z]{2,}\b")
PHONE_RE = re.compile(r"(?<!\d)(?:\+7|8)[\s\-]?(?:\(?\d{3}\)?[\s\-]?)?\d{3}[\s\-]?\d{2}[\s\-]?\d{2}(?!\d)")
SNILS_RE = re.compile(r"(?<!\d)(\d{3}-?\d{3}-?\d{3}\s?\d{2})(?!\d)")
INN_RE = re.compile(r"(?<!\d)(\d{10}|\d{12})(?!\d)")
PASSPORT_RE = re.compile(r"(?<!\d)(\d{4}[\s\-]?\d{6})(?!\d)")
CARD_RE = re.compile(r"(?<!\d)(?:\d[\s\-]?){13,19}(?!\d)")
BIK_RE = re.compile(r"(?<!\d)(\d{9})(?!\d)")
BANK_ACCOUNT_RE = re.compile(r"(?<!\d)(\d{20})(?!\d)")
CVV_RE = re.compile(r"(?i)(?:cvv|cvc|cvv2|cvc2)\s*[:=]?\s*(\d{3,4})")
DOB_RE = re.compile(
    r"(?i)(?:дата рождения|родил(?:ся|ась)|dob|birth_date|date_of_birth)\s*[:=]?\s*([0-3]?\d[./-][01]?\d[./-](?:19|20)?\d{2})"
)
BIRTH_PLACE_RE = re.compile(r"(?i)(?:место рождения|birth place|place_of_birth|birth_place)\s*[:=]?\s*([^\n|;,]{3,120})")
ADDRESS_RE = re.compile(r"(?i)(?:адрес|место жительства|регистрация|address|registration_address|home_address|residential_address)\s*[:=]?\s*([^\n|;]{6,220})")
MRZ_RE = re.compile(r"\bP<[A-Z<]{10,}\n?[A-Z0-9<]{10,}\b")

# 2-3 tokens with capitalization; final filtering removes false positives.
FIO_CYR_RE = re.compile(r"\b([А-ЯЁ][а-яё-]{1,30}(?:\s+[А-ЯЁ][а-яё-]{1,30}){1,2})\b")
FIO_LAT_RE = re.compile(r"\b([A-Z][a-z-]{1,30}(?:\s+[A-Z][a-z-]{1,30}){1,2})\b")


# =========================
# DATA CLASSES
# =========================

@dataclass
class ScanConfig:
    root: str
    output_dir: str = "."
    workers: int = max(1, (os.cpu_count() or 4) // 2)
    max_struct_rows: int = 5000
    max_text_chars: int = 700_000
    pdf_ocr_min_text: int = 120
    pdf_ocr_dpi: int = 220
    pdf_ocr_max_pages: int = 5
    image_ocr_max_frames: int = 10
    ordinary_large_threshold: int = 20
    gov_large_threshold: int = 10
    enable_ocr: bool = True
    ocr_lang: str = "rus+eng"
    tesseract_cmd: Optional[str] = None
    include_unknown_ext: bool = False
    only_ext: Optional[List[str]] = None
    debug: bool = False


@dataclass
class ExtractionResult:
    text: str
    source: str
    file_format: str
    ocr_used: bool = False
    meta: Dict[str, Any] = field(default_factory=dict)
    error: Optional[str] = None


@dataclass
class DetectionResult:
    category_hits: Dict[str, List[str]] = field(default_factory=dict)
    category_counts: Dict[str, int] = field(default_factory=dict)
    categories: List[str] = field(default_factory=list)
    ordinary_count: int = 0
    government_id_count: int = 0
    payment_count: int = 0
    biometric_count: int = 0
    special_count: int = 0
    subject_count: int = 0
    uz: str = "none"
    debug: Dict[str, Any] = field(default_factory=dict)


@dataclass
class FileResult:
    path: str
    file_format: str
    extractor: str
    ocr_used: bool
    text_length: int
    categories: List[str]
    category_counts: Dict[str, int]
    ordinary_count: int
    government_id_count: int
    payment_count: int
    biometric_count: int
    special_count: int
    subject_count: int
    uz: str
    recommendation: str
    size_bytes: int = 0
    mtime_ts: float = 0.0
    error: Optional[str] = None
    debug: Optional[Dict[str, Any]] = None


# =========================
# UTILS
# =========================

def setup_tesseract(tesseract_cmd: Optional[str]) -> None:
    if pytesseract is None:
        return
    if tesseract_cmd:
        pytesseract.pytesseract.tesseract_cmd = tesseract_cmd
    else:
        env_cmd = os.environ.get("TESSERACT_CMD")
        if env_cmd:
            pytesseract.pytesseract.tesseract_cmd = env_cmd


def normalize_text(text: str) -> str:
    text = text or ""
    text = unicodedata.normalize("NFKC", text)
    text = text.replace("\x00", " ").replace("\r\n", "\n").replace("\r", "\n")
    text = text.replace("\ufeff", " ")
    text = text.replace("\u200b", " ")
    text = re.sub(r"[ \t\f\v]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def safe_read_text_file(path: str, max_chars: int = 700_000) -> str:
    for enc in ("utf-8", "cp1251", "utf-16", "latin-1"):
        try:
            with open(path, "r", encoding=enc, errors="ignore") as f:
                return f.read(max_chars)
        except Exception:
            continue
    return ""


def chunk_by_blank_lines(text: str, max_chunk_len: int = 800) -> List[str]:
    blocks = []
    for raw_block in re.split(r"\n\s*\n+", text):
        block = raw_block.strip()
        if not block:
            continue
        if len(block) <= max_chunk_len:
            blocks.append(block)
            continue
        lines = [ln.strip() for ln in block.splitlines() if ln.strip()]
        current: List[str] = []
        current_len = 0
        for line in lines:
            if current_len + len(line) + 1 > max_chunk_len and current:
                blocks.append("\n".join(current))
                current = [line]
                current_len = len(line)
            else:
                current.append(line)
                current_len += len(line) + 1
        if current:
            blocks.append("\n".join(current))
    return blocks or ([text] if text else [])


def normalize_field_key(key: str) -> str:
    return re.sub(r"\s+", " ", (key or "").strip().lower())


def field_key_matches(key: str, candidates: Iterable[str]) -> bool:
    key_norm = normalize_field_key(key)
    if key_norm in candidates:
        return True
    return any(candidate in key_norm for candidate in candidates)


def split_markdown_row(line: str) -> List[str]:
    stripped = (line or "").strip()
    if not stripped.startswith("|"):
        return []
    return [cell.strip() for cell in stripped.strip("|").split("|")]


def is_markdown_separator_row(cells: Sequence[str]) -> bool:
    meaningful = [cell for cell in cells if cell]
    if not meaningful:
        return False
    return all(bool(re.fullmatch(r":?-{3,}:?", cell)) for cell in meaningful)


def markdown_table_row_blocks(block: str) -> List[str]:
    lines = [ln.strip() for ln in block.splitlines() if ln.strip()]
    out: List[str] = []
    i = 0
    while i + 2 < len(lines):
        header = split_markdown_row(lines[i])
        separator = split_markdown_row(lines[i + 1])
        if not header or not separator or len(header) != len(separator) or not is_markdown_separator_row(separator):
            i += 1
            continue
        i += 2
        while i < len(lines):
            row = split_markdown_row(lines[i])
            if not row or len(row) != len(header):
                break
            pairs = []
            for key, value in zip(header, row):
                key_norm = normalize_field_key(key)
                value_norm = re.sub(r"\s+", " ", value).strip()
                if key_norm and value_norm:
                    pairs.append(f"{key_norm}: {value_norm}")
            if pairs:
                out.append("\n".join(pairs))
            i += 1
    return out


def normalize_spaces_digits(value: str) -> str:
    return re.sub(r"\D", "", value or "")


def mask_value(kind: str, value: str) -> str:
    value = value or ""
    if kind == "email":
        if "@" not in value:
            return value
        local, domain = value.split("@", 1)
        if len(local) <= 2:
            masked_local = local[0] + "*" * max(0, len(local) - 1)
        else:
            masked_local = local[:2] + "***"
        return f"{masked_local}@{domain}"
    if kind in {"phone", "snils", "inn", "passport", "card", "bank_account", "bik", "cvv"}:
        digits = normalize_spaces_digits(value)
        if len(digits) <= 4:
            return "*" * len(digits)
        return "*" * (len(digits) - 4) + digits[-4:]
    return value[:3] + "***" if len(value) > 6 else value


def safe_sha1(path: str, chunk_size: int = 1 << 20) -> str:
    h = hashlib.sha1()
    with open(path, "rb") as f:
        h.update(f.read(chunk_size))
    return h.hexdigest()


def is_name_like_token(token: str) -> bool:
    t = token.lower().strip("- ")
    if t in COMMON_RUS_FIRST_NAMES:
        return True
    if t.endswith(PATRONYMIC_ENDINGS):
        return True
    return False


def is_probable_fio(candidate: str, context: str = "") -> bool:
    tokens = [t for t in re.split(r"\s+", candidate.strip()) if t]
    if len(tokens) < 2 or len(tokens) > 3:
        return False
    if len(tokens) == 2:
        # Require a strong person hint nearby or one token to look like a first name.
        if any(is_name_like_token(tok) for tok in tokens):
            return True
        low_context = context.lower()
        if any(k in low_context for k in ("фио", "имя", "фамилия", "сотрудник", "контактное лицо")):
            return True
        return False
    # len(tokens) == 3
    return any(is_name_like_token(tok) for tok in tokens)


def email_is_generic(email: str) -> bool:
    email = email.lower()
    if "@" not in email:
        return True
    local = email.split("@", 1)[0]
    if local in GENERIC_EMAIL_LOCALPARTS:
        return True
    if local.replace("_", "").replace("-", "").isdigit():
        return True
    return False


def email_is_name_like(email: str) -> bool:
    email = email.lower()
    if "@" not in email:
        return False
    local = email.split("@", 1)[0]
    if local in GENERIC_EMAIL_LOCALPARTS:
        return False
    if re.fullmatch(r"[a-z]+[._-][a-z]+(?:[._-][a-z]+)?", local):
        return True
    # ivanovii or petrov.as style is still possible; no strong guarantee.
    return False


def luhn_check(number: str) -> bool:
    digits = [int(d) for d in number if d.isdigit()]
    if not 13 <= len(digits) <= 19:
        return False
    checksum = 0
    parity = len(digits) % 2
    for i, d in enumerate(digits):
        if i % 2 == parity:
            d *= 2
            if d > 9:
                d -= 9
        checksum += d
    return checksum % 10 == 0


def validate_snils(snils: str) -> bool:
    digits = normalize_spaces_digits(snils)
    if len(digits) != 11:
        return False
    number = digits[:9]
    checksum = int(digits[9:])
    total = sum(int(number[i]) * (9 - i) for i in range(9))
    if total < 100:
        expected = total
    elif total in (100, 101):
        expected = 0
    else:
        expected = total % 101
        if expected == 100:
            expected = 0
    return checksum == expected


def validate_inn(inn: str) -> bool:
    digits = [int(x) for x in normalize_spaces_digits(inn)]
    if len(digits) == 10:
        coef = [2, 4, 10, 3, 5, 9, 4, 6, 8]
        check = sum(c * d for c, d in zip(coef, digits[:9])) % 11 % 10
        return check == digits[9]
    if len(digits) == 12:
        coef11 = [7, 2, 4, 10, 3, 5, 9, 4, 6, 8]
        coef12 = [3, 7, 2, 4, 10, 3, 5, 9, 4, 6, 8]
        check11 = sum(c * d for c, d in zip(coef11, digits[:10])) % 11 % 10
        check12 = sum(c * d for c, d in zip(coef12, digits[:11])) % 11 % 10
        return check11 == digits[10] and check12 == digits[11]
    return False


def phone_to_e164_ru(phone: str) -> Optional[str]:
    digits = normalize_spaces_digits(phone)
    if len(digits) == 10:
        digits = "7" + digits
    if len(digits) != 11 or digits[0] not in {"7", "8"}:
        return None
    return "7" + digits[1:]


def extract_matches(pattern: re.Pattern[str], text: str) -> List[str]:
    out: List[str] = []
    for m in pattern.finditer(text):
        if m.groups():
            out.append(m.group(1))
        else:
            out.append(m.group(0))
    return out


def extract_structured_fields(block: str) -> Dict[str, List[str]]:
    fields: Dict[str, List[str]] = defaultdict(list)
    pattern = re.compile(
        r"(?im)(?:^|[|;\n])\s*([A-Za-zА-Яа-яЁё_][A-Za-zА-Яа-яЁё_\- ]{0,40}?)\s*[:=]\s*([^|;\n]{1,220})"
    )
    for key, value in pattern.findall(block):
        key_norm = re.sub(r"\s+", " ", key.strip().lower())
        value_norm = re.sub(r"\s+", " ", value.strip())
        if value_norm:
            fields[key_norm].append(value_norm)
    return fields


def block_structured_fields(block: str) -> Dict[str, List[str]]:
    fields: Dict[str, List[str]] = defaultdict(list)
    for candidate_block in [block, *markdown_table_row_blocks(block)]:
        for key, values in extract_structured_fields(candidate_block).items():
            fields[key].extend(values)
    return {k: v for k, v in fields.items() if v}


def detect_structured_fio(block: str) -> List[str]:
    fields = block_structured_fields(block)
    first_keys = {"first_name", "firstname", "given_name", "name", "имя"}
    last_keys = {"last_name", "lastname", "surname", "family_name", "фамилия"}
    middle_keys = {"middle_name", "middlename", "patronymic", "отчество"}

    first_values: List[str] = []
    last_values: List[str] = []
    middle_values: List[str] = []

    for key, values in fields.items():
        if key in first_keys:
            first_values.extend(values)
        if key in last_keys:
            last_values.extend(values)
        if key in middle_keys:
            middle_values.extend(values)

    result: List[str] = []
    if first_values and last_values:
        for first in first_values[:5]:
            for last in last_values[:5]:
                if middle_values:
                    for middle in middle_values[:5]:
                        result.append(f"{last} {first} {middle}".strip())
                else:
                    result.append(f"{last} {first}".strip())

    fio_keys = PERSON_FIELD_KEYWORDS
    for key, values in fields.items():
        if field_key_matches(key, fio_keys):
            result.extend(values[:10])

    seen = set()
    out: List[str] = []
    for value in result:
        value = re.sub(r"\s+", " ", value).strip()
        if not value:
            continue
        low = value.lower()
        tokens = [t for t in value.split() if t]
        structured_ok = len(tokens) >= 2 and len(tokens) <= 3
        if low not in seen and (structured_ok or is_probable_fio(value, block)):
            seen.add(low)
            out.append(value)
    return out


def is_probable_address(value: str) -> bool:
    low = value.lower()
    if re.search(r"\d", value):
        return True
    return any(h in low for h in ADDRESS_HINTS)


def looks_like_requirements_block(block: str) -> bool:
    low = block.lower()
    return any(hint in low for hint in SENSITIVE_SPEC_HINTS)


def detect_structured_birth_and_address(block: str) -> Dict[str, List[str]]:
    fields = block_structured_fields(block)
    birth_date_keys = {"birth_date", "date_of_birth", "dob", "дата рождения"}
    birth_place_keys = {"birth_place", "place_of_birth", "место рождения"}
    address_keys = ADDRESS_FIELD_KEYWORDS | {"место жительства", "регистрация"}

    out = {"birth_date": [], "birth_place": [], "address": []}
    for key, values in fields.items():
        if field_key_matches(key, birth_date_keys):
            for val in values:
                if re.search(r"\b[0-3]?\d[./-][01]?\d[./-](?:19|20)?\d{2}\b", val):
                    out["birth_date"].append(val)
        if field_key_matches(key, birth_place_keys):
            for val in values:
                cleaned = val.strip(" .,")
                if cleaned:
                    out["birth_place"].append(cleaned)
        if field_key_matches(key, address_keys):
            for val in values:
                cleaned = val.strip(" .,")
                if cleaned and is_probable_address(cleaned):
                    out["address"].append(cleaned)

    return {k: sorted(set(v)) for k, v in out.items() if v}


# =========================
# TEXT EXTRACTION
# =========================

def extract_pdf_text_pymupdf(path: str) -> Tuple[str, Dict[str, Any]]:
    if fitz is None:
        return "", {"pages": None}
    text_parts: List[str] = []
    meta: Dict[str, Any] = {"pages": 0}
    doc = fitz.open(path)
    try:
        meta["pages"] = doc.page_count
        for page in doc:
            try:
                text_parts.append(page.get_text("text"))
            except Exception:
                continue
    finally:
        doc.close()
    return "\n".join(text_parts), meta


def extract_pdf_text_windows_ocr(path: str, max_pages: int = 5) -> Tuple[str, Dict[str, Any]]:
    if os.name != "nt":
        return "", {"backend": "windows_ocr", "available": False}
    shell = shutil.which("powershell") or shutil.which("pwsh")
    if not shell:
        return "", {"backend": "windows_ocr", "available": False}

    ps_path = str(Path(path).resolve()).replace("'", "''")
    script = f"""
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
[void][Windows.Storage.StorageFile,Windows.Storage,ContentType=WindowsRuntime]
[void][Windows.Data.Pdf.PdfDocument,Windows.Data.Pdf,ContentType=WindowsRuntime]
[void][Windows.Storage.Streams.InMemoryRandomAccessStream,Windows.Storage.Streams,ContentType=WindowsRuntime]
[void][Windows.Graphics.Imaging.BitmapDecoder,Windows.Graphics.Imaging,ContentType=WindowsRuntime]
[void][Windows.Graphics.Imaging.SoftwareBitmap,Windows.Graphics.Imaging,ContentType=WindowsRuntime]
[void][Windows.Media.Ocr.OcrEngine,Windows.Media.Ocr,ContentType=WindowsRuntime]
function AwaitOp($op,[Type]$ResultType) {{
  $method = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {{ $_.Name -eq 'AsTask' -and $_.IsGenericMethodDefinition -and $_.GetParameters().Count -eq 1 }} | Select-Object -First 1)
  $task = $method.MakeGenericMethod($ResultType).Invoke($null, @($op))
  $task.Wait(-1) | Out-Null
  $task.Result
}}
function AwaitAction($action) {{
  $method = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {{ $_.Name -eq 'AsTask' -and -not $_.IsGenericMethodDefinition -and $_.GetParameters().Count -eq 1 }} | Select-Object -First 1)
  $task = $method.Invoke($null, @($action))
  $task.Wait(-1) | Out-Null
}}
$file = AwaitOp ([Windows.Storage.StorageFile]::GetFileFromPathAsync('{ps_path}')) ([Windows.Storage.StorageFile])
$pdf = AwaitOp ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
$ocr = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
$parts = New-Object System.Collections.Generic.List[string]
$limit = [Math]::Min($pdf.PageCount, {max(1, int(max_pages))})
for ($pageIndex = 0; $pageIndex -lt $limit; $pageIndex++) {{
  $page = $pdf.GetPage($pageIndex)
  try {{
    $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
    AwaitAction ($page.RenderToStreamAsync($stream))
    $stream.Seek(0) | Out-Null
    $decoder = AwaitOp ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bitmap = AwaitOp ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $result = AwaitOp ($ocr.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
    if ($result.Text) {{
      $parts.Add($result.Text)
    }}
  }} finally {{
    if ($page -and ($page -is [System.IDisposable])) {{
      $page.Dispose()
    }}
  }}
}}
$parts -join "`n`n"
""".strip()
    encoded_script = base64.b64encode(script.encode("utf-16le")).decode("ascii")

    try:
        completed = subprocess.run(
            [shell, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-EncodedCommand", encoded_script],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
            timeout=120,
        )
    except Exception as e:
        return "", {"backend": "windows_ocr", "error": str(e)}

    stdout = normalize_text(completed.stdout)
    meta: Dict[str, Any] = {
        "backend": "windows_ocr",
        "returncode": completed.returncode,
        "pages_requested": max(1, int(max_pages)),
    }
    stderr = normalize_text(completed.stderr)
    if stderr:
        meta["stderr"] = stderr[:500]
    return stdout, meta


def render_pdf_pages_with_fitz(path: str, dpi: int = 220, max_pages: Optional[int] = None) -> List[Any]:
    if fitz is None or Image is None:
        return []
    doc = fitz.open(path)
    try:
        pages = doc.page_count
        limit = min(pages, max_pages) if max_pages else pages
        out_images = []
        matrix = fitz.Matrix(dpi / 72.0, dpi / 72.0)
        for page_num in range(limit):
            page = doc.load_page(page_num)
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            img = Image.open(io.BytesIO(pix.tobytes("png")))
            out_images.append(img)
        return out_images
    finally:
        doc.close()


def preprocess_image_for_ocr(img: Any) -> Any:
    if ImageOps is None:
        return img
    # light preprocessing improves OCR on scans and screenshots.
    img = ImageOps.exif_transpose(img)
    img = img.convert("L")
    img = ImageOps.autocontrast(img)
    return img


def ocr_image(img: Any, lang: str) -> str:
    if pytesseract is None:
        return ""
    try:
        img = preprocess_image_for_ocr(img)
        return pytesseract.image_to_string(img, lang=lang, config="--psm 6")
    except Exception:
        return ""


def extract_pdf_text(path: str, cfg: ScanConfig) -> ExtractionResult:
    # First try digital text.
    text, meta = extract_pdf_text_pymupdf(path)
    text = normalize_text(text)

    # fallback to PyPDF2 if PyMuPDF failed
    if len(text) < cfg.pdf_ocr_min_text and PdfReader is not None:
        try:
            reader = PdfReader(path)
            alt = []
            for page in reader.pages:
                alt.append(page.extract_text() or "")
            alt_text = normalize_text("\n".join(alt))
            if len(alt_text) > len(text):
                text = alt_text
                meta.setdefault("reader", "PyPDF2")
        except Exception:
            pass

    ocr_used = False
    source = "pdf_text"

    if cfg.enable_ocr and len(text) < cfg.pdf_ocr_min_text:
        pages_for_ocr = cfg.pdf_ocr_max_pages
        images = render_pdf_pages_with_fitz(path, dpi=cfg.pdf_ocr_dpi, max_pages=pages_for_ocr)
        if images:
            ocr_parts = [ocr_image(img, cfg.ocr_lang) for img in images]
            ocr_text = normalize_text("\n".join(ocr_parts))
            if len(ocr_text) > len(text):
                text = ocr_text
                source = "pdf_ocr"
                ocr_used = True
                meta["ocr_pages"] = len(images)
        elif os.name == "nt":
            ocr_text, ocr_meta = extract_pdf_text_windows_ocr(path, max_pages=pages_for_ocr)
            if len(ocr_text) > len(text):
                text = ocr_text
                source = "pdf_ocr_windows"
                ocr_used = True
                meta.update(ocr_meta)

    return ExtractionResult(text=text[:cfg.max_text_chars], source=source, file_format="pdf", ocr_used=ocr_used, meta=meta)


def extract_text_from_image(path: str, cfg: ScanConfig) -> ExtractionResult:
    if Image is None:
        return ExtractionResult(text="", source="image_no_pil", file_format=Path(path).suffix.lower().lstrip("."), error="Pillow not installed")
    try:
        img = Image.open(path)
        parts = []
        if getattr(img, "is_animated", False) and ImageSequence is not None:
            for i, frame in enumerate(ImageSequence.Iterator(img)):
                if i >= cfg.image_ocr_max_frames:
                    break
                parts.append(ocr_image(frame, cfg.ocr_lang))
        else:
            parts.append(ocr_image(img, cfg.ocr_lang))
        text = normalize_text("\n".join(parts))
        return ExtractionResult(text=text[:cfg.max_text_chars], source="image_ocr", file_format=Path(path).suffix.lower().lstrip("."), ocr_used=True)
    except Exception as e:
        return ExtractionResult(text="", source="image_ocr", file_format=Path(path).suffix.lower().lstrip("."), error=str(e))


def extract_text_from_html(path: str, cfg: ScanConfig) -> ExtractionResult:
    raw = safe_read_text_file(path, cfg.max_text_chars * 2)
    if not raw:
        return ExtractionResult(text="", source="html", file_format="html")
    if BeautifulSoup is None:
        return ExtractionResult(text=normalize_text(raw)[:cfg.max_text_chars], source="html_raw", file_format="html")
    soup = BeautifulSoup(raw, "html.parser")
    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()
    text = soup.get_text("\n")
    return ExtractionResult(text=normalize_text(text)[:cfg.max_text_chars], source="html_bs4", file_format="html")


def df_to_text(df: pd.DataFrame, max_rows: int) -> str:
    if df.empty:
        return ""
    text_rows = []
    cols = [str(c) for c in df.columns]
    for _, row in df.head(max_rows).fillna("").astype(str).iterrows():
        parts = []
        for c in cols:
            v = row.get(c, "")
            if v and v != "nan":
                parts.append(f"{c}: {v}")
        if parts:
            text_rows.append(" | ".join(parts))
    return "\n".join(text_rows)


def read_csv_safely(path: str, max_rows: int) -> pd.DataFrame:
    errors = []
    for enc in ("utf-8", "cp1251", "utf-16", "latin-1"):
        try:
            return pd.read_csv(path, dtype=str, nrows=max_rows, encoding=enc, low_memory=False, on_bad_lines="skip")
        except Exception as e:
            errors.append((enc, str(e)))
    raise RuntimeError(f"CSV read failed: {errors[:2]}")


def extract_text_from_csv(path: str, cfg: ScanConfig) -> ExtractionResult:
    try:
        df = read_csv_safely(path, cfg.max_struct_rows)
        text = df_to_text(df, cfg.max_struct_rows)
        return ExtractionResult(text=normalize_text(text)[:cfg.max_text_chars], source="csv_pandas", file_format="csv", meta={"rows": min(len(df), cfg.max_struct_rows), "columns": list(map(str, df.columns))})
    except Exception as e:
        return ExtractionResult(text="", source="csv_pandas", file_format="csv", error=str(e))


def flatten_json(obj: Any, prefix: str = "", out: Optional[List[str]] = None) -> List[str]:
    if out is None:
        out = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            flatten_json(v, f"{prefix}.{k}" if prefix else str(k), out)
    elif isinstance(obj, list):
        for i, v in enumerate(obj[:1000]):
            flatten_json(v, f"{prefix}[{i}]", out)
    else:
        out.append(f"{prefix}: {obj}")
    return out


def extract_text_from_json(path: str, cfg: ScanConfig) -> ExtractionResult:
    try:
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            obj = json.load(f)
        text = "\n".join(flatten_json(obj)[:cfg.max_struct_rows])
        return ExtractionResult(text=normalize_text(text)[:cfg.max_text_chars], source="json", file_format="json")
    except Exception:
        # fallback: NDJSON / broken JSON / massive file
        raw = safe_read_text_file(path, cfg.max_text_chars)
        return ExtractionResult(text=normalize_text(raw), source="json_raw", file_format="json")


def extract_text_from_parquet(path: str, cfg: ScanConfig) -> ExtractionResult:
    try:
        df = pd.read_parquet(path).head(cfg.max_struct_rows).astype(str)
        text = df_to_text(df, cfg.max_struct_rows)
        return ExtractionResult(text=normalize_text(text)[:cfg.max_text_chars], source="parquet_pandas", file_format="parquet")
    except Exception as e:
        return ExtractionResult(text="", source="parquet_pandas", file_format="parquet", error=str(e))


def extract_docx_xml_text(path: str, cfg: ScanConfig) -> Tuple[str, Optional[str]]:
    preferred_parts = {
        "word/document.xml",
        "word/footnotes.xml",
        "word/endnotes.xml",
        "word/comments.xml",
    }
    try:
        with zipfile.ZipFile(path) as zf:
            xml_parts = [name for name in zf.namelist() if name.startswith("word/") and name.endswith(".xml")]
            xml_parts.sort(key=lambda name: (name not in preferred_parts and not name.startswith("word/header"), name))
            collected: List[str] = []
            for part_name in xml_parts[:20]:
                try:
                    root = ET.fromstring(zf.read(part_name))
                except Exception:
                    continue
                fragments: List[str] = []
                for elem in root.iter():
                    tag = elem.tag.rsplit("}", 1)[-1]
                    if tag in {"t", "instrText"} and elem.text:
                        fragments.append(elem.text)
                    elif tag in {"tab"}:
                        fragments.append("\t")
                    elif tag in {"br", "cr", "p", "tr"}:
                        fragments.append("\n")
                    elif tag == "tc":
                        fragments.append(" | ")
                text = normalize_text("".join(fragments))
                if text:
                    collected.append(text)
            return normalize_text("\n".join(collected))[:cfg.max_text_chars], None
    except Exception as e:
        return "", str(e)


def extract_text_from_docx(path: str, cfg: ScanConfig) -> ExtractionResult:
    if Document is not None:
        try:
            doc = Document(path)
            parts = []
            for p in doc.paragraphs:
                txt = p.text.strip()
                if txt:
                    parts.append(txt)
            for table in doc.tables:
                for row in table.rows:
                    cells = [c.text.strip() for c in row.cells if c.text.strip()]
                    if cells:
                        parts.append(" | ".join(cells))
            text = normalize_text("\n".join(parts))
            return ExtractionResult(text=text[:cfg.max_text_chars], source="docx", file_format="docx")
        except Exception:
            pass

    fallback_text, fallback_error = extract_docx_xml_text(path, cfg)
    if fallback_text:
        return ExtractionResult(text=fallback_text, source="docx_zipxml", file_format="docx")

    error = fallback_error or "python-docx not installed"
    return ExtractionResult(text="", source="docx", file_format="docx", error=error)


def extract_text_from_excel(path: str, cfg: ScanConfig) -> ExtractionResult:
    try:
        xls = pd.ExcelFile(path)
        parts = []
        for sheet in xls.sheet_names[:5]:
            try:
                df = pd.read_excel(xls, sheet_name=sheet, dtype=str, nrows=cfg.max_struct_rows)
                if not df.empty:
                    parts.append(f"[sheet={sheet}]")
                    parts.append(df_to_text(df, cfg.max_struct_rows))
            except Exception:
                continue
        text = normalize_text("\n".join(parts))
        return ExtractionResult(text=text[:cfg.max_text_chars], source="excel", file_format=Path(path).suffix.lower().lstrip("."))
    except Exception as e:
        return ExtractionResult(text="", source="excel", file_format=Path(path).suffix.lower().lstrip("."), error=str(e))


def strip_rtf_naively(raw: str) -> str:
    # Lightweight fallback without external packages.
    raw = re.sub(r"\\'[0-9a-fA-F]{2}", " ", raw)
    raw = re.sub(r"\\[a-zA-Z]+-?\d* ?", " ", raw)
    raw = raw.replace("{", " ").replace("}", " ")
    return normalize_text(raw)


def extract_text_from_rtf(path: str, cfg: ScanConfig) -> ExtractionResult:
    raw = safe_read_text_file(path, cfg.max_text_chars * 2)
    return ExtractionResult(text=strip_rtf_naively(raw)[:cfg.max_text_chars], source="rtf_naive", file_format="rtf")


def run_command_capture(cmd: Sequence[str], timeout: int = 60) -> str:
    result = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=timeout, check=False)
    if result.returncode == 0:
        return result.stdout.decode("utf-8", errors="ignore")
    return ""


def extract_doc_binary_strings(raw: bytes, max_chars: int) -> str:
    patterns = [
        re.compile(rb"(?:[\x20-\x7E]\x00){8,}"),
        re.compile(rb"(?:[\x10-\xFF][\x00-\x05]){8,}"),
    ]
    seen = set()
    parts: List[str] = []
    for pattern in patterns:
        for match in pattern.finditer(raw):
            try:
                text = match.group(0).decode("utf-16le", errors="ignore")
            except Exception:
                continue
            text = normalize_text(text)
            if len(text) < 8:
                continue
            key = text.lower()
            if key in seen:
                continue
            seen.add(key)
            parts.append(text)
            if sum(len(p) for p in parts) >= max_chars:
                break
        if sum(len(p) for p in parts) >= max_chars:
            break
    if not parts:
        return ""

    filtered: List[str] = []
    seen_filtered = set()
    for idx, line in enumerate(parts):
        if not any(pattern.search(line) for pattern in DOC_BINARY_CONTEXT_PATTERNS):
            continue
        for neighbor_idx in range(max(0, idx - 1), min(len(parts), idx + 2)):
            candidate = parts[neighbor_idx]
            key = candidate.lower()
            if key in seen_filtered:
                continue
            seen_filtered.add(key)
            filtered.append(candidate)
            if sum(len(p) for p in filtered) >= max_chars:
                break
        if sum(len(p) for p in filtered) >= max_chars:
            break

    return normalize_text("\n".join(filtered))[:max_chars]


def extract_text_from_doc(path: str, cfg: ScanConfig) -> ExtractionResult:
    # Prefer dedicated converters when available.
    for tool in ("antiword", "catdoc"):
        exe = shutil.which(tool)
        if exe:
            out = run_command_capture([exe, path], timeout=120)
            return ExtractionResult(text=normalize_text(out)[:cfg.max_text_chars], source=tool, file_format="doc")
    zip_fallback_error: Optional[str] = None
    if zipfile.is_zipfile(path):
        fallback_text, fallback_error = extract_docx_xml_text(path, cfg)
        if fallback_text:
            return ExtractionResult(text=fallback_text, source="doc_zipxml", file_format="doc")
        zip_fallback_error = fallback_error
    try:
        raw = Path(path).read_bytes()
        text = extract_doc_binary_strings(raw, cfg.max_text_chars)
        if text:
            return ExtractionResult(text=text, source="doc_binary_strings", file_format="doc")
    except Exception as e:
        return ExtractionResult(text="", source="doc", file_format="doc", error=str(e))
    return ExtractionResult(text="", source="doc", file_format="doc", error=zip_fallback_error or "No antiword/catdoc found")


def extract_text_from_mp4(path: str, cfg: ScanConfig) -> ExtractionResult:
    ffmpeg = shutil.which("ffmpeg")
    if not ffmpeg or Image is None:
        return ExtractionResult(text="", source="mp4", file_format="mp4", error="ffmpeg or Pillow not available")
    # Sample a few frames for OCR. This is optional and intentionally lightweight.
    tmp_dir = Path(cfg.output_dir) / "_tmp_frames"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    pattern = str(tmp_dir / (Path(path).stem + "_%03d.jpg"))
    cmd = [ffmpeg, "-y", "-i", path, "-vf", "fps=1/5", "-frames:v", str(cfg.image_ocr_max_frames), pattern]
    subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=False)
    parts = []
    for frame in sorted(tmp_dir.glob(Path(path).stem + "_*.jpg"))[:cfg.image_ocr_max_frames]:
        try:
            img = Image.open(frame)
            parts.append(ocr_image(img, cfg.ocr_lang))
        except Exception:
            continue
        finally:
            try:
                frame.unlink(missing_ok=True)
            except Exception:
                pass
    text = normalize_text("\n".join(parts))
    return ExtractionResult(text=text[:cfg.max_text_chars], source="mp4_frames_ocr", file_format="mp4", ocr_used=bool(parts))


def extract_text(path: str, cfg: ScanConfig) -> ExtractionResult:
    ext = Path(path).suffix.lower()
    if ext == ".pdf":
        return extract_pdf_text(path, cfg)
    if ext in IMAGE_EXTENSIONS:
        return extract_text_from_image(path, cfg)
    if ext in TEXT_FILE_EXTENSIONS:
        return ExtractionResult(text=normalize_text(safe_read_text_file(path, cfg.max_text_chars)), source="text", file_format=ext.lstrip(".") or "no_ext")
    if ext == ".csv":
        return extract_text_from_csv(path, cfg)
    if ext == ".json":
        return extract_text_from_json(path, cfg)
    if ext == ".parquet":
        return extract_text_from_parquet(path, cfg)
    if ext == ".docx":
        return extract_text_from_docx(path, cfg)
    if ext in EXCEL_EXTENSIONS:
        return extract_text_from_excel(path, cfg)
    if ext == ".rtf":
        return extract_text_from_rtf(path, cfg)
    if ext == ".doc":
        return extract_text_from_doc(path, cfg)
    if ext == ".mp4":
        return extract_text_from_mp4(path, cfg)
    if cfg.include_unknown_ext:
        return ExtractionResult(text=normalize_text(safe_read_text_file(path, cfg.max_text_chars)), source="unknown_as_text", file_format=ext.lstrip(".") or "no_ext")
    return ExtractionResult(text="", source="unsupported", file_format=ext.lstrip(".") or "no_ext", error=f"Unsupported extension: {ext or '[no extension]'}")


# =========================
# PDN DETECTION
# =========================

def detect_fio_candidates(block: str) -> List[str]:
    hits: List[str] = detect_structured_fio(block)
    for pattern in (FIO_CYR_RE, FIO_LAT_RE):
        for candidate in extract_matches(pattern, block):
            candidate = re.sub(r"\s+", " ", candidate).strip()
            if is_probable_fio(candidate, block):
                hits.append(candidate)
    seen = set()
    out = []
    for item in hits:
        key = item.lower()
        if key not in seen:
            seen.add(key)
            out.append(item)
    return out

def detect_emails(block: str) -> Dict[str, List[str]]:
    personal = []
    generic = []
    for email in extract_matches(EMAIL_RE, block):
        if email_is_generic(email):
            generic.append(email.lower())
        else:
            personal.append(email.lower())
    return {"email_personal": sorted(set(personal)), "email_generic": sorted(set(generic))}


def detect_phones(block: str) -> List[str]:
    out = []
    for phone in extract_matches(PHONE_RE, block):
        normalized = phone_to_e164_ru(phone)
        if normalized:
            out.append(normalized)
    return sorted(set(out))


def detect_snils(block: str) -> List[str]:
    values = []
    for raw in extract_matches(SNILS_RE, block):
        norm = normalize_spaces_digits(raw)
        if validate_snils(norm):
            values.append(norm)
    return sorted(set(values))


def detect_inn(block: str) -> List[str]:
    values = []
    low = block.lower()
    for raw in extract_matches(INN_RE, block):
        norm = normalize_spaces_digits(raw)
        if not validate_inn(norm):
            continue
        if len(norm) == 12:
            values.append(norm)
            continue
        if len(norm) == 10 and any(keyword in low for keyword in PERSON_INN_CONTEXT_KEYWORDS):
            values.append(norm)
    return sorted(set(values))


def detect_passports(block: str) -> List[str]:
    low = block.lower()
    if "паспорт" not in low and "серия" not in low and "номер" not in low:
        return []
    values = []
    for raw in extract_matches(PASSPORT_RE, block):
        norm = normalize_spaces_digits(raw)
        if len(norm) == 10:
            values.append(norm)
    return sorted(set(values))


def looks_like_card_grouping(raw: str) -> bool:
    raw = raw.strip()
    if re.fullmatch(r"(?:\d{4}[\s\-]){3}\d{4}(?:[\s\-]\d{1,3})?", raw):
        return True
    if re.fullmatch(r"\d{4}[\s\-]\d{6}[\s\-]\d{5}", raw):
        return True
    return False


def looks_like_uuid_fragment(block: str, start: int, end: int) -> bool:
    prev_char = block[start - 1] if start > 0 else ""
    next_char = block[end] if end < len(block) else ""
    if re.fullmatch(r"[0-9A-Fa-f]", prev_char or ""):
        return True
    if re.fullmatch(r"[0-9A-Fa-f]", next_char or ""):
        return True
    window = block[max(0, start - 24):min(len(block), end + 24)].lower()
    if "idclient" in window:
        return True
    if re.search(r"[0-9a-f]{4,}-[0-9a-f-]{8,}", window):
        return True
    return False


def detect_cards(block: str) -> List[str]:
    low = block.lower()
    card_context = any(keyword in low for keyword in CARD_CONTEXT_KEYWORDS)
    values = []
    for match in CARD_RE.finditer(block):
        raw = match.group(0)
        norm = normalize_spaces_digits(raw)
        if not luhn_check(norm):
            continue
        grouped_like_card = looks_like_card_grouping(raw)
        if not card_context and not grouped_like_card:
            continue
        if not card_context and looks_like_uuid_fragment(block, *match.span()):
            continue
        values.append(norm)
    return sorted(set(values))


def detect_banks(block: str) -> Dict[str, List[str]]:
    low = block.lower()
    bank_accounts = []
    if any(k in low for k in ("расчетный счет", "р/с", "счет", "account")):
        for raw in extract_matches(BANK_ACCOUNT_RE, block):
            bank_accounts.append(normalize_spaces_digits(raw))
    biks = []
    if "бик" in low:
        for raw in extract_matches(BIK_RE, block):
            biks.append(normalize_spaces_digits(raw))
    cvvs = []
    for raw in extract_matches(CVV_RE, block):
        cvvs.append(normalize_spaces_digits(raw))
    return {
        "bank_account": sorted(set(bank_accounts)),
        "bik": sorted(set(biks)),
        "cvv": sorted(set(cvvs)),
    }


def detect_birth_and_address(block: str) -> Dict[str, List[str]]:
    structured = detect_structured_birth_and_address(block)

    birth_dates = sorted(set(extract_matches(DOB_RE, block)))
    birth_places = []
    for x in extract_matches(BIRTH_PLACE_RE, block):
        val = x.strip(" .,")
        if not val:
            continue
        low = val.lower()
        if any(bad in low for bad in ("дата", "место рождения", "адрес", "телефон", "email")):
            continue
        birth_places.append(val)

    addresses = []
    for x in extract_matches(ADDRESS_RE, block):
        val = x.strip(" .,")
        if not val:
            continue
        low = val.lower()
        if not is_probable_address(val):
            continue
        if any(bad in low for bad in ("проживания/регистрации", "обычные персональные данные")):
            continue
        addresses.append(val)

    result = {
        "birth_date": sorted(set(birth_dates) | set(structured.get("birth_date", []))),
        "birth_place": sorted(set(birth_places) | set(structured.get("birth_place", []))),
        "address": sorted(set(addresses) | set(structured.get("address", []))),
    }
    return {k: v for k, v in result.items() if v}

def detect_special_keywords(block: str) -> Dict[str, List[str]]:
    if looks_like_requirements_block(block):
        return {}

    biometric = []
    for pattern in BIOMETRIC_PATTERNS:
        for match in pattern.finditer(block):
            biometric.append(match.group(0).strip())

    special = []
    for pattern in SPECIAL_PD_PATTERNS:
        for match in pattern.finditer(block):
            special.append(match.group(0).strip())

    result = {}
    if biometric:
        result["biometric"] = sorted(set(biometric))
    if special:
        result["special_category"] = sorted(set(special))
    return result

def detect_driver_license(block: str) -> List[str]:
    low = block.lower()
    if "водитель" not in low and "удостоверение" not in low:
        return []
    # Simplified; the point is not to overfit obscure formats.
    out = []
    for m in re.finditer(r"(?<!\d)(\d{2}\s?\d{2}\s?\d{6}|\d{10})(?!\d)", block):
        out.append(normalize_spaces_digits(m.group(1)))
    return sorted(set(out))


def detect_mrz(block: str) -> List[str]:
    return sorted(set(extract_matches(MRZ_RE, block)))


def gather_block_hits(block: str) -> Dict[str, List[str]]:
    hits: Dict[str, List[str]] = defaultdict(list)
    hits["fio"] = detect_fio_candidates(block)
    hits["phone"] = detect_phones(block)
    hits.update(detect_emails(block))
    hits["snils"] = detect_snils(block)
    hits["inn"] = detect_inn(block)
    hits["passport"] = detect_passports(block)
    hits["card"] = detect_cards(block)
    hits.update(detect_banks(block))
    hits.update(detect_birth_and_address(block))
    hits.update(detect_special_keywords(block))
    hits["driver_license"] = detect_driver_license(block)
    hits["mrz"] = detect_mrz(block)
    return {k: v for k, v in hits.items() if v}


def block_has_business_context(block: str) -> bool:
    low = block.lower()
    return any(k in low for k in BUSINESS_CONTEXT_KEYWORDS)


def block_has_person_context(block: str) -> bool:
    low = block.lower()
    if any(k in low for k in PERSON_CONTEXT_KEYWORDS):
        return True
    fields = block_structured_fields(block)
    for key, values in fields.items():
        if field_key_matches(key, PERSON_FIELD_KEYWORDS | CONTACT_FIELD_KEYWORDS | ADDRESS_FIELD_KEYWORDS):
            return True
        if field_key_matches(key, {"customer_type", "subject_type", "тип клиента", "тип покупателя"}):
            if any(any(hint in value.lower() for hint in PERSON_VALUE_HINTS) for value in values):
                return True
    return False


def has_name_field_anchor(block: str) -> bool:
    low = block.lower()
    ru_pair = re.search(r"(?:имя|фио)\s*:\s*\S+", low) and re.search(r"(?:фамилия)\s*:\s*\S+", low)
    en_pair = re.search(r"(?:first_name|name)\s*:\s*\S+", low) and re.search(r"(?:last_name|surname)\s*:\s*\S+", low)
    return bool(ru_pair or en_pair)


def has_explicit_fio_field(block: str) -> bool:
    low = block.lower()
    return bool(re.search(r"(?:\bфио\b|\bfull_name\b|\bfullname\b|\bfull name\b)\s*[:=]\s*\S+", low))


def has_explicit_person_field(block: str) -> bool:
    fields = block_structured_fields(block)
    return any(field_key_matches(key, PERSON_FIELD_KEYWORDS) for key in fields)


def should_accept_fio(block: str, hits: Dict[str, List[str]]) -> bool:
    fio_hits = hits.get("fio", [])
    if not fio_hits:
        return False
    if has_name_field_anchor(block) or has_explicit_fio_field(block) or has_explicit_person_field(block):
        return True
    if block_has_person_context(block) and not block_has_business_context(block):
        return True
    if any(hits.get(k) for k in ("passport", "snils", "inn", "driver_license", "mrz", "birth_date", "birth_place", "address", "phone", "email_personal")):
        return True
    return False


def has_person_anchor(hits: Dict[str, List[str]], block: str, accept_fio: bool = False) -> bool:
    return bool(
        (accept_fio and hits.get("fio"))
        or hits.get("passport")
        or hits.get("snils")
        or hits.get("inn")
        or hits.get("driver_license")
        or hits.get("mrz")
        or has_name_field_anchor(block)
        or has_explicit_fio_field(block)
    )


def should_accept_contacts(block: str, hits: Dict[str, List[str]], accept_fio: bool = False) -> bool:
    if has_person_anchor(hits, block, accept_fio=accept_fio):
        return True
    if block_has_person_context(block) and not block_has_business_context(block):
        return True
    if hits.get("phone") and hits.get("email_personal") and block_has_person_context(block):
        return True
    return False

def detect_pdn(text: str, cfg: ScanConfig) -> DetectionResult:
    text = normalize_text(text)
    if not text:
        return DetectionResult()

    base_blocks = chunk_by_blank_lines(text)
    blocks: List[Tuple[int, str, bool]] = []
    for idx, block in enumerate(base_blocks):
        blocks.append((idx, block, False))
        for row_block in markdown_table_row_blocks(block):
            blocks.append((idx, row_block, True))

    accepted: Dict[str, set] = defaultdict(set)
    subject_blocks: set = set()
    company_contact_only_blocks: List[int] = []
    debug_blocks: List[Dict[str, Any]] = []
    last_subject_block_id: Optional[int] = None

    for source_idx, block, synthetic in blocks:
        hits = gather_block_hits(block)
        if not hits:
            continue

        debug_entry = {
            "block_id": source_idx,
            "synthetic": synthetic,
            "hits": {k: [mask_value(k, v) for v in vals] for k, vals in hits.items()},
        }

        accept_fio = should_accept_fio(block, hits)
        strong_person_anchor = has_person_anchor(hits, block, accept_fio=accept_fio)
        person_context = block_has_person_context(block)
        business_context = block_has_business_context(block)
        nearby_subject_anchor = last_subject_block_id is not None and (source_idx - last_subject_block_id) <= 3

        # Always accept strong identifiers.
        if accept_fio:
            for v in hits.get("fio", []):
                accepted["fio"].add(v)
        for kind in ("snils", "inn", "passport", "driver_license", "mrz", "card", "bank_account", "bik", "cvv"):
            for v in hits.get(kind, []):
                accepted[kind].add(v)

        # Accept biometric / special categories only with stronger evidence than a bare keyword mention.
        if strong_person_anchor or (person_context and not looks_like_requirements_block(block)):
            for kind in ("biometric", "special_category"):
                for v in hits.get(kind, []):
                    accepted[kind].add(v)

        if strong_person_anchor:
            subject_blocks.add(source_idx)
            last_subject_block_id = source_idx

        if should_accept_contacts(block, hits, accept_fio=accept_fio) or (
            nearby_subject_anchor and any(hits.get(k) for k in ("phone", "email_personal", "birth_date", "birth_place", "address"))
        ):
            for kind in ("birth_date", "birth_place", "address"):
                for v in hits.get(kind, []):
                    accepted[kind].add(v)
            for v in hits.get("phone", []):
                accepted["phone"].add(v)
            for v in hits.get("email_personal", []):
                accepted["email"].add(v)
            if hits.get("phone") or hits.get("email_personal") or hits.get("birth_date") or hits.get("birth_place") or hits.get("address") or hits.get("fio"):
                subject_blocks.add(source_idx)
                last_subject_block_id = source_idx
            debug_entry["accept_contacts"] = True
        else:
            if (hits.get("phone") or hits.get("email_personal") or hits.get("email_generic")) and business_context:
                company_contact_only_blocks.append(source_idx)
            debug_entry["accept_contacts"] = False

        debug_blocks.append(debug_entry)

    category_counts = {k: len(v) for k, v in accepted.items() if v}

    ordinary_keys = {"fio", "phone", "email", "birth_date", "birth_place", "address"}
    government_keys = {"passport", "snils", "inn", "driver_license", "mrz"}
    payment_keys = {"card", "bank_account", "bik", "cvv"}

    ordinary_count = sum(category_counts.get(k, 0) for k in ordinary_keys)
    government_id_count = sum(category_counts.get(k, 0) for k in government_keys)
    payment_count = sum(category_counts.get(k, 0) for k in payment_keys)
    biometric_count = category_counts.get("biometric", 0)
    special_count = category_counts.get("special_category", 0)

    uz = classify(category_counts, ordinary_count, government_id_count, payment_count, biometric_count, special_count, len(subject_blocks), cfg)

    debug_payload = {
        "subject_blocks": sorted(subject_blocks),
        "company_contact_only_blocks": company_contact_only_blocks,
        "accepted_masked": {k: [mask_value(k, v) for v in sorted(vals)] for k, vals in accepted.items()},
        "blocks": debug_blocks[:50],
    }

    return DetectionResult(
        category_hits={k: [mask_value(k, v) for v in sorted(vals)] for k, vals in accepted.items()},
        category_counts=category_counts,
        categories=sorted(category_counts.keys()),
        ordinary_count=ordinary_count,
        government_id_count=government_id_count,
        payment_count=payment_count,
        biometric_count=biometric_count,
        special_count=special_count,
        subject_count=len(subject_blocks),
        uz=uz,
        debug=debug_payload,
    )

def classify(
    category_counts: Dict[str, int],
    ordinary_count: int,
    government_id_count: int,
    payment_count: int,
    biometric_count: int,
    special_count: int,
    subject_count: int,
    cfg: ScanConfig,
) -> str:
    if special_count > 0 or biometric_count > 0:
        return "УЗ-1"
    if payment_count > 0 or government_id_count >= cfg.gov_large_threshold:
        return "УЗ-2"
    if government_id_count > 0 or ordinary_count >= cfg.ordinary_large_threshold or subject_count >= cfg.ordinary_large_threshold:
        return "УЗ-3"
    if ordinary_count > 0:
        return "УЗ-4"
    return "none"


# =========================
# BATCH PIPELINE
# =========================

def file_is_supported(path: Path, cfg: ScanConfig) -> bool:
    ext = path.suffix.lower()
    if cfg.only_ext:
        return ext in set(cfg.only_ext)
    if ext in SUPPORTED_EXTENSIONS:
        return True
    if cfg.include_unknown_ext and ext == "":
        return True
    return False


def scan_files(root: str, cfg: ScanConfig) -> List[str]:
    all_files: List[str] = []
    for dirpath, _, filenames in os.walk(root):
        for fn in filenames:
            path = Path(dirpath) / fn
            if file_is_supported(path, cfg):
                all_files.append(str(path))
    return sorted(all_files)


def summarize_extension_stats(root: str) -> Counter:
    stats: Counter = Counter()
    for dirpath, _, filenames in os.walk(root):
        for fn in filenames:
            ext = Path(fn).suffix.lower() or "[без расширения]"
            stats[ext] += 1
    return stats


def process_one_file(path: str, cfg_dict: Dict[str, Any]) -> FileResult:
    cfg = ScanConfig(**cfg_dict)
    setup_tesseract(cfg.tesseract_cmd)
    ext = Path(path).suffix.lower().lstrip(".") or "no_ext"

    try:
        file_stat = os.stat(path)
        size_bytes = int(file_stat.st_size)
        mtime_ts = float(file_stat.st_mtime)
    except Exception:
        size_bytes = 0
        mtime_ts = 0.0

    try:
        extraction = extract_text(path, cfg)
        if extraction.error and not extraction.text:
            return FileResult(
                path=path,
                file_format=ext,
                extractor=extraction.source,
                ocr_used=extraction.ocr_used,
                text_length=0,
                categories=[],
                category_counts={},
                ordinary_count=0,
                government_id_count=0,
                payment_count=0,
                biometric_count=0,
                special_count=0,
                subject_count=0,
                uz="none",
                recommendation=RECOMMENDATIONS["none"],
                size_bytes=size_bytes,
                mtime_ts=mtime_ts,
                error=extraction.error,
                debug={"extract_meta": extraction.meta},
            )

        detection = detect_pdn(extraction.text, cfg)
        if extraction.source == "doc_binary_strings" and detection.category_counts:
            weak_doc_binary_categories = {"fio", "address"}
            if set(detection.category_counts).issubset(weak_doc_binary_categories):
                detection = DetectionResult(debug={"suppressed_weak_doc_binary": True, **detection.debug})
        return FileResult(
            path=path,
            file_format=ext,
            extractor=extraction.source,
            ocr_used=extraction.ocr_used,
            text_length=len(extraction.text),
            categories=detection.categories,
            category_counts=detection.category_counts,
            ordinary_count=detection.ordinary_count,
            government_id_count=detection.government_id_count,
            payment_count=detection.payment_count,
            biometric_count=detection.biometric_count,
            special_count=detection.special_count,
            subject_count=detection.subject_count,
            uz=detection.uz,
            recommendation=RECOMMENDATIONS[detection.uz],
            size_bytes=size_bytes,
            mtime_ts=mtime_ts,
            error=extraction.error,
            debug={"extract_meta": extraction.meta, **detection.debug},
        )
    except Exception as e:
        return FileResult(
            path=path,
            file_format=ext,
            extractor="exception",
            ocr_used=False,
            text_length=0,
            categories=[],
            category_counts={},
            ordinary_count=0,
            government_id_count=0,
            payment_count=0,
            biometric_count=0,
            special_count=0,
            subject_count=0,
            uz="none",
            recommendation=RECOMMENDATIONS["none"],
            size_bytes=size_bytes,
            mtime_ts=mtime_ts,
            error=f"{type(e).__name__}: {e}",
            debug={"traceback": traceback.format_exc(limit=5)},
        )


def results_to_dataframe(results: List[FileResult]) -> pd.DataFrame:
    rows = []
    for r in results:
        rows.append(
            {
                "path": r.path,
                "format": r.file_format,
                "extractor": r.extractor,
                "ocr_used": r.ocr_used,
                "text_length": r.text_length,
                "categories_pdn": ", ".join(r.categories),
                "count_total": sum(r.category_counts.values()),
                "subject_count": r.subject_count,
                "ordinary_count": r.ordinary_count,
                "government_id_count": r.government_id_count,
                "payment_count": r.payment_count,
                "biometric_count": r.biometric_count,
                "special_count": r.special_count,
                "uz": r.uz,
                "format_file": r.file_format,
                "recommendation": r.recommendation,
                "counts_json": json.dumps(r.category_counts, ensure_ascii=False),
                "error": r.error or "",
            }
        )
    return pd.DataFrame(rows)


def format_result_time(timestamp: float) -> str:
    import datetime

    month_map = {
        1: "jan",
        2: "feb",
        3: "mar",
        4: "apr",
        5: "may",
        6: "jun",
        7: "jul",
        8: "aug",
        9: "sep",
        10: "oct",
        11: "nov",
        12: "dec",
    }

    dt = datetime.datetime.fromtimestamp(timestamp)
    month = month_map[dt.month]
    day = f"{dt.day:2d}"
    return f"{month} {day} {dt.strftime('%H:%M')}"


def normalize_result_filename(name: str) -> str:
    if name is None:
        return ""
    if not isinstance(name, str):
        name = os.fsdecode(name)
    name = name.replace("\x00", "")
    name = name.replace("\r", " ")
    name = name.replace("\n", " ")
    return name


def write_reports(results: List[FileResult], cfg: ScanConfig, result_name: str = "result.csv") -> None:
    out_dir = Path(cfg.output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    result_rows = []
    dropped_rows = 0

    for r in results:
        if r.uz == "none":
            continue

        size_bytes = r.size_bytes
        mtime_ts = r.mtime_ts

        if size_bytes <= 0 or mtime_ts <= 0:
            try:
                stat = os.stat(r.path)
                size_bytes = int(stat.st_size)
                mtime_ts = float(stat.st_mtime)
            except Exception as e:
                dropped_rows += 1
                print(f"[WARN] could not prepare result row for {r.path}: {e}", file=sys.stderr)
                continue

        size_value = str(size_bytes)
        time_value = format_result_time(mtime_ts)
        name_value = normalize_result_filename(Path(r.path).name)

        if not size_value or not time_value or not name_value:
            dropped_rows += 1
            print(f"[WARN] skipped empty result row for {r.path}", file=sys.stderr)
            continue

        result_rows.append({
            "size": size_value,
            "time": time_value,
            "name": name_value,
        })

    result_rows.sort(key=lambda x: (x["name"], x["size"], x["time"]))

    with open(out_dir / result_name, "w", encoding="utf-8", newline="", errors="surrogateescape") as f:
        writer = csv.DictWriter(f, fieldnames=["size", "time", "name"])
        writer.writeheader()
        for row in result_rows:
            writer.writerow(row)

    if dropped_rows:
        print(f"[WARN] dropped result rows: {dropped_rows}", file=sys.stderr)


def build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Context-aware PDN scanner for the hackathon dataset")
    default_root = str((Path(__file__).resolve().parent / "DATA").resolve())
    p.add_argument("root", nargs="?", default=default_root, help="Path to the dataset root")
    p.add_argument("--output-dir", default=".", help="Directory where result.csv will be saved")
    p.add_argument("--workers", type=int, default=max(1, (os.cpu_count() or 4) // 2), help="Number of worker processes")
    p.add_argument("--max-struct-rows", type=int, default=5000, help="Max rows to read from CSV/Excel/Parquet/JSON arrays")
    p.add_argument("--max-text-chars", type=int, default=700000, help="Max chars kept per file after extraction")
    p.add_argument("--pdf-ocr-min-text", type=int, default=120, help="If PDF text is shorter than this, OCR is triggered")
    p.add_argument("--pdf-ocr-dpi", type=int, default=220, help="DPI for PDF OCR rendering")
    p.add_argument("--pdf-ocr-max-pages", type=int, default=5, help="Max PDF pages sent to OCR per file")
    p.add_argument("--image-ocr-max-frames", type=int, default=10, help="Max image frames/video frames for OCR")
    p.add_argument("--ordinary-large-threshold", type=int, default=20, help="Threshold for large volume of ordinary PD")
    p.add_argument("--gov-large-threshold", type=int, default=10, help="Threshold for large volume of government IDs")
    p.add_argument("--no-ocr", action="store_true", help="Disable OCR")
    p.add_argument("--tesseract-cmd", default=None, help="Explicit path to tesseract executable")
    p.add_argument("--include-unknown-ext", action="store_true", help="Try to read files without supported extension as text")
    p.add_argument("--only-ext", nargs="*", help="Process only these extensions, e.g. --only-ext .pdf .jpg .csv")
    p.add_argument("--debug", action="store_true", help="Keep verbose debug payload in debug.jsonl")
    p.add_argument("--result-name", default="result.csv", help="Result file name")
    return p


def main() -> None:
    args = build_arg_parser().parse_args()
    cfg = ScanConfig(
        root=args.root,
        output_dir=args.output_dir,
        workers=max(1, args.workers),
        max_struct_rows=args.max_struct_rows,
        max_text_chars=args.max_text_chars,
        pdf_ocr_min_text=args.pdf_ocr_min_text,
        pdf_ocr_dpi=args.pdf_ocr_dpi,
        pdf_ocr_max_pages=args.pdf_ocr_max_pages,
        image_ocr_max_frames=args.image_ocr_max_frames,
        ordinary_large_threshold=args.ordinary_large_threshold,
        gov_large_threshold=args.gov_large_threshold,
        enable_ocr=not args.no_ocr,
        tesseract_cmd=args.tesseract_cmd,
        include_unknown_ext=args.include_unknown_ext,
        only_ext=args.only_ext,
        debug=args.debug,
    )

    setup_tesseract(cfg.tesseract_cmd)

    stats = summarize_extension_stats(cfg.root)
    print(f"Всего файлов: {sum(stats.values())}")
    print("Статистика по типам файлов:")
    for ext, count in sorted(stats.items()):
        print(f"  {ext}: {count}")

    files = scan_files(cfg.root, cfg)
    print(f"\nПоддерживаемых файлов к обработке: {len(files)}")
    if not files:
        print("Нет подходящих файлов для анализа.")
        return

    results: List[FileResult] = []
    cfg_dict = asdict(cfg)

    try:
        with ProcessPoolExecutor(max_workers=cfg.workers) as pool:
            futures = {pool.submit(process_one_file, path, cfg_dict): path for path in files}
            for i, fut in enumerate(as_completed(futures), 1):
                path = futures[fut]
                try:
                    result = fut.result()
                    results.append(result)
                    if i % 25 == 0 or i == len(futures):
                        flagged = sum(1 for r in results if r.uz != "none")
                        print(f"[{i}/{len(futures)}] обработано, найдено файлов с ПДн: {flagged}")
                except Exception as e:
                    print(f"[ERROR] {path}: {e}")
    except (OSError, PermissionError) as e:
        print(f"[WARN] multiprocessing disabled, fallback to sequential mode: {e}")
        for i, path in enumerate(files, 1):
            try:
                result = process_one_file(path, cfg_dict)
                results.append(result)
                if i % 25 == 0 or i == len(files):
                    flagged = sum(1 for r in results if r.uz != "none")
                    print(f"[{i}/{len(files)}] обработано, найдено файлов с ПДн: {flagged}")
            except Exception as inner_e:
                print(f"[ERROR] {path}: {inner_e}")

    # Stable output order.
    results.sort(key=lambda r: r.path)
    write_reports(results, cfg, args.result_name)
    export_found_files(results, cfg)
    flagged = sum(1 for r in results if r.uz != "none")
    print(f"\nГотово. Найдено файлов с ПДн: {flagged}")
    print(f"Результат сохранен в: {Path(cfg.output_dir) / args.result_name}")

def export_found_files(results: List[FileResult], cfg: ScanConfig):
    out_dir = Path(cfg.output_dir) / "found_files"
    out_dir.mkdir(parents=True, exist_ok=True)

    for r in results:
        if r.uz == "none":
            continue

        try:
            src = Path(r.path)
            dst = out_dir / src.name

            if dst.exists():
                dst = out_dir / f"{src.stem}_{safe_sha1(str(src))[:8]}{src.suffix}"

            shutil.copy2(src, dst)
        except Exception as e:
            print(f"[WARN] copy failed: {r.path} -> {e}")

if __name__ == "__main__":
    main()

