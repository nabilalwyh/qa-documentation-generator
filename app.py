from __future__ import annotations

import io
import re
import zipfile
import posixpath
import xml.etree.ElementTree as ET
from pathlib import Path, PurePosixPath
from copy import copy, deepcopy
from typing import Dict, List, Tuple

import streamlit as st
from PIL import Image, ImageOps, UnidentifiedImageError
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

APP_TITLE = "QA Documentation Generator"
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff"}


def normalize_status(value) -> str:
    s = str(value or "").strip().lower()
    return {"pass": "Passed", "passed": "Passed", "fail": "Failed", "failed": "Failed",
            "not executed": "Not Executed", "not-executed": "Not Executed"}.get(s, str(value or "Not Executed").strip() or "Not Executed")


def normalize_test_type(value) -> str:
    s = str(value or "").strip().lower()
    if "negative" in s:
        return "Negative Test"
    if "positive" in s:
        return "Positive Test"
    return str(value or "").strip() or "-"
