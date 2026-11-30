"""Desktop inventory tracker for Excel workbooks."""

from dataclasses import dataclass
import math
from pathlib import Path
import re
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import List, Optional, Tuple
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils.exceptions import InvalidFileException

COLORS = {
    "red": "F4CCCC",
    "yellow": "FFF2CC",
    "green": "D9EAD3",
}
PRODUCT_HEADERS = (
    "productname",
    "itemname",
    "product",
    "item",
    "name",
    "sku",
    "productsku",
    "description",
)
STOCK_HEADERS = (
    "currentstock",
    "stockquantity",
    "quantityonhand",
    "unitsinstock",
    "stocklevel",
    "availablequantity",
    "quantity",
    "stock",
    "qty",
    "onhand",
    "inventory",
    "available",
    "count",


