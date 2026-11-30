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
    
@dataclass(frozen=True)
class InventoryItem:
    product: str
    quantity: float
    status: str
    color: str


def get_stock_status(quantity: float) -> Tuple[str, str]:
    """Return a display status and its fill color for a stock quantity."""
    if quantity <= 0:
        return "Out of Stock", COLORS["red"]
    if quantity < 5:
        return "Low Stock", COLORS["yellow"]
    return "In Stock", COLORS["green"]



