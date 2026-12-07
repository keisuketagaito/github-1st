# openpyxl が LibreOffice 出力のオートフィルタ演算子で落ちるのを回避
from openpyxl.worksheet import filters
from openpyxl.descriptors.base import String
filters.CustomFilter.operator = String(allow_none=True)
import openpyxl
