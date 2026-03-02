from pydantic import BaseModel, Field
from typing import Any, Optional, List, Dict

class ColumnConfig(BaseModel):
    field: str
    label: str
    width: float = 18
    is_amount: bool = False
    group: str = "original"  # original | correction

class ExcelRequest(BaseModel):
    title: str = "Relatório"
    columns: List[ColumnConfig]
    rows: List[Dict[str, Any]]
    error_field: Optional[str] = None
    palette: Optional[Dict[str, str]] = None