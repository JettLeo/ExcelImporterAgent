from pydantic import BaseModel
from typing import Dict, List, Any, Optional

class ImportResponse(BaseModel):
    success: bool
    data: Optional[Dict[str, Any]] = None
    error: Optional[str] = None