from dataclasses import dataclass,field
from pathlib import Path
from typing import Any
@dataclass
class Issue:
    severity:str; code:str; message:str; location:str|None=None
@dataclass
class Result:
    docx:Path|None; trace:Path; issues:list[Issue]=field(default_factory=list); values:dict[str,Any]=field(default_factory=dict); visuals_updated:list[str]=field(default_factory=list)
    @property
    def blocked(self): return any(x.severity=="BLOCKER" for x in self.issues)
