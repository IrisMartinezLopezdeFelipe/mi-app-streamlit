from pathlib import Path
import re,unicodedata,openpyxl
from .models import Issue
ERRORS={"#REF!","#VALUE!","#DIV/0!","#N/A","#NAME?","#NUM!","#NULL!"}
def norm(s):
    s=unicodedata.normalize("NFKD",str(s)); s="".join(c for c in s if not unicodedata.combining(c)); return re.sub(r"\s+"," ",re.sub(r"[^a-z0-9]+"," ",s.casefold())).strip()
def role(name):
    n=norm(name)
    if n=="peers analysis valores" or n.startswith("peers analysis valores ") or n=="peers analysis values" or n.startswith("peers analysis values "): return "peers_values"
    if n=="peers analysis" or n.startswith("peers analysis "): return "peers"
    if n=="wacc" or n.startswith("wacc "): return "wacc"
class ExcelReader:
    def __init__(self,path:Path):
        self.path=Path(path); suffix=self.path.suffix.lower()
        if suffix not in {".xlsx",".xlsm"}: raise ValueError("El Excel debe ser .xlsx o .xlsm")
        self.wb=openpyxl.load_workbook(self.path,data_only=True,keep_links=True,keep_vba=suffix==".xlsm")
        self.candidates={"wacc":[],"peers":[],"peers_values":[]}
        for n in self.wb.sheetnames:
            r=role(n)
            if r:self.candidates[r].append(n)
    def read(self,cfg):
        resolved={}; issues=[]; values={}
        for r,cands in self.candidates.items():
            if len(cands)==1:resolved[r]=cands[0]
            elif not cands:issues.append(Issue("BLOCKER","MISSING_SHEET_ROLE",f"No se encontró hoja {r}. Hojas: {', '.join(self.wb.sheetnames)}"))
            else:issues.append(Issue("BLOCKER","AMBIGUOUS_SHEET_ROLE",f"Varias hojas para {r}: {', '.join(cands)}"))
        if issues:return values,issues
        roles=cfg["sheet_roles"]
        for key,m in cfg["fields"].items():
            sheet=resolved[roles[m["sheet"]]]; value=self.wb[sheet][m["cell"]].value; loc=f"{sheet}!{m['cell']}"
            if m.get("required") and value in (None,""):issues.append(Issue("BLOCKER","EMPTY_CELL",f"Celda vacía: {loc}",loc))
            elif isinstance(value,str) and value.upper() in ERRORS:issues.append(Issue("BLOCKER","EXCEL_ERROR",f"Error en {loc}: {value}",loc))
            else:values[key]=value
        values["_resolved_sheets"]=resolved
        return values,issues
