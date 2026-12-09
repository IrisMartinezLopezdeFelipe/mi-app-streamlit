from pathlib import Path
from datetime import datetime
from zoneinfo import ZoneInfo
import json,re,yaml
from .excel_reader import ExcelReader
from .validators import validate
from .ooxml_editor import edit_copy,fmt
from .models import Issue,Result
from . import windows_visuals

SPANISH_MONTHS=("enero","febrero","marzo","abril","mayo","junio","julio","agosto","septiembre","octubre","noviembre","diciembre")

def format_date_es(value):
    return f"{value.day:02d} de {SPANISH_MONTHS[value.month-1]} de {value.year}"

class WaccAgent:
    def __init__(self,mapping):self.cfg=yaml.safe_load(Path(mapping).read_text(encoding="utf-8"))
    def run(self,excel,template,output_dir,sector,legal_name,review_date,update_visuals=True):
        output_dir=Path(output_dir);output_dir.mkdir(parents=True,exist_ok=True);v,issues=ExcelReader(excel).read(self.cfg);issues+=validate(v)
        if not sector.strip():issues.append(Issue("BLOCKER","SECTOR_PENDING","Falta el sector verificado."))
        else:v["sector"]=sector.strip()
        if legal_name and legal_name.strip():v["company"]=legal_name.strip()
        now=datetime.now(ZoneInfo("Europe/Madrid")); v["generation_date"]=format_date_es(now); company=re.sub(r'[<>:"/\\|?*]+'," ",str(v.get("company","Empresa"))).strip(); vd=v.get("valuation_date"); d=vd.strftime("%d.%m.%Y") if hasattr(vd,"strftime") else "Fecha pendiente"
        out=output_dir/f"Borrador Revision V4A {company} {d} ({now:%m-%Y}).docx"; trace=output_dir/f"trazabilidad_{now:%Y%m%d_%H%M%S}.json";done=[]
        if not any(i.severity=="BLOCKER" for i in issues):
            rules=[]
            for r in self.cfg.get("text_rules",[]):
                if r["field"] in v:
                    replacement=fmt(v[r["field"]],self.cfg.get("fields",{}).get(r["field"],{}).get("kind","text"))
                    if r.get("prefix"):replacement=r["prefix"]+replacement
                    rules.append({**r,"new":replacement})
            edit_copy(Path(template),out,rules)
            if update_visuals:
                try:done=windows_visuals.update_visuals(Path(excel),out,self.cfg["visuals"],self.cfg["sheet_roles"],v["_resolved_sheets"])
                except Exception as exc:
                    issues.append(Issue("WARNING","VISUAL_UPDATE",f"No se pudieron actualizar las tablas e imágenes ({type(exc).__name__}: {exc}). El borrador Word se generó con el texto actualizado, pero conserva las visuales originales de la plantilla; revísalas manualmente."))
        else:out=None
        trace.write_text(json.dumps({"timestamp":now.isoformat(),"output":str(out) if out else None,"values":v,"visuals_updated":done,"issues":[i.__dict__ for i in issues],"human_review_required":True},ensure_ascii=False,indent=2,default=str),encoding="utf-8")
        return Result(out,trace,issues,v,done)
