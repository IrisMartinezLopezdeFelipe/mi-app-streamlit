from math import isclose
from .models import Issue
def validate(v):
    out=[]; e,d=v.get("equity_weight"),v.get("debt_weight")
    if isinstance(e,(int,float)) and isinstance(d,(int,float)) and not isclose(e+d,1,abs_tol=.0001):out.append(Issue("BLOCKER","CAPITAL_100","Capital + deuda no suma 100,00%."))
    lo,mi,hi=v.get("wacc_min"),v.get("wacc_central"),v.get("wacc_max")
    if all(isinstance(x,(int,float)) for x in (lo,mi,hi)) and not lo<=mi<=hi:out.append(Issue("BLOCKER","WACC_ORDER","No se cumple mínimo <= central <= máximo."))
    a,b=v.get("company_wacc"),v.get("company_wacc_control")
    if isinstance(a,(int,float)) and isinstance(b,(int,float)) and not isclose(a,b,abs_tol=.00005):out.append(Issue("BLOCKER","WACC_CONTROL","F34 no coincide con K8."))
    return out
