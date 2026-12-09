from pathlib import Path
import zipfile
from lxml import etree
W="http://schemas.openxmlformats.org/wordprocessingml/2006/main"; NS={"w":W}
XML_SPACE="{http://www.w3.org/XML/1998/namespace}space"
def fmt(v,k):
    if k=="percent" and isinstance(v,(int,float)):return f"{v*100:.2f}%".replace(".",",")
    if k=="decimal" and isinstance(v,(int,float)):return f"{v:.2f}".replace(".",",")
    return str(v)

def replace_text_preserving_runs(nodes,old,new):
    text="".join(n.text or "" for n in nodes); start=text.find(old)
    if start<0:return False
    end=start+len(old); offset=0; first=last=None; first_start=last_start=0
    for i,node in enumerate(nodes):
        value=node.text or ""; node_start=offset; node_end=node_start+len(value)
        if first is None and node_end>start:first=i; first_start=node_start
        if first is not None and node_start<end and node_end>=end:
            last=i; last_start=node_start; break
        offset=node_end
    if first is None or last is None:return False
    first_text=nodes[first].text or ""
    prefix=first_text[:start-first_start]
    if first==last:
        nodes[first].text=prefix+new+first_text[end-first_start:]
    else:
        nodes[first].text=prefix+new
        for node in nodes[first+1:last]:node.text=""
        nodes[last].text=(nodes[last].text or "")[end-last_start:]
    for node in (nodes[first],nodes[last]):
        value=node.text or ""
        if value[:1].isspace() or value[-1:].isspace():node.set(XML_SPACE,"preserve")
    return True

def edit_copy(src:Path,dst:Path,rules):
    count=0; dst.parent.mkdir(parents=True,exist_ok=True)
    with zipfile.ZipFile(src) as zin,zipfile.ZipFile(dst,"w",zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data=zin.read(item.filename)
            if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                try:
                    root=etree.fromstring(data)
                    for p in root.xpath(".//w:p",namespaces=NS):
                        nodes=p.xpath(".//w:t",namespaces=NS); text="".join(n.text or "" for n in nodes)
                        for r in rules:
                            contexts=r.get("contexts",[])
                            if r["old"] in text and (not contexts or any(c.casefold() in text.casefold() for c in contexts)):
                                if replace_text_preserving_runs(nodes,r["old"],r["new"]):
                                    text="".join(n.text or "" for n in nodes); count+=1
                    data=etree.tostring(root,xml_declaration=True,encoding="UTF-8",standalone=True)
                except etree.XMLSyntaxError:pass
            zout.writestr(item,data)
    return count
