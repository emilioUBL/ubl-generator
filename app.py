import io, zipfile, pandas as pd
import streamlit as st
from datetime import datetime
from xml.etree.ElementTree import Element, SubElement, tostring, register_namespace
from xml.dom import minidom

# ======= NAMESPACES UBL =======
NS_INVOICE = "urn:oasis:names:specification:ubl:schema:xsd:Invoice-2"
NS_CAC = "urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2"
NS_CBC = "urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2"
register_namespace("", NS_INVOICE)
register_namespace("cac", NS_CAC)
register_namespace("cbc", NS_CBC)

def sub(parent, tag, text=None, attrib=None, ns="cbc"):
    uri = NS_CBC if ns == "cbc" else NS_CAC
    el = SubElement(parent, f"{{{uri}}}{tag}", attrib or {})
    if text is not None: el.text = str(text)
    return el
def cac(parent, tag): return sub(parent, tag, ns="cac")

def normalize_tax_map(df):
    out = {}
    for _, r in df.iterrows():
        code = str(r.get("TaxCode","")).strip().upper()
        if not code: continue
        try:
            p = float(str(r.get("Percent", 0)).replace(",", "."))
        except: p = 0.0
        cat = str(r.get("CategoryID","")).strip().upper() if "CategoryID" in df.columns else ""
        out[code] = {"percent": p, "category": cat}
    # overrides fijos
    out.setdefault("TAX002", {"percent": 0.0, "category": "O"})
    out.setdefault("TAX003", {"percent": 0.0, "category": "O"})
    out["TAX002"]["category"] = "O"
    out["TAX003"]["category"] = "O"
    return out

def category_for(code, percent, explicit_cat=""):
    code = (code or "").upper().strip()
    if explicit_cat: return explicit_cat
    if code in ("TAX002","TAX003"): return "O"
    return "S" if (percent or 0) > 0 else "E"

def exemption_reason(cat):
    return {
        "O": "Fuera del ámbito del IVA en España (servicio B2B)",
        "Z": "Exención plena (exportaciones/entregas intracomunitarias)",
        "E": "Operación exenta de IVA",
    }.get(cat)

def pretty_xml(elem):
    raw = tostring(elem, encoding="utf-8")
    return minidom.parseString(raw).toprettyxml(indent="  ", encoding="utf-8")

st.set_page_config(page_title="UBL Generator", page_icon="📄")
st.title("📄 Generador UBL desde Excel")

uploaded = st.file_uploader("Sube tu Excel (XLSX/XLSM)", type=["xlsx","xlsm"])
if not uploaded:
    st.info("Necesito un Excel con hojas: **EMISOR**, **INVOICE**, **MAP_TAX**.")
    st.stop()

xls = pd.ExcelFile(uploaded)
sheets = [s.upper() for s in xls.sheet_names]
missing = [s for s in ["EMISOR","INVOICE","MAP_TAX"] if s not in sheets]
if missing:
    st.error(f"Faltan hojas: {', '.join(missing)}")
    st.stop()

df_emisor = pd.read_excel(xls, sheet_name=[n for n in xls.sheet_names if n.upper()=="EMISOR"][0])
df_invoice = pd.read_excel(xls, sheet_name=[n for n in xls.sheet_names if n.upper()=="INVOICE"][0])
df_map = pd.read_excel(xls, sheet_name=[n for n in xls.sheet_names if n.upper()=="MAP_TAX"][0])

st.success("Excel cargado correctamente. Listo para generar UBL.")