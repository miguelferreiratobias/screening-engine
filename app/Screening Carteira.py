import os
import re
import json
import zipfile
import threading
import datetime as dt
import tkinter as tk
from tkinter import filedialog, messagebox
import time
import tempfile
from io import BytesIO
import customtkinter as ctk
import pandas as pd
import numpy as np
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Font
from dateutil import parser
from PIL import Image, ImageTk

try:
    import requests
except ImportError:
    requests = None

APP_TITLE = "NPL | Screening Engine"

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

THEME = {
    "bg_main": ("#F1F5F9", "#0F172A"),       
    "bg_card": ("#FFFFFF", "#1E293B"),       
    "sidebar": "#1C00C4",                    
    "sidebar_hover": "#3A1CD6",              
    "text_heading": ("#0F172A", "#FFFFFF"),  
    "text_main": ("#334155", "#E2E8F0"),     
    "border": ("#CBD5E1", "#334155"),        
    "primary": ("#2563EB", "#3B82F6"),       
    "primary_hover": ("#1D4ED8", "#2563EB"),
    "secondary": ("#E2E8F0", "#334155"),     
    "secondary_hover": ("#CBD5E1", "#475569"),
    "secondary_text": ("#0F172A", "#F8FAFC"),
    "danger": ("#EF4444", "#DC2626"),        
    "danger_hover": ("#DC2626", "#B91C1C"),
    "status_bg": ("#E2E8F0", "#1E293B"),     
    "highlight_text": ("#1D4ED8", "#60A5FA") 
}

LOGO_URL = "https://www.enforcegroup.com.br/wp-content/uploads/2024/07/Logo-branco.png"
ICON_URL = "https://enforcegroup.com.br/wp-content/uploads/2024/07/9e0976ab-bca2-003f-f4b2-56f69e87070a-1.png"
FONT_URL = "https://raw.githubusercontent.com/google/fonts/main/ofl/montserrat/Montserrat-Regular.ttf"
FONT_BOLD_URL = "https://raw.githubusercontent.com/google/fonts/main/ofl/montserrat/Montserrat-Bold.ttf"

def load_online_fonts():
    if not requests: return
    temp_dir = os.path.join(tempfile.gettempdir(), "EnforceAppCache")
    os.makedirs(temp_dir, exist_ok=True)
    urls = [FONT_URL, FONT_BOLD_URL]
    for url in urls:
        font_name = url.split("/")[-1]
        font_path = os.path.join(temp_dir, font_name)
        if not os.path.exists(font_path):
            try:
                resp = requests.get(url, timeout=5)
                if resp.status_code == 200:
                    with open(font_path, "wb") as f:
                        f.write(resp.content)
            except Exception:
                continue
        if os.path.exists(font_path):
            ctk.FontManager.load_font(font_path)

load_online_fonts()

def get_font(size=12, weight="normal"):
    return ctk.CTkFont(family="Montserrat", size=size, weight=weight)

def get_documents_dir():
    user_home = os.path.expanduser("~")
    docs = os.path.join(user_home, "Documents")
    if not os.path.exists(docs):
        docs = os.path.join(user_home, "Documentos")
    if not os.path.exists(docs):
        docs = user_home
    return docs

def get_app_config_path():
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    cfg_dir = os.path.join(base, "EnforceScreening")
    try:
        os.makedirs(cfg_dir, exist_ok=True)
    except Exception:
        cfg_dir = os.path.expanduser("~")
    return os.path.join(cfg_dir, "app_config.json")

def load_app_config():
    path = get_app_config_path()
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}

def save_app_config(config):
    try:
        with open(get_app_config_path(), "w", encoding="utf-8") as f:
            json.dump(config, f, indent=4)
    except Exception:
        pass

exchange_fixed_db = {
    1960: 0.187, 1961: 0.263, 1962: 0.385, 1963: 0.529, 1964: 1.154,
    1965: 1.838, 1966: 2.220, 1967: 2.708, 1968: 3.383, 1969: 4.075,
    1970: 4.594, 1971: 5.286, 1972: 5.934, 1973: 6.126, 1974: 6.791,
    1975: 8.125, 1976: 10.667, 1977: 14.137, 1978: 18.064, 1979: 26.945,
    1980: 52.70, 1981: 93.10, 1982: 179.50, 1983: 577.30, 1984: 1848.00
}

cpi_history = {
    1960: 29.6, 1961: 29.9, 1962: 30.2, 1963: 30.6, 1964: 31.0,
    1965: 31.5, 1966: 32.4, 1967: 33.4, 1968: 34.8, 1969: 36.7,
    1970: 38.8, 1971: 40.5, 1972: 41.8, 1973: 44.4, 1974: 49.3,
    1975: 53.8, 1976: 56.9, 1977: 60.6, 1978: 65.2, 1979: 72.6,
    1980: 82.4, 1981: 90.9, 1982: 96.5, 1983: 99.6, 1984: 103.9,
    1985: 107.6, 1986: 109.6, 1987: 113.6, 1988: 118.3, 1989: 124.0,
    1990: 130.7, 1991: 136.2, 1992: 140.3, 1993: 144.5, 1994: 148.2
}
CPI_JUL_1994 = 148.4

def get_divisor_ipea(dt):
    if dt < pd.Timestamp("1986-03-01"): return 1e12 
    if dt < pd.Timestamp("1989-01-16"): return 1e9  
    if dt < pd.Timestamp("1990-03-16"): return 1e6  
    if dt < pd.Timestamp("1993-08-01"): return 1e6  
    if dt < pd.Timestamp("1994-07-01"): return 1e3  
    return 1.0

_ipea_cache = None
_ipea_lock = threading.Lock()

def get_exchange_rate(dt):
    global _ipea_cache
    ano = dt.year
    if ano < 1985: return exchange_fixed_db.get(ano, 1.0)
    
    if _ipea_cache is None:
        with _ipea_lock:
            if _ipea_cache is None:
                try:
                    url = "http://www.ipeadata.gov.br/api/odata4/ValoresSerie(SERCODIGO='GM366_ERC366')"
                    r = requests.get(url, timeout=10)
                    if r.status_code == 200:
                        data = r.json().get('value', [])
                        if data:
                            df = pd.DataFrame(data)
                            df['data'] = pd.to_datetime(df['VALDATA'], utc=True).dt.tz_localize(None)
                            _ipea_cache = df
                    else:
                        _ipea_cache = pd.DataFrame()
                except Exception:
                    _ipea_cache = pd.DataFrame()

    df = _ipea_cache
    if not df.empty:
        match = df[(df['data'].dt.year == ano) & (df['data'].dt.month == dt.month)]
        if not match.empty:
            taxa_ajustada = float(match.iloc[0]['VALVALOR'])
            return taxa_ajustada * get_divisor_ipea(dt)
            
    fallback_85_94 = {1985: 6200, 1986: 13.8, 1987: 39.2, 1988: 262.0, 
                      1989: 2.81, 1990: 42.0, 1991: 407.0, 1992: 4450.0, 
                      1993: 75.0, 1994: 638.0}
    return fallback_85_94.get(ano, 1.0)

def converter_para_usd_94(valor_nominal, dt):
    if pd.isna(valor_nominal) or pd.isna(dt): return valor_nominal
    if valor_nominal == 0: return 0.0
    taxa_usd = get_exchange_rate(dt)
    if not taxa_usd: return valor_nominal
    
    usd_epoca = valor_nominal / taxa_usd
    cpi_epoca = cpi_history.get(dt.year, 148.4)
    valor_usd_94 = usd_epoca * (CPI_JUL_1994 / cpi_epoca)
    return valor_usd_94

def tratar_cnj(cnj_original) -> tuple[str, str, int]:
    if pd.isna(cnj_original): return "", "", 0
    texto = str(cnj_original).strip()
    if texto.lower() in ("nan", "nat", "none", ""): return "", "", 0
    texto = re.sub(r"\(\d+\)\s*$", "", texto)
    texto = re.sub(r"\D", "", texto)
    if len(texto) > 20:
        texto = re.sub(r"(0[1-9]|[12][0-9]|3[01])(0[1-9]|1[012])(19|20)\d\d", "", texto)
        texto = re.sub(r"(0[1-9]|[12][0-9]|3[01])(0[1-9]|1[012])\d\d", "", texto)
        while len(texto) > 20 and texto.startswith("0"): texto = texto[1:]
    if 13 <= len(texto) < 20: texto = ("0" * 20 + texto)[-20:]
    return str(cnj_original), texto, 1 if len(texto) == 20 else 0

ACENTOS = "ÁÀÂÃÄÉÈÊËÍÌÎÏÓÒÔÕÖÚÙÛÜÇÑ"
SEM_ACENTOS = "AAAAAEEEEIIIIOOOOOUUUUCN"
TRANS_ACENTOS = str.maketrans(ACENTOS, SEM_ACENTOS)
SPECIAL_CHARS_TO_DELETE = "´`¿/!@#$%^&*()_+-={}[]|\\:;\"'<>.,?¨"
TRANS_DELETE_SPECIALS = str.maketrans("", "", SPECIAL_CHARS_TO_DELETE)

def tratar_nome_parte(nome_original) -> tuple[str, str]:
    if pd.isna(nome_original): return "", ""
    s = str(nome_original).strip()
    if s.lower() in ("nan", "nat", "none", ""): return "", ""
    t = s.upper()
    t = re.sub(r"\s+", " ", t).strip()
    t = t.replace("&AMP;", "").replace("&LT;", "").replace("&GT;", "")
    t = t.translate(TRANS_DELETE_SPECIALS)
    t = re.sub(r"\s+", " ", t).strip()
    t = t.translate(TRANS_ACENTOS)
    t = limpar_termos_empresariais(t)
    t = re.sub(r"\s+", " ", t).strip()
    return s, t

def limpar_termos_empresariais(s: str) -> str:
    s = re.sub(r"\bLTDA\b", "", s)
    s = re.sub(r"\bLIMITADA\b", "", s)
    s = re.sub(r"\bEPP\b", "", s)
    s = re.sub(r"\bS\/A\b", "", s)
    s = re.sub(r"\bSA\b", "", s)
    s = re.sub(r"\bME\b", "", s)
    return s

def tratar_documento_pf_pj(doc, tp_pessoa="") -> str:
    if pd.isna(doc): return ""
    d = str(doc).strip()
    if d.lower() in ("nan", "nat", "none", ""): return ""
    d = re.sub(r"\D", "", d)
    if not d: return ""
    tp = str(tp_pessoa).strip().upper()
    if tp == "PF": return d.zfill(11)
    elif tp == "PJ": return d.zfill(14)
    else: return d.zfill(11) if len(d) <= 11 else d.zfill(14)

def parse_br(x):
    if pd.isna(x) or str(x).strip() == "": return np.nan
    v = str(x).strip()
    if '.' in v and ',' in v:
        if v.rfind(',') > v.rfind('.'): v = v.replace('.', '').replace(',', '.')
        else: v = v.replace(',', '')
    elif ',' in v: v = v.replace(',', '.')
    try: return float(v)
    except Exception: return np.nan

def robust_to_datetime(series):
    s = series.fillna("").astype(str).str.strip().str.lower()
    s = s.replace(['nan', 'nat', 'none', 'null'], '')
    res = pd.Series(pd.NaT, index=s.index)
    pendentes = s != ""
    
    if not pendentes.any():
        return res

    is_numeric = s.str.match(r'^\d+(\.\d+)?$') & pendentes
    
    if is_numeric.any():
        num_s = pd.to_numeric(s[is_numeric], errors='coerce')
        valid_excel_dates = num_s[(num_s >= 1) & (num_s <= 100000)]
        if not valid_excel_dates.empty:
            excel_dts = pd.to_datetime(valid_excel_dates, unit='D', origin='1899-12-30', errors='coerce')
            res.update(excel_dts)
        pendentes = pendentes & ~is_numeric
        
    if not pendentes.any():
        return res
        
    s_str = series.astype(str).str.strip().str.upper()
    
    formatos_hierarquicos = [
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d",         
        "%d/%m/%Y %H:%M:%S",
        "%d/%m/%Y",         
        "%d-%m-%Y",         
        "%d.%m.%Y",         
        "%d/%m/%y %H:%M:%S",
        "%d/%m/%y",         
        "%d%m%Y"            
    ]
    
    for fmt in formatos_hierarquicos:
        if not pendentes.any(): break
        tentativa = pd.to_datetime(s_str[pendentes], format=fmt, errors='coerce')
        sucessos = tentativa.notna()
        if sucessos.any():
            res.update(tentativa[sucessos])
            pendentes = res.isna() & (s != "")
            
    if pendentes.any():
        def safe_parse(dt_str):
            try:
                parsed = parser.parse(dt_str, dayfirst=True, fuzzy=True)
                if parsed.year < 1900 or parsed.year > 2200:
                    return pd.NaT
                return parsed
            except Exception:
                return pd.NaT
                
        agressive = s_str[pendentes].apply(safe_parse)
        valid_agressive = pd.to_datetime(agressive, errors='coerce')
        sucessos = valid_agressive.notna()
        
        if sucessos.any():
            res.update(valid_agressive[sucessos])

    return pd.to_datetime(res, errors='coerce')

def clean_municipio(val) -> str:
    if pd.isna(val): return ""
    v = str(val).strip().upper()
    v = v.translate(TRANS_ACENTOS)
    v = re.sub(r"\bS\s+PAULO\b", "SAO PAULO", v)
    v = re.sub(r"\bS\.PAULO\b", "SAO PAULO", v)
    v = re.sub(r"\bS\.\sPAULO\b", "SAO PAULO", v)
    v = re.sub(r"\bSTA\b", "SANTA", v)
    v = re.sub(r"\bSTA\.\b", "SANTA", v)
    v = re.sub(r"\bSTO\b", "SANTO", v)
    v = re.sub(r"\bSTO\.\b", "SANTO", v)
    v = re.sub(r"\bS\s+JOAO\b", "SAO JOAO", v)
    v = re.sub(r"\bS\s+JOSE\b", "SAO JOSE", v)
    v = re.sub(r"\s+", " ", v).strip()
    return v.title()

def load_comarcas_mapping():
    json_path = os.path.join(get_documents_dir(), "depara_comarcas.json")
    mapping = {}
    if os.path.exists(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f: data = json.load(f)
            if isinstance(data, dict):
                for city_key, values in data.items():
                    city = clean_municipio(city_key).upper()
                    if isinstance(values, dict):
                        mapping[(city, str(values.get("uf", "")).strip().upper())] = str(values.get("nome_comarca", "")).strip()
                    else:
                        mapping[(city, "")] = str(values).strip()
            elif isinstance(data, list):
                for item in data:
                    city = str(item.get("cidade", item.get("municipio", ""))).strip().upper()
                    uf = str(item.get("uf", "")).strip().upper()
                    if city: mapping[(clean_municipio(city).upper(), uf)] = str(item.get("nome_comarca", "")).strip()
        except Exception: pass
    return mapping

def load_instituicao_financeira():
    json_path = os.path.join(get_documents_dir(), "lista_instituicao_financeira.json")
    map_res = {}
    if os.path.exists(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, list):
                for item in data:
                    doc = str(item.get("doc", "")).strip()
                    if doc: map_res[doc.zfill(8)[:8]] = str(item.get("tipo", "BANCO"))
        except Exception: pass
    return map_res

def load_entes_publicos():
    json_path = os.path.join(get_documents_dir(), "lista_entes_publicos.json")
    map_res = {}
    if os.path.exists(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, list):
                for item in data:
                    doc = str(item.get("doc", "")).strip()
                    if doc: map_res[doc.zfill(8)[:8]] = str(item.get("tipo", "ADMIN_PUBLICA"))
        except Exception: pass
    return map_res

def load_mercados_incra():
    json_path = os.path.join(get_documents_dir(), "mercados_incra.json")
    data = []
    if os.path.exists(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                data = json.load(f)
        except Exception: pass
    return data

def load_preco_mercados_incra():
    json_path = os.path.join(get_documents_dir(), "preco_mercados_incra.json")
    data = []
    if os.path.exists(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                data = json.load(f)
        except Exception: pass
    return data

def calcular_interesse(row) -> int:
    classe = str(row.get("TP_CLASSE_PROCESSO", "")).upper().strip()
    if not classe or classe == "N ENCONTRADO" or "EMBARGO" in classe or "APELACAO" in classe: return 0
    if "COBRANCA" in classe or "FALENCIA" in classe or "MONITORIA" in classe: return 1
    if "BUSCA" in classe and "APREENSAO" in classe: return 1
    if "RECUPERACAO" in classe and "JUDICIAL" in classe: return 1
    if "CUMPRIMENTO" in classe and "SENTENCA" in classe: return 1
    if "EXECUCAO" in classe and "CRIMINAL" in classe: return 0
    if "EXECUCAO" in classe and "FISCAL" in classe: return 0
    if "EXECUCAO" in classe and "EMBARGO" in classe: return 0
    if "EXECUCAO" in classe: return 1
    return 0

def calcular_produto(row) -> str:
    classe = str(row.get("TP_CLASSE_PROCESSO", "")).upper().strip()
    if classe == "N ENCONTRADO": return "N ENCONTRADO"
    elif "FALENCIA" in classe: return "FALENCIA"
    elif classe == "RECUPERACAO JUDICIAL": return "REC JUDICIAL"
    else: return "NPL"

def classificar_parte(row, exclusao_map=None) -> tuple[str, str]:
    if exclusao_map is None: exclusao_map = {}
    doc = str(row.get("NR_DOCUMENTO_TRATADO", "")).strip()
    polo = str(row.get("TP_POLO_PROCESSUAL", "")).strip().upper()
    produto = str(row.get("PRODUTO", "")).strip().upper()
    relacao = str(row.get("DS_RELACAO", "")).strip().upper()

    if not doc: return "Descarte", "Documento ausente"
    if len(doc) == 14 and doc[:8] in exclusao_map: return "Descarte", f"Parte Inválida - {exclusao_map[doc[:8]]}"
    if polo not in ("PASSIVO", "ATIVO"): return "Descarte", f"Parte Indireta - POLO {polo}"
    if produto == "REC JUDICIAL" and polo == "PASSIVO": return "Descarte", "Polo Passivo de Recuperação Judicial"
    if produto == "NPL" and polo == "ATIVO": return "Descarte", "Polo Ativo de NPL"
    if produto == "FALENCIA" and polo == "ATIVO": return "Descarte", "Polo Ativo de Falencia"
    if produto == "REC JUDICIAL" and relacao not in ("AUTOR", "AUTORA", "REQUERENTE"): return "Descarte", f"{relacao} em caso de RJ"
    if produto == "FALENCIA" and relacao not in ("FALIDA", "FALIDO", "REU", "REQUERIDA", "REQUERIDO"): return "Descarte", f"{relacao} em caso de FALENCIA"
    if produto == "NPL" and relacao not in ("EXECUTADA", "EXECUTADO", "REU", "REQUERIDA", "REQUERIDO"): return "Descarte", f"{relacao} em caso de NPL"
    if produto == "N ENCONTRADO": return "Descarte", "Processo Indefinido"

    return "Parte Válida", "Parte Relevante"

def padronizar_cnj_20(x) -> str:
    x = str(x)
    return ("0" * 20 + x)[-20:] if 13 <= len(x) < 20 else x


def tratar_data_distribuicao_row(cnj, dt_orig, valido=True):
    cnj = str(cnj)
    ano_cnj = cnj[9:13] if len(cnj) == 20 else None
    try:
        ano_cnj_int = int(ano_cnj)
    except Exception:
        ano_cnj_int = None
    hoje = pd.Timestamp.now()
    if pd.isna(dt_orig):
        if valido and ano_cnj_int is not None:
            try:
                nova_dt = pd.Timestamp(year=ano_cnj_int, month=7, day=1)
                if nova_dt <= hoje:
                    return nova_dt, 1
            except Exception:
                pass
        return pd.NaT, 0
    else:
        if ano_cnj_int is not None and getattr(dt_orig, 'year', None) != ano_cnj_int:
            try:
                if dt_orig.month == 2 and dt_orig.day == 29 and not pd.Timestamp(year=ano_cnj_int, month=1, day=1).is_leap_year:
                    nova_dt = dt_orig.replace(year=ano_cnj_int, day=28)
                else:
                    nova_dt = dt_orig.replace(year=ano_cnj_int)
                if nova_dt <= hoje:
                    return nova_dt, 1
                else:
                    return dt_orig, 0
            except Exception:
                return dt_orig, 0
        return dt_orig, 0


MACROS_TARGET_INCRA = {
    "geral": "GERAL",
    "agricola": "AGRICOLA",
    "pecuaria": "PECUARIA",
    "floresta": "FLORESTA",
    "exp_mista": "EXPLORACAO MISTA",
}

def construir_price_dict_incra(norm_func):
    raw_precos = load_preco_mercados_incra()
    df_precos = pd.DataFrame(raw_precos)
    price_dict = {}
    if not df_precos.empty:
        df_precos["macro_norm"] = df_precos["macro_tipologia"].apply(norm_func)
        df_precos["vti_por_ha"] = pd.to_numeric(df_precos["vti_por_ha"], errors="coerce").fillna(0)
        df_precos["vtn_por_ha"] = pd.to_numeric(df_precos["vtn_por_ha"], errors="coerce").fillna(0)
        agg = df_precos.groupby(["codigo_uf_numero", "macro_norm"]).median(numeric_only=True).reset_index()
        for _, r in agg.iterrows():
            code = str(r["codigo_uf_numero"]).strip()
            price_dict.setdefault(code, {})[r["macro_norm"]] = {
                "vti": float(r["vti_por_ha"]),
                "vtn": float(r["vtn_por_ha"]),
            }
    return price_dict


def aplicar_precos_incra_row(row, area_col, price_dict):
    code = str(row.get("codigo_mercado", ""))
    area = pd.to_numeric(row.get(area_col, 0), errors="coerce")
    if pd.isna(area):
        area = 0.0
    res = {}
    for k, macro_norm in MACROS_TARGET_INCRA.items():
        if code in price_dict and macro_norm in price_dict[code]:
            res[f"vti_{k}"] = price_dict[code][macro_norm]["vti"] * area
            res[f"vtn_{k}"] = price_dict[code][macro_norm]["vtn"] * area
        else:
            res[f"vti_{k}"] = 0.0
            res[f"vtn_{k}"] = 0.0
    return pd.Series(res)

class ScreeningApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.app_config = load_app_config()
        self.title(APP_TITLE)
        
        if requests:
            try:
                resp_icon = requests.get(ICON_URL, timeout=5)
                if resp_icon.status_code == 200:
                    icon_img = Image.open(BytesIO(resp_icon.content))
                    icon_photo = ImageTk.PhotoImage(icon_img)
                    self.iconphoto(False, icon_photo)
            except Exception:
                pass

        self.geometry("1100x680")
        self.minsize(1050, 650)
        self.is_dark_mode = True

        self.configure(fg_color=THEME["bg_main"])

        self.sidebar_frame = ctk.CTkFrame(self, width=250, fg_color=THEME["sidebar"], corner_radius=0)
        self.sidebar_frame.pack(side="left", fill="y")
        self.sidebar_frame.pack_propagate(False)

        self.content_frame = ctk.CTkFrame(self, corner_radius=0, fg_color="transparent")
        self.content_frame.pack(side="right", fill="both", expand=True)

        self.history = {"m1": {}, "m2": {}, "m3": {}, "m4": {}, "m5": {}}
        self.states = {
            "m1": self._create_module_state(fields=["CNJ", "Parte", "Valor Causa", "Valor Atualizado"]),
            "m2": self._create_module_state(fields=["CNJ", "Parte", "Valor Causa", "Valor Atualizado"], needs_predictus=True),
            "m3": self._create_module_state(fields=["Documento Parte", "Caso", "Vl. Total Caso"], needs_predictus=True),
            "m4": self._create_module_state(fields=["Documento Parte", "Caso", "Nome Parte"], needs_predictus=True),
            # NOVO ESTADO DO MÓDULO 5
            "m5": self._create_module_state(fields=["CNJ", "Caso"], needs_predictus=True)
        }
        
        self.frames = {
            "m1": ctk.CTkScrollableFrame(self.content_frame, fg_color="transparent", corner_radius=0),
            "m2": ctk.CTkScrollableFrame(self.content_frame, fg_color="transparent", corner_radius=0),
            "m3": ctk.CTkScrollableFrame(self.content_frame, fg_color="transparent", corner_radius=0),
            "m4": ctk.CTkScrollableFrame(self.content_frame, fg_color="transparent", corner_radius=0),
            # NOVO FRAME DO MÓDULO 5
            "m5": ctk.CTkScrollableFrame(self.content_frame, fg_color="transparent", corner_radius=0)
        }

        self._build_sidebar()
        self._build_m1_ui()
        self._build_m2_ui()
        self._build_m3_ui()
        self._build_m4_ui()
        self._build_m5_ui()

        self.load_settings()
        self.show_frame("m1")

    def toggle_theme(self):
        self.is_dark_mode = not self.is_dark_mode
        if self.is_dark_mode:
            ctk.set_appearance_mode("Dark")
            self.btn_theme.configure(text="   ☀️ Modo Claro")
        else:
            ctk.set_appearance_mode("Light")
            self.btn_theme.configure(text="   🌙 Modo Escuro")

    def _create_module_state(self, fields, needs_predictus=False):
        state = {
            "file_path": tk.StringVar(value=""),
            "portfolio_name": tk.StringVar(value=""),
            "mapping": {f: {"sheet": tk.StringVar(value=""), "col": tk.StringVar(value="")} for f in fields},
            "input_sheet": tk.StringVar(value=""),
            "sheet_cols": {},
            "sheet_map": {},
            "status": tk.StringVar(value="Aguardando seleção de arquivos..."),
            "lbl_dup": tk.StringVar(value="Duplicidades (Origem): -"),
            "melhor_valor": tk.StringVar(value="Cedente"),
            "origem_nome_parte": tk.StringVar(value="Cedente"),
            "ancoragem_cambial": tk.StringVar(value="USD"),
            "last_df": None
        }
        if needs_predictus:
            state["predictus_path"] = tk.StringVar(value="")
        return state

    def _build_sidebar(self):
        logo_carregada = False
        if requests:
            try:
                response = requests.get(LOGO_URL, timeout=5)
                if response.status_code == 200:
                    img_data = response.content
                    image = Image.open(BytesIO(img_data))
                    orig_w, orig_h = image.size
                    target_w = 180
                    target_h = int(orig_h * (target_w / orig_w))
                    
                    logo_image = ctk.CTkImage(light_image=image, dark_image=image, size=(target_w, target_h))
                    self.lbl_title = ctk.CTkLabel(self.sidebar_frame, text="", image=logo_image)
                    logo_carregada = True
            except Exception:
                pass
                
        if not logo_carregada:
            self.lbl_title = ctk.CTkLabel(self.sidebar_frame, text="ENFORCE", text_color="#ffffff", font=get_font(24, "bold"))
            
        self.lbl_title.pack(pady=(35, 35))

        btn_args = {
            "fg_color": "transparent", "hover_color": THEME["sidebar_hover"], 
            "text_color": "#ffffff", "anchor": "w", "font": get_font(13), 
            "height": 45, "corner_radius": 0
        }
        
        self.btn_m1 = ctk.CTkButton(self.sidebar_frame, text="   1. Tratamento Cedente", command=lambda: self.show_frame("m1"), **btn_args)
        self.btn_m1.pack(fill="x")
        self.btn_m2 = ctk.CTkButton(self.sidebar_frame, text="   2. Cedente x Predictus", command=lambda: self.show_frame("m2"), **btn_args)
        self.btn_m2.pack(fill="x")
        self.btn_m3 = ctk.CTkButton(self.sidebar_frame, text="   3. Devedores360", command=lambda: self.show_frame("m3"), **btn_args)
        self.btn_m3.pack(fill="x")
        self.btn_m4 = ctk.CTkButton(self.sidebar_frame, text="   4. Tratamento Dataself", command=lambda: self.show_frame("m4"), **btn_args)
        self.btn_m4.pack(fill="x")
        self.btn_m5 = ctk.CTkButton(self.sidebar_frame, text="   5. Tratamento FWJ", command=lambda: self.show_frame("m5"), **btn_args)
        self.btn_m5.pack(fill="x")
        # Lembre-se de adicionar self.btn_m5 na lista self.nav_btns no final da função!
        
        self.spacer_lbl = ctk.CTkFrame(self.sidebar_frame, fg_color="transparent")
        self.spacer_lbl.pack(expand=True, fill="both")
        
        self.btn_config = ctk.CTkButton(self.sidebar_frame, text="   ⚙ Configurações", command=self.open_config, **btn_args)
        self.btn_config.pack(fill="x")
        self.btn_theme = ctk.CTkButton(self.sidebar_frame, text="   ☀️ Modo Claro" if self.is_dark_mode else "   🌙 Modo Escuro", command=self.toggle_theme, **btn_args)
        self.btn_theme.pack(fill="x", pady=(0, 20))
        
        self.nav_btns = [self.btn_m1, self.btn_m2, self.btn_m3, self.btn_m4, self.btn_m5, self.btn_config, self.btn_theme]

    def show_frame(self, frame_name):
        for btn in self.nav_btns:
            btn.configure(fg_color="transparent", font=get_font(13))

        btn_active = getattr(self, f"btn_{frame_name}", None)
        if btn_active and btn_active in self.nav_btns:
            btn_active.configure(fg_color=THEME["sidebar_hover"], font=get_font(13, "bold"))

        for f in self.frames.values(): 
            f.pack_forget()
        self.frames[frame_name].pack(fill="both", expand=True)

        path = self.states[frame_name]["file_path"].get()
        if path and os.path.exists(path) and not self.states[frame_name]["sheet_cols"]:
            self.load_workbook_metadata_thread(frame_name, auto_map=True)

    def create_card(self, parent, title):
        card = ctk.CTkFrame(parent, corner_radius=8, fg_color=THEME["bg_card"], border_width=1, border_color=THEME["border"])
        card.pack(fill="x", padx=20, pady=(15, 0))
        if title:
            ctk.CTkLabel(card, text=title, font=get_font(14, "bold"), text_color=THEME["text_heading"]).grid(row=0, column=0, columnspan=4, sticky="w", padx=16, pady=(16, 8))
        return card
    
    def create_primary_btn(self, parent, text, command):
        return ctk.CTkButton(parent, text=text, command=command, font=get_font(12, "bold"), fg_color=THEME["primary"], hover_color=THEME["primary_hover"], height=36)
        
    def create_secondary_btn(self, parent, text, command, width=120):
        return ctk.CTkButton(parent, text=text, command=command, font=get_font(12), fg_color=THEME["secondary"], hover_color=THEME["secondary_hover"], text_color=THEME["secondary_text"], height=36, width=width)

    def open_config(self):
        win = ctk.CTkToplevel(self)
        win.title("Configurações")
        win.geometry("520x640")
        win.attributes("-topmost", True)
        win.configure(fg_color=THEME["bg_main"])
        
        ctk.CTkLabel(win, text="Gerenciar Carteiras", font=get_font(16, "bold"), text_color=THEME["text_heading"]).pack(pady=(20, 10))
        
        f1 = ctk.CTkFrame(win, fg_color="transparent")
        f1.pack(fill="x", padx=30)
        
        cb_mod = ctk.CTkComboBox(f1, values=["m1", "m2", "m3", "m4", "m5"], state="readonly", width=80, font=get_font(12), dropdown_font=get_font(12))
        cb_mod.grid(row=0, column=0, padx=5)
        cb_mod.set("m1")
        
        cb_cart = ctk.CTkComboBox(f1, state="readonly", width=230, font=get_font(12), dropdown_font=get_font(12))
        cb_cart.grid(row=0, column=1, padx=5)
        
        def update_cart_list(*args):
            mod = cb_mod.get()
            carts = list(self.history.get(mod, {}).keys())
            cb_cart.configure(values=carts)
            if carts: cb_cart.set(carts[0])
            else: cb_cart.set("")
        
        cb_mod.configure(command=update_cart_list)
        update_cart_list()
        
        def del_cart():
            mod = cb_mod.get()
            cart = cb_cart.get()
            if cart and cart in self.history.get(mod, {}):
                del self.history[mod][cart]
                try:
                    with open(self.get_settings_path(mod), "w", encoding="utf-8") as f:
                        json.dump(self.history[mod], f, indent=4)
                    update_cart_list()
                    cb_main = getattr(self, f"{mod}_cb_portfolio")
                    cb_main.configure(values=list(self.history[mod].keys()))
                    messagebox.showinfo("Sucesso", f"Carteira {cart} removida de {mod}.")
                except Exception as e:
                    messagebox.showerror("Erro", str(e))
                    
        ctk.CTkButton(f1, text="Deletar", command=del_cart, width=80, font=get_font(12, "bold"), fg_color=THEME["danger"], hover_color=THEME["danger_hover"]).grid(row=0, column=2, padx=5)
        ctk.CTkFrame(win, height=1, fg_color=THEME["border"]).pack(fill="x", pady=25, padx=30)
        ctk.CTkLabel(win, text="Metadados (Comarcas e Exclusão)", font=get_font(16, "bold"), text_color=THEME["text_heading"]).pack(pady=(0, 10))
        
        def export_meta():
            docs = get_documents_dir()
            dls = os.path.join(os.path.expanduser('~'), 'Downloads')
            files = [
                "depara_comarcas.json",
                "lista_instituicao_financeira.json",
                "lista_entes_publicos.json",
                "mercados_incra.json",
                "preco_mercados_incra.json"
            ]
            out_zip = os.path.join(dls, "metadados_enforce.zip")
            try:
                with zipfile.ZipFile(out_zip, 'w') as zf:
                    for file_name in files:
                        f_path = os.path.join(docs, file_name)
                        if os.path.exists(f_path):
                            zf.write(f_path, arcname=file_name)
                messagebox.showinfo("Sucesso", f"Arquivos exportados para:\n{out_zip}")
            except Exception as e:
                messagebox.showerror("Erro", f"Erro ao exportar: {e}")
                
        self.create_secondary_btn(win, "Exportar JSONs (.zip) para Downloads", export_meta, width=280).pack(pady=8)
        
        def import_meta():
            zpath = filedialog.askopenfilename(title="Selecione o .zip", filetypes=[("ZIP", "*.zip")])
            if zpath:
                docs = get_documents_dir()
                try:
                    with zipfile.ZipFile(zpath, 'r') as zf:
                        zf.extractall(docs)
                    messagebox.showinfo("Sucesso", "Metadados importados com sucesso!")
                except Exception as e:
                    messagebox.showerror("Erro", f"Erro ao importar: {e}")
                    
        self.create_secondary_btn(win, "Importar JSONs (.zip)", import_meta, width=280).pack(pady=8)

        ctk.CTkFrame(win, height=1, fg_color=THEME["border"]).pack(fill="x", pady=25, padx=30)
        ctk.CTkLabel(win, text="Pasta de Resultados", font=get_font(16, "bold"), text_color=THEME["text_heading"]).pack(pady=(0, 10))
        out_var = tk.StringVar(value=self.app_config.get("output_dir", ""))
        f_out = ctk.CTkFrame(win, fg_color="transparent")
        f_out.pack(fill="x", padx=30)
        ctk.CTkEntry(f_out, textvariable=out_var, width=300, font=get_font(12), height=32).grid(row=0, column=0, padx=5, sticky="we")
        def pick_output():
            d = filedialog.askdirectory(title="Selecione a pasta de resultados")
            if d:
                out_var.set(d)
                self.app_config["output_dir"] = d
                save_app_config(self.app_config)
                messagebox.showinfo("Sucesso", f"Pasta de resultados definida:\n{d}")
        ctk.CTkButton(f_out, text="Selecionar pasta...", command=pick_output, width=140, font=get_font(12, "bold"), fg_color=THEME["primary"], hover_color=THEME["primary_hover"]).grid(row=0, column=1, padx=5)
        f_out.columnconfigure(0, weight=1)

    def get_settings_path(self, mod):
        docs = get_documents_dir()
        return os.path.join(docs, f"enforce_screening_settings_{mod}.json")

    def save_settings(self, mod):
        state = self.states[mod]
        port_name = state["portfolio_name"].get().strip()
        if not port_name: return

        config = {
            "file_path": state["file_path"].get(),
            "input_sheet": state["input_sheet"].get(),
            "mapping": {f: {"sheet": m["sheet"].get(), "col": m["col"].get()} for f, m in state["mapping"].items()}
        }
        # Adicionado o m5 para salvar o predictus_path
        if mod in ["m2", "m3", "m4", "m5"]: config["predictus_path"] = state["predictus_path"].get()
            
        self.history[mod][port_name] = config
        cb = getattr(self, f"{mod}_cb_portfolio")
        keys = list(self.history[mod].keys())
        cb.configure(values=keys)

        try:
            with open(self.get_settings_path(mod), "w", encoding="utf-8") as f:
                json.dump(self.history[mod], f, indent=4)
        except Exception: pass

    def load_settings(self):
        # Adicionado o m5 no loop de inicialização
        for mod in ["m1", "m2", "m3", "m4", "m5"]:
            path = self.get_settings_path(mod)
            if os.path.exists(path):
                try:
                    with open(path, "r", encoding="utf-8") as f:
                        data = json.load(f)
                    self.history[mod] = data
                    cb = getattr(self, f"{mod}_cb_portfolio")
                    keys = list(self.history[mod].keys())
                    cb.configure(values=keys)

                    if keys:
                        self.states[mod]["portfolio_name"].set(keys[-1])
                        self.on_portfolio_selected(mod, keys[-1])
                except Exception: pass

    def on_portfolio_selected(self, mod, event=None):
        port_name = self.states[mod]["portfolio_name"].get().strip()
        if port_name in self.history[mod]:
            data = self.history[mod][port_name]
            
            self.states[mod]["file_path"].set(data.get("file_path", ""))
            self.states[mod]["input_sheet"].set(data.get("input_sheet", ""))
            
            # --- CORREÇÃO: Adicionado 'm5' na lista para carregar o caminho do Framework ---
            if mod in ["m2", "m3", "m4", "m5"]: 
                self.states[mod]["predictus_path"].set(data.get("predictus_path", ""))
            
            if "mapping" in data:
                for field, m_data in data["mapping"].items():
                    if field in self.states[mod]["mapping"]:
                        self.states[mod]["mapping"][field]["sheet"].set(m_data.get("sheet", ""))
                        self.states[mod]["mapping"][field]["col"].set(m_data.get("col", ""))
            
            path = self.states[mod]["file_path"].get()
            if path and os.path.exists(path):
                self.load_workbook_metadata_thread(mod, auto_map=True)

    def set_module_status(self, mod, msg: str):
        self.states[mod]["status"].set(msg)
        self.update_idletasks()

    def on_pick_file(self, mod):
        path = filedialog.askopenfilename(title="Selecione a base", filetypes=[("Excel", "*.xlsx *.xls")])
        if path:
            self.states[mod]["file_path"].set(path)
            self.set_module_status(mod, "Arquivo selecionado. Carregando abas...")
            self.load_workbook_metadata_thread(mod)

    def on_pick_predictus(self, mod):
        paths = filedialog.askopenfilenames(title="Selecione as bases (Excel .xlsx / .xls)", filetypes=[("Excel", "*.xlsx *.xls")])
        if paths:
            path_str = " ; ".join(paths)
            self.states[mod]["predictus_path"].set(path_str)
            self.set_module_status(mod, f"{len(paths)} arquivo(s) selecionado(s).")

    def on_pick_predictus_m4(self):
        paths = filedialog.askopenfilenames(title="Selecione as bases Robôs (Excel .xlsx)", filetypes=[("Excel", "*.xlsx")])
        if paths:
            path_str = " ; ".join(paths)
            self.states["m4"]["predictus_path"].set(path_str)
            self.set_module_status("m4", f"{len(paths)} arquivos Robôs selecionados.")

    def load_workbook_metadata_thread(self, mod, auto_map=False):
        progress = getattr(self, f"{mod}_progress")
        def worker():
            try:
                progress.start()
                self._load_workbook_metadata(mod, self.states[mod]["file_path"].get())
                self.after(0, lambda: self._apply_metadata_to_ui(mod, auto_map))
                self.after(0, lambda: self.set_module_status(mod, "Abas carregadas. Faça o mapeamento."))
            except Exception:
                self.after(0, lambda: self.set_module_status(mod, "Erro ao carregar arquivo."))
            finally:
                self.after(0, progress.stop)
                self.after(0, lambda: progress.set(0))
        threading.Thread(target=worker, daemon=True).start()

    def _load_workbook_metadata(self, mod, path: str):
        self.states[mod]["sheet_cols"].clear()
        self.states[mod]["sheet_map"].clear()
        wb = load_workbook(filename=path, read_only=True, data_only=True)
        try:
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                first_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
                if first_row is None: first_row = ()
                display_list = []
                display_to_letter = {}
                seen = {}
                for idx, v in enumerate(first_row, start=1):
                    letter = get_column_letter(idx)
                    header = "" if v is None else str(v).strip()
                    if not header: header = f"COL_{letter}"
                    key = header
                    if key in seen: display = f"{header} [{letter}]"
                    else: display = header
                    seen[key] = seen.get(key, 0) + 1
                    display_list.append(display)
                    display_to_letter[display] = letter
                self.states[mod]["sheet_cols"][sheet_name] = display_list
                self.states[mod]["sheet_map"][sheet_name] = display_to_letter
        finally:
            wb.close()

    def _apply_metadata_to_ui(self, mod, auto_map=False):
        state = self.states[mod]
        widgets = getattr(self, f"{mod}_widgets")
        sheets = list(state["sheet_cols"].keys())
        sheet_cb = getattr(self, f"{mod}_sheet_cb")
        sheet_cb.configure(values=sheets)

        port_name = state["portfolio_name"].get().strip()
        saved_cfg = self.history.get(mod, {}).get(port_name, {}) if auto_map else {}
        saved_map = saved_cfg.get("mapping", {})
        saved_sheet = saved_cfg.get("input_sheet", "")
        if not saved_sheet and saved_map:
            for fld in saved_map:
                s = saved_map.get(fld, {}).get("sheet", "")
                if s:
                    saved_sheet = s
                    break

        if saved_sheet in sheets:
            state["input_sheet"].set(saved_sheet)
            cols = state["sheet_cols"].get(saved_sheet, [])
            for field in widgets:
                ccb = widgets[field]["col_cb"]
                ccb.configure(values=cols, state="readonly" if cols else "disabled")
                state["mapping"][field]["sheet"].set(saved_sheet)
                saved_col = saved_map.get(field, {}).get("col", "")
                if saved_col in cols:
                    state["mapping"][field]["col"].set(saved_col)
                else:
                    state["mapping"][field]["col"].set("")
        else:
            state["input_sheet"].set("")
            for field in widgets:
                ccb = widgets[field]["col_cb"]
                ccb.configure(values=[], state="disabled")
                state["mapping"][field]["sheet"].set("")
                state["mapping"][field]["col"].set("")

    def on_input_sheet_selected(self, val, mod):
        state = self.states[mod]
        sheet = state["input_sheet"].get()
        cols = state["sheet_cols"].get(sheet, [])
        widgets = getattr(self, f"{mod}_widgets")
        for field in widgets:
            ccb = widgets[field]["col_cb"]
            ccb.configure(values=cols)
            state["mapping"][field]["sheet"].set(sheet)
            state["mapping"][field]["col"].set("")
            ccb.configure(state="readonly" if cols else "disabled")

    def clear_field(self, mod, field: str):
        self.states[mod]["mapping"][field]["col"].set("")

    def validate_mapping(self, mod):
        if not self.app_config.get("output_dir") or not os.path.isdir(self.app_config.get("output_dir", "")):
            messagebox.showwarning("Configuração necessária", "Nenhuma pasta de resultados foi configurada.\n\nVá em Configurações e selecione a pasta onde os arquivos serão salvos.")
            self.open_config()
            return False

        errors = []
        state = self.states[mod]

        if not state["file_path"].get(): errors.append("- Arquivo 1 não selecionado")
        # Adicionado o m5 na obrigatoriedade do segundo arquivo
        if mod in ["m2", "m3", "m4", "m5"] and not state["predictus_path"].get(): errors.append("- Arquivo 2 não selecionado")
        if not state["portfolio_name"].get().strip(): errors.append("- Nome da carteira: obrigatório")
        if not state["input_sheet"].get(): errors.append("- Aba da base de entrada: obrigatória")

        required_cols = {"m1": ["CNJ"], "m2": ["CNJ"], "m3": ["Documento Parte"], "m4": ["Documento Parte"], "m5": ["CNJ"]}
        for field in required_cols.get(mod, []):
            m = state["mapping"].get(field)
            if m and not m["col"].get():
                errors.append(f"- {field}: coluna obrigatória")

        if errors:
            messagebox.showwarning("Incompleto", "Corrija antes de extrair:\n\n" + "\n".join(errors))
            return False
        return True

    def clear_all(self, mod):
        state = self.states[mod]
        state["file_path"].set("")
        state["portfolio_name"].set("")
        state["last_df"] = None  
        # Adicionado o m5 para limpar o segundo caminho
        if mod in ["m2", "m3", "m4", "m5"]: state["predictus_path"].set("")
        state["lbl_dup"].set("Duplicidades (Origem): -")
        state["input_sheet"].set("")
        state["sheet_cols"].clear()
        state["sheet_map"].clear()
        sheet_cb = getattr(self, f"{mod}_sheet_cb", None)
        if sheet_cb is not None: sheet_cb.configure(values=[])
        widgets = getattr(self, f"{mod}_widgets")
        for field, m in state["mapping"].items():
            m["sheet"].set("")
            m["col"].set("")
            widgets[field]["col_cb"].configure(values=[], state="disabled")
        self.set_module_status(mod, "Todos os campos foram limpos.")

    def fetch_inpc(self):
        if requests is None: return None, "Biblioteca 'requests' não instalada."
        url = "https://api.bcb.gov.br/dados/serie/bcdata.sgs.188/dados?formato=json"
        headers = {"User-Agent": "Mozilla/5.0"}
        max_tentativas = 3
        ultimo_erro = ""
        for tentativa in range(max_tentativas):
            try:
                resp = requests.get(url, headers=headers, timeout=30)
                resp.raise_for_status()
                df = pd.DataFrame(resp.json())
                df['data'] = pd.to_datetime(df['data'], format='%d/%m/%Y')
                df['valor'] = df['valor'].astype(float)
                df = df.sort_values('data')
                df['fator'] = 1 + (df['valor'] / 100.0)
                df['fator_acum'] = df['fator'].cumprod()
                df['mes_ano'] = df['data'].dt.to_period('M')
                return df.set_index('mes_ano')['fator_acum'], ""
            except Exception as e:
                ultimo_erro = str(e)
                if tentativa < max_tentativas - 1: time.sleep(2)
        return None, f"Falha. Último erro: {ultimo_erro}"

    def build_output_path(self, mod) -> str:
        state = self.states[mod]
        folder = self.app_config.get("output_dir", "")
        if not folder or not os.path.isdir(folder):
            folder = get_documents_dir()
        carteira = re.sub(r'[<>:"/\\|?*]+', "_", state["portfolio_name"].get().strip()).strip("_")
        dstr = dt.datetime.now().strftime("%Y%m%d_%H-%M")
        subf = os.path.join(folder, f"{carteira}_SEO")
        os.makedirs(subf, exist_ok=True)
        prefix = {"m1": "Solicitacao_CNJs", "m2": "Screening_Full", "m3": "Devedores360", "m4": "Dataself", "m5": "Tratamento_FWJ"}[mod]
        return os.path.join(subf, f"{dstr}_{prefix}_{carteira}.xlsx")

    def _build_m1_ui(self):
        parent = self.frames["m1"]
        state = self.states["m1"]

        top = self.create_card(parent, "1) Entrada de arquivo")
        
        ctk.CTkLabel(top, text="Nome da carteira:", font=get_font(12), text_color=THEME["text_main"]).grid(row=1, column=0, sticky="w", padx=16, pady=8)
        self.m1_cb_portfolio = ctk.CTkComboBox(top, variable=state["portfolio_name"], width=300, font=get_font(12), dropdown_font=get_font(12), command=lambda v: self.on_portfolio_selected("m1", v))
        self.m1_cb_portfolio.grid(row=1, column=1, sticky="w", padx=10, pady=8)
        self.m1_cb_portfolio.bind("<Return>", lambda e: self.on_portfolio_selected("m1", e))

        ctk.CTkLabel(top, text="Base Cedente (.xlsx):", font=get_font(12), text_color=THEME["text_main"]).grid(row=2, column=0, sticky="w", padx=16, pady=(8, 16))
        ctk.CTkEntry(top, textvariable=state["file_path"], width=400, font=get_font(12), height=32).grid(row=2, column=1, sticky="we", padx=10, pady=(8, 16))
        self.create_secondary_btn(top, "Selecionar arquivo...", lambda: self.on_pick_file("m1")).grid(row=2, column=2, padx=16, pady=(8, 16))
        top.columnconfigure(1, weight=1)

        mid = self.create_card(parent, "2) Mapeamento de campos da Base Cedente")

        ctk.CTkLabel(mid, text="Aba da base (única):", font=get_font(12, "bold"), text_color=THEME["text_main"]).grid(row=1, column=0, sticky="w", padx=16, pady=(6, 10))
        self.m1_sheet_cb = ctk.CTkComboBox(mid, variable=state["input_sheet"], state="readonly", values=[], font=get_font(12), dropdown_font=get_font(12), height=32, command=lambda v, m="m1": self.on_input_sheet_selected(v, m))
        self.m1_sheet_cb.grid(row=1, column=1, columnspan=2, sticky="we", padx=10, pady=(6, 10))

        for j, h in enumerate(["Campo", "Coluna (linha A)", ""]):
            ctk.CTkLabel(mid, text=h, font=get_font(12, "bold"), text_color=THEME["text_main"]).grid(row=2, column=j, sticky="w", padx=16, pady=6)

        m1_obrigatorios = ["CNJ"]
        self.m1_widgets = {}
        for i, field in enumerate(["CNJ", "Parte", "Valor Causa", "Valor Atualizado"], start=3):
            obrig = field in m1_obrigatorios
            lbl_txt = f"{field} *" if obrig else field
            lbl_color = THEME["danger"] if obrig else THEME["text_main"]
            ctk.CTkLabel(mid, text=lbl_txt, font=get_font(12, "bold" if obrig else "normal"), text_color=lbl_color).grid(row=i, column=0, sticky="w", padx=16, pady=6)
            ccb = ctk.CTkComboBox(mid, variable=state["mapping"][field]["col"], state="disabled", values=[], font=get_font(12), dropdown_font=get_font(12), height=32)
            ccb.grid(row=i, column=1, sticky="we", padx=10, pady=6)
            self.create_secondary_btn(mid, "Limpar", lambda f=field, m="m1": self.clear_field(m, f), width=100).grid(row=i, column=2, sticky="e", padx=16, pady=6)
            self.m1_widgets[field] = {"col_cb": ccb}
        legenda_row = 3 + len(["CNJ", "Parte", "Valor Causa", "Valor Atualizado"])
        ctk.CTkLabel(mid, text="* campo obrigatório", font=get_font(11), text_color=THEME["danger"]).grid(row=legenda_row, column=0, columnspan=3, sticky="w", padx=16, pady=(4, 14))
        mid.columnconfigure(1, weight=1)

        bottom = ctk.CTkFrame(parent, fg_color="transparent")
        bottom.pack(fill="both", expand=True, padx=20, pady=(15, 20))
        
        actions = ctk.CTkFrame(bottom, corner_radius=8, fg_color=THEME["bg_card"], border_width=1, border_color=THEME["border"])
        actions.pack(fill="x", pady=(0, 15))
        ctk.CTkLabel(actions, text="3) Processamento", font=get_font(14, "bold"), text_color=THEME["text_heading"]).grid(row=0, column=0, columnspan=5, sticky="w", padx=16, pady=(16,8))

        self.m1_progress = ctk.CTkProgressBar(actions, mode="indeterminate", progress_color=THEME["primary"][0])
        self.m1_progress.grid(row=1, column=0, sticky="we", padx=16, pady=(10, 20))
        self.m1_progress.set(0)

        self.create_primary_btn(actions, "Extrair e Salvar", self.run_extract_thread_m1).grid(row=1, column=1, padx=(0, 10), pady=(10, 20))
        self.create_secondary_btn(actions, "Limpar Tudo", lambda: self.clear_all("m1")).grid(row=1, column=2, padx=10, pady=(10, 20))
        self.create_secondary_btn(actions, "Copiar CNJs Válidos", self.copy_cnjs_m1).grid(row=1, column=3, padx=10, pady=(10, 20))

        ctk.CTkLabel(actions, textvariable=state["lbl_dup"], font=get_font(12, "bold"), text_color=THEME["highlight_text"]).grid(row=1, column=4, padx=16, pady=(10, 20), sticky="w")
        actions.columnconfigure(0, weight=1)
        
        ctk.CTkLabel(parent, textvariable=state["status"], anchor="w", font=get_font(12), text_color=THEME["text_main"], fg_color=THEME["status_bg"], corner_radius=5).pack(fill="x", padx=20, pady=(0, 20), ipady=6)

    def copy_cnjs_m1(self):
        df = self.states["m1"].get("last_df")
        if df is None or df.empty:
            messagebox.showwarning("Aviso", "Execute a extração primeiro.")
            return
        cnjs = df.loc[df["fl_processo_valido"] == 1, "cnj_final"].tolist()
        if not cnjs:
            messagebox.showinfo("Aviso", "Nenhum CNJ válido encontrado.")
            return
        self.clipboard_clear()
        self.clipboard_append("\n".join(cnjs))
        self.update() 
        messagebox.showinfo("Sucesso", f"{len(cnjs)} CNJs copiados!")

    def run_extract_thread_m1(self):
        if not self.validate_mapping("m1"): return
        self.save_settings("m1")
        def worker():
            try:
                self.m1_progress.start()
                self.set_module_status("m1", "Tratando CNJs...")
                df_final, df_raw = self.extract_m1()
                self.states["m1"]["last_df"] = df_final 
                out_path = self.build_output_m1(df_final, df_raw)
                self.set_module_status("m1", f"Concluído. Saída: {out_path}")
                messagebox.showinfo("Concluído", f"Arquivo gerado:\n{out_path}")
            except Exception as e:
                messagebox.showerror("Erro", str(e))
                self.set_module_status("m1", "Erro no processamento.")
            finally:
                self.m1_progress.stop()
                self.m1_progress.set(0)
        threading.Thread(target=worker, daemon=True).start()

    def extract_m1(self) -> tuple[pd.DataFrame, pd.DataFrame]:
        state = self.states["m1"]
        path = state["file_path"].get()
        series_map = {}
        max_len = 0
        
        sheet_cnj = state["mapping"]["CNJ"]["sheet"].get()
        df_raw = pd.DataFrame()
        if sheet_cnj:
            try:
                df_raw = pd.read_excel(path, sheet_name=sheet_cnj, dtype=str, keep_default_na=False, engine="openpyxl")
            except Exception: pass

        for field, m in state["mapping"].items():
            sheet = m["sheet"].get()
            col_display = m["col"].get()
            if not sheet or not col_display:
                series_map[field] = pd.Series(dtype=str)
                continue
            col_letter = state["sheet_map"][sheet][col_display]
            tmp = pd.read_excel(path, sheet_name=sheet, header=0, usecols=col_letter, dtype=str, keep_default_na=False, engine="openpyxl")
            s = tmp.iloc[:, 0].fillna("")
            series_map[field] = s
            max_len = max(max_len, len(s))

        for field in state["mapping"].keys():
            if field not in series_map or series_map[field].empty:
                series_map[field] = pd.Series([""] * max_len, dtype=str)

        base = {k: v.reindex(range(max_len)).fillna("") for k, v in series_map.items()}

        cnj_orig, cnj_trat, val_list, parte_orig, parte_trat = [], [], [], [], []
        for v in base["CNJ"].tolist():
            o, t, ok = tratar_cnj(v)
            cnj_orig.append(o); cnj_trat.append(t); val_list.append(ok)
        for v in base["Parte"].tolist():
            o, t = tratar_nome_parte(v)
            parte_orig.append(o); parte_trat.append(t)

        df_base = pd.DataFrame({
            "cnj_original": cnj_orig, "cnj_final": cnj_trat, "fl_processo_valido": val_list,
            "nm_parte_completo": parte_orig, "nm_parte_tratado": parte_trat,
            "vl_causa": base["Valor Causa"], "vl_causa_atualizado": base["Valor Atualizado"]
        })
        df_base["cnj_final"] = df_base["cnj_final"].astype(str)
        l_antes = len(df_base)
        df_base = df_base.groupby("cnj_final", as_index=False).max()
        l_depois = len(df_base)
        self.after(0, lambda q=(l_antes - l_depois): state["lbl_dup"].set(f"Duplicidades (Origem): {q} CNJs"))

        df_base["vl_causa"] = df_base["vl_causa"].apply(parse_br)
        df_base["vl_causa_atualizado"] = df_base["vl_causa_atualizado"].apply(parse_br)
        
        df_final = df_base[["cnj_final", "nm_parte_tratado", "fl_processo_valido", "vl_causa", "vl_causa_atualizado", "cnj_original", "nm_parte_completo"]]
        return df_final, df_raw

    def build_output_m1(self, df: pd.DataFrame, df_raw: pd.DataFrame) -> str:
        out_path = self.build_output_path("m1")
        wb = Workbook()
        
        ws1 = wb.active
        ws1.title = "Base Cedente"
        if not df_raw.empty:
            headers_raw = list(df_raw.columns)
            ws1.append([str(h) for h in headers_raw])
            for r, row in enumerate(df_raw.itertuples(index=False), 2):
                for c, val in enumerate(row, 1):
                    ws1.cell(r, c).value = "" if pd.isna(val) else str(val)
                    
        ws2 = wb.create_sheet(title="Lista CNJs")
        headers = list(df.columns)
        ws2.append(headers)

        for r, row in enumerate(df.itertuples(index=False), 2):
            for c, val in enumerate(row, 1):
                colname = headers[c-1]
                cell = ws2.cell(r, c)
                if colname in ("vl_causa", "vl_causa_atualizado"):
                    if pd.isna(val): cell.value = ""
                    else:
                        cell.value = float(val)
                        cell.number_format = '#,##0.00'
                else:
                    cell.value = "" if pd.isna(val) else str(val)
                    
        wb.save(out_path)
        return out_path

    def _build_m2_ui(self):
        parent = self.frames["m2"]
        state = self.states["m2"]

        top = self.create_card(parent, "1) Entrada de arquivos")

        ctk.CTkLabel(top, text="Nome da carteira:", font=get_font(12), text_color=THEME["text_main"]).grid(row=1, column=0, sticky="w", padx=16, pady=8)
        self.m2_cb_portfolio = ctk.CTkComboBox(top, variable=state["portfolio_name"], width=300, font=get_font(12), dropdown_font=get_font(12), command=lambda v: self.on_portfolio_selected("m2", v))
        self.m2_cb_portfolio.grid(row=1, column=1, sticky="w", padx=10, pady=8)
        self.m2_cb_portfolio.bind("<Return>", lambda e: self.on_portfolio_selected("m2", e))

        ctk.CTkLabel(top, text="Base Cedente (.xlsx):", font=get_font(12), text_color=THEME["text_main"]).grid(row=2, column=0, sticky="w", padx=16, pady=8)
        ctk.CTkEntry(top, textvariable=state["file_path"], width=400, font=get_font(12), height=32).grid(row=2, column=1, sticky="we", padx=10, pady=8)
        self.create_secondary_btn(top, "Selecionar arquivo...", lambda: self.on_pick_file("m2")).grid(row=2, column=2, padx=16, pady=8)

        ctk.CTkLabel(top, text="Base Predictus (.xlsx):", font=get_font(12), text_color=THEME["text_main"]).grid(row=3, column=0, sticky="w", padx=16, pady=(8, 16))
        ctk.CTkEntry(top, textvariable=state["predictus_path"], width=400, font=get_font(12), height=32).grid(row=3, column=1, sticky="we", padx=10, pady=(8, 16))
        self.create_secondary_btn(top, "Selecionar Predictus...", lambda: self.on_pick_predictus("m2")).grid(row=3, column=2, padx=16, pady=(8, 16))
        top.columnconfigure(1, weight=1)

        mid = self.create_card(parent, "2) Mapeamento de campos da Base Cedente")

        ctk.CTkLabel(mid, text="Aba da base (única):", font=get_font(12, "bold"), text_color=THEME["text_main"]).grid(row=1, column=0, sticky="w", padx=16, pady=(6, 10))
        self.m2_sheet_cb = ctk.CTkComboBox(mid, variable=state["input_sheet"], state="readonly", values=[], font=get_font(12), dropdown_font=get_font(12), height=32, command=lambda v, m="m2": self.on_input_sheet_selected(v, m))
        self.m2_sheet_cb.grid(row=1, column=1, columnspan=2, sticky="we", padx=10, pady=(6, 10))

        for j, h in enumerate(["Campo padrão", "Coluna (linha A)", ""]):
            ctk.CTkLabel(mid, text=h, font=get_font(12, "bold"), text_color=THEME["text_main"]).grid(row=2, column=j, sticky="w", padx=16, pady=6)

        m2_obrigatorios = ["CNJ"]
        self.m2_widgets = {}
        # Retornado ao padrão correto sem o "Caso"
        for i, field in enumerate(["CNJ", "Parte", "Valor Causa", "Valor Atualizado"], start=3):
            obrig = field in m2_obrigatorios
            lbl_txt = f"{field} *" if obrig else field
            lbl_color = THEME["danger"] if obrig else THEME["text_main"]
            ctk.CTkLabel(mid, text=lbl_txt, font=get_font(12, "bold" if obrig else "normal"), text_color=lbl_color).grid(row=i, column=0, sticky="w", padx=16, pady=6)
            ccb = ctk.CTkComboBox(mid, variable=state["mapping"][field]["col"], state="disabled", values=[], font=get_font(12), dropdown_font=get_font(12), height=32)
            ccb.grid(row=i, column=1, sticky="we", padx=10, pady=6)
            self.create_secondary_btn(mid, "Limpar", lambda f=field, m="m2": self.clear_field(m, f), width=100).grid(row=i, column=2, sticky="e", padx=16, pady=6)
            self.m2_widgets[field] = {"col_cb": ccb}

        legenda_row = 3 + len(["CNJ", "Parte", "Valor Causa", "Valor Atualizado"])
        ctk.CTkLabel(mid, text="* campo obrigatório", font=get_font(11), text_color=THEME["danger"]).grid(row=legenda_row, column=0, columnspan=3, sticky="w", padx=16, pady=(4, 10))

        row_idx = legenda_row + 1
        
        ctk.CTkLabel(mid, text="Hierarquia de Melhor Valor:", font=get_font(12, "bold"), text_color=THEME["text_main"]).grid(row=row_idx, column=0, sticky="w", padx=16, pady=(15, 5))
        self.m2_cb_melhor_valor = ctk.CTkComboBox(mid, variable=state["melhor_valor"], values=["Cedente", "Predictus"], state="readonly", width=200, font=get_font(12), dropdown_font=get_font(12), height=32)
        self.m2_cb_melhor_valor.grid(row=row_idx, column=1, sticky="w", padx=10, pady=(15, 5))
        if not state["melhor_valor"].get(): state["melhor_valor"].set("Cedente")

        ctk.CTkLabel(mid, text="Origem Nome Parte:", font=get_font(12, "bold"), text_color=THEME["text_main"]).grid(row=row_idx, column=2, sticky="w", padx=16, pady=(15, 5))
        self.m2_cb_origem_nome = ctk.CTkComboBox(mid, variable=state["origem_nome_parte"], values=["Cedente", "Predictus"], state="readonly", width=200, font=get_font(12), dropdown_font=get_font(12), height=32)
        self.m2_cb_origem_nome.grid(row=row_idx, column=3, sticky="w", padx=10, pady=(15, 5))
        if not state["origem_nome_parte"].get(): state["origem_nome_parte"].set("Cedente")

        row_idx += 1
        ctk.CTkLabel(mid, text="Ancoragem Cambial (< 07/1994):", font=get_font(12, "bold"), text_color=THEME["text_main"]).grid(row=row_idx, column=0, sticky="w", padx=16, pady=(5, 16))
        self.m2_cb_ancoragem = ctk.CTkComboBox(mid, variable=state["ancoragem_cambial"], values=["USD", "Não"], state="readonly", width=200, font=get_font(12), dropdown_font=get_font(12), height=32)
        self.m2_cb_ancoragem.grid(row=row_idx, column=1, sticky="w", padx=10, pady=(5, 16))
        if not state["ancoragem_cambial"].get(): state["ancoragem_cambial"].set("USD")

        mid.columnconfigure(1, weight=1)
        mid.columnconfigure(2, weight=1)

        bottom = ctk.CTkFrame(parent, fg_color="transparent")
        bottom.pack(fill="both", expand=True, padx=20, pady=(15, 20))
        
        actions = ctk.CTkFrame(bottom, corner_radius=8, fg_color=THEME["bg_card"], border_width=1, border_color=THEME["border"])
        actions.pack(fill="x", pady=(0, 15))
        ctk.CTkLabel(actions, text="3) Processamento", font=get_font(14, "bold"), text_color=THEME["text_heading"]).grid(row=0, column=0, columnspan=4, sticky="w", padx=16, pady=(16,8))

        self.m2_progress = ctk.CTkProgressBar(actions, mode="indeterminate", progress_color=THEME["primary"][0])
        self.m2_progress.grid(row=1, column=0, sticky="we", padx=16, pady=(10, 20))
        self.m2_progress.set(0)

        self.create_primary_btn(actions, "Extrair e Salvar", self.run_extract_thread_m2).grid(row=1, column=1, padx=(0, 10), pady=(10, 20))
        self.create_secondary_btn(actions, "Limpar Tudo", lambda: self.clear_all("m2")).grid(row=1, column=2, padx=10, pady=(10, 20))

        ctk.CTkLabel(actions, textvariable=state["lbl_dup"], font=get_font(12, "bold"), text_color=THEME["highlight_text"]).grid(row=1, column=3, padx=16, pady=(10, 20), sticky="w")
        actions.columnconfigure(0, weight=1)
        
        ctk.CTkLabel(parent, textvariable=state["status"], anchor="w", font=get_font(12), text_color=THEME["text_main"], fg_color=THEME["status_bg"], corner_radius=5).pack(fill="x", padx=20, pady=(0, 20), ipady=6)

    def run_extract_thread_m2(self):
        if not self.validate_mapping("m2"): return
        
        col_valor_causa = self.states["m2"]["mapping"]["Valor Causa"]["col"].get()
        if not col_valor_causa:
            self.states["m2"]["melhor_valor"].set("Predictus")
            
        col_parte = self.states["m2"]["mapping"]["Parte"]["col"].get()
        if not col_parte:
            self.states["m2"]["origem_nome_parte"].set("Predictus")
            
        self.save_settings("m2")
        def worker():
            try:
                self.m2_progress.start()
                self.set_module_status("m2", "Extraindo, cruzando com Predictus e aplicando regras...")
                
                df_final, df_partes, df_agregacao, df_raw = self.extract_m2()
                out_path = self.export_m2(df_final, df_partes, df_agregacao, df_raw)
                
                self.set_module_status("m2", f"Concluído. Saída: {out_path}")
                messagebox.showinfo("Concluído", f"Arquivo gerado:\n{out_path}")
            except Exception as e:
                messagebox.showerror("Erro", str(e))
                self.set_module_status("m2", "Erro no processamento.")
            finally:
                self.m2_progress.stop()
                self.m2_progress.set(0)
        threading.Thread(target=worker, daemon=True).start()

    def extract_m2(self):
        state = self.states["m2"]
        path = state["file_path"].get()
        series_map = {}
        max_len = 0
        
        sheet_cnj = state["mapping"]["CNJ"]["sheet"].get()
        df_raw = pd.DataFrame()
        if sheet_cnj:
            try:
                df_raw = pd.read_excel(path, sheet_name=sheet_cnj, dtype=str, keep_default_na=False, engine="openpyxl")
            except Exception: pass

        for field, m in state["mapping"].items():
            sheet = m["sheet"].get()
            col_display = m["col"].get()
            if not sheet or not col_display:
                series_map[field] = pd.Series(dtype=str)
                continue
            col_letter = state["sheet_map"][sheet][col_display]
            tmp = pd.read_excel(path, sheet_name=sheet, header=0, usecols=col_letter, dtype=str, keep_default_na=False, engine="openpyxl")
            s = tmp.iloc[:, 0].fillna("")
            series_map[field] = s
            max_len = max(max_len, len(s))

        for field in state["mapping"].keys():
            if field not in series_map or series_map[field].empty:
                series_map[field] = pd.Series([""] * max_len, dtype=str)

        base = {k: v.reindex(range(max_len)).fillna("") for k, v in series_map.items()}

        cnj_orig, cnj_trat, val_list, parte_orig, parte_trat = [], [], [], [], []
        for v in base["CNJ"].tolist():
            o, t, ok = tratar_cnj(v)
            cnj_orig.append(o); cnj_trat.append(t); val_list.append(ok)
        for v in base["Parte"].tolist():
            o, t = tratar_nome_parte(v)
            parte_orig.append(o); parte_trat.append(t)

        df_base = pd.DataFrame({
            "CNJ - Original": cnj_orig, "CNJ": cnj_trat, "Processo Válido": val_list,
            "Nome Parte - Original": parte_orig, "Nome Parte": parte_trat,
            "Valor Causa": base["Valor Causa"], "Valor Atualizado": base["Valor Atualizado"]
        })
        df_base["CNJ"] = df_base["CNJ"].astype(str)

        l_antes = len(df_base)
        df_base = df_base.groupby("CNJ", as_index=False).max()
        l_depois = len(df_base)
        self.after(0, lambda q=(l_antes - l_depois): state["lbl_dup"].set(f"Duplicidades (Origem): {q} CNJs"))

        pred_paths_str = state["predictus_path"].get()
        pred_paths = [p.strip() for p in pred_paths_str.split(";") if p.strip()]
        
        df_pred_list = []
        
        for p in pred_paths:
            try:
                tmp_pred = pd.read_excel(p, sheet_name="PROCESSO", dtype=str, engine="openpyxl")
                
                std_cols = {}
                if "NR_CNJ" in tmp_pred.columns: std_cols["NR_CNJ"] = tmp_pred["NR_CNJ"]
                if "TP_CLASSE_PROCESSO" in tmp_pred.columns: std_cols["TP_CLASSE_PROCESSO"] = tmp_pred["TP_CLASSE_PROCESSO"]
                if "TP_ASSUNTO_PRINCIPAL" in tmp_pred.columns: std_cols["TP_ASSUNTO_PRINCIPAL"] = tmp_pred["TP_ASSUNTO_PRINCIPAL"]
                if "DT_DISTRIBUICAO" in tmp_pred.columns: std_cols["DT_DISTRIBUICAO"] = tmp_pred["DT_DISTRIBUICAO"]
                if "PARTES_POLO_PASSIVO" in tmp_pred.columns: std_cols["PARTES_POLO_PASSIVO"] = tmp_pred["PARTES_POLO_PASSIVO"]
                if "PARTES_POLO_ATIVO" in tmp_pred.columns: std_cols["PARTES_POLO_ATIVO"] = tmp_pred["PARTES_POLO_ATIVO"]
                
                # NOVO: Inclusão da data de movimentação mais recente
                if "MOVIMENTACAO_MAIS_RECENTE_1" in tmp_pred.columns: std_cols["MOVIMENTACAO_MAIS_RECENTE_1"] = tmp_pred["MOVIMENTACAO_MAIS_RECENTE_1"]
                
                if "VL_CAUSA" in tmp_pred.columns: std_cols["VL_CAUSA_PREDICTUS"] = tmp_pred["VL_CAUSA"]
                elif "VL_CAUSA_PREDICTUS" in tmp_pred.columns: std_cols["VL_CAUSA_PREDICTUS"] = tmp_pred["VL_CAUSA_PREDICTUS"]

                if "TP_STATUS_PROCESSO_PREDICTUS" in tmp_pred.columns: std_cols["TP_STATUS_PROCESSO"] = tmp_pred["TP_STATUS_PROCESSO_PREDICTUS"]
                elif "TP_STATUS_PROCESSO" in tmp_pred.columns: std_cols["TP_STATUS_PROCESSO"] = tmp_pred["TP_STATUS_PROCESSO"]
                    
                df_filtered = pd.DataFrame(std_cols)
                df_pred_list.append(df_filtered)
            except Exception as e:
                print(f"Aviso: Erro ao ler aba PROCESSO do arquivo {os.path.basename(p)}")
                
        if df_pred_list:
            df_pred = pd.concat(df_pred_list, ignore_index=True)
            df_pred = df_pred.drop_duplicates()
        else:
            df_pred = pd.DataFrame()

        # Atualizado esqueleto com MOVIMENTACAO_MAIS_RECENTE_1
        expected_final_cols = ["NR_CNJ", "TP_CLASSE_PROCESSO", "TP_ASSUNTO_PRINCIPAL", "VL_CAUSA_PREDICTUS", "DT_DISTRIBUICAO", "PARTES_POLO_PASSIVO", "PARTES_POLO_ATIVO", "TP_STATUS_PROCESSO", "MOVIMENTACAO_MAIS_RECENTE_1"]
        for c in expected_final_cols:
            if c not in df_pred.columns:
                df_pred[c] = ""
                
        df_pred = df_pred[expected_final_cols]
        
        df_pred["NR_CNJ_TRATADO"] = df_pred["NR_CNJ"].fillna("").astype(str).str.replace(r"\D", "", regex=True)
        df_pred["NR_CNJ_TRATADO"] = df_pred["NR_CNJ_TRATADO"].apply(padronizar_cnj_20)
        
        df_pred["_dt_temp"] = robust_to_datetime(df_pred["DT_DISTRIBUICAO"])
        df_pred["TP_CLASSE_PROCESSO"] = df_pred["TP_CLASSE_PROCESSO"].fillna("N ENCONTRADO")
        df_pred["_temp_interesse"] = df_pred.apply(calcular_interesse, axis=1)

        df_pred = df_pred.sort_values(by=["NR_CNJ_TRATADO", "_temp_interesse", "_dt_temp"], ascending=[True, False, True])
        df_pred = df_pred.drop_duplicates(subset=["NR_CNJ_TRATADO"], keep="first")
        df_pred.drop(columns=["_dt_temp", "_temp_interesse"], inplace=True)

        df_final = pd.merge(df_base, df_pred, how="left", left_on="CNJ", right_on="NR_CNJ_TRATADO")
        df_final["TP_CLASSE_PROCESSO"] = df_final["TP_CLASSE_PROCESSO"].fillna("N ENCONTRADO")

        # ====================================================================
        # NOVO: MOTOR DE TRATAMENTO DE DATA DE DISTRIBUIÇÃO E MOVIMENTAÇÕES
        # ====================================================================
        df_final["dt_distribuicao_original"] = df_final["DT_DISTRIBUICAO"]
        dt_orig_temp = robust_to_datetime(df_final["DT_DISTRIBUICAO"])
        df_final["_dt_orig_temp"] = dt_orig_temp
        
        res = df_final.apply(
            lambda r: tratar_data_distribuicao_row(r["CNJ"], r["_dt_orig_temp"], r["Processo Válido"]),
            axis=1,
        )

        df_final["dt_distribuicao_tratada"] = res.apply(lambda x: x[0])
        df_final["fl_interferencia_data"] = res.apply(lambda x: x[1])
        df_final.drop(columns=["_dt_orig_temp", "DT_DISTRIBUICAO"], inplace=True)
        
        # Define a dt_temp baseada na data TRATADA
        dt_temp = df_final["dt_distribuicao_tratada"]
        
        # Tratamento da Ultima Movimentação
        dt_movto = robust_to_datetime(df_final["MOVIMENTACAO_MAIS_RECENTE_1"])
        df_final["dt_movimentacao_recente"] = dt_movto.fillna(dt_temp)
        
        hoje_calculo = pd.Timestamp.now()
        df_final["fl_ult_movto_5_anos"] = df_final["dt_movimentacao_recente"].apply(
            lambda x: "Não" if pd.notna(x) and (hoje_calculo - x).days > (5 * 365.25) else ("Sim" if pd.notna(x) else "")
        )
        # ====================================================================
        
        ancoragem = state["ancoragem_cambial"].get()
        dt_limiar = pd.Timestamp("1994-07-01")
        fatores = [("1942-11-01", "1967-02-12", 2750000000000000), ("1967-02-13", "1970-05-14", 2750000000000), ("1970-05-15", "1986-02-27", 2750000000000), ("1986-02-28", "1989-01-15", 2750000000), ("1989-01-16", "1990-03-15", 2750000), ("1990-03-16", "1993-07-31", 2750000), ("1993-08-01", "1994-06-30", 2750)]

        usa_usd = pd.Series(False, index=df_final.index)
        for col in ["Valor Causa", "Valor Atualizado", "VL_CAUSA_PREDICTUS"]:
            if col in df_final.columns:
                df_final[col] = df_final[col].apply(parse_br).fillna(0.0)

        if ancoragem == "USD":
            mask_data = (dt_temp < dt_limiar) & (dt_temp.notna())
            if mask_data.any():
                taxas = dt_temp[mask_data].apply(get_exchange_rate)
                taxas = pd.to_numeric(taxas, errors='coerce')
                
                val_ced = df_final.loc[mask_data, "Valor Causa"] if "Valor Causa" in df_final.columns else 0
                val_pred = df_final.loc[mask_data, "VL_CAUSA_PREDICTUS"] if "VL_CAUSA_PREDICTUS" in df_final.columns else 0
                val_max = np.maximum(val_ced, val_pred)
                
                usd_vals = val_max / taxas.replace(0, np.nan) 
                usa_usd[mask_data] = usd_vals <= 1000000

        for col in ["Valor Causa", "Valor Atualizado", "VL_CAUSA_PREDICTUS"]:
            if col in df_final.columns:
                mask_usd = usa_usd
                mask_brl = ~usa_usd & dt_temp.notna() 
                
                if mask_usd.any():
                    df_usd = df_final.loc[mask_usd].copy()
                    df_usd[col] = [converter_para_usd_94(val, d) for val, d in zip(df_usd[col], dt_temp[mask_usd])]
                    df_final.loc[mask_usd, col] = df_usd[col]
                
                if mask_brl.any():
                    for sd, ed, div in fatores:
                        m_f = mask_brl & (dt_temp >= pd.to_datetime(sd)) & (dt_temp <= pd.to_datetime(ed))
                        df_final.loc[m_f, col] = df_final.loc[m_f, col] / div

        hoje = pd.Timestamp.now()
        dt_juros = dt_temp.copy()
        dt_juros.loc[usa_usd] = dt_limiar

        df_final["Ageing"] = (hoje - dt_juros).dt.days / 360.0
        df_final["Ageing"] = df_final["Ageing"].fillna(0.0)
        juros = 1.0 + (0.12 * df_final["Ageing"])

        inpc, erro = self.fetch_inpc()
        if inpc is not None and not inpc.empty:
            malvo = (hoje - pd.DateOffset(months=1)).to_period('M')
            if malvo not in inpc.index: malvo = inpc.index[-1]
            falvo = inpc[malvo]
            
            def g_f(d, is_usd):
                if pd.isna(d): return 1.0
                if is_usd: morig = pd.Period("1994-07", "M")
                else: morig = d.to_period('M') - 1
                if morig < inpc.index[0] or morig not in inpc.index: morig = inpc.index[0]
                return falvo / inpc[morig]
            
            f_corr = pd.Series([g_f(d, u) for d, u in zip(dt_temp, usa_usd)], index=df_final.index)
            df_final["FATOR_INPC"] = f_corr
        else: 
            f_corr = 1.0
            df_final["FATOR_INPC"] = f"Erro API: {erro}"

        df_final["fl_arquivamento"] = df_final["TP_STATUS_PROCESSO"].apply(lambda x: 1 if str(x).strip().upper() == "ARQUIVAMENTO DEFINITIVO" else 0)
        df_final["Processo de Interesse"] = df_final.apply(calcular_interesse, axis=1)
        df_final["Produto"] = df_final.apply(calcular_produto, axis=1)
        
        produto_map = {"N ENCONTRADO": 0, "NPL": 1, "REC JUDICIAL": 2, "FALENCIA": 3}
        df_final["cd_produto"] = df_final["Produto"].map(produto_map).fillna(0).astype(int)

        melhor_valor = state["melhor_valor"].get()
        val_causa_float = df_final["Valor Causa"]
        val_pred_float = df_final["VL_CAUSA_PREDICTUS"]

        if melhor_valor == "Cedente": df_final["vl_original"] = np.where(val_causa_float > 0, val_causa_float, val_pred_float)
        else: df_final["vl_original"] = np.where(val_pred_float > 0, val_pred_float, val_causa_float)

        # ====================================================================
        # NOVO: AJUSTE DE VALOR PARA RJ/F
        # ====================================================================
        df_final["vl_atualizado"] = (df_final["vl_original"] * f_corr * juros).fillna(0.0)
        df_final["Valor Atualizado Predictus"] = (df_final["VL_CAUSA_PREDICTUS"] * f_corr * juros).fillna(0.0)
        
        mask_rj_f = df_final["Produto"].isin(["REC JUDICIAL", "FALENCIA"])
        df_final["vl_atualizado"] = np.where(mask_rj_f, df_final["vl_original"].fillna(0.0), df_final["vl_atualizado"])
        df_final["Valor Atualizado Predictus"] = np.where(mask_rj_f, df_final["VL_CAUSA_PREDICTUS"].fillna(0.0), df_final["Valor Atualizado Predictus"])
        # ====================================================================
        
        df_final.drop(columns=["NR_CNJ", "NR_CNJ_TRATADO"], inplace=True)

        depara_uf = {
            1: "AC", 2: "AL", 3: "AP", 4: "AM", 5: "BA", 6: "CE", 7: "DF", 8: "ES", 9: "GO",
            10: "MA", 11: "MT", 12: "MS", 13: "MG", 14: "PA", 15: "PB", 16: "PR", 17: "PE",
            18: "PI", 19: "RJ", 20: "RN", 21: "RS", 22: "RO", 23: "RR", 24: "SC", 25: "SE",
            26: "SP", 27: "TO"
        }
        df_final["cd_uf"] = pd.to_numeric(df_final["CNJ"].str[14:16], errors="coerce").fillna(0).astype(int)
        df_final["uf"] = df_final["cd_uf"].map(depara_uf).fillna("")

        rename_map = {
            "CNJ": "cnj_final", "Nome Parte": "nm_parte_tratado", "Processo Válido": "fl_processo_valido", 
            "Processo de Interesse": "fl_interesse", "Produto": "ds_produto", "cd_produto": "cd_produto",
            "Ageing": "ageing", "Valor Causa": "vl_cedente", 
            "Valor Atualizado": "vl_cedente_atualizado", "VL_CAUSA_PREDICTUS": "vl_predictus", 
            "Valor Atualizado Predictus": "vl_predictus_atualizado", "vl_original": "vl_original",
            "vl_atualizado": "vl_atualizado", "TP_CLASSE_PROCESSO": "tp_classe_processo", 
            "TP_ASSUNTO_PRINCIPAL": "tp_assunto_principal", "TP_STATUS_PROCESSO": "tp_status_processo", 
            "PARTES_POLO_ATIVO": "polo_ativo", "PARTES_POLO_PASSIVO": "polo_passivo", 
            "CNJ - Original": "cnj_original", "Nome Parte - Original": "nm_parte_completo", "FATOR_INPC": "fator_inpc"
        }
        df_final = df_final.rename(columns=rename_map)

        for col in ["cnj_original", "cnj_final", "uf", "nm_parte_completo", "nm_parte_tratado", "tp_classe_processo", "tp_assunto_principal", "tp_status_processo", "polo_ativo", "polo_passivo", "ds_produto"]:
            if col in df_final.columns and col not in ["dt_distribuicao_original", "dt_distribuicao_tratada", "dt_movimentacao_recente"]: 
                df_final[col] = df_final[col].fillna("")

        try:
            df_parte_list = []
            target_cols_parte = ["NR_CNJ", "NR_DOCUMENTO", "NM_PESSOA", "TP_PESSOA", "TP_POLO_PROCESSUAL", "DS_RELACAO"]
            
            for p in pred_paths:
                try:
                    tmp_parte = pd.read_excel(p, sheet_name="PARTE_PROCESSO", dtype=str, engine="openpyxl")
                    cols_presentes = [c for c in target_cols_parte if c in tmp_parte.columns]
                    df_filtered_parte = tmp_parte[cols_presentes].copy()
                    df_parte_list.append(df_filtered_parte)
                except Exception as e:
                    print(f"Aviso: Erro ao ler aba PARTE_PROCESSO do arquivo {os.path.basename(p)}")
                    
            if df_parte_list:
                df_parte = pd.concat(df_parte_list, ignore_index=True)
                df_parte = df_parte.drop_duplicates()
            else:
                df_parte = pd.DataFrame()
                
            for c in target_cols_parte:
                if c not in df_parte.columns:
                    df_parte[c] = ""
            df_parte = df_parte[target_cols_parte]
            
            df_parte["NR_CNJ_TRATADO"] = df_parte["NR_CNJ"].fillna("").astype(str).str.replace(r"\D", "", regex=True)
            df_parte["NR_CNJ_TRATADO"] = df_parte["NR_CNJ_TRATADO"].apply(padronizar_cnj_20)

            df_sub = df_final[["cnj_final", "nm_parte_tratado", "fl_interesse", "fl_arquivamento", "ds_produto"]].drop_duplicates(subset=["cnj_final"])
            df_partes_out = pd.merge(df_parte, df_sub, how="inner", left_on="NR_CNJ_TRATADO", right_on="cnj_final")
            
            df_partes_out["NR_DOCUMENTO_TRATADO"] = df_partes_out.apply(
                lambda r: tratar_documento_pf_pj(r.get("NR_DOCUMENTO", ""), r.get("TP_PESSOA", "")), axis=1
            )
            
            if "NM_PESSOA" in df_partes_out.columns:
                df_partes_out["NM_PESSOA"] = df_partes_out["NM_PESSOA"].fillna("").astype(str).replace(r"\s+", " ", regex=True).str.strip()
            
            max_names = df_partes_out.groupby("NR_DOCUMENTO_TRATADO", as_index=False)["NM_PESSOA"].max()
            df_partes_out = df_partes_out.drop(columns=["NM_PESSOA"]).merge(max_names, on="NR_DOCUMENTO_TRATADO", how="left")
            df_partes_out = df_partes_out.drop_duplicates(subset=["NR_CNJ_TRATADO", "NR_DOCUMENTO_TRATADO"], keep="first")
            df_partes_out = df_partes_out.rename(columns={"fl_interesse": "INTERESSE", "fl_arquivamento": "ARQUIVAMENTO_DEFINITIVO", "ds_produto": "PRODUTO", "nm_parte_tratado": "PARTE_PRINCIPAL"})
            
            exclusao_if = load_instituicao_financeira()
            exclusao_gov = load_entes_publicos()
            exclusao_total = {**exclusao_if, **exclusao_gov}

            df_partes_out[["CLASSIFICACAO_PARTE", "MOTIVO_CLASSIFICACAO"]] = df_partes_out.apply(
                lambda row: pd.Series(classificar_parte(row, exclusao_total)), axis=1
            )

            def apply_sorting(df_n):
                df_n["_ord_tp"] = df_n["TP_PESSOA"].apply(lambda x: 1 if str(x).upper().strip()=="PF" else 2 if str(x).upper().strip()=="PJ" else 3)
                df_n["_ord_rel"] = df_n["DS_RELACAO"].apply(lambda x: 1 if "REU" in str(x).upper().strip() else 2)
                df_n["_ord_len"] = df_n["NM_PESSOA"].astype(str).str.len()
                return df_n.sort_values(["NR_CNJ_TRATADO", "_ord_tp", "_ord_rel", "_ord_len"])

            df_valid_names = df_partes_out[df_partes_out["CLASSIFICACAO_PARTE"] == "Parte Válida"].copy()
            df_valid_names = apply_sorting(df_valid_names)
            best_valid = df_valid_names.drop_duplicates(subset=["NR_CNJ_TRATADO"], keep="first")
            dict_valid = dict(zip(best_valid["NR_CNJ_TRATADO"], best_valid["NM_PESSOA"]))

            mask_discard = (df_partes_out["CLASSIFICACAO_PARTE"] == "Descarte") & (~df_partes_out["MOTIVO_CLASSIFICACAO"].str.contains("Parte Inválida", na=False, case=False))
            df_discard_names = df_partes_out[mask_discard].copy()
            df_discard_names = apply_sorting(df_discard_names)
            best_discard = df_discard_names.drop_duplicates(subset=["NR_CNJ_TRATADO"], keep="first")
            dict_discard = dict(zip(best_discard["NR_CNJ_TRATADO"], best_discard["NM_PESSOA"]))

            df_pfs = df_partes_out[df_partes_out["TP_PESSOA"].astype(str).str.upper().str.strip() == "PF"].copy()
            df_pfs["_ord_len"] = df_pfs["NM_PESSOA"].astype(str).str.len()
            best_pf = df_pfs.sort_values(["NR_CNJ_TRATADO", "_ord_len"]).drop_duplicates(subset=["NR_CNJ_TRATADO"], keep="first")
            dict_shortest_pf = dict(zip(best_pf["NR_CNJ_TRATADO"], best_pf["NM_PESSOA"]))

            origem = state["origem_nome_parte"].get()
            df_final["_nm_cedente"] = df_final["nm_parte_tratado"].fillna("").astype(str).str.strip()
            
            def fallback_name(cnj):
                if cnj in dict_valid: return dict_valid[cnj]
                if cnj in dict_discard: return dict_discard[cnj]
                if cnj in dict_shortest_pf: return dict_shortest_pf[cnj]
                return cnj

            df_final["_nm_predictus"] = df_final["cnj_final"].apply(fallback_name).astype(str).str.strip()
            
            if origem == "Cedente":
                df_final["nm_parte_tratado"] = np.where(df_final["_nm_cedente"] != "", df_final["_nm_cedente"], df_final["_nm_predictus"])
            else:
                df_final["nm_parte_tratado"] = np.where(df_final["_nm_predictus"] != "", df_final["_nm_predictus"], df_final["_nm_cedente"])
                
            df_final["nm_parte_tratado"] = np.where(df_final["nm_parte_tratado"] == "", df_final["cnj_final"], df_final["nm_parte_tratado"])
            df_final.drop(columns=["_nm_cedente", "_nm_predictus"], inplace=True)
            
            dict_final_names = dict(zip(df_final["cnj_final"], df_final["nm_parte_tratado"]))
            df_partes_out["PARTE_PRINCIPAL"] = df_partes_out["NR_CNJ_TRATADO"].map(dict_final_names).fillna("")

            cols_partes = ["NR_CNJ", "NR_CNJ_TRATADO", "NR_DOCUMENTO", "NR_DOCUMENTO_TRATADO", "NM_PESSOA", "TP_PESSOA", "INTERESSE", "ARQUIVAMENTO_DEFINITIVO", "PRODUTO", "PARTE_PRINCIPAL", "TP_POLO_PROCESSUAL", "DS_RELACAO", "CLASSIFICACAO_PARTE", "MOTIVO_CLASSIFICACAO"]
            df_partes_out = df_partes_out[cols_partes].fillna("")
        except Exception:
            df_partes_out = pd.DataFrame(columns=["NR_CNJ", "NR_CNJ_TRATADO", "NR_DOCUMENTO", "NR_DOCUMENTO_TRATADO", "NM_PESSOA", "TP_PESSOA", "INTERESSE", "ARQUIVAMENTO_DEFINITIVO", "PRODUTO", "PARTE_PRINCIPAL", "TP_POLO_PROCESSUAL", "DS_RELACAO", "CLASSIFICACAO_PARTE", "MOTIVO_CLASSIFICACAO"])

        try:
            class UnionFind:
                def __init__(self): self.parent = {}
                def find(self, i):
                    if self.parent.setdefault(i, i) == i: return i
                    self.parent[i] = self.find(self.parent[i])
                    return self.parent[i]
                def union(self, i, j):
                    root_i = self.find(i)
                    root_j = self.find(j)
                    if root_i != root_j: self.parent[root_i] = root_j

            all_cnjs = df_final["cnj_final"].unique()
            uf = UnionFind()
            for c in all_cnjs: uf.find(c)

            df_valid = df_partes_out[(df_partes_out["CLASSIFICACAO_PARTE"] == "Parte Válida") & 
                                     (df_partes_out["NR_DOCUMENTO_TRATADO"] != "")].copy()
            
            for doc, group in df_valid.groupby("NR_DOCUMENTO_TRATADO"):
                cnjs_grupo = group["NR_CNJ_TRATADO"].dropna().unique()
                if len(cnjs_grupo) > 1:
                    first = cnjs_grupo[0]
                    for other in cnjs_grupo[1:]:
                        uf.union(first, other)
                        
            groups = {}
            for c in all_cnjs:
                root = uf.find(c)
                groups.setdefault(root, []).append(c)
                
            carteira_nome = state["portfolio_name"].get().strip()
            dict_cnj_to_caso = {}
            cnj_to_name = dict(zip(df_final["cnj_final"], df_final["nm_parte_tratado"]))
            agreg_rows = []
            
            for root, members in groups.items():
                is_corr = 1 if len(members) > 1 else 0
                names = [cnj_to_name.get(m, "") for m in members if cnj_to_name.get(m, "")]
                if not names: names = members
                shortest = min(names, key=len)
                
                words = shortest.split()
                first_5 = words[:5]
                base_caso = "_".join(first_5)
                caso_agrupado = f"{base_caso}_{carteira_nome}"
                
                for m in members:
                    dict_cnj_to_caso[m] = caso_agrupado
                    agreg_rows.append({
                        "PARTE_PRINCIPAL_ORIGINAL": cnj_to_name.get(m, m),
                        "FL_CORRELACIONADA": is_corr,
                        "PARTE_PRINCIPAL_AGRUPADA": shortest,
                        "CASO_AGRUPADO": caso_agrupado
                    })
            
            df_agregacao = pd.DataFrame(agreg_rows).drop_duplicates()
        except Exception:
            df_agregacao = pd.DataFrame(columns=["PARTE_PRINCIPAL_ORIGINAL", "FL_CORRELACIONADA", "PARTE_PRINCIPAL_AGRUPADA", "CASO_AGRUPADO"])
            dict_cnj_to_caso = {}

        df_final["CASO_AGRUPADO"] = df_final["cnj_final"].map(dict_cnj_to_caso).fillna("")
        df_partes_out["CASO_AGRUPADO"] = df_partes_out["NR_CNJ_TRATADO"].map(dict_cnj_to_caso).fillna("")

        # Incluímos as datas na ordem de Output
        cols_order = [
            "cnj_final", "cd_uf", "uf", "nm_parte_tratado", "CASO_AGRUPADO", "fl_processo_valido", "fl_interesse", "fl_arquivamento", 
            "cd_produto", "ds_produto", "dt_distribuicao_original", "dt_distribuicao_tratada", "fl_interferencia_data", 
            "dt_movimentacao_recente", "fl_ult_movto_5_anos", "ageing", 
            "vl_cedente", "vl_cedente_atualizado", "vl_predictus", "vl_predictus_atualizado", 
            "vl_original", "vl_atualizado", "fator_inpc", 
            "tp_classe_processo", "tp_assunto_principal", "tp_status_processo", 
            "polo_ativo", "polo_passivo", "cnj_original", "nm_parte_completo"
        ]
        
        for col in cols_order:
            if col not in df_final.columns:
                df_final[col] = ""
                
        df_final = df_final[cols_order]

        if "CASO_AGRUPADO" in df_partes_out.columns:
            cols_p = list(df_partes_out.columns)
            cols_p.remove("CASO_AGRUPADO")
            if "PARTE_PRINCIPAL" in cols_p:
                cols_p.insert(cols_p.index("PARTE_PRINCIPAL") + 1, "CASO_AGRUPADO")
            df_partes_out = df_partes_out[cols_p]

        return df_final, df_partes_out, df_agregacao, df_raw

    def export_m2(self, df_1, df_2, df_agregacao, df_raw) -> str:
        out_path = self.build_output_path("m2")
        wb = Workbook()
        
        ws_raw = wb.active
        ws_raw.title = "Base Cedente"
        if not df_raw.empty:
            ws_raw.append(list(df_raw.columns))
            for r in df_raw.itertuples(index=False):
                ws_raw.append([str(v) if pd.notna(v) else "" for v in r])

        ws1 = wb.create_sheet(title="Screening")
        h1 = list(df_1.columns)
        ws1.append(h1)
        for r_idx, row_data in enumerate(df_1.itertuples(index=False), 2):
            for c_idx, value in enumerate(row_data, 1):
                colname = h1[c_idx-1]
                cell = ws1.cell(r_idx, c_idx)
                if colname in ("vl_cedente", "vl_cedente_atualizado", "vl_predictus", "vl_predictus_atualizado", "vl_original", "vl_atualizado"):
                    if pd.isna(value) or str(value) == "": cell.value = ""
                    else: cell.value = float(value); cell.number_format = '#,##0.00'
                elif colname == "ageing":
                    if pd.isna(value) or str(value) == "": cell.value = ""
                    else: cell.value = float(value); cell.number_format = '#,##0.00'
                elif colname in ("fl_interesse", "fl_arquivamento", "fl_processo_valido", "cd_produto", "cd_uf", "fl_interferencia_data"):
                    cell.value = int(value) if not pd.isna(value) and value != "" else ""
                elif colname in ("dt_distribuicao_original", "dt_distribuicao_tratada", "dt_movimentacao_recente", "DT_DISTRIBUICAO"):
                    if pd.isna(value) or str(value).strip() == "" or str(value) == "NaT":
                        cell.value = ""
                    else:
                        try:
                            if isinstance(value, str): 
                                # Se estiver no padrão ISO (YYYY-MM-DD), não usa dayfirst
                                if "-" in value and len(value.split("-")[0]) == 4:
                                    d_val = pd.to_datetime(value).date()
                                else:
                                    d_val = pd.to_datetime(value, dayfirst=True).date()
                            else: 
                                d_val = value.date() if hasattr(value, 'date') else value
                            cell.value = d_val
                            cell.number_format = 'DD/MM/YYYY'
                        except Exception: cell.value = str(value)
                elif colname in ("fator_inpc", "FATOR_INPC"):
                    if pd.isna(value) or str(value).strip() == "": cell.value = ""
                    elif isinstance(value, (int, float)):
                        cell.value = float(value)
                        cell.number_format = '0.000000'
                    else: cell.value = str(value)
                else: cell.value = "" if pd.isna(value) else str(value)

        ws2 = wb.create_sheet(title="Lista Partes")
        h2 = list(df_2.columns)
        ws2.append(h2)
        for r, row in enumerate(df_2.itertuples(index=False), 2):
            for c, val in enumerate(row, 1):
                colname = h2[c-1]
                cell = ws2.cell(r, c)
                if colname in ("INTERESSE", "ARQUIVAMENTO_DEFINITIVO"):
                    cell.value = int(val) if not pd.isna(val) and val != "" else ""
                else: cell.value = "" if pd.isna(val) else str(val)

        if df_agregacao is not None and not df_agregacao.empty:
            ws3 = wb.create_sheet(title="Agregação de Casos")
            h3 = list(df_agregacao.columns)
            ws3.append(h3)
            for r_idx, row_data in enumerate(df_agregacao.itertuples(index=False), 2):
                for c_idx, value in enumerate(row_data, 1):
                    ws3.cell(r_idx, c_idx).value = "" if pd.isna(value) else str(value)

        wb.save(out_path)
        return out_path
    
    def _build_m3_ui(self):
        parent = self.frames["m3"]
        state = self.states["m3"]

        top = self.create_card(parent, "1) Entrada de arquivos")

        ctk.CTkLabel(top, text="Nome da carteira:", font=get_font(12), text_color=THEME["text_main"]).grid(row=1, column=0, sticky="w", padx=16, pady=8)
        self.m3_cb_portfolio = ctk.CTkComboBox(top, variable=state["portfolio_name"], width=300, font=get_font(12), dropdown_font=get_font(12), command=lambda v: self.on_portfolio_selected("m3", v))
        self.m3_cb_portfolio.grid(row=1, column=1, sticky="w", padx=10, pady=8)
        self.m3_cb_portfolio.bind("<Return>", lambda e: self.on_portfolio_selected("m3", e))

        ctk.CTkLabel(top, text="Base de Partes - 1A (.xlsx):", font=get_font(12), text_color=THEME["text_main"]).grid(row=2, column=0, sticky="w", padx=16, pady=8)
        ctk.CTkEntry(top, textvariable=state["file_path"], width=400, font=get_font(12), height=32).grid(row=2, column=1, sticky="we", padx=10, pady=8)
        self.create_secondary_btn(top, "Selecionar arquivo...", lambda: self.on_pick_file("m3")).grid(row=2, column=2, padx=16, pady=8)

        ctk.CTkLabel(top, text="Base Predictus - 1B (.xlsx):", font=get_font(12), text_color=THEME["text_main"]).grid(row=3, column=0, sticky="w", padx=16, pady=(8, 16))
        ctk.CTkEntry(top, textvariable=state["predictus_path"], width=400, font=get_font(12), height=32).grid(row=3, column=1, sticky="we", padx=10, pady=(8, 16))
        self.create_secondary_btn(top, "Selecionar Predictus...", lambda: self.on_pick_predictus("m3")).grid(row=3, column=2, padx=16, pady=(8, 16))
        top.columnconfigure(1, weight=1)

        mid = self.create_card(parent, "2) Mapeamento de campos da Base de Partes (1A)")

        ctk.CTkLabel(mid, text="Aba da base (única):", font=get_font(12, "bold"), text_color=THEME["text_main"]).grid(row=1, column=0, sticky="w", padx=16, pady=(6, 10))
        self.m3_sheet_cb = ctk.CTkComboBox(mid, variable=state["input_sheet"], state="readonly", values=[], font=get_font(12), dropdown_font=get_font(12), height=32, command=lambda v, m="m3": self.on_input_sheet_selected(v, m))
        self.m3_sheet_cb.grid(row=1, column=1, columnspan=2, sticky="we", padx=10, pady=(6, 10))

        for j, h in enumerate(["Campo padrão", "Coluna (linha A)", ""]):
            ctk.CTkLabel(mid, text=h, font=get_font(12, "bold"), text_color=THEME["text_main"]).grid(row=2, column=j, sticky="w", padx=16, pady=6)

        m3_obrigatorios = ["Documento Parte"]
        self.m3_widgets = {}
        for i, field in enumerate(["Documento Parte", "Caso", "Vl. Total Caso"], start=3):
            obrig = field in m3_obrigatorios
            lbl_txt = f"{field} *" if obrig else field
            lbl_color = THEME["danger"] if obrig else THEME["text_main"]
            ctk.CTkLabel(mid, text=lbl_txt, font=get_font(12, "bold" if obrig else "normal"), text_color=lbl_color).grid(row=i, column=0, sticky="w", padx=16, pady=6)
            ccb = ctk.CTkComboBox(mid, variable=state["mapping"][field]["col"], state="disabled", values=[], font=get_font(12), dropdown_font=get_font(12), height=32)
            ccb.grid(row=i, column=1, sticky="we", padx=10, pady=6)
            self.create_secondary_btn(mid, "Limpar", lambda f=field, m="m3": self.clear_field(m, f), width=100).grid(row=i, column=2, sticky="e", padx=16, pady=6)
            self.m3_widgets[field] = {"col_cb": ccb}

        legenda_row = 3 + len(["Documento Parte", "Caso", "Vl. Total Caso"])
        ctk.CTkLabel(mid, text="* campo obrigatório", font=get_font(11), text_color=THEME["danger"]).grid(row=legenda_row, column=0, columnspan=3, sticky="w", padx=16, pady=(4, 10))

        row_idx = legenda_row + 1
        ctk.CTkLabel(mid, text="Ancoragem Cambial (< 07/1994):", font=get_font(12, "bold"), text_color=THEME["text_main"]).grid(row=row_idx, column=0, sticky="w", padx=16, pady=(15, 16))
        self.m3_cb_ancoragem = ctk.CTkComboBox(mid, variable=state["ancoragem_cambial"], values=["USD", "Não"], state="readonly", width=200, font=get_font(12), dropdown_font=get_font(12), height=32)
        self.m3_cb_ancoragem.grid(row=row_idx, column=1, sticky="w", padx=10, pady=(15, 16))
        if not state["ancoragem_cambial"].get(): state["ancoragem_cambial"].set("USD")
            
        mid.columnconfigure(1, weight=1)
        mid.columnconfigure(2, weight=1)

        bottom = ctk.CTkFrame(parent, fg_color="transparent")
        bottom.pack(fill="both", expand=True, padx=20, pady=(15, 20))

        actions = ctk.CTkFrame(bottom, corner_radius=8, fg_color=THEME["bg_card"], border_width=1, border_color=THEME["border"])
        actions.pack(fill="x", pady=(0, 15))
        ctk.CTkLabel(actions, text="3) Processamento", font=get_font(14, "bold"), text_color=THEME["text_heading"]).grid(row=0, column=0, columnspan=3, sticky="w", padx=16, pady=(16,8))

        self.m3_progress = ctk.CTkProgressBar(actions, mode="indeterminate", progress_color=THEME["primary"][0])
        self.m3_progress.grid(row=1, column=0, sticky="we", padx=16, pady=(10, 20))
        self.m3_progress.set(0)

        self.create_primary_btn(actions, "Extrair e Salvar", self.run_extract_thread_m3).grid(row=1, column=1, padx=(0, 10), pady=(10, 20))
        self.create_secondary_btn(actions, "Limpar Tudo", lambda: self.clear_all("m3")).grid(row=1, column=2, padx=10, pady=(10, 20))

        actions.columnconfigure(0, weight=1)
        ctk.CTkLabel(parent, textvariable=state["status"], anchor="w", font=get_font(12), text_color=THEME["text_main"], fg_color=THEME["status_bg"], corner_radius=5).pack(fill="x", padx=20, pady=(0, 20), ipady=6)

    def run_extract_thread_m3(self):
        if not self.validate_mapping("m3"): return
        self.save_settings("m3")
        def worker():
            try:
                self.m3_progress.start()
                self.set_module_status("m3", "Processando Devedores 360...")
                
                # --- CORREÇÃO AQUI: Agora recebe apenas 1 variável ---
                df_final = self.extract_m3()
                out_path = self.export_m3(df_final)
                
                self.set_module_status("m3", f"Concluído. Saída gerada em: {out_path}")
                messagebox.showinfo("Concluído", f"Processamento concluído com sucesso.\nArquivo gerado:\n{out_path}")
            except Exception as e:
                messagebox.showerror("Erro no processamento", str(e))
                self.set_module_status("m3", "Erro no processamento.")
            finally:
                self.m3_progress.stop()
                self.m3_progress.set(0)
        threading.Thread(target=worker, daemon=True).start()

    def extract_m3(self):
        state = self.states["m3"]
        path = state["file_path"].get()
        series_map = {}
        max_len = 0
        
        # Leitura da Base Cedente
        for field, m in state["mapping"].items():
            sheet = m["sheet"].get()
            col_display = m["col"].get()
            if not sheet or not col_display:
                series_map[field] = pd.Series(dtype=str)
                continue
            col_letter = state["sheet_map"][sheet][col_display]
            tmp = pd.read_excel(path, sheet_name=sheet, header=0, usecols=col_letter, dtype=str, keep_default_na=False, engine="openpyxl")
            s = tmp.iloc[:, 0].fillna("")
            series_map[field] = s
            max_len = max(max_len, len(s))

        for field in state["mapping"].keys():
            if field not in series_map or series_map[field].empty:
                series_map[field] = pd.Series([""] * max_len, dtype=str)

        base = {k: v.reindex(range(max_len)).fillna("") for k, v in series_map.items()}

        df_base = pd.DataFrame({
            "Documento Parte": base["Documento Parte"],
            "Caso": base["Caso"],
            "Vl. Total Caso": base["Vl. Total Caso"]
        })
        
        df_base["Documento_Tratado"] = df_base["Documento Parte"].apply(lambda x: tratar_documento_pf_pj(x, ""))
        df_base = df_base[df_base["Documento_Tratado"] != ""]
        df_base = df_base.drop_duplicates(subset=["Documento_Tratado"], keep="first")

        pred_paths_str = state["predictus_path"].get()
        pred_paths = [p.strip() for p in pred_paths_str.split(";") if p.strip()]
        
        # ======== 1. LEITURA MÚLTIPLA PREDICTUS (ABA PROCESSO) ========
        df_pred_list = []
        for p in pred_paths:
            try:
                tmp_pred = pd.read_excel(p, sheet_name="PROCESSO", dtype=str, engine="openpyxl")
                std_cols = {}
                if "NR_CNJ" in tmp_pred.columns: std_cols["NR_CNJ"] = tmp_pred["NR_CNJ"]
                if "TP_CLASSE_PROCESSO" in tmp_pred.columns: std_cols["TP_CLASSE_PROCESSO"] = tmp_pred["TP_CLASSE_PROCESSO"]
                if "TP_ASSUNTO_PRINCIPAL" in tmp_pred.columns: std_cols["TP_ASSUNTO_PRINCIPAL"] = tmp_pred["TP_ASSUNTO_PRINCIPAL"]
                if "DT_DISTRIBUICAO" in tmp_pred.columns: std_cols["DT_DISTRIBUICAO"] = tmp_pred["DT_DISTRIBUICAO"]
                if "MOVIMENTACAO_MAIS_RECENTE_1" in tmp_pred.columns: std_cols["MOVIMENTACAO_MAIS_RECENTE_1"] = tmp_pred["MOVIMENTACAO_MAIS_RECENTE_1"]
                
                if "VL_CAUSA" in tmp_pred.columns: std_cols["VL_CAUSA_PREDICTUS"] = tmp_pred["VL_CAUSA"]
                elif "VL_CAUSA_PREDICTUS" in tmp_pred.columns: std_cols["VL_CAUSA_PREDICTUS"] = tmp_pred["VL_CAUSA_PREDICTUS"]

                if "TP_STATUS_PROCESSO_PREDICTUS" in tmp_pred.columns: std_cols["TP_STATUS_PROCESSO"] = tmp_pred["TP_STATUS_PROCESSO_PREDICTUS"]
                elif "TP_STATUS_PROCESSO" in tmp_pred.columns: std_cols["TP_STATUS_PROCESSO"] = tmp_pred["TP_STATUS_PROCESSO"]
                    
                df_filtered = pd.DataFrame(std_cols)
                df_pred_list.append(df_filtered)
            except Exception as e:
                print(f"Aviso: Erro ao ler aba PROCESSO do arquivo {os.path.basename(p)}")
                
        if df_pred_list:
            df_proc = pd.concat(df_pred_list, ignore_index=True)
            df_proc = df_proc.drop_duplicates()
        else:
            df_proc = pd.DataFrame()

        expected_proc_cols = ["NR_CNJ", "TP_CLASSE_PROCESSO", "TP_ASSUNTO_PRINCIPAL", "VL_CAUSA_PREDICTUS", "DT_DISTRIBUICAO", "TP_STATUS_PROCESSO", "MOVIMENTACAO_MAIS_RECENTE_1"]
        for c in expected_proc_cols:
            if c not in df_proc.columns:
                df_proc[c] = ""
        df_proc = df_proc[expected_proc_cols]
        
        df_proc["NR_CNJ_TRATADO"] = df_proc["NR_CNJ"].fillna("").astype(str).str.replace(r"\D", "", regex=True)
        df_proc["NR_CNJ_TRATADO"] = df_proc["NR_CNJ_TRATADO"].apply(padronizar_cnj_20)
        
        df_proc["TP_CLASSE_PROCESSO"] = df_proc["TP_CLASSE_PROCESSO"].fillna("N ENCONTRADO")
        df_proc["Processo de Interesse"] = df_proc.apply(calcular_interesse, axis=1)
        df_proc["Produto"] = df_proc.apply(calcular_produto, axis=1)

        # ======== 2. TRATAMENTO CRONOLÓGICO DE DATAS E MOVIMENTAÇÕES ========
        df_proc["dt_distribuicao_original"] = df_proc["DT_DISTRIBUICAO"]
        dt_orig_temp = robust_to_datetime(df_proc["DT_DISTRIBUICAO"])
        df_proc["_dt_orig_temp"] = dt_orig_temp
        
        res = df_proc.apply(
            lambda r: tratar_data_distribuicao_row(r["NR_CNJ_TRATADO"], r["_dt_orig_temp"], True),
            axis=1,
        )
        
        # CORREÇÃO: Forçando a tipagem datetime estrita na coluna resultante
        df_proc["dt_distribuicao_tratada"] = pd.to_datetime(res.apply(lambda x: x[0]), errors='coerce')
        df_proc["fl_interferencia_data"] = res.apply(lambda x: x[1])
        df_proc.drop(columns=["_dt_orig_temp", "DT_DISTRIBUICAO"], inplace=True)
        
        dt_temp = df_proc["dt_distribuicao_tratada"]
        
        dt_movto = robust_to_datetime(df_proc["MOVIMENTACAO_MAIS_RECENTE_1"])
        
        # CORREÇÃO: Garantindo o tipo nativo também na movimentação
        df_proc["dt_movimentacao_recente"] = pd.to_datetime(dt_movto.fillna(dt_temp), errors='coerce')
        
        hoje_calculo = pd.Timestamp.now()
        df_proc["fl_ult_movto_5_anos"] = df_proc["dt_movimentacao_recente"].apply(
            lambda x: "Não" if pd.notna(x) and (hoje_calculo - x).days > (5 * 365.25) else ("Sim" if pd.notna(x) else "")
        )

        # ======== 3. CÁLCULO DE VALORES E TRAVA RJ/F ========
        df_proc["VL_CAUSA_PREDICTUS"] = df_proc["VL_CAUSA_PREDICTUS"].apply(parse_br).fillna(0.0)
        
        # Agora o .dt.days vai funcionar perfeitamente, pois dt_temp é datetime de verdade
        df_proc["Ageing"] = (hoje_calculo - dt_temp).dt.days / 360.0
        df_proc["Ageing"] = df_proc["Ageing"].fillna(0.0)
        juros = 1.0 + (0.12 * df_proc["Ageing"])

        inpc, erro = self.fetch_inpc()
        if inpc is not None and not inpc.empty:
            malvo = (hoje_calculo - pd.DateOffset(months=1)).to_period('M')
            if malvo not in inpc.index: malvo = inpc.index[-1]
            falvo = inpc[malvo]
            
            def g_f(d):
                if pd.isna(d): return 1.0
                morig = d.to_period('M') - 1
                if morig < inpc.index[0] or morig not in inpc.index: morig = inpc.index[0]
                return falvo / inpc[morig]
            
            f_corr = dt_temp.apply(g_f)
            df_proc["FATOR_INPC"] = f_corr
        else: 
            f_corr = 1.0
            df_proc["FATOR_INPC"] = f"Erro API: {erro}"

        df_proc["Valor Atualizado Predictus"] = (df_proc["VL_CAUSA_PREDICTUS"] * f_corr * juros).fillna(0.0)
        
        # Trava para RJ/F (Não aplica juros/correção se for Recuperação ou Falência)
        mask_rj_f = df_proc["Produto"].isin(["REC JUDICIAL", "FALENCIA"])
        df_proc["Valor Atualizado Predictus"] = np.where(mask_rj_f, df_proc["VL_CAUSA_PREDICTUS"].fillna(0.0), df_proc["Valor Atualizado Predictus"])

        # ======== 4. LEITURA MÚLTIPLA PREDICTUS (ABA PARTE_PROCESSO) ========
        df_parte_list = []
        target_cols_parte = ["NR_CNJ", "NR_DOCUMENTO", "NM_PESSOA", "TP_PESSOA", "TP_POLO_PROCESSUAL"]
        
        for p in pred_paths:
            try:
                tmp_parte = pd.read_excel(p, sheet_name="PARTE_PROCESSO", dtype=str, engine="openpyxl")
                cols_presentes = [c for c in target_cols_parte if c in tmp_parte.columns]
                df_filtered_parte = tmp_parte[cols_presentes].copy()
                df_parte_list.append(df_filtered_parte)
            except Exception as e:
                print(f"Aviso: Erro ao ler aba PARTE_PROCESSO do arquivo {os.path.basename(p)}")
                
        if df_parte_list:
            df_parte = pd.concat(df_parte_list, ignore_index=True)
            df_parte = df_parte.drop_duplicates()
        else:
            df_parte = pd.DataFrame()
            
        for c in target_cols_parte:
            if c not in df_parte.columns:
                df_parte[c] = ""
        df_parte = df_parte[target_cols_parte]
        
        df_parte["NR_CNJ_TRATADO"] = df_parte["NR_CNJ"].fillna("").astype(str).str.replace(r"\D", "", regex=True)
        df_parte["NR_CNJ_TRATADO"] = df_parte["NR_CNJ_TRATADO"].apply(padronizar_cnj_20)
        
        df_parte["NR_DOCUMENTO_TRATADO"] = df_parte.apply(
            lambda r: tratar_documento_pf_pj(r.get("NR_DOCUMENTO", ""), r.get("TP_PESSOA", "")), axis=1
        )
        df_parte = df_parte[df_parte["NR_DOCUMENTO_TRATADO"] != ""]

        # Cruzamento: Documentos da Base Cedente -> Partes Predictus -> Processos Predictus
        df_join = pd.merge(df_base, df_parte, left_on="Documento_Tratado", right_on="NR_DOCUMENTO_TRATADO", how="left")
        df_final = pd.merge(df_join, df_proc, on="NR_CNJ_TRATADO", how="left")

        # Limpeza e Padronização do Output
        df_final = df_final.drop_duplicates(subset=["Documento_Tratado", "NR_CNJ_TRATADO"], keep="first")
        
        cols_order = [
            "Documento Parte", "Caso", "Vl. Total Caso", "NM_PESSOA", "TP_PESSOA", "TP_POLO_PROCESSUAL",
            "NR_CNJ_TRATADO", "TP_CLASSE_PROCESSO", "TP_ASSUNTO_PRINCIPAL", "TP_STATUS_PROCESSO",
            "Processo de Interesse", "Produto", 
            "dt_distribuicao_original", "dt_distribuicao_tratada", "fl_interferencia_data", 
            "dt_movimentacao_recente", "fl_ult_movto_5_anos",
            "Ageing", "FATOR_INPC", "VL_CAUSA_PREDICTUS", "Valor Atualizado Predictus"
        ]
        
        for col in cols_order:
            if col not in df_final.columns:
                df_final[col] = ""
                
        df_final = df_final[cols_order]
        df_final = df_final.fillna("")

        return df_final

    def export_m3(self, df_final) -> str:
        out_path = self.build_output_path("m3")
        wb = Workbook()
        
        ws1 = wb.active
        ws1.title = "Devedores 360"
        
        h1 = list(df_final.columns)
        ws1.append(h1)
        
        for r_idx, row_data in enumerate(df_final.itertuples(index=False), 2):
            for c_idx, value in enumerate(row_data, 1):
                colname = h1[c_idx-1]
                cell = ws1.cell(r_idx, c_idx)
                
                if colname in ("VL_CAUSA_PREDICTUS", "Valor Atualizado Predictus", "Vl. Total Caso"):
                    if pd.isna(value) or str(value).strip() == "": cell.value = ""
                    else:
                        try:
                            cell.value = float(str(value).replace(',', '.')) if isinstance(value, str) else float(value)
                            cell.number_format = '#,##0.00'
                        except Exception: cell.value = str(value)
                elif colname == "Ageing":
                    if pd.isna(value) or str(value).strip() == "": cell.value = ""
                    else:
                        try:
                            cell.value = float(value)
                            cell.number_format = '#,##0.00'
                        except Exception: cell.value = str(value)
                elif colname in ("Processo de Interesse", "fl_interferencia_data"):
                    cell.value = int(value) if not pd.isna(value) and value != "" else ""
                elif colname in ("dt_distribuicao_original", "dt_distribuicao_tratada", "dt_movimentacao_recente"):
                    if pd.isna(value) or str(value).strip() == "" or str(value) == "NaT":
                        cell.value = ""
                    else:
                        try:
                            if isinstance(value, str):
                                # Se estiver no padrão ISO (YYYY-MM-DD), não usa dayfirst
                                if "-" in value and len(value.split("-")[0]) == 4:
                                    d_val = pd.to_datetime(value).date()
                                else:
                                    d_val = pd.to_datetime(value, dayfirst=True).date()
                            else:
                                d_val = value.date() if hasattr(value, 'date') else value
                            cell.value = d_val
                            cell.number_format = 'DD/MM/YYYY'
                        except Exception: cell.value = str(value)
                elif colname in ("FATOR_INPC"):
                    if pd.isna(value) or str(value).strip() == "": cell.value = ""
                    elif isinstance(value, (int, float)):
                        cell.value = float(value)
                        cell.number_format = '0.000000'
                    else: cell.value = str(value)
                else: 
                    cell.value = "" if pd.isna(value) else str(value)

        wb.save(out_path)
        return out_path

    def _build_m4_ui(self):
        parent = self.frames["m4"]
        state = self.states["m4"]

        top = self.create_card(parent, "1) Entrada de arquivos")

        ctk.CTkLabel(top, text="Nome da carteira:", font=get_font(12), text_color=THEME["text_main"]).grid(row=1, column=0, sticky="w", padx=16, pady=8)
        self.m4_cb_portfolio = ctk.CTkComboBox(top, variable=state["portfolio_name"], width=300, font=get_font(12), dropdown_font=get_font(12), command=lambda v: self.on_portfolio_selected("m4", v))
        self.m4_cb_portfolio.grid(row=1, column=1, sticky="w", padx=10, pady=8)
        self.m4_cb_portfolio.bind("<Return>", lambda e: self.on_portfolio_selected("m4", e))

        ctk.CTkLabel(top, text="Base de Casos x Partes - 1A (.xlsx):", font=get_font(12), text_color=THEME["text_main"]).grid(row=2, column=0, sticky="w", padx=16, pady=8)
        ctk.CTkEntry(top, textvariable=state["file_path"], width=400, font=get_font(12), height=32).grid(row=2, column=1, sticky="we", padx=10, pady=8)
        self.create_secondary_btn(top, "Selecionar arquivo...", lambda: self.on_pick_file("m4")).grid(row=2, column=2, padx=16, pady=8)

        ctk.CTkLabel(top, text="Base Robôs - 1B (.xlsx):", font=get_font(12), text_color=THEME["text_main"]).grid(row=3, column=0, sticky="w", padx=16, pady=(8, 16))
        ctk.CTkEntry(top, textvariable=state["predictus_path"], width=400, font=get_font(12), height=32).grid(row=3, column=1, sticky="we", padx=10, pady=(8, 16))
        self.create_secondary_btn(top, "Selecionar Robôs...", self.on_pick_predictus_m4).grid(row=3, column=2, padx=16, pady=(8, 16))
        top.columnconfigure(1, weight=1)

        mid = self.create_card(parent, "2) Mapeamento de campos da Base de Casos x Partes (1A)")

        ctk.CTkLabel(mid, text="Aba da base (única):", font=get_font(12, "bold"), text_color=THEME["text_main"]).grid(row=1, column=0, sticky="w", padx=16, pady=(6, 10))
        self.m4_sheet_cb = ctk.CTkComboBox(mid, variable=state["input_sheet"], state="readonly", values=[], font=get_font(12), dropdown_font=get_font(12), height=32, command=lambda v, m="m4": self.on_input_sheet_selected(v, m))
        self.m4_sheet_cb.grid(row=1, column=1, columnspan=2, sticky="we", padx=10, pady=(6, 10))

        for j, h in enumerate(["Campo padrão", "Coluna (linha A)", ""]):
            ctk.CTkLabel(mid, text=h, font=get_font(12, "bold"), text_color=THEME["text_main"]).grid(row=2, column=j, sticky="w", padx=16, pady=6)

        m4_obrigatorios = ["Documento Parte"]
        self.m4_widgets = {}
        for i, field in enumerate(["Documento Parte", "Caso", "Nome Parte"], start=3):
            obrig = field in m4_obrigatorios
            lbl_txt = f"{field} *" if obrig else field
            lbl_color = THEME["danger"] if obrig else THEME["text_main"]
            ctk.CTkLabel(mid, text=lbl_txt, font=get_font(12, "bold" if obrig else "normal"), text_color=lbl_color).grid(row=i, column=0, sticky="w", padx=16, pady=6)
            ccb = ctk.CTkComboBox(mid, variable=state["mapping"][field]["col"], state="disabled", values=[], font=get_font(12), dropdown_font=get_font(12), height=32)
            ccb.grid(row=i, column=1, sticky="we", padx=10, pady=6)
            self.create_secondary_btn(mid, "Limpar", lambda f=field, m="m4": self.clear_field(m, f), width=100).grid(row=i, column=2, sticky="e", padx=16, pady=6)
            self.m4_widgets[field] = {"col_cb": ccb}
        legenda_row = 3 + len(["Documento Parte", "Caso", "Nome Parte"])
        ctk.CTkLabel(mid, text="* campo obrigatório", font=get_font(11), text_color=THEME["danger"]).grid(row=legenda_row, column=0, columnspan=3, sticky="w", padx=16, pady=(4, 14))
        mid.columnconfigure(1, weight=1)

        bottom = ctk.CTkFrame(parent, fg_color="transparent")
        bottom.pack(fill="both", expand=True, padx=20, pady=(15, 20))
        
        actions = ctk.CTkFrame(bottom, corner_radius=8, fg_color=THEME["bg_card"], border_width=1, border_color=THEME["border"])
        actions.pack(fill="x", pady=(0, 15))
        ctk.CTkLabel(actions, text="3) Processamento", font=get_font(14, "bold"), text_color=THEME["text_heading"]).grid(row=0, column=0, columnspan=3, sticky="w", padx=16, pady=(16,8))

        self.m4_progress = ctk.CTkProgressBar(actions, mode="indeterminate", progress_color=THEME["primary"][0])
        self.m4_progress.grid(row=1, column=0, sticky="we", padx=16, pady=(10, 20))
        self.m4_progress.set(0)

        self.create_primary_btn(actions, "Extrair e Salvar", self.run_extract_thread_m4).grid(row=1, column=1, padx=(0, 10), pady=(10, 20))
        self.create_secondary_btn(actions, "Limpar Tudo", lambda: self.clear_all("m4")).grid(row=1, column=2, padx=10, pady=(10, 20))
        actions.columnconfigure(0, weight=1)
        
        ctk.CTkLabel(parent, textvariable=state["status"], anchor="w", font=get_font(12), text_color=THEME["text_main"], fg_color=THEME["status_bg"], corner_radius=5).pack(fill="x", padx=20, pady=(0, 20), ipady=6)

    def run_extract_thread_m4(self):
        if not self.validate_mapping("m4"): return
        self.save_settings("m4")
        def worker():
            try:
                self.m4_progress.start()
                self.set_module_status("m4", "Processando Tratamento Dataself...")
                
                # --- ATUALIZADO PARA RECEBER O DF_ERV ---
                df_1a, df_indicios, df_layer2, tabs_to_copy, df_erv = self.extract_m4()
                out_path = self.export_m4("m4", df_1a, df_indicios, df_layer2, tabs_to_copy, df_erv)
                
                self.set_module_status("m4", f"Concluído. Saída gerada em: {out_path}")
                messagebox.showinfo("Concluído", f"Processamento concluído com sucesso.\nArquivo gerado:\n{out_path}")
            except Exception as e:
                messagebox.showerror("Erro no processamento", str(e))
                self.set_module_status("m4", "Erro no processamento.")
            finally:
                self.m4_progress.stop()
                self.m4_progress.set(0)
        threading.Thread(target=worker, daemon=True).start()

    def extract_m4(self):
        state = self.states["m4"]
        
        path = state["file_path"].get()
        series_map = {}
        for field, m in state["mapping"].items():
            sheet = m["sheet"].get()
            col_display = m["col"].get()
            if not sheet or not col_display:
                series_map[field] = pd.Series(dtype=str)
                continue
            col_letter = state["sheet_map"][sheet][col_display]
            tmp = pd.read_excel(path, sheet_name=sheet, header=0, usecols=col_letter, dtype=str, keep_default_na=False, engine="openpyxl")
            series_map[field] = tmp.iloc[:, 0].fillna("")

        max_len = max([len(s) for s in series_map.values()] or [0])
        for field in state["mapping"].keys():
            if field not in series_map or series_map[field].empty:
                series_map[field] = pd.Series([""] * max_len, dtype=str)

        base = {k: v.reindex(range(max_len)).fillna("") for k, v in series_map.items()}
        df_1a = pd.DataFrame({"Documento Parte": base["Documento Parte"], "Caso": base["Caso"], "Nome Parte": base["Nome Parte"]})
        
        df_1a["Documento_Tratado"] = df_1a["Documento Parte"].apply(lambda x: tratar_documento_pf_pj(x, ""))
        df_1a = df_1a[df_1a["Documento_Tratado"] != ""]
        df_1a = df_1a.drop_duplicates(subset=["Documento_Tratado"], keep="first") 

        robots_paths_str = state["predictus_path"].get()
        robots_paths = [p.strip() for p in robots_paths_str.split(";") if p.strip()]

        def safe_col(df, idx):
            if idx < len(df.columns): return df.iloc[:, idx]
            return pd.Series([""] * len(df))

        raw_cafir_list = []
        raw_sigef_list = []
        raw_precatorio_list = []
        raw_ecac_list = []
        
        abas_origem = [
            "Resumo Sigef", "NWPF Cafir Imoveis", "NWPJ CAFIR Imoveis", "NWPF Part Societaria",
            "NWPJ Empresas Coligadas", "NWPJ Filiais", "NWPJ Socios", "Relacionamento Cnpj",
            "Dados Rel Economico Atual", "Dados Rel Economicos", "Dados Relacionamento Pessoal"
        ]
        raw_tabs_dict = {aba: [] for aba in abas_origem}

        for r_path in robots_paths:
            if not os.path.exists(r_path): continue

            try:
                df_prec = pd.read_excel(r_path, sheet_name="PRECATORIO_BTG", dtype=str, engine="openpyxl")
                raw_precatorio_list.append(df_prec)
            except Exception: pass

            try:
                df_ecac = pd.read_excel(r_path, sheet_name="Resumo Ecac Consulta", dtype=str, engine="openpyxl")
                raw_ecac_list.append(df_ecac)
            except Exception: pass

            for aba in ["NWPF Cafir Imoveis", "NWPJ CAFIR Imoveis"]:
                try:
                    df_cafir = pd.read_excel(r_path, sheet_name=aba, dtype=str, header=0, engine="openpyxl")
                    df_c = pd.DataFrame({
                        "Documento": safe_col(df_cafir, 0), 
                        "Área": safe_col(df_cafir, 2), 
                        "NIRF": safe_col(df_cafir, 5),
                        "Municipio": safe_col(df_cafir, 4), 
                        "UF": safe_col(df_cafir, 8),         
                        "Origem": aba
                    })
                    raw_cafir_list.append(df_c)
                except Exception: pass

            try:
                df_sigef = pd.read_excel(r_path, sheet_name="Resumo Sigef", dtype=str, header=0, engine="openpyxl")
                df_s = pd.DataFrame({
                    "Documento": safe_col(df_sigef, 0), 
                    "CODIGO": safe_col(df_sigef, 2), 
                    "Área": safe_col(df_sigef, 5),
                    "Municipio": safe_col(df_sigef, 15), 
                    "UF": safe_col(df_sigef, 16),         
                    "Origem": "SIGEF"
                })
                raw_sigef_list.append(df_s)
            except Exception: pass

            for aba in abas_origem:
                try:
                    df_tab = pd.read_excel(r_path, sheet_name=aba, dtype=str, engine="openpyxl")
                    raw_tabs_dict[aba].append(df_tab)
                except Exception: pass

        df_prec_agg = pd.DataFrame(columns=["Documento_Tratado", "Valor Precatorio"])
        if raw_precatorio_list:
            df_p = pd.concat(raw_precatorio_list, ignore_index=True)
            doc_col = next((c for c in df_p.columns if str(c).strip().lower() == "documento"), None)
            val_col = next((c for c in df_p.columns if str(c).strip().lower() == "precatorios.vlr_total"), None)
            if doc_col and val_col:
                df_p["_doc_tratado"] = df_p[doc_col].apply(lambda x: tratar_documento_pf_pj(x, ""))
                df_p["_val_num"] = df_p[val_col].apply(parse_br).fillna(0.0)
                df_prec_agg = df_p.groupby("_doc_tratado", as_index=False)["_val_num"].sum()
                df_prec_agg = df_prec_agg.rename(columns={"_doc_tratado": "Documento_Tratado", "_val_num": "Valor Precatorio"})

        df_ecac_agg = pd.DataFrame(columns=["Documento_Tratado", "Valor Dívida Ecac"])
        if raw_ecac_list:
            df_e = pd.concat(raw_ecac_list, ignore_index=True)
            doc_col = next((c for c in df_e.columns if str(c).strip().upper() == "DOCUMENTO"), None)
            val_col = next((c for c in df_e.columns if str(c).strip().upper() == "VALOR DA DÍVIDA"), None)
            if doc_col and val_col:
                df_e["_doc_tratado"] = df_e[doc_col].apply(lambda x: tratar_documento_pf_pj(x, ""))
                df_e["_val_num"] = df_e[val_col].apply(parse_br).fillna(0.0)
                df_ecac_agg = df_e.groupby("_doc_tratado", as_index=False)["_val_num"].sum()
                df_ecac_agg = df_ecac_agg.rename(columns={"_doc_tratado": "Documento_Tratado", "_val_num": "Valor Dívida Ecac"})

        df_1a = df_1a.merge(df_prec_agg, on="Documento_Tratado", how="left")
        df_1a = df_1a.merge(df_ecac_agg, on="Documento_Tratado", how="left")
        
        dfs_indicios = []
        if raw_cafir_list:
            df_c_full = pd.concat(raw_cafir_list, ignore_index=True)
            df_c_full = df_c_full.drop_duplicates() 
            df_c_full["Área"] = df_c_full["Área"].apply(parse_br)
            df_c_full = df_c_full[(df_c_full["Área"].notna()) & (df_c_full["Área"] > 0) & (df_c_full["NIRF"].notna()) & (df_c_full["NIRF"].astype(str).str.strip() != "")]
            if not df_c_full.empty:
                df_c_full["NIRF_Count"] = df_c_full.groupby("NIRF")["Documento"].transform("count")
                df_c_full["Área_Ajustada"] = df_c_full["Área"] / df_c_full["NIRF_Count"]
                df_c_full["Documento_Tratado"] = df_c_full["Documento"].apply(lambda x: tratar_documento_pf_pj(x, ""))
                df_c_merged = df_c_full.merge(df_1a[["Documento_Tratado", "Caso", "Nome Parte"]], on="Documento_Tratado", how="left")
                df_final_cafir = pd.DataFrame({
                    "Documento": df_c_merged["Documento"], "Caso": df_c_merged["Caso"], "Nome Parte": df_c_merged["Nome Parte"],
                    "Origem": df_c_merged["Origem"], "Municipio": df_c_merged["Municipio"], "UF": df_c_merged["UF"], 
                    "Área": df_c_merged["Área_Ajustada"],
                    "Código Local (NIRF/SIGEF)": df_c_merged["NIRF"],
                    "Área Total Original": df_c_merged["Área"]
                })
                dfs_indicios.append(df_final_cafir)

        if raw_sigef_list:
            df_s_full = pd.concat(raw_sigef_list, ignore_index=True)
            df_s_full = df_s_full.drop_duplicates() 
            df_s_full["Área"] = df_s_full["Área"].apply(parse_br)
            df_s_full = df_s_full[(df_s_full["Área"].notna()) & (df_s_full["Área"] > 0) & (df_s_full["CODIGO"].notna()) & (df_s_full["CODIGO"].astype(str).str.strip() != "")]
            if not df_s_full.empty:
                df_s_full["CODIGO_Count"] = df_s_full.groupby("CODIGO")["Documento"].transform("count")
                df_s_full["Área_Ajustada"] = df_s_full["Área"] / df_s_full["CODIGO_Count"]
                df_s_full["Documento_Tratado"] = df_s_full["Documento"].apply(lambda x: tratar_documento_pf_pj(x, ""))
                df_s_merged = df_s_full.merge(df_1a[["Documento_Tratado", "Caso", "Nome Parte"]], on="Documento_Tratado", how="left")
                df_final_sigef = pd.DataFrame({
                    "Documento": df_s_merged["Documento"], "Caso": df_s_merged["Caso"], "Nome Parte": df_s_merged["Nome Parte"],
                    "Origem": df_s_merged["Origem"], "Municipio": df_s_merged["Municipio"], "UF": df_s_merged["UF"], 
                    "Área": df_s_merged["Área_Ajustada"],
                    "Código Local (NIRF/SIGEF)": df_s_merged["CODIGO"],
                    "Área Total Original": df_s_merged["Área"]
                })
                dfs_indicios.append(df_final_sigef)

        df_indicios = pd.concat(dfs_indicios, ignore_index=True) if dfs_indicios else pd.DataFrame(columns=["Documento", "Caso", "Nome Parte", "Origem", "Municipio", "UF", "Área", "Código Local (NIRF/SIGEF)", "Área Total Original"])
        
        cols_indicios = ["Documento", "Caso", "Nome Parte", "Origem", "Municipio", "UF", "Comarca", "Área", "Código Local (NIRF/SIGEF)", "Área Total Original"]
        
        if not df_indicios.empty:
            df_indicios["Municipio_Clean"] = df_indicios["Municipio"].apply(clean_municipio)
            df_indicios["UF_Clean"] = df_indicios["UF"].apply(lambda x: str(x).strip().upper() if not pd.isna(x) else "")
            
            comarcas_map = load_comarcas_mapping()
            
            def get_comarca(row):
                city_key = str(row["Municipio_Clean"]).upper()
                uf_key = str(row["UF_Clean"])
                if (city_key, uf_key) in comarcas_map: return comarcas_map[(city_key, uf_key)]
                elif (city_key, "") in comarcas_map: return comarcas_map[(city_key, "")]
                return row["Municipio_Clean"] 
                
            df_indicios["Comarca"] = df_indicios.apply(get_comarca, axis=1)
            df_indicios["Municipio"] = df_indicios["Municipio_Clean"]
            df_indicios["UF"] = df_indicios["UF_Clean"]
            df_indicios = df_indicios.fillna("")
            
            for col in cols_indicios:
                if col not in df_indicios.columns: df_indicios[col] = ""
            df_indicios = df_indicios[cols_indicios]

        # ==========================================
        # CONSTRUÇÃO DA NOVA ABA ERV (INCRA)
        # ==========================================
        df_erv = df_indicios.copy()
        if not df_erv.empty:
            def norm_str(s):
                if pd.isna(s): return ""
                t = str(s).strip().upper().translate(TRANS_DELETE_SPECIALS).translate(TRANS_ACENTOS)
                return re.sub(r"\s+", " ", t).strip()

            df_erv["uf_norm"] = df_erv["UF"].apply(norm_str)
            df_erv["cidade_norm"] = df_erv["Municipio"].apply(norm_str)
            
            raw_mercados = load_mercados_incra()
            df_mercados = pd.DataFrame(raw_mercados)
            if not df_mercados.empty:
                df_mercados["uf_norm"] = df_mercados["uf"].apply(norm_str)
                df_mercados["cidade_norm"] = df_mercados["cidade"].apply(norm_str)
                # Garante que não haja duplicidade de chaves no dicionário de mercado para não multiplicar linhas
                df_mercados = df_mercados.drop_duplicates(subset=["uf_norm", "cidade_norm"])
                df_erv = df_erv.merge(df_mercados[["uf_norm", "cidade_norm", "codigo_mercado"]], on=["uf_norm", "cidade_norm"], how="left")
            else:
                df_erv["codigo_mercado"] = np.nan
                
            df_erv["codigo_mercado"] = df_erv["codigo_mercado"].fillna("N/A")
            
            price_dict = construir_price_dict_incra(norm_str)
            macros_target = MACROS_TARGET_INCRA
            price_cols = df_erv.apply(
                lambda r: aplicar_precos_incra_row(r, "Área", price_dict),
                axis=1,
            )
            df_erv = pd.concat([df_erv, price_cols], axis=1)
            df_erv.drop(columns=["uf_norm", "cidade_norm"], inplace=True)
            
            base_cols = cols_indicios + ["codigo_mercado"]
            price_cols_list = [f"vti_{k}" for k in macros_target.keys()] + [f"vtn_{k}" for k in macros_target.keys()]
            final_erv_cols = base_cols + price_cols_list
            df_erv = df_erv[final_erv_cols]
        else:
            df_erv = pd.DataFrame(columns=cols_indicios + ["codigo_mercado", "vti_geral", "vti_agricola", "vti_pecuaria", "vti_floresta", "vti_exp_mista", "vtn_geral", "vtn_agricola", "vtn_pecuaria", "vtn_floresta", "vtn_exp_mista"])


        # ==========================================
        # PREPARAÇÃO DE TABS E LAYER 2
        # ==========================================
        tabs_to_copy = {}
        for aba, dfs in raw_tabs_dict.items():
            if dfs:
                df_concat = pd.concat(dfs, ignore_index=True)
                df_concat = df_concat.drop_duplicates()
                tabs_to_copy[aba] = df_concat.fillna("")

        layer2_list = []
        def process_layer2(aba, doc_idx, rel_doc_idx, rel_nome_idx, relacao_val, relacao_idx=None, filter_col_idx=None, filter_vals=None):
            if aba in tabs_to_copy and not tabs_to_copy[aba].empty:
                df_tab = tabs_to_copy[aba]
                doc_col = safe_col(df_tab, doc_idx)
                rel_doc_col = safe_col(df_tab, rel_doc_idx)
                rel_nome_col = safe_col(df_tab, rel_nome_idx)
                
                if relacao_idx is not None: relacao_col = safe_col(df_tab, relacao_idx)
                else: relacao_col = pd.Series([relacao_val] * len(df_tab))
                    
                df_l2 = pd.DataFrame({
                    "Documento parte": doc_col, "Documento relacionado": rel_doc_col,
                    "Nome relacionado": rel_nome_col, "Relação": relacao_col, "Origem": aba
                })
                
                if filter_col_idx is not None and filter_vals is not None:
                    filt_col = safe_col(df_tab, filter_col_idx).fillna("").str.strip().str.upper()
                    df_l2 = df_l2[filt_col.isin([v.upper() for v in filter_vals])]
                    
                df_l2 = df_l2[df_l2["Documento relacionado"].fillna("").str.strip() != ""]
                if df_l2.empty: return
                
                df_l2["Documento_Tratado"] = df_l2["Documento parte"].apply(lambda x: tratar_documento_pf_pj(x, ""))
                df_l2["Documento relacionado"] = df_l2["Documento relacionado"].apply(lambda x: tratar_documento_pf_pj(x, ""))
                
                df_l2 = df_l2.merge(df_1a[["Documento_Tratado", "Caso", "Nome Parte"]], on="Documento_Tratado", how="inner")
                df_l2 = df_l2.rename(columns={"Caso": "Caso Consolidado", "Nome Parte": "Nome da parte"})
                df_l2["Camada"] = "Layer 2"
                
                layer2_list.append(df_l2[["Documento parte", "Nome da parte", "Caso Consolidado", "Documento relacionado", "Nome relacionado", "Camada", "Origem", "Relação"]])

        process_layer2("NWPF Part Societaria", 0, 3, 13, "SOCIO")
        process_layer2("NWPJ Empresas Coligadas", 0, 3, 6, "COLIGADA")
        process_layer2("NWPJ Filiais", 0, 2, 6, "FILIAL")
        process_layer2("NWPJ Socios", 0, 2, 5, "SOCIO")
        process_layer2("Relacionamento Cnpj", 0, 1, 4, None, relacao_idx=5, filter_col_idx=5, filter_vals=["OWNERSHIP", "QSA", "REPRESENTANTELEGAL", "Ownership"])
        process_layer2("Dados Rel Economico Atual", 0, 1, 5, None, relacao_idx=6)
        process_layer2("Dados Rel Economicos", 0, 1, 4, None, relacao_idx=5, filter_col_idx=5, filter_vals=["OWNERSHIP", "PARTNER", "LEGAL REPRESENTATIVE"])
        process_layer2("Dados Relacionamento Pessoal", 0, 1, 4, None, relacao_idx=5, filter_col_idx=5, filter_vals=["BROTHER", "FATHER", "MOTHER", "PARTNER", "SPOUSE", "SON"])
        
        if layer2_list:
            df_layer2 = pd.concat(layer2_list, ignore_index=True)
            df_layer2 = df_layer2[df_layer2["Documento relacionado"].notna()]
            df_layer2 = df_layer2[df_layer2["Documento relacionado"].astype(str).str.strip() != ""]
            df_layer2 = df_layer2.fillna("").astype(str)
            df_layer2 = df_layer2.drop_duplicates()
            df_layer2 = df_layer2.groupby(["Documento parte", "Caso Consolidado", "Documento relacionado", "Camada"], as_index=False).max()
            
            cols_l2 = ["Documento parte", "Nome da parte", "Caso Consolidado", "Documento relacionado", "Nome relacionado", "Camada", "Origem", "Relação"]
            for col in cols_l2:
                if col not in df_layer2.columns: df_layer2[col] = ""
            df_layer2 = df_layer2[cols_l2]
        else:
            df_layer2 = pd.DataFrame(columns=["Documento parte", "Nome da parte", "Caso Consolidado", "Documento relacionado", "Nome relacionado", "Camada", "Origem", "Relação"])

        df_1a_out = df_1a[["Documento Parte", "Caso", "Nome Parte", "Valor Precatorio", "Valor Dívida Ecac"]].copy()
        df_1a_out["Documento Parte"] = df_1a_out["Documento Parte"].fillna("")
        df_1a_out["Caso"] = df_1a_out["Caso"].fillna("")
        df_1a_out["Nome Parte"] = df_1a_out["Nome Parte"].fillna("")
        df_1a_out["Valor Precatorio"] = df_1a_out["Valor Precatorio"].fillna(0.0)
        df_1a_out["Valor Dívida Ecac"] = df_1a_out["Valor Dívida Ecac"].fillna(0.0)

        # --- RETORNO ATUALIZADO COM O DF_ERV ---
        return df_1a_out, df_indicios, df_layer2, tabs_to_copy, df_erv

    def export_m4(self, mod, df_1a, df_indicios, df_layer2, tabs_to_copy, df_erv) -> str:
        out_path = self.build_output_path(mod)
        wb = Workbook()
        
        ws1 = wb.active
        ws1.title = "Layer 1"
        h1 = list(df_1a.columns)
        ws1.append(h1)
        for r_idx, row_data in enumerate(df_1a.itertuples(index=False), 2):
            for c_idx, val in enumerate(row_data, 1):
                colname = h1[c_idx-1]
                cell = ws1.cell(r_idx, c_idx)
                if colname in ("Valor Precatorio", "Valor Dívida Ecac"):
                    if pd.isna(val) or str(val).strip() == "": cell.value = 0.0
                    else: cell.value = float(val)
                    cell.number_format = '#,##0.00'
                else:
                    cell.value = "" if pd.isna(val) else str(val)

        ws2 = wb.create_sheet(title="Locais de indício")
        h2 = list(df_indicios.columns)
        ws2.append(h2)
        for r_idx, row_data in enumerate(df_indicios.itertuples(index=False), 2):
            for c_idx, val in enumerate(row_data, 1):
                colname = h2[c_idx-1]
                cell = ws2.cell(r_idx, c_idx)
                if colname in ("Área", "Área Total Original"):
                    if pd.isna(val) or str(val).strip() == "": cell.value = ""
                    else: cell.value = float(val); cell.number_format = '#,##0.00'
                else:
                    cell.value = "" if pd.isna(val) else str(val)

        # ======== INSERÇÃO DA ABA ERV ========
        ws_erv = wb.create_sheet(title="ERV")
        h_erv = list(df_erv.columns)
        ws_erv.append(h_erv)
        for r_idx, row_data in enumerate(df_erv.itertuples(index=False), 2):
            for c_idx, val in enumerate(row_data, 1):
                colname = h_erv[c_idx-1]
                cell = ws_erv.cell(r_idx, c_idx)
                
                if colname in ("Área", "Área Total Original") or colname.startswith("vti_") or colname.startswith("vtn_"):
                    if pd.isna(val) or str(val).strip() == "": cell.value = ""
                    else: cell.value = float(val); cell.number_format = '#,##0.00'
                else:
                    cell.value = "" if pd.isna(val) else str(val)

        ws3 = wb.create_sheet(title="Layer 2")
        h3 = list(df_layer2.columns)
        ws3.append(h3)
        for r_idx, row_data in enumerate(df_layer2.itertuples(index=False), 2):
            for c_idx, val in enumerate(row_data, 1):
                ws3.cell(r_idx, c_idx).value = "" if pd.isna(val) else str(val)

        for tab_name, df_tab in tabs_to_copy.items():
            ws_tab = wb.create_sheet(title=tab_name[:31]) 
            h_tab = list(df_tab.columns)
            ws_tab.append(h_tab)
            for r_idx, row_data in enumerate(df_tab.itertuples(index=False), 2):
                for c_idx, val in enumerate(row_data, 1):
                    ws_tab.cell(r_idx, c_idx).value = "" if pd.isna(val) else str(val)

        wb.save(out_path)
        return out_path

    # =========================
    # UI E LÓGICA - MÓDULO 5 (TRATAMENTO FWJ)
    # =========================
    def _build_m5_ui(self):
        parent = self.frames["m5"]
        state = self.states["m5"]

        top = self.create_card(parent, "1) Entrada de arquivos")

        ctk.CTkLabel(top, text="Nome da carteira:", font=get_font(12), text_color=THEME["text_main"]).grid(row=1, column=0, sticky="w", padx=16, pady=8)
        self.m5_cb_portfolio = ctk.CTkComboBox(top, variable=state["portfolio_name"], width=300, font=get_font(12), dropdown_font=get_font(12), command=lambda v: self.on_portfolio_selected("m5", v))
        self.m5_cb_portfolio.grid(row=1, column=1, sticky="w", padx=10, pady=8)
        self.m5_cb_portfolio.bind("<Return>", lambda e: self.on_portfolio_selected("m5", e))

        ctk.CTkLabel(top, text="Base CNJ x Caso (.xlsx, .xls):", font=get_font(12), text_color=THEME["text_main"]).grid(row=2, column=0, sticky="w", padx=16, pady=8)
        ctk.CTkEntry(top, textvariable=state["file_path"], width=400, font=get_font(12), height=32).grid(row=2, column=1, sticky="we", padx=10, pady=8)
        self.create_secondary_btn(top, "Selecionar arquivo...", lambda: self.on_pick_file("m5")).grid(row=2, column=2, padx=16, pady=8)

        ctk.CTkLabel(top, text="Base Framework (.xlsx, .xls):", font=get_font(12), text_color=THEME["text_main"]).grid(row=3, column=0, sticky="w", padx=16, pady=(8, 16))
        ctk.CTkEntry(top, textvariable=state["predictus_path"], width=400, font=get_font(12), height=32).grid(row=3, column=1, sticky="we", padx=10, pady=(8, 16))
        self.create_secondary_btn(top, "Selecionar Framework...", lambda: self.on_pick_predictus("m5")).grid(row=3, column=2, padx=16, pady=(8, 16))
        top.columnconfigure(1, weight=1)

        mid = self.create_card(parent, "2) Mapeamento de campos da Base CNJ x Caso")

        ctk.CTkLabel(mid, text="Aba da base (única):", font=get_font(12, "bold"), text_color=THEME["text_main"]).grid(row=1, column=0, sticky="w", padx=16, pady=(6, 10))
        self.m5_sheet_cb = ctk.CTkComboBox(mid, variable=state["input_sheet"], state="readonly", values=[], font=get_font(12), dropdown_font=get_font(12), height=32, command=lambda v, m="m5": self.on_input_sheet_selected(v, m))
        self.m5_sheet_cb.grid(row=1, column=1, columnspan=2, sticky="we", padx=10, pady=(6, 10))

        for j, h in enumerate(["Campo padrão", "Coluna (linha A)", ""]):
            ctk.CTkLabel(mid, text=h, font=get_font(12, "bold"), text_color=THEME["text_main"]).grid(row=2, column=j, sticky="w", padx=16, pady=6)

        m5_obrigatorios = ["CNJ"]
        self.m5_widgets = {}
        for i, field in enumerate(["CNJ", "Caso"], start=3):
            obrig = field in m5_obrigatorios
            lbl_txt = f"{field} *" if obrig else field
            lbl_color = THEME["danger"] if obrig else THEME["text_main"]
            ctk.CTkLabel(mid, text=lbl_txt, font=get_font(12, "bold" if obrig else "normal"), text_color=lbl_color).grid(row=i, column=0, sticky="w", padx=16, pady=6)
            ccb = ctk.CTkComboBox(mid, variable=state["mapping"][field]["col"], state="disabled", values=[], font=get_font(12), dropdown_font=get_font(12), height=32)
            ccb.grid(row=i, column=1, sticky="we", padx=10, pady=6)
            self.create_secondary_btn(mid, "Limpar", lambda f=field, m="m5": self.clear_field(m, f), width=100).grid(row=i, column=2, sticky="e", padx=16, pady=6)
            self.m5_widgets[field] = {"col_cb": ccb}
        legenda_row = 3 + len(["CNJ", "Caso"])
        ctk.CTkLabel(mid, text="* campo obrigatório", font=get_font(11), text_color=THEME["danger"]).grid(row=legenda_row, column=0, columnspan=3, sticky="w", padx=16, pady=(4, 14))
        mid.columnconfigure(1, weight=1)

        bottom = ctk.CTkFrame(parent, fg_color="transparent")
        bottom.pack(fill="both", expand=True, padx=20, pady=(15, 20))
        
        actions = ctk.CTkFrame(bottom, corner_radius=8, fg_color=THEME["bg_card"], border_width=1, border_color=THEME["border"])
        actions.pack(fill="x", pady=(0, 15))
        ctk.CTkLabel(actions, text="3) Processamento", font=get_font(14, "bold"), text_color=THEME["text_heading"]).grid(row=0, column=0, columnspan=3, sticky="w", padx=16, pady=(16,8))

        self.m5_progress = ctk.CTkProgressBar(actions, mode="indeterminate", progress_color=THEME["primary"][0])
        self.m5_progress.grid(row=1, column=0, sticky="we", padx=16, pady=(10, 20))
        self.m5_progress.set(0)

        self.create_primary_btn(actions, "Extrair e Salvar", self.run_extract_thread_m5).grid(row=1, column=1, padx=(0, 10), pady=(10, 20))
        self.create_secondary_btn(actions, "Limpar Tudo", lambda: self.clear_all("m5")).grid(row=1, column=2, padx=10, pady=(10, 20))
        actions.columnconfigure(0, weight=1)
        
        ctk.CTkLabel(parent, textvariable=state["status"], anchor="w", font=get_font(12), text_color=THEME["text_main"], fg_color=THEME["status_bg"], corner_radius=5).pack(fill="x", padx=20, pady=(0, 20), ipady=6)

    def run_extract_thread_m5(self):
        if not self.validate_mapping("m5"): return
        self.save_settings("m5")
        def worker():
            try:
                self.m5_progress.start()
                self.set_module_status("m5", "Processando Tratamento FWJ e Garantias...")
                
                df_1, df_2, df_3, df_gar, df_rur, df_gar_raw = self.extract_m5()
                out_path = self.export_m5(df_1, df_2, df_3, df_gar, df_rur, df_gar_raw)
                
                self.set_module_status("m5", f"Concluído. Saída gerada em: {out_path}")
                messagebox.showinfo("Concluído", f"Processamento concluído com sucesso.\nArquivo gerado:\n{out_path}")
            except Exception as e:
                messagebox.showerror("Erro no processamento", str(e))
                self.set_module_status("m5", "Erro no processamento.")
            finally:
                self.m5_progress.stop()
                self.m5_progress.set(0)
        threading.Thread(target=worker, daemon=True).start()

    def extract_m5(self):
        import difflib
        
        state = self.states["m5"]
        path = state["file_path"].get()
        eng_base = None if path.lower().endswith(".xls") else "openpyxl"
        
        # 1. LEITURA RESTRITA AOS CAMPOS MAPEADOS (CNJ e Caso)
        series_map = {}
        max_len = 0
        
        for field, m in state["mapping"].items():
            sheet = m["sheet"].get()
            col_display = m["col"].get()
            if not sheet or not col_display:
                series_map[field] = pd.Series(dtype=str)
                continue
            col_letter = state["sheet_map"][sheet][col_display]
            tmp = pd.read_excel(path, sheet_name=sheet, header=0, usecols=col_letter, dtype=str, keep_default_na=False, engine=eng_base)
            s = tmp.iloc[:, 0].fillna("")
            series_map[field] = s
            max_len = max(max_len, len(s))

        for field in state["mapping"].keys():
            if field not in series_map or series_map[field].empty:
                series_map[field] = pd.Series([""] * max_len, dtype=str)

        df_1 = pd.DataFrame({
            "CNJ": series_map["CNJ"],
            "Caso": series_map["Caso"]
        })
        
        df_1["_CNJ_RAW"] = df_1["CNJ"]
        df_1["CNJ_TRATADO"] = df_1["_CNJ_RAW"].apply(lambda x: tratar_cnj(x)[1])
        
        fwj_paths = state["predictus_path"].get().split(";")
        fwj_paths = [p.strip() for p in fwj_paths if p.strip()]
        
        df_v_list = []
        df_f_list = []
        raw_garantias_list = []
        
        for fwj_path in fwj_paths:
            eng_fwj = None if fwj_path.lower().endswith(".xls") else "openpyxl"
            
            try:
                df_v_raw = pd.read_excel(fwj_path, sheet_name="Visao Geral", dtype=str, engine=eng_fwj)
                cnj_col = next((c for c in df_v_raw.columns if "CNJ" in str(c).upper()), None)
                fase_col = next((c for c in df_v_raw.columns if "FASE" in str(c).upper()), None)
                status_col = next((c for c in df_v_raw.columns if "STATUS" in str(c).upper()), None)
                
                if cnj_col:
                    df_v = pd.DataFrame()
                    df_v["CNJ"] = df_v_raw[cnj_col].fillna("")
                    df_v["Motivo"] = "Retorno OK"
                    if fase_col:
                        df_v["Fase"] = df_v_raw[fase_col].replace(["", "nan", "NaN", np.nan], "Ajuizamento").fillna("Ajuizamento")
                    else:
                        df_v["Fase"] = "Ajuizamento"
                        
                    if status_col:
                        df_v["Status"] = df_v_raw[status_col].fillna("")
                    else:
                        df_v["Status"] = ""
                        
                    df_v_list.append(df_v)
            except Exception: pass
            
            try:
                df_f_raw = pd.read_excel(fwj_path, sheet_name="Processos Faltantes", dtype=str, engine=eng_fwj)
                cnj_col = next((c for c in df_f_raw.columns if "CNJ" in str(c).upper()), None)
                motivo_col = next((c for c in df_f_raw.columns if "MOTIVO" in str(c).upper()), None)
                
                if cnj_col:
                    df_f = pd.DataFrame()
                    df_f["CNJ"] = df_f_raw[cnj_col].fillna("")
                    df_f["Motivo"] = df_f_raw[motivo_col].fillna("") if motivo_col else ""
                    df_f["Fase"] = "Ajuizamento"
                    df_f["Status"] = ""
                    df_f_list.append(df_f)
            except Exception: pass

            try:
                df_g_raw = pd.read_excel(fwj_path, sheet_name="Garantias", dtype=str, engine=eng_fwj)
                raw_garantias_list.append(df_g_raw)
            except Exception: pass
            
        if df_v_list or df_f_list:
            df_2 = pd.concat(df_v_list + df_f_list, ignore_index=True)
        else:
            df_2 = pd.DataFrame(columns=["CNJ", "Motivo", "Fase", "Status"])
            
        if not df_2.empty:
            df_2["CNJ_TRATADO"] = df_2["CNJ"].apply(lambda x: tratar_cnj(x)[1])
            df_2 = df_2.drop_duplicates(subset=["CNJ_TRATADO"], keep="first")
            
        if not df_2.empty:
            df_3 = pd.merge(df_1, df_2[["CNJ_TRATADO", "Motivo", "Fase", "Status"]], on="CNJ_TRATADO", how="left")
            df_3["Retorno FWJ"] = np.where(df_3["Motivo"].notna() & (df_3["Motivo"] != ""), 1, 0)
            df_3["Motivo"] = df_3["Motivo"].fillna("")
            df_3["Fase"] = df_3["Fase"].fillna("")
            df_3["Status"] = df_3["Status"].fillna("")
        else:
            df_3 = df_1.copy()
            df_3["Retorno FWJ"] = 0
            df_3["Motivo"] = ""
            df_3["Fase"] = ""
            df_3["Status"] = ""

        # ==========================================
        # MOTOR DE APROXIMAÇÃO TEXTUAL E DE-PARA FASE
        # ==========================================
        opcoes_fase = [
            "Ajuizamento", "Citação", "Busca de bens", "Penhora", 
            "Avaliação", "Expropriação", "Imissão na posse", "Recursos/EF. Susp."
        ]
        
        def normalizar_texto(s):
            if pd.isna(s): return ""
            t = str(s).strip().upper()
            t = t.translate(TRANS_DELETE_SPECIALS)
            t = t.translate(TRANS_ACENTOS)
            return re.sub(r"\s+", " ", t).strip()

        mapa_gabarito = {normalizar_texto(opt): opt for opt in opcoes_fase}
        chaves_gabarito = list(mapa_gabarito.keys())

        def buscar_fase_corrigida(val):
            val_norm = normalizar_texto(val)
            if not val_norm: return "Ajuizamento"
            if "EMBARGO" in val_norm: return "Recursos/EF. Susp."
            matches = difflib.get_close_matches(val_norm, chaves_gabarito, n=1, cutoff=0.5)
            if matches: return mapa_gabarito[matches[0]]
            return "Ajuizamento"

        df_3["Fase Corrigida"] = df_3["Fase"].apply(buscar_fase_corrigida)
        
        depara_fase = {
            "Ajuizamento": 1,
            "Citação": 2,
            "Busca de bens": 3,
            "Penhora": 4,
            "Avaliação": 5,
            "Expropriação": 6,
            "Imissão na posse": 7,
            "Recursos/EF. Susp.": 8
        }
        df_3["cd_fase"] = df_3["Fase Corrigida"].map(depara_fase).fillna(1).astype(int)

        # ==========================================
        # DE-PARA E CLASSIFICAÇÃO DE STATUS
        # ==========================================
        depara_status = {
            "SUSPENSO - OUTROS": "Ativo",
            "0": "Extinto",
            "EXTINTO - VÍCIO": "Extinto",
            "ATIVO": "Ativo",
            "EXTINTO - PAGAMENTO": "Extinto",
            "SUSPENSO - ACORDO": "Extinto",
            "EXTINTO - PRESCRIÇÃO": "Extinto",
            "SUSPENSO - EMBARGOS": "Ativo",
            "EXTINTO - OUTROS": "Extinto",
            "SUSPENSO - AÇÕES PREJUDICIAIS": "Ativo",
            "SUSPENSO - EFEITO SUSPENSIVO": "Ativo",
            "SUSPENSO - REPETITIVO": "Ativo",
            "SUSPENSO - PRESCRIÇÃO": "Ativo",
            "EXTINTO - EMBARGOS": "Extinto",
            "SUSPENSO - REPERCUSSÃO GERAL": "Ativo",
            "EXTINTO - ACORDO": "Extinto"
        }
        
        def classificar_status(val):
            val_norm = str(val).strip().upper()
            return depara_status.get(val_norm, "Extinto")
            
        df_3["Status Tratado"] = df_3["Status"].apply(classificar_status)
        df_3["cd_status"] = df_3["Status Tratado"].apply(lambda x: 1 if x == "Ativo" else 0)

        # ==========================================
        # GARANTIAS FWJ E RURAIS FWJ
        # ==========================================
        colunas_garantias = ["CNJ", "Categoria", "Tipo Garantia", "Valor", "Cluster", "Nº Matrícula", "Comarca", "UF", "Área Imóvel (valor)", "Área Imóvel (unidade)", "Penhora - Status", "Penhora - Fase", "Penhora - Valor Avaliação", "Descrição"]
        
        if raw_garantias_list:
            df_gar_raw = pd.concat(raw_garantias_list, ignore_index=True)
            df_gar_raw_calc = df_gar_raw.copy() 
            
            for c in colunas_garantias:
                if c not in df_gar_raw_calc.columns:
                    df_gar_raw_calc[c] = ""
            
            df_gar = df_gar_raw_calc[colunas_garantias].copy()
            df_gar = df_gar.drop_duplicates()

            df_gar["Nº Matrícula_Norm"] = df_gar["Nº Matrícula"].astype(str).str.strip().str.upper()
            df_gar = df_gar[~df_gar["Nº Matrícula_Norm"].isin(["", "NAN", "NONE", "0", "0.0"])]
            
            df_gar = df_gar[df_gar["Nº Matrícula"].notna() & (df_gar["Nº Matrícula"].astype(str).str.strip() != "")]

            m_stat = df_gar["Penhora - Status"].apply(normalizar_texto).str.contains("INATIV|CANCEL|ARREMAT")
            m_fase = df_gar["Penhora - Fase"].apply(normalizar_texto).str.contains("INATIV|CANCEL|ARREMAT")
            df_gar = df_gar[~(m_stat | m_fase)]

            exact_exclude = [normalizar_texto(x) for x in ["PENHOR DE PRODUTOS RURAIS", "HIPOTECA CEDULAR EM SEGUNDO GRAU", "PENHOR DE SAFRA", "BENS MOVEIS - SAFRA", "ALIENACAO FIDUCIARIA DE VEICULOS - MAQUINARIO - EQUIPAMENTOS", "BENS MOVEIS - SEMOVENTES", "HIPOTECA / ALIENACAO FIDUCIARIA DE VEICULOS - MAQUINARIO - EQUIPAMENTOS", "PENHOR DE SEMOVENTES"]]
            m_exact = df_gar["Tipo Garantia"].apply(normalizar_texto).isin(exact_exclude)
            df_gar = df_gar[~m_exact]

            contains_exclude = [normalizar_texto(x) for x in ["VEICULOS", "SEMOVENTES", "PRODUTOS RURAIS", "EQUIPAMENTOS", "BENS MOVEIS", "SAFRA"]]
            pattern_contains = "|".join(contains_exclude)
            m_contains = df_gar["Tipo Garantia"].apply(normalizar_texto).str.contains(pattern_contains)
            df_gar = df_gar[~m_contains]

            m_clust = ~df_gar["Cluster"].apply(normalizar_texto).str.contains("IMOV|IMOB")
            m_tg = df_gar["Tipo Garantia"].apply(normalizar_texto).isin(["PENHOR", "HIPOTECA", "ARRESTO", "PENHORA"])
            df_gar = df_gar[~(m_clust & m_tg)]

            df_gar["CNJ_TRATADO"] = df_gar["CNJ"].apply(lambda x: tratar_cnj(x)[1] if pd.notna(x) else "")

            def agg_desc(series):
                vals = series.dropna().astype(str).str.strip()
                vals = vals[vals != ""]
                return " | ".join(vals.unique())

            df_gar_raw_calc["CNJ_TRATADO"] = df_gar_raw_calc["CNJ"].apply(lambda x: tratar_cnj(x)[1] if pd.notna(x) else "")
            df_gar_raw_calc["Nº Matrícula_Norm"] = df_gar_raw_calc["Nº Matrícula"].astype(str).str.strip().str.upper()
            desc_agg = df_gar_raw_calc.groupby(["CNJ_TRATADO", "Nº Matrícula_Norm"])["Descrição"].apply(agg_desc).reset_index()

            df_gar = df_gar.drop(columns=["Descrição"]).merge(desc_agg, on=["CNJ_TRATADO", "Nº Matrícula_Norm"], how="left")

            def classify_rural(row):
                uni = normalizar_texto(row.get("Área Imóvel (unidade)", ""))
                desc = normalizar_texto(row.get("Descrição", ""))
                tipo = normalizar_texto(row.get("Tipo Garantia", ""))
                clust = normalizar_texto(row.get("Cluster", ""))
                
                if "HA" in uni or "HECTA" in uni: return "Imóvel Rural"
                
                rural_terms = ["SITIO", "CHACARA", "RURAL", "FAZENDA", "LATIFUNDIO"]
                pattern = "|".join(rural_terms)
                
                if pd.Series([desc]).str.contains(pattern).any(): return "Imóvel Rural"
                if pd.Series([tipo]).str.contains(pattern).any(): return "Imóvel Rural"
                if pd.Series([clust]).str.contains(pattern).any(): return "Imóvel Rural"
                
                return "Imóvel Urbano"

            df_gar["Classificação do Imóvel"] = df_gar.apply(classify_rural, axis=1)

            df_gar = df_gar.merge(df_1[["CNJ_TRATADO", "Caso"]], on="CNJ_TRATADO", how="left")
            df_gar["Caso"] = df_gar["Caso"].fillna("")

            cols_gar_final = ["Caso", "CNJ", "Categoria", "Tipo Garantia", "Valor", "Cluster", "Nº Matrícula", "Comarca", "UF", "Área Imóvel (valor)", "Área Imóvel (unidade)", "Penhora - Status", "Penhora - Fase", "Penhora - Valor Avaliação", "Descrição", "Classificação do Imóvel"]
            df_gar_export = df_gar[cols_gar_final].copy()

            # --- RURAIS FWJ ---
            df_rur = df_gar[df_gar["Classificação do Imóvel"] == "Imóvel Rural"].copy()
            df_rur["Área Imóvel (valor)"] = df_rur["Área Imóvel (valor)"].apply(parse_br).fillna(0.0)
            df_rur = df_rur[df_rur["Área Imóvel (valor)"] > 0]

            def convert_area(row):
                val = row["Área Imóvel (valor)"]
                uni = normalizar_texto(row.get("Área Imóvel (unidade)", ""))
                if not uni: return val
                if "HA" in uni or "HECTA" in uni: return val
                if "M" in uni: return val / 10000.0
                if "T" in uni: return val / 2.3
                if "Q" in uni: return val / 2.42
                return val

            df_rur["Área Imóvel (valor)"] = df_rur.apply(convert_area, axis=1)
            df_rur["Área Imóvel (unidade)"] = "ha"

            cols_to_drop = ["Tipo Garantia", "Cluster", "Valor", "Penhora - Fase", "Penhora - Status", "Penhora - Valor Avaliação"]
            df_rur = df_rur.drop(columns=[c for c in cols_to_drop if c in df_rur.columns])

            df_rur["Comarca_Norm"] = df_rur["Comarca"].astype(str).str.strip()
            df_rur["UF_Norm"] = df_rur["UF"].astype(str).str.strip()
            df_rur = df_rur[(df_rur["Comarca_Norm"] != "") & (df_rur["UF_Norm"] != "")]

            group_cols = [c for c in df_rur.columns if c not in ["Área Imóvel (valor)", "Comarca_Norm", "UF_Norm"]]
            df_rur = df_rur.groupby(group_cols, as_index=False)["Área Imóvel (valor)"].max()

            df_rur["uf_norm"] = df_rur["UF"].apply(normalizar_texto)
            df_rur["cidade_norm"] = df_rur["Comarca"].apply(normalizar_texto)

            raw_mercados = load_mercados_incra()
            df_mercados = pd.DataFrame(raw_mercados)
            if not df_mercados.empty:
                df_mercados["uf_norm"] = df_mercados["uf"].apply(normalizar_texto)
                df_mercados["cidade_norm"] = df_mercados["cidade"].apply(normalizar_texto)
                df_mercados = df_mercados.drop_duplicates(subset=["uf_norm", "cidade_norm"])
                df_rur = df_rur.merge(df_mercados[["uf_norm", "cidade_norm", "codigo_mercado"]], on=["uf_norm", "cidade_norm"], how="left")
            else:
                df_rur["codigo_mercado"] = np.nan
                
            df_rur["codigo_mercado"] = df_rur["codigo_mercado"].fillna("N/A")
            
            price_dict = construir_price_dict_incra(normalizar_texto)
            macros_target = MACROS_TARGET_INCRA

            if not df_rur.empty:
                price_cols = df_rur.apply(
                    lambda r: aplicar_precos_incra_row(r, "Área Imóvel (valor)", price_dict),
                    axis=1,
                )
                df_rur = pd.concat([df_rur, price_cols], axis=1)
                df_rur = df_rur.drop(columns=["uf_norm", "cidade_norm", "CNJ_TRATADO", "Nº Matrícula_Norm", "Comarca_Norm", "UF_Norm"], errors="ignore")
                
                cols_rur_base = ["Caso", "CNJ", "Categoria", "Nº Matrícula", "Comarca", "UF", "Área Imóvel (valor)", "Área Imóvel (unidade)", "Descrição", "Classificação do Imóvel", "codigo_mercado"]
                price_cols_list = [f"vti_{k}" for k in macros_target.keys()] + [f"vtn_{k}" for k in macros_target.keys()]
                df_rur_export = df_rur[cols_rur_base + price_cols_list]
            else:
                df_rur_export = pd.DataFrame(columns=["Caso", "CNJ", "Categoria", "Nº Matrícula", "Comarca", "UF", "Área Imóvel (valor)", "Área Imóvel (unidade)", "Descrição", "Classificação do Imóvel", "codigo_mercado", "vti_geral", "vti_agricola", "vti_pecuaria", "vti_floresta", "vti_exp_mista", "vtn_geral", "vtn_agricola", "vtn_pecuaria", "vtn_floresta", "vtn_exp_mista"])

        else:
            df_gar_raw = pd.DataFrame()
            df_gar_export = pd.DataFrame(columns=["Caso", "CNJ", "Categoria", "Tipo Garantia", "Valor", "Cluster", "Nº Matrícula", "Comarca", "UF", "Área Imóvel (valor)", "Área Imóvel (unidade)", "Penhora - Status", "Penhora - Fase", "Penhora - Valor Avaliação", "Descrição", "Classificação do Imóvel"])
            df_rur_export = pd.DataFrame(columns=["Caso", "CNJ", "Categoria", "Nº Matrícula", "Comarca", "UF", "Área Imóvel (valor)", "Área Imóvel (unidade)", "Descrição", "Classificação do Imóvel", "codigo_mercado", "vti_geral", "vti_agricola", "vti_pecuaria", "vti_floresta", "vti_exp_mista", "vtn_geral", "vtn_agricola", "vtn_pecuaria", "vtn_floresta", "vtn_exp_mista"])

        # ==========================================
        # LIMPEZA DAS COLUNAS TEMPORÁRIAS E FINALIZAÇÃO
        # ==========================================
        cols_1 = [c for c in df_1.columns if c not in ["_CNJ_RAW", "CNJ_TRATADO"]]
        df_1 = df_1[cols_1]
        
        df_2_export = df_2[["CNJ", "Motivo", "Fase"]] if not df_2.empty else df_2
        
        # Inclusão de Status, Status Tratado e cd_status na ordem final do df_3
        cols_3 = cols_1 + ["Retorno FWJ", "Motivo", "Fase", "Fase Corrigida", "cd_fase", "Status", "Status Tratado", "cd_status"]
        df_3 = df_3[cols_3]

        return df_1, df_2_export, df_3, df_gar_export, df_rur_export, df_gar_raw

    def export_m5(self, df_1, df_2, df_3, df_gar, df_rur, df_gar_raw) -> str:
        out_path = self.build_output_path("m5")
        wb = Workbook()
        
        ws1 = wb.active
        ws1.title = "CNJs x Caso"
        ws1.append(list(df_1.columns))
        for r in df_1.itertuples(index=False):
            ws1.append([str(v) if pd.notna(v) else "" for v in r])
            
        ws2 = wb.create_sheet(title="Retorno FWJ")
        ws2.append(list(df_2.columns))
        for r in df_2.itertuples(index=False):
            ws2.append([str(v) if pd.notna(v) else "" for v in r])
            
        ws3 = wb.create_sheet(title="Visao Processos")
        ws3.append(list(df_3.columns))
        for r in df_3.itertuples(index=False):
            ws3.append([str(v) if pd.notna(v) else "" for v in r])

        ws4 = wb.create_sheet(title="Imóveis FWJ")
        h4 = list(df_gar.columns)
        ws4.append(h4)
        for r_idx, row_data in enumerate(df_gar.itertuples(index=False), 2):
            for c_idx, val in enumerate(row_data, 1):
                colname = h4[c_idx-1]
                cell = ws4.cell(r_idx, c_idx)
                if colname in ("Valor", "Área Imóvel (valor)", "Penhora - Valor Avaliação"):
                    if pd.isna(val) or str(val).strip() == "": cell.value = ""
                    else:
                        try:
                            cell.value = float(str(val).replace(',', '.')) if isinstance(val, str) else float(val)
                            cell.number_format = '#,##0.00'
                        except Exception: cell.value = str(val)
                else:
                    cell.value = "" if pd.isna(val) else str(val)

        ws5 = wb.create_sheet(title="Rurais FWJ")
        h5 = list(df_rur.columns)
        ws5.append(h5)
        for r_idx, row_data in enumerate(df_rur.itertuples(index=False), 2):
            for c_idx, val in enumerate(row_data, 1):
                colname = h5[c_idx-1]
                cell = ws5.cell(r_idx, c_idx)
                if colname in ("Área Imóvel (valor)") or colname.startswith("vti_") or colname.startswith("vtn_"):
                    if pd.isna(val) or str(val).strip() == "": cell.value = ""
                    else: 
                        try:
                            cell.value = float(val)
                            cell.number_format = '#,##0.00'
                        except Exception: cell.value = str(val)
                else:
                    cell.value = "" if pd.isna(val) else str(val)
        
        # ABA ORIGINAL DAS GARANTIAS (SEM FILTROS DA APP)
        ws6 = wb.create_sheet(title="Garantias")
        if not df_gar_raw.empty:
            ws6.append(list(df_gar_raw.columns))
            for r in df_gar_raw.itertuples(index=False):
                ws6.append([str(v) if pd.notna(v) else "" for v in r])
            
        wb.save(out_path)
        return out_path

if __name__ == "__main__":
    app = ScreeningApp()
    app.mainloop()