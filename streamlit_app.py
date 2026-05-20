"""
==============================================================================
  Repair Invoice Price Validator  ·  Streamlit Web Edition
  ─────────────────────────────────────────────────────────
  Deploy to Streamlit Cloud → accessible from any browser via link.
  
  requirements.txt:
      streamlit
      openpyxl
==============================================================================
"""

import re, io, tempfile, os
from pathlib import Path

import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import openpyxl

# ══════════════════════════════════════════════════════════════════════════════
#  PAGE CONFIG
# ══════════════════════════════════════════════════════════════════════════════
st.set_page_config(
    page_title="Repair Invoice Validator",
    page_icon="🔧",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
    .block-container{padding-top:1.5rem}
    .stButton>button{width:100%}
    .status-ok{color:#22c55e;font-weight:600}
    .status-over{color:#ef4444;font-weight:600}
    .status-under{color:#f59e0b;font-weight:600}
    div[data-testid="metric-container"]{background:#1e293b;border-radius:8px;padding:12px}
</style>
""", unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
#  VENDOR DETECTION
# ══════════════════════════════════════════════════════════════════════════════
VENDOR_18TECH  = "18TECH"
VENDOR_SKY     = "SKYMOBILE"
VENDOR_UNKNOWN = "UNKNOWN"

def detect_vendor(wb) -> str:
    for sname in wb.sheetnames[:3]:
        ws = wb[sname]
        for row in ws.iter_rows(max_row=3, max_col=3, values_only=True):
            for cell in row:
                if cell:
                    s = str(cell).upper()
                    if "18 TECH" in s or "18TECH" in s: return VENDOR_18TECH
                    if "SKY MOBILE" in s: return VENDOR_SKY
    return VENDOR_UNKNOWN

# ══════════════════════════════════════════════════════════════════════════════
#  SHARED UTILITIES
# ══════════════════════════════════════════════════════════════════════════════
def eval_cost(val) -> float:
    if val is None: return 0.0
    s = str(val).strip()
    if not s or s.upper() in ("NONE","N/A",""): return 0.0
    if s.startswith("="):
        expr = s[1:]
        if re.match(r'^[\d\+\-\*\/\.\s\(\)]+$', expr):
            try: return float(eval(expr))
            except: return 0.0
        return 0.0
    if re.match(r'^\d+\/\d+$', s):
        try: return float(s.split('/')[0])
        except: return 0.0
    try: return float(s)
    except: return 0.0

def eval_sky_cost(val) -> float:
    if val is None: return 0.0
    s = str(val).strip()
    if s in ("-","","None","nan"): return 0.0
    m = re.match(r'^(\d+(?:\.\d+)?)\s*[-–]\s*\d+', s)
    if m: return float(m.group(1))
    return eval_cost(val)

def _cost_col_idx(orig_row: list, vendor: str) -> int:
    if vendor == VENDOR_18TECH: return 4
    non_none = [i for i,v in enumerate(orig_row) if v is not None]
    return 6 if len(non_none) >= 7 else 5

# ══════════════════════════════════════════════════════════════════════════════
#  18 TECH — ALL LOGIC
# ══════════════════════════════════════════════════════════════════════════════
_18T_SHEET_LABELS = {
    "iphone":"IPHONE","pricelist":"IPHONE","price list":"IPHONE",
    "ipads and watch":"IPADS AND WATCH","ipad and watch":"IPADS AND WATCH",
    "macbook":"MACBOOK","mac book":"MACBOOK",
    "sam and google":"SAM AND GOOGLE","samsung":"SAM AND GOOGLE",
    "game console":"GAME CONSOLE","console":"GAME CONSOLE",
}
_18T_SKIP_SHEETS = {"ipads and watch -old","iphone (2)"}

def _18t_sheet_label(name):
    k = name.strip().lower()
    if k in _18T_SKIP_SHEETS: return None
    if k in _18T_SHEET_LABELS: return _18T_SHEET_LABELS[k]
    for key,label in _18T_SHEET_LABELS.items():
        if k.startswith(key): return label
    return None

_18T_MODEL_ALIAS = {
    "11P":"11 PRO","11PM":"11 PM","12P":"12 PRO","12PM":"12 PM","12MINI":"12 MINI",
    "13P":"13 PRO","13PM":"13 PM","13MINI":"13 MINI","14PRO":"14 PRO","14PM":"14 PM",
    "14PLUS":"14 PLUS","15PRO":"15 PRO","15PM":"15 PM","15PLUS":"15 PLUS",
    "16PRO":"16 PRO","16PM":"16 PM","16PLUS":"16 PLUS","16E":"16 E",
    "S21 +":"S21+","S21 FE":"S21FE","S21 U":"S21U","S22 +":"S22+","S22 U":"S22U",
    "S23 +":"S23+","S23 FE":"S23FE","S23 U":"S23U","S24 +":"S24PLUS",
    "S24 U":"S24U","S24 FE":"S24FE","FOLD 2":"FOLD2","FOLD 3":"FOLD3",
    "FOLD 4":"FOLD4","FOLD 5":"FOLD5","FOLD 6":"FOLD6","FLIP 2":"FLIP2",
    "FLIP 3":"FLIP3","FLIP 4":"FLIP4","FLIP 5":"FLIP5","FLIP 6":"FLIP6",
}

def _18t_resolve_model(raw):
    s = re.sub(r'\s+',' ', str(raw).strip().upper())
    return _18T_MODEL_ALIAS.get(s, s)

def _18t_sam_subtype(mk):
    m = mk.strip().upper()
    if m.startswith("PIXEL"): return "PIXEL"
    if m.startswith("FOLD") or m.startswith("FLIP"): return "FOLD_FLIP"
    return "SAMSUNG"

_18T_TYPO_MAP = {
    "EARPECE":"EARPIECE","POWRE CABLE":"POWER CABLE",
    "VOL CBALE":"VOL CABLE","FLISHLIGHT":"FLASHLIGHT",
}
_18T_MB_TOKENS = {
    "AUDIO IC MB","RESTORE MB","RESTART MB","RESTARTING MB","NO POWER MB",
    "SIM READER MB","KEEP CHARGING MB","COMPASS MB","VIBRATIO IC MB","RESTART  MB",
    "CHARGING MB","POWER MB","RESET MB","WIFI MB","NO IMEI MB","TOUCH MB","VIBRATION MB",
}
_18T_COMPOUND_COLS = {"LCD+IC","OLED+IC","BATTERY+IC","FG/BL"}

def _18t_translate(raw, brand, model_key=""):
    tok = re.sub(r'\s+',' ', raw.strip().upper())
    tok = _18T_TYPO_MAP.get(tok, tok)
    if tok in _18T_MB_TOKENS or (tok.endswith(" MB") and len(tok)>3): return "MB"
    if tok in ("R.CAM MB","R.CAM  MB","R.CAM(MSG)","R.CAM (MSG)"): return "R.CAM"
    if tok == "LCD(MSG)": return "LCD"
    if tok == "OLED(MSG)": return "OLED"
    if tok == "F.CAM(MSG)": return "F.CAM"
    if tok == "FACEID": return "FACE ID"
    if tok in ("FLASHLIGHT","FLISHLIGHT"): return "FLASH LIGHT"
    if tok in ("TEST GOOD","FIX CAM MSG","MSG CABLE","RESTORE SYS","FIX MSG CABLE"): return "_SKIP_"
    if tok == "POWER CABLE": return "P BUTTON"
    if tok == "VOL CABLE": return "VOL BUTTON"
    if tok == "MUTE CABLE": return "MUTE BUTTON"
    if re.match(r'^BATT\s*\(', tok): return "BATTERY"
    if re.match(r'^MUTE BUTTON\s+CABLE$', tok): return "MUTE BUTTON"
    if tok == "IC": return "_IC5_"
    if re.match(r'^DATA\d+\.\d', tok): return "DATA"
    if brand == "IPHONE":
        m = {"BG":"BACK GLASS","BATT":"BATTERY","BATT+IC":"BATTERY+IC",
             "SPEAKER":"L SPEAKER","SENSOR":"F.MIC/SENSOR","FIX LIFT":"LIFT",
             "R.MIC":"R.MIC","MUTE BUTTON  CABLE":"MUTE BUTTON",
             "P BUTTON":"P BUTTON","VOL BUTTON":"VOL BUTTON","MUTE BUTTON":"MUTE BUTTON"}
        if tok in m: return m[tok]
    elif brand == "IPADS AND WATCH":
        m = {"BG":"B.GLASS","BATT":"BATT","FIX LIFT":"_LIFT5_",
             "P BUTTON":"P BUTTON","VOL BUTTON":"VOL BUTTON","MUTE BUTTON":"MUTE BUTTON"}
        if tok in m: return m[tok]
    elif brand == "MACBOOK":
        m = {"BATT":"Battery","FIX LIFT":"_LIFT5_"}
        if tok in m: return m[tok]
    elif brand == "SAM AND GOOGLE":
        st = _18t_sam_subtype(model_key)
        if tok == "DIGI":
            if st=="PIXEL": return "FRONT GLASS"
            if st=="FOLD_FLIP": return "OUTER SCREEN GLASS"
            return "LCD-GLASS"
        if tok == "BG":
            return "BACK GLASS" if st=="FOLD_FLIP" else "BACK DOOR"
        if tok in ("BATT","BATT+IC"):
            return "BATTERY" if st in ("PIXEL","FOLD_FLIP") else "BATT"
        m = {"SPEAKER":"L.SPAKER","FIX LIFT":"_LIFT5_",
             "P BUTTON":"BUTTON","VOL BUTTON":"BUTTON","MUTE BUTTON":"BUTTON"}
        if tok in m: return m[tok]
    elif brand == "GAME CONSOLE":
        if tok == "FIX LIFT": return "_LIFT5_"
        if tok == "BATT": return "_SKIP_"
    return tok

def _18t_parse(raw):
    if not raw or not str(raw).strip(): return []
    s = str(raw).strip()
    s = re.sub(r'(\w[\w. ]*?)\(MSG([^)]*)\)',
               lambda m: m.group(1).rstrip()+"<MSG"+m.group(2)+">", s, flags=re.I)
    s = re.sub(r'\([^)]*\)', '', s)
    s = re.sub(r'<MSG([^>]*)>', r'(MSG\1)', s)
    s = re.sub(r'\([^)]*\)', '', s)
    parts = [re.sub(r'\s+',' ',p.strip()).upper() for p in re.split(r'[+&]',s) if p.strip()]
    merged = []; i = 0
    while i < len(parts):
        if i+1 < len(parts):
            cand = parts[i]+"+"+parts[i+1]
            cand_b = cand.replace("BATT+IC","BATTERY+IC")
            if cand in _18T_COMPOUND_COLS: merged.append(cand); i+=2; continue
            if cand_b in _18T_COMPOUND_COLS: merged.append(cand_b); i+=2; continue
        merged.append(parts[i]); i+=1
    return merged

_18T_HDR_A_WORDS = {"model","samsung","ipad","iphone","macbook","console","watch","google pixel repair price"}

def _18t_is_junk(ca):
    s = ca.strip()
    return (not s or s.upper() in ("NAN","NONE") or len(s)>35
            or s.startswith("*") or "PRICES DO NOT" in s.upper()
            or "REPAIR PRICE" in s.upper() or "Z SERIES" in s.upper()
            or "GOOGLE PIXEL" in s.upper())

class TechMasterPriceList:
    def __init__(self):
        self.brand_tables = {}
        self.model_to_brand = {}

    def load(self, wb) -> bool:
        self.brand_tables.clear(); self.model_to_brand.clear()
        for sname in wb.sheetnames:
            label = _18t_sheet_label(sname)
            if label is None: continue
            self._load_sheet(wb[sname], label)
        return True

    def _load_sheet(self, ws, brand):
        if brand not in self.brand_tables: self.brand_tables[brand] = {}
        all_rows = list(ws.iter_rows(values_only=True))
        header_idxs = [i for i,r in enumerate(all_rows)
                       if str(r[0]).strip().lower() in _18T_HDR_A_WORDS]
        if not header_idxs: return
        for idx, hdr_idx in enumerate(header_idxs):
            nxt = header_idxs[idx+1] if idx+1<len(header_idxs) else len(all_rows)
            col_hdrs = [re.sub(r'[\s\n]+',' ',str(c).strip()).upper() if c else None
                        for c in all_rows[hdr_idx]]
            is_pixel = ("FRONT GLASS" in [h for h in col_hdrs if h])
            for drow in all_rows[hdr_idx+1:nxt]:
                if not drow or drow[0] is None: continue
                rm = str(drow[0]).strip()
                if _18t_is_junk(rm): continue
                mkey = re.sub(r'\s+',' ', rm.upper())
                if (brand=="SAM AND GOOGLE" and is_pixel
                        and re.match(r'^\d',mkey) and not mkey.startswith("PIXEL")):
                    mkey = "PIXEL "+mkey
                pd2 = {}
                for ci,hdr in enumerate(col_hdrs[1:],start=1):
                    if not hdr or ci>=len(drow): continue
                    price = eval_cost(drow[ci])
                    if price>0: pd2[hdr]=price
                if mkey not in self.brand_tables[brand]:
                    self.brand_tables[brand][mkey]=pd2
                else:
                    self.brand_tables[brand][mkey].update(pd2)
                if mkey not in self.model_to_brand:
                    self.model_to_brand[mkey]=brand

    def find_brand(self, inv_model):
        r = _18t_resolve_model(inv_model)
        b = self.model_to_brand.get(r)
        if b: return b
        return self.model_to_brand.get(r.replace(" ",""))

    def get_master_key(self, inv_model):
        r = _18t_resolve_model(inv_model)
        if r in self.model_to_brand: return r
        ns = r.replace(" ","")
        if ns in self.model_to_brand: return ns
        return r

    def get_price(self, inv_model, repair_col, brand):
        mkey = self.get_master_key(inv_model)
        rcol = re.sub(r'\s+',' ',repair_col.strip().upper())
        table = self.brand_tables.get(brand,{})
        prices = table.get(mkey) or table.get(mkey.replace(" ",""))
        if prices is None: return 0.0,False
        p = prices.get(rcol)
        if p is None: return 0.0,False
        return float(p),True

# ══════════════════════════════════════════════════════════════════════════════
#  SKY MOBILE — ALL LOGIC
# ══════════════════════════════════════════════════════════════════════════════
_SKY_MODEL_ALIAS = {
    "IPHONE 7":"iPhone 7","IPHONE 7 PLUS":"iPhone 7 Plus",
    "IPHONE 8":"iPhone 8","IPHONE 8 PLUS":"iPhone 8 Plus","IPHONE 8P":"iPhone 8 Plus",
    "IPHONE SE2":"iPhone SE 2022","IPHONE SE3":"iPhone SE 2022",
    "IPHONE SE 3":"iPhone SE 2022","IPHONE SE 2022":"iPhone SE 2022",
    "IPHONE SE 2ND":"iPhone SE 2022","IPHONE SE2020":"iPhone SE 2022",
    "IPHONE SE 3RD":"iPhone SE 2022","IPHONE SE2022 3RD GEN":"iPhone SE 2022",
    "IPHONE X":"iPhone X","IPHONE XR":"iPhone XR",
    "IPHONE XS":"iPhone XS","IPHONE XSMAX":"iPhone XS MAX","IPHONE XS MAX":"iPhone XS MAX",
    "IPHONE 11":"iPhone 11",
    "IPHONE 11PRO":"iPhone 11 Pro","IPHONE 11 PRO":"iPhone 11 Pro",
    "IPHONE 11PROMAX":"iPhone 11 Pro Max","IPHONE 11 PROMAX":"iPhone 11 Pro Max","IPHONE 11 PRO MAX":"iPhone 11 Pro Max",
    "IPHONE 12":"iPhone 12","IPHONE 12PRO":"iPhone 12 Pro","IPHONE 12 PRO":"iPhone 12 Pro",
    "IPHONE 12MINI":"iPhone 12 Mini","IPHONE 12 MINI":"iPhone 12 Mini",
    "IPHONE 12PROMAX":"iPhone 12 Pro Max","IPHONE 12 PROMAX":"iPhone 12 Pro Max","IPHONE 12 PRO MAX":"iPhone 12 Pro Max",
    "IPHONE 13":"iPhone 13","IPHONE 13MINI":"iPhone 13 Mini","IPHONE 13 MINI":"iPhone 13 Mini",
    "IPHONE 13PRO":"iPhone 13 Pro","IPHONE 13 PRO":"iPhone 13 Pro",
    "IPHONE 13PROMAX":"iPhone 13 Pro Max","IPHONE 13 PROMAX":"iPhone 13 Pro Max","IPHONE 13 PRO MAX":"iPhone 13 Pro Max",
    "IPHONE 14":"iPhone 14","IPHONE 14PRO":"iPhone 14 Pro","IPHONE 14 PRO":"iPhone 14 Pro",
    "IPHONE 14PLUS":"iPhone 14 Plus","IPHONE 14 PLUS":"iPhone 14 Plus","IPHONE 14Plus":"iPhone 14 Plus",
    "IPHONE 14PROMAX":"iPhone 14 Pro Max","IPHONE 14 PROMAX":"iPhone 14 Pro Max","IPHONE 14 PRO MAX":"iPhone 14 Pro Max",
    "IPHONE 15":"iPhone 15","IPHONE 15PRO":"iPhone 15 Pro","IPHONE 15 PRO":"iPhone 15 Pro",
    "IPHONE 15PLUS":"iPhone 15 Plus","IPHONE 15 PLUS":"iPhone 15 Plus","IPHONE 15Plus":"iPhone 15 Plus",
    "IPHONE 15PROMAX":"iPhone 15 Pro Max","IPHONE 15 PROMAX":"iPhone 15 Pro Max","IPHONE 15 PRO MAX":"iPhone 15 Pro Max",
    "IPHONE 16":"iPhone 16","IPHONE 16PRO":"iPhone 16 Pro","IPHONE 16 PRO":"iPhone 16 Pro",
    "IPHONE 16PLUS":"iPhone 16 Plus","IPHONE 16 PLUS":"iPhone 16 Plus",
    "IPHONE 16PROMAX":"iPhone 16 Pro Max","IPHONE 16 PRO MAX":"iPhone 16 Pro Max",
    "IPHONE 11 PRO":"iPhone 11 Pro","IPHONE 12 PRO":"iPhone 12 Pro",
    "IPHONE 13 PRO":"iPhone 13 Pro","IPHONE 14 PRO":"iPhone 14 Pro","IPHONE 15 PRO":"iPhone 15 Pro",
}

def _sky_resolve_model(raw):
    s = re.sub(r'\s+',' ', str(raw).strip())
    su = s.upper()
    mb = re.match(r'^MACBOOK\s+(A\d+)', su)
    if mb: return mb.group(1)
    return _SKY_MODEL_ALIAS.get(su, s)

def _sky_brand(raw):
    s = str(raw).strip().upper()
    if "MACBOOK" in s or re.match(r'^A\d{4}$', s): return "SKY_MACBOOK"
    if "IPAD" in s: return "SKY_IPAD"
    if "WATCH" in s: return "SKY_IWATCH"
    return "SKY_IPHONE"

_SKY_SHEET_BRAND = {
    "iphone":"SKY_IPHONE","ipad":"SKY_IPAD","macbook":"SKY_MACBOOK",
    "samsung":"SKY_SAMSUNG","z series":"SKY_ZSERIES","iwatch lcd":"SKY_IWATCH",
}
_SKY_HDR_JUNK = {"-","none","nan",""}

def _sky_hdr_clean(v):
    if v is None: return ""
    s = re.sub(r'\s+',' ', str(v).strip())
    return s if s.lower() not in _SKY_HDR_JUNK else ""

def _sky_translate(tok, brand):
    t = re.sub(r'\s+',' ', tok.strip().upper()).rstrip('.')
    if not t: return "_SKIP_","(empty)"
    _SKIP = {
        "RETURN","$ RETURN","RETURN MB","REINSTALL","STAY","JCID","SIMTRAY","SIM TRAY",
        "FIX MSG CABLE","QC","NO RECORD","ICLOUD RETURN","NO PART RETURN","NO PART RT",
        "KEYBOARD ONLY","PHONE CHECK","PHONE CHECK(NO TOUCH ID)","WIFI CABLE",
        "DATA RESET","RESTORE","FIX LCD ONLY",
    }
    if t in _SKIP or t.startswith("RETURN"): return "_SKIP_", tok
    if t in ("CLEAN B-CAM DOT","CLEAN BCAM DOT","CLEAN B-CAM DOT.","CLEAN BCAM DOT."):
        return "_CLEAN_DOT_","Clean B-Cam Dot ($10)"
    if re.match(r'^17[\.,]\d', t): return "_DATA3_","Data Fee ($4)"
    if t in ("FIX BH","FIXED BH","FIX B.H."): return "_FIX_BH_","Fix BH ($5)"
    if t in ("LCD","LCD ONLY"): return "LCD","LCD"
    if t in ("LCD+IC",): return "LCD+IC","LCD+IC"
    if t in ("FIX LCD","FIXED LCD","FIX LCD."): return "LCD","LCD"
    if t in ("REFURBISH LCD","REFURBISH"): return "Refurbish","Refurbish LCD"
    if t in ("REFURBISH LCD+TP/IC","TP/IC"): return "LCD+IC","Refurbish LCD+TP/IC"
    if t in ("OLED","OLED+IC","OLED LCD","OLED SCREEN","OLED LCD+IC"): return "Oled+IC","Oled+IC"
    if t in ("OLED LCD(NO POPUP)","NO POPUP OLED LCD","NO POPUP OLED"): return "No Popup Oled","No Popup Oled"
    if t in ("B-CAM","BCAM","BACK CAM","BACK CAMERA","B-CAMERA","BCAMERA"): return "Back Cam","Back Cam"
    if re.match(r'^0?\.?5\s*CAM', t) or t in ("0.5CAM",".0.5 CAM","0.5 CAM"): return "Back Cam","Back Cam (0.5)"
    if re.match(r'^B.?CAM.*(REPAIR|CABLE|NO.REC)', t): return "Back Cam No Record","Back Cam No Record"
    if t in ("BCAM FPC CONNECTOR","BCAM FPC CONNECTOR.","B-CAM FPC CONNECTOR"): return "Back Cam No Record","Back Cam No Record"
    if t in ("F-CAM","FCAM","F CAM","FRONT CAM","FRONT CAMERA","F-CAMERA","FCAMERA",
             "F-CAM(NO FACE ID)","FIX F-CAM","FIX FRONT CAM"): return "Front Cam","Front Cam"
    if t in ("FIX FACE ID","FACE ID","FIX FACE ID,JCID"): return "Face ID","Face ID"
    if t in ("FACE ID CABLE","FACE ID+ JCIP CABLE","FIX FACE ID JCID","FACE ID+JCIP"): return "Face ID+ JCIP Cable","Face ID+JCIP Cable"
    if "JCID" in t or "JCIP" in t: return "Face ID+ JCIP Cable","Face ID+JCIP Cable"
    if t in ("BAT","BATTERY","BAT ONLY","BATT","FIX BAT"): return "Battery","Battery"
    if t in ("BATWELDING","BATWELDDING","BAT+IC","BATTERY+IC","BATTERY IC","BATWELDING.","WELDING"): return "Battery+IC","Battery+IC"
    if t == "FIX CP": return "Battery+IC","Battery+IC (FIX CP)"
    if t in ("TSP","TOP SPEAKER","TOP SPEAKER OR SENSOR","T-SPEAKER"): return "Top Speaker or Sensor","Top Speaker"
    if t in ("LSP","LOUD SPEAKER","LOUDSPEAKER","L-SPEAKER","L SPEAKER"): return "Loud Speaker","Loud Speaker"
    if t in ("SENSOR CABLE","TS+SENSOR","TS SENSOR","SENSOR","PROXIMITY SENSOR",
             "TSP+PROXIMITY CABLE","PROXIMITY CABLE"): return "TS+Sensor","TS+Sensor"
    if t in ("CP","CHARGING PORT","CHARGING PORT."): return "Charging Port","Charging Port"
    if t in ("VB","VOL BUTTON","VOL CABLE","VOLUME BUTTON","VOL-CABLE","FIX VOL CABLE"): return "Volume Button","Volume Button"
    if t in ("FLIP SWITCH","MUTE"): return "Flip Switch","Flip Switch"
    if t in ("HOME BUTTON","HOME BTN","HB","FIX HB"): return "Home Button","Home Button"
    if t in ("POWER BUTTON","POWER BTN","POWER","POWER-CABLE","POWER CABLE"): return "Power Button","Power Button"
    if t in ("VIBRATION","VIB","VIBRATOR"): return "Vibration","Vibration"
    if t in ("FLASHLIGHT","FLASH","FLASH LIGHT","FLASHLIGHT."): return "Flashlight","Flashlight"
    if t in ("BG","BACK GLASS","FIX BG"): return "Back Glass","Back Glass"
    if t in ("LENS","LENS GLASS"): return "Lens Glass","Lens Glass"
    if re.match(r'^LENS\*', t):
        n = t.split("*")[1] if "*" in t else "2"
        return "_LENS_MULTI_", f"Lens Glass x{n}"
    if t in ("HOUSING","FIX HOUSING"): return "Housing","Housing"
    if t in ("B.L.","BL","BACK LIGHT","BACK LITE","B__L__"): return "_BACK_LIGHT_","Back Light"
    if t in ("FIX MB","MB","MOTHERBOARD","BASEBOARD") or (t.endswith(" MB") and len(t)>3): return "MB","MB"
    if t in ("ORIGINAL SCREEN","OEM"): return "Original Screen","Original Screen"
    if t in ("AFTERMARKET","AM"): return "Aftermarket","Aftermarket"
    if t in ("BEZEL",): return "Bezel","Bezel"
    if t in ("TOUCH BAR","TOUCHBAR"): return "TouchBar","TouchBar"
    if t in ("KEYBOARD","KEY BOARD"): return "KeyBoard","Keyboard"
    if t in ("KEY",): return "Key","Key"
    if t in ("KEYBOARD TOPCASE","TOPCASE"): return "Keyboard Topcase","Keyboard Topcase"
    if t in ("USB-C BOARD","USB-C","USBC"): return "Usb-C Board","USB-C Board"
    if t in ("LCD BLIGHT CABLE","BACKLIGHT CABLE"): return "LCD Blight Cable","LCD Backlight Cable"
    if t in ("WEBCAM",): return "Webcam","Webcam"
    return "_NOT_FOUND_", tok

def _sky_parse(raw):
    if not raw: return []
    s = str(raw).strip()
    s = re.sub(r'B\.L\.', 'B__L__.', s, flags=re.I)
    s = re.sub(r'REFURBISH LCD\+TP/IC', 'REFURBISH_LCD_TP_IC', s, flags=re.I)
    s = re.sub(r'LCD\+IC', 'LCD__P__IC', s, flags=re.I)
    s = re.sub(r'OLED\+IC', 'OLED__P__IC', s, flags=re.I)
    s = re.sub(r'BATT\+IC', 'BATT__P__IC', s, flags=re.I)
    s = re.sub(r'BAT\+IC', 'BAT__P__IC', s, flags=re.I)
    s = re.sub(r'BATTERY\+IC', 'BATTERY__P__IC', s, flags=re.I)
    s = re.sub(r'\.(?=17\.)', '|', s)
    s = re.sub(r'[,\uff0c+&]', '|', s)
    s = re.sub(r'\.(?!\d)', '|', s)
    parts = [re.sub(r'\s+',' ', p.strip()).upper() for p in s.split('|') if p.strip()]
    parts = [p.replace('LCD__P__IC','LCD+IC').replace('OLED__P__IC','OLED+IC')
              .replace('BATT__P__IC','BATTERY+IC').replace('BAT__P__IC','BATTERY+IC')
              .replace('BATTERY__P__IC','BATTERY+IC')
              .replace('REFURBISH_LCD_TP_IC','REFURBISH LCD+TP/IC')
              .replace('B__L__.',  'B.L.').replace('B__L__','B.L.')
             for p in parts]
    return parts

class SkyMasterPriceList:
    def __init__(self):
        self.brand_tables = {}

    def load(self, wb) -> bool:
        self.brand_tables.clear()
        for sname in wb.sheetnames:
            sk = sname.strip().lower()
            brand = _SKY_SHEET_BRAND.get(sk)
            if brand is None: continue
            ws = wb[sname]
            all_rows = list(ws.iter_rows(values_only=True))
            if brand == "SKY_IPHONE": self._load_iphone(all_rows, brand)
            elif brand == "SKY_SAMSUNG": self._load_samsung(all_rows, brand)
            else: self._load_generic(all_rows, brand)
        return True

    def _load_iphone(self, rows, brand):
        if len(rows) < 4: return
        hdrs = [_sky_hdr_clean(c) for c in rows[2]]
        self.brand_tables.setdefault(brand, {})
        for r in rows[3:]:
            if not r[0]: continue
            mk = re.sub(r'\s+',' ', str(r[0]).strip())
            if mk.lower() in ("model","nan","none",""): continue
            prices = {}
            for ci, h in enumerate(hdrs[1:], start=1):
                if not h or ci >= len(r): continue
                v = eval_sky_cost(r[ci])
                if v > 0: prices[h] = v
            if prices: self.brand_tables[brand][mk] = prices

    def _load_samsung(self, rows, brand):
        self.brand_tables.setdefault(brand, {})
        header_rows = []
        for i, r in enumerate(rows):
            vals = [str(c).strip() if c else "" for c in r[:3]]
            if "model" in [v.lower() for v in vals] and any(
                    kw in str(rows[i]).lower() for kw in ["screen","battery","camera","charging","motherboard"]):
                header_rows.append(i)
        if not header_rows: header_rows = [0]
        for hidx, hdr_row_idx in enumerate(header_rows):
            hdrs = [_sky_hdr_clean(c) for c in rows[hdr_row_idx]]
            nxt = header_rows[hidx+1] if hidx+1 < len(header_rows) else len(rows)
            for r in rows[hdr_row_idx+1:nxt]:
                if not r[0]: continue
                mk = re.sub(r'\s+',' ', str(r[0]).strip())
                if mk.lower() in ("model","nan","none",""): continue
                if not re.search(r'[a-zA-Z]', mk): continue
                existing = self.brand_tables[brand].get(mk, {})
                for ci, h in enumerate(hdrs[1:], start=1):
                    if not h or ci >= len(r): continue
                    v = eval_sky_cost(r[ci])
                    if v > 0: existing[h] = v
                if existing: self.brand_tables[brand][mk] = existing

    def _load_generic(self, rows, brand):
        self.brand_tables.setdefault(brand, {})
        hdr_idx = 0
        for i, r in enumerate(rows):
            c0 = str(r[0]).strip().lower() if r[0] else ""
            if c0 in ("model","") and any(str(c).strip() not in ("","None") for c in r[1:3]):
                hdr_idx = i; break
        hdrs = [_sky_hdr_clean(c) for c in rows[hdr_idx]]
        for r in rows[hdr_idx+1:]:
            if not r[0]: continue
            mk = re.sub(r'\s+',' ', str(r[0]).strip())
            if not mk or mk.lower() in ("model","nan","none",""): continue
            prices = {}
            for ci, h in enumerate(hdrs[1:], start=1):
                if not h or ci >= len(r): continue
                v = eval_sky_cost(r[ci])
                if v > 0: prices[h] = v
            if prices: self.brand_tables[brand][mk] = prices

    def get_price(self, model_raw, col):
        mk = _sky_resolve_model(model_raw)
        for brand, table in self.brand_tables.items():
            entry = table.get(mk) or table.get(mk.strip())
            if entry is None:
                for k,v in table.items():
                    if k.strip() == mk.strip(): entry = v; break
            if entry:
                p = entry.get(col)
                if p: return float(p), True
                col_l = re.sub(r'\s+',' ', col.strip().lower())
                for k,v in entry.items():
                    if re.sub(r'\s+',' ', k.strip().lower()) == col_l: return float(v), True
        return 0.0, False

# ══════════════════════════════════════════════════════════════════════════════
#  INVOICE PROCESSORS
# ══════════════════════════════════════════════════════════════════════════════
def _is_no_fix(name): return bool(re.search(r'no.?fix',name,re.I))
def _is_fixed_18t(name): return bool(re.search(r'fixed',name,re.I)) and not _is_no_fix(name)
def _is_summary_18t(name):
    nu = name.strip().upper()
    if re.match(r'^INVOICE[\s\-]?\d+',nu): return True
    if nu in ("COUNT","SUMMARY","TOTAL","COVER"): return True
    return False

def process_18tech(wb_inv, master: TechMasterPriceList, log_lines: list):
    results = []
    for tab in wb_inv.sheetnames:
        if _is_summary_18t(tab): log_lines.append(f"⏭ Skip '{tab}' (summary)"); continue
        if _is_no_fix(tab): log_lines.append(f"⏭ Skip '{tab}' (NO FIX)"); continue
        log_lines.append(f"▶ Processing '{tab}' …")
        ws = wb_inv[tab]
        out_rows = _proc_18tech_tab(ws, tab, master, log_lines)
        if out_rows is not None: results.append((tab, out_rows))
    return results

def _proc_18tech_tab(ws, tab_name, master, log_lines):
    all_rows = list(ws.iter_rows(values_only=True))
    if len(all_rows) < 2: return None
    out_rows = []; w_models = set(); w_repairs = set()
    for r_idx, row in enumerate(all_rows[1:], start=2):
        row = list(row)+[None]*max(0,5-len(row))
        model_raw=row[1]; item_raw=row[3]; cost_raw=row[4]
        model_str=str(model_raw).strip() if model_raw else ""
        item_str =str(item_raw).strip()  if item_raw  else ""
        actual   =eval_cost(cost_raw)
        if not model_str and not item_str:
            out_rows.append({"original":list(row),"expected":0.0,"difference":0.0,"status":"N/A","breakdown":""}); continue
        brand = master.find_brand(model_str)
        if brand is None:
            diff = round(actual,2)
            out_rows.append({"original":list(row),"expected":0.0,"difference":diff,
                "status":"OK" if diff==0 else ("OVERCHARGED" if diff>0 else "UNDERCHARGED"),
                "breakdown":f"{model_str}: model not found"}); continue
        master_key = master.get_master_key(model_str)
        tokens = _18t_parse(item_str)
        row_expected = 0.0; bd_parts = []
        for tok in tokens:
            translated = _18t_translate(tok, brand, master_key)
            if translated == "_SKIP_": continue
            if translated == "_LIFT5_": row_expected+=5.0; bd_parts.append("FIX LIFT=$5"); continue
            if translated == "_IC5_":  row_expected+=5.0; bd_parts.append("IC=$5"); continue
            price, found = master.get_price(model_str, translated, brand)
            if translated=="LENS" and found and price==2.0:
                real=[t for t in tokens if _18t_translate(t,brand,master_key) not in ("_SKIP_","_LIFT5_","_IC5_","LENS")]
                if not real: price=5.0
            if not found: bd_parts.append(f"{translated}=NOT FOUND")
            else: bd_parts.append(f"{translated}=${price:.0f}")
            row_expected += price
        row_expected = round(row_expected,2)
        diff = round(actual-row_expected,2)
        status = "OK" if diff==0 else ("OVERCHARGED" if diff>0 else "UNDERCHARGED")
        breakdown = f"{model_str}: {' | '.join(bd_parts)}" if bd_parts else f"{model_str}: (no repairs)"
        out_rows.append({"original":list(row),"expected":row_expected,"difference":diff,"status":status,"breakdown":breakdown})
    over=sum(1 for r in out_rows if r["status"]=="OVERCHARGED")
    under=sum(1 for r in out_rows if r["status"]=="UNDERCHARGED")
    ok=sum(1 for r in out_rows if r["status"]=="OK")
    log_lines.append(f"  ✔ '{tab_name}': OK={ok} OVERCHARGED={over} UNDERCHARGED={under}")
    return out_rows

def process_sky(wb_inv, master: SkyMasterPriceList, log_lines: list):
    results = []
    for tab in wb_inv.sheetnames:
        log_lines.append(f"▶ Processing '{tab}' …")
        ws = wb_inv[tab]
        out_rows = _proc_sky_tab(ws, tab, master, log_lines)
        if out_rows: results.append((tab, out_rows))
    return results

def _proc_sky_tab(ws, tab_name, master, log_lines):
    all_rows = list(ws.iter_rows(values_only=True))
    hdr_idx = None
    for i, r in enumerate(all_rows[:5]):
        vals = [str(c).strip().lower() if c else "" for c in r]
        if "model" in vals and any("line item" in v for v in vals):
            hdr_idx = i; break
    if hdr_idx is None: return None
    hdrs = [str(c).strip().lower() if c else "" for c in all_rows[hdr_idx]]
    try:
        model_col = hdrs.index("model")
        item_col  = next(i for i,h in enumerate(hdrs) if "line item name" in h)
        cost_col  = next(i for i,h in enumerate(hdrs) if "line item cost" in h)
    except (ValueError, StopIteration): return None
    out_rows = []; w_repairs = set()
    for r_idx, row in enumerate(all_rows[hdr_idx+1:], start=hdr_idx+2):
        row = list(row)+[None]*max(0, cost_col+2-len(row))
        model_raw = row[model_col] if model_col<len(row) else None
        item_raw  = row[item_col]  if item_col <len(row) else None
        cost_raw  = row[cost_col]  if cost_col <len(row) else None
        model_str = str(model_raw).strip() if model_raw else ""
        item_str  = str(item_raw).strip()  if item_raw  else ""
        actual    = eval_cost(cost_raw)
        if not item_str:
            out_rows.append({"original":list(row),"expected":0.0,"difference":0.0,"status":"N/A","breakdown":""}); continue
        if re.match(r'^\d{4,}-', model_str): continue
        if item_str and re.match(r'^\d+(\.\d+)?$', item_str.strip()): continue
        brand = _sky_brand(model_str)
        tokens = _sky_parse(item_str)
        row_expected = 0.0; bd_parts = []
        for tok in tokens:
            col_name, label = _sky_translate(tok, brand)
            if col_name == "_SKIP_": continue
            if col_name == "_DATA3_":    row_expected+=4.0; bd_parts.append("Data Fee=$4"); continue
            if col_name == "_FIX_BH_":  row_expected+=5.0; bd_parts.append("Fix BH=$5"); continue
            if col_name == "_CLEAN_DOT_": row_expected+=10.0; bd_parts.append("Clean Dot=$10"); continue
            if col_name == "_LENS_MULTI_": row_expected+=2.0; bd_parts.append(f"{label}=$2"); continue
            if col_name == "_BACK_LIGHT_": bd_parts.append("Back Light=NOT FOUND"); continue
            if col_name == "_NOT_FOUND_":  bd_parts.append(f"{label}=NOT FOUND"); continue
            price, found = master.get_price(model_str, col_name)
            if not found: bd_parts.append(f"{label}=NOT FOUND")
            else: bd_parts.append(f"{label}=${price:.0f}")
            row_expected += price
        row_expected = round(row_expected,2)
        diff = round(actual-row_expected,2)
        status = "OK" if diff==0 else ("OVERCHARGED" if diff>0 else "UNDERCHARGED")
        breakdown = f"{model_str}: {' | '.join(bd_parts)}" if bd_parts else f"{model_str}: (no repairs)"
        out_rows.append({"original":list(row),"expected":row_expected,"difference":diff,"status":status,"breakdown":breakdown})
    if not out_rows: return None
    over=sum(1 for r in out_rows if r["status"]=="OVERCHARGED")
    under=sum(1 for r in out_rows if r["status"]=="UNDERCHARGED")
    ok=sum(1 for r in out_rows if r["status"]=="OK")
    log_lines.append(f"  ✔ '{tab_name}': OK={ok} OVERCHARGED={over} UNDERCHARGED={under}")
    return out_rows

# ══════════════════════════════════════════════════════════════════════════════
#  OUTPUT WRITER — returns bytes
# ══════════════════════════════════════════════════════════════════════════════
def _fills():
    return (PatternFill(start_color="FFCDD2",end_color="FFCDD2",fill_type="solid"),
            PatternFill(start_color="FFF9C4",end_color="FFF9C4",fill_type="solid"),
            PatternFill(start_color="C8E6C9",end_color="C8E6C9",fill_type="solid"),
            PatternFill(start_color="1A2744",end_color="1A2744",fill_type="solid"))

def build_output(wb_orig, results, vendor, inv_name) -> bytes:
    XL_RED,XL_YEL,XL_GRN,XL_HDR = _fills()
    thin = Side(style="thin",color="C8D0E8")
    bdr  = Border(left=thin,right=thin,top=thin,bottom=thin)
    hf   = Font(bold=True,color="FFFFFF",size=10)
    wb_out = openpyxl.Workbook(); wb_out.remove(wb_out.active)

    for tab_name, rows_data in results:
        safe = tab_name[:31]
        ws_o = wb_out.create_sheet(title=safe)
        ws_src = wb_orig[tab_name]
        orig_hdr = list(list(ws_src.iter_rows(max_row=1,values_only=True))[0])
        while orig_hdr and (orig_hdr[-1] is None or str(orig_hdr[-1]).strip()==""):
            orig_hdr.pop()
        _strip = {"expected_cost","difference","status","price breakdown"}
        while orig_hdr and str(orig_hdr[-1]).strip().lower() in _strip:
            orig_hdr.pop()
        out_hdr = orig_hdr+["Expected_Cost","Difference","Status"]
        n_cols  = len(out_hdr)
        valid   = [r for r in rows_data if r.get("status","N/A")!="N/A"]
        total_charged  = round(sum(eval_cost(r["original"][_cost_col_idx(r["original"],vendor)]) for r in valid),2)
        total_expected = round(sum(r["expected"]  for r in valid),2)
        total_diff     = round(sum(r["difference"] for r in valid),2)
        gap = n_cols+1; sc1=n_cols+2; sc2=n_cols+3; sc3=n_cols+4; sc4=n_cols+5
        diff_bg = "FF6B6B" if total_diff>0 else ("6BCB77" if total_diff<0 else "2C4A6E")
        for ci,h in enumerate(out_hdr,start=1):
            c=ws_o.cell(row=1,column=ci,value=h); c.fill=XL_HDR; c.font=hf
            c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
        for col,label,bg in [(sc1,"TOTAL LINE ITEM COST","2C4A6E"),(sc2,"TOTAL EXPECTED COST","2C4A6E"),
                              (sc3,"TOTAL DIFFERENCE",diff_bg),(sc4,"PRICE BREAKDOWN","2C4A6E")]:
            c=ws_o.cell(row=1,column=col,value=label)
            c.fill=PatternFill(start_color=bg,end_color=bg,fill_type="solid")
            c.font=Font(bold=True,color="FFFFFF",size=10)
            c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); c.border=bdr
        for col,val,bg in [(sc1,total_charged,"1A2D44"),(sc2,total_expected,"1A2D44"),(sc3,total_diff,diff_bg)]:
            txt="000000" if bg=="6BCB77" else "FFFFFF"
            c=ws_o.cell(row=2,column=col,value=val)
            c.fill=PatternFill(start_color=bg,end_color=bg,fill_type="solid")
            c.font=Font(bold=True,color=txt,size=14)
            c.alignment=Alignment(horizontal="center",vertical="center")
            c.number_format='"$"#,##0.00'; c.border=bdr
        ws_o.row_dimensions[2].height=30; ws_o.row_dimensions[1].height=22
        ws_o.freeze_panes="A2"
        for ri,rinfo in enumerate(rows_data,start=2):
            orig=rinfo["original"]
            out_row=(orig[:len(orig_hdr)]+[None]*max(0,len(orig_hdr)-len(orig))
                     +[rinfo["expected"],rinfo["difference"],rinfo["status"]])
            stat=rinfo["status"]
            fill=(XL_RED if stat=="OVERCHARGED" else XL_YEL if stat=="UNDERCHARGED"
                  else XL_GRN if stat=="OK" else None)
            for ci,val in enumerate(out_row[:n_cols],start=1):
                cell=ws_o.cell(row=ri,column=ci,value=val)
                if fill: cell.fill=fill
                cell.border=bdr; cell.alignment=Alignment(vertical="center")
            bd=rinfo.get("breakdown","")
            if bd:
                bc=ws_o.cell(row=ri,column=sc4,value=bd)
                bc.alignment=Alignment(vertical="center",wrap_text=True); bc.border=bdr
                if fill: bc.fill=fill
        for col_cells in ws_o.columns:
            ci2=col_cells[0].column; cl=get_column_letter(ci2)
            if ci2==gap: ws_o.column_dimensions[cl].width=3
            elif ci2 in (sc1,sc2,sc3): ws_o.column_dimensions[cl].width=22
            elif ci2==sc4: ws_o.column_dimensions[cl].width=50
            else:
                w=max((len(str(c.value)) for c in col_cells if c.value is not None),default=8)
                ws_o.column_dimensions[cl].width=min(w+4,45)
    buf = io.BytesIO()
    wb_out.save(buf)
    return buf.getvalue()

# ══════════════════════════════════════════════════════════════════════════════
#  STREAMLIT UI
# ══════════════════════════════════════════════════════════════════════════════
st.title("🔧 Repair Invoice Validator")
st.caption("Upload a price list and invoice — get a color-coded checked Excel back instantly.")

tab_process, tab_log = st.tabs(["⚡ Validate", "📋 Activity Log"])

with tab_process:
    col1, col2 = st.columns(2)
    with col1:
        pl_file = st.file_uploader("📋 Master Price List", type=["xlsx","xls","xlsm"],
                                   help="18 Tech or Sky Mobile price list Excel")
    with col2:
        inv_file = st.file_uploader("🧾 Invoice File", type=["xlsx","xls","xlsm"],
                                    help="Vendor invoice Excel file")

    if pl_file and inv_file:
        st.divider()
        if st.button("⚡ Validate Invoice", type="primary", use_container_width=True):
            log_lines = []
            with st.spinner("Processing…"):
                try:
                    wb_pl  = openpyxl.load_workbook(pl_file,  read_only=True, data_only=True)
                    wb_inv = openpyxl.load_workbook(inv_file, read_only=True, data_only=True)
                    vendor = detect_vendor(wb_pl)
                    vname  = {"18TECH":"18 Tech Fix","SKYMOBILE":"Sky Mobile Inc"}.get(vendor,"Unknown")
                    log_lines.append(f"Vendor detected: {vname}")
                    log_lines.append(f"Price list: {pl_file.name}")
                    log_lines.append(f"Invoice: {inv_file.name}")

                    if vendor == VENDOR_18TECH:
                        master = TechMasterPriceList(); master.load(wb_pl)
                        log_lines.append(f"Master loaded: {len(master.model_to_brand)} models")
                        results = process_18tech(wb_inv, master, log_lines)
                    elif vendor == VENDOR_SKY:
                        master = SkyMasterPriceList(); master.load(wb_pl)
                        total_m = sum(len(t) for t in master.brand_tables.values())
                        log_lines.append(f"Master loaded: {total_m} models")
                        results = process_sky(wb_inv, master, log_lines)
                    else:
                        st.error("❌ Vendor not recognized. Ensure price list has '18 TECH FIX' or 'SKY MOBILE INC' in the header.")
                        st.stop()

                    # Aggregate stats across all tabs
                    all_rows = [r for _, rows in results for r in rows]
                    ok    = sum(1 for r in all_rows if r["status"]=="OK")
                    over  = sum(1 for r in all_rows if r["status"]=="OVERCHARGED")
                    under = sum(1 for r in all_rows if r["status"]=="UNDERCHARGED")

                    # Metrics
                    m1,m2,m3,m4 = st.columns(4)
                    m1.metric("✅ OK",          ok)
                    m2.metric("🔴 Overcharged", over)
                    m3.metric("🟡 Undercharged",under)
                    m4.metric("📄 Total rows",  ok+over+under)

                    # Build output Excel
                    wb_inv2 = openpyxl.load_workbook(inv_file, read_only=True, data_only=True)
                    out_bytes = build_output(wb_inv2, results, vendor, inv_file.name)
                    out_name = "CHECKED_" + inv_file.name.lstrip("_")

                    st.success(f"✔ Done! {ok} OK · {over} overcharged · {under} undercharged")
                    st.download_button(
                        label="⬇️  Download Checked Excel",
                        data=out_bytes,
                        file_name=out_name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        type="primary",
                    )

                    st.session_state["log_lines"] = log_lines

                    # Preview table
                    with st.expander("📊 Preview results", expanded=False):
                        import pandas as pd
                        rows_preview = []
                        for tab_name, rows_data in results:
                            for r in rows_data:
                                if r["status"] == "N/A": continue
                                orig = r["original"]
                                rows_preview.append({
                                    "Tab": tab_name,
                                    "Model": orig[2] if len(orig)>2 else "",
                                    "Item": orig[4] if len(orig)>4 else "",
                                    "Charged": orig[5] if len(orig)>5 else orig[4],
                                    "Expected": r["expected"],
                                    "Diff": r["difference"],
                                    "Status": r["status"],
                                    "Breakdown": r["breakdown"],
                                })
                        if rows_preview:
                            df = pd.DataFrame(rows_preview)
                            def color_status(val):
                                return ("background-color:#c8e6c9" if val=="OK"
                                        else "background-color:#ffcdd2" if val=="OVERCHARGED"
                                        else "background-color:#fff9c4" if val=="UNDERCHARGED" else "")
                            st.dataframe(df.style.applymap(color_status, subset=["Status"]),
                                         use_container_width=True, height=400)

                except Exception as e:
                    import traceback
                    st.error(f"Error: {e}")
                    st.code(traceback.format_exc())
                    log_lines.append(f"ERROR: {e}")

    elif not pl_file and not inv_file:
        st.info("👆 Upload both files above to get started.")
    else:
        st.warning("Please upload both the price list and the invoice.")

with tab_log:
    log_data = st.session_state.get("log_lines", [])
    if log_data:
        st.code("\n".join(log_data), language=None)
    else:
        st.caption("Activity log will appear here after processing.")
