import streamlit as st, pandas as pd, openpyxl, datetime, re, io, json, copy, base64
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import anthropic

st.set_page_config(page_title="Dacia Price Calculator", page_icon="🚗", layout="wide")
st.markdown("<style>[data-testid='stSidebar']{min-width:300px;max-width:300px}.main .block-container{padding-top:1rem;max-width:1300px}div[data-testid='metric-container']{background:#f0f4f8;border-radius:10px;padding:10px 14px;border:1px solid #dde3ea}</style>", unsafe_allow_html=True)

T = {
 "cs": {"title":"Dacia Price Calculator","step1":"1 — PDF ценníky","step2":"2 — Skladový Excel","step3":"3 — Výpočet","step4":"4 — Export","upload_pdf":"Nahrát PDF ценníky","parse_btn":"🤖  Načíst ceny z PDF","parsing":"Zpracovávám PDF…","upload_xlsx":"Nahrát Excel se skladem","loaded":"vozidel načteno","calc_btn":"▶  Vypočítat list prices","calculating":"Počítám…","dl_btn":"⬇  Stáhnout Excel","db_title":"Databáze cen","tab_res":"📊 Výsledky","tab_pdf":"📄 PDF ценníky","tab_edit":"✏️ Upravit ceny","tab_about":"ℹ️ O aplikaci","no_res":"👈 Nahrajte Excel a klikněte na Vypočítat list prices.","total":"Celkem","ok":"✅ OK","partial":"⚠️ Částečně","notfound":"❌ Nenalezeno","stockval":"Hodnota skladu","avgprice":"Průměrná cena","all":"Vše","showing":"Zobrazeno","of":"z","vehicles":"vozidel","vin":"VIN","model":"Model","version":"Verze","colour":"Barva","options":"Opce","price":"List price","status":"Stav","bkd":"🔍 Rozklad ceny","sel_vin":"Vyberte VIN","reset":"↺  Obnovit výchozí","base":"Základní ceny","opts_tab":"Opce a pakety","cols_tab":"Barvy","ver_h":"Verze","mot_h":"Motor","prc_h":"Cena (Kč)","opt_h":"Opce","col_h":"Barva","lang":"Jazyk","no_pdf":"Nahrajte PDF ценník — AI automaticky extrahuje ceny.","base_cnt":"základ. cen","opt_cnt":"opcí","col_cnt":"barev","extracted":"Extrahováno pro","api_key":"Anthropic API klíč","about":"""### Jak to funguje\n1. **PDF ценníky** — nahrajte PDF, AI extrahuje ceny\n2. **Skladový Excel** — standardní Dacia formát (VIN, Model, Verze, Opce, Barva)\n3. **Výpočet** — páruje vozidla s ceníkem (základ + opce + barva)\n4. **Stáhnout Excel** — výsledky s rozkladem\n\n| Model | Ceny | Motory |\n|-------|------|--------|\n|**Duster**|16|Eco-G 120, Eco-G 120 auto, mild hybrid 140, hybrid-G 150 4x4, hybrid 155|\n|**Bigster**|14|mild hybrid 140, mild hybrid-G 140, hybrid-G 150 4x4, hybrid 155|\n|**Jogger**|22|Eco-G 120, TCe 110, Eco-G 120 auto, hybrid 155 · 5 a 7 míst|\n\nIgnorované kódy: `CZE01` `DADWA` `EGSRC` `tech. krit. 26`"""},
 "en": {"title":"Dacia Price Calculator","step1":"1 — PDF price lists","step2":"2 — Stock Excel","step3":"3 — Calculate","step4":"4 — Export","upload_pdf":"Upload PDF price lists","parse_btn":"🤖  Extract prices from PDF","parsing":"Processing PDF…","upload_xlsx":"Upload stock Excel file","loaded":"vehicles loaded","calc_btn":"▶  Calculate list prices","calculating":"Calculating…","dl_btn":"⬇  Download Excel","db_title":"Price database","tab_res":"📊 Results","tab_pdf":"📄 PDF price lists","tab_edit":"✏️ Edit prices","tab_about":"ℹ️ About","no_res":"👈 Upload an Excel file and click Calculate list prices.","total":"Total","ok":"✅ OK","partial":"⚠️ Partial","notfound":"❌ Not found","stockval":"Stock value","avgprice":"Avg price","all":"All","showing":"Showing","of":"of","vehicles":"vehicles","vin":"VIN","model":"Model","version":"Version","colour":"Colour","options":"Options","price":"List price","status":"Status","bkd":"🔍 Price breakdown","sel_vin":"Select VIN","reset":"↺  Reset to defaults","base":"Base prices","opts_tab":"Options & packages","cols_tab":"Colours","ver_h":"Version","mot_h":"Motor","prc_h":"Price (CZK)","opt_h":"Option","col_h":"Colour","lang":"Language","no_pdf":"Upload a PDF price list — AI will extract all prices automatically.","base_cnt":"base prices","opt_cnt":"options","col_cnt":"colours","extracted":"Extracted for","api_key":"Anthropic API key","about":"""### How it works\n1. **PDF price lists** — upload PDFs, AI extracts all prices\n2. **Stock Excel** — standard Dacia format (VIN, Model, Version, Options, Colour)\n3. **Calculate** — matches each vehicle to price list (base + options + colour)\n4. **Download Excel** — results with full breakdown\n\n| Model | Prices | Engines |\n|-------|--------|--------|\n|**Duster**|16|Eco-G 120, Eco-G 120 auto, mild hybrid 140, hybrid-G 150 4x4, hybrid 155|\n|**Bigster**|14|mild hybrid 140, mild hybrid-G 140, hybrid-G 150 4x4, hybrid 155|\n|**Jogger**|22|Eco-G 120, TCe 110, Eco-G 120 auto, hybrid 155 · 5 and 7 seat|\n\nIgnored codes: `CZE01` `DADWA` `EGSRC` `tech. krit. 26`"""},
}
def t(k): return T[st.session_state.get("lang","cs")].get(k,k)

IGNORE = {"CZE01","DADWA","EGSRC","TECH. KRIT. 26","TECH.KRIT.26"}

DEFAULT_DB = {
  "Duster":{"base_prices":[
    {"version":"Essential","motor":"Eco-G 120","price":441900},{"version":"Expression","motor":"Eco-G 120","price":481900},
    {"version":"Expression","motor":"Eco-G 120 auto","price":521900},{"version":"Expression","motor":"mild hybrid 140","price":527900},
    {"version":"Expression","motor":"hybrid-G 150 4x4","price":645900},{"version":"Expression","motor":"hybrid 155","price":600900},
    {"version":"Journey","motor":"Eco-G 120","price":510900},{"version":"Journey","motor":"Eco-G 120 auto","price":550900},
    {"version":"Journey","motor":"mild hybrid 140","price":556900},{"version":"Journey","motor":"hybrid-G 150 4x4","price":674900},
    {"version":"Journey","motor":"hybrid 155","price":629900},{"version":"Extreme","motor":"Eco-G 120","price":510900},
    {"version":"Extreme","motor":"Eco-G 120 auto","price":550900},{"version":"Extreme","motor":"mild hybrid 140","price":556900},
    {"version":"Extreme","motor":"hybrid-G 150 4x4","price":674900},{"version":"Extreme","motor":"hybrid 155","price":629900}],
   "options":[{"name":"Paket Winter","price":8000},{"name":"Paket Winter Plus","price":12000},{"name":"Paket Parkování","price":12500},
    {"name":"Paket Technologie mild hybrid 140","price":14000},{"name":"Paket Technologie Eco-G 120 auto hybrid 155","price":15000},
    {"name":"Paket Technologie hybrid-G 150 4x4","price":15000},{"name":"Dojezdová rezerva","price":4000},
    {"name":"Multimediální systém Media Nav Live","price":12500},{"name":"Disky kol 18 Tagasan","price":6500},
    {"name":"Bez dvojitého dna zavazadlového prostoru","price":0},{"name":"Rezervní kolo","price":0}],
   "colours":[{"name":"bílá Glacier","price":0},{"name":"černá Narcé","price":15900},{"name":"hnědá Terracotta","price":15900},
    {"name":"zelená Cèdre","price":15900},{"name":"béžová Sandstone","price":15900},{"name":"zelená Dusty","price":15900},{"name":"šedá Schiste","price":15900}]},
  "Bigster":{"base_prices":[
    {"version":"Essential","motor":"mild hybrid 140","price":556900},{"version":"Essential","motor":"mild hybrid-G 140","price":556900},
    {"version":"Expression","motor":"mild hybrid 140","price":589900},{"version":"Expression","motor":"mild hybrid-G 140","price":589900},
    {"version":"Expression","motor":"hybrid-G 150 4x4","price":699900},{"version":"Expression","motor":"hybrid 155","price":672900},
    {"version":"Journey","motor":"mild hybrid 140","price":640900},{"version":"Journey","motor":"mild hybrid-G 140","price":640900},
    {"version":"Journey","motor":"hybrid-G 150 4x4","price":750900},{"version":"Journey","motor":"hybrid 155","price":723900},
    {"version":"Extreme","motor":"mild hybrid 140","price":640900},{"version":"Extreme","motor":"mild hybrid-G 140","price":640900},
    {"version":"Extreme","motor":"hybrid-G 150 4x4","price":750900},{"version":"Extreme","motor":"hybrid 155","price":723900}],
   "options":[{"name":"Paket Easy","price":15000},{"name":"Paket Parkování","price":12500},{"name":"Paket Winter Plus","price":12500},
    {"name":"Paket Winter","price":8000},{"name":"Dojezdové rezervní kolo","price":5000},{"name":"Rezerva","price":5000},
    {"name":"Disky kol 19 RASAN","price":8000},{"name":"Panoramatické střešní okno","price":25000},
    {"name":"Dvoubarevné provedení","price":8000},{"name":"Elektrické ovládání víka zavazadlového","price":7500},
    {"name":"Multimediální systém Media Nav Live","price":12500}],
   "colours":[{"name":"bílá Glacier","price":0},{"name":"černá Nacré","price":16900},{"name":"šedá Schiste","price":16900},
    {"name":"hnědá Terracotta","price":16900},{"name":"zelená Cèdre","price":16900},{"name":"modrá Indigo","price":16900}]},
  "Jogger":{"base_prices":[
    {"version":"Essential","motor":"Eco-G 120 5 míst","price":425500},{"version":"Expression","motor":"Eco-G 120 5 míst","price":445000},
    {"version":"Expression","motor":"TCe 110 5 míst","price":467500},{"version":"Expression","motor":"hybrid 155 5 míst","price":569000},
    {"version":"Extreme","motor":"Eco-G 120 5 míst","price":480500},{"version":"Extreme","motor":"TCe 110 5 míst","price":503000},
    {"version":"Extreme","motor":"Eco-G 120 auto 5 míst","price":520500},{"version":"Extreme","motor":"hybrid 155 5 míst","price":604500},
    {"version":"Journey","motor":"TCe 110 5 míst","price":515500},{"version":"Journey","motor":"Eco-G 120 auto 5 míst","price":533000},
    {"version":"Journey","motor":"hybrid 155 5 míst","price":617000},{"version":"Essential","motor":"Eco-G 120 7 míst","price":455500},
    {"version":"Expression","motor":"Eco-G 120 7 míst","price":475000},{"version":"Expression","motor":"TCe 110 7 míst","price":497500},
    {"version":"Expression","motor":"hybrid 155 7 míst","price":599000},{"version":"Extreme","motor":"Eco-G 120 7 míst","price":510500},
    {"version":"Extreme","motor":"TCe 110 7 míst","price":533000},{"version":"Extreme","motor":"Eco-G 120 auto 7 míst","price":550500},
    {"version":"Extreme","motor":"hybrid 155 7 míst","price":634500},{"version":"Journey","motor":"TCe 110 7 míst","price":545500},
    {"version":"Journey","motor":"Eco-G 120 auto 7 míst","price":563000},{"version":"Journey","motor":"hybrid 155 7 míst","price":647000}],
   "options":[{"name":"Paket Winter","price":8000},{"name":"Paket Easy","price":8000},{"name":"Paket Komfort hybrid 155","price":10000},
    {"name":"Paket Komfort","price":12000},{"name":"Rezervní kolo","price":4000},{"name":"Rezerva","price":4000},
    {"name":"Vyhřívaná přední sedadla","price":5000},{"name":"Multimediální systém Media Nav Live","price":8000}],
   "colours":[{"name":"bílá Glacier","price":0},{"name":"šedá Urban","price":15900},{"name":"černá Nacré","price":15900},
    {"name":"šedá Schiste","price":15900},{"name":"zelená Cèdre","price":15900},{"name":"hnědá Terracotta","price":15900},{"name":"béžová Sandstone","price":15900}]},
}

def norm(s): return str(s or "").lower().replace("-"," ").replace("_"," ").replace("/"," ").strip()
def skip(o): return o.upper().strip() in IGNORE or norm(o) in {"tech. krit. 26","tech krit 26"}
def find_mdb(m,db):
    mn=norm(m)
    for k,v in db.items():
        if norm(k) in mn or mn in norm(k): return v
def find_base(mdb,ver):
    vn=norm(ver); trims=["essential","expression","journey","extreme"]; trim,motor="",vn
    for tr in trims:
        if vn.startswith(tr): trim,motor=tr,vn[len(tr):].strip(); break
    best,bs=None,-1
    for bp in mdb["base_prices"]:
        bv,bm=norm(bp["version"]),norm(bp["motor"]); s=0
        if trim and bv==trim: s+=4
        elif trim and trim in bv: s+=2
        mw=[w for w in motor.split() if len(w)>1]; bmw=[w for w in bm.split() if len(w)>1]
        s+=sum(1 for w in mw if w in bmw)*2
        sm,bsm=re.search(r"(\d) míst",motor),re.search(r"(\d) míst",bm)
        if sm and bsm: s+=3 if sm.group(1)==bsm.group(1) else -5
        if s>bs: bs,best=s,bp
    return best if bs>=3 else None
def find_opt(mdb,name):
    on=norm(name)
    for op in mdb["options"]:
        if on==norm(op["name"]): return op
    best,bs=None,0
    for op in mdb["options"]:
        words=[w for w in on.split() if len(w)>3]
        if not words: continue
        s=sum(1 for w in words if w in norm(op["name"]))/len(words)
        if s>bs: bs,best=s,op
    return best if bs>0.45 else None
def find_col(mdb,name):
    if not name: return None
    cn=norm(name)
    for c in mdb["colours"]:
        if cn==norm(c["name"]): return c
    best,bs=None,0
    for c in mdb["colours"]:
        words=[w for w in cn.split() if len(w)>2]
        if not words: continue
        s=sum(1 for w in words if w in norm(c["name"]))/len(words)
        if s>bs: bs,best=s,c
    return best if bs>0.4 else None

def calc_row(car,db):
    mdb=find_mdb(car["model"],db); bp=find_base(mdb,car["version"]) if mdb else None
    bkd,total,status=[],0,"OK"
    if bp: bkd.append(f"Base {bp['version']} {bp['motor']}: {bp['price']:,} Kč"); total+=bp["price"]
    else: bkd.append(f"⚠ Base NOT FOUND: {car['version']}"); status="NOT FOUND"
    missing=[]
    for opt in car["options"]:
        if skip(opt): continue
        op=find_opt(mdb,opt) if mdb else None
        if op:
            if op["price"]>0: bkd.append(f"{opt}: {op['price']:,} Kč"); total+=op["price"]
        else: missing.append(opt); status="PARTIAL" if status=="OK" else status
    col=find_col(mdb,car["colour"]) if mdb else None
    if col:
        if col["price"]>0: bkd.append(f"Color {col['name']}: {col['price']:,} Kč"); total+=col["price"]
    elif car["colour"]: bkd.append(f"⚠ Color not found: {car['colour']}"); status="PARTIAL" if status=="OK" else status
    if missing: bkd.append(f"⚠ Unmatched: {', '.join(missing)}")
    return {**car,"list_price":total if status!="NOT FOUND" else None,"breakdown":" | ".join(bkd),"status":status}

def parse_pdf(pdf_bytes,api_key):
    client=anthropic.Anthropic(api_key=api_key)
    b64=base64.standard_b64encode(pdf_bytes).decode()
    msg=client.messages.create(model="claude-sonnet-4-20250514",max_tokens=4000,messages=[{"role":"user","content":[
        {"type":"document","source":{"type":"base64","media_type":"application/pdf","data":b64}},
        {"type":"text","text":"""Extract ALL price data from this Dacia PDF (Czech market, CZK).
Return ONLY valid JSON, no markdown:
{"model_name":"Duster","base_prices":[{"version":"Essential","motor":"Eco-G 120","price":441900}],"options":[{"name":"Paket Winter","price":8000}],"colours":[{"name":"bílá Glacier","price":0}]}
- base_prices: every price table row. version=trim, motor=engine
- options: ALL packages + individually priced items
- colours: all paint options with exact CZK prices
- price must be integer"""}]}])
    text="".join(b.text for b in msg.content if hasattr(b,"text"))
    return json.loads(text.replace("```json","").replace("```","").strip())

def read_xlsx(file):
    wb=openpyxl.load_workbook(io.BytesIO(file.read())); ws=wb[wb.sheetnames[0]]
    raw=[list(r) for r in ws.iter_rows(values_only=True)]
    hi=next((i for i,r in enumerate(raw) if r[0]=="VIN"),0); out=[]
    for r in raw[hi+1:]:
        if not r[0] or not str(r[0]).startswith("UU"): continue
        opts=[o.strip() for o in str(r[4] or "").split(",") if o.strip()]
        avail=r[1].strftime("%Y-%m-%d") if isinstance(r[1],datetime.datetime) else str(r[1] or "")
        out.append({"vin":r[0],"avail":avail,"model":str(r[2] or ""),"version":str(r[3] or ""),"options":opts,"colour":str(r[5] or "")})
    return out

def make_xlsx(results,lang="cs"):
    hdrs=["VIN","Availability","Model","Version","Options","Colour","List price (CZK)","Status","Breakdown"] if lang=="en" else ["VIN","Dostupnost","Model","Verze","Opce","Barva","List price (Kč)","Stav","Rozklad"]
    wb=openpyxl.Workbook(); ws=wb.active; ws.title="List Prices"
    hf=Font(name="Arial",bold=True,color="FFFFFF",size=10); hfil=PatternFill("solid",start_color="1F4E79")
    okf=PatternFill("solid",start_color="E2EFDA"); wnf=PatternFill("solid",start_color="FFF2CC"); erf=PatternFill("solid",start_color="FCE4D6")
    thin=Border(left=Side(style="thin",color="D0D0D0"),right=Side(style="thin",color="D0D0D0"),top=Side(style="thin",color="D0D0D0"),bottom=Side(style="thin",color="D0D0D0"))
    ctr=Alignment(horizontal="center",vertical="center"); wrp=Alignment(wrap_text=True,vertical="top")
    ws.append(hdrs)
    for ci,_ in enumerate(hdrs,1): c=ws.cell(1,ci); c.font=hf; c.fill=hfil; c.alignment=ctr; c.border=thin
    for r in results:
        opts_c=[o for o in r["options"] if not skip(o)]
        ws.append([r["vin"],r["avail"],r["model"],r["version"],", ".join(opts_c),r["colour"],r["list_price"] or "",r["status"],r["breakdown"]])
        ri=ws.max_row; fill=okf if r["status"]=="OK" else (wnf if r["status"]=="PARTIAL" else erf)
        for ci in range(1,10):
            c=ws.cell(ri,ci); c.border=thin; c.font=Font(name="Arial",size=10)
            c.alignment=ctr if ci in(1,2,3,4,6,8) else(wrp if ci in(5,9) else Alignment(horizontal="right"))
        ws.cell(ri,7).font=Font(name="Arial",size=10,bold=True)
        if r["list_price"]: ws.cell(ri,7).number_format="#,##0"
        ws.cell(ri,8).fill=fill
    for i,w in enumerate([20,12,10,30,35,16,16,12,70],1): ws.column_dimensions[get_column_letter(i)].width=w
    ws.freeze_panes="A2"
    ws2=wb.create_sheet("Summary")
    ok_c=sum(1 for r in results if r["status"]=="OK"); wn_c=sum(1 for r in results if r["status"]=="PARTIAL")
    er_c=sum(1 for r in results if r["status"]=="NOT FOUND"); tv=sum(r["list_price"] for r in results if r["list_price"])
    for row in [["Total" if lang=="en" else "Celkem",len(results)],["OK",ok_c],
                ["Partial" if lang=="en" else "Částečně",wn_c],["Not found" if lang=="en" else "Nenalezeno",er_c],
                ["Total stock value (CZK)" if lang=="en" else "Celková hodnota skladu (Kč)",tv],
                ["Avg list price" if lang=="en" else "Průměrný list price",round(tv/len(results)) if results else 0]]:
        ws2.append(row); ws2.cell(ws2.max_row,1).font=Font(name="Arial",bold=True,size=10)
    ws2.column_dimensions["A"].width=35; ws2.column_dimensions["B"].width=20
    buf=io.BytesIO(); wb.save(buf); return buf.getvalue()

# Session state
for k,d in [("db",None),("stock",[]),("results",[]),("lang","cs"),("pdf_log",[])]:
    if k not in st.session_state: st.session_state[k]=copy.deepcopy(DEFAULT_DB) if k=="db" else d
db=st.session_state.db

# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown(f"## 🚗 {t('title')}")
    lang_choice=st.radio(t("lang"),["🇨🇿 Česky","🇬🇧 English"],horizontal=True,index=0 if st.session_state.lang=="cs" else 1)
    new_lang="cs" if "Česky" in lang_choice else "en"
    if new_lang!=st.session_state.lang: st.session_state.lang=new_lang; st.rerun()
    st.markdown("---")

    st.markdown(f"### {t('step1')}")
    api_key=st.text_input(t("api_key"),type="password",placeholder="sk-ant-…")
    pdfs=st.file_uploader(t("upload_pdf"),type=["pdf"],accept_multiple_files=True,label_visibility="collapsed")
    if st.button(t("parse_btn"),disabled=not pdfs or not api_key,use_container_width=True):
        st.session_state.pdf_log=[]
        for pf in pdfs:
            with st.spinner(f"{t('parsing')} {pf.name}…"):
                try:
                    parsed=parse_pdf(pf.read(),api_key); mn=parsed.get("model_name","Unknown")
                    db[mn]={"base_prices":[{"version":x["version"],"motor":x["motor"],"price":int(x["price"])} for x in parsed.get("base_prices",[])],
                            "options":[{"name":x["name"],"price":int(x["price"])} for x in parsed.get("options",[])],
                            "colours":[{"name":x["name"],"price":int(x["price"])} for x in parsed.get("colours",[])]}
                    st.session_state.pdf_log.append({"file":pf.name,"model":mn,"ok":True,"bp":len(parsed.get("base_prices",[])),"op":len(parsed.get("options",[])),"cl":len(parsed.get("colours",[]))})
                except Exception as e: st.session_state.pdf_log.append({"file":pf.name,"ok":False,"error":str(e)})
        st.rerun()
    for log in st.session_state.pdf_log:
        if log["ok"]: st.success(f"✅ {log['model']} — {log['bp']} {t('base_cnt')}, {log['op']} {t('opt_cnt')}, {log['cl']} {t('col_cnt')}")
        else: st.error(f"❌ {log['file']}: {log['error']}")
    st.markdown("---")

    st.markdown(f"### {t('step2')}")
    xlsx=st.file_uploader(t("upload_xlsx"),type=["xlsx","xls"],label_visibility="collapsed")
    if xlsx:
        try: st.session_state.stock=read_xlsx(xlsx); st.success(f"✅ {len(st.session_state.stock)} {t('loaded')}")
        except Exception as e: st.error(str(e))
    st.markdown("---")

    st.markdown(f"### {t('step3')}")
    if st.button(t("calc_btn"),type="primary",use_container_width=True,disabled=not st.session_state.stock):
        with st.spinner(t("calculating")): st.session_state.results=[calc_row(c,db) for c in st.session_state.stock]
        st.rerun()
    if st.session_state.results:
        r=st.session_state.results
        ok=sum(1 for x in r if x["status"]=="OK"); wn=sum(1 for x in r if x["status"]=="PARTIAL"); er=sum(1 for x in r if x["status"]=="NOT FOUND")
        st.caption(f"✅ {ok} · ⚠️ {wn} · ❌ {er}")
    st.markdown("---")

    st.markdown(f"### {t('step4')}")
    if st.session_state.results:
        st.download_button(t("dl_btn"),data=make_xlsx(st.session_state.results,lang=st.session_state.lang),
                           file_name="dacia_list_prices.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",use_container_width=True)
    else: st.button(t("dl_btn"),disabled=True,use_container_width=True)
    st.markdown("---")
    st.markdown(f"**{t('db_title')}**")
    for m,v in db.items(): st.caption(f"• {m}: {len(v['base_prices'])} {t('prices')}, {len(v['options'])} {t('options_count') if 'options_count' in T[st.session_state.lang] else 'opt.'}")

# ── Tabs ──────────────────────────────────────────────────────────────────────
tabs=st.tabs([t("tab_res"),t("tab_pdf"),t("tab_edit"),t("tab_about")])

with tabs[0]:  # Results
    if not st.session_state.results: st.info(t("no_res"))
    else:
        results=st.session_state.results
        ok_c=sum(1 for r in results if r["status"]=="OK"); wn_c=sum(1 for r in results if r["status"]=="PARTIAL")
        er_c=sum(1 for r in results if r["status"]=="NOT FOUND"); tv=sum(r["list_price"] for r in results if r["list_price"])
        avg=round(tv/len(results)) if results else 0
        c1,c2,c3,c4,c5,c6=st.columns(6)
        c1.metric(t("total"),len(results)); c2.metric(t("ok"),ok_c); c3.metric(t("partial"),wn_c)
        c4.metric(t("notfound"),er_c); c5.metric(t("stockval"),f"{tv:,} Kč"); c6.metric(t("avgprice"),f"{avg:,} Kč")
        st.markdown("---")
        fc1,fc2,fc3=st.columns([2,2,3])
        models=[t("all")]+sorted(set(r["model"] for r in results))
        f_model=fc1.selectbox(t("model"),models,key="fm")
        f_status=fc2.selectbox(t("status"),[t("all"),"OK","PARTIAL","NOT FOUND"],key="fs")
        f_search=fc3.text_input(t("filter_search") if "filter_search" in T[st.session_state.lang] else "Search…",key="fq")
        filtered=results
        if f_model!=t("all"): filtered=[r for r in filtered if r["model"]==f_model]
        if f_status!=t("all"): filtered=[r for r in filtered if r["status"]==f_status]
        if f_search:
            q=f_search.lower()
            filtered=[r for r in filtered if q in(r["vin"] or "").lower() or q in(r["version"] or "").lower() or q in(r["colour"] or "").lower()]
        rows=[{t("vin"):r["vin"],t("model"):r["model"],t("version"):r["version"],t("colour"):r["colour"],
               t("options"):", ".join(o for o in r["options"] if not skip(o)),
               t("price"):f"{r['list_price']:,} Kč" if r["list_price"] else "—",t("status"):r["status"]} for r in filtered]
        if rows:
            df=pd.DataFrame(rows); sc=t("status")
            def rc(row): s=row[sc]; return(["background-color:#dcfce7"]*len(row) if s=="OK" else(["background-color:#fef9c3"]*len(row) if s=="PARTIAL" else ["background-color:#fee2e2"]*len(row)))
            st.dataframe(df.style.apply(rc,axis=1),use_container_width=True,height=460)
            st.caption(f"{t('showing')} {len(filtered)} {t('of')} {len(results)} {t('vehicles')}")
            with st.expander(t("bkd")):
                sel=st.selectbox(t("sel_vin"),[r["vin"] for r in filtered],key="sv")
                row=next((r for r in filtered if r["vin"]==sel),None)
                if row:
                    for p in row["breakdown"].split(" | "): st.markdown(f"{'✅' if '⚠' not in p else '⚠️'} {p}")

with tabs[1]:  # PDF tab
    st.markdown(f"**{t('step1')}**")
    st.info(t("no_pdf"))
    if st.session_state.pdf_log:
        st.markdown("---")
        for log in st.session_state.pdf_log:
            if log["ok"]: st.success(f"**{log['model']}** ({log['file']}) — {log['bp']} {t('base_cnt')}, {log['op']} {t('opt_cnt')}, {log['cl']} {t('col_cnt')}")
            else: st.error(f"❌ {log['file']}: {log['error']}")

with tabs[2]:  # Edit prices
    col_r,_=st.columns([2,6])
    if col_r.button(t("reset")): st.session_state.db=copy.deepcopy(DEFAULT_DB); st.rerun()
    for model_name in db:
        with st.expander(f"🚗 **{model_name}**",expanded=False):
            tt1,tt2,tt3=st.tabs([t("base"),t("opts_tab"),t("cols_tab")])
            with tt1:
                for i,bp in enumerate(db[model_name]["base_prices"]):
                    c1,c2,c3=st.columns([3,3,2])
                    c1.text_input(t("ver_h"),bp["version"],disabled=True,key=f"bpv_{model_name}_{i}")
                    c2.text_input(t("mot_h"),bp["motor"],disabled=True,key=f"bpm_{model_name}_{i}")
                    db[model_name]["base_prices"][i]["price"]=c3.number_input(t("prc_h"),value=bp["price"],step=100,key=f"bpp_{model_name}_{i}",min_value=0)
            with tt2:
                for i,op in enumerate(db[model_name]["options"]):
                    c1,c2=st.columns([5,2])
                    c1.text_input(t("opt_h"),op["name"],disabled=True,key=f"opn_{model_name}_{i}")
                    db[model_name]["options"][i]["price"]=c2.number_input(t("prc_h"),value=op["price"],step=100,key=f"opp_{model_name}_{i}",min_value=0)
            with tt3:
                for i,cl in enumerate(db[model_name]["colours"]):
                    c1,c2=st.columns([5,2])
                    c1.text_input(t("col_h"),cl["name"],disabled=True,key=f"cln_{model_name}_{i}")
                    db[model_name]["colours"][i]["price"]=c2.number_input(t("prc_h"),value=cl["price"],step=100,key=f"clp_{model_name}_{i}",min_value=0)

with tabs[3]:  # About
    st.markdown(t("about"))
