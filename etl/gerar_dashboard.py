# =============================================================================
# gerar_dashboard.py  — Gerador do Dashboard Logístico IAB & Verbum
# Versão limpa: uma única função gerar(), zero pós-processamento,
# todos os dados injetados via placeholders no template.
# =============================================================================
import sys, os, json, math, base64, io
import pandas as pd
import numpy as np
from datetime import datetime
from PIL import Image

# ── CAMINHOS ──────────────────────────────────────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

def _achar_onedrive():
    candidatos = [
        os.environ.get("OneDriveCommercial", ""),
        os.environ.get("OneDrive", ""),
        os.path.join(os.environ.get("USERPROFILE", ""), "OneDrive - Instituto Alfa e Beto"),
        os.path.join(os.environ.get("USERPROFILE", ""), "OneDrive"),
    ]
    subfixos = [
        os.path.join("Logística-IAB",  "10 - DASHIBOARDs"),
        os.path.join("Logistica-IAB",  "10 - DASHIBOARDs"),
        "10 - DASHIBOARDs",
    ]
    for base in candidatos:
        if not base:
            continue
        for sub in subfixos:
            pasta = os.path.join(base, sub)
            if os.path.isdir(pasta):
                return pasta
    # fallback: etl/../../ = 10-DASHIBOARDs/
    return os.path.normpath(os.path.join(BASE_DIR, "..", ".."))

PASTA_DASHBOARDS = _achar_onedrive()
PARQUET  = os.path.join(BASE_DIR, "data", "processed", "lancamentos.parquet")
DASH_OUT = os.path.join(PASTA_DASHBOARDS, "dashboard_logistico", "dashboard.html")
DASH_DIR = os.path.dirname(os.path.abspath(DASH_OUT))

def _achar_img(nomes, qualidade=85):
    """Retorna (caminho, qualidade) para o primeiro arquivo encontrado na lista de nomes."""
    for nome in nomes:
        caminho = os.path.join(DASH_DIR, nome)
        if os.path.exists(caminho):
            return (caminho, qualidade)
    return (os.path.join(DASH_DIR, nomes[0]), qualidade)  # fallback: primeiro nome

IMGS = {
    # (caminho, max_largura, qualidade)  — max_largura é o 2º campo usado em webp()
    "LI": (*_achar_img(["logo_iab.png", "logo_iab.PNG"]),          ),
    "LV": (*_achar_img(["logo_verbum.png", "logo_verbum.PNG"]),     ),
    "LS": (*_achar_img(["logo_serena.png", "logo_serena.PNG"]),     ),
    "CI": (*_achar_img(["Carreta_iab.png", "Carreta_bem_vindo.png", "Carreta_IAB.png"]),  ),
    "CV": (*_achar_img(["Carreta_verbum.png", "Carreta_Verbum.png"]),                     ),
    "BG": (*_achar_img(["imagem_navegador_paginainicial.png", "tela_boas_vindas.jpg",
                         "imagem_navegador_paginainicial.PNG"]),     ),
}
# Ajustar max_largura e qualidade conforme o tipo de imagem
IMGS["LI"] = (IMGS["LI"][0], 260, 85)
IMGS["LV"] = (IMGS["LV"][0], 220, 85)
IMGS["LS"] = (IMGS["LS"][0], 220, 85)
IMGS["CI"] = (IMGS["CI"][0], 1920, 100)
IMGS["CV"] = (IMGS["CV"][0], 380, 78)
IMGS["BG"] = (IMGS["BG"][0], 1920, 85)

# ── ARQUIVO DE ESTOQUE (TI — atualizado diariamente) ─────────────────────────
def _achar_estoque():
    """Localiza Movimentação de Estoque.xlsx na pasta do TI (OneDrive)."""
    candidatos_base = [
        os.environ.get("OneDriveCommercial", ""),
        os.environ.get("OneDrive", ""),
        os.path.join(os.environ.get("USERPROFILE", ""), "OneDrive - Instituto Alfa e Beto"),
        os.path.join(os.environ.get("USERPROFILE", ""), "OneDrive"),
    ]
    subfixos = [
        os.path.join("Logística-IAB", "10 - DASHIBOARDs",
                     "Arquivos de Claude Relatórios - Relatórios Logística",
                     "Movimentação de Estoque.xlsx"),
        os.path.join("Logistica-IAB", "10 - DASHIBOARDs",
                     "Arquivos de Claude Relatórios - Relatórios Logística",
                     "Movimentação de Estoque.xlsx"),
        os.path.join("Logística-IAB", "10 - DASHIBOARDs",
                     "Movimentação de Estoque.xlsx"),
    ]
    for base in candidatos_base:
        if not base:
            continue
        for sub in subfixos:
            caminho = os.path.join(base, sub)
            if os.path.isfile(caminho):
                return caminho
    # Fallback: pasta do script
    return os.path.join(BASE_DIR, "Movimentação de Estoque.xlsx")

ESTOQUE_XLSX = _achar_estoque()

# ── QUADRO DE ENVIOS (aba "Base Distâncias": km de Uberlândia até cada município) ──
def _achar_quadro():
    for c in [os.path.join(PASTA_DASHBOARDS, "Quadro de Envios.xlsx"),
              os.path.join(BASE_DIR, "Quadro de Envios.xlsx"),
              os.path.normpath(os.path.join(BASE_DIR, "..", "Quadro de Envios.xlsx")),
              os.path.normpath(os.path.join(BASE_DIR, "..", "..", "Quadro de Envios.xlsx"))]:
        if os.path.isfile(c):
            return c
    return None

def _chave_mun(mun, uf):
    import unicodedata as _ud
    t = lambda v: _ud.normalize("NFD", str(v or "")).encode("ascii", "ignore").decode().upper().strip()
    return t(mun) + "|" + t(uf)

def _completar_distancias(df):
    """Preenche distancia_km (zerada/ausente) pelo município+UF, usando a aba 'Base Distâncias'
    do Quadro de Envios e, se faltar, a coluna 'Distância (km)' da aba Lançamentos."""
    import warnings
    q = _achar_quadro()
    if not q:
        print("      AVISO: Quadro de Envios.xlsx não encontrado — km não pôde ser completado.")
        return df
    mapa = {}
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        try:
            lanc = pd.read_excel(q, sheet_name="Lançamentos", usecols=lambda c: str(c).strip() in ("Municipio", "UF", "Distância (km)"))
            lanc = lanc.dropna(subset=["Distância (km)"])
            for m, u, d in zip(lanc["Municipio"], lanc["UF"], lanc["Distância (km)"]):
                v = pd.to_numeric(d, errors="coerce")
                if pd.notna(v) and v > 0: mapa[_chave_mun(m, u)] = float(v)
        except Exception as e:
            print(f"      AVISO: não li 'Distância (km)' da aba Lançamentos ({e})")
        try:
            base = pd.read_excel(q, sheet_name="Base Distâncias")
            cm = next(c for c in base.columns if str(c).upper().startswith("MUNIC"))
            cd = next(c for c in base.columns if "DIST" in str(c).upper())
            for m, u, d in zip(base[cm], base["UF"], base[cd]):
                v = pd.to_numeric(d, errors="coerce")
                if pd.notna(v) and v > 0: mapa[_chave_mun(m, u)] = float(v)
        except Exception as e:
            print(f"      AVISO: não li a aba 'Base Distâncias' ({e})")
    if "distancia_km" not in df.columns:
        df["distancia_km"] = 0.0
    df["distancia_km"] = pd.to_numeric(df["distancia_km"], errors="coerce").fillna(0.0)
    falta = df["distancia_km"] <= 0
    novos = [mapa.get(_chave_mun(m, u), 0.0) for m, u in zip(df.loc[falta, "municipio"], df.loc[falta, "uf"])]
    df.loc[falta, "distancia_km"] = novos
    sem = df.loc[df["distancia_km"] <= 0]
    print(f"      distancia_km: {int(falta.sum())} linhas completadas pelo município | "
          f"{len(sem)} ainda sem km (município fora da Base Distâncias)")
    return df

# ── HELPERS ───────────────────────────────────────────────────────────────────
def webp(path, max_w, q=78):
    img = Image.open(path).convert("RGBA")
    w, h = img.size
    if w > max_w:
        img = img.resize((max_w, int(h * max_w / w)), Image.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="WEBP", quality=q)
    return "data:image/webp;base64," + base64.b64encode(buf.getvalue()).decode()

def sf(v, default="—"):
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return default
    s = str(v).strip()
    return s if s else default

def fmt_d(v):
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return "—"
    try:
        return pd.Timestamp(v).strftime("%d/%m/%Y")
    except Exception:
        return "—"

class _NpEnc(json.JSONEncoder):
    def default(self, o):
        if isinstance(o, np.integer):  return int(o)
        if isinstance(o, np.floating): return None if (np.isnan(o) or np.isinf(o)) else float(o)
        return super().default(o)
    def iterencode(self, obj, _one_shot=False):
        # Substitui NaN/Infinity por null antes de serializar
        def _fix(v):
            if isinstance(v, float) and (math.isnan(v) or math.isinf(v)): return None
            if isinstance(v, dict):  return {k: _fix(vv) for k, vv in v.items()}
            if isinstance(v, list):  return [_fix(vv) for vv in v]
            return v
        return super().iterencode(_fix(obj), _one_shot)

def _jdump(obj):
    return json.dumps(obj, cls=_NpEnc, ensure_ascii=False, separators=(",", ":"))


# =============================================================================
# ESTOQUE — processa Movimentação de Estoque.xlsx e gera payload JSON
# =============================================================================
def _processar_estoque(xlsx_path, jdump):
    import warnings
    from collections import defaultdict

    MESES_LABEL = ["","Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov","Dez"]

    def norm_emp(v):
        s = str(v or "").upper()
        if "ALFA" in s or "IAB" in s:    return "IAB"
        if "VERBUM" in s:                return "VERBUM"
        return "IAB"

    if not os.path.isfile(xlsx_path):
        print(f"      AVISO: arquivo de estoque não encontrado: {xlsx_path}")
        print("      Usando payload de estoque vazio.")
        empty = {"kpis":{}, "prods":[], "monthly":[]}
        return jdump({"IAB": empty, "VERBUM": empty,
                      "ultima_atualizacao": "—", "dias_historico": 0})

    print(f"      Lendo: {xlsx_path}")
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        df = pd.read_excel(xlsx_path, sheet_name="Dados")

    # Renomear colunas para nomes padronizados
    df.columns = [str(c).strip() for c in df.columns]
    col_map = {
        "EMPRESA_ESTOQUE":   "empresa",
        "CODIGO_PRODUTO":    "cod",
        "DESCRICAO_PRODUTO": "desc",
        "DATA_MOVIMENTO":    "data",
        "TIPO_MOVIMENTO":    "tipo",
        "NATUREZA_TIPO_USO": "natureza",
        "QUANTIDADE":        "qty",
        "CUSTO_UNITARIO":    "cu",
        "CUSTO_TOTAL":       "custo_total",
        "SALDO_APOS_MOVIMENTO": "saldo_apos",
        "UNIDADE":           "unidade",
    }
    df.rename(columns=col_map, inplace=True)
    required = list(col_map.values())
    for c in required:
        if c not in df.columns:
            df[c] = None

    df["empresa"] = df["empresa"].apply(norm_emp)
    df["cod"]     = pd.to_numeric(df["cod"],     errors="coerce").fillna(0).astype(int).astype(str)
    df["qty"]     = pd.to_numeric(df["qty"],     errors="coerce").fillna(0)
    df["cu"]      = pd.to_numeric(df["cu"],      errors="coerce").fillna(0)
    df["custo_total"] = pd.to_numeric(df["custo_total"], errors="coerce").fillna(0)
    df["saldo_apos"]  = pd.to_numeric(df["saldo_apos"],  errors="coerce")
    df["data"]        = pd.to_datetime(df["data"], errors="coerce")
    df["unidade"]     = df["unidade"].fillna("UN").astype(str)
    df.dropna(subset=["data"], inplace=True)

    if df.empty:
        print("      AVISO: nenhum dado válido no arquivo de estoque.")
        empty = {"kpis":{}, "prods":[], "monthly":[]}
        return jdump({"IAB": empty, "VERBUM": empty,
                      "ultima_atualizacao": "—", "dias_historico": 0})

    datas = df["data"].dropna()
    dt_min, dt_max = datas.min(), datas.max()
    days_span = max((dt_max - dt_min).days, 1)
    ultima_atualizacao = dt_max.strftime("%d/%m/%Y")

    # ── saldo mais recente por produto por empresa ──
    df_sort = df.sort_values("data")
    latest_mask = df_sort.dropna(subset=["saldo_apos"]).groupby(["empresa","cod"])["data"].idxmax()
    df_latest = df_sort.loc[latest_mask.values][["empresa","cod","saldo_apos","cu","desc","unidade"]].copy()
    df_latest.rename(columns={"saldo_apos":"qty_atual"}, inplace=True)

    # ── movimentos por produto ──
    df_e = df[df["tipo"].str.upper().str.strip() == "ENTRADA"].copy()
    df_s = df[df["tipo"].str.upper().str.strip().str.startswith("SAÍ")].copy()
    if df_s.empty:
        df_s = df[df["tipo"].str.upper().str.strip().str.startswith("SAI")].copy()

    ent_qty = df_e.groupby(["empresa","cod"])["qty"].sum().rename("ent_qty")
    sai_qty = df_s.groupby(["empresa","cod"])["qty"].sum().rename("sai_qty")
    sai_val = df_s.groupby(["empresa","cod"])["custo_total"].sum().rename("sai_val")

    base = df_latest.set_index(["empresa","cod"])
    for s in [ent_qty, sai_qty, sai_val]:
        base = base.join(s, how="left")
    base = base.fillna(0).reset_index()

    # ── construir produto list por empresa ──
    def build_prods(emp):
        sub = base[base["empresa"] == emp].copy()
        sub["val"] = sub["qty_atual"].clip(lower=0) * sub["cu"]
        sub = sub[sub["val"] > 0].copy()
        sub = sub.sort_values("val", ascending=False).reset_index(drop=True)

        # DOH
        sub["avg_daily"] = sub["sai_qty"] / days_span
        sub["doh"] = sub.apply(
            lambda r: int(min(round(r["qty_atual"] / r["avg_daily"]), 9999))
            if r["avg_daily"] > 0 and r["qty_atual"] > 0 else 9999, axis=1)
        sub["giro"] = sub.apply(
            lambda r: round(r["sai_qty"] / r["qty_atual"], 2)
            if r["qty_atual"] > 0 and r["sai_qty"] > 0 else 0.0, axis=1)

        # ABC por custo
        total_val = sub["val"].sum()
        sub["acc"] = sub["val"].cumsum()
        sub["pct_acc"] = sub["acc"] / total_val * 100 if total_val else 0
        sub["abc"] = sub["pct_acc"].apply(lambda p: "A" if p <= 80 else ("B" if p <= 95 else "C"))

        prods = []
        for _, r in sub.iterrows():
            prods.append({
                "cod":  str(r["cod"]),
                "desc": str(r["desc"])[:60],
                "un":   str(r["unidade"]),
                "qty":  round(float(r["qty_atual"]), 2),
                "cu":   round(float(r["cu"]), 4),
                "val":  round(float(r["val"]), 2),
                "ent":  round(float(r["ent_qty"]), 2),
                "sai":  round(float(r["sai_qty"]), 2),
                "sai_v":round(float(r["sai_val"]), 2),
                "doh":  int(r["doh"]),
                "giro": round(float(r["giro"]), 2),
                "abc":  str(r["abc"]),
            })
        return prods, float(total_val)

    def build_kpis(prods, total_val):
        ativos  = [p for p in prods if p["qty"] > 0]
        parados = [p for p in prods if p["sai"] == 0 and p["qty"] > 0]
        abc_a   = [p for p in prods if p["abc"] == "A"]
        abc_b   = [p for p in prods if p["abc"] == "B"]
        abc_c   = [p for p in prods if p["abc"] == "C"]
        giro_it = [p for p in prods if p["giro"] > 0]
        doh_it  = [p for p in prods if 0 < p["doh"] < 9999]
        giro_med = (sum(p["giro"] * p["val"] for p in giro_it) / sum(p["val"] for p in giro_it)
                    if giro_it else 0.0)
        doh_med  = (sum(min(p["doh"],365) * p["val"] for p in doh_it) / sum(p["val"] for p in doh_it)
                    if doh_it else 0.0)
        return {
            "val_custo": round(total_val, 2),
            "n_skus":    len(ativos),
            "n_parados": len(parados),
            "tot_qty":   round(sum(p["qty"] for p in prods), 0),
            "tot_ent":   round(sum(p["ent"] for p in prods), 0),
            "tot_sai":   round(sum(p["sai"] for p in prods), 0),
            "giro_med":  round(giro_med, 2),
            "doh_med":   round(doh_med, 0),
            "abc_a":     len(abc_a),
            "abc_b":     len(abc_b),
            "abc_c":     len(abc_c),
            "val_abc_a": round(sum(p["val"] for p in abc_a), 2),
        }

    def build_monthly(emp):
        sub_e = df_e[df_e["empresa"] == emp].copy()
        sub_s = df_s[df_s["empresa"] == emp].copy()
        months = sorted(set(
            [(r.year, r.month) for r in sub_e["data"].dropna()] +
            [(r.year, r.month) for r in sub_s["data"].dropna()]
        ))
        result = []
        for yr, mo in months:
            e_q = float(sub_e[(sub_e["data"].dt.year==yr) & (sub_e["data"].dt.month==mo)]["qty"].sum())
            e_v = float(sub_e[(sub_e["data"].dt.year==yr) & (sub_e["data"].dt.month==mo)]["custo_total"].sum())
            s_q = float(sub_s[(sub_s["data"].dt.year==yr) & (sub_s["data"].dt.month==mo)]["qty"].sum())
            s_v = float(sub_s[(sub_s["data"].dt.year==yr) & (sub_s["data"].dt.month==mo)]["custo_total"].sum())
            result.append({
                "mes":     MESES_LABEL[mo] + "/" + str(yr)[2:],
                "ent_qty": round(e_q, 0),
                "ent_val": round(e_v, 2),
                "sai_qty": round(s_q, 0),
                "sai_val": round(s_v, 2),
            })
        return result

    payload = {"ultima_atualizacao": ultima_atualizacao, "dias_historico": days_span}
    for emp in ["IAB", "VERBUM"]:
        prods, total_val = build_prods(emp)
        payload[emp] = {
            "kpis":    build_kpis(prods, total_val),
            "prods":   prods,
            "monthly": build_monthly(emp),
        }
        print(f"      {emp}: {len(prods)} SKUs · R$ {total_val:,.0f}")

    return jdump(payload)


# ── FUNÇÃO PRINCIPAL ──────────────────────────────────────────────────────────
def gerar():
    print("=" * 60)
    print("  GERANDO DASHBOARD LOGÍSTICO")
    print("=" * 60)

    # 1. PARQUET
    print("[ 1 ] Carregando dados...")
    if not os.path.exists(PARQUET):
        print("ERRO: lancamentos.parquet não encontrado. Rode o ETL primeiro.")
        sys.exit(1)
    df   = pd.read_parquet(PARQUET)
    hoje = pd.Timestamp.now().normalize()
    print(f"      {len(df)} registros.")

    # 2. IMAGENS
    print("[ 2 ] Processando imagens...")
    imgs = {}
    for key, (path, max_w, q) in IMGS.items():
        nome = os.path.basename(path)
        candidatos = [path,
                      os.path.join(DASH_DIR, nome),
                      os.path.join(os.path.dirname(DASH_DIR), nome)]
        found = next((c for c in candidatos if os.path.exists(c)), None)
        if found:
            imgs[key] = webp(found, max_w, q)
        else:
            print(f"      AVISO: {nome} não encontrado.")
            imgs[key] = ""
    LI = imgs["LI"]; LV = imgs["LV"]
    CI = imgs["CI"]; CV = imgs["CV"]
    BG = imgs.get("BG", ""); LS = imgs.get("LS", "")

    # 3. PRÉ-PROCESSAMENTO
    print("[ 3 ] Pré-processando...")
    df["regiao"] = df["regiao"].fillna("").str.strip().str.upper()
    # Padroniza maiúsculas/minúsculas e espaços (ex.: "Mg"="MG", "Pessoa Física"="PESSOA FÍSICA",
    # "Devolução"="DEVOLUÇÃO", "São Paulo"="SÃO PAULO") para não separar o mesmo item em dois.
    for _c in ["uf", "regiao", "natureza_operacao", "tipo_cliente", "municipio", "cliente",
               "origem_venda", "modalidade"]:
        if _c in df.columns:
            df[_c] = df[_c].where(df[_c].isna(),
                                  df[_c].astype(str).str.strip().str.replace(r"\s+", " ", regex=True).str.upper())
    # (16/12/2026) Notas de "DEFINIÇÃO DE PREÇO" (Editora e Cursos Serena, Gênesis Educação, Alere...) foram emitidas só
    # para comprovação de preço: não são venda, não movimentam estoque e não entram em nenhum indicador do dash.
    # As linhas continuam no Quadro de Envios (não alteramos lançamentos); só ficam fora daqui.
    if "natureza_operacao" in df.columns:
        _dp = df["natureza_operacao"].fillna("").astype(str).str.contains("DEFINI", regex=False)
        if _dp.any():
            print(f"      Notas de definição de preço fora dos indicadores: {int(_dp.sum())} linha(s)")
            df = df[~_dp].copy()
    # Exceção (04/11/2026): clientes que recebem por SIMPLES REMESSA mas é VENDA (outra empresa paga por recibo,
    # não há nota de venda). Ex.: Pilar/AL. Mesma lista da Análise de Estoque e da Estimativa.
    SIMPLES_REMESSA_E_VENDA = {("PILAR", "AL")}
    # Colégios da Verbum (05/11/2026): Simples Remessa / Outras Saídas = VENDA. (trecho do nome, UF)
    CLIENTES_SR_VENDA = [("CENTRO EDUCACIONAL CAMINHO", "RJ"), ("ELENA GUERRA", "RJ"), ("MAR ABERTO", "RJ"),
                         ("MONTE CARMELO", "MG"), ("SAFARI KIDS", "SP")]
    if {"municipio", "uf", "natureza_operacao"} <= set(df.columns):
        import unicodedata as _ud0
        _cn = lambda v: "".join(ch for ch in _ud0.normalize("NFKD", str(v or "")).encode("ascii", "ignore").decode().upper() if ch.isalpha())
        _alvo = {(_cn(c), u) for c, u in SIMPLES_REMESSA_E_VENDA}
        _cli = [(_cn(n), u) for n, u in CLIENTES_SR_VENDA]
        _nomes = df["cliente"] if "cliente" in df.columns else pd.Series("", index=df.index)
        _pv = pd.Series([(_cn(m), str(u or "").strip().upper()) in _alvo
                         or any(t in _cn(n) and str(u or "").strip().upper() == uf for t, uf in _cli)
                         for m, u, n in zip(df["municipio"], df["uf"], _nomes)], index=df.index)
        _sr = _pv & df["natureza_operacao"].fillna("").astype(str).str.contains("SIMPLES REMESSA|OUTRAS SA", regex=True)
        if _sr.any():
            df.loc[_sr, "natureza_operacao"] = "VENDA"
            print(f"      Simples remessa tratada como venda (Pilar/AL e colégios da lista): {int(_sr.sum())} linha(s)")
    # Garantir coluna distancia_km — busca robusta por variações de nome
    if "distancia_km" not in df.columns:
        import unicodedata as _ud
        def _norm_col(s):
            return _ud.normalize("NFD", str(s)).encode("ascii","ignore").decode().lower()
        # Primeiro: nomes conhecidos (ordem de prioridade)
        _nomes_dist = ["Distancia (km)", "distancia (km)", "Distancia(km)",
                       "distancia km", "DISTANCIA (KM)"]
        _found = next((c for c in _nomes_dist if c in df.columns), None)
        # Fallback: qualquer coluna cujo nome normalizado contenha "dist" e "km"
        if _found is None:
            _found = next((c for c in df.columns
                           if "dist" in _norm_col(c) and "km" in _norm_col(c)), None)
        if _found:
            df["distancia_km"] = pd.to_numeric(df[_found], errors="coerce").fillna(0.0)
            print(f"      distancia_km mapeada de: '{_found}' | max={df['distancia_km'].max():.0f} km")
        else:
            df["distancia_km"] = 0.0
            print("      AVISO: coluna de distancia nao encontrada no parquet.")
    else:
        df["distancia_km"] = pd.to_numeric(df["distancia_km"], errors="coerce").fillna(0.0)
    if (df["distancia_km"] <= 0).any():
        df = _completar_distancias(df)
    # Ano Ref sempre como texto ("2027"), e lista de anos tirada dos próprios dados
    df["ano_ref"] = df["ano_ref"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    df.loc[df["ano_ref"].isin(["", "nan", "None", "NaT"]), "ano_ref"] = None
    ANOS = sorted(df["ano_ref"].dropna().unique().tolist())
    ANO_ATUAL = ANOS[-1] if ANOS else str(hoje.year)
    ANO_ANT = str(int(ANO_ATUAL) - 1)
    print(f"      Anos Ref: {', '.join(ANOS)} (atual: {ANO_ATUAL})")
    df_pri = df[df["is_primeira_linha_entrega"] == 1].copy()
    df_pri["obs"] = df_pri["obs"].fillna("—")
    df_pri["regiao"] = df_pri["regiao"].fillna("").str.strip().str.upper()

    nfs_map = (df.groupby("id_entrega")["nf"]
                 .apply(lambda x: " / ".join(
                     str(int(v)) for v in sorted(x.dropna().unique())))
                 .to_dict())

    # 4. PAYLOAD GER (dados comprimidos para tabela Acompanhamento)
    print("[ 4 ] Payload GER...")
    emps = sorted(df_pri["empresa"].dropna().unique().tolist())
    anos = sorted(df_pri["ano_ref"].dropna().unique().tolist())
    tcs  = sorted(df_pri["tipo_cliente"].dropna().unique().tolist())
    nats = sorted(df_pri["natureza_operacao"].dropna().unique().tolist())
    trs  = sorted(df_pri["transportadora_norm"].dropna().unique().tolist())
    emp_i = {v: i for i, v in enumerate(emps)}
    ano_i = {v: i for i, v in enumerate(anos)}
    tc_i  = {v: i for i, v in enumerate(tcs)}
    nat_i = {v: i for i, v in enumerate(nats)}
    tr_i  = {v: i for i, v in enumerate(trs)}

    rows_comp = []
    for _, r in df.iterrows():
        rows_comp.append([
            emp_i.get(r["empresa"], 0),
            ano_i.get(str(r["ano_ref"]), 0),
            tc_i.get(r["tipo_cliente"], 0),
            nat_i.get(r["natureza_operacao"], 0),
            tr_i.get(r["transportadora_norm"], 0),
            round(float(r["vr_nf"]), 2),
            round(float(r["frete"]), 2),
            round(float(r["custo_embalagem"]), 2),
            round(float(r["total_impostos_calc"]), 2),
            int(r["is_primeira_linha_entrega"]),
            int(r["entrega_no_prazo"]),
            int(r["entrega_em_atraso"]),
        ])
    PAYLOAD_GER = _jdump({"E": emps, "A": anos, "T": tcs,
                           "N": nats, "R": trs, "D": rows_comp})

    # 5. PAYLOAD ENT (entregas pendentes e atrasos)
    print("[ 5 ] Payload ENT...")
    da_list, dv_list = [], []
    for _, row in df_pri.iterrows():
        prev = row["prev_entrega_cliente"]
        efet = row["data_efetiva_entrega"]
        try:
            if pd.isna(prev):
                da_list.append(0); dv_list.append(None); continue
            ref = efet if not pd.isna(efet) else hoje
            da_list.append(max(0, int((ref - prev).days)))
            dv_list.append(int((prev - hoje).days) if pd.isna(efet) else None)
        except Exception:
            da_list.append(0); dv_list.append(None)
    df_pri["_da"]   = da_list
    df_pri["_dv"]   = dv_list
    df_pri["nfs_ag"] = df_pri["id_entrega"].map(nfs_map)

    def rdict(row, c2=False):
        nf_str = sf(row.get("nfs_ag", ""))
        if nf_str == "—":
            nf_val = row["nf"]
            nf_str = str(int(nf_val)) if not pd.isna(nf_val) else "—"
        dv = row["_dv"]
        d = {
            "emp":  sf(row["empresa"]),
            "nf":   nf_str,
            "cli":  sf(row["cliente"]),
            "tr":   sf(row["transportadora_norm"]),
            "mun":  sf(row["municipio"]),
            "uf":   sf(row["uf"]),
            "reg":  sf(row["regiao"]),
            "col":  fmt_d(row["data_coleta"]),
            "prev": fmt_d(row["prev_entrega_cliente"]),
            "da":   int(row["_da"]),
            "dv":   int(dv) if (dv is not None and not (isinstance(dv, float) and math.isnan(dv))) else None,
            "obs":  sf(row["obs"]),
            "st":   sf(row["status_prazo"]),
            "ano":  sf(row["ano_ref"]),
        }
        if c2:
            d["ef"] = fmt_d(row["data_efetiva_entrega"])
        return d

    df_at = df_pri[df_pri["ano_ref"] == ANO_ATUAL].copy()
    df_pend = df_pri[df_pri["ano_ref"].isin([ANO_ATUAL, ANO_ANT])]   # pendência do ano anterior continua aparecendo
    q1   = df_pend[df_pend["data_efetiva_entrega"].isna()].sort_values("prev_entrega_cliente")
    q2   = df_pri[df_pri["entrega_em_atraso"] == 1].sort_values("data_efetiva_entrega", ascending=False)  # atrasos de todos os Anos Ref (filtro na tela)

    def agg(d):
        def g(col):
            return [
                {"k": str(r[col]), "total": int(r["total"]),
                 "prazo": int(r["prazo"]), "atraso": int(r["atraso"])}
                for _, r in d.groupby(col).agg(
                    total=("entrega_no_prazo", "count"),
                    prazo=("entrega_no_prazo", "sum"),
                    atraso=("entrega_em_atraso", "sum")
                ).reset_index().iterrows()
            ]
        mes_rows = []
        for _, r in (d.groupby(["ano", "mes"]).agg(
            total=("entrega_no_prazo", "count"),
            prazo=("entrega_no_prazo", "sum"),
            atraso=("entrega_em_atraso", "sum")
        ).reset_index().sort_values(["ano", "mes"]).iterrows()):
            mes_rows.append({
                "ano": int(r["ano"]), "mes": int(r["mes"]),
                "total": int(r["total"]), "prazo": int(r["prazo"]),
                "atraso": int(r["atraso"]),
            })
        return {
            "total":  int(d.shape[0]),
            "prazo":  int(d["entrega_no_prazo"].sum()),
            "atraso": int(d["entrega_em_atraso"].sum()),
            "reg": g("regiao"), "tc": g("tipo_cliente"),
            "tr":  g("transportadora_norm"), "mes": mes_rows,
        }

    # Helper: retorna None se o DataFrame estiver vazio (empresa sem dados no ano)
    def _safe(fn, d):
        return fn(d) if not d.empty else None

    G = {"TODAS": {"TODOS": agg(df_pri)}}
    for _e in ["IAB", "VERBUM"]:
        _d = df_pri[df_pri["empresa"] == _e]
        G[_e] = {"TODOS": _safe(agg, _d)}
        for _a in ANOS:
            G[_e][_a] = _safe(agg, _d[_d["ano_ref"] == _a])

    PAYLOAD_ENT = _jdump({
        "hoje": hoje.strftime("%Y-%m-%d"),
        "q1": [rdict(r) for _, r in q1.iterrows()],
        "q2": [rdict(r, c2=True) for _, r in q2.iterrows()],
        "G": G,
    })
    print(f"      Q1: {len(q1)} pendentes | Q2: {len(q2)} atrasos")

    anos_ref = sorted(df_pri["ano_ref"].dropna().unique().tolist())

    # 6. PAYLOAD VE (Visão Executiva)
    print("[ 6 ] Payload VE...")
    df_ve = df[df["is_primeira_linha_entrega"] == 1].copy()
    df_ve["regiao"] = df_ve["regiao"].fillna("").str.strip().str.upper()
    if "lead_time" not in df_ve.columns:
        df_ve["lead_time"] = (
            df_ve["data_efetiva_entrega"] - df_ve["data_coleta"]
        ).dt.days.clip(lower=0)

    def _kex(dp, dx):
        if len(dp) == 0:
            return None
        total  = len(dp)
        prazo  = int(dp["entrega_no_prazo"].sum())
        atraso = int(dp["entrega_em_atraso"].sum())
        ns     = round(prazo / total * 100, 1)
        lt_v   = dp["lead_time"].dropna() if "lead_time" in dp.columns else pd.Series(dtype=float)
        lt     = round(float(lt_v.mean()), 1) if len(lt_v) else 0.0
        frete  = float(dx["frete"].sum())
        fat_b  = float(dx[dx["natureza_operacao"] == "VENDA"]["vr_nf"].sum())
        dev    = float(dx[dx["natureza_operacao"] == "DEVOLUÇÃO"]["vr_nf"].sum())
        bon    = float(dx[dx["natureza_operacao"] == "BONIFICAÇÃO"]["vr_nf"].sum())
        fat_l  = fat_b - dev - bon
        peso   = float(dx["peso_kg"].sum()) if "peso_kg" in dx.columns else 0.0
        c_kg   = round(frete / peso, 4) if peso else 0.0
        # km_dedup: distância contada 1× por entrega física (já deduplicado no parquet via is_primeira_linha_entrega)
        km     = float(dp["distancia_km"].sum()) if "distancia_km" in dp.columns else 0.0
        c_km   = round(frete / km, 4) if km else 0.0
        return {
            "total": total, "prazo": prazo, "atraso": atraso,
            "ns": ns, "taxa_at": round(atraso / total * 100, 1),
            "lt": lt, "lt_med": lt,
            "fat_b": round(fat_b), "fat_l": round(fat_l),
            "dev": round(dev), "bon": round(bon),
            "frete": round(frete),
            "fsf": round(frete / fat_b * 100, 2) if fat_b else 0.0,  # FSF% = Frete total ÷ Fat.Bruto
            "pct_dev": round(dev / fat_b * 100, 1) if fat_b else 0.0,
            "c_ent": round(frete / total, 2) if total else 0.0,
            "peso": round(peso, 1), "c_kg": c_kg,
            "km": round(km), "c_km": c_km,
        }

    _VE = {}
    for _emp in ["TODAS", "IAB", "VERBUM"]:
        _VE[_emp] = {}
        _de  = df    if _emp == "TODAS" else df[df["empresa"] == _emp]
        _dpe = df_ve if _emp == "TODAS" else df_ve[df_ve["empresa"] == _emp]
        for _ano in ["TODOS"] + ANOS:
            _da  = _de  if _ano == "TODOS" else _de[_de["ano_ref"].astype(str) == _ano]
            _dpa = _dpe if _ano == "TODOS" else _dpe[_dpe["ano_ref"].astype(str) == _ano]
            if _dpa.empty:
                _VE[_emp][_ano] = None; continue
            _regs, _transp, _mes = [], [], []
            for _r, _g in _dpa.groupby("regiao"):
                if not _r or _r == "NAN":
                    continue
                _k = _kex(_g, _da[_da["regiao"] == _r])
                if _k:
                    _k["k"] = str(_r); _regs.append(_k)
            for _t, _g in _dpa.groupby("transportadora_norm"):
                _k = _kex(_g, _da[_da["transportadora_norm"] == _t])
                if _k:
                    _k["k"] = str(_t); _transp.append(_k)
            for (_a, _m), _g in _dpa.groupby(["ano", "mes"]):
                _k = _kex(_g, _da[(_da["ano"] == _a) & (_da["mes"] == _m)])
                if _k:
                    _k["ano"] = int(_a); _k["mes"] = int(_m); _mes.append(_k)
            _VE[_emp][_ano] = {
                "total":  _kex(_dpa, _da),
                "regiao": sorted(_regs,   key=lambda x: -x["total"]),
                "transp": sorted(_transp, key=lambda x: -x["total"]),
                "mes":    sorted(_mes,    key=lambda x: (x["ano"], x["mes"])),
            }

    PAYLOAD_VE  = _jdump(_VE)
    MESES_VE_JS = _jdump(["", "Jan", "Fev", "Mar", "Abr", "Mai", "Jun",
                           "Jul", "Ago", "Set", "Out", "Nov", "Dez"])

    # 7. PAYLOAD FIN (Financeiro) — SEM LIMITE DE CLIENTES
    print("[ 7 ] Payload FIN...")

    def _kfin(dx):
        fat_b  = float(dx[dx["natureza_operacao"] == "VENDA"]["vr_nf"].sum())
        dev    = float(dx[dx["natureza_operacao"] == "DEVOLUÇÃO"]["vr_nf"].sum())
        bon    = float(dx[dx["natureza_operacao"] == "BONIFICAÇÃO"]["vr_nf"].sum())
        fat_l  = fat_b - dev - bon
        frete  = float(dx["frete"].sum())
        emb    = float(dx["custo_embalagem"].sum())
        imp    = float(dx["total_impostos_calc"].sum())
        custo  = frete + emb
        margem = fat_l - custo - imp
        ents   = len(dx[dx["is_primeira_linha_entrega"] == 1])
        return {
            "fat_b":     round(fat_b),
            "dev":       round(dev),
            "bon":       round(bon),
            "fat_l":     round(fat_l),
            "frete":     round(frete),
            "emb":       round(emb),
            "imp":       round(imp),
            "custo":     round(custo),
            "margem_op": round(margem),
            "ents":      ents,
            "ticket_med": round(fat_l / ents) if ents else 0,
            "custo_med":  round(custo / ents) if ents else 0,
            "pct_dev":   round(dev   / fat_b * 100, 1) if fat_b else 0.0,
            "pct_bon":   round(bon   / fat_b * 100, 1) if fat_b else 0.0,
            "pct_frete": round(frete / fat_b * 100, 2) if fat_b else 0.0,  # FSF% = Frete total ÷ Fat.Bruto
            "pct_custo": round(custo / fat_l * 100, 2) if fat_l else 0.0,
            "pct_imp":   round(imp   / fat_l * 100, 2) if fat_l else 0.0,
            "pct_margem":round(margem/ fat_l * 100, 1) if fat_l else 0.0,
        }

    _FIN = {}
    for _emp in ["TODAS", "IAB", "VERBUM"]:
        _FIN[_emp] = {}
        _de = df if _emp == "TODAS" else df[df["empresa"] == _emp]
        for _ano in ["TODOS"] + ANOS:
            _da   = _de if _ano == "TODOS" else _de[_de["ano_ref"].astype(str) == _ano]
            if _da.empty:
                _FIN[_emp][_ano] = None; continue
            _regs, _trs, _mes, _clis = [], [], [], []
            for _r, _g in _da.groupby("regiao"):
                if not _r: continue
                _k = _kfin(_g); _k["k"] = str(_r); _regs.append(_k)
            for _t, _g in _da.groupby("transportadora_norm"):
                _k = _kfin(_g); _k["k"] = str(_t); _trs.append(_k)
            for (_a, _m), _g in _da.groupby(["ano", "mes"]):
                _k = _kfin(_g); _k["ano"] = int(_a); _k["mes"] = int(_m)
                _mes.append(_k)
            for _c, _g in _da.groupby("cliente"):
                _k = _kfin(_g); _k["k"] = str(_c)
                _r1 = _g.iloc[0] if len(_g) > 0 else None
                if _r1 is not None:
                    _k["mun"] = str(_r1.get("municipio", "")) if "municipio" in _g.columns else ""
                    _k["uf"]  = str(_r1.get("uf", ""))        if "uf"        in _g.columns else ""
                    _k["tc"]  = str(_r1.get("tipo_cliente", "")) if "tipo_cliente" in _g.columns else ""
                _clis.append(_k)
            # SEM LIMITE: todos os clientes
            _FIN[_emp][_ano] = {
                "total":    _kfin(_da),
                "regiao":   sorted(_regs, key=lambda x: -x["fat_l"]),
                "transp":   sorted(_trs,  key=lambda x: -x["frete"]),
                "mes":      sorted(_mes,  key=lambda x: (x["ano"], x["mes"])),
                "clientes": sorted(_clis, key=lambda x: -x["fat_l"]),
            }

    PAYLOAD_FIN = _jdump(_FIN)

    # 8. PAYLOAD TR (Transportadoras)
    print("[ 8 ] Payload TR...")
    df_tr = df[df["is_primeira_linha_entrega"] == 1].copy()
    df_tr["regiao"] = df_tr["regiao"].fillna("").str.strip().str.upper()
    if "lead_time" not in df_tr.columns:
        df_tr["lead_time"] = (
            df_tr["data_efetiva_entrega"] - df_tr["data_coleta"]
        ).dt.days.clip(lower=0)

    _TR = {}
    for _emp in ["TODAS", "IAB", "VERBUM"]:
        _TR[_emp] = {}
        _de  = df    if _emp == "TODAS" else df[df["empresa"] == _emp]
        _dpe = df_tr if _emp == "TODAS" else df_tr[df_tr["empresa"] == _emp]
        for _ano in ["TODOS"] + ANOS:
            _da  = _de  if _ano == "TODOS" else _de[_de["ano_ref"].astype(str) == _ano]
            _dpa = _dpe if _ano == "TODOS" else _dpe[_dpe["ano_ref"].astype(str) == _ano]
            if _dpa.empty:
                _TR[_emp][_ano] = None; continue
            _trs_l, _ufs, _mes_l, _regs_l = [], [], [], []
            for _t, _g in _dpa.groupby("transportadora_norm"):
                _k = _kex(_g, _da[_da["transportadora_norm"] == _t])
                if _k: _k["k"] = str(_t); _trs_l.append(_k)
            for _u, _g in _dpa.groupby("uf"):
                _dx_u = _da[_da["uf"] == _u]
                _k = _kex(_g, _dx_u)
                if _k:
                    _k["k"] = str(_u)
                    # Tipos de cliente e naturezas disponíveis
                    if "tipo_cliente" in _dx_u.columns:
                        _k["tcs"] = sorted([str(x) for x in _dx_u["tipo_cliente"].dropna().unique()])
                    else:
                        _k["tcs"] = []
                    _ufs.append(_k)
            for (_a, _m), _g in _dpa.groupby(["ano", "mes"]):
                _k = _kex(_g, _da[(_da["ano"] == _a) & (_da["mes"] == _m)])
                if _k: _k["ano"] = int(_a); _k["mes"] = int(_m); _mes_l.append(_k)
            _dpa_r = _dpa.copy()
            _dpa_r["regiao"] = _dpa_r["regiao"].fillna("").str.strip().str.upper()
            for _r, _g in _dpa_r.groupby("regiao"):
                if not _r or _r == "NAN": continue
                _k = _kex(_g, _da[_da["regiao"] == _r])
                if _k: _k["k"] = str(_r); _regs_l.append(_k)
            # Subtotais UF por natureza de operação
            _uf_por_nat = {}
            if "natureza_operacao" in _dpa.columns:
                for _nat, _gnat in _dpa.groupby("natureza_operacao"):
                    _da_nat = _da[_da["natureza_operacao"] == _nat] if "natureza_operacao" in _da.columns else _da
                    _ufs_nat = []
                    for _u, _gu in _gnat.groupby("uf"):
                        _kk = _kex(_gu, _da_nat[_da_nat["uf"] == _u])
                        if _kk: _kk["k"] = str(_u); _ufs_nat.append(_kk)
                    if _ufs_nat:
                        _uf_por_nat[str(_nat)] = sorted(_ufs_nat, key=lambda x: -x["total"])

            _TR[_emp][_ano] = {
                "total":      _kex(_dpa, _da),
                "transp":     sorted(_trs_l, key=lambda x: -x["total"]),
                "uf":         sorted(_ufs,   key=lambda x: -x["total"]),
                "uf_por_nat": _uf_por_nat,
                "mes":        sorted(_mes_l, key=lambda x: (x["ano"], x["mes"])),
                "regiao":     sorted(_regs_l,key=lambda x: -x["total"]),
            }

    PAYLOAD_TR = _jdump(_TR)

    # 8b. PAYLOAD T2 — nova estrutura do Transporte (Visão Geral, Regiões, Transportadoras)
    #     Definições:
    #       Faturamento Total (transporte) = soma do valor de TODAS as NFs transportadas
    #       Vendas = NFs de VENDA · Fat. Líquido = Vendas − Bonificações − Devoluções
    #       Resultado = Vendas − Bonif. − Devol. − Impostos − Frete − Embalagem
    print("[ 8b ] Payload T2 (Visão Geral / Regiões / Transportadoras)...")
    _nat_up = df["natureza_operacao"].fillna("").astype(str).str.upper().str.strip()
    df["_nat"] = _nat_up
    df["regiao"] = df["regiao"].fillna("").astype(str).str.strip().str.upper()
    df_p2 = df[df["is_primeira_linha_entrega"] == 1].copy()
    df_p2["_lt"] = (df_p2["data_efetiva_entrega"] - df_p2["data_coleta"]).dt.days.clip(lower=0)
    df_p2["_atr_d"] = (df_p2["data_efetiva_entrega"] - df_p2["prev_entrega_cliente"]).dt.days
    # mês do ciclo do Ano Ref: Out=1 ... Set=12
    df["_mc"] = ((df["data_coleta"].dt.month - 10) % 12 + 1).astype("Int64")
    df_p2["_mc"] = ((df_p2["data_coleta"].dt.month - 10) % 12 + 1).astype("Int64")

    def _r(v, n=0):
        try:
            v = float(v)
            return None if (math.isnan(v) or math.isinf(v)) else round(v, n)
        except Exception:
            return None

    def _k2(dp, dx, leve=False):
        ent = len(dp)
        if ent == 0 and len(dx) == 0:
            return None
        prazo = int(dp["entrega_no_prazo"].sum()); atraso = int(dp["entrega_em_atraso"].sum())
        conc = prazo + atraso
        venda = float(dx.loc[dx["_nat"] == "VENDA", "vr_nf"].sum())
        bon   = float(dx.loc[dx["_nat"] == "BONIFICAÇÃO", "vr_nf"].sum())
        dev   = float(dx.loc[dx["_nat"] == "DEVOLUÇÃO", "vr_nf"].sum())
        fat_t = float(dx["vr_nf"].sum())
        frete = float(dx["frete"].sum())
        emb   = float(dx["custo_embalagem"].sum())
        imp   = float(dx["total_impostos_calc"].sum())
        fat_l = venda - bon - dev
        res   = fat_l - imp - frete - emb
        lt    = dp["_lt"].dropna()
        km    = float(dp["distancia_km"].sum()) if "distancia_km" in dp.columns else 0.0
        k = {
            "ent": ent, "prazo": prazo, "atraso": atraso,
            "ns": _r(prazo / conc * 100, 1) if conc else None,
            "lt": _r(lt.mean(), 1) if len(lt) else None,
            "fat_t": _r(fat_t), "venda": _r(venda), "bon": _r(bon), "dev": _r(dev), "fat_l": _r(fat_l),
            "frete": _r(frete), "emb": _r(emb), "imp": _r(imp), "res": _r(res),
            "fsf_t": _r(frete / fat_t * 100, 2) if fat_t else None,     # Frete ÷ Faturamento Total
            "fsf":   _r(frete / fat_t * 100, 2) if fat_t else None,     # FSF% = Frete ÷ Faturamento total (todas as NFs transportadas) — 04/11/2026
            "pct_res": _r(res / venda * 100, 1) if venda else None,
            "c_ent": _r(frete / ent, 2) if ent else None,
            "km_med": _r(km / ent, 0) if ent and km else None,     # distância média por entrega (km)
        }
        if leve:
            return k
        nfs  = int(dx["nf"].nunique())
        vol  = float(dx["volumes"].sum())
        peso = float(dx["peso_kg"].sum())
        atr  = dp.loc[dp["entrega_em_atraso"] == 1, "_atr_d"].dropna()
        k.update({
            "nfs": nfs, "vol": _r(vol), "peso": _r(peso), "km": _r(km),
            "c_nf":  _r(frete / nfs, 2) if nfs else None,
            "c_vol": _r(frete / vol, 2) if vol else None,
            "c_kg":  _r(frete / peso, 2) if peso else None,
            "c_km":  _r(frete / km, 2) if km else None,
            "atr_med": _r(atr.mean(), 1) if len(atr) else None,
            "pct_dev": _r(dev / venda * 100, 1) if venda else None,
            "pct_bon": _r(bon / venda * 100, 1) if venda else None,
        })
        return k

    _FAIXAS = [(0, 300, "até 300 km"), (300, 800, "300–800 km"), (800, 1500, "800–1.500 km"), (1500, 1e9, "acima de 1.500 km")]

    T2 = {"anos": ANOS, "ano_atual": ANO_ATUAL, "hoje": hoje.strftime("%d/%m/%Y"),
          "vg": {}, "vg_mes": {}, "reg": {}, "tr": {}}
    for _emp in ["TODAS", "IAB", "VERBUM"]:
        _dx_e = df    if _emp == "TODAS" else df[df["empresa"] == _emp]
        _dp_e = df_p2 if _emp == "TODAS" else df_p2[df_p2["empresa"] == _emp]
        T2["vg"][_emp] = {}; T2["vg_mes"][_emp] = {}; T2["reg"][_emp] = {}; T2["tr"][_emp] = {}
        for _ano in ANOS + ["TODOS"]:
            _dx = _dx_e if _ano == "TODOS" else _dx_e[_dx_e["ano_ref"].astype(str) == _ano]
            _dp = _dp_e if _ano == "TODOS" else _dp_e[_dp_e["ano_ref"].astype(str) == _ano]
            if _dx.empty:
                T2["vg"][_emp][_ano] = None; T2["reg"][_emp][_ano] = None; T2["tr"][_emp][_ano] = None
                continue
            T2["vg"][_emp][_ano] = _k2(_dp, _dx)
            # Evolução por mês do ciclo (Out..Set): valores do mês (o acumulado é feito na tela)
            if _ano != "TODOS":
                _mes = []
                for _m in range(1, 13):
                    _gx = _dx[_dx["_mc"] == _m]; _gp = _dp[_dp["_mc"] == _m]
                    _mes.append(_k2(_gp, _gx, leve=True) if len(_gx) else None)
                T2["vg_mes"][_emp][_ano] = _mes
            # Regiões: macro (região) → UF → município
            _macro, _ufs, _muns = [], [], []
            for _rg, _gx in _dx.groupby("regiao"):
                if not _rg or _rg == "NAN": continue
                _k = _k2(_dp[_dp["regiao"] == _rg], _gx, leve=True); _k["k"] = _rg; _macro.append(_k)
            for (_rg, _uf), _gx in _dx.groupby(["regiao", "uf"]):
                if not _uf or str(_uf) == "nan": continue
                _k = _k2(_dp[(_dp["regiao"] == _rg) & (_dp["uf"] == _uf)], _gx, leve=True)
                _k["k"] = str(_uf); _k["reg"] = _rg; _ufs.append(_k)
            for (_uf, _mn), _gx in _dx.groupby(["uf", "municipio"]):
                if not _mn or str(_mn) == "nan": continue
                _k = _k2(_dp[(_dp["uf"] == _uf) & (_dp["municipio"] == _mn)], _gx, leve=True)
                _k["k"] = str(_mn); _k["uf"] = str(_uf); _muns.append(_k)
            T2["reg"][_emp][_ano] = {
                "macro": sorted(_macro, key=lambda x: -(x["ent"] or 0)),
                "uf":    sorted(_ufs,   key=lambda x: -(x["ent"] or 0)),
                "mun":   sorted(_muns,  key=lambda x: -(x["ent"] or 0)),
            }
            # Transportadoras (foco no transporte: todas as NFs transportadas)
            _trs = []
            for _t, _gx in _dx.groupby("transportadora_norm"):
                _k = _k2(_dp[_dp["transportadora_norm"] == _t], _gx); _k["k"] = str(_t); _trs.append(_k)
            _fx = []
            _kmcol = _dp["distancia_km"] if "distancia_km" in _dp.columns else pd.Series(0.0, index=_dp.index)
            for _a, _b, _nm in _FAIXAS:
                _sel = _dp[(_kmcol > _a) & (_kmcol <= _b)] if _a > 0 else _dp[(_kmcol > 0) & (_kmcol <= _b)]
                if len(_sel):
                    _k = _k2(_sel, _dx[_dx["id_entrega"].isin(_sel["id_entrega"])], leve=True); _k["k"] = _nm; _fx.append(_k)
            _semkm = _dp[_kmcol <= 0]
            if len(_semkm):
                _k = _k2(_semkm, _dx[_dx["id_entrega"].isin(_semkm["id_entrega"])], leve=True); _k["k"] = "sem km cadastrado"; _fx.append(_k)
            T2["tr"][_emp][_ano] = {
                "total":  _k2(_dp, _dx),
                "transp": sorted(_trs, key=lambda x: -(x["ent"] or 0)),
                "faixas": _fx,
            }

    PAYLOAD_T2 = _jdump(T2)
    print(f"      T2: {len(PAYLOAD_T2)//1024} KB")

    # 8c. FRETE POR ITEM (05/11/2026) — frete de cada NF do Quadro dividido entre os itens que saíram nela
    #     (Movimentação de Estoque, ligada pelo número da NF + empresa). Período = o da Movimentação.
    print("[ 8c ] Payload FI (Frete por Item)...")
    PAYLOAD_FI = "null"
    try:
        import shutil as _sh, tempfile as _tf
        _pasta_dash = os.path.dirname(os.path.dirname(BASE_DIR))
        _arq_mov = os.path.join(_pasta_dash, "Arquivos de Claude Relatórios - Relatórios Logística", "Movimentação de Estoque.xlsx")
        if not os.path.isfile(_arq_mov):
            raise FileNotFoundError(_arq_mov)
        _tmp = os.path.join(_tf.gettempdir(), "mov_frete_item.xlsx")
        _sh.copyfile(_arq_mov, _tmp)
        _mv = pd.read_excel(_tmp, usecols=["CODIGO_PRODUTO", "CUSTO_UNITARIO", "DATA_MOVIMENTO", "DESCRICAO_PRODUTO",
                                             "EMPRESA_ESTOQUE", "NUMERO_NF", "QUANTIDADE", "TIPO_MOVIMENTO"])
        _mv["cod"] = pd.to_numeric(_mv["CODIGO_PRODUTO"], errors="coerce")
        _mv["cu"] = pd.to_numeric(_mv["CUSTO_UNITARIO"], errors="coerce")
        _mv["dt"] = pd.to_datetime(_mv["DATA_MOVIMENTO"], errors="coerce")
        _ini_mov = _mv["dt"].min()
        _ult_cu = _mv[_mv["cu"] > 0].sort_values("dt").groupby("cod")["cu"].last()
        _s = _mv[_mv["TIPO_MOVIMENTO"].astype(str).str.upper().str.startswith("SA")].copy()
        _s["emp"] = np.where(_s["EMPRESA_ESTOQUE"].astype(str).str.upper().str.contains("VERBUM"), "VERBUM", "IAB")
        _s["nfk"] = pd.to_numeric(_s["NUMERO_NF"], errors="coerce")
        _s["qtd"] = pd.to_numeric(_s["QUANTIDADE"], errors="coerce").fillna(0)
        _s["cu"] = _s["cu"].where(_s["cu"] > 0, _s["cod"].map(_ult_cu)).fillna(0)
        _s["desc"] = _s["DESCRICAO_PRODUTO"].astype(str).str.split("|").str[0].str.strip()
        _s = _s[(_s["qtd"] > 0) & _s["nfk"].notna() & _s["cod"].notna()]
        _lin = _s.groupby(["emp", "nfk", "cod"]).agg(qtd=("qtd", "sum"), cu=("cu", "max"), desc=("desc", "first")).reset_index()
        # NFs do Quadro no período da Movimentação
        _q = df.copy()
        _q["nfk"] = pd.to_numeric(_q["nf"] if "nf" in _q.columns else _q["NF"], errors="coerce")
        _q["emp"] = _q["empresa"].astype(str).str.upper().str.strip()
        _q = _q[(_q["data_coleta"] >= _ini_mov) & _q["nfk"].fillna(0).gt(0)]
        _frete_periodo = float(df.loc[df["data_coleta"] >= _ini_mov, "frete"].sum())
        _kmc = "distancia_km" if "distancia_km" in _q.columns else None
        _nf = _q.groupby(["emp", "nfk"]).agg(dt=("data_coleta", "min"), ano=("ano_ref", "first"), tipo=("tipo_cliente", "first"),
                                             reg=("regiao", "first"), uf=("uf", "first"), nat=("_nat", "first"),
                                             km=(_kmc, "max") if _kmc else ("frete", lambda x: 0),
                                             frete=("frete", "sum"), kg=("peso_kg", "sum"), vol=("volumes", "sum"),
                                             vr=("vr_nf", "sum")).reset_index()
        _lin["val"] = _lin["qtd"] * _lin["cu"]
        _ag = _lin.groupby(["emp", "nfk"]).agg(u=("qtd", "sum"), c=("val", "sum")).reset_index()
        _nf = _nf.merge(_ag, on=["emp", "nfk"])
        _nf = _nf[_nf["u"] > 0].reset_index(drop=True)
        _nf["i"] = _nf.index
        _L = _lin.merge(_nf[["emp", "nfk", "i"]], on=["emp", "nfk"])
        _cods = sorted(_L["cod"].unique()); _ci = {c: k for k, c in enumerate(_cods)}
        _desc = _L.drop_duplicates("cod").set_index("cod")["desc"]
        def _ano_txt(v):
            try:
                return str(int(float(v)))
            except Exception:
                return ""
        _txt = lambda v, pad: pad if (v is None or str(v).strip().upper() in ("", "NAN", "NONE")) else str(v).strip().upper()
        FI = {
            "nf": [[r.emp[0], r.dt.strftime("%Y-%m-%d"), _ano_txt(r.ano), _txt(r.tipo, "NÃO INFORMADO"), _txt(r.reg, "SEM REGIÃO"),
                    str(r.uf), int(round(float(r.km or 0))), str(r.nat), round(float(r.frete), 2), round(float(r.kg or 0), 1),
                    int(r.vol or 0), round(float(r.vr or 0), 2), int(r.u), round(float(r.c), 2)] for r in _nf.itertuples()],
            "ln": [[int(i), _ci[c], float(q), round(float(cu), 4)] for i, c, q, cu in zip(_L["i"], _L["cod"], _L["qtd"], _L["cu"])],
            "it": [[int(c), str(_desc[c]).title()[:90]] for c in _cods],
            "periodo": [_nf["dt"].min().strftime("%d/%m/%Y"), _nf["dt"].max().strftime("%d/%m/%Y")] if len(_nf) else ["", ""],
            "cobertura": {"frete_periodo": round(_frete_periodo, 2), "frete_base": round(float(_nf["frete"].sum()), 2)},
        }
        PAYLOAD_FI = _jdump(FI)
        print(f"      FI: {len(_nf)} NFs com itens | {len(FI['ln'])} linhas | "
              f"{FI['cobertura']['frete_base'] / max(_frete_periodo, 1) * 100:.0f}% do frete do período | {len(PAYLOAD_FI)//1024} KB")
    except Exception as _e:
        print(f"      AVISO: Frete por Item não gerado ({type(_e).__name__}: {_e})")

    # 9-EST. ESTOQUE — Análise de Estoque + Estimativa de Venda (pasta dashboard_logistico\estoque)
    #   Saldo sempre calculado pela movimentação (implantação + entradas − saídas), pelas regras do gerar_analise.py.
    print("[ 9-EST ] Estoque: Análise de Estoque e Estimativa de Venda...")
    import subprocess, re as _re2
    PASTA_EST = os.path.join(os.path.dirname(BASE_DIR), "estoque")   # dashboard_logistico\\estoque
    # (11/11/2026) Envios para PESSOA FÍSICA com 1 ou 2 volumes (saquinho de e-commerce) por empresa e Ano Ref,
    #   usados só no quadro de insumos da Estimativa. Devoluções ficam fora. Envio = entrega (id_entrega); volumes somados das NFs da entrega.
    try:
        _p = df.copy()
        _p = _p[_p["tipo_cliente"].astype(str).str.upper().str.contains("PESSOA F", na=False)]
        _p = _p[~_p["_nat"].astype(str).str.upper().str.contains("DEVOL", na=False)]
        _p["emp"] = _p["empresa"].astype(str).str.upper().str.strip()
        _p["k"] = _p["id_entrega"].astype(str) if "id_entrega" in _p.columns else ("L" + _p.index.astype(str))
        _p["vol"] = pd.to_numeric(_p["volumes"], errors="coerce").fillna(0)
        _e = _p.groupby(["emp", "k"]).agg(ano=("ano_ref", "first"), vol=("vol", "sum")).reset_index()
        _e = _e[(_e["vol"] >= 1) & (_e["vol"] <= 2)]
        _pf = {}
        for (_em, _an), _g in _e.groupby(["emp", "ano"]):
            try: _an = str(int(float(_an)))
            except Exception: continue
            _pf.setdefault("VERBUM" if "VERBUM" in _em else "IAB", {})[_an] = {"envios": int(len(_g)), "volumes": int(_g["vol"].sum())}
        with open(os.path.join(PASTA_EST, "ecommerce_pf.json"), "w", encoding="utf-8") as _f:
            json.dump({"gerado": datetime.now().strftime("%d/%m/%Y %H:%M"), "por_emp": _pf}, _f, ensure_ascii=False)
        print("      E-commerce PF (até 2 volumes): " + " | ".join(f"{k}: " + ", ".join(f"{a} {v['envios']} envios/{v['volumes']} vol." for a, v in sorted(d.items())) for k, d in _pf.items()))
    except Exception as _e2:
        print(f"      AVISO: envios PF até 2 volumes não calculados ({type(_e2).__name__}: {_e2})")
    def _rodar(script, nome):
        caminho = os.path.join(PASTA_EST, script)
        if not os.path.isfile(caminho):
            print(f"      AVISO: {script} não encontrado em {PASTA_EST}")
            return False
        print(f"      Gerando {nome}...")
        try:
            r = subprocess.run([sys.executable, caminho, "--sem-abrir", "--sem-pausa"], cwd=PASTA_EST, env=dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1"),
                               capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=1800)
        except Exception as e:
            print(f"      AVISO: falha ao gerar {nome}: {e}")
            return False
        saida = (r.stdout or "") + (r.stderr or "")
        for ln in saida.strip().splitlines()[-4:]:
            print("        " + ln)
        if r.returncode != 0 or _re2.search(r"^\s*ERRO\b", saida, _re2.M):
            print(f"      AVISO: {nome} terminou com erro — a aba vai mostrar a última versão gerada (se houver).")
            return False
        return True
    _rodar("gerar_analise.py", "Análise de Estoque")
    _rodar("gerar_estimativa.py", "Estimativa de Venda")

    def _ler(nome):
        p = os.path.join(PASTA_EST, nome)
        return open(p, encoding="utf-8").read() if os.path.isfile(p) else ""
    try:
        PAYLOAD_EST2 = _ler("estoque_resumo.json") or "null"
        json.loads(PAYLOAD_EST2)
    except Exception:
        PAYLOAD_EST2 = "null"
    # CSS aplicado dentro das abas embutidas: fonte Poppins e cores do dashboard
    _tmpl_txt = open(os.path.join(BASE_DIR, "dashboard_template.html"), encoding="utf-8").read()
    _fontes = "\n".join(_re2.findall(r'@font-face\{[^}]*\}', _tmpl_txt)[:4])
    _css_ana = ("<style>" + _fontes + ":root{--serifa:'Poppins',Arial,sans-serif!important;--sans:'Poppins',Arial,sans-serif!important;"
                "--marinho:#01337C!important;--marinho-2:#0b4aa3!important;--vinho:#FFB522!important;--fundo:#f5f5f7!important;"
                "--linha:#e4e4ea!important;--faixa:#eef2fa!important}body{font-size:.95rem}.topo h1,h2{font-weight:600!important}"
                # menu da própria Análise (e os programas) fica escondido: a navegação é pelo menu do dashboard (06/11/2026)
                "aside.menu,.btn-menu,.fundo-menu{display:none!important}main,#rodape{margin-left:0!important}</style>")
    _css_est = ("<style>.sidebar{display:none!important}.app{grid-template-columns:1fr!important}"
                ".topbar{top:0}</style>")
    def _embutir(html, css):
        if not html:
            return '""'
        html = html.replace("</head>", css + "</head>", 1)
        return json.dumps(html, ensure_ascii=False).replace("</", "<\\/")
    HTML_ANALISE    = _embutir(_ler("Análise de Estoque.html"), _css_ana)
    HTML_ESTIMATIVA = _embutir(_ler("Estimativa de Vendas.html"), _css_est)
    print(f"      Análise: {len(HTML_ANALISE)//1024} KB | Estimativa: {len(HTML_ESTIMATIVA)//1024} KB | resumo: {len(PAYLOAD_EST2)//1024} KB")
    PAYLOAD_EST = "{}"   # abas antigas de estoque (saldo pela coluna do ERP) foram removidas


    # 10. LER TEMPLATE
    print("[ 9 ] Lendo template...")
    tmpl_path = os.path.join(BASE_DIR, "dashboard_template.html")
    if not os.path.exists(tmpl_path):
        print("ERRO: dashboard_template.html não encontrado na pasta etl/")
        sys.exit(1)
    with open(tmpl_path, encoding="utf-8") as f:
        html = f.read()

    # 11. SUBSTITUIR PLACEHOLDERS
    print("[ 10 ] Injetando dados no template...")
    ano_btns = "".join(
        f'<button class="ano-btn" id="ab{a}" onclick="fAno(\'{a}\')">{a}</button>'
        for a in anos_ref
    )

    substitucoes = {
        "___LI___":           LI,
        "___LV___":           LV,
        "___CI___":           CI,
        "___CV___":           CV,
        "___BG___":           BG,
        "___PAYLOAD_GER___":  PAYLOAD_GER,
        "___PAYLOAD_ENT___":  PAYLOAD_ENT,
        "___PAYLOAD_VE___":   PAYLOAD_VE,
        "___MESES_VE___":     MESES_VE_JS,
        "___PAYLOAD_FIN___":  PAYLOAD_FIN,
        "___PAYLOAD_TR___":   PAYLOAD_TR,
        "___ANO_BTNS___":     ano_btns,
        "___ANOS_REF___":     _jdump(ANOS),
        "___ANO_ATUAL___":    ANO_ATUAL,
        "___ANO_ANT___":      ANO_ANT,
        "___ANO_BTNS_VE___":  "".join(f'<button class="ano-btn" id="ve-ab{a}" onclick="veAno(\'{a}\')">{a}</button>' for a in ANOS),
        "___ANO_BTNS_FIN___": "".join(f'<button class="ano-btn" id="fin-ab{a}" onclick="finAno(\'{a}\')">{a}</button>' for a in ANOS),
        "___ANO_BTNS_TR___":  "".join(f'<button class="ano-btn" id="tr-ab{a}" onclick="trAno(\'{a}\')">{a}</button>' for a in ANOS),
        "___GERADO_EM___":    datetime.now().strftime("%d/%m/%Y %H:%M"),
        "___PAYLOAD_EST___":  PAYLOAD_EST,
        "___PAYLOAD_T2___":   PAYLOAD_T2,
        "___PAYLOAD_FI___":   PAYLOAD_FI,
        "___PAYLOAD_EST2___": PAYLOAD_EST2,
    }
    for ph, val in substitucoes.items():
        html = html.replace(ph, val)

    # Zerar qualquer placeholder residual
    import re as _re
    html = _re.sub(r'___[A-Z_]+___', 'null', html)
    # Abas de estoque embutidas (colocadas depois da limpeza de marcadores para não serem alteradas)
    html = html.replace('"/*HTML_ANALISE*/"', HTML_ANALISE, 1).replace('"/*HTML_ESTIMATIVA*/"', HTML_ESTIMATIVA, 1)

    # 12. SALVAR
    print("[ 11 ] Salvando...")
    os.makedirs(os.path.dirname(DASH_OUT), exist_ok=True)
    with open(DASH_OUT, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"       → {DASH_OUT}")
    print()
    print("  ✅  DASHBOARD GERADO COM SUCESSO!")
    print("=" * 60)


if __name__ == "__main__":
    gerar()
