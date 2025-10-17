import streamlit as st
import pandas as pd
import json
from pathlib import Path
import unicodedata, re

# ===================== CONFIG =====================
st.set_page_config(page_title="Painel de Bônus - VELOX (T3)", layout="wide")
st.title("🚀 Painel de Bônus Trimestral - VELOX")

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"

# ===================== HELPERS DE TEXTO =====================
def norm_txt(s: str) -> str:
    """UPPER + remove acentos + colapsa espaços internos."""
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ""
    s = str(s).strip().upper()
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = re.sub(r"\s+", " ", s)
    return s

def is_org_loja(item: str) -> bool:
    """Detecta 'Organização da Loja' com ou sem 5s/5S e variações."""
    k = norm_txt(item)
    return "ORGANIZACAO DA LOJA" in k

def is_lider_org(item: str) -> bool:
    """Detecta 'Liderança & Organização' (variações com & ou 'e')."""
    k = norm_txt(item)
    return ("LIDERANCA" in k) and ("ORGANIZACAO" in k)

def texto_obs(valor):
    if pd.isna(valor):
        return ""
    s = str(valor).strip()
    return "" if s.lower() in ["nan", "none", ""] else s

def int_safe(x):
    try:
        return int(float(x))
    except Exception:
        return 0

# ===================== SUPERVISORES (produção 15%) =====================
# Aryson -> SÃO LUÍS ; Lucas -> IMPERATRIZ
_SUPERVISORES_CIDADES_RAW = {
    "ARYSON PAULINELLE GUTERES COSTA": {"SÃO LUÍS": 1.0},
    "LUCAS SAMPAIO NEVES": {"IMPERATRIZ": 1.0}
}
SUPERVISORES_CIDADES = {
    norm_txt(nome): {norm_txt(cidade): peso for cidade, peso in cidades.items()}
    for nome, cidades in _SUPERVISORES_CIDADES_RAW.items()
}

# ===================== LOAD =====================
def load_json(path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)

try:
    PESOS = load_json(DATA_DIR / "pesos_velox.json")
    INDICADORES = load_json(DATA_DIR / "empresa_indicadores_velox.json")
except Exception as e:
    st.error(f"Erro ao carregar JSONs: {e}")
    st.stop()

MESES = ["TRIMESTRE", "JULHO", "AGOSTO", "SETEMBRO"]
filtro_mes = st.radio("📅 Selecione o mês:", MESES, horizontal=True)

def ler_planilha(mes: str) -> pd.DataFrame:
    padrao = DATA_DIR / "RESUMO PARA PAINEL - VELOX.xlsx"
    if padrao.exists():
        return pd.read_excel(padrao, sheet_name=mes)
    candidatos = list(DATA_DIR.glob("RESUMO PARA PAINEL - VELOX*.xls*"))
    if not candidatos:
        raise FileNotFoundError("Planilha não encontrada em data/ (RESUMO PARA PAINEL - VELOX.xlsx)")
    caminho = sorted(candidatos)[0]
    return pd.read_excel(caminho, sheet_name=mes)

# ===================== REGRAS =====================
LIMITE_TOTAL = 7
LIMITE_GRAVES = 5

def pct_qualidade_vistoriador(erros_total, erros_graves):
    et = 0 if pd.isna(erros_total) else float(erros_total)
    eg = 0 if pd.isna(erros_graves) else float(erros_graves)
    total_ok = et <= LIMITE_TOTAL
    graves_ok = eg <= LIMITE_GRAVES
    if total_ok and graves_ok:
        return 1.0
    if (not total_ok and graves_ok) or (total_ok and not graves_ok):
        return 0.5
    return 0.0

def elegivel(valor_meta, obs):
    obs_u = norm_txt(obs)
    if pd.isna(valor_meta) or float(valor_meta) == 0:
        return False, "Sem elegibilidade no mês"
    if "LICEN" in obs_u:
        return False, "Licença no mês"
    return True, ""

# ===================== CÁLCULO MENSAL =====================
def calcula_mes(df_mes, nome_mes):
    ind_mes_raw = INDICADORES[nome_mes]
    # flags normalizadas e produção por cidade normalizada
    ind_flags = {norm_txt(k): v for k, v in ind_mes_raw.items() if k != "producao_por_cidade"}
    prod_cid_norm = {norm_txt(k): v for k, v in ind_mes_raw["producao_por_cidade"].items()}

    def flag(chave: str, default=True):
        return ind_flags.get(norm_txt(chave), default)

    df = df_mes.copy()
    df["_FUNCAO_UP"] = df["FUNÇÃO"].apply(norm_txt)
    df["_CIDADE_UP"] = df["CIDADE"].apply(norm_txt)
    df["_NOME_UP"]   = df["NOME"].apply(norm_txt)

    def calcula_recebido(row):
        func = norm_txt(row["FUNÇÃO"])
        cidade = norm_txt(row["CIDADE"])
        nome  = norm_txt(row.get("NOME", ""))
        obs = row.get("OBSERVAÇÃO", "")
        valor_meta = row.get("VALOR MENSAL META", 0)

        ok, motivo = elegivel(valor_meta, obs)
        perdeu_itens = []

        if not ok:
            return pd.Series({
                "MES": nome_mes, "META": 0.0, "RECEBIDO": 0.0, "PERDA": 0.0, "%": 0.0,
                "_badge": motivo, "_obs": texto_obs(obs), "perdeu_itens": perdeu_itens
            })

        metainfo = PESOS.get(row["FUNÇÃO"], {})  # usa chave original para pegar total/metas
        total_func = float(metainfo.get("total", valor_meta if pd.notna(valor_meta) else 0))
        itens = metainfo.get("metas", {})

        recebido, perdas = 0.0, 0.0

        for item, peso in itens.items():
            parcela = total_func * float(peso)
            item_norm = norm_txt(item)

            # --- PRODUÇÃO ---
            if item_norm.startswith(norm_txt("Produção")):
                if func == norm_txt("SUPERVISOR") and nome in SUPERVISORES_CIDADES:
                    cidades_resp = SUPERVISORES_CIDADES[nome]  # {'SAO LUIS':1.0} ou {'IMPERATRIZ':1.0}
                    perda_total, perdas_cids = 0.0, []
                    for cid_norm, _w in cidades_resp.items():
                        bateu = prod_cid_norm.get(cid_norm, True)
                        if not bateu:
                            perda_total += parcela
                            perdas_cids.append(cid_norm.title())
                    recebido += parcela - perda_total
                    perdas += perda_total
                    if perdas_cids:
                        perdeu_itens.append("Produção – " + ", ".join(perdas_cids))
                else:
                    bateu_prod = prod_cid_norm.get(cidade, True)
                    if bateu_prod:
                        recebido += parcela
                    else:
                        perdas += parcela
                        perdeu_itens.append("Produção – " + (row["CIDADE"].title() if row["CIDADE"] else "Cidade não informada"))
                continue

            # --- QUALIDADE ---
            if item_norm == norm_txt("Qualidade"):
                if func == norm_txt("VISTORIADOR"):
                    et = int_safe(row.get("ERROS TOTAL", 0))
                    eg = int_safe(row.get("ERROS GG", 0))
                    frac = pct_qualidade_vistoriador(et, eg)
                    if frac == 1.0:
                        recebido += parcela
                        perdeu_itens.append(f"Qualidade (100%) — erros: {et} | graves: {eg}")
                    elif frac == 0.5:
                        recebido += parcela * 0.5
                        perdas += parcela * 0.5
                        perdeu_itens.append(f"Qualidade (50%) — erros: {et} | graves: {eg}")
                    else:
                        perdas += parcela
                        perdeu_itens.append(f"Qualidade (0%) — erros: {et} | graves: {eg}")
                else:
                    if flag("qualidade", True):
                        recebido += parcela
                    else:
                        perdas += parcela
                        perdeu_itens.append("Qualidade")
                continue

            # --- LUCRATIVIDADE (depende de Financeiro) ---
            if item_norm == norm_txt("Lucratividade"):
                if flag("financeiro", True):
                    recebido += parcela
                else:
                    perdas += parcela
                    perdeu_itens.append("Lucratividade")
                continue

            # --- ORGANIZAÇÃO DA LOJA (empresa-wide) ---
            if is_org_loja(item):
                if flag("organizacao_da_loja", True):
                    recebido += parcela
                else:
                    perdas += parcela
                    perdeu_itens.append("Organização da Loja 5s")
                continue

            # --- LIDERANÇA & ORGANIZAÇÃO (empresa-wide) ---
            if is_lider_org(item):
                if flag("Liderança & Organização", True):
                    recebido += parcela
                else:
                    perdas += parcela
                    perdeu_itens.append("Liderança & Organização")
                continue

            # --- demais itens (consideramos batidos) ---
            recebido += parcela

        meta = total_func
        perc = 0 if meta == 0 else (recebido / meta) * 100
        return pd.Series({
            "MES": nome_mes, "META": meta, "RECEBIDO": recebido, "PERDA": perdas,
            "%": perc, "_badge": "", "_obs": texto_obs(obs), "perdeu_itens": perdeu_itens
        })

    calc = df.apply(calcula_recebido, axis=1)
    return pd.concat([df.reset_index(drop=True), calc], axis=1)

# ===================== MULTI-MÊS/ÚNICO-MÊS =====================
if filtro_mes == "TRIMESTRE":
    df_j, df_a, df_s = [ler_planilha(m) for m in ["JULHO", "AGOSTO", "SETEMBRO"]]
    st.success("✅ Planilhas carregadas com sucesso!")
    dados_full = pd.concat([
        calcula_mes(df_j, "JULHO"),
        calcula_mes(df_a, "AGOSTO"),
        calcula_mes(df_s, "SETEMBRO")
    ], ignore_index=True)

    group_cols = ["CIDADE", "NOME", "FUNÇÃO", "DATA DE ADMISSÃO", "TEMPO DE CASA"]
    agg = (dados_full
           .groupby(group_cols, dropna=False)
           .agg({
               "META": "sum", "RECEBIDO": "sum", "PERDA": "sum",
               "_obs": lambda x: ", ".join(sorted({s for s in x if s})),
               "_badge": lambda x: " / ".join(sorted({s for s in x if s}))
           })
           .reset_index())
    agg["%"] = agg.apply(lambda r: 0 if r["META"] == 0 else (r["RECEBIDO"]/r["META"])*100, axis=1)

    perdas_pessoa = (
        dados_full.assign(_lost=lambda d: d.apply(
            lambda r: [f"{it} ({r['MES']})" for it in r["perdeu_itens"]],
            axis=1))
        .groupby(group_cols, dropna=False)["_lost"]
        .sum()
        .apply(lambda L: ", ".join(sorted(set(L))))
        .reset_index()
        .rename(columns={"_lost": "INDICADORES_NAO_ENTREGUES"})
    )

    dados_calc = agg.merge(perdas_pessoa, on=group_cols, how="left").fillna("")
else:
    df_mes = ler_planilha(filtro_mes)
    st.success(f"✅ Planilha de {filtro_mes} carregada!")
    dados_calc = calcula_mes(df_mes, filtro_mes)
    dados_calc["INDICADORES_NAO_ENTREGUES"] = dados_calc["perdeu_itens"].apply(
        lambda L: ", ".join(L) if isinstance(L, list) and L else ""
    )

# ===================== FILTROS =====================
st.markdown("### 🔎 Filtros")
c1, c2, c3, c4 = st.columns(4)
with c1:
    f_nome = st.text_input("Buscar por nome (contém)", "")
with c2:
    funcoes_validas = [f for f in dados_calc["FUNÇÃO"].dropna().unique() if norm_txt(f) in [norm_txt(k) for k in PESOS.keys()]]
    f_func = st.selectbox("Função", ["Todas"] + sorted(funcoes_validas))
with c3:
    f_cidade = st.selectbox("Cidade", ["Todas"] + sorted(dados_calc["CIDADE"].dropna().unique()))
with c4:
    f_tempo = st.selectbox("Tempo de casa", ["Todos"] + sorted(dados_calc["TEMPO DE CASA"].dropna().unique()))

dados_view = dados_calc.copy()
if f_nome:
    dados_view = dados_view[dados_view["NOME"].str.contains(f_nome, case=False, na=False)]
if f_func != "Todas":
    dados_view = dados_view[dados_view["FUNÇÃO"] == f_func]
if f_cidade != "Todas":
    dados_view = dados_view[dados_view["CIDADE"] == f_cidade]
if f_tempo != "Todos":
    dados_view = dados_view[dados_view["TEMPO DE CASA"] == f_tempo]

# ===================== RESUMO =====================
st.markdown("### 📊 Resumo Geral")
r1, r2, r3 = st.columns(3)
with r1: st.success(f"💰 Total possível: R$ {dados_view['META'].sum():,.2f}")
with r2: st.info(f"📈 Recebido: R$ {dados_view['RECEBIDO'].sum():,.2f}")
with r3: st.error(f"📉 Deixou de ganhar: R$ {dados_view['PERDA'].sum():,.2f}")

# ===================== CARDS =====================
st.markdown("### 👥 Colaboradores")
cols = st.columns(3)
dados_view = dados_view.sort_values(by="%", ascending=False)

for idx, row in dados_view.iterrows():
    pct = float(row["%"])
    meta = float(row["META"])
    recebido = float(row["RECEBIDO"])
    perdido = float(row["PERDA"])
    badge = row.get("_badge", "")
    obs_txt = texto_obs(row.get("_obs", ""))
    perdidos_txt = texto_obs(row.get("INDICADORES_NAO_ENTREGUES", ""))

    bg = "#f9f9f9" if not badge else "#eeeeee"
    with cols[idx % 3]:
        st.markdown(f"""
        <div style="border:1px solid #ccc;padding:16px;border-radius:12px;margin-bottom:12px;background:{bg}">
            <h4>{row['NOME'].title()}</h4>
            <p><strong>{row['FUNÇÃO']}</strong> — {row['CIDADE']}</p>
            <p><strong>Meta {'Trimestral' if filtro_mes=='TRIMESTRE' else 'Mensal'}:</strong> R$ {meta:,.2f}<br>
            <strong>Recebido:</strong> R$ {recebido:,.2f}<br>
            <strong>Deixou de ganhar:</strong> R$ {perdido:,.2f}<br>
            <strong>Cumprimento:</strong> {pct:.1f}%</p>
            <div style="height: 10px; background: #ddd; border-radius: 5px; overflow: hidden;">
                <div style="width:{pct:.1f}%; background:black; height:100%;"></div>
            </div>
        </div>
        """, unsafe_allow_html=True)

        if badge:
            st.caption(f"⚠️ {badge}")
        if obs_txt:
            st.caption(f"🗒️ {obs_txt}")
        if perdidos_txt and "100%" not in perdidos_txt:
            st.caption(f"🔻 Indicadores não entregues: {perdidos_txt}")