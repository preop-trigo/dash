import html
import re
from pathlib import Path
from io import BytesIO
from urllib.parse import urlparse, parse_qsl, urlencode, urlunparse
import unicodedata
from datetime import datetime

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import requests
import streamlit as st
from streamlit_autorefresh import st_autorefresh

# =========================================================
# CONFIGURACAO
# =========================================================
st.set_page_config(page_title="Dashboard Pre-Op 2026", page_icon="📊", layout="wide")

# Atualiza a pagina automaticamente a cada 1 hora.
INTERVALO_ATUALIZACAO_SEG = 60 * 60
st_autorefresh(interval=INTERVALO_ATUALIZACAO_SEG * 1000, key="atualizacao_automatica")

SHAREPOINT_URL = "https://trigogrupo-my.sharepoint.com/:x:/g/personal/isabel_mendes_grupotrigo_com_br/IQBQBfuaDt2BRZ3DnDhUAB64AXlXAjiIByO_jURmo2U7syo?e=k04bNY"
ARQUIVO_PADRAO = "PROJETOS PREOP 2026 - DASH.xlsx"
ABA_METAS = "Inaugurações 2026"
ABA_GERAL = "Geral"
LOGO_ARQUIVO = "trigo_logo.webp"
META_PERCENTUAL = 0.80
ANO = 2026

TIPOS_PROJETO = [
    "INAUGURACAO",
    "REFORMA",
    "REPASSE",
    "MUDANCA DE PONTO",
    "VIRADA DIGITAL",
    "MIGRACAO",
]
TIPO_LABELS = {
    "INAUGURACAO": "Inauguração",
    "REFORMA": "Reforma",
    "REPASSE": "Repasse",
    "MUDANCA DE PONTO": "Mudança de Ponto",
    "VIRADA DIGITAL": "Virada Digital",
    "MIGRACAO": "Migração",
}

ORANGE = "#F58220"
DARK = "#222222"
GOLD = "#D5A61C"
TEAL = "#187A7B"
PINK = "#D6527C"
GRAY = "#8B8B8B"
RED = "#C93C3C"
GREEN = "#2E8B57"
BLUE = "#356A9A"
PURPLE = "#7655A6"

STATUS_MAP = {
    "PLANEJAMENTO": "EM PROJETO",
    "AGUARDANDO INICIO": "EM PROJETO",
    "EXECUCAO": "EM OBRA",
    "FINALIZACAO": "EM FINALIZAÇÃO",
    "PAUSADO": "PAUSADAS",
}
STATUS_ORDER = ["EM PROJETO", "EM OBRA", "EM FINALIZAÇÃO", "PAUSADAS"]
STATUS_COLORS = {
    "EM PROJETO": GOLD,
    "EM OBRA": TEAL,
    "EM FINALIZAÇÃO": PINK,
    "PAUSADAS": GRAY,
}
RISCO_ORDER = ["BAIXO RISCO", "MEDIO RISCO", "ALTO RISCO"]
RISCO_COLORS = {"BAIXO RISCO": GREEN, "MEDIO RISCO": GOLD, "ALTO RISCO": RED}
TIPO_COLORS = {
    "Inauguração": ORANGE,
    "Reforma": BLUE,
    "Repasse": TEAL,
    "Mudança de Ponto": PURPLE,
    "Virada Digital": GOLD,
    "Migração": PINK,
}

# ---- Resumo de aberturas (Acompanhamento de Aberturas) ----
RESUMO_ORDEM = [
    "SPOLETO", "KONI", "CHINA IN BOX", "GENDAI",
    "PIZZARIA SPOLETO", "ASA ACAI", "2V", "CASA DO PAO DE QUEIJO",
]
RESUMO_ROTULOS = {
    "SPOLETO": "Spoleto",
    "KONI": "Koni",
    "CHINA IN BOX": "China in Box",
    "GENDAI": "Gendai",
    "PIZZARIA SPOLETO": "Pizzaria Spoleto",
    "ASA ACAI": "Asa Açaí",
    "2V": "2V",
    "CASA DO PAO DE QUEIJO": "Casa do Pão de Queijo",
}
# Nome usado na aba "Inaugurações 2026" -> nome usado na aba Geral
RESUMO_ALIAS = {"CPQ": "CASA DO PAO DE QUEIJO"}


# Etapas (coluna N da aba Geral) para o grafico "Etapa por tipo de projeto"
ETAPA_LABELS = {
    "PLANEJAMENTO": "Planejamento",
    "EXECUCAO": "Execução",
    "FINALIZACAO": "Finalização",
    "PAUSADO": "Pausado",
    "AGUARDANDO INICIO": "Aguardando início",
}
ETAPA_ORDER = ["Planejamento", "Execução", "Finalização", "Pausado", "Aguardando início", "Sem etapa"]
ETAPA_COLORS = {
    "Planejamento": GOLD,
    "Execução": TEAL,
    "Finalização": PINK,
    "Pausado": GRAY,
    "Aguardando início": BLUE,
    "Sem etapa": "#C9C9C9",
}


# ---- Painel de Status das Unidades (coluna Etapa da aba Geral) ----
STATUS_PAINEL = [
    # (titulo, etapas da planilha, cor, icone)
    ("Em projeto", ["PLANEJAMENTO"], "#F5A800", "📋"),
    ("Em obra", ["EXECUCAO"], "#0B3C49", "🏗️"),
    ("Em finalização", ["FINALIZACAO"], "#D0021B", "🛒"),
    ("Parados / Não iniciados", ["PAUSADO", "AGUARDANDO INICIO"], "#808080", "⏸️"),
]
# Em duplicidade de unidade, prevalece a etapa mais avancada.
ETAPA_PRIORIDADE = {"FINALIZACAO": 0, "EXECUCAO": 1, "PLANEJAMENTO": 2, "PAUSADO": 3, "AGUARDANDO INICIO": 4}
STATUS_MARCAS_ORDEM = ["SPOLETO", "PIZZARIA SPOLETO", "KONI", "CHINA IN BOX", "GENDAI",
                       "CASA DO PAO DE QUEIJO", "ASA ACAI", "2V"]
MARCA_PALETA = [ORANGE, BLUE, TEAL, PURPLE, GOLD, PINK, GREEN, GRAY, RED, DARK]
MESES_ABREV = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]


def normalizar_texto(valor):
    if pd.isna(valor):
        return ""
    texto = str(valor).strip().upper()
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(ch for ch in texto if not unicodedata.combining(ch))
    return " ".join(texto.split())


def soma_numerica(valores):
    serie = pd.to_numeric(pd.Series(valores), errors="coerce")
    return float(serie.fillna(0).sum())


def pct(num, den):
    return num / den if den else 0


def url_download_sharepoint(url: str) -> str:
    """Adiciona download=1 ao link compartilhado do SharePoint."""
    p = urlparse(url)
    query = dict(parse_qsl(p.query, keep_blank_values=True))
    query["download"] = "1"
    return urlunparse((p.scheme, p.netloc, p.path, p.params, urlencode(query), p.fragment))


@st.cache_data(ttl=INTERVALO_ATUALIZACAO_SEG, show_spinner=False)
def baixar_sharepoint(url: str):
    """Tenta baixar a planilha diretamente do link compartilhado.

    Funciona quando o link permite download direto para o usuário/ambiente.
    Se o SharePoint exigir uma sessão corporativa que o Python não possua,
    a aplicação usa o arquivo local como contingência.
    """
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/octet-stream,*/*",
    }
    r = requests.get(url_download_sharepoint(url), headers=headers, timeout=30, allow_redirects=True)
    r.raise_for_status()
    content_type = (r.headers.get("content-type") or "").lower()
    conteudo = r.content
    # XLSX e um ZIP e normalmente inicia com PK.
    if not conteudo.startswith(b"PK"):
        if "text/html" in content_type or b"<html" in conteudo[:500].lower():
            raise PermissionError(
                "O SharePoint solicitou autenticação. Sincronize a planilha pelo OneDrive "
                "ou use o arquivo local até que o acesso direto esteja liberado."
            )
        raise ValueError("O conteúdo recebido do SharePoint não parece ser um arquivo XLSX.")
    return conteudo


@st.cache_data(ttl=INTERVALO_ATUALIZACAO_SEG, show_spinner=False)
def carregar_excel(fonte: str, arquivo_local: str):
    """Retorna bytes do XLSX + descricao da fonte efetivamente usada."""
    if fonte == "SharePoint":
        try:
            conteudo = baixar_sharepoint(SHAREPOINT_URL)
            return conteudo, "SharePoint (online)", None
        except Exception as e:
            caminho = Path(arquivo_local)
            if caminho.exists():
                return caminho.read_bytes(), "Arquivo local (contingência)", str(e)
            raise

    caminho = Path(arquivo_local)
    if not caminho.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")
    return caminho.read_bytes(), "Arquivo local", None


@st.cache_data(ttl=INTERVALO_ATUALIZACAO_SEG, show_spinner=False)
def carregar_dados(fonte: str, arquivo_local: str):
    conteudo, fonte_usada, aviso_fonte = carregar_excel(fonte, arquivo_local)

    # ---------- METAS X REALIZADO ----------
    df_meta_raw = pd.read_excel(BytesIO(conteudo), sheet_name=ABA_METAS, header=None, engine="openpyxl")
    registros = []
    marca_atual = None
    total_oficial_meta = None
    total_oficial_realizado = None
    lendo_total = False

    for _, row in df_meta_raw.iterrows():
        col_a = row.iloc[0] if len(row) > 0 else None
        col_b = normalizar_texto(row.iloc[1]) if len(row) > 1 else ""
        nome_a = normalizar_texto(col_a)

        # A linha TOTAL da planilha e a fonte oficial para os KPIs executivos.
        # Coluna Q (indice 16) corresponde ao campo "Total" da aba Inaugurações 2026.
        if nome_a == "TOTAL":
            lendo_total = True

        if lendo_total:
            if col_b == "ORCADO":
                valor_total = pd.to_numeric(row.iloc[16] if len(row) > 16 else None, errors="coerce")
                if pd.isna(valor_total):
                    meses = list(row.iloc[2:8]) + list(row.iloc[9:15])
                    valor_total = soma_numerica(meses)
                total_oficial_meta = int(valor_total)
            elif col_b == "REALIZADO":
                valor_total = pd.to_numeric(row.iloc[16] if len(row) > 16 else None, errors="coerce")
                if pd.isna(valor_total):
                    meses = list(row.iloc[2:8]) + list(row.iloc[9:15])
                    valor_total = soma_numerica(meses)
                total_oficial_realizado = int(valor_total)
                break
            continue

        if col_b == "ORCADO":
            if pd.notna(col_a):
                marca_atual = str(col_a).strip()
            if marca_atual:
                meses = list(row.iloc[2:8]) + list(row.iloc[9:15])
                registros.append({"Marca": marca_atual, "Meta": int(soma_numerica(meses)), "Realizado": 0})
        elif col_b == "REALIZADO" and marca_atual:
            meses = list(row.iloc[2:8]) + list(row.iloc[9:15])
            if registros and registros[-1]["Marca"] == marca_atual:
                registros[-1]["Realizado"] = int(soma_numerica(meses))

    df_metas = pd.DataFrame(registros)
    if df_metas.empty:
        raise ValueError("Não foi possível localizar Orçado/Realizado na aba Inaugurações 2026.")
    df_metas["Atingimento"] = df_metas.apply(lambda x: pct(x["Realizado"], x["Meta"]), axis=1)
    df_metas["Faltam"] = (df_metas["Meta"] - df_metas["Realizado"]).clip(lower=0)

    # ---------- BASE GERAL ----------
    df = pd.read_excel(BytesIO(conteudo), sheet_name=ABA_GERAL, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    obrigatorias = ["Status", "Data Prevista", "Data Realizada", "Marca", "Restaurante", "Tipo", "Etapa", "Passagem de bastão", "Data Contrato"]
    faltantes = [c for c in obrigatorias if c not in df.columns]
    if faltantes:
        raise ValueError(f"Colunas não encontradas na aba Geral: {', '.join(faltantes)}")

    # Copia da base Geral sem transformacoes, usada pela pagina Resumo.
    geral_raw = df.copy()

    # Remove espacos sobrando no nome da marca (ex.: "CHINA IN BOX ").
    df["Marca"] = df["Marca"].where(df["Marca"].isna(), df["Marca"].astype(str).str.strip())

    for c in ["Data Prevista", "Data Realizada", "Passagem de bastão", "Data Contrato"]:
        df[c] = pd.to_datetime(df[c], errors="coerce")

    for c in ["Status", "Tipo", "Etapa", "Risco", "Marca", "Responsável"]:
        if c in df.columns:
            df[f"{c}_norm"] = df[c].map(normalizar_texto)

    # Mantem apenas os tipos solicitados, sem misturar REFORMA / REPASSE.
    df["Tipo Painel"] = df["Tipo_norm"].map(TIPO_LABELS)
    base_tipos = df[df["Tipo_norm"].isin(TIPOS_PROJETO)].copy()

    # Carteira ativa de todos os tipos. Usa Ano Previsto quando disponível;
    # caso contrario, usa o ano da Data Prevista.
    if "Ano Previsto" in base_tipos.columns:
        ano_prev = pd.to_numeric(base_tipos["Ano Previsto"], errors="coerce")
        filtro_ano = ano_prev.eq(ANO) | (ano_prev.isna() & base_tipos["Data Prevista"].dt.year.eq(ANO))
    else:
        filtro_ano = base_tipos["Data Prevista"].dt.year.eq(ANO)

    ativos = base_tipos[(base_tipos["Status_norm"] == "PREVISTO") & filtro_ano].copy()

    # Todos os projetos previstos da aba Geral (qualquer ano e qualquer Tipo da coluna L).
    previstos_todos = df[df["Status_norm"] == "PREVISTO"].copy()
    previstos_todos["Tipo Painel"] = [
        TIPO_LABELS.get(n, str(o).strip().title() if pd.notna(o) and str(o).strip() else "Sem tipo")
        for n, o in zip(previstos_todos["Tipo_norm"], previstos_todos["Tipo"])
    ]
    previstos_todos["Etapa Painel"] = previstos_todos["Etapa_norm"].map(ETAPA_LABELS).fillna("Sem etapa")
    if "Responsável" in previstos_todos.columns:
        previstos_todos["Responsável"] = previstos_todos["Responsável"].map(
            lambda v: "Sem responsável" if pd.isna(v) or str(v).strip() in ("", "?") else str(v).strip()
        )
    ativos["Grupo Status"] = ativos["Etapa_norm"].map(STATUS_MAP)

    # Inclui os previstos mesmo se a etapa ainda nao estiver classificada;
    # para graficos de status, somente os reconhecidos entram na agregacao.
    hoje = pd.Timestamp.today().normalize()
    ativos["Prazo Planejado (dias)"] = (ativos["Data Contrato"] - ativos["Passagem de bastão"]).dt.days
    ativos.loc[ativos["Prazo Planejado (dias)"] < 0, "Prazo Planejado (dias)"] = pd.NA
    ativos["Dias Consumidos"] = (hoje - ativos["Data Contrato"]).dt.days
    ativos.loc[ativos["Dias Consumidos"] < 0, "Dias Consumidos"] = pd.NA
    ativos["Dias até Prevista"] = (ativos["Data Prevista"] - hoje).dt.days
    ativos["% Prazo Consumido"] = ativos["Dias Consumidos"] / ativos["Prazo Planejado (dias)"].replace(0, pd.NA)

    # Projetos realizados em 2026, para prazo real.
    realizados_tipos = base_tipos[
        (base_tipos["Status_norm"] == "REALIZADO")
        & (base_tipos["Data Realizada"].dt.year == ANO)
    ].copy()
    realizados_tipos["Prazo Planejado (dias)"] = (realizados_tipos["Data Contrato"] - realizados_tipos["Passagem de bastão"]).dt.days
    realizados_tipos["Tempo Real (dias)"] = (realizados_tipos["Data Realizada"] - realizados_tipos["Passagem de bastão"]).dt.days
    realizados_tipos["Desvio do prazo (dias)"] = (realizados_tipos["Data Realizada"] - realizados_tipos["Data Contrato"]).dt.days
    realizados_tipos["No Prazo"] = realizados_tipos["Desvio do prazo (dias)"].le(0)
    for c in ["Prazo Planejado (dias)", "Tempo Real (dias)"]:
        realizados_tipos.loc[realizados_tipos[c] < 0, c] = pd.NA

    # Inauguracoes realizadas - mantidas para comparar com meta.
    inauguracoes_realizadas = realizados_tipos[realizados_tipos["Tipo_norm"] == "INAUGURACAO"].copy()

    totais_oficiais = {
        "Meta": total_oficial_meta if total_oficial_meta is not None else int(df_metas["Meta"].sum()),
        "Realizado": total_oficial_realizado if total_oficial_realizado is not None else int(df_metas["Realizado"].sum()),
    }

    return df_metas, ativos, realizados_tipos, inauguracoes_realizadas, totais_oficiais, geral_raw, previstos_todos, fonte_usada, aviso_fonte



# =========================================================
# MARCAS DIGITAIS - planilha "Relatório Status Marcas Digitais"
# =========================================================
# Planilha de origem atualizada toda quinta-feira, às 18h.
SHAREPOINT_URL_MARCAS_DIGITAIS = "https://trigogrupo.sharepoint.com/:x:/s/PREOP/IQCeURDDF8RzSKiEtorOtSWpAcGFudz2eL6rm49mKnuA1s0?e=00k56Z"
ARQUIVO_PADRAO_MD = "Relatório Status Marcas Digitai.xlsx"
ABA_MD_TOTAL = "Total"
ABA_MD_LIBERADAS = "UnidadesLiberadas2025_2026"
MD_DIA_ATUALIZACAO = 3  # quinta-feira (segunda = 0)
MD_HORA_ATUALIZACAO = 18

# (padrão sobre o nome normalizado, nome da marca digital) - a primeira regra que casar vence.
MD_REGRAS_MARCA = [
    (r"RISOTO|SPOLERO", "Risotos do Spoleto"),
    (r"^S?ALADAS?\b", "Saladas do Spoleto"),
    (r"CARNES? (DO )?SPOLETO", "Carnes do Spoleto"),
    (r"^VEG (DO )?SPOLETO", "Veg do Spoleto"),
    (r"^GIUSTO", "Giusto"),
    (r"^POKES? D[OE] CHINA", "Pokes do China in Box"),
    (r"^SUSHI (DO )?(CHINA|CIB)", "Sushi do China in Box"),
    (r"^EXECUTIVOS? (DO )?GENDAI", "Executivos do Gendai"),
    (r"^YAKI?S+OBAS? (DO )?GENDAI", "Yakisobas do Gendai"),
    (r"^POKES? (DO )?GENDAI", "Pokes do Gendai"),
    (r"^POKES? (DO )?KONI", "Pokes do Koni"),
    (r"^YAKI?S+OBAS? (DO )?KONI", "Yakisobas do Koni"),
    (r"^ONIGIRIS? (DO )?KONI", "Onigiris do Koni"),
    (r"^GOKEI SUSHI", "Gokei Sushi"),
    (r"^GOKEI POKES", "Gokei Pokes & Bowls"),
    (r"^GOKONI", "Gokoni"),
    (r"^GOKEI", "Gokei"),
    (r"^OWAN", "Owan"),
    (r"^KANE POKE", "Kane Poke"),
    (r"^HOA POKE", "Hoa Poke"),
    (r"^KAPUA", "Kapua"),
    (r"^KOHALA", "Kohala"),
    (r"^BANKETTO", "Banketto"),
    (r"^KISSO", "Kissô"),
    (r"^CHICKEN", "Chicken & Go"),
    (r"^PIZZARIA VIZINHA", "Pizzaria Vizinha"),
    (r"^MASSAS NA CAIXINHA", "Massas na Caixinha"),
    (r"^ASA ACAI", "Asa Açaí"),
    (r"^CASA DO PAO DE QUEIJO", "Casa do Pão de Queijo"),
    (r"^2V", "2V Pokes & Onigiris"),
    (r"^SPOLETO", "Spoleto"),
    (r"^KONI", "Koni"),
    (r"^GENDAI", "Gendai"),
]


# Marca mãe de cada marca digital (ordem de exibição = ordem das chaves de MD_ORDEM_MAE).
MD_MARCA_MAE = {
    "Giusto": "Spoleto", "Saladas do Spoleto": "Spoleto", "Risotos do Spoleto": "Spoleto",
    "Carnes do Spoleto": "Spoleto", "Veg do Spoleto": "Spoleto", "Spoleto": "Spoleto",
    "Gokei": "China In Box", "Gokei Pokes & Bowls": "China In Box", "Gokei Sushi": "China In Box",
    "Chicken & Go": "China In Box", "Kohala": "China In Box", "Sushi do China in Box": "China In Box",
    "Pokes do China in Box": "China In Box",
    "Owan": "Gendai", "Kane Poke": "Gendai", "Kapua": "Gendai", "Executivos do Gendai": "Gendai",
    "Pokes do Gendai": "Gendai", "Yakisobas do Gendai": "Gendai", "Gendai": "Gendai",
    "Hoa Poke": "Gendai", "Banketto": "Gendai",
    "2V Pokes & Onigiris": "2V", "Casa do Pão de Queijo": "Casa do Pão de Queijo",
    "Gokoni": "Koni", "Kissô": "Koni", "Yakisobas do Koni": "Koni", "Pokes do Koni": "Koni",
    "Onigiris do Koni": "Koni", "Koni": "Koni",
    "Pizzaria Vizinha": "Pizzaria Spoleto",
}
MD_ORDEM_MAE = ["Spoleto", "China In Box", "Gendai", "Koni", "Pizzaria Spoleto", "2V", "Casa do Pão de Queijo", "Outras marcas"]
MD_MARCAS_IGNORADAS = {"Massas na Caixinha"}   # não entram na página
MD_COR_MAE = {"Spoleto": ORANGE, "China In Box": RED, "Gendai": TEAL, "Koni": PURPLE, "Pizzaria Spoleto": GOLD, "2V": BLUE, "Casa do Pão de Queijo": PINK, "Outras marcas": GRAY}


def marca_mae(marca_dig) -> str:
    return MD_MARCA_MAE.get(marca_dig, "Outras marcas")


def marca_digital(nome) -> str:
    """Agrupa o nome da unidade/loja na marca digital (ex.: 'Carnes do Spoleto - Jabaquara' -> 'Carnes do Spoleto')."""
    if pd.isna(nome):
        return "Sem marca"
    bruto = "".join(c for c in str(nome) if c.isprintable() and c not in "\u2060\u200b\ufeff")
    t = normalizar_texto(bruto)
    t = re.sub(r"^[^A-Z0-9]+", "", t)
    for padrao, rotulo in MD_REGRAS_MARCA:
        if re.search(padrao, t):
            return rotulo
    primeiro = re.split(r"\s*[-–—]\s*", bruto.strip(), maxsplit=1)[0].strip()
    return primeiro.title() if primeiro else "Sem marca"


def marca_principal(valor) -> str:
    t = normalizar_texto(valor)
    if not t:
        return ""
    if t.startswith("SPOLETO") or t == "PIZZARIA SPOLETO":
        return "Spoleto"
    return {"CHINA IN BOX": "China In Box", "KONI": "Koni", "GENDAI": "Gendai", "2V": "2V",
            "ASA": "Asa Açaí", "CASA DO PAO DE QUEIJO": "Casa do Pão de Queijo"}.get(t, str(valor).strip().title())


def parse_data_md(valor):
    """Datas reais do Excel, números seriais ou textos dd/mm/aaaa. Vazio/inválido -> NaT."""
    if valor is None or (not isinstance(valor, str) and pd.isna(valor)):
        return pd.NaT
    if isinstance(valor, (datetime, pd.Timestamp)):
        return pd.Timestamp(valor).normalize()
    if isinstance(valor, (int, float)):
        return pd.to_datetime(valor, unit="D", origin="1899-12-30", errors="coerce").normalize() if 20000 < valor < 80000 else pd.NaT
    txt = str(valor).strip()
    if not txt:
        return pd.NaT
    return pd.to_datetime(txt, dayfirst=True, errors="coerce")


def ultima_atualizacao_md(agora: pd.Timestamp) -> pd.Timestamp:
    """Quinta-feira às 18h mais recente (a planilha é atualizada nesse horário)."""
    ref = agora.normalize() + pd.Timedelta(hours=MD_HORA_ATUALIZACAO)
    dias = (agora.weekday() - MD_DIA_ATUALIZACAO) % 7
    ref = ref - pd.Timedelta(days=dias)
    if ref > agora:
        ref -= pd.Timedelta(days=7)
    return ref


def _achar_aba(nomes, alvo):
    chave = normalizar_texto(alvo).replace(" ", "")
    for n in nomes:
        if normalizar_texto(n).replace(" ", "") == chave:
            return n
    raise KeyError(f"Aba '{alvo}' não encontrada na planilha de marcas digitais. Abas: {', '.join(nomes)}")


def _col(df, *, igual=None, comeca=None, exclui=()):
    for c in df.columns:
        n = normalizar_texto(c)
        if igual and n == igual:
            return c
        if comeca and n.startswith(comeca) and not any(n.startswith(e) for e in exclui):
            return c
    return None


@st.cache_data(ttl=INTERVALO_ATUALIZACAO_SEG, show_spinner=False)
def carregar_marcas_digitais(fonte: str, arquivo_local: str):
    """Lê as abas Total (em andamento) e UnidadesLiberadas2025_2026 (concluídas) da planilha de marcas digitais."""
    aviso = None
    conteudo = None
    if fonte == "SharePoint":
        try:
            conteudo, usada = baixar_sharepoint(SHAREPOINT_URL_MARCAS_DIGITAIS), "SharePoint (online)"
        except Exception as e:
            aviso = str(e)
    if conteudo is None:
        caminho = Path(arquivo_local)
        if not caminho.exists():
            raise FileNotFoundError(aviso or f"Arquivo não encontrado: {caminho}")
        conteudo, usada = caminho.read_bytes(), ("Arquivo local (contingência)" if fonte == "SharePoint" else "Arquivo local")

    abas = pd.ExcelFile(BytesIO(conteudo), engine="openpyxl").sheet_names
    total = pd.read_excel(BytesIO(conteudo), sheet_name=_achar_aba(abas, ABA_MD_TOTAL), engine="openpyxl")
    lib = pd.read_excel(BytesIO(conteudo), sheet_name=_achar_aba(abas, ABA_MD_LIBERADAS), engine="openpyxl")
    total.columns = [str(c).strip() for c in total.columns]
    lib.columns = [str(c).strip() for c in lib.columns]

    # ---------- EM ANDAMENTO (aba Total) ----------
    c_status = _col(total, igual="STATUS TOTAL")
    c_sol = _col(total, comeca="DATA DA SOLICITACAO")
    c_nome = _col(total, igual="NOME DA MARCA")
    c_unid = _col(total, igual="UNIDADE")
    c_prin = _col(total, igual="MARCA PRINCIPAL")
    c_tipo = _col(total, comeca="OBSERVACAO")
    c_card = _col(total, igual="CARD")
    c_fase = _col(total, comeca="FASE")                       # "Fase 02/12" muda a cada atualização
    c_stint = _col(total, comeca="STATUS ", exclui=("STATUS TOTAL",))
    if not (c_status and c_sol and c_nome):
        raise KeyError("Aba Total sem as colunas 'STATUS TOTAL', 'Data da solicitação' ou 'Nome da Marca'.")

    t = pd.DataFrame({
        "Marca digital": total[c_nome].map(marca_digital),
        "Unidade": total[c_nome].astype(str).str.strip().replace({"nan": ""}),
        "Loja": total[c_unid].astype(str).str.strip().replace({"nan": ""}) if c_unid else "",
        "Tipo": total[c_tipo].astype(str).str.strip().str.capitalize().replace({"Nan": ""}) if c_tipo else "",
        "Data da solicitação": total[c_sol].map(parse_data_md),
        "Fase": total[c_fase].astype(str).str.strip().replace({"nan": ""}) if c_fase else "",
        "Status interno": total[c_stint].astype(str).str.strip().replace({"nan": ""}) if c_stint else "",
        "Card": total[c_card].astype(str).str.strip().replace({"nan": ""}) if c_card else "",
        "_status": total[c_status].map(normalizar_texto),
    })
    t = t[(t["Unidade"] != "") & ~t["Marca digital"].isin(MD_MARCAS_IGNORADAS)].copy()
    t.insert(1, "Marca mãe", t["Marca digital"].map(marca_mae))
    pausadas = int((t["_status"] == "PAUSADA").sum())
    andamento = t[t["_status"] == "EM ANDAMENTO"].drop(columns="_status").reset_index(drop=True)

    # ---------- CONCLUÍDAS (aba UnidadesLiberadas2025_2026) ----------
    c_ini = _col(lib, comeca="DATA DE INICIO")
    c_fim = _col(lib, comeca="DATA DE LIBERACAO")
    c_n = _col(lib, igual="NOME IFOOD")
    if not (c_ini and c_fim and c_n):
        raise KeyError("Aba de liberadas sem 'Nome iFood', 'Data de início da implantação' ou 'Data de liberação'.")
    c_gcom = _col(lib, comeca="DATA DE ENVIO PARA CRIACAO")
    c_int = _col(lib, comeca="DATA DE ENVIO PARA INTEGRACAO")
    l = pd.DataFrame({
        "Marca digital": lib[c_n].map(marca_digital),
        "Unidade": lib[c_n].astype(str).str.strip().replace({"nan": ""}),
        "Início da implantação": lib[c_ini].map(parse_data_md),
        "Envio criação GCOM": lib[c_gcom].map(parse_data_md) if c_gcom else pd.NaT,
        "Envio integração": lib[c_int].map(parse_data_md) if c_int else pd.NaT,
        "Data de liberação": lib[c_fim].map(parse_data_md),
    })
    l = l[(l["Unidade"] != "") & l["Data de liberação"].notna() & ~l["Marca digital"].isin(MD_MARCAS_IGNORADAS)].copy()
    l.insert(1, "Marca mãe", l["Marca digital"].map(marca_mae))
    l["Tempo (dias)"] = (l["Data de liberação"] - l["Início da implantação"]).dt.days
    l.loc[l["Tempo (dias)"] < 0, "Tempo (dias)"] = pd.NA     # datas inconsistentes não entram nos cálculos
    l["Tempo (dias)"] = pd.to_numeric(l["Tempo (dias)"], errors="coerce")
    concluidas = l.reset_index(drop=True)

    return andamento, concluidas, pausadas, usada, aviso


def resumo_por_marca(df: pd.DataFrame, col_valor: str) -> pd.DataFrame:
    """Quantidade, mediana e soma do valor (dias) por marca digital. Linhas sem valor contam na quantidade, não na mediana."""
    if df.empty:
        return pd.DataFrame(columns=["Marca digital", "Quantidade", "Mediana (dias)", "Total de dias", "Com data"])
    g = df.groupby("Marca digital")
    out = pd.DataFrame({
        "Quantidade": g.size(),
        "Mediana (dias)": g[col_valor].median(),
        "Total de dias": g[col_valor].sum(min_count=1),
        "Com data": g[col_valor].count(),
    }).reset_index()
    return out.sort_values(["Quantidade", "Marca digital"], ascending=[False, True]).reset_index(drop=True)


def grafico_barras_marca(resumo: pd.DataFrame, coluna: str, titulo: str, cor: str, sufixo: str = "", altura_min: int = 300):
    d = resumo.dropna(subset=[coluna]).sort_values(coluna, ascending=True)
    if d.empty:
        return grafico_vazio("Sem dados para exibir")
    fig = go.Figure(go.Bar(
        x=d[coluna], y=d["Marca digital"], orientation="h", marker_color=cor,
        text=[f"{v:,.0f}".replace(",", ".") + sufixo for v in d[coluna]], textposition="outside", cliponaxis=False,
        hovertemplate="%{y}: %{x:,.0f}<extra></extra>",
    ))
    fig.update_layout(
        title=dict(text=titulo, font=dict(size=15, color=DARK)), height=max(altura_min, 26 * len(d) + 90),
        margin=dict(l=10, r=40, t=50, b=20), paper_bgcolor="white", plot_bgcolor="white",
        xaxis=dict(showgrid=True, gridcolor="#F0F0F0", zeroline=False), yaxis=dict(automargin=True),
    )
    return fig


def resumo_por_mae(df: pd.DataFrame, col_valor: str) -> pd.DataFrame:
    """Quantidade, mediana e soma por marca mãe (mediana calculada sobre todas as unidades da marca mãe)."""
    if df.empty:
        return pd.DataFrame(columns=["Marca mãe", "Marcas digitais", "Quantidade", "Mediana (dias)", "Total de dias"])
    g = df.groupby("Marca mãe")
    out = pd.DataFrame({
        "Marcas digitais": g["Marca digital"].nunique(),
        "Quantidade": g.size(),
        "Mediana (dias)": g[col_valor].median(),
        "Total de dias": g[col_valor].sum(min_count=1),
    }).reset_index()
    out["_o"] = out["Marca mãe"].map(lambda m: MD_ORDEM_MAE.index(m) if m in MD_ORDEM_MAE else 99)
    return out.sort_values("_o").drop(columns="_o").reset_index(drop=True)


def painel_por_mae(df: pd.DataFrame, col_valor: str, chave: str, rotulo_qtd: str, rotulo_med: str, cor_qtd_fixa=None, sufixo_med: str = " d"):
    """Um bloco por marca mãe: título com totais e, ao lado, quantidade e mediana por marca digital."""
    r_mae = resumo_por_mae(df, col_valor).set_index("Marca mãe")
    for mae in MD_ORDEM_MAE:
        if mae not in r_mae.index:
            continue
        cor = MD_COR_MAE.get(mae, GRAY)
        sub = df[df["Marca mãe"] == mae]
        med = r_mae.loc[mae, "Mediana (dias)"]
        med_txt = "—" if pd.isna(med) else f"{med:,.0f}".replace(",", ".")
        st.markdown(
            f"<div style='margin:14px 0 4px 0;padding:8px 14px;border-left:6px solid {cor};background:white;border-radius:10px;"
            f"box-shadow:0 2px 8px rgba(0,0,0,.05);font-size:17px;font-weight:800;color:{DARK};'>{html.escape(mae)} "
            f"<span style='font-size:13px;color:#666;font-weight:600;'>· {len(sub)} unidade(s) · {sub['Marca digital'].nunique()} marca(s) digital(is) · "
            f"mediana {med_txt} dias</span></div>",
            unsafe_allow_html=True,
        )
        res = resumo_por_marca(sub, col_valor)
        g1, g2 = st.columns(2)
        g1.plotly_chart(grafico_barras_marca(res, "Quantidade", rotulo_qtd, cor_qtd_fixa or cor, altura_min=150),
                        use_container_width=True, key=f"{chave}_q_{mae}")
        g2.plotly_chart(grafico_barras_marca(res, "Mediana (dias)", rotulo_med, TEAL, sufixo_med, altura_min=150),
                        use_container_width=True, key=f"{chave}_m_{mae}")


def gerar_pdf_marcas_digitais(andamento: pd.DataFrame, concluidas: pd.DataFrame, maes: list, atualizado_em: pd.Timestamp, fonte: str,
                              incluir_andamento: bool = True, incluir_concluidas: bool = True) -> bytes:
    """PDF com uma seção por marca mãe: painel por marca digital + lista de lojas (em andamento e concluídas)."""
    from xml.sax.saxutils import escape
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    laranja, escuro, cinza = colors.HexColor(ORANGE), colors.HexColor(DARK), colors.HexColor("#666666")
    base = getSampleStyleSheet()
    h1 = ParagraphStyle("h1", parent=base["Heading1"], textColor=escuro, fontSize=18, spaceAfter=4)
    h2 = ParagraphStyle("h2", parent=base["Heading2"], textColor=laranja, fontSize=13, spaceBefore=10, spaceAfter=4)
    nota = ParagraphStyle("nota", parent=base["Normal"], textColor=cinza, fontSize=8.5, leading=11)
    cel = ParagraphStyle("cel", parent=base["Normal"], fontSize=8, leading=10)

    def fnum(v):
        return "-" if pd.isna(v) else f"{v:,.0f}".replace(",", ".")

    def fdata(v):
        return "" if pd.isna(v) else pd.Timestamp(v).strftime("%d/%m/%Y")

    def tabela(cab, linhas, larguras):
        dados = [[Paragraph(f"<b>{escape(c)}</b>", cel) for c in cab]] + [[Paragraph(escape(str(x)), cel) for x in l] for l in linhas]
        t = Table(dados, colWidths=larguras, repeatRows=1)
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#FDE7D2")),
            ("LINEBELOW", (0, 0), (-1, 0), 1, laranja),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#FAFAFA")]),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#DDDDDD")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        return t

    buf = BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=1.4 * cm, rightMargin=1.4 * cm, topMargin=1.3 * cm, bottomMargin=1.3 * cm,
                            title="Marcas digitais", author="Grupo Trigo - Pré-Op")
    largura = landscape(A4)[0] - 2.8 * cm
    hist = []
    for n, mae in enumerate(maes):
        if n:
            hist.append(PageBreak())
        a = andamento[andamento["Marca mãe"] == mae]
        c = concluidas[concluidas["Marca mãe"] == mae]
        hist += [
            Paragraph(f"Marcas digitais - {escape(mae)}", h1),
            Paragraph(f"Posição em {atualizado_em:%d/%m/%Y}. Planilha de origem atualizada todas as quintas-feiras às 18h. "
                      f"Fonte: {escape(fonte)}.", nota),
        ]
        if incluir_andamento:
            hist.append(Paragraph(f"Em andamento ({len(a)})", h2))
        if not incluir_andamento:
            pass
        elif a.empty:
            hist.append(Paragraph("Nenhuma unidade em andamento.", cel))
        else:
            r = resumo_por_marca(a, "Idade (dias)")
            hist += [tabela(["Marca digital", "Unidades em andamento", "Mediana da idade (dias)"],
                            [[x["Marca digital"], x["Quantidade"], fnum(x["Mediana (dias)"])] for _, x in r.iterrows()],
                            [largura * .5, largura * .25, largura * .25]), Spacer(1, 8)]
            la = a.sort_values(["Marca digital", "Idade (dias)"], ascending=[True, False])
            hist.append(tabela(["Marca digital", "Unidade", "Data da solicitação", "Idade (dias)", "Fase"],
                               [[x["Marca digital"], x["Unidade"], fdata(x["Data da solicitação"]), fnum(x["Idade (dias)"]), x["Fase"]] for _, x in la.iterrows()],
                               [largura * .17, largura * .36, largura * .13, largura * .1, largura * .24]))
            hist.append(Paragraph("Idade = data de geração do PDF - data da solicitação.", nota))
        if incluir_concluidas:
            hist.append(Paragraph(f"Concluídas em {ANO} ({len(c)})", h2))
        if not incluir_concluidas:
            pass
        elif c.empty:
            hist.append(Paragraph(f"Nenhuma unidade concluída em {ANO}.", cel))
        else:
            r = resumo_por_marca(c, "Tempo (dias)")
            hist += [tabela(["Marca digital", f"Concluídas em {ANO}", "Mediana do tempo (dias)"],
                            [[x["Marca digital"], x["Quantidade"], fnum(x["Mediana (dias)"])] for _, x in r.iterrows()],
                            [largura * .5, largura * .25, largura * .25]), Spacer(1, 8)]
            lc = c.sort_values(["Marca digital", "Data de liberação"], ascending=[True, False])
            hist.append(tabela(["Marca digital", "Unidade", "Início da implantação", "Data de liberação", "Tempo (dias)"],
                               [[x["Marca digital"], x["Unidade"], fdata(x["Início da implantação"]), fdata(x["Data de liberação"]), fnum(x["Tempo (dias)"])] for _, x in lc.iterrows()],
                               [largura * .17, largura * .36, largura * .17, largura * .17, largura * .13]))
            hist.append(Paragraph("Tempo = data de liberação - data de início da implantação (unidades sem data de início não entram na mediana nem no total).", nota))

    def rodape(canvas, d):
        canvas.saveState()
        canvas.setFont("Helvetica", 7.5)
        canvas.setFillColor(cinza)
        canvas.drawString(1.4 * cm, 0.7 * cm, "Grupo Trigo - Pré-Op | Marcas digitais")
        canvas.drawRightString(landscape(A4)[0] - 1.4 * cm, 0.7 * cm, f"Página {d.page}")
        canvas.restoreState()

    doc.build(hist or [Paragraph("Sem dados para exportar.", base["Normal"])], onFirstPage=rodape, onLaterPages=rodape)
    return buf.getvalue()


def zip_pdfs_por_mae(andamento, concluidas, maes, atualizado_em, fonte, incluir_andamento=True, incluir_concluidas=True) -> bytes:
    import zipfile
    saida = BytesIO()
    with zipfile.ZipFile(saida, "w", zipfile.ZIP_DEFLATED) as z:
        for mae in maes:
            nome = re.sub(r"[^A-Za-z0-9]+", "_", normalizar_texto(mae)).strip("_").title()
            z.writestr(f"Marcas_digitais_{nome}_{atualizado_em:%Y%m%d}.pdf",
                       gerar_pdf_marcas_digitais(andamento, concluidas, [mae], atualizado_em, fonte, incluir_andamento, incluir_concluidas))
    return saida.getvalue()





# =========================================================
# RESUMO - Acompanhamento de Aberturas (inaugurações por marca)
# =========================================================
def calcular_resumo(df_metas: pd.DataFrame, geral: pd.DataFrame, ano: int = ANO):
    """Tabela "Acompanhamento de Aberturas", calculada a partir da planilha.

    - Meta 2026: Orçado da aba "Inaugurações 2026".
    - Inaugurado: aba Geral, Tipo Inauguração, Status Realizado, Ano Previsto = 2026.
    - Pausados / Não iniciados: Status Previsto com Etapa Pausado ou Aguardando início.
    - Em andamento para 2026: Previsto, fora de pausados, com ano de referência <= 2026.
    - Em andamento para 2027: Previsto, fora de pausados, com ano de referência > 2026.
      Ano de referência = Ano Previsto; se vazio, ano da Data Prevista; se também vazio,
      projetos em Execução/Finalização contam como 2026 e os demais como 2027.
    - Projeção 2026 = Inaugurado + Em andamento para 2026; seta = Projeção − Meta.
    """
    g = geral.copy()
    g["_status"] = g["Status"].map(normalizar_texto)
    g["_tipo"] = g["Tipo"].map(normalizar_texto)
    g["_etapa"] = g["Etapa"].map(normalizar_texto)
    g["_marca"] = g["Marca"].map(normalizar_texto).replace(RESUMO_ALIAS)

    ano_prev = pd.to_numeric(g["Ano Previsto"], errors="coerce")
    data_prev = pd.to_datetime(g["Data Prevista"], errors="coerce")
    ano_ref = ano_prev.fillna(data_prev.dt.year)
    sem_ano = ano_ref.isna()
    em_obra = g["_etapa"].isin(["EXECUCAO", "FINALIZACAO"])
    ano_ref = ano_ref.mask(sem_ano & em_obra, ano).mask(sem_ano & ~em_obra, ano + 1)

    inaug = g[g["_tipo"] == "INAUGURACAO"]
    realizadas = inaug[(inaug["_status"] == "REALIZADO") & (ano_prev.loc[inaug.index] == ano)]
    previstas = inaug[inaug["_status"] == "PREVISTO"]
    pausa = previstas["_etapa"].isin(["PAUSADO", "AGUARDANDO INICIO"])
    ref_prev = ano_ref.loc[previstas.index]
    em_2026 = previstas[~pausa & (ref_prev <= ano)]
    em_2027 = previstas[~pausa & (ref_prev > ano)]
    pausadas = previstas[pausa]

    metas = df_metas.copy()
    metas["_marca"] = metas["Marca"].map(normalizar_texto).replace(RESUMO_ALIAS)
    meta_por_marca = metas.groupby("_marca")["Meta"].sum()

    chaves = list(RESUMO_ORDEM)
    extras = set(realizadas["_marca"]) | set(previstas["_marca"]) | set(meta_por_marca.index)
    chaves += sorted(m for m in extras if m and m not in chaves)

    linhas = []
    for k in chaves:
        meta = int(meta_por_marca.get(k, 0))
        ina = int((realizadas["_marca"] == k).sum())
        a26 = int((em_2026["_marca"] == k).sum())
        pau = int((pausadas["_marca"] == k).sum())
        a27 = int((em_2027["_marca"] == k).sum())
        if k not in RESUMO_ORDEM and not any([meta, ina, a26, pau, a27]):
            continue
        proj = ina + a26
        linhas.append({
            "Marca": RESUMO_ROTULOS.get(k, k.title()),
            "Meta 2026": meta, "Inaugurado": ina, "Em andamento 2026": a26,
            "Pausados / Não iniciados": pau, "Em andamento 2027": a27,
            "Projeção 2026": proj, "Δ": proj - meta,
        })
    tabela = pd.DataFrame(linhas)
    total = {"Marca": "TOTAL 2026"}
    for c in tabela.columns[1:]:
        total[c] = int(tabela[c].sum())
    return tabela, total


def html_resumo(tabela: pd.DataFrame, total: dict) -> str:
    """Monta a tabela "Acompanhamento de Aberturas" em HTML."""
    colunas = [
        ("Meta 2026", "🎯", "Meta 2026", "#0B1B4D", "#0B1B4D"),
        ("Inaugurado", "🚀", "Inaugurado", "#1FA64A", "#1B8A3E"),
        ("Em andamento 2026", "⏳", "Em Andamento<br>para 2026", "#F5A800", "#E69A00"),
        ("Pausados / Não iniciados", "⏸", "Pausados / Não<br>iniciados", "#E8481F", "#D8321A"),
        ("Em andamento 2027", "📈", "Em Andamento<br>para 2027", "#2D5BFF", "#2D5BFF"),
        ("Projeção 2026", "📊", "Projeção 2026", "#3A3F5C", "#2B2F45"),
    ]

    def seta(delta):
        if delta > 0:
            return f"<span style='color:#1B8A3E;font-weight:800;margin-left:8px;'>▲ +{delta}</span>"
        if delta < 0:
            return f"<span style='color:#D8321A;font-weight:800;margin-left:8px;'>▼ {delta}</span>"
        return "<span style='color:#F5A800;font-weight:800;margin-left:8px;'>—</span>"

    th = "<th></th>" + "".join(
        f"<th style='padding:0 5px;'><div style='font-size:20px;text-align:center;'>{ico}</div>"
        f"<div style='background:{cor};color:white;border-radius:10px 10px 0 0;padding:10px 6px;"
        f"font-size:13px;font-weight:800;text-align:center;line-height:1.2;'>{rot}</div></th>"
        for _, ico, rot, cor, _ in colunas
    )

    def linha(reg, eh_total=False):
        rotulo_bg = "background:#0B1B4D;color:white;" if eh_total else "background:white;color:#222;"
        celulas = (
            f"<td style='padding:12px 14px;font-weight:800;font-size:14px;border-radius:12px 0 0 12px;"
            f"{rotulo_bg}white-space:nowrap;'>{reg['Marca']}</td>"
        )
        for nome, _, _, _, cor_txt in colunas:
            valor = reg[nome]
            extra = seta(reg["Δ"]) if nome == "Projeção 2026" else ""
            cor = "#222" if nome in ("Meta 2026", "Projeção 2026") else cor_txt
            celulas += (
                f"<td style='background:white;text-align:center;padding:12px 6px;font-size:17px;"
                f"font-weight:800;color:{cor};'>{valor}{extra}</td>"
            )
        return f"<tr style='box-shadow:0 1px 6px rgba(0,0,0,.08);'>{celulas}</tr>"

    corpo = "".join(linha(r) for r in tabela.to_dict("records")) + linha(total, eh_total=True)
    return (
        "<div style='overflow-x:auto;'>"
        "<table style='width:100%;border-collapse:separate;border-spacing:0 6px;min-width:860px;'>"
        f"<thead><tr>{th}</tr></thead><tbody>{corpo}</tbody></table></div>"
    )


# =========================================================
# PAINEL DE STATUS DAS UNIDADES
# =========================================================
def chave_marca(valor):
    """Chave da marca sem acento/caixa, unificando CPQ e Casa do Pão de Queijo."""
    return RESUMO_ALIAS.get(normalizar_texto(valor), normalizar_texto(valor))


def preparar_status_unidades(previstos: pd.DataFrame, mostrar_tipo: bool):
    """Classifica os projetos previstos pela Etapa e remove duplicidades de unidade.

    Retorna (dados, info): dados = DataFrame com Grupo/Marca/Unidade; info = contagens de conferência.
    """
    base = previstos.copy()
    info = {"previstos": len(base), "sem_etapa": [], "duplicadas": 0}
    mapa_etapa = {e: titulo for titulo, etapas, _, _ in STATUS_PAINEL for e in etapas}
    base["_etapa"] = base["Etapa_norm"]
    base["Grupo"] = base["_etapa"].map(mapa_etapa)

    nao_class = base[base["Grupo"].isna()]
    info["sem_etapa"] = [f"{r['Restaurante']} ({r['Tipo Painel']})" for _, r in nao_class.iterrows()]
    base = base[base["Grupo"].notna()].copy()

    base["_marca"] = base["Marca"].map(chave_marca)
    base["_unidade"] = base["Restaurante"].map(normalizar_texto)
    base["_prio"] = base["_etapa"].map(ETAPA_PRIORIDADE)
    base = base.sort_values(["_prio", "Restaurante"])
    antes = len(base)
    base = base.drop_duplicates(["_marca", "_unidade"], keep="first")
    info["duplicadas"] = antes - len(base)

    ano_prev = pd.to_numeric(base["Ano Previsto"], errors="coerce") if "Ano Previsto" in base.columns else pd.Series(float("nan"), index=base.index)
    data_prev = pd.to_datetime(base["Data Prevista"], errors="coerce") if "Data Prevista" in base.columns else pd.Series(pd.NaT, index=base.index)
    ano_ref = ano_prev.fillna(data_prev.dt.year)

    def rotulo(r, ano):
        txt = str(r["Restaurante"]).strip().upper()
        if pd.notna(ano) and ano > ANO:
            txt += f" ({int(ano)})"
        if mostrar_tipo:
            txt += f" · {r['Tipo Painel']}"
        return txt

    base["Unidade"] = [rotulo(r, a) for (_, r), a in zip(base.iterrows(), ano_ref)]
    return base, info


def html_status_painel(dados: pd.DataFrame, titulo: str) -> str:
    """Painel no modelo da imagem de referencia: 4 colunas (etapas) x marcas."""
    extras = sorted(m for m in dados["_marca"].unique() if m and m not in STATUS_MARCAS_ORDEM)
    marcas = STATUS_MARCAS_ORDEM + extras

    css = f"""
    <style>
    .pn-titulo {{display:flex;align-items:center;gap:16px;margin:4px 0 14px 0;}}
    .pn-titulo:before,.pn-titulo:after {{content:'';flex:1;height:2px;background:{ORANGE};opacity:.7;}}
    .pn-titulo span {{font-size:22px;font-weight:900;letter-spacing:2px;color:{DARK};text-align:center;}}
    .pn-grid {{display:grid;grid-template-columns:repeat(auto-fit,minmax(235px,1fr));gap:16px;}}
    .pn-col {{background:white;border-radius:16px;box-shadow:0 2px 12px rgba(0,0,0,.08);overflow:hidden;display:flex;flex-direction:column;}}
    .pn-head {{color:white;padding:14px 16px;font-size:19px;font-weight:900;display:flex;align-items:center;gap:10px;line-height:1.1;}}
    .pn-head .ico {{font-size:26px;}}
    .pn-body {{padding:6px 14px;flex:1;}}
    .pn-row {{display:flex;align-items:center;gap:10px;padding:11px 0;border-bottom:1.5px solid #F7C9A0;}}
    .pn-row:last-child {{border-bottom:none;}}
    .pn-marca {{flex:0 0 100px;}}
    .pn-marca b {{display:block;font-size:13px;font-weight:900;letter-spacing:1px;color:{DARK};margin-bottom:6px;}}
    .pn-pill {{display:inline-block;min-width:44px;text-align:center;background:#FFE1C2;border-radius:14px;padding:3px 10px;font-weight:900;font-size:15px;color:{DARK};}}
    .pn-pill.zero {{color:#999;}}
    .pn-units {{flex:1;text-align:right;font-size:11px;line-height:1.35;color:#333;font-weight:600;}}
    .pn-foot {{text-align:center;padding:8px 0 12px 0;}}
    .pn-foot span {{display:inline-block;background:#FFE1C2;border-radius:16px;padding:4px 26px;font-size:18px;font-weight:900;color:{DARK};}}
    </style>
    """
    colunas = ""
    for grupo, _, cor, icone in STATUS_PAINEL:
        bloco = dados[dados["Grupo"] == grupo]
        linhas = ""
        for m in marcas:
            sub = bloco[bloco["_marca"] == m]
            if sub.empty and m not in STATUS_MARCAS_ORDEM:
                continue
            nome = RESUMO_ROTULOS.get(m, m.title()).upper()
            unidades = "<br>".join(html.escape(u) for u in sub.sort_values("Unidade")["Unidade"])
            zero = " zero" if sub.empty else ""
            linhas += (
                f"<div class='pn-row'><div class='pn-marca'><b>{html.escape(nome)}</b>"
                f"<span class='pn-pill{zero}'>{len(sub)}</span></div><div class='pn-units'>{unidades}</div></div>"
            )
        colunas += (
            f"<div class='pn-col'><div class='pn-head' style='background:{cor};'><span class='ico'>{icone}</span>"
            f"<span>{html.escape(grupo.upper())}</span></div><div class='pn-body'>{linhas}</div>"
            f"<div class='pn-foot'><span>Total: {len(bloco)}</span></div></div>"
        )
    return f"{css}<div class='pn-titulo'><span>{html.escape(titulo)}</span></div><div class='pn-grid'>{colunas}</div>"


# =========================================================
# REALIZADOS - classificacao do CAPEX
# =========================================================
def classificar_capex(valor):
    """Entregue = Enviado / Em acompanhamento; Não se aplica; demais (inclui vazio) = Não entregue."""
    t = normalizar_texto(valor)
    if t.startswith("ENVIADO") or t.startswith("EM ACOMPANHAMENTO"):
        return "Entregue"
    if "NAO SE APLICA" in t:
        return "Não se aplica"
    return "Não entregue"


def pct_capex(entregue, nao_entregue):
    base = entregue + nao_entregue
    return f"{entregue / base:.0%}" if base else "—"


def card_html(titulo, valor, subtitulo, cor):
    return f"""
    <div style="background:white;border-radius:16px;padding:18px 20px;border-top:6px solid {cor};
                box-shadow:0 2px 10px rgba(0,0,0,0.07);min-height:122px;">
        <div style="font-size:13px;color:#666;font-weight:700;letter-spacing:.4px;">{titulo}</div>
        <div style="font-size:36px;color:{DARK};font-weight:800;line-height:1.15;margin-top:5px;">{valor}</div>
        <div style="font-size:12px;color:#777;margin-top:5px;">{subtitulo}</div>
    </div>
    """


def grafico_vazio(texto):
    fig = go.Figure()
    fig.add_annotation(text=texto, x=.5, y=.5, showarrow=False, font=dict(size=16, color="#777"))
    fig.update_xaxes(visible=False)
    fig.update_yaxes(visible=False)
    fig.update_layout(height=340, margin=dict(l=10, r=10, t=10, b=10), paper_bgcolor="white", plot_bgcolor="white")
    return fig


# =========================================================
# ESTILO
# =========================================================
st.markdown(f"""
<style>
.stApp {{ background: linear-gradient(180deg,#FFF8F1 0,#F7F7F7 260px); }}
.block-container {{ padding-top: 1rem; padding-bottom: 2.5rem; max-width: 1500px; }}
h1,h2,h3 {{ color: {DARK}; letter-spacing:-0.02em; }}
[data-testid="stSidebar"] {{ background:#FFFFFF; border-right:1px solid #ECECEC; }}
[data-testid="stTabs"] button {{ font-weight:700; }}
div[data-testid="stDataFrame"] {{ border-radius:14px; overflow:hidden; box-shadow:0 2px 12px rgba(0,0,0,.05); }}
.section-note {{ color:#737373;font-size:12px;margin-top:-8px;margin-bottom:10px; }}
.source-pill {{display:inline-block;background:#fff;border:1px solid #e8e8e8;border-radius:20px;padding:6px 12px;color:#555;font-size:12px;}}
</style>
""", unsafe_allow_html=True)

logo_path = Path(__file__).parent / LOGO_ARQUIVO
head_logo, head_title = st.columns([1.15, 4], vertical_alignment="center")
with head_logo:
    if logo_path.exists():
        # Usa exatamente o arquivo enviado pelo usuário; nenhuma logo é recriada por HTML/CSS.
        st.image(str(logo_path), use_container_width=True)
    else:
        st.warning(f"Logo não encontrada: {LOGO_ARQUIVO}")
with head_title:
    st.markdown(f"""
    <div style="background:{ORANGE};padding:18px 24px;border-radius:18px;margin-bottom:8px;">
      <div style="font-size:13px;color:white;font-weight:700;letter-spacing:1.2px;">PRÉ-OP | GESTÃO DE PROJETOS</div>
      <div style="font-size:32px;color:white;font-weight:800;">Dashboard de Projetos 2026</div>
      <div style="font-size:14px;color:white;opacity:.92;">Metas, carteira, risco, prazos e acompanhamento de aberturas</div>
    </div>
    """, unsafe_allow_html=True)

caminho_default = Path(__file__).parent / ARQUIVO_PADRAO
with st.sidebar:
    st.header("Fonte de dados")
    fonte_escolhida = st.radio("Origem", ["SharePoint", "Arquivo local"], index=0)
    st.caption("SharePoint é a fonte padrão. O painel tenta atualizar a base online a cada 1 hora.")
    caminho_digitado = st.text_input("Arquivo local / contingência", value=str(caminho_default))
    caminho_md_digitado = st.text_input("Arquivo local - Marcas digitais", value=str(Path(__file__).parent / ARQUIVO_PADRAO_MD))
    if st.button("🔄 Atualizar dados agora", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

try:
    df_metas, ativos, realizados_tipos, inauguracoes_realizadas, totais_oficiais, geral_raw, previstos_todos, fonte_usada, aviso_fonte = carregar_dados(
        fonte_escolhida, caminho_digitado
    )
except Exception as e:
    st.error(f"Erro ao carregar a planilha: {e}")
    st.stop()

status_col1, status_col2 = st.columns([3, 2])
with status_col1:
    st.markdown(f"<span class='source-pill'>Fonte carregada: <b>{fonte_usada}</b></span>", unsafe_allow_html=True)
with status_col2:
    st.caption(f"Última leitura do painel: {datetime.now().strftime('%d/%m/%Y às %H:%M:%S')}")
if aviso_fonte:
    st.warning(
        "O acesso direto ao SharePoint não foi autenticado pelo Python. O painel está usando o arquivo local como contingência. "
        f"Detalhe: {aviso_fonte}"
    )

# =========================================================
# FILTROS
# =========================================================
marcas_disponiveis = sorted(set(df_metas["Marca"].dropna()) | set(ativos["Marca"].dropna()) | set(realizados_tipos["Marca"].dropna()) | set(previstos_todos["Marca"].dropna()))
tipos_disponiveis = [TIPO_LABELS[t] for t in TIPOS_PROJETO]

with st.sidebar:
    st.divider()
    st.header("Filtros")
    st.caption("Os filtros valem para todas as páginas, exceto a página Resumo, que usa a base completa.")
    marcas_filtro = st.multiselect("Marca", marcas_disponiveis, default=marcas_disponiveis)
    tipos_filtro = st.multiselect("Tipo de projeto", tipos_disponiveis, default=tipos_disponiveis)
    responsaveis = sorted(set(ativos["Responsável"].dropna().astype(str)) | set(previstos_todos["Responsável"].dropna().astype(str))) if "Responsável" in ativos else []
    responsaveis_filtro = st.multiselect("Responsável", responsaveis, default=responsaveis)

metas = df_metas[df_metas["Marca"].isin(marcas_filtro)].copy()
ativos_f = ativos[(ativos["Marca"].isin(marcas_filtro)) & (ativos["Tipo Painel"].isin(tipos_filtro))].copy()
real_f = realizados_tipos[(realizados_tipos["Marca"].isin(marcas_filtro)) & (realizados_tipos["Tipo Painel"].isin(tipos_filtro))].copy()
real_inaug = inauguracoes_realizadas[inauguracoes_realizadas["Marca"].isin(marcas_filtro)].copy()
if responsaveis:
    ativos_f = ativos_f[ativos_f["Responsável"].astype(str).isin(responsaveis_filtro)].copy()

# Todos os projetos previstos (aba Geral, qualquer ano e tipo) com os filtros da barra lateral.
previstos_f = previstos_todos[previstos_todos["Marca"].isin(marcas_filtro)].copy()
if len(tipos_filtro) < len(tipos_disponiveis):
    previstos_f = previstos_f[previstos_f["Tipo Painel"].isin(tipos_filtro)].copy()
if responsaveis and set(responsaveis_filtro) != set(responsaveis):
    previstos_f = previstos_f[previstos_f["Responsável"].astype(str).isin(responsaveis_filtro)].copy()

# =========================================================
# ABAS
# =========================================================
tab_exec, tab_oper, tab_prazos, tab_resumo, tab_status, tab_agenda, tab_md, tab_detalhe = st.tabs([
    "Visão Executiva", "Visão Operacional", "Gestão de Prazos", "Resumo", "Status das Unidades", "Agenda", "Marcas digitais", "Detalhamento"
])

# =========================================================
# VISAO EXECUTIVA - FOCO EM GRAFICOS
# =========================================================
with tab_exec:
    # Orçado total = soma das linhas por marca. Meta = 80% do orçado.
    orcado_total = int(metas["Meta"].sum())
    meta_total = int(round(orcado_total * META_PERCENTUAL))
    realizado_total = int(metas["Realizado"].sum())
    atingimento = pct(realizado_total, meta_total)
    faltam = max(meta_total - realizado_total, 0)
    carteira_inaug = len(ativos_f[ativos_f["Tipo_norm"] == "INAUGURACAO"])
    cobertura = pct(realizado_total + carteira_inaug, meta_total)

    c1, c2, c3, c4, c5 = st.columns(5)
    for col, t, v, s, cor in [
        (c1, "ORÇADO TOTAL", orcado_total, "lojas previstas no orçamento", BLUE),
        (c2, "META 2026", meta_total, "80% do total orçado", ORANGE),
        (c3, "REALIZADO", realizado_total, "inaugurações concluídas", TEAL),
        (c4, "ATINGIMENTO", f"{atingimento:.1%}", "realizado ÷ meta", GOLD),
        (c5, "FALTAM", faltam, "para atingir a meta", PINK),
    ]:
        with col:
            st.markdown(card_html(t, v, s, cor), unsafe_allow_html=True)

    st.write("")
    left, right = st.columns([0.9, 1.4])
    with left:
        st.subheader("Atingimento da meta")
        gauge = go.Figure(go.Indicator(
            mode="gauge+number+delta",
            value=atingimento * 100,
            number={"suffix": "%", "valueformat": ".1f"},
            delta={"reference": 100, "relative": False, "suffix": " p.p."},
            gauge={
                "axis": {"range": [0, max(110, atingimento * 100 + 10)]},
                "bar": {"color": ORANGE},
                "steps": [
                    {"range": [0, 70], "color": "#F3F3F3"},
                    {"range": [70, 100], "color": "#FFF0E1"},
                ],
                "threshold": {"line": {"color": GREEN, "width": 4}, "thickness": .8, "value": 100},
            },
            title={"text": f"{realizado_total} realizadas de {meta_total}"},
        ))
        gauge.update_layout(height=360, margin=dict(l=30, r=30, t=60, b=20), paper_bgcolor="white")
        st.plotly_chart(gauge, use_container_width=True)
        st.caption(f"Cobertura com a carteira ativa de inaugurações: {cobertura:.1%}")

    with right:
        st.subheader("Orçado x realizado por marca")
        plot_df = metas.rename(columns={"Meta": "Orçado"}).melt(id_vars="Marca", value_vars=["Orçado", "Realizado"], var_name="Indicador", value_name="Quantidade")
        fig = px.bar(
            plot_df, x="Marca", y="Quantidade", color="Indicador", barmode="group", text_auto=True,
            color_discrete_map={"Orçado": "#C9C9C9", "Realizado": ORANGE}
        )
        fig.update_layout(height=360, margin=dict(l=10, r=10, t=10, b=10), plot_bgcolor="white", paper_bgcolor="white",
                          legend_title_text="", xaxis_title="", yaxis_title="Lojas")
        fig.update_traces(textposition="outside")
        st.plotly_chart(fig, use_container_width=True)

    c1, c2 = st.columns(2)
    with c1:
        st.subheader("Carteira ativa por tipo de projeto")
        tipo_counts = ativos_f["Tipo Painel"].value_counts().reindex(tipos_disponiveis, fill_value=0).reset_index()
        tipo_counts.columns = ["Tipo", "Quantidade"]
        tipo_counts = tipo_counts[tipo_counts["Quantidade"] > 0]
        if not tipo_counts.empty:
            fig = px.pie(tipo_counts, names="Tipo", values="Quantidade", hole=.55, color="Tipo", color_discrete_map=TIPO_COLORS)
            fig.update_traces(textposition="inside", textinfo="percent+label")
            fig.update_layout(height=390, margin=dict(l=10, r=10, t=10, b=10), legend_title_text="")
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.plotly_chart(grafico_vazio("Sem projetos ativos nos filtros selecionados"), use_container_width=True)

    with c2:
        st.subheader("Risco da carteira")
        risco_counts = ativos_f.get("Risco_norm", pd.Series(index=ativos_f.index, dtype=str)).value_counts().reindex(RISCO_ORDER, fill_value=0)
        rd = risco_counts.rename_axis("Risco").reset_index(name="Quantidade")
        fig = px.bar(rd, x="Risco", y="Quantidade", text_auto=True, color="Risco", color_discrete_map=RISCO_COLORS)
        fig.update_layout(height=390, showlegend=False, plot_bgcolor="white", paper_bgcolor="white", xaxis_title="", yaxis_title="Projetos")
        fig.update_traces(textposition="outside")
        st.plotly_chart(fig, use_container_width=True)

    st.subheader("Cobertura da meta por marca")
    pipe_inaug = ativos_f[ativos_f["Tipo_norm"] == "INAUGURACAO"].groupby("Marca").size().rename("Pipeline ativo")
    cobertura_df = metas[["Marca", "Meta", "Realizado"]].merge(pipe_inaug, on="Marca", how="left")
    cobertura_df["Pipeline ativo"] = cobertura_df["Pipeline ativo"].fillna(0).astype(int)
    cobertura_df["Cobertura projetada"] = cobertura_df["Realizado"] + cobertura_df["Pipeline ativo"]
    cob_melt = cobertura_df.melt(
        id_vars="Marca", value_vars=["Meta", "Realizado", "Cobertura projetada"], var_name="Indicador", value_name="Quantidade"
    )
    fig = px.bar(
        cob_melt, x="Marca", y="Quantidade", color="Indicador", barmode="group", text_auto=True,
        color_discrete_map={"Meta": "#C9C9C9", "Realizado": ORANGE, "Cobertura projetada": TEAL}
    )
    fig.update_layout(height=410, plot_bgcolor="white", paper_bgcolor="white", legend_title_text="", xaxis_title="", yaxis_title="Lojas")
    st.plotly_chart(fig, use_container_width=True)

# =========================================================
# VISAO OPERACIONAL - TODOS OS TIPOS DE PROJETO
# =========================================================
with tab_oper:
    st.subheader("Carteira operacional 2026")
    st.markdown("<div class='section-note'>Inclui Inauguração, Reforma, Repasse, Mudança de Ponto, Virada Digital e Migração.</div>", unsafe_allow_html=True)

    tipo_counts = ativos_f["Tipo Painel"].value_counts().reindex(tipos_disponiveis, fill_value=0)
    cols = st.columns(3)
    for i, tipo in enumerate(tipos_disponiveis):
        with cols[i % 3]:
            st.markdown(card_html(tipo.upper(), int(tipo_counts[tipo]), "projetos previstos em 2026", TIPO_COLORS[tipo]), unsafe_allow_html=True)

    st.write("")
    st.subheader("Etapa por tipo de projeto")
    st.markdown("<div class='section-note'>Todos os projetos previstos da aba Geral, coloridos pela Etapa (coluna N).</div>", unsafe_allow_html=True)
    tipos_ordem = tipos_disponiveis + sorted(t for t in previstos_f["Tipo Painel"].unique() if t not in tipos_disponiveis)
    if not previstos_f.empty:
        status_tipo = previstos_f.groupby(["Tipo Painel", "Etapa Painel"]).size().reset_index(name="Quantidade")
        fig = px.bar(
            status_tipo, x="Tipo Painel", y="Quantidade", color="Etapa Painel", barmode="stack", text_auto=True,
            category_orders={"Etapa Painel": ETAPA_ORDER, "Tipo Painel": tipos_ordem},
            color_discrete_map=ETAPA_COLORS,
        )
        fig.update_layout(height=430, plot_bgcolor="white", paper_bgcolor="white", legend_title_text="", xaxis_title="", yaxis_title="Projetos")
        st.plotly_chart(fig, use_container_width=True)
    else:
        st.plotly_chart(grafico_vazio("Sem projetos previstos nos filtros selecionados"), use_container_width=True)

    c1, c2 = st.columns(2)
    with c1:
        st.subheader("Risco por tipo")
        st.markdown("<div class='section-note'>Todos os projetos previstos da aba Geral.</div>", unsafe_allow_html=True)
        risco_tipo = previstos_f[previstos_f["Risco_norm"].isin(RISCO_ORDER)].groupby(["Tipo Painel", "Risco_norm"]).size().reset_index(name="Quantidade")
        if not risco_tipo.empty:
            fig = px.bar(
                risco_tipo, x="Tipo Painel", y="Quantidade", color="Risco_norm", barmode="stack", text_auto=True,
                color_discrete_map=RISCO_COLORS, category_orders={"Tipo Painel": tipos_ordem, "Risco_norm": RISCO_ORDER}
            )
            fig.update_layout(height=390, plot_bgcolor="white", paper_bgcolor="white", legend_title_text="", xaxis_title="", yaxis_title="Projetos")
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.plotly_chart(grafico_vazio("Sem informação de risco"), use_container_width=True)

    with c2:
        st.subheader("Projetos por responsável")
        st.markdown("<div class='section-note'>Projetos previstos da aba Geral, por todos os tipos da coluna L.</div>", unsafe_allow_html=True)
        if not previstos_f.empty:
            resp = previstos_f.groupby(["Responsável", "Tipo Painel"]).size().reset_index(name="Projetos")
            ordem_resp = resp.groupby("Responsável")["Projetos"].sum().sort_values().index.tolist()
            fig = px.bar(
                resp, x="Projetos", y="Responsável", color="Tipo Painel", orientation="h", barmode="stack", text_auto=True,
                category_orders={"Responsável": ordem_resp, "Tipo Painel": tipos_ordem},
                color_discrete_map=TIPO_COLORS,
            )
            fig.update_layout(height=max(390, 36 * len(ordem_resp) + 100), plot_bgcolor="white", paper_bgcolor="white",
                              legend_title_text="", xaxis_title="Projetos", yaxis_title="")
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.plotly_chart(grafico_vazio("Sem informação de responsável"), use_container_width=True)

# =========================================================
# GESTAO DE PRAZOS
# =========================================================
with tab_prazos:
    st.subheader("Gestão de Prazos")
    st.markdown(
        "<div class='section-note'><b>Base do cálculo:</b> Prazo Planejado = Data Contrato − Passagem de bastão | "
        "Tempo Real = Data Realizada − Passagem de bastão | Desvio = Data Realizada − Data Contrato | "
        "Idade ativa = Hoje − Data Contrato.</div>",
        unsafe_allow_html=True,
    )

    prazo_planejado = ativos_f["Prazo Planejado (dias)"].dropna()
    prazo_medio = prazo_planejado.mean() if not prazo_planejado.empty else 0
    dias_consumidos = ativos_f["Dias Consumidos"].dropna()
    idade_media = dias_consumidos.mean() if not dias_consumidos.empty else 0
    realizados_validos = real_f[real_f["Desvio do prazo (dias)"].notna()].copy()
    aderencia = pct(int(realizados_validos["No Prazo"].sum()), len(realizados_validos))
    atrasados = realizados_validos[realizados_validos["Desvio do prazo (dias)"] > 0]
    atraso_medio = atrasados["Desvio do prazo (dias)"].mean() if not atrasados.empty else 0
    tempo_real = real_f["Tempo Real (dias)"].dropna()
    tempo_real_medio = tempo_real.mean() if not tempo_real.empty else 0

    c1, c2, c3, c4, c5 = st.columns(5)
    prazo_cards = [
        (c1, "PRAZO PLANEJADO MÉDIO", f"{prazo_medio:.0f} dias", "Passagem de bastão → Data Contrato", BLUE),
        (c2, "TEMPO REAL MÉDIO", f"{tempo_real_medio:.0f} dias", "Passagem de bastão → Data Realizada", ORANGE),
        (c3, "IDADE MÉDIA ATIVA", f"{idade_media:.0f} dias", "Data Contrato → hoje", TEAL),
        (c4, "ADERÊNCIA AO PRAZO", f"{aderencia:.1%}", "Data Realizada ≤ Data Contrato", GREEN if aderencia >= .8 else GOLD),
        (c5, "ATRASO MÉDIO", f"{atraso_medio:.0f} dias", "somente projetos atrasados", RED if atraso_medio > 0 else GREEN),
    ]
    for col, t, v, s, cor in prazo_cards:
        with col:
            st.markdown(card_html(t, v, s, cor), unsafe_allow_html=True)

    st.write("")
    # ---------- Inaugurações: idade dos ativos e tempo médio por marca ----------
    st.divider()
    st.subheader("Inaugurações: idade dos projetos ativos")
    st.markdown(
        "<div class='section-note'>Todos os projetos <b>previstos</b> do tipo Inauguração (qualquer ano). "
        "Idade = hoje − Passagem de bastão. O losango marca o prazo planejado (Data Contrato − Passagem de bastão): "
        "barra verde = dentro do prazo, vermelha = acima do prazo, cinza = sem Data Contrato válida.</div>",
        unsafe_allow_html=True,
    )
    hoje_ref = pd.Timestamp.today().normalize()
    idade_base = previstos_f[previstos_f["Tipo_norm"] == "INAUGURACAO"].copy()
    idade_base["Idade (dias)"] = (hoje_ref - idade_base["Passagem de bastão"]).dt.days
    total_inaug_prev = len(idade_base)
    idade_base = idade_base[idade_base["Idade (dias)"].notna() & (idade_base["Idade (dias)"] >= 0)].copy()
    # Prazo planejado = Data Contrato - Passagem de bastão (ignora datas ausentes ou invertidas).
    idade_base["Prazo planejado (dias)"] = (idade_base["Data Contrato"] - idade_base["Passagem de bastão"]).dt.days
    idade_base.loc[~(idade_base["Prazo planejado (dias)"] > 0), "Prazo planejado (dias)"] = float("nan")
    idade_base["Situação"] = "Sem prazo planejado"
    com_prazo = idade_base["Prazo planejado (dias)"].notna()
    idade_base.loc[com_prazo & (idade_base["Idade (dias)"] <= idade_base["Prazo planejado (dias)"]), "Situação"] = "Dentro do prazo"
    idade_base.loc[com_prazo & (idade_base["Idade (dias)"] > idade_base["Prazo planejado (dias)"]), "Situação"] = "Acima do prazo"
    if not idade_base.empty:
        idade_base = idade_base.sort_values("Idade (dias)")
        ordem_y = idade_base["Restaurante"].tolist()
        cores_situacao = {"Dentro do prazo": GREEN, "Acima do prazo": RED, "Sem prazo planejado": "#C9C9C9"}
        fig = go.Figure()
        for situacao, cor in cores_situacao.items():
            bloco = idade_base[idade_base["Situação"] == situacao]
            if bloco.empty:
                continue
            fig.add_trace(go.Bar(
                x=bloco["Idade (dias)"], y=bloco["Restaurante"], orientation="h", name=situacao, marker_color=cor,
                text=[f"{int(i)} d" for i in bloco["Idade (dias)"]], textposition="outside",
                customdata=bloco[["Marca", "Etapa Painel", "Responsável", "Prazo planejado (dias)"]].values,
                hovertemplate="<b>%{y}</b><br>Marca: %{customdata[0]}<br>Etapa: %{customdata[1]}<br>"
                              "Responsável: %{customdata[2]}<br>Idade: %{x} dias<br>"
                              "Prazo planejado: %{customdata[3]} dias<extra></extra>",
            ))
        marcador = idade_base[com_prazo.loc[idade_base.index]]
        fig.add_trace(go.Scatter(
            x=marcador["Prazo planejado (dias)"], y=marcador["Restaurante"], mode="markers", name="Prazo planejado",
            marker=dict(symbol="diamond", size=11, color=DARK, line=dict(color="white", width=1)),
            hovertemplate="<b>%{y}</b><br>Prazo planejado: %{x} dias<extra></extra>",
        ))
        fig.update_layout(
            height=max(420, 26 * len(idade_base) + 140), plot_bgcolor="white", paper_bgcolor="white",
            legend_title_text="", xaxis_title="Dias desde a passagem de bastão", yaxis_title="",
            yaxis=dict(categoryorder="array", categoryarray=ordem_y), barmode="overlay",
        )
        st.plotly_chart(fig, use_container_width=True)
        n_acima = int((idade_base["Situação"] == "Acima do prazo").sum())
        n_dentro = int((idade_base["Situação"] == "Dentro do prazo").sum())
        n_sem = int((idade_base["Situação"] == "Sem prazo planejado").sum())
        st.caption(
            f"{len(idade_base)} de {total_inaug_prev} inaugurações previstas têm Passagem de bastão preenchida · "
            f"idade média: {idade_base['Idade (dias)'].mean():.0f} dias · mais antiga: {int(idade_base['Idade (dias)'].max())} dias · "
            f"acima do prazo planejado: {n_acima} · dentro do prazo: {n_dentro} · sem Data Contrato válida: {n_sem}."
        )
    else:
        st.plotly_chart(grafico_vazio("Sem inaugurações previstas com Passagem de bastão"), use_container_width=True)

    st.subheader("Inaugurações: tempo médio por marca")
    st.markdown(
        "<div class='section-note'>Inaugurações realizadas em 2026 (Data Realizada), independente do ano da passagem de bastão. "
        "Tempo = Data Realizada − Passagem de bastão.</div>",
        unsafe_allow_html=True,
    )
    tempo_base = real_f[real_f["Tipo_norm"] == "INAUGURACAO"].copy()
    tempo_base["Tempo Real (dias)"] = pd.to_numeric(tempo_base["Tempo Real (dias)"], errors="coerce")
    total_inaug_real = len(tempo_base)
    tempo_base = tempo_base[tempo_base["Tempo Real (dias)"].notna()]
    if not tempo_base.empty:
        tm = tempo_base.groupby("Marca")["Tempo Real (dias)"].agg(["mean", "count"]).reset_index()
        tm["Tempo médio (dias)"] = tm["mean"].round()
        tm["Rótulo"] = tm.apply(lambda r: f"{r['Tempo médio (dias)']:.0f} dias ({int(r['count'])})", axis=1)
        tm = tm.sort_values("Tempo médio (dias)")
        fig = px.bar(tm, x="Marca", y="Tempo médio (dias)", text="Rótulo", category_orders={"Marca": tm["Marca"].tolist()})
        fig.update_traces(marker_color=ORANGE, textposition="outside")
        fig.update_layout(height=400, plot_bgcolor="white", paper_bgcolor="white", xaxis_title="", yaxis_title="Dias")
        st.plotly_chart(fig, use_container_width=True)
        geral_media = tempo_base["Tempo Real (dias)"].mean()
        st.caption(
            f"{len(tempo_base)} de {total_inaug_real} inaugurações realizadas em 2026 têm Passagem de bastão preenchida · "
            f"média geral: {geral_media:.0f} dias · entre parênteses, a quantidade de projetos de cada marca."
        )
    else:
        st.plotly_chart(grafico_vazio("Sem inaugurações realizadas em 2026 com Passagem de bastão"), use_container_width=True)

# =========================================================
# RESUMO - Acompanhamento de Aberturas
# =========================================================
with tab_resumo:
    st.subheader("Acompanhamento de Aberturas")
    tabela_resumo, total_resumo = calcular_resumo(df_metas, geral_raw)
    st.markdown(html_resumo(tabela_resumo, total_resumo), unsafe_allow_html=True)
    st.markdown(
        "<div class='section-note' style='margin-top:10px;'>"
        "<b>Como é calculado</b> (inaugurações, aba Geral): <b>Meta 2026</b> = orçado da aba Inaugurações 2026 · "
        "<b>Inaugurado</b> = realizadas com Ano Previsto 2026 · "
        "<b>Pausados / Não iniciados</b> = previstas com etapa Pausado ou Aguardando início · "
        "<b>Em andamento 2026 / 2027</b> = demais previstas, pelo ano previsto (sem ano: em Execução/Finalização contam como 2026, "
        "as outras como 2027) · <b>Projeção 2026</b> = Inaugurado + Em andamento 2026 · seta = Projeção − Meta. "
        "Esta página não usa os filtros da barra lateral."
        "</div>",
        unsafe_allow_html=True,
    )

# =========================================================
# AGENDA - proximas inauguracoes (mes vigente + 2 meses)
# =========================================================
MESES_PT = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
            "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]


def limpar_farol(valor):
    """Devolve o farol da coluna V; ignora vazios e erros do Excel (#REF!)."""
    if pd.isna(valor):
        return ""
    txt = str(valor).strip()
    return "" if txt.startswith("#") or txt.lower() == "nan" else txt


def coluna_comite(df: pd.DataFrame):
    """Coluna "⚠️ COMITÊ" da aba Geral (coluna W). Procura pelo título; se não achar, usa a posição W."""
    for c in df.columns:
        if "COMITE" in normalizar_texto(c):
            return c
    return df.columns[22] if len(df.columns) > 22 else None


def blocos_por_marca(df: pd.DataFrame):
    """Divide o DataFrame por marca, na ordem do painel (marcas extras ao final)."""
    chaves = df["Marca"].map(chave_marca)
    extras = sorted(m for m in chaves.unique() if m and m not in STATUS_MARCAS_ORDEM)
    for m in STATUS_MARCAS_ORDEM + extras:
        sub = df[chaves == m]
        if not sub.empty:
            yield RESUMO_ROTULOS.get(m, m.title()), sub


def html_realizados(sub: pd.DataFrame) -> str:
    """Mesmo modelo da agenda: Data de realização - Unidade - CAPEX - Observação."""
    selo = {"Entregue": ("✅ Entregue", GREEN), "Não entregue": ("❌ Não entregue", RED), "Não se aplica": ("➖ Não se aplica", "#888")}
    cab = "".join(
        f"<th style='text-align:{al};padding:8px 10px;font-size:12px;color:#555;border-bottom:2px solid {ORANGE};white-space:nowrap;'>{t}</th>"
        for t, al in [("Data de realização", "left"), ("Unidade", "left"), ("CAPEX", "left"), ("Observação", "left")]
    )
    linhas = ""
    for _, r in sub.iterrows():
        texto, cor = selo[r["CAPEX"]]
        detalhe = "" if pd.isna(r.get("Capex")) else f"<div style='font-size:11px;color:#888;font-weight:500;'>{html.escape(str(r['Capex']).strip())}</div>"
        obs = html.escape("" if pd.isna(r.get("Comentários")) else str(r.get("Comentários")).strip())
        linhas += (
            "<tr style='border-bottom:1px solid #F0F0F0;vertical-align:top;'>"
            f"<td style='padding:9px 10px;white-space:nowrap;font-weight:700;color:{DARK};'>{r['Data Realizada'].strftime('%d/%m/%Y')}</td>"
            f"<td style='padding:9px 10px;font-weight:700;color:{DARK};min-width:220px;'>{html.escape(str(r['Restaurante']))}"
            f"<div style='font-size:11px;color:#888;font-weight:600;'>{html.escape(str(r['Tipo Painel']))}</div></td>"
            f"<td style='padding:9px 10px;color:{cor};font-weight:800;white-space:nowrap;'>{texto}{detalhe}</td>"
            f"<td style='padding:9px 10px;color:#444;font-size:13px;line-height:1.35;'>{obs}</td></tr>"
        )
    return (
        "<div style='background:white;border-radius:14px;padding:6px 10px;box-shadow:0 2px 10px rgba(0,0,0,.06);margin-bottom:14px;overflow-x:auto;'>"
        f"<table style='width:100%;border-collapse:collapse;'><thead><tr>{cab}</tr></thead><tbody>{linhas}</tbody></table></div>"
    )


def titulo_bloco(texto, qtd, cor=DARK, tamanho=17):
    return (f"<div style='margin:10px 0 6px 2px;font-size:{tamanho}px;font-weight:800;color:{cor};'>"
            f"{html.escape(texto)} <span style='font-size:13px;color:#777;font-weight:600;'>· {qtd}</span></div>")


def html_agenda(sub: pd.DataFrame, hoje: pd.Timestamp, mostrar_tipo: bool = False, extra_col=None, extra_titulo: str = "") -> str:
    """Tabela: Data prevista - Unidade - Farol - Observação."""
    cab = "".join(
        f"<th style='text-align:{al};padding:8px 10px;font-size:12px;color:#555;border-bottom:2px solid {ORANGE};"
        f"white-space:nowrap;'>{t}</th>"
        for t, al in [("Data prevista", "left"), ("Unidade", "left"), ("Farol", "center"), ("Observação", "left")]
        + ([(extra_titulo, "left")] if extra_col else [])
    )
    linhas = ""
    for _, r in sub.iterrows():
        tem_data = pd.notna(r["Data Prevista"])
        atrasada = tem_data and r["Data Prevista"] < hoje
        texto_data = r["Data Prevista"].strftime("%d/%m/%Y") if tem_data else "Sem data"
        tipo_txt = (f"<div style='font-size:11px;color:#888;font-weight:600;'>{html.escape(str(r['Tipo Painel']))}</div>"
                    if mostrar_tipo else "")
        cor_data = f"color:{RED};font-weight:800;" if atrasada else (f"color:{DARK};font-weight:700;" if tem_data else "color:#999;font-weight:600;")
        farol = html.escape(limpar_farol(r.get("FAROL RISCOS")))
        obs = html.escape("" if pd.isna(r.get("Comentários")) else str(r.get("Comentários")).strip())
        celula_extra = ""
        if extra_col:
            txt_extra = html.escape("" if pd.isna(r.get(extra_col)) else str(r.get(extra_col)).strip()).replace("\n", "<br>")
            celula_extra = (f"<td style='padding:9px 10px;color:#7A1F1F;background:#FFF1F1;font-size:13px;font-weight:600;"
                            f"line-height:1.35;min-width:260px;border-left:3px solid {RED};'>{txt_extra}</td>")
        linhas += (
            "<tr style='border-bottom:1px solid #F0F0F0;vertical-align:top;'>"
            f"<td style='padding:9px 10px;white-space:nowrap;{cor_data}'>{texto_data}</td>"
            f"<td style='padding:9px 10px;font-weight:700;color:{DARK};min-width:220px;'>{html.escape(str(r['Restaurante']))}{tipo_txt}</td>"
            f"<td style='padding:9px 10px;text-align:center;font-size:18px;'>{farol}</td>"
            f"<td style='padding:9px 10px;color:#444;font-size:13px;line-height:1.35;'>{obs}</td>"
            f"{celula_extra}"
            "</tr>"
        )
    return (
        "<div style='background:white;border-radius:14px;padding:6px 10px;box-shadow:0 2px 10px rgba(0,0,0,.06);margin-bottom:14px;overflow-x:auto;'>"
        f"<table style='width:100%;border-collapse:collapse;'><thead><tr>{cab}</tr></thead><tbody>{linhas}</tbody></table></div>"
    )


# =========================================================
# AGENDA - exportação completa (PDF / Excel)
# =========================================================
AG_SITUACOES = ["Em andamento (previstos)", "Realizados em 2026"]
AG_FAROL_TXT = {"🔴": "Vermelho", "🟡": "Amarelo", "🟢": "Verde", "🟠": "Laranja"}


def rotulo_marca(valor) -> str:
    return RESUMO_ROTULOS.get(chave_marca(valor), str(valor).strip().title())


def opcoes_marca(*dfs):
    """Marcas presentes nas bases, na ordem do painel (extras ao final). Retorna lista de (chave, rótulo)."""
    chaves = set()
    for d in dfs:
        if d is not None and not d.empty:
            chaves |= {chave_marca(m) for m in d["Marca"].dropna()}
    chaves.discard("")
    ordem = [m for m in STATUS_MARCAS_ORDEM if m in chaves] + sorted(chaves - set(STATUS_MARCAS_ORDEM))
    return [(m, RESUMO_ROTULOS.get(m, m.title())) for m in ordem]


def montar_exportacao_agenda(previstos: pd.DataFrame, realizados: pd.DataFrame, situacoes: list, chaves_marca: list) -> pd.DataFrame:
    """Base única (todos os meses) com Situação, Marca, Tipo, Data, Unidade, Farol, CAPEX e Observação."""
    partes = []

    def obs_de(d):
        return d["Comentários"].map(lambda v: "" if pd.isna(v) else str(v).strip()) if "Comentários" in d else ""

    if AG_SITUACOES[0] in situacoes and previstos is not None and not previstos.empty:
        p = previstos.copy()
        p["Data Prevista"] = pd.to_datetime(p["Data Prevista"], errors="coerce")
        partes.append(pd.DataFrame({
            "Situação": "Em andamento", "_marca": p["Marca"].map(chave_marca), "Marca": p["Marca"].map(rotulo_marca),
            "Tipo": p["Tipo Painel"].astype(str), "Data": p["Data Prevista"], "Unidade": p["Restaurante"].astype(str).str.strip(),
            "Farol": p["FAROL RISCOS"].map(limpar_farol) if "FAROL RISCOS" in p else "", "CAPEX": "", "Observação": obs_de(p),
        }))
    if AG_SITUACOES[1] in situacoes and realizados is not None and not realizados.empty:
        r = realizados[realizados["Data Realizada"].notna()].copy()
        if not r.empty:
            partes.append(pd.DataFrame({
                "Situação": "Realizado", "_marca": r["Marca"].map(chave_marca), "Marca": r["Marca"].map(rotulo_marca),
                "Tipo": r["Tipo Painel"].astype(str), "Data": pd.to_datetime(r["Data Realizada"], errors="coerce"),
                "Unidade": r["Restaurante"].astype(str).str.strip(), "Farol": "",
                "CAPEX": r["Capex"].map(classificar_capex) if "Capex" in r else "Não entregue", "Observação": obs_de(r),
            }))
    if not partes:
        return pd.DataFrame(columns=["Situação", "_marca", "Marca", "Tipo", "Data", "Unidade", "Farol", "CAPEX", "Observação"])
    df = pd.concat(partes, ignore_index=True)
    if chaves_marca:
        df = df[df["_marca"].isin(chaves_marca)]
    ordem = {m: i for i, m in enumerate(STATUS_MARCAS_ORDEM)}
    df["_o"] = df["_marca"].map(lambda m: ordem.get(m, 99))
    df["_s"] = df["Situação"].map({"Em andamento": 0, "Realizado": 1})
    return df.sort_values(["_o", "Marca", "_s", "Data", "Tipo", "Unidade"], na_position="last").drop(columns=["_o", "_s"]).reset_index(drop=True)


def excel_agenda(df: pd.DataFrame) -> bytes:
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    saida = BytesIO()
    ex = df.drop(columns=["_marca"]).copy()
    ex["Mês"] = ex["Data"].map(lambda d: "Sem data" if pd.isna(d) else f"{MESES_PT[d.month - 1]}/{d.year}")
    ex["Data"] = ex["Data"].dt.strftime("%d/%m/%Y").fillna("")
    ex["Farol"] = ex["Farol"].map(lambda f: AG_FAROL_TXT.get(f, f))
    ex = ex[["Marca", "Situação", "Mês", "Data", "Tipo", "Unidade", "Farol", "CAPEX", "Observação"]]
    with pd.ExcelWriter(saida, engine="openpyxl") as w:
        ex.to_excel(w, sheet_name="Agenda", index=False)
        ws = w.sheets["Agenda"]
        for c in ws[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="FDE7D2")
        for i, col in enumerate(ex.columns, 1):
            largura = min(70, max(len(str(col)), *(len(str(v)) for v in ex[col])) + 2) if len(ex) else len(str(col)) + 2
            ws.column_dimensions[get_column_letter(i)].width = largura
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    return saida.getvalue()


def pdf_agenda(df: pd.DataFrame, hoje: pd.Timestamp, fonte: str) -> bytes:
    """PDF da agenda completa: uma marca por página; em andamento e realizados, agrupados por mês."""
    from xml.sax.saxutils import escape
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    laranja, escuro, cinza = colors.HexColor(ORANGE), colors.HexColor(DARK), colors.HexColor("#666666")
    base = getSampleStyleSheet()
    h1 = ParagraphStyle("h1", parent=base["Heading1"], textColor=escuro, fontSize=18, spaceAfter=4)
    h2 = ParagraphStyle("h2", parent=base["Heading2"], textColor=laranja, fontSize=13, spaceBefore=10, spaceAfter=4)
    h3 = ParagraphStyle("h3", parent=base["Heading3"], textColor=escuro, fontSize=10.5, spaceBefore=6, spaceAfter=3)
    nota = ParagraphStyle("nota", parent=base["Normal"], textColor=cinza, fontSize=8.5, leading=11)
    cel = ParagraphStyle("cel", parent=base["Normal"], fontSize=8, leading=10)
    cores_farol = {"Vermelho": "#C93C3C", "Amarelo": "#B8860B", "Verde": "#2E8B57", "Laranja": "#D9730D"}
    cores_capex = {"Entregue": "#2E8B57", "Não entregue": "#C93C3C", "Não se aplica": "#888888"}

    def tabela(cab, linhas, larguras):
        dados = [[Paragraph(f"<b>{escape(c)}</b>", cel) for c in cab]] + linhas
        t = Table(dados, colWidths=larguras, repeatRows=1)
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#FDE7D2")), ("LINEBELOW", (0, 0), (-1, 0), 1, laranja),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#FAFAFA")]),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#DDDDDD")), ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        return t

    def p(txt, cor=None, negrito=False):
        txt = escape(str(txt))
        if negrito:
            txt = f"<b>{txt}</b>"
        return Paragraph(f'<font color="{cor}">{txt}</font>' if cor else txt, cel)

    def mes_rotulo(d):
        return "Sem previsão definida" if pd.isna(d) else f"{MESES_PT[d.month - 1]}/{d.year}"

    buf = BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=1.4 * cm, rightMargin=1.4 * cm, topMargin=1.3 * cm, bottomMargin=1.3 * cm,
                            title="Agenda de projetos", author="Grupo Trigo - Pré-Op")
    L = landscape(A4)[0] - 2.8 * cm
    hist = []
    marcas = list(dict.fromkeys(df["Marca"])) if len(df) else []
    for n, marca in enumerate(marcas):
        if n:
            hist.append(PageBreak())
        dm = df[df["Marca"] == marca]
        hist += [Paragraph(f"Agenda de projetos - {escape(marca)}", h1),
                 Paragraph(f"Posição em {hoje:%d/%m/%Y}. Todos os meses. Fonte: {escape(fonte)}. "
                           "Datas em vermelho: previsão já passou e o projeto ainda não foi realizado.", nota)]
        for situacao, titulo in [("Em andamento", "Em andamento (previstos)"), ("Realizado", "Realizados em 2026")]:
            ds = dm[dm["Situação"] == situacao]
            if ds.empty:
                continue
            hist.append(Paragraph(f"{titulo} ({len(ds)})", h2))
            ds = ds.assign(_per=ds["Data"].dt.to_period("M"))
            periodos = sorted(ds["_per"].dropna().unique()) + ([None] if ds["_per"].isna().any() else [])
            for per in periodos:
                dp = ds[ds["_per"].isna()] if per is None else ds[ds["_per"] == per]
                nome = "Sem previsão definida" if per is None else f"{MESES_PT[per.month - 1]}/{per.year}"
                hist.append(Paragraph(f"{nome} ({len(dp)})", h3))
                linhas = []
                for _, x in dp.iterrows():
                    atrasada = situacao == "Em andamento" and pd.notna(x["Data"]) and x["Data"] < hoje
                    data_txt = "Sem data" if pd.isna(x["Data"]) else x["Data"].strftime("%d/%m/%Y")
                    if situacao == "Em andamento":
                        farol = AG_FAROL_TXT.get(x["Farol"], x["Farol"])
                        linhas.append([p(data_txt, "#C93C3C" if atrasada else None, atrasada), p(x["Unidade"], negrito=True), p(x["Tipo"]),
                                       p(farol, cores_farol.get(farol), True), p(x["Observação"])])
                    else:
                        linhas.append([p(data_txt), p(x["Unidade"], negrito=True), p(x["Tipo"]),
                                       p(x["CAPEX"], cores_capex.get(x["CAPEX"]), True), p(x["Observação"])])
                cab = ["Data prevista" if situacao == "Em andamento" else "Data de realização", "Unidade", "Tipo",
                       "Farol" if situacao == "Em andamento" else "CAPEX", "Observação"]
                hist.append(tabela(cab, linhas, [L * .10, L * .27, L * .10, L * .09, L * .44]))

    def rodape(canvas, d):
        canvas.saveState()
        canvas.setFont("Helvetica", 7.5)
        canvas.setFillColor(cinza)
        canvas.drawString(1.4 * cm, 0.7 * cm, "Grupo Trigo - Pré-Op | Agenda de projetos")
        canvas.drawRightString(landscape(A4)[0] - 1.4 * cm, 0.7 * cm, f"Página {d.page}")
        canvas.restoreState()

    doc.build(hist or [Paragraph("Sem dados para exportar com os filtros escolhidos.", base["Normal"])], onFirstPage=rodape, onLaterPages=rodape)
    return buf.getvalue()


# =========================================================
# STATUS DAS UNIDADES - painel por Etapa (aba Geral, coluna Etapa)
# =========================================================
with tab_status:
    st.subheader("Painel de Status das Unidades")
    st.markdown(
        "<div class='section-note'>Projetos <b>previstos</b> da aba Geral classificados pela coluna Etapa: "
        "Em projeto = Planejamento · Em obra = Execução · Em finalização = Finalização · "
        "Parados / Não iniciados = Pausado + Aguardando início. Segue os filtros da barra lateral.</div>",
        unsafe_allow_html=True,
    )
    tipos_painel = ["Inauguração", "Todos os tipos"] + [t for t in tipos_disponiveis if t != "Inauguração"]
    tipo_painel = st.radio("Tipo de projeto", tipos_painel, horizontal=True, key="status_tipo_painel")
    base_painel = previstos_f if tipo_painel == "Todos os tipos" else previstos_f[previstos_f["Tipo Painel"] == tipo_painel]
    dados_painel, info_painel = preparar_status_unidades(base_painel, mostrar_tipo=(tipo_painel == "Todos os tipos"))
    titulo_painel = "PROJETOS EM ANDAMENTO" if tipo_painel == "Todos os tipos" else f"{tipo_painel.upper()}: EM ANDAMENTO"
    st.markdown(html_status_painel(dados_painel, titulo_painel), unsafe_allow_html=True)
    st.caption(
        f"{len(dados_painel)} unidades classificadas de {info_painel['previstos']} projetos previstos · "
        f"{info_painel['duplicadas']} duplicidade(s) de unidade consolidada(s) (prevalece a etapa mais avançada) · "
        f"{len(info_painel['sem_etapa'])} sem etapa informada (não classificados)."
    )
    if info_painel["sem_etapa"]:
        with st.expander("Projetos previstos sem etapa informada"):
            for item in info_painel["sem_etapa"]:
                st.write(f"• {item}")

# =========================================================
# AGENDA - proximas inauguracoes, demais unidades e realizados 2026
# =========================================================
with tab_agenda:
    hoje_ag = pd.Timestamp.today().normalize()
    periodo_ini = hoje_ag.to_period("M")
    meses_ag = [periodo_ini + i for i in range(3)]
    janela_ini = periodo_ini.start_time
    janela_fim = meses_ag[-1].end_time
    ag_base = previstos_f.copy()
    ag_base["Data Prevista"] = pd.to_datetime(ag_base["Data Prevista"], errors="coerce")
    tipos_ag = tipos_disponiveis + sorted(t for t in ag_base["Tipo Painel"].unique() if t not in tipos_disponiveis)

    # ---------- Exportação completa da agenda (todos os meses) ----------
    with st.expander("📥 Exportar agenda completa (todos os meses) em PDF ou Excel"):
        st.caption("Reúne todas as unidades, de todos os meses, e segue os filtros da barra lateral. "
                   "Escolha abaixo as marcas, o tipo de projeto e a situação (em andamento e/ou realizados em 2026).")
        base_marcas = opcoes_marca(ag_base, real_f)
        ex1, ex2, ex3 = st.columns(3)
        sel_marcas_ag = ex1.multiselect("Marcas", [k for k, _ in base_marcas], default=[], placeholder="Todas as marcas",
                                        format_func=lambda k: dict(base_marcas).get(k, k), key="ag_exp_marcas")
        tipos_exp = [t for t in tipos_ag if t in set(ag_base["Tipo Painel"]) | set(real_f["Tipo Painel"])]
        sel_tipos_ag = ex2.multiselect("Tipo de projeto", tipos_exp, default=[], placeholder="Todos os tipos", key="ag_exp_tipos")
        sel_sit_ag = ex3.multiselect("Situação", AG_SITUACOES, default=AG_SITUACOES, key="ag_exp_situacao")
        if not sel_sit_ag:
            st.info("Selecione ao menos uma situação.")
        else:
            exp_df = montar_exportacao_agenda(ag_base, real_f, sel_sit_ag, sel_marcas_ag)
            if sel_tipos_ag:
                exp_df = exp_df[exp_df["Tipo"].isin(sel_tipos_ag)].reset_index(drop=True)
            n_and, n_real = int((exp_df["Situação"] == "Em andamento").sum()), int((exp_df["Situação"] == "Realizado").sum())
            st.markdown(f"**{len(exp_df)} unidades na exportação** · {n_and} em andamento · {n_real} realizadas")
            if exp_df.empty:
                st.info("Nenhuma unidade com esses filtros.")
            else:
                nome_arq = f"Agenda_projetos_{hoje_ag:%Y%m%d}"
                b1, b2 = st.columns(2)
                try:
                    b1.download_button("⬇️ Baixar PDF (1 marca por página)", data=pdf_agenda(exp_df, hoje_ag, "planilha de projetos Pré-Op"),
                                       file_name=nome_arq + ".pdf", mime="application/pdf", use_container_width=True, key="ag_exp_pdf")
                except ImportError:
                    b1.error("Para exportar em PDF instale a biblioteca reportlab: pip install reportlab")
                b2.download_button("⬇️ Baixar Excel", data=excel_agenda(exp_df), file_name=nome_arq + ".xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="ag_exp_xlsx")

    sub_atual, sub_real = st.tabs(["Agenda atual", "Realizados em 2026"])

    # ---------- Agenda: mes vigente + 2 meses + demais unidades ----------
    with sub_atual:
        st.subheader("Agenda de próximas inaugurações")
        st.markdown(
            "<div class='section-note'>Projetos <b>previstos</b> da aba Geral, pela Data Prevista, no mês atual e nos 2 meses seguintes, "
            "separados por tipo. A última aba reúne as demais unidades (previsão posterior, anterior ou sem data), por mês e por marca. "
            "Datas em vermelho já passaram e o projeto ainda não foi realizado. Segue os filtros da barra lateral.</div>",
            unsafe_allow_html=True,
        )
        d_prev = ag_base["Data Prevista"]
        na_janela = ag_base[d_prev.between(janela_ini, janela_fim)].copy()
        demais = ag_base[~d_prev.between(janela_ini, janela_fim)].copy()
        na_janela["_periodo"] = na_janela["Data Prevista"].dt.to_period("M")

        # Unidades com a coluna W (⚠️ COMITÊ) preenchida, de qualquer data prevista.
        col_comite = coluna_comite(ag_base)
        if col_comite:
            txt_comite = ag_base[col_comite].map(lambda v: "" if pd.isna(v) else str(v).strip())
            comite = ag_base[txt_comite.ne("") & txt_comite.str.lower().ne("nan")].copy()
        else:
            comite = ag_base.iloc[0:0].copy()

        abas_mes = st.tabs(
            [f":red[**⚠️ COMITÊ ({len(comite)})**]"]
            + [f"{MESES_PT[p.month - 1]}/{p.year} ({int((na_janela['_periodo'] == p).sum())})" for p in meses_ag]
            + [f"Demais unidades ({len(demais)})"]
        )

        with abas_mes[0]:
            st.markdown(
                "<div class='section-note'>Unidades com a coluna <b>⚠️ COMITÊ</b> da aba Geral preenchida, "
                "de qualquer data prevista. A pauta do comitê aparece na última coluna. "
                "Estas unidades também aparecem nas demais abas, conforme a Data Prevista.</div>",
                unsafe_allow_html=True,
            )
            if comite.empty:
                st.info("Nenhuma unidade com a coluna ⚠️ COMITÊ preenchida nos filtros selecionados.")
            else:
                for tipo in tipos_ag:
                    sub = comite[comite["Tipo Painel"] == tipo].sort_values(["Data Prevista", "Restaurante"], na_position="last")
                    if sub.empty:
                        continue
                    st.markdown(titulo_bloco(tipo, len(sub), TIPO_COLORS.get(tipo, DARK)), unsafe_allow_html=True)
                    st.markdown(html_agenda(sub, hoje_ag, extra_col=col_comite, extra_titulo="⚠️ Pauta do comitê"), unsafe_allow_html=True)

        for periodo, aba in zip(meses_ag, abas_mes[1:4]):
            with aba:
                bloco_mes = na_janela[na_janela["_periodo"] == periodo]
                if bloco_mes.empty:
                    st.info("Nenhum projeto previsto para este mês nos filtros selecionados.")
                    continue
                for tipo in tipos_ag:
                    sub = bloco_mes[bloco_mes["Tipo Painel"] == tipo].sort_values(["Data Prevista", "Restaurante"])
                    if sub.empty:
                        continue
                    st.markdown(titulo_bloco(tipo, len(sub), TIPO_COLORS.get(tipo, DARK)), unsafe_allow_html=True)
                    st.markdown(html_agenda(sub, hoje_ag), unsafe_allow_html=True)

        with abas_mes[4]:
            st.markdown(
                f"<div class='section-note'>Previsão fora de {MESES_PT[meses_ag[0].month - 1]}/{meses_ag[0].year} a "
                f"{MESES_PT[meses_ag[-1].month - 1]}/{meses_ag[-1].year} ou ainda sem data definida. "
                f"Conferência: {len(na_janela)} na agenda + {len(demais)} aqui = {len(ag_base)} projetos previstos.</div>",
                unsafe_allow_html=True,
            )
            if demais.empty:
                st.info("Nenhuma unidade fora da agenda atual nos filtros selecionados.")
            else:
                demais["_periodo"] = demais["Data Prevista"].dt.to_period("M")
                periodos_demais = sorted(demais["_periodo"].dropna().unique())
                secoes = [(f"{MESES_PT[p.month - 1]}/{p.year}", demais[demais["_periodo"] == p], p < periodo_ini) for p in periodos_demais]
                sem_data = demais[demais["Data Prevista"].isna()]
                if not sem_data.empty:
                    secoes.append(("Sem previsão definida", sem_data, False))
                for nome_secao, df_secao, anterior in secoes:
                    cor_secao = RED if anterior else (GRAY if nome_secao.startswith("Sem") else BLUE)
                    rotulo = nome_secao + (" · anterior ao mês atual" if anterior else "")
                    st.markdown(titulo_bloco(rotulo, len(df_secao), cor_secao, tamanho=20), unsafe_allow_html=True)
                    for nome_marca, df_marca in blocos_por_marca(df_secao):
                        st.markdown(titulo_bloco(nome_marca.upper(), len(df_marca), DARK, tamanho=15), unsafe_allow_html=True)
                        ordenado = df_marca.sort_values(["Data Prevista", "Tipo Painel", "Restaurante"], na_position="last")
                        st.markdown(html_agenda(ordenado, hoje_ag, mostrar_tipo=True), unsafe_allow_html=True)

    # ---------- Realizados em 2026: lista por mes e por marca ----------
    with sub_real:
        st.subheader("Projetos realizados em 2026")
        st.markdown(
            "<div class='section-note'>Somente projetos com Status <b>Realizado</b> e Data Realizada em 2026 (aba Geral), por mês e por marca. "
            "CAPEX entregue = Enviado ou Em acompanhamento; não entregue = Não enviado, Não preenchido ou vazio. "
            "Segue os filtros de marca e tipo da barra lateral.</div>",
            unsafe_allow_html=True,
        )
        rl = real_f[real_f["Data Realizada"].notna()].copy()
        if rl.empty:
            st.info("Nenhum projeto realizado em 2026 nos filtros selecionados.")
        else:
            rl["Mês"] = rl["Data Realizada"].dt.month
            rl["CAPEX"] = rl["Capex"].map(classificar_capex) if "Capex" in rl.columns else "Não entregue"
            meses_real = sorted(rl["Mês"].unique())
            abas_real = st.tabs([f"{MESES_PT[int(m) - 1]} ({int((rl['Mês'] == m).sum())})" for m in meses_real])
            for m, aba in zip(meses_real, abas_real):
                with aba:
                    bloco_m = rl[rl["Mês"] == m]
                    for nome_marca, df_marca in blocos_por_marca(bloco_m):
                        st.markdown(titulo_bloco(nome_marca.upper(), len(df_marca), DARK, tamanho=16), unsafe_allow_html=True)
                        st.markdown(html_realizados(df_marca.sort_values(["Data Realizada", "Restaurante"])), unsafe_allow_html=True)

# =========================================================
# MARCAS DIGITAIS - em andamento e concluídas em 2026
# =========================================================
with tab_md:
    st.subheader("Marcas digitais")
    agora_md = pd.Timestamp.now()
    ult_att = ultima_atualizacao_md(agora_md)
    prox_att = ult_att + pd.Timedelta(days=7)
    st.markdown(
        f"<div style='background:#FFF3E6;border-left:5px solid {ORANGE};border-radius:10px;padding:10px 16px;margin-bottom:10px;"
        f"color:#444;font-size:14px;'>🗓️ <b>A planilha de origem é atualizada todas as quintas-feiras às 18h.</b> "
        f"Última atualização prevista: <b>{ult_att:%d/%m/%Y} às {ult_att:%Hh}</b> · próxima: <b>{prox_att:%d/%m/%Y} às {prox_att:%Hh}</b>. "
        f"Os números abaixo refletem a planilha na última atualização.</div>",
        unsafe_allow_html=True,
    )
    try:
        md_andamento, md_concl, md_pausadas, md_fonte, md_aviso = carregar_marcas_digitais(fonte_escolhida, caminho_md_digitado)
    except Exception as e:
        st.error(f"Não foi possível carregar a planilha de marcas digitais: {e}")
        md_andamento = None

    if md_andamento is not None:
        if md_aviso:
            st.warning(f"Planilha de marcas digitais: usando o arquivo local, pois o SharePoint não respondeu ({md_aviso}).")
        hoje_md = agora_md.normalize()
        md_andamento = md_andamento.copy()
        md_andamento["Idade (dias)"] = (hoje_md - md_andamento["Data da solicitação"]).dt.days
        md_andamento.loc[md_andamento["Idade (dias)"] < 0, "Idade (dias)"] = pd.NA
        md_andamento["Idade (dias)"] = pd.to_numeric(md_andamento["Idade (dias)"], errors="coerce")
        md_concl = md_concl[md_concl["Data de liberação"].dt.year == ANO].copy()

        maes_md = [m for m in MD_ORDEM_MAE if m in set(md_andamento["Marca mãe"]) | set(md_concl["Marca mãe"])]
        f1, f2 = st.columns(2)
        sel_mae = f1.multiselect("Filtrar por marca mãe", maes_md, default=[], placeholder="Todas as marcas mãe", key="md_filtro_mae")
        if sel_mae:
            md_andamento = md_andamento[md_andamento["Marca mãe"].isin(sel_mae)]
            md_concl = md_concl[md_concl["Marca mãe"].isin(sel_mae)]
        marcas_md = sorted(set(md_andamento["Marca digital"]) | set(md_concl["Marca digital"]))
        sel_md = f2.multiselect("Filtrar por marca digital", marcas_md, default=[], placeholder="Todas as marcas digitais", key="md_filtro_marca")
        if sel_md:
            md_andamento = md_andamento[md_andamento["Marca digital"].isin(sel_md)]
            md_concl = md_concl[md_concl["Marca digital"].isin(sel_md)]

        # ---------------- EXPORTAÇÃO EM PDF ----------------
        maes_pdf = [m for m in MD_ORDEM_MAE if m in set(md_andamento["Marca mãe"]) | set(md_concl["Marca mãe"])]
        with st.expander("📄 Exportar PDF (painel por marca digital + lista de lojas)"):
            if not maes_pdf:
                st.info("Não há dados para exportar com os filtros atuais.")
            else:
                st.caption("O PDF segue os filtros acima e traz, para cada marca mãe, o painel por marca digital e a lista de lojas "
                           "(em andamento e concluídas em 2026), com uma marca mãe por página para enviar a cada marca.")
                p1, p2 = st.columns(2)
                esc_pdf = p1.multiselect("Marcas mãe no PDF", maes_pdf, default=maes_pdf, key="md_pdf_maes")
                esc_sit = p2.multiselect("Situação no PDF", ["Em andamento", f"Concluídas em {ANO}"],
                                         default=["Em andamento", f"Concluídas em {ANO}"], key="md_pdf_situacao")
                inc_and, inc_con = "Em andamento" in esc_sit, f"Concluídas em {ANO}" in esc_sit
                if esc_pdf and not esc_sit:
                    st.info("Selecione ao menos uma situação (em andamento e/ou concluídas).")
                elif esc_pdf:
                    try:
                        c_pdf1, c_pdf2 = st.columns(2)
                        c_pdf1.download_button(
                            "⬇️ Baixar PDF único (" + ", ".join(esc_pdf) + ")" if len(esc_pdf) <= 2 else f"⬇️ Baixar PDF único ({len(esc_pdf)} marcas mãe)",
                            data=gerar_pdf_marcas_digitais(md_andamento, md_concl, esc_pdf, agora_md, md_fonte, inc_and, inc_con),
                            file_name=f"Marcas_digitais_{'_'.join(x for x, f in [('EmAndamento', inc_and), ('Concluidas', inc_con)] if f)}_{agora_md:%Y%m%d}.pdf", mime="application/pdf", use_container_width=True, key="md_pdf_unico")
                        c_pdf2.download_button(
                            f"⬇️ Baixar ZIP com 1 PDF por marca mãe ({len(esc_pdf)})",
                            data=zip_pdfs_por_mae(md_andamento, md_concl, esc_pdf, agora_md, md_fonte, inc_and, inc_con),
                            file_name=f"Marcas_digitais_por_marca_{agora_md:%Y%m%d}.zip", mime="application/zip", use_container_width=True, key="md_pdf_zip")
                    except ImportError:
                        st.error("Para exportar em PDF instale a biblioteca reportlab: pip install reportlab")
                else:
                    st.info("Selecione ao menos uma marca mãe.")

        sub_and, sub_con = st.tabs([f"Em andamento ({len(md_andamento)})", f"Concluídas em {ANO} ({len(md_concl)})"])

        def fmt_dias(v):
            return "—" if pd.isna(v) else f"{v:,.0f}".replace(",", ".")

        # ---------------- EM ANDAMENTO ----------------
        with sub_and:
            k1, k2, k3, k4 = st.columns(4)
            k1.markdown(card_html("EM ANDAMENTO", f"{len(md_andamento)}", f"{md_andamento['Marca digital'].nunique()} marca(s) digital(is)", ORANGE), unsafe_allow_html=True)
            k2.markdown(card_html("MEDIANA DA IDADE", f"{fmt_dias(md_andamento['Idade (dias)'].median())} dias", "hoje − data da solicitação", TEAL), unsafe_allow_html=True)
            k3.markdown(card_html("MAIOR IDADE", f"{fmt_dias(md_andamento['Idade (dias)'].max())} dias", "projeto mais antigo em andamento", RED), unsafe_allow_html=True)
            k4.markdown(card_html("PAUSADAS", f"{md_pausadas}", "fora desta lista (status 'pausada')", GRAY), unsafe_allow_html=True)
            st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)

            if md_andamento.empty:
                st.info("Nenhuma marca digital em andamento para os filtros selecionados.")
            else:
                st.markdown("**Painel por marca mãe — quantidade em andamento e mediana da idade**")
                tab_mae_a = resumo_por_mae(md_andamento, "Idade (dias)").rename(columns={"Mediana (dias)": "Mediana da idade (dias)"}).drop(columns="Total de dias")
                st.dataframe(tab_mae_a, use_container_width=True, hide_index=True,
                             column_config={"Mediana da idade (dias)": st.column_config.NumberColumn(format="%d")})
                painel_por_mae(md_andamento, "Idade (dias)", "md_a", "Quantidade em andamento", "Mediana da idade (dias)")

                st.markdown("**Lista de marcas digitais em andamento**")
                lista_a = md_andamento.assign(_o=md_andamento["Marca mãe"].map(MD_ORDEM_MAE.index)).sort_values(["_o", "Idade (dias)"], ascending=[True, False], na_position="last").copy()
                lista_a["Data da solicitação"] = lista_a["Data da solicitação"].dt.strftime("%d/%m/%Y").fillna("")
                cols_a = ["Marca mãe", "Marca digital", "Unidade", "Tipo", "Data da solicitação", "Idade (dias)", "Fase", "Status interno", "Card"]
                st.dataframe(lista_a[cols_a], use_container_width=True, hide_index=True,
                             column_config={"Idade (dias)": st.column_config.NumberColumn(format="%d")})
                sem_data_a = int(md_andamento["Idade (dias)"].isna().sum())
                if sem_data_a:
                    st.caption(f"{sem_data_a} unidade(s) sem data de solicitação válida aparecem na lista, mas ficam fora da mediana.")
            st.caption(
                "Em andamento = aba Total com STATUS TOTAL 'Em andamento' (as 'pausadas' ficam de fora). "
                "Idade = hoje − Data da solicitação. Mediana por marca digital (nome da unidade agrupado, ex.: Carnes do Spoleto)."
            )

        # ---------------- CONCLUÍDAS ----------------
        with sub_con:
            k1, k2, k3, k4 = st.columns(4)
            k1.markdown(card_html(f"CONCLUÍDAS EM {ANO}", f"{len(md_concl)}", f"{md_concl['Marca digital'].nunique()} marca(s) digital(is)", GREEN), unsafe_allow_html=True)
            k2.markdown(card_html("MEDIANA DO TEMPO", f"{fmt_dias(md_concl['Tempo (dias)'].median())} dias", "liberação − início da implantação", TEAL), unsafe_allow_html=True)
            k3.markdown(card_html("TEMPO TOTAL", f"{fmt_dias(md_concl['Tempo (dias)'].sum(min_count=1))} dias", "soma dos tempos de implantação", BLUE), unsafe_allow_html=True)
            k4.markdown(card_html("SEM DATA DE INÍCIO", f"{int(md_concl['Tempo (dias)'].isna().sum())}", "contam na quantidade, não no tempo", GRAY), unsafe_allow_html=True)
            st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)

            if md_concl.empty:
                st.info("Nenhuma marca digital concluída em 2026 para os filtros selecionados.")
            else:
                st.markdown("**Painel por marca mãe — concluídas em 2026, mediana e tempo total**")
                tab_mae_c = resumo_por_mae(md_concl, "Tempo (dias)").rename(columns={"Mediana (dias)": "Mediana do tempo (dias)", "Total de dias": "Tempo total (dias)"})
                st.dataframe(tab_mae_c, use_container_width=True, hide_index=True,
                             column_config={"Mediana do tempo (dias)": st.column_config.NumberColumn(format="%d"),
                                            "Tempo total (dias)": st.column_config.NumberColumn(format="%d")})
                painel_por_mae(md_concl, "Tempo (dias)", "md_c", "Quantidade concluída", "Mediana do tempo (dias)", cor_qtd_fixa=GREEN)

                st.markdown(f"**Lista de marcas digitais concluídas em {ANO}**")
                lista_c = md_concl.assign(_o=md_concl["Marca mãe"].map(MD_ORDEM_MAE.index)).sort_values(["_o", "Data de liberação"], ascending=[True, False]).copy()
                for c in ["Início da implantação", "Data de liberação"]:
                    lista_c[c] = lista_c[c].dt.strftime("%d/%m/%Y").fillna("")
                st.dataframe(lista_c[["Marca mãe", "Marca digital", "Unidade", "Início da implantação", "Data de liberação", "Tempo (dias)"]],
                             use_container_width=True, hide_index=True,
                             column_config={"Tempo (dias)": st.column_config.NumberColumn(format="%d")})
            st.caption(
                f"Concluídas = aba {ABA_MD_LIBERADAS} com Data de liberação em {ANO}. Tempo = Data de liberação − Data de início da implantação; "
                "unidades sem data de início (ou com data inconsistente) entram na quantidade, mas não na mediana nem no tempo total."
            )
        st.caption(f"Fonte: {md_fonte} · planilha atualizada às quintas-feiras, 18h.")

# =========================================================
# DETALHAMENTO
# =========================================================
with tab_detalhe:
    st.subheader("Projetos ativos")
    colunas = [c for c in [
        "Tipo Painel", "Marca", "Restaurante", "Passagem de bastão", "Data Contrato", "Data Prevista", "Prazo Planejado (dias)",
        "Dias Consumidos", "% Prazo Consumido", "Dias até Prevista", "Responsável", "Etapa", "Grupo Status",
        "Risco", "Comentários"
    ] if c in ativos_f.columns]
    detalhe = ativos_f[colunas].copy()
    for c in ["Passagem de bastão", "Data Contrato", "Data Prevista"]:
        if c in detalhe:
            detalhe[c] = pd.to_datetime(detalhe[c], errors="coerce").dt.strftime("%d/%m/%Y")
    if "% Prazo Consumido" in detalhe:
        detalhe["% Prazo Consumido"] = detalhe["% Prazo Consumido"].map(lambda x: f"{x:.0%}" if pd.notna(x) else "")
    st.dataframe(detalhe.sort_values(["Tipo Painel", "Marca", "Restaurante"]), use_container_width=True, hide_index=True)

    st.subheader("Projetos realizados em 2026 - prazos")
    cols_real = [c for c in [
        "Tipo Painel", "Marca", "Restaurante", "Passagem de bastão", "Data Contrato", "Data Prevista", "Data Realizada",
        "Prazo Planejado (dias)", "Tempo Real (dias)", "Desvio do prazo (dias)", "Responsável"
    ] if c in real_f.columns]
    real_ex = real_f[cols_real].copy()
    for c in ["Passagem de bastão", "Data Contrato", "Data Prevista", "Data Realizada"]:
        if c in real_ex:
            real_ex[c] = real_ex[c].dt.strftime("%d/%m/%Y")
    if "Desvio do prazo (dias)" in real_ex:
        real_ex = real_ex.sort_values("Desvio do prazo (dias)", ascending=False)
    st.dataframe(real_ex, use_container_width=True, hide_index=True)

st.caption(
    "Fonte padrão: SharePoint. Tipos operacionais: Inauguração, Reforma, Repasse, Mudança de Ponto, Virada Digital e Migração. "
    "Prazo planejado = Data Contrato − Passagem de bastão. Tempo real = Data Realizada − Passagem de bastão. "
    "Desvio = Data Realizada − Data Contrato. Idade ativa = Hoje − Data Contrato. Atualização automática a cada 1 hora."
)




