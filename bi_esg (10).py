"""
BI ESG - Dashboard visual gerado a partir da planilha oficial
=============================================================

Como usar
---------
1) Instalar as bibliotecas (uma vez só):
       pip install streamlit pandas plotly openpyxl

2) Rodar o dashboard:
       streamlit run bi_esg.py

3) No navegador que abrir, envie a planilha oficial (.xlsx) na barra lateral.
   Todos os gráficos, indicadores e tabelas são gerados automaticamente.
   Quando a planilha for atualizada, basta enviar o arquivo novo.
"""

import io
import re
import unicodedata
from datetime import date
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from openpyxl import load_workbook

# ----------------------------------------------------------------------------
# CONFIGURAÇÕES VISUAIS
# ----------------------------------------------------------------------------
PILAR_COMPL = "Questões Complementares"   # antigo "Geral"

COR_PILAR = {
    "Governança": "#4E79A7",
    "Social": "#F28E2B",
    "Ambiental": "#2E8B57",
    "Econômico": "#B07AA1",
    PILAR_COMPL: "#9AA0A6",
    "Outros": "#BAB0AC",
}
# Andamento das ações: em andamento = laranja | à implementar = vermelho | implementada = branco
COR_ACAO = {
    "À implementar": "#E15759",
    "Em andamento": "#F28E2B",
    "Implementada": "#FFFFFF",
    "Rever / Verificar": "#EDC948",
    "Outros": "#BAB0AC",
    "Sem ação definida": "#D9D9D9",
}
ARQ_PROJETOS = Path(__file__).with_name("projetos_esg.csv")  # fica na mesma pasta do script
STATUS_PROJETO = ["Não informado", "À implementar", "Em andamento", "Implementada"]
COR_STATUS = {"Não informado": "#D9D9D9", "À implementar": "#E15759",
              "Em andamento": "#F28E2B", "Implementada": "#FFFFFF"}
PRIORIDADES = ["Não definida", "Alta", "Média", "Baixa"]
COLUNAS_PROJETO = ["ID", "Pilar", "Tema(s)", "Projeto / Ação", "Responsável", "Status",
                   "Prioridade", "% Andamento", "Início", "Prazo", "Fonte de recurso",
                   "Observações", "Atualizado em"]
CAMPOS_EDITAVEIS = ["Pilar", "Tema(s)", "Projeto / Ação", "Responsável", "Status",
                    "Prioridade", "% Andamento", "Início", "Prazo", "Fonte de recurso",
                    "Observações"]
COLUNAS_COBERTURA = {
    "Tem ESGCoop": "Questões ESGCoop",
    "Tem PDGC Governança": "PDGC Governança",
    "Tem PDGC Gestão": "PDGC Gestão",
    "Tem Ind. Global": "Indicadores Globais",
    "Tem Ind. Ramo": "Indicadores Ramo Transporte",
}


# ----------------------------------------------------------------------------
# FUNÇÕES AUXILIARES (tratamento de texto)
# ----------------------------------------------------------------------------
def norm(v) -> str:
    """Minúsculo, sem acento e sem espaços repetidos (para comparar textos)."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    s = unicodedata.normalize("NFKD", str(v)).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().lower()


def limpar(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return re.sub(r"\s+", " ", str(v)).strip()


def sem_corresp(v) -> bool:
    n = norm(v)
    return n == "" or n.startswith("sem correspond")


def pilar_padrao(v) -> str:
    n = norm(v)
    for chave, nome in [("govern", "Governança"), ("social", "Social"),
                        ("ambient", "Ambiental"), ("econom", "Econômico"),
                        ("geral", PILAR_COMPL), ("complementar", PILAR_COMPL)]:
        if chave in n:
            return nome
    return limpar(v) or "Outros"


def numeros_citados(v) -> set:
    """'1, 4, 9 à 12' -> {1, 4, 9, 10, 11, 12}"""
    if sem_corresp(v):
        return set()
    saida = set()
    for parte in re.split(r"[,;]", norm(v)):
        parte = parte.strip()
        m = re.match(r"^(\d+)\s*(?:a|-)\s*(\d+)$", parte)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            saida.update(range(min(a, b), max(a, b) + 1))
        elif parte.isdigit():
            saida.add(int(parte))
    return saida


def listar_indicadores(v) -> list:
    if sem_corresp(v):
        return []
    return [p.strip() for p in str(v).split(";") if p.strip()]


def classificar_acao(txt) -> str:
    n = norm(txt)
    if not n:
        return "Sem ação definida"
    if re.search(r"implant|implent|redigir|criar", n):
        return "À implementar"
    if re.search(r"rever|revisar|checar|verificar", n):
        return "Rever / Verificar"
    if re.search(r"andamento|acoes", n):
        return "Em andamento"
    if re.search(r"possui|disponiv|existe|rotina|controlar", n):
        return "Implementada"
    return "Outros"


def separar_nomes(v) -> list:
    v = limpar(v)
    if not v:
        return []
    partes = re.split(r"\s*(?:,|/|;|\s+e\s+)\s*", v)
    return [p[:1].upper() + p[1:] for p in (x.strip() for x in partes) if p]


def formatar_numeros(s) -> str:
    return ", ".join(str(n) for n in sorted(s)) if s else "–"


def chave_cor(fill) -> tuple:
    if fill is None or fill.fill_type != "solid":
        return ("sem_cor",)
    c = fill.fgColor
    if c.type == "rgb":
        rgb = str(c.rgb)
        return ("sem_cor",) if rgb in ("FFFFFFFF", "00FFFFFF") else ("rgb", rgb)
    if c.type == "theme":
        return ("theme", c.theme, round(c.tint or 0, 2))
    return ("outra", str(c.indexed))


def aba_para_df(ws) -> pd.DataFrame:
    linhas = list(ws.iter_rows(values_only=True))
    if not linhas:
        return pd.DataFrame()
    cab = [limpar(c) for c in linhas[0]]
    df = pd.DataFrame(linhas[1:], columns=[c or f"col_{i}" for i, c in enumerate(cab)])
    df = df.dropna(how="all").dropna(axis=1, how="all")
    df = df[[c for c in df.columns if not str(c).startswith("col_")]]
    for c in df.columns:
        if df[c].dtype == object or str(df[c].dtype).startswith("str"):
            df[c] = df[c].map(lambda x: limpar(x) if isinstance(x, str) else x)
    return df.reset_index(drop=True)


def achar_coluna(df: pd.DataFrame, chave: str):
    for c in df.columns:
        if chave in norm(c):
            return c
    return None


def achar_aba(wb, chave: str):
    for ws in wb.worksheets:
        if chave in norm(ws.title):
            return ws
    return None


# ----------------------------------------------------------------------------
# LEITURA E PROCESSAMENTO DA PLANILHA
# ----------------------------------------------------------------------------
def processar(arquivo) -> dict:
    wb = load_workbook(arquivo, data_only=True)
    ws = achar_aba(wb, "cruzamento") or wb.worksheets[0]

    # Legenda de status (lida pelas cores da própria planilha)
    legenda = {}
    rotulos = {"implantar acao": "Implantar Ação", "ja existe": "Já Existe",
               "rever acao": "Rever Ação"}
    for linha in ws.iter_rows():
        for cel in linha:
            n = norm(cel.value)
            if n in rotulos and cel.column > 1:
                esq = ws.cell(cel.row, cel.column - 1)
                legenda[chave_cor(esq.fill)] = rotulos[n]

    linhas = list(ws.iter_rows())
    idx_cab = next(i for i, l in enumerate(linhas) if norm(l[0].value) == "pilares esg")

    # ---- Seção 1: temas do diagnóstico x indicadores ----
    registros = []
    i = idx_cab + 1
    while i < len(linhas) and not norm(linhas[i][0].value).startswith("2."):
        l = linhas[i]
        v = [c.value for c in l] + [None] * 14
        if limpar(v[1]):
            esg, gov, ges = v[3], v[4], v[5]
            glob, ramo = listar_indicadores(v[6]), listar_indicadores(v[7])
            cel_status = l[11] if len(l) > 11 else None
            txt_status = limpar(cel_status.value) if cel_status is not None else ""
            if txt_status:
                status = txt_status
            elif cel_status is not None:
                status = legenda.get(chave_cor(cel_status.fill), "Não preenchido")
            else:
                status = "Não preenchido"
            registros.append({
                "Linha": l[0].row,
                "Pilar": pilar_padrao(v[0]),
                "Tema": limpar(v[1]),
                "Descrição": limpar(v[2]),
                "Ações/Projeto": limpar(v[8]),
                "Responsável": limpar(v[9]),
                "Responsável BI/Acompanhamento": limpar(v[10]),
                "Tipo de ação": classificar_acao(v[8]),
                "Status verificação": status,
                "Qtd ESGCoop": len(numeros_citados(esg)),
                "Qtd PDGC Governança": len(numeros_citados(gov)),
                "Qtd PDGC Gestão": len(numeros_citados(ges)),
                "Qtd Ind. Global": len(glob),
                "Qtd Ind. Ramo": len(ramo),
                "Indicadores Globais": "; ".join(glob),
                "Indicadores Ramo": "; ".join(ramo),
                "_esg": numeros_citados(esg),
                "_gov": numeros_citados(gov),
                "_ges": numeros_citados(ges),
            })
        i += 1
    temas = pd.DataFrame(registros)
    if not temas.empty:
        temas["Tem ESGCoop"] = temas["Qtd ESGCoop"] > 0
        temas["Tem PDGC Governança"] = temas["Qtd PDGC Governança"] > 0
        temas["Tem PDGC Gestão"] = temas["Qtd PDGC Gestão"] > 0
        temas["Tem Ind. Global"] = temas["Qtd Ind. Global"] > 0
        temas["Tem Ind. Ramo"] = temas["Qtd Ind. Ramo"] > 0
        temas["Tem indicador"] = temas["Tem Ind. Global"] | temas["Tem Ind. Ramo"]
        item = temas["Tema"] + " · " + temas["Descrição"].str.slice(0, 40)
        item = item + item.groupby(item).cumcount().map(
            lambda k: "" if k == 0 else f" ({k + 1})")
        temas["Item"] = item

    # ---- Seção 2: indicadores sem tema correspondente ----
    sem_tema = []
    idx2 = next((j for j, l in enumerate(linhas) if norm(l[0].value) == "pilar"), None)
    if idx2 is not None:
        fonte = ""
        for l in linhas[idx2 + 1:]:
            a, b, c = (limpar(l[k].value) if len(l) > k else "" for k in range(3))
            if a.lower().startswith("indicadores esgcoop") and not b:
                fonte = "Ramo Transporte" if "ramo" in norm(a) else "Gerais"
                continue
            if a and c:
                resp = limpar(l[5].value) if len(l) > 5 else ""
                sem_tema.append({"Fonte": fonte, "Pilar": pilar_padrao(a), "Tópico": b,
                                 "Indicador": c, "Responsável": resp})
    sem_tema = pd.DataFrame(sem_tema)

    # ---- Demais abas ----
    def aba(chave):
        w = achar_aba(wb, chave)
        return aba_para_df(w) if w is not None else pd.DataFrame()

    return {
        "temas": temas,
        "sem_tema": sem_tema,
        "questoes_esg": aba("questoes esgcoop"),
        "pdgc_gov": aba("pdgc gov"),
        "pdgc_gestao": aba("pdgc gestao"),
        "ind_ramo": aba("ramo"),
        "ind_globais": aba("globais"),
        "legenda": legenda,
    }


def cobertura_perguntas(df_perguntas: pd.DataFrame, citados: set) -> pd.DataFrame:
    """Marca quais perguntas do diagnóstico foram citadas em algum tema."""
    if df_perguntas.empty:
        return df_perguntas
    col_num = df_perguntas.columns[0]
    out = df_perguntas.copy()
    out["Vinculada a algum tema"] = pd.to_numeric(out[col_num], errors="coerce") \
        .isin(citados).map({True: "Sim", False: "Não"})
    return out


# ----------------------------------------------------------------------------
# DASHBOARD
# ----------------------------------------------------------------------------
def grafico_barras(df, x, y, cor=None, titulo="", horizontal=False, mapa=None, empilhar=True):
    fig = px.bar(df, x=x, y=y, color=cor, color_discrete_map=mapa, title=titulo,
                 orientation="h" if horizontal else "v", text_auto=True)
    # contorno cinza: necessário para a cor branca (ação implementada) aparecer no fundo branco
    fig.update_traces(marker_line_color="#BDBDBD", marker_line_width=1)
    fig.update_layout(barmode="stack" if empilhar else "group",
                      margin=dict(l=10, r=10, t=50, b=10), legend_title_text="")
    if horizontal:
        fig.update_yaxes(categoryorder="total ascending")
    return fig


def heatmap_cobertura(df):
    z = df[list(COLUNAS_COBERTURA)].astype(int).values
    fig = go.Figure(go.Heatmap(
        z=z, x=list(COLUNAS_COBERTURA.values()), y=df["Item"],
        colorscale=[[0, "#ECEFF1"], [1, "#2E8B57"]], showscale=False,
        xgap=2, ygap=2, hovertemplate="%{y}<br>%{x}: %{z}<extra></extra>"))
    fig.update_yaxes(autorange="reversed")
    fig.update_xaxes(side="top")
    fig.update_layout(height=max(420, 24 * len(df) + 120),
                      margin=dict(l=10, r=10, t=60, b=10))
    return fig


def baixar_excel(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name="BI ESG")
    return buf.getvalue()


# ----------------------------------------------------------------------------
# ACOMPANHAMENTO DE PROJETOS (dados digitados pela equipe, salvos em CSV)
# ----------------------------------------------------------------------------
def preparar_projetos(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for c in COLUNAS_PROJETO:
        if c not in df.columns:
            df[c] = ""
    df = df[COLUNAS_PROJETO]
    for c in ["ID", "Pilar", "Tema(s)", "Projeto / Ação", "Responsável",
              "Observações", "Atualizado em", "Status", "Prioridade", "Fonte de recurso"]:
        df[c] = df[c].fillna("").astype(str)
    df["Pilar"] = df["Pilar"].replace("Geral", PILAR_COMPL)  # projetos salvos antes da troca
    df["Status"] = df["Status"].replace({"": "Não informado", "Não iniciado": "À implementar",
                                         "Concluído": "Implementada"})
    df.loc[~df["Status"].isin(STATUS_PROJETO), "Status"] = "Não informado"
    df["Prioridade"] = df["Prioridade"].replace("", "Não definida")
    df["Início"] = pd.to_datetime(df["Início"], errors="coerce")
    df["% Andamento"] = pd.to_numeric(df["% Andamento"], errors="coerce").fillna(0).astype(int)
    df["Prazo"] = pd.to_datetime(df["Prazo"], errors="coerce")
    return df.reset_index(drop=True)


def projetos_da_planilha(temas: pd.DataFrame) -> pd.DataFrame:
    """Cria um projeto para cada combinação Pilar + Tema + 'Ação ou Projeto'."""
    base = temas[temas["Ações/Projeto"].map(limpar) != ""]
    linhas = []
    for (pilar, tema, acao), g in base.groupby(["Pilar", "Tema", "Ações/Projeto"], sort=False):
        resp = list(dict.fromkeys(x for x in g["Responsável"] if limpar(x)))
        linhas.append({"Pilar": pilar, "Tema(s)": tema, "Projeto / Ação": f"{tema}: {acao}",
                       "Responsável": "; ".join(resp), "Status": "Não informado",
                       "% Andamento": 0})
    return preparar_projetos(pd.DataFrame(linhas))


def salvar_projetos(novo: pd.DataFrame, antigo: pd.DataFrame,
                    carimbar_novos: bool = True) -> pd.DataFrame:
    """Grava o CSV, cria IDs para linhas novas e carimba a data das linhas alteradas."""
    novo = preparar_projetos(novo)
    novo = novo[novo["Projeto / Ação"].str.strip() != ""].reset_index(drop=True)
    antigo = preparar_projetos(antigo).set_index("ID") if len(antigo) else None
    hoje = date.today().strftime("%d/%m/%Y")
    nums = pd.to_numeric(novo["ID"].str.extract(r"(\d+)")[0], errors="coerce")
    prox = int(nums.max()) + 1 if nums.notna().any() else 1
    for i in novo.index:
        id_ = novo.at[i, "ID"].strip()
        if not id_:
            novo.at[i, "ID"] = f"P{prox:03d}"
            if carimbar_novos:
                novo.at[i, "Atualizado em"] = hoje
            prox += 1
        elif antigo is not None and id_ in antigo.index:
            a = antigo.loc[id_]
            if any(str(novo.at[i, c]) != str(a[c]) for c in CAMPOS_EDITAVEIS):
                novo.at[i, "Atualizado em"] = hoje
    saida = novo.copy()
    for col in ("Início", "Prazo"):
        saida[col] = saida[col].dt.strftime("%Y-%m-%d").fillna("")
    saida.to_csv(ARQ_PROJETOS, sep=";", index=False, encoding="utf-8-sig")
    return novo


def carregar_projetos(temas: pd.DataFrame) -> pd.DataFrame:
    """Lê o CSV de projetos, acrescenta os novos da planilha e preenche o status inicial."""
    if ARQ_PROJETOS.exists():
        atual = preparar_projetos(pd.read_csv(ARQ_PROJETOS, sep=";", encoding="utf-8-sig",
                                              dtype=str, keep_default_na=False))
    else:
        atual = preparar_projetos(pd.DataFrame(columns=COLUNAS_PROJETO))
    novos = projetos_da_planilha(temas)
    chaves = {(norm(p), norm(a)) for p, a in zip(atual["Pilar"], atual["Projeto / Ação"])}
    falta = novos[[(norm(p), norm(a)) not in chaves
                   for p, a in zip(novos["Pilar"], novos["Projeto / Ação"])]]
    base = pd.concat([atual, falta], ignore_index=True) if not falta.empty else atual.copy()

    # status inicial (só onde ainda está "Não informado") vindo do tipo de ação da planilha
    traduz = {"À implementar": "À implementar", "Em andamento": "Em andamento",
              "Implementada": "Implementada", "Rever / Verificar": "Em andamento"}
    tipo = {(norm(r["Pilar"]), norm(f'{r["Tema"]}: {r["Ações/Projeto"]}')): traduz.get(r["Tipo de ação"])
            for _, r in temas.iterrows() if limpar(r["Ações/Projeto"])}
    mudou = False
    for i in base.index:
        if base.at[i, "Status"] == "Não informado":
            novo_status = tipo.get((norm(base.at[i, "Pilar"]), norm(base.at[i, "Projeto / Ação"])))
            if novo_status:
                base.at[i, "Status"] = novo_status
                if novo_status == "Implementada":
                    base.at[i, "% Andamento"] = 100
                mudou = True
    if mudou or not falta.empty:
        return salvar_projetos(base, atual, carimbar_novos=False)
    return atual


def aba_projetos(temas: pd.DataFrame):
    msg = st.session_state.pop("msg_projetos", None)
    if msg:
        st.success(msg)
    proj = carregar_projetos(temas)

    hoje = pd.Timestamp(date.today())
    ativo = proj["Status"] != "Implementada"
    tem_prazo = proj["Prazo"].notna()
    atrasado = ativo & tem_prazo & (proj["Prazo"] < hoje)
    vence_30d = ativo & tem_prazo & (proj["Prazo"] >= hoje) & \
        (proj["Prazo"] <= hoje + pd.Timedelta(days=30))
    medido = proj[proj["Status"] != "Não informado"]

    k = st.columns(7)
    k[0].metric("Projetos", len(proj))
    k[1].metric("À implementar", int((proj["Status"] == "À implementar").sum()))
    k[2].metric("Em andamento", int((proj["Status"] == "Em andamento").sum()))
    k[3].metric("Implementadas", int((proj["Status"] == "Implementada").sum()))
    k[4].metric("Atrasados", int(atrasado.sum()), help="Prazo vencido e não implementado")
    k[5].metric("Vencem em 30 dias", int(vence_30d.sum()))
    k[6].metric("Andamento médio",
                f"{medido['% Andamento'].mean():.0f}%" if len(medido) else "–",
                help="Média só dos projetos com status informado")

    c1, _ = st.columns(2)
    if len(medido):
        m = medido.groupby("Pilar")["% Andamento"].mean().round(0).reset_index()
        c1.plotly_chart(grafico_barras(m, "% Andamento", "Pilar", "Pilar",
                                       "Andamento médio por pilar (%)", horizontal=True,
                                       mapa=COR_PILAR), use_container_width=True)
    else:
        c1.info("O gráfico de andamento aparece quando você informar o status dos projetos.")

    c3, c4 = st.columns(2)
    d = proj.groupby(["Prioridade", "Status"]).size().reset_index(name="Projetos")
    c3.plotly_chart(grafico_barras(d, "Prioridade", "Projetos", "Status",
                                   "Projetos por prioridade e status", mapa=COR_STATUS),
                    use_container_width=True)
    alta = proj[(proj["Prioridade"] == "Alta") & ativo]
    c4.markdown("**Prioridade alta em aberto**")
    if len(alta):
        c4.dataframe(alta[["Projeto / Ação", "Responsável", "Status", "% Andamento", "Prazo"]],
                     use_container_width=True, hide_index=True,
                     column_config={"Prazo": st.column_config.DateColumn(format="DD/MM/YYYY")})
    else:
        c4.info("Nenhum projeto de prioridade alta em aberto.")

    gantt = proj[proj["Início"].notna() & proj["Prazo"].notna() & (proj["Prazo"] >= proj["Início"])]
    if len(gantt):
        fig = px.timeline(gantt, x_start="Início", x_end="Prazo", y="Projeto / Ação",
                          color="Status", color_discrete_map=COR_STATUS,
                          title="Cronograma (projetos com início e prazo)")
        fig.update_yaxes(autorange="reversed", title_text="")
        fig.update_traces(marker_line_color="#BDBDBD", marker_line_width=1)
        fig.update_layout(height=max(300, 30 * len(gantt) + 120),
                          margin=dict(l=10, r=10, t=50, b=10), legend_title_text="")
        st.plotly_chart(fig, use_container_width=True)
    else:
        st.caption("O cronograma aparece quando houver projetos com data de início e prazo.")

    atencao = proj[atrasado | vence_30d].assign(
        Situação=lambda x: ["Atrasado" if a else "Vence em 30 dias"
                            for a in atrasado[atrasado | vence_30d]])
    if len(atencao):
        st.subheader("⚠️ Atenção: prazos")
        st.dataframe(atencao[["Situação", "Projeto / Ação", "Responsável", "Status",
                              "% Andamento", "Prazo"]],
                     use_container_width=True, hide_index=True,
                     column_config={"Prazo": st.column_config.DateColumn(format="DD/MM/YYYY")})

    st.subheader("Atualizar projetos")
    st.caption("Edite direto na tabela (status, % de andamento, prazo, responsável, observações). "
               "Para criar um projeto, use a linha vazia no fim da tabela. Para excluir, "
               "selecione a linha e aperte Delete. **Depois clique em Salvar.** "
               "Esta aba não usa os filtros da barra lateral.")
    cfg = {
        "Pilar": st.column_config.SelectboxColumn(
            options=["Governança", "Social", "Ambiental", "Econômico", PILAR_COMPL],
            required=True),
        "Projeto / Ação": st.column_config.TextColumn(required=True, width="large"),
        "Status": st.column_config.SelectboxColumn(options=STATUS_PROJETO, required=True),
        "Prioridade": st.column_config.SelectboxColumn(options=PRIORIDADES, required=True),
        "Início": st.column_config.DateColumn(format="DD/MM/YYYY"),
        "Fonte de recurso": st.column_config.TextColumn(),
        "% Andamento": st.column_config.NumberColumn(min_value=0, max_value=100, step=5,
                                                     format="%d%%"),
        "Prazo": st.column_config.DateColumn(format="DD/MM/YYYY"),
        "Observações": st.column_config.TextColumn(width="large"),
    }
    editado = st.data_editor(proj, key="editor_projetos", num_rows="dynamic",
                             hide_index=True, use_container_width=True,
                             disabled=["ID", "Atualizado em"], column_config=cfg)
    b1, b2, _ = st.columns([1, 1, 3])
    if b1.button("💾 Salvar alterações", type="primary"):
        salvar_projetos(editado, proj)
        st.session_state["msg_projetos"] = f"Alterações salvas em {ARQ_PROJETOS.name}."
        st.rerun()
    export = proj.assign(Início=proj["Início"].dt.date, Prazo=proj["Prazo"].dt.date)
    b2.download_button("⬇️ Backup (Excel)", baixar_excel(export), "projetos_esg.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def main():
    st.set_page_config(page_title="BI ESG", page_icon="🌱", layout="wide")
    st.title("🌱 BI ESG – Painel de Indicadores")

    with st.sidebar:
        st.header("Planilha oficial")
        arq = st.file_uploader("Envie a planilha (.xlsx)", type=["xlsx", "xlsm"])

    if arq is None:
        st.info("⬅️ Envie a planilha oficial na barra lateral para gerar o painel.")
        st.stop()

    @st.cache_data(show_spinner="Lendo a planilha...")
    def carregar(conteudo: bytes):
        return processar(io.BytesIO(conteudo))

    try:
        dados = carregar(arq.getvalue())
    except Exception as e:  # noqa: BLE001
        st.error(f"Não consegui ler a planilha no formato esperado: {e}")
        st.stop()

    temas = dados["temas"]
    if temas.empty:
        st.warning("Não encontrei a tabela 'Pilares ESG' na primeira aba.")
        st.stop()

    # ---- Filtros ----
    with st.sidebar:
        st.header("Filtros")
        pilares = st.multiselect("Pilar ESG", sorted(temas["Pilar"].unique()),
                                 default=sorted(temas["Pilar"].unique()))
        tipos = st.multiselect("Tipo de ação", sorted(temas["Tipo de ação"].unique()),
                               default=sorted(temas["Tipo de ação"].unique()))
        busca = st.text_input("Buscar (tema, ação, responsável)")

    f = temas[temas["Pilar"].isin(pilares) & temas["Tipo de ação"].isin(tipos)]
    if busca:
        b = norm(busca)
        alvo = (f["Tema"] + " " + f["Descrição"] + " " + f["Ações/Projeto"] + " "
                + f["Responsável"] + " " + f["Responsável BI/Acompanhamento"]).map(norm)
        f = f[alvo.str.contains(b, regex=False)]
    if f.empty:
        st.warning("Nenhum item com os filtros escolhidos.")
        st.stop()

    # ---- Exportação (a aba "Dados" ficou oculta; os downloads ficam recolhidos aqui) ----
    visiveis = f.drop(columns=[c for c in f.columns if c.startswith("_")] + ["Item"])
    with st.sidebar:
        with st.expander("Exportar dados (filtrados)", expanded=False):
            st.download_button("⬇️ Baixar Excel", baixar_excel(visiveis),
                               "bi_esg_filtrado.xlsx",
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            st.download_button("⬇️ Baixar CSV",
                               visiveis.to_csv(index=False).encode("utf-8-sig"),
                               "bi_esg_filtrado.csv", "text/csv")

    # ---- Cabeçalho (KPIs) ----
    n_esg = len(dados["questoes_esg"])
    n_gov = len(dados["pdgc_gov"])
    n_ges = len(dados["pdgc_gestao"])
    n_glob = len(dados["ind_globais"])
    n_ramo = len(dados["ind_ramo"])

    k = st.columns(5)
    k[0].metric("Questões ESGCoop", n_esg)
    k[1].metric("Questões PDGC Governança", n_gov)
    k[2].metric("Questões PDGC Gestão", n_ges)
    k[3].metric("Indicadores gerais", n_glob)
    k[4].metric("Indicadores ramo transporte", n_ramo)

    k2 = st.columns(6)
    k2[0].metric("Itens do diagnóstico", len(f))
    k2[1].metric("Temas distintos", f["Tema"].nunique())
    k2[2].metric("Nº de indicadores", n_glob + n_ramo,
                 help="Globais + Ramo Transporte (abas de indicadores)")
    k2[3].metric("Ações implementadas", int((f["Tipo de ação"] == "Implementada").sum()))
    k2[4].metric("Ações em implementação", int((f["Tipo de ação"] == "Em andamento").sum()))
    k2[5].metric("Ações a implementar", int((f["Tipo de ação"] == "À implementar").sum()))

    abas = st.tabs(["📊 Visão geral", "🧩 Cobertura", "👥 Responsáveis",
                    "📐 Indicadores", "📝 Diagnóstico", "🗂️ Projetos"])

    # ---- Aba 1: visão geral ----
    with abas[0]:
        c1, c2 = st.columns(2)
        por_pilar = f.groupby("Pilar").size().reset_index(name="Itens")
        fig = px.pie(por_pilar, names="Pilar", values="Itens", hole=0.55,
                     color="Pilar", color_discrete_map=COR_PILAR,
                     title="Itens do diagnóstico por pilar")
        fig.update_layout(margin=dict(l=10, r=10, t=50, b=10))
        c1.plotly_chart(fig, use_container_width=True)

        # Andamento das ações/projetos por pilar (mesmo status da aba Projetos)
        proj_vg = carregar_projetos(temas)
        proj_vg = proj_vg[proj_vg["Pilar"].isin(pilares)]
        acao = proj_vg.groupby(["Pilar", "Status"]).size().reset_index(name="Projetos")
        fig = grafico_barras(acao, "Pilar", "Projetos", "Status",
                             "Andamento das ações/projetos por Pilar", mapa=COR_STATUS)
        fig.update_traces(textfont_color="#333333")
        c2.plotly_chart(fig, use_container_width=True, key="andamento_visao_geral")
        c2.caption("🟠 Em andamento  ·  🔴 À implementar  ·  ⚪ Implementada")

        c3, _ = st.columns(2)
        if f["Status verificação"].nunique() > 1:
            st_df = f.groupby("Status verificação").size().reset_index(name="Itens")
            c3.plotly_chart(grafico_barras(st_df, "Status verificação", "Itens",
                                           titulo="Status da verificação"),
                            use_container_width=True)
        else:
            vinc = f[["Tem ESGCoop", "Tem PDGC Governança", "Tem PDGC Gestão",
                      "Tem Ind. Global", "Tem Ind. Ramo"]].sum().reset_index()
            vinc.columns = ["Fonte", "Itens"]
            vinc["Fonte"] = vinc["Fonte"].map(COLUNAS_COBERTURA)
            c3.plotly_chart(grafico_barras(vinc, "Itens", "Fonte",
                                           titulo="Itens com correspondência, por fonte",
                                           horizontal=True), use_container_width=True)
            st.caption("A coluna 'Status da Verificação' ainda não está colorida na "
                       "planilha; o painel usa o texto de 'Ação ou Projeto' para "
                       "classificar o tipo de ação.")

    # ---- Aba 2: cobertura ----
    with abas[1]:
        st.subheader("Cruzamento do Tema x Diagnóstico x Indicador")
        st.plotly_chart(heatmap_cobertura(f), use_container_width=True)

        st.subheader("Detalhe do cruzamento (perguntas e indicadores de cada item)")
        det = f[["Pilar", "Tema", "Descrição"]].copy()
        det["Questões ESGCoop"] = f["_esg"].map(formatar_numeros)
        det["PDGC Governança"] = f["_gov"].map(formatar_numeros)
        det["PDGC Gestão"] = f["_ges"].map(formatar_numeros)
        det["Indicadores Globais"] = f["Indicadores Globais"].replace("", "–")
        det["Indicadores Ramo Transporte"] = f["Indicadores Ramo"].replace("", "–")
        st.dataframe(det, use_container_width=True, hide_index=True)

    # ---- Aba 3: responsáveis ----
    with abas[2]:
        def contar(col):
            canon, linhas = {}, []
            for _, r in f.iterrows():
                for nome in separar_nomes(r[col]):
                    nome = canon.setdefault(norm(nome), nome)
                    linhas.append({"Nome": nome, "Pilar": r["Pilar"]})
            return pd.DataFrame(linhas)

        c1, c2 = st.columns(2)
        for col, caixa, tit in [("Responsável", c1, "Responsáveis pelas ações"),
                                ("Responsável BI/Acompanhamento", c2,
                                 "Responsáveis por manter o BI / acompanhar")]:
            d = contar(col)
            if d.empty:
                caixa.info("Sem dados.")
                continue
            d = d.groupby(["Nome", "Pilar"]).size().reset_index(name="Itens")
            caixa.plotly_chart(grafico_barras(d, "Itens", "Nome", "Pilar", tit,
                                              horizontal=True, mapa=COR_PILAR),
                               use_container_width=True)

    # ---- Aba 4: indicadores ----
    with abas[3]:
        c1, c2 = st.columns(2)
        g = dados["ind_globais"]
        if not g.empty and achar_coluna(g, "dimens"):
            dim = achar_coluna(g, "dimens")
            d = g.groupby(dim).size().reset_index(name="Indicadores")
            c1.plotly_chart(grafico_barras(d, dim, "Indicadores", dim,
                                           "Indicadores globais por dimensão",
                                           mapa={k: v for k, v in COR_PILAR.items()}),
                            use_container_width=True)
        r = dados["ind_ramo"]
        if not r.empty and achar_coluna(r, "eixo"):
            eixo = achar_coluna(r, "eixo")
            d = r.groupby(eixo).size().reset_index(name="Indicadores")
            c2.plotly_chart(grafico_barras(d, eixo, "Indicadores", eixo,
                                           "Indicadores do ramo Transporte por eixo"),
                            use_container_width=True)

    # ---- Aba 5: diagnóstico ----
    with abas[4]:
        st.subheader("Perguntas do diagnóstico vinculadas a algum tema")
        blocos = [("Questões ESGCoop", dados["questoes_esg"], set().union(*temas["_esg"])),
                  ("PDGC Governança", dados["pdgc_gov"], set().union(*temas["_gov"])),
                  ("PDGC Gestão", dados["pdgc_gestao"], set().union(*temas["_ges"]))]
        cols = st.columns(3)
        tabelas = {}
        for caixa, (nome, df, citados) in zip(cols, blocos):
            if df.empty:
                caixa.info(f"{nome}: aba não encontrada.")
                continue
            t = cobertura_perguntas(df, citados)
            tabelas[nome] = t
            vinc = int((t["Vinculada a algum tema"] == "Sim").sum())
            caixa.metric(nome, f"{vinc}/{len(t)}", f"{vinc / len(t):.0%} vinculadas")
        for nome, t in tabelas.items():
            nao = t[t["Vinculada a algum tema"] == "Não"]
            with st.expander(f"{nome}: {len(nao)} pergunta(s) sem vínculo com tema"):
                st.dataframe(nao.drop(columns="Vinculada a algum tema"),
                             use_container_width=True, hide_index=True)

        q = dados["questoes_esg"]
        if not q.empty and achar_coluna(q, "dimens") and achar_coluna(q, "tema"):
            dim, tem = achar_coluna(q, "dimens"), achar_coluna(q, "tema")
            q2 = q.assign(**{dim: q[dim].str.replace("Critério ", "", regex=False)})
            fig = px.treemap(q2.groupby([dim, tem]).size().reset_index(name="Perguntas"),
                             path=[dim, tem], values="Perguntas",
                             title="Perguntas ESGCoop por dimensão e tema")
            fig.update_layout(margin=dict(l=10, r=10, t=50, b=10))
            st.plotly_chart(fig, use_container_width=True)

    # ---- Aba 6: projetos ----
    with abas[5]:
        aba_projetos(temas)


if __name__ == "__main__":
    main()
