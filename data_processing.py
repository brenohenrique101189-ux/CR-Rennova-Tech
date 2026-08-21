"""
data_processing.py
Lê a planilha de Contas a Receber (Rennova Tech) e devolve:
  - metrics: dict com todos os números usados na apresentação principal
  - issues:  dict com as inconsistências encontradas na base (para o relatório de erros)

Import a função principal:  process(file) -> (metrics, issues)
`file` pode ser um caminho (str) ou um objeto tipo arquivo (ex.: st.file_uploader).
"""
import numpy as np
import pandas as pd

COLS = [
    "codigo", "nome", "equip", "contrato", "inicio", "fim", "venc", "venc_real",
    "nota", "parcela", "status", "valor_nf", "valor_pago", "saldo", "data_baixa",
    "dias_atraso", "aging", "status_contrato", "data_bloqueio", "ativ_cobranca",
    "data_cobranca", "renegociado", "forma_pgto", "data_pgto", "qnt_parcelas", "obs",
]

AGING_ORDER = [
    "<30 DIAS", "DE 31 À 60 DIAS", "DE 61 À 90 DIAS", "DE 91 À 120 DIAS",
    "DE 121 À 150 DIAS", "DE 151 À 180 DIAS", ">180 DIAS",
]
AGING_LABELS = {
    "<30 DIAS": "1–30 dias", "DE 31 À 60 DIAS": "31–60 dias", "DE 61 À 90 DIAS": "61–90 dias",
    "DE 91 À 120 DIAS": "91–120 dias", "DE 121 À 150 DIAS": "121–150 dias",
    "DE 151 À 180 DIAS": "151–180 dias", ">180 DIAS": "180+ dias",
}

AR_STATUS = ["ATIVO", "BLOQUEADO", "DISTRATO"]           # entra no Contas a Receber
NON_AR_STATUS = ["PROJETO HITECH", "EQUIPAMENTO NÃO FATURADO"]  # excluído da apresentação


def _to_num(x):
    """Converte string em formato BR ('9.999,99') ou número para float."""
    if isinstance(x, str):
        s = x.strip().replace(".", "").replace(",", ".")
        try:
            return float(s)
        except ValueError:
            return np.nan
    return x


def _load_raw(file) -> pd.DataFrame:
    df = pd.read_excel(file, header=2)
    # normaliza nomes de coluna pela posição (a planilha sempre tem 26 colunas nesta ordem)
    if len(df.columns) < len(COLS):
        raise ValueError(
            f"A planilha tem {len(df.columns)} colunas; eram esperadas {len(COLS)}. "
            "Confirme se o arquivo é a base de Contas a Receber padrão."
        )
    df = df.iloc[:, : len(COLS)]
    df.columns = COLS
    return df


def _clean(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["valor_nf_n"] = df["valor_nf"].apply(_to_num)
    df["valor_pago_n"] = df["valor_pago"].apply(_to_num)
    df["saldo_n"] = pd.to_numeric(df["saldo"], errors="coerce")
    df["dias_atraso_n"] = pd.to_numeric(df["dias_atraso"], errors="coerce")
    df["parcela_n"] = pd.to_numeric(df["parcela"], errors="coerce")
    df["status_contrato_norm"] = df["status_contrato"].astype(str).str.upper().str.strip()
    df["status_contrato_norm"] = df["status_contrato_norm"].replace("NAN", np.nan)
    df["status_norm"] = df["status"].astype(str).str.upper().str.strip()
    return df


# --------------------------------------------------------------------------
# MÉTRICAS PARA A APRESENTAÇÃO PRINCIPAL (universo: ATIVO + BLOQUEADO + DISTRATO)
# --------------------------------------------------------------------------
def _build_metrics(df: pd.DataFrame, data_base: str) -> dict:
    total_contratos = df["contrato"].nunique()
    total_parcelas = len(df)

    # status_contrato por contrato (primeiro valor não nulo)
    contrato_status = df.groupby("contrato")["status_contrato_norm"].agg(
        lambda x: x.dropna().iloc[0] if x.notna().any() else np.nan
    )
    status_counts = contrato_status.value_counts(dropna=False)

    ar = df[df["status_contrato_norm"].isin(AR_STATUS)].copy()

    valor_faturado = ar["valor_nf_n"].sum()
    valor_pago = ar["valor_pago_n"].sum()
    saldo_a_vencer = ar.loc[ar["status_norm"] == "À VENCER", "saldo_n"].sum()
    saldo_vencido = ar.loc[ar["status_norm"] == "VENCIDO", "saldo_n"].sum()
    saldo_aberto = saldo_a_vencer + saldo_vencido
    pct_inadimplencia = (saldo_vencido / saldo_aberto * 100) if saldo_aberto else 0.0

    contratos_a_vencer = ar.loc[ar["status_norm"] == "À VENCER", "contrato"].nunique()
    contratos_vencido = ar.loc[ar["status_norm"] == "VENCIDO", "contrato"].nunique()
    parcelas_a_vencer = int((ar["status_norm"] == "À VENCER").sum())
    parcelas_vencido = int((ar["status_norm"] == "VENCIDO").sum())

    parcelas_pagas = ar[ar["status_norm"] == "PAGO"]

    status_parcela = [
        {"nome": "À vencer", "saldo": saldo_a_vencer, "parcelas": parcelas_a_vencer, "contratos": contratos_a_vencer},
        {"nome": "Vencido", "saldo": saldo_vencido, "parcelas": parcelas_vencido, "contratos": contratos_vencido},
    ]

    status_contrato = []
    defs = {
        "ATIVO": ("Contrato em vigência normal, faturamento e cobrança regulares.",
                  "Compõe o Contas a Receber (a vencer/vencido)."),
        "BLOQUEADO": ("Equipamento bloqueado por inadimplência ou pendência contratual.",
                      "Compõe o Contas a Receber; requer ação de cobrança/jurídica."),
        "DISTRATO": ("Contrato encerrado antecipadamente (rescisão).",
                     "Compõe o Contas a Receber apenas o saldo residual pactuado."),
    }
    for st in AR_STATUS:
        qtd = int(status_counts.get(st, 0))
        d, t = defs[st]
        status_contrato.append({"nome": st.capitalize(), "qtd": qtd, "definicao": d, "tratamento": t})

    # aging (apenas parcelas vencidas dentro do universo AR)
    vencido = ar[ar["status_norm"] == "VENCIDO"].copy()
    aging_rows = []
    for key in AGING_ORDER:
        sub = vencido[vencido["aging"] == key]
        aging_rows.append({
            "nome": AGING_LABELS[key],
            "saldo": sub["saldo_n"].sum(),
            "parcelas": len(sub),
            "contratos": sub["contrato"].nunique(),
        })

    # cobertura de cobrança (nível contrato / parcela / cliente)
    vencido["tem_cobranca"] = vencido["ativ_cobranca"].notna()

    def _classify(g):
        if g["tem_cobranca"].all():
            return "total"
        if not g["tem_cobranca"].any():
            return "nenhuma"
        return "parcial"

    contrato_class = vencido.groupby("contrato").apply(_classify, include_groups=False)
    vencido = vencido.merge(contrato_class.rename("classe"), left_on="contrato", right_index=True)
    resumo_contrato = vencido.groupby("classe").agg(contratos=("contrato", "nunique"), saldo=("saldo_n", "sum"))

    cliente_class = vencido.groupby("codigo").apply(_classify, include_groups=False)

    cobertura = {
        "nivel_contrato": {
            cls: {
                "contratos": int(resumo_contrato.loc[cls, "contratos"]) if cls in resumo_contrato.index else 0,
                "saldo": float(resumo_contrato.loc[cls, "saldo"]) if cls in resumo_contrato.index else 0.0,
            }
            for cls in ["total", "parcial", "nenhuma"]
        },
        "nivel_parcela": {
            "com": {"parcelas": int(vencido["tem_cobranca"].sum()), "saldo": float(vencido.loc[vencido["tem_cobranca"], "saldo_n"].sum())},
            "sem": {"parcelas": int((~vencido["tem_cobranca"]).sum()), "saldo": float(vencido.loc[~vencido["tem_cobranca"], "saldo_n"].sum())},
        },
        "nivel_cliente": {
            "total_clientes": int(cliente_class.shape[0]),
            "total": int((cliente_class == "total").sum()),
            "parcial": int((cliente_class == "parcial").sum()),
            "nenhuma": int((cliente_class == "nenhuma").sum()),
        },
    }

    # top clientes inadimplentes
    agg = vencido.groupby("nome").agg(
        saldo=("saldo_n", "sum"),
        contratos=("contrato", "nunique"),
        max_atraso=("dias_atraso_n", "max"),
        tem_cob=("ativ_cobranca", lambda x: x.notna().any()),
        all_cob=("ativ_cobranca", lambda x: x.notna().all()),
        ult_data=("data_cobranca", "max"),
    ).sort_values("saldo", ascending=False).head(10)

    top_clientes = []
    for nome, row in agg.iterrows():
        if row["all_cob"]:
            cobertura_cli = "Total"
        elif row["tem_cob"]:
            cobertura_cli = "Parcial"
        else:
            cobertura_cli = "Nenhuma"
        ult = row["ult_data"]
        ult_str = pd.Timestamp(ult).strftime("%d/%m") if pd.notna(ult) else "—"
        top_clientes.append({
            "nome": nome,
            "saldo": float(row["saldo"]),
            "contratos": int(row["contratos"]),
            "atraso_max": int(row["max_atraso"]) if pd.notna(row["max_atraso"]) else 0,
            "cobertura": cobertura_cli,
            "ultima_acao": ult_str,
        })

    return {
        "data_base": data_base,
        "total_contratos": total_contratos,
        "total_parcelas": total_parcelas,
        "valor_faturado": valor_faturado,
        "valor_pago": valor_pago,
        "saldo_a_vencer": saldo_a_vencer,
        "saldo_vencido": saldo_vencido,
        "saldo_aberto": saldo_aberto,
        "pct_inadimplencia": pct_inadimplencia,
        "contratos_a_vencer": contratos_a_vencer,
        "contratos_vencido": contratos_vencido,
        "status_parcela": status_parcela,
        "parcelas_pagas": len(parcelas_pagas),
        "contratos_pagas": parcelas_pagas["contrato"].nunique(),
        "status_contrato": status_contrato,
        "aging": aging_rows,
        "cobertura": cobertura,
        "top_clientes": top_clientes,
        "total_ar_contratos": len(status_contrato) and sum(s["qtd"] for s in status_contrato),
    }


# --------------------------------------------------------------------------
# DETECÇÃO DE INCONSISTÊNCIAS (para o relatório de erros)
# --------------------------------------------------------------------------
def _build_issues(df: pd.DataFrame) -> dict:
    issues = {}

    # 1. Contrato+parcela duplicados
    dupe_counts = df.groupby(["contrato", "parcela"]).size()
    dupe = dupe_counts[dupe_counts > 1]
    contratos_dup = sorted({c for c, p in dupe.index})
    extra_saldo = 0.0
    for (c, p), n in dupe.items():
        vals = pd.to_numeric(df[(df["contrato"] == c) & (df["parcela"] == p)]["saldo"], errors="coerce")
        extra_saldo += vals.iloc[1:].sum()
    issues["duplicados"] = {
        "linhas_extras": int(dupe.sum() - len(dupe)),
        "contratos": contratos_dup,
        "saldo_duplicado": float(extra_saldo),
    }

    # 2. Contratos sem status_contrato preenchido (nenhuma linha do contrato tem valor)
    sem_status = df.groupby("contrato")["status_contrato_norm"].apply(lambda x: x.isna().all())
    issues["sem_status_total"] = {"contratos": sorted(sem_status[sem_status].index.tolist())}
    # parcelas isoladas sem status (contrato tem status mas essa linha não)
    linha_sem_status = df[df["status_contrato_norm"].isna()]
    contratos_com_status = set(df.loc[df["status_contrato_norm"].notna(), "contrato"].unique())
    linha_sem_status_parcial = linha_sem_status[linha_sem_status["contrato"].isin(contratos_com_status)]
    issues["sem_status_parcial"] = {
        "linhas": linha_sem_status_parcial[["codigo", "nome", "contrato", "parcela", "status"]].to_dict("records")
    }

    # 3. Buracos na sequência de parcelas
    def _gaps(g):
        parcelas = sorted(g["parcela_n"].dropna().unique())
        if not parcelas:
            return None
        expected = set(range(int(min(parcelas)), int(max(parcelas)) + 1))
        missing = expected - set(int(p) for p in parcelas)
        return missing if missing else None

    gaps = df.groupby("contrato").apply(_gaps, include_groups=False).dropna()
    issues["buracos_parcela"] = {
        "contratos": {int(c): sorted(v) for c, v in gaps.items()},
    }

    # 4. valor_nf gravado como texto
    txt_valor = df[df["valor_nf"].apply(lambda x: isinstance(x, str))]
    issues["valor_texto"] = {
        "linhas": txt_valor[["codigo", "contrato", "parcela", "valor_nf"]].to_dict("records"),
    }

    # 5. dias_atraso com texto (categorias fora do padrão numérico)
    txt_dias = df[df["dias_atraso"].apply(lambda x: isinstance(x, str))]
    issues["dias_atraso_texto"] = {
        "total_linhas": len(txt_dias),
        "contratos": txt_dias["contrato"].nunique(),
        "valores": txt_dias["dias_atraso"].value_counts().to_dict(),
    }

    # 6. parcela com valor não numérico (ex.: "-")
    txt_parcela = df[df["parcela"].apply(lambda x: isinstance(x, str))]
    issues["parcela_texto"] = {
        "linhas": txt_parcela[["codigo", "contrato", "parcela", "status"]].to_dict("records"),
    }



    # 7. datas em formato misto (apenas no universo Contas a Receber: Hitech/Não Faturado não têm vencimento por natureza)
    ar_dates = df[df["status_contrato_norm"].isin(AR_STATUS)]
    venc_types = ar_dates["venc"].apply(lambda x: type(x).__name__).value_counts().to_dict()
    vencreal_types = ar_dates["venc_real"].apply(lambda x: type(x).__name__).value_counts().to_dict()
    issues["datas_mistas"] = {"vencimento": venc_types, "vencimento_real": vencreal_types}

    # 8. PAGO sem data de baixa
    pago_sem_baixa = df[(df["status_norm"] == "PAGO") & (df["data_baixa"].isna())]
    total_pago = int((df["status_norm"] == "PAGO").sum())
    issues["pago_sem_baixa"] = {
        "linhas": len(pago_sem_baixa),
        "total_pago": total_pago,
        "pct": (len(pago_sem_baixa) / total_pago * 100) if total_pago else 0,
    }

    # 9. Cobertura de cobrança incompleta dentro do mesmo contrato (vencido)
    def _cob_incompleta(g):
        vend = g[g["status_norm"] == "VENCIDO"]
        if len(vend) == 0:
            return None
        tem = vend["ativ_cobranca"].notna()
        return True if (tem.any() and not tem.all()) else None

    cob_gap = df.groupby("contrato").apply(_cob_incompleta, include_groups=False).dropna()
    issues["cobranca_incompleta"] = {"contratos": sorted(cob_gap.index.tolist())}

    # 10. Contratos com mais de um cliente (nome) ou código distintos
    nome_c = df.groupby("contrato")["nome"].nunique()
    nome_c = nome_c[nome_c > 1]
    codigo_c = df.groupby("contrato")["codigo"].nunique()
    codigo_c = codigo_c[codigo_c > 1]
    issues["contrato_multi_cliente"] = {
        "por_nome": sorted(nome_c.index.tolist()),
        "por_codigo": sorted(codigo_c.index.tolist()),
    }

    # 11. Grafia inconsistente de status_contrato (case)
    raw_notna = df[df["status_contrato"].notna()]
    case_mismatch = raw_notna[raw_notna["status_contrato"].astype(str) != raw_notna["status_contrato_norm"]]
    issues["grafia_status"] = {
        "linhas": case_mismatch[["codigo", "contrato", "status_contrato"]].drop_duplicates().to_dict("records"),
    }

    # 12. Status "À VENCER" já vencido (dias_atraso positivo) ou "VENCIDO" com dias negativo
    a_vencer_vencido = df[(df["status_norm"] == "À VENCER") & (df["dias_atraso_n"] > 0)]
    vencido_futuro = df[(df["status_norm"] == "VENCIDO") & (df["dias_atraso_n"] < 0)]
    issues["status_incoerente"] = {
        "a_vencer_ja_vencido": len(a_vencer_vencido),
        "contratos_a_vencer_ja_vencido": a_vencer_vencido["contrato"].nunique(),
        "vencido_no_futuro": len(vencido_futuro),
    }

    return issues


def _infer_data_base(df: pd.DataFrame) -> str:
    """A coluna DIAS DE ATRASO é (data-base - vencimento) para parcelas vencidas.
    Infere a data-base como (vencimento + dias de atraso) mais frequente entre as parcelas VENCIDAS."""
    vencido = df[df["status_norm"] == "VENCIDO"].copy()
    vencido["venc_dt"] = pd.to_datetime(vencido["venc"], errors="coerce", dayfirst=True)
    vencido = vencido.dropna(subset=["venc_dt", "dias_atraso_n"])
    if vencido.empty:
        return "não identificada"
    candidatas = vencido["venc_dt"] + pd.to_timedelta(vencido["dias_atraso_n"], unit="D")
    data_base = candidatas.dt.normalize().mode()
    if data_base.empty:
        return "não identificada"
    return data_base.iloc[0].strftime("%d/%m/%Y")


def process(file) -> tuple[dict, dict]:
    """Processa a planilha e devolve (metrics, issues)."""
    raw = _load_raw(file)
    df = _clean(raw)

    data_base = _infer_data_base(df)

    metrics = _build_metrics(df, data_base)
    issues = _build_issues(df)
    return metrics, issues
