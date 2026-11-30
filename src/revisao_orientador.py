"""
Análises pedidas no parecer do orientador sobre a V27 (26/11/2026).

Mesmo desenho da validação temporal: fotografia do dia 21, treino com os
créditos desembolsados de 2020 a 2024, teste com os de janeiro a setembro de 2025.

1. Métricas ponderadas pela censura (IPCW) no teste: índice de concordância de
   Uno e AUC dependente do tempo, na formulação de subdistribuição (o crédito
   quitado continua no conjunto de risco, como no modelo de Fine e Gray).
2. Sensibilidade ao choque de 2020: modelo treinado de 2021 a 2024 contra o
   treinado de 2020 a 2024.
3. Incidência acumulada de default no teste por faixa de risco previsto no dia 21
   (top 10%, de 10% a 30% e demais 70%).
4. Fator de inflação da variância (VIF) das variáveis do modelo.
5. Tradução operacional do top 10% por escritório: alertas por semana, defaults
   captados e saldo devedor em reais.

Saídas em reports/modelagem_v2/ (ipcw_temporal.csv, sensibilidade_pandemia.csv,
vif.csv, operacional_escritorios.csv) e reports/figuras_sprint6/cif_faixas_risco.png
"""

import logging
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from lifelines import CoxPHFitter
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import roc_auc_score
from sksurv.metrics import concordance_index_ipcw, cumulative_dynamic_auc
from sksurv.util import Surv
from statsmodels.stats.outliers_influence import variance_inflation_factor

from cox_v2 import BASE, OUT_DIR, REGRAS_SIMPLES, _captura_top, _cargar, _preparar
from fig_eda_v27 import incidencia_acumulada
from reconstruir_dataset import SALIDA_DESENL
from validacao_temporal import BLOQUE, FIM_TESTE, FIM_TREINO, INICIO_TESTE

LANDMARK = 21
TEMPOS   = [120, 150, 180]        # dias depois do dia 21 para a AUC dependente do tempo
TAU      = 365                    # horizonte do índice de Uno (dias depois do dia 21)
FIG_DIR  = Path(__file__).parent.parent / "reports" / "figuras_sprint6"
ESCRITORIOS = {23: "São Paulo", 31: "Sociedades Brasil", 44: "Cabo Frio"}


def _foto():
    df = _cargar(BLOQUE)
    datas = pd.read_csv(SALIDA_DESENL, parse_dates=["fecha_credito"]).set_index("CÓDIGO CRÉDITO")
    df = df.join(datas["fecha_credito"], on="CÓDIGO CRÉDITO")
    fin = df.groupby("CÓDIGO CRÉDITO").agg(T=("t_stop", "max"), y=("evento", "max"),
                                            cura=("evento_cura", "max"))
    t_max = fin["T"].max()
    inicio = (LANDMARK // BLOQUE) * BLOQUE
    foto = df[df["t_start"] == inicio].join(fin, on="CÓDIGO CRÉDITO")
    foto["status"] = np.where(foto["y"] == 1, 1, np.where(foto["cura"] == 1, 2, 0))
    foto["dur_fg"] = (np.where(foto["cura"] == 1, t_max, foto["T"]) - inicio).astype(float)
    foto["saldo_reais"] = foto["saldo_relativo"] * foto["total_credito"]
    return foto


def _riscos(tr, te, teste_bruto, rng):
    fg = CoxPHFitter(penalizer=0.01).fit(tr[BASE + ["dur_fg", "y"]], "dur_fg", "y")
    lr = LogisticRegression(max_iter=2000).fit(tr[BASE], tr["y"])
    r = {"fine_gray": fg.predict_partial_hazard(te[BASE]).to_numpy(),
         "logistica": lr.predict_proba(te[BASE])[:, 1]}
    for nome in ("regra_dias_sem_pagamento", "regra_pagamento_relativo"):
        col, sinal = REGRAS_SIMPLES[nome]
        r[nome] = sinal * teste_bruto[col].fillna(0).to_numpy() + 1e-9 * rng.random(len(te))
    return fg, r


def metricas_ipcw(tr, te, riscos):
    s_tr = Surv.from_arrays(tr["y"].astype(bool), tr["dur_fg"])
    s_te = Surv.from_arrays(te["y"].astype(bool), te["dur_fg"])
    linhas = []
    for nome, r in riscos.items():
        uno = concordance_index_ipcw(s_tr, s_te, r, tau=TAU)[0]
        aucs, auc_media = cumulative_dynamic_auc(s_tr, s_te, r, TEMPOS)
        linha = {"modelo": nome, "c_uno": uno, "auc_media_120_180": auc_media}
        linha.update({f"auc_t{t}": a for t, a in zip(TEMPOS, aucs)})
        linhas.append(linha)
    return pd.DataFrame(linhas)


def sensibilidade_pandemia(foto, teste, rng):
    linhas, coefs = [], {}
    for nome, inicio_treino in [("treino_2020_2024", "2020-01-01"), ("treino_2021_2024", "2021-01-01")]:
        treino = foto[(foto["fecha_credito"] >= inicio_treino) & (foto["fecha_credito"] < FIM_TREINO)]
        tr, te, _ = _preparar(treino.copy(), teste.copy(), BASE)
        fg, r = _riscos(tr, te, teste, rng)
        y = te["y"].to_numpy()
        s_tr = Surv.from_arrays(tr["y"].astype(bool), tr["dur_fg"])
        s_te = Surv.from_arrays(te["y"].astype(bool), te["dur_fg"])
        linhas.append({"modelo": nome, "creditos_treino": len(tr), "defaults_treino": int(tr["y"].sum()),
                       "auc": roc_auc_score(y, r["fine_gray"]),
                       "captura_top10": _captura_top(y, r["fine_gray"]),
                       "c_uno": concordance_index_ipcw(s_tr, s_te, r["fine_gray"], tau=TAU)[0]})
        coefs[nome] = np.exp(fg.params_)
    return pd.DataFrame(linhas), pd.DataFrame(coefs)


def figura_cif(teste, risco):
    pct = pd.Series(risco).rank(pct=True, ascending=False).to_numpy()
    faixas = np.select([pct <= 0.10, pct <= 0.30], ["Top 10% de risco", "De 10% a 30%"],
                       "Demais 70%")
    cores = {"Top 10% de risco": "#c0392b", "De 10% a 30%": "#e67e22", "Demais 70%": "#2471a3"}
    fig, ax = plt.subplots(figsize=(8, 4.5))
    resumo = []
    for faixa, cor in cores.items():
        m = faixas == faixa
        cif = incidencia_acumulada(teste.loc[m, "T"], teste.loc[m, "status"], 1) * 100
        cif = cif[cif.index <= 480]
        ax.step(cif.index, cif.values, where="post", color=cor, lw=2,
                label=f"{faixa} ({m.sum()} créditos)")
        resumo.append({"faixa": faixa, "creditos": int(m.sum()),
                       "defaults": int((teste.loc[m, "status"] == 1).sum()),
                       "cif_dia_180": float(cif[cif.index <= 180].iloc[-1]),
                       "cif_dia_365": float(cif[cif.index <= 365].iloc[-1])})
    ax.axvline(120, color="gray", lw=0.8, ls="--")
    ax.text(123, ax.get_ylim()[1] * 0.92, "dia 120: primeiro\ndefault possível", fontsize=8, color="gray")
    ax.set_xlabel("Dias desde o desembolso")
    ax.set_ylabel("Incidência acumulada de default (%)")
    ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v:.0f}".replace(".", ",")))
    ax.legend(frameon=False, fontsize=9, loc="upper left")
    for lado in ("top", "right"):
        ax.spines[lado].set_visible(False)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "cif_faixas_risco.png", dpi=200, bbox_inches="tight")
    plt.close(fig)
    return pd.DataFrame(resumo)


def vif(tr):
    x = np.column_stack([np.ones(len(tr)), tr[BASE].to_numpy(float)])
    return pd.DataFrame({"variavel": BASE,
                         "vif": [variance_inflation_factor(x, i + 1) for i in range(len(BASE))]}
                        ).sort_values("vif", ascending=False)


def operacional(teste, risco):
    n_top = int(np.ceil(0.10 * len(teste)))
    top = pd.Series(risco).rank(ascending=False, method="first").to_numpy() <= n_top
    t = teste.assign(top=top, escritorio=teste["ofi_id"].map(ESCRITORIOS),
                     semana=(teste["fecha_credito"] + pd.Timedelta(days=LANDMARK)).dt.to_period("W"))
    semanas = t["semana"].nunique()
    linhas = []
    for esc, g in list(t.groupby("escritorio")) + [("Total", t)]:
        gt = g[g["top"]]
        linhas.append({"escritorio": esc, "creditos_teste": len(g),
                       "alertas_top10": int(gt.shape[0]),
                       "alertas_por_semana": gt.shape[0] / semanas,
                       "defaults": int(g["y"].sum()), "defaults_no_top10": int(gt["y"].sum()),
                       "saldo_aberto_top10_reais": gt["saldo_reais"].sum(),
                       "saldo_aberto_total_reais": g["saldo_reais"].sum(),
                       "saldo_dos_defaults_no_top10_reais": gt.loc[gt["y"] == 1, "saldo_reais"].sum()})
    out = pd.DataFrame(linhas)
    out["pct_saldo_no_top10"] = 100 * out["saldo_aberto_top10_reais"] / out["saldo_aberto_total_reais"]
    logging.info("semanas no teste: %d", semanas)
    return out


def main():
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(message)s")
    rng = np.random.default_rng(42)
    foto = _foto()
    treino = foto[foto["fecha_credito"] < FIM_TREINO]
    teste = foto[(foto["fecha_credito"] >= INICIO_TESTE) & (foto["fecha_credito"] < FIM_TESTE)]
    tr, te, _ = _preparar(treino.copy(), teste.copy(), BASE)
    _, riscos = _riscos(tr, te, teste, rng)

    ipcw = metricas_ipcw(tr, te, riscos)
    ipcw.round(4).to_csv(OUT_DIR / "ipcw_temporal.csv", index=False)
    sens, coefs = sensibilidade_pandemia(foto, teste, rng)
    sens.round(4).to_csv(OUT_DIR / "sensibilidade_pandemia.csv", index=False)
    coefs.round(3).to_csv(OUT_DIR / "sensibilidade_pandemia_shr.csv")
    cif = figura_cif(teste, riscos["fine_gray"])
    cif.round(2).to_csv(OUT_DIR / "cif_faixas_risco.csv", index=False)
    v = vif(tr)
    v.round(2).to_csv(OUT_DIR / "vif.csv", index=False)
    op = operacional(teste, riscos["fine_gray"])
    op.round(1).to_csv(OUT_DIR / "operacional_escritorios.csv", index=False)
    with pd.option_context("display.width", 220, "display.max_columns", 20):
        for titulo, tab in [("IPCW", ipcw), ("SENSIBILIDADE", sens), ("SHR", coefs),
                            ("CIF", cif), ("VIF", v), ("OPERACIONAL", op)]:
            print(f"\n== {titulo}")
            print(tab.round(3))


if __name__ == "__main__":
    main()
