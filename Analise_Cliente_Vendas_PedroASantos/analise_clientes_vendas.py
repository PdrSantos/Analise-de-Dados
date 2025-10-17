import os
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter, MaxNLocator

from docx import Document
from docx.shared import Inches

from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Image,
                                Table, TableStyle)
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors

# ===================== utilidades de dados =====================

def normalizar_colunas(df: pd.DataFrame) -> pd.DataFrame:
    """Padroniza cabeçalhos (minúsculas + underscore)."""
    df = df.copy()
    df.columns = [str(c).strip().lower().replace(" ", "_") for c in df.columns]
    return df

def para_numero(s: pd.Series) -> pd.Series:
    """Converte série para numérico aceitando vírgula decimal."""
    if pd.api.types.is_numeric_dtype(s): return s
    return pd.to_numeric(s.astype(str).str.replace(",", ".").str.replace(" ", ""), errors="coerce")

def para_data(s: pd.Series) -> pd.Series:
    """Converte série para datetime (dia-primeiro)."""
    if pd.api.types.is_datetime64_any_dtype(s): return s
    return pd.to_datetime(s, errors="coerce", dayfirst=True)

def garantir_total(df: pd.DataFrame, col_qtd: str, col_preco: str, col_total: str) -> str:
    """Garante coluna 'total' (se ausente ou NaN, cria qtd*preço)."""
    if not col_total or col_total not in df.columns:
        df["valor_total_calc"] = para_numero(df[col_qtd]) * para_numero(df[col_preco])
        return "valor_total_calc"
    df[col_total] = para_numero(df[col_total])
    if df[col_total].notna().sum() == 0:
        df["valor_total_calc"] = para_numero(df[col_qtd]) * para_numero(df[col_preco])
        return "valor_total_calc"
    return col_total

def detectar_coluna_pedido(df: pd.DataFrame) -> str | None:
    cands = [c for c in df.columns if any(kw in c for kw in
        ["pedido","ordem","order","nota","nf","id_pedido","idpedido","numero_pedido","n_pedido"])]
    return cands[0] if cands else None

def fmt_milhar(x, pos):
    try: return f"{int(x):,}".replace(",", ".")
    except: return str(x)

def usar_log(y, limite=100.0) -> bool:
    """Habilita escala log se max/min for muito grande."""
    y = np.asarray(y, dtype=float)
    y = y[~np.isnan(y)]
    y = y[y > 0]
    if y.size == 0: return False
    return y.max() / max(y.min(), 1e-9) > limite

def aplicar_fmt(ax, escalar_log=False):
    ax.yaxis.set_major_formatter(FuncFormatter(fmt_milhar))
    ax.xaxis.set_major_locator(MaxNLocator(nbins=10))
    if escalar_log:
        ax.set_yscale("log")
        ymin, ymax = ax.get_ylim()
        if ymin <= 0: ax.set_ylim(bottom=1, top=ymax)
    for lbl in ax.get_xticklabels():
        lbl.set_rotation(45); lbl.set_ha("right")

def salvar_fig(png: str):
    plt.tight_layout(); plt.savefig(png, dpi=160, bbox_inches="tight"); plt.close()

# ===================== gráficos solicitados =====================

def hist_idade(df: pd.DataFrame, col_idade: str, saida_png: str):
    dados = para_numero(df[col_idade]).dropna()
    if dados.empty: return None
    q1, q3 = np.percentile(dados, [25, 75]); iqr = max(q3 - q1, 1e-9)
    bw = 2 * iqr * (len(dados) ** (-1/3))
    if bw <= 0:
        bins = 10
    else:
        bins = int(np.clip(np.ceil((dados.max() - dados.min()) / bw), 8, 40))

    plt.figure()
    plt.hist(dados, bins=bins)
    plt.title(f"Histograma da Idade dos Clientes (bins={bins})")
    plt.xlabel("Idade"); plt.ylabel("Frequência")
    salvar_fig(saida_png); return saida_png

def barras_qtd_por_produto(df: pd.DataFrame, col_prod: str, col_qtd: str, saida_png: str, top_n=15):
    g = (df.groupby(col_prod)[col_qtd].sum().sort_values(ascending=False))
    if g.empty: return None
    if len(g) > top_n:
        top = g.head(top_n); outros = g.iloc[top_n:].sum()
        g_plot = pd.concat([top, pd.Series({"Outros": outros}, dtype=top.dtype)])
    else:
        g_plot = g
    plt.figure(); ax = plt.gca()
    g_plot.plot(kind="bar", ax=ax)
    ax.set_title("Quantidade de Vendas por Produto (Top)")
    ax.set_xlabel("Produto"); ax.set_ylabel("Quantidade")
    aplicar_fmt(ax, usar_log(g_plot.values))
    salvar_fig(saida_png); return saida_png

def pizza_vendas_por_cidade(df: pd.DataFrame, col_cidade: str, col_total: str, saida_png: str, top_n=8):
    if col_cidade not in df.columns: return None
    if col_total in df.columns:
        serie = df.groupby(col_cidade)[col_total].sum().sort_values(ascending=False)
    else:
        serie = df[col_cidade].value_counts()
    if serie.empty: return None
    if len(serie) > top_n:
        top = serie.head(top_n); outras = serie.iloc[top_n:].sum()
        serie_plot = pd.concat([top, pd.Series({"Outras": outras}, dtype=top.dtype)])
    else:
        serie_plot = serie
    sizes = serie_plot.values; labels = serie_plot.index.astype(str)
    plt.figure()
    plt.pie(sizes, labels=labels,
            autopct=lambda p: f"{p:.1f}%\n({int(round(p/100.0*sizes.sum()))})",
            startangle=90)
    plt.title("Distribuição de Vendas por Cidade")
    plt.axis("equal")
    salvar_fig(saida_png); return saida_png

def serie_vendas_por_ano(df: pd.DataFrame, col_data: str, col_total: str, saida_png: str):
    if col_data not in df.columns: return None
    tmp = df[[col_data, col_total]].dropna()
    if tmp.empty: return None
    tmp["ano"] = tmp[col_data].dt.year
    g = tmp.groupby("ano")[col_total].sum().sort_index()
    if g.empty: return None
    plt.figure(); ax = plt.gca()
    ax.plot(g.index.astype(str), g.values, marker="o")
    ax.set_title("Vendas por Ano (Faturamento)")
    ax.set_xlabel("Ano"); ax.set_ylabel("Faturamento")
    aplicar_fmt(ax, usar_log(g.values))
    salvar_fig(saida_png); return saida_png

# ===================== DOCX e PDF =====================

def gerar_docx(caminho_docx: str, meta: dict, ausentes_por_col: dict, imagens: list[str], mapas_cols: dict):
    doc = Document()
    doc.add_heading("Atividade prática – Análise Exploratória", 0)

    doc.add_heading("1) Preparação dos dados", level=1)
    doc.add_paragraph(f"Arquivo: {meta['arquivo']}")
    doc.add_paragraph(f"Tamanho: {meta['n_linhas']} linhas × {meta['n_colunas']} colunas")
    doc.add_paragraph(f"Valores ausentes (total): {meta['ausentes_total']}")
    doc.add_paragraph("Ausentes por coluna:")
    for k, v in ausentes_por_col.items():
        doc.add_paragraph(f"• {k}: {int(v)}")

    doc.add_heading("2) Mapeamento de colunas", level=1)
    doc.add_paragraph(" • ".join([f"{k}: {v}" for k, v in mapas_cols.items()]))

    doc.add_heading("3) Gráficos solicitados", level=1)
    for p in imagens:
        doc.add_paragraph(os.path.basename(p))
        doc.add_picture(p, width=Inches(6))

    doc.save(caminho_docx)

def gerar_pdf(caminho_pdf: str, resumo: dict,
              estatisticas_df: pd.DataFrame,
              dist_cidade_df: pd.DataFrame,
              dist_produto_df: pd.DataFrame,
              top_clientes_df: pd.DataFrame,
              vendas_ano_df: pd.DataFrame,
              imagens: list[str]):
    styles = getSampleStyleSheet()
    story = []

    story.append(Paragraph("Relatório – Análise Exploratória", styles["Title"]))
    story.append(Paragraph(datetime.now().strftime("%d/%m/%Y %H:%M"), styles["Normal"]))
    story.append(Spacer(1, 0.5*cm))

    resumo_txt = (
        f"Linhas: {resumo['n_linhas']} • Colunas: {resumo['n_colunas']} • "
        f"Faturamento total: {resumo['soma_receita']:.2f} • Ticket médio: {resumo['ticket_medio']:.2f}"
    )
    story.append(Paragraph(resumo_txt, styles["BodyText"]))
    story.append(Spacer(1, 0.3*cm))

    def tabela_simple(titulo, dados):
        story.append(Paragraph(f"<b>{titulo}</b>", styles["Heading2"]))
        t = Table(dados, hAlign="LEFT")
        t.setStyle(TableStyle([
            ("GRID", (0,0), (-1,-1), 0.4, colors.black),
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#EEEEEE")),
            ("FONT", (0,0), (-1,-1), "Helvetica", 9),
        ]))
        story.append(t); story.append(Spacer(1, 0.3*cm))

    # Estatísticas descritivas
    if not estatisticas_df.empty:
        dados = [["Variável","Média","Mediana","Mínimo","Máximo"]]
        for var, linha in estatisticas_df.iterrows():
            def f(v): 
                return "" if pd.isna(v) else f"{float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X",".")
            dados.append([var, f(linha["média"]), f(linha["mediana"]), f(linha["mínimo"]), f(linha["máximo"])])
        tabela_simple("Estatísticas descritivas", dados)

    # Distribuições
    if not dist_cidade_df.empty:
        dados = [["Cidade","Contagem"]]+[[str(r[0]), int(r[1])] for r in dist_cidade_df.head(20).values]
        tabela_simple("Distribuição por cidade (Top)", dados)

    if not dist_produto_df.empty:
        dados = [["Produto","Contagem"]]+[[str(r[0]), int(r[1])] for r in dist_produto_df.head(20).values]
        tabela_simple("Distribuição por produto (Top)", dados)

    # Top clientes
    if not top_clientes_df.empty:
        dados = [["Cliente","Faturamento"]]+[[str(r[0]), f"{float(r[1]):,.2f}".replace(",", "X").replace(".", ",").replace("X",".")]
                                             for r in top_clientes_df.values]
        tabela_simple("Top 10 clientes por faturamento", dados)

    # Vendas por ano
    if not vendas_ano_df.empty:
        dados = [["Ano","Faturamento"]]+[[str(int(r[0])), f"{float(r[1]):,.2f}".replace(",", "X").replace(".", ",").replace("X",".")]
                                         for r in vendas_ano_df.values]
        tabela_simple("Vendas por ano (soma de valor_total)", dados)

    # Gráficos
    story.append(Paragraph("<b>Gráficos</b>", styles["Heading2"]))
    for p in imagens:
        story.append(Image(p, width=16*cm, height=9*cm)); story.append(Spacer(1, 0.2*cm))

    doc = SimpleDocTemplate(caminho_pdf, pagesize=A4,
                            rightMargin=1.5*cm, leftMargin=1.5*cm,
                            topMargin=1.5*cm, bottomMargin=1.5*cm)
    doc.build(story)

# ===================== núcleo da análise =====================

def executar_analise(caminho_excel: str,
                     col_data: str, col_cliente: str, col_produto: str,
                     col_qtd: str, col_preco: str, col_total: str,
                     col_idade: str, col_cidade: str,
                     pasta_saida: str, area_log) -> tuple[str, str]:

    def log(msg):
        print(msg)
        area_log.configure(state="normal"); area_log.insert("end", msg + "\n")
        area_log.see("end"); area_log.configure(state="disabled"); area_log.update_idletasks()

    os.makedirs(pasta_saida, exist_ok=True)

    # Carregar e preparar
    log("Lendo planilha...")
    df = pd.read_excel(caminho_excel)
    df = normalizar_colunas(df)

    if col_data in df.columns:   df[col_data]  = para_data(df[col_data])
    if col_idade in df.columns:  df[col_idade] = para_numero(df[col_idade])
    if col_qtd in df.columns:    df[col_qtd]   = para_numero(df[col_qtd])
    if col_preco in df.columns:  df[col_preco] = para_numero(df[col_preco])

    col_total = garantir_total(df, col_qtd, col_preco, col_total)

    # Metadados / Ausentes
    n_linhas, n_colunas = df.shape
    ausentes_total = int(df.isna().sum().sum())
    ausentes_por_col = df.isna().sum().to_dict()

    # Estatísticas descritivas (idade, preço, total)
    def descr(s: pd.Series):
        s = s.dropna()
        return pd.Series({
            "média":   float(s.mean()) if len(s) else np.nan,
            "mediana": float(s.median()) if len(s) else np.nan,
            "mínimo":  float(s.min()) if len(s) else np.nan,
            "máximo":  float(s.max()) if len(s) else np.nan
        })
    stats_idade = descr(df[col_idade]) if col_idade in df.columns else pd.Series(dtype=float)
    stats_preco = descr(df[col_preco]) if col_preco in df.columns else pd.Series(dtype=float)
    stats_total = descr(df[col_total]) if col_total in df.columns else pd.Series(dtype=float)
    estatisticas_df = pd.DataFrame({"idade": stats_idade, "preço": stats_preco, "valor_total": stats_total}).T
    estatisticas_df.to_csv(os.path.join(pasta_saida, "estatisticas_descritivas.csv"), encoding="utf-8-sig")

    # >>> LOG: estatísticas descritivas
    def _fmt(v): return "-" if pd.isna(v) else f"{float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X",".")
    log("\n=== Estatísticas descritivas ===")
    for variavel, linha in estatisticas_df.iterrows():
        log(
            f"{variavel.capitalize():<12} | "
            f"Média: {_fmt(linha['média'])}  | "
            f"Mediana: {_fmt(linha['mediana'])}  | "
            f"Mín: {_fmt(linha['mínimo'])}  | "
            f"Máx: {_fmt(linha['máximo'])}"
        )
    log("")

    # Distribuições por cidade / produto (contagem)
    dist_cidade = (df[col_cidade].value_counts().rename_axis(col_cidade).reset_index(name="contagem")
                   if col_cidade in df.columns else pd.DataFrame())
    dist_produto = (df[col_produto].value_counts().rename_axis(col_produto).reset_index(name="contagem")
                   if col_produto in df.columns else pd.DataFrame())
    if not dist_cidade.empty:
        dist_cidade.to_csv(os.path.join(pasta_saida, "distribuicao_por_cidade.csv"), index=False, encoding="utf-8-sig")
    if not dist_produto.empty:
        dist_produto.to_csv(os.path.join(pasta_saida, "distribuicao_por_produto.csv"), index=False, encoding="utf-8-sig")

    # >>> LOG: distribuições (top 10)
    if not dist_cidade.empty:
        log("Top cidades (contagem):")
        for _, r in dist_cidade.head(10).iterrows():
            log(f" - {r[col_cidade]}: {int(r['contagem'])}")
        log("")
    if not dist_produto.empty:
        log("Top produtos (contagem):")
        for _, r in dist_produto.head(10).iterrows():
            log(f" - {r[col_produto]}: {int(r['contagem'])}")
        log("")

    # Top 10 clientes (soma do total)
    top_clientes = (df.groupby(col_cliente)[col_total].sum().sort_values(ascending=False).head(10).reset_index()
                    if col_cliente in df.columns else pd.DataFrame())
    if not top_clientes.empty:
        top_clientes.to_csv(os.path.join(pasta_saida, "top10_clientes.csv"), index=False, encoding="utf-8-sig")

    # >>> LOG: top 10 clientes
    if not top_clientes.empty:
        log("Top 10 clientes por faturamento:")
        for _, r in top_clientes.iterrows():
            log(f" - {r[col_cliente]}: {_fmt(r[col_total])}")
        log("")

    # Evolução por ano (soma do total)
    vendas_ano = pd.DataFrame()
    if col_data in df.columns:
        tmp = df[[col_data, col_total]].dropna()
        if not tmp.empty:
            tmp["ano"] = tmp[col_data].dt.year
            vendas_ano = tmp.groupby("ano")[col_total].sum().reset_index().sort_values("ano")
            vendas_ano.to_csv(os.path.join(pasta_saida, "vendas_por_ano.csv"), index=False, encoding="utf-8-sig")

    # Ticket médio informativo
    col_pedido = detectar_coluna_pedido(df)
    if col_pedido and col_pedido in df.columns:
        ticket_medio = float(df.groupby(col_pedido)[col_total].sum().mean())
    else:
        ticket_medio = float(df[col_total].dropna().mean())

    log(f"Linhas: {n_linhas} | Colunas: {n_colunas}")
    log(f"Faturamento total: {float(df[col_total].sum()):.2f}")
    log(f"Ticket médio: {ticket_medio:.2f}")

    # >>> LOG: evolução anual
    if not vendas_ano.empty:
        log("\nVendas por ano (faturamento):")
        for _, r in vendas_ano.iterrows():
            log(f" - {int(r['ano'])}: {_fmt(r[col_total])}")
        log("")

    # ===== Gráficos:
    imagens = []

    # Histograma idade
    if col_idade in df.columns:
        p = os.path.join(pasta_saida, "graf_hist_idade.png")
        if hist_idade(df, col_idade, p): imagens.append(p); log("Gerado: Histograma da Idade")

    # Barras qtd por produto
    if col_produto in df.columns and col_qtd in df.columns:
        p = os.path.join(pasta_saida, "graf_barras_qtd_produto.png")
        if barras_qtd_por_produto(df, col_produto, col_qtd, p, top_n=15): imagens.append(p); log("Gerado: Barras Quantidade por Produto")

    # Pizza por cidade
    if col_cidade in df.columns:
        p = os.path.join(pasta_saida, "graf_pizza_cidade.png")
        if pizza_vendas_por_cidade(df, col_cidade, col_total, p, top_n=8): imagens.append(p); log("Gerado: Pizza por Cidade")

    # Linha por ano
    if col_data in df.columns:
        p = os.path.join(pasta_saida, "graf_linha_vendas_ano.png")
        if serie_vendas_por_ano(df, col_data, col_total, p): imagens.append(p); log("Gerado: Série por Ano")

    # ===== DOCX
    caminho_docx = os.path.join(pasta_saida, "Relatorio_Exploratorio.docx")
    meta = {"arquivo": os.path.basename(caminho_excel),
            "n_linhas": n_linhas, "n_colunas": n_colunas,
            "ausentes_total": ausentes_total}
    mapas_cols = {
        "data": col_data, "cliente": col_cliente, "produto": col_produto,
        "quantidade": col_qtd, "preço": col_preco, "valor_total": col_total,
        "idade": col_idade, "cidade": col_cidade
    }
    gerar_docx(caminho_docx, meta, ausentes_por_col, imagens, mapas_cols)
    log(f"DOCX gerado: {caminho_docx}")

    # ===== PDF
    caminho_pdf = os.path.join(pasta_saida, "Relatorio_Exploratorio.pdf")
    resumo = {"n_linhas": n_linhas, "n_colunas": n_colunas,
              "soma_receita": float(df[col_total].sum()), "ticket_medio": ticket_medio}
    gerar_pdf(caminho_pdf, resumo, estatisticas_df, dist_cidade, dist_produto, top_clientes, vendas_ano, imagens)
    log(f"PDF gerado: {caminho_pdf}")

    return caminho_docx, caminho_pdf

# ===================== GUI =====================

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Análise de Vendas — Relatório Completo")
        self.geometry("940x700")

        # estados
        self.caminho_excel = tk.StringVar()
        self.pasta_saida = tk.StringVar(value=os.path.abspath("."))

        self.col_data = tk.StringVar()
        self.col_cliente = tk.StringVar()
        self.col_produto = tk.StringVar()
        self.col_qtd = tk.StringVar()
        self.col_preco = tk.StringVar()
        self.col_total = tk.StringVar()
        self.col_idade = tk.StringVar()
        self.col_cidade = tk.StringVar()

        self.df_cols = []
        self._montar_ui()

    def _montar_ui(self):
        frm_files = ttk.LabelFrame(self, text="Arquivos")
        frm_files.pack(fill="x", padx=10, pady=8)
        ttk.Label(frm_files, text="Excel:").grid(row=0, column=0, padx=5, pady=5, sticky="w")
        ttk.Entry(frm_files, textvariable=self.caminho_excel, width=72).grid(row=0, column=1, padx=5, pady=5)
        ttk.Button(frm_files, text="Selecionar…", command=self._sel_excel).grid(row=0, column=2, padx=5)
        ttk.Label(frm_files, text="Pasta saída:").grid(row=1, column=0, padx=5, pady=5, sticky="w")
        ttk.Entry(frm_files, textvariable=self.pasta_saida, width=72).grid(row=1, column=1, padx=5, pady=5)
        ttk.Button(frm_files, text="Escolher…", command=self._sel_pasta).grid(row=1, column=2, padx=5)

        frm_map = ttk.LabelFrame(self, text="Mapeamento de Colunas")
        frm_map.pack(fill="x", padx=10, pady=8)
        self._linha_combo(frm_map, "Data da venda:", self.col_data, 0)
        self._linha_combo(frm_map, "Cliente:", self.col_cliente, 1)
        self._linha_combo(frm_map, "Produto:", self.col_produto, 2)
        self._linha_combo(frm_map, "Quantidade:", self.col_qtd, 3)
        self._linha_combo(frm_map, "Preço:", self.col_preco, 4)
        self._linha_combo(frm_map, "Valor total:", self.col_total, 5)
        self._linha_combo(frm_map, "Idade do cliente:", self.col_idade, 6)
        self._linha_combo(frm_map, "Cidade:", self.col_cidade, 7)
        ttk.Button(frm_map, text="Detectar Colunas", command=self._detectar_cols).grid(row=8, column=0, padx=5, pady=5, sticky="w")

        frm_actions = ttk.Frame(self); frm_actions.pack(fill="x", padx=10, pady=5)
        ttk.Button(frm_actions, text="Executar Análise e Gerar Saídas", command=self._executar).pack(side="left", padx=5)
        ttk.Button(frm_actions, text="Sair", command=self.destroy).pack(side="right", padx=5)

        frm_log = ttk.LabelFrame(self, text="Log")
        frm_log.pack(fill="both", expand=True, padx=10, pady=8)
        self.txt_log = tk.Text(frm_log, height=20, state="disabled")
        self.txt_log.pack(fill="both", expand=True, padx=5, pady=5)

    def _linha_combo(self, parent, rotulo, var, linha):
        ttk.Label(parent, text=rotulo).grid(row=linha, column=0, sticky="w", padx=5, pady=4)
        cb = ttk.Combobox(parent, textvariable=var, values=self.df_cols, state="readonly", width=54)
        cb.grid(row=linha, column=1, padx=5, pady=4)

    def _sel_excel(self):
        path = filedialog.askopenfilename(title="Selecione o Excel", filetypes=[("Excel", "*.xlsx *.xls")])
        if not path: return
        self.caminho_excel.set(path)
        try:
            df = pd.read_excel(path); self.df_cols = list(normalizar_colunas(df).columns)
        except Exception as e:
            messagebox.showerror("Erro", f"Não consegui ler o Excel:\n{e}"); self.df_cols=[]
        self._detectar_cols()

    def _sel_pasta(self): 
        pasta = filedialog.askdirectory(title="Selecione a pasta de saída")
        if pasta: self.pasta_saida.set(pasta)

    def _detectar_cols(self):
        if not self.caminho_excel.get():
            messagebox.showinfo("Info", "Selecione primeiro um arquivo Excel."); return
        try:
            df = pd.read_excel(self.caminho_excel.get())
            cols = list(normalizar_colunas(df).columns)
            self.df_cols = cols
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao ler Excel:\n{e}"); return

        def pick(keys):
            for c in cols:
                if any(k in c for k in keys): return c
            return ""

        self.col_data.set(pick(["data","date","venda"]))
        self.col_cliente.set(pick(["cliente","customer","nome"]))
        self.col_produto.set(pick(["produto","item","sku"]))
        self.col_qtd.set(pick(["qtd","quant","quantity","qtde"]))
        self.col_preco.set(pick(["preço","preco","price","valor_unit","vl_unit","valorunit"]))
        tot = [c for c in cols if any(k in c for k in ["receita","fatur","valor_total","total","venda","vl_total"]) and "data" not in c]
        self.col_total.set(tot[0] if tot else "")
        self.col_idade.set(pick(["idade","age"]))
        self.col_cidade.set(pick(["cidade","city","municipio","município"]))

        # refresh combos
        for w in self.winfo_children():
            if isinstance(w, ttk.LabelFrame) and "Mapeamento" in w.cget("text"):
                for cb in w.winfo_children():
                    if isinstance(cb, ttk.Combobox):
                        cb["values"] = self.df_cols

        self._log(f"Colunas detectadas: {self.df_cols}")

    def _log(self, msg):
        print(msg)
        self.txt_log.configure(state="normal"); self.txt_log.insert("end", msg + "\n")
        self.txt_log.see("end"); self.txt_log.configure(state="disabled")

    def _executar(self):
        if not os.path.isfile(self.caminho_excel.get()):
            messagebox.showerror("Erro", "Selecione um Excel válido."); return
        if not os.path.isdir(self.pasta_saida.get()):
            messagebox.showerror("Erro", "Selecione uma pasta de saída válida."); return
        try:
            docx_path, pdf_path = executar_analise(
                caminho_excel=self.caminho_excel.get(),
                col_data=self.col_data.get().strip(),
                col_cliente=self.col_cliente.get().strip(),
                col_produto=self.col_produto.get().strip(),
                col_qtd=self.col_qtd.get().strip(),
                col_preco=self.col_preco.get().strip(),
                col_total=self.col_total.get().strip(),
                col_idade=self.col_idade.get().strip(),
                col_cidade=self.col_cidade.get().strip(),
                pasta_saida=self.pasta_saida.get(),
                area_log=self.txt_log
            )
            messagebox.showinfo("Sucesso", f"DOCX: {docx_path}\nPDF:  {pdf_path}")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

if __name__ == "__main__":
    App().mainloop()
