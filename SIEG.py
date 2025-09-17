import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
from datetime import datetime
import os, re
from unicodedata import normalize# --- coloque no topo do SIEG.py ---
from pathlib import Path
import sys, json
import os, sys, traceback, datetime

def _install_global_crashlog(logname="sieg_error.log"):
    def excepthook(exc_type, exc, tb):
        try:
            here = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else __file__)
            path = os.path.join(here, logname)
            with open(path, "a", encoding="utf-8") as f:
                f.write(f"\n[{datetime.datetime.now()}]\n")
                traceback.print_exception(exc_type, exc, tb, file=f)
        except Exception:
            pass
def resource_path(*parts):
    # quando empacotado, PyInstaller usa a pasta temporária _MEIPASS
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).parent))
    return base.joinpath(*parts)

# exemplo: ler o smtp_config.json dentro do exe
with open(resource_path("smtp_config.json"), encoding="utf-8") as f:
    SMTP_CFG = json.load(f)

# exemplo: abrir arquivo em assets
# template = resource_path("assets", "modelo_email.html")
# with open(template, encoding="utf-8") as f: ...python -m venv .venv
# .\.venv\Scripts\activate
# python -m pip install --upgrade pip wheel
# pip install pyinstaller

# ---------- helpers ----------
def _only_digits(s: str) -> str:
    return re.sub(r"\D+", "", str(s) if s is not None else "")

def _norm(s: str) -> str:
    s = "" if s is None else str(s)
    s = normalize("NFKD", s).encode("ASCII", "ignore").decode("ASCII")
    return re.sub(r"\s+", " ", s.strip()).lower()

def _pick_col(df, candidates):
    m = {_norm(c): c for c in df.columns}
    for c in candidates:
        k = _norm(c)
        if k in m: return m[k]
    # tolera pontuação diferente
    for c in candidates:
        k = re.sub(r"[^a-z0-9 ]+", "", _norm(c))
        for kk, orig in m.items():
            if re.sub(r"[^a-z0-9 ]+", "", kk) == k:
                return orig
    return None

def _status(venc_dt, today=None):
    if today is None: today = datetime.today()
    if pd.isna(venc_dt): return "Sem data"
    d = (venc_dt - today).days
    if d < 0: return "Vencido"
    if d <= 30: return "A vencer"
    return "No prazo"

# ---------- core ----------
def gerar_relatorio(path_sieg, path_cert, saida="Relatorio_SIEG_Certificados.xlsx"):
    df_sieg = pd.read_excel(path_sieg, dtype=str)
    df_cert = pd.read_excel(path_cert, dtype=str)

    cnpj_sieg = _pick_col(df_sieg, ["CPF_CNPJ"])
    cnpj_cert = _pick_col(df_cert, ["CPF_CNPJ"])
    if not cnpj_sieg or not cnpj_cert:
        raise ValueError("Não encontrei a coluna CNPJ em uma das planilhas.")

    col_resp = _pick_col(df_sieg, ["Responsável", "Responsavel"])
    col_emp  = _pick_col(df_sieg, ["Empresa", "Razão Social", "Razao Social", "Cliente", "Nome do Cliente"])
    col_venc = _pick_col(df_cert, ["Vencimento", "Validade", "Data de Vencimento", "Data Vencimento"])

    df_sieg["_CPF_CNPJ_"] = df_sieg[cnpj_sieg].map(_only_digits)
    df_cert["_CPF_CNPJ_"] = df_cert[cnpj_cert].map(_only_digits)

    keep = ["_CPF_CNPJ_"] + ([col_venc] if col_venc else [])
    df_cert_small = df_cert[keep].copy()

    merged = pd.merge(df_sieg, df_cert_small, on="_CPF_CNPJ_", how="left")

    out = pd.DataFrame()
    out["Responsavel"] = merged[col_resp] if col_resp else ""
    out["Empresa"]     = merged[col_emp] if col_emp else ""
    out["CPF_CNPJ"]        = merged["_CPF_CNPJ_"]

    if col_venc:
        venc = pd.to_datetime(merged[col_venc], errors="coerce", dayfirst=True)
        out["Vencimento"] = venc.dt.strftime("%d/%m/%Y").fillna("")
        out["Status"]     = [ _status(d) for d in venc ]
    else:
        out["Vencimento"] = ""
        out["Status"]     = "Sem data"

    out.to_excel(saida, index=False)

    # colore linhas (openpyxl)
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import PatternFill, Font

        wb = load_workbook(saida)
        ws = wb.active

        # cabeçalho escuro
        head_fill = PatternFill("solid", fgColor="222222")
        head_font = Font(color="FFFFFF", bold=True)
        for c in ws[1]:
            c.fill = head_fill
            c.font = head_font

        # encontra coluna Status
        status_col = None
        for i, c in enumerate(ws[1], start=1):
            if str(c.value).strip().lower() == "status":
                status_col = i; break

        # cores fortes: vermelho, amarelo, verde, cinza
        RED    = PatternFill("solid", fgColor="FFC7CE")  # vencido
        YELLOW = PatternFill("solid", fgColor="FFEB9C")  # a vencer
        GREEN  = PatternFill("solid", fgColor="C6EFCE")  # no prazo
        GRAY   = PatternFill("solid", fgColor="ECEFF1")  # sem data

        if status_col:
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                s = str(row[status_col-1].value or "").strip().lower()
                if s == "vencido":     fill = RED
                elif s == "a vencer":  fill = YELLOW
                elif s == "no prazo":  fill = GREEN
                else:                  fill = GRAY
                for cell in row: cell.fill = fill

        wb.save(saida)
    except Exception:
        pass

    try:
        os.startfile(saida)  # Windows
    except Exception:
        pass
    return saida

# ---------- UI (dark) ----------
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("SIEG x Certificados — Comparador por CNPJ")
        self.geometry("720x260")
        self.configure(bg="#000000")

        style = ttk.Style(self)
        try: style.theme_use("clam")
        except Exception: pass
        style.configure("TLabel", background="#000000", foreground="#FFFFFF", font=("Segoe UI", 10))
        style.configure("TButton", font=("Segoe UI", 10, "bold"))

        self.path_sieg = tk.StringVar()
        self.path_cert = tk.StringVar()

        ttk.Label(self, text="Anexe as planilhas SIEG e Certificados e gere o relatório colorido").pack(pady=(18,10))
        r1 = ttk.Frame(self); r1.pack(padx=18, pady=4, fill="x")
        r2 = ttk.Frame(self); r2.pack(padx=18, pady=4, fill="x")

        ttk.Label(r1, text="Planilha SIEG:").grid(row=0, column=0, sticky="w", padx=(0,8))
        ttk.Entry(r1, textvariable=self.path_sieg, width=70).grid(row=0, column=1, sticky="we")
        ttk.Button(r1, text="Selecionar", command=self.pick_sieg).grid(row=0, column=2, padx=(8,0))

        ttk.Label(r2, text="Planilha Certificados:").grid(row=0, column=0, sticky="w", padx=(0,8))
        ttk.Entry(r2, textvariable=self.path_cert, width=70).grid(row=0, column=1, sticky="we")
        ttk.Button(r2, text="Selecionar", command=self.pick_cert).grid(row=0, column=2, padx=(8,0))

        ttk.Button(self, text="GERAR RELATÓRIO", command=self.run, width=28).pack(pady=18)
        ttk.Label(self, text="Saída: Relatorio_SIEG_Certificados.xlsx", foreground="#AAAAAA").pack()

    def pick_sieg(self):
        p = filedialog.askopenfilename(title="Selecione a planilha SIEG", filetypes=[("Excel","*.xlsx *.xls")])
        if p: self.path_sieg.set(p)

    def pick_cert(self):
        p = filedialog.askopenfilename(title="Selecione a planilha Certificados", filetypes=[("Excel","*.xlsx *.xls")])
        if p: self.path_cert.set(p)

    def run(self):
        a, b = self.path_sieg.get().strip(), self.path_cert.get().strip()
        if not a or not b:
            messagebox.showwarning("Aviso","Selecione as duas planilhas.")
            return
        try:
            saida = gerar_relatorio(a, b)
            messagebox.showinfo("Pronto", f"Relatório gerado: {saida}")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

if __name__ == "__main__":
    # Dependências: pip install pandas openpyxl
    App().mainloop()
