import os
import re
import sqlite3
import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd

DB_NAME = "schulz_metrologia.db"
OUTPUT_DIR = "certificados_emitidos"


# ==============================================================================
# 1. BANCO DE DADOS RELACIONAL (SQLITE)
# ==============================================================================
def inicializar_banco():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS tecnicos (
            id_tecnico INTEGER PRIMARY KEY AUTOINCREMENT,
            nome TEXT NOT NULL,
            matricula TEXT UNIQUE NOT NULL
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS equipamentos (
            id_equipamento INTEGER PRIMARY KEY AUTOINCREMENT,
            tag TEXT UNIQUE NOT NULL,
            descricao TEXT NOT NULL,
            fabricante TEXT,
            tolerancia_max REAL NOT NULL
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS medicoes (
            id_medicao INTEGER PRIMARY KEY AUTOINCREMENT,
            id_equipamento INTEGER NOT NULL,
            id_tecnico INTEGER NOT NULL,
            valor_nominal REAL NOT NULL,
            valor_medido REAL NOT NULL,
            erro_calculado REAL NOT NULL,
            status TEXT NOT NULL,
            data_calibracao TEXT NOT NULL,
            FOREIGN KEY (id_equipamento) REFERENCES equipamentos(id_equipamento),
            FOREIGN KEY (id_tecnico) REFERENCES tecnicos(id_tecnico)
        )
    """)

    conn.commit()
    conn.close()


# ==============================================================================
# 2. MÓDULO DE INGESTÃO E SANEAMENTO (ETL)
# ==============================================================================
def limpar_texto(valor):
    if pd.isna(valor) or valor is None:
        return "NAO_INFORMADO"
    texto = str(valor).strip().upper()
    texto = re.sub(r"[^A-Z0-9À-Ú\s\-_./]", "", texto)
    texto = re.sub(r"\s+", " ", texto)
    return texto if texto else "NAO_INFORMADO"


def limpar_numero(valor, padrao=0.0):
    if pd.isna(valor) or valor is None:
        return padrao
    if isinstance(valor, (int, float)):
        return float(valor)
    texto = str(valor).strip().replace(",", ".")
    texto = re.sub(r"[^0-9.\-]", "", texto)
    try:
        return float(texto)
    except ValueError:
        return padrao


def processar_planilha_etl(caminho_arquivo):
    ext = os.path.splitext(caminho_arquivo)[1].lower()
    if ext == ".csv":
        df = pd.read_csv(caminho_arquivo, sep=None, engine="python")
    elif ext in [".xlsx", ".xls"]:
        df = pd.read_excel(caminho_arquivo)
    else:
        raise ValueError("Formato inválido. Utilize arquivos .xlsx, .xls ou .csv.")

    # Padroniza nomes das colunas
    df.columns = [limpar_texto(c).replace(" ", "_") for c in df.columns]

    colunas_esperadas = {
        "TAG", "DESCRICAO", "FABRICANTE", "TOLERANCIA",
        "VALOR_NOMINAL", "VALOR_MEDIDO", "TECNICO", "MATRICULA"
    }
    if not colunas_esperadas.issubset(set(df.columns)):
        raise ValueError(
            f"Colunas obrigatórias ausentes.\nEsperado: {sorted(colunas_esperadas)}\n"
            f"Encontrado: {sorted(df.columns)}"
        )

    # Remove linhas completamente vazias
    df.dropna(how="all", inplace=True)

    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    registros_processados = 0
    data_hoje = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    for _, row in df.iterrows():
        tag = limpar_texto(row["TAG"])
        if tag == "NAO_INFORMADO":
            continue

        descricao = limpar_texto(row["DESCRICAO"])
        fabricante = limpar_texto(row["FABRICANTE"])
        tolerancia = abs(limpar_numero(row["TOLERANCIA"], 0.05))
        nominal = limpar_numero(row["VALOR_NOMINAL"], 0.0)
        medido = limpar_numero(row["VALOR_MEDIDO"], 0.0)
        tecnico_nome = limpar_texto(row["TECNICO"])
        matricula = limpar_texto(row["MATRICULA"])

        # Cálculo metrológico: erro absoluto <= tolerância
        erro = round(abs(medido - nominal), 4)
        status = "APROVADO" if erro <= tolerancia else "REPROVADO"

        # Upsert Técnico
        cursor.execute(
            "INSERT OR IGNORE INTO tecnicos (nome, matricula) VALUES (?, ?)",
            (tecnico_nome, matricula)
        )
        cursor.execute("SELECT id_tecnico FROM tecnicos WHERE matricula = ?", (matricula,))
        id_tecnico = cursor.fetchone()[0]

        # Upsert Equipamento
        cursor.execute(
            """INSERT INTO equipamentos (tag, descricao, fabricante, tolerancia_max)
               VALUES (?, ?, ?, ?)
               ON CONFLICT(tag) DO UPDATE SET
                   descricao=excluded.descricao,
                   fabricante=excluded.fabricante,
                   tolerancia_max=excluded.tolerancia_max""",
            (tag, descricao, fabricante, tolerancia)
        )
        cursor.execute("SELECT id_equipamento FROM equipamentos WHERE tag = ?", (tag,))
        id_equipamento = cursor.fetchone()[0]

        # Inserção da Medição
        cursor.execute(
            """INSERT INTO medicoes
               (id_equipamento, id_tecnico, valor_nominal, valor_medido, erro_calculado, status, data_calibracao)
               VALUES (?, ?, ?, ?, ?, ?, ?)""",
            (id_equipamento, id_tecnico, nominal, medido, erro, status, data_hoje)
        )
        registros_processados += 1

    conn.commit()
    conn.close()
    return registros_processados


# ==============================================================================
# 3. MOTOR DE EMISSÃO DE CERTIFICADOS (CONSULTA RELACIONAL JOIN)
# ==============================================================================
def consultar_medicoes_consolidadas():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    query = """
        SELECT
            m.id_medicao,
            e.tag,
            e.descricao,
            e.fabricante,
            e.tolerancia_max,
            m.valor_nominal,
            m.valor_medido,
            m.erro_calculado,
            m.status,
            t.nome,
            t.matricula,
            m.data_calibracao
        FROM medicoes m
        INNER JOIN equipamentos e ON m.id_equipamento = e.id_equipamento
        INNER JOIN tecnicos t ON m.id_tecnico = t.id_tecnico
        ORDER BY m.id_medicao DESC
    """
    cursor.execute(query)
    rows = cursor.fetchall()
    conn.close()
    return rows


def gerar_certificados_em_lote():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    registros = consultar_medicoes_consolidadas()
    if not registros:
        raise ValueError("Nenhuma medição encontrada no banco SQLite.")

    arquivos_gerados = []
    for reg in registros:
        (id_med, tag, desc, fab, tol, nom, med, erro, status, tec, mat, data_cal) = reg
        nome_arquivo = f"CERTIFICADO_{tag}_{id_med}_{status}.html"
        caminho_completo = os.path.join(OUTPUT_DIR, nome_arquivo)
        cor_status = "#1b7e3c" if status == "APROVADO" else "#c0392b"

        html = f"""<!DOCTYPE html>
<html lang="pt-br">
<head>
<meta charset="UTF-8">
<title>Certificado de Calibração - {tag}</title>
<style>
    body {{ font-family: Arial, sans-serif; margin: 40px; color: #222; }}
    .box {{ border: 2px solid #003366; padding: 25px; max-width: 750px; margin: auto; }}
    h1 {{ color: #003366; border-bottom: 2px solid #003366; padding-bottom: 10px; font-size: 20px; }}
    table {{ width: 100%; border-collapse: collapse; margin-top: 15px; }}
    th, td {{ border: 1px solid #ccc; padding: 10px; text-align: left; }}
    th {{ background-color: #f0f4f8; width: 35%; }}
    .status {{ font-size: 18px; font-weight: bold; color: #fff; background: {cor_status}; padding: 10px; text-align: center; margin-top: 20px; }}
    .footer {{ margin-top: 30px; font-size: 12px; color: #555; text-align: center; }}
</style>
</head>
<body>
<div class="box">
    <h1>SCHULZ S.A. — CERTIFICADO DE CALIBRAÇÃO METROLÓGICA Nº {id_med:04d}</h1>
    <table>
        <tr><th>TAG do Equipamento</th><td>{tag}</td></tr>
        <tr><th>Descrição</th><td>{desc}</td></tr>
        <tr><th>Fabricante</th><td>{fab}</td></tr>
        <tr><th>Valor Nominal</th><td>{nom:.4f}</td></tr>
        <tr><th>Valor Medido</th><td>{med:.4f}</td></tr>
        <tr><th>Erro Absoluto Calculado</th><td>{erro:.4f}</td></tr>
        <tr><th>Tolerância Máxima Permitida</th><td>± {tol:.4f}</td></tr>
        <tr><th>Técnico Responsável</th><td>{tec} (Matrícula: {mat})</td></tr>
        <tr><th>Data/Hora da Calibração</th><td>{data_cal}</td></tr>
    </table>
    <div class="status">RESULTADO FINAL: {status}</div>
    <div class="footer">Documento gerado automaticamente pelo Sistema MVP Metrologia Schulz S.A.</div>
</div>
</body>
</html>"""
        with open(caminho_completo, "w", encoding="utf-8") as f:
            f.write(html)
        arquivos_gerados.append(caminho_completo)

    return arquivos_gerados


def criar_planilha_exemplo():
    dados = [
        {
            "TAG": "MAN-001", "DESCRICAO": "Manometro Digital Linha A",
            "FABRICANTE": "Wika", "TOLERANCIA": 0.05,
            "VALOR_NOMINAL": 10.00, "VALOR_MEDIDO": 10.02,
            "TECNICO": "Carlos Silva", "MATRICULA": "SCH-101"
        },
        {
            "TAG": "PAQ-042", "DESCRICAO": "Paquimetro Digital 150mm",
            "FABRICANTE": "Mitutoyo", "TOLERANCIA": 0.02,
            "VALOR_NOMINAL": 25.00, "VALOR_MEDIDO": 25.09,
            "TECNICO": "Ana Souza", "MATRICULA": "SCH-204"
        },
        {
            "TAG": "TOR-019", "DESCRICAO": "Torquimetro de Estalo",
            "FABRICANTE": "Gedore", "TOLERANCIA": 0.50,
            "VALOR_NOMINAL": 50.00, "VALOR_MEDIDO": 50.30,
            "TECNICO": "Carlos Silva", "MATRICULA": "SCH-101"
        }
    ]
    caminho = "planilha_entrada_schulz_teste.xlsx"
    pd.DataFrame(dados).to_excel(caminho, index=False)
    return caminho


# ==============================================================================
# 4. INTERFACE GRÁFICA DO USUÁRIO (TKINTER)
# ==============================================================================
class SchulzMetrologiaApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Schulz S.A. - Sistema Automatizado de Calibração (MVP)")
        self.root.geometry("920x540")
        self.root.configure(bg="#f4f6f9")

        inicializar_banco()
        self._montar_interface()
        self.atualizar_tabela()

    def _montar_interface(self):
        header = tk.Frame(self.root, bg="#003366", height=60)
        header.pack(fill="x")
        tk.Label(
            header,
            text="SCHULZ S.A. | Emissão Automatizada de Certificados de Calibração",
            bg="#003366", fg="white", font=("Arial", 14, "bold")
        ).pack(pady=15)

        btn_frame = tk.Frame(self.root, bg="#f4f6f9", pady=12)
        btn_frame.pack(fill="x", padx=15)

        tk.Button(
            btn_frame, text="1. Importar Planilha (ETL)", bg="#0055a5", fg="white",
            font=("Arial", 10, "bold"), padx=12, pady=6, command=self.acao_importar
        ).pack(side="left", padx=5)

        tk.Button(
            btn_frame, text="2. Emitir Certificados (SQLite -> HTML)", bg="#1b7e3c", fg="white",
            font=("Arial", 10, "bold"), padx=12, pady=6, command=self.acao_emitir_certificados
        ).pack(side="left", padx=5)

        tk.Button(
            btn_frame, text="Gerar Planilha Modelo de Teste", bg="#6c757d", fg="white",
            font=("Arial", 10), padx=10, pady=6, command=self.acao_gerar_modelo
        ).pack(side="right", padx=5)

        # Tabela de resultados
        cols = ("ID", "TAG", "Equipamento", "Nominal", "Medido", "Erro", "Tolerância", "Status", "Técnico")
        self.tree = ttk.Treeview(self.root, columns=cols, show="headings", height=16)
        larguras = [45, 85, 190, 75, 75, 75, 80, 105, 150]
        for col, larg in zip(cols, larguras):
            self.tree.heading(col, text=col)
            self.tree.column(col, width=larg, anchor="center")

        self.tree.pack(fill="both", expand=True, padx=15, pady=5)

        self.lbl_status = tk.Label(
            self.root, text="Pronto. Banco SQLite conectado.",
            bg="#e9ecef", anchor="w", padx=10, font=("Arial", 9)
        )
        self.lbl_status.pack(fill="x", side="bottom")

    def atualizar_tabela(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        registros = consultar_medicoes_consolidadas()
        for r in registros:
            self.tree.insert("", "end", values=(
                r[0], r[1], r[2], f"{r[5]:.2f}", f"{r[6]:.2f}",
                f"{r[7]:.4f}", f"±{r[4]:.2f}", r[8], r[9]
            ))
        self.lbl_status.config(text=f"Total de ensaios registrados no SQLite: {len(registros)}")

    def acao_importar(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a planilha de medições da Schulz S.A.",
            filetypes=[("Planilhas", "*.xlsx *.xls *.csv")]
        )
        if not caminho:
            return
        try:
            qtd = processar_planilha_etl(caminho)
            self.atualizar_tabela()
            messagebox.showinfo(
                "ETL Concluído",
                f"{qtd} registro(s) saneado(s) e gravado(s) no banco SQLite com sucesso!"
            )
        except Exception as e:
            messagebox.showerror("Erro na Ingestão", str(e))

    def acao_emitir_certificados(self):
        try:
            arquivos = gerar_certificados_em_lote()
            messagebox.showinfo(
                "Certificados Emitidos",
                f"{len(arquivos)} certificado(s) gerado(s) com sucesso na pasta:\n{os.path.abspath(OUTPUT_DIR)}"
            )
        except Exception as e:
            messagebox.showerror("Erro na Emissão", str(e))

    def acao_gerar_modelo(self):
        caminho = criar_planilha_exemplo()
        messagebox.showinfo(
            "Planilha Criada",
            f"Arquivo '{caminho}' criado na pasta da aplicação.\nUse o botão '1. Importar Planilha (ETL)' para testá-lo."
        )


if __name__ == "__main__":
    root = tk.Tk()
    app = SchulzMetrologiaApp(root)
    root.mainloop()