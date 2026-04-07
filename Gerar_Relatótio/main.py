import pandas as pd
import os
from tkinter import filedialog, messagebox, StringVar
from customtkinter import CTk, CTkFrame, CTkButton, CTkLabel
from datetime import datetime


# =========================
# PROCESSAMENTO DE DADOS
# =========================
def processar_pasta(pasta):
    arquivos = os.listdir(pasta)

    df_clientes = None
    vendas = []

    for arquivo in arquivos:
        caminho = os.path.join(pasta, arquivo)

        try:
            if arquivo.lower().endswith(".csv"):
                df = pd.read_csv(caminho)
            elif arquivo.lower().endswith(".xlsx"):
                df = pd.read_excel(caminho)
            else:
                continue

        except Exception as e:
            print(f"Erro ao ler {arquivo}: {e}")
            continue

        # padroniza colunas
        df.columns = df.columns.str.strip().str.lower()

        print(f"Arquivo: {arquivo} | Colunas: {list(df.columns)}")

        # 🔥 identifica tabela de clientes
        if "id_cliente" in df.columns:
            df = df.rename(columns={"id_cliente": "id"})
            df_clientes = df

        else:
            # 🔥 trata vendas
            df = df.rename(columns={
                "qtd": "quantidade"
            })
            vendas.append(df)

    if df_clientes is None:
        messagebox.showerror("Erro", "Planilha de clientes não encontrada.")
        return None

    if not vendas:
        messagebox.showerror("Erro", "Nenhuma planilha de vendas encontrada.")
        return None

    # junta vendas
    df_vendas = pd.concat(vendas, ignore_index=True)

    # 🔥 garante que coluna quantidade existe
    if "quantidade" not in df_vendas.columns:
        df_vendas["quantidade"] = 0

    # 🔥 merge correto (ESSENCIAL)
    df_final = pd.merge(df_vendas, df_clientes, on="id", how="left")

    # 🔥 organiza colunas (só as que existem)
    colunas = ["id", "nome", "cidade", "produto", "quantidade", "preco", "data"]
    colunas_existentes = [c for c in colunas if c in df_final.columns]

    df_final = df_final[colunas_existentes]

    return df_final


# =========================
# EXPORTAÇÃO
# =========================
def salvar_relatorio(df, pasta_saida, tipo):
    data = datetime.now().strftime("%Y%m%d_%H%M%S")

    try:
        if tipo == "excel":
            caminho = os.path.join(pasta_saida, f"relatorio_{data}.xlsx")

            with pd.ExcelWriter(caminho, engine="xlsxwriter") as writer:
                df.to_excel(writer, index=False, sheet_name="Relatorio")

                worksheet = writer.sheets["Relatorio"]
                (linhas, colunas) = df.shape

                worksheet.add_table(0, 0, linhas, colunas - 1, {
                    "columns": [{"header": col} for col in df.columns]
                })

        else:
            caminho = os.path.join(pasta_saida, f"relatorio_{data}.csv")
            df.to_csv(caminho, index=False)

        messagebox.showinfo("Sucesso", f"Arquivo salvo em:\n{caminho}")

    except Exception as e:
        messagebox.showerror("Erro", str(e))


# =========================
# INTERFACE
# =========================
def app():
    app = CTk()
    app.title("Sistema de Relatórios")
    app.geometry("500x350")

    status = StringVar(value="Aguardando ação...")

    def limpar():
        for widget in app.winfo_children():
            widget.destroy()

    def tela_inicial():
        limpar()

        frame = CTkFrame(app)
        frame.pack(expand=True, fill="both", padx=20, pady=20)

        CTkButton(frame, text="Selecionar Pasta com Planilhas",
                  command=selecionar_pasta).pack(pady=10)

        CTkLabel(frame, textvariable=status).pack(pady=10)

    def selecionar_pasta():
        pasta = filedialog.askdirectory()

        if not pasta:
            return

        status.set("Processando arquivos...")

        df = processar_pasta(pasta)

        if df is None:
            status.set("Erro no processamento.")
            return

        status.set("Processamento concluído!")

        tela_exportacao(df)

    def tela_exportacao(df):
        limpar()

        frame = CTkFrame(app)
        frame.pack(expand=True, fill="both", padx=20, pady=20)

        CTkButton(frame, text="Salvar como Excel",
                  command=lambda: exportar(df, "excel")).pack(pady=10)

        CTkButton(frame, text="Salvar como CSV",
                  command=lambda: exportar(df, "csv")).pack(pady=10)

        CTkButton(frame, text="Voltar",
                  command=tela_inicial).pack(pady=10)

    def exportar(df, tipo):
        pasta_saida = filedialog.askdirectory()

        if not pasta_saida:
            return

        salvar_relatorio(df, pasta_saida, tipo)

    tela_inicial()
    app.mainloop()


# =========================
# MAIN
# =========================
if __name__ == "__main__":
    app()