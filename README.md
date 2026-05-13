# ROBO_RM2_V3
VERSÃO DO CODIGO COM TRES TIPOS DE TRATAMENTOS: PROCESSO 1: PREPARAR BASE TELEFONICA,PROCESSO 2:ATUALIZAR CARGA, PROCESSO 3:Tratador Universal de Base.
import pandas as pd
import customtkinter as ctk
from tkinter import filedialog, messagebox
from tkinterdnd2 import DND_FILES, TkinterDnD
from openpyxl import load_workbook
import re

arquivo_entrada = ""
arquivo_saida = ""

base_tratada = ""
base_mae = ""

arquivo_processo3 = ""
saida_processo3 = ""
campos_processo3 = []


def limpar_cpf(valor):
    if pd.isna(valor):
        return ""

    texto = str(valor).strip()

    if texto.endswith(".0"):
        texto = texto[:-2]

    texto = re.sub(r"\D", "", texto)

    return texto.zfill(11) if texto else ""


# ================= PROCESSO 1 =================

def selecionar_arquivo():
    global arquivo_entrada
    arquivo_entrada = filedialog.askopenfilename(
        filetypes=[("Excel files", "*.xlsx")]
    )
    if arquivo_entrada:
        label_arquivo.configure(text=f"Arquivo selecionado:\n{arquivo_entrada}")


def arrastar_arquivo(event):
    global arquivo_entrada

    caminho = event.data

    if caminho.startswith("{") and caminho.endswith("}"):
        caminho = caminho[1:-1]

    arquivo_entrada = caminho
    label_arquivo.configure(text=f"Arquivo arrastado:\n{arquivo_entrada}")


def salvar_arquivo():
    global arquivo_saida
    arquivo_saida = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx")]
    )
    if arquivo_saida:
        label_saida.configure(text=f"Salvar em:\n{arquivo_saida}")


def limpar_processo_1():
    global arquivo_entrada, arquivo_saida

    arquivo_entrada = ""
    arquivo_saida = ""

    label_arquivo.configure(
        text="Arraste a planilha aqui ou clique em Selecionar Base"
    )
    label_saida.configure(
        text="Nenhum local de saída escolhido"
    )


def tratar_telefones(lista):
    vistos = []

    for tel in lista:
        tel = str(tel).strip()

        if tel and tel.lower() != "nan" and tel not in vistos:
            vistos.append(tel)

    vistos = vistos[:15]

    return "NOVA BASE DE DADOS: " + "/".join(vistos)


def processar():
    if not arquivo_entrada:
        messagebox.showerror("Erro", "Selecione ou arraste a base primeiro!")
        return

    if not arquivo_saida:
        messagebox.showerror("Erro", "Escolha onde salvar o arquivo!")
        return

    try:
        df = pd.read_excel(arquivo_entrada)

        df = df.rename(columns={
            "DDDTELEFONE": "TELEFONE",
            "CPF": "CPF",
            "NOME": "NOME"
        })

        colunas_obrigatorias = ["CPF", "NOME", "TELEFONE"]

        for coluna in colunas_obrigatorias:
            if coluna not in df.columns:
                messagebox.showerror(
                    "Erro",
                    f"A coluna obrigatória não foi encontrada: {coluna}"
                )
                return

        agrupado = (
            df.groupby(["CPF", "NOME"])["TELEFONE"]
            .apply(tratar_telefones)
            .reset_index()
        )

        agrupado.to_excel(arquivo_saida, index=False)

        messagebox.showinfo("Sucesso", "Planilha tratada com sucesso!")

    except Exception as erro:
        messagebox.showerror("Erro", f"Ocorreu um erro:\n{erro}")


# ================= PROCESSO 2 =================

def selecionar_base_tratada():
    global base_tratada
    base_tratada = filedialog.askopenfilename(
        filetypes=[("Excel files", "*.xlsx")]
    )
    if base_tratada:
        label_base_tratada.configure(text=f"Base Tratada:\n{base_tratada}")


def selecionar_base_mae():
    global base_mae
    base_mae = filedialog.askopenfilename(
        filetypes=[("Excel files", "*.xlsx")]
    )
    if base_mae:
        label_base_mae.configure(text=f"Base Mãe:\n{base_mae}")


def limpar_processo_2():
    global base_tratada, base_mae

    base_tratada = ""
    base_mae = ""

    label_base_tratada.configure(
        text="Nenhuma Base Tratada selecionada"
    )
    label_base_mae.configure(
        text="Nenhuma Base Mãe selecionada"
    )
    progresso.set(0)
    label_status.configure(
        text="Aguardando execução..."
    )


def atualizar_carga():
    if not base_tratada:
        messagebox.showerror("Erro", "Selecione a Base Tratada!")
        return

    if not base_mae:
        messagebox.showerror("Erro", "Selecione a Base Mãe!")
        return

    try:
        progresso.set(0)
        label_status.configure(text="Lendo Base Tratada...")
        app.update_idletasks()

        df_tratada = pd.read_excel(base_tratada)

        if "CPF" not in df_tratada.columns:
            messagebox.showerror("Erro", "A Base Tratada não possui a coluna CPF.")
            return

        if "TELEFONE" not in df_tratada.columns:
            messagebox.showerror("Erro", "A Base Tratada não possui a coluna TELEFONE.")
            return

        mapa_telefones = {}

        for _, linha in df_tratada.iterrows():
            cpf = limpar_cpf(linha["CPF"])
            telefone = str(linha["TELEFONE"]).strip()

            if cpf:
                mapa_telefones[cpf] = telefone

        label_status.configure(text="Abrindo Base Mãe...")
        progresso.set(0.15)
        app.update_idletasks()

        wb = load_workbook(base_mae)
        ws = wb.active

        total_linhas = ws.max_row - 1
        atualizados = 0
        nao_encontrados = 0

        coluna_cpf = "G"
        coluna_obs = "AU"

        for index, row in enumerate(range(2, ws.max_row + 1), start=1):
            cpf_mae = limpar_cpf(ws[f"{coluna_cpf}{row}"].value)

            if cpf_mae in mapa_telefones:
                ws[f"{coluna_obs}{row}"] = mapa_telefones[cpf_mae]
                atualizados += 1
            else:
                ws[f"{coluna_obs}{row}"] = "ND#"
                nao_encontrados += 1

            if total_linhas > 0:
                progresso.set(0.15 + (index / total_linhas) * 0.80)
                label_status.configure(
                    text=f"Atualizando Base Mãe... {index}/{total_linhas}"
                )
                app.update_idletasks()

        label_status.configure(text="Salvando Base Mãe...")
        progresso.set(0.98)
        app.update_idletasks()

        wb.save(base_mae)

        progresso.set(1)
        label_status.configure(text="Processo finalizado!")

        messagebox.showinfo(
            "Sucesso",
            f"Base Mãe atualizada com sucesso!\n\n"
            f"Linhas com telefone: {atualizados}\n"
            f"Linhas com ND#: {nao_encontrados}"
        )

    except PermissionError:
        messagebox.showerror(
            "Erro",
            "A Base Mãe está aberta no Excel.\n\nFeche o arquivo e tente novamente."
        )

    except Exception as erro:
        messagebox.showerror("Erro", f"Ocorreu um erro:\n{erro}")


# ================= PROCESSO 3 =================

def sugerir_nome_saida(coluna):
    nome = str(coluna).strip().upper()

    if any(p in nome for p in ["TEL", "CEL", "WHATS", "FONE"]):
        return "TELEFONES"

    if any(p in nome for p in ["EMAIL", "E-MAIL", "MAIL"]):
        return "EMAILS"

    if "CPF" in nome:
        return "CPF"

    if "CNPJ" in nome:
        return "CNPJ"

    if "NOME" in nome:
        return "NOME"

    if "ADV" in nome or "ADVOGADO" in nome:
        return "ADVOGADOS"

    return nome


def juntar_valores(valores):
    lista = []

    for valor in valores:
        if pd.isna(valor):
            continue

        texto = str(valor).strip()

        if not texto or texto.lower() == "nan" or texto == "None":
            continue

        if texto.endswith(".0"):
            texto = texto[:-2]

        if texto not in lista:
            lista.append(texto)

    return " / ".join(lista)


def selecionar_arquivo_processo3():
    global arquivo_processo3, campos_processo3

    arquivo_processo3 = filedialog.askopenfilename(
        filetypes=[("Excel files", "*.xlsx")]
    )

    if not arquivo_processo3:
        return

    label_arquivo_processo3.configure(
        text=f"Arquivo selecionado:\n{arquivo_processo3}"
    )

    try:
        df = pd.read_excel(arquivo_processo3, nrows=1)

        for widget in frame_colunas_processo3.winfo_children():
            widget.destroy()

        campos_processo3 = []

        cabecalho = ctk.CTkFrame(frame_colunas_processo3)
        cabecalho.pack(fill="x", padx=8, pady=5)

        ctk.CTkLabel(cabecalho, text="Usar", width=60).pack(side="left", padx=3)
        ctk.CTkLabel(cabecalho, text="Agrupar", width=80).pack(side="left", padx=3)
        ctk.CTkLabel(cabecalho, text="Coluna Original", width=220).pack(side="left", padx=3)
        ctk.CTkLabel(cabecalho, text="Nome Final", width=230).pack(side="left", padx=3)

        for coluna in df.columns:
            linha = ctk.CTkFrame(frame_colunas_processo3)
            linha.pack(fill="x", padx=8, pady=4)

            nome_sugerido = sugerir_nome_saida(coluna)

            usar_padrao = False
            chave_padrao = nome_sugerido in ["CPF", "CNPJ", "NOME"]

            var_usar = ctk.BooleanVar(value=usar_padrao)
            var_chave = ctk.BooleanVar(value=chave_padrao)

            check_usar = ctk.CTkCheckBox(
                linha,
                text="",
                variable=var_usar,
                width=60
            )
            check_usar.pack(side="left", padx=3)

            check_chave = ctk.CTkCheckBox(
                linha,
                text="",
                variable=var_chave,
                width=80
            )
            check_chave.pack(side="left", padx=3)

            label_coluna = ctk.CTkLabel(
                linha,
                text=str(coluna),
                width=220,
                anchor="w"
            )
            label_coluna.pack(side="left", padx=3)

            entrada_nome_saida = ctk.CTkEntry(
                linha,
                width=230
            )
            entrada_nome_saida.insert(0, nome_sugerido)
            entrada_nome_saida.pack(side="left", padx=3)

            campos_processo3.append({
                "coluna_original": coluna,
                "usar": var_usar,
                "chave": var_chave,
                "nome_saida": entrada_nome_saida
            })

    except Exception as erro:
        messagebox.showerror("Erro", f"Erro ao ler colunas:\n{erro}")


def salvar_arquivo_processo3():
    global saida_processo3

    saida_processo3 = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx")]
    )

    if saida_processo3:
        label_saida_processo3.configure(
            text=f"Salvar em:\n{saida_processo3}"
        )


def limpar_processo_3():
    global arquivo_processo3, saida_processo3, campos_processo3

    arquivo_processo3 = ""
    saida_processo3 = ""
    campos_processo3 = []

    label_arquivo_processo3.configure(
        text="Selecione uma planilha para o Tratador Universal"
    )

    label_saida_processo3.configure(
        text="Nenhum local de saída escolhido"
    )

    for widget in frame_colunas_processo3.winfo_children():
        widget.destroy()


def executar_processo3():
    if not arquivo_processo3:
        messagebox.showerror("Erro", "Selecione a planilha primeiro!")
        return

    if not saida_processo3:
        messagebox.showerror("Erro", "Escolha onde salvar o arquivo!")
        return

    try:
        df = pd.read_excel(arquivo_processo3, dtype=str)

        selecionados = []

        for campo in campos_processo3:
            usar = campo["usar"].get()
            chave = campo["chave"].get()
            nome_saida = campo["nome_saida"].get().strip().upper()

            if chave:
                usar = True

            if usar and nome_saida:
                selecionados.append({
                    "coluna_original": campo["coluna_original"],
                    "nome_saida": nome_saida,
                    "chave": chave
                })

        if not selecionados:
            messagebox.showerror(
                "Erro",
                "Marque pelo menos uma coluna em USAR ou AGRUPAR!"
            )
            return

        grupos = {}

        for item in selecionados:
            nome_saida = item["nome_saida"]
            coluna_original = item["coluna_original"]

            if nome_saida not in grupos:
                grupos[nome_saida] = []

            grupos[nome_saida].append(coluna_original)

        df_temp = pd.DataFrame(index=df.index)

        for nome_saida, colunas in grupos.items():
            df_temp[nome_saida] = df[colunas].apply(
                lambda linha: juntar_valores(linha.values),
                axis=1
            )

        chaves = []

        for item in selecionados:
            if item["chave"] and item["nome_saida"] not in chaves:
                chaves.append(item["nome_saida"])

        if chaves:
            agrupado = (
                df_temp.groupby(chaves, dropna=False, as_index=False)
                .agg(lambda x: juntar_valores(x))
            )
        else:
            agrupado = df_temp.copy()

        agrupado.to_excel(saida_processo3, index=False)

        messagebox.showinfo(
            "Sucesso",
            "Planilha tratada com sucesso pelo Tratador Universal!"
        )

    except Exception as erro:
        messagebox.showerror("Erro", f"Ocorreu um erro:\n{erro}")


# ================= INTERFACE =================

app = TkinterDnD.Tk()
app.geometry("950x820")
app.title("ROBO RM2 - Tratador de Base")

ctk.set_appearance_mode("dark")

frame = ctk.CTkFrame(app)
frame.pack(padx=20, pady=20, fill="both", expand=True)

titulo = ctk.CTkLabel(
    frame,
    text="ROBO RM2 - Tratador de Base",
    font=("Arial", 22, "bold")
)
titulo.pack(pady=15)

abas = ctk.CTkTabview(frame, width=880, height=700)
abas.pack(pady=10, fill="both", expand=True)

aba1 = abas.add("Preparar Base Telefônica")
aba2 = abas.add("Atualizar Carga")
aba3 = abas.add("Tratador Universal")


# ================= ABA PROCESSO 1 =================

label_arquivo = ctk.CTkLabel(
    aba1,
    text="Arraste a planilha aqui ou clique em Selecionar Base",
    width=550,
    height=80
)
label_arquivo.pack(pady=15)

label_arquivo.drop_target_register(DND_FILES)
label_arquivo.dnd_bind("<<Drop>>", lambda e: arrastar_arquivo(e))

botao_selecionar = ctk.CTkButton(
    aba1,
    text="Selecionar Base",
    command=selecionar_arquivo
)
botao_selecionar.pack(pady=10)

label_saida = ctk.CTkLabel(
    aba1,
    text="Nenhum local de saída escolhido",
    width=550,
    height=60
)
label_saida.pack(pady=10)

botao_salvar = ctk.CTkButton(
    aba1,
    text="Escolher Onde Salvar",
    command=salvar_arquivo
)
botao_salvar.pack(pady=10)

botao_executar = ctk.CTkButton(
    aba1,
    text="Executar Preparação",
    command=processar
)
botao_executar.pack(pady=12)

botao_limpar1 = ctk.CTkButton(
    aba1,
    text="Limpar Campos",
    command=limpar_processo_1
)
botao_limpar1.pack(pady=8)


# ================= ABA PROCESSO 2 =================

label_base_tratada = ctk.CTkLabel(
    aba2,
    text="Nenhuma Base Tratada selecionada",
    width=550,
    height=70
)
label_base_tratada.pack(pady=12)

botao_base_tratada = ctk.CTkButton(
    aba2,
    text="Selecionar Base Tratada",
    command=selecionar_base_tratada
)
botao_base_tratada.pack(pady=8)

label_base_mae = ctk.CTkLabel(
    aba2,
    text="Nenhuma Base Mãe selecionada",
    width=550,
    height=70
)
label_base_mae.pack(pady=12)

botao_base_mae = ctk.CTkButton(
    aba2,
    text="Selecionar Base Mãe",
    command=selecionar_base_mae
)
botao_base_mae.pack(pady=8)

progresso = ctk.CTkProgressBar(aba2, width=500)
progresso.pack(pady=20)
progresso.set(0)

label_status = ctk.CTkLabel(
    aba2,
    text="Aguardando execução..."
)
label_status.pack(pady=5)

botao_atualizar = ctk.CTkButton(
    aba2,
    text="Executar Atualização",
    command=atualizar_carga
)
botao_atualizar.pack(pady=12)

botao_limpar2 = ctk.CTkButton(
    aba2,
    text="Limpar Campos",
    command=limpar_processo_2
)
botao_limpar2.pack(pady=8)


# ================= ABA PROCESSO 3 =================

label_arquivo_processo3 = ctk.CTkLabel(
    aba3,
    text="Selecione uma planilha para o Tratador Universal",
    width=800,
    height=45
)
label_arquivo_processo3.pack(pady=6)

botao_arquivo_processo3 = ctk.CTkButton(
    aba3,
    text="Selecionar Planilha",
    command=selecionar_arquivo_processo3
)
botao_arquivo_processo3.pack(pady=5)

label_instrucao_processo3 = ctk.CTkLabel(
    aba3,
    text="Marque USAR para trazer a coluna. Marque AGRUPAR para juntar linhas repetidas pela mesma chave.",
    width=800,
    height=30
)
label_instrucao_processo3.pack(pady=3)

frame_colunas_processo3 = ctk.CTkScrollableFrame(
    aba3,
    width=820,
    height=360
)
frame_colunas_processo3.pack(pady=8)

label_saida_processo3 = ctk.CTkLabel(
    aba3,
    text="Nenhum local de saída escolhido",
    width=800,
    height=45
)
label_saida_processo3.pack(pady=5)

botao_saida_processo3 = ctk.CTkButton(
    aba3,
    text="Escolher Onde Salvar",
    command=salvar_arquivo_processo3
)
botao_saida_processo3.pack(pady=5)

botao_executar_processo3 = ctk.CTkButton(
    aba3,
    text="Executar Tratador Universal",
    command=executar_processo3
)
botao_executar_processo3.pack(pady=7)

botao_limpar3 = ctk.CTkButton(
    aba3,
    text="Limpar Campos",
    command=limpar_processo_3
)
botao_limpar3.pack(pady=5)


app.mainloop()
