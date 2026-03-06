import pandas as pd
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from tkinter import filedialog, messagebox
import tkinter as tk
from tkinter import simpledialog   # NOVO
import os

ARQUIVO_ATUAL = None
editando = None


# ==============================
# CRIAR PLANILHA (NOVO)
# ==============================

def criar_planilha():

    global ARQUIVO_ATUAL

    colunas = simpledialog.askstring(
        "Criar Planilha",
        "Digite os nomes das colunas separados por vírgula\nEx: Nome,Idade,Cidade"
    )

    if not colunas:
        return

    colunas = [c.strip() for c in colunas.split(",")]

    tabela.delete(*tabela.get_children())
    tabela["columns"] = colunas
    tabela["show"] = "headings"

    for col in colunas:
        tabela.heading(col, text=col)
        tabela.column(col, width=150, anchor="center")

    ARQUIVO_ATUAL = None

    status_label.config(text="Nova planilha criada (ainda não salva)")


# ==============================
# DETECTAR CABEÇALHO
# ==============================

def detectar_cabecalho(caminho):
    df_temp = pd.read_excel(caminho, header=None)

    for i in range(min(5, len(df_temp))):
        if df_temp.iloc[i].notna().sum() >= 2:
            return i

    return 0


# ==============================
# CARREGAR PLANILHA
# ==============================

def carregar_planilha():
    global ARQUIVO_ATUAL

    caminho = filedialog.askopenfilename(
        title="Selecione uma planilha",
        filetypes=[("Arquivos Excel", "*.xlsx")]
    )

    if not caminho:
        return

    ARQUIVO_ATUAL = caminho

    linha_header = detectar_cabecalho(caminho)

    df = pd.read_excel(caminho, header=linha_header)

    df = df.dropna(axis=1, how='all')
    df = df.loc[:, ~df.columns.astype(str).str.contains('^Unnamed')]

    tabela.delete(*tabela.get_children())
    tabela["columns"] = list(df.columns)
    tabela["show"] = "headings"

    for col in df.columns:
        tabela.heading(col, text=col)
        tabela.column(col, width=150, anchor="center")

    for _, row in df.iterrows():
        tabela.insert("", "end", values=list(row))

    status_label.config(text=f"Planilha carregada: {os.path.basename(caminho)}")


# ==============================
# SALVAR
# ==============================

def salvar_alteracoes():

    if not ARQUIVO_ATUAL:
        messagebox.showwarning("Erro", "Nenhuma planilha carregada")
        return

    dados = []
    colunas = list(tabela["columns"])

    for item in tabela.get_children():
        dados.append(tabela.item(item)["values"])

    df = pd.DataFrame(dados, columns=colunas)

    df.to_excel(ARQUIVO_ATUAL, index=False)

    messagebox.showinfo("Sucesso", "Planilha salva com sucesso!")


# ==============================
# ADICIONAR LINHA
# ==============================

def adicionar_linha():

    if not tabela["columns"]:
        messagebox.showwarning("Erro", "Carregue uma planilha primeiro")
        return

    novo_item = tabela.insert("", "end", values=[""] * len(tabela["columns"]))

    tabela.selection_set(novo_item)
    tabela.focus(novo_item)

    app.after(80, lambda: iniciar_edicao(novo_item, 0))


# ==============================
# EXCLUIR LINHA
# ==============================

def excluir_linha():

    selecionados = tabela.selection()

    if not selecionados:
        messagebox.showwarning("Erro", "Selecione uma linha")
        return

    for item in selecionados:
        tabela.delete(item)


# ==============================
# EDIÇÃO
# ==============================

def iniciar_edicao(item, coluna_index):

    global editando

    colunas = list(tabela["columns"])

    if coluna_index >= len(colunas):
        return

    coluna_nome = colunas[coluna_index]

    app.update_idletasks()

    bbox = tabela.bbox(item, f"#{coluna_index+1}")

    if not bbox:
        return

    x, y, largura, altura = bbox

    entry = tk.Entry(tabela)
    entry.place(x=x, y=y, width=largura, height=altura)

    valor = tabela.set(item, coluna_nome)

    entry.insert(0, valor)
    entry.focus()
    entry.select_range(0, tk.END)

    editando = (item, coluna_index, entry)

    def salvar():

        if entry.winfo_exists():
            tabela.set(item, coluna_nome, entry.get())
            entry.destroy()

    def mover(event):

        tecla = event.keysym

        salvar()

        mover_para_proxima(tecla)

    entry.bind("<Return>", mover)
    entry.bind("<Down>", mover)
    entry.bind("<Up>", mover)
    entry.bind("<Tab>", mover)
    entry.bind("<Right>", mover)
    entry.bind("<Left>", mover)

    entry.bind("<FocusOut>", lambda e: salvar())


# ==============================
# MOVIMENTO ENTRE CÉLULAS
# ==============================

def mover_para_proxima(tecla):

    selecionado = tabela.selection()

    if not selecionado:
        return

    item = selecionado[0]

    itens = list(tabela.get_children())
    colunas = list(tabela["columns"])

    linha_index = itens.index(item)
    coluna_index = editando[1] if editando else 0

    if tecla in ("Return", "Down"):
        linha_index += 1

    elif tecla == "Up":
        linha_index -= 1

    elif tecla in ("Tab", "Right"):
        coluna_index += 1

    elif tecla == "Left":
        coluna_index -= 1

    if linha_index >= len(itens):

        novo_item = tabela.insert("", "end", values=[""] * len(colunas))

        linha_index = len(tabela.get_children()) - 1

    else:

        novo_item = tabela.get_children()[max(0, linha_index)]

    coluna_index = max(0, min(coluna_index, len(colunas) - 1))

    tabela.selection_set(novo_item)
    tabela.focus(novo_item)

    app.after(60, lambda: iniciar_edicao(novo_item, coluna_index))


# ==============================
# CLIQUE
# ==============================

def clique_simples(event):

    item = tabela.identify_row(event.y)
    coluna = tabela.identify_column(event.x)

    if not item or not coluna:
        return

    coluna_index = int(coluna.replace("#", "")) - 1

    tabela.selection_set(item)
    tabela.focus(item)

    iniciar_edicao(item, coluna_index)


# ==============================
# INTERFACE
# ==============================

app = ttk.Window(themename="flatly")
app.title("Editor Excel Alpha")
app.geometry("1920x1080")

titulo = ttk.Label(
    app,
    text="Editor de Planilhas-Excel",
    font=("Segoe UI", 22, "bold")
)

titulo.pack(pady=20)

top_frame = ttk.Frame(app)
top_frame.pack(pady=10)

ttk.Button(
    top_frame,
    text="📂 Carregar Excel",
    bootstyle="primary",
    command=carregar_planilha
).grid(row=0, column=0, padx=10)

# BOTÃO NOVO
ttk.Button(
    top_frame,
    text="🆕 Criar Planilha",
    bootstyle="info",
    command=criar_planilha
).grid(row=0, column=1, padx=10)

ttk.Button(
    top_frame,
    text="➕ Adicionar Linha",
    bootstyle="success",
    command=adicionar_linha
).grid(row=0, column=2, padx=10)

ttk.Button(
    top_frame,
    text="➖ Excluir Linha",
    bootstyle="danger",
    command=excluir_linha
).grid(row=0, column=3, padx=10)

ttk.Button(
    top_frame,
    text="💾 Salvar Alterações",
    bootstyle="warning",
    command=salvar_alteracoes
).grid(row=0, column=4, padx=10)

status_label = ttk.Label(
    app,
    text="Nenhuma planilha carregada",
    bootstyle="info"
)

status_label.pack(pady=5)

frame_tabela = ttk.Frame(app)
frame_tabela.pack(fill=BOTH, expand=YES, padx=20, pady=20)

scroll_y = ttk.Scrollbar(frame_tabela, orient="vertical")
scroll_x = ttk.Scrollbar(frame_tabela, orient="horizontal")

tabela = ttk.Treeview(
    frame_tabela,
    yscrollcommand=scroll_y.set,
    xscrollcommand=scroll_x.set
)

scroll_y.config(command=tabela.yview)
scroll_x.config(command=tabela.xview)

scroll_y.pack(side="right", fill="y")
scroll_x.pack(side="bottom", fill="x")

tabela.pack(fill=BOTH, expand=YES)

tabela.bind("<Button-1>", clique_simples)

app.mainloop()