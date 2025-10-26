import tkinter as tk
from tkinter import messagebox
from datetime import datetime
from openpyxl import Workbook, load_workbook
import os

# Função para validar a data
def validar_data(data_texto):
    try:
        datetime.strptime(data_texto, "%Y-%m-%d")
        return True
    except ValueError:
        return False

# Função para salvar os dados
def salvar_dados():
    data = entry_data.get()
    if not validar_data(data):
        messagebox.showerror("Erro", "Data inválida. Use o formato AAAA-MM-DD.")
        return

    try:
        venda = int(entry_venda.get())
        venda_cadastro = int(entry_venda_cadastro.get())
        cadastros = int(entry_cadastros.get())
        conversoes = int(entry_conversoes.get())
        conversao_cadastro = int(entry_conversao_cadastro.get())
        declaracoes = int(entry_declaracoes.get())
    except ValueError:
        messagebox.showerror("Erro", "Todos os campos devem conter números inteiros.")
        return

    pontos = (
        venda_cadastro * 4 +
        cadastros * 2 +
        conversoes * 2 +
        conversao_cadastro * 7 +
        declaracoes * 2
    )

    arquivo_excel = "vendas_diarias.xlsx"
    if os.path.exists(arquivo_excel):
        wb = load_workbook(arquivo_excel)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.append([
            "Data",
            "Cartões Vendidos",
            "Vendas com Cadastro",
            "Cadastros (sem venda)",
            "Conversões (sem cadastro)",
            "Conversões com Cadastro",
            "Declarações de Renda",
            "Pontuação Total"
        ])

    ws.append([
        data,
        venda,
        venda_cadastro,
        cadastros,
        conversoes,
        conversao_cadastro,
        declaracoes,
        pontos
    ])

    wb.save(arquivo_excel)
    messagebox.showinfo("Sucesso", f"Registro salvo com {pontos} pontos!")
    limpar_campos()

# Função para limpar os campos
def limpar_campos():
    entry_data.delete(0, tk.END)
    entry_venda.delete(0, tk.END)
    entry_venda_cadastro.delete(0, tk.END)
    entry_cadastros.delete(0, tk.END)
    entry_conversoes.delete(0, tk.END)
    entry_conversao_cadastro.delete(0, tk.END)
    entry_declaracoes.delete(0, tk.END)

# Interface gráfica
janela = tk.Tk()
janela.title("Controle de Vendas Diárias")

# Campos de entrada
labels = [
    ("Data (AAAA-MM-DD):", 0),
    ("Cartões vendidos:", 1),
    ("Vendas com cadastro:", 2),
    ("Cadastros (sem venda):", 3),
    ("Conversões (sem cadastro):", 4),
    ("Conversões com cadastro:", 5),
    ("Declarações de renda:", 6)
]

entries = []
for texto, linha in labels:
    tk.Label(janela, text=texto).grid(row=linha, column=0, sticky="e")
    entrada = tk.Entry(janela)
    entrada.grid(row=linha, column=1)
    entries.append(entrada)

entry_data, entry_venda, entry_venda_cadastro, entry_cadastros, entry_conversoes, entry_conversao_cadastro, entry_declaracoes = entries

# Botão de salvar
tk.Button(janela, text="Salvar Registro", command=salvar_dados).grid(row=7, column=0, columnspan=2, pady=10)

janela.mainloop()
