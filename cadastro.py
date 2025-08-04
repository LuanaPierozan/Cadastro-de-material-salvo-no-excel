import tkinter as tk
from tkinter import ttk
import datetime as dt
from openpyxl import Workbook, load_workbook
import os

lista_tipos = ["Galão", "Caixa", "Saco", "Unidade"]
lista_codigos = []

janela = tk.Tk()

def salvar_excel():
    try:
        if os.path.exists("dados.xlsx"):
            wb = load_workbook("dados.xlsx")
            ws = wb.active
        else:
            wb = Workbook()
            ws = wb.active
            ws.append(["Código", "Descrição", "Tipo", "Quantidade", "Data de Criação"])

        if lista_codigos:
            ws.append(lista_codigos[-1])

        wb.save("dados.xlsx")
    except Exception as e:
        print(f"Erro ao salvar no Excel: {e}")


def obter_proximo_codigo():
    try:
        if os.path.exists("dados.xlsx"):
            wb = load_workbook("dados.xlsx")
            ws = wb.active
            ultima_linha = ws.max_row

            if ultima_linha > 1:
                ultimo_codigo = ws.cell(row=ultima_linha, column=1).value
                if ultimo_codigo and ultimo_codigo.startswith("COD-"):
                    numero = int(ultimo_codigo.split("-")[1])
                    return f"COD-{numero + 1}"

        return "COD-1"

    except Exception as e:
        print(f"Erro ao ler último código: {e}")
        return "COD-1"
def inserir_codigo():
    descricao = entry_descricao.get()
    tipo = combobox_selecionar_tipo.get()
    quant = entry_quant.get()
    data_criacao = dt.datetime.now().strftime("%d/%m/%Y %H:%M")

    codigo_str = obter_proximo_codigo()

    lista_codigos.append((codigo_str, descricao, tipo, quant, data_criacao))
    salvar_excel()

    entry_descricao.delete(0, tk.END)
    entry_quant.delete(0, tk.END)


janela.title('Ferramenta de cadastro de materiais')

label_descricao = tk.Label(text="Descrição do material")
label_descricao.grid(row=0, column=0, padx=10, pady=10, sticky='nswe', columnspan=4)

entry_descricao = tk.Entry()
entry_descricao.grid(row=1, column=0, padx=10, pady=10, sticky='nswe', columnspan=4)

label_tipo_unidade = tk.Label(text="Tipo da Unidade do Material")
label_tipo_unidade.grid(row=2, column=0, padx=10, pady=10, sticky='nswe', columnspan=2)

combobox_selecionar_tipo = ttk.Combobox(values=lista_tipos)
combobox_selecionar_tipo.grid(row=2, column=2, padx=10, pady=10, sticky='nswe', columnspan=2)

label_quant = tk.Label(text="Quantidade na unidade de material")
label_quant.grid(row=3, column=0, padx=10, pady=10, sticky='nswe', columnspan=2)

entry_quant = tk.Entry()
entry_quant.grid(row=3, column=2, padx=10, pady=10, sticky='nswe', columnspan=2)

botao_criar_codigo = tk.Button(text="Criar código", command=inserir_codigo)
botao_criar_codigo.grid(row=4, column=0, padx=10, pady=10, sticky='nswe', columnspan=4)

janela.mainloop()

print(lista_codigos)