import tkinter as tk
from tkinter import ttk
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from datetime import date, datetime
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg


# --- Carregando ou criando planilha ---
try:
    wb = load_workbook("valores_diarios.xlsx")
except FileNotFoundError:
    wb = Workbook()

sheet = wb.active

# Criar cabeçalho se a planilha está vazia
if sheet.max_row == 1 and sheet.cell(row=1, column=1).value is None:
    sheet.cell(row=1, column=1, value="Data")
    sheet.cell(row=1, column=2, value="Valor diário")


# Carrega valores existentes
valores = [cell.value for cell in sheet["B"][1:]]
valores = [v for v in valores if isinstance(v, (int, float))]  # remove None


# --- Função salvar ---
def salvar_valor():
    try:
        valor_dia = float(entry_valor.get())
    except:
        label_status.config(text="Digite um valor numérico!", foreground="red")
        return

    valores.append(valor_dia)
    total_valores = sum(valores)

    entry_valor.delete(0, tk.END)
    label_status.config(text="Valor salvo com sucesso!", foreground="green")
    label_total.config(text=f"Total economizado: R${total_valores:.2f}")

    linha = len(valores) + 1
    sheet.cell(row=linha, column=1, value=date.today().strftime("%d-%m-%Y"))
    sheet.cell(row=linha, column=2, value=valor_dia)

    wb.save("valores_diarios.xlsx")  # Salvar imediatamente


# --- Função para exibir gráfico ---
def mostrar_grafico():
    datas = []
    valores_grafico = []

    for row in sheet.iter_rows(min_row=2, values_only=True):
        data_str, valor = row
        if isinstance(valor, (int, float)):
            datas.append(datetime.strptime(data_str, "%d-%m-%Y"))
            valores_grafico.append(valor)

    if not valores_grafico:
        label_status.config(text="Nenhum dado para exibir no gráfico!", foreground="red")
        return

    # Criar janela do gráfico
    janela_grafico = tk.Toplevel(janela)
    janela_grafico.title("Gráfico de Economia")
    janela_grafico.geometry("720x480")

    fig, ax = plt.subplots()
    ax.plot(datas, valores_grafico)
    ax.set_title("Evolução da Economia")
    ax.set_xlabel("Data")
    ax.set_ylabel("Valor Diário")
    fig.autofmt_xdate()

    canvas = FigureCanvasTkAgg(fig, master=janela_grafico)
    canvas.draw()
    canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)


# --- Janela ---
janela = tk.Tk()
janela.title("App de poupança pessoal")
janela.geometry("700x500")
janela.configure(bg="#252525")

style = ttk.Style()
style.theme_use("clam")
style.configure("TLabel", background="#252525", foreground="#FFFFFF", font=("Arial", 12))
style.configure("TEntry", fieldbackground="#FFFFFF", font=("Arial", 12))
style.configure("TButton", background="#4CAF50", foreground="#FFFFFF", font=("Arial", 12))

label_instrucao = ttk.Label(janela, text="Gestão de gastos pessoais!")
label_status = ttk.Label(janela, text="Insira o valor diário")
label_total = ttk.Label(janela, text=f"Total economizado: R${sum(valores):.2f}", font=("Arial", 14, "bold"))
entry_valor = ttk.Entry(janela)
button_salvar = ttk.Button(janela, text="Salvar", command=salvar_valor)
button_grafico = ttk.Button(janela, text="Mostrar Gráfico", command=mostrar_grafico)

label_instrucao.pack(pady=10)
entry_valor.pack(pady=5)
button_salvar.pack(pady=10)
button_grafico.pack(pady=5)
label_status.pack()
label_total.pack(pady=10)

janela.mainloop()
