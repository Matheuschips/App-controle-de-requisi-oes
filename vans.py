import tkinter as tk
from tkinter import ttk, messagebox
from datetime import date
from zoneinfo import ZoneInfo


# ============================
# Função para atualizar áreas
# ============================
def atualizar_areas(event=None):
    setor = setor_entrada.get()

    if setor == "Branding":
        area_entrada.config(values=["ShareBranding", "PR", "Midia","Eventos","SportMarketing"])
        area_entrada.set("")
    elif setor == "Trademarketing":
        area_entrada.config(values=["ShareTrade", "DTC", "DTC","VM"])
        area_entrada.set("")
    else:
        area_entrada.config(values=[])
        area_entrada.set("")


# ============================
# Função para SALVAR
# ============================
def salvar_controle():
    import os
    from openpyxl import Workbook
    import openpyxl

    # -------------------------
    # Coleta dos valores (CORRIGIDO)
    # -------------------------
    campos = {
        "Setor": setor_entrada.get(),
        "Área": area_entrada.get(),
        "Fornecedor": fornecedor_entrada.get(),
        "Código do Fornecedor": codigo_fornecedor_entrada.get(),
        "Data do Preenchimento": data_preenchimento_entrada.get(),
        "Requisição SAP": req_sap_entrada.get(),
        "Valor do Serviço": valor_servico_entrada.get(),
        "Pedido de Compra": pedido_compra_entrada.get(),
        "Número da NF": numero_nf_entrada.get(),
        "Data da Emissão da NF": data_nf_entrada.get(),
        "Requisitante": requisitante_entrada.get(),
        "Descrição do Serviço": descricao_servico_entrada.get("1.0", tk.END).strip(),  # << CORREÇÃO
        "Fundo de Propaganda": fundo_propaganda_var.get()
        
    }

    # -------------------------
    # Validação
    # -------------------------
    for nome, valor in campos.items():
        if not valor or not valor.strip():
            messagebox.showerror("Erro", f"O campo '{nome}' deve ser preenchido.")
            return

    # -------------------------
    # Salvar TXT
    # -------------------------
    try:
        caminho_txt = os.path.join(os.getcwd(), "saida_dados.txt")

        with open(caminho_txt, "a", encoding="utf-8") as f:
            for nome, valor in campos.items():
                f.write(f"{nome}: {valor}\n")
            f.write("\n")

    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao salvar TXT:\n{e}")
        return

    # -------------------------
    # Salvar Excel
    # -------------------------
    try:
        caminho_excel = os.path.join(os.getcwd(), "saida_dados.xlsx")

        if os.path.exists(caminho_excel):
            wb = openpyxl.load_workbook(caminho_excel)
            ws = wb.active
        else:
            wb = Workbook()
            ws = wb.active
            ws.append(list(campos.keys()))

        ws.append(list(campos.values()))
        wb.save(caminho_excel)

    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao salvar Excel:\n{e}")
        return

    # -------------------------
    # Sucesso
    # -------------------------
    messagebox.showinfo("Sucesso", "Dados salvos com sucesso!")

    # -------------------------
    # Limpar campos (CORRIGIDO)
    # -------------------------
    setor_entrada.set("")
    area_entrada.set("")

    fornecedor_entrada.delete(0, tk.END)
    codigo_fornecedor_entrada.delete(0, tk.END)
    req_sap_entrada.delete(0, tk.END)
    valor_servico_entrada.delete(0, tk.END)
    pedido_compra_entrada.delete(0, tk.END)
    numero_nf_entrada.delete(0, tk.END)
    data_nf_entrada.delete(0, tk.END)
    requisitante_entrada.delete(0, tk.END)
    descricao_servico_entrada.delete("1.0", tk.END)  # << CORREÇÃO


# ============================
# Função para abrir janela consulta
# ============================
def abrir_consulta():
    nova_janela = tk.Toplevel()
    nova_janela.title("Consulta")
    nova_janela.geometry("600x400")
    tk.Label(nova_janela, text="Tela de consulta (em construção)", font=("Arial", 14)).pack(pady=40)


# ============================
# Início da janela principal
# ============================
janela = tk.Tk()
janela.title("Controle de Requisicoes")
janela.geometry("1050x400")
janela.configure(bg="black")

# Frame principal
frame_form = tk.Frame(janela, bg="white")
frame_form.grid(row=0, column=0, padx=20, pady=20)

# ============================
# LOGO
# ============================
try:
    from PIL import Image, ImageTk

    img = Image.open("vanslogo.png")
    img.thumbnail((100, 100), Image.LANCZOS)

    img_tk = ImageTk.PhotoImage(img)
    logo_label = tk.Label(frame_form, image=img_tk, bg="white")
    logo_label.image = img_tk
    logo_label.grid(row=15, column=4, columnspan=2, pady=10)

except Exception as e:
    print("Erro ao carregar logo:", e)
    tk.Label(frame_form, text="(Logo não encontrado)", bg="white", fg="red").grid(row=0, column=0, columnspan=2)

# ============================
# SETOR
# ============================
tk.Label(frame_form, text="Setor", bg="white", fg="black", font=("Arial", 13)).grid(row=1, column=0, pady=10,padx=10, sticky="w")
setor_entrada = ttk.Combobox(frame_form, values=["Branding", "Trademarketing"], state="readonly", width=28)
setor_entrada.grid(row=1, column=1, pady=10)
setor_entrada.bind("<<ComboboxSelected>>", atualizar_areas)

# ============================
# ÁREA
# ============================
tk.Label(frame_form, text="Área", bg="white", fg="black", font=("Arial", 13)).grid(row=1, column=2, pady=10)
area_entrada = ttk.Combobox(frame_form, values=[], state="readonly", width=28)
area_entrada.grid(row=1, column=3, pady=10, padx=10)

# ============================
# LABEL FUNCTIONS
# ============================
def add_name_esq(label, row):
    tk.Label(frame_form, text=label, bg="white", fg="black", font=("Arial", 13)).grid(row=row, column=0, pady=10, padx=10, sticky="w")

def add_name_dir(label, row):
    tk.Label(frame_form, text=label, bg="white", fg="black", font=("Arial", 13)).grid(row=row, column=2, pady=10, padx=10, sticky="w")

# ESQUERDA
add_name_esq("Fornecedor", 2)
add_name_esq("Valor do Serviço", 3)
add_name_esq("Número da NF", 4)
add_name_esq("Requisitante", 5)
add_name_esq("Descrição do Serviço", 6)

# DIREITA
add_name_dir("Código do Fornecedor", 2)
add_name_dir("Data do Preenchimento", 3)
add_name_dir("Requisição SAP", 4)
add_name_dir("Pedido de Compra", 5)
add_name_dir("Data da Emissão da NF", 6)

# ============================
# CAMPOS ESQUERDA
# ============================

fornecedor_entrada = tk.Entry(frame_form, width=30)
fornecedor_entrada.grid(row=2, column=1)

req_sap_entrada = tk.Entry(frame_form, width=30)
req_sap_entrada.grid(row=4, column=3)

valor_servico_entrada = tk.Entry(frame_form, width=30)
valor_servico_entrada.grid(row=3, column=1)

pedido_compra_entrada = tk.Entry(frame_form, width=30)
pedido_compra_entrada.grid(row=5, column=3)

numero_nf_entrada = tk.Entry(frame_form, width=30)
numero_nf_entrada.grid(row=4, column=1)

data_nf_entrada = tk.Entry(frame_form, width=30)
data_nf_entrada.grid(row=6, column=3)

requisitante_entrada = tk.Entry(frame_form, width=30)
requisitante_entrada.grid(row=5, column=1)

descricao_servico_entrada = tk.Text(frame_form, width=40, height=5)
descricao_servico_entrada.grid(row=6, column=1)

# ==========================================================
# CAMPO NOVO: FUNDO DE PROPAGANDA
# ==========================================================
tk.Label(frame_form, text="Fundo de Propaganda:", bg="white", fg="black",
         font=("Arial", 13)).grid(row=8, column=0, pady=10, sticky="w")

fundo_propaganda_var = tk.StringVar(value="Não")

radio_sim = tk.Radiobutton(frame_form, text="Sim", variable=fundo_propaganda_var,
                           value="Sim", bg="white", fg="black", font=("Arial", 12))
radio_nao = tk.Radiobutton(frame_form, text="Não", variable=fundo_propaganda_var,
                           value="Não", bg="white", fg="black", font=("Arial", 12))

radio_sim.grid(row=8, column=1, sticky="w")
radio_nao.grid(row=8, column=1, padx=80, sticky="w")

# ============================
# CAMPOS DIREITA
# ============================
codigo_fornecedor_entrada = tk.Entry(frame_form, width=30)
codigo_fornecedor_entrada.grid(row=2, column=3)

current_date = date.today().strftime("%d/%m/%Y")
data_preenchimento_entrada = tk.Entry(frame_form, width=30)
data_preenchimento_entrada.grid(row=3, column=3)
data_preenchimento_entrada.insert(0, current_date)
data_preenchimento_entrada.config(state="readonly")

# ============================
# BOTÕES
# ============================
btn_salvar = tk.Button(frame_form, text="Salvar", width=15, bg="black", fg="black", font=("Arial", 15, "bold"), command=salvar_controle)
btn_salvar.grid(row=15, column=2, pady=10)

btn_consulta = tk.Button(frame_form, text="Consulta", width=15, bg="black", fg="black", font=("Arial", 15, "bold"), command=abrir_consulta)
btn_consulta.grid(row=15, column=1, pady=10)

janela.mainloop()
