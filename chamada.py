import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd

file1_path = ""
file2_path = ""

def selecionar_arquivo1():
    global file1_path
    file1_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
    label1.config(text=file1_path)

def selecionar_arquivo2():
    global file2_path
    file2_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
    label2.config(text=file2_path)

def comparar():
    if not file1_path or not file2_path:
        messagebox.showerror("Erro", "Selecione os dois arquivos!")
        return
    
    try:
        df1 = pd.read_excel(file1_path)
        df2 = pd.read_excel(file2_path)

        if df1.equals(df2):
            messagebox.showinfo("Resultado", "As tabelas são iguais!")
        else:
            df1_sub = df1.iloc[:, [0, 1]].copy()
            df2_sub = df2.iloc[:, [0, 1]].copy()


            df1_sub.columns = ["A", "B"]
            df2_sub.columns = ["A", "B"]

            diferencas = df1_sub.merge(df2_sub, how="outer", indicator=True)

            diferencas["Status"] = diferencas["_merge"].map({
                "left_only": "Não consta na lista de presença",
                "right_only": "Não consta na lista de chamada",
                "both": "Igual"
            })

            diferencas.drop(columns=["_merge"], inplace=True)

            diferencas = diferencas[diferencas["Status"] != "Igual"]

            if diferencas.empty:
                messagebox.showinfo("Resultado", "Nenhuma diferença encontrada!")
                return

            output_path = filedialog.asksaveasfilename(defaultextension=".xlsx")

            if output_path:
                diferencas.to_excel(output_path, index=False)
                messagebox.showinfo("Resultado", f"Diferenças salvas em:\n{output_path}")
    
    except Exception as e:
        messagebox.showerror("Erro", str(e))


root = tk.Tk()
root.title("Comparador de Excel")
root.geometry("500x250")

#DF1 é a lista da esquerda ou seja adaa chamada
btn1 = tk.Button(root, text="Selecionar a lista de chamada da turma", command=selecionar_arquivo1)
btn1.pack(pady=10)

label1 = tk.Label(root, text="Nenhum arquivo selecionado")
label1.pack()

#DF1 é a lista da esquerda ou seja a de presenca
btn2 = tk.Button(root, text="Selecione a lista de presença da aula", command=selecionar_arquivo2)
btn2.pack(pady=10)

label2 = tk.Label(root, text="Nenhum arquivo selecionado")
label2.pack()

btn_compare = tk.Button(root, text="Comparar", command=comparar, bg="green", fg="white")
btn_compare.pack(pady=20)

root.mainloop()