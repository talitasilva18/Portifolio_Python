import tkinter as tk
from tkinter import messagebox
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from datetime import datetime
from openpyxl import Workbook, load_workbook
import os

ARQUIVO_EXCEL = "temperatura_sp.xlsx"
URL = "https://www.climatempo.com.br/previsao-do-tempo/cidade/558/saopaulo-sp"

def capturar_dados():
    try:
        options = webdriver.ChromeOptions()
        options.add_argument("--headless")
        options.add_argument("--disable-gpu")
        driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)

        driver.get(URL)

        spans = WebDriverWait(driver, 10).until(
            EC.presence_of_all_elements_located((By.TAG_NAME, "span"))
        )

        temperatura = "Desconhecida"
        for span in spans:
            texto = span.text.strip()
            if texto.endswith("°") and len(texto) <= 5:
                temperatura = texto
                break

        lista_itens = driver.find_elements(By.TAG_NAME, "li")
        umidade = "Desconhecida"
        for li in lista_itens:
            if "Umidade" in li.text:
                partes = li.text.split("\n")
                if len(partes) >= 2:
                    umidade = partes[-1]
                else:
                    umidade = li.text
                break

        data_hora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        driver.quit()

        if not os.path.exists(ARQUIVO_EXCEL):
            wb = Workbook()
            ws = wb.active
            ws.append(["Data/Hora", "Temperatura", "Umidade"])
        else:
            wb = load_workbook(ARQUIVO_EXCEL)
            ws = wb.active

        ws.append([data_hora, temperatura, umidade])
        wb.save(ARQUIVO_EXCEL)

        mensagem = f"Data/Hora: {data_hora}\n\nTemperatura: {temperatura} | Umidade: {umidade}"
        messagebox.showinfo("Resultado da busca", mensagem)

    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao capturar dados:\n{str(e)}")

app = tk.Tk()
app.title("Previsão do tempo de São Paulo")

largura_janela = 400
altura_janela = 130
largura_tela = app.winfo_screenwidth()
altura_tela = app.winfo_screenheight()
pos_x = (largura_tela // 2) - (largura_janela // 2)
pos_y = (altura_tela // 2) - (altura_janela // 2)
app.geometry(f"{largura_janela}x{altura_janela}+{pos_x}+{pos_y}")


frame = tk.Frame(app)
frame.pack(pady=20)

label = tk.Label(frame, text="Atualizar previsão na planilha:", font=("Arial", 10, "bold"))
label.pack(pady=(0, 10))

botao = tk.Button(frame, text="Buscar previsão", command=capturar_dados, width=20)
botao.pack()

app.mainloop()
