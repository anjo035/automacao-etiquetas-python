import pandas as pd
import win32print
import win32api
import os
import time

produtos = pd.read_csv('preços.csv')

produtos['preco_venda'] = (produtos['preco_fornecedor'] * 1.15).round(2)

produtos['etiqueta'] = produtos['produto'] + ' - R$ ' + produtos['preco_venda'].map(lambda x: f"{x:.2f}".replace('.', ','))

produtos.to_csv('precos_atualizados.csv', index=False)

lista_impressoras = win32print.EnumPrinters(2)
win32print.SetDefaultPrinter(lista_impressoras[0][2])

pasta_etiquetas = "etiquetas_txt"
os.makedirs(pasta_etiquetas, exist_ok=True)

for i, row in produtos.iterrows():
    texto = f"{row['produto']} - R$ {row['preco_venda']:.2f}".replace('.', ',')

    nome_arquivo = f"etiqueta_{i}.txt"
    caminho_arquivo = os.path.join(pasta_etiquetas, nome_arquivo)

    with open(caminho_arquivo, "w", encoding="utf-8") as f:
        f.write(texto)

    print(f"Imprimindo: {texto}")
    win32api.ShellExecute(0, "print", caminho_arquivo, None, ".", 0)

    time.sleep(1) 