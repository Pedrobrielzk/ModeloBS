# ModeloBS
import pandas as pd

# Ler a planilha
df = pd.read_excel('Reservar.xlsx', sheet_name='Carga Online - Maio')

# Padronizar os valores da coluna
df['APP BAIXADO?'] = df['APP BAIXADO?'].astype(str).str.strip().str.capitalize()

# Filtrar apenas os registros com "Sim"
resultado = df[df['APP BAIXADO?'] == 'Sim']

# Selecionar as colunas desejadas
relatorio_final = resultado[['MOTORISTA', 'APP BAIXADO?']]

# Salvar em um novo arquivo Excel
relatorio_final.to_excel('relatorio_statisticaNVV.xlsx', index=False)

print("Relatório gerado com sucesso!")
