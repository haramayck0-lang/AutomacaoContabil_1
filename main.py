import pandas as pd
import os

pasta_dados = "dados"
arquivos = os.listdir(pasta_dados)

lista_dfs = []

for arquivo in arquivos:
    caminho = os.path.join(pasta_dados, arquivo)
    df = pd.read_excel(caminho)
    lista_dfs.append(df)

#Consolidar dados
df_final = pd.concat(lista_dfs, ignore_index=True)

#Validação de erros
df_final['Verificação'] = df_final.apply(lambda row: 'ERRO' if row.isnull().any() else 'OK', axis=1)

#totais
totais = df_final[['Receita', 'Despesa', 'Imposto']].sum()

#salvar relatório final
output_path = "output/relatorio_final.xlsx"
with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    df_final.to_excel(writer, sheet_name='Consolidado', index=False)
    totais.to_frame(name='Totais').to_excel(writer, sheet_name='Resumo')

print('Relatório gerado com sucesso!')