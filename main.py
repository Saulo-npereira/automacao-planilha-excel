import shutil
import os
import pandas as pd
from datetime import datetime

agora = datetime.now()

formato = agora.strftime('%d%m%Y')
os.makedirs('Backup', exist_ok=True)
shutil.copy2('Vendas/loja1.xlsx', 'Backup/loja1.xlsx')
shutil.copy2('Vendas/loja2.xlsx', 'Backup/loja2.xlsx')
shutil.copy2('Vendas/loja_final.xlsx', 'Backup/loja_final.xlsx')
os.chdir('Vendas')
df1 = pd.read_excel('loja1.xlsx')
df2 = pd.read_excel('loja2.xlsx')
dffinal = pd.read_excel('loja_final.xlsx')

colunas_desejadas = ['Cliente', 'Produto', 'Quantidade', 'Preco']
df1 = df1[colunas_desejadas]
df2 = df2[colunas_desejadas]
dffinal = dffinal[colunas_desejadas]

df1['Total'] = df1['Preco'] * df1['Quantidade']
df1 = df1.rename(columns={'Preco': 'Preço'})

df2['Total'] = df2['Preco'] * df2['Quantidade']
df2 = df2.rename(columns={'Preco': 'Preço'})

dffinal['Total'] = dffinal['Quantidade'] * dffinal['Preco']
dffinal = dffinal.rename(columns={'Preco': 'Preço'})

os.chdir('..')
os.makedirs(f'Processados/{formato}')
arquivos_excel = [x for x in os.listdir('Vendas') if x.endswith('.xlsx')]
print(arquivos_excel)
df1 = df1.drop_duplicates()
df2 = df2.drop_duplicates()
dffinal = dffinal.drop_duplicates()
df1_resumo = df1.copy()
df2_resumo = df2.copy()
dffinal_resumo = dffinal.copy()
df1_resumo['Data_Processamento'] = formato
df2_resumo['Data_Processamento'] = formato
dffinal_resumo['Data_Processamento'] = formato
with pd.ExcelWriter('Resumo.xlsx') as resumo:
    df1_resumo.to_excel(resumo, sheet_name='loja1_resumo', index=False)
    df2_resumo.to_excel(resumo, sheet_name='loja2_resumo', index=False)
    dffinal_resumo.to_excel(resumo, sheet_name='loja_final_resumo', index=False)


os.chdir('Processados')
os.chdir(formato)
df1.to_excel(f'loja1_{formato}.xlsx')
df2.to_excel(f'loja2_{formato}.xlsx')
dffinal.to_excel(f'loja_final_{formato}.xlsx')