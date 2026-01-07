import pandas as pd
import sqlite3
import os


# ETAPA 1: CARREGAR OS DADOS
print("=== ANÁLISE DE PEDIDOS 2025 - VIDEPLAST ===")
print("Carregando dados do Excel...\n")


# Definir caminho do arquivo de dados
caminho_dados = os.path.join('data', 'pedidos_2025_analiset.XLSX')

# Verificar se o arquivo existe
if not os.path.exists(caminho_dados):
    print(f"❌ ERRO: Arquivo não encontrado em '{caminho_dados}'")
    print("   Certifique-se de que o arquivo está na pasta 'data/'")
    exit()

# Carregar o arquivo Excel
df = pd.read_excel(caminho_dados)


# Explorar estrutura dos dados
print(f"Total de registros: {len(df)}")
print(f"Total de colunas: {len(df.columns)}\n")


# Verificar se a coluna existe
print("Primeiras 5 linhas da coluna 'Descrição material OV':")
if 'Descrição material OV' in df.columns:
    print(df['Descrição material OV'].head(5))
else:
    print("COLUNA NÃO ENCONTRADA! Listando todas as colunas:")
    print(df.columns.tolist())


# ETAPA 1.5: CARREGAR DADOS NO SQLITE (SQL)
print("\n=== CARREGANDO DADOS NO SQLITE ===")


# Criar banco de dados em memória
conn = sqlite3.connect(':memory:')


# Carregar DataFrame no banco SQL
df.to_sql('pedidos', conn, index=False, if_exists='replace')
print("✅ Dados carregados na tabela 'pedidos'")



# ETAPA 2: FILTRAR DADOS COM SQL
print("\n=== FILTRANDO DADOS COM SQL ===")


# Query SQL para filtrar extrusão + tratados
query_sql = """
SELECT *
FROM pedidos
WHERE [Descrição material OV] LIKE 'EXT -%'
  AND [Descrição material OV] LIKE '%TRAT%'
"""


df_tratados = pd.read_sql_query(query_sql, conn)
print(f"Registros filtrados com SQL: {len(df_tratados)}")


print("\nPrimeiras 5 linhas filtradas:")
print(df_tratados['Descrição material OV'].head(5))



# ETAPA 3: IDENTIFICAR COLUNA DE MEDIDAS
print("\n=== IDENTIFICANDO COLUNA DE MEDIDAS ===")


# Procurar colunas que podem ter medidas
colunas_possiveis = [col for col in df_tratados.columns if 'med' in col.lower() or 'dim' in col.lower()]
print(f"Colunas com 'med' ou 'dim' no nome: {colunas_possiveis}")


# Mostrar uma amostra da coluna mais provável
if colunas_possiveis:
    coluna_medida = colunas_possiveis[0]
    print(f"\nPrimeiras 5 medidas da coluna '{coluna_medida}':")
    print(df_tratados[coluna_medida].head(5))
else:
    print("\nNenhuma coluna com 'med' ou 'dim' encontrada.")
    print("Listando todas as colunas disponíveis:")
    print(df_tratados.columns.tolist())



# ETAPA 4: SEPARAR MEDIDAS EM 3 COLUNAS
print("\n=== SEPARANDO MEDIDAS ===")


# Criar cópias das medidas e separar pelo "x"
df_tratados_analise = df_tratados.copy()
medidas_separadas = df_tratados_analise['Medidas Mat.'].str.replace('MM', '').str.split('x', expand=True)


# Nomear as 3 colunas
medidas_separadas.columns = ['Largura', 'Comprimento', 'Espessura']


# Converter de texto para número (remover vírgulas)
medidas_separadas['Largura'] = medidas_separadas['Largura'].str.replace(',', '').astype(float)
medidas_separadas['Comprimento'] = medidas_separadas['Comprimento'].str.replace(',', '').astype(float)
medidas_separadas['Espessura'] = medidas_separadas['Espessura'].str.replace(',', '.').astype(float)


# Adicionar as 3 colunas no DataFrame
df_tratados_analise[['Largura', 'Comprimento', 'Espessura']] = medidas_separadas


print("Primeiras 5 linhas com medidas separadas:")
print(df_tratados_analise[['Medidas Mat.', 'Largura', 'Comprimento', 'Espessura']].head(5))



# ETAPA 5: ANALISAR COMPRIMENTOS MAIS VENDIDOS (POR KG)
print("\n=== ANÁLISE: COMPRIMENTOS MAIS VENDIDOS (POR VOLUME EM KG) ===")


# Agrupar por Comprimento e SOMAR quantidade em KG
analise_comprimento = df_tratados_analise.groupby('Comprimento')['Qtde OV KG'].sum().reset_index()
analise_comprimento.columns = ['Comprimento', 'Total_KG_Vendido']


# Adicionar coluna com quantidade de pedidos (informação complementar)
pedidos_por_comprimento = df_tratados_analise.groupby('Comprimento').size().reset_index(name='Quantidade_Pedidos')
analise_comprimento = analise_comprimento.merge(pedidos_por_comprimento, on='Comprimento')


# Ordenar por KG vendido (do maior pro menor)
analise_comprimento = analise_comprimento.sort_values('Total_KG_Vendido', ascending=False)


# Calcular percentual
analise_comprimento['Percentual'] = (analise_comprimento['Total_KG_Vendido'] / analise_comprimento['Total_KG_Vendido'].sum() * 100).round(2)


print("\nTop 10 Comprimentos Mais Vendidos (por volume):")
print(analise_comprimento.head(10))


# Criar pasta output se não existir
os.makedirs('output', exist_ok=True)

# Salvar resultado em CSV na pasta output
caminho_csv = os.path.join('output', 'comprimentos_mais_vendidos_kg.csv')
analise_comprimento.to_csv(caminho_csv, index=False)
print(f"\n✅ Arquivo salvo: {caminho_csv}")




# ETAPA 6: CRIAR ARQUIVO EXCEL
print("\n=== CRIANDO ARQUIVO EXCEL ===")


# Criar Excel com formatação
caminho_excel = os.path.join('output', 'analise_tubetes_videplast.xlsx')
with pd.ExcelWriter(caminho_excel, engine='openpyxl') as writer:
    # Aba 1: Top 10
    analise_comprimento.head(10).to_excel(writer, sheet_name='Top 10 Comprimentos', index=False)
    
    # Aba 2: Dados Completos
    analise_comprimento.to_excel(writer, sheet_name='Todos Comprimentos', index=False)
    
    # Aba 3: Dados Brutos Filtrados
    df_tratados_analise[['Descrição material OV', 'Medidas Mat.', 'Largura', 'Comprimento', 'Espessura']].to_excel(
        writer, sheet_name='Dados Filtrados', index=False
    )


print(f"✅ Arquivo Excel salvo: {caminho_excel}")
print("   - Aba 1: Top 10 Comprimentos")
print("   - Aba 2: Todos os Comprimentos") 
print("   - Aba 3: Dados Filtrados Completos")



# ETAPA 7: CRIAR GRÁFICO DE BARRAS (POR KG!)
print("\n=== CRIANDO GRÁFICO ===")


import matplotlib.pyplot as plt


# Pegar top 10 para o gráfico
top10 = analise_comprimento.head(10).copy()


# Converter comprimento para mm e KG para toneladas
top10['Comprimento_mm'] = (top10['Comprimento'] / 1000).astype(int)
top10['Total_Toneladas'] = (top10['Total_KG_Vendido'] / 1000).round(1)


# Criar o gráfico
plt.figure(figsize=(12, 6))
bars = plt.bar(top10['Comprimento_mm'].astype(str), top10['Total_Toneladas'], 
        color='#2ecc71', edgecolor='black', linewidth=1.2)


# Adicionar valores em cima das barras
for i, (comp, ton, pct) in enumerate(zip(top10['Comprimento_mm'], top10['Total_Toneladas'], top10['Percentual'])):
    plt.text(i, ton + ton*0.02, f'{ton:.1f}t\n({pct:.1f}%)', 
             ha='center', va='bottom', fontsize=10, fontweight='bold')


# Configurações do gráfico
plt.title('Top 10 Comprimentos de Tubetes - Volume Vendido (Toneladas) - 2025', fontsize=16, fontweight='bold', pad=20)
plt.xlabel('Comprimento do Tubete (mm)', fontsize=12, fontweight='bold')
plt.ylabel('Volume Vendido (Toneladas)', fontsize=12, fontweight='bold')
plt.xticks(rotation=45, ha='right')
plt.grid(axis='y', alpha=0.3, linestyle='--')
plt.tight_layout()


# Salvar o gráfico na pasta images
os.makedirs('images', exist_ok=True)
caminho_grafico = os.path.join('images', 'grafico_comprimentos_kg.png')
plt.savefig(caminho_grafico, dpi=300, bbox_inches='tight')
print(f"✅ Gráfico salvo: {caminho_grafico}")


plt.close()



# Fechar conexão SQL
conn.close()
print("\n✅ Análise concluída!")
