cat > README.md << 'EOF'
# 📊 Análise de Demanda de Tubetes - Indústria de Embalagens

![Controle Excel](images/controle_excel.png)
![Gráfico de Comprimentos](images/grafico_comprimentos_kg.png)

## 🎯 Objetivo do Projeto

Analisar o volume de vendas de tubetes por comprimento (em milímetros) para **filmes plásticos extrusados e tratados**, identificando os produtos de maior demanda para otimizar planejamento de produção e gestão de estoque.

## 🏭 Contexto de Negócio

Na indústria de embalagens plásticas, tubetes são cilindros onde o filme plástico é enrolado após a produção. Diferentes comprimentos atendem diferentes especificações de clientes e máquinas.

**Desafio:** Com centenas de pedidos ao ano, era difícil identificar quais comprimentos tinham maior volume de vendas (em toneladas), gerando ineficiência na compra de tubetes.

**Solução:** ETL automatizado em Python para extrair dados do sistema ERP (SAP via Excel), filtrar filmes relevantes, agregar volumes e gerar visualização executiva.

## 🛠️ Tecnologias Utilizadas

- **Python 3.x**
  - \`pandas\`: Manipulação e agregação de dados
  - \`sqlite3\`: Queries SQL para filtros complexos
  - \`matplotlib\`: Visualização de dados
  - \`openpyxl\`: Geração de arquivos Excel
- **SQL**: Consultas com LIKE e agregações
- **Excel**: Visualização executiva final (gráfico combo)

## 📂 Estrutura do Projeto

\`\`\`
analise-tubetes-videplast/
│
├── data/                    # Dados brutos (não versionados por segurança)
│   └── pedidos_2025_analiset.XLSX
├── scripts/                 # Código Python
│   └── analise_pedidos.py
├── output/                  # Resultados da análise
│   ├── comprimentos_mais_vendidos_kg.csv
│   └── analise_tubetes_videplast.xlsx
├── images/                  # Gráficos e visualizações
│   ├── controle_excel.png
│   └── grafico_comprimentos_kg.png
├── .gitignore
├── requirements.txt
└── README.md
\`\`\`

## 🔍 Metodologia

### 1. **Extração de Dados (ETL)**

\`\`\`python
import sqlite3
import pandas as pd

# Carregar dados do Excel para SQLite
conn = sqlite3.connect(':memory:')
df.to_sql('pedidos', conn, index=False)

# Query filtrando apenas filmes extrusados e tratados
query = """
SELECT *
FROM pedidos
WHERE [Descrição material OV] LIKE 'EXT -%'
  AND [Descrição material OV] LIKE '%TRAT%'
"""

df_tratados = pd.read_sql_query(query, conn)
\`\`\`

### 2. **Transformação de Dados**


- Separação de medidas (formato: \`1000,000x930,000x0,050MM\`) em 3 colunas
- Conversão de strings com vírgulas para float
- Agregação por comprimento usando \`groupby()\`
- Cálculo de volume total (KG) e participação percentual

### 3. **Análise e Visualização**

- Identificação dos **Top 10 comprimentos** por volume (toneladas)
- Geração de gráfico combo (barras + linha) no Excel
- Export de resultados em CSV e XLSX

## 📈 Principais Resultados

![Controle Excel](images/controle_excel.png)
![Controle Excel](images/grafico_comprimentos_kg.png)


### Insights Estratégicos:

| Comprimento (mm) | Volume (ton) | % Participação | Pedidos |
|------------------|--------------|----------------|---------|
| **670**          | 125,0        | 16,04%         | 5       |
| **1090**         | 122,0        | 15,66%         | 26      |
| **685**          | 80,0         | 10,27%         | 7       |

**Conclusão:** Os **3 comprimentos principais** (670, 1090, 685mm) representam **~42% do volume total** de vendas. Recomenda-se:

- Priorizar estoque desses tamanhos
- Negociar compra em maior volume com fornecedores (desconto)
- Reduzir tempo de setup de produção mantendo esses tubetes sempre disponíveis

## 🚀 Como Reproduzir Este Projeto

### 1. Clone o repositório

\`\`\`bash
git clone https://github.com/MacLucass/analise-tubetes-videplast.git
cd analise-tubetes-videplast
\`\`\`

### 2. Instale as dependências

\`\`\`bash
pip install -r requirements.txt
\`\`\`

### 3. Execute o script

\`\`\`bash
python scripts/analise_pedidos.py
\`\`\`

**Nota:** Por questões de confidencialidade, os dados originais não estão incluídos no repositório. O script pode ser adaptado para outras bases de dados com estrutura similar.

## 💡 Aprendizados e Desafios

- **Desafio técnico:** Dados vinham com formatação brasileira (vírgula como separador decimal), exigindo tratamento específico com \`.str.replace()\`
- **Desafio analítico:** Inicialmente analisamos "quantidade de pedidos", mas percebemos que **volume em KG** era a métrica correta para decisão de compra de tubetes
- **Habilidade desenvolvida:** Integração Python + SQL + Excel para criar pipeline de análise completo

## 📬 Contato

**Lucas Corrêa**  
Analista de Processos e Dados | Estudante de Tecnologia em Sistemas de Computação

[![GitHub](https://img.shields.io/badge/GitHub-MacLucass-181717?style=flat&logo=github)](https://github.com/MacLucass)

## 📝 Licença

Este projeto é de uso educacional e profissional. Dados sensíveis foram anonimizados.

---

⭐ Se este projeto foi útil para você, considere dar uma estrela no repositório!
EOF

