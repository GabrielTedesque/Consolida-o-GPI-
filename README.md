# 📊 ETL Capex – Consolidação e Tratamento em Python

## 🔎 Visão Geral
Este projeto tem como objetivo **automatizar a consolidação e o tratamento de dados** que antes eram realizados manualmente no **Power Query (Excel)**.  

Agora, toda a transformação é feita em **Python**, permitindo que a equipe trabalhe diretamente com um único **arquivo Parquet** já tratado, economizando tempo e garantindo maior consistência nos resultados.

---

## 🎯 Objetivo
- Substituir processos manuais do Power Query.  
- Garantir **agilidade** na preparação de dados.  
- Consolidar múltiplos arquivos Excel em um único dataset confiável.  
- Entregar dados já padronizados e prontos para análise no **Power BI, Databricks, Spark** ou outros ambientes analíticos.

---

## ⚙️ Funcionalidades

✅ **Consolidação**  
- Localiza apenas os arquivos definidos em uma lista de alvos.  
- Lê a aba específica de cada arquivo Excel.  
- Gera um **Parquet RAW** (todas as colunas como texto).  

✅ **Tratamento (espelhando o Power Query)**  
- Skip das 3 primeiras linhas.  
- Promove cabeçalhos com deduplicação (igual ao PQ).  
- Remove colunas de anos agregados e colunas técnicas.  
- Faz *unpivot* das colunas de datas.  
- Converte números em formato **pt/en** para float.  
- Cria coluna `Data de lançamento` (date).  
- Remove registros inválidos (`Bloco = 0` e valores nulos).  
- Exporta o **Parquet final** com **16 colunas padronizadas**.

---

## 📂 Saídas do Processo

📁 **Arquivo 1 (RAW)**  
`ARQUIVOS_ESPECIFICOS_CONSOLIDADOS.parquet`  
- Todas as colunas como texto.  
- Útil como backup bruto antes do tratamento.  

📁 **Arquivo 2 (Tratado)**  
`ARQUIVOS_ESPECIFICOS_TRATADO_M.parquet`  
- Dataset final com **16 colunas limpas**.  
- Pronto para uso em análises e relatórios.  

Formato: **Parquet com compressão Snappy** (leve e rápido).

---

## 📑 Estrutura Final (16 Colunas)

| Coluna                | Tipo     | Descrição                                       |
|------------------------|---------|------------------------------------------------|
| Ativo                 | string  | Identificador do ativo                         |
| Água/Esgoto/Demais     | string  | Tipo de serviço                                |
| Tipo de intervenção    | string  | Categoria da obra/intervenção                  |
| Diâmetro               | string  | Informações de diâmetro                        |
| Column11              | string  | Campo auxiliar                                 |
| Inicio da projeção     | string  | Data de início da projeção                     |
| Chave COGNOS           | string  | Chave de integração com Cognos                 |
| Município              | string  | Município relacionado                          |
| Tipo custo             | string  | Natureza do custo                              |
| Diretoria              | string  | Diretoria responsável                          |
| Bloco                  | string  | Identificador de bloco (filtra `Bloco=0`)      |
| Projeto                | string  | Nome ou código do projeto                      |
| Versão                 | string  | Versão de referência                           |
| Custos obras           | string  | Valor associado às obras                       |
| Data de lançamento     | date    | Data da linha convertida em data               |
| Valor                  | float   | Valor numérico consolidado (pt/en → float)     |

---

## 📦 Requisitos

Instale as dependências com:

```bash
pip install pandas openpyxl pyarrow
