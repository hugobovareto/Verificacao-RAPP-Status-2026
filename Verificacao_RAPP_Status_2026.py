'''
Ideia Geral do código para verificação do status 2026 dos estudantes em RAPP:
1. Utilizar o relatório do Firmino (Relatório Geral de Matrículas de 2025; está apenas com SITUAÇÃO = 'PROGRESSÃO PARCIAL'; SÉRIES = apenas 6º ano EF a 3ª série EM; retirada etaaps de EJA e EJATEC);
2. Padronizar CPFs para mesclar com outras bases;
3. De acordo com o Relatório Geral de Matrículas de 2026, acrescentar a coluna SITUAÇÃO_2026;
4. Adicionar informação de componente advindo do relatório de notas (manter todos os valores diferentes de 'APROVADO').
5. Caso o estudante não tenha componente identificado, colocar como 'Não Identificado'. 
'''

# Importação das bibliotecas
import pandas as pd
import glob
import os
from tqdm import tqdm  # Para barra de progresso
import numpy as np
import warnings
warnings.filterwarnings('ignore')
import openpyxl
import re

# 1. Utilizar o relatório do Firmino (Relatório Geral de Matrículas de 2025; está apenas com SITUAÇÃO = 'PROGRESSÃO PARCIAL'; SÉRIES = apenas 6º ano EF a 3ª série EM; retirada etaaps de EJA e EJATEC)
# Dataframe com os dados do Relatório Geral de Matrículas de 2025 extraído e tratado pelo Firmino
df_geral_2025 = pd.read_excel(r"D:\Scripts_Python\FGV\Verificacao_RAPP_Status_2026\20260528_2025_Firmino_Relatório Geral de Estudantes - Matrículas - 2026-05-28T094950.904.xlsx", skiprows=2)

# Excluir colunas que não são do interesse
df_geral_2025 = df_geral_2025.drop(columns=[
    'ANO',
    'PERÍODO',
    'MATRÍCULA',
    'DATA DE EFETIVAÇÃO DA MATRÍCULA',
    'NOME SOCIAL',
    'ID_PESSOA',
    'SEXO',
    'NOME DA FILIAÇÃO 1',
    'NOME DA FILIAÇÃO 2',
    'NOME DO RESPONSÁVEL MATRÍCULA',
    'DATA DE NASCIMENTO',
    'NÚMERO DE IDENTIDADE',
    'CÓDIGO NIS',
    'CÓDIGO SUS',
    'CÓDIGO INEP',
    'ENDEREÇO',
    'TELEFONES',
    'E-MAIL INSTITUCIONAL',
    'ID_UNIDADE_ESCOLA',
    'ID_SEGMENTO',
    'ID_SÉRIE',
    'ID_TURMA',
    'RESPÓNSÁVEL',
    'MATRICULA SERVIDOR',
    'LOGIN',
    'ID_USUÁRIO',
    'PARTICIPA PÉ DE MEIA',
    'RAÇA / COR',
    'UTILIZA TRANSPORTE ESCOLAR',
    'TIPO DE TRANSPORTE ESCOLAR',
    'TIPO'])


# 2. Padronizar CPFs na base de 2025 para cruzamento com a base de 2026;
# Padronizar CPF: manter apenas dígitos, completar com zeros à esquerda e formatar como XXX.XXX.XXX-XX
df_geral_2025['CPF_Padronizado'] = (
    df_geral_2025['CPF']
        .astype(str)
        .str.replace(r'\.0$', '', regex=True)   # REMOVE O ".0" DO FINAL (caso seja float)
        .str.replace(r'\D', '', regex=True)   # remove tudo que não é dígito
        .str.zfill(11)                        # completa com zeros à esquerda
        .str.replace(
            r'(\d{3})(\d{3})(\d{3})(\d{2})',
            r'\1.\2.\3-\4',
            regex=True
        )
)

# Excluir coluna 'CPF' para só usar o 'CPF_Padronizado' e evitar confusão
df_geral_2025 = df_geral_2025.drop(columns=['CPF'])


# Verificar se tem CPFs duplicados (se sim, será mantido o com 'Data da Operação' mais recente)
total_duplicados = df_geral_2025['CPF_Padronizado'].duplicated().sum()
print(f"Total de registros duplicados: {total_duplicados}")

# Não tem CPFs duiplicados

# Exclusão de CPFs duplicados, mantendo o valor mais recente baseado na 'DATA DA OPERAÇÃO'
# Converter a coluna de data para datetime
df_geral_2025['DATA DA OPERAÇÃO'] = pd.to_datetime(df_geral_2025['DATA DA OPERAÇÃO'], errors='coerce')

# Ordenar do mais recente para o mais antigo
df_geral_2025 = df_geral_2025.sort_values('DATA DA OPERAÇÃO', ascending=False)

# Remover CPFs duplicados, mantendo o registro mais recente
df_geral_2025 = df_geral_2025.drop_duplicates(subset='CPF_Padronizado', keep='first')

# Excluir CPF_Padronizado (000.000.000-00)
df_geral_2025 = df_geral_2025[df_geral_2025['CPF_Padronizado'] != '000.000.000-00']


# Dataframe com os dados do Relatório Geral de Matrículas de 2026
df_geral_2026 = pd.read_excel(r"D:\Scripts_Python\FGV\Verificacao_RAPP_Status_2026\20260528_2026_Relatório Geral de Estudantes - Matrículas.xlsx", skiprows=2)

# 4. Padronizar CPFs na base de 2026 para cruzamento com a base de 2025;
# Padronizar CPF: manter apenas dígitos, completar com zeros à esquerda e formatar como XXX.XXX.XXX-XX
df_geral_2026['CPF_Padronizado'] = (
    df_geral_2026['CPF']
        .astype(str)
        .str.replace(r'\.0$', '', regex=True)   # REMOVE O ".0" DO FINAL (caso seja float)
        .str.replace(r'\D', '', regex=True)   # remove tudo que não é dígito
        .str.zfill(11)                        # completa com zeros à esquerda
        .str.replace(
            r'(\d{3})(\d{3})(\d{3})(\d{2})',
            r'\1.\2.\3-\4',
            regex=True
        )
)


# Excluir coluna 'CPF' para só usar o 'CPF_Padronizado' e evitar confusão
df_geral_2026 = df_geral_2026.drop(columns=['CPF'])

# Excluir colunas que não são do interesse
df_geral_2026 = df_geral_2026.drop(columns=[
    'ANO',
    'PERÍODO',
    'MATRÍCULA',
    'DATA DE EFETIVAÇÃO DA MATRÍCULA',
    'NOME SOCIAL',
    'ID_PESSOA',
    'SEXO',
    'NOME DA FILIAÇÃO 1',
    'NOME DA FILIAÇÃO 2',
    'NOME DO RESPONSÁVEL MATRÍCULA',
    'DATA DE NASCIMENTO',
    'NÚMERO DE IDENTIDADE',
    'CÓDIGO NIS',
    'CÓDIGO SUS',
    'CÓDIGO INEP',
    'ENDEREÇO',
    'TELEFONES',
    'E-MAIL INSTITUCIONAL',
    'ID_UNIDADE_ESCOLA',
    'ID_SEGMENTO',
    'ID_SÉRIE',
    'ID_TURMA',
    'RESPÓNSÁVEL',
    'MATRICULA SERVIDOR',
    'LOGIN',
    'ID_USUÁRIO',
    'PARTICIPA PÉ DE MEIA',
    'RAÇA / COR',
    'UTILIZA TRANSPORTE ESCOLAR',
    'TIPO DE TRANSPORTE ESCOLAR',
    'TIPO'])

# Verificar se tem CPFs duplicados (se sim, será mantido o com 'Data da Operação' mais recente)
total_duplicados = df_geral_2026['CPF_Padronizado'].duplicated().sum()
print(f"Total de registros duplicados: {total_duplicados}")

# Exclusão de CPFs duplicados, mantendo o valor mais recente baseado na 'DATA DA OPERAÇÃO'
# Converter a coluna de data para datetime
df_geral_2026['DATA DA OPERAÇÃO'] = pd.to_datetime(df_geral_2026['DATA DA OPERAÇÃO'], errors='coerce')  # Coerce para lidar com datas inválidas, se houver

# Ordenar do mais recente para o mais antigo
df_geral_2026 = df_geral_2026.sort_values('DATA DA OPERAÇÃO', ascending=False)

# Remover CPFs duplicados, mantendo o registro mais recente
df_geral_2026 = df_geral_2026.drop_duplicates(subset='CPF_Padronizado', keep='first')


# Relatórios de Notas 2025
# caminho da pasta onde estão os arquivos
pasta = r"C:\Users\hugob\Downloads\20260528_Notas"

# lista todos os arquivos .xlsx da pasta
arquivos = glob.glob(os.path.join(pasta, "*.xlsx"))

# lista para armazenar os dataframes
dfs = []

for arquivo in tqdm(arquivos, desc="Processando arquivos"):
    # lê cada arquivo, pulando as 2 primeiras linhas
    df_unico = pd.read_excel(arquivo, skiprows=2)
    dfs.append(df_unico)

# concatena todos em um único dataframe
df_notas = pd.concat(dfs, ignore_index=True)

# 5. Padronizar CPFs nos Relatórios de Notas 2025 para cruzamento com a base de relatório geral de matrículas;
# Padronizar CPF: manter apenas dígitos, completar com zeros à esquerda e formatar como XXX.XXX.XXX-XX
df_notas['CPF_Padronizado'] = (
    df_notas['CPF PESSOA']
        .astype(str)
        .str.replace(r'\.0$', '', regex=True)   # REMOVE O ".0" DO FINAL (caso seja float)
        .str.replace(r'\D', '', regex=True)   # remove tudo que não é dígito
        .str.zfill(11)                        # completa com zeros à esquerda
        .str.replace(
            r'(\d{3})(\d{3})(\d{3})(\d{2})',
            r'\1.\2.\3-\4',
            regex=True
        )
)

# Excluir CPF_Padronizado (000.000.000-00)
df_notas = df_notas[df_notas['CPF_Padronizado'] != '000.000.000-00']

# Excluir coluna 'CPF PESSOA' para só usar o 'CPF_Padronizado' e evitar confusão
df_notas = df_notas.drop(columns=['CPF PESSOA'])

# Manter somente os componentes curriculares diferentes de APROVADO (RESULTADO FINAL = 'APROVADO')
df_notas = df_notas[df_notas['RESULTADO FINAL'] != 'APROVADO']

# Excluir colunas que não são do interesse
df_notas = df_notas.drop(columns=[
    'ID DIREC',
    'ID MUNICÍPIO',
    'ID ETAPA ENSINO',
    'PERIODICIDADE ETAPA ENSINO',
    'ID SÉRIE',
    'ID TURMA',
    'ID PESSOA (PROFESSOR)',
    'MATRICULA (PROFESSOR)',
    'VÍNCULO',
    'NOME DO PROFESSOR',
    'DATA INÍCIO ALOCAÇÃO',
    'DATA FIM ALOCAÇÃO',
    'ID COMPONENTE CURRICULAR',
    'PERIODICIDADE COMPONENTE CURRICULAR',
    'ID PESSOA',
    'MATRÍCULA ESTUDANTE',
    'APROVEITAMENTO DE ESTUDO',
    'NOTA 1º BIMESTRE',
    'NOTA 2º BIMESTRE',
    'NOTA 3º BIMESTRE',
    'NOTA 4º BIMESTRE',
    'EXAME FINAL',
    'AVALIAÇÃO ESPECIAL'
])


# Utilizar Relatório de Notas 2025 para preencher os componentes curriculares (diferentes de Aprovado) dos estudantes identificados em RAPP 2025.
# Selecionar somente acoluna de CPF e componente curricular para fazer o merge
colunas_notas = ['CPF_Padronizado', 'COMPONENTE CURRICULAR', 'RESULTADO FINAL']

# Merge para incluir os componentes curriculares na base de estudantes em RAPP 2025
df_final = pd.merge(
    df_geral_2025, 
    df_notas[colunas_notas], 
    on='CPF_Padronizado', 
    how='left'
)

# Ordenar para componentes de cada estudante ficarem juntos
df_final = df_final.sort_values(by=['CPF_Padronizado', 'COMPONENTE CURRICULAR'])


# Verificar quantas linhas tem com Componente Curricular nulo (estudantes sem componente reprovado)
total_nulos = df_final['COMPONENTE CURRICULAR'].isna().sum()
print(f"Quantidade de linhas com Componente Curricular nulo: {total_nulos}")
# Tem estudantes que estão como Progressão Parcial no relatório geral de matrículas 2025, mas não apresentam componentes curriculares reprovados no relatório de notas

# Para os estudantes sem identificação do componente curricular (NaN), colocar "Não Identificado"
df_final['COMPONENTE CURRICULAR'] = df_final['COMPONENTE CURRICULAR'].fillna('Não Identificado')


# Utilizar informações do Relatório Geral Matrículas (2026 e atual) para acrescentar a coluna 'SITUAÇÃO_2026';
df_final = pd.merge(
    df_final,
    df_geral_2026[['CPF_Padronizado', 'SITUAÇÃO']].rename(columns={'SITUAÇÃO': 'SITUAÇÃO_2026'}),
    on='CPF_Padronizado',
    how='left'
)


# Trocar nomenclatura das séries para padronizar:
mapeamento = {
    '6º Ano': '6º ANO',
    '7º Ano': '7º ANO',
    '8º Ano': '8º ANO',
    '9º Ano': '9º ANO'
}

df_final['SÉRIE'] = df_final['SÉRIE'].replace(mapeamento)

# Criar a coluna 'ETAPA_RESUMIDA' a partir da SÉRIE
mapeamento_etapa = {
    '1ª SÉRIE': 'Ensino Médio',
    '2ª SÉRIE': 'Ensino Médio',
    '3ª SÉRIE': 'Ensino Médio',
    '1º SEMESTRE': 'Ensino Médio',
    '2º SEMESTRE': 'Ensino Médio',
    'TURMA II (8° E 9° ANOS)': 'Ens. Fund. - Anos Finais',
    '6º ANO': 'Ens. Fund. - Anos Finais',
    '7º ANO': 'Ens. Fund. - Anos Finais',
    '8º ANO': 'Ens. Fund. - Anos Finais',
    '9º ANO': 'Ens. Fund. - Anos Finais'
}

df_final['ETAPA_RESUMIDA'] = df_final['SÉRIE'].map(mapeamento_etapa)





# 9. Excluir duplicatas da combinação de componente + CPF;
total_duplicados = df_final.duplicated(subset=['CPF_Padronizado', 'COMPONENTE CURRICULAR']).sum()
total_duplicados

# Remover asociação de CPF + Componente Curricular duplicada, mantendo o primeiro registro encontrado
df_final = df_final.drop_duplicates(subset=['CPF_Padronizado', 'COMPONENTE CURRICULAR'], keep='first')


# Salvar o resultado final em um arquivo Excel
df_final.to_excel(r"D:\Scripts_Python\FGV\Verificacao_RAPP_Status_2026\20260528_Final_Verificacao_RAPP_2026.xlsx", index=False)



