import pandas as pd
from datetime import datetime
import os

# Carregar a planilha xlsx (primeira aba)
df = pd.read_excel("Celk 2025.xlsx")

# --- ADICIONE AQUI A FORMATAÇÃO DA DATA ---
# Converter colunas de data para o formato datetime (se ainda não estiverem)
df['Data Notificação'] = pd.to_datetime(df['Data Notificação'])
df['Data Primeiros Sintomas'] = pd.to_datetime(df['Data Primeiros Sintomas'])
df['Data Nascimento'] = pd.to_datetime(df['Data Nascimento'])

# Formatar as datas para o padrão brasileiro (dd/mm/yyyy)
df['Data Notificação'] = df['Data Notificação'].dt.strftime('%d/%m/%Y')
df['Data Primeiros Sintomas'] = df['Data Primeiros Sintomas'].dt.strftime('%d/%m/%Y')
df['Data Nascimento'] = df['Data Nascimento'].dt.strftime('%d/%m/%Y')


# Remove filtros e reinicia o índice porque vem na organizaçao do processo de trabalho das meninas
df = df.reset_index(drop=True)


# MANTER APENAS COLUNAS ÚTEIS (AJUSTE ESTA LISTA)
colunas_uteis = ['Nº', 'Agravo/Doença', 'Cid','Data Notificação','Unidade Saúde (ou outra fonte notificadora)','Data Primeiros Sintomas',
                 'Nome Paciente','Data Nascimento','Idade','Sexo', 'Gestante', 'Raça/Cor','Escolaridade','Nome Mãe',
                 'Município Residência', 'UF Residência', 'Bairro', 'Logradouro', 'Número','Complemento', 'CEP','Telefone 1',
                 'Tipo de notificação','inserido no SINAN'] 
df = df[colunas_uteis]


#Deixa somente o id_unidade_notificadora = "Unidade Saúde (ou outra fonte notificadora)"
df['Unidade Saúde (ou outra fonte notificadora)'] = df['Unidade Saúde (ou outra fonte notificadora)'].apply(lambda x: str(x).split()[0] if pd.notnull(x) else x)

# Trata 'Municipio Residencia' 
df['Município Residência'] = df['Município Residência'].str.extract(r'\)\s*(.*)')

#trata o logradouro 
df['Logradouro'] = df['Logradouro'].str.replace(r',[^,]+$', '', regex=True)

df['Logradouro'] = df['Logradouro'].str.normalize('NFKD').str.encode('ascii', errors='ignore').str.decode('utf-8').str.upper()

#padroes_a_remover = r'\b(?:RUA|AVENIDA|AV\.|RUA R|RUA R\.|RUA SV|SERVIDAO|TRAVESSA|RODOVIA|RUA SERVIDAO|ROD\.|BECO|ESTRADA|RUA ESTRADA|SV|R|)\.?\b'
padroes_a_remover = r'\b(?:RUA|AVENIDA|AV|RUA R|RUA R|RUA SV|SERVIDAO|SERV.|TRAVESSA|RODOVIA|RUA SERVIDAO|ROD|BECO|R SVR.|ESTRADA|RUA ESTRADA|SV|TV|R)\s*\.?\s*\b'
df['Logradouro'] = df['Logradouro'].str.replace(padroes_a_remover, '', regex=True).str.strip() 


#remove todos os caracteres não numéricos da coluna 'Telefone'.
df['Telefone 1'] = df['Telefone 1'].str.replace(r'\D', '', regex=True)  #REMOVE OS CARACTERES NAO NUMERICOS DEIXANDO APENAS DIGITOS
df['DDD'] = df['Telefone 1'].str[:2] #EXTRAI O DDD
df['Telefone 1'] = df['Telefone 1'].str[2:] #DEIXA SOMENTE DOS NUMEROS SEM O DDD
idade_trat = "Idade"  # Substitua pelo nome real da sua coluna  OK, deu certo em 11-12-2023
df[idade_trat] = df[idade_trat].apply(lambda x: str(x).split()[0] if pd.notnull(x) else x)

# Normaliza a coluna removendo espaços e padronizando para minúsculas
df['Tipo de notificação'] = df['Tipo de notificação'].astype(str).str.strip().str.lower()

# --- FILTRO: remove "robô ok" e "SIM", mas mantém os vazios ---
def filtro_sem_robo(df):
    col = (
        df['inserido no SINAN']
        .fillna("")  # trata NaN como vazio
        .astype(str).str.strip().str.lower()
    )
    return ~col.isin(["robô ok", "robo ok", "sim"])

# Acidente de Trabalho sem "Robô Ok" e sem "SIM"
acidente_trabalho = df[
    (df['Tipo de notificação'] == "Acidente de Trabalho") &
    filtro_sem_robo(df)
].copy()

# Acidente Material Biológico sem "Robô Ok" e sem "SIM"
acidente_biologico = df[
    (df['Tipo de notificação'] == "Acidente Material Biológico") &
    filtro_sem_robo(df)
].copy()

# Transtorno Mental  sem "Robô Ok" e sem "SIM"
transtorno_mental = df[
    (df['Tipo de notificação'] == "transtorno mental") &
    filtro_sem_robo(df)
].copy()


# Criar nomes das novas planilhas com data atual
data_hoje = datetime.now().strftime('%Y%m%d')
nome_trabalho = f"Acidente_Trabalho_Grave_{data_hoje}.xlsx"
nome_biologico = f"Acidente_Material_Biologico_{data_hoje}.xlsx"
nome_mental = f"Transt_Mental_Relacionado_Trabalho_{data_hoje}.xlsx"


# Salvar arquivos Excel
acidente_trabalho.to_excel(nome_trabalho, index=False)
acidente_biologico.to_excel(nome_biologico, index=False)
transtorno_mental.to_excel(nome_mental, index=False)

print(f"Arquivos salvos:")
print(f"- {nome_trabalho}")
print(f"- {nome_biologico}")
print(f"- {nome_mental}")
