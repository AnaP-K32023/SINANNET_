import pandas as pd
from datetime import datetime
import os
import unicodedata

# Configura caminhos base
PASTA_ATUAL = os.path.dirname(os.path.abspath(__file__))
CAMINHO_EXCEL = os.path.join(PASTA_ATUAL, "Celk 2025.xlsx")
PASTA_OUTPUT = os.path.join(PASTA_ATUAL, "output")
os.makedirs(PASTA_OUTPUT, exist_ok=True)

# Verifica se o Excel existe
if not os.path.exists(CAMINHO_EXCEL):
    print(f"ERRO: Arquivo não encontrado: {CAMINHO_EXCEL}")
    input("Pressione Enter para sair...")
    exit()

# Carrega o Excel
df = pd.read_excel(CAMINHO_EXCEL, engine='openpyxl')

# Remove linhas totalmente em branco
df = df.dropna(how="all")

# Converter colunas de data
for col in ["Data Notificação", "Data Primeiros Sintomas", "Data Nascimento"]:
    df[col] = pd.to_datetime(df[col], errors="coerce").dt.strftime('%d/%m/%Y')

# Resetar índice
df = df.reset_index(drop=True)

# MANTER APENAS COLUNAS ÚTEIS
colunas_uteis = [
    'Nº','Agravo/Doença','Cid','Data Notificação',
    'Unidade Saúde (ou outra fonte notificadora)','Data Primeiros Sintomas',
    'Nome Paciente','Data Nascimento','Idade','Sexo','Gestante','Raça/Cor',
    'Escolaridade','Nome Mãe','Município Residência','UF Residência',
    'Bairro','Logradouro','Número','Complemento','CEP','Telefone 1',
    'Tipo de notificação','inserido no SINAN'
]
df = df[colunas_uteis]

# Normalizar "Unidade Saúde"
df['Unidade Saúde (ou outra fonte notificadora)'] = (
    df['Unidade Saúde (ou outra fonte notificadora)']
    .apply(lambda x: str(x).split()[0] if pd.notnull(x) else x)
)

# Tratar Município
df['Município Residência'] = df['Município Residência'].str.extract(r'\)\s*(.*)')

# Tratar logradouro
df['Logradouro'] = (
    df['Logradouro']
    .str.replace(r',[^,]+$', '', regex=True)
    .str.normalize('NFKD').str.encode('ascii', errors='ignore').str.decode('utf-8').str.upper()
)
padroes_a_remover = r'\b(?:RUA|AVENIDA|AV|RUA R|RUA SV|SERVIDAO|SERV\.|TRAVESSA|RODOVIA|ROD|BECO|R SVR\.|ESTRADA|SV|TV|R)\s*\.?\s*\b'
df['Logradouro'] = df['Logradouro'].str.replace(padroes_a_remover, '', regex=True).str.strip()

# Telefone: só números
df['Telefone 1'] = df['Telefone 1'].str.replace(r'\D', '', regex=True)
df['DDD'] = df['Telefone 1'].str[:2]
df['Telefone 1'] = df['Telefone 1'].str[2:]

# Idade: pega só o número
df['Idade'] = df['Idade'].apply(lambda x: str(x).split()[0] if pd.notnull(x) else x)

# Normaliza coluna "Tipo de notificação"
def normalizar_texto(txt):
    if pd.isna(txt): 
        return ""
    txt = str(txt).strip().lower()
    txt = ''.join(c for c in unicodedata.normalize('NFKD', txt) if not unicodedata.combining(c))
    return txt

df['Tipo de notificação'] = df['Tipo de notificação'].apply(normalizar_texto)

# Filtro: remover "robô ok", "robo ok", "sim"
def filtro_sem_robo(df):
    col = df['inserido no SINAN'].fillna("").astype(str).str.strip().str.lower()
    return ~col.isin(["robô ok", "robo ok", "sim"])

# ---- APLICA FILTROS ----
acidente_trabalho = df[
    df['Tipo de notificação'].str.contains(r"acidente(?: de)? trabalho(?: grave)?", na=False, regex=True) &
    filtro_sem_robo(df)
].copy()


acidente_biologico = df[
    (df['Tipo de notificação'] == "acidente material biologico") & filtro_sem_robo(df)
].copy()

transtorno_mental = df[
    (df['Tipo de notificação'].str.contains("transt", na=False)) &
    (df['Tipo de notificação'].str.contains("mental", na=False)) &
    filtro_sem_robo(df)
].copy()

# ---- SALVA ARQUIVOS ----
data_hoje = datetime.now().strftime('%Y%m%d')
acidente_trabalho.to_excel(os.path.join(PASTA_OUTPUT, f"Acidente_Trabalho_Grave_{data_hoje}.xlsx"), index=False)
acidente_biologico.to_excel(os.path.join(PASTA_OUTPUT, f"Acidente_Material_Biologico_{data_hoje}.xlsx"), index=False)
transtorno_mental.to_excel(os.path.join(PASTA_OUTPUT, f"Transtorno_Mental_Relacionado_Trabalho_{data_hoje}.xlsx"), index=False)

print("Arquivos salvos em:", PASTA_OUTPUT)
