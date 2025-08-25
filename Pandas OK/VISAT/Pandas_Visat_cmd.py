import pandas as pd
from datetime import datetime
import os

# Carregar a planilha xlsx (primeira aba)
#df = pd.read_excel("Celk 2025.xlsx")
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

# Aplica formatação para mostrar todas as colunas (opcional)
#styled_df = df.style.hide(axis='index').set_properties(**{'visibility': 'visible'})

# MANTER APENAS COLUNAS ÚTEIS (AJUSTE ESTA LISTA)
colunas_uteis = ['Nº', 'Agravo/Doença', 'Cid','Data Notificação','Unidade Saúde (ou outra fonte notificadora)','Data Primeiros Sintomas',
                 'Nome Paciente','Data Nascimento','Idade','Sexo', 'Gestante', 'Raça/Cor','Escolaridade','Nome Mãe',
                 'Município Residência', 'UF Residência', 'Bairro', 'Logradouro', 'Número','Complemento', 'CEP','Telefone 1',
                 'Tipo de notificação','inserido no SINAN'] 
df = df[colunas_uteis]


# Aplicar o método .split()[0] em uma coluna específica
#id_unidade_notificadora = "Unidade Saúde (ou outra fonte notificadora)"  # Substitua pelo nome real da sua coluna
df['Unidade Saúde (ou outra fonte notificadora)'] = df['Unidade Saúde (ou outra fonte notificadora)'].apply(lambda x: str(x).split()[0] if pd.notnull(x) else x)


# Suponha que você tenha uma coluna chamada 'Municipio Residencia' no DataFrame tube_tratada deixar Municipio de residencia
df['Município Residência'] = df['Município Residência'].str.extract(r'\)\s*(.*)')

#logradouro tratato com sucesso! em 11-12-2023
df['Logradouro'] = df['Logradouro'].str.replace(r',[^,]+$', '', regex=True)
#tube_tratada['Logradouro'] = tube_tratada['Logradouro'].apply(lambda x: x.upper() if pd.notna(x) else x)
df['Logradouro'] = df['Logradouro'].str.normalize('NFKD').str.encode('ascii', errors='ignore').str.decode('utf-8').str.upper()

#padroes_a_remover = r'\b(?:RUA|AVENIDA|AV\.|RUA R|RUA R\.|RUA SV|SERVIDAO|TRAVESSA|RODOVIA|RUA SERVIDAO|ROD\.|BECO|ESTRADA|RUA ESTRADA|SV|R|)\.?\b'
padroes_a_remover = r'\b(?:RUA|AVENIDA|AV|RUA R|RUA R|RUA SV|SERVIDAO|SERV.|TRAVESSA|RODOVIA|RUA SERVIDAO|ROD|BECO|R SVR.|ESTRADA|RUA ESTRADA|SV|TV|R)\s*\.?\s*\b'
df['Logradouro'] = df['Logradouro'].str.replace(padroes_a_remover, '', regex=True).str.strip() 
#tube_tratada['Logradouro'] = tube_tratada['Logradouro'].str.replace(padroes_a_remover, '', regex=True).str.strip()

# A expressão regular \D corresponde a todos os caracteres não numéricos. Portanto, df['Telefone'].str.replace(r'\D', '', regex=True)
#remove todos os caracteres não numéricos da coluna 'Telefone'.
df['Telefone 1'] = df['Telefone 1'].str.replace(r'\D', '', regex=True)  #REMOVE OS CARACTERES NAO NUMERICOS DEIXANDO APENAS DIGITOS
df['DDD'] = df['Telefone 1'].str[:2] #EXTRAI O DDD
df['Telefone 1'] = df['Telefone 1'].str[2:] #DEIXA SOMENTE DOS NUMEROS SEM O DDD
idade_trat = "Idade"  # Substitua pelo nome real da sua coluna  OK, deu certo em 11-12-2023
df[idade_trat] = df[idade_trat].apply(lambda x: str(x).split()[0] if pd.notnull(x) else x)
# Salvar a planilha modificada    ---OK< deu certo em 06/12/2023 somente ID de Unidade de notificacao
#aarh_tratada.to_excel("TB_01 a 8_12_23_tratado.xls", index=False, engine='openpyxl')  # Substitua pelo caminho desejado para salvar o arquivo
#print(aarh_tratada)
# Filtrar Acidente de Trabalho
#acidente_trabalho = df[df['Tipo de notificação'] == "Acidente de Trabalho"].copy()

# Filtrar Acidente Material Biológico
#acidente_biologico = df[df['Tipo de notificação'] == "Acidente Material Biológico"].copy()
# Filtro combinado: remove "robô ok" e seleciona tipo de notificação
def filtro_sem_robo(df):
    return ~df['inserido no SINAN'].astype(str).str.strip().str.lower().str.contains('robô ok')

# Acidente de Trabalho sem "robô ok"
acidente_trabalho = df[
    (df['Tipo de notificação'] == "Acidente de Trabalho") &
    filtro_sem_robo(df)
].copy()

# Acidente Material Biológico sem "robô ok"
acidente_biologico = df[
    (df['Tipo de notificação'] == "Acidente Material Biológico") &
    filtro_sem_robo(df)
].copy()


# Garante que os DataFrames filtrados são cópias independentes
acidente_trabalho = df.loc[df['Tipo de notificação'] == "Acidente de Trabalho Grave"].copy()
acidente_biologico = df.loc[df['Tipo de notificação'] == "Acidente Material Biológico"].copy()

# Salva os arquivos na pasta de output
data_hoje = datetime.now().strftime('%Y%m%d')
acidente_trabalho.to_excel(os.path.join(PASTA_OUTPUT, f"Acidente Trabalho Grave{data_hoje}.xlsx"), index=False)
acidente_biologico.to_excel(os.path.join(PASTA_OUTPUT, f"Acidente Material Biologico_{data_hoje}.xlsx"), index=False)

print("Processamento concluído! Arquivos salvos em:")
print(f"- {PASTA_OUTPUT}")


