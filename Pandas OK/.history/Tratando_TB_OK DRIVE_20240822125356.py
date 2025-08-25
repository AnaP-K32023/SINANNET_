import pandas as pd 

tube_tratada = pd.read_excel("Tb_20casos_2024.xlsx")
tube_tratada.info()

# Aplicar o método .split()[0] em uma coluna específica
#id_unidade_notificadora = "Unidade Saúde (ou outra fonte notificadora)"  # Substitua pelo nome real da sua coluna
#tube_tratada[id_unidade_notificadora] = tube_tratada[id_unidade_notificadora].apply(lambda x: str(x).split()[0] if pd.notnull(x) else x)

print(tube_tratada.columns)

#print(tube_tratada.columns)

#Elimando colunas desnecessárias
#tube_tratada = tube_tratada.drop(["Unidade Saúde (ou outra fonte notificadora)", "Tipo Notificação", "Município Notificação", "UF Notificação", "Gestante",
# "Profissional", "CBO", "Distrito", "Geo Campo 1 - Unidade do Paciente", "Ponto de Referência", "Telefone 2", "País (se reside fora do Brasil)"], axis=1) #OK, o drop aconteceu mas nao salvou na planilha, nao salva? 
#Na TB deixo o cid para ver que ILTB nao foi digitado
tube_tratada = tube_tratada.drop(["Unidade Saúde (ou outra fonte notificadora)", "Tipo Notificação", "Município Notificação", "UF Notificação", "Gestante", "Profissional", "CBO", "Distrito"], axis=1, errors='ignore')

# Suponha que você tenha uma coluna chamada 'Municipio Residencia' no DataFrame tube_tratada deixar Municipio de residencia
#tube_tratada['Município Residência'] = tube_tratada['Município Residência'].str.extract(r'\)\s*(.*)')

# Suponha que você tenha uma coluna chamada 'logradouro' no DataFrame tube_tratada
#str.normalize('NFKD'): Isso normaliza a string, removendo acentos.
#str.encode('ascii', errors='ignore'): Converte a string para o formato ASCII, ignorando caracteres não ASCII.
#str.decode('utf-8'): Decodifica a string de volta para UTF-8.
#str.upper(): Converte todos os caracteres para maiúsculas.

#logradouro tratato com sucesso! em 11-12-2023
#tube_tratada['Logradouro'] = tube_tratada['Logradouro'].str.replace(r',[^,]+$', '', regex=True)
#tube_tratada['Logradouro'] = tube_tratada['Logradouro'].apply(lambda x: x.upper() if pd.notna(x) else x)
#tube_tratada['Logradouro'] = tube_tratada['Logradouro'].str.normalize('NFKD').str.encode('ascii', errors='ignore').str.decode('utf-8').str.upper()

#padroes_a_remover = r'\b(?:RUA|AVENIDA|AV\.|RUA R|RUA R\.|RUA SV|SERVIDAO|TRAVESSA|RODOVIA|RUA SERVIDAO|ROD\.|BECO|ESTRADA|RUA ESTRADA|SV|R|)\.?\b'
padroes_a_remover = r'\b(?:RUA|AVENIDA|AV|RUA R|RUA R|RUA SV|SERVIDAO|TRAVESSA|RODOVIA|SVD|RUA SERVIDAO|ROD|BECO|RUA R.|R_SVR.|ESTRADA|RUA ESTRADA|SV|R)\s*\.?\s*\b'
#tube_tratada['Logradouro'] = tube_tratada['Logradouro'].str.replace(padroes_a_remover, '', regex=True).str.strip() 
#tube_tratada['Logradouro'] = tube_tratada['Logradouro'].str.replace(padroes_a_remover, '', regex=True).str.strip()

# A expressão regular \D corresponde a todos os caracteres não numéricos. Portanto, df['Telefone'].str.replace(r'\D', '', regex=True)
#remove todos os caracteres não numéricos da coluna 'Telefone'.
#tube_tratada['Telefone 1'] = tube_tratada['Telefone 1'].str.replace(r'\D', '', regex=True)  #Ok, tratei e deu certo em 12/12/2023
#str[:2] extrai os dois primeiros caracteres da coluna 'Telefone 1' e os armazena em uma nova coluna chamada 'Dois_Primeiros_Numeros'.
#tube_tratada['DDD'] = tube_tratada['Telefone 1'].str[:2]
tube_tratada['DDD'] = tube_tratada['Telefone 1'].str[:5]
tube_tratada['DDD'] = tube_tratada['Telefone 1'].str.extract(r'\((\d{2})\)', expand=False)

tube_tratada['Telefone 1'] = tube_tratada['Telefone 1'].str.replace(r'\D', '', regex=True).str[2:]

idade_trat = "Idade"  # Substitua pelo nome real da sua coluna  OK, deu certo em 11-12-2023
tube_tratada[idade_trat] = tube_tratada[idade_trat].apply(lambda x: str(x).split()[0] if pd.notnull(x) else x)
# Salvar a planilha modificada    ---OK< deu certo em 06/12/2023 somente ID de Unidade de notificacao
tube_tratada.to_excel("TB_nov_23_tratada.xls", index=False, engine='openpyxl')  # Substitua pelo caminho desejado para salvar o arquivo

#ChatGPT em 11-12-2023 "Z201"
# Converter a coluna 'CID' para string, se necessário
tube_tratada['CID'] = tube_tratada['CID'].astype(str)
# remover uma coluna específica, pode usar o método drop:
# Certifique-se de que a coluna 'CID' existe no DataFrame
if 'CID' in tube_tratada.columns:
    # Use a notação correta para acessar a coluna 'CID'
    tube_sem_ILTB = tube_tratada[tube_tratada['CID'] != 'Z201']
else:
    print("A coluna 'CID' não existe no DataFrame.")

tube_sem_ILTB.to_excel("TB_isa_sem ILTB.xls", index=False, engine= "openpyxl") #OK, deu certo en 11-12-2023

