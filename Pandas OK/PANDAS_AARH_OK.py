import pandas as pd 


aarh_tratada2 = pd.read_excel("Aarh_nov_23.xls")
aarh_tratada2.info()

colunas_consideradas = ["Nome Paciente", "Data Nascimento", "Nome Mãe"]  #OK, deu certo! em 30-11-2023
aarh_tratada2 = aarh_tratada2.drop_duplicates(subset=colunas_consideradas)



# Aplicar o método .split()[0] em uma coluna específica
id_unidade_notificadora = "Unidade Saúde (ou outra fonte notificadora)"  # Substitua pelo nome real da sua coluna
aarh_tratada2[id_unidade_notificadora] = aarh_tratada2[id_unidade_notificadora].apply(lambda x: str(x).split()[0] if pd.notnull(x) else x)


#Elimando colunas desnecessárias
aarh_tratada2 = aarh_tratada2.drop(["Tipo Notificação", "Município Notificação", "UF Notificação", "Gestante",
 "Profissional", "CBO", "CID", "Número CNS", "Distrito", "Geo Campo 1 - Unidade do Paciente", "Ponto de Referência", "Telefone 2", "País (se reside fora do Brasil)"], axis=1) #OK, o drop aconteceu mas nao salvou na planilha, nao salva? 
#Na TB deixo o cid para ver que ILTB nao foi digitado

# Suponha que você tenha uma coluna chamada 'Municipio Residencia' no DataFrame tube_tratada deixar Municipio de residencia
aarh_tratada2['Município Residência'] = aarh_tratada2['Município Residência'].str.extract(r'\)\s*(.*)')

# Suponha que você tenha uma coluna chamada 'logradouro' no DataFrame tube_tratada
#str.normalize('NFKD'): Isso normaliza a string, removendo acentos.
#str.encode('ascii', errors='ignore'): Converte a string para o formato ASCII, ignorando caracteres não ASCII.
#str.decode('utf-8'): Decodifica a string de volta para UTF-8.
#str.upper(): Converte todos os caracteres para maiúsculas.

#logradouro tratato com sucesso! em 11-12-2023
aarh_tratada2['Logradouro'] = aarh_tratada2['Logradouro'].str.replace(r',[^,]+$', '', regex=True)
#tube_tratada['Logradouro'] = tube_tratada['Logradouro'].apply(lambda x: x.upper() if pd.notna(x) else x)
aarh_tratada2['Logradouro'] = aarh_tratada2['Logradouro'].str.normalize('NFKD').str.encode('ascii', errors='ignore').str.decode('utf-8').str.upper()

#padroes_a_remover = r'\b(?:RUA|AVENIDA|AV\.|RUA R|RUA R\.|RUA SV|SERVIDAO|TRAVESSA|RODOVIA|RUA SERVIDAO|ROD\.|BECO|ESTRADA|RUA ESTRADA|SV|R|)\.?\b'
padroes_a_remover = r'\b(?:RUA|AVENIDA|AV|RUA R|RUA R|RUA SV|SERVIDAO|TRAVESSA|RODOVIA|RUA SERVIDAO|ROD|R_SVR.|BECO|R SVR.|RUA R.|ESTRADA|RUA ESTRADA|SVD|SV|TV|R)\s*\.?\s*\b'
aarh_tratada2['Logradouro'] = aarh_tratada2['Logradouro'].str.replace(padroes_a_remover, '', regex=True).str.strip() 
#tube_tratada['Logradouro'] = tube_tratada['Logradouro'].str.replace(padroes_a_remover, '', regex=True).str.strip()

# A expressão regular \D corresponde a todos os caracteres não numéricos. Portanto, df['Telefone'].str.replace(r'\D', '', regex=True)
#remove todos os caracteres não numéricos da coluna 'Telefone'.
#aarh_tratada2['Telefone 1'] = aarh_tratada2['Telefone 1'].str.replace(r'\D', '', regex=True)  #Ok, tratei e deu certo em 12/12/2023, aqui o DDD fica jutno com 
#o telefone

#str[:2] extrai os dois primeiros caracteres da coluna 'Telefone 1' e os armazena em uma nova coluna chamada 'Dois_Primeiros_Numeros'.
#aarh_tratada2['DDD'] = aarh_tratada2['Telefone 1'].str[:2]
aarh_tratada2['DDD'] = aarh_tratada2['Telefone 1'].str.extract(r'\((\d{2})\)', expand=False)

aarh_tratada2['Telefone 1'] = aarh_tratada2['Telefone 1'].str.replace(r'\D', '', regex=True).str[2:]



idade_trat = "Idade"  # Substitua pelo nome real da sua coluna  OK, deu certo em 11-12-2023
aarh_tratada2[idade_trat] = aarh_tratada2[idade_trat].apply(lambda x: str(x).split()[0] if pd.notnull(x) else x)
# Salvar a planilha modificada    ---OK< deu certo em 06/12/2023 somente ID de Unidade de notificacao
#aarh_tratada.to_excel("TB_01 a 8_12_23_tratado.xls", index=False, engine='openpyxl')  # Substitua pelo caminho desejado para salvar o arquivo
#print(aarh_tratada)


aarh_tratada2.to_excel("aarh_tradada2.xls", index=False, engine= "openpyxl") #OK, deu certo en 11-12-2023

