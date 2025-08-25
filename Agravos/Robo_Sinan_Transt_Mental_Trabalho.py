import pyautogui
import pandas as pd
import time
import pyperclip   
import datetime  
import os 
from datetime import datetime


# Caminho da pasta onde estão os arquivos
pasta = r"Z:\VIG. SAUDE\Visat\SINANNET_Visat\Transtorno Mental Relacionado Trabalho"

# Data de hoje no formato YYYYMMDD
data_hoje = datetime.now().strftime("%Y%m%d")

# Listar arquivos que começam com "Acidente_Material_" e terminam com ".xlsx"
arquivos_xlsx = [f for f in os.listdir(pasta) 
                 if f.startswith("Transt_Mental_") and f.endswith(".xlsx")]

# Filtrar arquivos com a data de hoje
arquivos_hoje = [f for f in arquivos_xlsx if data_hoje in f]

if len(arquivos_hoje) == 0:
    raise FileNotFoundError(f"Nenhum arquivo encontrado para hoje ({data_hoje})!")
elif len(arquivos_hoje) > 1:
    raise FileExistsError(f"Mais de um arquivo encontrado para hoje ({data_hoje}): {arquivos_hoje}")

# Carregar o arquivo automaticamente
caminho_arquivo = os.path.join(pasta, arquivos_hoje[0])
df = pd.read_excel(caminho_arquivo)

print(f"Arquivo carregado automaticamente: {arquivos_hoje[0]}")


pyautogui.PAUSE = 1

def normalizar_data_nascimento(data_input, indice_linha):
    """Converte data para dd/mm/yyyy e retorna None se inválida"""
    try:
        # Verifica valores vazios/nulos
        if pd.isna(data_input) or data_input in ['', None, 'NaT', 'nan']:
            return None
        
        # Se já estiver no formato dd/mm/yyyy
        if isinstance(data_input, str) and len(data_input.split('/')[-1]) == 4:
            return data_input
        
        # Conversão de dd/mm/yy para dd/mm/yyyy
        if isinstance(data_input, str):
            data_obj = datetime.strptime(data_input, '%d/%m/%y')
            return data_obj.strftime('%d/%m/%Y')
        
        # Se for objeto datetime/Timestamp
        return data_input.strftime('%d/%m/%Y')
        
    except Exception as e:
        print(f"* Aviso: Data inválida no índice {indice_linha} - Valor: {data_input}")
        return None

# Função calcular_idade corrigida (adicione no início do script)
def calcular_idade(data_nascimento_str, data_referencia=None):
    """Calcula idade a partir de string de data (dd/mm/yyyy)"""
    if data_referencia is None:
        data_referencia = datetime.now()
    
    try:
        data_nasc = datetime.strptime(data_nascimento_str, '%d/%m/%Y')
        idade = data_referencia.year - data_nasc.year
        if (data_referencia.month, data_referencia.day) < (data_nasc.month, data_nasc.day):
            idade -= 1
        return idade
    except:
        return None  # Retorna None se não conseguir calcular


df.info()

num_linhas =len(df)               

indice_linha = 0                  

#n_not = df.iloc[indice_linha, 0]    
#print(n_not)
#n_not = str(n_not)
d_not = df.iloc[indice_linha, 3]   
print(d_not)  
d_not = str(d_not)
id_unidade = df.iloc[indice_linha, 4] 
id_unidade = str(id_unidade) #estava assim em 08-01-2024
d_diag = df.iloc[indice_linha, 5]  
print(d_diag)
d_diag = str(d_diag)
raca = df.iloc[indice_linha, 11] 
print(raca)
raca = str(raca)
nome_pcte = df.iloc[indice_linha, 6]  
print(nome_pcte)
nome_pcte = str(nome_pcte)
sexo = df.iloc[indice_linha, 9] 
sexo = sexo.upper()                              #nao funciona o "feminino"
sexo= str(sexo)
print(sexo)

MASCULINO = "M"

FEMININO =  "F"

escol = df.iloc[indice_linha, 12]       
print(escol)
escol = str(escol)
nome_mae = df.iloc[indice_linha, 13] 
print(nome_mae)
nome_mae = str(nome_mae)
uf_muni_res = df.iloc[indice_linha, 15] 
print(uf_muni_res)
uf_muni_res = str(uf_muni_res)
muni_res = df.iloc[indice_linha, 14] 
print(muni_res)
muni_res = str(muni_res)   
bairro = df.iloc[indice_linha, 16]   
bairro = bairro.upper()
print(bairro)

bairro = str(bairro)
logradouro = df.iloc[indice_linha, 17] 
print(logradouro)
logradouro = str(logradouro)
numero = df.iloc[indice_linha, 18] 
print(numero)
numero = str(numero)
complemento = df.iloc[indice_linha, 19]  
print(complemento)
complemento = str(complemento)
cep = df.iloc[indice_linha, 20] 
print(cep)
cep = str(cep)
ddd = df.iloc[indice_linha, 24]
print(ddd)
ddd = str(ddd)
telefone = df.iloc[indice_linha, 21] 
print(telefone)
telefone = str(telefone)
pyautogui.PAUSE= 1 #0.5 deu erro alguma vez 1.5 deu certo



def check_image_exists(image_path):
    if not os.path.isfile(image_path):
        print(f"Erro: Arquivo de imagem '{image_path}' não encontrado.")
        return False
    return True


#def wait_and_click(image, timeout=10):
#    if not check_image_exists(image):
#        return False
def wait_and_click(image, timeout=30, confidence=0.8):
    """Versão mais robusta da função"""
    start_time = time.time()
    while time.time() - start_time < timeout:
        try:
            location = pyautogui.locateCenterOnScreen(image, confidence=confidence)
            if location:
                pyautogui.click(location)
                time.sleep(1)  # Pequena pausa após o clique
                return True
        except pyautogui.ImageNotFoundException:
            pass
        time.sleep(1)  # Verifica a cada segundo
    print(f"Erro: Imagem '{image}' não encontrada após {timeout} segundos")
    return False   
        


    timeout_start = time.time()
    while time.time() < timeout_start + timeout:
        try:
            x, y = pyautogui.locateCenterOnScreen(image, confidence=0.9)
            pyautogui.click(x, y)
            return True
        except TypeError:
            time.sleep(0.5)
    return False

def verify_click(image, timeout=5):
    timeout_start = time.time()
    while time.time() < timeout_start + timeout:
        if pyautogui.locateOnScreen(image, confidence=0.9):
            return True
        time.sleep(0.5)
    return False

def check_for_notifications(notification_images):
    for image in notification_images:
        if pyautogui.locateOnScreen(image, confidence=0.9):
            print(f"Notificação encontrada: {image}")
            return image
    return None


def clicar_na_subimagem(subimagem):
    localizacao_subimagem = pyautogui.locateOnScreen(subimagem, confidence=0.7)
    if localizacao_subimagem:
        centro_subimagem = pyautogui.center(localizacao_subimagem)
        pyautogui.click(centro_subimagem)
        time.sleep(2)
        print(f"Clicado na subimagem {subimagem} em {centro_subimagem}")
    else:
        print(f"Subimagem {subimagem} não encontrada.")
        

def pop_up_final(subimagem1, subimagem2, subimagem3):
    # Função auxiliar para clicar na subimagem


    # Verifica e clica em cada subimagem, se presente
    clicar_na_subimagem(subimagem1)
    time.sleep(1)
    clicar_na_subimagem(subimagem2)
    time.sleep(1)
    clicar_na_subimagem(subimagem3)
                        
    time.sleep(1)
    #clicar_na_subimagem(subimagem4)
# Exemplo de como você pode chamar essa função no loop for

# Defina os caminhos para suas imagens
imagem1 = 'Gravacao_notif_ok.png'
imagem2 = 'Gravacao_invest_ok.png'
imagem3 = 'Incluir_nova_not.png'
#imagem4 = "possivel_duplicidade.png"
# Defina os caminhos para suas subimagens
subimagem1 = 'OK.png'
subimagem2 = 'OK.png'
subimagem3 = 'sim.png'
#subimagem4 = "OK.png"


def main():
    pyautogui.press("win")
    pyautogui.write("sinanNet")
    pyautogui.press("enter")

    if not wait_and_click("SINAN_usuario.png"):
        print("Falha ao encontrar a imagem SINAN_usuario.")
        return

    pyautogui.write("") #colocar login
    #pyautogui.click(x=903, y=645)
    #pyautogui.write("090951")
    #pyautogui.click(x=1063, y=642)

    if not wait_and_click("SINAN_senha.png"):
        print("Falha ao encontrar a imagem SINAN_senha.")
        return
    pyautogui.write("")#colocar senha
    

    if not wait_and_click("Confirmar.png"):
        print("Falha ao encontrar a imagem Confirmar.")
        return


    if not wait_and_click("notificacao_indiv.png"):
        print("Falha ao encontrar a imagem Confirmar.")
        return


    #pyautogui.click(x=477, y=230)
    pyautogui.write("transtorno mental") #Transtorno mental relacionado ao trabalho"
    time.sleep(0.2)
    pyautogui.press("enter", presses=2)
    time.sleep(0.2)
  
  
      
    image_path = "n_notificacao.png"
    if not os.path.exists(image_path):
        print(f"ERRO: Arquivo {image_path} não encontrado!")
        exit()

    if not wait_and_click(image_path):
        print("Falha ao encontrar a imagem nº_notificacao.")
        return
        
if __name__ == "__main__":
    main()
indices_com_erros =[]    

for indice_linha in range(len(df)):  # loop sobre o número total de linhas do DataFrame
    print(f"Indice_linha_atual: {indice_linha}")
     # Acessar os dados da linha atual no loop
    dados_linha = df.loc[indice_linha]
    
    # Após o bloco try-except, incremente o índice de linha e aguarde um tempo
    #indice_linha += 1
    #indice_linha = 0 (ele so fica na nesse indice)
    time.sleep(0.2) 


    #data = df.iloc[indice_linha, 6 ] #coluna data de nascimento
    #print(data)
    #data = str(data)
    
    data_nascimento = df.iloc[indice_linha, 7]  # Substitua X pelo índice correto
    #data_normalizada = normalizar_data_nascimento(data_nascimento, indice_linha)
    data_normalizada = df.iloc[indice_linha, 7]
    
    
    if data_normalizada is None:
        indices_com_erros.append(indice_linha)
        continue  # Pula para a próxima iteração do loop
    
    
    idade = df.iloc[indice_linha, 8] 
   # Verificação e conversão segura
    if pd.isna(idade):  # Se for NaN
        idade = None
    elif isinstance(idade, str):
        if '/' in idade:  # Se for uma data no formato string
        # Primeiro normaliza a data (caso esteja em formato dd/mm/yy)
            if len(idade.split('/')[-1]) == 2:  # Se ano com 2 dígitos
                dia, mes, ano = idade.split('/')
                idade = f"{dia}/{mes}/19{ano}" if int(ano) > 23 else f"{dia}/{mes}/20{ano}"
            idade = calcular_idade(idade)
        else:  # Se for string mas não é data
            try:
                idade = int(float(idade))  # Converte strings numéricas
            except:
                idade = None
    else:  # Se for numérico (int, float)
        try:
            idade = int(float(idade)) if not pd.isna(idade) else 0
        except:
            idade = None
     
    # Garante um valor padrão se for None
    idade_final = idade if idade is not None else 0  # Ou outro valor padrão  
    # Ao usar no pyautogui:
    #pyautogui.write(str(idade_final)) SUGESTAO DE SANAR O PROBLEMA DO 36
    
    
    data_atual = datetime.now()    # Definir data_atual dentro do loop para evitar mistura de dados
    
    #data_normalizada = normalizar_data_nascimento(data, idade, data_atual)  # Normalizar a data de nascimento
    #data_normalizada = calcular_idade(data, idade)  # Normalizar a data de nascimento
    #data_normalizada = normalizar_data_nascimento(data_nascimento, indice_linha)
    print(data_normalizada)

    n_not = df.iloc[indice_linha, 0]      #localiza o numero da notificacao e digita no SINAN
    n_not = str(df.iloc[indice_linha, 0])      #localiza o numero da notificacao e digita no SINAN
    print(f"Número da notificação atual: {n_not}")
    #time.sleep(0.2)

    pyautogui.write(n_not) 

    pyautogui.press("tab") 
    
    
    d_not = str(df.iloc[indice_linha, 3])                              #localiza a data da notificacao e digita no SINAN
    print(f"Data da notificação atual: {d_not}")

    pyautogui.write(d_not)   #09-11 OK

    pyautogui.press("tab",presses=4) #tava 3 para campo 6(Unidade de saude) mudei em 08/01/2024


    id_unidade = df.iloc[indice_linha, 4] 


    def corrigir_numeros(numero):
        numero_str = str(numero)

        if len(numero_str) < 7:
            zeros_faltantes = 7 - len(numero_str)
            numero_corrigido = '0' * zeros_faltantes + numero_str
            return numero_corrigido
        elif len(numero_str) > 7:
            numero_corrigido = numero_str[:7]
            return numero_corrigido
        else:
            return numero_str

    # Exemplo de uso:
    numero_original = id_unidade
    numero_corrigido = corrigir_numeros(numero_original)
    print(f"Número original: {numero_original}")
    print(f"Número corrigido: {numero_corrigido}")

#id_unidade = str(id_unidade).zfill(7)    #mudei em 08-1-2024 , teste: tirei la de cima na linha comentada
#pyautogui.write((id_unidade))
    pyautogui.write(numero_corrigido)
    pyautogui.press("tab")


    d_diag = str(df.iloc[indice_linha, 5])                          #localiza a data de duagn e digita no SINAN
    print(f"Data do dignostico atual: {d_diag}")
#time.sleep(0.2)                                                 #exemplo ChapGPT While em 27/11/2023

    pyautogui.write(d_diag)  #09-11 OK

    pyautogui.press("tab") 



    nome_pcte = str(df.iloc[indice_linha, 6])                            #localiza o nome do paciente e digita no SINAN
    print(f"Nome do paciente atual: {nome_pcte}")
    #time.sleep(0.2)                                                       #exemplo ChapGPT While em 27/11/2023

    pyautogui.write(nome_pcte)  #09-11 OK

    pyautogui.press("tab")

    pyautogui.write(data_normalizada)
    print(f"Data de nascimento normalizada: {data_normalizada}")
    pyautogui.press("tab")

    sexo = str(df.iloc[indice_linha, 9]).upper()                               #exemplo ChapGPT While em 27/11/2023
    #idade = int(df.iloc[indice_linha, 8])
    idade = (df.iloc[indice_linha, 8])

    if sexo == "MASCULINO":   #09-11 OK coloquei aspas em ambos os sexos
        pyautogui.write("M")     #TESTEI EM 06/02/2024 SEM SUCESSO. ELE NAO ESCREVE SEXO "M"
    elif sexo == "FEMININO":         #FEITO EM 02/02/2024
        pyautogui.write("F")
        print("o robô inseriu F")       #FEITO EM 02/02/2024 FLORIANOPOLIS
        if idade >= 11:     
            print("O caso é uma mulher maior de 11 anos")           #FEITO EM 02/02/2024
            pyautogui.press("tab") #FEITO EM 02/02/2024
            pyautogui.write("5")   #FEITO EM 02/02/2024    #deu erro, em 27/02/24 colocou 5
            print("O robô diz que inseriu 5, ou seja, nao é gestante")
        elif sexo == "FEMININO" and idade < 11:
            print("A idade é menor que 11 anos.")  #FEITO EM 02/02/2024
    else:
        print("O sexo não é feminino.")  



    pyautogui.press("tab")

    raca = str(df.iloc[indice_linha, 11])                                 #exemplo ChapGPT While em 27/11/2023
    print(f"A raça atual: {raca}")

    if raca == "( 1 ) Branca":    #Raça/cor   ( 1 ) Branca  #retirei um tab     #09-11 OK

        pyautogui.write("1")

    elif raca == "( 2 ) Preta":

        pyautogui.write("2")   

    elif raca == "( 4 ) Amarela":

        pyautogui.write("3")

    elif raca == "( 3 ) Parda":

        pyautogui.write("4")

    elif raca == "( 5 ) Indigena":

        pyautogui.write("5")             

    else:

        pyautogui.write("9")  #ignorado


    idade = int(df.iloc[indice_linha, 8])
    escol = str(df.iloc[indice_linha, 10]) 
    
    print("Verificando idade...")

    if idade >= 7:
        print("Idade maior ou igual a 7 anos")
        pyautogui.press("tab")
                                    #exemplo ChapGPT While em 27/11/2023
        if escol == "Nenhum":

            pyautogui.write("9")  #ignorado

        elif escol == "Alfabetização para Adultos (Mobral, etc)":

            pyautogui.write("1") #1ª a 4ª série incompleta do EF

        elif escol == "Creche":

            pyautogui.write("0") #Analfabeto    

        elif escol == "Pré-escola (exceto CA)":

            pyautogui.write("0") #Analfabeto  

        elif escol == "Classe Alfabetizada - CA":

            pyautogui.write("0") #Analfabeto

        elif escol == "Ensino Fundamental 1º a 4º séries":

            pyautogui.write("1") #1ª a 4ª série incompleta do EF

        elif escol == "Ensino fundamental 5º a 8º séries":

            pyautogui.write("3") #5ª a 8ª série incompleta do EF

        elif escol == "Ensino Fundamental EJA - séries iniciais (Supletivo 1º a 4º)":

            pyautogui.write("1") #1ª a 4ª série incompleta do EF

        elif escol == "Ensino Fundamental EJA - séries finais (Supletivo 5º a 8º)":

            pyautogui.write("3") #5ª a 8ª série incompleta do EF

        elif escol == "Ensino Fundamental Completo":

            pyautogui.write("4") #Ensino Fundamental Completo

        elif escol == "Ensino Fundamental Especia":

            pyautogui.write("4") #Ensino Fundamental Completo

        elif escol == "Ensino Médio, Médio 2º Ciclo (Científico, Técnico e etc)":

            pyautogui.write("6")  #Ensino Medio Completo    

        elif escol == "Ensino Médio Especial":

            pyautogui.write("6")  #Ensino Medio Completo

        elif escol == "Ensino Médio EJA (Supletivo)":

            pyautogui.write("6")  #Ensino Medio Completo 

        elif escol == "Superior, Aperfeiçoamento, Especialização, Mestrado, Doutorado":

            pyautogui.write("8") # Educação Superior Completa

        else:

            pyautogui.write("9")  #celulas vazias  
        
        pyautogui.press("enter", presses=2)
        #pyautogui.press("tab")
        print("Aqui ele clicou em dois enter(es) no campo MAIOR ou igual a 7 anos")
     
    elif idade <= 7:
        print("A idade menos ou igual a 7 anos")
       
        #pyautogui.press("enter", presses=)
        pyautogui.press("enter" , presses=2)
        print("Aqui ele clicou em dois enter(es) no campo MENOR opu igual a 7 anos")
        #FEITO EM 02/02/2024 E ENTAO ELE VAI PULAR PARA O NOME DA MAE        
    
    
    
    nome_mae = str(df.iloc[indice_linha, 13])                             #exemplo ChapGPT While em 27/11/2023
    print(f"O nome da mãe atual: {nome_mae}")
#time.sleep(0.2)

    pyautogui.write(nome_mae)    #09-11 OK

    pyautogui.press("tab")


    uf_muni_res = str(df.iloc[indice_linha, 15])    
    print(f"UF município de residência atual: {uf_muni_res}")                      #exemplo ChapGPT While em 27/11/2023
    # Escrever a UF do município de residência atual

    pyautogui.write(uf_muni_res) 
    pyautogui.press("tab")
    # Obter o nome do município de residência
    muni_res = str(df.iloc[indice_linha, 14])
    
    # Se o município de residência não for "FLORIANOPOLIS"
    if muni_res != "FLORIANOPOLIS":
        # Escrever o nome do município de residência
        pyautogui.write(muni_res)
        pyautogui.press("tab", presses=2)
            
        # Obter o bairro
        bairro = str(df.iloc[indice_linha, 16]) 
        pyautogui.write(bairro)
        try: 
          pyautogui.press("tab")
          pyautogui.press("enter")
        finally:
            pass
        # Pressionar "tab" novamente
        pyautogui.press("tab")  
        

        #pyautogui.press("enter")
        #JARDIM ATLNTICO    pyautogui.press("tab")
    
    elif muni_res == "FLORIANOPOLIS":
        pyautogui.write(muni_res)
        pyautogui.press("tab", presses=2)
        
        bairro = str(df.iloc[indice_linha, 16])                               #exemplo ChapGPT While em 27/11/2023
        print(f"Bairro atual: {bairro}")
        if bairro == "CAIEIRA DA BARRA DO SUL" or bairro == "CAEIRA DA BARRA DO SUL" or bairro == "CAIEIRA BARRA SUL":                           

            pyautogui.write("CAEIRA DA BARRA DO SUL")

        elif "CANTO" in bairro and "CONTINENTE" in bairro:                               

            pyautogui.write("CANTO")

        elif bairro == "CAPIVARI":                                         #5  COLOCAR CAPIVARI NAS OBSERVACOES

            pyautogui.write("INGLESES")

        elif bairro == "MONTE SERRAT":                                     
                    
            pyautogui.write("MONT SERRAT")

        elif bairro == "FATIMA":                                          

            pyautogui.write("ESTREITO")

        elif bairro == "INGLESES SANTINHO":                                

            pyautogui.write("INGLESES")

        elif bairro == "INGLESES DO RIO VERMELHO":                         

            pyautogui.write("INGLESES")

        elif bairro == "INGLESES DO RIO VER":                             

            pyautogui.write("INGLESES")

        elif bairro == "JARDIM ATLANTICA":                                 

            pyautogui.write("JARDIM ATLANTICO")

        elif bairro == "JD ATLANTICO":                                     

            pyautogui.write("JARDIM ATLANTICO")     

        elif bairro == "LAGOA":                                           

            pyautogui.write("LAGOA DA CONCEICAO")

        elif bairro == "M CRISTO":                                         

            pyautogui.write("MONTE CRISTO")

        elif bairro == "VILA SAO JOAO":                                    

            pyautogui.write("MONTE CRISTO")

        elif bairro == "RIO ATAVRES":                                      

            pyautogui.write("RIO TAVARES")        

        elif bairro == "SAO JOAO DO RIO VERMELHO":                        

            pyautogui.write("RIO VERMELHO")

        elif bairro == "CAEIRA DO S DOS LIMOES":                           

            pyautogui.write("SACO DOS LIMOES")

        elif bairro == "SANTO ANTONIO":                                    

            pyautogui.write("SANTO ANTONIO DE LISBOA")

        elif bairro == "TAPERA DA BASE":                                   

            pyautogui.write("TAPERA")

        elif bairro == "BASE AEREA DE FLORIANOPOLIS":                     

            pyautogui.write("TAPERA")

        elif bairro == "V PEQUENA":                                        

            pyautogui.write("VARGEM PEQUENA")

        elif bairro == "JURERE INTERNACIONAL":                             

            pyautogui.write("JURERE")

        elif bairro == "BARRA DO SAMBAQUI":                                

            pyautogui.write("SAMBAQUI")

        elif bairro == "CANTO DA LAGOA DA CONCEICAO":                      

            pyautogui.write("CANTO DA LAGOA")

        elif bairro == "COSTEIRA DO RIBEIRAO":                              

            pyautogui.write("RIBEIRAO DA ILHA")

        elif bairro == "IITACORUBI":                                        

            pyautogui.write("ITACORUBI")

        elif bairro == "ITACUROBI":                                        

            pyautogui.write("ITACORUBI")


        else: 

            pyautogui.write(bairro)          #OK! 14-11-2023


        pyautogui.press("tab")      

    logradouro = str(df.iloc[indice_linha, 17])     
    print(f"Logradouro atual: {logradouro}")                      #exemplo ChapGPT While em 27/11/2023
#time.sleep(1)

    #pyautogui.write(logradouro)   #OK, certo! 14-11-2023 = jls_extract_def()
    #print("o logradouro foi preenchido corretamente")
    #pyautogui.press("tab")
    #pyautogui.click(x=634, y=84) #algum lugar na tela no sinan fora de notificacao e de investigacao. para ver se resolvo pop_Up )               
    #time.sleep(0.5)
    #pyautogui.press("enter", presses=2)V95.4                #presses=3 nao funcionou
    pyautogui.write(logradouro)   #OK, certo! 14-11-2023 = jls_extract_def()
    #print("o logradouro foi preenchido corretamente")
    pyautogui.press("tab")
    #pyautogui.click(x=634, y=84) #algum lugar na tela no sinan fora de notificacao e de investigacao. para ver se resolvo pop_Up )               
    pyautogui.press("enter")
    time.sleep(0.5)            
    pyautogui.press("enter", presses=1)
     
    numero = str(df.iloc[indice_linha, 18]) 
    print(f"Número atual: {numero}")
#time.sleep(1)
#pyautogui.write(numero)
    if numero.lower() == "nan" or numero.strip() == "" or numero.lower() == "sn":
    # Campo vazio, apenas pular para o próximo campo
       pyautogui.press("tab")
    else:
        try:
            #Tenta converter o valor para float e depois para inteiro
    # Campo não está vazio, prosseguir com a inserção do valor
            numero = str(int(float(numero)))
        except ValueError:
            pass

        pyperclip.copy(numero)
        pyautogui.hotkey("ctrl", "v")
        pyautogui.press("tab")
#pyautogui.press("tab")


    complemento = str(df.iloc[indice_linha, 19])                          #exemplo ChapGPT While em 27/11/2023
    print(f"Complemento atual: {complemento}")
#if not pd.isna(complemento):  # Verifica se o valor não é NaN
#time.sleep(0.2)
    if complemento.lower() != "nan":
        pyperclip.copy(complemento)
        pyautogui.hotkey("ctrl", "v")
    pyautogui.press("tab, presses=4")    

    pyautogui.press("tab", presses=4)
        
        
    cep = str(df.iloc[indice_linha, 20])                                  #exemplo ChapGPT While em 27/11/2023
    print(f"CEP atual: {cep}")
#time.sleep(0.2)
    pyautogui.write(cep)
    pyautogui.press("tab")


#dd# Verificação e inserção do campo DDD
    ddd = df.iloc[indice_linha, 24] 
    print(f"DDD atual: {ddd}")

    if pd.isna(ddd) or str(ddd).strip() == "":  # Verifica se o valor é NaN ou vazio
        pyautogui.press("tab")  # Pula para o próximo campo
    else:
        ddd = str(int(float(ddd)))  # Converte para string, se não estiver vazio
        pyautogui.write(ddd)
        pyautogui.press("tab")
    
    # Verificação e inserção do campo telefone
    telefone = df.iloc[indice_linha, 21] 
    print(f"Telefone atual: {telefone}")

    if pd.isna(telefone) or str(telefone).strip() == "":  # Verifica se o valor é NaN ou vazio
        pyautogui.press("tab")  # Pula para o próximo campo
    else:
        telefone = str(int(float(telefone)))  # Converte para string, se não estiver vazio
        pyautogui.write(telefone)
        pyautogui.press("tab")

#time.sleep(0.2)

    pyautogui.write("1") #zona

    #pyautogui.press("tab", presses=2)
    pyautogui.press("enter")
                                                  ####Investigacao Transtorno Mental
#pyautogui.press("tab") 

    #time.sleep(3) 
    pyautogui.write("nao informado")         #campo 31-ocupacao
    #time.sleep(2)
    pyautogui.press("tab")

    pyautogui.write("99")   #32-Situação no mercado de trabalho trabalho 99 -ignorado

    pyautogui.press("tab", presses=37)
    
    pyautogui.write("9") #CAMPO 57- FOI EMITIDA A COMUNICACAO DE ACIDENTE NO TRABALHO 9- ignorado


    pyautogui.click(pyautogui.locateCenterOnScreen("Salvar.png")) #Ok, salvou por imagem 21/06/2024
    if pyautogui.locateOnScreen(imagem1, confidence = 0.9):
      print("Gravacao_notif encontrada. Executando ação para Imagem1.")
      pyautogui.click()
    #pyautogui.click(x=66, y=37) #Salvou a ficha no SINAN 
    
    # Relatório final detalhado (JÁ EXISTENTE)
    if indices_com_erros:
        print("\n" + "="*60)
        print(f"ATENÇÃO: {len(indices_com_erros)} registros não foram processados")
        print("="*60)
        print("{:<10} {:<15} {:<30}".format("ÍNDICE", "NOTIFICAÇÃO", "NOME DO PACIENTE"))
        print("-"*60)
        for idx, notif, nome in indices_com_erros:
            print("{:<10} {:<15} {:<30}".format(idx, str(notif), nome))
        print("="*60)
    
    # ===== ADICIONE AQUI A DICA EXTRA =====
        with open('registros_com_erros.txt', 'w', encoding='utf-8') as f:
            f.write("RELATÓRIO DE REGISTROS NÃO PROCESSADOS - SINAN\n")
            f.write(f"Data do processamento: {datetime.now().strftime('%d/%m/%Y %H:%M')}\n")
            f.write("="*60 + "\n")
            f.write("{:<10} {:<15} {:<30}\n".format("ÍNDICE", "NOTIFICAÇÃO", "NOME DO PACIENTE"))
            f.write("-"*60 + "\n")
            for idx, notif, nome in indices_com_erros:
                f.write("{:<10} {:<15} {:<30}\n".format(idx, str(notif), nome))
            f.write("="*60 + "\n")
        print("\nArquivo 'registros_com_erros.txt' gerado com sucesso!")
        # ======================================
    
    else:
        print("\nTodos os registros foram processados com sucesso!")
    
    
    pop_up_final(subimagem1, subimagem2, subimagem3)
if __name__ == "__main__":
    main()    
   