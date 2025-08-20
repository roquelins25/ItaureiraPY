import pyautogui
import time
from datetime import datetime, timedelta
import tkinter as tk
from tkinter import simpledialog
import os
import pandas as pd
import keyboard
import textwrap
from openpyxl import load_workbook
from openpyxl.styles import numbers

# Variável global para controlar o estado do script
script_ativo = True

def menu():
    menu = """\n
    ================ MENU ================
    [a]\tCompleto
    [b]\tAlocação pasta
    [c]\tItaureira
    [d]\tSair
    => """
    return input(textwrap.dedent(menu))

def submenu():
    menu = """\n
    ================ MENU ITAUREIRA ================
    [a]\tDigitar Data
    [d]\tSair
    => """
    return input(textwrap.dedent(menu))

def monitorar_tecla_esc():
    global script_ativo
    while script_ativo:
        if keyboard.is_pressed("esc"):
            script_ativo = False
            mensagem_cancelado()
            break

def obter_datas():
    # Solicitar entrada das datas ao usuário
    var_CP_CR_Entrada = simpledialog.askstring(
        "Entrada", "Digite a data de Entrada CP/CR (ddmmyyyy):")
    if var_CP_CR_Entrada is None:
        mensagem_cancelado()
        return None  # Retorna None caso o usuário tenha clicado em "Cancelar"

    var_CP_CR_Saida = simpledialog.askstring(
        "Saída", "Digite a data de Saída CP/CR (ddmmyyyy):")
    if var_CP_CR_Saida is None:
        mensagem_cancelado()
        return None  # Retorna None caso o usuário tenha clicado em "Cancelar"

    var_NF_Entrada = simpledialog.askstring(
        "Entrada NF", "Digite a data de Entrada NF (ddmmyyyy):")
    if var_NF_Entrada is None:
        mensagem_cancelado()
        return None  # Retorna None caso o usuário tenha clicado em "Cancelar"

    var_NF_Saida = simpledialog.askstring(
        "Saída NF", "Digite a data de Saída NF (ddmmyyyy):")
    if var_NF_Saida is None:
        mensagem_cancelado()
        return None  # Retorna None caso o usuário tenha clicado em "Cancelar"

    var_DataFinal = simpledialog.askstring(
        "Data Final", "Digite a data final (ddmmyyyy):")
    if var_DataFinal is None:
        mensagem_cancelado()
        return None  # Retorna None caso o usuário tenha clicado em "Cancelar"

    return var_CP_CR_Entrada, var_CP_CR_Saida, var_NF_Entrada, var_NF_Saida, var_DataFinal

# Gera a lista de datas formatadas


def gerar_lista_datas_formatada(data_final, dias):
    data_inicial = datetime.strptime(data_final, "%d%m%Y")

    lista_datas = [data_inicial - timedelta(days=x) for x in range(dias)]
    return [data.strftime("%d%m%Y") for data in lista_datas]

# Acessa o site e faz login


def acessar_site_e_login(url, usuario, senha, tipo, sleep=5):
    pasta_downloads = os.path.join(os.path.expanduser("~"), "Downloads")
    arquivos_ini = os.listdir(pasta_downloads)
    if tipo == "01":
        pyautogui.press("win")
        time.sleep(sleep)
        pyautogui.write("chrome")
        time.sleep(sleep)
        pyautogui.press("enter")
        time.sleep(sleep)

        pyautogui.click(x=535, y=75)    # Acessa barra de URL
        time.sleep(sleep)
        pyautogui.write(url)
        time.sleep(sleep)
        pyautogui.press("enter")
        time.sleep(sleep)

        pyautogui.write(usuario)
        time.sleep(sleep)
        pyautogui.press("tab")
        time.sleep(sleep)
        pyautogui.write(senha)
        time.sleep(sleep)
        pyautogui.click(x=1250, y=683)
        time.sleep(sleep)
        pyautogui.press("enter")
        time.sleep(8)
        pyautogui.click(x=1185, y=459)

    elif tipo == "02":
        pyautogui.press("win")
        time.sleep(sleep)
        pyautogui.write("chrome")
        time.sleep(sleep)
        pyautogui.press("enter")
        time.sleep(3)

        pyautogui.click(x=1071, y=611)
        time.sleep(sleep)
        pyautogui.click(x=535, y=75)
        time.sleep(sleep)
        pyautogui.write(url)
        time.sleep(sleep)
        pyautogui.press("enter")
        time.sleep(3)

        pyautogui.click(x=758, y=395)
        pyautogui.write(usuario)
        pyautogui.press("tab")
        pyautogui.write(senha)
        pyautogui.press("tab")
        time.sleep(5)
        pyautogui.press("tab")
        pyautogui.press("enter")
        time.sleep(5)

        # Navegação
        pyautogui.click(x=30, y=323)
        time.sleep(3)
        pyautogui.click(x=140, y=455)
        time.sleep(45)

        erro_cout = 0
        while True:
            try:
                novos_arquivos = verificar_downloads(pasta_downloads, arquivos_ini, script_ativo)
                
                # Ações de automação
                pyautogui.click(x=701, y=360)
                time.sleep(15)
                pyautogui.keyDown('end')
                pyautogui.keyUp('end') 
                time.sleep(5)
                pyautogui.click(x=989, y=951)
                
                # Condição para sair do loop
                if novos_arquivos:
                    break
                else:
                    erro_cout += 1
                    if erro_cout >= 10:
                        print("Maximo de tentativas atingido. Encerrando o Loop.")
                        break
                        time.sleep(35)
            except Exception as e:
                erro_cout += 1
                print(f'Erro {erro_cout}: {e}')
                if erro_cout >= 10:
                    print("Maximo de tentativas atingido. Encerrando o Loop.")  
                    break
                time.sleep(35)      

# Navega até a área de pesquisa


def navegar_ate_pesquisa(codigo, sleep=5):
    pyautogui.click(x=135, y=983)
    time.sleep(sleep)
    pyautogui.write(codigo)
    time.sleep(sleep)
    pyautogui.press("enter")
    time.sleep(8)


# Função para aguardar novos arquivos na pasta de downloads
def verificar_downloads(pasta, arquivos_iniciais, intervalo=5, timeout=60):
    """
    Monitora a chegada de novos arquivos na pasta.
    """
    inicio = time.time()
    while time.time() - inicio < timeout:
        arquivos_atualizados = set(os.listdir(pasta))
        novos_arquivos = arquivos_atualizados - set(arquivos_iniciais)

        if novos_arquivos:
            print(f"Novos arquivos detectados: {novos_arquivos}")
            return list(novos_arquivos)

        time.sleep(intervalo)
    print("Tempo limite atingido. Nenhum arquivo novo foi detectado.")
    return None


# ---------------------------------------------------------------------------------------------------------------------------------------------------#


# Executa operação financeira (CP e CR)
def operacao_financeira(tipo, entrada, saida, sleep=3):
    if tipo == "CP":
        pyautogui.click(x=225, y=451)
        time.sleep(sleep)
        pyautogui.click(x=1177, y=485)
        time.sleep(sleep)
        pyautogui.click(x=544, y=566)
        time.sleep(sleep)
        pyautogui.press("tab")
        pyautogui.press("tab")
        pyautogui.write("T")
        pyautogui.press("tab")
        pyautogui.write(entrada)
        pyautogui.press("tab")
        pyautogui.press("tab")
        pyautogui.write(saida)
        pyautogui.click(x=398, y=833)
        time.sleep(sleep)
        pyautogui.click(x=1592, y=917)
        time.sleep(15)
        pyautogui.click(x=1231, y=711)
    elif tipo == "CR":
        pyautogui.click(x=1065, y=578)
        time.sleep(sleep)
        pyautogui.click(x=511, y=665)
        time.sleep(sleep)
        pyautogui.write(entrada)
        pyautogui.press("tab")
        pyautogui.press("tab")
        pyautogui.write(saida)
        pyautogui.click(x=404, y=728)
        pyautogui.click(x=1616, y=827)
        time.sleep(15)
        pyautogui.click(x=1231, y=711)

# Executa operação de notas (entrada ou saída)


def operacao_notas(tipo, entrada, saida, sleep=3):

    if tipo == "entrada":
        pyautogui.click(x=359, y=631)
        time.sleep(sleep)
        pyautogui.click(x=1092, y=531)
        time.sleep(sleep)
        pyautogui.click(x=466, y=616)
        time.sleep(sleep)
        pyautogui.write(entrada)
        pyautogui.press("tab")
        pyautogui.press("tab")
        pyautogui.write(saida)
        pyautogui.click(x=403, y=779)
        pyautogui.click(x=1571, y=867)
        time.sleep(15)
        pyautogui.click(x=1231, y=711)

    elif tipo == "saida":
        pyautogui.click(x=1072, y=571)
        time.sleep(sleep)
        pyautogui.click(x=438, y=620)
        pyautogui.write(entrada)
        pyautogui.press("tab")
        pyautogui.press("tab")
        pyautogui.write(saida)
        pyautogui.click(x=400, y=780)
        pyautogui.click(x=1590, y=867)
        time.sleep(180)
        pyautogui.click(x=1231, y=711)


# Operação de estoque com múltiplas datas
def operacao_estoque(lista_datas, sleep=3):
    pyautogui.click(x=175, y=358)
    time.sleep(sleep)
    pyautogui.click(x=1700, y=390)
    time.sleep(sleep)
    pyautogui.write('45')
    for data in lista_datas:
        pyautogui.click(x=865, y=490)
        time.sleep(sleep)
        pyautogui.click(x=431, y=615)
        pyautogui.write(data)
        pyautogui.press("tab")
        pyautogui.press("tab")
        pyautogui.write("01")
        pyautogui.click(x=402, y=782)
        time.sleep(sleep)
        pyautogui.click(x=1600, y=873)
        time.sleep(25)
        pyautogui.click(x=1217, y=713)
        time.sleep(sleep)

# Fecha o navegador


def fechar_navegador():
    pyautogui.hotkey("alt", "f4")
    pyautogui.press("enter")
    pyautogui.press("enter")

# Converção de arquivos


def converter_arquivos_xls_para_xlsx(pasta_origem, pasta_destino, mesano):
    # Lista todos os arquivos na pasta de origem
    for arquivo in os.listdir(pasta_origem):

        # Verifica se é um arquivo .xls
        if arquivo.endswith(".xls"):  # Processa apenas arquivos .xls
            caminho_xls = os.path.join(pasta_origem, arquivo)

            # Inicializa as variáveis de nome do arquivo e subpasta
            if 'aps-pagas-e-aps-a-pagar' in arquivo:
                nome_arquivo = f"CP_{mesano}"
                subpasta = 'CP'

            elif 'listagens-de-notas-emitidas' in arquivo:
                nome_arquivo = f'CR_{mesano}'
                subpasta = 'CR'

            elif 'entradas' in arquivo:
                nome_arquivo = f'E_{mesano}'
                subpasta = 'NF_Entrada'

            elif 'saidas-fiscais' in arquivo:
                nome_arquivo = f'S_{mesano}'
                subpasta = 'NF_Saida'

            elif 'devolucoes' in arquivo:
                nome_arquivo = f'D_{mesano}'
                subpasta = 'Devolucao'

                # Para arquivos HTML de devolução, usamos pd.read_html
                caminho_xlsx = os.path.join(
                    pasta_destino, subpasta, f"{nome_arquivo}.xlsx")
                dfs = pd.read_html(caminho_xls)  # Lê todas as tabelas no HTML
                if dfs:  # Se há tabelas no arquivo HTML
                    df = dfs[0]  

                    # Cria a pasta, se necessário
                    os.makedirs(os.path.dirname(caminho_xlsx), exist_ok=True)
                    df.to_excel(caminho_xlsx, index=False, engine='openpyxl')

                    log = f"Convertido HTML: {arquivo} -> {nome_arquivo}.xlsx"
                    print(log)
                else:
                    log = f"Nenhuma tabela encontrada no arquivo HTML: {
                        arquivo}"
                    print(log)
                continue  # Passa para o próximo arquivo

            else:
                subpasta = 'estoque'
                nome_arquivo = os.path.splitext(
                    arquivo)[0]  # Nome sem extensão

            # Para arquivos XLS (não HTML), processa com o pandas diretamente
            caminho_xlsx = os.path.join(
                pasta_destino, subpasta, f"{nome_arquivo}.xlsx")

            # Lê e converte o arquivo
            df = pd.read_excel(caminho_xls, engine='xlrd')
            # Cria a pasta, se necessário
            os.makedirs(os.path.dirname(caminho_xlsx), exist_ok=True)
            df.to_excel(caminho_xlsx, index=False, engine='openpyxl')
            log = f"Convertido: {arquivo} -> {nome_arquivo}.xlsx"
            print(log)


# Mensagemns
def mensagem():
    pyautogui.alert("Processo Finalizado com Sucesso", title="Sucesso!")


def mensagem_cancelado():
    pyautogui.alert("Processo Cancelado com Sucesso", title="Cancelado!")

# ===================== ITAUREIRA ========================================
def obter_datas_itaureira():
    # Solicitar entrada das datas ao usuário
    var_Entrada = simpledialog.askstring(
        "Entrada", "Digite a data de Entrada (ddmmyyyy):")
    if var_Entrada is None:
        mensagem_cancelado()
        return None  

    var_Saida = simpledialog.askstring(
        "Saída", "Digite a data de Saída (ddmmyyyy):")
    if var_Saida is None:
        mensagem_cancelado()
        return None
    
    return var_Entrada,var_Saida

def Volume_Vendido(row):
    item = row["Item"]
    unidade = row["Unid."]
    quantidade = row["Quantidade"]

    if item in ['213', '2103', '1858', '1859', '2414', '2415', '2416'] and unidade == "CX":
        return quantidade * 10  
    return quantidade 


def Kilos(row):
    item = row["Item"]
    unidade = row["Unid."]
    volume = row["Volume Vendido"]
    Peso_produto = {'213': 10,
                    '2103': 4.5,
                    '1859': 4.5,
                    '1858': 4.5,
                    '2415': 8,
                    '2414': 14,
                    '2416': 10,
                    '2405': 10,
                    '2406': 13,
                    '2409': 10,
                    '2410': 8,
                    '2417': 4.5,
                    '2420': 4.5,
                    '2419': 4.5,
                    '2418': 4.5,
                    '2423': 0.5,
                    '2527': 4.0,
                    '2528': 4.0}
    Itens_mult = ['213','2103','1859','1858','2415','2414','2416','2405','2406','2409','2410','2417','2420','2419','2418','2423','2527','2528']
    if item in Itens_mult and unidade in["CX","UN"] :
        return volume * Peso_produto[item]
    return volume 


def Produtos_itaureira(row):
    item = row["Item"]
    produto_itaureira = {'213': 'MLAAMRREI',
                        '2103': 'PMNAMRREI',
                        '1859': 'PMNLRJREI',
                        '1858': 'PMNVRMREI',
                        '2415': 'MLNCPI',
                        '2414': 'MLNTDM',
                        '2416': 'MLNSMTCPI',
                        '2405': 'MLAAMRCPI',
                        '2406': 'MLAAMRGAI',
                        '2409': 'MLAAMRREI',
                        '2410': 'MLAGLACPI',
                        '2417': 'PMNAMRREI',
                        '2420': 'PMNDUOREI',
                        '2419': 'PMNLRJREI',
                        '2418': 'PMNVRMREI',
                        '2423': 'UVAVTRREI',
                        '2527': 'PMNLRJREI',
                        '2528': 'PMNLRJREI'
                        }
    if item in produto_itaureira:
        return produto_itaureira[item]
    return None


def limpar_cnpj(row):
    cnpj = str(row["CPF / CNPJ"])
    
    return cnpj.replace('.', '').replace('/', '').replace('-', '')


def ponto_virgula(row):
    total = row(total)
    totalfinanceiro = row(totalfinanceiro)
    quantidade = row(quantidade)

    total.replace(',', '.')
    totalfinanceiro.replace(',', '.')
    quantidade.replace(',', '.')


def classificacao_itauteira(row):
    codigo = str(row["Tipo Cliente"])

    classifc = {'2.0': 'ATS10+CXA',
                '5.0': 'ATS10+CXA',
                '4.0': 'ATS10+CXA',
                '97.0': 'ATS10+CXA',
                '3.0': 'ATS10+CXA',
                '15.0': 'ATS50+CXA'}
    if codigo in classifc:
        return classifc[codigo]
    return 'ATC'


def processar_arquivos(files, colunas=None):
    df = pd.DataFrame()  # Inicializa um DataFrame vazio
    
    for f in files:
        try:
            if colunas:  # Se colunas for passado, carrega apenas as colunas especificadas
                data = pd.read_excel(f, usecols=lambda col: col in colunas)
            else:  # Caso contrário, carrega todas as colunas do arquivo
                data = pd.read_excel(f)

            df = pd.concat([df, data], ignore_index=True)
        except Exception as e:
            print(f"Erro ao processar o arquivo {f}: {e}")

    return df

def ajustar_cfop(cfop_column):
    return cfop_column.astype(str).apply(
        lambda cfop: cfop[:-1] if len(cfop) > 4 else cfop.ljust(4, '0')
    )

def ajustar_cnpj(cnpj_column):
    return cnpj_column.astype(str).apply(
        lambda cnpj: cnpj[:-1] if len(cnpj) > 14 else cnpj.ljust(14, '0')
    )


