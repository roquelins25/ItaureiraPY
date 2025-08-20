# main.py TROCA DE DADOS = https://www.itaueira.com/distribuidores/edi-troca-de-dados
from utils import (
    obter_datas, gerar_lista_datas_formatada, acessar_site_e_login, navegar_ate_pesquisa, verificar_downloads,
    operacao_financeira, operacao_notas, operacao_estoque, fechar_navegador, converter_arquivos_xls_para_xlsx, menu, Volume_Vendido, Kilos, Produtos_itaureira,limpar_cnpj,
    classificacao_itauteira,processar_arquivos,obter_datas_itaureira,submenu,ajustar_cfop,ajustar_cnpj )
import os
import time
import pandas as pd
from datetime import datetime
from tqdm import tqdm

# Variável global para controlar o estado do script
script_ativo = True

def processar_script(sleep=4):
    global script_ativo

    try:

        MENU = menu()

        if MENU == 'a':

            datas = obter_datas()
            if datas is None or not script_ativo:
                return
            var_CP_CR_Entrada, var_CP_CR_Saida, var_NF_Entrada, var_NF_Saida, var_DataFinal = datas
            
            pasta_downloads = os.path.join(os.path.expanduser("~"), "Downloads")

            time.sleep(sleep)
            lista_datas_formatada = gerar_lista_datas_formatada(var_DataFinal, 8)
            time.sleep(sleep)

            acessar_site_e_login(
                "https://erpdagda.visio-cloud.com/gas/ua/r/Shimizu_dagdaproducao", "ELISA", "1234", "01")
            time.sleep(sleep)

            navegar_ate_pesquisa("4000")

            arquivos_ini = os.listdir(pasta_downloads)
            print(arquivos_ini)
            time.sleep(sleep)

            operacao_financeira("CP", var_CP_CR_Entrada, var_CP_CR_Saida, sleep)
            novos_arquivos = verificar_downloads(pasta_downloads, arquivos_ini, script_ativo)
            if not novos_arquivos:
                return

            time.sleep(sleep)
            arquivos_ini = os.listdir(pasta_downloads)
            operacao_financeira("CR", var_CP_CR_Entrada, var_CP_CR_Saida, sleep)
            novos_arquivos = verificar_downloads(pasta_downloads, arquivos_ini, script_ativo)
            if not novos_arquivos:
                return

            time.sleep(sleep)
            arquivos_ini = os.listdir(pasta_downloads)
            operacao_notas("entrada", var_NF_Entrada, var_NF_Saida, sleep)
            novos_arquivos = verificar_downloads(pasta_downloads, arquivos_ini, script_ativo)
            if not novos_arquivos:
                return

            time.sleep(sleep)
            arquivos_ini = os.listdir(pasta_downloads)
            operacao_notas("saida", var_NF_Entrada, var_NF_Saida, sleep)
            novos_arquivos = verificar_downloads(pasta_downloads, arquivos_ini, script_ativo)
            if not novos_arquivos:
                return time.sleep(30)
            novos_arquivos = verificar_downloads(pasta_downloads, arquivos_ini, script_ativo)
            if not novos_arquivos:
                return

            time.sleep(sleep)
            operacao_estoque(lista_datas_formatada, sleep)

            time.sleep(sleep)
            fechar_navegador()
            time.sleep(sleep)

            acessar_site_e_login("https://api.visio.com.br/Shimizu/PRD/crm/", "sayokonakajima@gmail.com", "1234", "02")
            time.sleep(sleep)

            fechar_navegador()
            time.sleep(sleep)

            mesano = str(var_CP_CR_Saida)[2:4] + str(var_CP_CR_Saida)[4:]
            pasta_destino = 'C:/Users/roque/OneDrive - ELISA SAYOKO NAKAJIMA/Shimizu/Anexos Power Bi'

            converter_arquivos_xls_para_xlsx(pasta_downloads, pasta_destino, mesano)

        elif MENU == 'b':
            datas = obter_datas()
            if datas is None or not script_ativo:
                return
            
            pasta_downloads = os.path.join(os.path.expanduser("~"), "Downloads")

            var_CP_CR_Entrada, var_CP_CR_Saida, var_NF_Entrada, var_NF_Saida, var_DataFinal = datas

            mesano = str(var_CP_CR_Saida)[2:4] + str(var_CP_CR_Saida)[4:]
            pasta_destino = 'C:/Users/roque/OneDrive - ELISA SAYOKO NAKAJIMA/Shimizu/Anexos Power Bi'

            converter_arquivos_xls_para_xlsx(pasta_downloads, pasta_destino, mesano)

        elif MENU == 'c':
            with tqdm(total=100)as barra:

                # Caminho para a pasta
                caminho_pasta_saida = r'C:/Users/roque/OneDrive - ELISA SAYOKO NAKAJIMA/Shimizu/Anexos Power Bi/NF_Saida'
                caminho_pasta_entrada = r'C:/Users/roque/OneDrive - ELISA SAYOKO NAKAJIMA/Shimizu/Anexos Power Bi/NF_Entrada'

                # Lista os arquivos na pasta
                files_saida = os.listdir(caminho_pasta_saida)
                files_entrada = os.listdir(caminho_pasta_entrada)


                # Lista de arquivos .xlsx
                files_xlsx_saida = [os.path.join(caminho_pasta_saida, f)
                                    for f in files_saida if f.endswith('.xlsx')]

                files_xlsx_entrada = [os.path.join(caminho_pasta_entrada, f)
                                    for f in files_entrada if f.endswith('.xlsx')]

                #10
                barra.update(10)

                # Define as colunas necessárias
                colunas_necessarias = [
                    "Código Empresa",
                    "Den. Reduz.",
                    "Data Emis.",
                    "Nota Fiscal",
                    "Chave Acesso",
                    "Razão Social",
                    "Cliente",
                    "CPF / CNPJ",
                    "Cidade",
                    "UF",
                    "Item",
                    "CFOP",
                    "Unid.",
                    "Quantidade",
                    "Valor Contábil",
                    "Tipo Cliente"
                ]

                colunas_necessarias_Entrada = [
                    "Empresa",
                    "Den. Reduz.",
                    "Data Emissão",
                    "NFe / CTe",
                    "Chave de Acesso",
                    "Razão Social",
                    "Códido Fornecedor",
                    "CPF / CNPJ",
                    "Cidade",
                    "UF",
                    "Item",
                    "CFOP",
                    "Unid.",
                    "Quantidade",
                    "Valor Contábil",
                    "Comprador"
                ]
                # Itera sobre os arquivos .xlsx e os concatena no DataFrame
                barra.update(10)

                df_saida = processar_arquivos(files_xlsx_saida, colunas_necessarias)

                #20
                barra.update(10)

                

                df_entrada = processar_arquivos(
                    files_xlsx_entrada, colunas_necessarias_Entrada)
                

                
                
                #30 
                barra.update(10)
                

                # COLUNAS Padrão
                df_entrada.rename(columns={
                    "Empresa": "Código Empresa",
                    "Den. Reduz.": "Den. Reduz.",
                    "Data Emissão": "Data Emis.",
                    "NFe / CTe": "Nota Fiscal",
                    "Chave de Acesso": "Chave Acesso",
                    "Razão Social": "Razão Social",
                    "Códido Fornecedor": "Cliente",
                    "CPF / CNPJ": "CPF / CNPJ",
                    "Cidade": "Cidade",
                    "UF": "UF",
                    "Item": "Item",
                    "CFOP": "CFOP",
                    "Unid.": "Unid.",
                    "Quantidade": "Quantidade",
                    "Valor Contábil": "Valor Contábil",
                    "Comprador": "Tipo Cliente"
                }, inplace=True)


                #40
                barra.update(10)
              
                
                df = pd.concat([df_entrada, df_saida], ignore_index=True)

                df[["Razão Social", "Cliente"]] = df[[
                    "Razão Social", "Cliente"]].replace('-', '', regex=True)

                df['CFOP'] = df['CFOP'].astype(str).str.replace(r'[.,]', '', regex=True)
                

                df["CFOP"] = ajustar_cfop(df["CFOP"].astype(str))

                df['Data Emis.'] = pd.to_datetime(df['Data Emis.'],format='%d%m%Y', errors='coerce')

                df_original = df.copy()

                while True:
                    sair = submenu()
                    if sair == 'd':
                        break

                    datas_itaureira = obter_datas_itaureira()
                    if datas_itaureira is None or not script_ativo:
                        return
                    var_entrada,var_saida = datas_itaureira

                    data_incial = var_entrada
                    data_final = var_saida

                    df = df_original.copy()

                    df['Data Emis.'] = pd.to_datetime(df['Data Emis.'], format='%d%m%Y', errors='coerce')

                    df = df[(df['Data Emis.'] >= pd.to_datetime(data_incial,format='%d%m%Y')) &
                            (df['Data Emis.'] <= pd.to_datetime(data_final,format='%d%m%Y'))]

                    # Define a lista de itens a serem considerados
                    v_Itens = ['213','2405','2406','2409','2410','2415','2416','2414','2103','2417','2420','2419','2418','1858','2423','1859','2527','2528']
                    v_CFOP = ['1202','2202','291']

                    # Filtra o DataFrame para manter apenas os itens na lista
                    df_filtrado = df[df["Item"].isin(v_Itens)].copy()
                    df_filtrado = df_filtrado[~df_filtrado['CFOP'].isin(v_CFOP)].copy()

                    #50
                    barra.update(10)

                    # Aplica a função linha por linha e cria a nova coluna
                    df_filtrado["Volume Vendido"] = df_filtrado.apply(Volume_Vendido, axis=1)

                    # Aplica a função `Kilos` no DataFrame filtrado
                    df_filtrado["Kilos"] = df_filtrado.apply(Kilos, axis=1)

                    # Aplica a função 'ProdutosItaureira' no DataFrame Filtrado
                    df_filtrado["rcodigo"] = df_filtrado.apply(Produtos_itaureira, axis=1)

                    # Limpa caracterer CNPJ
                    df_filtrado["pcnpj"] = df_filtrado.apply(limpar_cnpj, axis=1).astype(str)

                    df_filtrado["pcnpj"] = df_filtrado["pcnpj"].astype(str).fillna("").apply(lambda cnpj: cnpj[1:] if len(cnpj) > 14 else cnpj.ljust(14, '0'))
                    # Tipo de Cliente
                    df_filtrado["pclassificacao"] = df_filtrado.apply(
                        classificacao_itauteira, axis=1)


                    df_filtrado["CFOP"] = ajustar_cfop(df_filtrado["CFOP"].astype(str))

                    # Coluna CNPJ - NOME - LOCALIDADE - UF - Matriz
                    df_filtrado["lcnpj"] = '00994870000204'
                    df_filtrado["lnome"] = 'Agro Comercialshimizu 3 k LTDA'
                    df_filtrado["llocalidade"] = 'SALVADOR'
                    df_filtrado["luf"] = 'BA'
                    df_filtrado["lmatriz"] = '00994870000204'
                    df_filtrado["pmatriz"] = df_filtrado["pcnpj"].astype(str)
                    df_filtrado["totalfinanceiro"] = df_filtrado["Valor Contábil"]
                    df_filtrado["pcodigo"] = df_filtrado['Razão Social']

                    #60
                    barra.update(10)

                    # Otimização de memória para colunas categóricas
                    categorical_columns = [
                        "Den. Reduz.",
                        "Chave Acesso",
                        "Razão Social",
                        "CPF / CNPJ",
                        "Cidade",
                        "UF",
                        "Item",
                        "Unid.",
                        "Tipo Cliente"
                    ]
                    df_filtrado[categorical_columns] = df_filtrado[categorical_columns].astype(
                        "category")


                    # Alteração nome da Coluna
                    df_filtrado.rename(columns={
                        "Razão Social": 'pcodigo',
                        "Valor Contábil": 'totalfinanceiro',
                        "Nota Fiscal": 'numeronfe',
                        "Chave Acesso": 'chaveacessonfe',
                        "UF": 'puf',
                        "Cidade": 'plocalidade',
                        "CFOP": 'cfop',
                        "Valor Contábil": 'total',
                        "Den. Reduz.": 'lcodigo',
                        "Razão Social": 'pnome',
                        "Kilos": 'quantidade',
                        "Data Emis.": 'emissao'
                    }, inplace=True)

                    # Reordenar colunas
                    nova_ordem = [
                        'emissao',
                        'cfop',
                        'quantidade',
                        'total',
                        'totalfinanceiro',
                        'lcnpj',
                        'lcodigo',
                        'lnome',
                        'llocalidade',
                        'luf',
                        'lmatriz',
                        'pcnpj',
                        'pcodigo',
                        'pnome',
                        'pclassificacao',
                        'plocalidade',
                        'puf',
                        'pmatriz',
                        'rcodigo',
                        'chaveacessonfe',
                        'numeronfe'
                    ]
                    df_filtrado = df_filtrado[nova_ordem]

                    #70
                    barra.update(10)


                    colunas_around = ["quantidade", "total", "totalfinanceiro"]
                    df_filtrado[colunas_around] = df_filtrado[colunas_around].round(2)


                    df_filtrado.sort_values(by='emissao', inplace=True)

                    # Exibe o resultado

                    data_hoje = datetime.now().strftime("%Y%m%d")
                    data_incial_ = datetime.strptime(data_incial, "%d%m%Y")
                    data_final_ = datetime.strptime(data_final, "%d%m%Y")

                    data_inicial_nome = data_incial_.strftime("%Y%m%d")
                    data_final_nome = data_final_.strftime("%Y%m%d")

                    #80
                    barra.update(10)

                    Pasta_salvamento = os.path.join(
                        os.environ['USERPROFILE'], 'Downloads', f'MOVIMENTACOES_{data_hoje}_{data_inicial_nome}_{data_final_nome}.csv')


                    df_filtrado.to_csv(Pasta_salvamento, index=False, sep=',', encoding='utf-8')

                    barra.update(10)
                    print(f"Arquivo salvo em: {Pasta_salvamento}")
        else:
            script_ativo = False

    except Exception as e:
        print(f"Erro: {e}")

    finally:
        script_ativo = False
 

def main(sleep=5):
    global script_ativo

    # Executa o processamento do script
    processar_script(sleep)

if __name__ == "__main__":
    main()