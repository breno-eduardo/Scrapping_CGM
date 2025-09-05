import tkinter as tk
from tkinter import messagebox
import os
import time
from datetime import datetime
from selenium.common.exceptions import NoSuchElementException, TimeoutException
import threading
# Selenium e Excel
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl import load_workbook

import pandas as pd
import ctypes
from openpyxl.utils import get_column_letter

import shutil

import html





# Caminho do arquivo Excel
arquivo_excel = os.path.join(os.getcwd(), "decisoesTCM.xlsx")


def executar_scraping():
    def verificar_se_planilha_esta_aberta(caminho_arquivo):
        try:
            # Tentativa de abrir o arquivo em modo exclusivo
            with open(caminho_arquivo, 'a'):
                return False  # Não está aberta
        except PermissionError:
            return True  # Está aberta em outro programa

        # Exemplo de uso no seu fluxo

    def remover_duplicatas(ws):
        """
        Remove processos duplicados na coluna B (PROCESSO),
        mantendo sempre o que estiver na linha mais acima (mais recente).
        """
        processos_vistos = set()
        row = 2

        while row <= ws.max_row:
            processo = ws.cell(row=row, column=3).value
            if processo:
                processo_str = str(processo).strip()
                if processo_str in processos_vistos:
                    ws.delete_rows(row)
                    # Não avança a linha porque as de baixo subiram
                else:
                    processos_vistos.add(processo_str)
                    row += 1  # Só avança se não deletou
            else:
                row += 1

    def pegar_ultima_sessao(ws, coluna='F'):
            ultima_sessao = ""
            # A partir da linha 2 (para pular cabeçalho)
            for row in range(2, ws.max_row + 1):
                valor = ws[f"{coluna}{row}"].value
                if valor:
                    ultima_sessao = str(valor).strip()
            return ultima_sessao

    if verificar_se_planilha_esta_aberta(arquivo_excel):
        messagebox.showerror("Erro", "A planilha 'decisoesTCM.xlsx' está aberta. Por favor, feche antes de continuar.")
        return  # Interrompe a execução do programa (ou você pode usar sys.exit())

    hora_inicio = datetime.now()
    print(f"Hora inicial: {hora_inicio.strftime('%H:%M:%S')}")

    chrome_options = Options()
    chrome_options.add_argument("--headless=new")
    chrome_options.add_argument("--log-level=3")
    chrome_options.add_experimental_option('excludeSwitches', ['enable-logging'])
    service = Service()
    driver = webdriver.Chrome(service=service, options=chrome_options)

    dados_coletados = []

    # Lê a última sessão registrada na planilha (célula F2)
    ultima_sessao_planilha = ""
    if os.path.exists(arquivo_excel):
        wb_temp = load_workbook(arquivo_excel)
        ws_temp = wb_temp.active
        ultima_sessao_planilha = pegar_ultima_sessao(ws_temp, 'F')
        wb_temp.close()

    # dados_coletados

    try:
        driver.get("https://etcm.tcmrio.tc.br/processo?TipoConsulta=SessoesFechadas")
        wait = WebDriverWait(driver, 10)
        select_element = wait.until(EC.presence_of_element_located((By.ID, "SessaoIDSelecionada")))
        combo = Select(select_element)

        opcoes = []
        for opt in combo.options:
            texto = opt.text.strip()

            # 🔒 Pular aposentadorias/pensões
            if "aposentadorias" in texto.lower():
                continue

            # 🔒 Extrai ano e ignora sessões antes de 2025
            try:
                ano_sessao = int(texto.strip()[-4:])
                if ano_sessao < 2025:
                    continue
            except ValueError:
                continue  # Ignora se não conseguir extrair ano

            # 🔒 Para quando chegar na última sessão já registrada
            if texto == ultima_sessao_planilha:
                break

            opcoes.append((opt.get_attribute('value'), texto))


        for valor, texto in opcoes:
            wait.until(EC.presence_of_element_located((By.ID, "SessaoIDSelecionada")))
            combo = Select(driver.find_element(By.ID, "SessaoIDSelecionada"))
            combo.select_by_value(valor)

            nome_sessao = combo.first_selected_option.text.strip()

            buscar_btn = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.XPATH, "//input[@type='submit' and @value='Buscar']"))
            )
            buscar_btn.click()

            try:
                WebDriverWait(driver, 10).until(
                    lambda d: (
                            d.find_elements(By.CSS_SELECTOR, "table.table tbody tr")
                            or "nenhum processo encontrado" in d.page_source.lower()
                    )
                )

                total_linhas = len(driver.find_elements(By.CSS_SELECTOR, "table.table tbody tr")) - 1

                for i in range(1, total_linhas + 1):
                    try:
                        linha = driver.find_elements(By.CSS_SELECTOR, "table.table tbody tr")[i]
                        colunas = linha.find_elements(By.TAG_NAME, "td")
                        if len(colunas) < 5:
                            continue

                        link_elem = colunas[2].find_element(By.TAG_NAME, "a")
                        link_texto = link_elem.text.strip()
                        print(f"Coletando processo: {link_texto} | Sessão: {nome_sessao}")

                        link_href = link_elem.get_attribute("href")

                        objeto = colunas[3].text.strip()
                        objeto_lower = objeto.lower()
                        if "aposentadoria" in objeto_lower or "pensão" in objeto_lower:
                            continue


                        orgao_origem = colunas[4].text.strip()

                        driver.get(link_href)

                        teor_info = ""
                        try:
                            msg = driver.find_element(
                                By.XPATH, "//*[contains(text(), 'Inteiro Teor do processo não disponível')]"
                            )
                            teor_info = msg.text.strip()
                        except NoSuchElementException:
                            try:
                                link_inteiro_teor = WebDriverWait(driver, 3).until(
                                    EC.presence_of_element_located(
                                        (By.XPATH, "//a[contains(text(), 'Consultar inteiro teor')]")
                                    )
                                )
                                teor_info = link_inteiro_teor.get_attribute("href")
                            except TimeoutException:
                                teor_info = "Informação não encontrada."

                        data_sessoes = ""
                        try:
                            resumo = driver.find_element(By.CSS_SELECTOR, "table.table-sm")
                            header_cells = resumo.find_elements(By.TAG_NAME, "th")
                            index_sessoes = next(
                                (i for i, th in enumerate(header_cells) if
                                 th.text.strip().upper() == "DATA DAS SESSÕES"),
                                None
                            )
                            if index_sessoes is not None:
                                primeira_linha = resumo.find_element(By.CSS_SELECTOR, "tbody tr")
                                tds = primeira_linha.find_elements(By.TAG_NAME, "td")
                                if len(tds) > index_sessoes:
                                    data_sessoes = tds[index_sessoes].text.strip()
                        except NoSuchElementException:
                            data_sessoes = ""

                        todas_decisoes = []
                        try:
                            tabela_decisoes = driver.find_element(
                                By.XPATH,
                                "//h5[normalize-space(text())='Decisões do Processo']/ancestor::div[@class='row']/following-sibling::div[1]//table"
                            )
                            linhas_decisoes = tabela_decisoes.find_elements(By.CSS_SELECTOR, "tbody tr")
                            for linha_dec in linhas_decisoes:
                                colunas_dec = linha_dec.find_elements(By.TAG_NAME, "td")
                                if len(colunas_dec) >= 2:
                                    data = colunas_dec[0].text.strip()
                                    decisao = colunas_dec[1].text.strip()
                                    todas_decisoes.append((data, decisao))
                        except Exception as e:
                            print(f"Erro ao capturar decisões: {e}")

                        # Objeto principal
                        try:
                            div_objeto = driver.find_element(By.XPATH, "//label[@for='Processo_Objeto']/parent::div")
                            objeto_texto = div_objeto.find_element(By.TAG_NAME, "p").text.strip()
                        except NoSuchElementException:
                            objeto_texto = ""

                        # Objeto detalhado
                        try:
                            div_detalhado = driver.find_element(By.XPATH, "//label[contains(text(),'Objeto Detalhado')]/following-sibling::p")
                            objeto_detalhado = div_detalhado.text.strip()
                        except NoSuchElementException:
                            objeto_detalhado = ""

                        # Combina os dois com quebra de linha
                        #objeto_completo = (objeto_texto + "\n" + objeto_detalhado).strip()

                        ultimo_orgao = ""
                        data_recebimento = ""
                        try:
                            tabela_carga = driver.find_element(By.XPATH,
                                                               "//h5[normalize-space(text())='Última Carga do Processo']/following::table[1]")
                            primeira_linha = tabela_carga.find_element(By.CSS_SELECTOR, "tbody tr")
                            tds_carga = primeira_linha.find_elements(By.TAG_NAME, "td")
                            if len(tds_carga) >= 2:
                                ultimo_orgao = tds_carga[0].text.strip()
                                data_recebimento = tds_carga[1].text.strip()
                        except NoSuchElementException:
                            pass

                        valor_processual = ""
                        try:
                            valor_processual = driver.find_element(
                                By.XPATH, "//label[contains(text(),'Valor')]/following-sibling::p"
                            ).text.strip()
                            print(f"💰 Valor encontrado: {valor_processual}")

                        except NoSuchElementException:
                            try:
                                valor_processual = driver.find_element(
                                    By.XPATH, "//label[contains(text(),'Valor')]/following::p[1]"
                                ).text.strip()
                            except NoSuchElementException:
                                valor_processual = ""
                                print("❌ Valor não encontrado.")
                        
                    # === ASSUNTO GERAL E ESPECÍFICO ===
                        assunto_geral = ""
                        assunto_especifico = ""
                        try:
                            div_assunto = driver.find_element(By.XPATH, "//label[@for='Assunto']/following-sibling::p")
                            texto_assunto = div_assunto.get_attribute("innerHTML").strip()
                            partes_assunto = [part.strip() for part in texto_assunto.split("<br>") if part.strip()]
                            if len(partes_assunto) >= 1:
                                assunto_geral = html.unescape(partes_assunto[0])
                            if len(partes_assunto) >= 2:
                                assunto_especifico = html.unescape(partes_assunto[1])
                        except NoSuchElementException:
                            pass



                        partes_procuradores = ""
                        try:
                            tabela_partes = driver.find_element(By.XPATH,
                                                                "//h5[normalize-space(text())='Partes e Procuradores']/following::table[1]")
                            linhas_partes = tabela_partes.find_elements(By.TAG_NAME, "tr")
                            lista_partes = []
                            for linha_partes in linhas_partes[1:]:  # pular cabeçalho
                                colunas_partes = linha_partes.find_elements(By.TAG_NAME, "td")
                                if len(colunas_partes) == 2:
                                    tipo = colunas_partes[0].text.strip()
                                    nome = colunas_partes[1].text.strip()
                                    lista_partes.append(f"{tipo}: {nome}")
                            partes_procuradores = " ; ".join(lista_partes)
                        except NoSuchElementException:
                            partes_procuradores = ""
                         # === RELATOR ===
                        relator = ""
                        try:
                            relator_elem = driver.find_element(By.XPATH, "//label[contains(text(),'Relator')]/following-sibling::p")
                            relator = relator_elem.text.strip()
                        except NoSuchElementException:
                            relator = ""

                        dados_coletados.append({
                            "ENTIDADE/ORGÃO": orgao_origem,
                            "NOME DO INTERESSADO": "",  # ← será preenchido depois, no final
                            "PROCESSO": link_texto,
                            "LINK DO PROCESSO": link_href,  # ← este é o link correto para buscar o interessado
                            "SESSÃO MAIS RECENTE": nome_sessao,
                            "DATA SESSÃO": texto.split("-")[-1].strip() if "-" in texto else "",
                            "LINK INTEIRO TEOR": teor_info,
                            "DATAS DAS DECISÕES": "; ".join([d for d, _ in todas_decisoes]),
                            "DECISÕES COMPLETAS": "\n".join([c for _, c in todas_decisoes]),
                            "OBJETO": (objeto_texto + "\n" + objeto_detalhado).strip(),
                            "VALOR": valor_processual,
                            "ÚLTIMO ÓRGÃO TRAMITADO": ultimo_orgao,
                            "DATA ÚLTIMA TRAMITAÇÃO": data_recebimento,
                            "PARTES/PROCURADORES": partes_procuradores,
                            "ASSUNTO GERAL": assunto_geral,
                            "ASSUNTO ESPECÍFICO": assunto_especifico,
                            "RELATOR": relator,

                        })

                        # 🔥 Remove qualquer cabeçalho acidental vindo do scraping
                        dados_coletados = [
                            d for d in dados_coletados
                            if d.get("PROCESSO") and str(d["PROCESSO"]).strip().upper() != "PROCESSO"
                        ]

                        driver.back()
                        WebDriverWait(driver, 10).until(
                            EC.presence_of_element_located((By.CSS_SELECTOR, "table.table tbody tr"))
                        )

                    except Exception as e:
                        print(f"Erro linha {i}: {e}")
                        continue

            except TimeoutException:
                pass

            driver.back()
            time.sleep(1)

    finally:
        driver.quit()
    # 🔁 REINICIALIZA O NAVEGADOR para a coleta do interessado
    chrome_options = Options()
    chrome_options.add_argument("--headless=new")
    chrome_options.add_argument("--log-level=3")
    chrome_options.add_experimental_option('excludeSwitches', ['enable-logging'])
    service = Service()
    driver = webdriver.Chrome(service=service, options=chrome_options)

    # Coleta o NOME DO INTERESSADO de cada processo (sem filtro)
    #driver = webdriver.Chrome(service=service, options=chrome_options)
    for d in dados_coletados:
        try:
            driver.get(d["LINK DO PROCESSO"])  # ← usa o link correto agora
            WebDriverWait(driver, 5).until(EC.presence_of_all_elements_located((By.TAG_NAME, "h5")))

            nome_interessado = ""
            try:
                # 1ª tentativa - estrutura mais comum
                nome_interessado = driver.find_element(
                    By.XPATH, "//label[contains(text(),'Nome do Interessado')]/following-sibling::p"
                ).text.strip()
            except NoSuchElementException:
                try:
                    # 2ª tentativa - rótulo reduzido
                    nome_interessado = driver.find_element(
                        By.XPATH, "//label[contains(text(),'Interessado')]/following-sibling::p"
                    ).text.strip()
                except NoSuchElementException:
                    try:
                        # 3ª tentativa - estrutura alternativa
                        nome_interessado = driver.find_element(
                            By.XPATH, "//label[contains(text(),'Interessado')]/following::p[1]"
                        ).text.strip()
                    except NoSuchElementException:
                        nome_interessado = ""

            d["NOME DO INTERESSADO"] = nome_interessado
            print(f"👤 Interessado coletado: {d['PROCESSO']} → {nome_interessado}")
        except Exception as e:
            print(f"⚠️ Erro ao coletar interessado do processo {d['PROCESSO']}: {e}")
            d["NOME DO INTERESSADO"] = ""

        
    driver.quit()



    if not dados_coletados:
        print("Nenhum novo dado encontrado. A planilha já está atualizada.")
        messagebox.showinfo("TCM", "Nenhum novo dado foi encontrado.\nA planilha já está atualizada.")
        return  # Encerra a função antes de alterar a planilha
    # --- Definição da função ---


    if os.path.exists(arquivo_excel):
        wb = load_workbook(arquivo_excel)
        ws = wb.active

        # Ler processos já existentes na planilha (coluna B)
        processos_existentes = set()
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            valor = row[2].value
            if valor:
                processos_existentes.add(str(valor).strip())

        # Filtra dados_coletados para só os processos novos
        dados_novos = [d for d in dados_coletados if d["PROCESSO"] not in processos_existentes]

        if not dados_novos:
            print("Nenhum dado novo para adicionar. Planilha está atualizada.")
            messagebox.showinfo("TCM", "Nenhum dado novo para adicionar. Planilha está atualizada.")
            return

        # Começa a escrever a partir da próxima linha vazia
        linha_atual = ws.max_row + 1

    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "decisoesTCM"
        linha_atual = 2  # Como planilha é nova, começa da linha 2 (linha 1 = cabeçalho)

        # Adiciona cabeçalhos na planilha nova
    cabecalhos = [
        "ENTIDADE/ORGÃO",
        "NOME DO INTERESSADO",  # <- novo campo
        "PROCESSO",
        "LINK INTEIRO TEOR",
        "OBJETO",
        "VALOR",  # 👈 aqui!
        "PARTES/PROCURADORES",
        "SESSÃO",
        "DATAS DAS DECISÕES",
        "DECISÕES COMPLETAS",
        "PROCESSO ARQUIVADO / EXTINTO / ENCERRADO",
        "ASSUNTO GERAL",
        "ASSUNTO ESPECÍFICO",
        "RELATOR",
        "ÚLTIMO ÓRGÃO TRAMITADO",
        "DATA ÚLTIMA TRAMITAÇÃO",
        "AÇÕES DE CONTROLE",
        "DATA DAS AÇÕES",
        "DOCUMENTO",
        "STATUS"
    
    ]
    ws.append(cabecalhos)

    header_font = Font(bold=True, color="000000")
    header_fill = PatternFill(start_color="9cc2e5", end_color="9cc2e5", fill_type="solid")
    header_align = Alignment(horizontal="center")

    for col_num, header in enumerate(cabecalhos, 1):
        cell = ws.cell(row=1, column=col_num)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    # Número de linhas que vamos inserir (quantidade de registros considerando decisões múltiplas)
    num_linhas = len(dados_coletados)

    
    # 1. Lê os dados manuais antes de modificar a planilha
    dados_manuais = {}  # chave: número do processo | valor: (ação sugerida, data ação)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        processo = str(row[2].value).strip()  # ← aqui
        acao_sugerida = row[16].value if len(row) > 16 else ""
        data_acao     = row[17].value if len(row) > 17 else ""
        documento     = row[18].value if len(row) > 18 else ""
        status        = row[19].value if len(row) > 19 else ""


        if processo:
            dados_manuais[processo] = (acao_sugerida, data_acao, documento, status)
            # DEBUG: Mostra o que foi lido
            print("\n=== DADOS MANUAIS LIDOS ===")
            for processo, (acao, data, documento, status) in dados_manuais.items():
                print(f"Processo: {processo} -> Ação: {acao} | Data: {data} | Documento: {documento} | Status: {status}")


    # DEBUG: Mostra o que foi lido
    print("\n=== DADOS MANUAIS LIDOS ===")
    for processo, (acao, data, documento, status) in dados_manuais.items():
        print(f"Processo: {processo} -> Ação: {acao} | Data: {data} | Documento: {documento} | Status: {status}")


    # 2. Limpa os dados antigos (mantém cabeçalho)
    ws.delete_rows(2, ws.max_row)

    df = pd.DataFrame(dados_coletados)

    # Limpa espaços e garante que está como texto (evita NaN ou sujeira)
    df["DATA ÚLTIMA TRAMITAÇÃO"] = df["DATA ÚLTIMA TRAMITAÇÃO"].fillna("").astype(str).str.strip()

    # Cria uma coluna auxiliar convertida para datetime, só para ordenar
    df["DATA_ORDENACAO"] = pd.to_datetime(df["DATA ÚLTIMA TRAMITAÇÃO"], format="%d/%m/%Y", errors="coerce")

    # Ordena da data mais recente para mais antiga (quando a data for válida)
    df = df.sort_values(by="DATA_ORDENACAO", ascending=False)

    # Remove duplicados mantendo o mais recente
    df_filtrado = df.drop_duplicates(subset="PROCESSO", keep="first")

    # Remove a coluna auxiliar de ordenação
    df_filtrado = df_filtrado.drop(columns=["DATA_ORDENACAO"])

    # 4. Escreve os dados novos na planilha
    linha_atual = 2
    for _, linha in df_filtrado.iterrows():
        decisoes = linha["DECISÕES COMPLETAS"].split("\n")
        datas = linha["DATAS DAS DECISÕES"].split("; ")

        total_decisoes = len(decisoes)
        texto_formatado = "\n".join([f"{total_decisoes - i} - {d}" for i, d in enumerate(decisoes)])
        datas_formatadas = "\n".join([f"{total_decisoes - i} - {data}" for i, data in enumerate(datas)])

        ws.cell(row=linha_atual, column=1, value=linha["ENTIDADE/ORGÃO"])
        ws.cell(row=linha_atual, column=2, value=linha.get("NOME DO INTERESSADO", ""))
        ws.cell(row=linha_atual, column=3, value=linha["PROCESSO"])
        ws.cell(row=linha_atual, column=4, value=linha["LINK INTEIRO TEOR"])
        ws.cell(row=linha_atual, column=5, value=linha["OBJETO"])
        ws.cell(row=linha_atual, column=6, value=linha["VALOR"])
        ws.cell(row=linha_atual, column=7, value=linha["PARTES/PROCURADORES"])
        ws.cell(row=linha_atual, column=8, value=linha["SESSÃO MAIS RECENTE"])

        cell_datas = ws.cell(row=linha_atual, column=9, value=datas_formatadas)
        cell_datas.alignment = Alignment(wrap_text=True)

        cell_decisoes = ws.cell(row=linha_atual, column=10, value=texto_formatado)
        cell_decisoes.alignment = Alignment(wrap_text=True)

        # Coluna 11 – PROCESSO ARQUIVADO / EXTINTO / ENCERRADO
        texto_decisoes_lower = texto_formatado.lower()
        orgao_tramitado_lower = str(linha["ÚLTIMO ÓRGÃO TRAMITADO"]).lower()

        if (
            "arquivamento" in texto_decisoes_lower
            or "extinção" in texto_decisoes_lower
            or "arquivo" in orgao_tramitado_lower
        ):
            status_final = "Arquivado/Extinto/Encerrado"
        else:
            status_final = "Em andamento"

        cell_status_proc = ws.cell(row=linha_atual, column=11, value=status_final)
        cell_status_proc.alignment = Alignment(wrap_text=True)

        # Colunas 12 a 14 – ASSUNTO GERAL, ESPECÍFICO e RELATOR
        ws.cell(row=linha_atual, column=12, value=linha.get("ASSUNTO GERAL", ""))
        ws.cell(row=linha_atual, column=13, value=linha.get("ASSUNTO ESPECÍFICO", ""))
        ws.cell(row=linha_atual, column=14, value=linha.get("RELATOR", ""))

        # Colunas 15 a 16 – ÚLTIMO ÓRGÃO + DATA
        ws.cell(row=linha_atual, column=15, value=linha["ÚLTIMO ÓRGÃO TRAMITADO"])
        ws.cell(row=linha_atual, column=16, value=linha["DATA ÚLTIMA TRAMITAÇÃO"])

        # Colunas 17 a 20 – DADOS MANUAIS
        acao_sugerida, data_acao, documento, status = dados_manuais.get(str(linha["PROCESSO"]).strip(), ("", "", "", ""))


        ws.cell(row=linha_atual, column=17, value=acao_sugerida)
        ws.cell(row=linha_atual, column=18, value=data_acao)
        ws.cell(row=linha_atual, column=19, value=documento)
        ws.cell(row=linha_atual, column=20, value=status)


        linha_atual += 1

    # 🔥 Remove processos duplicados antes de salvar
    remover_duplicatas(ws)

    # ✔️ Verifica se há um cabeçalho acidental na última linha da planilha e remove
    ultima_linha = ws.max_row
    valor_coluna_b = ws.cell(row=ultima_linha, column=2).value

    if valor_coluna_b and str(valor_coluna_b).strip().upper() == "PROCESSO":
        ws.delete_rows(ultima_linha)
        print(f"⚠️ Cabeçalho na linha {ultima_linha} foi removido.")


    ultima_linha = ws.max_row
    for col in range(1, 11):
        cell = ws.cell(row=ultima_linha, column=col)
        cell.alignment = Alignment(wrap_text=True, vertical="top")

    for i, column_width in enumerate([85, 62, 21, 60, 105, 31, 110, 80, 27, 122,47,60,55,40,105,28,45,20,45,30], start=1):
        ws.column_dimensions[get_column_letter(i)].width = column_width

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        max_lines = 1
        for cell in row:
            if cell.value:
                lines = str(cell.value).count('\n') + 1
                if lines > max_lines:
                    max_lines = lines

        #Aproximação: cada linha tem cerca de 15 de altura no Excel
        ws.row_dimensions[cell.row].height = max_lines * 15
    #for col in ws.iter_cols(min_row=1, max_row=ws.max_row):
        #col_letter = get_column_letter(col[0].column)

        #if col_letter in ['E', 'G', 'H']:
           # continue  # Pula as colunas G e H

       # max_length = 0
       # for cell in col:
          #  if cell.value:
          #      cell_length = len(str(cell.value))
           #     if cell_length > max_length:
           #         max_length = cell_length

       # adjusted_width = max_length + 2
       # ws.column_dimensions[col_letter].width = adjusted_width

    wb.save(arquivo_excel)



    def criar_backup_oculto(nome_arquivo_origem):
        documents_path = os.path.join(os.path.expanduser("~"), "Documents")
        data_hora = datetime.now().strftime("%Y%m%d_%H%M%S")
        nome_backup = f"decisoesTCM_backup_{data_hora}.xlsx"
        caminho_backup = os.path.join(documents_path, nome_backup)

        # Cria o backup
        shutil.copy2(nome_arquivo_origem, caminho_backup)
        print(f"Backup criado em: {caminho_backup}")

        # Define como arquivo oculto
        FILE_ATTRIBUTE_HIDDEN = 0x02
        try:
            ret = ctypes.windll.kernel32.SetFileAttributesW(caminho_backup, FILE_ATTRIBUTE_HIDDEN)
            if ret:
                print("Arquivo definido como oculto.")
            else:
                print("Falha ao definir arquivo como oculto.")
        except Exception as e:
            print(f"Erro ao definir arquivo oculto: {e}")

        # Limpa backups antigos (mantém os 5 mais recentes)
        backups = [f for f in os.listdir(documents_path) if f.startswith("decisoesTCM_backup_") and f.endswith(".xlsx")]
        backups.sort(reverse=True)  # Ordena do mais recente para o mais antigo

        if len(backups) > 5:
            for backup in backups[5:]:
                caminho_arquivo = os.path.join(documents_path, backup)
                try:
                    os.remove(caminho_arquivo)
                    print(f"Backup antigo removido: {backup}")
                except Exception as e:
                    print(f"Erro ao remover backup {backup}: {e}")

        return caminho_backup

    # 🔥 Exemplo de uso:
    if os.path.exists(arquivo_excel):
        criar_backup_oculto(arquivo_excel)

    # Conta quantos processos estão na planilha (descontando o cabeçalho)
    total_processos = ws.max_row - 1

    # Mostra o total ao usuário
    messagebox.showinfo("Concluído", f"✅ {total_processos} processos registrados com sucesso.")


def iniciar_interface():
    root = tk.Tk()
    root.title("DiligênciasTCM")
    root.geometry("350x150")
    root.resizable(False, False)

    label = tk.Label(root, text="Aguarde...", font=("Arial", 11))
    label.pack(expand=True)

    def tarefa_scraping():
        executar_scraping()
        root.quit()  # Fecha a janela após terminar

    # Rodar scraping em thread para não travar a GUI
    threading.Thread(target=tarefa_scraping, daemon=True).start()

    root.mainloop()


if __name__ == "__main__":
    iniciar_interface()