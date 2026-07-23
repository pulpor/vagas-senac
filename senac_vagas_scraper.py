import sys
import time
import unicodedata
from datetime import datetime

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
from selenium.common.exceptions import (
    TimeoutException,
)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

URL_INICIAL = "https://www.pr.senac.br/trabalhe_conosco/"
TIMEOUT = 20


def criar_driver(headless: bool = True) -> webdriver.Chrome:
    options = Options()
    if headless:
        options.add_argument("--headless=new")
    options.add_argument("--window-size=1440,1000")
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument(
        "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0 Safari/537.36"
    )
    driver = webdriver.Chrome(options=options)
    driver.implicitly_wait(5)
    return driver


def fechar_popups(driver):
    textos_fechar = [
        "entendi", "aceitar", "aceito", "fechar", "concordo",
        "lembrar-me mais tarde", "não exibir novamente", "ok", "x",
    ]
    for _ in range(4):
        fechou_algum = False
        candidatos = driver.find_elements(
            By.XPATH,
            "//button | //a | //*[@class[contains(., 'close')]] | "
            "//*[contains(@onclick, 'close') or contains(@onclick, 'fecha')]",
        )
        for el in candidatos:
            try:
                if not el.is_displayed():
                    continue
                texto = el.text.strip().lower()
                classe = (el.get_attribute("class") or "").lower()
                if texto in textos_fechar or "close" in classe or "fechar" in classe:
                    driver.execute_script("arguments[0].click();", el)
                    fechou_algum = True
                    time.sleep(0.5)
            except Exception:
                continue
        if not fechou_algum:
            break
    try:
        from selenium.webdriver.common.keys import Keys
        driver.find_element(By.TAG_NAME, "body").send_keys(Keys.ESCAPE)
    except Exception:
        pass


def clicar_por_texto(driver, textos, timeout=TIMEOUT):
    wait = WebDriverWait(driver, timeout)

    def _normaliza(s):
        return "".join(
            caractere
            for caractere in unicodedata.normalize("NFD", s.lower())
            if unicodedata.category(caractere) != "Mn"
        )

    def busca(_driver):
        candidatos = _driver.find_elements(By.XPATH, "//a | //button")
        for el in candidatos:
            try:
                texto_bruto = _driver.execute_script(
                    "return arguments[0].textContent || '';", el
                )
                texto = _normaliza(texto_bruto.strip())
            except Exception:
                continue
            if not texto:
                continue
            for alvo in textos:
                if _normaliza(alvo) in texto:
                    return el
        return False

    elemento = wait.until(busca)
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", elemento)
    time.sleep(0.5)
    driver.execute_script(
        "arguments[0].style.visibility='visible'; arguments[0].style.opacity='1';",
        elemento,
    )
    driver.execute_script("arguments[0].click();", elemento)
    return elemento


def trocar_para_nova_aba(driver, janelas_antes, timeout=TIMEOUT):
    WebDriverWait(driver, timeout).until(
        lambda d: len(d.window_handles) > len(janelas_antes)
    )
    nova_janela = [j for j in driver.window_handles if j not in janelas_antes][0]
    driver.switch_to.window(nova_janela)


def extrair_linhas_tabela(tabela):
    linhas = tabela.find_elements(By.TAG_NAME, "tr")
    if len(linhas) < 2:
        return [], []

    cabecalho_els = linhas[0].find_elements(By.TAG_NAME, "th")
    if not cabecalho_els:
        cabecalho_els = linhas[0].find_elements(By.TAG_NAME, "td")
    cabecalho = [celula.text.strip() for celula in cabecalho_els if celula.text.strip()]
    if not cabecalho:
        return [], []

    dados = []
    for linha in linhas[1:]:
        celulas = linha.find_elements(By.TAG_NAME, "td")
        valores = [celula.text.strip() for celula in celulas]
        if valores and any(valores):
            dados.append((valores + [""] * len(cabecalho))[:len(cabecalho)])
    return cabecalho, dados


def extrair_vagas(driver):
    wait = WebDriverWait(driver, TIMEOUT)

    try:
        wait.until(
            lambda d: d.find_elements(By.TAG_NAME, "table")
            or d.find_elements(By.CSS_SELECTOR, "li, .vaga, .row")
        )
    except TimeoutException:
        pass

    time.sleep(1)

    tabelas = driver.find_elements(By.TAG_NAME, "table")
    for tabela in tabelas:
        cabecalho, dados = extrair_linhas_tabela(tabela)
        if dados:
            todas_as_vagas = dados[:]
            identificador = tabela.get_attribute("id")
            if not identificador:
                return cabecalho, todas_as_vagas

            while True:
                proximo = driver.find_element(By.ID, f"{identificador}_next")
                if "ui-state-disabled" in (proximo.get_attribute("class") or ""):
                    break

                conteudo_anterior = tabela.get_attribute("innerHTML")
                driver.execute_script("arguments[0].click();", proximo)
                WebDriverWait(driver, TIMEOUT).until(
                    lambda d: d.find_element(By.ID, identificador).get_attribute("innerHTML")
                    != conteudo_anterior
                )
                _, vagas_da_pagina = extrair_linhas_tabela(
                    driver.find_element(By.ID, identificador)
                )
                todas_as_vagas.extend(vagas_da_pagina)

            return cabecalho, todas_as_vagas

    itens = driver.find_elements(
        By.CSS_SELECTOR, ".vaga, .job, .oportunidade, li"
    )
    dados = []
    for item in itens:
        texto = item.text.strip()
        if texto and len(texto) > 5:
            dados.append([texto])
    if dados:
        return ["Descrição da vaga"], dados

    return [], []


def converter_datas(cabecalho, linha):
    for indice, titulo in enumerate(cabecalho):
        titulo_normalizado = "".join(
            caractere
            for caractere in unicodedata.normalize("NFD", titulo.lower())
            if unicodedata.category(caractere) != "Mn"
        )
        if "inscric" not in titulo_normalizado or indice >= len(linha):
            continue
        try:
            linha[indice] = datetime.strptime(linha[indice], "%d/%m/%Y")
        except (TypeError, ValueError):
            pass
    return linha


def gerar_planilha(cabecalho, dados, caminho_saida="vagas_senac_pr.xlsx"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Vagas Disponíveis"

    fonte_padrao = "Calibri"

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(len(cabecalho), 1))
    titulo = ws.cell(row=1, column=1, value="Vagas Disponíveis - Senac PR")
    titulo.font = Font(name=fonte_padrao, size=16, bold=True, color="FFFFFF")
    titulo.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30
    for col in range(1, max(len(cabecalho), 1) + 1):
        ws.cell(row=1, column=col).fill = PatternFill(
            start_color="C0392B", end_color="C0392B", fill_type="solid"
        )

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(len(cabecalho), 1))
    sub = ws.cell(
        row=2,
        column=1,
        value=f"Extraído em {datetime.now().strftime('%d/%m/%Y %H:%M')} — "
        f"Fonte: curriculoweb.pr.senac.br",
    )
    sub.font = Font(name=fonte_padrao, size=9, italic=True, color="666666")
    sub.alignment = Alignment(horizontal="center")
    ws.row_dimensions[2].height = 18

    linha_cabecalho = 4

    fill_cabecalho = PatternFill(start_color="34495E", end_color="34495E", fill_type="solid")
    fonte_cabecalho = Font(name=fonte_padrao, size=11, bold=True, color="FFFFFF")
    borda_fina = Border(
        left=Side(style="thin", color="BFBFBF"),
        right=Side(style="thin", color="BFBFBF"),
        top=Side(style="thin", color="BFBFBF"),
        bottom=Side(style="thin", color="BFBFBF"),
    )

    if not cabecalho:
        cabecalho = ["Nenhum dado encontrado"]

    for col_idx, titulo_col in enumerate(cabecalho, start=1):
        cel = ws.cell(row=linha_cabecalho, column=col_idx, value=titulo_col)
        cel.font = fonte_cabecalho
        cel.fill = fill_cabecalho
        cel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cel.border = borda_fina
    ws.row_dimensions[linha_cabecalho].height = 22

    fill_par = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    fonte_dado = Font(name=fonte_padrao, size=10)

    linha_atual = linha_cabecalho + 1
    for i, linha_dados in enumerate(dados):
        linha_dados = converter_datas(cabecalho, linha_dados.copy())
        for col_idx, valor in enumerate(linha_dados, start=1):
            cel = ws.cell(row=linha_atual, column=col_idx, value=valor)
            cel.font = fonte_dado
            cel.border = borda_fina
            cel.alignment = Alignment(vertical="center", wrap_text=True)
            if isinstance(valor, datetime):
                cel.number_format = "dd/mm/yyyy"
            if i % 2 == 1:
                cel.fill = fill_par
        linha_atual += 1

    if not dados:
        ws.cell(
            row=linha_atual,
            column=1,
            value="Nenhuma vaga foi encontrada no momento da execução.",
        ).font = Font(name=fonte_padrao, italic=True, color="999999")
        linha_atual += 1

    for col_idx in range(1, len(cabecalho) + 1):
        letra = get_column_letter(col_idx)
        max_len = len(str(cabecalho[col_idx - 1]))
        for linha_dados in dados:
            if col_idx - 1 < len(linha_dados):
                max_len = max(max_len, len(str(linha_dados[col_idx - 1])))
        ws.column_dimensions[letra].width = min(max(max_len + 4, 14), 60)

    ws.freeze_panes = ws.cell(row=linha_cabecalho + 1, column=1)
    if dados:
        ultima_linha = linha_cabecalho + len(dados)
        ultima_coluna = get_column_letter(len(cabecalho))
        ws.auto_filter.ref = f"A{linha_cabecalho}:{ultima_coluna}{ultima_linha}"

    try:
        wb.save(caminho_saida)
    except PermissionError as erro:
        raise RuntimeError(
            f"Feche '{caminho_saida}' no Excel e execute o programa novamente."
        ) from erro
    return caminho_saida

def main():
    headless = "--visivel" not in sys.argv

    print("0) Iniciando o Google Chrome (pode levar alguns segundos)...", flush=True)
    driver = criar_driver(headless=headless)
    print("   -> Chrome iniciado com sucesso.", flush=True)

    try:
        print("1) Abrindo página institucional 'Trabalhe Conosco'...", flush=True)
        driver.get(URL_INICIAL)

        # espera o carregamento terminar e dá um tempo para os popups aparecerem
        WebDriverWait(driver, TIMEOUT).until(
            lambda d: d.execute_script("return document.readyState") == "complete"
        )
        time.sleep(2)
        print("   Fechando possíveis pop-ups/banners...", flush=True)
        fechar_popups(driver)
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight/2);")
        time.sleep(1)

        print("2) Clicando em 'não sou funcionário do Senac PR'...", flush=True)
        janelas_antes = driver.window_handles[:]
        try:
            clicar_por_texto(
                driver,
                ["não sou funcionário", "nao sou funcionario"],
                timeout=30,
            )
        except TimeoutException:
            raise RuntimeError("Não encontrei o link 'não sou funcionário do Senac PR'.")

        if len(driver.window_handles) > len(janelas_antes):
            trocar_para_nova_aba(driver, janelas_antes)

        WebDriverWait(driver, TIMEOUT).until(EC.url_contains("curriculoweb"))
        print(f"   -> Nova página: {driver.current_url}", flush=True)

        print("3) Clicando em 'vagas disponíveis'...", flush=True)
        janelas_antes = driver.window_handles[:]
        try:
            clicar_por_texto(driver, ["vagas dispon", "vagas"], timeout=30)
        except TimeoutException:
            raise RuntimeError("Não encontrei o link 'vagas disponíveis'.")
        if len(driver.window_handles) > len(janelas_antes):
            trocar_para_nova_aba(driver, janelas_antes)

        print("4) Extraindo dados das vagas...", flush=True)
        cabecalho, dados = extrair_vagas(driver)
        print(f"   -> {len(dados)} vaga(s) encontrada(s).", flush=True)

        print("5) Gerando planilha Excel...", flush=True)
        caminho = gerar_planilha(cabecalho, dados)
        print(f"   -> Planilha salva em: {caminho}", flush=True)

    finally:
        driver.quit()


if __name__ == "__main__":
    main()
