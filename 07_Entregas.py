import os
import re
import shutil
import tempfile
from datetime import datetime
from playwright.sync_api import Playwright, sync_playwright, expect
from dotenv import load_dotenv
from openpyxl import load_workbook

# Carrega as variáveis do arquivo .env
load_dotenv(dotenv_path=".pass")

# Recupera os dados centralizados
usuario = os.getenv("CPFL_USER")
senha = os.getenv("CPFL_PASS")

def is_github_actions():
    """Detecta se está rodando no GitHub Actions"""
    return os.getenv("GITHUB_ACTIONS") == "true"

def get_headless():
    """Retorna True para headless no GitHub, False para Windows local"""
    if is_github_actions():
        return True  # GitHub Actions: sem interface gráfica
    return False  # Windows: mostra janela

def download_cronograma_sharepoint():
    """Baixa o cronograma do SharePoint Workspace para o runner do GitHub Actions."""
    import requests
    from urllib.parse import urlparse

    client_id = os.getenv("SP_CLIENT_ID", "").strip()
    client_secret = os.getenv("SP_CLIENT_SECRET", "").strip()
    tenant_id = os.getenv("SP_TENANT_ID", "").strip()
    site_url = "https://engelmigproject.sharepoint.com/sites/LEC_ENGELMIG"

    if not client_id or not client_secret or not tenant_id:
        raise RuntimeError(
            "Credenciais SP_CLIENT_ID, SP_CLIENT_SECRET e SP_TENANT_ID "
            "não configuradas para baixar o cronograma."
        )

    token_response = requests.post(
        f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token",
        data={
            "grant_type": "client_credentials",
            "client_id": client_id,
            "client_secret": client_secret,
            "scope": "https://graph.microsoft.com/.default",
        },
        timeout=30,
    )
    token_response.raise_for_status()
    token = token_response.json()["access_token"]
    headers = {"Authorization": f"Bearer {token}"}

    parsed = urlparse(site_url)
    site_response = requests.get(
        f"https://graph.microsoft.com/v1.0/sites/{parsed.netloc}:/{parsed.path.strip('/')}",
        headers=headers,
        timeout=30,
    )
    site_response.raise_for_status()
    site_id = site_response.json()["id"]

    drives_response = requests.get(
        f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives",
        headers=headers,
        timeout=30,
    )
    drives_response.raise_for_status()
    drive_id = next(
        drive["id"]
        for drive in drives_response.json().get("value", [])
        if drive.get("name") == "Workspace"
    )

    nome_arquivo = "Cronograma_2026_Consolidado.xlsx"
    download_response = requests.get(
        f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}"
        f"/root:/BI_LEC/00_Cronograma/{nome_arquivo}:/content",
        headers=headers,
        timeout=60,
    )
    download_response.raise_for_status()

    arquivo_temporario = tempfile.NamedTemporaryFile(
        suffix=".xlsx", delete=False
    )
    arquivo_temporario.write(download_response.content)
    arquivo_temporario.close()
    return arquivo_temporario.name

def get_periodo_cronograma():
    caminho_env = os.getenv("CRONOGRAMA_2026")
    caminho = caminho_env or (
        r"C:\Users\paulo.janio\OneDrive - ENGELMIG ENERGIA LTDA\BI_LEC_SQL\Z0_Dados\D1_Cronograma\Cronograma_2026_Consolidado.xlsx"
    )
    mes_referencia = os.getenv("MES_REFERENCIA") or datetime.now().strftime("%Y-%m")

    caminho_leitura = caminho
    arquivo_temporario = None

    if is_github_actions():
        arquivo_temporario = download_cronograma_sharepoint()
        caminho_leitura = arquivo_temporario

    try:
        load_workbook(caminho_leitura, read_only=True, data_only=True).close()
    except PermissionError:
        arquivo_temporario = tempfile.NamedTemporaryFile(
            suffix=".xlsx", delete=False
        )
        arquivo_temporario.close()
        shutil.copy2(caminho, arquivo_temporario.name)
        caminho_leitura = arquivo_temporario.name

    try:
        workbook = load_workbook(caminho_leitura, read_only=True, data_only=True)
        sheet = workbook["CRONOGRAMA"]
        cabecalhos = {
            celula.value: celula.column
            for celula in sheet[1]
            if celula.value
        }

        if "Mes_Referencia" not in cabecalhos or "Dia_Entrega" not in cabecalhos:
            raise RuntimeError(
                "A planilha CRONOGRAMA precisa conter Mes_Referencia e Dia_Entrega."
            )

        coluna_mes = cabecalhos["Mes_Referencia"]
        coluna_entrega = cabecalhos["Dia_Entrega"]
        datas_entrega = []

        for linha in range(2, sheet.max_row + 1):
            valor_mes = sheet.cell(linha, coluna_mes).value
            if isinstance(valor_mes, datetime):
                mes_linha = valor_mes.strftime("%Y-%m")
            else:
                mes_linha = str(valor_mes).strip()[:7]

            if mes_linha == mes_referencia:
                valor_entrega = sheet.cell(linha, coluna_entrega).value
                if isinstance(valor_entrega, datetime):
                    datas_entrega.append(valor_entrega)

        workbook.close()

        if not datas_entrega:
            raise RuntimeError(
                f"Nenhuma data Dia_Entrega encontrada para Mes_Referencia={mes_referencia}."
            )

        data_inicio = min(datas_entrega)
        data_fim = max(datas_entrega)
        return data_inicio.strftime("%d/%m/%Y"), data_fim.strftime("%d/%m/%Y")
    finally:
        if arquivo_temporario:
            caminho_temporario = (
                arquivo_temporario
                if isinstance(arquivo_temporario, str)
                else arquivo_temporario.name
            )
            os.remove(caminho_temporario)

def run(playwright: Playwright) -> None:
    # Detecta ambiente e configura headless automaticamente
    headless_mode = get_headless()
    ambiente = "GitHub Actions" if is_github_actions() else "Windows Local"
    print(f"🏗️ Ambiente: {ambiente} | Modo headless: {headless_mode}")
    
    # slow_mo garante que o site acompanhe a digitação e cliques
    browser = playwright.chromium.launch(headless=headless_mode, slow_mo=600)
    context = browser.new_context(viewport={'width': 1920, 'height': 1080})
    page = context.new_page()
    
    # 1. ACESSO E LOGIN
    print("🌐 Fazendo login...")
    page.goto("https://cwsilecprd.cpfl.com.br:8443/cwsilecportal/view/login", timeout=60000)

    # Espera obrigatória de até 60s para a página estar pronta
    usuario_input = page.get_by_role("textbox", name="Usuário")
    usuario_input.wait_for(state="visible", timeout=60000)
    usuario_input.fill(usuario)
    
    page.get_by_role("textbox", name="Senha").fill(senha)
    page.get_by_role("button", name="Login").click()
    
    # Aguarda a tela pós-login carregar completamente
    page.wait_for_load_state("networkidle", timeout=60000)

    # 2. NAVEGAÇÃO
    print("📊 Navegando para Relatório de Efetividade...")
    menu_relatorios = page.get_by_text("Relatórios").nth(1)
    menu_relatorios.wait_for(state="visible", timeout=60000)
    menu_relatorios.click()
    
    # Atraso estratégico para aguardar a abertura visual do dropdown do menu
    page.wait_for_timeout(2000)
    
    page.get_by_text("LEC", exact=True).first.click()
    page.get_by_text("Relatório de Efetividade de").click()

    # 3. DATAS DINÂMICAS
    data_inicio, data_fim = get_periodo_cronograma()
    
    print(f"📅 Relatório de Efetividade: {data_inicio} até {data_fim}")

    # Preenche Data Início (j_idt93:0)
    page.locator("input[name=\"j_idt93:0:j_idt99\"]").click()
    page.keyboard.type(data_inicio)
    page.keyboard.press("Tab")

    # Preenche Data Fim (j_idt93:1)
    page.keyboard.type(data_fim)
    page.keyboard.press("Tab")

    # 4. FILTROS (EMPRESA -> REGIONAL -> CIDADE)
    # Usando clique no texto exato para garantir a seleção correta
    
    # Empresas
    print("🏢 Selecionando Empresas...")
    for emp in ["PAULISTA", "PIRATININGA"]:
        page.keyboard.type(emp)
        page.get_by_text(emp, exact=True).first.click()
    page.keyboard.press("Tab")
    
    # Regionais (Unidade de Negócio)
    print("📍 Selecionando Regionais...")
    for reg in ["PAULISTA-NOROESTE", "PIRATININGA-OESTE"]:
        page.keyboard.type(reg)
        page.get_by_text(reg, exact=True).first.click()
    page.keyboard.press("Tab")

    # Cidades
    print("🏙️ Selecionando Cidades...")
    cidades = [
        "BAURU", "BOTUCATU", "JAU", "MARILIA", "INDAIATUBA", 
        "JUNDIAI [B]", "ITU", "MAIRINQUE", "SOROCABA [B]"
    ]
    
    for cid in cidades:
        page.keyboard.type(cid)
        try:
            # Tenta o clique exato para não confundir Jundiaí [A] com [B]
            page.get_by_text(cid, exact=True).first.click()
        except:
            page.keyboard.press("Enter")
            
    page.keyboard.press("Tab")

    # 5. FINALIZAÇÃO
    print("🚀 Gerando Background...")
    page.get_by_role("button", name="Gerar Background").click()

    print("✅ Relatório solicitado com sucesso!")
    page.wait_for_timeout(3000)

    # Tentativa de Logout para liberar a sessão no servidor da CPFL
    try:
        print("Deslogando do sistema para liberar a sessão...")
        import re
        page.get_by_role("menuitem", name=re.compile("Logout", re.IGNORECASE)).click(force=True, timeout=5000)
        page.wait_for_load_state("networkidle", timeout=5000)
        print("Sessão encerrada com sucesso.")
    except Exception as e:
        print(f"Aviso: Não foi possível deslogar automaticamente. {e}")

    context.close()
    browser.close()

# Ponto de entrada
if __name__ == "__main__":
    print(f"⏰ Início: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    with sync_playwright() as playwright:
        run(playwright)
    print(f"🏁 Fim: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")