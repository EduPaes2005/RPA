from playwright.sync_api import sync_playwright, TimeoutError
import os

def iniciar_navegacao_mms():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=500)
        context = browser.new_context()
        page = context.new_page()

        print("1. Acessando o MMS...")
        page.goto("https://mmscur.cnhindustrial.ind.br/")

        # Isolamos o iframe em uma variável para deixar o código mais limpo e orientado
        frame = page.locator("#iframe").content_frame

        print("2. Realizando Login (via iframe)...")
        frame.get_by_role("textbox", name="Login").fill("F09657C")
        
        # Mantenha sua senha segura ou insira a string diretamente aqui para o teste
        senha = os.getenv("MMS_PASSWORD", "Caminhos012026**")
        frame.get_by_role("textbox", name="Senha de rede").fill(senha)
        
        # Opcional: só descomente se o sistema realmente exigir clicar no idioma toda vez
        frame.get_by_role("link", name="Idioma").click()
        frame.get_by_role("link", name="Português").click()
        
        frame.get_by_role("button", name="Entrar").click()

        print("3. Verificando Pop-up de Sessão...")
        try:
            # Espera até 3 segundos pelo botão. Se não aparecer, segue o fluxo.
            botao_manter = frame.get_by_role("button", name="Manter sessões")
            botao_manter.wait_for(timeout=3000)
            botao_manter.click()
            print("-> Pop-up 'Manter sessões' aceito.")
        except TimeoutError:
            print("-> Pop-up não apareceu. Continuando...")

        print("4. Abrindo menu Ferramentas...")
        frame.get_by_role("link", name="Ferramentas ").click()

        print("5. Acessando Explode BOM...")
        frame.get_by_text("Explode BOM").click()

        print("Navegação inicial do MMS concluída com sucesso!")
        
        # Pausa para inspecionarmos o resultado na tela
        page.pause()

if __name__ == "__main__":
    iniciar_navegacao_mms()