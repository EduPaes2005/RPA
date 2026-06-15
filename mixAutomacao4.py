import os
import re
import time
import fitz  # PyMuPDF para lidar com prints do desenho
import xlwings as xw # Manipulação do Excel aberta
from playwright.sync_api import sync_playwright, TimeoutError
from datetime import datetime

def log(mensagem, tipo="INFO"):
    """Função auxiliar para imprimir no terminal com horário e formatação."""
    hora = datetime.now().strftime("%H:%M:%S")
    cores = {
        "INFO": "\033[94m",    # Azul
        "SUCESSO": "\033[92m", # Verde
        "AVISO": "\033[93m",   # Amarelo
        "ERRO": "\033[91m",    # Vermelho
        "RESET": "\033[0m"     # Reseta a cor
    }
    cor = cores.get(tipo, cores["RESET"])
    print(f"[{hora}] {cor}[{tipo}]{cores['RESET']} {mensagem}")

def executar_rpa_criticos_alertas(responsavel_alvo="FABIO AZEVEDO"):
    log(f"Iniciando a Automação de Criticidade e Alertas (Filtro: {responsavel_alvo})...", "INFO")
    
    # =========================================================================
    # MÓDULO 1: PREPARAÇÃO DO EXCEL E DADOS
    # =========================================================================
    caminho_excel = os.path.abspath(r"C:\Users\C38866B\Desktop\Críticos e Alertas_10.03.26.xlsx")
    log(f"Procurando arquivo Excel em: {caminho_excel}", "INFO")
    
    try:
        app = xw.App(visible=True)
        app.display_alerts = False 
        wb = app.books.open(caminho_excel, update_links=True)
        
        planilha_criticos = wb.sheets['Críticos&Alertas']
        
        linha_atual = 8
        lista_materiais = []
        
        log(f"Lendo materiais a partir da linha {linha_atual}...", "INFO")
        
        while True:
            codigo_material = planilha_criticos.range(f'D{linha_atual}').value
            valor_coluna_c = planilha_criticos.range(f'C{linha_atual}').value
            responsavel_atual = planilha_criticos.range(f'K{linha_atual}').value
            
            if codigo_material is None:
                break
                
            # =================================================================
            # NOVO: FILTRO POR RESPONSÁVEL (COLUNA K)
            # =================================================================
            if responsavel_atual is None or str(responsavel_atual).strip().upper() != responsavel_alvo.upper():
                linha_atual += 1
                continue  # Pula a linha se não for o responsável alvo
            
            if isinstance(codigo_material, float):
                codigo_material = str(int(codigo_material))
            else:
                codigo_material = str(codigo_material).strip()
                
            if isinstance(valor_coluna_c, float):
                valor_coluna_c = str(int(valor_coluna_c))
            else:
                valor_coluna_c = str(valor_coluna_c).strip()
                
            lista_materiais.append({
                "linha": linha_atual,
                "codigo": codigo_material,
                "nome_aba_destino": f"Planilha{valor_coluna_c}"
            })
            
            print(f"-> Material capturado na linha {linha_atual}: {codigo_material}")
            linha_atual += 1
            
        log(f"Leitura concluída! Foram encontrados {len(lista_materiais)} materiais para {responsavel_alvo}.", "SUCESSO")
        
        return lista_materiais, wb
        
    except Exception as e:
        log(f"Erro ao acessar a planilha: {e}", "ERRO")
        app.quit()
        return None, None

# ---------------------------------------------------------
# MÓDULO 1.1: Captura Árvore de Itens
# ---------------------------------------------------------
def extrair_itens_validos_nivel_1(texto_arvore):
    """
    Filtra a árvore do MMS e retorna apenas códigos de Nível 1 únicos baseados 
    no NOME/DESCRIÇÃO do material, ignorando variações de códigos para o mesmo item,
    termos irrelevantes e códigos genéricos.
    """
    itens_validos = []
    nomes_vistos = set()
    
    for linha in texto_arvore.splitlines():
        linha_limpa = linha.strip()
        
        if not linha_limpa.startswith("1 -"):
            continue
            
        partes = [p.strip() for p in linha_limpa.split(" - ")]
        if len(partes) < 3:
            continue
            
        codigo = partes[1].upper()
        nome = " - ".join(partes[2:-1]).upper() if len(partes) > 3 else partes[2].upper()
        
        if "(NÃO RELEVANTE)" in linha_limpa.upper():
            continue
            
        if codigo.startswith(("DUMMY", "CABINE", "VAR", "CHASSI", "PROTECAO")):
            continue
            
        if nome not in nomes_vistos:
            nomes_vistos.add(nome)
            itens_validos.append(partes[1])
            
    return itens_validos

# ---------------------------------------------------------
# MÓDULO 2: WEB (Recebe a lista como argumento)
# ---------------------------------------------------------
def executar_automacao_web(materiais, wb):
    # Acessa a aba principal para pintar as células de status
    planilha_principal = wb.sheets['Críticos&Alertas']
    
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=500)
        context = browser.new_context()
        page = context.new_page()

        log("Acessando o MMS...", "INFO")
        page.goto("https://mmscur.cnhindustrial.ind.br/")
        
        frame = page.locator("#iframe").content_frame

        log("Realizando Login...", "INFO")
        frame.get_by_role("textbox", name="Login").fill("F09657C")
        
        senha = os.getenv("MMS_PASSWORD", "Caminhos012026**")
        frame.get_by_role("textbox", name="Senha de rede").fill(senha)
        
        frame.get_by_role("link", name="Idioma").click()
        frame.get_by_role("link", name="Português").click()
        
        frame.get_by_role("button", name="Entrar").click()

        log("Verificando Pop-up de Sessão...", "INFO")
        try:
            botao_manter = frame.get_by_role("button", name="Manter sessões")
            botao_manter.wait_for(timeout=3000)
            botao_manter.click()
        except TimeoutError:
            log("Pop-up não apareceu. Continuing...", "AVISO")

        log("Abrindo menu Ferramentas...", "INFO")
        frame.get_by_role("link", name="Ferramentas ").click()

        log("Acessando Explode BOM...", "INFO")
        frame.get_by_text("Explode BOM").click()

        log("Navegação MMS concluída com sucesso!", "SUCESSO")

        # =========================================================
        # INICIALIZAÇÃO ÚNICA DO IVIEW
        # =========================================================
        log("Abrindo o iView para encontrar os desenhos...", "INFO")
        page_iview = context.new_page()
        page_iview.goto("https://iview.cnhind.com/")

        try:
            page_iview.get_by_title("close this pop-up").click(timeout=3000)
        except TimeoutError:
            pass 

        log("Realizando Login no iView...", "INFO")
        page_iview.get_by_role("textbox", name="Enter Username").fill("C38866B")
        senha_iView = os.getenv("IVIEW_PASSWORD", "cnhi2026@cnhi2026")
        page_iview.get_by_role("textbox", name="Password").fill(senha_iView)
        page_iview.get_by_role("button", name="Login").click()
        page_iview.wait_for_load_state("networkidle")
        log("Login no iView concluído. Mantendo aba aberta.", "SUCESSO")
        # =========================================================

        # INÍCIO DO LOOP PRINCIPAL DO EXCEL
        for material in materiais:
            codigo = material["codigo"]
            linha_excel = material["linha"]
            
            # Mapeia a célula EXATA do material na Coluna D para pintar o background depois
            celula_codigo = planilha_principal.range(f'D{linha_excel}')
            
            print("\n" + "="*60)
            log(f"PROCESSANDO LINHA {linha_excel} | MATERIAL PRINCIPAL: {codigo}", "INFO")
            print("="*60)

            log(f"Realizando Implosão Completa...", "INFO")
            frame_interno = frame.locator("#layoutArea iframe").content_frame
            frame_interno.locator("#item").fill(codigo)
            
            caixa_resultado = frame_interno.locator("#result")
            try:
                caixa_resultado.evaluate("node => node.value = ''")
                caixa_resultado.evaluate("node => node.innerText = ''")
            except:
                pass
            
            frame_interno.get_by_role("button", name="Implosão Completa").click()
            log("Extraindo árvore de itens (Nível 1)...", "INFO")
            
            itens_extraidos = []
            texto_arvore = ""
            
            for tentativa in range(15):
                page.wait_for_timeout(1000)
                
                try:
                    texto_arvore = caixa_resultado.input_value()
                except:
                    texto_arvore = caixa_resultado.inner_text()
                
                if texto_arvore and "1 -" in texto_arvore:
                    itens_extraidos = extrair_itens_validos_nivel_1(texto_arvore)
                    if itens_extraidos:
                        break

            if itens_extraidos:
                log(f"Foram encontrados {len(itens_extraidos)} itens de Nível 1 na árvore.", "SUCESSO")
                desenho_colado_com_sucesso = False
                encontrou_algum_balao = False 
                
                # INICIALIZA A COLUNA NA 'C' (Índice 3 do Excel)
                coluna_imagem_atual = 3 
                
                for item_bruto in itens_extraidos:
                    
                    # SEMPRE QUE TESTAR UM NOVO ITEM DE NÍVEL 1, RESETA PARA O TOPO DA PLANILHA
                    linha_imagem_atual = 1 
                    
                    if item_bruto.upper().endswith('P'):
                        item_nivel_1 = item_bruto[:-1]
                    else:
                        item_nivel_1 = item_bruto
                        
                    log(f"Testando o item {item_nivel_1} no iView...", "INFO")
                    
                    campo_busca = page_iview.locator("input[name='part_number']")
                    campo_busca.click()
                    campo_busca.press("ControlOrMeta+a") 
                    campo_busca.fill(item_nivel_1) 
                    page_iview.get_by_role("button", name="Submit Query").nth(1).click()

                    # =====================================================================
                    # NOVA LÓGICA DE VALIDAÇÃO (FAST-FAIL)
                    # =====================================================================
                    # Aguarda o servidor do iView responder e o HTML ser renderizado
                    page_iview.wait_for_load_state("domcontentloaded")
                    
                    try:
                        # Espera no máximo 1 segundo para ver se a mensagem de erro aparece
                        page_iview.get_by_text("NO items were found matching your input!!!").wait_for(state="visible", timeout=1000)
                        
                        # Se o código chegar aqui, significa que a mensagem vermelha apareceu!
                        log(f"Sem desenho no iView para o item {item_nivel_1} (Recusa instantânea).", "AVISO")
                        log("Tentando o próximo da árvore...", "INFO")
                        
                        # Clica no botão Clear All para resetar os campos de busca para a próxima iteração
                        page_iview.get_by_role("button", name="Clear All").first.click()
                        continue # Pula imediatamente para o próximo item do for!
                        
                    except TimeoutError:
                        # Se a mensagem de erro NÃO apareceu após o clique, assumimos que o item existe
                        pass 
                    # =====================================================================

                    try:
                        with page_iview.expect_download(timeout=8000) as download_info:
                            page_iview.get_by_role("link", name=item_nivel_1).last.click(timeout=8000) 
                        
                        download = download_info.value
                        os.makedirs("downloads", exist_ok=True)
                        caminho_pdf = f"./downloads/{item_nivel_1}.pdf"
                        download.save_as(caminho_pdf)
                        
                        log(f"PDF salvo em: {caminho_pdf}", "SUCESSO")
                        
                        # Retorna 3 valores: Macro, Micros e o Status do Balão (True/False)
                        caminho_macro, caminhos_micros, encontrou_balao = gerar_prints_do_pdf(caminho_pdf, codigo)
                        
                        if caminho_macro and caminhos_micros:
                            aba_destino = material["nome_aba_destino"]
                            log(f"Colando prints na aba '{aba_destino}' (Linha {linha_imagem_atual}, Coluna índice {coluna_imagem_atual})...", "INFO")
                            
                            macro_absoluto = os.path.abspath(caminho_macro)
                            unique_id = str(int(time.time() * 1000))[-6:] 
                            
                            try:
                                planilha_alvo = wb.sheets[aba_destino]
                                
                                # Usando índice matricial (linha, coluna) em vez de f'C{linha}'
                                celula_ancora_macro = planilha_alvo.range((linha_imagem_atual, coluna_imagem_atual))
                                
                                pic_macro = planilha_alvo.pictures.add(
                                    macro_absoluto, 
                                    name=f"Macro_{codigo}_{item_nivel_1}_{unique_id}", 
                                    top=celula_ancora_macro.top, 
                                    left=celula_ancora_macro.left
                                )
                                pic_macro.height = 400.25 
                                
                                # Desce as linhas verticalmente para as Micros deste mesmo item
                                altura_linha_excel = celula_ancora_macro.height
                                linhas_ocupadas_macro = int(pic_macro.height / altura_linha_excel) + 2
                                linha_imagem_atual += linhas_ocupadas_macro
                                
                                for i, caminho_micro in enumerate(caminhos_micros):
                                    micro_absoluto = os.path.abspath(caminho_micro)
                                    celula_ancora_micro = planilha_alvo.range((linha_imagem_atual, coluna_imagem_atual))
                                    
                                    pic_micro = planilha_alvo.pictures.add(
                                        micro_absoluto, 
                                        name=f"Micro_{i}_{codigo}_{item_nivel_1}_{unique_id}", 
                                        top=celula_ancora_micro.top, 
                                        left=celula_ancora_micro.left
                                    )
                                    pic_micro.height = 329.38
                                    
                                    altura_linha_excel = celula_ancora_micro.height
                                    linhas_ocupadas_micro = int(pic_micro.height / altura_linha_excel) + 1
                                    
                                    linha_imagem_atual += (linhas_ocupadas_micro + 2)
                                    time.sleep(0.3)
                                    
                                log(f"Imagens coladas para o item {item_nivel_1} do material {codigo}!", "SUCESSO")
                                desenho_colado_com_sucesso = True
                                
                                # FEEDBACK VISUAL NA PLANILHA
                                if encontrou_balao:
                                    encontrou_algum_balao = True
                                
                                # =======================================================================
                                # LÓGICA DE AFASTAMENTO HORIZONTAL: Move a coluna para o PRÓXIMO Nível 1
                                # =======================================================================
                                largura_coluna_excel = celula_ancora_macro.width
                                colunas_ocupadas = int(pic_macro.width / largura_coluna_excel)
                                
                                # Incrementa o índice da coluna atual + 2 colunas de "respiro/margem" 
                                # para que o próximo item Nível 1 cole com um bom distanciamento
                                coluna_imagem_atual += (colunas_ocupadas + 2)
                                
                            except Exception as e:
                                log(f"Erro ao colar as imagens na aba '{aba_destino}'! Detalhes: {e}", "ERRO")
                                
                    except TimeoutError:
                        log(f"Sem desenho no iView para o item {item_nivel_1}.", "AVISO")
                        log("Tentando o próximo da árvore...", "INFO")
                        continue 

                if desenho_colado_com_sucesso:
                    if encontrou_algum_balao:
                        celula_codigo.color = (0, 176, 80)
                    else:
                        celula_codigo.color = (255, 255, 0)
                else:
                    log(f"Nenhum dos {len(itens_extraidos)} itens possuía desenho no iView para o material {codigo}.", "ERRO")
                    # FEEDBACK VISUAL NA PLANILHA
                    celula_codigo.color = (255, 0, 0) # Vermelho (Nenhum PDF encontrado ou sem imagens)
            else:
                log("O tempo esgotou (15s) ou a árvore veio sem itens de Nível 1.", "AVISO")
                # FEEDBACK VISUAL NA PLANILHA
                celula_codigo.color = (255, 0, 0) # Vermelho (Árvore vazia/não relevante)

# ---------------------------------------------------------
# MÓDULO 3: PRINTS (Captura as prints em PDFs Multipágina)
# ---------------------------------------------------------
def gerar_prints_do_pdf(caminho_pdf, codigo_item):
    log(f"Processando arquivo PDF para o código: {codigo_item}...", "INFO")
    
    try:
        doc = fitz.open(caminho_pdf)
        matriz_alta_resolucao = fitz.Matrix(2, 2)
        codigo_limpo = codigo_item.lstrip('0')
        
        item_numero = None
        rect_tabela = None
        pagina_tabela = None
        
        # =========================================================================
        # PASSO 1: ENCONTRAR O NÚMERO DO ITEM NA TABELA (BOM) - VIA SOBREPOSIÇÃO
        # =========================================================================
        for num_pagina in range(len(doc)):
            pagina = doc[num_pagina]
            palavras_na_pagina = pagina.get_text("words")
            
            ocorrencias_codigo = [w for w in palavras_na_pagina if w[4].strip().lstrip('0') == codigo_limpo]
            
            for w_part in ocorrencias_codigo:
                # Eixo Y superior e inferior do Part Number
                top_y = w_part[1]
                bot_y = w_part[3]
                
                candidatos_esquerda = []
                
                for w in palavras_na_pagina:
                    # Verifica se está à esquerda
                    if w[0] < w_part[0] and (w_part[0] - w[0]) < 800:
                        # Calcula a interseção vertical (overlap) entre a palavra e o Part Number
                        overlap = max(0, min(bot_y, w[3]) - max(top_y, w[1]))
                        if overlap > 0:
                            candidatos_esquerda.append((w, overlap))
                            
                if candidatos_esquerda:
                    # Encontra a maior sobreposição (a verdadeira linha do material)
                    max_overlap = max(c[1] for c in candidatos_esquerda)
                    
                    # Filtra palavras que pertencem a esta linha (têm pelo menos 80% do overlap máximo)
                    # Isso ignora completamente a linha de cima e a linha de baixo!
                    palavras_da_linha = [c[0] for c in candidatos_esquerda if c[1] >= max_overlap * 0.8]
                    palavras_da_linha.sort(key=lambda w: w[0]) # Ordena da esquerda para a direita
                    
                    # O Item Number é o primeiro número válido encontrado na linha
                    for w in palavras_da_linha:
                        texto = w[4].strip()
                        # Quebra textos grudados (ex: "20 22" vira "20")
                        primeira_parte = re.split(r'\s+', texto)[0] if texto else ""
                        
                        if primeira_parte.isdigit() and len(primeira_parte) <= 3 and primeira_parte != codigo_limpo:
                            item_numero = primeira_parte
                            rect_tabela = fitz.Rect(w_part[:4])
                            pagina_tabela = num_pagina
                            break
                
                if item_numero:
                    break 
            
            if not rect_tabela and ocorrencias_codigo:
                rect_tabela = fitz.Rect(ocorrencias_codigo[0][:4])
                pagina_tabela = num_pagina
            
            if rect_tabela:
                break
                
        if not rect_tabela:
            log("Código não encontrado na tabela de nenhuma página do PDF.", "AVISO")
            doc.close()
            return None, None, False
            
        log(f"Código {codigo_item} processado na BOM da página {pagina_tabela + 1}.", "SUCESSO")
        if item_numero:
            log(f"Material mapeado perfeitamente para o Balão/ITEM {item_numero}.", "INFO")
        else:
            log("Não foi possível descobrir o número do balão na tabela.", "AVISO")

        # =========================================================================
        # PASSO 2: CAÇAR O BALÃO E AS NOTAS EM TODAS AS PÁGINAS DO PDF
        # =========================================================================
        caminhos_micros = []
        caminho_macro = None
        areas_finais_globais = []
        
        if item_numero:
            for num_pagina in range(len(doc)):
                pagina = doc[num_pagina]
                palavras_na_pagina = pagina.get_text("words")
                
                rect_page = pagina.rect
                margem_x = rect_page.width * 0.045 
                margem_y = rect_page.height * 0.045

                areas_balao_exatas = []
                areas_notas_exatas = []
                
                for w in palavras_na_pagina:
                    if w[4].strip() == item_numero:
                        area = fitz.Rect(w[:4])
                        
                        na_margem = (area.x0 < margem_x or area.x1 > rect_page.width - margem_x or
                                     area.y0 < margem_y or area.y1 > rect_page.height - margem_y)
                                     
                        if int(item_numero) > 30:
                            na_margem = False
                        
                        na_tabela = False
                        if num_pagina == pagina_tabela:
                            na_tabela = abs(area.y0 - rect_tabela.y0) <= 30 and abs(area.x0 - rect_tabela.x0) < 500
                        
                        if na_tabela or na_margem:
                            continue
                        
                        zona_isolamento = fitz.Rect(area.x0 - 55, area.y0 - 15, area.x1 + 55, area.y1 + 15)
                        contem_letras_vizinhas = False
                        
                        for w_viz in palavras_na_pagina:
                            if w_viz == w: continue
                            texto_viz = w_viz[4].strip()
                            
                            if any(c.isalpha() for c in texto_viz):
                                if fitz.Rect(w_viz[:4]).intersects(zona_isolamento):
                                    contem_letras_vizinhas = True
                                    break
                                    
                        if contem_letras_vizinhas:
                            areas_notas_exatas.append((area, "Menção em Nota", num_pagina))
                        else:
                            areas_balao_exatas.append((area, "Balão Genuíno", num_pagina))
                
                for area_obj, tipo, n_pag in areas_balao_exatas + areas_notas_exatas:
                    is_dupe = False
                    for f_area, f_tipo, f_pag in areas_finais_globais:
                        if f_pag == n_pag and abs(area_obj.x0 - f_area.x0) < 15 and abs(area_obj.y0 - f_area.y0) < 15:
                            is_dupe = True
                            break
                    if not is_dupe:
                        areas_finais_globais.append((area_obj, tipo, n_pag))

        # =========================================================================
        # PASSO 3: DESENHO VISUAL (MARKUP) E GERAÇÃO DOS PRINTS
        # =========================================================================
        cor_vermelha = (1, 0, 0)
        espessura_linha = 2.5
        
        if areas_finais_globais:
            for area_obj, tipo, n_pag in areas_finais_globais:
                pagina_alvo = doc[n_pag]
                shape = pagina_alvo.new_shape()
                
                cx = (area_obj.x0 + area_obj.x1) / 2
                cy = (area_obj.y0 + area_obj.y1) / 2
                r = max(area_obj.width, area_obj.height) / 2 + 8 
                
                circle_rect = fitz.Rect(cx - r, cy - r, cx + r, cy + r)
                shape.draw_oval(circle_rect)
                
                offset = r * 0.707 
                p_end = fitz.Point(cx + offset, cy - offset)
                p_start = fitz.Point(cx + offset + 40, cy - offset - 40) 
                
                p_wing1 = fitz.Point(p_end.x + 12, p_end.y)
                p_wing2 = fitz.Point(p_end.x, p_end.y - 12)
                
                shape.draw_line(p_start, p_end)
                shape.draw_line(p_end, p_wing1)
                shape.draw_line(p_end, p_wing2)
                
                shape.finish(color=cor_vermelha, width=espessura_linha)
                shape.commit() 

            contador_micro = 1
            for area_obj, tipo, n_pag in areas_finais_globais:
                pagina_alvo = doc[n_pag]
                
                if not caminho_macro:
                    log("Gerando Print MACRO com marcações...", "INFO")
                    pix_macro = pagina_alvo.get_pixmap(matrix=matriz_alta_resolucao)
                    caminho_macro = f"./downloads/MACRO_{codigo_item}.png"
                    pix_macro.save(caminho_macro)

                log(f"Capturando {tipo} {item_numero} na pág {n_pag + 1} (Ocorrência {contador_micro})...", "SUCESSO")
                
                padding = 250
                retangulo_expandido = fitz.Rect(
                    max(0, area_obj.x0 - padding),
                    max(0, area_obj.y0 - padding),
                    area_obj.x1 + padding,
                    area_obj.y1 + padding
                )
                
                pix_micro = pagina_alvo.get_pixmap(matrix=matriz_alta_resolucao, clip=retangulo_expandido)
                caminho_micro_atual = f"./downloads/MICRO_{contador_micro}_{codigo_item}.png"
                pix_micro.save(caminho_micro_atual)
                caminhos_micros.append(caminho_micro_atual)
                
                contador_micro += 1
                
            doc.close()
            return caminho_macro, caminhos_micros, True
            
        else:
            if item_numero:
                log("Balão não mapeado visualmente no desenho em nenhuma página após filtros.", "AVISO")
            log("Utilizando Fallback: Recorte direto da Tabela e aplicando marcação.", "AVISO")
            
            pagina_alvo = doc[pagina_tabela]
            shape = pagina_alvo.new_shape()
            
            rect_expanded = fitz.Rect(rect_tabela.x0 - 5, rect_tabela.y0 - 5, rect_tabela.x1 + 5, rect_tabela.y1 + 5)
            shape.draw_rect(rect_expanded)
            
            p_end = fitz.Point(rect_expanded.x0, rect_expanded.y0)
            p_start = fitz.Point(rect_expanded.x0 - 40, rect_expanded.y0 - 40)
            p_wing1 = fitz.Point(p_end.x - 12, p_end.y)
            p_wing2 = fitz.Point(p_end.x, p_end.y - 12)
            
            shape.draw_line(p_start, p_end)
            shape.draw_line(p_end, p_wing1)
            shape.draw_line(p_end, p_wing2)
            
            shape.finish(color=cor_vermelha, width=espessura_linha)
            shape.commit()
            
            pix_macro = pagina_alvo.get_pixmap(matrix=matriz_alta_resolucao)
            caminho_macro = f"./downloads/MACRO_{codigo_item}.png"
            pix_macro.save(caminho_macro)
            
            padding = 250
            ret_fallback = fitz.Rect(
                max(0, rect_tabela.x0 - padding),
                max(0, rect_tabela.y0 - padding),
                rect_tabela.x1 + padding,
                rect_tabela.y1 + padding
            )
            pix_micro = pagina_alvo.get_pixmap(matrix=matriz_alta_resolucao, clip=ret_fallback)
            caminho_micro = f"./downloads/MICRO_1_{codigo_item}.png"
            pix_micro.save(caminho_micro)
            
            doc.close()
            return caminho_macro, [caminho_micro], False
            
    except Exception as e:
        log(f"Erro ao processar o PDF {caminho_pdf}. Detalhes: {e}", "ERRO")
        return None, None, False

if __name__ == "__main__":
    # É possível modificar o analista alvo alterando a string abaixo
    materiais_extraidos, workbook = executar_rpa_criticos_alertas(responsavel_alvo="FABIO AZEVEDO")
    
    if materiais_extraidos and workbook:
        executar_automacao_web(materiais_extraidos, workbook)
    else:
        print("Automação cancelada: Nenhum material correspondente encontrado no Excel.")