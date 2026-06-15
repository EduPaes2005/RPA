import fitz # Importação do PyMuPDF para lidar com o arquivo
import os

def gerar_prints_do_pdf(caminho_pdf, codigo_item):
    print(f"   [PDF-Engine] Analisando arquivo: {caminho_pdf}")
    
    try:
        doc = fitz.open(caminho_pdf)
        
        # Varre todas as páginas do PDF
        for num_pagina in range(len(doc)):
            pagina = doc[num_pagina]
            
            # O "Ctrl+F" do robô: retorna as coordenadas exatas do texto na folha
            areas_encontradas = pagina.search_for(codigo_item)
            
            if areas_encontradas:
                print(f"   [PDF-Engine] -> Código {codigo_item} encontrado na página {num_pagina + 1}!")
                
                # Pega a primeira vez que o código aparece na página
                retangulo_texto = areas_encontradas[0]
                
                # Aumenta a qualidade da imagem (Zoom de 2x)
                matriz_alta_resolucao = fitz.Matrix(2, 2) 
                
                # ------------------------------------------------
                # 1. GERA O PRINT MACRO (A página inteira)
                # ------------------------------------------------
                pix_macro = pagina.get_pixmap(matrix=matriz_alta_resolucao)
                caminho_macro = f"./downloads/MACRO_{codigo_item}.png"
                pix_macro.save(caminho_macro)
                
                # ------------------------------------------------
                # 2. GERA O PRINT MICRO (Recorte com zoom)
                # ------------------------------------------------
                # Expande o retângulo original em 150 pixels para todos os lados
                # (Você pode aumentar ou diminuir esse valor para ajustar o zoom)
                retangulo_expandido = fitz.Rect(
                    max(0, retangulo_texto.x0 - 150),
                    max(0, retangulo_texto.y0 - 150),
                    retangulo_texto.x1 + 150,
                    retangulo_texto.y1 + 150
                )
                
                # Renderiza apenas o pedaço recortado
                pix_micro = pagina.get_pixmap(matrix=matriz_alta_resolucao, clip=retangulo_expandido)
                caminho_micro = f"./downloads/MICRO_{codigo_item}.png"
                pix_micro.save(caminho_micro)
                
                print("   [PDF-Engine] -> Prints Macro e Micro salvos com sucesso!")
                doc.close()
                return caminho_macro, caminho_micro
                
        print("   [PDF-Engine] -> AVISO: Código não encontrado em nenhuma página do PDF.")
        doc.close()
        return None, None
        
    except Exception as e:
        print(f"   [PDF-Engine] -> Erro ao processar o PDF: {e}")
        return None, None