import xlwings as xw
import os

def extrair_materiais_excel():
    # Substitua pelo caminho real da sua pasta sincronizada do SharePoint/OneDrive
    caminho_arquivo = r"C:\Users\C38866B\OneDrive - CNH Industrial\Análise de STOPPER - General\Críticos e Alertas _10.03.26.xlsx"
    
    print("1. Abrindo a planilha no Excel...")
    # visible=True permite que você veja o Excel abrindo. 
    app = xw.App(visible=True) 
    
    try:
        wb = app.books.open(caminho_arquivo)
        
        # Acessa a aba específica
        planilha_criticos = wb.sheets['Críticos&Alertas']
        
        linha_atual = 95
        lista_materiais = []
        
        print(f"2. Lendo materiais a partir da linha {linha_atual}...")
        
        # Cria um loop que desce a coluna D até encontrar uma célula vazia
        while True:
            # Pega o valor da coluna D (Ex: D95)
            codigo_material = planilha_criticos.range(f'D{linha_atual}').value
            
            # Se a célula estiver vazia (None), interrompe o loop
            if codigo_material is None:
                break
            
            # Tratamento rápido: no Excel, códigos numéricos podem vir como float (ex: 84194050.0)
            if isinstance(codigo_material, float):
                codigo_material = str(int(codigo_material))
            else:
                codigo_material = str(codigo_material).strip()
                
            lista_materiais.append({
                "linha": linha_atual,
                "codigo": codigo_material
            })
            
            print(f"-> Material capturado na linha {linha_atual}: {codigo_material}")
            linha_atual += 1
            
        print(f"3. Leitura concluída! Foram encontrados {len(lista_materiais)} materiais.")
        
        # Vamos retornar a lista e a referência do arquivo (wb) 
        # para podermos colar as imagens depois!
        return lista_materiais, wb
        
    except Exception as e:
        print(f"Erro ao acessar a planilha: {e}")
        app.quit()
        return None, None

if __name__ == "__main__":
    materiais, workbook = extrair_materiais_excel()