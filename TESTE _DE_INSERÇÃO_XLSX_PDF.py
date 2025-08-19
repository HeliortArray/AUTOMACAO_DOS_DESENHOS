import win32com.client
import pythoncom
from PIL import ImageGrab
import fitz  # PyMuPDF
 
def inserir_imagem_excel():
    
    # Inicializa o Excel
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    
    # Abre o arquivo Excel
    wb = excel.Workbooks.Open(r"C:\Users\Helio.Alves\Downloads\Tabela Preenchimento Des. Fundaçao.xlsx")
    ws = wb.Sheets("Micropilote")
    
    # Seleciona o intervalo
    rng = ws.Range("A5:O12")
    rng.CopyPicture(Appearance=1, Format=2)  # 1 = como mostrado, 2 = bitmap
    
    # Captura a imagem da área de transferência
    image = ImageGrab.grabclipboard()
    image_path = r"C:\Users\Helio.Alves\OneDrive - Array Technologies, Inc\Documentos\GitHub\AUTOMAÇÃO DE DESENHO\DESENVOLVIMENTO PDF\FERRAMENTA_BLOCO_imagem.png"
    image.save(image_path)
    
    # Fecha o Excel
    wb.Close(False)
    excel.Quit()
    
def inserir_imagem(pdf_path, imagem_path, pagina_num=0, x=100, y=100, largura=100, altura=100, saida_path="saida.pdf"):
    doc = fitz.open(pdf_path)
    pagina = doc[pagina_num]  

    ret = fitz.Rect(x, y, x + largura, y + altura)

    # Insere a imagem
    pagina.insert_image(ret, filename=imagem_path)

    doc.save(saida_path)
    doc.close()


def substituir_texto_por_imagem(pdf_path, imagem_path, texto_alvo, saida_path, escala= 8.8):
    doc = fitz.open(pdf_path)
    for pagina in doc:
        areas_texto = pagina.search_for(texto_alvo)

        for pos in areas_texto:
            # Apaga o texto antigo com retângulo branco
            pagina.add_redact_annot(pos, fill=(1, 1, 1))
        pagina.apply_redactions()

        for pos in areas_texto:
            # Calcula centro da caixa original
            centro_x = (pos.x0 + pos.x1) / 2
            centro_y = (pos.y0 + pos.y1) / 2

            # Calcula nova largura e altura com escala
            largura = (pos.x1 - pos.x0) * 11
            altura = (pos.y1 - pos.y0) * escala

            # Define nova caixa centralizada com tamanho maior
            nova_caixa = fitz.Rect(
                centro_x - largura / 2,
                centro_y - altura / 2,
                centro_x + largura / 2,
                centro_y + altura / 2
            )

            # Insere imagem redimensionada na nova caixa
            pagina.insert_image(nova_caixa, filename=imagem_path, keep_proportion=True)

    doc.save(saida_path)
    doc.close()


substituir_texto_por_imagem(pdf_path="C:\\Users\\Helio.Alves\\OneDrive - Array Technologies, Inc\\Documentos\\GitHub\\AUTOMAÇÃO DE DESENHO\\DESENVOLVIMENTO PDF\\RANGE DE ALTURAS DE FUNDAÇÃO PADRÃO - NOVO - INSERÇÃO DE IMAGEM.pdf",
              imagem_path="C:\\Users\\Helio.Alves\\OneDrive - Array Technologies, Inc\\Documentos\\GitHub\\AUTOMAÇÃO DE DESENHO\\DESENVOLVIMENTO PDF\\FERRAMENTA_BLOCO_imagem.png",
              texto_alvo= "INSERÇÃO DA TABELA DE FUNDAÇÃO",
              saida_path="C:\\Users\\Helio.Alves\\OneDrive - Array Technologies, Inc\\Documentos\\GitHub\\AUTOMAÇÃO DE DESENHO\\DESENVOLVIMENTO PDF\\RANGE DE ALTURAS DE FUNDAÇÃO PADRÃO - NOVO_COM_IMAGEM.pdf")

#inserir_imagem_excel