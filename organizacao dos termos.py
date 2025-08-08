import os
import shutil
from openpyxl import load_workbook
import pathlib
import fitz
import re

PASTA_RAIZ = os.path.dirname(os.path.abspath(__file__))
pasta_clientes = os.path.join(PASTA_RAIZ, 'Dados de clientes')

controle = load_workbook(os.path.join(PASTA_RAIZ, 'CONTROLE.xlsm'))

aba = controle.active

caminho_pasta_termos = os.path.join(PASTA_RAIZ, 'Termos encontrados')
caminho_achados_perdidos = os.path.join(PASTA_RAIZ, 'Achados e perdidos')



def criar_pastas():
    print('Iniciando criação de pastas para cada instalação...')

    for linha in range(2, 393):
        instalacao = aba[f'A{linha}'].value
        
        if instalacao is not None and instalacao != '':
            os.makedirs(f'{caminho_pasta_termos}\\{instalacao}', exist_ok=True)
            print(f'Pasta: {instalacao} criada')

    print('--- Criação das pastas das instalações concluída com sucesso! ---')



def copiar_termos():
    print('Iniciando cópia dos termos encontrados para as pastas de destino...')

    for arquivo in pathlib.Path(pasta_clientes).rglob("*.pdf"):
        nome_pdf = arquivo.name.strip().upper().replace(' ', '-')
        print(f"Analisando arquivo {nome_pdf} ...")

        nome_pdf_padronizado = arquivo.name.strip().upper().replace('_', '')

        padroes = ["PROPOSTA", "CEMIG", "CNH", "RG", "CPF", "CNPJ", "ALTERAÇÃO", "IDENTIDADE", "TITULARIDADE", "LOCAÇÃO", "ENCERRAMENTO", "CONTRATO SOCIAL"]

        nome_pdf_padronizado = arquivo.name.strip().upper().replace('_', '')

        if any(re.search(padrao, nome_pdf_padronizado) for padrao in padroes):
            continue

        else:
            nome_pdf_dividido = nome_pdf.split('-')
            pasta_destino = nome_pdf_dividido[0]
            
            caminho_destino_completo = os.path.join(caminho_pasta_termos, pasta_destino)
            
            if os.path.exists(caminho_destino_completo):
                shutil.copy(arquivo, f'{caminho_destino_completo}')

            elif os.path.exists(caminho_destino_completo) == False:
                if nome_pdf_dividido[0].isdigit():
                    os.mkdir(f'{caminho_pasta_termos}\\{nome_pdf_dividido[0]}')

                else:
                    print(f"Não encontrada correta pasta para este arquivo: {arquivo}\nMovendo para achados e perdidos")
                    shutil.copy(arquivo, f'{caminho_achados_perdidos}')

    print('--- Cópia dos termos concluída com sucesso! ---')



def organizar_achados_perdidos():
    print('Iniciando movimentação dos termos em achados e perdidos para a pasta correta...')
    caminho_pasta = ''
    
    for arquivo_perdido in pathlib.Path(caminho_achados_perdidos).iterdir():
        doc = fitz.open(arquivo_perdido)
        pagina = doc.load_page(0)
        
        texto_primeira_pag = pagina.get_text()
        linhas = texto_primeira_pag.splitlines()

        for linha in linhas:
            if 'Número de instalação' in linha.strip():
                linha_dividida = linha.split(':')
                numero_inst = linha_dividida[1].strip()

                caminho_pasta = os.path.join(f'{caminho_pasta_termos}\\{numero_inst}') 
                doc.close()

                if os.path.exists(caminho_pasta):
                    shutil.move(arquivo_perdido, caminho_pasta)
               
                else:
                    os.mkdir(f'{caminho_pasta}')
                    shutil.move(arquivo_perdido, caminho_pasta)
                
                break
        print(f'Arquivo {arquivo_perdido.name} movido para {caminho_pasta}')

    print('--- Movimentação de arquivos concluída com sucesso! ---')



def pasta_esta_vazia(caminho_da_pasta: str):
    if len(os.listdir(caminho_da_pasta)) == 0:
        return True
    
    else:
        return False



def verificar_registrar_pastas_vazias():
    with open(os.path.join(PASTA_RAIZ, 'Pastas sem termo.txt'), 'a', encoding='utf-8') as pastas_vazias:    
        print('Iniciando verificação das pastas vazias...')
        pastas_vazias.write("--- Verificação de pastas vazias ---\n\n")
        
        contador = 0
        for pasta in pathlib.Path(caminho_pasta_termos).iterdir():
            if os.path.isdir(pasta):
                if pasta_esta_vazia(pasta) == True:
                    pastas_vazias.write(f"Pasta da instalação {pasta.name} está vazia\n\n")
                    contador += 1

            else:
                print(f"Pasta {pasta} não identificada como pasta")
                continue

    print(f'Verificação das pastas concluída com sucesso!\n{contador} pastas vazias')



def main():
    criar_pastas()

    copiar_termos()
    
    verificar_registrar_pastas_vazias()

    organizar_achados_perdidos()

    verificar_registrar_pastas_vazias()


if __name__ == '__main__':
    main()