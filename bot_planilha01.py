import pandas as pd
import re
from pathlib import Path

def ler_notas_e_criar_planilha(arquivo_notas, arquivo_saida='planilha_dados.xlsx'):
    
    
    try:
        
        with open(arquivo_notas, 'r', encoding='utf-8') as f:
            conteudo = f.read()
            
        linhas = conteudo.strip().split('\n')
        dados = {}
        
        for linha in linhas:
            linha = linha.strip()
            if ':' in linha:
                # Separa chave e valor
                chave, valor = linha.split(':', 1)
                chave = chave.strip()
                valor = valor.strip()
                dados[chave] = valor
        
        if not dados:
            print(" Nenhum dado encontrado no arquivo!")
            return False
        
        df = pd.DataFrame([dados])
        
        
        with pd.ExcelWriter(arquivo_saida, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Dados', index=False)
            
            
            workbook = writer.book
            worksheet = writer.sheets['Dados']
            
           
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                worksheet.column_dimensions[column_letter].width = adjusted_width
        
        print(f" Planilha criada com sucesso: {arquivo_saida}")
        print(f"\nDados processados:")
        for chave, valor in dados.items():
            print(f"  • {chave}: {valor}")
        
        return True
    
    except FileNotFoundError:
        print(f" Arquivo não encontrado: {arquivo_notas}")
        return False
    except Exception as e:
        print(f" Erro ao processar arquivo: {e}")
        return False


def ler_multiplas_notas(pasta, arquivo_saida='planilha_dados_completa.xlsx'):
    """
    Bot que lê múltiplos arquivos de notas de uma pasta e cria uma planilha única
    
    Args:
        pasta: caminho da pasta com os arquivos de notas
        arquivo_saida: nome do arquivo Excel a ser gerado
    """
    
    try:
        pasta = Path(pasta)
        
       
        arquivos = list(pasta.glob('*.md'))
        
        if not arquivos:
            print(" Nenhum arquivo .md encontrado na pasta!")
            return False
        
        lista_dados = []
        
        for arquivo in arquivos:
            print(f"Lendo: {arquivo.name}")
            
            with open(arquivo, 'r', encoding='utf-8') as f:
                conteudo = f.read()
            
            
            linhas = conteudo.strip().split('\n')
            dados = {}
            
            for linha in linhas:
                linha = linha.strip()
                if ':' in linha:
                    chave, valor = linha.split(':', 1)
                    chave = chave.strip()
                    valor = valor.strip()
                    dados[chave] = valor
            
            if dados:
                lista_dados.append(dados)
        
        if not lista_dados:
            print(" Nenhum dado válido encontrado!")
            return False
        
        
        df = pd.DataFrame(lista_dados)
        
       
        with pd.ExcelWriter(arquivo_saida, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Dados', index=False)
            
            
            workbook = writer.book
            worksheet = writer.sheets['Dados']
            
    
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                worksheet.column_dimensions[column_letter].width = adjusted_width
        
        print(f"\n Planilha criada com sucesso: {arquivo_saida}")
        print(f"Total de registros: {len(lista_dados)}")
        
        return True
    
    except Exception as e:
        print(f" Erro ao processar múltiplos arquivos: {e}")
        return False


if __name__ == "__main__":
   
    diretorio_atual = Path(__file__).parent
    
    
    arquivo_notas = diretorio_atual / 'Nota text.001.md'
    ler_notas_e_criar_planilha(str(arquivo_notas), 'planilha_dados.xlsx')
    
   
