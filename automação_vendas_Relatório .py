import pandas as pd 
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.utils.dataframe import dataframe_to_rows
from datetime import datetime
from openpyxl.utils import get_column_letter


# caminhos (mude se quiser)

PASTA_DADOS=Path('DADOS')
ARQUIVO_SAIDA=Path('relatorio_vendas.xlsx')



def carregar_dados(pasta:Path)-> pd.DataFrame:
    '''ler todos os arquivos .xlsx da pasta e junta em um unico Dataframe'''
    
    arquivos = list(pasta.glob('*.xlsx'))
    
    if not arquivos :
        raise FileNotFoundError(f'Nenhum arquivo .xlsx encontrado em {pasta}')
    
    lista_dfs=  []
    for arquivo in arquivos:
        print(f'Lendo: {arquivo.name}')
        df= pd.read_excel(arquivo)
        df['Arquivo_Origem'] = arquivo.name  # Rastreia de onde veio #
        lista_dfs.append(df)
        
    
    
    #junta tudo #
    df_completo = pd.concat(lista_dfs,ignore_index= True)
    return df_completo



def processar_dados(df: pd.DataFrame) -> pd.DataFrame:
    """Limpa e cria colunas úteis."""
    df = df.dropna(how="all")
    
    # Garante que os nomes das colunas estão limpos
    df.columns = df.columns.str.strip()
    
    df["Quantidade"] = pd.to_numeric(df["Quantidade"], errors="coerce")
    df["Valor Unitário"] = pd.to_numeric(df["Valor Unitário"], errors="coerce")
    
    df = df.dropna(subset=["Quantidade", "Valor Unitário"])
    
    df["Total"] = df["Quantidade"] * df["Valor Unitário"]
    
    if "Data" in df.columns:
        df["Data"] = pd.to_datetime(df["Data"], errors="coerce")
    
    return df



def gerar_resumos(df: pd.DataFrame):
    """Cria tabelas resumidas."""
    
    # Total por vendedor
    por_vendedor = (
        df.groupby("Vendedor")
        .agg(
            Total_Vendido=("Total", "sum"),
            Qtd_Vendas=("Total", "count"),
            Ticket_Medio=("Total", "mean")
        )
        .sort_values("Total_Vendido", ascending=False)
        .reset_index()
    )
    
    # Total por produto
    por_produto = (
        df.groupby("Produto")
        .agg(
            Total_Vendido=("Total", "sum"),
            Quantidade=("Quantidade", "sum")
        )
        .sort_values("Total_Vendido", ascending=False)
        .reset_index()
    )
    
    return por_vendedor, por_produto


def salva_relatorio(df_bruto,por_vendedor,por_produto,arquivo_saida:Path):
    """Cria um excel profissional com várias abas"""
    
    wb=Workbook()
    
    #-------- ABA 1 : Resumo Vendedores ---
    
    
    ws1= wb.active
    ws1.title = 'Resumo Vendedores'
    
    
    # TITULO #
    ws1['A1'] = f"Relatório de Vendas - Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    ws1['A1'].font = Font(bold=True,size=14)
    ws1.merge_cells('A1:D1')
    
    # COLOCA os dados a partir da linha 3 #
    
    
    for r_idx, row in enumerate(dataframe_to_rows(por_vendedor,index=False,header=True),3):
        for c_idx, value in enumerate(row,1):
            cell= ws1.cell(row=r_idx, column=c_idx,value=value)
            if r_idx ==3:   #   CABEÇALHO   #
                
                cell.font = Font(bold=True,color='FFFFFF')
                cell.fill = PatternFill('solid',fgColor='2F5496')
                cell.alignment= Alignment(horizontal='center')
            
            
    
    
    # ----ABA 2 : Resumo Produtos ----
    
    ws2 = wb.create_sheet('Resumo Produtos')
    
    for r_idx, row in enumerate(dataframe_to_rows(por_produto,index=False,header=True),1):
        for c_idx, value in enumerate(row,1):
            cell = ws2.cell(row=r_idx,column=c_idx,value=value) 
            if r_idx ==1:
                cell.font = Font(bold=True,color='FFFFFF')
                cell.fill= PatternFill('solid',fgColor='548235')
                
    
    
    # ABA 3: Dados Brutos (opcional) ----
    
    ws3 = wb.create_sheet('Dados Completos')
    for r_idx,row in enumerate(dataframe_to_rows(df_bruto,index=False,header=True),1):
        for c_idx, value in enumerate(row,1):
            ws3.cell(row=r_idx,column=c_idx,value=value)
            
    
    # Ajusta largura das colunas (simples)
        # Ajusta largura das colunas (versão segura contra MergedCell)
    

    for ws in [ws1, ws2, ws3]:
        for col_idx in range(1, ws.max_column + 1):
            max_length = 0
            col_letter = get_column_letter(col_idx)

            for cell in ws[col_letter]:
                try:
                    if cell.value is not None:
                        max_length = max(max_length, len(str(cell.value)))
                except:
                    pass

            ws.column_dimensions[col_letter].width = min(max_length + 3, 45)
    # ======= FORMATAÇÃO DE VALORES (NOVO) ==============
    formato_moeda= 'R$ #,##0.00'
    formato_numero= '#,##0.00'
    
    #FORMATA A ABA RESUMO VENDEDDORES #
    for row in ws1.iter_rows(min_row=4,max_row=ws1.max_row,min_col=2,max_col=4):
        
        # COLUNA B = TOTAL_VENDIDO
        row[0].number_format= formato_moeda
        
        #COluna C = qtd_vendas (deixa como número inteiro)
        
        row[1].number_format='0'
        
        # Coluna D = Ticket_Medio
        
        row[2].number_format=formato_moeda
    # Formata a aba Resumo Produtos
    for row in ws2.iter_rows(min_row=2, max_row=ws2.max_row, min_col=2, max_col=3):
        # Coluna B = Total_Vendido
        row[0].number_format = formato_moeda
        # Coluna C = Quantidade
        row[1].number_format = '0'

    # ==================================================
        
        
    
     
            
    wb.save(arquivo_saida)
    print(f'\n✅ Relatório salvo em: {arquivo_saida}')
    
    


def main():
    print('=== Iniciando Automação de Relatorio ===\n')
    
    # 1. Carregar
    df= carregar_dados(PASTA_DADOS)
    print(f'Total de linhas carregadas: {len(df)}')
    
    
    # 2. Processar 
    
    df_limpo= processar_dados(df)
    print(f'Linhas após Limpeza: {len(df_limpo)}')
    
    
    
    # 3.Resumos 
    
    
    por_vendedor,por_produto = gerar_resumos(df_limpo)
    
    # 4. Salvar 
    
    salva_relatorio(df_limpo,por_vendedor,por_produto,ARQUIVO_SAIDA)
    
    
    print('\n=== Automação concluída com Sucesso! ===')

if __name__ == '__main__':
    main()
