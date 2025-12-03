import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font # Importando para deixar a linha de total em negrito

# Nome do arquivo de entrada e saída
ARQUIVO_ENTRADA = 'FATURAMENTO PM 16 A 31_10_2025 - Detran.xlsm'
ARQUIVO_SAIDA = 'RELATORIO_COM_TOTAIS.xlsx'

def criar_planilha_com_calculos():
    print("1. Lendo a aba BASE...")
    try:
        # Lê a base de dados
        df_base = pd.read_excel(ARQUIVO_ENTRADA, sheet_name='BASE')
    except Exception as e:
        print(f"Erro ao ler o arquivo: {e}")
        return

    # 2. Definição do mapeamento (Ordem exata do relatório)
    # Lista de tuplas: (Nome na Base, Nome no Relatório, Tipo de Cálculo no Total)
    mapa_colunas = [
        ('DT_LANCAMENTO', 'DATA / HORA', None),
        ('NR_CNPJ_CREDENCIADA', 'CNPJ', None),
        ('NM_RAZAO_SOCIAL_CREDENCIADA', 'ESTABELECIMENTO', None),
        ('CENTRO_CUSTO', 'UNIDADE', None),
        ('NR_PLACA_VEICULO', 'PLACA', None),
        ('MARCA_MODELO', 'MODELO DO VEÍCULO', None),
        ('NM_MOTORISTA', 'MOTORISTA', None),
        ('QTDE', 'QTDE', 'SOMA'),
        ('PRECO_BOMBA_UNITARIO', 'PR. BOMBA', 'MEDIA'),
        ('PRECO_BOMBA_TOTAL', 'TOTAL', 'SOMA'),
        ('PRECO_ANP_UNITARIO', 'PR. ANP', 'MEDIA'),
        ('PRECO_ANP_TOTAL', 'TOTAL', 'SOMA'),
        ('VALOR_BASE_FATURAMENTO', 'FAT.', 'SOMA'),
        ('PERC_TAXA_DESCONTO_CONTRATO', '(%) D. CONT.', 'MEDIA'),
        ('VL_TAXA_DESCOTO_CONTRATO', 'TOTAL', 'SOMA'),
        ('VL_FATURAMENTO_LIQUIDO', 'FAT. (1)', 'SOMA')
    ]

    # Lista apenas com os nomes das colunas originais para filtrar o DataFrame
    colunas_originais = [item[0] for item in mapa_colunas]

    # 3. Tratamento inicial de arredondamento (nas linhas individuais)
    colunas_arredondar = ['VL_TAXA_DESCOTO_CONTRATO', 'VL_FATURAMENTO_LIQUIDO']
    for col in colunas_arredondar:
        if col in df_base.columns:
            df_base[col] = df_base[col].round(2)

    # 4. Criar o arquivo Excel
    wb = Workbook()
    ws = wb.active
    ws.title = "CONVÊNIO DETRAN"
    
    linha_atual = 1

    # 5. Agrupar por Produto
    if 'DS_PRODUTO_SERVICO' not in df_base.columns:
        print("ERRO: Coluna 'DS_PRODUTO_SERVICO' não encontrada.")
        return

    grupos = df_base.groupby('DS_PRODUTO_SERVICO')

    print("Gerando relatório com cálculos...")

    for nome_produto, dados_grupo in grupos:
        print(f" -> Processando grupo: {nome_produto}")

        # A) Escreve o Nome do Produto
        ws.cell(row=linha_atual, column=1, value=nome_produto).font = Font(bold=True)
        linha_atual += 1

        # B) Escreve o Cabeçalho das colunas
        for i, (col_original, col_nova, tipo_calculo) in enumerate(mapa_colunas, start=1):
            cell = ws.cell(row=linha_atual, column=i, value=col_nova)
            cell.font = Font(bold=True) # Cabeçalho em negrito
        linha_atual += 1

        # C) Escreve os dados linha por linha
        dados_filtrados = dados_grupo[colunas_originais]
        
        for index, row in dados_filtrados.iterrows():
            for i, valor in enumerate(row, start=1):
                ws.cell(row=linha_atual, column=i, value=valor)
            linha_atual += 1
        
        # D) CALCULAR E ESCREVER A LINHA DE TOTAIS
        # Vamos iterar sobre o mapa_colunas para saber onde posicionar cada total
        for i, (col_original, col_nova, tipo_calculo) in enumerate(mapa_colunas, start=1):
            valor_calculado = None
            
            if tipo_calculo == 'SOMA':
                valor_calculado = dados_grupo[col_original].sum()
            elif tipo_calculo == 'MEDIA':
                valor_calculado = dados_grupo[col_original].mean()
            
            # Se houve cálculo, escreve na célula
            if valor_calculado is not None:
                # Arredonda o resultado final para ficar bonito (2 casas)
                valor_calculado = round(valor_calculado, 2)
                
                cell_total = ws.cell(row=linha_atual, column=i, value=valor_calculado)
                cell_total.font = Font(bold=True) # Total em negrito

        # Pula linhas antes do próximo grupo
        linha_atual += 3

    # 6. Salvar
    print(f"Salvando arquivo: {ARQUIVO_SAIDA}...")
    wb.save(ARQUIVO_SAIDA)
    print("Concluído!")

if __name__ == "__main__":
    criar_planilha_com_calculos()
