import pandas as pd
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Border, Side, Alignment
from copy import copy

# --- CONFIGURAÇÕES ---
ARQUIVO_ENTRADA = 'FATURAMENTO PM 16 A 31_10_2025 - Detran.xlsm'
ARQUIVO_SAIDA = 'RELATORIO_FINAL_CONVENIO.xlsx'
ABA_TEMPLATE = 'CONVÊNIO DETRAN'

# Mapeamento e Cálculos (Baseado na sua solicitação)
# Tupla: (Nome na Base, Nome no Relatório, Tipo Cálculo Total, Formato Excel)
# Formato '0.00' garante 2 casas decimais.
MAPA_COLUNAS = [
    ('DT_LANCAMENTO', 'DATA / HORA', None, 'dd/mm/yyyy hh:mm'),
    ('NR_CNPJ_CREDENCIADA', 'CNPJ', None, '@'),
    ('NM_RAZAO_SOCIAL_CREDENCIADA', 'ESTABELECIMENTO', None, '@'),
    ('CENTRO_CUSTO', 'UNIDADE', None, '@'),
    ('NR_PLACA_VEICULO', 'PLACA', None, '@'),
    ('MARCA_MODELO', 'MODELO DO VEÍCULO', None, '@'),
    ('NM_MOTORISTA', 'MOTORISTA', None, '@'),
    ('QTDE', 'QTDE', 'SOMA', '0.00'),
    ('PRECO_BOMBA_UNITARIO', 'PR. BOMBA', 'MEDIA', '0.00'),
    ('PRECO_BOMBA_TOTAL', 'TOTAL', 'SOMA', 'R$ #,##0.00'),
    ('PRECO_ANP_UNITARIO', 'PR. ANP', 'MEDIA', '0.00'),
    ('PRECO_ANP_TOTAL', 'TOTAL', 'SOMA', 'R$ #,##0.00'),
    ('VALOR_BASE_FATURAMENTO', 'FAT.', 'SOMA', 'R$ #,##0.00'),
    ('PERC_TAXA_DESCONTO_CONTRATO', '(%) D. CONT.', 'MEDIA', '0.00%'),
    ('VL_TAXA_DESCOTO_CONTRATO', 'TOTAL', 'SOMA', 'R$ #,##0.00'),
    ('VL_FATURAMENTO_LIQUIDO', 'FAT. (1)', 'SOMA', 'R$ #,##0.00')
]

def copiar_estilo(celula_origem, celula_destino):
    """Copia estilo completo de uma célula para outra"""
    if celula_origem.has_style:
        celula_destino.font = copy(celula_origem.font)
        celula_destino.border = copy(celula_origem.border)
        celula_destino.fill = copy(celula_origem.fill)
        celula_destino.number_format = copy(celula_origem.number_format)
        celula_destino.protection = copy(celula_origem.protection)
        celula_destino.alignment = copy(celula_origem.alignment)

def gerar_relatorio_final():
    print("1. Lendo base de dados...")
    try:
        df_base = pd.read_excel(ARQUIVO_ENTRADA, sheet_name='BASE')
        # Arredondamento prévio nos dados
        cols_financeiras = ['VL_TAXA_DESCOTO_CONTRATO', 'VL_FATURAMENTO_LIQUIDO', 
                           'PRECO_BOMBA_TOTAL', 'PRECO_ANP_TOTAL', 'VALOR_BASE_FATURAMENTO']
        for col in cols_financeiras:
            if col in df_base.columns:
                df_base[col] = df_base[col].round(2)
    except Exception as e:
        print(f"Erro ao ler base: {e}")
        return

    print("2. Carregando template de formatação...")
    wb = openpyxl.load_workbook(ARQUIVO_ENTRADA)
    ws = wb[ABA_TEMPLATE]

    # --- IDENTIFICAÇÃO INTELIGENTE DO LAYOUT (VERSÃO MAIS ROBUSTA) ---
    print("   -> Buscando linha de cabeçalho...")
    linha_cabecalho = None
    coluna_cabecalho_idx = None # Para saber em qual coluna está

    # Varre as primeiras 20 linhas e 10 colunas procurando referências
    for row in ws.iter_rows(min_row=1, max_row=20, max_col=10):
        for cell in row:
            # Converte o valor para texto, remove espaços e põe em maiúsculo para comparar
            valor = str(cell.value).strip().upper() if cell.value else ""
            
            # Debug: Mostra o que ele está lendo (ajuda a achar o erro)
            # if valor: print(f"      Lendo célula {cell.coordinate}: {valor}") 

            # Verifica se contém "DATA" e "HORA" ou "PLACA" (caso o primeiro falhe)
            if ("DATA" in valor and "HORA" in valor) or valor == "PLACA":
                linha_cabecalho = cell.row
                # Se achou pela PLACA, assume que a Data é a primeira coluna do mapeamento
                print(f"   -> LOCALIZADO! Cabeçalho '{valor}' na linha {linha_cabecalho}")
                break
        if linha_cabecalho: break
    
    if not linha_cabecalho:
        print("\nERRO CRÍTICO: Não consegui achar a linha dos títulos (DATA / HORA, PLACA, etc).")
        print("DICA: Abra o Excel, veja em qual linha EXATA estão os títulos azuis e")
        print("edite a variável 'linha_inicio_escrita' no código manualmente se necessário.")
        return

    # Se achou, define onde começar a escrever (uma linha antes do cabeçalho para pegar o título do produto)
    linha_inicio_escrita = linha_cabecalho - 1
    
    # Captura os estilos base para replicar depois
    # Estilo do Título do Produto (linha acima do cabeçalho)
    estilo_titulo_produto = [copy(ws.cell(linha_cabecalho-1, c).style) for c in range(1, len(MAPA_COLUNAS)+2)]
    # Estilo do Cabeçalho
    estilo_cabecalho = [copy(ws.cell(linha_cabecalho, c).style) for c in range(1, len(MAPA_COLUNAS)+2)]
    # Estilo dos Dados (linha abaixo do cabeçalho)
    estilo_dados = [copy(ws.cell(linha_cabecalho+1, c).style) for c in range(1, len(MAPA_COLUNAS)+2)]

    # Limpa a planilha a partir da linha do produto para baixo, para escrevermos do zero
    # (Mantendo o cabeçalho superior/logos intactos)
    linha_inicio_escrita = linha_cabecalho - 1
    max_row = ws.max_row
    if max_row >= linha_inicio_escrita:
        ws.delete_rows(linha_inicio_escrita, amount=(max_row - linha_inicio_escrita + 1))

    # --- ESCRITA DOS DADOS ---
    linha_atual = linha_inicio_escrita
    grupos = df_base.groupby('DS_PRODUTO_SERVICO')

    border_thin = Side(border_style="thin", color="000000")
    borda_total = Border(top=border_thin, left=border_thin, right=border_thin, bottom=border_thin)

    for nome_produto, dados in grupos:
        print(f" -> Processando: {nome_produto}")
        
        # 1. Título do Produto (Ex: DIESEL COMUM)
        ws.cell(row=linha_atual, column=1, value=nome_produto)
        # Aplica estilo do título original (normalmente mesclado ou negrito)
        for c in range(1, len(MAPA_COLUNAS)+1):
             # Tenta aplicar o estilo capturado, se falhar aplica negrito básico
            try:
                ws.cell(row=linha_atual, column=c).style = estilo_titulo_produto[c-1]
            except:
                pass
            ws.cell(row=linha_atual, column=1).font = Font(bold=True, size=11)
        
        linha_atual += 1

        # 2. Cabeçalhos das Colunas
        for i, (col_base, col_relatorio, _, _) in enumerate(MAPA_COLUNAS, 1):
            cell = ws.cell(row=linha_atual, column=i, value=col_relatorio)
            # Tenta aplicar estilo capturado
            try:
                cell.style = estilo_cabecalho[i-1]
            except:
                cell.font = Font(bold=True)
                cell.border = borda_total
        linha_atual += 1

        # 3. Dados
        colunas_base = [m[0] for m in MAPA_COLUNAS]
        dados_filtrados = dados[colunas_base]

        for idx, row in dados_filtrados.iterrows():
            for i, (col_base, col_rel, calc, fmt) in enumerate(MAPA_COLUNAS, 1):
                valor = row[col_base]
                cell = ws.cell(row=linha_atual, column=i, value=valor)
                
                # Aplica estilo de dados capturado
                try:
                    cell.style = estilo_dados[i-1]
                except:
                    cell.border = borda_total
                
                # Força o formato numérico correto
                cell.number_format = fmt
            
            linha_atual += 1

        # 4. Linha de Totais
        ws.cell(row=linha_atual, column=1, value="TOTAL GERAL").font = Font(bold=True)
        
        for i, (col_base, col_rel, tipo_calc, fmt) in enumerate(MAPA_COLUNAS, 1):
            cell = ws.cell(row=linha_atual, column=i)
            valor_final = None

            if tipo_calc == 'SOMA':
                valor_final = dados[col_base].sum()
            elif tipo_calc == 'MEDIA':
                valor_final = dados[col_base].mean()
            
            if valor_final is not None:
                cell.value = round(valor_final, 2)
                cell.number_format = fmt
            
            # Estilização do Total
            cell.font = Font(bold=True)
            cell.border = borda_total
            # Cor vermelha para valores negativos se necessário
            if valor_final and valor_final < 0:
                cell.font = Font(bold=True, color="FF0000")

        # Pula 2 linhas para o próximo bloco
        linha_atual += 3

    # Remove as abas desnecessárias antes de salvar
    if 'BASE' in wb.sheetnames: del wb['BASE']
    if 'IMPOSTOS_DETRAN' in wb.sheetnames: del wb['IMPOSTOS_DETRAN']

    print(f"3. Salvando arquivo final: {ARQUIVO_SAIDA}")
    wb.save(ARQUIVO_SAIDA)
    print("Concluído!")

if __name__ == "__main__":
    gerar_relatorio_final()
