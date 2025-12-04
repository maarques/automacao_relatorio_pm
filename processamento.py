import pandas as pd
import os
import warnings
from openpyxl.styles import Font
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter
from datetime import date
import calendar

warnings.simplefilter(action='ignore', category=FutureWarning)

def ler_planilha(input_path):

    # Lê o arquivo Excel e separa os dados por produto.
    try:
        df = pd.read_excel(input_path)
        
        if 'DS_PRODUTO_SERVICO' not in df.columns:
            return None, None, "Erro: A coluna 'DS_PRODUTO_SERVICO' não foi encontrada."

        # Lógica do nome da aba
        nome_aba_faturamento = "Faturamento"
        if 'DSC_FATURAMENTO' in df.columns:
            valores_unicos = df['DSC_FATURAMENTO'].dropna().unique()
            if len(valores_unicos) > 0:
                novo_nome = str(valores_unicos[0]).strip()
                nome_aba_faturamento = novo_nome[:31]
        
        produtos_unicos = df['DS_PRODUTO_SERVICO'].unique()
        dfs_separados = {}

        for produto in produtos_unicos:
            df_temp = df[df['DS_PRODUTO_SERVICO'] == produto].copy()
            dfs_separados[produto] = df_temp
            
        return dfs_separados, nome_aba_faturamento, None
        
    except Exception as e:
        return None, None, str(e)

def gerar_relatorio(dfs_separados, nome_aba_faturamento, output_path):
    # Formata e salva o relatório Excel final.

    if not dfs_separados:
        return "Nenhum dado para salvar."

    caminho_imagem = 'valeshop.jpg'
    tem_imagem = os.path.exists(caminho_imagem)
    
    # Definição de Colunas
    colunas_faturamento = ['DT_LANCAMENTO', 'CNPJ', 'ESTABELECIMENTO', 'UNIDADE', 'PLACA',
                           'MODELO DO VEÍCULO', 'MOTORISTA', 'QTDE', 'PR. BOMBA', 'TOTAL',
                           'PR. ANP', 'FAT.', '(%) D. CONT.', 'FAT. (1)']
    colunas_faturamento_upper = [c.upper() for c in colunas_faturamento]
    
    colunas_impostos_upper = ['CNPJ', 'FAT. (1)', 'IR']
    colunas_moeda_upper = ['PR. BOMBA', 'TOTAL', 'FAT.', 'FAT. (1)', 'PR. ANP', 'IR']
    colunas_percent_upper = ['(%) D. CONT.']

    try:
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            linha_inicio = 6
            row_fat = linha_inicio - 1
            nome_aba_impostos = "impostos"
            lista_dfs_impostos = []
            imagem_fat_inserida = False

            # Datas
            hoje = date.today()
            ultimo_dia = calendar.monthrange(hoje.year, hoje.month)[1]
            periodo_texto = f"PERIODO: 01/{hoje.month:02d}/{hoje.year} A 15/{hoje.month:02d}/{hoje.year}" if hoje.day <= 15 else f"PERIODO: 16/{hoje.month:02d}/{hoje.year} A {ultimo_dia}/{hoje.month:02d}/{hoje.year}"

            for produto, df_orig in dfs_separados.items():
                # PROCESSAMENTO ABA FATURAMENTO
                df_fat = df_orig.copy()
                
                # Filtro de colunas dinâmico
                cols_final, cols_added = [], set()
                for desejada in colunas_faturamento_upper:
                    for col_real in df_fat.columns:
                        clean = str(col_real).strip().upper()
                        match = (desejada == 'TOTAL' and clean.startswith('TOTAL')) or (clean == desejada)
                        if match and col_real not in cols_added:
                            cols_final.append(col_real)
                            cols_added.add(col_real)
                            if desejada == 'QTDE': break
                
                if cols_final: df_fat = df_fat[cols_final]

                # Renomear e formatar
                df_fat.rename(columns={c: 'DATA / HORA' for c in df_fat.columns if str(c).strip().upper() == 'DT_LANCAMENTO'}, inplace=True)
                
                col_cnpj = next((c for c in df_fat.columns if str(c).strip().upper() == 'CNPJ'), None)
                if col_cnpj: df_fat[col_cnpj] = df_fat[col_cnpj].apply(lambda x: str(int(x)) if pd.notnull(x) and isinstance(x, (float, int)) else str(x))

                # Linha de Totais
                linha_total = {}
                if not df_fat.empty:
                    linha_total[df_fat.columns[0]] = 'TOTAIS / MÉDIAS'
                    for col in df_fat.columns:
                        cup = str(col).strip().upper()
                        if col != df_fat.columns[0]:
                            if any(x in cup for x in ['QTDE', 'FAT.', 'FAT. (1)', 'TOTAL']):
                                linha_total[col] = df_fat[col].sum() if pd.api.types.is_numeric_dtype(df_fat[col]) else 0
                            elif any(x in cup for x in ['PR. BOMBA', 'PR. ANP', '(%)']):
                                linha_total[col] = df_fat[col].mean() if pd.api.types.is_numeric_dtype(df_fat[col]) else 0
                            else:
                                linha_total[col] = None
                
                df_fat_final = pd.concat([df_fat, pd.DataFrame([linha_total])], ignore_index=True)
                df_fat_final.to_excel(writer, sheet_name=nome_aba_faturamento, index=False, startrow=row_fat + 1)
                ws_fat = writer.sheets[nome_aba_faturamento]

                # Cabeçalho
                if not imagem_fat_inserida:
                    if tem_imagem:
                        _inserir_imagem(ws_fat, caminho_imagem)
                    
                    # Extração do Convênio
                    convenio = ""
                    if 'DSC_FATURAMENTO' in df_orig.columns:
                        raw = str(df_orig['DSC_FATURAMENTO'].iloc[0]).upper()
                        parts = raw.split('CONVÊNIO') if 'CONVÊNIO' in raw else raw.split('CONVENIO')
                        convenio = parts[1].strip() if len(parts) > 1 else raw

                    bold = Font(bold=True)
                    ws_fat['C1'] = f"CONVENIO: {convenio}"; ws_fat['C1'].font = bold
                    ws_fat['C2'] = "ORÇADO:"; ws_fat['C2'].font = bold
                    ws_fat['C3'] = "EMPENHO N°:"; ws_fat['C3'].font = bold
                    ws_fat['D1'] = "EXECUTADO:"; ws_fat['D1'].font = bold
                    ws_fat['D2'] = "PROCESSO:"; ws_fat['D2'].font = bold
                    ws_fat['D3'] = "SALDO ATUAL:"; ws_fat['D3'].font = bold
                    ws_fat['E1'] = periodo_texto; ws_fat['E1'].font = bold
                    ws_fat['E2'] = "SITUACAO: ATIVO"; ws_fat['E2'].font = bold
                    ws_fat['E3'] = "N° FATURA:"; ws_fat['E3'].font = bold
                    imagem_fat_inserida = True

                # Título e Estilos
                cell = ws_fat.cell(row=row_fat + 1, column=1, value=produto)
                cell.font = Font(bold=True, size=12)
                
                _aplicar_estilos(ws_fat, df_fat_final, row_fat + 3, colunas_moeda_upper, colunas_percent_upper)
                row_fat += len(df_fat_final) + 5

                # PREPARAÇÃO ABA IMPOSTOS
                df_imp = df_orig.copy()
                cols_imp = [c for c in df_imp.columns if str(c).strip().upper() in colunas_impostos_upper]
                df_imp = df_imp[cols_imp] if cols_imp else pd.DataFrame(columns=['CNPJ', 'FAT. (1)', 'IR'])
                
                col_cnpj_imp = next((c for c in df_imp.columns if str(c).strip().upper() == 'CNPJ'), None)
                if col_cnpj_imp: df_imp[col_cnpj_imp] = df_imp[col_cnpj_imp].apply(lambda x: str(int(x)) if pd.notnull(x) and isinstance(x, (float, int)) else str(x))
                lista_dfs_impostos.append(df_imp)

            if lista_dfs_impostos:
                df_imp_final = pd.concat(lista_dfs_impostos, ignore_index=True)
                linha_imp = {}
                if not df_imp_final.empty:
                    linha_imp[df_imp_final.columns[0]] = 'TOTAIS GERAIS'
                    for col in df_imp_final.columns:
                        if str(col).strip().upper() in ['FAT. (1)', 'IR']:
                            linha_imp[col] = df_imp_final[col].sum() if pd.api.types.is_numeric_dtype(df_imp_final[col]) else 0
                        elif col != df_imp_final.columns[0]:
                             linha_imp[col] = None
                
                df_imp_final = pd.concat([df_imp_final, pd.DataFrame([linha_imp])], ignore_index=True)
                df_imp_final.to_excel(writer, sheet_name=nome_aba_impostos, index=False, startrow=linha_inicio)
                ws_imp = writer.sheets[nome_aba_impostos]
                
                if tem_imagem: _inserir_imagem(ws_imp, caminho_imagem)
                _aplicar_estilos(ws_imp, df_imp_final, linha_inicio + 2, colunas_moeda_upper, [])

            for sheet in writer.sheets.values():
                for col in sheet.columns:
                    max_len = 0
                    try: col_letter = get_column_letter(col[0].column)
                    except: continue
                    for cell in col:
                        if cell.value: max_len = max(max_len, len(str(cell.value)))
                    sheet.column_dimensions[col_letter].width = max_len + 2

        return "Sucesso"
    except Exception as e:
        return f"Erro ao salvar: {str(e)}"

# Funções Auxiliares Privadas
def _inserir_imagem(ws, path):
    img = XLImage(path)
    scale = 80 / img.height
    img.height = 80
    img.width = int(img.width * scale)
    ws.add_image(img, 'A1')

def _aplicar_estilos(ws, df, start_row, moedas, percents):
    end_row = start_row + len(df) - 1
    indices_moeda = [i+1 for i, c in enumerate(df.columns) if any(m in str(c).upper() for m in moedas)]
    indices_percent = [i+1 for i, c in enumerate(df.columns) if any(p in str(c).upper() for p in percents)]
    indices_total = [i+1 for i, c in enumerate(df.columns) if 'TOTAL' in str(c).upper()]
    idx_3rd = indices_total[2] if len(indices_total) >= 3 else -1

    for r in range(start_row, end_row + 1):
        for c in range(1, len(df.columns) + 1):
            cell = ws.cell(row=r, column=c)
            if c in indices_moeda: cell.number_format = 'R$ #,##0.00'
            if c in indices_percent: cell.number_format = '0.00%'
            if c == idx_3rd and isinstance(cell.value, (int, float)) and cell.value < 0:
                cell.font = Font(color="FF0000")
