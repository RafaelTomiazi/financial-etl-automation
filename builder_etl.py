import pandas as pd
import os
import warnings
import argparse
import re

warnings.filterwarnings('ignore', category=UserWarning)

# Script: consolida Activity files e calcula/atualiza CapEx Total

# Caminho da pasta com arquivos (ajuste conforme necessário)
caminho_pasta = './input_files' # Substitua pelo caminho da pasta desejada

def encontrar_linha_correta(caminho_arquivo):
    df_temp = pd.read_excel(caminho_arquivo, header=None, nrows=20)
    for i, linha in df_temp.iterrows():
        linha_str = [str(val).lower().strip() for val in linha.values]
        if 'type' in linha_str and ('current value' in linha_str or 'currentvalue' in linha_str):
            return i
    return None

if not os.path.exists(caminho_pasta):
    print("ERRO: Pasta não encontrada.")
    exit()

parser = argparse.ArgumentParser(description='Consolidar Activity file(s)')
parser.add_argument('file', nargs='?', help='(Opcional) nome do arquivo .xlsx a processar dentro da pasta output')
args = parser.parse_args()

single_file = args.file if args.file else 'arquivo_exemplo.xlsx' # Substitua 'arquivo_exemplo.xlsx' pelo nome do arquivo desejado ou deixe vazio para processar todos
if single_file:
    caminho_unico = os.path.join(caminho_pasta, single_file)
    if os.path.exists(caminho_unico):
        arquivos = [single_file]
    else:
        print(f"ERRO: Arquivo especificado não encontrado: {single_file}")
        arquivos = []
else:
    arquivos = [
        f for f in os.listdir(caminho_pasta)
        if f.lower().endswith('.xlsx') and not f.startswith('~$') and 'consolidado' not in f.lower()
    ]

lista_dfs = []
print(f"Iniciando processamento de {len(arquivos)} arquivos...")

for arquivo_nome in arquivos:
    caminho_completo = os.path.join(caminho_pasta, arquivo_nome)
    try:
        header_row = None
        sheet_to_read = None
        try:
            xls = pd.ExcelFile(caminho_completo)
            for sheet in xls.sheet_names:
                try:
                    primerias = pd.read_excel(caminho_completo, sheet_name=sheet, header=None, nrows=20)
                except Exception:
                    continue
                for i, linha in primerias.iterrows():
                    linha_str = [str(val).lower().strip() for val in linha.values]
                    if 'type' in linha_str and ('current value' in linha_str or 'currentvalue' in linha_str or 'amount' in linha_str):
                        header_row = i
                        sheet_to_read = sheet
                        break
                if header_row is not None:
                    break
        except Exception:
            header_row = None

        if header_row is not None:
            df = pd.read_excel(caminho_completo, sheet_name=sheet_to_read, header=header_row)
        else:
            try:
                df = pd.read_excel(caminho_completo, sheet_name='Activity', header=1)
            except (ValueError, KeyError):
                df = pd.read_excel(caminho_completo, sheet_name=0, header=1)

        df.columns = [str(c).strip() for c in df.columns]

        col_id_raw = next((c for c in df.columns if c.lower().replace(" ", "") in ['managerpropertyid', 'propertyid']), None)
        col_type_raw = next((c for c in df.columns if c.lower() == 'type'), None)
        col_valor_raw = next((c for c in df.columns if c.lower().replace(" ", "") in ['currentvalue', 'amount']), None)
        col_period_raw = next((c for c in df.columns if 'reporting' in c.lower() and 'period' in c.lower()), None)
        col_duration_raw = next((c for c in df.columns if 'duration' in c.lower()), None)

        if not col_id_raw or not col_type_raw or not col_valor_raw:
            print(f"ERRO COLUNAS em {arquivo_nome}")
            continue

        rename_map = {col_id_raw: 'Manager Property ID', col_type_raw: 'Type', col_valor_raw: 'Current Value'}
        if col_period_raw:
            rename_map[col_period_raw] = 'Reporting Period'
        if col_duration_raw:
            rename_map[col_duration_raw] = 'Period Duration'
        df = df.rename(columns=rename_map)

        if 'Reporting Period' not in df.columns:
            df['Reporting Period'] = pd.NA
        if 'Period Duration' not in df.columns:
            df['Period Duration'] = pd.NA

        df['Manager Property ID'] = df['Manager Property ID'].astype(str).str.strip()

        def _normalize_num_str(x):
            s = str(x).strip()
            if s == '' or s.lower() in ['nan', 'none', 'na', 'n/a']:
                return 0.0
            neg = False
            if s.startswith('(') and s.endswith(')'):
                neg = True
                s = s[1:-1]
            s = s.replace(' ', '')
            s = re.sub(r"[^0-9,\.\-]", '', s)
            if '.' in s and ',' in s:
                if s.rfind('.') < s.rfind(','):
                    s = s.replace('.', '').replace(',', '.')
                else:
                    s = s.replace(',', '')
            else:
                if ',' in s and '.' not in s:
                    s = s.replace(',', '.')
            if s in ['', '-', '.']:
                return 0.0
            try:
                val = float(s)
            except Exception:
                val = 0.0
            return -val if neg else val

        df['Current Value'] = df['Current Value'].apply(_normalize_num_str).astype(float).fillna(0.0)

        lista_dfs.append(df)
        print(f"OK: {arquivo_nome}")

    except Exception as e:
        print(f"FALHA em {arquivo_nome}: {e}")

if lista_dfs:
    destino = os.path.join(caminho_pasta, "Activity_Consolidado_FINAL_V3.xlsx")
    try:
        df_consolidado = pd.concat(lista_dfs, ignore_index=True)

        col_id = 'Manager Property ID'
        col_type = 'Type'
        col_valor = 'Current Value'
        col_period = 'Reporting Period'
        col_duration = 'Period Duration'

        propriedades_consolidadas = df_consolidado[col_id].unique()
        novas_linhas_consolidacao = []
        indices_para_remover_capex = []

        for prop_id in propriedades_consolidadas:
            df_prop = df_consolidado[df_consolidado[col_id] == prop_id]
            if df_prop.empty:
                continue
            types_clean = df_prop[col_type].astype(str).str.strip().str.lower()
            mask_capex_items = types_clean.str.startswith('capex') & (types_clean != 'capex total')
            valores_capex = pd.to_numeric(df_prop.loc[mask_capex_items, col_valor], errors='coerce').fillna(0)
            soma_consolidada = valores_capex.sum()
            if mask_capex_items.any() and soma_consolidada == 0:
                sample = df_prop.loc[mask_capex_items, [col_type, col_valor]].head(5)
                print(f"DEBUG: propriedade {prop_id} tem itens CapEx mas soma=0. Amostra: {sample.to_dict(orient='records')}")
            mask_capex_total = df_prop[col_type].astype(str).str.strip() == 'CapEx Total'
            tem_capex_total = mask_capex_total.any()

            if tem_capex_total:
                indices_existentes = df_prop[mask_capex_total].index.tolist()
                if len(indices_existentes) > 1:
                    indices_para_remover_capex.extend(indices_existentes[1:])
                idx_primeiro = indices_existentes[0]
                try:
                    valor_existente = float(df_consolidado.at[idx_primeiro, col_valor])
                except Exception:
                    valor_existente = 0.0
                if (valor_existente == 0 or pd.isna(valor_existente)) and soma_consolidada != 0:
                    df_consolidado.at[idx_primeiro, col_valor] = soma_consolidada
                    df_consolidado.at[idx_primeiro, col_period] = '2025-09-30'
                    df_consolidado.at[idx_primeiro, col_duration] = 3
                continue

            if soma_consolidada != 0:
                nova_linha = df_prop.iloc[0].copy()
                nova_linha[col_type] = 'CapEx Total'
                nova_linha[col_valor] = soma_consolidada
                nova_linha[col_period] = '2025-09-30'
                nova_linha[col_duration] = 3
                novas_linhas_consolidacao.append(nova_linha)

        if indices_para_remover_capex:
            df_consolidado = df_consolidado.drop(indices_para_remover_capex).reset_index(drop=True)
        if novas_linhas_consolidacao:
            df_novas = pd.DataFrame(novas_linhas_consolidacao)
            df_consolidado = pd.concat([df_consolidado, df_novas], ignore_index=True)

        df_consolidado = df_consolidado.sort_values(by=[col_id, col_type]).reset_index(drop=True)
        mask_zeros = (df_consolidado[col_valor] == 0) & (df_consolidado[col_type] != 'CapEx Total')
        df_consolidado = df_consolidado[~mask_zeros].reset_index(drop=True)
        df_consolidado = df_consolidado[df_consolidado[col_id] != '1234'].reset_index(drop=True)

        colunas_essenciais = ['Manager Property ID', 'Reporting Period', 'Period Duration', 'Type', 'Current Value', 'Currency']
        colunas_existentes = [c for c in colunas_essenciais if c in df_consolidado.columns]
        df_consolidado = df_consolidado[colunas_existentes]

        df_consolidado.to_excel(destino, index=False)
        print(f"\nSUCESSO! Arquivo salvo em:\n{destino}")
    except PermissionError:
        print("ERRO: Feche o arquivo Excel antes de rodar!")
else:
    print("Nenhum arquivo processado.")