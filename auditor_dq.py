import pandas as pd
import os
import warnings

warnings.filterwarnings('ignore', category=UserWarning)

# Auditoria de valores: compara 'Activity' com arquivo fonte e gera relatório

# Config
import os

# ... imports ...

# CONFIGURAÇÃO DE ARQUIVOS E DIRETÓRIOS
# Utilizando caminhos relativos para portabilidade do projeto

# Pasta onde ficam os arquivos processados (Output do ETL)
pasta_activity = './data/processed'
nome_arquivo_activity = "financial_report_processed.xlsx" 
aba_activity = "Activity"
linha_cabecalho_activity = 8

# Pasta onde ficam os arquivos originais (Input do Cliente)
pasta_fonte = './data/raw'
nome_arquivo_fonte = "client_source_data.xlsx"
linha_cabecalho_fonte = 0 
aba_fonte = 0

# ... resto do código ...
# Paths
path_activity = os.path.join(pasta_activity, nome_arquivo_activity)
path_fonte = os.path.join(pasta_fonte, nome_arquivo_fonte)

print(f"Lendo Activity de: {pasta_activity}...")
if not os.path.exists(path_activity):
    print(f"❌ ERRO: Não achei o arquivo {nome_arquivo_activity} na pasta Activity.")
    exit()

df_activity = pd.read_excel(path_activity, sheet_name=aba_activity, header=linha_cabecalho_activity)
df_activity.columns = [str(c).strip() for c in df_activity.columns]

print(f"Lendo Fonte de: {pasta_fonte}...")
if not os.path.exists(path_fonte):
    print(f"❌ ERRO: Não achei o arquivo {nome_arquivo_fonte} na pasta Fonte.")
    exit()

df_fonte = pd.read_excel(path_fonte, sheet_name=aba_fonte, header=linha_cabecalho_fonte)
df_fonte.columns = [str(c).strip() for c in df_fonte.columns]

print("Transformando arquivo Fonte...")

# Identifica coluna de ID
col_id_fonte = next((c for c in df_fonte.columns if str(c).lower().strip().replace(" ", "") in ['managerpropertyid','propertyid','id','managerproperty id']), None)
if not col_id_fonte:
    print("❌ ERRO: Não achei a coluna de ID ('ManagerPropertyID' ou similar) no arquivo fonte.")
    exit()

print(f"✅ ID encontrado na coluna: '{col_id_fonte}'")

df_fonte_melted = df_fonte.melt(id_vars=[col_id_fonte], var_name='Type_Fonte', value_name='Valor_Fonte')

# Padronizações e chave única
df_activity['Manager Property ID'] = df_activity['Manager Property ID'].astype(str).str.strip()
df_fonte_melted[col_id_fonte] = df_fonte_melted[col_id_fonte].astype(str).str.strip()
df_activity['Chave_Type'] = df_activity['Type'].astype(str).str.replace(" ", "").str.lower().str.strip()
df_fonte_melted['Chave_Type'] = df_fonte_melted['Type_Fonte'].astype(str).str.replace(" ", "").str.lower().str.strip()
df_activity['CHAVE_UNICA'] = df_activity['Manager Property ID'] + "_" + df_activity['Chave_Type']
df_fonte_melted['CHAVE_UNICA'] = df_fonte_melted[col_id_fonte] + "_" + df_fonte_melted['Chave_Type']

print("Comparando valores...")

df_auditoria = pd.merge(
    df_activity[['Manager Property ID', 'Type', 'Current Value', 'CHAVE_UNICA']],
    df_fonte_melted[['CHAVE_UNICA', 'Type_Fonte', 'Valor_Fonte']],
    on='CHAVE_UNICA', how='left'
)

# Cálculo de diferenças
df_auditoria['Current Value'] = pd.to_numeric(df_auditoria['Current Value'], errors='coerce').fillna(0)
df_auditoria['Valor_Fonte'] = pd.to_numeric(df_auditoria['Valor_Fonte'], errors='coerce').fillna(0)
df_auditoria['Diferenca'] = (df_auditoria['Current Value'] - df_auditoria['Valor_Fonte']).round(2)
df_auditoria['Status'] = df_auditoria['Diferenca'].apply(lambda x: 'OK' if x == 0 else 'DIVERGENTE')

erros = df_auditoria[df_auditoria['Status'] == 'DIVERGENTE'].copy()

# Salva relatório
arquivo_saida = "Relatorio_Auditoria_Valores.xlsx"
caminho_saida = os.path.join(pasta_activity, arquivo_saida)

try:
    with pd.ExcelWriter(caminho_saida) as writer:
        df_auditoria.to_excel(writer, sheet_name='Analise_Completa', index=False)
        if not erros.empty:
            erros.to_excel(writer, sheet_name='APENAS_ERROS', index=False)
    print(f"\n✅ Auditoria finalizada! Arquivo salvo em: {caminho_saida}")
except PermissionError:
    print("❌ Erro: Feche o arquivo do relatório antes de rodar!")