import pandas as pd

def formatar_projeto(x):
    """Insere 'Projeto' antes do número (ex: 1 -> Projeto 1, 2 -> Projeto 2)."""
    if pd.isna(x):
        return x
    if str(x).strip().startswith('Projeto '):
        return x
    return f'Projeto {int(x) if isinstance(x, (int, float)) and x == int(x) else x}'

df = pd.read_excel(r'C:\Users\jeff_\OneDrive\Área de Trabalho\analise-de-gerencia-de-projetos\base-de-dados-original.xlsx')

# Criando um DataFrame de exemplo para a nova aba
dim_gerentes = {
    'ID Gerente': [1, 2, 3, 4, 5],
    'Gerente': ['Alexandre', 'Bianca', 'Claudia', 'Luis', 'Rodrigo']
}

dim_cargos_valores = {
    'Cargo': ['Gerente de Projeto', 'Coordenador', 'Profissional Sênior', 'Profissional Pleno', 'Profissional Júnior'],
    'Valor cobrado ao cliente': [100, 40, 20, 18, 12],
    'Valor pago': [100, 30, 18, 16, 14]
}
# Criando o DataFrame para a nova aba "Cargos e valores" e para a aba "Gerentes"
df_cargos_valores = pd.DataFrame(dim_cargos_valores)
df_gerentes = pd.DataFrame(dim_gerentes)

# Abrindo o arquivo existente e adicionando a nova aba "Cargos e valores"
with pd.ExcelWriter(r'C:\Users\jeff_\OneDrive\Área de Trabalho\analise-de-gerencia-de-projetos\base-de-dados-original.xlsx', engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
    df_cargos_valores.to_excel(writer, sheet_name='Cargos e valores', index=False)

print('Aba "Cargos e valores" adicionada com sucesso!')

# Abrindo o arquivo existente e adicionando a nova aba
with pd.ExcelWriter(r'C:\Users\jeff_\OneDrive\Área de Trabalho\analise-de-gerencia-de-projetos\base-de-dados-original.xlsx', engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
    df_gerentes.to_excel(writer, sheet_name='Gerentes', index=False)

print('Aba "Gerentes" adicionada com sucesso!')

# Carregar a aba "Equipe" do arquivo Excel
df_equipe = pd.read_excel(
    r'C:\Users\jeff_\OneDrive\Área de Trabalho\analise-de-gerencia-de-projetos\base-de-dados-original.xlsx',
    sheet_name='Equipe'
)

# Inserir a palavra "Projeto" antes dos números na coluna Projeto (ex: 1 -> Projeto 1, 2 -> Projeto 2)
if 'Projeto' in df_equipe.columns:
    df_equipe['Projeto'] = df_equipe['Projeto'].apply(formatar_projeto)

# Verificar se a aba Equipe já está no formato transformado (Projeto, Cargo, Horas, ID Gerente)
# Isso ocorre quando o script foi executado anteriormente
equipe_ja_transformada = 'Cargo' in df_equipe.columns and 'Horas' in df_equipe.columns and 'Coordenadores (horas)' not in df_equipe.columns

if equipe_ja_transformada:
    df_equipe_final = df_equipe.copy()
    # Garantir ordem das colunas
    colunas_ordem = [c for c in ['Projeto', 'Cargo', 'Horas', 'ID Gerente'] if c in df_equipe_final.columns]
    colunas_ordem += [c for c in df_equipe_final.columns if c not in colunas_ordem]
    df_equipe_final = df_equipe_final[colunas_ordem]
else:
    # Definir as colunas que serão transformadas em linhas
    colunas_profissionais = [
        'Coordenadores (horas)',
        'Profissionais Sêniores (horas)',
        'Profissionais Plenos (horas)',
        'Profissionais Júniores (horas)'
    ]

    # Renomear as colunas para facilitar o melt
    renomear_colunas = {
        'Coordenadores (horas)': 'Coordenador',
        'Profissionais Sêniores (horas)': 'Profissional Sênior',
        'Profissionais Plenos (horas)': 'Profissional Pleno',
        'Profissionais Júniores (horas)': 'Profissional Júnior'
    }

    df_equipe = df_equipe.rename(columns=renomear_colunas)
    colunas_profissionais_renomeadas = list(renomear_colunas.values())

    # Transformar as colunas de profissionais em linhas (melt)
    # Usar value_name temporário se 'Horas' já existir (evita conflito)
    value_name_melt = 'Horas_tmp' if 'Horas' in df_equipe.columns else 'Horas'
    df_equipe_melt = df_equipe.melt(
        id_vars=[col for col in df_equipe.columns if col not in colunas_profissionais_renomeadas],
        value_vars=colunas_profissionais_renomeadas,
        var_name='Cargo',
        value_name=value_name_melt
    )
    if value_name_melt != 'Horas':
        df_equipe_melt = df_equipe_melt.rename(columns={value_name_melt: 'Horas'})

    # Remover linhas com horas nulas ou zero
    df_equipe_final = df_equipe_melt[df_equipe_melt['Horas'].notnull() & (df_equipe_melt['Horas'] > 0)].copy()

    # Adicionar a linha do gerente de projetos para cada projeto
    colunas_id_projeto = [col for col in df_equipe_final.columns if col not in ['Cargo', 'Horas']]
    df_gerente_projetos = df_equipe_final[colunas_id_projeto].drop_duplicates().copy()
    df_gerente_projetos['Cargo'] = 'Gerente de Projeto'
    df_gerente_projetos['Horas'] = 1

    # A coluna 'Gerente (1 hora por projeto)' contém o nome do gerente responsável
    # Vamos transformar essa coluna em 'ID Gerente' usando o df_gerentes
    df_gerente_projetos = df_gerente_projetos.merge(
        df_gerentes,
        left_on='Gerente (1 hora por projeto)',
        right_on='Gerente',
        how='left'
    )
    df_gerente_projetos['ID Gerente'] = df_gerente_projetos['ID Gerente']
    df_gerente_projetos = df_gerente_projetos.drop(columns=['Gerente'])

    # Para os profissionais, também precisamos adicionar a coluna 'ID Gerente' correspondente ao gerente do projeto
    df_equipe_final = df_equipe_final.merge(
        df_gerentes,
        left_on='Gerente (1 hora por projeto)',
        right_on='Gerente',
        how='left'
    )
    df_equipe_final['ID Gerente'] = df_equipe_final['ID Gerente']
    df_equipe_final = df_equipe_final.drop(columns=['Gerente'])

    # Concatenar as linhas de gerente de projetos ao DataFrame principal
    df_equipe_final = pd.concat([df_equipe_final, df_gerente_projetos], ignore_index=True)

    # Remover a coluna 'Gerente (1 hora por projeto)' 
    df_equipe_final = df_equipe_final.drop(columns=['Gerente (1 hora por projeto)'])

    # Reorganizar as colunas para melhor visualização
    colunas_finais = [col for col in df_equipe_final.columns if col not in ['Cargo', 'Horas', 'ID Gerente']]
    colunas_finais += ['Cargo', 'Horas', 'ID Gerente']
    df_equipe_final = df_equipe_final[colunas_finais]

# Garantir tipos consistentes para evitar erro "Tipo não correspondente" no Power BI
# Colunas numéricas como inteiro puro (não float) - evita DISP_E_TYPEMISMATCH no Excel
df_equipe_final['Horas'] = pd.to_numeric(df_equipe_final['Horas'], errors='coerce').fillna(0).astype(int)
# ID Gerente: NaN usa 1 como fallback (primeiro gerente válido)
df_equipe_final['ID Gerente'] = pd.to_numeric(df_equipe_final['ID Gerente'], errors='coerce').fillna(1).astype(int)
df_equipe_final['Projeto'] = df_equipe_final['Projeto'].astype(str)
df_equipe_final['Cargo'] = df_equipe_final['Cargo'].astype(str)

# Salvar a nova estrutura na aba "Equipe"
with pd.ExcelWriter(r'C:\Users\jeff_\OneDrive\Área de Trabalho\analise-de-gerencia-de-projetos\base-de-dados-original.xlsx', engine='openpyxl', mode='a', if_sheet_exists="replace") as writer:
    df_equipe_final.to_excel(writer, sheet_name='Equipe', index=False)

print('Aba "Equipe" atualizada com sucesso!')

# Carregar a aba "Cronograma" do arquivo Excel
df_cronograma = pd.read_excel(
    r'C:\Users\jeff_\OneDrive\Área de Trabalho\analise-de-gerencia-de-projetos\base-de-dados-original.xlsx',
    sheet_name='Cronograma'
)

# Inserir a palavra "Projeto" antes dos números na coluna Projeto (ex: 1 -> Projeto 1, 2 -> Projeto 2)
if 'Projeto' in df_cronograma.columns:
    df_cronograma['Projeto'] = df_cronograma['Projeto'].apply(formatar_projeto)

# Converter as colunas de data para datetime
df_cronograma['Data de Início'] = pd.to_datetime(df_cronograma['Data de Início'])
df_cronograma['Data de Término'] = pd.to_datetime(df_cronograma['Data de Término'])

# Obter a data atual
data_atual = pd.Timestamp.now()

# Criar a coluna de status do projeto
def determinar_status(data_inicio, data_termino, data_atual):
    if data_inicio > data_atual:
        return 'A iniciar'
    elif data_inicio <= data_atual and data_termino > data_atual:
        return 'Em andamento'
    else:
        return 'Concluído'

# Aplicar a função para criar a coluna de status
df_cronograma['Status do projeto'] = df_cronograma.apply(
    lambda row: determinar_status(row['Data de Início'], row['Data de Término'], data_atual), 
    axis=1
)

# Calcular o tempo de projeto em dias
df_cronograma['Tempo de projeto (dias)'] = (df_cronograma['Data de Término'] - df_cronograma['Data de Início']).dt.days

# Garantir tipos consistentes para evitar erro "Tipo não correspondente" no Power BI
df_cronograma['Tempo de projeto (dias)'] = df_cronograma['Tempo de projeto (dias)'].astype(int)
df_cronograma['Projeto'] = df_cronograma['Projeto'].astype(str)
df_cronograma['Status do projeto'] = df_cronograma['Status do projeto'].astype(str)

# Salvar a aba "Cronograma" atualizada
with pd.ExcelWriter(r'C:\Users\jeff_\OneDrive\Área de Trabalho\analise-de-gerencia-de-projetos\base-de-dados-gerencia-de-projetos.xlsx', engine='openpyxl', mode='a', if_sheet_exists="replace") as writer:
    df_cronograma.to_excel(writer, sheet_name='Cronograma', index=False)

print('Aba "Cronograma" atualizada com sucesso!')

