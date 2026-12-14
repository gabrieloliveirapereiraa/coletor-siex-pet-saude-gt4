import pandas as pd
from coletor_siex import (
    CONFIG,
    carregar_registros_existentes,
    carregar_palavras_chave,
    consolidar_resultados,
)

df_base = carregar_registros_existentes(
    CONFIG["arquivo_base"],
    CONFIG["aba_triagem"],
    CONFIG["linha_cabecalho_base"],
)
print("Total na base:", len(df_base))
print("Colunas da base:", list(df_base.columns))

termos = carregar_palavras_chave(
    CONFIG["arquivo_base"],
    linha_cabecalho=CONFIG["linha_cabecalho_base"],
)
print("Termos pendentes carregados:", termos)

# Pega um registro da base (se existir) para simular: 1 igual e 1 com status alterado
id_existente = str(df_base["Registro_Key"].iloc[0]) if len(df_base) > 0 else "999999"
col_status = next(
    (c for c in ["Último Status SIEX", "Status Anterior"] if c in df_base.columns),
    next((c for c in df_base.columns if str(c).startswith("Status SIEX")), None),
)
status_existente = (
    str(df_base[col_status].iloc[0])
    if col_status and len(df_base) > 0
    else "Atividade em desenvolvimento"
)

dados_simulados = [
    # 1. Registro novo (fictício)
    {
        "Registro_Key": "99999999",
        "Registro SIEX": "99999999",
        "Tipo": "Projeto",
        "Título da Ação": "Teste Registro Novo teste_rapido.py",
        "Unidade": "Faculdade de Medicina",
        "Departamento": "Teste",
        "Coordenador(a)": "Fulano",
        "Status SIEX (Atual)": "Atividade em desenvolvimento",
        "Termo Encontrado": "teste",
    },
    # 2. Registro existente COM mudança de status
    {
        "Registro_Key": id_existente,
        "Registro SIEX": id_existente,
        "Tipo": "Projeto",
        "Título da Ação": "Teste Mudança teste_rapido.py",
        "Unidade": "Faculdade de Medicina",
        "Departamento": "Teste",
        "Coordenador(a)": "Fulano",
        "Status SIEX (Atual)": "STATUS_DIFERENTE_TESTE",
        "Termo Encontrado": "teste",
    },
    # 3. Registro existente SEM mudança de status
    {
        "Registro_Key": id_existente,
        "Registro SIEX": id_existente,
        "Tipo": "Projeto",
        "Título da Ação": "Teste Sem Mudança teste_rapido.py",
        "Unidade": "Faculdade de Medicina",
        "Departamento": "Teste",
        "Coordenador(a)": "Fulano",
        "Status SIEX (Atual)": status_existente,
        "Termo Encontrado": "teste",
    },
]

novos_df, mudancas_df = consolidar_resultados(df_base, dados_simulados)
print("\n--- NOVOS_DF ---")
print(novos_df[["Registro SIEX", "Título da Ação", "Status SIEX (Atual)"]])

print("\n--- MUDANCAS_DF ---")
print(mudancas_df[["Registro SIEX", "Status SIEX (Atual)", "Status Anterior", "Atualizado?"]])