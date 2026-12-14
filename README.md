# Mapeamento da Saúde Digital (PET-Saúde Digital - GT4)

Este projeto reúne o script de coleta e comparação de ações de extensão do *SIEX-UFMG* e a estrutura de apoio à triagem do GT4 (Educação em Saúde Digital).

## Estrutura do Projeto

- `coletor_siex.py`: lê os termos pendentes na planilha mestre (`Mapeamento_Saude_Digital_UFMG_PET.xlsx`), consulta o SIEX-UFMG, compara os resultados com a base já triada e gera uma planilha com os achados (`Atualizacao_SIEX_AAAA-MM-DD.xlsx`, contendo as abas `Novos_Registros` e `Mudancas_Status`), preservando as colunas originais para facilitar a colagem manual na aba de triagem.
- `Mapeamento_Saude_Digital_UFMG_PET.xlsx` *(disponível no Google Planilhas/Google Drive do grupo)* - planilha mestre do mapeamento:
  - `1_Resumo_Painel`: indicadores consolidados da base.
  - `2_Triagem_SIEX_PDF`: base de triagem, classificação (`Decisão de Triagem`, `Etiqueta GT4`), observações e status de referência (`Último Status SIEX`).
  - `3_Modelo_Oficial_B2`: estrutura/modelo oficial de consolidação.
  - `4_Palavras_Chave_Fontes`: palavras-chave, status da busca, data de referência e observações.
- `Atualizacao_SIEX_AAAA-MM-DD.xlsx`: arquivo `.xlsx` gerado pelo script a cada execução com as abas `Novos_Registros` e `Mudancas_Status`.

## Como rodar uma nova busca automatizada no SIEX pelo script

- Entre na versão mais recente de `Mapeamento_Saude_Digital_UFMG_PET.xlsx` no Google Drive do grupo, e abra (pelo Google Planilhas) a planilha mestre antes de iniciar uma nova rodada.

- Cadastre os novos termos/palavras-chave na aba `4_Palavras_Chave_Fontes`:
  - Preencha o campo `Fonte` como `SIEX-UFMG`.
  - Defina o `Status da Busca` como `"A fazer"` (ou `"Revalidar"` para reexecutar um termo antigo).
  - Opcional: informe o `Eixo Temático`, a `Palavra-Chave / Termo` e o `Responsável`.
  - Não apague termos já concluídos para preservar o histórico e a data da consulta.

- Execute o script (crie uma pasta localmente no computador para isso):

```bash
python coletor_siex.py
```

- Revise a planilha gerada (`Atualizacao_SIEX.xlsx`):
  - Confira a aba `Novos_Registros` (aqueles que ainda não estavam presentes na aba `2_Triagem_SIEX_PDF` da planilha mestre).
  - Confira a aba `Mudancas_Status` (registros já catalogados cujo status atual difere de `Último Status SIEX`).

- Faça a triagem e atualize a base mestre:
  - Aplique um pente-fino para remover registros que não tenham aderência ao recorte de saúde digital.
  - Copie os registros aprovados/atualizados e cole na aba `2_Triagem_SIEX_PDF` da planilha mestre, preenchendo manualmente os campos `Decisão de Triagem`, `Etiqueta GT4`, `Último Status SIEX` e `Observações`.

- Por fim, confira se os dados na aba `1_Resumo_Painel` abrangem todas as linhas da tabela e atualize o arquivo no Google Drive do grupo.

## Pré-requisitos

Recomenda-se utilizar Python 3.10+ em um ambiente virtual (`.venv`):

```bash
# Criar e ativar o ambiente virtual (opcional, mas recomendado)
python -m venv .venv
source .venv/bin/activate          # Linux/Mac
.venv\Scripts\Activate.ps1       # Windows (PowerShell)

# Instalar as dependências
python -m pip install -r requirements.txt

# Baixar o navegador Chromium usado pelo Playwright (necessário na 1ª execução)
python -m playwright install chromium
```
