import re
import time
from datetime import datetime
from pathlib import Path
import pandas as pd
from bs4 import BeautifulSoup
from openpyxl.utils import get_column_letter
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

# 
# 1. VARIÁVEIS DE CONFIGURAÇÃO (Ajustar conforme o ambiente .xlsx e o HTML)
# 

CONFIG = {
    "url_siex": "https://sistemas.ufmg.br/siex/PrincipalVisitante.do",
    "url_planilha_sheets": "https://docs.google.com/spreadsheets/d/1dg3ksm21_gReA7MQi7i7AKtRgRsjsfAOq5xxJA0nrmg/edit?usp=sharing",
    "aba_triagem": "2_Triagem_SIEX_PDF",
    "linha_cabecalho_base": 3,  # Linha 4 no Excel (índice 3 começando em 0)
    "arquivo_saida": "dados/Atualizacao_SIEX.xlsx",
    "headless": False,  # False = mostra o navegador abrindo
    "pausa_entre_buscas_seg": 1.5,
    "max_tentativas_por_termo": 2,
    "seletor_campo_palavra_chave": "input[type='text']",
    "seletor_botao_pesquisar": "input[type='submit'], button[type='submit']",
    "seletor_linhas_tabela": "table tr",
}

PALAVRAS_CHAVE = [
    "saúde digital",
    "telessaúde",
    "tele",
    "informática em saúde",
    "IA saúde",
    "telemedicina",
    "telenfermagem",
    "teleodontologia",
    "telemonitoramento",
    "teleconsultoria",
    "telediagnóstico",
    "prontuário eletrônico",
    "letramento digital",
    "inteligência artificial",
    "aplicativo",
    "digital",
]

# 
# 2. FUNÇÕES AUXILIARES DE DADOS E EXTRAÇÃO
# 

def normalizar_url_sheets_xlsx(url: str) -> str:
    url = (url or "").strip()
    if not url:
        return ""
    match = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", url)
    if match:
        return f"https://docs.google.com/spreadsheets/d/{match.group(1)}/export?format=xlsx"
    return url


def resolver_caminho_sem_sobrescrever(caminho_alvo: Path) -> Path:
    if not caminho_alvo.exists():
        return caminho_alvo

    contador = 1
    while True:
        candidato = caminho_alvo.with_name(
            f"{caminho_alvo.stem} ({contador}){caminho_alvo.suffix}"
        )
        if not candidato.exists():
            return candidato
        contador += 1


def ajustar_largura_colunas(worksheet, largura_min: int = 14, largura_max: int = 55, folga: int = 4):
    for idx, col in enumerate(worksheet.columns, start=1):
        maior_texto = max((len(str(cel.value or "")) for cel in col), default=0)
        largura_final = min(max(maior_texto + folga, largura_min), largura_max)
        worksheet.column_dimensions[get_column_letter(idx)].width = largura_final


def ler_aba_planilha(aba: str, skiprows: int) -> pd.DataFrame:
    url_export = normalizar_url_sheets_xlsx(CONFIG.get("url_planilha_sheets", ""))
    if not url_export:
        raise ValueError("Configure 'url_planilha_sheets' em CONFIG com o link da planilha no Google Sheets.")

    try:
        return pd.read_excel(url_export, sheet_name=aba, skiprows=skiprows)
    except Exception as erro:
        raise RuntimeError(
            f"Não foi possível ler a aba '{aba}' do Google Sheets. Verifique a conexão e o compartilhamento: {erro}"
        ) from erro


def carregar_registros_existentes(aba: str, skiprows: int) -> pd.DataFrame:
    df = ler_aba_planilha(aba, skiprows)
    df = df.dropna(how="all").copy()

    df["Registro_Key"] = (
        df["Registro SIEX"]
        .astype(str)
        .str.replace(".0", "", regex=False)
        .str.strip()
    )
    return df


def carregar_palavras_chave(
    aba_fontes: str = "4_Palavras_Chave_Fontes",
    linha_cabecalho: int = 3,
    apenas_pendentes: bool = True,
) -> list[str]:
    """
    Carrega termos de busca da aba 4_Palavras_Chave_Fontes para a fonte SIEX-UFMG.
    Quando apenas_pendentes=True, executa apenas termos marcados como
    'A fazer', 'Pendente' ou 'Revalidar' (case-insensitive).
    """
    status_alvo = {"a fazer", "pendente", "revalidar"}

    try:
        df_fontes = ler_aba_planilha(aba_fontes, linha_cabecalho)
        df_fontes = df_fontes.dropna(how="all").copy()

        if "Fonte" in df_fontes.columns and "Palavra-Chave / Termo" in df_fontes.columns:
            fonte_norm = df_fontes["Fonte"].astype(str).str.strip().str.upper()
            df_siex = df_fontes[fonte_norm == "SIEX-UFMG"].copy()

            if apenas_pendentes and "Status da Busca" in df_siex.columns:
                status_norm = (
                    df_siex["Status da Busca"]
                    .fillna("")
                    .astype(str)
                    .str.strip()
                    .str.lower()
                )
                df_siex = df_siex[status_norm.isin(status_alvo)].copy()

            termos = (
                df_siex["Palavra-Chave / Termo"]
                .dropna()
                .astype(str)
                .str.strip()
            )
            termos = [t for t in termos if t and t.lower() != "nan"]
            termos_unicos = list(dict.fromkeys(termos))

            if termos_unicos:
                return termos_unicos
    except Exception as e:
        print(f"Aviso ao ler {aba_fontes}: {e}. Usando lista padrão de fallback.")

    return PALAVRAS_CHAVE


def extrair_linhas_da_tabela(html: str, termo_buscado: str) -> list[dict]:
    """Lê o HTML retornado pela busca e transforma cada linha de resultado em dicionário."""
    soup = BeautifulSoup(html, "html.parser")
    registros = []

    for tr in soup.select(CONFIG["seletor_linhas_tabela"]):
        cols = [cel.get_text(" ", strip=True) for cel in tr.find_all(["td", "th"])]

        # Cada linha válida do SIEX tem 9 colunas (a 0 é oculta com o link VerIdentificacao.do)
        if len(cols) < 8:
            continue

        registro_id = cols[1].strip()
        if not registro_id.isdigit():
            continue

        registros.append({
            "Registro_Key": registro_id,
            "Registro SIEX": registro_id,
            "Tipo": cols[2].strip(),
            "Título da Ação": cols[3].strip(),
            "Unidade": cols[4].strip(),
            "Departamento": cols[5].strip(),
            "Coordenador(a)": cols[6].strip(),
            "Status SIEX (Atual)": cols[7].strip(),
            "Termo Encontrado": termo_buscado,
        })

    return registros


# 
# 3. FUNÇÃO DE NAVEGAÇÃO E CONSULTA NO SIEX
# 

def consultar_termo_no_siex(page, termo: str) -> list[dict]:
    """
    Executa a busca de um termo no SIEX com retry automático e percorre
    todas as páginas de resultados caso haja paginação.
    """
    for tentativa in range(1, CONFIG["max_tentativas_por_termo"] + 1):
        try:
            page.goto(CONFIG["url_siex"], wait_until="domcontentloaded", timeout=30000)

            link_pesquisa = page.get_by_text("Pesquisar atividades de extensão", exact=False)
            if link_pesquisa.count() > 0:
                link_pesquisa.first.click()
                page.wait_for_load_state("domcontentloaded", timeout=20000)

            # Caixa de texto "Título / Palavra-chave" (índice 3)
            campo = page.locator(CONFIG["seletor_campo_palavra_chave"]).nth(3)
            campo.fill("")
            campo.fill(termo)

            # Botão "Pesquisar" (primeiro botão submit da página)
            botao = page.locator(CONFIG["seletor_botao_pesquisar"]).first
            botao.click()

            # Aguarda o AJAX/servidor montar a tabela na tela (3 segundos de segurança)
            page.wait_for_timeout(3000)

            corpo_texto = page.inner_text("body")
            if "Error 500" in corpo_texto or "JspException" in corpo_texto:
                raise RuntimeError(f"Erro 500 do servidor JSP ao buscar '{termo}'")

            registros_termo = []
            pagina_atual = 1

            while True:
                novos_da_pagina = extrair_linhas_da_tabela(page.content(), termo)
                registros_termo.extend(novos_da_pagina)

                # Procura link/botão de próxima página na tabela do SIEX
                btn_proxima = page.locator("a:has-text('Próxima'), a:has-text('Próximo'), a[title*='Próxima']").first
                if btn_proxima.count() > 0 and btn_proxima.is_visible():
                    pagina_atual += 1
                    print(f"    -> Lendo página {pagina_atual}...")
                    btn_proxima.click()
                    page.wait_for_timeout(2000)
                else:
                    break

            return registros_termo

        except (PlaywrightTimeoutError, RuntimeError, Exception) as erro:
            print(f"  [Aviso] Tentativa {tentativa} falhou para '{termo}': {erro}")
            if tentativa < CONFIG["max_tentativas_por_termo"]:
                print("  [Ação] Reiniciando sessão e tentando novamente...")
                time.sleep(2)
            else:
                print(f"  [Falha] Pulando '{termo}' após {tentativa} tentativas.")
                return []

    return []


# 
# 4. ORQUESTRAÇÃO E COMPARAÇÃO (NOVOS vs. ATUALIZADOS)
# 

def consolidar_resultados(df_base: pd.DataFrame, coletados: list[dict]) -> tuple[pd.DataFrame, pd.DataFrame]:
    if not coletados:
        return pd.DataFrame(), pd.DataFrame()

    df_novo_bruto = pd.DataFrame(coletados)

    df_agrupado = (
        df_novo_bruto.groupby("Registro_Key", as_index=False)
        .agg({
            "Registro SIEX": "first",
            "Tipo": "first",
            "Título da Ação": "first",
            "Unidade": "first",
            "Departamento": "first",
            "Coordenador(a)": "first",
            "Status SIEX (Atual)": "first",
            "Termo Encontrado": lambda s: "; ".join(dict.fromkeys(s)),
        })
    )

    ids_existentes = set(df_base["Registro_Key"])
    novos_registros = df_agrupado[~df_agrupado["Registro_Key"].isin(ids_existentes)].copy()

    col_status_base = next(
        (c for c in ["Último Status SIEX", "Status Anterior"] if c in df_base.columns),
        next((c for c in df_base.columns if str(c).startswith("Status SIEX")), None),
    )
    if col_status_base is None:
        raise KeyError(
            f"Não foi encontrada coluna de status anterior na base. Colunas disponíveis: {list(df_base.columns)}"
        )

    mapa_status_antigo = dict(zip(df_base["Registro_Key"], df_base[col_status_base]))
    ja_existentes = df_agrupado[df_agrupado["Registro_Key"].isin(ids_existentes)].copy()
    ja_existentes["Status Anterior"] = ja_existentes["Registro_Key"].map(mapa_status_antigo)

    mudancas_status = ja_existentes[
        ja_existentes["Status SIEX (Atual)"].astype(str).str.lower().str.strip()
        != ja_existentes["Status Anterior"].astype(str).str.lower().str.strip()
    ].copy()
    mudancas_status["Atualizado?"] = ""

    return novos_registros.drop(columns=["Registro_Key"]), mudancas_status.drop(columns=["Registro_Key"])


def main():
    print("Carregando planilha base...")
    df_base = carregar_registros_existentes(
        CONFIG["aba_triagem"],
        CONFIG["linha_cabecalho_base"],
    )
    print(f"Registros já catalogados na base: {len(df_base)}")

    palavras_chave = carregar_palavras_chave(
        linha_cabecalho=CONFIG["linha_cabecalho_base"],
    )
    print(f"Palavras-chave carregadas: {len(palavras_chave)}")

    todos_coletados = []

    with sync_playwright() as p:
        navegador = p.chromium.launch(headless=CONFIG["headless"])
        contexto = navegador.new_context()
        pagina = contexto.new_page()

        for termo in palavras_chave:
            print(f"Buscando no SIEX: '{termo}'...")
            resultados = consultar_termo_no_siex(pagina, termo)
            print(f"  -> {len(resultados)} linha(s) extraída(s).")
            todos_coletados.extend(resultados)
            time.sleep(CONFIG["pausa_entre_buscas_seg"])

        navegador.close()

    novos_df, mudancas_df = consolidar_resultados(df_base, todos_coletados)
    print(f"\nResumo: {len(novos_df)} registro(s) novo(s) | {len(mudancas_df)} mudança(s) de status.")

    data_arquivo = datetime.now().strftime("%Y-%m-%d")
    caminho_saida = Path(CONFIG["arquivo_saida"])
    arquivo_saida_datado = resolver_caminho_sem_sobrescrever(
        caminho_saida.with_name(f"{caminho_saida.stem}_{data_arquivo}{caminho_saida.suffix}")
    )

    with pd.ExcelWriter(arquivo_saida_datado, engine="openpyxl") as writer:
        if not novos_df.empty:
            novos_df.to_excel(writer, sheet_name="Novos_Registros", index=False)
        else:
            pd.DataFrame([{"Mensagem": "Nenhum registro novo encontrado."}]).to_excel(
                writer, sheet_name="Novos_Registros", index=False
            )

        if not mudancas_df.empty:
            mudancas_df.to_excel(writer, sheet_name="Mudancas_Status", index=False)
        else:
            pd.DataFrame([{"Mensagem": "Nenhuma mudança em registros já catalogados."}]).to_excel(
                writer, sheet_name="Mudancas_Status", index=False
            )

        for aba_nome in writer.sheets:
            ajustar_largura_colunas(writer.sheets[aba_nome])

    print(f"Arquivo gerado com sucesso: {arquivo_saida_datado}")


if __name__ == "__main__":
    main()