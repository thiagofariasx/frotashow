"""
Rotinas do FrotaShow para o AutoCLIF.

Reaproveita login, driver e download do autoclif_main.py e acrescenta:
  - rotina_pedidos_sintetico(): baixa "Pedidos Geral Sintético" (Colunado, XLSX)
    do último mês e grava na aba RELA_CLIF_GERAL da planilha do FrotaShow.
"""
import os
import time
from datetime import datetime

import pandas as pd
import gspread
from dateutil.relativedelta import relativedelta
from oauth2client.service_account import ServiceAccountCredentials
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC

from autoclif_main import DOWNLOAD_PATH, CHAVE_JSON, aguardar_download

URL_PEDIDOS_SINTETICO = "https://sesce.clif.rvimola.com.br/Relsaidasgerals/filtrosaidas_sintetico"

# Planilha-BD do FrotaShow (pode ser trocada por variável de ambiente)
PLANILHA_FROTASHOW_URL = os.environ.get(
    "FROTASHOW_PLANILHA_URL",
    "https://docs.google.com/spreadsheets/d/1OEUS-HDs2Ru5FK72vaRXJg55RIaptSWgLyIauaQtI6o/edit",
)
ABA_CLIF_GERAL = "RELA_CLIF_GERAL"

# Janela do relatório: data final = hoje, data inicial = N meses antes
MESES_JANELA = int(os.environ.get("FROTASHOW_MESES_JANELA", "1"))

# Colunas sem as quais o relatório é considerado inválido (comparadas sem espaços nas pontas)
COLUNAS_OBRIGATORIAS = {
    "Pedido:", "Data Expedição", "destinatario", "Projeto:", "Status", "Crítico?", "Motivo Crítico",
}

# Onde gravar "atualizado em" (fora das 31 colunas do relatório, A..AE)
CELULA_ROTULO_ATUALIZACAO = "AG1"
CELULA_VALOR_ATUALIZACAO = "AG2"


def obter_periodo_ultimo_mes(hoje=None):
    """02/12/2026 -> ('02/11/2026', '02/12/2026')."""
    hoje = hoje or datetime.now()
    ini = hoje - relativedelta(months=MESES_JANELA)
    return ini.strftime("%d/%m/%Y"), hoje.strftime("%d/%m/%Y")


def _valor_seguro(v):
    if isinstance(v, (int, float, str, bool)):
        return v
    return str(v)


def preparar_linhas(df):
    """DataFrame -> lista de listas pronta para o Sheets (cabeçalho sem espaços nas pontas)."""
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    for c in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[c]):
            tem_hora = (df[c].dropna().dt.normalize() != df[c].dropna()).any()
            df[c] = df[c].dt.strftime("%d/%m/%Y %H:%M:%S" if tem_hora else "%d/%m/%Y")
    df = df.fillna("")
    linhas = [[_valor_seguro(v) for v in r] for r in df.values.tolist()]
    return [df.columns.tolist()] + linhas


def validar_relatorio(df):
    """Impede que um relatório vazio ou com layout diferente apague o BD."""
    if df is None or df.empty:
        raise RuntimeError("Relatório do CLIF veio vazio; a aba RELA_CLIF_GERAL não foi alterada.")
    faltando = COLUNAS_OBRIGATORIAS - {str(c).strip() for c in df.columns}
    if faltando:
        raise RuntimeError(
            f"Layout do relatório mudou (faltam colunas: {', '.join(sorted(faltando))}); "
            "a aba RELA_CLIF_GERAL não foi alterada."
        )


def _conectar_aba(nome_aba):
    scope = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]
    creds = ServiceAccountCredentials.from_json_keyfile_name(CHAVE_JSON, scope)
    return gspread.authorize(creds).open_by_url(PLANILHA_FROTASHOW_URL).worksheet(nome_aba)


def gravar_rela_clif_geral(df):
    validar_relatorio(df)
    dados = preparar_linhas(df)
    sheet = _conectar_aba(ABA_CLIF_GERAL)
    sheet.clear()
    sheet.update(range_name="A1", values=dados)
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    sheet.update(range_name=CELULA_ROTULO_ATUALIZACAO, values=[["ATUALIZADO_EM"]])
    sheet.update(range_name=CELULA_VALOR_ATUALIZACAO, values=[[agora]])
    return len(dados) - 1


def rotina_pedidos_sintetico(driver, wait):
    """Baixa Pedidos Geral Sintético (Colunado, XLSX) do último mês e grava em RELA_CLIF_GERAL.
    Retorna a quantidade de pedidos gravados."""
    d_ini, d_fim = obter_periodo_ultimo_mes()
    print(f"\n📋 Executando Rotina: [Pedidos Geral Sintético] ({d_ini} a {d_fim})")

    driver.get(URL_PEDIDOS_SINTETICO)
    wait.until(EC.presence_of_element_located((By.ID, "filtro_dtcreate_ped_before")))
    time.sleep(2)

    # Dt. Criado (De / Até), cliente SES-CE, armazém SES CE, tipo Colunado
    driver.execute_script(
        f"""
        document.getElementById('filtro_dtcreate_ped_before').value = '{d_ini}';
        document.getElementById('filtro_dtcreate_ped_after').value  = '{d_fim}';
        document.getElementById('filtro_cod_wcli').value = '1';
        document.getElementById('cod_wms').value = '1';
        document.getElementById('RelsaidasgeralTipofiltro').value = '1';
        EscolhaTipoRelatorio();
        """
    )
    wait.until(EC.element_to_be_clickable((By.ID, "XLSX"))).click()

    if not aguardar_download(180):
        raise RuntimeError("O CLIF não entregou o relatório (Pedidos Geral Sintético) a tempo.")

    arquivo = max(
        (os.path.join(DOWNLOAD_PATH, f) for f in os.listdir(DOWNLOAD_PATH)),
        key=os.path.getctime,
    )
    try:
        df = pd.read_excel(arquivo, header=0)
        total = gravar_rela_clif_geral(df)
    finally:
        try:
            os.remove(arquivo)
        except OSError:
            pass
    print(f"✅ SUCESSO: {total} pedidos gravados em '{ABA_CLIF_GERAL}'.")
    return total
