"""
FrotaShow - API (Flask Blueprint) + acesso ao Google Sheets.

Endpoints (prefixo /api/frotashow):
  GET  /pedidos                    pedidos do BD já enriquecidos com o CLIF (crítico, status, % separação...)
  POST /importar                   {"texto": "<colagem do Excel>"}  -> grava em PEDIDOS e confronta
  GET  /inconsistencias            lista o que diverge do CLIF
  POST /inconsistencias/aceitar    {"ids": [...]} ou {"tipo": "DATA_DIVERGENTE"}  -> corrige no BD
  POST /recalcular                 reatualiza as colunas calculadas da aba PEDIDOS
  POST /pedidos/<id>/reagendar     {"data": "2026-12-10", "motivo": "..."}
  POST /pedidos/<id>/excluir       remove o pedido da base
  GET  /painel                     pedidos + estado + inconsistências numa só chamada (o que a tela usa)
  POST /pedidos/<id>/ocorrencia    {"texto": "..."}  anota o que aconteceu com o pedido
  GET  /relatorio?de=&ate=         Excel detalhado dos pedidos agendados no período (datas AAAA-MM-DD)
  GET  /viagens/pdf?data=          PDF das viagens despachadas no dia
  GET  /estado                     viagens, paradas, equipe, frota e unidades (compartilhados)
  POST /estado/aplicar             {"mudancas": [...]}  grava só o que mudou, com detecção de conflito
  GET  /saude                      conferência de abas e da última sincronização
  POST /login                      {"usuario": "...", "senha": "..."} -> token (todas as outras rotas exigem)

Acesso: usuários e senhas ficam na aba USUARIOS da planilha (USUARIO | SENHA | ATIVO | OBS). Nada a configurar no Render.
"""
import hashlib
import hmac
import json
import os
import threading
import time
from datetime import datetime

import gspread
from flask import Blueprint, jsonify, request, send_file
from gspread.utils import rowcol_to_a1
from itsdangerous import BadSignature, SignatureExpired, URLSafeTimedSerializer
from oauth2client.service_account import ServiceAccountCredentials

import frotashow_core as core
import frotashow_estado as est
import frotashow_pdf as pdf
import frotashow_relatorio as relatorio
from frotashow_core import ABA_PEDIDOS, CAB_PEDIDOS

# O Render roda em UTC: sem isto, auditoria e ocorrências saem 3h adiantadas. (tzset não existe no Windows)
os.environ.setdefault("TZ", "<-03>3")
if hasattr(time, "tzset"):
    time.tzset()

PLANILHA_URL = os.environ.get(
    "FROTASHOW_PLANILHA_URL",
    "https://docs.google.com/spreadsheets/d/1OEUS-HDs2Ru5FK72vaRXJg55RIaptSWgLyIauaQtI6o/edit",
)
CHAVE_JSON = os.environ.get("FROTASHOW_CHAVE_JSON", "chave_google.json")

ABA_CLIF, ABA_RESUMO = "RELA_CLIF_GERAL", "RESUMO_SEPARACAO"
ABA_DEPARA, ABA_AUDIT, ABA_SYNC = "DEPARA_DESTINO", "AUDITORIA", "SYNC_CLIF"
ABA_USUARIOS = "USUARIOS"
CAB_DEPARA = ["CLIF_DESTINATARIO", "SIGLA"]
CAB_USUARIOS = ["USUARIO", "SENHA", "ATIVO", "OBS", "PERFIL"]
PERFIS_ADM = {"ADM", "ADMIN", "ADMINISTRADOR"}
CAB_AUDIT = ["DATA_HORA", "USUARIO", "ACAO", "PEDIDO", "CAMPO", "ANTES", "DEPOIS", "DETALHE"]
COLUNAS_EXTRAS_PEDIDOS = est.COLUNAS_EXTRAS_PEDIDOS

TTL_CACHE = {ABA_PEDIDOS: 20, est.ABA_OCORRENCIAS: 20, ABA_USUARIOS: 90, est.ABA_VIAGENS: 15, est.ABA_PARADAS: 15, est.ABA_EQUIPE: 90, est.ABA_UNIDADES: 90}      # segundos; as demais abas só mudam quando o robô sincroniza
TTL_PADRAO = 60
TTL_CABECALHO = 300                 # cabeçalho (linha 1) guardado para gravar sem reler a aba
ESPERAS_COTA = (2, 4, 8)            # segundos entre novas tentativas quando o Google responde 429 (cota)
_ESCRITA = est.ESCRITA              # uma escrita por vez (importar / aceitar / recalcular / estado)


class BaseCLIFVazia(Exception):
    pass


def _cota_excedida(e):
    if isinstance(e, gspread.exceptions.APIError):
        return getattr(e, "code", None) in (429, 503) or "Quota exceeded" in str(e)
    return False


def com_retentativa(fn, *a, **k):
    """Executa uma chamada ao Google; se bater no limite por minuto (429), espera e tenta de novo."""
    for espera in ESPERAS_COTA + (None,):
        try:
            return fn(*a, **k)
        except Exception as e:
            if espera is None or not _cota_excedida(e):
                raise
            print(f"[FrotaShow] cota do Google Sheets atingida; nova tentativa em {espera}s")
            time.sleep(espera)


def _linhas_de(valores):
    """Valores crus da aba -> (cabeçalho, linhas como dicts com '_linha')."""
    linhas, cab = [], []
    if valores:
        cab = [str(c).strip() for c in valores[0]]
        for i, row in enumerate(valores[1:], start=2):
            if not any(str(c).strip() for c in row):
                continue
            d = {h: (row[j] if j < len(row) else "") for j, h in enumerate(cab) if h}
            d["_linha"] = i
            linhas.append(d)
    return cab, linhas


# ------------------------------------------------------------------ acesso ao Google Sheets

class Repo:
    """Acesso ao Sheets economizando cota: guarda as abas (objetos), os cabeçalhos e os dados por alguns
    segundos, e lê várias abas numa única chamada (values:batchGet) sempre que possível."""
    def __init__(self):
        self._ss = None
        self._cache = {}
        self._abas = {}
        self._cabs = {}
        self._ultima = {}               # última linha preenchida de cada aba (da última leitura completa)
        self._lock = threading.RLock()
        self._fila = None               # auditoria em segundo plano

    def _planilha(self):
        if self._ss is None:
            scope = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]
            env = os.environ.get("GOOGLE_CREDENTIALS_JSON")
            if env:
                creds = ServiceAccountCredentials.from_json_keyfile_dict(json.loads(env), scope)
            else:
                creds = ServiceAccountCredentials.from_json_keyfile_name(CHAVE_JSON, scope)
            self._ss = com_retentativa(lambda: gspread.authorize(creds).open_by_url(PLANILHA_URL))
        return self._ss

    def _carregar_abas(self):
        """Uma só leitura de metadados traz todas as abas da planilha."""
        self._abas = {w.title: w for w in com_retentativa(self._planilha().worksheets)}

    def _aba(self, nome, cab_padrao=None):
        with self._lock:
            if nome not in self._abas:
                self._carregar_abas()
            if nome in self._abas:
                return self._abas[nome]
            if cab_padrao is None:
                raise gspread.exceptions.WorksheetNotFound(nome)
            ss = self._planilha()
            ws = com_retentativa(ss.add_worksheet, title=nome, rows=200, cols=max(len(cab_padrao), 4))
            com_retentativa(ws.update, range_name="A1", values=[cab_padrao])
            if nome == ABA_USUARIOS:
                try:
                    ws.format("B:B", {"numberFormat": {"type": "TEXT"}})
                except Exception:
                    pass
            self._abas[nome] = ws
            self._cabs[nome] = (time.time(), list(cab_padrao))
            return ws

    def _esquecer_abas(self):
        with self._lock:
            self._abas.clear()
            self._cabs.clear()

    def invalidar(self, nome=None):
        with self._lock:
            if nome is None:
                self._cache.clear()
            else:
                self._cache.pop(nome, None)

    def _velha(self, nome, fresh):
        ts, linhas = self._cache.get(nome, (0, None))
        return fresh or linhas is None or time.time() - ts > TTL_CACHE.get(nome, TTL_PADRAO)

    def precarregar(self, nomes, fresh=False):
        """Lê de uma vez (1 chamada ao Google) todas as abas da lista que estiverem vencidas no cache."""
        with self._lock:
            faltam = [n for n in dict.fromkeys(nomes) if self._velha(n, fresh)]
            if len(faltam) < 2:
                return set()
            try:
                for n in faltam:            # garante que todas existem (a 1ª vez cria as que faltarem)
                    self._aba(n)
                resp = com_retentativa(self._planilha().values_batch_get,
                                       ["'" + n.replace("'", "''") + "'" for n in faltam],
                                       params={"valueRenderOption": "UNFORMATTED_VALUE"})
            except Exception as e:
                print(f"[FrotaShow] leitura em lote falhou ({e}); lendo aba por aba")
                return set()
            agora = time.time()
            for n, vr in zip(faltam, resp.get("valueRanges", [])):
                self._ultima[n] = len(vr.get("values", []))
                cab, linhas = _linhas_de(vr.get("values", []))
                self._cache[n] = (agora, linhas)
                if cab:
                    self._cabs[n] = (agora, cab)
            return set(faltam)

    def ler(self, nome, cab_padrao=None, fresh=False):
        """Linhas da aba como dicts (cabeçalhos sem espaços nas pontas) + '_linha' (nº da linha no Sheets).
        Se o Google recusar a leitura (ex.: limite de cota) e houver cópia anterior, devolve a cópia."""
        with self._lock:
            ts, linhas = self._cache.get(nome, (0, None))
            if self._velha(nome, fresh):
                try:
                    ws = self._aba(nome, cab_padrao)
                    valores = com_retentativa(ws.get_all_values, value_render_option="UNFORMATTED_VALUE")
                except gspread.exceptions.WorksheetNotFound:
                    self._esquecer_abas()
                    raise
                except Exception:
                    if linhas is None or fresh:
                        raise
                    return [dict(r) for r in linhas]   # cópia antiga é melhor que erro (só em leituras de exibição)
                self._ultima[nome] = len(valores)
                cab, linhas = _linhas_de(valores)
                self._cache[nome] = (time.time(), linhas)
                if cab:
                    self._cabs[nome] = (time.time(), cab)
            return [dict(r) for r in linhas]

    def cabecalho(self, nome):
        with self._lock:
            ts, cab = self._cabs.get(nome, (0, None))
            if cab is None or time.time() - ts > TTL_CABECALHO:
                cab = [str(c).strip() for c in com_retentativa(self._aba(nome).row_values, 1)]
                self._cabs[nome] = (time.time(), cab)
            return list(cab)

    def garantir_colunas(self, nome, colunas):
        """Cria a aba (se faltar) e acrescenta à direita as colunas que não existirem. Nunca apaga nem renomeia."""
        ws = self._aba(nome, colunas)
        self._cabs.pop(nome, None)
        cab = self.cabecalho(nome)
        faltam = [c for c in colunas if c not in cab]
        if faltam:
            if ws.col_count < len(cab) + len(faltam):
                com_retentativa(ws.add_cols, len(cab) + len(faltam) - ws.col_count)
            com_retentativa(ws.update, range_name=rowcol_to_a1(1, len(cab) + 1), values=[faltam])
            self._cabs[nome] = (time.time(), cab + faltam)
            self.invalidar(nome)

    def _coluna(self, nome, cab, col):
        if col not in cab:                      # alguém mexeu nas colunas: relê o cabeçalho antes de gravar
            self._cabs.pop(nome, None)
            cab[:] = self.cabecalho(nome)
        return cab.index(col) + 1

    def append_linhas(self, nome, cab_padrao, linhas):
        """Acrescenta linhas logo abaixo da última linha preenchida da coluna A (endereço explícito)."""
        if not linhas:
            return
        ws = self._aba(nome, cab_padrao)
        cab = self.cabecalho(nome) or cab_padrao
        inicio = max(len(com_retentativa(ws.col_values, 1)), 1) + 1
        self._ultima.pop(nome, None)
        valores = [[r.get(h, "") for h in cab] for r in linhas]
        fim = inicio + len(valores) - 1
        if ws.row_count < fim:
            com_retentativa(ws.add_rows, fim - ws.row_count + 50)
        com_retentativa(ws.update, range_name=f"A{inicio}", values=valores)
        self.invalidar(nome)

    def gravar_lote(self, edits, novos):
        """Grava, numa só chamada ao Google, células de várias abas e linhas novas no fim de cada aba.
        edits: [(aba, linha, coluna, valor)]   novos: [(aba, cabeçalho_padrão, [dicts])]
        Use logo depois de uma leitura nova das abas (dentro do bloqueio de escrita)."""
        dados, mexidas = [], set()
        for aba, linha, col, valor in edits:
            cab = self.cabecalho(aba)
            dados.append({"range": f"'{aba}'!" + rowcol_to_a1(linha, self._coluna(aba, cab, col)), "values": [[valor]]})
            mexidas.add(aba)
        for aba, cab_padrao, linhas in novos:
            if not linhas:
                continue
            ws = self._aba(aba, cab_padrao)
            cab = self.cabecalho(aba) or cab_padrao
            ultima = self._ultima.get(aba)
            if ultima is None:
                ultima = len(com_retentativa(ws.col_values, 1))
            inicio = max(ultima, 1) + 1
            fim = inicio + len(linhas) - 1
            if ws.row_count < fim:
                com_retentativa(ws.add_rows, fim - ws.row_count + 50)
            dados.append({"range": f"'{aba}'!A{inicio}", "values": [[r.get(h, "") for h in cab] for r in linhas]})
            self._ultima[aba] = fim
            mexidas.add(aba)
        if dados:
            com_retentativa(self._planilha().values_batch_update, {"valueInputOption": "RAW", "data": dados})
        for aba in mexidas:
            self.invalidar(aba)

    def auditar_async(self, nome, cab, linhas):
        """Põe as linhas de auditoria numa fila gravada em segundo plano (com novas tentativas), para a tela
        não esperar por elas. Nada é descartado: se o Google recusar, tenta de novo depois."""
        if not linhas:
            return
        with self._lock:
            if self._fila is None:
                import queue
                self._fila = queue.Queue()
                threading.Thread(target=self._gravar_fila, daemon=True).start()
        self._fila.put((nome, cab, list(linhas)))

    def _gravar_fila(self):
        while True:
            nome, cab, linhas = self._fila.get()
            for tentativa in range(30):
                try:
                    with _ESCRITA:
                        self.append_linhas(nome, cab, linhas)
                    break
                except Exception as e:
                    print(f"[FrotaShow] auditoria aguardando para gravar ({e}); nova tentativa em 10s")
                    time.sleep(10)
            else:
                print(f"[FrotaShow] AUDITORIA NÃO GRAVADA: {linhas}")

    def pendencias_auditoria(self):
        return self._fila.qsize() if self._fila else 0

    def set_celulas(self, nome, atualizacoes):
        """atualizacoes: [(linha, nome_da_coluna, valor)]"""
        if not atualizacoes:
            return
        ws = self._aba(nome)
        cab = self.cabecalho(nome)
        dados = [{"range": rowcol_to_a1(linha, self._coluna(nome, cab, col)), "values": [[valor]]}
                 for linha, col, valor in atualizacoes]
        com_retentativa(ws.batch_update, dados)
        self.invalidar(nome)

    def excluir_linhas(self, nome, linhas):
        """Remove linhas inteiras (de baixo para cima, numa só chamada)."""
        linhas = sorted(set(linhas), reverse=True)
        if not linhas:
            return
        ws = self._aba(nome)
        pedidos = [{"deleteDimension": {"range": {"sheetId": ws.id, "dimension": "ROWS",
                                                  "startIndex": l - 1, "endIndex": l}}} for l in linhas]
        com_retentativa(self._planilha().batch_update, {"requests": pedidos})
        self._ultima.pop(nome, None)
        self.invalidar(nome)

    def excluir_linha(self, nome, linha):
        self.excluir_linhas(nome, [linha])

    def escrever_colunas(self, nome, linhas, colunas):
        """Grava colunas inteiras (a partir da linha 2). linhas = nº das linhas de cada valor, na ordem."""
        if not linhas:
            return
        ws = self._aba(nome)
        cab = self.cabecalho(nome)
        ultima = max(linhas)
        dados = []
        for col, valores in colunas.items():
            por_linha = dict(zip(linhas, valores))
            coluna = [[por_linha.get(i, "")] for i in range(2, ultima + 1)]
            j = self._coluna(nome, cab, col)
            dados.append({"range": f"{rowcol_to_a1(2, j)}:{rowcol_to_a1(ultima, j)}", "values": coluna})
        com_retentativa(ws.batch_update, dados)
        self.invalidar(nome)


# ------------------------------------------------------------------ serviço

def carregar(repo, fresh=False):
    est.garantir_estrutura(repo)
    lidas = repo.precarregar([ABA_PEDIDOS, ABA_CLIF, ABA_RESUMO, ABA_DEPARA, est.ABA_IGNORADAS], fresh=fresh)
    f = lambda n: fresh and n not in lidas          # a aba acabou de vir do Google: não lê de novo
    pedidos = repo.ler(ABA_PEDIDOS, CAB_PEDIDOS, fresh=f(ABA_PEDIDOS))
    clif = core.indexar_clif(repo.ler(ABA_CLIF, fresh=f(ABA_CLIF)))
    resumo = core.indexar_resumo(repo.ler(ABA_RESUMO, fresh=f(ABA_RESUMO)))
    depara = core.indexar_depara_destino(repo.ler(ABA_DEPARA, CAB_DEPARA, fresh=f(ABA_DEPARA)))
    return pedidos, clif, resumo, depara


def _nb(v):
    return str(v if v is not None else "").strip().upper()


def _rejeitadas(repo):
    """Inconsistências que alguém decidiu manter como estão na base: (pedido, tipo, valor_da_base)."""
    return {(str(core.norm_pedido(r.get("PEDIDO"))), str(r.get("TIPO", "")).strip(), _nb(r.get("VALOR_BASE")))
            for r in repo.ler(est.ABA_IGNORADAS, est.CAB_IGNORADAS)
            if core.chave(r.get("ATIVO")) not in _INATIVOS}


def _confrontar(repo, pedidos, clif, depara):
    """Confronto com o CLIF sem as inconsistências rejeitadas (se o valor da base mudar, volta a ser conferido)."""
    rej = _rejeitadas(repo)
    return [i for i in core.confrontar(pedidos, clif, depara)
            if (str(i["pedido"]), i["tipo"], _nb(i["valor_base"])) not in rej]


def listar_inconsistencias(repo, fresh=False):
    pedidos, clif, resumo, depara = carregar(repo, fresh)
    if not clif:
        return {"inconsistencias": [], "resumo": core.resumo_inconsistencias([]),
                "aviso": "A base do CLIF está vazia (sincronização em andamento?). Nada foi confrontado."}
    incs = _confrontar(repo, pedidos, clif, depara)
    return {"inconsistencias": incs, "resumo": core.resumo_inconsistencias(incs)}


def _registrar_rejeicao(repo, usuario, pid, tipo, base, clif, motivo):
    return {"DATA_HORA": datetime.now().strftime("%d/%m/%Y %H:%M:%S"), "USUARIO": usuario, "PEDIDO": pid,
            "TIPO": tipo, "VALOR_BASE": "" if base is None else str(base), "VALOR_CLIF": "" if clif is None else str(clif),
            "MOTIVO": motivo, "ATIVO": "SIM"}


def rejeitar(repo, ids=None, tipo=None, motivo="", usuario="web"):
    """Mantém o que está na base: a inconsistência deixa de aparecer (fica registrada quem decidiu e por quê)."""
    ids = set(ids or [])
    est.garantir_estrutura(repo)
    with _ESCRITA:
        pedidos, clif, resumo, depara = carregar(repo, fresh=True)
        alvo = [i for i in _confrontar(repo, pedidos, clif, depara) if i["id"] in ids or (tipo and i["tipo"] == tipo)]
        linhas = [_registrar_rejeicao(repo, usuario, i["pedido"], i["tipo"], i["valor_base"], i["valor_clif"],
                                      str(motivo or "").strip()) for i in alvo]
        repo.append_linhas(est.ABA_IGNORADAS, est.CAB_IGNORADAS, linhas)
        repo.auditar_async(ABA_AUDIT, CAB_AUDIT, [
            _auditar(repo, usuario, "REJEITAR_INCONSISTENCIA", i["pedido"], i["campo"], i["valor_base"], i["valor_clif"],
                     f"{i['tipo']} · mantido o valor da base" + (f" · motivo: {str(motivo).strip()}" if str(motivo or "").strip() else ""))
            for i in alvo])
    return {"rejeitadas": len(alvo), "nao_aplicadas": sorted(ids - {i["id"] for i in alvo})}


def atualizar_derivados(repo):
    with _ESCRITA:
        pedidos, clif, resumo, _ = carregar(repo, fresh=True)
        if not clif:
            raise BaseCLIFVazia("RELA_CLIF_GERAL está vazia; as colunas calculadas não foram alteradas.")
        if not pedidos:
            return {"pedidos": 0, "macros_preenchidas": 0}
        repo.garantir_colunas(ABA_PEDIDOS, COLUNAS_EXTRAS_PEDIDOS)
        cols = core.colunas_derivadas(pedidos, clif, resumo)
        macros = cols.pop("MACRO_PROJETO")
        vazias = [(p["_linha"], "MACRO_PROJETO", m) for p, m in zip(pedidos, macros)
                  if m and not str(p.get("MACRO_PROJETO", "")).strip()]
        repo.set_celulas(ABA_PEDIDOS, vazias)
        repo.escrever_colunas(ABA_PEDIDOS, [p["_linha"] for p in pedidos], cols)
        return {"pedidos": len(pedidos), "macros_preenchidas": len(vazias)}


def _auditar(repo, usuario, acao, pedido, campo, antes, depois, detalhe=""):
    return {"DATA_HORA": datetime.now().strftime("%d/%m/%Y %H:%M:%S"), "USUARIO": usuario, "ACAO": acao,
            "PEDIDO": pedido, "CAMPO": campo, "ANTES": antes, "DEPOIS": depois, "DETALHE": detalhe}


def importar(repo, texto, usuario="web"):
    ok, erros, avisos = core.parse_colagem(texto)
    with _ESCRITA:
        existentes = {core.norm_pedido(p.get("ID_PEDIDO")) for p in repo.ler(ABA_PEDIDOS, CAB_PEDIDOS, fresh=True)}
        novos = []
        for r in ok:
            if r["ID_PEDIDO"] in existentes:
                erros.append({"linha": r["_linha_colagem"], "pedido": r["ID_PEDIDO"], "motivo": "já existe na base"})
            else:
                novos.append(r)
        repo.append_linhas(ABA_PEDIDOS, CAB_PEDIDOS, novos)
        repo.append_linhas(ABA_AUDIT, CAB_AUDIT, [
            _auditar(repo, usuario, "IMPORTAR", r["ID_PEDIDO"], "", "", "", "colagem em massa") for r in novos])
        try:
            derivados = atualizar_derivados(repo)
        except BaseCLIFVazia as e:
            derivados = {"aviso": str(e)}
    ids = {r["ID_PEDIDO"] for r in novos}
    incs = [i for i in listar_inconsistencias(repo, fresh=True)["inconsistencias"] if i["pedido"] in ids]
    return {"importados": len(novos), "ignorados": sorted(erros, key=lambda e: e["linha"]),
            "avisos": avisos, "derivados": derivados,
            "inconsistencias": incs, "resumo_inconsistencias": core.resumo_inconsistencias(incs)}


def aceitar(repo, ids=None, tipo=None, usuario="web"):
    ids = set(ids or [])
    with _ESCRITA:
        pedidos, clif, resumo, depara = carregar(repo, fresh=True)
        if not clif:
            raise BaseCLIFVazia("RELA_CLIF_GERAL está vazia; nada foi corrigido.")
        incs = _confrontar(repo, pedidos, clif, depara)
        alvo = [i for i in incs if i["corrigivel"] and (i["id"] in ids or (tipo and i["tipo"] == tipo))]
        linha_de = {}
        for p in pedidos:
            linha_de.setdefault(core.norm_pedido(p.get("ID_PEDIDO")), p["_linha"])
        celulas, vinculos, trilha, novos_vinculos = [], [], [], {}
        for i in alvo:
            if i["tipo"] == "DESTINO_SEM_DEPARA":
                k = core.chave(i["valor_clif"])
                if k in novos_vinculos:
                    continue
                novos_vinculos[k] = i["valor_base"]
                vinculos.append({"CLIF_DESTINATARIO": i["valor_clif"], "SIGLA": i["valor_base"]})
                trilha.append(_auditar(repo, usuario, "VINCULAR_DESTINO", i["pedido"], "DESTINO",
                                       i["valor_clif"], i["valor_base"], "de-para aprendido"))
            else:
                celulas.append((linha_de[i["pedido"]], i["campo"], i["valor_clif"]))
                trilha.append(_auditar(repo, usuario, "ACEITAR_CORRECAO", i["pedido"], i["campo"],
                                       i["valor_base"], i["valor_clif"], i["tipo"]))
        repo.set_celulas(ABA_PEDIDOS, celulas)
        repo.append_linhas(ABA_DEPARA, CAB_DEPARA, vinculos)
        repo.append_linhas(ABA_AUDIT, CAB_AUDIT, trilha)
    return {"aplicadas": len(trilha), "campos_alterados": len(celulas), "destinos_vinculados": len(vinculos),
            "nao_aplicadas": sorted(ids - {i["id"] for i in alvo})}


def _viagem_despachada(repo, viagem_id):
    if not viagem_id:
        return False
    for r in repo.ler(est.ABA_VIAGENS, est.CAB_VIAGENS, fresh=True):
        if str(r.get("ID_VIAGEM", "")).strip() == viagem_id:
            return est.viagem_do_sheet(r)["disp"]
    return False


def reagendar(repo, pid, data_iso, motivo, usuario="web"):
    d = core.parse_data(data_iso)
    if d is None:
        raise ValueError("Data inválida.")
    if not str(motivo or "").strip():
        raise ValueError("Informe o motivo da mudança de data.")
    est.garantir_estrutura(repo)
    with _ESCRITA:
        alvo = [p for p in repo.ler(ABA_PEDIDOS, CAB_PEDIDOS, fresh=True) if core.norm_pedido(p.get("ID_PEDIDO")) == pid]
        if not alvo:
            raise LookupError("Pedido não encontrado na base.")
        p = alvo[0]
        viagem_id = str(p.get("ID_VIAGEM", "") or "").strip()
        if _viagem_despachada(repo, viagem_id):
            raise PermissionError("Este pedido está em uma viagem já despachada. Libere a edição da viagem antes de reagendar.")
        antes = core.fmt_data(core.parse_data(p.get("DATA_EXPEDICAO")))
        hist = str(p.get("HISTORICO", "") or "").strip()
        linha = f"{antes} → {core.fmt_data(d)}: {str(motivo).strip()} ({datetime.now().strftime('%d/%m %H:%M')}) · {usuario}"
        edits = [(p["_linha"], "DATA_EXPEDICAO", core.fmt_data(d)), (p["_linha"], "HISTORICO", (hist + "\n" if hist else "") + linha)]
        edits += [(p["_linha"], c, "") for c in ("ID_VIAGEM", "CONFERENTE", "CONFERIDO_EM")]   # volta para a doca
        repo.set_celulas(ABA_PEDIDOS, edits)
        # a data nova foi decidida por alguém: não volta para Inconsistências por divergir do CLIF
        repo.append_linhas(est.ABA_IGNORADAS, est.CAB_IGNORADAS, [_registrar_rejeicao(
            repo, usuario, pid, "DATA_DIVERGENTE", core.fmt_data(d), "", "reagendado: " + str(motivo).strip())])
        repo.append_linhas(ABA_AUDIT, CAB_AUDIT, [_auditar(repo, usuario, "REAGENDAR", pid, "DATA_EXPEDICAO",
                                                           antes, core.fmt_data(d), str(motivo).strip())])
    return {"pedido": pid, "data": core.fmt_data(d)}


def excluir(repo, pid, usuario="web", motivo=""):
    if not str(motivo or "").strip():
        raise ValueError("Informe o motivo da exclusão.")
    est.garantir_estrutura(repo)
    with _ESCRITA:
        alvo = [p for p in repo.ler(ABA_PEDIDOS, CAB_PEDIDOS, fresh=True) if core.norm_pedido(p.get("ID_PEDIDO")) == pid]
        if not alvo:
            raise LookupError("Pedido não encontrado na base.")
        if _viagem_despachada(repo, str(alvo[0].get("ID_VIAGEM", "") or "").strip()):
            raise PermissionError("Este pedido está em uma viagem já despachada e não pode ser excluído.")
        est.arquivar(repo, usuario, "PEDIDO", pid, motivo, alvo[0])      # cópia completa antes de apagar
        repo.excluir_linhas(ABA_PEDIDOS, [alvo[0]["_linha"]])
        repo.append_linhas(ABA_AUDIT, CAB_AUDIT, [_auditar(repo, usuario, "EXCLUIR", pid, "", "", "",
                                                           f"motivo: {str(motivo).strip()} · cópia na aba EXCLUIDOS")])
    return {"pedido": pid}


def ocorrencia(repo, pid, texto, usuario="web"):
    texto = str(texto or "").strip()
    if not texto:
        raise ValueError("Escreva o que aconteceu.")
    if len(texto) > 2000:
        raise ValueError("Texto muito longo: use até 2.000 caracteres.")
    est.garantir_estrutura(repo)
    with _ESCRITA:
        if not any(core.norm_pedido(p.get("ID_PEDIDO")) == pid for p in repo.ler(ABA_PEDIDOS, CAB_PEDIDOS)):
            raise LookupError("Pedido não encontrado na base.")
        agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        repo.append_linhas(est.ABA_OCORRENCIAS, est.CAB_OCORRENCIAS,
                           [{"DATA_HORA": agora, "USUARIO": usuario, "PEDIDO": pid, "OCORRENCIA": texto}])
    repo.auditar_async(ABA_AUDIT, CAB_AUDIT, [_auditar(repo, usuario, "OCORRENCIA", pid, "", "", "", texto)])
    return {"ocorrencia": {"quando": agora, "usuario": usuario, "texto": texto}}


def _ocorrencias(repo):
    idx = {}
    for r in repo.ler(est.ABA_OCORRENCIAS, est.CAB_OCORRENCIAS):
        idx.setdefault(core.norm_pedido(r.get("PEDIDO")), []).append(
            {"quando": str(r.get("DATA_HORA", "")), "usuario": str(r.get("USUARIO", "")), "texto": str(r.get("OCORRENCIA", ""))})
    return idx


def gerar_relatorio(repo, de, ate):
    d1, d2 = core.parse_data(de), core.parse_data(ate)
    if not d1 or not d2:
        raise ValueError("Informe a data inicial e a data final.")
    if d1 > d2:
        raise ValueError("A data inicial é maior que a final.")
    linhas = visao(repo)
    base = {core.norm_pedido(p.get("ID_PEDIDO")): p for p in repo.ler(ABA_PEDIDOS, CAB_PEDIDOS)}
    return relatorio.gerar(linhas, est.estado(repo)["trucks"], base, d1.isoformat(), d2.isoformat())


def gerar_pdf_viagens(repo, data, usuario="web"):
    d = core.parse_data(data)
    if not d:
        raise ValueError("Data inválida.")
    linhas = visao(repo)
    base = {core.norm_pedido(p.get("ID_PEDIDO")): p for p in repo.ler(ABA_PEDIDOS, CAB_PEDIDOS)}
    return pdf.gerar(linhas, est.estado(repo)["trucks"], base, d.isoformat(), usuario)


def visao(repo, de=None, ate=None):
    pedidos, clif, resumo, _ = carregar(repo)
    linhas = core.montar_visao(pedidos, clif, resumo, _ocorrencias(repo))
    if de or ate:
        linhas = [l for l in linhas if l["data"] and (not de or l["data"] >= de) and (not ate or l["data"] <= ate)]
    return linhas


# ------------------------------------------------------------------ cadastros (só ADM), sem apagar nada

def listar_usuarios(repo):
    """Usuários para a tela de cadastros (sem as senhas)."""
    existe = any(core.chave(r.get("PERFIL")) in PERFIS_ADM for r in repo.ler(ABA_USUARIOS, CAB_USUARIOS))
    return [{"usuario": str(r.get("USUARIO", "")).strip(), "obs": str(r.get("OBS", "") or ""),
             "perfil": "ADM" if core.chave(r.get("PERFIL")) in PERFIS_ADM else "OPERADOR",
             "ativo": core.chave(r.get("ATIVO")) not in _INATIVOS, "sem_adm": not existe}
            for r in repo.ler(ABA_USUARIOS, CAB_USUARIOS) if str(r.get("USUARIO", "")).strip()]


def cadastro(repo, op, usuario="web"):
    lista, acao = op.get("lista"), op.get("acao")
    valor = op.get("valor") or {}
    chave_atual = core.chave(op.get("chave"))
    if acao not in ("add", "edit", "rm", "ativar"):
        raise ValueError("Ação inválida.")
    if lista == "user":
        aba, cab, col, tipo = ABA_USUARIOS, CAB_USUARIOS, "USUARIO", None
    elif lista == "unit":
        aba, cab, col, tipo = est.ABA_UNIDADES, est.CAB_UNIDADES, "UNIDADE", None
    elif lista == "veh":
        aba, cab, col, tipo = est.ABA_EQUIPE, est.CAB_EQUIPE, "NOME", "VEICULO"
    elif lista in est.TIPO_EQUIPE:
        aba, cab, col, tipo = est.ABA_EQUIPE, est.CAB_EQUIPE, "NOME", est.TIPO_EQUIPE[lista]
    else:
        raise ValueError("Lista de cadastro inválida.")
    est.garantir_estrutura(repo)
    repo.garantir_colunas(ABA_USUARIOS, CAB_USUARIOS)
    nome = str(valor.get("nome", "")).strip()
    if lista == "veh":
        nome = nome.upper()
    cap = valor.get("cap")
    if lista == "veh" and acao in ("add", "edit"):
        try:
            cap = int(float(str(cap).replace(",", ".")))
        except (TypeError, ValueError):
            raise ValueError("Informe a capacidade do veículo em volumes (número).")
        if cap <= 0:
            raise ValueError("A capacidade precisa ser maior que zero.")
    with _ESCRITA:
        linhas = repo.ler(aba, cab, fresh=True)
        do_tipo = [r for r in linhas if tipo is None or core.chave(r.get("TIPO")) == tipo]
        achar = lambda k: next((r for r in do_tipo if core.chave(r.get(col)) == k), None)
        foto = lambda r: {k: v for k, v in (r or {}).items() if not k.startswith("_") and k != "SENHA"}
        edits, novos, trilha = [], [], []
        aud = lambda a, antes, depois, det="": trilha.append(_auditar(repo, usuario, a, "", lista, antes, depois, det))
        if acao == "add":
            if not nome:
                raise ValueError("Informe o nome.")
            r = achar(core.chave(nome))
            if r is not None and core.chave(r.get("ATIVO")) not in _INATIVOS:
                raise ValueError(f"“{nome}” já está cadastrado.")
            dados = {col: nome, "ATIVO": "SIM"}
            if tipo:
                dados["TIPO"] = tipo
            if lista == "veh":
                dados.update(DETALHE=str(valor.get("modelo", "")).strip(), CAPACIDADE=cap)
            if lista == "user":
                senha = str(valor.get("senha", "")).strip()
                if len(senha) < 4:
                    raise ValueError("A senha precisa ter pelo menos 4 caracteres.")
                dados.update(SENHA=senha, PERFIL="ADM" if valor.get("perfil") == "ADM" else "OPERADOR",
                             OBS=str(valor.get("obs", "")).strip())
            if r is not None:          # já existia desativado: reativa com os dados novos
                edits += [(r["_linha"], k, v) for k, v in dados.items()]
                aud("CADASTRO_REATIVAR", json.dumps(foto(r), ensure_ascii=False), nome)
            else:
                novos.append(dados)
                aud("CADASTRO_ADICIONAR", "", json.dumps(foto(dados), ensure_ascii=False))
        else:
            r = achar(chave_atual)
            if r is None:
                raise ValueError("Cadastro não encontrado (outra pessoa pode ter mudado). A tela foi atualizada.")
            if acao == "rm":
                if lista == "user" and core.chave(r.get("USUARIO")) == core.chave(usuario):
                    raise ValueError("Você não pode desativar o seu próprio usuário.")
                edits.append((r["_linha"], "ATIVO", "NAO"))
                aud("CADASTRO_DESATIVAR", json.dumps(foto(r), ensure_ascii=False), "", str(op.get("motivo", "")).strip())
            elif acao == "ativar":
                edits.append((r["_linha"], "ATIVO", "SIM"))
                aud("CADASTRO_REATIVAR", "", r.get(col))
            else:   # edit
                if nome and core.chave(nome) != chave_atual and achar(core.chave(nome)) is not None:
                    raise ValueError(f"Já existe outro cadastro “{nome}”.")
                novo = {}
                if nome:
                    novo[col] = nome
                if lista == "veh":
                    novo.update(DETALHE=str(valor.get("modelo", r.get("DETALHE", ""))).strip(), CAPACIDADE=cap)
                if lista == "user":
                    if valor.get("perfil") in ("ADM", "OPERADOR"):
                        if valor["perfil"] != "ADM" and core.chave(r.get("USUARIO")) == core.chave(usuario):
                            raise ValueError("Você não pode tirar o seu próprio perfil de administrador.")
                        novo["PERFIL"] = valor["perfil"]
                    if str(valor.get("senha", "")).strip():
                        if len(str(valor["senha"]).strip()) < 4:
                            raise ValueError("A senha precisa ter pelo menos 4 caracteres.")
                        novo["SENHA"] = str(valor["senha"]).strip()
                    if "obs" in valor:
                        novo["OBS"] = str(valor.get("obs", "")).strip()
                mud = {k: v for k, v in novo.items() if str(r.get(k, "")).strip() != str(v).strip()}
                edits += [(r["_linha"], k, v) for k, v in mud.items()]
                if mud:
                    antes = {k: r.get(k, "") for k in mud if k != "SENHA"}
                    depois = {k: v for k, v in mud.items() if k != "SENHA"}
                    aud("CADASTRO_EDITAR", json.dumps(antes, ensure_ascii=False), json.dumps(depois, ensure_ascii=False),
                        "senha trocada" if "SENHA" in mud else "")
        if edits:
            for k in {e[1] for e in edits}:
                if k not in repo.cabecalho(aba):
                    repo.garantir_colunas(aba, [k])
        repo.set_celulas(aba, edits)
        repo.append_linhas(aba, cab, novos)
        repo.append_linhas(ABA_AUDIT, CAB_AUDIT, trilha)
    return {"alterados": len(trilha)}


# ------------------------------------------------------------------ rotas Flask

bp = Blueprint("frotashow", __name__, url_prefix="/api/frotashow")
_repo = None
_repo_lock = threading.Lock()


def get_repo():
    global _repo
    with _repo_lock:
        if _repo is None:
            _repo = Repo()
        return _repo


def _erro(e, codigo=500):
    if _cota_excedida(e):
        return jsonify({"status": "error", "cota": True,
                        "message": "O Google Sheets está no limite de acessos por minuto. Nada foi perdido: "
                                   "tente de novo em alguns segundos."}), 503
    return jsonify({"status": "error", "message": str(e)}), codigo


# ---- login por usuário e senha cadastrados na aba USUARIOS da planilha (colunas: USUARIO | SENHA | ATIVO | OBS)
TOKEN_VALIDADE = 12 * 3600
_falhas = {}   # ip -> instantes das últimas tentativas erradas
_INATIVOS = {"NAO", "N", "0", "FALSE", "INATIVO", "BLOQUEADO", "DESATIVADO"}
_SEGREDO_TEMP = hashlib.sha256(os.urandom(32)).hexdigest()   # só se não houver chave do Google nem FROTASHOW_SECRET


def _segredo():
    """Chave que assina os tokens: FROTASHOW_SECRET (opcional) ou derivada da chave do Google que o servidor já tem."""
    s = os.environ.get("FROTASHOW_SECRET")
    if s:
        return s
    bruto = os.environ.get("GOOGLE_CREDENTIALS_JSON")
    if not bruto:
        try:
            with open(CHAVE_JSON, encoding="utf-8") as fh:
                bruto = fh.read()
        except OSError:
            bruto = None
    return hashlib.sha256(("frotashow|" + bruto).encode()).hexdigest() if bruto else _SEGREDO_TEMP


def _serializer():
    return URLSafeTimedSerializer(_segredo(), salt="frotashow-login")


def _marca(senha):
    """Impressão curta da senha: trocar a senha na planilha derruba as sessões antigas daquele usuário."""
    return hashlib.sha256(("v1|" + senha).encode()).hexdigest()[:10]


def _buscar_usuario(usuario):
    """Linha da aba USUARIOS com esse nome (sem diferenciar maiúsculas/acentos), ou None."""
    alvo = core.chave(usuario)
    if not alvo:
        return None
    for r in get_repo().ler(ABA_USUARIOS, CAB_USUARIOS):
        if core.chave(r.get("USUARIO")) == alvo:
            senha = str(r.get("SENHA", "")).strip()
            if not senha:
                return None
            return {"usuario": str(r.get("USUARIO")).strip(), "senha": senha,
                    "ativo": core.chave(r.get("ATIVO")) not in _INATIVOS,
                    "adm": core.chave(r.get("PERFIL")) in PERFIS_ADM or not _existe_adm()}
    return None


def _existe_adm():
    """Enquanto ninguém tiver PERFIL = ADM na aba USUARIOS, todos os usuários ativos são administradores
    (assim ninguém fica trancado para fora). Basta marcar um ADM para valer a separação de perfis."""
    return any(core.chave(r.get("PERFIL")) in PERFIS_ADM and core.chave(r.get("ATIVO")) not in _INATIVOS
               for r in get_repo().ler(ABA_USUARIOS, CAB_USUARIOS))


def usuario_autenticado():
    """Nome do usuário do token enviado em 'Authorization: Bearer ...' (ou None).
    Confere na planilha se o usuário continua ativo e com a mesma senha."""
    cab = request.headers.get("Authorization", "")
    if not cab.startswith("Bearer "):
        return None
    try:
        dados = _serializer().loads(cab[7:], max_age=TOKEN_VALIDADE)
    except (BadSignature, SignatureExpired):
        return None
    nome = dados.get("u")
    if not nome:
        return None
    try:
        u = _buscar_usuario(nome)
    except Exception:
        return nome   # planilha fora do ar neste instante: mantém quem já tinha sessão válida
    if not u or not u["ativo"] or _marca(u["senha"]) != dados.get("h"):
        return None
    return u["usuario"]


def autenticado():
    return usuario_autenticado() is not None


def eh_adm():
    nome = usuario_autenticado()
    if not nome:
        return False
    try:
        u = _buscar_usuario(nome)
    except Exception:
        return False
    return bool(u and u["adm"])


def _usuario():
    return (usuario_autenticado() or "web")[:60]


@bp.before_request
def _exigir_login():
    if request.endpoint == "frotashow.rota_login" or request.method == "OPTIONS":
        return None
    if not autenticado():
        return _erro("Faça login para continuar.", 401)
    return None


@bp.post("/login")
def rota_login():
    ip = request.headers.get("X-Forwarded-For", request.remote_addr or "?").split(",")[0].strip()
    agora = time.time()
    recentes = [t for t in _falhas.get(ip, []) if agora - t < 300]
    if len(recentes) >= 5:
        return _erro("Muitas tentativas. Aguarde alguns minutos e tente de novo.", 429)
    corpo = request.get_json(silent=True) or {}
    try:
        u = _buscar_usuario(corpo.get("usuario", ""))
        if u is None and not any(str(r.get("USUARIO", "")).strip() for r in get_repo().ler(ABA_USUARIOS, CAB_USUARIOS)):
            return _erro("Ainda não há usuários cadastrados. Abra a aba USUARIOS da planilha e cadastre o primeiro.", 503)
    except Exception as e:
        return _erro(e if _cota_excedida(e) else f"Não consegui consultar a aba USUARIOS da planilha: {e}", 503)
    digitada = str(corpo.get("senha", "")).strip().encode()
    esperada = (u["senha"] if u else "").encode()
    if u is None or not u["ativo"] or not hmac.compare_digest(digitada, esperada):
        _falhas[ip] = recentes + [agora]
        return _erro("Usuário ou senha incorretos.", 401)
    _falhas.pop(ip, None)
    return jsonify({"status": "success", "usuario": u["usuario"], "adm": u["adm"],
                    "token": _serializer().dumps({"u": u["usuario"], "h": _marca(u["senha"])})})


@bp.get("/pedidos")
def rota_pedidos():
    try:
        return jsonify({"status": "success", "pedidos": visao(get_repo(), request.args.get("de"), request.args.get("ate"))})
    except Exception as e:
        return _erro(e)


@bp.post("/importar")
def rota_importar():
    try:
        texto = (request.get_json(silent=True) or {}).get("texto", "")
        if not str(texto).strip():
            return _erro("Nada para importar: cole as linhas da planilha.", 400)
        return jsonify({"status": "success", **importar(get_repo(), texto, _usuario())})
    except Exception as e:
        return _erro(e)


@bp.get("/inconsistencias")
def rota_inconsistencias():
    try:
        return jsonify({"status": "success", **listar_inconsistencias(get_repo(), fresh=request.args.get("fresh") == "1")})
    except Exception as e:
        return _erro(e)


@bp.post("/inconsistencias/aceitar")
def rota_aceitar():
    try:
        corpo = request.get_json(silent=True) or {}
        if not corpo.get("ids") and not corpo.get("tipo"):
            return _erro("Informe 'ids' ou 'tipo'.", 400)
        return jsonify({"status": "success", **aceitar(get_repo(), corpo.get("ids"), corpo.get("tipo"), _usuario())})
    except BaseCLIFVazia as e:
        return _erro(e, 409)
    except Exception as e:
        return _erro(e)


@bp.post("/inconsistencias/rejeitar")
def rota_rejeitar():
    try:
        corpo = request.get_json(silent=True) or {}
        if not corpo.get("ids") and not corpo.get("tipo"):
            return _erro("Informe 'ids' ou 'tipo'.", 400)
        return jsonify({"status": "success", **rejeitar(get_repo(), corpo.get("ids"), corpo.get("tipo"),
                                                         corpo.get("motivo"), _usuario())})
    except Exception as e:
        return _erro(e)


def historico_pedido(repo, pid):
    """Tudo o que aconteceu com o pedido e com as viagens em que ele esteve (ordem cronológica)."""
    est.garantir_estrutura(repo)
    repo.precarregar([ABA_AUDIT, est.ABA_EXCLUIDOS, ABA_PEDIDOS])
    aud = [{k: v for k, v in r.items() if not k.startswith("_")} for r in repo.ler(ABA_AUDIT, CAB_AUDIT)]
    alvo = str(pid)
    meus = [r for r in aud if str(core.norm_pedido(r.get("PEDIDO"))) == alvo]
    viagens = {str(r.get("DEPOIS", "")).strip() for r in meus if r.get("ACAO") == "ATRIBUIR_PEDIDO"}
    viagens |= {str(r.get("ANTES", "")).strip() for r in meus if r.get("ACAO") == "ATRIBUIR_PEDIDO"}
    for p in repo.ler(ABA_PEDIDOS, CAB_PEDIDOS):
        if core.norm_pedido(p.get("ID_PEDIDO")) == pid:
            viagens.add(str(p.get("ID_VIAGEM", "") or "").strip())
    viagens.discard("")

    def da_viagem(r):
        if str(r.get("PEDIDO", "")).strip():
            return None
        det = str(r.get("DETALHE", "") or "")
        for v in viagens:
            if det == v or det.startswith(v + " ") or (r.get("ACAO") == "VIAGEM_CRIAR" and str(r.get("DEPOIS")) == v) \
                    or (r.get("ACAO") == "VIAGEM_EXCLUIR" and str(r.get("ANTES")) == v):
                return v
        return None
    itens = []
    for i, r in enumerate(aud):
        v = da_viagem(r)
        if str(core.norm_pedido(r.get("PEDIDO"))) == alvo or v:
            itens.append(dict(r, VIAGEM=v or "", _ordem=i))
    for r in repo.ler(est.ABA_EXCLUIDOS, est.CAB_EXCLUIDOS):
        if str(r.get("ID", "")).strip() == alvo or str(r.get("ID", "")).strip() in viagens:
            itens.append({"DATA_HORA": r.get("DATA_HORA"), "USUARIO": r.get("USUARIO"),
                          "ACAO": "EXCLUSAO_ARQUIVADA", "CAMPO": r.get("TIPO"), "ANTES": r.get("ID"), "DEPOIS": "",
                          "DETALHE": "motivo: " + str(r.get("MOTIVO", "")), "VIAGEM": "", "_ordem": 10 ** 9})
    def quando(r):
        try:
            return datetime.strptime(str(r.get("DATA_HORA", "")), "%d/%m/%Y %H:%M:%S")
        except ValueError:
            return datetime.min
    itens.sort(key=lambda r: (quando(r), r["_ordem"]))
    for r in itens:
        r.pop("_ordem", None)
    return {"pedido": pid, "viagens": sorted(viagens), "itens": itens,
            "pendentes": repo.pendencias_auditoria() if hasattr(repo, "pendencias_auditoria") else 0}


@bp.get("/pedidos/<int:pid>/historico")
def rota_historico_pedido(pid):
    try:
        return jsonify({"status": "success", **historico_pedido(get_repo(), pid)})
    except Exception as e:
        return _erro(e)


@bp.post("/recalcular")
def rota_recalcular():
    try:
        return jsonify({"status": "success", **atualizar_derivados(get_repo())})
    except BaseCLIFVazia as e:
        return _erro(e, 409)
    except Exception as e:
        return _erro(e)


@bp.post("/pedidos/<int:pid>/reagendar")
def rota_reagendar(pid):
    try:
        c = request.get_json(silent=True) or {}
        return jsonify({"status": "success", **reagendar(get_repo(), pid, c.get("data"), c.get("motivo"), _usuario())})
    except ValueError as e:
        return _erro(e, 400)
    except LookupError as e:
        return _erro(e, 404)
    except PermissionError as e:
        return _erro(e, 409)
    except Exception as e:
        return _erro(e)


@bp.post("/pedidos/<int:pid>/excluir")
def rota_excluir(pid):
    try:
        c = request.get_json(silent=True) or {}
        return jsonify({"status": "success", **excluir(get_repo(), pid, _usuario(), c.get("motivo"))})
    except ValueError as e:
        return _erro(e, 400)
    except LookupError as e:
        return _erro(e, 404)
    except PermissionError as e:
        return _erro(e, 409)
    except Exception as e:
        return _erro(e)


@bp.post("/pedidos/<int:pid>/ocorrencia")
def rota_ocorrencia(pid):
    try:
        c = request.get_json(silent=True) or {}
        return jsonify({"status": "success", **ocorrencia(get_repo(), pid, c.get("texto"), _usuario())})
    except ValueError as e:
        return _erro(e, 400)
    except LookupError as e:
        return _erro(e, 404)
    except Exception as e:
        return _erro(e)


@bp.get("/relatorio")
def rota_relatorio():
    try:
        de, ate = request.args.get("de"), request.args.get("ate")
        return send_file(gerar_relatorio(get_repo(), de, ate), as_attachment=True, download_name=f"frotashow_{de}_a_{ate}.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    except ValueError as e:
        return _erro(e, 400)
    except Exception as e:
        return _erro(e)


@bp.get("/viagens/pdf")
def rota_viagens_pdf():
    try:
        data = request.args.get("data")
        return send_file(gerar_pdf_viagens(get_repo(), data, _usuario()), as_attachment=True,
                         download_name=f"viagens_{data}.pdf", mimetype="application/pdf")
    except ValueError as e:
        return _erro(e, 400)
    except LookupError as e:
        return _erro(e, 404)
    except Exception as e:
        return _erro(e)


@bp.get("/estado")
def rota_estado():
    try:
        return jsonify({"status": "success", **est.estado(get_repo(), fresh=request.args.get("fresh") == "1")})
    except Exception as e:
        return _erro(e)


@bp.get("/painel")
def rota_painel():
    """Tudo o que a tela precisa (pedidos + estado + inconsistências) numa só chamada: menos leituras no Google."""
    try:
        repo = get_repo()
        fresh = request.args.get("fresh") == "1"
        est.garantir_estrutura(repo)
        repo.precarregar([ABA_PEDIDOS, ABA_CLIF, ABA_RESUMO, ABA_DEPARA, est.ABA_IGNORADAS, est.ABA_OCORRENCIAS, est.ABA_VIAGENS, est.ABA_PARADAS,
                          est.ABA_EQUIPE, est.ABA_UNIDADES], fresh=fresh)
        adm = eh_adm()
        return jsonify({"status": "success", "adm": adm,
                        "usuarios": listar_usuarios(repo) if adm else [],
                        "pedidos": visao(repo, request.args.get("de"), request.args.get("ate")),
                        "estado": est.estado(repo),
                        "inconsistencias": listar_inconsistencias(repo)})
    except Exception as e:
        return _erro(e)


@bp.post("/cadastros")
def rota_cadastros():
    """{lista: mot|aux|conf|docs|veh|unit|user, acao: add|edit|rm|ativar, chave: <nome/placa atual>, valor: {...}}"""
    if not eh_adm():
        return _erro("Só um administrador pode alterar os cadastros.", 403)
    try:
        return jsonify({"status": "success", **cadastro(get_repo(), request.get_json(silent=True) or {}, _usuario())})
    except ValueError as e:
        return _erro(e, 400)
    except Exception as e:
        return _erro(e)


@bp.get("/historico")
def rota_historico():
    """Últimas ações (AUDITORIA) e tudo o que foi excluído (EXCLUIDOS). Só administradores."""
    if not eh_adm():
        return _erro("Só um administrador pode ver o histórico.", 403)
    try:
        repo = get_repo()
        est.garantir_estrutura(repo)
        repo.precarregar([ABA_AUDIT, est.ABA_EXCLUIDOS])
        limpa = lambda l: [{k: v for k, v in r.items() if not k.startswith("_")} for r in l]
        n = min(int(request.args.get("n", 300)), 2000)
        return jsonify({"status": "success",
                        "auditoria": limpa(repo.ler(ABA_AUDIT, CAB_AUDIT)[-n:][::-1]),
                        "excluidos": limpa(repo.ler(est.ABA_EXCLUIDOS, est.CAB_EXCLUIDOS)[-n:][::-1])})
    except Exception as e:
        return _erro(e)


@bp.post("/estado/aplicar")
def rota_estado_aplicar():
    try:
        corpo = request.get_json(silent=True) or {}
        return jsonify({"status": "success", **est.aplicar(get_repo(), corpo.get("mudancas"), _usuario(), adm=eh_adm())})
    except Exception as e:
        return _erro(e)


@bp.get("/saude")
def rota_saude():
    try:
        repo = get_repo()
        ss = repo._planilha()
        abas = [w.title for w in ss.worksheets()]
        sync = {r[0]: r[1] for r in (repo._aba(ABA_SYNC).get_all_values() or []) if len(r) > 1 and r[0]} if ABA_SYNC in abas else {}
        return jsonify({"status": "success", "abas": abas, "sync": sync})
    except Exception as e:
        return _erro(e)


def pos_sync_async():
    """Chamado quando o robô termina: limpa o cache e reatualiza as colunas calculadas (em segundo plano)."""
    def _trabalho():
        try:
            repo = get_repo()
            repo.invalidar()
            print("[FrotaShow] pós-sync:", atualizar_derivados(repo))
        except Exception as e:
            print("[FrotaShow] pós-sync falhou:", e)
    threading.Thread(target=_trabalho, daemon=True).start()
