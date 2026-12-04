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
  GET  /saude                      conferência de abas e da última sincronização
  POST /login                      {"usuario": "...", "senha": "..."} -> token (todas as outras rotas exigem)

Acesso: defina FROTASHOW_SENHA no Render (e, se quiser, FROTASHOW_SECRET). Sem senha configurada, tudo fica bloqueado.
"""
import hashlib
import hmac
import json
import os
import threading
import time
from datetime import datetime

import gspread
from flask import Blueprint, jsonify, request
from gspread.utils import rowcol_to_a1
from itsdangerous import BadSignature, SignatureExpired, URLSafeTimedSerializer
from oauth2client.service_account import ServiceAccountCredentials

import frotashow_core as core

PLANILHA_URL = os.environ.get(
    "FROTASHOW_PLANILHA_URL",
    "https://docs.google.com/spreadsheets/d/1OEUS-HDs2Ru5FK72vaRXJg55RIaptSWgLyIauaQtI6o/edit",
)
CHAVE_JSON = os.environ.get("FROTASHOW_CHAVE_JSON", "chave_google.json")

ABA_PEDIDOS, ABA_CLIF, ABA_RESUMO = "PEDIDOS", "RELA_CLIF_GERAL", "RESUMO_SEPARACAO"
ABA_DEPARA, ABA_AUDIT, ABA_SYNC = "DEPARA_DESTINO", "AUDITORIA", "SYNC_CLIF"
CAB_PEDIDOS = ["ID_PEDIDO", "PEDIDO_SECUNDARIO", "DATA_EXPEDICAO", "DESTINO", "CATEGORIA", "MACRO_PROJETO",
               "STATUS_CLIF", "PCT_SEPARACAO", "VOLUME", "VALOR", "CONFERENTE", "ID_VIAGEM", "OBS"]
CAB_DEPARA = ["CLIF_DESTINATARIO", "SIGLA"]
CAB_AUDIT = ["DATA_HORA", "USUARIO", "ACAO", "PEDIDO", "CAMPO", "ANTES", "DEPOIS", "DETALHE"]
COLUNAS_EXTRAS_PEDIDOS = ["CRITICO", "MOTIVO_CRITICO"]

TTL_CACHE = {ABA_PEDIDOS: 8}      # segundos; as demais abas só mudam quando o robô sincroniza
TTL_PADRAO = 45
_ESCRITA = threading.RLock()       # uma escrita por vez (importar / aceitar / recalcular)


class BaseCLIFVazia(Exception):
    pass


# ------------------------------------------------------------------ acesso ao Google Sheets

class Repo:
    def __init__(self):
        self._ss = None
        self._cache = {}
        self._lock = threading.RLock()

    def _planilha(self):
        if self._ss is None:
            scope = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]
            env = os.environ.get("GOOGLE_CREDENTIALS_JSON")
            if env:
                creds = ServiceAccountCredentials.from_json_keyfile_dict(json.loads(env), scope)
            else:
                creds = ServiceAccountCredentials.from_json_keyfile_name(CHAVE_JSON, scope)
            self._ss = gspread.authorize(creds).open_by_url(PLANILHA_URL)
        return self._ss

    def _aba(self, nome, cab_padrao=None):
        ss = self._planilha()
        try:
            return ss.worksheet(nome)
        except gspread.exceptions.WorksheetNotFound:
            if cab_padrao is None:
                raise
            ws = ss.add_worksheet(title=nome, rows=200, cols=max(len(cab_padrao), 4))
            ws.update(range_name="A1", values=[cab_padrao])
            return ws

    def invalidar(self):
        with self._lock:
            self._cache.clear()

    def ler(self, nome, cab_padrao=None, fresh=False):
        """Linhas da aba como dicts (cabeçalhos sem espaços nas pontas) + '_linha' (nº da linha no Sheets)."""
        with self._lock:
            ts, linhas = self._cache.get(nome, (0, None))
            if fresh or linhas is None or time.time() - ts > TTL_CACHE.get(nome, TTL_PADRAO):
                ws = self._aba(nome, cab_padrao)
                valores = ws.get_all_values(value_render_option="UNFORMATTED_VALUE")
                linhas = []
                if valores:
                    cab = [str(c).strip() for c in valores[0]]
                    for i, row in enumerate(valores[1:], start=2):
                        if not any(str(c).strip() for c in row):
                            continue
                        d = {h: (row[j] if j < len(row) else "") for j, h in enumerate(cab) if h}
                        d["_linha"] = i
                        linhas.append(d)
                self._cache[nome] = (time.time(), linhas)
            return [dict(r) for r in linhas]

    def cabecalho(self, nome):
        return [str(c).strip() for c in self._aba(nome).row_values(1)]

    def garantir_colunas(self, nome, colunas):
        ws = self._aba(nome)
        cab = [str(c).strip() for c in ws.row_values(1)]
        faltam = [c for c in colunas if c not in cab]
        if faltam:
            if ws.col_count < len(cab) + len(faltam):
                ws.add_cols(len(cab) + len(faltam) - ws.col_count)
            ws.update(range_name=rowcol_to_a1(1, len(cab) + 1), values=[faltam])
            self.invalidar()

    def append_linhas(self, nome, cab_padrao, linhas):
        if not linhas:
            return
        ws = self._aba(nome, cab_padrao)
        cab = [str(c).strip() for c in ws.row_values(1)] or cab_padrao
        ws.append_rows([[r.get(h, "") for h in cab] for r in linhas])
        self.invalidar()

    def set_celulas(self, nome, atualizacoes):
        """atualizacoes: [(linha, nome_da_coluna, valor)]"""
        if not atualizacoes:
            return
        ws = self._aba(nome)
        cab = [str(c).strip() for c in ws.row_values(1)]
        dados = [{"range": rowcol_to_a1(linha, cab.index(col) + 1), "values": [[valor]]}
                 for linha, col, valor in atualizacoes]
        ws.batch_update(dados)
        self.invalidar()

    def excluir_linha(self, nome, linha):
        self._aba(nome).delete_rows(linha)
        self.invalidar()

    def escrever_colunas(self, nome, linhas, colunas):
        """Grava colunas inteiras (a partir da linha 2). linhas = nº das linhas de cada valor, na ordem."""
        if not linhas:
            return
        ws = self._aba(nome)
        cab = [str(c).strip() for c in ws.row_values(1)]
        ultima = max(linhas)
        dados = []
        for col, valores in colunas.items():
            por_linha = dict(zip(linhas, valores))
            coluna = [[por_linha.get(i, "")] for i in range(2, ultima + 1)]
            j = cab.index(col) + 1
            dados.append({"range": f"{rowcol_to_a1(2, j)}:{rowcol_to_a1(ultima, j)}", "values": coluna})
        ws.batch_update(dados)
        self.invalidar()


# ------------------------------------------------------------------ serviço

def carregar(repo, fresh=False):
    pedidos = repo.ler(ABA_PEDIDOS, CAB_PEDIDOS, fresh=fresh)
    clif = core.indexar_clif(repo.ler(ABA_CLIF, fresh=fresh))
    resumo = core.indexar_resumo(repo.ler(ABA_RESUMO, fresh=fresh))
    depara = core.indexar_depara_destino(repo.ler(ABA_DEPARA, CAB_DEPARA, fresh=fresh))
    return pedidos, clif, resumo, depara


def listar_inconsistencias(repo, fresh=False):
    pedidos, clif, resumo, depara = carregar(repo, fresh)
    if not clif:
        return {"inconsistencias": [], "resumo": core.resumo_inconsistencias([]),
                "aviso": "A base do CLIF está vazia (sincronização em andamento?). Nada foi confrontado."}
    incs = core.confrontar(pedidos, clif, depara)
    return {"inconsistencias": incs, "resumo": core.resumo_inconsistencias(incs)}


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
        incs = core.confrontar(pedidos, clif, depara)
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


def reagendar(repo, pid, data_iso, motivo, usuario="web"):
    d = core.parse_data(data_iso)
    if d is None:
        raise ValueError("Data inválida.")
    if not str(motivo or "").strip():
        raise ValueError("Informe o motivo da mudança de data.")
    with _ESCRITA:
        alvo = [p for p in repo.ler(ABA_PEDIDOS, CAB_PEDIDOS, fresh=True) if core.norm_pedido(p.get("ID_PEDIDO")) == pid]
        if not alvo:
            raise LookupError("Pedido não encontrado na base.")
        p = alvo[0]
        antes = core.fmt_data(core.parse_data(p.get("DATA_EXPEDICAO")))
        repo.set_celulas(ABA_PEDIDOS, [(p["_linha"], "DATA_EXPEDICAO", core.fmt_data(d))])
        repo.append_linhas(ABA_AUDIT, CAB_AUDIT, [_auditar(repo, usuario, "REAGENDAR", pid, "DATA_EXPEDICAO",
                                                           antes, core.fmt_data(d), str(motivo).strip())])
    return {"pedido": pid, "data": core.fmt_data(d)}


def excluir(repo, pid, usuario="web"):
    with _ESCRITA:
        alvo = [p for p in repo.ler(ABA_PEDIDOS, CAB_PEDIDOS, fresh=True) if core.norm_pedido(p.get("ID_PEDIDO")) == pid]
        if not alvo:
            raise LookupError("Pedido não encontrado na base.")
        repo.excluir_linha(ABA_PEDIDOS, alvo[0]["_linha"])
        repo.append_linhas(ABA_AUDIT, CAB_AUDIT, [_auditar(repo, usuario, "EXCLUIR", pid, "", "", "", "pedido removido da base")])
    return {"pedido": pid}


def visao(repo, de=None, ate=None):
    pedidos, clif, resumo, _ = carregar(repo)
    linhas = core.montar_visao(pedidos, clif, resumo)
    if de or ate:
        linhas = [l for l in linhas if l["data"] and (not de or l["data"] >= de) and (not ate or l["data"] <= ate)]
    return linhas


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


# ---- login simples por senha compartilhada + token assinado (12 h)
TOKEN_VALIDADE = 12 * 3600
_falhas = {}   # ip -> instantes das últimas tentativas erradas


def _senha():
    return os.environ.get("FROTASHOW_SENHA", "")


def _serializer():
    segredo = os.environ.get("FROTASHOW_SECRET") or hashlib.sha256(("frotashow|" + _senha()).encode()).hexdigest()
    return URLSafeTimedSerializer(segredo, salt="frotashow-login")


def usuario_autenticado():
    """Nome do usuário do token enviado em 'Authorization: Bearer ...' (ou None)."""
    cab = request.headers.get("Authorization", "")
    if not _senha() or not cab.startswith("Bearer "):
        return None
    try:
        return _serializer().loads(cab[7:], max_age=TOKEN_VALIDADE).get("u") or "usuário"
    except (BadSignature, SignatureExpired):
        return None


def autenticado():
    return usuario_autenticado() is not None


def _usuario():
    return (usuario_autenticado() or "web")[:60]


@bp.before_request
def _exigir_login():
    if request.endpoint == "frotashow.rota_login" or request.method == "OPTIONS":
        return None
    if not _senha():
        return _erro("O servidor ainda não tem senha configurada (variável FROTASHOW_SENHA no Render).", 503)
    if not autenticado():
        return _erro("Faça login para continuar.", 401)
    return None


@bp.post("/login")
def rota_login():
    if not _senha():
        return _erro("O servidor ainda não tem senha configurada (variável FROTASHOW_SENHA no Render).", 503)
    ip = request.headers.get("X-Forwarded-For", request.remote_addr or "?").split(",")[0].strip()
    agora = time.time()
    recentes = [t for t in _falhas.get(ip, []) if agora - t < 300]
    if len(recentes) >= 5:
        return _erro("Muitas tentativas. Aguarde alguns minutos e tente de novo.", 429)
    corpo = request.get_json(silent=True) or {}
    if not hmac.compare_digest(str(corpo.get("senha", "")).encode(), _senha().encode()):
        _falhas[ip] = recentes + [agora]
        return _erro("Senha incorreta.", 401)
    _falhas.pop(ip, None)
    usuario = (str(corpo.get("usuario", "")).strip() or "usuário")[:60]
    return jsonify({"status": "success", "token": _serializer().dumps({"u": usuario}), "usuario": usuario})


def _erro(e, codigo=500):
    return jsonify({"status": "error", "message": str(e)}), codigo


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
    except Exception as e:
        return _erro(e)


@bp.post("/pedidos/<int:pid>/excluir")
def rota_excluir(pid):
    try:
        return jsonify({"status": "success", **excluir(get_repo(), pid, _usuario())})
    except LookupError as e:
        return _erro(e, 404)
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
