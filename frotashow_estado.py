"""
FrotaShow - estado compartilhado (viagens, paradas, conferência, equipe, frota e unidades) no Google Sheets.

O site manda só o que MUDOU (lista de 'mudanças'); cada mudança traz o valor que a pessoa viu ("de") e o novo
("para"). Se outra pessoa mexeu no mesmo campo antes, a mudança é recusada como conflito e a tela recarrega
com a versão do servidor. Abas: VIAGENS, ROTEIRO_PARADAS, FORTA_EQUIPE, UNIDADES_SESA e, em PEDIDOS, as colunas
ID_VIAGEM, CONFERENTE, CONFERIDO_EM e HISTORICO.
"""
import json
import threading
from datetime import datetime

import frotashow_core as core
from frotashow_core import ABA_PEDIDOS, CAB_PEDIDOS

ESCRITA = threading.RLock()          # uma escrita por vez (compartilhada com frotashow_api)

ABA_VIAGENS, ABA_PARADAS, ABA_EQUIPE, ABA_UNIDADES, ABA_AUDIT = "VIAGENS", "ROTEIRO_PARADAS", "FORTA_EQUIPE", "UNIDADES_SESA", "AUDITORIA"
ABA_EXCLUIDOS = "EXCLUIDOS"          # lixeira: tudo o que sai da base fica guardado aqui, com quem/quando/por quê
CAB_VIAGENS = ["ID_VIAGEM", "DATA", "PLACA", "MODELO", "MOTORISTA", "AUXILIAR_1", "AUXILIAR_2", "DESPACHADA",
               "DESPACHADA_EM", "RESP_DOCUMENTACAO", "RESP_VALIDACAO", "LOG", "ATUALIZADO_EM", "ATUALIZADO_POR",
               "AUXILIAR_3", "ISCA", "ISCAS", "ORDEM_PARADAS"]
CAB_PARADAS = ["ID_VIAGEM", "PARADA", "ENTRADA", "SAIDA"]
CAB_EQUIPE = ["TIPO", "NOME", "DETALHE", "ATIVO", "CAPACIDADE"]
CAB_EXCLUIDOS = ["DATA_HORA", "USUARIO", "TIPO", "ID", "MOTIVO", "DADOS"]
ABA_IGNORADAS = "INCONSISTENCIAS_REJEITADAS"   # decisões de manter o que está na base (não volta a acusar)
CAB_IGNORADAS = ["DATA_HORA", "USUARIO", "PEDIDO", "TIPO", "VALOR_BASE", "VALOR_CLIF", "MOTIVO", "ATIVO"]
ABA_OCORRENCIAS, CAB_OCORRENCIAS = "OCORRENCIAS", ["DATA_HORA", "USUARIO", "PEDIDO", "OCORRENCIA"]
CAB_UNIDADES = ["UNIDADE", "ATIVO"]
CAB_AUDIT = ["DATA_HORA", "USUARIO", "ACAO", "PEDIDO", "CAMPO", "ANTES", "DEPOIS", "DETALHE"]
COLUNAS_EXTRAS_PEDIDOS = ["CRITICO", "MOTIVO_CRITICO", "CONFERIDO_EM", "HISTORICO", "DATA_CRIACAO"]

TIPO_EQUIPE = {"mot": "MOTORISTA", "aux": "AUXILIAR", "conf": "CONFERENTE", "docs": "DOCUMENTACAO"}
CAMPO_VIAGEM = {"date": "DATA", "plate": "PLACA", "model": "MODELO", "driver": "MOTORISTA", "aux": "AUXILIAR_1",
                "aux2": "AUXILIAR_2", "disp": "DESPACHADA", "dispAt": "DESPACHADA_EM", "docResp": "RESP_DOCUMENTACAO",
                "valResp": "RESP_VALIDACAO", "log": "LOG", "aux3": "AUXILIAR_3", "isca": "ISCA", "iscas": "ISCAS",
                "ordem": "ORDEM_PARADAS"}
EDITAVEL_DESPACHADA = {"log"}        # depois de despachada, só o registro (log) muda sem liberar a edição
ORDEM_ANTES_DA_SAIDA = {"ordem"}     # a ordem dos destinos muda depois de despachada, até a saída do CD ser registrada
CAMPO_PEDIDO = {"truck": "ID_VIAGEM", "conf": "CONFERENTE", "confAt": "CONFERIDO_EM", "hist": "HISTORICO"}
INATIVOS = {"NAO", "N", "0", "FALSE", "INATIVO"}

_estrutura_ok = False


# ------------------------------------------------------------------ conversões

def _s(v):
    return "" if v is None else str(v).strip()


def nv(v):
    """Forma normalizada para comparar valores do site com valores do Sheets."""
    if v in (None, "", False, [], {}):
        return ""
    if isinstance(v, (list, dict)):
        return json.dumps(v, sort_keys=True, ensure_ascii=False)
    return str(v).strip()


def _lista(txt):
    try:
        v = json.loads(txt) if _s(txt) else []
        return v if isinstance(v, list) else []
    except ValueError:
        return []


def viagem_do_sheet(r, paradas=None):
    """Linha de VIAGENS -> objeto do site."""
    d = core.parse_data(r.get("DATA"))
    return {"id": _s(r.get("ID_VIAGEM")), "date": d.isoformat() if d else "", "plate": _s(r.get("PLACA")),
            "model": _s(r.get("MODELO")), "driver": _s(r.get("MOTORISTA")), "aux": _s(r.get("AUXILIAR_1")),
            "aux2": _s(r.get("AUXILIAR_2")), "disp": _s(r.get("DESPACHADA")).upper() in ("SIM", "S", "TRUE", "1"),
            "dispAt": _s(r.get("DESPACHADA_EM")), "docResp": _s(r.get("RESP_DOCUMENTACAO")),
            "valResp": _s(r.get("RESP_VALIDACAO")), "log": _lista(r.get("LOG")), "aux3": _s(r.get("AUXILIAR_3")),
            "isca": _s(r.get("ISCA")).upper(), "iscas": _s(r.get("ISCAS")), "ordem": _s(r.get("ORDEM_PARADAS")), "stops": paradas or {}}


def campo_viagem(r, campo):
    return viagem_do_sheet(r)[campo]


def valor_para_sheet(campo, v):
    if campo == "date":
        return core.fmt_data(core.parse_data(v))
    if campo == "disp":
        return "SIM" if v else ""
    if campo == "log":
        return json.dumps(v or [], ensure_ascii=False)
    return _s(v)


def campo_pedido(r, campo):
    if campo == "hist":
        t = _s(r.get("HISTORICO"))
        return t.split("\n") if t else []
    return _s(r.get(CAMPO_PEDIDO[campo]))


# ------------------------------------------------------------------ estrutura e leitura

def garantir_estrutura(repo):
    """Cria as abas/colunas que faltarem (sem apagar nem renomear nada que já exista)."""
    global _estrutura_ok
    if _estrutura_ok:
        return
    for aba, cab in ((ABA_VIAGENS, CAB_VIAGENS), (ABA_PARADAS, CAB_PARADAS), (ABA_EQUIPE, CAB_EQUIPE),
                     (ABA_UNIDADES, CAB_UNIDADES), (ABA_AUDIT, CAB_AUDIT), (ABA_EXCLUIDOS, CAB_EXCLUIDOS), (ABA_IGNORADAS, CAB_IGNORADAS),
                     (ABA_OCORRENCIAS, CAB_OCORRENCIAS),
                     (ABA_PEDIDOS, CAB_PEDIDOS + COLUNAS_EXTRAS_PEDIDOS)):
        repo.garantir_colunas(aba, cab)
    _estrutura_ok = True


def estado(repo, fresh=False):
    garantir_estrutura(repo)
    if hasattr(repo, "precarregar"):        # 1 leitura no Google para as 4 abas
        lidas = repo.precarregar([ABA_VIAGENS, ABA_PARADAS, ABA_EQUIPE, ABA_UNIDADES], fresh=fresh)
    else:
        lidas = set()
    f = lambda n: fresh and n not in lidas              # a aba acabou de vir do Google: não lê de novo
    viag = repo.ler(ABA_VIAGENS, CAB_VIAGENS, fresh=f(ABA_VIAGENS))
    par = repo.ler(ABA_PARADAS, CAB_PARADAS, fresh=f(ABA_PARADAS))
    eq = repo.ler(ABA_EQUIPE, CAB_EQUIPE, fresh=f(ABA_EQUIPE))
    un = repo.ler(ABA_UNIDADES, CAB_UNIDADES, fresh=f(ABA_UNIDADES))
    paradas = {}
    for r in par:
        vid = _s(r.get("ID_VIAGEM"))
        if not vid:
            continue
        p = paradas.setdefault(vid, {}).setdefault(_s(r.get("PARADA")), {})
        if _s(r.get("ENTRADA")):
            p["in"] = _s(r["ENTRADA"])
        if _s(r.get("SAIDA")):
            p["out"] = _s(r["SAIDA"])
    trucks = [viagem_do_sheet(r, paradas.get(_s(r.get("ID_VIAGEM")), {})) for r in viag if _s(r.get("ID_VIAGEM"))]
    crew = {k: [] for k in TIPO_EQUIPE}
    fleet = []
    for r in eq:
        if core.chave(r.get("ATIVO")) in INATIVOS or not _s(r.get("NOME")):
            continue
        tipo = core.chave(r.get("TIPO"))
        if tipo == "VEICULO":
            fleet.append({"plate": _s(r["NOME"]).upper(), "model": _s(r.get("DETALHE")), "cap": _cap(r.get("CAPACIDADE"))})
        else:
            for k, v in TIPO_EQUIPE.items():
                if v == tipo:
                    crew[k].append(_s(r["NOME"]))
    units = [_s(r.get("UNIDADE")) for r in un if _s(r.get("UNIDADE")) and core.chave(r.get("ATIVO")) not in INATIVOS]
    return {"trucks": trucks, "crew": crew, "fleet": fleet, "units": units, "cadastros_vazio": not (eq or un)}


def _cap(v):
    try:
        n = int(float(str(v).replace(",", ".")))
        return n if n > 0 else None
    except (TypeError, ValueError):
        return None


def arquivar(repo, usuario, tipo, ident, motivo, dados):
    """Guarda na aba EXCLUIDOS uma cópia completa do que está saindo da base (nada some sem rastro)."""
    limpo = {k: v for k, v in (dados or {}).items() if not str(k).startswith("_")} if isinstance(dados, dict) else dados
    repo.append_linhas(ABA_EXCLUIDOS, CAB_EXCLUIDOS, [{
        "DATA_HORA": datetime.now().strftime("%d/%m/%Y %H:%M:%S"), "USUARIO": usuario, "TIPO": tipo, "ID": _s(ident),
        "MOTIVO": _s(motivo), "DADOS": json.dumps(limpo, ensure_ascii=False, default=str)}])


# ------------------------------------------------------------------ aplicar mudanças

def _auditar(usuario, acao, pedido="", campo="", antes="", depois="", detalhe=""):
    return {"DATA_HORA": datetime.now().strftime("%d/%m/%Y %H:%M:%S"), "USUARIO": usuario, "ACAO": acao,
            "PEDIDO": pedido, "CAMPO": campo, "ANTES": antes, "DEPOIS": depois, "DETALHE": detalhe}


class _Aba:
    """Cópia de trabalho de uma aba: edições em linhas existentes, linhas novas e linhas a excluir."""
    def __init__(self, repo, nome, cab, fresh=True):
        self.nome, self.cab = nome, cab
        self.rows = repo.ler(nome, cab, fresh=fresh)
        self.edits, self.novos, self.excluir = [], [], set()

    def set(self, row, coluna, valor):
        row[coluna] = valor
        if row.get("_novo"):
            return
        self.edits.append((row["_linha"], coluna, valor))

    def add(self, dados):
        row = dict(dados, _novo=True)
        self.novos.append(row)
        self.rows.append(row)
        return row

    def remove(self, row):
        if row.get("_novo"):
            self.novos = [n for n in self.novos if n is not row]
        else:
            self.excluir.add(row["_linha"])
        self.rows = [r for r in self.rows if r is not row]

    def gravar(self, repo):
        edits = [e for e in self.edits if e[0] not in self.excluir]
        repo.set_celulas(self.nome, edits)
        repo.append_linhas(self.nome, self.cab, [{k: v for k, v in n.items() if not k.startswith("_")} for n in self.novos])
        repo.excluir_linhas(self.nome, self.excluir)


def aplicar(repo, mudancas, usuario="web", adm=False):
    garantir_estrutura(repo)
    agora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    conflitos, remap, trilha, aplicadas, lixeira = [], {}, [], 0, []
    with ESCRITA:
        lidas = set()
        if hasattr(repo, "precarregar"):    # 1 leitura no Google para as 5 abas (antes eram 10+)
            lidas = repo.precarregar([ABA_VIAGENS, ABA_PARADAS, ABA_EQUIPE, ABA_UNIDADES, ABA_PEDIDOS], fresh=True)
        f = lambda n: n not in lidas        # o que não veio no lote é lido agora, direto do Google
        VG = _Aba(repo, ABA_VIAGENS, CAB_VIAGENS, fresh=f(ABA_VIAGENS))
        PR = _Aba(repo, ABA_PARADAS, CAB_PARADAS, fresh=f(ABA_PARADAS))
        EQ = _Aba(repo, ABA_EQUIPE, CAB_EQUIPE, fresh=f(ABA_EQUIPE))
        UN = _Aba(repo, ABA_UNIDADES, CAB_UNIDADES, fresh=f(ABA_UNIDADES))
        PD = _Aba(repo, ABA_PEDIDOS, CAB_PEDIDOS + COLUNAS_EXTRAS_PEDIDOS, fresh=f(ABA_PEDIDOS))
        viagem = lambda vid: next((r for r in VG.rows if _s(r.get("ID_VIAGEM")) == vid), None)
        pedido = lambda pid: next((r for r in PD.rows if _s(core.norm_pedido(r.get("ID_PEDIDO"))) == _s(pid)), None)
        rid = lambda x: remap.get(x, x)

        def conflito(op, motivo, **extra):
            conflitos.append(dict(extra, tipo=op.get("t"), id=op.get("id"), motivo=motivo))

        def carimbo(row):
            VG.set(row, "ATUALIZADO_EM", agora)
            VG.set(row, "ATUALIZADO_POR", usuario)

        for op in mudancas or []:
            t = op.get("t")
            # ------------------------------------------------ viagem nova
            if t == "truck_add":
                tr = op.get("truck") or {}
                vid = _s(tr.get("id"))
                if not vid:
                    continue
                existente = viagem(vid)
                if existente is not None and core.chave(existente.get("PLACA")) == core.chave(tr.get("plate")) \
                        and nv(valor_para_sheet("date", tr.get("date"))) == nv(core.fmt_data(core.parse_data(existente.get("DATA")))):
                    continue      # é a mesma viagem reenviada (ex.: depois de erro de rede): não cria outra
                if existente is not None:   # outra pessoa já criou esse número: pega o próximo livre do dia
                    pre = vid.rsplit("-", 1)[0] + "-"
                    usados = [int(_s(r["ID_VIAGEM"])[len(pre):]) for r in VG.rows
                              if _s(r.get("ID_VIAGEM")).startswith(pre) and _s(r["ID_VIAGEM"])[len(pre):].isdigit()]
                    novo = f"{pre}{max(usados + [0]) + 1:02d}"
                    remap[vid] = novo
                    vid = novo
                row = {"ID_VIAGEM": vid, "ATUALIZADO_EM": agora, "ATUALIZADO_POR": usuario}
                for campo, col in CAMPO_VIAGEM.items():
                    row[col] = valor_para_sheet(campo, tr.get(campo))
                VG.add(row)
                for parada, v in (tr.get("stops") or {}).items():
                    PR.add({"ID_VIAGEM": vid, "PARADA": parada, "ENTRADA": _s((v or {}).get("in")), "SAIDA": _s((v or {}).get("out"))})
                trilha.append(_auditar(usuario, "VIAGEM_CRIAR", "", "ID_VIAGEM", "", vid, f"placa {_s(tr.get('plate'))}"))
                aplicadas += 1
            # ------------------------------------------------ campos da viagem
            elif t == "truck_set":
                vid = rid(_s(op.get("id")))
                row = viagem(vid)
                if not row:
                    conflito(op, "A viagem não existe mais (outra pessoa a excluiu).")
                    continue
                campos_op = op.get("campos") or {}
                despachada = viagem_do_sheet(row)["disp"]
                liberando = "disp" in campos_op and not (campos_op["disp"] or {}).get("para")
                if liberando and despachada and not adm:
                    conflito(op, f"Só um administrador pode liberar a edição da viagem {vid}.")
                    continue
                for campo, mud in campos_op.items():
                    if campo not in CAMPO_VIAGEM:
                        continue
                    if despachada and not liberando and campo in ORDEM_ANTES_DA_SAIDA:
                        saiu = any(_s(p.get("ID_VIAGEM")) == vid and _s(p.get("PARADA")) == "__out" and _s(p.get("SAIDA"))
                                   for p in PR.rows)
                        if saiu:
                            conflito(op, f"A rota da viagem {vid} já começou (saída do CD registrada): a ordem dos destinos não pode mais mudar.", campo=campo)
                            continue
                    elif despachada and not liberando and campo not in EDITAVEL_DESPACHADA and campo != "disp":
                        conflito(op, f"A viagem {vid} já foi despachada: libere a edição antes de alterar ({campo}).", campo=campo)
                        continue
                    atual = campo_viagem(row, campo)
                    if nv(atual) == nv(mud.get("para")):
                        continue      # já está com o valor pedido (ex.: reenvio após erro de rede): nada a fazer
                    if nv(atual) != nv(mud.get("de")):
                        conflito(op, f"A viagem {vid} foi alterada por outra pessoa ({campo}).", campo=campo)
                        continue
                    VG.set(row, CAMPO_VIAGEM[campo], valor_para_sheet(campo, mud.get("para")))
                    carimbo(row)
                    acao = ("DESPACHAR" if mud.get("para") else "LIBERAR_EDICAO") if campo == "disp" else "ORDEM_ROTA" if campo == "ordem" else "VIAGEM_EDITAR"
                    trilha.append(_auditar(usuario, acao, "", campo, nv(mud.get("de")), nv(mud.get("para")), vid))
                    aplicadas += 1
            # ------------------------------------------------ paradas (torre de controle)
            elif t == "stop":
                vid = rid(_s(op.get("id")))
                vrow = viagem(vid)
                if not vrow:
                    conflito(op, "A viagem não existe mais.")
                    continue
                if not viagem_do_sheet(vrow)["disp"]:
                    conflito(op, f"A viagem {vid} ainda não foi despachada.")
                    continue
                parada, campo = _s(op.get("parada")), "ENTRADA" if op.get("campo") == "in" else "SAIDA"
                row = next((r for r in PR.rows if _s(r.get("ID_VIAGEM")) == vid and _s(r.get("PARADA")) == parada), None)
                if nv(row.get(campo) if row else "") == nv(op.get("para")):
                    continue          # já registrado com esse mesmo valor
                if nv(row.get(campo) if row else "") != nv(op.get("de")):
                    conflito(op, f"A parada {parada} já foi registrada por outra pessoa.")
                    continue
                if nv(op.get("de")) and not adm:     # horário já marcado: fica travado
                    conflito(op, f"O horário da parada {parada} já foi registrado. Só um administrador pode corrigir.")
                    continue
                if nv(op.get("de")) and not _s(op.get("motivo")):
                    conflito(op, f"Informe o motivo para corrigir o horário da parada {parada}.")
                    continue
                if row is None:
                    row = PR.add({"ID_VIAGEM": vid, "PARADA": parada, "ENTRADA": "", "SAIDA": ""})
                PR.set(row, campo, _s(op.get("para")))
                acao = ("CORRIGIR_" if nv(op.get("de")) else "PARADA_") + ("ENTRADA" if campo == "ENTRADA" else "SAIDA")
                trilha.append(_auditar(usuario, acao, "", parada, nv(op.get("de")), nv(op.get("para")),
                                       vid + (f" · motivo: {_s(op.get('motivo'))}" if nv(op.get("de")) else "")))
                aplicadas += 1
            # ------------------------------------------------ pedido x viagem / conferência
            elif t == "ovl":
                row = pedido(op.get("id"))
                if not row:
                    conflito(op, "O pedido não existe mais na base.")
                    continue
                atual_v = viagem(rid(_s(row.get("ID_VIAGEM"))))
                if atual_v is not None and viagem_do_sheet(atual_v)["disp"] and set(op.get("campos") or {}) - {"hist"}:
                    conflito(op, f"O pedido #{op.get('id')} está numa viagem já despachada: libere a edição antes de alterar.")
                    continue
                for campo, mud in (op.get("campos") or {}).items():
                    if campo not in CAMPO_PEDIDO:
                        continue
                    atual = campo_pedido(row, campo)
                    if nv(atual) == nv(mud.get("para")):
                        continue      # já está com o valor pedido (reenvio ou duas pessoas fizeram o mesmo)
                    if nv(atual) != nv(mud.get("de")):
                        conflito(op, f"O pedido #{op.get('id')} foi alterado por outra pessoa ({campo}).", campo=campo)
                        continue
                    para = mud.get("para")
                    if campo == "truck":
                        para = rid(_s(para))
                        if para and not viagem(para):
                            conflito(op, f"A viagem {para} não existe mais.", campo=campo)
                            continue
                        if para and viagem_do_sheet(viagem(para))["disp"]:
                            conflito(op, f"A viagem {para} já foi despachada.", campo=campo)
                            continue
                    PD.set(row, CAMPO_PEDIDO[campo], "\n".join(para or []) if campo == "hist" else _s(para))
                    acao = {"truck": "ATRIBUIR_PEDIDO", "conf": "CONFERIR_PEDIDO", "confAt": "CONFERIR_PEDIDO"}.get(campo, "HISTORICO_PEDIDO")
                    if campo != "hist":
                        trilha.append(_auditar(usuario, acao, op.get("id"), campo, nv(mud.get("de")), nv(para)))
                    aplicadas += 1
            # ------------------------------------------------ viagem excluída
            elif t == "truck_del":
                vid = rid(_s(op.get("id")))
                row = viagem(vid)
                if not row:
                    continue          # já foi excluída: nada a fazer
                if viagem_do_sheet(row)["disp"]:
                    conflito(op, f"A viagem {vid} já foi despachada e não pode ser excluída.")
                    continue
                paradas_v = [r for r in PR.rows if _s(r.get("ID_VIAGEM")) == vid]
                pedidos_v = [_s(core.norm_pedido(p.get("ID_PEDIDO"))) for p in PD.rows if _s(p.get("ID_VIAGEM")) == vid]
                lixeira.append(("VIAGEM", vid, _s(op.get("motivo")),
                                {"viagem": row, "paradas": paradas_v, "pedidos_devolvidos_a_doca": pedidos_v}))
                for r in paradas_v:
                    PR.remove(r)
                for p in [p for p in PD.rows if _s(p.get("ID_VIAGEM")) == vid]:
                    for col in ("ID_VIAGEM", "CONFERENTE", "CONFERIDO_EM"):
                        PD.set(p, col, "")
                VG.remove(row)
                trilha.append(_auditar(usuario, "VIAGEM_EXCLUIR", "", "ID_VIAGEM", vid, "",
                                       f"motivo: {_s(op.get('motivo')) or '—'} · cópia na aba EXCLUIDOS"))
                aplicadas += 1
            # ------------------------------------------------ cadastros
            elif t == "cad":
                if not adm:
                    conflito(op, "Só um administrador pode mexer nos cadastros.")
                    continue
                lista, acao, valor = op.get("lista"), op.get("acao"), op.get("valor")
                if lista == "unit":
                    aba, tipo, nome, det, coluna = UN, None, _s(valor), "", "UNIDADE"
                elif lista == "veh":
                    aba, tipo, nome, det, coluna = EQ, "VEICULO", _s((valor or {}).get("plate")).upper(), _s((valor or {}).get("model")), "NOME"
                elif lista in TIPO_EQUIPE:
                    aba, tipo, nome, det, coluna = EQ, TIPO_EQUIPE[lista], _s(valor), "", "NOME"
                else:
                    continue
                if not nome:
                    continue
                achar = lambda: next((r for r in aba.rows if core.chave(r.get(coluna)) == core.chave(nome)
                                      and (tipo is None or core.chave(r.get("TIPO")) == tipo)), None)
                if acao == "add" and not achar():
                    novo = {"UNIDADE": nome, "ATIVO": "SIM"} if tipo is None else {"TIPO": tipo, "NOME": nome, "DETALHE": det, "ATIVO": "SIM"}
                    aba.add(novo)
                    trilha.append(_auditar(usuario, "CADASTRO_ADICIONAR", "", lista, "", nome))
                    aplicadas += 1
                elif acao == "rm" and achar():
                    aba.set(achar(), "ATIVO", "NAO")        # desativa (a linha continua na planilha)
                    trilha.append(_auditar(usuario, "CADASTRO_REMOVER", "", lista, nome, ""))
                    aplicadas += 1

        for tipo, ident, motivo, dados in lixeira:   # cópia antes de apagar
            arquivar(repo, usuario, tipo, ident, motivo, dados)
        abas = (VG, PR, PD, EQ, UN)
        if hasattr(repo, "gravar_lote"):              # 1 só escrita no Google para todas as abas
            repo.gravar_lote([(a.nome, l, c, v) for a in abas for (l, c, v) in a.edits if l not in a.excluir],
                             [(a.nome, a.cab, [{k: v for k, v in n.items() if not k.startswith("_")} for n in a.novos])
                              for a in abas if a.novos])
            for a in abas:
                repo.excluir_linhas(a.nome, a.excluir)
        else:
            for a in abas:
                a.gravar(repo)
        if hasattr(repo, "auditar_async"):            # o histórico é gravado em segundo plano (com novas tentativas)
            repo.auditar_async(ABA_AUDIT, CAB_AUDIT, trilha)
        else:
            try:
                repo.append_linhas(ABA_AUDIT, CAB_AUDIT, trilha)
            except Exception as e:
                print(f"[FrotaShow] auditoria não gravada ({e}): {trilha}")
    return {"aplicadas": aplicadas, "conflitos": conflitos, "remap": remap}
