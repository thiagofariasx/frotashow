"""
FrotaShow - regras de negócio (puras: sem Flask e sem Google Sheets, fáceis de testar).

Fluxo:  colagem em massa -> PEDIDOS -> confronto com o CLIF (RELA_CLIF_GERAL / RESUMO_SEPARACAO)
        -> inconsistências -> o usuário aceita a correção -> grava no BD.
"""
import re
import unicodedata
from collections import Counter
from datetime import date, datetime, timedelta
from functools import lru_cache

ABA_PEDIDOS = "PEDIDOS"
CAB_PEDIDOS = ["ID_PEDIDO", "PEDIDO_SECUNDARIO", "DATA_EXPEDICAO", "DESTINO", "CATEGORIA", "MACRO_PROJETO",
               "STATUS_CLIF", "PCT_SEPARACAO", "VOLUME", "VALOR", "CONFERENTE", "ID_VIAGEM", "OBS"]

# ---------------------------------------------------------------- normalização

def sem_acento(s):
    s = unicodedata.normalize("NFKD", str(s or ""))
    return "".join(c for c in s if not unicodedata.combining(c))


def chave(s):
    """Chave de comparação: sem acento, maiúscula, espaços únicos (° e º tratados igual)."""
    s = str(s or "").replace("°", "º")
    return re.sub(r"\s+", " ", sem_acento(s)).strip().upper()


def corrigir_mojibake(s):
    """'CRIAÃ‡ÃƒO' -> 'CRIAÇÃO' (texto UTF-8 lido como Windows-1252 pelo CLIF)."""
    s = str(s or "")
    if "Ã" in s or "â€" in s:
        try:
            return s.encode("cp1252").decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError):
            return s
    return s


def norm_pedido(v):
    if v is None:
        return None
    s = re.sub(r"\.0+$", "", str(v).strip())
    return int(s) if re.fullmatch(r"\d+", s) else None


def norm_aux(v):
    s = re.sub(r"\.0+$", "", str(v if v is not None else "").strip()).upper()
    return "" if s in ("", "0", "NAN", "NONE") else s


def parse_data(v):
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):   # data digitada direto no Sheets (nº de série)
        return date(1899, 12, 30) + timedelta(days=int(v)) if 20000 < v < 80000 else None
    s = str(v).strip().split(" ")[0].split("T")[0]
    for padrao, ordem in ((r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})", "dmy"),
                          (r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{2})", "dmy2"),
                          (r"(\d{4})-(\d{1,2})-(\d{1,2})", "ymd")):
        m = re.fullmatch(padrao, s)
        if not m:
            continue
        a, b, c = (int(x) for x in m.groups())
        try:
            if ordem == "dmy":
                return date(c, b, a)
            if ordem == "dmy2":
                return date(2000 + c, b, a)
            return date(a, b, c)
        except ValueError:
            return None
    return None


def fmt_data(d):
    return d.strftime("%d/%m/%Y") if d else ""


def parse_numero(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return v
    s = str(v).replace("R$", "").strip()
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def parse_data_hora(v):
    """'13/12/26 - 20:34:51' (coluna 'data pedido' do CLIF) ou '13/12/2026 20:34' -> datetime."""
    d = parse_data(v)
    if d is None:
        return None
    m = re.search(r"(\d{1,2}):(\d{2})", str(v))
    return datetime(d.year, d.month, d.day, *(int(x) for x in m.groups())) if m else datetime(d.year, d.month, d.day)


# ---------------------------------------------------------------- prazo de criação do pedido

# Dias úteis antes da data agendada em que o pedido precisa estar criado (regra da operação, com o dia 14/12/2026, segunda):
# normal (72h úteis) -> até 10/12; crítico (24h úteis) -> até 11/12.
PRAZO_NORMAL, PRAZO_CRITICO = 2, 1
FERIADOS_FIXOS = {(1, 1), (21, 4), (1, 5), (7, 9), (12, 10), (2, 11), (15, 11), (20, 11), (25, 12),   # nacionais
                  (19, 3), (25, 3)}                                                                    # Ceará


@lru_cache(maxsize=None)
def _sexta_santa(ano):
    a, b, c = ano % 19, ano // 100, ano % 100
    h = (19 * a + b - b // 4 - (b - (b + 8) // 25 + 1) // 3 + 15) % 30
    l = (32 + 2 * (b % 4) + 2 * (c // 4) - h - c % 4) % 7
    m = (a + 11 * h + 22 * l) // 451
    mes, dia = divmod(h + l - 7 * m + 114, 31)
    return date(ano, mes, dia + 1) - timedelta(days=2)


def dia_util(d):
    return d.weekday() < 5 and (d.day, d.month) not in FERIADOS_FIXOS and d != _sexta_santa(d.year)


def limite_criacao(agendada, critico):
    """Último dia em que o pedido podia ser criado para estar dentro do prazo."""
    d, faltam = agendada, PRAZO_CRITICO if critico else PRAZO_NORMAL
    while faltam:
        d -= timedelta(days=1)
        faltam -= dia_util(d)
    return d


def dias_uteis_antes(criado, agendada):
    """Dias úteis entre a criação (inclusive) e a data agendada (exclusive)."""
    return sum(dia_util(criado + timedelta(days=i)) for i in range((agendada - criado).days))


# ---------------------------------------------------------------- de-para Projeto -> Macro

MACROS_VALIDAS = {"CBAF", "CEAF", "CESAF", "GH", "JUDICIAL", "RV", "CEBUC", "SESA"}

_DEPARA_BRUTO = {
    "AFB": "CBAF", "AFS": "CBAF", "SAUDE DA MULHER": "CBAF",
    "PORTARIA Nº 3.385 INCREMENTO AFB": "CBAF", "SAUDE MENTAL": "CBAF",
    "PORTARIA GM/MS N° 5.632": "CBAF", "PORTARIA GM/MS N° 7052/2025": "CBAF",
    "CEAF": "CEAF", "TESOURO": "CEAF", "COVID": "CEAF", "ESPECIALIZADO": "CEAF", "ONCOLÓGICO": "CEAF",
    "CESAF": "CESAF", "DST/AIDS": "CESAF", "ESTRATÉGICOS": "CESAF", "HEPATITE": "CESAF",
    "INFECÇÃO OPORTUNISTA": "CESAF", "DIABETES": "CESAF",
    "COAD": "GH", "GESTÃO HOSPITALAR": "GH", "ODONTOLÓGICO": "GH", "PROJETO OSTOMIZADO": "GH",
    "MS DEMANDA JUDICIAL": "JUDICIAL", "PROJETO JUDICIAL": "JUDICIAL",
    "PROJETO SESCE": "RV",
    "CEBUC": "CEBUC",
    "PROJETO INCINERACAO": "SESA",
}
DEPARA_PROJETO_MACRO = {chave(k): v for k, v in _DEPARA_BRUTO.items()}


def macro_do_projeto(projeto):
    return DEPARA_PROJETO_MACRO.get(chave(projeto))


# ---------------------------------------------------------------- colagem em massa

CAMPOS_COLAGEM = ["ID_PEDIDO", "DATA_EXPEDICAO", "DESTINO", "PEDIDO_SECUNDARIO", "CATEGORIA", "MACRO_PROJETO", "OBS"]


CATEGORIAS_CONHECIDAS = ["Material", "Medicamento", "Temp. controlada", "Portaria 344", "Dieta"]


def categoria_canonica(txt):
    """'MATERIAL' -> 'Material'; categorias que não conhecemos ficam como foram digitadas."""
    k = chave(txt)
    return next((c for c in CATEGORIAS_CONHECIDAS if chave(c) == k), str(txt or "").strip())


def parse_colagem(texto):
    """Colagem do Excel (colunas separadas por TAB):
    Pedido · Data Agendamento · Destino · Pedido Secundário · Categoria · Macro · Obs
    Só as três primeiras são obrigatórias. Retorna (linhas_ok, erros, avisos)."""
    ok, erros, avisos, vistos = [], [], [], set()
    for n, bruta in enumerate(str(texto or "").splitlines(), start=1):
        if not bruta.strip():
            continue
        partes = [p.strip() for p in (bruta.split("\t") if "\t" in bruta else bruta.split(";"))]
        partes += [""] * (len(CAMPOS_COLAGEM) - len(partes))
        if n == 1 and norm_pedido(partes[0]) is None and chave(partes[0]).startswith("PEDIDO"):
            continue  # linha de cabeçalho copiada junto
        pid = norm_pedido(partes[0])
        if pid is None:
            erros.append({"linha": n, "pedido": partes[0], "motivo": "número do pedido inválido"})
            continue
        d = parse_data(partes[1])
        if d is None:
            erros.append({"linha": n, "pedido": pid, "motivo": f"data de agendamento inválida ('{partes[1]}')"})
            continue
        destino = partes[2].upper()
        if not destino:
            erros.append({"linha": n, "pedido": pid, "motivo": "destino em branco"})
            continue
        if pid in vistos:
            erros.append({"linha": n, "pedido": pid, "motivo": "pedido repetido na própria colagem"})
            continue
        vistos.add(pid)
        macro = partes[5].upper()
        if macro and macro not in MACROS_VALIDAS:
            avisos.append({"linha": n, "pedido": pid, "motivo": f"macro '{macro}' não é uma das macros conhecidas"})
        ok.append({
            "_linha_colagem": n, "ID_PEDIDO": pid, "DATA_EXPEDICAO": fmt_data(d), "DESTINO": destino,
            "PEDIDO_SECUNDARIO": norm_aux(partes[3]) or "", "CATEGORIA": categoria_canonica(partes[4]),
            "MACRO_PROJETO": macro, "OBS": partes[6],
        })
    return ok, erros, avisos


# ---------------------------------------------------------------- CLIF

def indexar_clif(registros):
    """registros: linhas de RELA_CLIF_GERAL (cabeçalhos sem espaço nas pontas) -> {pedido: dados}."""
    idx = {}
    for r in registros:
        pid = norm_pedido(r.get("Pedido:"))
        if pid is None:
            continue
        projeto = str(r.get("Projeto:", "") or "").strip()
        idx[pid] = {
            "pedido": pid,
            "secundarios": {x for x in (norm_aux(r.get("Pedido Auxiliar")), norm_aux(r.get("Segundo Pedido Auxiliar"))) if x},
            "data": parse_data(r.get("Data Expedição")),
            "criado": parse_data_hora(r.get("data pedido")),
            "destinatario": str(r.get("destinatario", "") or "").strip(),
            "projeto": projeto,
            "macro": macro_do_projeto(projeto),
            "status": str(r.get("Status", "") or "").strip(),
            "valor": parse_numero(r.get("Valor Total")),
            "volume": parse_numero(r.get("Vol.:")),
            "critico": chave(r.get("Crítico?")) in ("SIM", "S", "TRUE", "1"),
            "motivo_critico": chave(corrigir_mojibake(r.get("Motivo Crítico"))) if str(r.get("Motivo Crítico", "") or "").strip() else "",
        }
    return idx


def indexar_resumo(registros):
    idx = {}
    for r in registros:
        pid = norm_pedido(r.get("PEDIDO"))
        if pid is not None:
            idx[pid] = {"pct": parse_numero(r.get("PCT_SEPARACAO")), "separadores": str(r.get("SEPARADORES", "") or "")}
    return idx


def indexar_depara_destino(registros):
    return {chave(r.get("CLIF_DESTINATARIO")): str(r.get("SIGLA", "")).strip().upper()
            for r in registros if str(r.get("CLIF_DESTINATARIO", "")).strip() and str(r.get("SIGLA", "")).strip()}


# ---------------------------------------------------------------- visão enriquecida

def montar_visao(pedidos, clif, resumo, ocorrencias=None):
    """Pedidos do BD + o que vem do CLIF (crítico, status, valor, volume, % de separação)."""
    saida = []
    for p in pedidos:
        pid = norm_pedido(p.get("ID_PEDIDO"))
        c = clif.get(pid) or {}
        s = resumo.get(pid) or {}
        d = parse_data(p.get("DATA_EXPEDICAO"))
        # o CLIF só cobre o último mês: depois disso valem a criação e a criticidade gravadas na base
        criado = c.get("criado") or parse_data_hora(p.get("DATA_CRIACAO"))
        critico = bool(c.get("critico")) if c else chave(p.get("CRITICO")) == "SIM"
        limite = limite_criacao(d, critico) if d else None
        saida.append({
            "criado": criado.isoformat(timespec="minutes") if criado else None,
            "limite_criacao": limite.isoformat() if limite else None,
            "prazo": ("dentro" if criado.date() <= limite else "fora") if criado and limite else "",
            "ocorrencias": (ocorrencias or {}).get(pid, []),
            "id": pid,
            "secundario": str(p.get("PEDIDO_SECUNDARIO", "") or ""),
            "data": d.isoformat() if d else None,
            "destino": str(p.get("DESTINO", "") or ""),
            "categoria": str(p.get("CATEGORIA", "") or ""),
            "macro": str(p.get("MACRO_PROJETO", "") or "") or (c.get("macro") or ""),
            "status": c.get("status", ""),
            "pct_separacao": s.get("pct"),
            "volume": c.get("volume"),
            "valor": c.get("valor"),
            "critico": critico,
            "motivo_critico": c.get("motivo_critico", ""),
            "no_clif": pid in clif,
            "conferente": str(p.get("CONFERENTE", "") or "").strip(),
            "conferido_em": str(p.get("CONFERIDO_EM", "") or "").strip(),
            "historico": [l for l in str(p.get("HISTORICO", "") or "").split("\n") if l.strip()],
            "viagem": str(p.get("ID_VIAGEM", "") or "").strip(),
            "obs": str(p.get("OBS", "") or ""),
        })
    return saida


def colunas_derivadas(pedidos, clif, resumo):
    """Valores a gravar nas colunas calculadas da aba PEDIDOS (uma lista por coluna, na ordem das linhas)."""
    cols = {k: [] for k in ("STATUS_CLIF", "PCT_SEPARACAO", "VOLUME", "VALOR", "CRITICO", "MOTIVO_CRITICO", "MACRO_PROJETO", "DATA_CRIACAO")}
    for p in pedidos:
        pid = norm_pedido(p.get("ID_PEDIDO"))
        c = clif.get(pid)
        s = resumo.get(pid) or {}
        # pedido que já saiu da janela do CLIF mantém o último valor conhecido (os relatórios antigos dependem disso)
        ja = lambda col: "" if p.get(col) is None else p.get(col)
        cols["STATUS_CLIF"].append(c["status"] if c else ja("STATUS_CLIF"))
        cols["PCT_SEPARACAO"].append(s["pct"] if s.get("pct") is not None else "" if c else ja("PCT_SEPARACAO"))
        cols["VOLUME"].append((c["volume"] if c["volume"] is not None else "") if c else ja("VOLUME"))
        cols["VALOR"].append((c["valor"] if c["valor"] is not None else "") if c else ja("VALOR"))
        cols["CRITICO"].append(("SIM" if c["critico"] else "NÃO") if c else ja("CRITICO"))
        cols["MOTIVO_CRITICO"].append(c["motivo_critico"] if c else ja("MOTIVO_CRITICO"))
        criado = c.get("criado") if c else None
        cols["DATA_CRIACAO"].append(criado.strftime("%d/%m/%Y %H:%M") if criado else ja("DATA_CRIACAO"))
        macro_atual = str(p.get("MACRO_PROJETO", "") or "").strip()
        cols["MACRO_PROJETO"].append(macro_atual or ((c or {}).get("macro") or ""))   # só preenche o que está vazio
    return cols


# ---------------------------------------------------------------- inconsistências

def _inc(pid, tipo, campo, base, clif, severidade, corrigivel, msg, **extra):
    d = {"id": f"{pid}|{tipo}|{campo}", "pedido": pid, "tipo": tipo, "campo": campo,
         "valor_base": base, "valor_clif": clif, "severidade": severidade,
         "corrigivel": corrigivel, "mensagem": msg}
    d.update(extra)
    return d


def confrontar(pedidos, clif, depara_destino):
    incs = []
    contagem = Counter(norm_pedido(p.get("ID_PEDIDO")) for p in pedidos)
    for p in pedidos:
        pid = norm_pedido(p.get("ID_PEDIDO"))
        if pid is None:
            continue
        if contagem[pid] > 1:
            incs.append(_inc(pid, "DUPLICADO", "ID_PEDIDO", pid, None, "erro", False,
                             f"Pedido aparece {contagem[pid]}x na base; remova a linha repetida na planilha."))
        c = clif.get(pid)
        if not c:
            incs.append(_inc(pid, "NAO_ENCONTRADO_CLIF", "ID_PEDIDO", pid, None, "aviso", False,
                             "Pedido não localizado no relatório do CLIF (o relatório cobre só o último mês de criação)."))
            continue

        # data de agendamento
        d_base = parse_data(p.get("DATA_EXPEDICAO"))
        if c["data"] and d_base != c["data"]:
            incs.append(_inc(pid, "DATA_DIVERGENTE", "DATA_EXPEDICAO", fmt_data(d_base), fmt_data(c["data"]), "erro", True,
                             f"Data na base ({fmt_data(d_base) or 'vazia'}) difere da Data de Expedição do CLIF ({fmt_data(c['data'])})."))

        # macro
        macro_base = str(p.get("MACRO_PROJETO", "") or "").strip().upper()
        if c["macro"] is None:
            incs.append(_inc(pid, "PROJETO_SEM_MACRO", "MACRO_PROJETO", macro_base, c["projeto"], "aviso", False,
                             f"O projeto '{c['projeto']}' do CLIF não está na tabela de macros."))
        elif macro_base and macro_base != c["macro"]:
            incs.append(_inc(pid, "MACRO_DIVERGENTE", "MACRO_PROJETO", macro_base, c["macro"], "erro", True,
                             f"Macro na base ({macro_base}) difere da macro do projeto '{c['projeto']}' no CLIF ({c['macro']})."))

        # destino
        destino_base = str(p.get("DESTINO", "") or "").strip().upper()
        if c["destinatario"] and destino_base:
            sigla = depara_destino.get(chave(c["destinatario"]))
            if sigla is None:
                incs.append(_inc(pid, "DESTINO_SEM_DEPARA", "DESTINO", destino_base, c["destinatario"], "aviso", True,
                                 f"Destinatário do CLIF '{c['destinatario']}' ainda não tem sigla cadastrada. "
                                 f"Aceitar vincula a '{destino_base}'."))
            elif sigla != destino_base:
                incs.append(_inc(pid, "DESTINO_DIVERGENTE", "DESTINO", destino_base, sigla, "erro", True,
                                 f"Destino na base ({destino_base}) difere do destinatário no CLIF ('{c['destinatario']}' = {sigla})."))

        # pedido secundário
        sec_base = norm_aux(p.get("PEDIDO_SECUNDARIO"))
        if sec_base and c["secundarios"] and sec_base not in c["secundarios"]:
            sugestao = sorted(c["secundarios"])[0]
            incs.append(_inc(pid, "SECUNDARIO_DIVERGENTE", "PEDIDO_SECUNDARIO", sec_base, sugestao, "aviso", True,
                             f"Pedido secundário na base ({sec_base}) não confere com o CLIF ({', '.join(sorted(c['secundarios']))})."))
    return incs


def resumo_inconsistencias(incs):
    por_tipo = Counter(i["tipo"] for i in incs)
    return {"total": len(incs), "por_tipo": dict(por_tipo), "pedidos_afetados": len({i["pedido"] for i in incs})}
