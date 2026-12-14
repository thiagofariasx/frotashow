"""FrotaShow - relatório detalhado em Excel: uma linha por pedido agendado no período + aba de ocorrências."""
import io
from datetime import datetime

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import frotashow_core as core

PRAZO_TXT = {"dentro": "Dentro do prazo", "fora": "Fora do prazo", "": "Sem data de criação"}
SITUACAO = {"fim": "Concluída", "rota": "Em rota", "wait": "Aguardando saída", "mont": "Em montagem"}

# (título, largura, formato do Excel)
COLUNAS = [
    ("Pedido", 12, "0"), ("Pedido secundário", 16, None), ("Data de criação", 17, "dd/mm/yyyy hh:mm"),
    ("Data agendada", 14, "dd/mm/yyyy"), ("Limite para criação", 17, "dd/mm/yyyy"), ("Prazo de criação", 19, None),
    ("Antecedência (dias úteis)", 15, "0"), ("Destino", 24, None), ("Categoria", 17, None), ("Macro-projeto", 14, None),
    ("Crítico", 9, None), ("Motivo crítico", 32, None), ("Status CLIF", 17, None), ("% separação", 12, "0"),
    ("Volumes", 10, "#,##0"), ("Valor (R$)", 15, "#,##0.00"), ("Conferente", 16, None), ("Conferido em", 13, None),
    ("Situação", 18, None), ("Placa", 11, None), ("Modelo", 13, None), ("Motorista", 18, None), ("Ajudantes", 26, None),
    ("Isca", 7, None), ("Nº das iscas", 18, None), ("Despachada em", 15, None), ("Resp. documentação", 19, None),
    ("Resp. validação", 18, None), ("Saída do CD", 12, None), ("Chegada no destino", 13, None),
    ("Saída do destino", 13, None), ("Retorno ao CD", 12, None), ("Reagendamentos", 15, "0"),
    ("Histórico de reagendamentos", 45, None), ("Ocorrências", 12, "0"), ("Detalhe das ocorrências", 55, None),
    ("Observações", 30, None),
]
COLUNAS_OC = [("Data/hora", 19, None), ("Pedido", 12, "0"), ("Data agendada", 14, "dd/mm/yyyy"), ("Destino", 24, None),
              ("Placa", 11, None), ("Motorista", 18, None), ("Registrado por", 18, None), ("Ocorrência", 80, None)]


def _situacao(no_clif, v, destinos):
    if not v:
        return "Na doca (sem carro)" if no_clif else "Aguardando CLIF"
    if not v["disp"]:
        return SITUACAO["mont"]
    s = v["stops"]
    ok = lambda k, *campos: all((s.get(k) or {}).get(c) for c in campos)
    if not ok("__out", "out"):
        return SITUACAO["wait"]
    return SITUACAO["fim" if ok("__ret", "in") and all(ok(d, "in", "out") for d in destinos) else "rota"]


def _aba(ws, colunas, linhas):
    ws.append([c[0] for c in colunas])
    for c in ws[1]:
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="0B3E75")
        c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32
    for i, linha in enumerate(linhas, start=2):
        for j, (valor, (_, _, formato)) in enumerate(zip(linha, colunas), start=1):
            if valor in (None, ""):
                continue
            c = ws.cell(i, j)
            if isinstance(valor, str):
                c.value = ILLEGAL_CHARACTERS_RE.sub("", valor)[:32000]
                c.data_type = "s"          # texto digitado começando com "=" nunca vira fórmula
            else:
                c.value = valor
                if formato:
                    c.number_format = formato
            c.alignment = Alignment(vertical="top", wrap_text=isinstance(valor, str) and "\n" in valor)
    for j, (_, largura, _) in enumerate(colunas, start=1):
        ws.column_dimensions[get_column_letter(j)].width = largura
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(colunas))}{len(linhas) + 1}"


def gerar(visao, viagens, base, de, ate):
    """visao: todos os pedidos (montar_visao); viagens: estado()['trucks']; base: {pedido: linha da aba PEDIDOS}."""
    por_id = {v["id"]: v for v in viagens}
    destinos = {}
    for p in visao:
        destinos.setdefault(p["viagem"], set()).add(p["destino"])
    alvo = sorted((p for p in visao if p["data"] and de <= p["data"] <= ate), key=lambda p: (p["data"], p["destino"], p["id"] or 0))
    linhas, ocs = [], []
    for p in alvo:
        b, v = base.get(p["id"], {}), por_id.get(p["viagem"])
        # o CLIF só cobre o último mês de criação: fora dele vale o que ficou gravado na aba PEDIDOS
        do_clif = lambda campo, col: p[campo] if p["no_clif"] else b.get(col, "")
        num = lambda campo, col: p[campo] if p[campo] is not None else core.parse_numero(b.get(col))
        data, criado = core.parse_data(p["data"]), datetime.fromisoformat(p["criado"]) if p["criado"] else None
        t, s = v or {}, (v or {}).get("stops", {})
        ponto = lambda k, c: (s.get(k) or {}).get(c, "")
        linhas.append([
            p["id"], p["secundario"], criado, data, core.parse_data(p["limite_criacao"]), PRAZO_TXT[p["prazo"]],
            core.dias_uteis_antes(criado.date(), data) if criado else None, p["destino"], p["categoria"], p["macro"],
            "Sim" if p["critico"] else "Não", do_clif("motivo_critico", "MOTIVO_CRITICO"), do_clif("status", "STATUS_CLIF"),
            num("pct_separacao", "PCT_SEPARACAO"), num("volume", "VOLUME"), num("valor", "VALOR"), p["conferente"], p["conferido_em"],
            _situacao(p["no_clif"] or b.get("STATUS_CLIF"), v, destinos.get(p["viagem"], ())), t.get("plate"), t.get("model"), t.get("driver"),
            ", ".join(x for x in (t.get("aux"), t.get("aux2"), t.get("aux3")) if x),
            {"SIM": "Sim", "NAO": "Não"}.get(t.get("isca"), ""), t.get("iscas"), t.get("dispAt") if t.get("disp") else "",
            t.get("docResp"), t.get("valResp"), ponto("__out", "out"), ponto(p["destino"], "in"), ponto(p["destino"], "out"),
            ponto("__ret", "in"), len(p["historico"]), "\n".join(p["historico"]), len(p["ocorrencias"]),
            "\n".join(f"{o['quando']} · {o['usuario']}: {o['texto']}" for o in p["ocorrencias"]), p["obs"]])
        ocs += [[o["quando"], p["id"], data, p["destino"], t.get("plate"), t.get("driver"), o["usuario"], o["texto"]]
                for o in p["ocorrencias"]]
    wb = Workbook()
    wb.active.title = "Pedidos"
    _aba(wb.active, COLUNAS, linhas)
    _aba(wb.create_sheet("Ocorrências"), COLUNAS_OC, ocs)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf
