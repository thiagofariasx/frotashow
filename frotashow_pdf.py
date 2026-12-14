"""FrotaShow - PDF das viagens despachadas no dia, para enviar no grupo da liderança."""
import io
import os
from datetime import datetime
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.platypus import CondPageBreak, KeepTogether, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

import frotashow_core as core
from frotashow_relatorio import SITUACAO, _situacao

LOGO = os.path.join(os.path.dirname(os.path.abspath(__file__)), "static", "logo-rv-imola.png")
AZUL, LINHA, FUNDO, CINZA = (colors.HexColor(c) for c in ("#0B3E75", "#C9D3DC", "#EFF3F6", "#5A6B7A"))
COR = {SITUACAO["fim"]: "#0B7A43", SITUACAO["rota"]: "#B45309", SITUACAO["wait"]: "#5A6B7A"}
DIAS = ("segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado", "domingo")
LARGURA = A4[0] - 28 * mm - 12      # 12 = respiro interno do quadro do reportlab


def _est(nome, **k):
    return ParagraphStyle(nome, **{"fontName": "Helvetica", "fontSize": 8.5, "leading": 11, **k})


N, ND = _est("n"), _est("nd", alignment=2)
CAB, CABD = (_est(n, fontName="Helvetica-Bold", textColor=colors.white, alignment=a) for n, a in (("c", 0), ("cd", 2)))
SUB = _est("sub", textColor=CINZA)
H1 = _est("h1", fontName="Helvetica-Bold", fontSize=16, leading=20, textColor=AZUL)
H2 = _est("h2", fontName="Helvetica-Bold", fontSize=12, leading=15, textColor=AZUL)
NUM = _est("num", fontName="Helvetica-Bold", fontSize=13, leading=17, alignment=1)
ROT = _est("rot", fontSize=7.5, alignment=1, textColor=CINZA)


def _t(v):
    """Texto seguro para o PDF: a fonte padrão só tem os caracteres do português."""
    return escape(str(v or "").encode("cp1252", "replace").decode("cp1252")).replace("\n", "<br/>")


def _milhar(v, casas=0):
    return f"{v:,.{casas}f}".replace(",", "#").replace(".", ",").replace("#", ".")


def _brl(v):
    return "R$ " + _milhar(v, 2)


def _tabela(cab, linhas, larguras, direita=()):
    dados = [[Paragraph(c, CABD if i in direita else CAB) for i, c in enumerate(cab)]]
    dados += [[Paragraph(c, ND if i in direita else N) for i, c in enumerate(l)] for l in linhas]
    soma = sum(larguras)
    return Table(dados, colWidths=[LARGURA * x / soma for x in larguras], repeatRows=1, style=TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), AZUL), ("LINEBELOW", (0, 1), (-1, -1), .5, LINHA),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, FUNDO]), ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 5), ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))


def _pedido(p):
    marcas = [m for m, ok in (("crítico", p["critico"]), ("refrigerado", "TEMP" in core.chave(p["categoria"]))) if ok]
    return f"{p['id']}" + (f" ({' e '.join(marcas)})" if marcas else "")


def _montar(v, pedidos, base):
    """Dados de uma viagem, com os destinos na ordem da rota."""
    num = lambda p, campo, col: (p[campo] if p[campo] is not None else core.parse_numero(base.get(p["id"], {}).get(col))) or 0
    dest = list(dict.fromkeys(p["destino"] for p in pedidos))
    ordem = [d for d in v["ordem"].split("|") if d in dest]
    paradas = []
    for d in ordem + [d for d in dest if d not in ordem]:
        l, s = [p for p in pedidos if p["destino"] == d], v["stops"].get(d) or {}
        paradas.append({"destino": d, "pedidos": l, "vol": sum(num(p, "volume", "VOLUME") for p in l),
                        "val": sum(num(p, "valor", "VALOR") for p in l), "in": s.get("in"), "out": s.get("out")})
    return {"v": v, "paradas": paradas, "n": len(pedidos), "vol": sum(p["vol"] for p in paradas), "val": sum(p["val"] for p in paradas),
            "st": _situacao(True, v, dest), "oc": [(p["id"], o) for p in pedidos for o in p["ocorrencias"]]}


def _bloco(m):
    v, s = m["v"], m["v"]["stops"]
    hora = lambda k, c: (s.get(k) or {}).get(c) or "—"
    ajud = ", ".join(x for x in (v["aux"], v["aux2"], v["aux3"]) if x) or "—"
    cab = Table([[Paragraph(f"{_t(v['plate'])} · {_t(v['model'])}", H2),
                  Paragraph(f'<font color="{COR[m["st"]]}"><b>{m["st"]}</b></font>', _est("st", fontSize=10, alignment=2))]],
                colWidths=[LARGURA * .7, LARGURA * .3], style=TableStyle([
                    ("LINEABOVE", (0, 0), (-1, 0), 1.5, AZUL), ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0), ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    # os números das iscas ficam de fora: o PDF circula em grupo de mensagens
    info = Paragraph(
        f"Motorista <b>{_t(v['driver']) or '—'}</b> · Ajudantes <b>{_t(ajud)}</b> · Isca <b>{ {'SIM': 'sim', 'NAO': 'não'}.get(v['isca'], '—')}</b><br/>"
        f"Despachada <b>{_t(v['dispAt']) or '—'}</b> · Saída do CD <b>{_t(hora('__out', 'out'))}</b> · Retorno ao CD <b>{_t(hora('__ret', 'in'))}</b><br/>"
        f"Rota: CD › {' › '.join(_t(p['destino']) for p in m['paradas'])} › CD", _est("info", leading=13))
    linhas = []
    for i, p in enumerate(m["paradas"], 1):
        ids = [_t(_pedido(x)).replace(" ", "&nbsp;") for x in p["pedidos"]]
        for k in range(0, len(ids), 40):      # em blocos: uma linha da tabela não pode passar de uma página
            fim = ["", f"{_t(p['destino'])} (cont.)"], ["", "", "", ""]
            ini = [str(i), f"<b>{_t(p['destino'])}</b>"], [_milhar(p["vol"]), _brl(p["val"]), _t(p["in"]) or "—", _t(p["out"]) or "—"]
            a, b = fim if k else ini
            linhas.append(a + [", ".join(ids[k:k + 40])] + b)
    linhas.append(["", "<b>Total</b>", f"<b>{m['n']} pedido{'s' * (m['n'] != 1)}</b>", f"<b>{_milhar(m['vol'])}</b>", f"<b>{_brl(m['val'])}</b>", "", ""])
    tab = _tabela(["#", "Destino", "Pedidos", "Vol.", "Valor", "Chegada", "Saída"], linhas, [5, 31, 42, 9, 21, 13, 11], (3, 4))
    tab.setStyle(TableStyle([("NOSPLIT", (0, -2), (-1, -1))]))      # o total nunca fica sozinho na outra página
    saida = [CondPageBreak(60 * mm), KeepTogether([cab, info, Spacer(1, 5)]), tab]
    if m["oc"]:
        saida += [Spacer(1, 4), Paragraph("<b>Ocorrências</b><br/>" + "<br/>".join(
            f"#{pid} · {_t(o['quando'][:16])} · {_t(o['texto'])}" for pid, o in m["oc"]), _est("oc", textColor=colors.HexColor("#9A3412")))]
    return saida + [Spacer(1, 14)]


def gerar(visao, viagens, base, data, usuario):
    """data: 'AAAA-MM-DD'. Só entram as viagens já despachadas."""
    por_viagem = {}
    for p in visao:
        por_viagem.setdefault(p["viagem"], []).append(p)
    ms = [_montar(v, por_viagem.get(v["id"], []), base) for v in viagens if v["date"] == data and v["disp"]]
    if not ms:
        raise LookupError("Nenhuma viagem despachada nesse dia.")
    d, agora = core.parse_data(data), datetime.now().strftime("%d/%m/%Y %H:%M")
    logo_l, logo_a = ImageReader(LOGO).getSize()

    def moldura(c, doc):
        c.saveState()
        if doc.page == 1:
            h = 14 * mm
            c.drawImage(LOGO, A4[0] - 14 * mm - h * logo_l / logo_a, A4[1] - 12 * mm - h, h * logo_l / logo_a, h, mask="auto")
        c.setFont("Helvetica", 7.5)
        c.setFillColor(CINZA)
        c.drawString(14 * mm, 8 * mm, f"FrotaShow · RV Ímola CE · viagens de {core.fmt_data(d)}")
        c.drawRightString(A4[0] - 14 * mm, 8 * mm, f"Página {doc.page}")
        c.restoreState()

    st = [m["st"] for m in ms]
    cartoes = [(str(len(ms)), "viagens"), (str(sum(m["n"] for m in ms)), "pedidos"),
               (str(len({p["destino"] for m in ms for p in m["paradas"]})), "destinos"), (_milhar(sum(m["vol"] for m in ms)), "volumes"),
               (_brl(sum(m["val"] for m in ms)), "valor total")]
    larg = [LARGURA * x for x in (.16, .16, .16, .18, .34)]
    resumo = Table([[Paragraph(a, NUM) for a, _ in cartoes], [Paragraph(b, ROT) for _, b in cartoes]], colWidths=larg, style=TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), FUNDO), ("LINEAFTER", (0, 0), (-2, -1), .5, LINHA), ("BOTTOMPADDING", (0, 1), (-1, 1), 6)]))
    geral = _tabela(["Veículo", "Motorista", "Rota", "Ped.", "Vol.", "Valor", "Situação"], [
        [f"<b>{_t(m['v']['plate'])}</b>", _t(m["v"]["driver"]), " › ".join(_t(p["destino"]) for p in m["paradas"]), str(m["n"]), _milhar(m["vol"]),
         _brl(m["val"]), f'<font color="{COR[m["st"]]}"><b>{m["st"]}</b></font>'] for m in ms], [18, 22, 42, 9, 11, 25, 22], (3, 4, 5))
    corpo = [Paragraph("Viagens despachadas", H1), Paragraph(f"{DIAS[d.weekday()].capitalize()}, {core.fmt_data(d)}", _est("dt", fontSize=11, leading=15)),
             Paragraph(f"Situação em {agora} · gerado por {_t(usuario)}", SUB), Spacer(1, 10), resumo, Spacer(1, 5),
             Paragraph(" · ".join(f"{st.count(SITUACAO[k])} {SITUACAO[k].lower()}" for k in ("wait", "rota", "fim") if SITUACAO[k] in st), SUB),
             Spacer(1, 8), geral, Spacer(1, 16)]
    for m in ms:
        corpo += _bloco(m)
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=A4, leftMargin=14 * mm, rightMargin=14 * mm, topMargin=12 * mm, bottomMargin=15 * mm,
                      title=f"Viagens despachadas {core.fmt_data(d)}", author="FrotaShow").build(corpo, onFirstPage=moldura, onLaterPages=moldura)
    buf.seek(0)
    return buf
