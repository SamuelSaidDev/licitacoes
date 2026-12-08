#!/usr/bin/env python3
"""
Seleciona as N melhores oportunidades para a empresa e prepara o e-mail com a tabela.

    python oportunidades.py                                  # usa o resultado mais recente em saida/
    python oportunidades.py --top 50 --email a@x.com --email b@y.com
    python oportunidades.py --email a@x.com --enviar         # envia pelo Outlook (se tiver conta)

Critério ("maiores valores dentre as que temos mais chance"):
  1. Fora: sessões já encerradas, pesquisas/balizamento de preços (não são disputa),
     revenda de licenças de fabricantes (Microsoft, Adobe, Oracle...) e duplicatas
     (mesmo processo publicado por mais de uma plataforma).
  2. Grupo A (mais chance): relevância ALTA ou MEDIA e aderência BOA ao porte/capital
     (exclusiva ME/EPP, ou valor em que o capital cobre os 10% exigíveis).
  3. Grupo B (completa a lista se faltar): aderência VERIFICAR com valor conhecido,
     até 30x o capital social (confira no edital se exigem capital mínimo).
  4. Dentro de cada grupo: maior valor primeiro. Valor sigiloso vai para o fim do grupo.
  5. Grupo C (completa se ainda faltar): valor conhecido acima de 30x o capital, até o teto.
     Chance baixa: o edital pode exigir capital mínimo ou atestados que a empresa ainda não tem.
  6. Teto: valor de referência acima de R$ 2 milhões fica de fora (--valor-maximo).
"""
from __future__ import annotations

import argparse
import html
import json
import re
import subprocess
import sys
import unicodedata
from datetime import datetime
from email.message import EmailMessage
from email.utils import formataddr, formatdate, make_msgid
import os
import smtplib
from pathlib import Path

BASE = Path(__file__).resolve().parent
SAIDA = BASE / "saida"
sys.path.insert(0, str(BASE))
from scraper_licitacoes import FORMATO_MOEDA, VALOR_MAXIMO_PADRAO, salvar_planilha  # noqa: E402

RE_BALIZAMENTO = re.compile(r"balizamento|pesquisa de precos?|cotacao de precos?|estimativa de precos?|levantamento de precos?")
RE_REVENDA = re.compile(
    r"\b(microsoft|office ?365|\bm365\b|windows server|sql server|azure|adobe|autodesk|autocad|oracle|\bsap\b|"
    r"google workspace|chatgpt|openai|claude|anthropic|gemini|corel\w*|vmware|red ?hat|fortinet|kaspersky|"
    r"antivirus|sophos|bitdefender|eset|veeam|\bibm\b|turbonomic|salesforce|zoom|canva|arcgis|esri|solidworks|"
    r"matlab|sketchup|audatex|tableau|power ?bi|qlik|hpe|dell|lenovo|cisco|aruba)\b|"
    r"renovacao (de |das? )?(licencas?|subscric\w+|suporte|garantia)|subscric\w+ de licenc"
    r"|^licencas? de softwares?$|videoconferencia|creative cloud|pl/?sql|modelagem 3d|licencas? perpetua"
    # quantidade de licenças no objeto ("6 (seis) licenças", "8 licenças") = compra de software de prateleira
    r"|\b\d+ ?(\([a-z ]+\) )?licencas?\b|atualizacao da licenca")
# Fora do que uma casa de desenvolvimento entrega: telecom, segurança eletrônica, hardware, publicidade
RE_FORA_ESCOPO = re.compile(
    r"\bpabx\b|telefonia|\bcftv\b|cameras?|bodycams?|videomonitoramento|monitoramento eletronico|"
    r"publicidade|equipamentos?|\bradios?\b|impressoras?|outsourcing de impressao|link de (dados|internet)|"
    r"acesso a internet|backup corporativo|data ?center|suporte tecnico de ti|service ?desk|help ?desk|"
    # hardware com software embarcado e serviços que não são de TI
    r"registro eletronico de ponto|registradores? eletronicos? de ponto|rep(-c)?|sensores|estacao movel|"
    r"monitoramento por gps|rastreamento veicular|telas interativas|comodato|dispositivos (fisicos|eletronicos)|"
    r"abastecimento de combustive|auxilio[- ]alimentacao|vale[- ]alimentacao")
VALOR_MINIMO = 1000.0  # abaixo disso o valor é simbólico ou mensal (ex.: R$ 0,01, R$ 161,50): tratado como sigiloso
RE_PREFIXO_PLATAFORMA = re.compile(r"^\s*\[[^\]]+\]\s*-?\s*")


def norm(t: str | None) -> str:
    t = unicodedata.normalize("NFKD", t or "").encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", t.lower()).strip()


def mais_recente() -> Path:
    arqs = sorted((p for p in SAIDA.glob("licitacoes_dev_sistemas_*.json")), key=lambda p: p.stat().st_mtime)
    if not arqs:
        sys.exit("Nenhum resultado em saida/. Rode antes: python scraper_licitacoes.py")
    return arqs[-1]


def dentro_do_teto(r: dict, valor_maximo: float) -> bool:
    """Sigilosa (sem valor) fica: não dá para saber se passa do teto."""
    return not valor_maximo or (r.get("valor_referencia") or r.get("valor_estimado") or 0) <= valor_maximo


def selecionar(regs: list[dict], top: int, capital: float, agora: datetime | None = None,
               valor_maximo: float = VALOR_MAXIMO_PADRAO) -> tuple[list[dict], dict]:
    agora = agora or datetime.now()
    motivos = {"encerradas": 0, "acima_teto": 0, "balizamento": 0, "revenda": 0, "fora_escopo": 0,
               "duplicadas": 0, "baixa_aderencia": 0}
    vistos, grupo_a, grupo_b, grupo_c = set(), [], [], []
    for r in regs:
        sessao = datetime.fromisoformat(r["data_sessao"][:19]) if r.get("data_sessao") else None
        if sessao and sessao < agora:
            motivos["encerradas"] += 1
            continue
        if not dentro_do_teto(r, valor_maximo):
            motivos["acima_teto"] += 1
            continue
        obj = norm(r.get("objeto"))
        if RE_BALIZAMENTO.search(obj):
            motivos["balizamento"] += 1
            continue
        if RE_REVENDA.search(obj):
            motivos["revenda"] += 1
            continue
        if RE_FORA_ESCOPO.search(obj):
            motivos["fora_escopo"] += 1
            continue
        valor = r.get("valor_referencia") or r.get("valor_estimado") or 0
        if valor < VALOR_MINIMO:
            valor = 0
        # mesmo órgão + mesmo dia + mesmo valor = mesmo processo republicado ou em plataformas diferentes
        chave = ((r.get("cnpj_orgao"), (r.get("data_sessao") or "")[:10], round(valor)) if valor
                 else (r.get("cnpj_orgao"), (r.get("data_sessao") or "")[:16], RE_PREFIXO_PLATAFORMA.sub("", obj)[:60]))
        if chave in vistos:
            motivos["duplicadas"] += 1
            continue
        vistos.add(chave)

        item = dict(r, _valor=valor)
        if r.get("aderencia_empresa") == "BOA":
            item["_chance"] = "Alta"
            item["_motivo"] = ("Exclusiva ME/EPP" if r.get("exclusivo_me_epp") == "TOTAL"
                               else "Capital cobre os 10% exigíveis" if valor else "Aderente (valor sigiloso)")
            grupo_a.append(item)
        elif r.get("aderencia_empresa") == "VERIFICAR" and valor and valor <= capital * 30:
            item["_chance"] = "Média"
            item["_motivo"] = "Conferir exigência de capital mínimo no edital"
            grupo_b.append(item)
        elif valor:
            item["_chance"] = "Baixa"
            item["_motivo"] = "Valor alto para o capital: conferir capital mínimo e atestados"
            grupo_c.append(item)
        else:
            motivos["baixa_aderencia"] += 1

    def ordem(x):  # maior valor primeiro; sigiloso (0) por último; ALTA desempata
        return (x["_valor"] == 0, -x["_valor"], x.get("relevancia") != "ALTA", x.get("data_sessao") or "")

    grupo_a.sort(key=ordem)
    grupo_b.sort(key=ordem)
    grupo_c.sort(key=ordem)
    escolhidas = (grupo_a + grupo_b + grupo_c)[:top]
    motivos.update({"grupo_a": len(grupo_a), "grupo_b": len(grupo_b), "grupo_c": len(grupo_c), "total_analisado": len(regs)})
    return escolhidas, motivos


# ---------------------------------------------------------------------------
# Saídas
# ---------------------------------------------------------------------------

def brl(v) -> str:
    if not v:
        return "Sigiloso"
    return "R$ " + f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def fmt_sessao(s: str | None) -> str:
    if not s:
        return "-"
    d = datetime.fromisoformat(s[:19])
    return d.strftime("%d/%m/%Y %H:%M")


def _dt(s: str | None):
    return datetime.fromisoformat(s[:19]) if s else None


def salvar_xlsx(itens: list[dict], destino: Path, todas: list[dict] | None = None) -> Path:
    """Planilha do top; com `todas`, ganha uma segunda aba com todas as oportunidades do período."""
    from openpyxl import Workbook
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    cols = [("#", 5), ("Sessão", 12), ("Abertura propostas", 17), ("Fechamento propostas", 17), ("UF", 5), ("Município", 18), ("Órgão", 38), ("Objeto", 90),
            ("Valor de referência", 18), ("Chance", 9), ("Motivo", 30), ("Relevância", 11), ("Exclusiva ME/EPP", 15),
            ("Modalidade", 22), ("Nº / Processo", 22), ("Plataforma", 22), ("Edital (PNCP)", 45)]
    wb = Workbook()
    ws = wb.active
    ws.title = f"Top {len(itens)}"
    ws.append([c for c, _ in cols])
    for i, r in enumerate(itens, 1):
        sessao = _dt(r.get("data_sessao"))
        linha = [i, sessao.date() if sessao else None, _dt(r.get("abertura_propostas")), sessao, r.get("uf"), r.get("municipio"), r.get("orgao"),
                 r.get("objeto"), r["_valor"] or None, r["_chance"], r["_motivo"], r.get("relevancia"),
                 {"TOTAL": "Sim", "PARCIAL": "Parcial"}.get(r.get("exclusivo_me_epp"), "Não"),
                 r.get("modalidade"), " / ".join(x for x in (r.get("numero"), r.get("processo")) if x),
                 r.get("plataforma"), r.get("link_pncp")]
        ws.append([ILLEGAL_CHARACTERS_RE.sub(" ", v) if isinstance(v, str) else v for v in linha])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for i, (_, w) in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=2):
        row[1].number_format = "dd/mm/yyyy"
        row[2].number_format = row[3].number_format = "dd/mm/yyyy hh:mm"
        row[7].alignment = Alignment(wrap_text=True, vertical="top")
        row[8].number_format = FORMATO_MOEDA
        link = row[16]
        if link.value:
            link.hyperlink = link.value
            link.font = Font(color="0563C1", underline="single")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    if todas is not None:
        return salvar_planilha(todas, destino, f"Todas ({len(todas)})", wb=wb)
    wb.save(destino)
    return destino


def corpo_html(itens: list[dict], meta: dict) -> str:
    e = html.escape
    th = "padding:6px 8px;border:1px solid #c9d1db;background:#1f4e78;color:#fff;text-align:left;font-size:12px"
    td = "padding:6px 8px;border:1px solid #d9dee5;font-size:12px;vertical-align:top"
    linhas = []
    for i, r in enumerate(itens, 1):
        fundo = "#ffffff" if i % 2 else "#f5f7fa"
        cor = {"Alta": "#1a7f4b", "Média": "#9a6200", "Baixa": "#b42318"}[r["_chance"]]
        chance = f"<span style='color:{cor};font-weight:bold'>{r['_chance']}</span>"
        me = {"TOTAL": "Sim", "PARCIAL": "Parcial"}.get(r.get("exclusivo_me_epp"), "Não")
        obj = r.get("objeto") or ""
        obj = RE_PREFIXO_PLATAFORMA.sub("", obj)
        obj = obj if len(obj) <= 220 else obj[:217] + "…"
        linhas.append(
            f"<tr style='background:{fundo}'>"
            f"<td style='{td};text-align:right'>{i}</td>"
            f"<td style='{td};white-space:nowrap'>{e(fmt_sessao(r.get('data_sessao')))}</td>"
            f"<td style='{td}'>{e(r.get('municipio') or '')}/{e(r.get('uf') or '')}<br>"
            f"<span style='color:#5f6873'>{e(r.get('orgao') or '')}</span></td>"
            f"<td style='{td}'>{e(obj)}</td>"
            f"<td style='{td};text-align:right;white-space:nowrap'><b>{e(brl(r['_valor']))}</b></td>"
            f"<td style='{td}'>{chance}<br><span style='color:#5f6873'>{e(r['_motivo'])}</span></td>"
            f"<td style='{td}'>{e(me)}</td>"
            f"<td style='{td}'>{e(r.get('modalidade') or '')}<br><span style='color:#5f6873'>{e(r.get('plataforma') or '')}</span></td>"
            f"<td style='{td}'><a href='{e(r.get('link_pncp') or '')}'>Edital</a></td></tr>")
    soma = sum(r["_valor"] for r in itens)
    n = {c: sum(r["_chance"] == c for r in itens) for c in ("Alta", "Média", "Baixa")}
    return f"""<html><head><meta charset="utf-8"><meta name="color-scheme" content="light"></head>
<body style="font-family:Segoe UI,Arial,sans-serif;color:#1b1f24;background:#ffffff">
<p>Olá,</p>
<p>Seguem as <b>{len(itens)} melhores oportunidades de licitação</b> para a {e(meta['empresa'])}, com sessão entre
<b>{e(meta['inicio'])}</b> e <b>{e(meta['fim'])}</b>, ordenadas pelo maior valor entre as que temos mais chance de ganhar.</p>
<ul style="font-size:13px">
<li>{n['Alta']} com chance <b>Alta</b> (exclusivas ME/EPP ou valor compatível com o capital social), {n['Média']} com chance
<b>Média</b> (até 30x o capital: conferir exigência de capital mínimo) e {n['Baixa']} com chance <b>Baixa</b>
(valor alto para o capital: conferir capital mínimo e atestados).</li>
<li>Soma dos valores de referência: <b>{e(brl(soma))}</b>.</li>
<li>Valor de referência até <b>{e(brl(meta['valor_maximo']) if meta.get('valor_maximo') else 'sem teto')}</b>.</li>
<li>Fonte: PNCP. Ficaram de fora revendas de licenças de fabricantes, pesquisas de preço e duplicatas.</li>
</ul>
<table style="border-collapse:collapse;width:100%">
<tr><th style="{th}">#</th><th style="{th}">Fechamento das propostas / sessão</th><th style="{th}">Local / órgão</th><th style="{th}">Objeto</th>
<th style="{th}">Valor</th><th style="{th}">Chance</th><th style="{th}">Excl. ME/EPP</th><th style="{th}">Modalidade</th>
<th style="{th}">Link</th></tr>
{''.join(linhas)}
</table>
<p style="font-size:12px;color:#5f6873">{e(meta.get('anexo_texto', ''))} A classificação é automática, por palavras-chave: antes de decidir, confira no edital a habilitação
(capital mínimo, atestados técnicos) e o modelo de proposta.<br>Gerado em {e(meta['gerado_em'])}.</p>
</body></html>"""


def corpo_resumo(itens: list[dict], todas: list[dict], meta: dict) -> str:
    """E-mail curto: só o panorama e os destaques; as listas completas vão na planilha."""
    from collections import Counter
    e = html.escape
    agora = datetime.now()
    chances = {c: [r for r in itens if r["_chance"] == c] for c in ("Alta", "Média", "Baixa")}
    exclusivas = sum(r.get("exclusivo_me_epp") == "TOTAL" for r in itens)
    sessoes = [d for d in (_dt(r.get("data_sessao")) for r in itens) if d]
    prox7 = sum((d - agora).days < 7 for d in sessoes)
    meses = Counter(d.strftime("%m/%Y") for d in sessoes)
    meses_txt = ", ".join(f"{m}: {n}" for m, n in sorted(meses.items(), key=lambda x: x[0][3:] + x[0][:2]))
    ufs = ", ".join(f"{u} ({n})" for u, n in Counter(r.get("uf") for r in itens).most_common(6))
    proxima = min(sessoes) if sessoes else None
    destaques = sorted((r for r in chances["Alta"] if r["_valor"]), key=lambda r: -r["_valor"])[:5]
    li_dest = "".join(
        f"<li><b>{e(brl(r['_valor']))}</b> · {e(r.get('municipio') or '')}/{e(r.get('uf') or '')} · fecha em "
        f"{e(fmt_sessao(r.get('data_sessao')))}<br><span style='color:#5f6873'>"
        f"{e((lambda o: o if len(o) <= 160 else o[:157] + '…')(RE_PREFIXO_PLATAFORMA.sub('', r.get('objeto') or '')))}</span> "
        f"<a href='{e(r.get('link_pncp') or '')}'>edital</a></li>" for r in destaques)
    def linha(c, txt):
        g = chances[c]
        return f"<li><b>{len(g)}</b> com chance <b>{c}</b> ({txt}), somando {e(brl(sum(r['_valor'] for r in g)))}</li>"
    return f"""<html><head><meta charset="utf-8"><meta name="color-scheme" content="light"></head>
<body style="font-family:Segoe UI,Arial,sans-serif;color:#1b1f24;background:#ffffff;font-size:14px">
<p>Olá,</p>
<p>Panorama das licitações de desenvolvimento de sistemas para a {e(meta['empresa'])}, com sessão entre
<b>{e(meta['inicio'])}</b> e <b>{e(meta['fim'])}</b>. Fonte: PNCP.</p>
<p><b>Números</b></p>
<ul>
<li><b>{len(todas)}</b> licitações encontradas com valor de referência até {e(brl(meta['valor_maximo']) if meta.get('valor_maximo') else 'sem teto')};
<b>{len(itens)}</b> selecionadas como oportunidade, somando <b>{e(brl(sum(r['_valor'] for r in itens)))}</b>.</li>
{linha("Alta", "exclusivas ME/EPP ou valor compatível com o capital social")}
{linha("Média", "até 30x o capital: conferir exigência de capital mínimo")}
{linha("Baixa", "valor alto para o capital: conferir capital mínimo e atestados")}
<li>{exclusivas} exclusivas para ME/EPP.</li>
</ul>
<p><b>Prazos</b></p>
<ul>
<li>{prox7} fecham o recebimento de propostas nos próximos 7 dias{f" (a primeira em {e(fmt_sessao(proxima.isoformat()))})" if proxima else ""}.</li>
<li>Por mês: {e(meses_txt)}.</li>
</ul>
<p><b>Onde</b>: {e(ufs)}.</p>
<p><b>Destaques</b> (maiores valores com chance Alta)</p>
<ul>{li_dest}</ul>
<p>A planilha em anexo tem duas abas: <b>Top {len(itens)}</b>, com as oportunidades selecionadas em ordem de prioridade,
e <b>Todas ({len(todas)})</b>, com todas as licitações do período (valores, datas de abertura e fechamento das propostas,
itens e link do edital).</p>
<p style="font-size:12px;color:#5f6873">Ficaram de fora revendas de licenças de fabricantes, pesquisas de preço, serviços
fora do escopo de desenvolvimento e duplicatas. A classificação é automática, por palavras-chave: antes de decidir, confira no
edital a habilitação (capital mínimo, atestados técnicos) e o modelo de proposta.<br>Gerado em {e(meta['gerado_em'])}.</p>
</body></html>"""


def montar_email(destinos: list[str], assunto: str, corpo: str, anexo: Path, remetente: str | None = None) -> EmailMessage:
    msg = EmailMessage()
    if remetente:
        msg["From"] = formataddr(("Fassoli · Licitações", remetente))
        msg["Message-ID"] = make_msgid(domain=remetente.split("@")[-1])
    msg["To"] = ", ".join(destinos)
    msg["Subject"] = assunto
    msg["Date"] = formatdate(localtime=True)
    msg.set_content("Este e-mail tem uma tabela em HTML. Abra em um leitor de e-mail com HTML.")
    msg.add_alternative(corpo, subtype="html")
    msg.add_attachment(anexo.read_bytes(), maintype="application",
                       subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename=anexo.name)
    return msg


def salvar_eml(destinos: list[str], assunto: str, corpo: str, anexo: Path, destino: Path) -> Path:
    msg = montar_email(destinos, assunto, corpo, anexo)
    msg["X-Unsent"] = "1"  # abre como rascunho pronto para enviar no Outlook
    destino.write_bytes(bytes(msg))
    return destino


# ---------------------------------------------------------------------------
# Envio pelo do-not-reply (SMTP) — mesmo padrão do alerts-follow-up-back:
# credenciais SMTP_* num arquivo .env fora do Git; variáveis de ambiente têm prioridade.
# ---------------------------------------------------------------------------

def carregar_env(caminho: Path) -> dict:
    """Parser mínimo de .env (linhas CHAVE=VALOR). Arquivo ausente -> {}."""
    dados = {}
    try:
        for linha in caminho.read_text(encoding="utf-8").splitlines():
            linha = linha.strip()
            if not linha or linha.startswith("#") or "=" not in linha:
                continue
            k, _, v = linha.partition("=")
            dados[k.strip()] = v.strip().strip('"').strip("'")
    except FileNotFoundError:
        pass
    return dados


def config_smtp(caminho_env: Path) -> dict | None:
    env = carregar_env(caminho_env)
    cfg = lambda k, d=None: os.environ.get(k, env.get(k, d))  # noqa: E731
    user, senha = cfg("SMTP_USER"), cfg("SMTP_PASSWORD")
    if not user or not senha:
        return None
    return {"host": cfg("SMTP_HOST", "smtp.hostinger.com"), "port": int(cfg("SMTP_PORT", "587")),
            "user": user, "senha": senha, "remetente": cfg("SMTP_FROM_EMAIL", user),
            "ssl": str(cfg("SMTP_SECURE", "false")).strip().lower() in ("1", "true", "yes", "ssl")}


def enviar_smtp(cfg: dict, destinos: list[str], assunto: str, corpo: str, anexo: Path) -> None:
    msg = montar_email(destinos, assunto, corpo, anexo, remetente=cfg["remetente"])
    print(f"Conectando em {cfg['host']}:{cfg['port']} como {cfg['remetente']} ({'SSL' if cfg['ssl'] else 'STARTTLS'})...")
    srv = (smtplib.SMTP_SSL(cfg["host"], cfg["port"], timeout=30) if cfg["ssl"]
           else smtplib.SMTP(cfg["host"], cfg["port"], timeout=30))
    try:
        srv.ehlo()
        if not cfg["ssl"]:
            srv.starttls()
            srv.ehlo()
        srv.login(cfg["user"], cfg["senha"])
        srv.send_message(msg, from_addr=cfg["remetente"], to_addrs=destinos)
    finally:
        try:
            srv.quit()
        except Exception:  # noqa: BLE001
            pass


def outlook_tem_conta() -> bool:
    """Confere no registro, sem abrir o Outlook, se o perfil padrão tem alguma conta de e-mail."""
    try:
        import winreg
        base = r"Software\Microsoft\Office\16.0\Outlook\Profiles"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, base) as k:
            perfis = [winreg.EnumKey(k, i) for i in range(winreg.QueryInfoKey(k)[0])]
        for p in perfis:
            try:
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, rf"{base}\{p}\9375CFF0413111d3B88A00104B2A6676") as k:
                    if winreg.QueryInfoKey(k)[0] > 0:
                        return True
            except OSError:
                continue
    except OSError:
        pass
    return False


def enviar_outlook(destinos: list[str], assunto: str, corpo_p: Path, anexo: Path) -> None:
    """Envia pela conta já configurada no Outlook clássico (sem senha no script)."""
    script = r"""
param($Para, $Assunto, $Corpo, $Anexo)
$ol = New-Object -ComObject Outlook.Application
$m = $ol.CreateItem(0)
$m.To = $Para
$m.Subject = $Assunto
$m.HTMLBody = [IO.File]::ReadAllText($Corpo, [Text.Encoding]::UTF8)
[void]$m.Attachments.Add($Anexo)
$m.Send()
"""
    ps1 = corpo_p.with_name("_enviar_outlook.ps1")
    ps1.write_text(script, encoding="utf-8-sig")
    subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ps1),
                    "-Para", "; ".join(destinos), "-Assunto", assunto, "-Corpo", str(corpo_p), "-Anexo", str(anexo)],
                   check=True, timeout=180)


def main():
    ap = argparse.ArgumentParser(description="Top oportunidades de licitação + e-mail")
    ap.add_argument("arquivo", nargs="?", help="JSON do scraper (padrão: o mais recente em saida/)")
    ap.add_argument("--top", type=int, default=50)
    ap.add_argument("--capital-social", type=float, default=10_000.0)
    ap.add_argument("--empresa", default="Fassoli Desenvolvimento e Análise de Software")
    ap.add_argument("--email", action="append", default=[], help="destinatário (pode repetir)")
    ap.add_argument("--enviar", action="store_true", help="envia pelo Outlook clássico; sem conta lá, só gera o rascunho")
    ap.add_argument("--abrir", action="store_true", help="abre o rascunho .eml ao terminar")
    ap.add_argument("--smtp-env", help="arquivo .env com SMTP_* (padrão: .env na pasta do projeto)")
    ap.add_argument("--valor-maximo", type=float, default=VALOR_MAXIMO_PADRAO,
                    help="descarta valor de referência acima disso (padrão 2 milhões; 0 = sem teto)")
    ap.add_argument("--resumo", action="store_true",
                    help="e-mail só com o panorama (sem tabela); anexa uma planilha com as abas do top e de todas")
    ap.add_argument("--anexo", choices=["todas", "top"], default="todas",
                    help="anexar a planilha com TODAS as oportunidades da semana (padrão) ou só a do top N")
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")

    origem = Path(args.arquivo) if args.arquivo else mais_recente()
    regs = json.loads(origem.read_text(encoding="utf-8"))
    m = re.search(r"_(\d{12})_(\d{12})", origem.stem)
    ini, fim = ((datetime.strptime(m.group(1), "%Y%m%d%H%M"), datetime.strptime(m.group(2), "%Y%m%d%H%M"))
                if m else (None, None))
    meta = {"empresa": args.empresa,
            "inicio": f"{ini:%d/%m/%Y %Hh}" if ini else "?", "fim": f"{fim:%d/%m/%Y %Hh}" if fim else "?",
            "valor_maximo": args.valor_maximo,
            "gerado_em": f"{datetime.now():%d/%m/%Y %H:%M}"}

    itens, mot = selecionar(regs, args.top, args.capital_social, valor_maximo=args.valor_maximo)
    print(f"Analisadas {mot['total_analisado']}: chance alta {mot['grupo_a']}, média {mot['grupo_b']}, baixa {mot['grupo_c']}")
    print(f"Fora: {mot['encerradas']} encerradas, {mot['acima_teto']} acima do teto, {mot['balizamento']} pesquisas de preço, {mot['revenda']} revendas de licença, "
          f"{mot['fora_escopo']} fora do escopo, {mot['duplicadas']} duplicadas, {mot['baixa_aderencia']} de aderência baixa")
    print(f"Selecionadas: {len(itens)}")

    sufixo = origem.stem.replace("licitacoes_dev_sistemas_", "")
    xlsx_top = salvar_xlsx(itens, SAIDA / f"top{args.top}_oportunidades_{sufixo}.xlsx")
    todas = [r for r in regs if dentro_do_teto(r, args.valor_maximo)]
    if args.resumo:
        xlsx = salvar_xlsx(itens, SAIDA / f"oportunidades_{sufixo}.xlsx", todas=todas)
    elif args.anexo == "todas":
        # planilha completa no formato do scraper, já com o teto de valor aplicado
        xlsx = salvar_planilha(todas, SAIDA / f"todas_oportunidades_{sufixo}.xlsx")
        meta["anexo_texto"] = (f"A planilha em anexo traz todas as {len(todas)} oportunidades encontradas no período "
                               "(relevância, aderência, valores, datas, itens e link do edital de cada uma).")
    else:
        xlsx = xlsx_top
        meta["anexo_texto"] = f"A planilha em anexo traz as mesmas {len(itens)} licitações, com número do processo e link do edital."
    corpo = corpo_resumo(itens, todas, meta) if args.resumo else corpo_html(itens, meta)
    corpo_p = SAIDA / f"top{args.top}_oportunidades_{sufixo}.html"
    corpo_p.write_text(corpo, encoding="utf-8")
    assunto = (f"{'Panorama: ' if args.resumo else 'Top '}{len(itens)} oportunidades de licitação · "
               f"sessões de {meta['inicio']} a {meta['fim']}")
    print(f"Planilha do top: {xlsx_top}\nTabela (HTML): {corpo_p}\nAnexo do e-mail: {xlsx}")

    if args.email:
        eml = salvar_eml(args.email, assunto, corpo, xlsx, SAIDA / f"email_{'resumo' if args.resumo else f'top{args.top}'}_{sufixo}.eml")
        print(f"Rascunho do e-mail: {eml}")
        if args.enviar:
            caminho_env = Path(args.smtp_env or os.environ.get("LICITACOES_ENV_PATH") or BASE / ".env")
            smtp = config_smtp(caminho_env)
            if smtp:
                enviar_smtp(smtp, args.email, assunto, corpo, xlsx)
                print(f"E-mail ENVIADO por {smtp['remetente']} para: {', '.join(args.email)}")
            elif outlook_tem_conta():
                enviar_outlook(args.email, assunto, corpo_p, xlsx)
                print(f"E-mail ENVIADO pelo Outlook para: {', '.join(args.email)}")
            else:
                print(f"Sem SMTP_USER/SMTP_PASSWORD em {caminho_env} e sem conta no Outlook: e-mail NÃO enviado.\n"
                      "Crie o .env (veja o README) ou envie o rascunho .eml manualmente.")
        if args.abrir:
            os.startfile(eml)


if __name__ == "__main__":
    main()
