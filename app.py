#!/usr/bin/env python3
"""
Painel local de licitações com "Preparar participação".

    python app.py            -> abre http://127.0.0.1:8765 no navegador

O que o botão "Preparar participação" faz para uma licitação:
  1. baixa o edital e os anexos publicados no PNCP (PDFs e ZIPs) para participacoes/<pasta>/edital
  2. lê os PDFs e monta um resumo com trechos sobre habilitação, capital, atestados,
     prazos, ME/EPP e riscos de desclassificação (com o número da página)
  3. gera um rascunho editável da proposta comercial com os dados da empresa escolhida
     e os itens da licitação (você preenche os preços e salva em PDF)
  4. monta o checklist de documentos da empresa x data da sessão
  5. registra a empresa e a etapa (Analisar -> Preparando -> Enviada -> ...)

O ENVIO da proposta continua sendo feito por uma pessoa, na plataforma do órgão,
com o login e o certificado digital da empresa.

Regra do grupo: cada licitação recebe proposta de UMA empresa só. O servidor recusa
atribuir uma segunda empresa à mesma licitação (propostas coordenadas de empresas
do mesmo grupo na mesma disputa configuram fraude, Lei 14.133 art. 337-F).
"""
from __future__ import annotations

import html
import io
import json
import os
import re
import sys
import threading
import unicodedata
import webbrowser
import zipfile
from datetime import date, datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import unquote, urlparse

import requests

BASE = Path(__file__).resolve().parent
SAIDA = BASE / "saida"
PARTIC = BASE / "participacoes"
ESTADO_P = PARTIC / "estado.json"
EMPRESAS_P = BASE / "empresas.json"
PORTA = 8765

API_ARQUIVOS = "https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}/compras/{ano}/{seq}/arquivos"
API_ITENS = "https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}/compras/{ano}/{seq}/itens"
MAX_ARQUIVO = 60 * 1024 * 1024  # 60 MB

ETAPAS = ["Analisar", "Preparando", "Proposta enviada", "Em disputa", "Ganha", "Perdida", "Descartada"]
_lock = threading.Lock()
HTTP = requests.Session()
HTTP.headers.update({"User-Agent": "licitacoes-painel-local/1.0"})


# ---------------------------------------------------------------------------
# Dados locais
# ---------------------------------------------------------------------------

def carregar_empresas() -> list[dict]:
    """Só as empresas com "ativa": true (ausente = ativa)."""
    if not EMPRESAS_P.exists():  # primeiro uso após clonar: cria a partir do modelo
        modelo = BASE / "empresas.exemplo.json"
        EMPRESAS_P.write_text(modelo.read_text(encoding="utf-8"), encoding="utf-8")
        print(f"Criei {EMPRESAS_P.name} a partir do modelo. Preencha os campos PREENCHER.")
    todas = json.loads(EMPRESAS_P.read_text(encoding="utf-8"))["empresas"]
    return [x for x in todas if x.get("ativa", True)]


def carregar_estado() -> dict:
    if ESTADO_P.exists():
        return json.loads(ESTADO_P.read_text(encoding="utf-8"))
    return {}


def salvar_estado(est: dict) -> None:
    PARTIC.mkdir(exist_ok=True)
    tmp = ESTADO_P.with_suffix(".tmp")
    tmp.write_text(json.dumps(est, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(ESTADO_P)


def licitacoes_atuais() -> dict[str, dict]:
    """Resultado mais recente do scraper, indexado pelo ID do PNCP."""
    arqs = sorted(SAIDA.glob("licitacoes_dev_sistemas_*.json"), key=lambda p: p.stat().st_mtime)
    if not arqs:
        return {}
    return {r["id_pncp"]: r for r in json.loads(arqs[-1].read_text(encoding="utf-8"))}


def separar_id(id_pncp: str) -> tuple[str, int, int]:
    # formato: CNPJ-1-SEQUENCIAL/ANO  (ex.: 30635775000102-1-000005/2026)
    m = re.fullmatch(r"(\d{14})-\d+-(\d+)/(\d{4})", id_pncp)
    if not m:
        raise ValueError(f"ID PNCP inválido: {id_pncp}")
    return m.group(1), int(m.group(3)), int(m.group(2))


def slug(txt: str, n: int = 60) -> str:
    txt = unicodedata.normalize("NFKD", txt or "").encode("ascii", "ignore").decode()
    txt = re.sub(r"[^A-Za-z0-9._-]+", "_", txt).strip("_")
    return txt[:n] or "arquivo"


def norm(txt: str) -> str:
    txt = unicodedata.normalize("NFKD", txt or "").encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", txt.lower())


# ---------------------------------------------------------------------------
# 1) Download do edital
# ---------------------------------------------------------------------------

def baixar_arquivos(cnpj: str, ano: int, seq: int, destino: Path) -> list[dict]:
    destino.mkdir(parents=True, exist_ok=True)
    r = HTTP.get(API_ARQUIVOS.format(cnpj=cnpj, ano=ano, seq=seq), timeout=60)
    lista = r.json() if r.status_code == 200 and r.content else []
    baixados = []
    for doc in lista:
        if not doc.get("statusAtivo", True):
            continue
        titulo = doc.get("titulo") or f"documento_{doc.get('sequencialDocumento')}"
        url = doc.get("url") or doc.get("uri")
        try:
            resp = HTTP.get(url, timeout=120, stream=True)
            resp.raise_for_status()
            dados = io.BytesIO()
            for bloco in resp.iter_content(1 << 16):
                dados.write(bloco)
                if dados.tell() > MAX_ARQUIVO:
                    raise ValueError("arquivo maior que 60 MB")
            conteudo = dados.getvalue()
        except Exception as e:  # noqa: BLE001
            baixados.append({"titulo": titulo, "tipo": doc.get("tipoDocumentoNome"), "erro": str(e)})
            continue

        nome = f"{doc.get('sequencialDocumento', 0):02d}_{slug(Path(titulo).stem)}"
        if conteudo[:4] == b"%PDF":
            caminho = destino / f"{nome}.pdf"
            caminho.write_bytes(conteudo)
            baixados.append({"titulo": titulo, "tipo": doc.get("tipoDocumentoNome"), "arquivo": caminho.name})
        elif conteudo[:2] == b"PK":
            # ZIP: extrai só PDFs, com nome saneado (sem caminhos), dentro da própria pasta
            caminho = destino / f"{nome}.zip"
            caminho.write_bytes(conteudo)
            item = {"titulo": titulo, "tipo": doc.get("tipoDocumentoNome"), "arquivo": caminho.name, "extraidos": []}
            try:
                with zipfile.ZipFile(io.BytesIO(conteudo)) as z:
                    for info in z.infolist():
                        if info.is_dir() or not info.filename.lower().endswith(".pdf") or info.file_size > MAX_ARQUIVO:
                            continue
                        alvo = destino / f"{nome}__{slug(Path(info.filename).stem)}.pdf"
                        alvo.write_bytes(z.read(info))
                        item["extraidos"].append(alvo.name)
            except zipfile.BadZipFile:
                item["erro"] = "ZIP corrompido"
            baixados.append(item)
        else:
            ext = Path(titulo).suffix.lower() if Path(titulo).suffix else ".bin"
            caminho = destino / f"{nome}{slug(ext, 8) if ext.startswith('.') else '.bin'}"
            caminho.write_bytes(conteudo)
            baixados.append({"titulo": titulo, "tipo": doc.get("tipoDocumentoNome"), "arquivo": caminho.name})
    return baixados


# ---------------------------------------------------------------------------
# 2) Resumo do edital (busca de trechos nos PDFs)
# ---------------------------------------------------------------------------

TOPICOS = {
    "Qualificação econômico-financeira (capital / patrimônio)": [
        r"capital social minimo", r"capital minimo", r"patrimonio liquido minimo", r"patrimonio liquido",
        r"indices? de liquidez|liquidez geral|solvencia geral", r"balanco patrimonial"],
    "Qualificação técnica (atestados e exigências)": [
        r"atestados? de capacidade tecnica", r"capacidade tecnica", r"visita tecnica", r"prova de conceito",
        r"\bamostra", r"certificac\w+ (iso|mps|cmmi)|\biso ?9001|\bmps\.?br|\bcmmi",
        r"profissional (de nivel superior|habilitado)|equipe tecnica minima"],
    "Habilitação fiscal e trabalhista": [
        r"regularidade fiscal", r"\bfgts\b", r"debitos trabalhistas|\bcndt\b", r"certidao negativa"],
    "Benefícios ME/EPP": [
        r"exclusiva(mente)? (para|a) (microempresas?|me/epp|mes? e epps?)", r"cota reservada",
        r"lei complementar (n.? ?)?123", r"empate ficto"],
    "Prazos, vigência e garantia": [
        r"prazo de (execucao|entrega|implantacao|vigencia)", r"vigencia do contrato", r"garantia (contratual|de execucao)",
        r"validade da proposta"],
    "Envio da proposta e disputa": [
        r"(www\.|https?://)\S+", r"modo de disputa", r"intervalo minimo", r"lances?",
        r"criterio de julgamento|menor preco|tecnica e preco"],
    "Riscos de desclassificação / inabilitação": [
        r"sera desclassificad\w*", r"sera inabilitad\w*", r"inexequ\w+", r"sob pena de"],
}
MAX_TRECHOS = 4


def extrair_paginas(pdf: Path, max_paginas: int = 200) -> list[str]:
    from pypdf import PdfReader
    try:
        leitor = PdfReader(str(pdf))
        return [(p.extract_text() or "") for p in leitor.pages[:max_paginas]]
    except Exception:  # noqa: BLE001  (PDF escaneado/corrompido)
        return []


def resumir(pdfs: list[Path]) -> tuple[dict, list[str]]:
    achados = {t: [] for t in TOPICOS}
    sem_texto = []
    for pdf in pdfs:
        paginas = extrair_paginas(pdf)
        if not any(p.strip() for p in paginas):
            sem_texto.append(pdf.name)
            continue
        for num, texto in enumerate(paginas, 1):
            plano = re.sub(r"\s+", " ", texto)
            base = norm(plano)  # mesma extensão de 'plano' na prática (acentos viram 1 char)
            for topico, padroes in TOPICOS.items():
                if len(achados[topico]) >= MAX_TRECHOS:
                    continue
                for pad in padroes:
                    m = re.search(pad, base)
                    if not m:
                        continue
                    ini, fim = max(0, m.start() - 220), min(len(plano), m.end() + 280)
                    trecho = plano[ini:fim].strip()
                    if any(trecho[:80] == a["trecho"][:80] for a in achados[topico]):
                        continue
                    achados[topico].append({"arquivo": pdf.name, "pagina": num, "trecho": trecho, "termo": m.group(0)})
                    break
    return achados, sem_texto


# ---------------------------------------------------------------------------
# 3) Itens, proposta e checklist
# ---------------------------------------------------------------------------

def buscar_itens(cnpj: str, ano: int, seq: int) -> list[dict]:
    itens, pagina = [], 1
    while pagina <= 10:
        r = HTTP.get(API_ITENS.format(cnpj=cnpj, ano=ano, seq=seq), params={"pagina": pagina, "tamanhoPagina": 100}, timeout=60)
        if r.status_code != 200 or not r.content:
            break
        lote = r.json()
        itens.extend(lote)
        if len(lote) < 100:
            break
        pagina += 1
    return itens


def brl(v) -> str:
    if v in (None, ""):
        return ""
    s = f"{float(v):,.2f}"
    return "R$ " + s.replace(",", "X").replace(".", ",").replace("X", ".")


def e(v) -> str:
    return html.escape(str(v if v is not None else ""))


def preenchido(v) -> bool:
    return bool(v) and "PREENCHER" not in str(v)


def checklist(emp: dict, lic: dict, achados: dict) -> list[dict]:
    sessao = (lic.get("data_sessao") or "")[:10]
    dia = date.fromisoformat(sessao) if sessao else date.today()
    linhas = []
    for d in emp.get("documentos", []):
        val = d.get("validade")
        if val is None:
            st, obs = "OK", "sem validade"
        elif not preenchido(val):
            st, obs = "PREENCHER", "informe a validade em empresas.json"
        else:
            try:
                v = date.fromisoformat(val)
                if v < dia:
                    st, obs = "VENCIDA", f"vence em {v:%d/%m/%Y}, antes da sessão"
                elif (v - dia).days <= 15:
                    st, obs = "ATENÇÃO", f"vence em {v:%d/%m/%Y}, logo após a sessão"
                else:
                    st, obs = "OK", f"válida até {v:%d/%m/%Y}"
            except ValueError:
                st, obs = "PREENCHER", f"data inválida: {val} (use AAAA-MM-DD)"
        linhas.append({"documento": d.get("nome"), "status": st, "obs": obs})

    # exigências que apareceram no edital e merecem conferência manual
    if achados.get("Qualificação técnica (atestados e exigências)"):
        tem = [a for a in emp.get("atestados_tecnicos", []) if preenchido(a.get("descricao"))]
        linhas.append({"documento": "Atestados de capacidade técnica compatíveis com o objeto",
                       "status": "CONFERIR" if tem else "FALTANDO",
                       "obs": f"{len(tem)} atestado(s) cadastrado(s); compare com o exigido no resumo"})
    if achados.get("Qualificação econômico-financeira (capital / patrimônio)"):
        linhas.append({"documento": f"Capital/patrimônio mínimo (empresa tem {brl(emp.get('capital_social'))})",
                       "status": "CONFERIR", "obs": f"10% do valor estimado = {brl((lic.get('valor_referencia') or 0) * 0.1)}"})
    return linhas


ESTILO_DOC = """
<style>
 :root{color-scheme:light} html{background:#fff}
 body{font:14px/1.5 Georgia,'Times New Roman',serif;color:#111;background:#fff;max-width:860px;margin:30px auto;padding:0 24px}
 h1{font-size:18px;text-align:center;margin:24px 0 4px} h2{font-size:15px;margin:22px 0 6px}
 .aviso{font:13px system-ui,sans-serif;background:#fff6db;border:1px solid #e8cf86;padding:10px 12px;border-radius:6px}
 table{width:100%;border-collapse:collapse;font-size:13px;margin:8px 0}
 th,td{border:1px solid #999;padding:5px 6px;vertical-align:top} th{background:#eee}
 td.num{text-align:right;white-space:nowrap} [contenteditable]{background:#fffbe6;outline:1px dashed #d9b84a}
 .ass{margin-top:60px;text-align:center} .meta{font:13px system-ui,sans-serif;color:#444}
 .ok{color:#1a7f4b;font-weight:bold} .bad{color:#b3261e;font-weight:bold} .warn{color:#9a6200;font-weight:bold}
 .trecho{font:13px system-ui,sans-serif;background:#f6f7f9;border-left:3px solid #1f5fbf;padding:6px 10px;margin:6px 0}
 a{color:#1f5fbf}
 @media print{.aviso,.noprint{display:none} [contenteditable]{background:none;outline:none} body{margin:0}}
</style>"""


def gerar_proposta(emp: dict, lic: dict, itens: list[dict]) -> str:
    linhas = []
    for i in itens:
        qtd = i.get("quantidade") or 0
        linhas.append(
            f"<tr><td>{e(i.get('numeroItem'))}</td><td>{e(i.get('descricao'))}</td><td>{e(i.get('unidadeMedida'))}</td>"
            f"<td class='num'>{qtd:g}</td><td class='num'>{e(brl(i.get('valorUnitarioEstimado')) or '-')}</td>"
            f"<td class='num' contenteditable='true' data-qtd='{qtd}'></td><td class='num tot'></td></tr>")
    hoje = datetime.now().strftime("%d/%m/%Y")
    campo = lambda v: e(v) if preenchido(v) else f"<span contenteditable='true'>{e(v or 'PREENCHER')}</span>"  # noqa: E731
    return f"""<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8">
<title>Proposta - {e(lic.get('orgao'))} - {e(lic.get('numero'))}</title>{ESTILO_DOC}</head><body>
<p class="aviso noprint">Rascunho gerado automaticamente. Clique nas áreas amarelas para editar e preencha o
<b>valor unitário proposto</b> de cada item (o total calcula sozinho). Confira o modelo de proposta exigido no
edital, que pode pedir campos a mais. Para salvar: Ctrl+P → "Salvar como PDF".</p>
<p><b>{e(emp.get('razao_social'))}</b><br>CNPJ: {e(emp.get('cnpj'))}<br>
{campo(emp.get('endereco'))} – {campo(emp.get('cidade_uf'))}<br>Tel.: {campo(emp.get('telefone'))} · E-mail: {campo(emp.get('email'))}</p>
<p>À<br><b>{e(lic.get('orgao'))}</b><br>{e(lic.get('unidade') or '')} – {e(lic.get('municipio') or '')}/{e(lic.get('uf') or '')}</p>
<h1>PROPOSTA COMERCIAL</h1>
<p class="meta" style="text-align:center">{e(lic.get('modalidade'))} nº {e(lic.get('numero'))} · Processo {e(lic.get('processo'))}
 · Sessão: {e((lic.get('data_sessao') or '').replace('T', ' ')[:16])}</p>
<h2>1. Objeto</h2><p>{e(lic.get('objeto'))}</p>
<h2>2. Preços</h2>
<table id="itens"><thead><tr><th>Item</th><th>Descrição</th><th>Unid.</th><th>Qtd.</th><th>Valor unit. estimado (órgão)</th>
<th>Valor unit. proposto</th><th>Valor total</th></tr></thead><tbody>{''.join(linhas) or '<tr><td colspan=7>Itens não informados no PNCP: copie do edital.</td></tr>'}</tbody>
<tfoot><tr><th colspan="6" style="text-align:right">VALOR GLOBAL DA PROPOSTA</th><th class="num" id="global">R$ 0,00</th></tr></tfoot></table>
<p>Valor global por extenso: <span contenteditable="true">PREENCHER</span></p>
<h2>3. Condições</h2>
<p>Validade da proposta: <span contenteditable="true">60 (sessenta) dias</span> a contar da data de abertura da sessão.<br>
Prazo de execução/implantação: <span contenteditable="true">conforme Termo de Referência</span>.<br>
Nos preços propostos estão incluídos todos os custos diretos e indiretos, tributos, encargos sociais e trabalhistas,
e demais despesas necessárias à execução do objeto.</p>
<h2>4. Dados bancários</h2><p>{campo(emp.get('dados_bancarios'))}</p>
<h2>5. Declarações</h2>
<p contenteditable="true">Declaramos que conhecemos e aceitamos todas as condições do edital e seus anexos, e que esta proposta
atende integralmente às especificações do Termo de Referência. (Ajuste conforme as declarações exigidas no edital.)</p>
<p style="margin-top:28px">{campo(emp.get('cidade_uf'))}, {hoje}.</p>
<div class="ass">______________________________________<br>{campo(emp.get('representante_legal'))}<br>
{e(emp.get('cargo_representante'))} – {e(emp.get('razao_social'))}</div>
<script>
const fmt=v=>v.toLocaleString('pt-BR',{{style:'currency',currency:'BRL'}});
const num=s=>parseFloat(String(s).replace(/[^0-9,.-]/g,'').replace(/\\./g,'').replace(',','.'))||0;
function calc(){{let g=0;document.querySelectorAll('#itens tbody tr').forEach(tr=>{{const c=tr.querySelector('[data-qtd]');if(!c)return;
const t=num(c.textContent)*parseFloat(c.dataset.qtd||0);tr.querySelector('.tot').textContent=t?fmt(t):'';g+=t;}});
document.getElementById('global').textContent=fmt(g);}}
document.addEventListener('input',calc);calc();
</script></body></html>"""


def gerar_dossie(emp: dict, lic: dict, arquivos: list[dict], achados: dict, sem_texto: list[str],
                 cklist: list[dict], pasta_rel: str, plataforma_url: str | None) -> str:
    cls = {"OK": "ok", "VENCIDA": "bad", "FALTANDO": "bad", "ATENÇÃO": "warn", "CONFERIR": "warn", "PREENCHER": "warn"}
    arq_html = []
    for a in arquivos:
        if a.get("erro"):
            arq_html.append(f"<li>{e(a['titulo'])} – <span class='bad'>erro: {e(a['erro'])}</span></li>")
            continue
        extra = "".join(f"<li><a href='edital/{e(x)}' target='_blank'>{e(x)}</a></li>" for x in a.get("extraidos", []))
        arq_html.append(f"<li><a href='edital/{e(a['arquivo'])}' target='_blank'>{e(a['titulo'])}</a> "
                        f"<span class='meta'>({e(a.get('tipo') or '')})</span>{f'<ul>{extra}</ul>' if extra else ''}</li>")
    res_html = []
    for topico, lista in achados.items():
        if not lista:
            res_html.append(f"<h2>{e(topico)}</h2><p class='meta'>Nada encontrado automaticamente.</p>")
            continue
        trechos = "".join(f"<div class='trecho'>…{e(t['trecho'])}…<br><span class='meta'>{e(t['arquivo'])}, pág. {t['pagina']}</span></div>"
                          for t in lista)
        res_html.append(f"<h2>{e(topico)}</h2>{trechos}")
    ck_html = "".join(f"<tr><td>{e(c['documento'])}</td><td class='{cls.get(c['status'], '')}'>{e(c['status'])}</td><td>{e(c['obs'])}</td></tr>"
                      for c in cklist)
    aviso_scan = (f"<p class='aviso'>Sem texto pesquisável (provavelmente escaneado): {e(', '.join(sem_texto))}. "
                  f"Leia esses arquivos manualmente.</p>") if sem_texto else ""
    plat = (f"<a href='{e(plataforma_url)}' target='_blank' rel='noopener'>Abrir no sistema de origem</a> · ") if plataforma_url else ""
    return f"""<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8">
<title>Dossiê - {e(lic.get('orgao'))} - {e(lic.get('numero'))}</title>{ESTILO_DOC}</head><body>
<p class="meta"><a href="/">← voltar ao painel</a></p>
<h1 style="text-align:left">Dossiê de participação</h1>
<p><b>{e(lic.get('objeto'))}</b></p>
<p class="meta">{e(lic.get('orgao'))} · {e(lic.get('municipio') or '')}/{e(lic.get('uf') or '')} · {e(lic.get('modalidade'))} nº {e(lic.get('numero'))}<br>
Sessão: <b>{e((lic.get('data_sessao') or '').replace('T', ' ')[:16])}</b> · Valor de referência: {e(brl(lic.get('valor_referencia')) or 'sigiloso')}
 · Plataforma: {e(lic.get('plataforma') or '-')}<br>
Empresa que vai participar: <b>{e(emp.get('razao_social'))}</b> ({e(emp.get('cnpj'))})</p>
<p>{plat}<a href="{e(lic.get('link_pncp'))}" target="_blank" rel="noopener">Edital no PNCP</a> ·
<a href="proposta_{e(emp['id'])}.html" target="_blank"><b>Abrir rascunho da proposta</b></a></p>
<p class="aviso">Resumo automático por busca de palavras: ele aponta onde olhar, mas não substitui a leitura do edital,
principalmente das seções de habilitação e do modelo de proposta. O envio é feito por vocês na plataforma do órgão.</p>
<h2>Próximos passos</h2>
<ol><li>Ler o resumo abaixo e decidir se vale participar.</li>
<li>Resolver os itens VENCIDA / FALTANDO / CONFERIR do checklist.</li>
<li>Preencher os preços no rascunho da proposta e salvar em PDF (Ctrl+P).</li>
<li>Entrar na plataforma ({e(lic.get('plataforma') or 'ver edital')}) com o login/certificado da empresa, anexar a proposta e os documentos e enviar antes de
{e((lic.get('data_sessao') or '').replace('T', ' ')[:16])}.</li>
<li>Marcar a etapa "Proposta enviada" no painel.</li></ol>
<h2>Checklist de documentos ({e(emp.get('razao_social'))})</h2>
<table><thead><tr><th>Documento</th><th>Status</th><th>Observação</th></tr></thead><tbody>{ck_html}</tbody></table>
<h2>Arquivos do edital</h2>{aviso_scan}<ul>{''.join(arq_html) or '<li>Nenhum arquivo publicado no PNCP.</li>'}</ul>
<p class="meta">Pasta no computador: {e(pasta_rel)}</p>
<h1 style="text-align:left;margin-top:34px">Resumo do edital</h1>{''.join(res_html)}
</body></html>"""


def preparar(id_pncp: str, empresa_id: str) -> dict:
    lic = licitacoes_atuais().get(id_pncp)
    if not lic:
        raise ValueError("Licitação não encontrada no resultado mais recente do scraper.")
    emp = next((x for x in carregar_empresas() if x["id"] == empresa_id), None)
    if not emp:
        raise ValueError(f"Empresa '{empresa_id}' não existe em empresas.json.")
    cnpj, ano, seq = separar_id(id_pncp)

    nome_pasta = slug(f"{(lic.get('data_sessao') or '')[:10]}_{lic.get('uf')}_{lic.get('municipio') or ''}_{lic.get('numero') or seq}", 90)
    pasta = PARTIC / nome_pasta
    arquivos = baixar_arquivos(cnpj, ano, seq, pasta / "edital")
    pdfs = sorted((pasta / "edital").glob("*.pdf"))
    achados, sem_texto = resumir(pdfs)
    itens = buscar_itens(cnpj, ano, seq)
    ck = checklist(emp, lic, achados)

    (pasta / f"proposta_{emp['id']}.html").write_text(gerar_proposta(emp, lic, itens), encoding="utf-8")
    (pasta / "index.html").write_text(
        gerar_dossie(emp, lic, arquivos, achados, sem_texto, ck, str(pasta), lic.get("link_sistema_origem")),
        encoding="utf-8")
    (pasta / "resumo.json").write_text(json.dumps(
        {"licitacao": lic, "empresa": emp["id"], "arquivos": arquivos, "resumo": achados, "checklist": ck,
         "gerado_em": datetime.now().isoformat(timespec="seconds")}, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"pasta": nome_pasta, "arquivos": len(arquivos), "pdfs": len(pdfs),
            "trechos": sum(len(v) for v in achados.values()), "url": f"/dossie/{nome_pasta}/index.html"}


# ---------------------------------------------------------------------------
# Servidor HTTP local
# ---------------------------------------------------------------------------

class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):  # log enxuto
        sys.stderr.write(f"[{datetime.now():%H:%M:%S}] {self.command} {self.path.split('?')[0]}\n")

    def _json(self, obj, status=200):
        corpo = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(corpo)))
        self.end_headers()
        self.wfile.write(corpo)

    def _arquivo(self, caminho: Path):
        tipos = {".html": "text/html; charset=utf-8", ".pdf": "application/pdf", ".json": "application/json",
                 ".zip": "application/zip"}
        dados = caminho.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", tipos.get(caminho.suffix.lower(), "application/octet-stream"))
        self.send_header("Content-Length", str(len(dados)))
        self.end_headers()
        self.wfile.write(dados)

    def do_GET(self):
        rota = unquote(urlparse(self.path).path)
        if rota in ("/", "/index.html"):
            painel = SAIDA / "painel.html"
            if not painel.exists():
                return self._json({"erro": "Rode primeiro: python scraper_licitacoes.py"}, 404)
            return self._arquivo(painel)
        if rota == "/api/estado":
            emps = [{"id": x["id"], "nome": x["razao_social"] if preenchido(x["razao_social"]) else x["id"]}
                    for x in carregar_empresas()]
            return self._json({"estado": carregar_estado(), "empresas": emps, "etapas": ETAPAS})
        if rota.startswith("/dossie/"):
            alvo = (PARTIC / rota[len("/dossie/"):]).resolve()
            if PARTIC.resolve() not in alvo.parents or not alvo.is_file():  # bloqueia ../
                return self._json({"erro": "não encontrado"}, 404)
            return self._arquivo(alvo)
        return self._json({"erro": "não encontrado"}, 404)

    def do_POST(self):
        # só aceita JSON: um site de fora não consegue enviar isso sem preflight CORS (que não liberamos)
        if not self.headers.get("Content-Type", "").startswith("application/json"):
            return self._json({"erro": "Content-Type deve ser application/json"}, 415)
        try:
            dados = json.loads(self.rfile.read(int(self.headers.get("Content-Length", 0))) or b"{}")
        except ValueError:
            return self._json({"erro": "JSON inválido"}, 400)
        rota = urlparse(self.path).path
        id_pncp, empresa = dados.get("id"), dados.get("empresa")

        if rota == "/api/atribuir":
            with _lock:
                est = carregar_estado()
                atual = est.get(id_pncp, {})
                if empresa and atual.get("empresa") and atual["empresa"] != empresa:
                    return self._json({"erro": (
                        f"Esta licitação já está com a empresa '{atual['empresa']}'. Cada licitação recebe proposta de "
                        "uma empresa só do grupo. Para trocar, primeiro remova a atual (selecione 'Nenhuma').")}, 409)
                if dados.get("etapa") and dados["etapa"] not in ETAPAS:
                    return self._json({"erro": "etapa inválida"}, 400)
                if "empresa" in dados:
                    atual["empresa"] = empresa or None
                if dados.get("etapa"):
                    atual["etapa"] = dados["etapa"]
                atual["atualizado"] = datetime.now().isoformat(timespec="seconds")
                est[id_pncp] = atual
                salvar_estado(est)
            return self._json({"ok": True, "registro": atual})

        if rota == "/api/preparar":
            with _lock:
                est = carregar_estado()
                atual = est.get(id_pncp, {})
                if atual.get("empresa") and atual["empresa"] != empresa:
                    return self._json({"erro": f"Licitação já atribuída à empresa '{atual['empresa']}'."}, 409)
            try:
                res = preparar(id_pncp, empresa)
            except Exception as ex:  # noqa: BLE001
                return self._json({"erro": str(ex)}, 400)
            with _lock:
                est = carregar_estado()
                reg = est.get(id_pncp, {})
                reg.update({"empresa": empresa, "pasta": res["pasta"],
                            "atualizado": datetime.now().isoformat(timespec="seconds")})
                if reg.get("etapa") in (None, "Analisar"):
                    reg["etapa"] = "Preparando"
                est[id_pncp] = reg
                salvar_estado(est)
            return self._json({"ok": True, **res, "registro": reg})

        if rota == "/api/abrir-pasta":
            reg = carregar_estado().get(id_pncp, {})
            pasta = (PARTIC / (reg.get("pasta") or "")).resolve()
            if reg.get("pasta") and PARTIC.resolve() in pasta.parents and pasta.is_dir() and hasattr(os, "startfile"):
                os.startfile(pasta)  # abre no Explorer
                return self._json({"ok": True})
            return self._json({"erro": "pasta ainda não criada"}, 404)

        return self._json({"erro": "não encontrado"}, 404)


def main():
    sys.stdout.reconfigure(line_buffering=True, encoding="utf-8")
    sys.stderr.reconfigure(line_buffering=True, encoding="utf-8")
    PARTIC.mkdir(exist_ok=True)
    srv = ThreadingHTTPServer(("127.0.0.1", PORTA), Handler)
    url = f"http://127.0.0.1:{PORTA}/"
    print(f"Painel rodando em {url}  (Ctrl+C para parar)")
    if "--sem-navegador" not in sys.argv:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\nEncerrado.")


if __name__ == "__main__":
    main()
