#!/usr/bin/env python3
"""
Coletor de licitações (Brasil inteiro) focado em DESENVOLVIMENTO DE SISTEMAS.

Fonte: PNCP - Portal Nacional de Contratações Públicas (Lei 14.133/2021), que
centraliza as publicações de todos os entes (federal, estadual, municipal) e
recebe dados dos principais portais (Compras.gov, BLL, Portal de Compras
Públicas, Licitanet, BNC, IPM etc.).

Fluxo:
  1. Baixa todas as contratações com recebimento de propostas em aberto
     (endpoint /v1/contratacoes/proposta) para as modalidades escolhidas.
  2. Mantém só as que têm a sessão (encerramento das propostas / início da
     disputa) dentro da janela pedida.
  3. Classifica por relevância para desenvolvimento de sistemas (TIC) usando
     o objeto da compra + itens (descrição e categoria) da contratação.
  4. Exporta CSV, JSON e XLSX.

Uso:
  python scraper_licitacoes.py                       # janela padrão: hoje 10h -> domingo 22h
  python scraper_licitacoes.py --inicio "2026-11-23 10:00" --fim "2026-11-29 22:00"
  python scraper_licitacoes.py --uf SP --uf MG        # filtra UFs
  python scraper_licitacoes.py --so-alta              # só desenvolvimento explícito (sem licença/locação de software)
"""
from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta
from pathlib import Path

import requests

API_CONSULTA = "https://pncp.gov.br/api/consulta/v1/contratacoes/proposta"
API_ITENS = "https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj}/compras/{ano}/{seq}/itens"
LINK_EDITAL = "https://pncp.gov.br/app/editais/{cnpj}/{ano}/{seq}"

# Modalidades PNCP (códigos oficiais). 1=Leilão eletrônico é venda de bens, fica de fora.
MODALIDADES = {
    4: "Concorrência - Eletrônica",
    5: "Concorrência - Presencial",
    6: "Pregão - Eletrônico",
    7: "Pregão - Presencial",
    8: "Dispensa de Licitação",
    12: "Credenciamento",
}
MODALIDADES_PADRAO = [4, 5, 6, 7, 8]

# Perfil padrão da empresa licitante (ajuste aqui ou via --porte / --capital-social)
EMPRESA_PADRAO = {"porte": "ME", "capital": 10_000.00}  # Fassoli Desenvolvimento e Análise de Software
TODAS_UFS = ["AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO", "MA", "MG", "MS", "MT", "PA", "PB", "PE",
             "PI", "PR", "RJ", "RN", "RO", "RR", "RS", "SC", "SE", "SP", "TO"]
VALOR_MAXIMO_PADRAO = 2_000_000.00  # acima disso ainda não vale a pena para o porte da empresa

SITUACOES_IGNORADAS = {"Revogada", "Anulada", "Suspensa"}

# ---------------------------------------------------------------------------
# Classificação
# ---------------------------------------------------------------------------

def norm(txt: str | None) -> str:
    """minúsculas, sem acento, espaços normalizados."""
    if not txt:
        return ""
    txt = unicodedata.normalize("NFKD", txt).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", txt.lower())


# Termos removidos ANTES de procurar "sistema"/"software" (falsos positivos clássicos)
RUIDO = [
    r"sistema de registro de precos?", r"\bsrp\b", r"sistema s\b",
    r"sistema (unico|unificado) de saude", r"\bsus\b",
    r"sistemas? (de|para) (som|sonorizacao|audio|iluminacao|energia|ar condicionado|climatizacao|"
    r"refrigeracao|abastecimento|esgot\w*|drenagem|agua|irrigacao|incendio|combate a incendio|"
    r"alarme|cftv|videomonitoramento|monitoramento por cameras|seguranca eletronica|"
    r"aterramento|spda|protecao contra descargas|fotovoltaico|solar|freio|freios|hidraulico|"
    r"viario|tratamento|filtragem|exaustao|ventilacao|gas|gases|telefonia|pabx|radio\w*|"
    r"sinalizacao|construtivo|estrutural|modular|eletrico|eletrica|tubulacao|osmose)\w*",
    r"sistemas? (fotovoltaico|solar|construtivo|hidraulico|eletrico|modular|viario)\w*",
    r"sistema (nervoso|respiratorio|digestivo|imune|circulatorio|urinario)",
    r"sistema prisional", r"sistema socioeducativo", r"sistema de ensino",
    r"mao de obra",  # "alocação de mão de obra" não é obra civil
    r"sistemas? (de producao|produtivos?|agroflorest\w*|agricol\w*|de cultivo)",
]
RUIDO_RE = re.compile("|".join(RUIDO))

# Alvos inequivocamente de software
_SW = (r"(sistemas?|softwares?|aplicativos?|apps?|portal|portais|sites?|websites?|paginas? web|"
       r"programas? de computador|solucao (informatizada|tecnologica|digital|de software|web)|"
       r"plataformas? (digital|digitais|web|online|tecnologica)|aplicacao (web|movel|mobile))\b")
_SEP = r"[\s,;/()-]+"

# Peso 10: desenvolvimento explícito de software
FORTES = [
    # "desenvolvimento/desenvolver" + até 8 palavras + alvo de software
    # ex. "desenvolvimento, atualização, manutenção e hospedagem do Portal"
    r"\b(desenvolvimento|desenvolver)(?:" + _SEP + r"[\w/]+){0,12}?" + _SEP + _SW,
    r"fabrica de (software|sistemas|projetos)",
    r"pontos? de funcao", r"\bunidades? de servico tecnico\b", r"\bust\b",
    r"manutencao (evolutiva|corretiva e evolutiva|adaptativa|corretiva, adaptativa)",
    r"sustentacao (de|dos|do|da) (sistemas?|softwares?|aplicac\w*|aplicativos?|solucao)",
    r"(desenvolvimento|engenharia) (web|mobile|de software)",
    r"programacao de (sistemas?|software)",
    r"(criacao|elaboracao|implementacao) (de|do|da|de um|de uma|de novo|de nova) " + _SW,
    r"solucao (tecnologica|digital|de software) (sob medida|customizada|personalizada)",
    r"engenharia de software", r"\bsquads?\b", r"\bdevops\b", r"\bux/ui\b|\bui/ux\b",
    r"solucao inovadora|\bcpsi\b",
]

# Peso 3: software/TIC aplicada (licença, locação, implantação, SaaS)
MEDIOS = [
    r"\bsoftwares?\b", r"\bsistemas? (informatizad|integrad|de gestao|web|online|eletronic|"
    r"computacional|de informac|em nuvem|tecnolog)\w*",
    r"(licenca|licenciamento|locacao|cessao|subscricao|assinatura)( de)?( direitos?)?( de)?( uso)?( de| do| dos| da)? "
    r"(sistemas?|softwares?|programas?|solucao|plataforma)",
    r"implantacao (de|do|dos|da) (sistemas?|softwares?|solucao (informatizada|tecnologica)|plataforma)",
    r"\bsaas\b", r"software como servico", r"\berp\b", r"\bcrm\b",
    r"\baplicativos?\b", r"plataforma (digital|web|online|tecnologica|eletronica)",
    r"solucao (informatizada|tecnologica|digital|integrada de gestao|de tecnologia da informacao)",
    r"gestao (publica|municipal) integrada", r"conversao de dados", r"migracao de dados",
    r"\b(site|website|portal) (institucional|oficial|web|da transparencia|do cidadao)",
    r"hospedagem (de|do|da) (site|sistemas?|portal|aplica\w*|website)",
    r"inteligencia artificial", r"business intelligence",
]

# Peso 1: contexto genérico de TI (sozinho não classifica)
FRACOS = [
    r"tecnologia da informacao", r"\btic\b", r"\bti\b", r"\bnuvem\b|\bcloud\b",
    r"data ?center", r"banco de dados", r"\bbi\b",
]

# Indicam claramente que NÃO é desenvolvimento (só hardware/insumos/obras)
NEGATIVOS = [
    r"aquisicao de (computadores|notebooks?|microcomputadores|desktops?|impressoras?|tablets?|"
    r"monitores|equipamentos|suprimentos|perifericos|materia\w*|veiculos?|bens)",
    r"\btoner\b|\bcartuchos?\b", r"material de (informatica|consumo)", r"mobiliario",
    r"manutencao (preventiva e corretiva |preventiva |corretiva )?de (computadores|impressoras|equipamentos)",
    r"outsourcing de impressao|locacao de (impressoras|multifuncionais|equipamentos)",
    r"cabeamento estruturado", r"\bnobreaks?\b", r"link de (internet|dados)|acesso a internet",
    r"\bobras?\b|reforma|pavimentacao|engenharia civil", r"medicamentos?|reagentes?",
    r"impressao grafica|grafica", r"\bcursos? (de|para)\b",
]

FORTES_RE = [re.compile(p) for p in FORTES]
MEDIOS_RE = [re.compile(p) for p in MEDIOS]
FRACOS_RE = [re.compile(p) for p in FRACOS]
NEGATIVOS_RE = [re.compile(p) for p in NEGATIVOS]


def pontuar(texto: str) -> tuple[int, list[str], bool]:
    """Retorna (score, termos, tem_forte)."""
    t = RUIDO_RE.sub(" ", norm(texto))
    score, hits, forte = 0, [], False
    for peso, regras in ((10, FORTES_RE), (3, MEDIOS_RE), (1, FRACOS_RE), (-6, NEGATIVOS_RE)):
        for rx in regras:
            m = rx.search(t)
            if m:
                score += peso
                hits.append(("-" if peso < 0 else "") + m.group(0)[:80])
                forte = forte or peso == 10
    return score, hits, forte


def nivel(score: int, forte_no_objeto: bool) -> str:
    if forte_no_objeto and score >= 10:
        return "ALTA"
    if score >= 6:
        return "MEDIA"
    if score >= 4:
        return "BAIXA"
    return ""


# ---------------------------------------------------------------------------
# HTTP
# ---------------------------------------------------------------------------

SESSION = requests.Session()
SESSION.headers.update({"Accept": "application/json", "User-Agent": "licitacoes-tic-coletor/1.0"})


def get_json(url: str, params: dict | None = None, tentativas: int = 8):
    """GET com retry. Retorna (ok, dados). 429/5xx -> espera e tenta de novo."""
    espera = 3
    for i in range(tentativas):
        try:
            r = SESSION.get(url, params=params, timeout=90)
            if r.status_code == 204:
                return True, None
            if r.status_code == 200:
                return True, (r.json() if r.content else None)
            if r.status_code in (429, 500, 502, 503, 504):
                ra = r.headers.get("Retry-After")
                time.sleep(float(ra) if ra and ra.isdigit() else espera)
                espera = min(espera * 2, 60)
                continue
            print(f"  ! {r.status_code} em {url} {params}: {r.text[:200]}", file=sys.stderr)
            return False, None
        except (requests.RequestException, ValueError):
            time.sleep(espera)
            espera = min(espera * 2, 60)
    print(f"  ! desisti de {url} {params}", file=sys.stderr)
    return False, None


# ---------------------------------------------------------------------------
# Coleta
# ---------------------------------------------------------------------------

def coletar_modalidade(cod: int, data_final: str, ufs: list[str] | None, workers: int) -> list[dict]:
    base = {"dataFinal": data_final, "codigoModalidadeContratacao": cod, "tamanhoPagina": 50}
    alvos = [dict(base, uf=u) for u in ufs] if ufs else [base]
    out = []
    for params in alvos:
        ok, primeira = get_json(API_CONSULTA, dict(params, pagina=1))
        if not ok and "uf" not in params:
            # Consulta nacional pesada demais (ex.: pregão eletrônico em 2 meses): o PNCP estoura o
            # tempo. Divide por UF, que são consultas menores.
            print(f"  {MODALIDADES.get(cod, cod)}: consulta nacional falhou; dividindo por UF")
            out += coletar_modalidade(cod, data_final, TODAS_UFS, workers)
            continue
        if not primeira or not primeira.get("data"):
            continue
        total_pag, total_reg = primeira.get("totalPaginas", 1), primeira.get("totalRegistros") or 0
        lote = {c["numeroControlePNCP"]: c for c in primeira["data"]}
        rotulo = f"{MODALIDADES.get(cod, cod)}" + (f" [{params['uf']}]" if "uf" in params else "")
        print(f"  {rotulo}: {total_reg} registros / {total_pag} páginas")
        # A base muda enquanto paginamos (compras encerram e saem da lista, deslocando as
        # páginas), então fazemos varreduras repetidas e unimos por ID até cobrir o total.
        # No máximo 2 varreduras: a 2ª só se a 1ª ficou abaixo de 98% do total.
        for varredura in range(2):
            t0 = time.time()
            pendentes = list(range(1 if varredura else 2, total_pag + 1))
            for rodada in range(4):  # repescagem só de páginas com ERRO de rede/HTTP
                if not pendentes:
                    break
                falhas = []
                with ThreadPoolExecutor(max_workers=max(1, workers // (rodada + 1))) as ex:
                    futs = {ex.submit(get_json, API_CONSULTA, dict(params, pagina=p)): p for p in pendentes}
                    for n, f in enumerate(as_completed(futs), 1):
                        ok, d = f.result()
                        if not ok:
                            falhas.append(futs[f])
                        elif d and d.get("data"):
                            for c in d["data"]:
                                lote[c["numeroControlePNCP"]] = c
                        # página vazia = a lista encolheu (compras encerraram); não é erro
                        if n % 25 == 0:
                            print(f"    ... {n}/{len(pendentes)} páginas")
                pendentes = falhas
                if pendentes:
                    print(f"    repescagem de {len(pendentes)} páginas com erro...")
                    time.sleep(10 * (rodada + 1))
            if pendentes:
                print(f"  !! {rotulo}: {len(pendentes)} páginas não baixadas: {pendentes}", file=sys.stderr)
            print(f"    varredura {varredura + 1}: {len(lote)}/{total_reg} únicos ({(time.time() - t0) / 60:.1f} min)")
            if len(lote) >= total_reg * 0.98:
                break
        out.extend(lote.values())
    return out


def buscar_itens(c: dict) -> list[dict]:
    url = API_ITENS.format(cnpj=c["orgaoEntidade"]["cnpj"], ano=c["anoCompra"], seq=c["sequencialCompra"])
    itens, pagina = [], 1
    while True:
        _, d = get_json(url, {"pagina": pagina, "tamanhoPagina": 100})
        if not d:
            break
        itens.extend(d)
        if len(d) < 100 or pagina >= 10:
            break
        pagina += 1
    return itens


def parse_dt(s: str | None) -> datetime | None:
    if not s:
        return None
    try:
        return datetime.fromisoformat(s[:19])
    except ValueError:
        return None


def janela_padrao(agora: datetime) -> tuple[datetime, datetime]:
    inicio = agora.replace(hour=10, minute=0, second=0, microsecond=0)
    dias_ate_domingo = (6 - agora.weekday()) % 7
    fim = (agora + timedelta(days=dias_ate_domingo)).replace(hour=22, minute=0, second=0, microsecond=0)
    return inicio, fim


def avaliar_empresa(c: dict, itens: list[dict], porte: str, capital: float) -> dict:
    """Aderência da licitação ao perfil da empresa (porte e capital social)."""
    # Benefícios da LC 123/2006 vêm item a item no PNCP (tipoBeneficioId):
    # 1 = participação exclusiva ME/EPP, 2 = subcontratação, 3 = cota reservada, 4/5 = sem benefício
    tipos = [i.get("tipoBeneficio") for i in itens]
    exclusivos = sum(t == 1 for t in tipos)
    if itens and exclusivos == len(itens):
        exclusivo = "TOTAL"
    elif exclusivos or 3 in tipos:
        exclusivo = "PARCIAL"
    else:
        exclusivo = "NAO"
    beneficios = sorted({i.get("tipoBeneficioNome") or "" for i in itens} - {"", "Sem benefício", "Não se aplica"})

    valor = c.get("valorTotalEstimado") or sum((i.get("valorTotal") or 0) for i in itens)
    # Lei 14.133, art. 69 §4: o edital PODE exigir capital/patrimônio líquido de até 10% do valor
    if not valor:
        capital_ok = "VALOR SIGILOSO"
    elif capital >= valor * 0.10:
        capital_ok = "SIM"
    else:
        capital_ok = "RISCO (ver edital)"

    me_epp = porte in ("ME", "EPP")
    if (me_epp and exclusivo == "TOTAL") or capital_ok == "SIM":
        aderencia = "BOA"
    elif capital_ok == "RISCO (ver edital)" and valor > capital * 30:
        aderencia = "BAIXA"  # contrato muito acima do porte: provável exigência de capital/atestados
    else:
        aderencia = "VERIFICAR"
    return {
        "aderencia_empresa": aderencia,
        "exclusivo_me_epp": exclusivo if me_epp else "N/A",
        "beneficios_me_epp": "; ".join(beneficios),
        "valor_referencia": valor or None,
        "capital_10pct_exigivel": round(valor * 0.10, 2) if valor else None,
        "capital_ok": capital_ok,
    }


def montar_registro(c: dict, score: int, hits: list[str], nv: str, itens: list[dict], empresa: dict) -> dict:
    org, uni = c.get("orgaoEntidade") or {}, c.get("unidadeOrgao") or {}
    cats = sorted({i.get("itemCategoriaNome") or "" for i in itens} - {""})
    return {
        "relevancia": nv,
        **avaliar_empresa(c, itens, empresa["porte"], empresa["capital"]),
        "score": score,
        "data_sessao": c.get("dataEncerramentoProposta"),
        "abertura_propostas": c.get("dataAberturaProposta"),
        "uf": uni.get("ufSigla"),
        "municipio": uni.get("municipioNome"),
        "orgao": org.get("razaoSocial"),
        "cnpj_orgao": org.get("cnpj"),
        "esfera": {"F": "Federal", "E": "Estadual", "M": "Municipal", "D": "Distrital"}.get(org.get("esferaId"), org.get("esferaId")),
        "unidade": uni.get("nomeUnidade"),
        "modalidade": c.get("modalidadeNome"),
        "modo_disputa": c.get("modoDisputaNome"),
        "numero": c.get("numeroCompra"),
        "processo": c.get("processo"),
        "situacao": c.get("situacaoCompraNome"),
        "srp": c.get("srp"),
        "valor_estimado": c.get("valorTotalEstimado"),
        "objeto": (c.get("objetoCompra") or "").strip(),
        "info_complementar": (c.get("informacaoComplementar") or "").strip(),
        "qtd_itens": len(itens),
        "categorias_itens": "; ".join(cats),
        "itens_resumo": " | ".join((i.get("descricao") or "").replace("\r", " ").replace("\n", " ")[:150] for i in itens[:5]),
        "termos_encontrados": "; ".join(dict.fromkeys(hits)),
        "plataforma": c.get("usuarioNome"),
        "link_pncp": LINK_EDITAL.format(cnpj=org.get("cnpj"), ano=c.get("anoCompra"), seq=c.get("sequencialCompra")),
        "link_sistema_origem": c.get("linkSistemaOrigem") or c.get("linkProcessoEletronico"),
        "id_pncp": c.get("numeroControlePNCP"),
    }


def _caminho_livre(p: Path) -> Path:
    """Se o arquivo estiver aberto (ex.: no Excel) e travado, grava com outro nome."""
    try:
        with p.open("a"):
            return p
    except PermissionError:
        alt = p.with_name(f"{p.stem}_{datetime.now():%H%M%S}{p.suffix}")
        print(f"  ! {p.name} está aberto em outro programa; salvando como {alt.name}", file=sys.stderr)
        return alt


# Planilha (XLSX): colunas que interessam a quem decide, valores em R$ e datas no formato brasileiro.
COLUNAS_OCULTAS = {"exclusivo_me_epp", "score", "capital_ok"}
COLUNAS_MOEDA = {"valor_referencia", "capital_10pct_exigivel", "valor_estimado"}
FORMATO_MOEDA = '_-"R$"* #,##0.00_-;-"R$"* #,##0.00_-;_-"R$"* "-"??_-;_-@_-'
FORMATO_DATA = {"data_sessao": "dd/mm/yyyy", "abertura_propostas": "dd/mm/yyyy hh:mm",
                "fechamento_propostas": "dd/mm/yyyy hh:mm"}


def _dt_excel(s):
    try:
        return datetime.fromisoformat(s[:19]) if s else None
    except ValueError:
        return s


def linhas_planilha(regs: list[dict]) -> tuple[list[str], list[list]]:
    """Colunas e linhas da planilha. O JSON continua com todos os campos (o painel usa)."""
    if not regs:
        return [], []
    cols = []
    for c in regs[0]:
        if c in COLUNAS_OCULTAS:
            continue
        cols.append(c)
        if c == "abertura_propostas":
            cols.append("fechamento_propostas")  # no PNCP, o fim do recebimento é quando a disputa começa
    linhas = []
    for r in regs:
        linha = []
        for c in cols:
            v = r.get("data_sessao") if c == "fechamento_propostas" else r.get(c)
            if c in FORMATO_DATA:
                v = _dt_excel(v)
                if c == "data_sessao" and isinstance(v, datetime):
                    v = v.date()
            linha.append(v)
        linhas.append(linha)
    return cols, linhas


def salvar_planilha(regs: list[dict], destino: Path, titulo: str = "Licitacoes TIC", wb=None) -> Path:
    """Grava a planilha. Com wb (pasta de trabalho já aberta), entra como aba nova dela."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

    if wb is None:
        wb = Workbook()
        ws = wb.active
        ws.title = titulo
    else:
        ws = wb.create_sheet(titulo)
    cols, linhas = linhas_planilha(regs)
    if cols:
        ws.append(cols)
        for linha in linhas:
            ws.append([ILLEGAL_CHARACTERS_RE.sub(" ", v) if isinstance(v, str) else v for v in linha])
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
        larguras = {"objeto": 80, "itens_resumo": 60, "orgao": 40, "link_pncp": 50, "termos_encontrados": 40,
                    "beneficios_me_epp": 30, "valor_referencia": 19, "capital_10pct_exigivel": 19, "valor_estimado": 19,
                    "data_sessao": 12, "abertura_propostas": 17, "fechamento_propostas": 17, "uf": 6}
        for i, c in enumerate(cols, 1):
            ws.column_dimensions[get_column_letter(i)].width = larguras.get(c, 16)
            fmt = FORMATO_MOEDA if c in COLUNAS_MOEDA else FORMATO_DATA.get(c)
            if fmt:
                for row in range(2, ws.max_row + 1):
                    ws.cell(row=row, column=i).number_format = fmt
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        ilink = cols.index("link_pncp") + 1
        for row in range(2, ws.max_row + 1):
            cell = ws.cell(row=row, column=ilink)
            if cell.value:
                cell.hyperlink = cell.value
                cell.font = Font(color="0563C1", underline="single")
    wb.save(destino)
    return destino


def exportar(regs: list[dict], pasta: Path, prefixo: str):
    pasta.mkdir(parents=True, exist_ok=True)
    csv_p, json_p, xlsx_p = (_caminho_livre(pasta / f"{prefixo}.{e}") for e in ("csv", "json", "xlsx"))
    json_p.write_text(json.dumps(regs, ensure_ascii=False, indent=2), encoding="utf-8")
    if regs:
        with csv_p.open("w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=list(regs[0].keys()), delimiter=";")
            w.writeheader()
            w.writerows(regs)
    try:
        salvar_planilha(regs, xlsx_p)
    except ImportError:
        xlsx_p = None
    return csv_p, json_p, xlsx_p


def gerar_painel(regs: list[dict], meta: dict, pasta: Path) -> Path | None:
    """Gera saida/painel.html (página local, sem servidor) com os dados embutidos."""
    modelo = Path(__file__).with_name("painel_template.html")
    if not modelo.exists():
        print(f"  ! modelo {modelo.name} não encontrado; painel não gerado", file=sys.stderr)
        return None

    def embutir(obj) -> str:
        # "</" escapado para não fechar a tag <script> antes da hora (continua JSON válido)
        return json.dumps(obj, ensure_ascii=False).replace("</", "<\\/")

    html = modelo.read_text(encoding="utf-8")
    html = html.replace("__DADOS__", embutir(regs)).replace("__META__", embutir(meta))
    destino = pasta / "painel.html"
    destino.write_text(html, encoding="utf-8")
    return destino


def main():
    ap = argparse.ArgumentParser(description="Coletor PNCP - licitações de desenvolvimento de sistemas")
    ap.add_argument("--inicio", help='ex.: "2026-11-23 10:00" (padrão: hoje 10:00)')
    ap.add_argument("--fim", help='ex.: "2026-11-29 22:00" (padrão: domingo 22:00)')
    ap.add_argument("--modalidade", type=int, action="append", help=f"códigos PNCP {MODALIDADES} (padrão {MODALIDADES_PADRAO})")
    ap.add_argument("--uf", action="append", help="sigla da UF (pode repetir). Padrão: Brasil inteiro")
    ap.add_argument("--so-alta", action="store_true", help="só relevância ALTA (desenvolvimento explícito)")
    ap.add_argument("--incluir-baixa", action="store_true", help="incluir também relevância BAIXA (menções genéricas a TI)")
    ap.add_argument("--incluir-suspensas", action="store_true")
    ap.add_argument("--workers", type=int, default=3)
    ap.add_argument("--saida", default="saida")
    # Perfil da empresa licitante (padrão: Fassoli — microempresa, capital social R$ 10 mil)
    ap.add_argument("--porte", default=EMPRESA_PADRAO["porte"], choices=["ME", "EPP", "DEMAIS", "me", "epp", "demais"],
                    help="porte da empresa (ME/EPP têm benefícios da LC 123/2006)")
    ap.add_argument("--capital-social", type=float, default=EMPRESA_PADRAO["capital"],
                    help="capital social em R$ (editais podem exigir até 10%% do valor do contrato)")
    ap.add_argument("--abrir", action="store_true", help="abre o painel (saida/painel.html) no navegador ao terminar")
    ap.add_argument("--valor-maximo", type=float, default=VALOR_MAXIMO_PADRAO,
                    help="descarta valor de referência acima disso (padrão 2 milhões; 0 = sem teto). Sigilosas ficam")
    ap.add_argument("--so-aderentes", action="store_true", help="remove as de aderência BAIXA ao porte da empresa")
    ap.add_argument("--cache-horas", type=float, default=2, help="reaproveita a coleta bruta se tiver menos de N horas (0 = sempre baixar)")
    args = ap.parse_args()
    # log aparece em tempo real mesmo redirecionado para arquivo
    sys.stdout.reconfigure(line_buffering=True, encoding="utf-8")
    sys.stderr.reconfigure(line_buffering=True, encoding="utf-8")

    agora = datetime.now()
    ini_pad, fim_pad = janela_padrao(agora)
    inicio = datetime.strptime(args.inicio, "%Y-%m-%d %H:%M") if args.inicio else ini_pad
    fim = datetime.strptime(args.fim, "%Y-%m-%d %H:%M") if args.fim else fim_pad
    modalidades = args.modalidade or MODALIDADES_PADRAO
    ufs = [u.upper() for u in args.uf] if args.uf else None
    empresa = {"porte": args.porte.upper(), "capital": args.capital_social}
    niveis = {"ALTA"} if args.so_alta else ({"ALTA", "MEDIA"} | ({"BAIXA"} if args.incluir_baixa else set()))

    print(f"Janela da sessão: {inicio:%d/%m/%Y %H:%M} -> {fim:%d/%m/%Y %H:%M} (horário de Brasília)")
    print(f"Modalidades: {[MODALIDADES.get(m, m) for m in modalidades]} | UFs: {ufs or 'todas'} | níveis: {sorted(niveis)}")

    # 1) coleta bruta (com cache: rodar de novo em até --cache-horas reaproveita o download)
    pasta = Path(args.saida)
    pasta.mkdir(parents=True, exist_ok=True)
    chave = f"{fim:%Y%m%d}_{'-'.join(map(str, sorted(modalidades)))}_{'-'.join(ufs) if ufs else 'BR'}"
    cache_p = pasta / f"cache_bruto_{chave}.json"
    brutos: dict[str, dict] = {}
    if cache_p.exists() and time.time() - cache_p.stat().st_mtime < args.cache_horas * 3600:
        brutos = json.loads(cache_p.read_text(encoding="utf-8"))
        idade = (time.time() - cache_p.stat().st_mtime) / 60
        print(f"Usando cache de {idade:.0f} min atrás ({len(brutos)} registros). Use --cache-horas 0 para baixar de novo.")
    else:
        t0 = time.time()
        for cod in modalidades:
            for c in coletar_modalidade(cod, fim.strftime("%Y%m%d"), ufs, args.workers):
                brutos[c.get("numeroControlePNCP")] = c
            # salva a cada modalidade: se a execução for interrompida, o já baixado fica em disco
            (pasta / f"parcial_bruto_{chave}.json").write_text(json.dumps(brutos, ensure_ascii=False), encoding="utf-8")
        cache_p.write_text(json.dumps(brutos, ensure_ascii=False), encoding="utf-8")
        print(f"Coleta bruta concluída em {(time.time() - t0) / 60:.1f} min")
    print(f"Total bruto (únicos): {len(brutos)}")

    # 2) filtro de janela + situação
    na_janela = []
    for c in brutos.values():
        dt = parse_dt(c.get("dataEncerramentoProposta"))
        if not dt or not (inicio <= dt <= fim):
            continue
        if not args.incluir_suspensas and c.get("situacaoCompraNome") in SITUACOES_IGNORADAS:
            continue
        na_janela.append(c)
    print(f"Com sessão na janela: {len(na_janela)}")

    # 3) pré-triagem pelo objeto; candidatos ganham enriquecimento com os itens
    candidatos = []
    for c in na_janela:
        texto = f"{c.get('objetoCompra')} {c.get('informacaoComplementar') or ''}"
        s, h, forte = pontuar(texto)
        t = RUIDO_RE.sub(" ", norm(texto))  # sem "Sistema de Registro de Preços" etc.
        # objeto vago ("serviços técnicos especializados") que pode esconder TIC nos itens
        generico = s >= 0 and bool(re.search(
            r"servicos? (tecnicos? )?especializados?( em| de)? (tecnolog|informatica|ti\b|tic\b)|"
            r"\binformatica\b|tecnologia|\bdigita|\bsistemas?\b|\bsoftwares?\b|\bti\b|\btic\b", t))
        if s >= 3 or forte or generico:
            candidatos.append((c, s, h, forte))
    print(f"Candidatos para análise de itens: {len(candidatos)}")

    resultados = []
    t0 = time.time()
    with ThreadPoolExecutor(max_workers=args.workers) as ex:
        futs = {ex.submit(buscar_itens, c): (c, s, h, fo) for c, s, h, fo in candidatos}
        for n, f in enumerate(as_completed(futs), 1):
            if n % 50 == 0 or n == len(futs):
                print(f"    ... itens {n}/{len(futs)} ({(time.time() - t0) / 60:.1f} min)")
            c, s_obj, h_obj, forte_obj = futs[f]
            itens = f.result() or []
            txt_itens = " ".join(f"{i.get('descricao') or ''} {i.get('informacaoComplementar') or ''}" for i in itens[:50])
            s_it, h_it, forte_it = pontuar(txt_itens)
            # o objeto manda; itens só complementam (máx. +5)
            score = s_obj + max(0, min(s_it, 10)) // 2
            hits = h_obj + [f"[item] {x}" for x in h_it]
            alta = forte_obj and s_obj >= 4
            # "Serviços" genérico: objeto vago, sem termos negativos, e itens de serviço
            # que descrevem desenvolvimento -> também é ALTA
            if (not forte_obj and forte_it and 0 <= s_obj < 3
                    and any(i.get("materialOuServico") == "S" for i in itens)):
                alta, score = True, max(score, 10)
            nv = nivel(score, alta)
            if nv in niveis:
                resultados.append(montar_registro(c, score, hits, nv, itens, empresa))

    if args.valor_maximo:
        antes = len(resultados)
        resultados = [r for r in resultados if (r["valor_referencia"] or 0) <= args.valor_maximo]
        print(f"Acima de R$ {args.valor_maximo:,.0f} (descartadas): {antes - len(resultados)}")
    if args.so_aderentes:
        resultados = [r for r in resultados if r["aderencia_empresa"] != "BAIXA"]
    ordem = {"ALTA": 0, "MEDIA": 1, "BAIXA": 2}
    ordem_ad = {"BOA": 0, "VERIFICAR": 1, "BAIXA": 2}
    resultados.sort(key=lambda r: (ordem[r["relevancia"]], ordem_ad[r["aderencia_empresa"]],
                                   r["data_sessao"] or "", -r["score"]))

    prefixo = f"licitacoes_dev_sistemas_{inicio:%Y%m%d%H%M}_{fim:%Y%m%d%H%M}"
    csv_p, json_p, xlsx_p = exportar(resultados, Path(args.saida), prefixo)

    print("\n=== RESULTADO ===")
    print(f"Perfil: porte {empresa['porte']}, capital social R$ {empresa['capital']:,.2f}")
    for nvl in ("ALTA", "MEDIA", "BAIXA"):
        grupo = [r for r in resultados if r["relevancia"] == nvl]
        if grupo:
            ad = {a: sum(r["aderencia_empresa"] == a for r in grupo) for a in ("BOA", "VERIFICAR", "BAIXA")}
            exc = sum(r["exclusivo_me_epp"] == "TOTAL" for r in grupo)
            print(f"  {nvl}: {len(grupo)}  | aderência BOA {ad['BOA']}, VERIFICAR {ad['VERIFICAR']}, BAIXA {ad['BAIXA']}"
                  f" | exclusivas ME/EPP: {exc}")
    for r in resultados[:40]:
        print(f"[{r['relevancia']}|{r['aderencia_empresa']}|ME/EPP:{r['exclusivo_me_epp']}] {r['data_sessao']} "
              f"{r['uf']}/{r['municipio']} - {r['orgao']}\n    {r['objeto'][:160]}\n    {r['link_pncp']}")
    painel = gerar_painel(resultados, {
        "inicio": f"{inicio:%d/%m/%Y %H:%M}", "fim": f"{fim:%d/%m/%Y %H:%M}",
        "porte": empresa["porte"], "capital": empresa["capital"],
        "gerado_em": f"{datetime.now():%d/%m/%Y %H:%M}",
    }, Path(args.saida))
    print(f"\nArquivos: {csv_p}\n          {json_p}\n          {xlsx_p}\n          {painel}")
    if painel and args.abrir:
        import webbrowser
        webbrowser.open(painel.resolve().as_uri())


if __name__ == "__main__":
    main()
