# Licitações · Desenvolvimento de Sistemas

Coleta as licitações abertas no Brasil inteiro pelo [PNCP](https://pncp.gov.br) (Portal Nacional de
Contratações Públicas), filtra as de **desenvolvimento de sistemas** e mostra num painel local onde dá
para preparar a participação em cada uma: edital baixado e resumido, rascunho da proposta e checklist
de documentos.

> O envio da proposta é sempre feito por uma pessoa, na plataforma do órgão, com o login e o
> certificado digital da empresa. A ferramenta prepara; não envia.

## Instalação

Requer Python 3.10 ou mais novo.

```powershell
git clone <url-deste-repositorio>
cd licitacoes
pip install -r requirements.txt
```

Depois copie `empresas.exemplo.json` para `empresas.json` (o `app.py` faz isso sozinho no primeiro uso)
e preencha os campos `PREENCHER`. O `empresas.json` fica fora do Git porque tem os dados reais da empresa.

## Uso

**1. Coletar as licitações** (padrão: sessões de hoje às 10h até domingo às 22h)

```powershell
python scraper_licitacoes.py
```

A primeira coleta leva uns 25 minutos (a API do PNCP é lenta e limita requisições). Rodar de novo em
até 2 horas reaproveita o download e termina em cerca de 1 minuto. Os arquivos saem em `saida/`:
planilha (XLSX), CSV, JSON e `painel.html`.

Opções úteis:

| Opção | O que faz |
|---|---|
| `--inicio "2026-11-23 10:00" --fim "2026-11-29 22:00"` | outra janela de datas |
| `--uf SP --uf MG` | só esses estados |
| `--so-alta` | só desenvolvimento explícito (sem licença/locação de software) |
| `--porte ME --capital-social 10000` | perfil da empresa, para calcular a aderência |
| `--so-aderentes` | esconde as de aderência BAIXA ao porte da empresa |
| `--cache-horas 0` | ignora o cache e baixa tudo de novo |
| `--abrir` | abre o painel ao terminar |

**2. Abrir o painel com o botão "Preparar participação"**

```powershell
python app.py
```

Abre `http://127.0.0.1:8765` no navegador (deixe a janela do PowerShell aberta; Ctrl+C encerra).
Em cada licitação, **Preparar participação**:

1. baixa o edital e os anexos do PNCP para `participacoes/<data_UF_município_número>/`;
2. resume os PDFs com trechos e página sobre capital mínimo, atestados técnicos, certidões, ME/EPP,
   prazos, forma de disputa e riscos de desclassificação;
3. gera o rascunho editável da proposta comercial (preencha os preços; Ctrl+P salva em PDF);
4. monta o checklist de documentos da empresa comparado com a data da sessão;
5. registra a etapa: Analisar → Preparando → Proposta enviada → Em disputa → Ganha/Perdida.

## Como as licitações são classificadas

- **Relevância** (pelas palavras do objeto e dos itens):
  - `ALTA`: desenvolvimento, fábrica de software, sustentação, manutenção evolutiva, criação de portal/site;
  - `MEDIA`: licença, locação, SaaS ou implantação de software;
  - `BAIXA`: menções genéricas a TI (só com `--incluir-baixa`).
- **Aderência à empresa** (porte e capital social):
  - `BOA`: exclusiva para ME/EPP, ou valor em que o capital cobre os 10% que o edital pode exigir
    (Lei 14.133, art. 69 §4);
  - `VERIFICAR`: valor sigiloso ou acima do capital;
  - `BAIXA`: mais de 30 vezes o capital social.

A classificação e o resumo do edital são por palavras-chave: apontam onde olhar, mas não substituem a
leitura do edital, principalmente da habilitação e do modelo de proposta.

## Várias empresas

O `empresas.json` aceita mais de uma empresa (`"ativa": true` para usar). Cada licitação recebe
proposta de **uma empresa só**: o painel recusa atribuir uma segunda. Propostas coordenadas de empresas
do mesmo grupo na mesma disputa configuram fraude (Lei 14.133, art. 337-F). Use as empresas para
cobrir licitações diferentes, ou um consórcio quando o edital permitir.

## Arquivos

| Arquivo | Para quê |
|---|---|
| `scraper_licitacoes.py` | coleta no PNCP, classificação e exportação |
| `app.py` | servidor local do painel e do "Preparar participação" |
| `painel_template.html` | modelo da página do painel |
| `empresas.exemplo.json` | modelo dos dados da empresa |
| `requirements.txt` | dependências Python |
