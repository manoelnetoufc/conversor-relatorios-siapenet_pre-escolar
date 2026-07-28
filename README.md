# Automação — Extração de Beneficiários (Relatórios SIAPE)

Script Python que lê relatórios SIAPE em PDF ("RELACAO DE RENDIMENTOS POR RUBRICA"),
extrai os beneficiários titulares e gera a lista em Excel, CSV (UTF-8 com BOM) e/ou
Markdown. Funciona com **qualquer rubrica** que siga esse layout de relatório —
o script detecta automaticamente o código da rubrica no cabeçalho do PDF e aplica
a regra de coluna extra correspondente, quando existir uma cadastrada.

## O que o script faz

1. Lê o(s) PDF(s) informado(s) e localiza as linhas de dados (NOME, FUNC, MATRICULA, R/D, SEQ, VALOR).
2. Mantém apenas as linhas com **SEQ = 0** (a linha vigente do titular no mês). Outros
   códigos (SEQ = 6, retroativo, e eventualmente 1, 7, 8 — cujo significado varia e não é
   tratado aqui) são descartados.
3. Detecta o código da rubrica no cabeçalho do PDF e, se houver uma regra cadastrada,
   adiciona uma coluna extra calculada a partir do VALOR pago. Se a rubrica não tiver
   regra cadastrada, gera apenas as colunas base — não inventa uma coluna extra.
4. Exporta o resultado nos formatos escolhidos: `.xlsx`, `.csv` (UTF-8 com BOM) e/ou `.md`.

## Regras de coluna extra já cadastradas

| Rubrica | Coluna extra | Regra |
|---|---|---|
| 00700 — Assistência Pré-Escolar | DEPENDENTES | Cada dependente corresponde a R$ 526,64 (ex.: 526,64 = 1; 1.053,28 = 2; 1.579,92 = 3; e assim por diante) |
| 00136 — Auxílio-Alimentação | CARGA_HORARIA | R$ 1.192,00 = "40h / Dedicação Exclusiva"; R$ 596,00 = "20h"; qualquer outro valor recebe o rótulo "Pró-rata / valor não padrão" (geralmente casos de admissão/desligamento no meio do mês) |
| 00951 — Auxílio-Transporte | *(nenhuma)* | O valor é individualizado por servidor (custo real de deslocamento) — não segue faixas fixas, então não há coluna extra |

Rubricas sem entrada cadastrada geram normalmente, apenas sem a coluna extra, e o
script avisa no terminal (`[info] Rubrica XXXXX não tem regra de coluna extra
cadastrada`).

### Como adicionar uma nova rubrica

Abra `extrair_beneficiarios.py` e edite o dicionário `REGRAS_POR_RUBRICA` perto do
topo do arquivo. Basta:

1. Escrever uma função `def _regra_minha_rubrica(valor: float) -> str/int: ...` que
   recebe o VALOR pago e devolve o valor da coluna extra.
2. Adicionar uma entrada `"CODIGO_DA_RUBRICA": {"coluna": "NOME_DA_COLUNA", "funcao": _regra_minha_rubrica}`.

Não precisa mexer em mais nada — a detecção da rubrica, os relatórios em Excel/CSV/Markdown
e o resumo no terminal se adaptam automaticamente à coluna nova.

## Pré-requisitos

- Python 3.9 ou superior instalado.
- Bibliotecas `pdfplumber` e `openpyxl`. Instale uma única vez:

```
pip install pdfplumber openpyxl --break-system-packages
```

(Em alguns sistemas a flag `--break-system-packages` não é necessária — se der erro, tente
sem ela.)

## Como usar

Dentro desta pasta, rode:

```
python extrair_beneficiarios.py caminho/do/arquivo.pdf -f xlsx csv md -o resultados
```

- `caminho/do/arquivo.pdf` — um ou mais arquivos PDF de entrada (pode listar vários,
  separados por espaço, mesmo de rubricas diferentes).
- `-f xlsx csv md` — formatos de saída desejados. Pode usar qualquer combinação
  (`xlsx`, `csv`, `md`) ou `all`/`todos` para gerar todos.
- `-o resultados` — pasta onde os arquivos gerados serão salvos (criada automaticamente
  se não existir).

Se você omitir `-f`, o script pergunta interativamente quais formatos gerar:

```
python extrair_beneficiarios.py caminho/do/arquivo.pdf
```

### Exemplos

Gerar apenas Excel e CSV de um PDF:
```
python extrair_beneficiarios.py "00700 - ASSISTENCIA PRE-ESCOLAR.pdf" -f xlsx csv -o resultados
```

Processar vários PDFs de rubricas diferentes de uma vez, gerando todos os formatos:
```
python extrair_beneficiarios.py pre-escolar.pdf alimentacao.pdf transporte.pdf -f all -o resultados
```

## Saída gerada

Os arquivos são nomeados automaticamente a partir da rubrica e do mês/ano lidos do
cabeçalho do PDF (ex.: `00700_-_ASSISTENCIA_PRE-ESCOLAR_JUL2026.xlsx`). As colunas
variam conforme a rubrica (ver tabela acima), mas sempre incluem no mínimo:

| NOME | FUNC | MATRICULA | R/D | SEQ | VALOR |
|---|---|---|---|---|---|

## Estrutura desta pasta

```
automacao-beneficiarios-pre-escolar/
├── extrair_beneficiarios.py     # script da automação (multi-rubrica)
├── README.md                    # este arquivo
└── resultados/                  # arquivos gerados a partir dos PDFs de exemplo
    ├── 00700_-_ASSISTENCIA_PRE-ESCOLAR_JUL2026.(xlsx|csv|md)
    ├── 00136_-_AUXÍLIO-ALIMENTACÃO_JUL2026.(xlsx|csv|md)
    └── 00951_-_AUXILIO-TRANSPORTE_JUL2026.(xlsx|csv|md)
```

## Observações e limitações

- O script assume o layout padrão do relatório SIAPE (colunas NOME, FUNC., MATRICULA,
  R/D, SEQ, VALOR). Se o layout de outro relatório for diferente, o script avisa que
  nenhuma linha com SEQ=0 foi encontrada.
- Nomes muito longos podem aparecer truncados no PDF — isso é uma limitação do próprio
  relatório de origem (largura fixa de coluna), não do script.
- Alguns relatórios têm códigos de SEQ além de 0 e 6 (ex.: 1, 7, 8, observados no
  Auxílio-Transporte). O significado exato desses códigos não é conhecido; o script
  simplesmente os descarta por filtrar apenas SEQ=0, que é o comportamento desejado
  até onde foi validado.
- Para o Auxílio-Alimentação, os 4 casos com valor fora das duas faixas conhecidas
  (812,72; 108,36; 325,09) foram tratados como pró-rata por decisão do usuário — não
  há confirmação oficial de que sejam realmente admissão/desligamento no meio do mês.
