# docauto — automação documental DOCX em Python

Substitui o projecto PHP (`index.php`, `lib/*.php`) e **não usa LibreOffice**.
O texto é substituído directamente no XML do DOCX (lxml), ao nível dos *runs*,
sem tocar em `rPr` (fonte, tamanho, negrito, cor…) nem em `pPr` (alinhamento, recuos…).

## Pipeline

| Etapa | Módulo | O que faz |
|---|---|---|
| 1. DOCX Parser | `docauto/parser.py`, `model.py` | Abre o ZIP; identifica parágrafos, tabelas, linhas, células, cabeçalhos, rodapés, notas, caixas de texto (e os duplicados `mc:Fallback`). |
| 2. Document Mapper | `docauto/mapper.py` | Mapa com índice, texto, localização (`tabela/linha/coluna`), fontes e estilo de cada parágrafo; exporta JSON ou texto. |
| 3. Replacement Engine | `docauto/engine.py` | Regras: `WordRule`, `TextRule`, `RegexRule`, `ParagraphRule`, `CellRule`, `RowRule`, `ColumnRule`; âmbito (`body/header/footer/all`), `count`, `occurrence`, `dry_run`, relatório. |
| 4. DOCX Exporter | `docauto/exporter.py` | Escreve **sempre uma cópia**; partes não editadas saem byte-a-byte iguais; valida o ZIP/XML; `audit_formatting` confirma que a formatação foi preservada. |

Índices são **0-based** e iguais no mapa e nas regras (negativos contam do fim).

## Uso

```bash
pip install -r requirements.txt

python -m docauto map Templates/BFA.docx                 # ver o mapa
python -m docauto map Templates/BFA.docx --find "IBAN"   # procurar
python -m docauto map Templates/BFA.docx --json work/bfa-map.json

python -m docauto replace Templates/BFA.docx -o work/bfa.docx \
       --word CLIENTE "JOÃO SILVA" --regex "(\d{2})/(\d{2})/(\d{4})" "\3-\2-\1"
python -m docauto replace Templates/BFA.docx -o work/bfa.docx --rules examples/rules.json --dry-run

python -m docauto audit Templates/BFA.docx work/bfa.docx
python -m docauto statement bfa -o work/extrato-bfa.docx [--form form.json]

python app.py        # interface web em http://127.0.0.1:8000
python -m unittest discover -s tests
```

API:

```python
from docauto import Document
doc = Document.open("Templates/BFA.docx")     # o modelo é só lido
doc.replace_word("CLIENTE", "JOÃO SILVA")
doc.set_cell("AKZ", table=2, row=1, col=3)
doc.set_column(["1,00", "2,00"], table=2, col=4, start_row=1)
doc.save("work/bfa.docx")                      # recusa sobrescrever o modelo
```

## Como a formatação é preservada
* O texto novo entra no `<w:t>` do run onde o texto antigo começava (como o Word); os outros runs só perdem o texto substituído.
* Célula vazia: copia-se o `rPr` da marca de parágrafo ou de uma célula "dadora" da mesma coluna — nunca se impõe uma fonte (o PHP forçava Arial/TradeGothic/NeoSans/Helvetica).
* `audit_formatting` falha se aparecer qualquer combinação de `rPr` que não existisse no modelo ou se algum `pPr` mudar.

## Camada de extratos (`docauto/statements`)
Port do PHP: `data.py` (movimentos fictícios, saldos fecham ao cêntimo), `filler.py` (campos, movimentos em tabela, marca), `catalog.py` (`Templates/catalog.json`).
* **A marca "AMOSTRA / DEMONSTRAÇÃO — DADOS FICTÍCIOS — NÃO VÁLIDO COMO COMPROVATIVO" é obrigatória** em todas as páginas e não tem opção para ser desligada.
* **Atlântico** (`Templates/ATLANTICO.docx`, em tabelas): usa o fluxo de tabelas comum. Particularidades tratadas: a última linha de cada página vive numa tabela flutuante de 1 linha dentro de uma caixa de texto (é reordenada para depois da tabela principal, para as datas ficarem cronológicas); coluna de débito com sufixo `-`; células vazias no modelo recebem o alinhamento/recuo (`pPr`) e a fonte (`rPr`) de uma célula da mesma coluna; "Transporte / A Transportar" são editados só no valor (a etiqueta e o parágrafo ficam); nome+morada no mesmo parágrafo do destinatário; período `início a fim`.
* O nome do balcão nos cabeçalhos das páginas 2–5 vive numa caixa de 60 pt: nomes longos quebram (a fonte não é alterada); a geração devolve um aviso.

* **BIC e BFA** (novos exemplares, em tabelas): o sufixo dos débitos (`" -"`) é lido do próprio modelo (no Atlântico é `"-"`); valores limitados a 12 caracteres para não quebrarem nas colunas; saldo inicial, "Transporte/A Transportar" e "Saldo final/Disponível/Autorizado" são preenchidos mesmo quando estão em caixas de texto soltas (o valor vai para o último movimento da página correspondente); no BFA o nome do gestor dos rodapés e a morada do balcão são substituídos por dados fictícios, e "Kz"/"Titular." não são apagados.
* Limitação conhecida (BFA): com o tipo de letra do modelo, uma data de valor pode quebrar em duas linhas por pouco; no LibreOffice isso faz a tabela de 62 linhas transbordar e aparecer uma página em branco (6 páginas em vez de 5). Confirme a paginação no Word.

## Diferenças face ao PHP
* Sem LibreOffice nem PDF (o PDF era só conversão). Para PDF, abra o DOCX no Word ou converta à parte.
* Já não se reduz o tamanho da letra da agência quando o texto é longo (alterava o estilo); use um nome que caiba.
* "Transporte / A Transportar" passam a ser preenchidos nos modelos em tabela (antes ficavam a `0,00`).
* Económico: variantes de linhas "montante + D/C" sem coluna de saldo; linhas fragmentadas do modelo (restos PDF→DOCX) são limpas em vez de mostrarem dados de origem.
* Os `Templates/*.docx` foram copiados sem alterações; nada os modifica.
