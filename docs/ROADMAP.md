# Roadmap

As etapas e os tamanhos (P/M/G) vêm de [REUSE_ANALYSIS.md](REUSE_ANALYSIS.md),
seção 5. Só aparece aqui o que está aberto; o que for concluído sai da lista
(o histórico fica no git).

## Base (B1–B5)

- [x] **B1 `opc`**: pacote, content types, relacionamentos, limites de tamanho.
- [x] **B3 `office-fonts`**: copiado e desacoplado de `model::Run`.
- [x] **B4 `pdf-out`**: `canvas`, `display`, `objstm` copiados.
- [x] **B2 `drawingml`**: geometria, `shape_path`, tema, cores e imagens
  (`Picture`, `ImageEmbedder`) copiados.
- [x] **B4 (resto)**: `pdf_out::document::DocumentWriter` (páginas, recursos,
  ExtGStates de opacidade, catálogo, Info, XMP, `/Lang`, object streams).
- [ ] **Layout de texto simples** sobre `office-fonts`: quebra greedy com
  `unicode-linebreak`, alinhamento, espaçamento e recuo. Serve às células do
  XLSX e às caixas do PPTX. Não copie `pdf/layout.rs` do docxide: as regras
  são do Word.
- [ ] **B5 harness visual**: copiar `tests/common/metrics.rs` (Jaccard e SSIM)
  do docxide e montar `tests/fixtures/<caso>/{input.xlsx,reference.pdf}` com
  referências exportadas pelo Excel ou PowerPoint.
- [ ] **Robustez**: `catch_unwind` + timeout na fronteira de cada conversor;
  fuzz do `opc` e dos parsers.

## XLSX MVP (X1–X6)

- [ ] X1 Parse: workbook, sheets, sharedStrings, styles (fonts, fills,
  borders, cellXfs, numFmts), cols, rows, merges, pageSetup, margins, defined names.
- [ ] X2 Formatação de números (geral, decimais, milhar, %, datas, IDs
  embutidos 0–49, uma localidade).
- [ ] X3 Grade: largura pela *maximum digit width* da fonte Normal, alturas
  automáticas, ocultos.
- [ ] X4 Desenho: preenchimentos, bordas (com conflito), texto (alinhamento,
  wrap, transbordo, `####`), mesclagens.
- [ ] X5 Paginação: área de impressão, ordem de páginas, `fitTo`/`scale`,
  quebras manuais, centralização, cabeçalho e rodapé básicos.
- [ ] X6 Corpus e testes.

## PPTX (só depois de medir o office2pdf no seu corpus)

- [ ] Medir o office2pdf contra PDFs exportados pelo PowerPoint (B5).
- [ ] P1–P8, conforme REUSE_ANALYSIS.md 5.2.

## Pendências pequenas

- `DocumentWriter` não monta a lista de exibição (`display::Document`) de uma
  sessão de gravação: o `display_list::Builder` do docxide ficou de fora. Só
  faz falta para o harness visual (B5) se ele comparar a IR em vez de imagens.
- Datas do Info: o Excel e o PowerPoint gravam a data da exportação; os
  conversores precisam passar `Metadata::created` (o crate não lê o relógio).

- Imagens: a reamostragem a 192 ppi e o JPEG de qualidade 75 vêm de medições
  do Word. Meça nas exportações do Excel e do PowerPoint (B5) antes de fixar;
  `ImageEmbedder::new(false)` mantém os pixels de origem.
- Imagens ainda sem EMF/WMF/SVG (`docx/emf.rs`, `wmf.rs`, `svg.rs`,
  `pdf/emf.rs`, `pdf/svg.rs`) nem efeitos (sombra, glow, borda suave,
  reflexo): pós-MVP no REUSE_ANALYSIS. `Picture::from_bytes` devolve `None`
  para esses formatos; `find_blip_embeds` já põe o PNG de fallback depois do SVG.

- `tint`, `shade` e `satMod` em `drawingml/src/color.rs` ainda são os do
  docxide (por canal RGB). O Office aplica `tint`/`shade` em RGB linear;
  confira com cores exportadas pelo Excel antes de usar em células (`fgColor
  @tint` do SpreadsheetML é outra fórmula, sobre HSL).
- `schemeClr val="phClr"` (nos estilos de preenchimento do tema) não resolve:
  quem desenha a forma precisa passar a cor do `fillRef`/`lnRef`.

- Avisos do `cargo clippy` no código copiado (`chunks_exact` com tamanho
  constante, `Default` para `Content`, `from_str` ambíguo). Ficaram como no
  upstream para facilitar o diff.
- As regras de substituição de fontes em `office-fonts/src/resolve.rs` são as
  do Word. Confirme com exportações do Excel e do PowerPoint antes de confiar
  nelas para esses formatos.
