# Análise de reuso: docxide-pdf como base para conversores XLSX e PPTX

Análise feita sobre `main` em `6e305e96` (versão 0.21.4), sem alterar código.
A seção 4.2 (erros e API) foi revista em 2026-12-24 contra `a4f7f499`
(0.23.3 e mais commits), a versão da subtree em `crates/docx-pdf`; o resto
descreve a 0.21.4.
Os números de linhas e contagens abaixo vêm do próprio repositório
(`wc -l`, `grep`); as afirmações sobre crates externas (calamine, office2pdf)
são de conhecimento geral e devem ser conferidas antes de decidir.

---

## Resumo

- O repositório tem **~92 mil linhas de Rust em `src/`**, das quais ~17,7 mil
  são tabelas geradas (geometrias predefinidas e text warps). O núcleo de
  layout (`src/pdf/`, ~43 mil linhas) é **um motor de layout do Word**: ele
  reproduz regras específicas do Word (grade de documento, compressão de
  pontuação CJK, quantização de baseline, justificação, floats, regras de
  viúva e órfã). Isso não serve para XLSX nem para PPTX.
- O que **serve** para os outros formatos é a camada **DrawingML e de saída**:
  geometrias predefinidas, tema e transformações de cor, gráficos (`c:chartSpace`
  é o mesmo XML nos três formatos), SmartArt, WordArt, decodificadores
  EMF/WMF/SVG, imagens, resolução, medição e embutimento de fontes, escrita de
  PDF e lista de exibição. Isso soma ~35 a 40 mil linhas úteis, das quais
  ~19 mil são geometria.
- Quase tudo é `pub(crate)` ou `pub(super)` e muitos módulos genéricos
  importam tipos do modelo DOCX (`model::Run`, `FontTable`, `ParagraphBorder`).
  Extrair dá trabalho, mas em geral é mecânico. A exceção é o motor de texto,
  que depende demais do Word para ser extraído inteiro.
- **Recomendação: (B), de forma incremental.** Crie um workspace próprio com
  crates compartilhadas copiadas e adaptadas (DrawingML, fontes, PDF) e
  continue usando `docxide-pdf` como **dependência** para DOCX, sem fork.
  Comece pelo XLSX, que hoje não tem alternativa (o calamine lê dados, mas
  não renderiza; seção 5). No PPTX, onde a base mais se reaproveita, mantenha
  o office2pdf em produção e meça-o no seu corpus antes de investir num
  conversor próprio.

---

## 1. Arquitetura

### 1.1 Módulos

| Módulo | Linhas | Papel |
|---|---:|---|
| `src/lib.rs` | 312 | API pública: `convert_docx_*`, `ConvertOptions`, `layout_docx_bytes_with` |
| `src/error.rs` | ~50 | `Error` com 6 variantes (`InvalidDocx`, `Zip`, `Xml`, `Pdf`, `Io`, `RenamedEnvVar`) |
| `src/display.rs` | 352 | **Lista de exibição pública**: páginas com caminhos, texto (glifos posicionados), imagens, links, fontes. Independente de DOCX |
| `src/docx/` | 20.744 | Parsing: ZIP, relacionamentos, estilos, numeração, parágrafos e runs, tabelas, seções, cabeçalhos, campos, imagens, VML, textboxes, gráficos, SmartArt, WordArt, EMF/WMF/SVG, OMML |
| `src/model/` | 2.478 | Modelo intermediário (IR): `Document`, `Section`, `Block`, `Paragraph`, `Run`, `table.rs`, `drawing.rs`, `chart.rs`, `math.rs` |
| `src/pdf/` | 43.441 | Layout e saída: quebra de linhas, paginação, tabelas, floats, notas, cabeçalhos, gráficos, imagens, tagging PDF/UA, montagem do PDF |
| `src/fonts/` | 3.180 | Descoberta (com cache TSV), resolução e substituição, métricas, subsetting, kerning, WinAnsi |
| `src/geometry/` | 19.088 | Geometrias predefinidas OOXML (`definitions.rs`, 15 mil linhas geradas), fórmulas de guias, avaliação de paths, text warps |
| `src/math/` | 2.388 | Layout de equações (OMML) com a tabela MATH de Cambria Math |

### 1.2 Fluxo

```
bytes .docx
  │  zip::ZipArchive  (docx/mod.rs: parse / parse_bytes / parse_zip)
  ▼
partes XML  ──roxmltree──►  docx/*  (estilos resolvidos, numeração, tema, campos)
  ▼
model::Document  (IR já “achatada”: Paragraph/Run com propriedades efetivas)
  ▼
pdf::render
  ├─ prepass.rs        bookmarks, contagem de páginas para PAGE/NUMPAGES
  ├─ fonts.rs          coleta as fontes usadas → fonts::register_font (subsetting)
  ├─ layout.rs         quebra de linha, justificação, tabs, CJK
  ├─ line_sizing.rs    alturas de linha, grade de baseline
  ├─ bands.rs / page_builder.rs   paginação, colunas, frames
  ├─ table_*.rs, positioning.rs, footnotes.rs, header_footer.rs …
  ├─ canvas.rs (Content)          wrapper sobre pdf_writer::Content que também
  │                               grava a lista de exibição (display.rs)
  └─ assembly.rs + tagging.rs + objstm.rs   páginas, árvore de estrutura, object streams
  ▼
Vec<u8> PDF   (ou display::Document via layout_docx_bytes_with)
```

O parse e o layout são separados por um IR em `model/`. Só que esse IR é o
modelo do WordprocessingML (seções, parágrafos, runs, frames, ancoragem
relativa a parágrafo). Ele não é um modelo genérico de páginas ou de caixas.
O roadmap (`roadmap.md`, "Paginator extraction") reconhece que ainda falta
uma etapa que produza `Vec<Page>` de elementos posicionados: hoje a paginação
acontece dentro do loop de renderização.

### 1.3 Genérico × específico

| Parte | Onde | Genérica? |
|---|---|---|
| ZIP / OPC | `docx/mod.rs` (`read_zip_text`, `read_zip_bytes`, `part_path`, `parse_rels_xml`, rels por parte) | Lógica genérica, mas sem `[Content_Types].xml` e sem API própria. `strict_to_transitional` e `join_split_run_properties` são WML |
| XML | `docx/xml.rs` | Utilitários genéricos (`find_child`, `f32_attr`, `emu_to_pts`, `twips_to_pts`, `parse_on_off`, `mc_selected_branch`), ao lado de helpers `wml_*` e `math_*` |
| Relacionamentos | `docx/mod.rs` | Genérico |
| Tema | `docx/theme.rs` | DrawingML (`a:theme`), igual nos três formatos. O mapeamento de fontes do tema (`resolve_font`, `w:rFonts` + `w:hint`) é WML |
| Cores | `docx/color.rs` (transformações `lumMod`, `tint`, `shade`, …), `pdf/color.rs` | Transformações genéricas. `pdf/color.rs` mistura cor com bordas de parágrafo |
| Estilos | `docx/styles.rs` (1.367 linhas) | **Específico de WML** (`w:style`, `basedOn`, `docDefaults`, latentStyles). XLSX (`cellXfs`) e PPTX (lstStyle, placeholders) são outra coisa |
| Numeração | `docx/numbering.rs` | WML. Os formatadores de número (romanos, letras, CJK, circulados) podem servir para `buAutoNum` do PPTX |
| Fontes | `fonts/` | Quase genérica: descoberta, cache, subsetting, kerning, métricas. Acoplada a `model::Run` (chave de fonte), `FontTable` (`w:fonts`) e a métricas do Word |
| Medição de texto | `fonts/mod.rs` (`FontEntry::word_width`, `scaled_advances`, `kern_1000`, `char_width_1000`) | Genérica |
| Quebra de linha | `pdf/layout.rs` (4.995 linhas), `line_sizing.rs`, `line_metrics.rs`, `bidi.rs` | **Específica do Word** na prática (ver 3.3). `unicode-linebreak` e `breaks_between` são genéricos |
| Escrita de PDF | `pdf-writer` (externa), `pdf/canvas.rs`, `pdf/objstm.rs`, `pdf/images.rs`, `fonts/embed.rs`, `pdf/assembly.rs`, `pdf/tagging.rs` | Canvas e object streams são genéricos. Imagens, montagem e tagging são parcialmente acoplados |
| Lista de exibição | `src/display.rs` | **Genérica e pública**. É a melhor fronteira já existente no projeto |
| Geometria | `geometry/` | DrawingML puro (`prstGeom`, `custGeom`, `prstTxWarp`). Depende só de `model::CustomGeometry` |
| Gráficos | `model/chart.rs`, `docx/charts.rs`, `docx/chartex.rs`, `pdf/charts*.rs` (~4,5 mil linhas) | DrawingML Chart, igual em XLSX e PPTX |
| SmartArt, WordArt | `docx/smartart.rs`, `pdf/smartart.rs`, `docx/wordart.rs`, `pdf/wordart.rs` | DrawingML (o PPTX usa os mesmos) |
| Imagens e metafiles | `docx/media.rs`, `docx/emf.rs`, `docx/wmf.rs`, `docx/svg.rs`, `pdf/emf.rs`, `pdf/svg.rs`, `pdf/images.rs` | Genéricos |
| Equações | `math/`, `docx/math.rs` | OMML. O PPTX usa o mesmo OMML (`a14:m`) |
| Seções, cabeçalhos, notas, campos, comentários, revisões, frames, floats com wrap, tabelas WML | `docx/*`, `pdf/*` | Específicos de DOCX |

---

## 2. Acoplamento e esforço de extração por parte genérica

Escala de esforço: **P** (horas, cópia com ajustes), **M** (alguns dias,
precisa trocar tipos ou criar traits), **G** (semanas, redesenho).

| Parte | Acoplamento ao DOCX | O que prende | Esforço | Comentário |
|---|---|---|:-:|---|
| ZIP/OPC + rels | Baixo | `ParseContext` genérico sobre `R: Read + Seek`; helpers `pub(super)` | **P** | Na prática compensa reescrever ~300 linhas como um crate `opc` com `Package { part(name), rels(part), content_type(part) }`. Acrescente **limite de tamanho por parte** (hoje `read_to_end` não tem teto; ver 4.4) |
| XML helpers | Baixo | constantes de namespace WML misturadas | **P** | Separar em `xml_util` (unidades, atributos, MC) + namespaces por formato |
| Tema | Baixo-médio | importa `parse_hex_color`, `read_zip_text` e `color::ColorTransforms` de `docx`; lê direto do ZIP | **P–M** | Valor alto para PPTX e XLSX (cores de tema, fontes major/minor, fill styles) |
| Transformações de cor | Médio | `docx/color.rs` importa `styles::ThemeFonts` | **P–M** | Separar a resolução de `schemeClr`/`srgbClr` + transformações em módulo puro |
| Fontes | **Médio** | `font_key(run: &Run)`; `FontContext` carrega `&FontTable` de `w:fonts` (família, panose) para escolher fallback; `FontEntry` guarda `pdf_writer::Ref` e métricas próprias do Word (`grid_line_ratio`, 1,3× do Leste Asiático, `drop_slack_ratio`) | **M** | Trocar `Run` por uma chave `(família, bold, italic)` e `FontTable` por uma trait de "dica de fallback". As métricas do Word podem ficar como campos opcionais. Atenção: o índice de fontes é um `static Mutex` global (`fonts/discovery.rs:34`) |
| Medição de texto | Baixo (dentro de `FontEntry`) | só `FontEntry` | **P** (com as fontes) | `word_width`, `scaled_advances` e kerning saem junto com o crate de fontes |
| Quebra de linha / layout de parágrafo | **Alto** | `build_paragraph_lines` recebe `&RenderContext` (sections, footnote marks, docGrid, mapas de imagem por ponteiro `Arc`…), `&[Run]`, `ParagraphProps`; tabs, CJK, justificação mista, floats | **G** | **Não extrair.** Escreva um motor de texto menor (ver 3.3) e copie funções pontuais: `breaks_between`, `split_preserving_spaces`, `smallcaps_segments`, `caps_word` |
| BiDi | Médio | opera sobre `TextLine`/`WordChunk` de `layout.rs` | **M** | Útil para conteúdo RTL. Reaproveite a lógica de reordenação, não os tipos |
| Canvas / escrita PDF | Baixo | `canvas.rs` usa `display.rs` + `pdf_writer`; gravação via `thread_local` | **P** | Copiável quase inteiro. Desacople a gravação da lista de exibição do `thread_local` |
| Object streams (`objstm.rs`) | Nenhum | — | **P** | Copiar |
| Subsetting / embutimento (`fonts/embed.rs`) | Baixo-médio | `FontContext`, `FontRefs` | **M** (com as fontes) | Usa `subsetter` e `ttf-parser`; o código de ToUnicode/W é reaproveitável |
| Imagens (`pdf/images.rs`, `docx/media.rs`) | Médio | `model::EmbeddedImage`, sete mapas de nomes por tipo (o próprio roadmap lista como dívida) | **M** | Decodificação, crop (`srcRect`), `a:lum`, reamostragem a 192 ppi e efeitos são DrawingML e servem para os outros formatos |
| Geometria (`geometry/`) | **Muito baixo** | só `model::CustomGeometry` | **P** | Maior ganho por esforço: ~19 mil linhas, das quais ~17,7 mil são geradas por `tools/src/bin/generate_shapes.rs` |
| `pdf/shape_path.rs` | Baixo | `ShapeGeometry`, `Content` | **P** | Converte geometria avaliada em path PDF |
| Gráficos | Médio | `render_chart(&InlineChart, &mut Content, x, y, &HashMap<String, FontEntry>, …)`; o parser importa helpers de `docx` | **M** | Valor alto: XLSX e PPTX têm gráficos. O modelo `chart.rs` não tem dependências |
| SmartArt / WordArt | Médio | modelos em `model/drawing.rs`; WordArt depende de `geometry` text warps | **M** | Alto para PPTX |
| EMF/WMF/SVG | Baixo | `pdf/emf.rs` usa `FontEntry` para texto EMF | **P–M** | Aparecem em PPTX (ícones, imagens antigas) |
| Equações (`math/`) | Médio | `model::math` | **M** | Útil para PPTX com equações; baixa prioridade |
| Tagging PDF/UA (`tagging.rs`, `assembly.rs`) | Alto | tags e listas do Word, árvore montada em `assembly.rs` | **G** | Reescrever para o seu caso. A estrutura (MCIDs, ParentTree) serve como referência |
| Lista de exibição (`display.rs`) | Nenhum | — | **P** | Bom candidato a **IR de saída comum** entre conversores |

**Soma da extração da "base"** (OPC, XML, tema/cor, fontes+medição+embed,
canvas/objstm/imagens, geometria+shape_path, display list): esforço **M–G**.
É uma etapa considerável, mas mecânica. Gráficos, SmartArt e WordArt são uma
segunda etapa **M** cada.

---

## 3. Modelos intermediários para PPTX e XLSX

### 3.1 PPTX

PPTX não tem fluxo de texto entre páginas: cada slide vira uma página e cada
shape tem posição absoluta. O difícil é a **herança** (master → layout →
slide) e o **texto dentro de caixas**.

```rust
struct Presentation {
    slide_size: Size,                 // p:sldSz (EMU → pt)
    theme: Theme,                     // reaproveitado
    default_text_style: ListStyle,    // p:defaultTextStyle
    slides: Vec<Slide>,               // ignorar show="0" (ocultos) por opção
}
struct Slide {
    background: Option<Fill>,         // p:bg / bgRef (resolvido slide→layout→master)
    shapes: Vec<ShapeNode>,           // ordem z = ordem no spTree
    color_map: ColorMap,              // p:clrMap do master + clrMapOvr do layout/slide
}
enum ShapeNode {
    Group { xfrm: GroupXfrm /* off, ext, chOff, chExt, rot, flip */, children: Vec<ShapeNode> },
    Shape(Shape), Picture(Picture), Connector(Connector),
    GraphicFrame(Frame),              // a:tbl, c:chart, dgm (SmartArt), OLE
}
struct Shape {
    xfrm: Xfrm,                       // off, ext, rot (60000 = 1°), flipH, flipV
    geometry: ShapeGeometry,          // reaproveitado (geometry/)
    fill: Fill, line: Line, effects: Effects,   // DrawingML, reaproveitado
    text: Option<TextBody>,
    placeholder: Option<PlaceholderRef>,        // type + idx → herança
}
struct TextBody {
    body: BodyProps,                  // insets, anchor t/ctr/b, wrap, vert, numCol, rot
    autofit: AutoFit,                 // none | spAutoFit | normAutofit{fontScale, lnSpcReduction}
    paragraphs: Vec<TextPara>,        // cada um com level 0..8, pPr e runs já resolvidos
}
```

**Herança a resolver no parse** (deixando o IR já "achatado", como o docxide
faz com estilos do Word): para cada propriedade de parágrafo ou run, a ordem é

1. run / pPr local;
2. `a:lstStyle` do próprio shape;
3. placeholder correspondente no **layout** (por `type`+`idx`);
4. placeholder correspondente no **master**;
5. `p:txStyles` do master (`titleStyle` / `bodyStyle` / `otherStyle`) no nível `lvl`;
6. `p:defaultTextStyle` da apresentação;
7. tema (fontes `+mj-lt` / `+mn-lt`, cores via clrMap).

A geometria (`xfrm`) também é herdada do placeholder quando o slide omite.
Transformações: compor matrizes de grupo (`chOff/chExt → off/ext`), rotação
em torno do centro e flips, e aplicar na `Content` com `cm`. O canvas já
expõe `transform`.

**O que do motor de texto reaproveitar:**

- Direto: resolução e substituição de fontes, medição (`FontEntry`), kerning,
  subsetting, codificação, `unicode-linebreak`, regras de quebra
  (`breaks_between`), caixa alta e versalete, desenho de sublinhado e tachado
  (métricas `underline`/`strikeout` de `FontMetrics`).
- Como referência: `pdf/textbox_render.rs` (o textbox do Word é o análogo
  mais próximo de um shape com texto: insets, ancoragem vertical, autofit),
  `list_label.rs` (marcadores), `bidi.rs`.
- Novo: um layout de parágrafo **simples** (greedy por largura, alinhamento,
  espaçamento `spcPct`/`spcPts`, `spcBef`/`spcAft`, indentação e marcador por
  nível) e o `normAutofit`. O PowerPoint grava `fontScale` e
  `lnSpcReduction` já calculados; aplique esses valores em vez de recalcular.

### 3.2 XLSX

XLSX é uma grade esparsa. O conversor precisa de **formatação de números**,
**conversão de larguras** e **paginação de impressão**. Nenhuma dessas existe
no docxide.

```rust
struct Workbook {
    sheets: Vec<Sheet>,               // ordem de workbook.xml; pular state="hidden"
    styles: Styles,                   // numFmts, fonts, fills, borders, cellXfs, cellStyleXfs, dxfs
    theme: Theme,                     // reaproveitado
    shared_strings: Vec<RichText>,
    defined_names: DefinedNames,      // _xlnm.Print_Area, _xlnm.Print_Titles
    date1904: bool,
}
struct Sheet {
    default_col_width: f32, default_row_height: f32,     // sheetFormatPr
    cols: Vec<ColRange>,              // min..max, width (caracteres), hidden, style
    rows: BTreeMap<u32, RowProps>,    // ht, customHeight, hidden, style
    cells: BTreeMap<(u32, u32), Cell>,// valor em cache (<v>), tipo t=, estilo s=, rich text
    merges: Vec<CellRange>,
    page: PageSetup,                  // paperSize, orientation, scale, fitToWidth/Height,
                                      // pageOrder, margins, header/footer (&P &N &D &A …),
                                      // printOptions (gridLines, headings, centered)
    breaks: (Vec<u32>, Vec<u32>),     // rowBreaks / colBreaks manuais
    drawings: Vec<Anchored>,          // twoCellAnchor/oneCellAnchor → gráficos e imagens
    cond_formats: Vec<CondFormat>,    // fora do MVP
}
```

**Layout específico do Excel:**

- **Largura de coluna**: `width` está em caracteres da *maximum digit width*
  (MDW) da fonte do estilo Normal. A conversão para pixels é
  `trunc(((256·w + trunc(128/MDW)) / 256) · MDW)`, com MDW medido na fonte
  padrão (Calibri 11 → 7 px a 96 dpi; Aptos nos arquivos novos). O docxide
  fornece a medição da fonte, mas não essa regra.
- **Altura de linha**: `ht` quando `customHeight`; senão, altura automática
  pela maior fonte da linha e por linhas quebradas (`wrapText`).
- **Texto na célula**: alinhamento horizontal (geral = números à direita,
  texto à esquerda), vertical, `indent`, `wrapText`, `shrinkToFit`,
  `textRotation`, transbordo para células vizinhas vazias (só sem wrap e só
  para texto), `####` para número que não cabe.
- **Formatação de números**: códigos `numFmt` (seções `;`, datas, `0.00`,
  `#,##0`, `%`, notação científica, cores `[Red]`, condicionais), os IDs
  embutidos 0–49 e a dependência de locale. É a maior peça sem equivalente
  no docxide.
- **Paginação**: área de impressão, linhas e colunas de título repetidas,
  ordem "abaixo e depois acima" × "acima e depois abaixo", `fitToWidth`/`Height`
  (escala uniforme) ou `scale`, quebras manuais, centralização, margens,
  cabeçalho e rodapé com códigos `&`.
- **Mesclagens**: desenhar o conteúdo da célula superior esquerda no retângulo
  inteiro e suprimir as bordas internas.
- **Bordas**: estilos `thin`/`medium`/`thick`/`dashed`/`dotted`/`double`/`hair`
  e conflito entre células vizinhas. `pdf/cell_draw.rs` e `pdf/helpers.rs`
  (geometria de bordas, incluindo dupla) servem de referência.

**O que do motor de texto reaproveitar:** fontes (resolução, medição,
embutimento), quebra greedy para `wrapText` (com `unicode-linebreak`), o
desenho de texto via `Content`, gráficos (ganho alto: gráficos de planilha
usam o mesmo `c:chartSpace`) e imagens. O layout de parágrafo do Word não
serve.

### 3.3 Por que o layout de texto do Word não serve

`pdf/layout.rs` (`build_paragraph_lines`, `LineOpts`, `CjkLayout`,
`MixedJustify`) e `line_sizing.rs` implementam regras derivadas das
exportações do Word: altura de linha pela tabela `hhea`/`win` com regras do
Word, grade `docGrid`, quantização de baseline em 0,25 pt, compressão de
pontuação, justificação distribuída, tabs com líder, regiões de wrap ao redor
de floats, hífens opcionais. O Excel e o PowerPoint usam **outras** regras de
altura de linha e espaçamento (o PowerPoint usa `lnSpc` percentual sobre a
altura da fonte, o Excel usa a altura da linha da grade). Adaptar esse código
seria mais caro e arriscado que escrever um layout de parágrafo de 500 a
1.500 linhas sobre o crate de fontes.

---

## 4. Qualidade do código

### 4.1 Testes

- **1.249 fixtures** com PDF de referência exportado pelo Word
  (`tests/fixtures/`: 1.046 `cases`, 185 `scraped` reais, 10 de hifenização,
  8 de fontes), comparados visualmente por **Jaccard** de pixels de tinta e
  **SSIM** com busca vertical (`tests/suite/visual_comparison.rs`,
  `tests/common/metrics.rs`). As notas aceitas ficam versionadas em
  `tests/baselines.json`.
- Suítes adicionais: acessibilidade (veraPDF PDF/UA-1 + paridade da árvore de
  estrutura), limites de texto, geometria de página, contagem de imagens,
  tamanho de arquivo, posições de bookmark, velocidade.
- **~368 testes unitários** (`#[test]`) em ~62 arquivos de `src/`, que cobrem
  parsing de XML, fontes, geometria, EMF/WMF, campos, OMML.
- `tools/convert_scan.py` roda o CLI em todas as fixtures com timeout para
  achar travamentos e crashes. Ele existe porque já houve loops infinitos no
  layout.
- **Limitações**: (1) a suíte visual depende do repositório **privado** de
  fontes `sverrejb/docxide-pdf-assets`; sem ele, segundo o `CLAUDE.md`, todas
  as notas caem para Arial. (2) As referências vêm do Word para Mac
  (`tools/word_export.py`). (3) Não há fuzzing nem testes de propriedade.
  (4) Não há medição de cobertura de linhas: a "cobertura" é por fixture.
  O *harness* é reaproveitável. Copiar `tests/common/metrics.rs` e o fluxo
  "fixture + referência + baseline" dá ao XLSX/PPTX um ciclo de validação
  pronto (com referências exportadas pelo Excel ou PowerPoint).

### 4.2 Erros

- `Error` é `#[non_exhaustive]`, com `Display` e `std::error::Error`, e tem
  uma só variante, `InvalidDocx(String)` (não é ZIP, ou não há
  `word/document.xml` com corpo legível). Não expõe mais `zip::ZipError` nem
  `roxmltree::Error`: a 0.22 cumpriu o plano de
  `current_focus/public-api-0.22.md`.
- O parsing é **tolerante por desenho**: partes ausentes viram `None`
  (`read_zip_text` retorna `Option`), atributos inválidos caem em padrões.
  Para um conversor isso é bom: documentos levemente corrompidos ainda geram
  PDF. O custo é que **falhas silenciosas** não aparecem como erro, só como
  diferença visual.
- A API é uma função só desde a 0.22: `convert(&[u8], &ConvertOptions) ->
  Result<Conversion, Error>` (as sete `convert_*` saíram). As opções são um
  construtor (`ConvertOptions::new().font_dirs(…).font_cache(…)`, também
  `revisions`, `resample_pictures`, `font` para fontes em memória,
  `system_fonts`, `compression`, `display_list`); a biblioteca não lê
  variáveis de ambiente. `Conversion` traz `pdf`, `bookmarks`,
  `missing_fonts` (fontes pedidas que nenhuma face atende) e `display`
  (lista de exibição por página). `ConvertOptions` e `Conversion` também
  são `#[non_exhaustive]`: o upstream promete crescer por campos e métodos
  novos, não por funções. O `office_pdf::convert` usa essa API (só o
  `pdf`).

### 4.3 `unsafe`

Duas ocorrências, ambas `memmap2::Mmap::map` sobre arquivos de fonte
(`src/fonts/discovery.rs:275` e `:328`). É o uso padrão. O risco teórico é
comportamento indefinido se o arquivo de fonte for truncado ou alterado
enquanto está mapeado; num servidor com diretório de fontes controlado, o
risco é desprezível. Não há outro `unsafe`, FFI ou `transmute`.

### 4.4 Panics com entrada malformada

- Há ~966 `.unwrap()` em `src/`, mas **quase todos estão em módulos
  `#[cfg(test)]`**. No código de produção restam cerca de 45 sítios
  (`unwrap`/`expect`/`unreachable!`), e a maioria é invariante interna:
  `expect("font registered")` em `pdf/layout.rs`, `last_mut().unwrap()` logo
  após um `push`, `char::from_u32` em faixas constantes em `numbering.rs`,
  `le_i32(...).unwrap()` em `docx/emf.rs:39` e `:417`, precedidos de checagem
  de tamanho.
- Os sítios que mais merecem atenção são os que dependem do *estado montado
  a partir da entrada*: `para.image.as_ref().unwrap()`
  (`pdf/header_footer.rs:1472`, `pdf/paragraph.rs:2904`),
  `para.frame_props.as_ref().unwrap()` (`header_footer.rs:1802`),
  `nested_table.position.as_ref().unwrap()` (`table_layout.rs:1321`),
  `expect("one strip per line")` em `bidi.rs`, `assembly.rs:497–523`. Eles
  provavelmente são protegidos por checagens anteriores, mas sem fuzzing não
  há garantia.
- Os parsers binários (EMF, WMF, imagens) usam leitores `Option`
  (`le_u32`, `le_i32`), mas há fatiamento direto (`payload[32..96]`) depois
  de checar o comprimento. Esses são os primeiros alvos para fuzzing.
- **A biblioteca não usa `catch_unwind`** (só o harness de testes, em
  `tests/common/mod.rs:275`) e **não limita o tamanho das partes
  descompactadas** (`read_to_end` sem teto: um *zip bomb* consome memória).
  Também pode haver loops em layout, como mostra o `convert_scan.py`.
- **Para produção, independentemente da opção escolhida**: rode a conversão em
  um processo ou worker separado, com timeout e limite de memória, ou ao
  menos em thread com `catch_unwind` + timeout; limite o tamanho da entrada.
- Estado global: `thread_local!` em `pdf/canvas.rs` (gravação),
  `pdf/line_render.rs` (barras de alteração) e `pdf/bookmarks.rs`, além de um
  `static Mutex` para o índice de fontes. Conversões em threads diferentes
  são seguras; o estado por thread é resetado a cada chamada. Num pool async
  que move tarefas entre threads, chame a conversão dentro de `spawn_blocking`.

### 4.5 Dependências

Enxutas e todas permissivas: `zip` 9 (MIT), `roxmltree` 0.21, `pdf-writer`
0.14, `ttf-parser` 0.25, `subsetter` 0.2, `image` 0.25 (sem features
pesadas), `png`, `miniz_oxide`, `memmap2`, `unicode-linebreak`, `log`
(MIT e/ou Apache-2.0). `clap` e `env_logger` são opcionais (feature `cli`).
Não há dependências C. Edition 2024 exige Rust ≥ 1.85.

Ponto de atenção: **não há shaping OpenType completo** (nenhum
`rustybuzz`/HarfBuzz). Existe kerning por pares (kern/GPOS) e formas de
apresentação árabes (`docx/arabic.rs`), mas não GSUB geral: ligaduras,
scripts indianos e tailandês ficam limitados. Isso vale também para o que
você reaproveitar.

### 4.6 Licença e manutenção

- **Apache-2.0**: permite uso comercial, modificação e redistribuição em
  código fechado. Ao copiar arquivos, mantenha o `LICENSE`, preserve os
  avisos de copyright e marque os arquivos modificados. O repositório não tem
  `NOTICE`, então não há texto adicional a repassar. Há concessão explícita de
  patentes.
- **Manutenção**: 2.226 de 2.456 commits são de um único autor, com
  desenvolvimento intenso e assistido por agentes e quebras de API frequentes
  (pré-1.0). Há muita dívida de estrutura reconhecida no próprio roadmap
  (seis cálculos de altura de linha em `pdf/mod.rs`, cinco cópias de desenho
  de imagem, layout de textbox repetido quatro vezes). Isso não atrapalha
  quem só copia as partes de DrawingML e fontes, mas pesa contra estender o
  repositório por dentro.

---

## 5. Esforço estimado (em etapas)

Escala por etapa: **P** pequena · **M** média · **G** grande.

### 5.0 Base compartilhada (pré-requisito das duas opções próprias)

| # | Etapa | Esforço |
|---|---|:-:|
| B1 | Crate `opc`: pacote, content types, rels, limite de tamanho por parte | P |
| B2 | Crate `drawingml`: tema, cores e transformações, fills, linhas, geometria (`geometry/` + `shape_path.rs`), imagens (decodificação, crop, reamostragem) | M |
| B3 | Crate `office-fonts`: descoberta, cache, resolução com chave neutra, medição, subsetting e embutimento | M |
| B4 | Crate `pdf-out`: `canvas.rs`, `objstm.rs`, montagem de páginas simples, lista de exibição (`display.rs`) | P–M |
| B5 | Harness visual copiado de `tests/common/` + referências do Excel e do PowerPoint | M |

### 5.1 MVP XLSX

| # | Etapa | Esforço |
|---|---|:-:|
| X1 | Parse: workbook, sheets, sharedStrings, `styles.xml` (fonts, fills, borders, cellXfs, numFmts), cols, rows, merges, pageSetup, margins, defined names | M |
| X2 | Formatação de números: geral, decimais, milhar, %, datas e horas, IDs embutidos, uma localidade | M–G |
| X3 | Grade: larguras pela MDW, alturas automáticas, linhas e colunas ocultas | M |
| X4 | Desenho: preenchimentos, bordas com conflito, texto com alinhamento, wrap, transbordo, `####`, mesclagens | M |
| X5 | Paginação: área de impressão, ordem de páginas, `fitTo`/`scale`, quebras manuais, centralização, cabeçalho e rodapé básicos | M |
| X6 | Robustez e testes: corpus próprio, timeouts, fuzz do parser | M |
| — | *Pós-MVP*: gráficos (reuso, M), imagens e ancoragem (P–M), formatação condicional (M–G), rotação e shrink-to-fit (P–M), rich text (P) | |

**Total do MVP XLSX: ~6 etapas M sobre a base.** O docxide contribui
sobretudo com a base (fontes, PDF, tema) e, depois, com os gráficos. A maior
parte do trabalho específico (formatação de números, larguras, paginação)
**não tem equivalente** no repositório.

**Comparação com o calamine:** o calamine (MIT) lê valores em cache,
tipos, datas, fórmulas como texto e regiões mescladas, e suporta também
xls, xlsb e ods. Ele cobre **parte do X1**. Pelo que se sabe, ele não expõe
de forma completa os estilos de célula, as larguras e alturas, a
configuração de página, os nomes de impressão nem os desenhos, e você
precisaria ler o XML da planilha de qualquer forma (confirme na versão
atual). Como a leitura de valores é a parte barata, o calamine **economiza
pouco** para gerar PDF. Use-o se você precisar aceitar `.xls`/`.ods` ou já o
usa para extrair dados no app. Ele não resolve X2 a X5.

### 5.2 MVP PPTX

| # | Etapa | Esforço |
|---|---|:-:|
| P1 | Parse: presentation, slides, layouts, masters, clrMap/clrMapOvr, ocultos, tema (reuso) | M |
| P2 | Árvore de shapes: grupos e transformações, geometria predefinida e custom (reuso), fills, linhas, pontas de seta, imagens com crop (reuso) | M |
| P3 | Herança de texto em 7 níveis + placeholders (posição e estilo) | M–G |
| P4 | Layout de texto em caixa: insets, ancoragem, wrap, espaçamentos, marcadores e numeração automática, `normAutofit` com os valores gravados | M |
| P5 | Fundo de slide (sólido, gradiente, imagem, `bgRef`) | P |
| P6 | Tabelas `a:tbl` + `tableStyles.xml` | M |
| P7 | Gráficos e SmartArt (reuso; o SmartArt usa o desenho em cache `dsp`, como o docxide) | M |
| P8 | Robustez e testes | M |
| — | *Pós-MVP*: efeitos (sombra, glow; reuso parcial), WordArt (reuso), equações (reuso), EMF/SVG (reuso), notas do apresentador, hyperlinks | |

**Total do MVP PPTX: ~7–8 etapas M sobre a base, mas com reuso alto em P2,
P5 e P7.** É onde o docxide mais ajuda: geometria, cores, imagens, gráficos e
SmartArt estão prontos e testados contra o Word, que usa o mesmo DrawingML.

**Comparação com manter o office2pdf:** ele já está em uso no seu app e
aparece neste repositório como um dos motores comparados em
`tools/engine_compare.py` (só com DOCX). Antes de investir nas etapas P1 a
P8, **meça o office2pdf no seu corpus de PPTX** contra PDFs exportados pelo
PowerPoint, com as métricas de `tests/common/metrics.rs`. Se ele já atinge
fidelidade aceitável, o custo de um PPTX próprio só se paga quando você
precisar de algo que ele não entrega (geometrias raras, gráficos, SmartArt,
fidelidade de fontes, tagging). Uma rota intermediária: manter o office2pdf
e contribuir para ele com as peças DrawingML deste repositório (a licença
permite), se a arquitetura dele aceitar.

---

## 6. Recomendação

### Opções

**(A) Estender este repositório.** Não recomendado.
- O projeto tem escopo declarado ("aproximar a exportação do Word") e um
  único mantenedor principal. Um conversor de XLSX/PPTX dentro dele mudaria
  o escopo e dificilmente seria aceito upstream. Num fork, você carregaria
  ~64 mil linhas de layout do Word que não usa e teria de fazer merge de uma
  base que muda rápido (quebra de API na 0.22, refatorações listadas no
  roadmap).
- A visibilidade é toda `pub(crate)`/`pub(super)`: compartilhar código entre
  formatos dentro da mesma crate exigiria mexer em dezenas de módulos que o
  upstream está reestruturando.
- O processo de testes (fontes privadas, Word para Mac, baselines
  versionadas) é pensado para o DOCX.

**(B) Workspace próprio copiando só a base.** **Recomendado, de forma
incremental:**

```
seu-workspace/
  crates/opc/            ← de docx/mod.rs + xml.rs (reescrito, ~300 linhas)
  crates/drawingml/      ← theme.rs, color.rs, geometry/, shape_path.rs, media.rs,
                           images.rs (parte), charts*, smartart, wordart, emf/wmf/svg
  crates/office-fonts/   ← fonts/ com chave neutra no lugar de model::Run
  crates/pdf-out/        ← canvas.rs, objstm.rs, display.rs, montagem simples
  crates/xlsx2pdf/       ← novo
  crates/pptx2pdf/       ← novo
  (DOCX: dependência docxide-pdf = "=0.21.x" / 0.22, sem fork)
```

Justificativa:
1. **DOCX continua vindo do upstream** como dependência. Você recebe as
   melhorias de fidelidade ao Word sem manter 64 mil linhas.
2. Você **copia só o que é DrawingML, fontes e PDF**, o que tem acoplamento
   baixo a médio (seção 2) e é igual nos três formatos. Isso vale mais para
   PPTX, onde geometria, cores, imagens, gráficos e SmartArt somam dezenas de
   milhares de linhas já validadas.
3. O motor de texto do Word fica de fora. Um layout de texto simples sobre o
   crate de fontes atende células e caixas de texto com muito menos risco.
4. Registre a origem: um `VENDORED.md` com o commit de origem (`6e305e96`),
   a lista de arquivos copiados e as modificações, como pede a Apache-2.0.
   Isso facilita trazer correções de upstream depois (por exemplo, com `git
   diff` dos arquivos de origem entre versões).

**Ordem sugerida:**
1. B1–B4 (base), já com timeout, limite de tamanho e `catch_unwind` na
   fronteira.
2. Medir o office2pdf no seu corpus de PPTX (B5 + referências do
   PowerPoint).
3. XLSX MVP (X1–X6). O ganho é independente do PPTX, e o caminho atual não é
   satisfatório (calamine não renderiza).
4. PPTX MVP **só se** a medição do passo 2 mostrar lacunas que justifiquem;
   até lá, o office2pdf continua em produção.

**(C) Outras vias**, para registro:
- *Propor upstream uma crate `docxide-core`* com DrawingML, fontes e PDF.
  Seria o ideal a longo prazo (sem cópia), mas depende do mantenedor e da
  estabilização pós-0.22. Vale abrir uma issue depois de você ter a sua
  versão funcionando: o recorte que você fizer em (B) serve de proposta
  concreta.
- *LibreOffice headless* para XLSX/PPTX: maior cobertura imediata, mas é uma
  dependência pesada, com processo externo e fidelidade inferior ao
  Office em vários casos.
- *Usar `display.rs` como IR comum*: independente da opção, padronizar a
  saída dos três conversores numa lista de exibição permite um único escritor
  de PDF, rasterização para testes e, no futuro, tagging compartilhado.
