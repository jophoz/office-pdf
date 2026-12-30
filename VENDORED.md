# Código copiado do docxide-pdf

Parte deste workspace foi copiada do [docxide-pdf](https://github.com/sverrejb/docxide-pdf)
(Apache-2.0, © Sverre Johann Bjørke e contribuidores). O texto da licença está
em [LICENSE](LICENSE). O docxide-pdf não tem arquivo `NOTICE`.

- **Origem:** `sverrejb/docxide-pdf`, commit `6e305e96` (versão 0.21.4), 2026-11-19.
- **Para trazer correções do upstream:** no checkout do docxide-pdf, rode
  `git diff 6e305e96..<novo> -- <arquivos de origem abaixo>`, aplique as
  mudanças aqui e atualize o commit desta página.

## `crates/docx-pdf`: nasceu do docxide-pdf inteiro

- **Origem:** `sverrejb/docxide-pdf` `main`, commit `a4f7f499` (versão 0.23.3
  e mais commits), 2026-12-23, com o histórico (`git log -- crates/docx-pdf`).
- **Desde 2026-12-28 não acompanha mais o projeto original**: as correções são
  feitas aqui. A licença (`crates/docx-pdf/LICENSE`) e os créditos ficam.
- **Arquivos modificados** (o histórico tem os detalhes):

| Arquivos em `crates/docx-pdf/src` | Modificações |
|---|---|
| `limits.rs` | novo: limites de bytes, elementos, profundidade, prazo e pixels de efeito; a conversão roda numa thread com pilha de 256 MB |
| `lib.rs`, `error.rs` | `ConvertOptions::timeout` (60 s por padrão) e `Error::Timeout` |
| `math/tests.rs` | só testes: aceitam as fontes do Windows e as de nuvem do Office |
| `docx/xml.rs` e os leitores de `docx/` (`alt_chunk`, `chartex`, `charts`, `images`, `mod`, `runs`, `sections`, `smartart`, `styles`, `tables`, `textbox`, `vml_object`) | números por `num`, finitos e limitados; tetos de comprimento, colunas, pontos de gráfico e tamanho das partes; `w:line` negativo lido como o Word lê |
| `geometry/`, `docx/{emf,wmf,svg}.rs`, os tipos de geometria de `model/drawing.rs` e a leitura de `prstGeom`/`custGeom` de `docx/textbox.rs` | removidos: usa os de `crates/drawingml` (`geometry`, `metafile`, `model`, `geometry_xml`), que tinham as mesmas origens |
| `display.rs`, `pdf/canvas.rs`, `pdf/objstm.rs` | removidos: usa os de `crates/pdf-out`, que tinham as mesmas origens |
| `fonts/`, `fast_hash.rs`, `docx/arabic.rs`, os tipos de fonte de `model/mod.rs`, `is_east_asian_char` e `is_complex_script_char` de `docx/mod.rs` | removidos: usa os de `crates/office-fonts`. O novo `fonts.rs` só reexporta e monta as chaves a partir do `Run` |
| `pdf/emf.rs`, `pdf/svg.rs` | removidos: usa `emf_to_form_xobject` e `svg_to_form_xobject` de `crates/drawingml` |
| vários em `docx/` e `pdf/` | avisos do clippy corrigidos, sem mudar o resultado |
| `pdf/{charts,color,images,layout,mod,page_builder,paragraph,table_layout}.rs` | espessura de linha nunca negativa; tetos de memória em efeitos, PNG e linhas ao lado de flutuantes; gradiente com menos de duas paradas; prazo conferido |
| `pdf/layout.rs`, `pdf/line_render.rs`, `docx/runs.rs` | tabulações: os espaços antes dela sempre contam para a parada, a folga até a parada caiu de 0,5 para 0,005 pt, e o realce e o sombreado são os da própria tabulação (e dos espaços antes dela) |

## Arquivos copiados para as crates compartilhadas

| Aqui | Origem (docxide-pdf) | Modificações |
|---|---|---|
| `crates/office-fonts/src/{lib,cache,composition,discovery,embed,encoding,memory,missing,resolve}.rs` | `src/fonts/*.rs` (`lib.rs` vem do `mod.rs`) | a versão do `docx-pdf`, agora a única. `pub(crate)` → `pub`; `Rules::{Word, Office}` no `FontContext` e no `FontEntry` separa o que foi medido diferente: no Excel e no PowerPoint a cópia embutida vence a fonte de nuvem do Office e empresta outro estilo da família, a Sans Serif Collection entra depois da Cambria Math, e ficam desligadas as regras só medidas no Word (Han caractere a caractere, MV Boli para Thaana, "Arial CYR" e parecidas, espaços en/em na largura do travessão, controles de formato sem glifo, código próprio para `.notdef`, âncoras de marcas); `FontContext::office` e `FontContext::compress` (cada conversor passa o seu compressor); `FontEntry<M>` com `extra: M` no lugar de `math_boxes`; `FontEntry::probe`; `FontEntry::stub` também com a feature `test-util`; `font_key_buf` recebe nome, bold e italic em vez de `model::Run`; `NumberForms` veio de `model/mod.rs`; cache em `office-pdf`; `FontSetup::new`/`from_env` (variáveis `OFFICE_PDF_*`) e `FontIndex::has_family` novos; os testes que pedem o Aptos pulam sem ele |
| `crates/office-fonts/src/fast_hash.rs` | `src/fast_hash.rs` | `pub(crate)` → `pub` |
| `crates/office-fonts/src/arabic.rs` | `src/docx/arabic.rs` | `pub(crate)` → `pub` |
| `crates/office-fonts/src/table.rs` | `src/model/mod.rs` (`FontFamily`, `FontTableEntry`, `FontTable`) | só esses tipos |
| `crates/office-fonts/src/script.rs` | `src/docx/mod.rs` (`is_east_asian_char`, `is_complex_script_char`) | só essas funções |
| `crates/office-fonts/src/testdata/` | `src/fonts/testdata/` | nenhuma |
| `crates/pdf-out/src/{canvas,display,objstm}.rs` | `src/pdf/canvas.rs`, `src/display.rs`, `src/pdf/objstm.rs` | `pub(crate)`/`pub(super)` → `pub`; doc de `display.rs` sem referências à API do docxide; `Image::new` (o struct é `#[non_exhaustive]`, e outros crates precisam construí-lo); `Content` guarda as opacidades de `set_fill_alpha` (`fill_alphas()`), limitadas a 100, para o `DocumentWriter` declarar os `GSa{pct}`; `set_stroke_alpha` (`/CA`, ExtGState `GSs{pct}`, `stroke_alphas()`), que o docxide não tem, e o gravador passa a guardar a opacidade do contorno; `Content::recorded`, que grava sem uma sessão aberta; `set_state` (um ExtGState da página pelo nome, para as máscaras); `set_stroke_pattern` (contorno com padrão; o gravador guarda a cor lisa); `display.rs` volta à versão do `docx-pdf`, que registra também a estrutura de acessibilidade (`Rec::{BeginMarked,BeginTagged,EndMarked}` em `canvas.rs`), sem `#[non_exhaustive]`; `objstm::pack` recebe o compressor de quem chama (zlib-rs no `DocumentWriter`, miniz no DOCX) |
| `crates/drawingml/src/geometry/` | `src/geometry/` | `pub(crate)` → `pub` (`definitions.rs` e `text_warp_definitions.rs` são gerados por `tools/src/bin/generate_shapes.rs` no docxide) |
| `crates/drawingml/src/shape_path.rs` | `src/pdf/shape_path.rs` | `pub(super)` → `pub`; imports de `pdf_out`; `evaluate_shape_geometry` público (o `pptx-pdf` preenche e traça cada caminho à parte); sem `draw_shape_stroke_path`, `render_image_with_clip` e `stroke_image_border` (sem uso) |
| `crates/drawingml/src/geometry_xml.rs` | `src/docx/textbox.rs` (`parse_shape_geometry`, `parse_avlst`, `parse_custom_geometry`, `parse_path_commands`, `collect_dml_points`) | `parse_shape_geometry` → `parse_geometry`, que devolve `None` sem `prstGeom`/`custGeom` (o placeholder herda a sua); `w`/`h` de caminho ≤ 0 ignorados (dividiriam por zero); `stroke="false"` também desliga o traço; testes novos |
| `crates/drawingml/src/model.rs` | `src/model/drawing.rs` (`ShapeGeometry`, `CustomGeometry`, `CustomPathDef`) | só esses tipos + `ShapeGeometry::preset` |
| `crates/drawingml/src/color.rs` | `src/pdf/color.rs` (`fill_rgb`, `stroke_rgb`) e `src/docx/color.rs` (inteiro), mais `resolve_theme_color_key` de `src/docx/mod.rs` | `pub(super)` → `pub`; recebe `Theme` em vez de `ThemeFonts`; transformações com namespace `w14` não são mais aceitas (são WML); **`lumMod`/`lumOff` passam a agir sobre a luminância HSL, e `hsl_to_rgb` arredonda em vez de truncar** (o upstream multiplicava cada canal: "Mais Escuro 25%" de `4472C4` dava `335593`, o Office mostra `2F5597`); **`tint`/`shade` em RGB linear** (medido: shade 75% de `156082` é `115472`); HSL em `f64` com meio arredondado para cima; `preset_color_rgb` público; sem `parse_line_stroke`; testes novos |
| `crates/drawingml/src/theme.rs` | `src/docx/theme.rs` | só a parte DrawingML: `ThemeFonts` → `Theme`, `parse_theme(zip, …)` → `Theme::parse(xml, …)` (XML malformado dá o tema padrão, com `log::warn!`); sem `slot`; `Theme::typeface` (referências `+mn-lt`, `+mj-ea`, …) novo; `Theme::east_asian_typeface` (a fonte da escrita pelo idioma do run, com `major_ea_own`/`minor_ea_own` e `major_scripts`/`minor_scripts`) novo; a resolução de `w:rFonts` (`resolve_font*`, `resolve_east_asia_font*`, `resolve_cs_font_from_node`) ficou no docxide; testes novos; XML lido por `crate::parse_xml`, com teto de 2 milhões de tags |
| `crates/drawingml/src/xml.rs` | `src/docx/xml.rs` (`DML_NS`, `dml`, `f32_attr`, `emu_attr*`, `angle_attr`, `frac_attr`) e `parse_hex_color` de `src/docx/mod.rs` | `pub(super)` → `pub`; `dml` sem `find_child`; `f32_attr` rejeita `NaN`/infinito; `parse_hex_color` exige 6 dígitos hexadecimais (`from_str_radix` aceitava `+12345`) |
| `crates/drawingml/src/picture.rs` | `src/docx/media.rs` (menos `MediaParts`/`read_image_from_zip`) e de `src/docx/images.rs` `apply_blip_props`, `parse_src_rect`, `parse_lum`, `parse_recolor` | `model::EmbeddedImage` → `Picture` (só os campos da imagem: sem moldura, efeitos, alt, rotação); `read_media_part` → `Picture::from_bytes`; `apply_blip_props` → `Picture::with_blip_props`; `image_dimensions` sem EMF/SVG (o tamanho dos vetoriais vem de `metafile::vector_size`; WMF e EMF passam por `metafile::prepare`; `ImageFormat::Emf`/`Svg`); `tile_picture` ignora `sx`/`sy` ≤ 0 e imagem vazia; campos novos `dpi` (`image_dpi`: `pHYs` do PNG, densidade JFIF) e `tile` (`Tile`, lido em `with_blip_props`; `tile_size`); testes novos |
| `crates/drawingml/src/image_embed.rs` | `src/pdf/images.rs` (`Embedder::embed`, `embed_image_xobject` e auxiliares) | sem efeitos (sombra, glow, borda suave, reflexo) e sem `embed_all_images` e os mapas de nomes do Word: `ImageEmbedder::embed` devolve o nome, e o mesmo XObject (ou o mesmo crop) reaproveita o nome; a reamostragem fixa de 192 ppi virou `ImageEmbedder::new(target_ppi: Option<f32>)` (o Excel não reamostra: docs/MEASUREMENTS.md); `draw_image` novo; `embed_image_xobject` dividido em `embed_jpeg`/`embed_raster`; `unwrap`/`expect` trocados por `Option`; `Image::new` no lugar da expressão de struct; testes do Word trocados por testes sobre `Picture`; **imagem acima de 128 Mpx (`MAX_PIXELS`: o teto de 512 MiB do `image` em RGBA de 8 bits) não é decodificada e sai como o marcador 1×1, e o decodificador reserva do `png` (`decode_png_raw`, `palette_png`) respeita o mesmo teto** (um PNG que declarava 60000×60000 alocava 14 GB e abortava o processo); EMF e SVG viram Form XObjects por `metafile::form_xobject`, e `ImageEmbedder::with_fonts(&FontIndex)` registra, por imagem, as faces do texto do EMF só com os caracteres dela (`Mf1`, `Mf2`…); `opacity_mask` (a transparência da imagem no quadro, para a sombra) e `ImageEmbedder::name` público; `embed` só reserva as referências (a imagem e uma extra, para a máscara ou a paleta) e `ImageEmbedder::flush` codifica as imagens em várias threads, na ordem em que entraram, com no máximo `MAX_PIXELS` em decodificação ao mesmo tempo (durante uma gravação de `canvas`, codifica na hora); compressão por `pdf_out::deflate` (zlib-rs) |
| `crates/drawingml/src/metafile/{emf,wmf,svg}.rs` | `src/docx/{emf,wmf,svg}.rs` | caminhos dos testes (`crate::picture`); em `parse_header`, `unwrap()` → `unwrap_or(0)`; `EmfRecord::Ellipse` (registro 42, antes ignorado); `wmf_to_emf` traduz `META_RECTANGLE` e `META_ELLIPSE` (o retângulo e a elipse que o GDI grava) para os registros 43 e 42 do EMF; XML lido por `crate::parse_xml`, com teto de 2 milhões de tags |
| `crates/drawingml/src/metafile/{emf_pdf,svg_pdf}.rs` | `src/pdf/emf.rs`, `src/pdf/svg.rs` | imports de `pdf_out::canvas`, `office_fonts` e `super::emf`/`super::svg`; a recoloração (`a:lum`) vem de quem chama, porque a do Word e a do PowerPoint diferem; `Ellipse` desenhada com quatro Béziers e preenchida pela regra do enrolamento |
| `crates/drawingml/src/metafile/mod.rs` | escrito aqui | `prepare`, `vector_size`, `stated_size` (o tamanho físico gravado no metafile), `emf_text`, `form_xobject` sobre os módulos acima |
| `crates/visual-test/src/metrics.rs` | `tests/common/metrics.rs` | sem `rayon` (renderização sequencial); `mutool()` lê `OFFICE_PDF_MUTOOL`; `mutool_available()` novo; caminhos passados como `OsStr` em vez de `to_str().unwrap()` |
| `docs/REUSE_ANALYSIS.md` | análise escrita para este projeto | — |

Em todos esses arquivos os avisos do `cargo clippy` foram corrigidos
(`FormulaOp::from_str` virou `parse`) e `Content::set_line_width` recusa
largura negativa ou não finita.

`cargo fmt` foi aplicado depois da cópia, o que reformatou algumas linhas.
Para comparar com o upstream, use `git diff -w` ou rode `cargo fmt` no
docxide antes.

Código escrito aqui, sem origem no docxide: `crates/office-fonts/src/metrics.rs`, `crates/office-fonts/src/eot.rs` (segue a especificação EOT e a MicroType Express do W3C), `crates/drawingml/src/props.rs`,
`text.rs`, `pattern.rs` (os bitmaps vêm do PDF do PowerPoint) e `path_shade.rs` (a tabela vem do `presetShapeDefinitions.xml` do ECMA-376),
`crates/pdf-out/src/shading.rs` (a costura de funções segue
`src/pdf/assembly.rs`), `crates/pdf-out/src/tiling.rs`, `crates/pptx`, `crates/pptx-pdf`, `crates/drawingml-pdf`, `crates/pdf-probe`, `crates/visual-test/src/lib.rs` e `tests/visual.rs`, `tools/office-export`, `crates/text-layout`, `crates/xlsx`, `crates/xlsx-pdf`, `crates/pdf-out/src/document.rs` (o XMP, o Info e o catálogo seguem `src/pdf/assembly.rs`), `crates/opc` (baseado nas ideias
de `read_zip_*`, `part_path` e `parse_rels_xml` de `src/docx/mod.rs`) e
`crates/office-pdf/src/picture.rs`, `crates/smoke`.
