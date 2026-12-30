# CLAUDE.md

office-pdf: conversores DOCX, XLSX e PPTX → PDF em Rust. O DOCX é o
`crates/docx-pdf`, que nasceu do docxide-pdf e desde 2026-12-28 segue por conta
própria; XLSX e PPTX são próprios, sobre crates compartilhadas copiadas do docxide-pdf. O crate
`office-pdf` é a entrada única (`office_pdf::convert`, CLI `office-pdf`).
Leia [README.md](README.md), [docs/ROADMAP.md](docs/ROADMAP.md) e, para o
porquê, [docs/REUSE_ANALYSIS.md](docs/REUSE_ANALYSIS.md).

## Comandos

```bash
cargo build | cargo test --workspace | cargo clippy --workspace --all-targets | cargo fmt
cargo run -p office-pdf -- [--timeout S] [--max-memory MB] entrada.docx|xlsx|pptx|svg|emf|wmf [saída.pdf]
cargo run -p smoke -- target/smoke.pdf [Fonte]
cargo test -p visual-test -- --nocapture         # compara com as referências (precisa do mutool)
cargo test -p visual-test --test engines -- --ignored --nocapture  # o office2pdf nas mesmas fixtures
cargo run -p pdf-probe -- images|ops <pdf> [pág] # imagens, cores e posições de texto de um PDF
powershell -NoProfile -ExecutionPolicy Bypass -File tools\office-export\generate-all.ps1 [-Case nome]
```

Fixtures: `tests/fixtures/<xlsx|pptx>/<caso>/` com `generate.ps1`, `input.*` e
`reference.pdf`. O `generate.ps1` cria o arquivo pelo próprio Excel ou
PowerPoint (COM) e exporta a referência com o exportador do Office. Nunca edite
`input.*` ou `reference.pdf` à mão: mude o script e regenere. O que o modelo
de objetos não alcança o script grava no XML (`Edit-PackageParts`,
`Set-First`) e exporta o arquivo reaberto (`Export-PresentationPdf`), como
em `probe-text-inheritance`. Propriedades
que dependem do idioma (`NumberFormat`, fórmulas) vão por `Set-ComInvariant`
(`common.ps1`): uma atribuição direta passa o pt-BR da thread ao Office. Scripts `.ps1`
ficam em UTF-8 **com BOM** (o PowerShell 5.1 lê os sem BOM como ANSI). O Excel
desta máquina (LTSC) não acha a Aptos Narrow e imprime com Arial: casos
novos fixam a fonte Normal (Calibri 11, como `probe-pagination`). O
mutool vem do `winget install ArtifexSoftware.mutool`; fora do PATH, aponte
`OFFICE_PDF_MUTOOL` para ele. Medições contra o Office: `docs/MEASUREMENTS.md`.

Pontuações aceitas em `tests/baselines.tsv`: o `visual-test` falha se
uma cair ou faltar; grave as novas com `OFFICE_PDF_ACCEPT_BASELINES=1`
(junto de `OFFICE_PDF_REQUIRE_MUTOOL=1`). Elas dependem das fontes da
máquina.

## `crates/docx-pdf` (DOCX)

Nasceu do [docxide-pdf](https://github.com/sverrejb/docxide-pdf) (Apache-2.0),
trazido por `git subtree` com o histórico. **Desde 2026-12-28 não acompanha mais
o projeto original**: é código nosso, corrigido aqui conforme a necessidade. Os
créditos e a licença ficam ([VENDORED.md](VENDORED.md), `crates/docx-pdf/LICENSE`).
Fica **fora do workspace** (`exclude` no `Cargo.toml`): tem `Cargo.lock`, perfis,
`.cargo/config.toml`, `CLAUDE.md` e harness de testes próprios, que valem
quando o cargo roda de dentro de `crates/docx-pdf` (`cargo test --lib`;
`./tools/run-tests.sh`, em bash, para a suíte visual; as fontes de teste vão em
`crates/docx-pdf/fonts/`). O `cargo test --workspace` daqui não roda a suíte do Word.

- Pode editar. Registre em VENDORED.md os arquivos do docxide que passar a
  modificar (a Apache-2.0 pede que a mudança seja sinalizada).
- Número lido do XML passa por `docx::xml::num` (finito e limitado), e o que
  o arquivo pode custar (bytes, elementos, profundidade, prazo, pixels de
  efeito) fica em `src/limits.rs`.
- Formas e metafiles vêm de `crates/drawingml` (`geometry`, `geometry_xml`,
  `metafile`), as fontes de `crates/office-fonts` e a escrita do PDF de
  `crates/pdf-out`: uma correção ali vale para os três formatos. Regra de
  fonte medida só no Word, ou diferente no Excel e no PowerPoint, entra sob
  `office_fonts::Rules`. O DOCX comprime com miniz (`compression.rs`), os
  outros com zlib-rs.
- Não importe módulos internos dele nos crates de XLSX/PPTX: o que for comum
  passa pelas crates compartilhadas (`office-fonts`, `drawingml`, `pdf-out`).

## Regras

- **`cargo clippy` sem avisos**, aqui e em `crates/docx-pdf`. Exceção pontual:
  `#[allow]` com o motivo; as do estilo do `docx-pdf` ficam em `[lints.clippy]`
  do `Cargo.toml` dele.
- **Pânico vira erro e prazo** por `opc::guard`; leitura de atributos de XLSX e
  PPTX por `opc::xml`. Não repita esses auxiliares num crate.
- **Código copiado do docxide-pdf**: toda mudança num arquivo listado em
  [VENDORED.md](VENDORED.md) entra também na coluna "Modificações" dele. Ao
  copiar um arquivo novo, acrescente a linha com origem e commit.
- **Não copie o motor de layout do Word** (`pdf/layout.rs`, `line_sizing.rs`,
  `bands.rs` …). XLSX e PPTX têm regras próprias; o layout de texto é o
  crate `text-layout`, sobre `office-fonts`.
- **Coordenadas**: as geometrias de `drawingml` saem no espaço do PDF (y para
  cima), com origem no canto inferior esquerdo da caixa.
  `shape_text_rect` devolve `(da esquerda, de baixo, w, h)`.
- **Entrada malformada nunca derruba o processo**: nada de `unwrap` sobre
  dados do arquivo; partes lidas só pelo `opc` (que aplica limites de tamanho).
- Regras de layout se derivam de PDFs exportados pelo Excel e pelo PowerPoint,
  nunca de constantes ajustadas para um caso.
- Variáveis: `OFFICE_PDF_FONTS` (diretórios extras, `;` no Windows),
  `OFFICE_PDF_NO_FONT_CACHE=1`, `OFFICE_PDF_MUTOOL`, `OFFICE_PDF_REQUIRE_MUTOOL=1`
  (sem o mutool, os testes visuais falham em vez de pular; use no CI e antes
  de aceitar baselines).
