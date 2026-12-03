# CLAUDE.md

office-pdf: conversores XLSX e PPTX → PDF em Rust, sobre crates compartilhadas
copiadas do docxide-pdf (DOCX fica com o docxide-pdf, usado como dependência).
Leia [README.md](README.md), [docs/ROADMAP.md](docs/ROADMAP.md) e, para o
porquê, [docs/REUSE_ANALYSIS.md](docs/REUSE_ANALYSIS.md).

## Comandos

```bash
cargo build | cargo test --workspace | cargo clippy --workspace --all-targets | cargo fmt
cargo run -p smoke -- target/smoke.pdf [Fonte]
cargo test -p visual-test -- --nocapture         # compara com as referências (precisa do mutool)
cargo run -p pdf-probe -- images|ops <pdf> [pág] # imagens, cores e posições de texto de um PDF
powershell -NoProfile -ExecutionPolicy Bypass -File tools\office-export\generate-all.ps1 [-Case nome]
```

Fixtures: `tests/fixtures/<xlsx|pptx>/<caso>/` com `generate.ps1`, `input.*` e
`reference.pdf`. O `generate.ps1` cria o arquivo pelo próprio Excel ou
PowerPoint (COM) e exporta a referência com o exportador do Office. Nunca edite
`input.*` ou `reference.pdf` à mão: mude o script e regenere. Propriedades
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

## Regras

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
