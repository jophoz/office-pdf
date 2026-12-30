# office-pdf

Conversores de DOCX, XLSX e PPTX para PDF em Rust. O DOCX
(`crates/docx-pdf`) nasceu do [docxide-pdf](https://github.com/sverrejb/docxide-pdf)
e hoje é mantido aqui, sem acompanhar o projeto original. XLSX e PPTX são próprios, sobre uma base
compartilhada de pacote OPC, DrawingML, fontes e escrita de PDF, que também foi
copiada do docxide-pdf: veja [VENDORED.md](VENDORED.md). O motivo e o plano
estão em [docs/REUSE_ANALYSIS.md](docs/REUSE_ANALYSIS.md).

## Crates

| Crate | O que faz | Estado |
|---|---|---|
| `office-pdf` | Entrada única: `detect` identifica DOCX, XLSX ou PPTX pela parte principal e `convert` chama o conversor dos três formatos; `picture`: um SVG (pela `svg2pdf`), EMF ou WMF solto vira um PDF de uma página, sem virar pixels; CLI `office-pdf entrada [saída.pdf]`; a planilha sai na hora local | novo, 12 testes |
| `docx-pdf` | DOCX → PDF no estilo do export do Word, a partir do docxide-pdf; workspace próprio, veja o [CLAUDE.md](CLAUDE.md) | feito |
| `opc` | Lê o ZIP do pacote: partes com limite de tamanho (proteção contra zip bomb), content types, relacionamentos; `guard` (pânico vira erro, prazo) e `xml` (atributos e filhos), usados pelos leitores | pronto |
| `office-fonts` | Descoberta de fontes instaladas e das fontes de nuvem do Office (com cache), substituição no estilo do Office, métricas, kerning, medição, subsetting e embutimento no PDF; `eot`: fontes embutidas no PPTX (Embedded OpenType com MicroType Express) decodificadas em TrueType | nasceu do docxide, comum aos três formatos + `eot` e `metrics` próprios, 50 testes |
| `pdf-out` | `Content` (stream de conteúdo que também grava uma lista de exibição), `display` (IR de saída por página), object streams, `DocumentWriter` (páginas, recursos, metadados), `shading` (gradientes axiais e radiais), `tiling` (padrões de ladrilho de uma imagem) | nasceu do docxide, comum aos três formatos + montador próprio, 14 testes |
| `drawingml` | As 187 geometrias predefinidas, geometria custom, text warps, desenho dos paths; tema (`a:theme`) e cores com transformações; imagens (JPEG/PNG/BMP/GIF/TIFF, crop, `a:lum`, duotone, ladrilho, reamostragem; EMF, WMF e SVG em vetor, `metafile`); `pattern`: os 54 padrões predefinidos como o PowerPoint exporta; `props`: `xfrm`, preenchimentos, `a:ln`, `p:style` e a matriz de estilos do tema, com cores resolvidas tarde; `text`: corpo, listas de nove níveis, parágrafos e trechos, com propriedades herdáveis; `chart`: partes de gráfico (plotagens, séries com os valores em cache, rótulos, eixos, título, legenda, leiaute manual) | copiado do docxide + `props`, `text`, `pattern` e `chart` próprios, 97 testes |
| `text-layout` | Layout de parágrafo para células e caixas de texto: quebra de linha UAX #14 ou a do PowerPoint ou do Excel, avanços na grade de 576 dpi do PowerPoint ou nos pixels de 600 dpi do Excel (com o `hdmx`), alinhamento e justificação, recuos, espaçamento, entrelinha do PowerPoint, kerning (medido e desenhado com os mesmos pares), espaçamento entre caracteres, sobrescrito e negrito e itálico sintéticos, corte dos runs para as fontes de resgate e a baseline que elas movem; os espaços do fim no alinhamento e spans medidos e não desenhados (os brancos do Excel), o deslocamento depois do itálico no Excel; `draw_paragraph` | novo, 29 testes |
| `xlsx` | Leitura do SpreadsheetML: planilhas, shared strings e rich text, `styles.xml` (formatos de número, fontes, preenchimentos, bordas, `cellXfs`), colunas, linhas, células, mesclagens, configuração de página, margens, cabeçalho e rodapé (com as imagens `&G`, do desenho VML), quebras, nomes definidos (área de impressão, títulos), tabelas e os estilos delas (`table`, com os 60 estilos embutidos do Excel), formatação condicional (`dxfs`, regras, as barras de dados, os conjuntos de ícones e as regras que leem outras planilhas, da extensão x14); `numfmt`: formatos de número como o Excel pt-BR os mostra; `drawing`: as imagens, os gráficos, as formas, os conectores e os grupos ancorados no desenho da planilha, e a matriz de estilos do tema; `formula`: avaliador das fórmulas das regras (referências, nomes, operadores sobre matrizes e ~80 funções) | novo (X1, X2), 34 testes |
| `xlsx-pdf` | Conversor XLSX → PDF (`convert`): grade impressa (larguras pela largura de dígito da fonte Normal a 600 dpi, alturas pela linha padrão e pela VDMX), estilos de tabela aplicados sob os formatos das células, formatação condicional (comparações, texto, vazios, duplicados, maiores e menores, média, escalas de cor, fórmulas e períodos de data) aplicada aos formatos das células, barras de dados (gradiente, borda, eixo, negativos), os 20 conjuntos de ícones desenhados em vetor, desenho das células (preenchimentos, padrões como ladrilhos de 8 × 8 pixels de impressora, bordas, texto com alinhamento, quebra e transbordo, mesclagens, cores com tint; o caractere que falta na fonte sai na fonte de resgate do Excel), imagens, gráficos e formas com texto (pelo `drawingml-pdf`) sobre a grade, paginação com linhas de grade e títulos de linha e coluna impressos | novo (X3, X4), 32 testes |
| `pptx` | Leitura do PresentationML: tamanho do slide, slides (ocultos), layouts, mestres, mapas de cor, temas e a matriz de estilos; a árvore de shapes de cada parte (`shapes`: formas, conectores, imagens, grupos); placeholders e herança de texto (`placeholders`, `text`); fundos com herança (`background`); tabelas e `tableStyles.xml`, com o estilo resolvido por célula e aresta (`table`); o desenho dos SmartArt (`drawingN.xml`), as partes de gráfico e as fontes embutidas (`p:embeddedFontLst`) | novo (P1–P3, P5–P7), 19 testes |
| `pptx-pdf` | Conversor PPTX → PDF (`convert`): uma página por slide visível com o fundo (cor, gradiente, imagem esticada ou em ladrilho, padrão, referência ao tema) e as formas do mestre, do layout e do slide (placeholders com o que herdam), grupos, preenchimentos (sólido, gradiente, imagem, ladrilho, padrão), contornos com traço e pontas de seta, imagens com recorte, o texto das formas (margens internas, ancoragem, quebra, tabulações, colunas, texto vertical, marcadores e numeração, espaçamentos, ajuste automático, sublinhados, tachado, realce e hiperlinks) e tabelas (linhas que crescem até o texto, preenchimentos, bordas unidas, diagonais), SmartArt pelo desenho salvo e gráficos (pelo `drawingml-pdf`), como o PowerPoint exporta; as fontes que a apresentação embute, quando não estão instaladas; o texto do Leste Asiático na fonte `ea` do run ou na do tema para o idioma do run; o caractere que falta na fonte sai na fonte de resgate que o PowerPoint usa, que move a baseline da linha como no PowerPoint; pânico vira erro, limite de slides e prazo conferido a cada forma | novo (P2–P8), 16 testes |
| `drawingml-pdf` | Desenho de DrawingML no PDF comum aos conversores de PPTX e XLSX: `paint` (preenchimentos, gradientes lineares e de caminho com opacidade, contornos simples e compostos, padrões e imagens), `place` (posição e rotação), `colors` (o esquema de cores do hospedeiro, e o preenchimento e o contorno que o estilo de uma forma pega do tema), `text` (o texto em caixa do PowerPoint: margens, ancoragem, quebra, marcadores, ajuste automático, fontes embutidas e de resgate; também nas métricas do Excel, em pixels de 600 dpi) `effects` (sombra externa e interna, brilho, borda suave e reflexo, com máscaras na resolução que o Office usa, pela silhueta do que a forma desenha) e `chart`, os gráficos (colunas, barras, linhas, áreas, dispersão, bolhas, radar, pizza e rosca de vários anéis, com eixos principais e secundários, escala automática e logarítmica, grade, rótulos de dados, legenda, títulos, tendência, barras de erro, tabela de dados e leiaute manual) no leiaute que o PowerPoint e o Excel exportam, com o texto medido e desenhado pelo conversor | novo, saído do `pptx-pdf`, 17 testes |
| `visual-test` | Converte as fixtures XLSX e PPTX (as planilhas impressas na hora da exportação da referência) e compara com as referências exportadas pelo Office (mutool, Jaccard e SSIM por página) | novo, 4 testes + autoteste |
| `pdf-probe` | Inspeciona PDFs exportados pelo Office: imagens (filtro, ppi, qualidade do JPEG), cores, fontes e posições de texto | ferramenta |
| `smoke` | Gera um PDF de uma página com texto embutido e quebrado, duas formas e uma imagem (inteira e recortada), para provar que a base funciona de ponta a ponta | binário |

## Comandos

```bash
cargo build
cargo test --workspace
cargo clippy --workspace --all-targets
cargo run -p office-pdf -- planilha.xlsx         # ou .docx, .pptx, .svg, .emf, .wmf; grava planilha.pdf
cargo run -p smoke -- target/smoke.pdf [Fonte]   # padrão: Calibri
```

Fontes: o sistema é pesquisado automaticamente (no Windows, `C:\Windows\Fonts`).
Para acrescentar diretórios, use `OFFICE_PDF_FONTS` (separados por `;` no
Windows e `:` nos outros sistemas). `OFFICE_PDF_NO_FONT_CACHE=1` desliga o
cache do índice de fontes.

## Arquivos de desconhecidos

Entrada malformada vira erro, com limites de tamanho, de elementos e de tempo
nos três formatos. Um bug ainda pode faltar com isso, e falta de memória
ou estouro de pilha derruba o processo inteiro. Num serviço que recebe
arquivos de fora, chame o programa em vez da biblioteca, com limites que valem
para o processo todo:

```bash
office-pdf --timeout 60 --max-memory 2048 entrada.docx saida.pdf
```

O código de saída é 0 com o PDF gravado, 1 com um erro (em stderr), 2 com o
uso errado e 3 quando o tempo acaba; passar da memória (em MB) aborta o
processo, com outro código. Só o 0 garante um PDF novo na saída. A memória
contada é a que o programa aloca, sem as fontes mapeadas do disco.

## Próximos passos

Veja [docs/ROADMAP.md](docs/ROADMAP.md).

## Licença

Apache-2.0, a mesma do docxide-pdf. Veja [LICENSE](LICENSE) e [VENDORED.md](VENDORED.md).
