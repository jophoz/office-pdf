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
- [x] **Layout de texto simples**: crate `text-layout` (quebra greedy UAX #14,
  quebra por caractere de palavra longa, alinhamento e justificação, recuos,
  espaçamento de parágrafo e de linha, `wrap: false` para o transbordo do Excel).
- [x] **B5 harness visual**: `visual-test` (mutool, Jaccard, SSIM),
  `tools/office-export` (referências pelo Excel e PowerPoint via COM),
  `pdf-probe` e os casos-sonda de docs/MEASUREMENTS.md. Baselines de
  pontuação entram com o primeiro conversor (X6).
- [ ] **Robustez**: o XLSX já tem a fronteira (`xlsx_pdf::error`: pânico
  vira erro, limite de páginas e prazo cooperativo no desenho) e testes de
  mutação das fixtures (`crates/xlsx-pdf/tests/robustness.rs`,
  `OFFICE_PDF_FUZZ_ROUNDS`). Na entrada única (`office_pdf::convert`), um
  pânico do DOCX vira `Error::Panic`, e `crates/office-pdf/tests/robustness.rs`
  danifica uma amostra dos casos dele (`OFFICE_PDF_FUZZ_CASES`) e falha se
  houver pânico (`OFFICE_PDF_FUZZ_TRACE=<arquivo>` guarda o documento em
  conversão). O DOCX tem limites próprios desde 2026-12-28
  (`crates/docx-pdf/src/limits.rs`): números absurdos, bomba zip, milhões de
  elementos, aninhamento e prazo de 60 s. Antes, 68 de 1335 documentos
  danificados davam pânico, aborto, travamento ou mais de 3 GB; depois, nenhum
  nas últimas 2300 (com sementes novas), com os 1377 casos de teste idênticos byte a byte. O PPTX tem a mesma fronteira
  (`pptx_pdf::error`, com o prazo conferido antes de cada forma) e o mesmo
  teste de mutação (`crates/pptx-pdf/tests/robustness.rs`, que mira também
  gráficos, diagramas, `tableStyles` e tema), mais casos dirigidos: imagens
  que declaram tamanhos gigantes, numeração além do contador, texto e
  gráficos com valores fora de faixa (256 séries de 10 000 pontos), um
  slide de 20 000 formas sob prazo. Em 5200 conversões danificadas, nenhum
  pânico (a mais lenta, 0,16 s em release). Os casos dirigidos acharam um
  aborto por falta de memória (o PNG oco de 60000×60000 passava pelo
  decodificador reserva do `png` sem teto: hoje imagens acima de 128 Mpx
  saem como o marcador 1×1, também no XLSX) e um estouro de `u32` na
  numeração automática (`startAt` lido em 1–32767, como o esquema). Um
  gráfico no limite de leitura leva cerca de 2 s (uma forma: o prazo não o
  interrompe no meio). XLSX e PPTX recusam partes com mais de 20
  milhões de tags (`opc::Package::text`: 30 milhões em 120 KB levavam 2,2 GB).
  Falta: prazo cooperativo durante a leitura no XLSX e no PPTX, fuzz guiado por cobertura (cargo-fuzz, em Linux).
  Um estouro de pilha ou falta de memória aborta o processo e não vira
  erro: com arquivos de desconhecidos, use o programa com `--timeout` e
  `--max-memory` (README, "Arquivos de desconhecidos").

## XLSX MVP (X1–X6)

- [x] **X1 Parse**: crate `xlsx` (`Workbook::from_bytes`), testado contra
  `xlsx/parse-basics` e as outras fixtures do Excel.
- [x] **X2 Formatação de números**: `xlsx::numfmt` (pt-BR), conferido com
  568 valores exibidos pelo Excel (`xlsx/probe-number-formats`).
- [x] **X3 Grade**: `xlsx_pdf::grid` (larguras e alturas impressas,
  autoajuste, ocultos), conferido com 17 fontes Normais. O autoajuste de
  texto quebrado recebe o número de linhas do X4.
- [x] **X4 Desenho**: `xlsx_pdf::render` (`convert`): preenchimentos,
  bordas, texto (alinhamentos, recuo, quebra, transbordo, `####` e Geral
  encurtado, rich text, sublinhado e tachado), mesclagens e cores com tint.
  Todas as fixtures saem com o número de páginas do Excel; o `visual-test`
  converte o XLSX.
- [x] **X5 Paginação**: `xlsx_pdf::page` (várias áreas de impressão, uma
  após a outra; títulos de impressão repetidos; escala e `fitTo` em
  percentual inteiro, com colunas e linhas arredondadas ao pixel da
  impressora; quebras manuais, ordem e centralização) e `headfoot`
  (`xlsx::headfoot` lê os códigos `&`; primeira página, pares e ímpares,
  `&P`/`&N` contados no trabalho inteiro; os títulos de linha e
  coluna impressos (`xlsx_pdf::headings`, `probe-headings`); as imagens `&G`, do desenho VML
  `legacyDrawingHF`, por `xlsx::header_pictures`). Casos
  `xlsx/probe-pagination`, `xlsx/probe-header-footer` e
  `xlsx/probe-header-pictures`: mesmas páginas e mesmos textos que o
  Excel, posições a 0,2 pt sem escala.
- [x] **Imagens das planilhas**: `xlsx::drawing` lê as âncoras e as
  imagens do desenho (ocultas e não impressas ficam de fora); o conversor
  as desenha sobre as células, escaladas como a grade e medidas do canto
  das margens, cortadas entre páginas, e a área impressa cresce para
  contê-las. Casos `xlsx/probe-images` e `xlsx/probe-picture-pages`.
- [x] **Gráficos das planilhas**: `xlsx::drawing` lê os quadros de
  gráfico e as partes deles; o desenho sai do `drawingml-pdf` (o mesmo do
  PPTX, agora compartilhado) na âncora, com as cores do tema da pasta e o
  texto pelas fontes do Excel. Caso `xlsx/probe-charts` (os tipos do PPTX,
  pizza e rosca de várias séries, três tamanhos) e
  `xlsx/probe-chart-text` (como as distâncias crescem com o texto: uma
  parte fixa e uma proporcional, as mesmas no PowerPoint; a faixa da
  legenda medida nas pizzas, as chaves de linha e a legenda à direita em
  quatro tamanhos; a legenda horizontal, que espalha as entradas conforme
  os textos, se aperta em gráficos estreitos e quebra em linhas). Falta:
  a legenda de chaves de linha em gráficos estreitos e a quebra de uma
  legenda no alto (não medidas).
- [x] **Formas das planilhas**: `xlsx::drawing` lê formas, conectores e
  grupos (com as imagens dentro deles); o `xlsx-pdf` os pinta pelo
  `drawingml-pdf` (o código das formas do PPTX), com a matriz de estilos
  do tema da pasta, e o texto sai do `drawingml_pdf::text` (o texto em
  caixa do PPTX, agora compartilhado) nas métricas do Excel: tamanhos e
  linhas em pixels de 600 dpi. Caso `xlsx/probe-shapes` (formas padrão,
  caixas de texto, linhas e setas, grupo, giro e espelho): o texto a
  0,05 pt; imagens, gráficos e formas saem na ordem do desenho, e
  `vertOverflow="clip"` deixa de fora as linhas que passam da margem de
  baixo; as fontes das formas entram no PDF uma vez só, com as das
  células (e com o resgate do Excel). Falta: o corte com o texto centrado
  ou embaixo e numa caixa menor que uma linha (não medidos).
- [x] **Linhas de grade impressas** (`printOptions gridLines`): 1 px de
  impressora, fora de mesclagens, bordas e células preenchidas, com a
  moldura de 8 px. Caso `xlsx/probe-print-gridlines`.
- [ ] X6 Corpus e testes: feitos os baselines de pontuação
  (`tests/baselines.tsv`) e a robustez acima; falta o corpus de planilhas
  reais com referências do Excel.

## PPTX (P1–P8, conforme REUSE_ANALYSIS.md 5.2)

Decidido em 2026-12-03: conversor próprio, não o office2pdf. A medição dele
(corpus sintético `pptx/corpus-features`, `visual-test --test engines`,
docs/MEASUREMENTS.md "office2pdf contra o Office") fica como régua: Jaccard
0,87, com erros de texto (espaçamento do mestre, autofit, justificação) e
de gradiente.

- [x] **P1 Parse**: crate `pptx` (`Presentation::from_bytes`): tamanho do
  slide, slides na ordem do `sldIdLst` (ocultos marcados; a exportação os
  omite), layouts e mestres (cada um lido uma vez), `clrMap` do mestre e
  `clrMapOvr` de layout e slide (`Presentation::color_map`), tema por
  mestre; o XML de cada parte fica guardado para o P2. Casos
  `pptx/corpus-features` e `pptx/probe-structure`.
- [x] **P2 Árvore de shapes**: `pptx::shapes` lê o `spTree` (formas,
  conectores, imagens, grupos aninhados, `mc:AlternateContent` pela
  alternativa, molduras gráficas só pelo tipo) com `drawingml::props`
  (cores resolvidas tarde, preenchimentos, `a:ln`, `xfrm`, `p:style`, a
  matriz de estilos do tema); o crate `pptx-pdf` desenha uma página por
  slide visível: formas do mestre e do layout (sem placeholders) sob as do
  slide, grupos sem cisalhamento, preenchimentos par-ímpar com as faces
  sombreadas das predefinições, gradientes lineares (`pdf_out::shading`),
  traços, pontas de seta e imagens com contorno por fora, como medido em
  docs/MEASUREMENTS.md "Formas". Caso `pptx/probe-shapes` (0,9991). Os
  gradientes de caminho e com opacidade, `rotWithShape="0"`, o contorno com
  gradiente ou padrão e o composto (`cmpd`) seguem `pptx/probe-gradients`
  (MEASUREMENTS "Gradientes e contornos"). Fica para depois: 3D, o entalhe da `stealth` com largura diferente do
  comprimento, a opacidade em 8 bits como o PowerPoint (gravamos
  centésimos) e a reamostragem das imagens (hoje sem).
- [x] **P3 Herança de texto e placeholders**: `drawingml::text` lê o
  texto como escrito (`a:bodyPr`, listas de nove níveis, parágrafos,
  trechos e campos, tudo opcional); `pptx::placeholders` associa o
  placeholder do slide ao do layout (pelo `idx`, depois pelo tipo) e este
  ao do mestre (pelo tipo) e herda `xfrm`, geometria, preenchimento,
  contorno e estilo; `pptx::text` resolve cada parágrafo e trecho pela
  cadeia medida em docs/MEASUREMENTS.md "Herança de texto e
  placeholders" (o `defaultTextStyle` só sob data, rodapé, número e
  formas comuns; o `otherStyle` nunca numa forma, só nas tabelas do P6). O `pptx-pdf` desenha os
  placeholders do slide com o que herdam; o texto sai no P4. Caso
  `pptx/probe-text-inheritance` (15 trechos conferidos com o PDF do
  PowerPoint). Fica para depois: o lugar do `fontRef` num placeholder
  (não medido) e fontes por script (`cs` pelo idioma).
- [x] **P4 Texto em caixa**: `pptx_pdf::text` desenha o texto de cada
  forma logo depois dela, sobre o `text-layout`: retângulo de texto da
  geometria menos as margens internas, quebra (ou `wrap="none"`),
  ancoragem no topo, meio ou base, entrelinha do PowerPoint (proporção
  `usWin` da fonte; baseline a 0,75 da linha alta e no máximo a 0,75 da
  reduzida), espaços antes e depois (o antes do primeiro parágrafo cai),
  marcadores e numeração automática, `normAutofit` (corpo arredondado ao
  ponto, `lnSpcReduction` na entrelinha), sobrescrito e subscrito,
  versal e versalete, `spc`, sublinhado e tachado simples e duplos, campo
  de número do slide, texto girado com a forma (o espelho vertical gira
  180°). As fontes de todos os slides entram uma vez, em subconjunto.
  Medições em docs/MEASUREMENTS.md "Texto em caixa"; caso
  `pptx/probe-text-box` (0,917). Tabulações, texto vertical, `bodyPr rot`,
  colunas, `anchorCtr`, `spcFirstLastPara`, distribuição, sublinhados
  estilizados, realce, hiperlinks (a aparência), gradiente, transparência,
  contorno e efeitos do trecho: MEASUREMENTS "Tabulações, colunas e texto
  vertical", caso `pptx/probe-text-layout`. Fica para depois: a anotação
  de link no PDF, fontes por script (`cs`), marcadores de imagem e de
  fontes de símbolos, texto deformado (`prstTxWarp`), escrita da direita
  para a esquerda, e o espaçamento de parágrafo sob `normAutofit`.
- [x] **P5 Fundo de slide**: `pptx::background` lê o `p:bg` de slide,
  layout e mestre (`p:bgPr` com preenchimento próprio ou `p:bgRef` no
  `bgFillStyleLst` do tema) e herda nessa ordem. O `pptx-pdf` desenha o
  fundo como retângulo da página antes das formas do mestre, também com
  `showMasterSp="0"`. Também valem nas formas:
  - padrões (`pattFill`): os 54 presets lidos do export
    (`drawingml::pattern`), em padrão de ladrilho na grade da página;
  - imagens em ladrilho (`a:tile`): tamanho pelo dpi do arquivo,
    `sx`/`sy`, `algn`, `tx`/`ty`.

  Medições em docs/MEASUREMENTS.md "Fundos" e "Padrões"; casos
  `pptx/probe-backgrounds` (0,997) e `pptx/probe-patterns` (0,984). O
  `corpus-features` foi de 0,48 a 0,68. Fica para depois:
  - `flip` do ladrilho (o export ignora) e `rotWithShape` de ladrilhos e
    padrões em forma girada (não medidos);
  - transparência das cores do padrão;
  - efeitos do fundo (`effectLst`);
  - dpi de JPEG fora do JFIF (EXIF).

- [x] **P6 Tabelas e `tableStyles.xml`**: `pptx::table` lê o `a:tbl` das
  molduras gráficas (grade, linhas, células com mesclagens, margens,
  ancoragem, bordas e preenchimento do `a:tcPr`) e os estilos do
  `tableStyles.xml`. Também resolve o estilo de cada célula e aresta por
  partes e regiões, com as bordas próprias da célula de cima e da da
  esquerda por cima. Sem `tableStyleId` vale a "Grade de Tabela"; um id que
  o arquivo não define cai nos estilos embutidos ("Estilo Médio 2 - Ênfase
  1", o padrão do python-pptx, e a "Grade de Tabela"). O `pptx-pdf` desenha
  a tabela no canto da moldura: linhas que crescem até o texto, fundo,
  preenchimentos, linhas da grade unidas como no export, diagonais e o
  texto, com a cadeia do `otherStyle` do mestre. Medições em
  docs/MEASUREMENTS.md "Tabelas"; caso `pptx/probe-tables` (0,992). O
  `corpus-features` foi de 0,68 a 0,78. Fica para depois:
  - os outros estilos embutidos que o arquivo não traz (o PowerPoint grava
    no `tableStyles.xml` os que usa);
  - `anchorCtr` e `horzOverflow` da célula, e a altura da linha com texto
    vertical (hoje não cresce);
  - célula que ocupa várias linhas e precisa de mais altura (vai para a
    última linha: não medido);
  - contornos iguais em largura e de cores diferentes no mesmo encontro (o
    primeiro avança: não medido);
  - `rtl`, `cell3D` e os efeitos do `tblBg`;
  - tabela num grupo escalado ou girado (fica do tamanho da grade, sem
    girar: não medido).
- [x] P7 Gráficos e SmartArt.
  - [x] SmartArt pelo desenho salvo com o diagrama (`drawingN.xml`):
    formas no espaço do quadro, texto no `dsp:txXfrm`, herança própria
    (`docs/MEASUREMENTS.md`, "SmartArt"). Ficou de fora: montar o layout a
    partir de `dataN.xml` e `layoutN.xml` quando o cache falta ou está
    velho (o PowerPoint monta; arquivos de outros editores podem vir sem
    ele).
  - [x] Gráficos: `drawingml::chart` lê o `c:chartSpace` (plotagens,
    séries com os valores em cache, `c:dPt`, marcadores, eixos, título,
    legenda, `spPr`/`txPr`); o `pptx` lê a parte de cada quadro de gráfico;
    o `pptx-pdf` (`chart`) monta o leiaute automático com as distâncias
    medidas no `probe-charts` e desenha colunas e barras (agrupadas,
    empilhadas, 100 %), linhas com marcadores, áreas, dispersão, pizza e
    rosca, com grade, linhas de eixo, marcas, rótulos (números e datas
    pelo `xlsx::numfmt` em pt-BR), legenda e título automático
    (`docs/MEASUREMENTS.md`, "Gráficos"). Também rótulos de dados, títulos de eixo, leiaute manual,
    eixos secundários, escala logarítmica, rótulos quebrados, girados ou
    pulados, linhas suavizadas, de tendência, de máximo e mínimo e de
    projeção, barras de erro, radar, bolhas e tabela de dados
    (`probe-chart-details`, "Detalhes dos gráficos"). Ficou de fora: 3-D
    (sai plano), superfície, ações com barras de abertura e fechamento,
    pizza de pizza, eixo de datas espaçado pela data, categorias de vários
    níveis, o rótulo da unidade de exibição, linhas de chamada, a equação
    da linha de tendência e o texto de gráfico sem `txPr` (10 pt, não
    medido).
- [x] **P8 Robustez e testes**: a fronteira e os testes da seção
  Robustez acima; `office_pdf::convert` (e a CLI) converte PPTX
  (`Error::Pptx`), e `crates/office-pdf/tests/formats.rs` passa todas as
  fixtures de XLSX e PPTX pela entrada única.
- [x] **Régua do office2pdf no corpus real**: quatro apresentações reais
  (86 slides, fora do repositório; `OFFICE_PDF_CORPUS` no teste
  `engines`): o nosso fica à frente nas quatro (Jaccard 0,77–0,99 contra
  0,72–0,98), docs/MEASUREMENTS.md "Corpus real". O que mais falta são
  as fontes embutidas.
- [x] **Fontes embutidas do PPTX** (`p:embeddedFontLst`): o
  `office_fonts::eot` decodifica o Embedded OpenType com MicroType Express
  (`ppt/fonts/*.fntdata`) num TrueType sem hinting; a família embutida
  entra quando não está instalada (uma fonte de nuvem do Office não
  conta), e a face que falta cai em outra embutida da família, como o
  negrito para o texto regular. A proporção da linha segue as métricas
  typo quando a fonte liga `USE_TYPO_METRICS`. Corpus real: A 0,77 → 0,91,
  B 0,92 → 0,97, C 0,92 → 0,98 (docs/MEASUREMENTS.md "Fontes embutidas").
- [x] **Negrito e itálico sintéticos**: a face que falta sai da regular
  preenchida e contornada (corpo / 35, na cor do texto) e inclinada 1/3,
  no PowerPoint e no Excel; o Excel soma 0,12 pt a cada glifo em negrito
  sintético (docs/MEASUREMENTS.md "Negrito e itálico sintéticos"). Falta
  o marcador de lista (desenhado à parte) numa fonte sem a face.
- [x] **Quebra de linha e avanços do PowerPoint**: quebra só depois de
  espaço e de `-`, `–` e `—`, também entre dígitos (`BreakRules`); avanços
  arredondados à grade de 576 dpi (`advance_grid`). Corpus: B 0,966 →
  0,987 (docs/MEASUREMENTS.md "Quebra de linha no PowerPoint" e "Avanços
  no PowerPoint"). O Excel quebra as células só depois de espaço e de `-`
  (`BreakRules::Excel`; "Quebra de texto no Excel").
- [x] **Fonte para o que falta**: cada caractere que a fonte do run não
  tem sai na fonte de resgate do PowerPoint (Arial, Cambria Math, Sans
  Serif Collection, Segoe UI Symbol) e do Excel (a mesma ordem, mais
  Tahoma, MS Gothic, Malgun Gothic e Segoe UI Emoji por escrita;
  docs/MEASUREMENTS.md "Fonte para o que falta"). No PPTX a face de
  resgate move a baseline da linha dela, sem mudar a altura (Sans Serif
  Collection: 3,96 pt a 24 pt), e o texto do Leste Asiático sai na fonte
  `ea` do run ou na do tema para o idioma dele, senão na MS Gothic. Falta
  no PPTX: o `altLang` (não medido), emoji coloridos, os marcadores de
  lista e os rótulos de gráfico (ainda sem resgate nem `ea`).
- [ ] Piores páginas do corpus real: A 0,78 (página 5) é a rede de linhas
  finas numa imagem que o PowerPoint reduz de 1920 para 1536 px ao exportar
  (não vale imitar); os avanços com hinting (Calibri, Arial, Times) ficam
  até 1 pt por linha fora da grade no PPTX. No XLSX os avanços já são
  os do Excel (pixels de 600 dpi, do `hdmx` onde a fonte tem;
  docs/MEASUREMENTS.md "Avanços no Excel").

## Pendências pequenas

- DOCX (`crates/docx-pdf`): falta um CI que rode a suíte do Word daqui (hoje
  ela roda de dentro de `crates/docx-pdf`).
- `xlsx_pdf::render`, a medir ou fazer: o pixel a
  mais ou a menos de parte das linhas quebradas, centralizadas ou à direita
  (MEASUREMENTS, "Desenho das células"); o deslocamento do itálico
  sintético e de dois itálicos seguidos em fontes diferentes (não
  medidos; MEASUREMENTS, "Itálico no Excel");
  no texto oblíquo, o paralelogramo com bordas mais grossas que a fina e o resto de 0,2 a 0,7 pt dos ângulos negativos, o
  texto oblíquo com quebra que vem de uma célula da página anterior, o
  alinhamento centrado na horizontal com vertical embaixo ou em cima e o
  à esquerda ou à direita no meio (não medidos); o texto empilhado
  com quebra, em mesclagens e que passa da célula (não medidos);
  o tamanho exato do `shrinkToFit` (o modelo erra 1 a 2 px de ppem em
  5 de 13 casos; MEASUREMENTS, "Ajustar, preencher e centralizar"), com
  rich text de tamanhos diferentes e girado (não medidos); `fill` com
  quebra e em mesclagens (não medidos); a linha de base com bordas largas no
  formato da linha ou da coluna inteira e com texto girado (não medido); a
  linha de grade sob texto que transborda (não medido);
  o conflito entre bordas definidas nos dois lados (o Excel não grava);
  a borda de baixo de uma linha na página anterior, num corte entre
  linhas (na vertical, o Excel só desenha as bordas das células que
  imprime: `probe-fit-fill`, `probe-cells`; entre linhas não medido).
  A linha da Century Gothic sai 2 a 3 px de impressora mais alta que no
  Excel, e o texto de uma fonte com excesso (Segoe UI) sob outra Normal não
  foi medido.
- Imagens no XLSX, a fazer: no cabeçalho, a largura da imagem na mesma
  linha que texto (o Excel a alarga: MEASUREMENTS, "Imagens no
  cabeçalho"), o recorte e o brilho da VML (lemos o recorte, sem medir),
  fontes além da Calibri; com área de impressão, uma imagem que
  passa dela usa as larguras sem arredondar à escala; imagens não se
  repetem nos títulos de impressão (não medido).
- `xlsx_pdf::page` e `headfoot`, a medir: a linha de base em escala no
  alto (a 50 %, o Excel fica 2 px mais baixo) e no meio da célula (embaixo
  está medida: MEASUREMENTS, "Desenho das células"); a primeira página diferente só foi vista na
  página 1 do trabalho (falta separar "página 1 do trabalho" de "`&P` = 1");
  `&P` numa planilha depois de outra com `firstPageNumber`; a seção central
  com margens assimétricas; o tamanho padrão do cabeçalho com uma fonte
  Normal que não seja de 11 pt; `&G` (imagem), sobrescrito e subscrito
  (só o tamanho); `&D`/`&T` dependem de `Options::now`.
- Referências: o Excel desta máquina (LTSC) não acha a Aptos Narrow (fonte
  de nuvem) e imprime com Arial; os casos novos fixam a Calibri 11 como
  fonte Normal. Os casos antigos (Aptos) não podem ser regenerados aqui
  sem instalar a família Aptos.
- `xlsx_pdf::grid`: a dpi da tela de quem gravou o arquivo não fica no
  arquivo e muda a largura das colunas; `DEFAULT_SCREEN_DPI` é 120, a da
  máquina das referências. Medir uma exportação a 96 dpi. O MDW da Calibri a
  96 dpi é 7 px no Excel; o modelo sem hinting daria 8.
- `xlsx::numfmt`: sem medição ainda os embutidos de moeda (5–8, 41–44 sem
  código), os do Leste Asiático (27–36, 50–81), a troca de idioma
  `[$-409]` (os nomes de mês ficam os do pt-BR), `[DBNum]`, calendários e
  `am/pm` minúsculo. O código é analisado a cada célula; cachear por id se
  pesar.
- `xlsx`: a planilha é lida inteira num DOM do roxmltree (até o limite de
  256 MB por parte do `opc`); planilhas enormes vão pedir leitura em fluxo.
  Fora do X1: validação de dados, `sheetViews`, comentários.
- Tabelas do Excel (`xlsx::table`, `xlsx_pdf::table`), a medir: o
  `numFmt` e as bordas diagonais nos `dxf` de um estilo da pasta, faixas
  de coluna com a primeira coluna à mostra, o estilo padrão da pasta
  (`defaultTableStyle`) numa tabela sem `tableStyleInfo` e tabelas
  dinâmicas (`pivotTable`, estilos `PivotStyle*`).
- Formatação condicional (`xlsx::conditional`, `xlsx_pdf::conditional`):
  falta o desvio-padrão de `aboveAverage` (amostral, não medido). O
  avaliador (`xlsx::formula`) não tem `TEXTO` (o código de formato vem no
  idioma de quem escreveu), `INDIRETO`, `DESLOC`, referências a outra
  pasta de trabalho nem as funções novas de matriz dinâmica; uma fórmula
  que ele não lê deixa a regra sem efeito. Cada planilha lê até 50 milhões
  de células nas fórmulas das regras: depois disso as regras param no meio
  (`CONT.SE` sobre colunas inteiras em planilhas grandes); guardar as áreas
  absolutas já lidas evitaria reler. As margens sem `pageMargins` usam as
  "Normais" do Excel sem medição (o Excel sempre grava o elemento). Nas barras
  de dados não se mediu a escala de impressão (as medidas em pixels
  valem a 100 %), a barra com todos os valores iguais nem o
  `minLength`/`maxLength` com eixo. Nos ícones não se mediu o texto girado ou com quebra,
  `reverse` junto de ícones escolhidos um a um, nem a escala de
  impressão.

- `text-layout`: quebra CJK sem espaços com justificação e autofit/shrink. A entrelinha do
  PowerPoint e a quebra do Excel já conferem com as medições
  (docs/MEASUREMENTS.md); falta medir o passo de linha do Excel (X3).
- `DocumentWriter` não monta a lista de exibição (`display::Document`) de uma
  sessão de gravação: o `display_list::Builder` do docxide ficou de fora. Só
  faz falta para o harness visual (B5) se ele comparar a IR em vez de imagens.
- Datas do Info: o Excel e o PowerPoint gravam a data da exportação; os
  conversores precisam passar `Metadata::created` (o crate não lê o relógio).

- Imagens no PowerPoint: a exportação reduziu a ~200 ppi num único tamanho
  medido; medir mais tamanhos antes de fixar o `target_ppi` do conversor PPTX.
  O Excel não reamostra (`ImageEmbedder::new(None)`).
- Efeitos: sombra externa e interna, brilho, borda suave e reflexo saem em
  formas, linhas, imagens, texto e grupos (`drawingml_pdf::effects`,
  MEASUREMENTS "Sombra e brilho"). Faltam o desfoque e o `fadeDir` do
  reflexo; `prstShdw`, `effectDag`, os efeitos das tabelas e dos gráficos; a sombra de EMF, WMF e SVG
  (hoje nenhuma) e de texto em fonte embutida no arquivo. A medir: `algn`
  com escala numa forma girada e efeitos dentro de um grupo com efeito.
- EMF, WMF e SVG saem em vetor
  (`drawingml::metafile`, MEASUREMENTS "Metafiles"); a medir: EMF com
  bitmaps, recorte e mapeamentos além do anisotrópico, e o texto do SVG.
- SVG, EMF e WMF soltos: `office_pdf::picture`. O SVG solto passa pela
  `svg2pdf` (texto, gradientes, transparência, filtros), porque o leitor de
  `drawingml` recusa o que não desenha: dentro de um documento há o PNG de
  reserva do Office, num arquivo solto não. A página é nossa: a que a
  `svg2pdf` 0.13 monta não leva a escala aos gradientes e padrões.

- `satMod`, `hueOff` e `satOff` em `drawingml/src/color.rs` não foram medidos
  (`tint`/`shade`/`lumMod`/`lumOff` conferem com o Excel: docs/MEASUREMENTS.md).
  O tint das células (SpreadsheetML) tem fórmula própria, a acertar no X4.
- `schemeClr val="phClr"`: `drawingml::color::resolve_dml_color` não o
  resolve; `drawingml::props::Color::resolve` recebe a cor do
  `fillRef`/`lnRef` (o PPTX já usa). O XLSX passa a usar `props` quando
  desenhar formas.

- `docx-pdf`: não sobrou cópia de geometria, metafiles, fontes ou escrita do
  PDF. A incorporação de imagens (`pdf/images.rs`, contra
  `drawingml::image_embed`) continua separada: reamostragem, brilho e efeitos
  seguem regras medidas diferentes. As funções muito longas
  (`render_paragraph_block` passa de 3400 linhas) se dividem quando houver
  algo a corrigir nelas.
- As regras de substituição de fontes em `office-fonts/src/resolve.rs` são as
  do Word, fora as que `Rules::Office` separa. Medir no Excel e no PowerPoint
  as que hoje ficam desligadas neles (lista em VENDORED.md). Confirme com exportações do Excel e do PowerPoint antes de confiar
  nelas para esses formatos.
