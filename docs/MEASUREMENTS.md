# Medições contra o Office

Valores lidos nos PDFs que o Excel e o PowerPoint exportam, para fixar as
regras do conversor sem chute. Cada seção diz o caso de teste, o comando que
reproduz a leitura e a conclusão. Ambiente: [ENVIRONMENT.md](../tests/fixtures/ENVIRONMENT.md)
(Office ProPlus 2024 16.0.17932, opções de imagem padrão, pt-BR).

Regenerar as referências: `tools\office-export\generate-all.ps1`. Ler:
`cargo run -p pdf-probe -- images|ops <reference.pdf> [página]`.

## Imagens

Casos `xlsx/probe-images` e `pptx/probe-line-spacing` (a foto do slide 1).
Fonte: JPEG 2400×1200 de qualidade 92 e o mesmo quadro em PNG, mais um PNG de
cor chapada e um com alfa.

| Imagem | Mostrada | No arquivo (mídia) | No PDF |
|---|---|---|---|
| Excel, JPEG | 1" | 220×110, JPEG q95 | 220×110 DCT q75, 210 ppi |
| Excel, JPEG | 2" | 440×220, JPEG q95 | 440×220 DCT q75 |
| Excel, JPEG | 4" | 880×440, JPEG q95 | 880×440 DCT q75 |
| Excel, PNG fotográfico | 2" | 440×220 PNG | 440×220 **DCT** q75 |
| Excel, PNG chapado | 2" | 440×220 PNG | 440×220 Flate, sem Interpolate |
| Excel, PNG com alfa | 2" | 440×220 PNG | 440×220 Flate + SMask |
| PowerPoint, JPEG | 2" | 2400×1200 (o original) | 399×199 DCT q75, ~200 ppi |

Conclusões:
- **O Excel reduz a imagem a 220 ppi ao salvar** (`cstate="print"`, opção
  padrão "resolução padrão 220 ppi"), e a exportação **mantém os pixels
  guardados**: não há segunda reamostragem. O ppi aparente de 210 vem da
  imagem impressa 4,5% maior que o tamanho nominal (75,24 pt para 72 pt):
  é a escala das colunas impressas ("Grade impressa").
- **O PowerPoint guarda o original** e reduz para cerca de 200 ppi na
  exportação.
- **JPEG de qualidade 75** nos dois (estimada pela tabela de quantização), e a
  imagem é sempre recodificada. Imagem fotográfica vira DCT mesmo vinda de PNG;
  cor chapada fica em Flate; `Interpolate` só nos JPEG; alfa vira SMask. É a
  mesma regra que o `ImageEmbedder` copiou do docxide.
- **Posição no Excel** (`xlsx/probe-images`, `xlsx/probe-picture-pages`):
  a imagem escala como a grade, a largura pela das colunas
  (MDW₆₀₀/MDW_tela) e a altura pela das linhas; a âncora conta do canto
  das margens, 4 px antes da grade. Uma imagem que cruza a quebra sai
  cortada nas duas páginas; imagens ocultas ou com "imprimir objeto"
  desligado não saem; a área impressa sem área definida cresce até a
  imagem (uma planilha só com imagem imprime). Recortada, o Excel grava
  uma imagem nova só com a parte visível.
- **A regra de 192 ppi do Word não vale aqui.** Para o Excel, use
  `ImageEmbedder::new(None)`, porque os pixels guardados já são os da
  exportação. Para o PowerPoint o alvo parece ser cerca de 200 ppi; confirmar
  com mais tamanhos antes de fixar a constante.

## Metafiles

Casos `xlsx/probe-metafiles` e `pptx/probe-metafiles`. O EMF e o WMF são
desenhados pelo próprio GDI (`New-ProbeMetafiles` em `common.ps1`:
retângulo, elipse, polígono, polilinha, um caminho de Béziers, texto em
Arial negrito, 4 × 3 polegadas); o SVG é escrito à mão (400 × 300).

- **O Excel e o PowerPoint exportam os três como vetor**, o texto do EMF
  como texto na fonte dele (Arial-BoldMT). O WMF não tem caminhos: o
  Bézier some, nos dois Office e aqui.
- **Tamanho próprio do EMF**: o quadro (`rclFrame`, em centésimos de mm)
  passa a pixels do dispositivo de referência (`szlDevice` /
  `szlMillimeters`) e cada pixel vale 0,75 pt: o quadro de 101,6 mm num
  dispositivo de 1920 px em 344 mm dá 426 × 320,25 pt, nos dois Office.
  O desenho ocupa os limites (`rclBounds`) dentro desse quadro, não o
  quadro inteiro.
- **Tamanho próprio do WMF**: os dois leem as unidades do cabeçalho
  placeable como pixels e ignoram o "por polegada" (4000 × 3000 a 1000
  por polegada dá 3000 × 2250 pt). O PowerPoint reduz para caber no slide
  (720 × 540); o Excel não.
- **SVG**: o `viewBox` em pixels (400 × 300 → 300 × 225 pt). O Office
  grava ao lado um PNG de reserva (`asvg:svgBlip` na extensão do
  `a:blip`); lemos o SVG.
- Numa caixa maior ou menor da mesma proporção, o desenho escala com ela;
  noutra proporção, não medido.

## Cores do tema

Caso `xlsx/probe-theme-colors`, tema Office 2023+ (accent1 `156082`, accent2
`E97132`, accent3 `196B24`, accent4 `0F9ED5`, accent5 `A02B93`, accent6
`4EA72E`).

### DrawingML (formas)

O que o Excel grava para `Fill.ForeColor` e o que o PDF mostra, em accent1:

| Propriedade | XML gravado | PDF |
|---|---|---|
| Brightness −0,5 | `lumMod 50000` | `0B3041` |
| Brightness −0,25 | `lumMod 75000` | `104862` |
| Brightness 0,4 | `lumMod 60000 lumOff 40000` | `46B1E1` |
| Brightness 0,6 | `lumMod 40000 lumOff 60000` | `83CBEB` |
| Brightness 0,8 | `lumMod 20000 lumOff 80000` | `C1E5F5` |
| TintAndShade −0,25 | `shade 75000` | `115472` |
| TintAndShade 0,4 | `tint 60000` | `AAB6C1` |

- `lumMod`/`lumOff` sobre a luminância HSL, arredondando: é a fórmula que o
  `drawingml` já usa.
- **`shade` e `tint` são aplicados em RGB linear**: converter de sRGB para
  linear, `shade` multiplica e `tint` faz `c·t + (1 − t)`, e voltar. Por canal
  em sRGB (o código copiado do docxide) daria `0F4861` para o shade 75%.

### SpreadsheetML (células, `fgColor theme tint`)

O Excel grava `TintAndShade` como `tint` (−0,499984740745262 …) e aplica uma
fórmula HLS diferente da do DrawingML: com tint 0,4, a célula sai `44B3E1` e a
forma sai `46B1E1`. A fórmula do ECMA-376 (18.8.19, HLS em ponto flutuante)
erra de 1 a 3 unidades em 35 das 42 células; o HLS inteiro do Windows (0–240)
erra mais. Diferenças de até 3/255 não aparecem nas métricas visuais. O
conversor usa HLS com cada componente arredondado na escala 0–240 do
`ColorRGBToHLS`: dentro de 2/255 nas 36 células, a melhor das variantes
testadas (`xlsx_pdf::color::tint`; linhas = tint, colunas = accent1–6):

| tint | 1 | 2 | 3 | 4 | 5 | 6 |
|---|---|---|---|---|---|---|
| −0,5 | 0B3040 | 7E350E | 0D3512 | 074F69 | 51154A | 275317 |
| −0,25 | 104861 | BE5014 | 12501A | 0C769E | 782170 | 3C7D22 |
| 0 | 156082 | E97132 | 196B24 | 0F9ED5 | A02B93 | 4EA72E |
| 0,25 | 229ACE | EE9564 | 2BB73D | 38BEF1 | CE4AC1 | 73CE51 |
| 0,4 | 44B3E1 | F1A983 | 47D359 | 61CBF3 | D86DCD | 8ED973 |
| 0,6 | 83CCEB | F7C7AC | 83E28E | 94DCF8 | E49EDD | B5E6A2 |
| 0,8 | C0E6F5 | FBE2D5 | C1F0C8 | CAEDFB | F2CEEF | DAF2D0 |

## Quebra de texto no Excel

Caso `xlsx/probe-wrap`, Arial, colunas de largura 12.

- **Onde quebra** (caso `xlsx/probe-line-breaks`: Arial 14, coluna de
  largura 14, "aaaaaa{c}bbbbbbbbbbbb" e "123456{c}567856785678" com os 40
  caracteres do caso do PowerPoint no lugar de `c`): **só depois de espaço e
  de `-`**, entre letras e entre dígitos ("123456-|5678…", que o UAX #14
  não quebra). Nunca depois de `–` e `—` (o PowerPoint quebra), `/`, `}`,
  `!`, `?`, `|`, `…` (o UAX #14 quebra), nem antes de nenhum deles: a
  palavra quebra por caractere ("aaaaaa/bbb|bbbbbbbbb").
- **Palavra maior que a coluna quebra por caractere**:
  "Supercalifragi|listicexpialido|cious" (11 pt), e "palavra|s" a 20 pt.
- **Espaço final pendurado**: o texto desenhado inclui o espaço ("Texto com "),
  mas o alinhamento não o conta. Em C3 centralizado, "Texto com" começa
  9,96 pt após a borda; o previsto sem o espaço é 9,83 e com ele 8,29.
- **Justificado**: palavras espalhadas até as bordas, e a última linha à
  esquerda.
- **Quebra no fim conta uma linha**: "Termina em quebra⏎" tem a mesma altura
  de linha (42,84 pt) que uma célula de três linhas.
- **Sem quebra, o texto transborda**; centralizado, para os dois lados (D7
  invade a coluna C).
- **Recuo** de cerca de 1,5 pt entre a borda da célula e o texto.
- **Tamanho da fonte arredondado para 1/600"**: 11 pt sai como 11,04 (92/600"),
  8 pt como 8,04 e 20 pt como 20,04.
- **Passo entre linhas não proporcional ao tamanho**: 10,20 pt a 8 pt,
  13,68 pt a 11 pt e 24,00 pt a 20 pt (1,269, 1,239 e 1,198 em). Há
  arredondamento para alguma grade de dispositivo; investigar no X3 junto com
  a altura automática das linhas.

## Entrelinha no PowerPoint

Caso `pptx/probe-line-spacing`: caixas sem margens, ancoradas no topo, Arial e
Times New Roman a 20 pt. A tabela mede a distância do topo da caixa até a
primeira baseline e o passo entre linhas.

| Regra | Arial: 1ª baseline | Times: 1ª baseline | Passo |
|---|---|---|---|
| 80% | 14,66 | — | 19,2 |
| 90% | 17,06 | 16,94 | 21,6 |
| 100% (sem `lnSpc`) | 19,46 | 19,34 | 24,0 |
| 110% | 19,82 | 19,82 | 26,4 |
| 120% | 21,62 | 21,62 | 28,8 |
| 150% | 27,02 | — | 36,0 |
| 200% | 36,02 | 36,02 | 48,0 |
| exato 30 pt | 22,58 | — | 30,0 |
| exato 18 pt | 13,58 | — | 18,0 |

Modelo que reproduz todos os pontos dentro de 0,15 pt:
- **Linha natural = 1,2 × tamanho**, dividida pela proporção
  ascent/(ascent + descent) da fonte: a do `usWinAscent/usWinDescent` do
  OS/2 (Arial 1854/434 dá 0,810, Times 1825/443 dá 0,805; nelas o hhea é
  igual, na Calibri não: ver "Texto em caixa"). Não é a altura do arquivo
  da fonte (1,149 em na Arial).
- **Passo** = m × linha natural (múltiplo) ou h (exato).
- **Linha igual ou menor que a natural**: a diferença sai de cima, e a baseline
  fica a (altura − descent natural) do topo da linha. É o que o `text-layout`
  já faz.
- **Linha maior que a natural**: a **baseline fica a 0,75 da altura** da
  linha (0,9 em de uma linha de 1,2 em), qualquer que seja a fonte.
- Tamanhos misturados a 100% ("pequeno GRANDE"): cada trecho contribui com a
  sua caixa de 1,2 em, e a linha usa o maior ascent e o maior descent. Os
  passos medidos (43,47, 48,00 e 28,56 pt) batem com o modelo.
- `spcBef` 12 pt e `spcAft` 6 pt somam ao passo entre parágrafos (42 =
  24 + 12 + 6), mas **o `spcBef` do primeiro parágrafo não entra no topo da
  caixa**: a primeira baseline fica a 19,46 pt, como sem espaçamento.

## Negrito e itálico sintéticos

Casos `pptx/probe-synthetic-styles` e `xlsx/probe-synthetic-styles`:
Lucida Console, Century e Microsoft Sans Serif (só a face regular) e
Tahoma (regular e negrito, sem itálico) nos quatro estilos; a Century em
negrito também a 11/12, 36, 40 e 72 pt e em vermelho. Operadores pelo
`mutool show` do PDF descomprimido (`mutool clean -d`), larguras pelo
`mutool draw -F stext`.

- **Negrito sem a face**: o glifo regular sai preenchido e contornado
  (`2 Tr`), com linha de **corpo / 35** (0,34286 a 12 pt, 0,68571 a 24,
  1,0286 a 36, 2,0571 a 72; no Excel 0,31543 a 11,04, 0,57257 a 20,04,
  1,1417 a 39,96) na cor do texto (`1 0 0 RG` com o vermelho), no
  PowerPoint e no Excel.
- **Itálico sem a face**: a matriz de texto inclina **1/3** (`1 0 0.3333 1
  x y Tm`) em volta da baseline: a origem fica onde a do texto regular.
  Com negrito e itálico faltando, as duas coisas; a Tahoma em negrito
  itálico usa a face negrito inclinada.
- **Avanços**: o PowerPoint não os muda (a Lucida Console em negrito tem
  os mesmos `TJ` e 290,11 pt de largura, como a regular). O Excel soma
  **1 px de impressora (0,12 pt)** a cada glifo em negrito sintético: a
  Lucida Console a 20 pt passa de `Tc` 0,036 a 0,156, e a Century ganha
  cerca de −6/1000 por glifo nos `TJ` a 20 pt e −3 a 40 pt. O itálico
  não muda os avanços em nenhum dos dois.
- Com isso, `probe-synthetic-styles` sobe de 0,53 para 0,90 no PPTX e de
  0,18 para 0,29 no XLSX (o resto no XLSX é o deslocamento de texto das
  outras fixtures de células: "a folga do texto cresce com a fonte").

## Kerning

Casos `xlsx/probe-kerning` e `pptx/probe-kerning`: "AVATAR Tomorrow, WAVE"
(pares AV, VA, AT, To, w, e WA) em Calibri e Arial. A leitura é a folga entre o
fim do avanço de um caractere e a origem do seguinte, nas posições do
`mutool draw -F stext`, o que independe de como o Office codifica o texto
(`Tj` por trecho, `TJ` ou `Tm` por glyph). Os pares de referência são os que o
`office-fonts` extrai (`kern` e GPOS); a 24 pt, em Calibri: AV −1,04, VA −1,13,
AT e TA −1,88, To −2,13 pt.

| Caso | `a:rPr` | Folgas nos pares |
|---|---|---|
| Excel, Calibri e Arial, 11, 24 e 40 pt | — | até ±0,16 pt a 24 e 40 pt; a 11 pt até +0,49 (WA, na Arial), sem relação com os pares |
| PowerPoint, caixa nova, 24 pt | `sz=2400` (herda `kern=1200`) | AV −1,06, VA −1,13, AT −1,90, To −2,23 |
| PowerPoint, `kern=0`, 24 pt | `kern="0"` | nenhuma |
| PowerPoint, 10 pt | `sz=1000` (herda `kern=1200`) | nenhuma |
| PowerPoint, `kern=2400`, 24 pt | `kern="2400"` | as dos pares |
| PowerPoint, `kern=3000`, 24 pt | `kern="3000"` | nenhuma |
| PowerPoint, `kern=3000`, 40 pt | `kern="3000"` | as dos pares (AV −1,68) |
| PowerPoint, Arial, caixa nova, 24 pt | `sz=2400` | AV −1,85, To −2,66 |

Conclusões:
- **O Excel não aplica kerning nas células.** Nem os pares mais fortes (AV,
  To a 40 pt) apertam. As folgas parecem arredondamento das posições; a de
  +0,49 pt em WA a 11 pt vai no sentido contrário ao do kerning. Medir junto
  com a largura das colunas (X3/X4).
- **O PowerPoint aplica os pares da própria fonte quando `sz ≥ kern`**, com
  `kern` herdado (o `defaultTextStyle` da apresentação e o mestre gravam
  `kern="1200"`, ou seja, 12 pt). `kern="0"` desliga. Os valores batem com os
  pares do arquivo da fonte dentro de ~0,1 pt (grade de posições do
  PowerPoint), exceto " T" na Arial (−0,19 contra −0,43 pt). No código:
  `text_layout::powerpoint_kerns`; o `Span::new` vem sem kerning.
- `Font2.Kerning = 12` pelo COM não grava `kern` quando o valor herdado já é
  1200.

## Quebra de linha no PowerPoint

Caso `pptx/probe-line-breaks`: Arial 14, margens zero, o texto
"xx aaaa{c}bbbb" (slide 2: "xx 1234{c}5678") com 40 caracteres no lugar de
`c`, cada um em duas caixas, uma da largura de "xx aaaa{c}" e outra da de
"xx aaaa" (mais 1 pt, medidas pelo próprio PowerPoint com `BoundWidth`). A
primeira linha mostra se ele quebra depois e antes de `c`.

- **Só depois de espaço, `-`, `–` e `—`**, entre letras e também entre
  dígitos ("1234-|5678", que o UAX #14 não quebra). Nunca antes de nenhum
  dos 40, nem do `—` (o UAX #14 quebra antes e depois dele).
- **Sem quebra** depois de `/ \ + = % ( ) [ ] { } . , : ; ! ? & _ | @ # *
  " ' ’ « » $ € ° ~ < > · …`: o UAX #14 quebra depois de `/`, `}`, `!`,
  `?`, `|` e `…` antes de letra ("Auxiliar Adm/|Fin" no deck B; o
  PowerPoint põe "Adm/Fin" inteiro na linha seguinte).
- O U+2010 (hífen) falta na Arial e sai em outra fonte: não conta.
- Medido em texto latino. Outras escritas (CJK, tailandês …) seguem o
  UAX #14 (`BreakRules::PowerPoint` só filtra entre caracteres abaixo de
  U+0590 e dos blocos U+2000–U+2BFF).

## Avanços no PowerPoint

Caso `pptx/probe-advance-grid`: Arial, Calibri e Times New Roman a 7, 9,
11, 13,5, 18 e 24 pt, sem kerning, numa linha só com "iiiiiiiiii",
"mmmmmmmmmm", o pangrama e os dígitos. O PDF exportado arredonda o corpo
ao pixel de 600 dpi (7 → 6,96, 11 → 11,04, 14 → 14,04) e posiciona os
glifos com `Tc` e `TJ`.

- **Grade de 576 dpi** (8 por ponto, a unidade mestre do PowerPoint): somar
  os avanços sem hinting **arredondados um a um** a 1/8 pt reproduz as
  origens melhor que os avanços exatos. O erro médio das origens cai de
  0,45 para 0,29 pt, e no fim da linha de 0,69 para 0,37 pt. As outras
  grades testadas (96, 144, 288, 600, 1152 dpi; arredondar a posição
  acumulada; o `hdmx` no ppem de 600 dpi) dão erros maiores.
- **Exato sem hinting**: na Fauna One embutida do deck B (o EOT sai sem
  instruções), as origens das palavras de uma página inteira ficam a 0,08 pt
  do modelo, contra 0,76 com os avanços exatos. Nas fontes com hinting
  sobra um resto de até 1 pt por linha (a Calibri a 18 pt erra mais com a
  grade): os avanços com hinting que o modelo não executa.
- **Espaços absorvem a diferença**: nas linhas do deck B, as letras saem
  com o avanço nominal (±0,06 pt) e os espaços 0,14 pt mais largos em
  média; nas tabelas em Calibri 11, 0,15 pt mais estreitos.
- Corpus: B 0,966 → 0,987 (SSIM 0,955 → 0,988), C 0,982 → 0,984.

## Avanços no Excel

Todas as linhas de texto dos `reference.pdf` de XLSX (334 com seis
caracteres ou mais, em Arial, Calibri e Times de 8 a 60 pt), medidas do
primeiro ao último glifo em pixels de 600 dpi, contra a soma dos avanços.
O ppem é o corpo arredondado ao pixel de 600 dpi (11 pt → 92, 14 pt →
117), como o PDF já mostra.

- **Cada avanço em pixels inteiros de 600 dpi**: o do `hdmx` da fonte
  quando ele tem aquele ppem (a Arial tem de 11 a 100; a Calibri não tem
  `hdmx`), senão o avanço do contorno arredondado. Com essa regra, 325
  linhas ficam a até 1 px; com os avanços exatos, 254, e arredondando
  sem o `hdmx`, 316. Onde as duas regras de arredondamento divergem, o
  `hdmx` acerta sempre (a 'T' da Arial a 92 ppem tem 57 px no `hdmx`,
  contra 56,2 do contorno). A regra vale até 500 ppem (60 pt), também
  sem `hdmx`.
- O arredondamento parte do avanço do contorno, e não da largura gravada
  no PDF (arredondada a milésimos de em). No PowerPoint é o contrário
  ("Avanços no PowerPoint").
- As posições de cada glifo no PDF oscilam ±0,3 px em torno disso (o
  exportador redistribui), mas a soma fecha.
- Com isso, `xlsx/probe-line-breaks` quebra as palavras longas no mesmo
  caractere que o Excel nas 80 células.

## Itálico no Excel

Caso `xlsx/probe-header-footer`, planilha "Italico" (página 13): trechos
em itálico antes e depois de texto reto, no fim da linha, em negrito
itálico e uma seção inteira em itálico, nos cabeçalhos e rodapés, e
células com itálico e rich text alinhadas à esquerda, ao centro e à
direita.

- **Depois de um trecho em itálico** o Excel avança a ascendente GDI da
  face vezes a tangente do ângulo do itálico (`post italicAngle`), em
  pixels inteiros: na Calibri Italic 11, 88 px × tan 11° = 17 px
  (2,04 pt; medidos 2,00 a 2,05). O avanço fica logo depois do texto
  desenhado, antes dos espaços do fim do trecho ("itálico normal": o
  espaço sai 17 px adiante).
- **No fim da linha** ele também conta, e entra na largura que alinha:
  "Itálico" à direita numa célula sai 2,04 pt à esquerda, centrado 0,97,
  e o mesmo nas seções da direita e do centro. Em "&Ia&I b &Ic&I d", duas
  vezes.
- Com isso os dez textos da página ficam a até 0,12 pt nas duas pontas.
  Não medidos: o itálico sintético (face sem itálico) e dois trechos
  itálicos seguidos em fontes diferentes (contamos o deslocamento só no
  fim do último).

## Fonte para o que falta

Casos `pptx/probe-glyph-fallback` e `xlsx/probe-glyph-fallback` (no
Excel, uma célula por caractere, Arial, Calibri e Times a 14 pt). No
PowerPoint: Arial, Calibri e Times New Roman a 24 pt
com 26 caracteres entre "x" (pontuação e símbolos, formas, dingbats,
grego, cirílico, hebraico, árabe, tailandês, CJK, um emoji); no slide 2,
uma caixa Arial por caractere.

- **Ordem**: a fonte do run; Arial; Cambria Math; Sans Serif Collection
  (Windows 11); Segoe UI Symbol. Os símbolos de U+2600–U+27BF (★ ✓ ❖ ➢)
  vão direto à Segoe UI Symbol. É a ordem do Word (`rescue_fonts`, medida
  na exportação online, sem a Sans Serif Collection) com ela depois da
  Cambria Math: ‐ ⇒ ∀ ⌘ ◆ saem da Cambria Math, ‱ ⁎ da Sans Serif
  Collection, o ■ que falta na Calibri da Arial.
- **Emoji** (☑ ✔ 😀) saem como imagens coloridas da Segoe UI Emoji; aqui,
  monocromáticos da Segoe UI Symbol (o 😀, sem glifo, fica vazio).
- **Leste Asiático** (caso `pptx/probe-east-asian-font`: 中 あ 한 ａ 「 “
  entre "x" em Arial 24, em runs `ja-JP`, `ko-KR`, `zh-CN`, `zh-TW`,
  `en-US` e `pt-BR`, e com `ea` explícita). O PowerPoint grava o idioma
  do run sozinho (中 e あ em `ja-JP`, 한 em `ko-KR`), e os caracteres
  do Leste Asiático (`is_east_asian_char`; “ não conta) saem na fonte
  `ea` do run. Ela é a explícita, senão a `a:ea` do tema, senão a
  `a:font` do tema para a escrita do idioma (`ja-JP` → 游ゴシック, a Yu
  Gothic; `ko-KR` → 맑은 고딕, a Malgun Gothic). Uma fonte que não está
  instalada dá a vez à seguinte (a MS Mincho explícita sai na Yu Gothic;
  o 等线 de `zh-CN` e o 新細明體 de `zh-TW` faltam aqui). Sem nenhuma, ou
  num idioma sem escrita no tema (ａ e 「 em `en-US`), sai a **MS
  Gothic**. Sobre ela vale o resgate: o 한 na Yu Gothic sai na Malgun
  Gothic. A linha fica com a caixa da fonte latina, e a `ea` entra como
  uma face de resgate (a Yu Gothic sobe a baseline 1,08 pt; a Malgun,
  quando só resgata, não).
- **Tailandês** (`th-TH`) sai como o glifo vazio da Calibri (a fonte de
  escrita complexa do tema); aqui também vazio.
- **A linha muda com a face de resgate** (caso `pptx/probe-fallback-line`:
  "x", "x" e o caractere, "x" em Arial, Calibri e Times a 24 pt e em Arial
  a 12, 18 e 36 pt): a altura da linha fica a da fonte do run (os dois
  passos somam sempre 2 × 1,2 em), e a baseline se move dentro dela. A
  linha se divide como A / (A + D), onde A é a maior das proporções acima
  da baseline (a de `line_split`: usWin, ou typo com o lineGap em cima
  quando a fonte pede `USE_TYPO_METRICS`) entre a fonte do run e as
  faces de resgate da linha, e D a maior das proporções abaixo dela. O
  deslocamento anda em pontos inteiros de 600 dpi (0,12 pt). Em Arial a
  24 pt a Sans Serif Collection (1621/1030) sobe a baseline 3,96 pt, a
  Yu Gothic (usWin 2017/619) 1,08; a Cambria Math, a Segoe UI Symbol e a
  Malgun Gothic, com proporções próximas da Arial, não a movem. Na
  Calibri (0,78) todas descem 0,24 pt: elas têm mais acima que a Calibri
  e menos abaixo. Os 33 casos ficam a até um ponto de 600 dpi do modelo.
  A Arial sozinha já fica 0,08 pt abaixo do que a proporção dela dá. Só
  a linha que tem o caractere muda: as outras linhas do mesmo run não.
  Um run próprio para o caractere dá o mesmo resultado. Com dois
  tamanhos numa linha, valem as caixas de 1,2 em de cada trecho (x a
  36 pt mais x‱ a 18 pt: 0,24 pt medido, 0,12 pelo modelo).
- **Cambria Math** tem `USE_TYPO_METRICS` num OS/2 versão 3, e o
  PowerPoint o respeita: typo 1593/455 com gap 353 dá 0,81. Pelas usWin
  (6383/5045) seriam 0,56. A Cambria regular (usWin 1946/455) e o hhea
  com o gap dão o mesmo 0,81.

No Excel, a mesma ordem para os símbolos, e mais quatro escolhas dele:
o tailandês em **Tahoma**, o Han em **MS Gothic**, o Hangul em **Malgun
Gothic** e o emoji em **Segoe UI Emoji** (como glifo; ☑ e ✔ da Segoe UI
Symbol, não como emoji). As linhas não mudam: a altura vem gravada no
arquivo e a baseline fica onde ficaria sem o resgate.

## Formatos de número

Caso `xlsx/probe-number-formats`: 71 formatos (os embutidos e códigos
próprios, gravados em sintaxe en-US por `Set-ComInvariant`) aplicados a
séries de valores. O `generate.ps1` grava em `expected.tsv` o `Range.Text` de
cada célula, e `crates/xlsx/tests/numfmt.rs` compara o formatador com ele (os
568 valores conferem). Os textos do `reference.pdf` são os mesmos do
`Range.Text`.

Conclusões (Excel pt-BR):
- **Separadores**: vírgula decimal, ponto de milhar. Booleanos `VERDADEIRO` e
  `FALSO`; erros traduzidos (`#N/D`, `#NÚM!`, `#VALOR!`, `#NOME?`, `#NULO!`;
  `#DIV/0!` igual). O arquivo guarda os nomes em inglês.
- **Embutidos que o Excel grava sem código**: 0–4, 9–22 e 45–49. Os 14–22
  dependem do idioma: 14 `dd/mm/yyyy`, 15 `dd/mmm/yy`, 16 `dd/mmm`, 17
  `mmm/yy`, 18 `h:mm AM/PM`, 19 `h:mm:ss AM/PM`, 20 `hh:mm`, 21 `hh:mm:ss`,
  22 `dd/mm/yyyy hh:mm`. Os de 37–44 (contábil) ele grava com o código
  explícito, já em pt-BR (`_-* #,##0_-;…`).
- **Arredondamento**: meio para longe do zero, sobre 15 dígitos
  significativos (0,125 com `0.00` dá `0,13`; o `{:.2}` do Rust daria 0,12).
- **Sinal**: com uma seção, o `-` vai antes de tudo (`-R$ 1.234,57`); a
  segunda seção de um código sem condição recebe o valor absoluto
  (`0;[Red]-0`); com condições, o valor vai com sinal (`[>=1000]…;0` mostra
  `-1235`). **Um valor que arredonda para zero perde o sinal** (`#,##0,,"M"`
  com −1234 dá `0M`; `0.00` com −0,001 dá `0,00`).
- **Geral**: 11 caracteres sem contar o sinal (`-0,333333333`). Se o
  arredondamento passa de 11 dígitos, vira científico com até 6 dígitos
  significativos (`99999999999,5` → `1E+11`; `123456789012` →
  `1,23457E+11`); abaixo de 10⁻⁴, decimal só quando nada se perde
  (`0,00001234`, mas `1E-10`). A redução pela largura da coluna fica para o X4.
- **Científico**: o expoente é múltiplo do número de casas inteiras
  (`##0.0E+0` → `125,0E-3`); zero mostra todas como `0` (`000,0E+0`); `E-`
  omite o `+`.
- **Frações**: a mais próxima com denominador de até tantos dígitos quantos
  `?` (`# ?/?`: 0,5678 → `4/7`; `# ??/??` → `46/81`); denominador fixo sem
  simplificar (`?/8`: 0,75 → `6/8`). Fração zero vira brancos da mesma
  largura, e a parte inteira zero aparece como `0` só nesse caso (`0    `,
  mas ` 1/8`).
- **Brancos no PDF**: o branco de `?` tem a largura de um dígito (não a de
  um espaço), o de uma fração zero a dos dígitos e da barra que ele
  substitui, e o de `_x` a do caractere `x`; todos entram no alinhamento
  (`#,##0 ;(#,##0)` alinhado à direita termina um espaço antes da borda; o
  `_)` também numa seção de texto, `_(@_)`). Desenhamos o caractere como
  um span medido e não desenhado. No `probe-number-formats` as frações
  erravam até 6,8 pt e os `_)` 0,9 pt; agora ficam a 0,02 pt.
- **Datas**: serial 0 é `00/01/1900` e 60 é `29/02/1900`; o dia da semana
  conta o serial 1 como domingo. Fora de 0 ≤ serial < 2958466 (31/12/9999),
  `####` na largura da célula. O tempo arredonda para a menor unidade
  mostrada antes de separar data e hora (45678,99999999 → `22/01/2025`).
- **Texto**: com 4 seções, a quarta; senão, a seção que tem `@`; senão o
  texto puro. Booleanos passam pela seção de texto (`"x"@` → `xVERDADEIRO`).
  Um número sob uma seção de texto (`"Pre"@"Pós"`) sai em Geral, sem os
  literais.
- No PDF de `parse-basics`, o `VERDADEIRO` que não coube na coluna saiu
  `#########`, como um número: o X4 trata texto de booleano como número.

## Grade impressa

Casos `xlsx/probe-grid` (Aptos Narrow 11, a fonte Normal padrão),
`xlsx/probe-grid-arial` (Arial 10) e `xlsx/probe-print-scale` (uma grade de
três colunas de largura 10 e uma linha de 30 pt sob 15 fontes Normais,
exportadas para `variants/*.pdf`). As bordas finas saem como retângulos de
0,96 pt (8 pixels a 600 dpi); as larguras e alturas impressas são as
distâncias entre elas. Ler:

    cargo run -p pdf-probe -- ops tests/fixtures/xlsx/probe-grid/reference.pdf 1

e tomar os `rect` com `w=0.96` (divisas de coluna) e `h=0.96` (de linha).
O `expected.tsv` de cada caso tem o que o Excel informa pelo COM, que é da
tela: `Width` sai em pixels inteiros a 120 dpi (0,6 pt), a escala de 125 %
da máquina das referências.

Conclusões:
- **O Excel imprime a 600 dpi e diagrama duas vezes.** Na tela, a coluna de
  largura gravada `W` tem `trunc(((256·W + trunc(128/MDW))/256)·MDW)` px. Na
  impressão, `round(px da tela · MDW₆₀₀ / MDW_tela)` pixels de impressora:
  as 8 colunas de `probe-grid` e de `probe-grid-arial` e as 15 de
  `probe-print-scale` conferem exatamente.
- **MDW = round(avanço do dígito · ppem)**, ppem = round(tamanho · dpi / 72):
  Aptos Narrow 11 dá 9 px na tela (18 ppem) e 47 na impressora (92 ppem);
  Arial 10, 9 e 46. A largura impressa depende da fonte Normal mesmo com a
  mesma largura gravada: 20 caracteres saem 117,27 pt na Aptos Narrow e
  114,75 pt na Arial.
- **Folga da coluna**: `2·⌈MDW/4⌉ + 1` px (5 em MDW 7, 7 em MDW 9); o Excel
  grava `n + folga/MDW` em 256 avos (`n + 199/256` em MDW 9). A largura
  padrão é `baseColWidth · MDW + folga`, arredondada para cima ao múltiplo de
  8 px (80 px em MDW 9).
- **Linhas**: todas, inclusive as de altura fixa, imprimem multiplicadas por
  um fator da pasta: a linha padrão impressa sobre a `defaultRowHeight`
  gravada (Aptos Narrow 11: 127 px / 14,4 pt, ×1,058; Arial 10: 103 px /
  13,2 pt, ×0,936). Uma linha fixa de 30 pt sai 31,68 pt na Aptos Narrow e
  28,08 pt na Arial. **O resultado é truncado** ao pixel: sob Calibri 11
  (×121/120), 25,8 pt dá 216,79 px e sai 216, 36,6 → 307,54 → 307, 51,6 →
  433,58 → 433, 76,8 → 645,33 → 645 (`probe-text-inset`); nenhum fator
  arredondado explica 25,8 e 76,8 juntos. Truncar acerta as cinco alturas
  de `probe-grid` (com a linha padrão do Excel, 127 px), cinco das seis
  de `probe-grid-arial` e 13 das 15 linhas de 30 pt de
  `probe-print-scale` (arredondar acerta 10). As que erram ficam logo
  abaixo de um inteiro e o Excel sobe (Arial 10, 24,6 pt: 191,95 → 192;
  Arial 20: 243,90 → 244; Aptos Narrow 8: 263,89 → 264; 13,8 pt sob Calibri
  11: 115,96 → 116): somar 0,15 px antes de truncar acerta todas (entre 0,11
  e 0,21 serve; não achamos de onde vem). Só nas alturas de pixels inteiros
  na tela: 139,95 pt (233,25 px) dá 1175,97 e sai 1175.
- **Linha padrão impressa** = altura GDI da fonte (ascendente, descendente e
  entrelinha externa no ppem) + 8 px, **mais o que o ascendente passa do
  ppem**: Aptos Narrow 11, 118 + (93 − 92) + 8 = 127; Segoe UI 11, 123 +
  (99 − 92) + 8 = 138; Sitka Text 20, 241 + (191 − 167) + 8 = 273. O excesso
  fica embaixo da linha de base (`probe-row-segoe`). Exata nas 15 fontes de
  `probe-print-scale` e em 18 de mais 20 famílias em 11 e 20 pt; a Century
  Gothic sai 2 a 3 px menor que o modelo e a Ebrima 1. Da VDMX, o GDI não
  usa os registros de conjunto de caracteres 0 (Tahoma).
- **Linha padrão na tela** = ascendente + descendente + |ppem − ascendente| +
  1, sem a entrelinha externa, a 120 dpi: exata em 126 medidas (18 famílias
  de 8 a 20 pt).
- **Linha padrão que não é a da Normal** (`probe-default-row`, `probe-wrap`):
  com todas as células em Arial 11 o Excel grava 13,8 sob a Calibri, e a
  altura pode ser do usuário. As linhas escalam pela linha da Normal na tela
  (14,4), não pela gravada, e a linha de base do texto cai para a do
  `dyDescent` da linha padrão (Arial 11: 26 px, não 32). Reconhecemos a linha
  da Normal comparando a gravada com a dela a 96, 120, 144 e 192 dpi.
- **Autoajuste**: a linha padrão na tela da fonte do texto (20 pt: 43 px =
  25,8 pt, o que o Excel grava); texto quebrado em n linhas, n vezes (3
  linhas de 11 pt: 43,2 pt). Uma fonte
  menor que a Normal não reduz a linha.
- As margens não escalam: a coluna A começa na margem esquerda.
- A imagem de `probe-images` impressa 4,5 % maior é a mesma escala das
  colunas (47/45 em Aptos Narrow 11).
- **Do pixel ao ponto**: as larguras impressas são pixels inteiros, mas o
  PDF as converte como se a folha tivesse um pixel a menos em cada
  direção: A4, 4961 × 7016 px a 600 dpi, vira 595,32 × 841,92 pt como
  4960 × 7015, a partir do canto superior esquerdo (×1,0002 na horizontal,
  ×1,00014 na vertical). As divisas se afastam 0,1 px por coluna (+0,83 px
  em 8 colunas de `probe-center`, folha 2) e o texto desce 0,02 pt a
  97 pt do topo. Com `horizontalCentered` a horizontal fica em pixels
  inteiros (`parse-basics`, páginas 4 a 7 de `probe-pagination`); a
  centralização vertical não muda a vertical. As imagens também ficam em
  pixels inteiros (627 px de largura, 75,24 pt): só a posição escala. Com
  isso, as divisas de todas as fixtures ficam a ±0,17 px (o arredondamento
  a 0,01 pt do PDF) e o erro médio de x do texto cai de 0,02–0,06 pt para
  menos de 0,01 pt.

## Desenho das células

Caso `xlsx/probe-cells` (Aptos Narrow 11, A4, margens pt-BR de 1,3 e 2 cm):
alinhamentos, recuo, transbordo, números que não cabem, quebra, fontes,
preenchimentos, estilos de borda, bordas vizinhas e mesclagem. Ler com
`pdf-probe ops` (textos, `rect` das bordas e preenchimentos) e comparar com
`cargo test -p visual-test -- --nocapture`.

- **Origem**: a grade começa 0,48 pt (4 px a 600 dpi) para dentro do canto
  das margens, e a impressão vai de A1 até a última célula usada.
- **Tamanho da fonte**: arredondado ao ppem da impressora (11 → 11,04;
  20 → 20,04; 8 → 8,04).
- **Texto na horizontal**: da divisa até a origem do texto (e do fim do
  último avanço até a divisa, alinhado à direita), **⌈MDW/4⌉ + 4 px**, com
  a maior largura de dígito da fonte do próprio texto a 600 dpi (não a da
  fonte Normal). Aptos Narrow 11: MDW 47, 16 px (1,92 pt); a 20 pt, MDW
  85, 26 px (3,12 pt). Caso `xlsx/probe-text-inset` (Calibri e Arial de 8
  a 60 pt, "H", "HHHHHHHHHH" e "iiiiiiiiii", à esquerda e à direita): a
  folga não depende do comprimento do texto e é a mesma dos dois lados;
  Calibri 13, 16, 19, 26, 34, 47 e 68 px, Arial 14, 17, 21, 28, 37, 51 e
  74 px, todos pela regra. Também Lucida Console (MDW 101: 30 px),
  Century, Microsoft Sans Serif (93: 28), Tahoma (91: 27) e Tahoma Bold
  (106: 31) a 20 pt, e Century a 11 e 40 pt (`probe-synthetic-styles`).
  É metade da folga da coluna (`2·⌈MDW/4⌉ + 1`), mais 3,5 px. Um nível de
  recuo soma **três espaços da fonte Normal** a 600 dpi, qualquer que seja
  a fonte da célula: 51 px sob Aptos Narrow 11 (espaço de 17 px), 63 sob
  Calibri 11 (21 px), medido em texto Calibri 11 e 20 e Arial 11
  (`probe-fit-fill`, linhas 16, 19 e 20). À direita o recuo conta da
  borda direita.
- **Espaços no fim**: numa linha que não quebra eles contam no alinhamento
  ("Centro   " alinhado à direita termina três espaços antes da folga; no
  centro, um espaço e meio à esquerda). Na linha quebrada eles ficam para
  fora, como no PowerPoint. Caso `xlsx/probe-center` (Calibri 11, Arial 11
  e 24; "i", "Centro", "Texto centralizado" e "Centro   " à esquerda, no
  centro e à direita em colunas de largura 10 e 25; a folha 2 centraliza
  "i" em 24 larguras, de 8 a 19,5; a folha 3 repete a 1 a 50 %; a folha 4
  liga a quebra, com "Centro", uma frase que quebra e "Linha um" / "Linha
  dois" nas mesmas fontes e larguras).
- **Centro**: numa linha que não quebra, a sobra à esquerda é metade da
  sobra da célula em pixels inteiros (o meio pixel cai), **mais 4 px**: o
  texto fica 3,5 ou 4 px à direita do meio, alternando com a paridade da
  largura, em qualquer fonte, tamanho, texto e largura, e os mesmos 4 px
  (0,48 pt) a 50 %, onde a folga escala e isto não.
- **Com quebra ligada** (mesmo numa linha que cabe, e na quebra manual):
  as linhas se alinham como se a borda direita estivesse **3 px mais
  longe**: à direita, 3 px além da folga; no centro, metade da sobra mais
  3 px, em pixels inteiros (o meio pixel cai), sem os 4 px. Os avanços
  desenhados são os mesmos; parte das linhas sai 1 px antes ou depois
  (2 ou 4 px à direita), sem relação com a largura de contorno, a largura
  na tela (96 ou 120 dpi) nem os recuos laterais dos glifos. Na folha 4
  sobra até 0,6 px na maioria das linhas (com o desvio das colunas, já
  corrigido: "Grade impressa") e
  de 0,8 a 1,6 px em 16 de 147; o `probe-wrap` fica a 0,14 pt.
- **Texto na vertical** (`probe-text-vertical`: linhas fixas de 90 pt,
  Calibri e Arial de 8 a 60 pt, Normal Calibri 11; repetido com a Normal
  em Times New Roman 14, com os mesmos resultados em cima e no meio). Em
  pixels de impressora (600 dpi), com ascendente, descendente e entrelinha
  externa do GDI na célula:
  - **em cima**: linha de base a 4 + entrelinha externa + ascendente
    abaixo da borda (as 28 linhas, a até 0,1 pt);
  - **no meio**: o bloco entrelinha + ascendente + descendente centralizado
    em pixels inteiros, o pixel ímpar embaixo (a linha de base fica a
    ⌊(altura − bloco)/2 + ½⌋ + descendente acima da borda de baixo);
  - **embaixo** (o padrão): a linha de base fica acima da borda de baixo,
    **a mesma para todas as células da linha** (o "Base" de 11 pt divide a
    linha de base com o "Ag" de 20 pt). Para fontes do tamanho da Normal
    ou menores, ela fica a descendente da Normal + 7 (o padding da linha
    menos 1): 25 + 7 = 32 com Calibri 11 e 28 + 7 = 35 com Times 14,
    qualquer que seja a fonte da célula. Com as outras fontes, segue o
    descendente delas **na tela** (a 120 dpi aqui), em proporção ao da
    Normal: `d = (dN + 1)·y/yN − 1`, com dN o da Normal e y = descendente +
    o que o ascendente passa do ppem + 1. É o `x14ac:dyDescent` de cada
    linha, 0,05 por pixel de y (Segoe UI 11: 0,4; 20: 0,65). O número da
    linha impresso acompanha. O dN da Segoe UI leva o excesso (24 + 7 + 7 =
    38), o da Aptos Narrow 11 não (25 + 7), porque na tela ela não tem
    excesso; sob a Aptos, os textos de 20 a 40 pt ficam 1 a 3 px baixos. A
    entrelinha externa não conta. Pixels acima da divisa com a Normal
    Calibri: Calibri 32, 32, 37, 54, 76, 103, 153; Arial 32, 32, 32, 43, 59,
    87, 131 (8, 11, 14, 20, 28, 40 e 60 pt; iguais em linhas fixas e
    automáticas). Com a Normal Times: Calibri 35, 35, 35, 50, 71, 97, 143;
    Arial 35, 35, 35, 40, 55, 81, 122. A regra acerta todas a até 1 px,
    menos a Arial 60 (6 px: o Excel grava um descendente de 23 px, a VDMX
    diz 22).
    **Em escala**, essa distância de 100 % (d) vale a partir de 4 px abaixo
    da divisa, escalada, menos os 4 px: `(d + 4)·escala − 4`. Calibri 11
    como Normal: 32, 21, 19 a 20 e 14 px a 100, 70, 64 e 50 %
    (`probe-pagination`, `probe-print-gridlines`, `probe-header-footer`,
    `probe-center`); o descendente da fonte na escala + 7 daria 24, 23 e
    19. O `probe-number-formats` (45 %) passou de 0,72 pt de erro para
    0,01;
  - **com quebra de texto** (`xlsx/probe-border-baseline`: 1 a 3 linhas em
    8, 11, 14 e 20 pt a 100, 70 e 50 %): o passo é a linha padrão impressa
    da fonte (15,24 pt em Aptos Narrow 11), a de 100 % vezes a escala em
    pixels inteiros (Calibri 11: 121, 85, 61). Embaixo, a última linha fica
    a `2d − (descendente da própria fonte + 4)` da divisa, com d a linha de
    base da linha da planilha (3 px acima dela com tudo em Calibri 11, 25
    com um texto de 20 pt ao lado). O texto com quebra também conta em d;
  - **bordas** (`xlsx/probe-border-baseline`): uma borda média, grossa,
    dupla, de traços médios ou inclinada embaixo de qualquer célula sobe d
    em **8 px** (vezes a escala) na linha inteira, e o texto com quebra em
    16. A largura não importa. Vale também numa célula vazia, em coluna
    oculta, fora da área de impressão e como borda de cima da linha
    seguinte; as finas, pontilhadas e as laterais não mexem em nada. As
    bordas do estilo de uma tabela não contam (`xlsx/probe-tables`). Texto
    no alto e no meio não muda, nem a célula mesclada que começa numa linha
    sem a borda. Não medido: bordas do formato da linha ou da coluna inteira
    e texto girado.

  Ascendente e descendente vêm da VDMX quando a fonte tem uma, como no GDI.
- **Transbordo**: texto sem quebra avança pelas vizinhas vazias (à direita,
  à esquerda se alinhado à direita, aos dois lados se centralizado) e é
  cortado pela primeira cheia; **as divisas verticais que ele cruza não são
  desenhadas**; e a área impressa cresce até onde o texto vai (o "s" de
  "Times" em I8 vai sozinho para uma segunda página).
- **Números que não cabem**: o Geral encurta até caber (`0,1235`, `1E+07`);
  os outros formatos, datas e booleanos viram `#` na largura da célula.
- **Recorte do texto**: 0,48 pt para dentro das bordas da célula.
- **Bordas**: retângulos centrados na divisa: fina 0,96 pt (8 px), média
  1,92, grossa 2,88, fio (hair) 0,12; dupla, duas finas com 0,96 entre
  elas; tracejada, 2,88 traço e 0,96 espaço; pontilhada desenhada com
  padrão. O Excel grava cada divisa num lado só (a borda direita de B13
  some quando se define a esquerda de C13), então não há conflito em
  arquivos dele.
- **Preenchimento**: de divisa a divisa, mais um pixel de impressora
  (0,12 pt) à direita e embaixo, que as células seguintes cobrem; as
  vizinhas de uma linha com a mesma cor saem num retângulo só (sem
  emendas). Os padrões (`gray125`,
  `lightGray`, `darkGrid`) são padrões de PDF. O tint das células confere
  com a tabela de "Cores do tema" dentro de 2/255 com HLS em escala 240.
- **Sublinhado**: retângulo de 0,24 pt 0,72 pt abaixo da linha de base, da
  largura do texto; duplo, outro 0,48 pt abaixo.
- **Mesclagem**: o texto se alinha no retângulo inteiro; cada célula da
  borda da mesclagem guarda o seu lado.

## Paginação

Caso `xlsx/probe-pagination` (Calibri 11, A4, margens padrão do pt-BR):
escala de 70 %, ajuste a 1 página de largura, quebras manuais com ordem
"da esquerda para a direita" e centralização, duas áreas de impressão,
títulos de impressão (linhas 1:2 e coluna A) em paisagem, cabeçalho e
rodapé com campos, e primeira página/pares/ímpares com `firstPageNumber`.
Cada célula guarda o próprio endereço, então o texto de cada página diz
quais células ela recebeu:

    cargo run -p pdf-probe -- ops tests/fixtures/xlsx/probe-pagination/reference.pdf 4

- **Margens** em pixels de impressora truncados (0,5118" → 307 px); a grade
  começa 4 px para dentro, e as bordas conferem exatamente com isso.
- **Escala**: cada coluna e cada linha sai com `round(px × escala)`
  (418 → 293 px e 121 → 85 px a 70 %), não com uma escala contínua; a fonte
  vai a `round(tamanho × escala)` no ppem da impressora (11 pt → 7,68). As
  bordas não escalam (fina = 8 px em qualquer escala).
- **Ajuste à página**: o maior percentual **inteiro** em que as páginas
  cabem (64 % onde o ajuste exato seria 64,9 %).
- **Centralização**: `margem + (espaço entre as margens − tamanho)/2 − 4 px`
  nos dois eixos.
- **Várias áreas de impressão**: cada uma começa página nova, no canto da
  margem, na ordem do nome definido.
- **Títulos de impressão**: repetidos nas páginas que começam depois deles,
  ocupando espaço da página (33 linhas na primeira página e 2 + 31 nas
  seguintes).
- **Numeração**: `&P` conta as páginas do trabalho inteiro (a planilha
  "Cabecalho" imprime 14 a 16) e `&N` é o total do trabalho; com
  `firstPageNumber` a planilha conta a partir dele. Pares e ímpares seguem
  a página do trabalho, não o `&P` (`firstPageNumber` 5 na página 16 usou o
  rodapé par).
- **Página vazia** (`xlsx/probe-metafiles`): sem área de impressão, a grade
  de páginas cobre células e desenhos, mas a página sem nada (nenhuma
  célula nas suas linhas, nenhum desenho que a alcance) não sai: imagens
  duas para baixo e duas para o lado dão três páginas, não quatro. Com
  área de impressão ou títulos, não medido; lá a grade sai inteira.

### Títulos de linha e coluna

Casos `xlsx/probe-headings` (Normal Calibri 11: escalas, áreas com 3 a 6
dígitos, títulos de impressão, centralização, linhas e colunas ocultas,
ajuste à página, formas) e `xlsx/probe-headings-font` (Normal Arial 14). Em
pixels de 600 dpi:

- **Largura dos números**: n dígitos da Normal (largura máxima de dígito, já
  na escala) mais os dois recuos do texto da célula, com n o número de
  dígitos da **última linha da área**, no mínimo 3, igual em todas as
  páginas (940 a 1010 dá 4 dígitos já na página que só vai a 988). Calibri
  11: 173, 220 e 314 px com 3, 4 e 6 dígitos, 89 a 50 % e 145 a 83 %; Arial
  14: 237 px, e 170 a 70 %.
- **Altura das letras**: uma linha da Normal na fonte impressa (altura GDI
  + 8 px), não a linha padrão escalada: 121 px a 100 %, mas 64 a 50 %, onde
  as linhas têm 61.
- As duas faixas saem **em todas as páginas**, também sobre os títulos de
  impressão, ocupam o espaço da página (na quebra, no ajuste e na
  centralização) e empurram a grade.
- **Texto** na Normal, centralizado como o das células (+4 px). Os números
  ficam embaixo, na linha de base das células; as letras, no alto (4 px +
  entrelinha externa + ascendente).
- **Linhas** pretas de 8 px em qualquer escala, centradas nas divisas, sob
  as células (uma borda na primeira linha ou coluna as cobre). Linhas e
  colunas ocultas não aparecem.
- **Moldura** de 8 px em volta de tudo, com ou sem linhas de grade: uma por
  página, também com títulos de impressão, e por cima das formas.
- As posições de texto conferem a 0,02 pt (0,13 com a Arial 14, 1 px na
  vertical: o Excel usa 25 px de descendente e a VDMX diz 26; 0,07 na
  página centralizada). O número sobe com a linha de base da
  linha quando ela tem uma borda larga embaixo ("Desenho das células").
- Não medido: Normal em negrito ou colorida, colunas mais estreitas que as
  letras e várias áreas de impressão com números de dígitos diferentes.

## Ajustar, preencher e centralizar

Caso `xlsx/probe-fit-fill` (Calibri 11): `shrinkToFit` em colunas de
largura 10 e 25 nos três alinhamentos, com quebra, recuo e numa linha alta;
`fill`; `centerContinuous` ("Centralizar seleção"). Em pixels de 600 dpi,
com P o recuo do texto (⌈MDW/4⌉ + 4) e W a largura da célula.

- **Reduzir para caber**: o texto que não cabe sai numa fonte menor, de
  ppem inteiro; a altura da linha não muda. O modelo é
  **⌊ppem · (W − 2·P − recuo) / largura⌋**, com P e a largura do texto na
  fonte original: acerta 8 de 13 casos, os outros erram 1 a 2 px de ppem
  (Calibri 11 "Texto um pouco longo" em W 507: 52 contra 51; Calibri 20 em
  W 507: 50 contra 48 e 24 contra 23). Nenhum modelo linear, de avanços
  arredondados ou medido na tela a 96 ou 120 dpi serve a todos: na Calibri
  20 em W 507, o número "1234567,891" pede uma largura disponível maior que
  as frases com espaços. Depois de reduzido, o texto se alinha com o P da
  fonte nova. Na vertical, embaixo a linha de base fica onde ficaria a da
  fonte original; em cima e no meio, conta a fonte nova. Um número reduzido
  aparece inteiro (sem o Geral encurtado nem `###`). Com quebra, a quebra
  vence e nada se reduz. O texto reduzido não transborda.
- **Preencher** (`fill`): o texto se repete **⌊(W − 2·P) / largura⌋**
  vezes, no mínimo uma, a partir de P à esquerda; os espaços do fim contam
  ("x " sete vezes). Não transborda: o que passa da célula é cortado.
  Acerta 15 de 16 casos; o hífen da Calibri em W 507 dá 16,96 cópias e o
  Excel desenha 17. Números também se repetem ("1212121212").
- **Centralizar seleção** (`centerContinuous`): o texto se centraliza na
  sequência que vai da sua célula até a última vazia à direita com o mesmo
  alinhamento (uma célula vazia à esquerda não entra: "De C a E"; um
  segundo texto na sequência começa a sua). Números também. As bordas
  verticais dentro da sequência somem, como numa mesclagem. A área impressa
  vai até o fim da sequência, e um texto mais largo que ela transborda
  para os dois lados como o centralizado.
- **Bordas no corte entre colunas**: a borda direita de uma célula da
  página anterior não aparece na seguinte (F16, F19 e F20 com bordas, a
  página 2 com a coluna G sem nenhuma); o Excel só desenha as bordas das
  células que imprime.

## Padrões nas células

Caso `xlsx/probe-patterns` (Calibri 11): os 17 `patternFill @patternType`
além de `solid`, em preto sobre branco, em C02040 sobre FFF0C0, sem cor
de fundo e numa mesclagem; a planilha 2 a 50 %; a 3 com colunas e linhas
de tamanhos quebrados lado a lado. Ler com `mutool show` (os padrões e
as imagens deles).

- **Como o Excel desenha**: cada preenchimento é um padrão de ladrilho
  (`PatternType 1`, colorido) de uma imagem RGB 8 × 8 desenhada em
  0,96 × 0,96 pt: um pixel de impressora (0,12 pt) por ponto do bitmap. A
  matriz é `[1 0 0 1 0 altura]`: o canto superior esquerdo do ladrilho no
  da página, no espaço da página, sem o esticamento da grade. A 50 % o
  ladrilho é o mesmo (não escala). Células vizinhas com o mesmo
  preenchimento saem num retângulo só, o que não muda o desenho.
- **Bitmaps**: em `xlsx_pdf::pattern`, lidos do PDF. Não seguem os nomes:
  `darkGray` cobre metade dos pontos (xadrez), `mediumGray` um quarto,
  `lightGray` um oitavo, `gray125` 1/16 e `gray0625` 1/32. Os bitmaps não
  dependem das cores.
- **Cores**: frente em `fgColor`, fundo em `bgColor`; sem `bgColor`, o
  fundo é branco.

Conversor: 0,9988 neste caso; a 300 dpi diferem 0,005 % a 0,009 % dos
pixels de cada página.

## Gradientes nas células

Caso `xlsx/probe-cell-gradients`: `gradientFill` linear a 0, 45, 90 e 135
graus, de caminho (centro, cantos, retângulo no meio), três paradas,
mesclagem e vizinhas.

- **Cores**: rampas lineares em sRGB, também com duas paradas (o PowerPoint
  usa outra curva).
- **Ângulo**: o de um quadrado esticado à célula: a 45°, a linha de cor
  igual segue a outra diagonal.
- **Caminho**: a cor da primeira parada enche o retângulo `left`…`bottom` e
  a rampa vai dele a cada lado; vale a maior das distâncias em x e em y,
  como fração.
- **Como o Excel desenha**: a 0 e 90° numa célula só, faixas de cor única
  de ~0,6 pt, com costuras claras entre elas na tela; o resto, uma imagem. O
  conversor grava um sombreado contínuo, sem costuras, e uma imagem a 96 dpi
  no de caminho.

Conversor: ver `tests/baselines.tsv`; o que difere são as costuras do Excel.

## Formatação condicional

Caso `xlsx/probe-conditional` (Calibri 11): na planilha "Regras", uma
regra por coluna sobre 1 a 10 (maior que, entre, igual a uma célula,
menor que, 3 maiores, 20 % menores, acima e até a média, duplicados,
formato de número), regras de texto e vazios, e regras sobrepostas; na
"Escalas", escalas de 2 e 3 cores (mínimo, percentil 50, máximo,
percentis 10 e 90, números 3 e 8, com vazios e texto); na "Padrao",
preenchimentos com padrão.

- **Gravação**: o `dxf` de um preenchimento liso é um `patternFill` sem
  tipo, com a cor em `bgColor`; com padrão, `fgColor` é a cor do padrão e
  `bgColor` o fundo (sem `bgColor`, branco). A fonte só grava o que muda
  (`<b val="0"/>` desliga). O COM grava `stopIfTrue="1"` em toda regra
  criada por `FormatConditions.Add`.
- **Desenho**: o preenchimento da regra cobre o da célula; fonte, bordas
  e formato de número se sobrepõem aos da célula. Os padrões são os mesmos
  ladrilhos do preenchimento comum ("Padrões nas células").
- **Prioridade**: a regra de prioridade menor vence em cada propriedade;
  `stopIfTrue` numa regra que vale impede as seguintes (C19:C23: a regra
  "> 2" com parada tira o negrito de "< 5" de 3 e 4).
- **Escolha das células**: texto sem diferença de maiúsculas ("an" pega
  "ANANÁS"); a célula vazia conta como vazia em `containsBlanks`; os
  N maiores e o percentual contam só números (20 % de 10 → 2); a média é
  só dos números.
- **Escalas de cor**: só números (vazio e texto ficam sem cor). Os
  percentis são os de `PERCENTIL.INC` (50 % de 1..10 → 5,5). Entre dois
  limites, cada canal vai da cor de baixo para a de cima e é **truncado
  na direção da cor de baixo**: `c0 + trunc((c1 − c0)·t)` (FFFFFF→63BE7B
  em 2 de 1..10: EEF8F1, não EEF8F0); fora dos limites, a cor da ponta.
  Todas as cores da planilha conferem.

Conversor: 0,9664 neste caso; a 300 dpi diferem até 0,05 % dos pixels
de cada página (antialiasing e a ponta das bordas).

## Regras por fórmula e períodos de data

Caso `xlsx/probe-cf-formulas` (Calibri 11): na planilha "Regras", uma
tabela com regras por fórmula (a linha inteira pelo status, `$B2`; acima
da média; item repetido com `CONT.SE`; `cellIs` com o operando `$C2/10`;
um nome definido; `ÉNÚM(PROCURAR(…))`; linhas pares com `MOD(LIN();2)`;
uma regra que lê outra planilha); na "Períodos", as mesmas datas sob cada
um dos dez períodos; na "Conferência", ~90 fórmulas como texto e as mesmas
calculadas pelo Excel.

- **Gravação**: a fórmula vai em inglês, com `,`, relativa à primeira
  célula do `sqref` (o COM a lê relativa à célula ativa, no idioma da
  interface: o script seleciona a primeira célula e traduz pela
  `FormulaLocal` de uma célula de rascunho). A regra que lê outra planilha
  só existe na extensão x14 (`x14:cfRule` com `xm:f`, `xm:sqref` e o
  formato dentro dela, `x14:dxf`). Um período grava `timePeriod` e uma
  fórmula equivalente (`FLOOR(B2,1)=TODAY()`).
- **Avaliação**: como fórmula matricial (`E(C2:C4>0)` vale VERDADEIRO na
  regra; numa célula comum, sem matriz, dá `#VALOR!`). A regra vale com
  VERDADEIRO ou um número diferente de 0; erro e texto não valem. As ~90
  fórmulas da "Conferência" dão o mesmo resultado no `xlsx::formula`
  (teste `formulas_evaluate_as_in_excel`): `0,1+0,2=0,3` é VERDADEIRO
  (15 algarismos), `-2^2` é 4, `1,5&""` é "1,5" e VERDADEIRO&"" é
  "VERDADEIRO" (o idioma do sistema), `VALOR("12,5")` é 12,5, o vazio vale
  0 e "", `CONT.SE(…;"")` conta os vazios.
- **Períodos**: a semana vai de domingo a sábado (26/12/2026, um sábado:
  "esta semana" é 20 a 26/12); "últimos 7 dias" são hoje e os 6 anteriores;
  os meses são os do calendário. Todas as células conferem.
- **Hora da impressão**: `HOJE()` e os períodos usam a hora da impressão
  (`Options::now`); o `visual-test` passa a `CreationDate` da referência.

Conversor: 0,9751 neste caso; as páginas das regras e dos períodos
diferem só no antialiasing.

## Barras de dados

Caso `xlsx/probe-data-bars` (Calibri 11): uma regra de barras por coluna
sobre as linhas 2 a 11: a barra que a faixa de opções cria (gradiente azul
com borda, mínimo e máximo automáticos, eixo automático, negativos em
vermelho), sólida verde sem borda, −5..4, números 3 e 8, só a barra,
direita para a esquerda, valores irregulares numa coluna três vezes mais
larga, eixo no meio da célula, 0..9 com um vazio e um texto; as linhas 13
a 15 repetem três delas a 30 pt.

- **Gravação**: o `cfRule` do `dataBar` guarda os limites, a cor e
  `showValue`; o resto vem no `x14:cfRule` do `extLst` da planilha, ligado
  pelo `x14:id`: `minLength`/`maxLength` (o COM grava 0 e 100), `gradient`,
  `border` e as cores da borda, dos negativos e do eixo, `axisPosition`,
  `direction` e os limites automáticos (`autoMin`/`autoMax`). Sem a
  extensão valem os padrões das barras do Excel 2007 (10 % a 90 %,
  gradiente, sem eixo).
- **Limites**: `min`/`max` são o menor e o maior número; os automáticos
  são o menor mas no máximo 0 e o maior mas no mínimo 0 (1..10 começa do
  0: o 1 tem barra). Só números têm barra; vazio e texto ficam sem ela.
- **Geometria**, em pixels de impressora a 100 %: a área da barra fica a
  12 px das bordas esquerda e direita da célula, 11 px abaixo do topo e
  21 px acima da base (linha de 121 px → barra de 89; de 252 → 220). Sem
  eixo, a barra cresce da esquerda (da direita em `rightToLeft`) por
  `(v − mín)/(máx − mín)` da área (o mínimo sem barra).
- **Eixo**: automático na posição de 0 entre os limites, ou no meio da
  célula. A unidade é a área sobre `máx − mín` (no meio, a meia área
  sobre o maior módulo); a barra mede `|v|` unidades a partir da borda do
  eixo e para na da célula (em −5..4, o 4 encosta na direita e o −5 no
  eixo). O eixo tem 8 px de largura, em traços de 24 px com intervalos de
  8 px contados do topo da página (intervalo primeiro), em toda a altura
  das células da regra (nas vazias e nas de texto também desenhamos, sem
  medida).
- **Cores**: o gradiente vai da cor da barra, na origem (o eixo ou a
  borda), à cor clareada até a ponta: `c + trunc((255 − c)·0,85)` por
  canal (638EC6 → E7EEF6, FF0000 → FFD8D8). A borda são 8 px por dentro
  do retângulo da barra.
- `showValue="0"` esconde o número da célula.

Conversor: 0,9767 neste caso; a diferença é de 1 px na borda de cima ou
de baixo de algumas barras (o arredondamento das linhas).

## Conjuntos de ícones

Caso `xlsx/probe-icon-sets` (Calibri 11): na planilha "Regras", uma regra
por coluna sobre 1 a 10 (setas, semáforo, símbolos, quartos, só o ícone,
invertido, limites numéricos 4 (≥) e 8 (>), valores centralizados, com
vazio e texto, alinhados à esquerda), três linhas de 30 pt alinhadas em
baixo, no meio e em cima, e uma célula por fonte (Calibri 8 a 48, Arial
11, Times New Roman 20, Cambria 11, Calibri negrito); na "Todos", os 20
conjuntos sobre 1 a 5.

- **Gravação**: `iconSet` com o nome do conjunto (sem ele,
  `3TrafficLights1`), `showValue`, `reverse` e um `cfvo` por ícone, com
  `gte="0"` quando o limite é "maior que". Os conjuntos do Excel 2010
  (`3Stars`, `3Triangles`, `5Boxes`) e os de ícones escolhidos um a um
  (`x14:cfIcon`) só existem no `extLst`, com o intervalo em `xm:sqref` e
  os valores em `xm:f`.
- **Escolha**: o ícone do maior limite que o número alcança; os
  percentuais são do intervalo entre o menor e o maior número (33 e 67 em
  1..10: 1–3, 4–7, 8–10). Só números têm ícone.
- **Desenho**: o Excel imprime cada ícone como um bitmap 24 × 24 com
  máscara; aqui são vetores próprios com as mesmas cores de preenchimento
  e contorno (vermelho D65532/9D371B, amarelo EAC282/A4802B, verde
  68A490/326F5B, cinza 808080/646262, azul 4A7DB1/335F8C …).
- **Tamanho**: o lado do ícone é o tamanho impresso da fonte da célula em
  pixels de 600 dpi mais 8 (Calibri 8 → 75 px, 11 → 100, 14 → 125, 20 →
  175, 28 → 241, 48 → 408; Arial, Times e Cambria iguais).
- **Lugar**: a base do ícone fica na descendente da fonte, abaixo da
  baseline da primeira linha, qualquer que seja o alinhamento vertical
  (Calibri 11: 25 px; Arial e Cambria 11: 20 px). A esquerda fica
  `0,125·f − 3` px para dentro da célula, com `f` os pixels da fonte
  (ajuste sobre os seis tamanhos de Calibri; erro até 1 px). O texto
  alinhado à esquerda começa depois do ícone (margem + lado); à direita e
  centralizado não se move (o centro é o da célula inteira), e um número
  largo passa por cima do ícone. `showValue="0"` esconde o valor e deixa
  o ícone.

Conversor: 0,8892 neste caso; a diferença é o desenho dos ícones
(vetores contra os bitmaps do Excel), não o lugar.

## Tabelas no Excel

Caso `xlsx/probe-tables` (Calibri 11): dez tabelas (ListObjects) com
estilos embutidos e opções diferentes (totais, primeira e última coluna,
faixas de linha e de coluna, sem cabeçalho), uma tabela com formatos
próprios e formatação condicional ("Direto") e uma com um estilo da pasta
("Custom": faixas de 2 e 1 linhas). Comparação visual e `mutool trace`.

- **Os estilos embutidos** (`TableStyleLight1` a `Dark11`) não vão no
  arquivo: a tabela só os nomeia. Saem do próprio Excel pelo COM
  (`TableStyles`, `tools/office-export/table-styles.ps1`) para
  `crates/xlsx/src/table_styles.txt`, com as cores como índice do tema e
  tint (o `ThemeColor` do COM é o `theme` do XML + 1). São as
  predefinições do ECMA-376 (`presetTableStyles.xml`). Os estilos da pasta
  vêm de `tableStyles` em `styles.xml`, cada elemento com um `dxf` e
  `size` (as faixas).
- **Elementos**, empilhados nesta ordem (o seguinte por cima): tabela
  inteira, faixas de coluna, faixas de linha, primeira coluna, última
  coluna, linha de cabeçalho, linha de total e as células dos cantos
  (cabeçalho e total da primeira e da última coluna). As faixas cobrem só
  o corpo, a partir da primeira linha (ou coluna) dele, em ciclos do
  tamanho da primeira e da segunda; a primeira e a última coluna vão do
  cabeçalho ao total. As bordas `left`/`right`/`top`/`bottom` de um
  elemento contornam cada área dele (cada faixa), `vertical` e
  `horizontal` ficam entre as células de dentro.
- **Com os formatos da célula**: o que a célula define ganha, propriedade
  a propriedade. Uma propriedade da fonte vale quando difere da do estilo
  Normal (cor, negrito, itálico, tachado, sublinhado): o cabeçalho com cor
  preta própria continua em negrito. Um preenchimento próprio, ou uma
  borda própria da célula ou da vizinha na mesma divisa, também ganha. A
  formatação condicional vai por cima de tudo.
- Os botões do filtro não saem na impressão.
- Com isso as quatro páginas ficam em 0,966 / 0,993.

## Texto girado

Caso `xlsx/probe-text-rotation` (Calibri 11): "Girado 123" de 90° a −90°
nos alinhamentos, empilhado, com bordas, com quebra, e as planilhas
"Tamanhos", "Tamanhos2" e "Quebra2": a 90° e −90° em Calibri de 6 a 60 pt,
Arial 11 e 20 e Times 11 e 20, com e sem quebra, nos três alinhamentos dos
dois eixos; "Obliquos": 60°, 30°, −30° e −60° em Calibri 8 a 40 e Arial
11; "Quebra3": um texto que quebra a 60°, 45°, 30°, −30° e −45° em
Calibri 11 e 20 e Arial 11. Em pixels de 600 dpi, com P o recuo do texto deitado
(⌈MDW/4⌉ + 4) e a ascendente, a descendente e a altura (com a entrelinha
externa) do GDI:

- **Um quarto de volta** (`textRotation` 90, para cima, e 180, para
  baixo) é o texto deitado ao longo da altura da célula: o alinhamento
  vertical põe cada linha ao longo dela (embaixo, o começo do texto a 90° e
  o fim a −90°) e o horizontal põe o bloco de linhas na largura. Geral é à
  direita a 90° e à esquerda a −90° (o canto onde o texto começa fica
  embaixo), também nos números.
- **Ao longo**: as linhas cabem entre **P − 7** acima da borda de baixo e
  P abaixo da de cima, e quebram nesse comprimento; centradas no meio
  desse trecho, sem o deslocamento de 4 px do texto deitado. A ponta onde
  o texto começa confere a 0,1 px em todos os tamanhos.
- **Através**: o bloco mede (n − 1) × (altura + 8) + altura **+ 5**, entre
  P e P das bordas, o meio arredondado para a esquerda; a primeira linha a
  90° (a última a −90°) na beira esquerda do bloco, com a ascendente (a
  descendente) para dentro. A linha de base sai ainda **ppem / 60** px
  (arredondado) para o lado da descendente (1 px a 67 ppem, 6 a 333, 8 a
  500, nas três fontes; a 117 ppem são 3 e não 2). Os 5 px e a entrelinha
  externa ficam sempre do lado direito.
- **Recorte**: sem quebra, só a área impressa (o texto passa da linha); com
  quebra, a célula 4 px para dentro nos quatro lados.
- Com isso as 114 linhas de ±90° das páginas 6 a 10 ficam a até 0,25 pt
  (média 0,03 a 0,12).
- **Oblíquo** (os outros ângulos), numa linha, recortado pela célula. A
  caixa é a do quarto de volta (a linha × a altura + 5), girada; a linha
  de base fica a **yMax** (o topo da caixa da fonte, `head`) + ppem / 60
  da beira do lado da ascendente.
  - Através: a caixa entre P e P, o meio arredondado para a esquerda;
    Geral à esquerda subindo e à direita descendo.
  - Embaixo, o ponto mais baixo da linha de base fica a
    `P − 2 + (ascendente + descendente − yMax − P + 2) × cos θ` da borda;
    em cima, o canto da caixa do lado da ascendente a `P + 2 + entrelinha
    externa` da borda de cima; no meio, a média. A parte de baixo é um
    ajuste: confere a 1–2 px na Calibri 8 e 11, a 4 na Arial 11 e a 5 na
    Calibri 40.
  - Numa célula **com borda** a célula vira um paralelogramo: o lado de
    cima desloca altura / tan θ (para a direita com θ positivo), o de
    baixo fica; as bordas laterais são retas inclinadas entre os centros
    das de cima e de baixo e o preenchimento é o paralelogramo, os dois
    meia linha fina (4 px) à esquerda das linhas da grade; a borda de cima
    começa onde acaba o lado esquerdo (planilha "Bordas", a 0,01 pt). O
    recuo de cada lado conta do lado inclinado, na altura do canto da
    caixa que o toca. Sem borda, a célula fica retangular.
  - Os avanços no `TJ` do Excel encolhem 1,5 a 2,2 % com o ângulo, sem
    regra; a largura que alinha é a do texto deitado.
  - Com isso, os ângulos positivos ficam a até 0,2 pt na horizontal e
    0,64 pt na vertical (Calibri 40); os negativos saem 0,2 a 0,4 pt à
    direita (−15° à esquerda), sem regra achada.
  - **Com quebra** (planilha "Quebra3"): as linhas quebram no
    comprimento que cabe entre o ponto mais baixo e o mais alto acima,
    (alto − baixo) / |sen θ|, sem contar os espaços do fim, e ficam a uma
    linha padrão uma da outra através (para o lado da descendente). Cada
    linha se põe sozinha ao longo da altura: embaixo, os começos numa
    altura só e em cima os fins (descendo, a linha mais comprida marca as
    duas: os começos sobem e os fins descem o quanto ela sobe); no meio, a
    média. Através, o bloco fica entre os recuos pela linha que mais
    aperta de cada lado (à esquerda, à direita). Centrado, o meio se
    calcula com as linhas como ficam embaixo (em cima, como ficam): a
    primeira linha guarda esse x na sua altura e as outras a seguem.
    Recorte: uma janela de colunas inteiras a partir da esquerda da caixa
    do texto, larga o bastante para ele, cortada na área impressa; na
    prática, só a linha e a página cortam. Com isso as linhas das páginas
    15 a 17 ficam a até 0,3 pt nos ângulos positivos e 0,74 nos negativos
    (o mesmo resto do texto numa linha).
  - Não feito: o paralelogramo com bordas médias, grossas ou duplas (não
    medidos).
- **Empilhado** (255; planilhas "Pilha" e "Pilha2", Calibri 8 a 40 e
  Arial 11): um caractere por linha (o espaço também), as linhas a cada
  linha padrão da fonte (121 px na Calibri 11), cada uma centrada num
  bloco da largura de uma linha a 90° (altura + 5 px), que se põe entre
  os recuos como ela (à esquerda, centrado com o meio arredondado para a
  esquerda, à direita). Em cima, a primeira linha de base fica onde fica
  a do texto deitado; embaixo, a última a **descendente + 6 px** da borda
  (o texto com quebra fica a + 8 px); no meio, no meio caminho entre as
  duas, o pixel ímpar em cima. As 90 letras conferem a 0,02 pt.

## Cabeçalho e rodapé

Caso `xlsx/probe-header-footer` (Calibri 11, A4): tamanhos 8, 11 e 20 nas
três seções, várias linhas, outras fontes, sublinhado e tachado, escala de
50 % com e sem `scaleWithDoc`, margens largas com e sem
`alignWithMargins`, e primeira página diferente numa planilha que não abre
o trabalho. Em pixels de 600 dpi, com a margem truncada:

- **Duas diagramações.** Seção de uma linha num formato só: linha de base
  a `margem do cabeçalho + 8 + entrelinha externa + ascendente` do topo
  (8, 11 e 20 pt conferem); no rodapé, a `margem do rodapé + 15 +
  descendente` da base. Seção com várias linhas ou vários formatos: 8 px
  mais para fora nos dois casos, e também na horizontal (abaixo). As linhas avançam pela linha padrão da
  fonte (altura do texto + 8 px; 121 px na Calibri 11).
- **Horizontal**: numa seção de uma linha num formato só, esquerda e
  direita a 8 px para dentro das margens; numa de várias linhas ou vários
  formatos, sobre as margens (planilhas "Fontes" e "Lados", a 0,13 pt).
  Sem `alignWithMargins`, as margens ficam a 0,75" das bordas do papel.
  Centro, numa seção de uma linha num formato só: a sobra entre as margens à esquerda é a metade em pixels
  inteiros, o meio pixel para cima, **menos 4 px** (o espelho das células;
  9 seções de `probe-header-footer` e as de `probe-pagination`, a 0,07 pt).
  Seção de várias linhas ou vários formatos: cada linha no meio exato. Só medido com margens
  simétricas. Parte das linhas sai 1 px mais larga no Excel e o centro, meio
  pixel à esquerda.
- **Escala**: com `scaleWithDoc` o tamanho escala como o das células
  (11 pt a 50 % → 5,52); folgas e margens não.
- **Primeira página diferente**: só na primeira página do trabalho; a
  planilha "Segunda" (página 10) usou o cabeçalho normal.
- **Formatação**: a fonte padrão é a Normal; `&K` vale até o fim da seção;
  o sublinhado sai com a posição e a espessura da fonte.

### Imagens no cabeçalho

Caso `xlsx/probe-header-pictures` (Calibri 11, margens de cabeçalho e
rodapé de 8 mm = 188 px): foto, PNG chapado, PNG com alfa e o EMF de
`New-ProbeMetafiles` em várias seções (`&G`), sozinhos, com texto, entre
linhas e em escala. A imagem de cada seção vem do `legacyDrawingHF`, um
desenho VML com uma forma por seção chamada pelo lugar (`LH`, `CH`, `RH`,
`LF`, `CF`, `RF`) e, para a primeira página e as pares, com `FIRST` ou
`EVEN` no fim; o tamanho vem do `style` da forma.

- **Tamanho**: em pixels de impressora inteiros, esticado como a grade
  (largura pela das colunas, altura pela das linhas) e, com
  `scaleWithDoc`, pela escala da página: 144 × 72 pt sai 1253 × 605 px
  (150,36 × 72,6 pt) e, a 50 %, 627 × 303.
- **Seção só com a imagem**: no cabeçalho, o topo dela na margem do
  cabeçalho; no rodapé, a base na margem do rodapé. Sem o recuo de 8 px
  do texto nas laterais: à esquerda, na margem esquerda; à direita,
  encostada na direita; no centro, centrada exata entre as margens.
- **A grade não se move**: uma imagem mais alta que a margem de cima
  cobre as células.
- **Imagem com texto ou entre linhas** (cabeçalho, a 0,01 pt): a imagem
  conta na linha com a sua altura acima da linha de base, mais a
  descendente e a entrelinha externa da fonte em que o `&G` foi escrito;
  a base dela fica 8 px acima da linha descendente (17 px abaixo da linha
  de base, em Calibri 11). No rodapé, a imagem da última linha encosta
  a base na margem, e a linha de cima conta a partir do topo da imagem.
  Medido em uma imagem por linha e só com Calibri 11.
- **Não entendido**: na linha "antes &G depois" a imagem de 72 pt sai
  78,12 pt de largura (651 px); sozinha, a mesma largura sai 75,24
  (627 px). Desenhamos 75,24 nos dois casos.
- **Primeira página**: a imagem `LHFIRST` segue a regra do texto: só na
  primeira página do trabalho (a planilha "Primeira" não a imprime).

## Linhas de grade impressas

Caso `xlsx/probe-print-gridlines` (Calibri 11, A4, `PrintGridlines`):
grade simples, bordas e preenchimento, células esparsas, 50 %, mesclagem,
coluna larga, linha alta e coluna oculta. Em pixels de 600 dpi:

- **Linhas**: retângulos pretos de 1 px a qualquer escala, no pixel à
  direita (verticais) ou abaixo (horizontais) da aresta da célula, que é
  4 px (`GRID_INSET`) para fora do recorte do texto. Saem depois do texto
  e antes das bordas.
- **Onde não saem**: dentro de mesclagens, sob bordas e em toda aresta de
  célula preenchida (as dos dois lados). A coluna oculta deixa uma linha
  só.
- **Moldura**: um traço de 8 px (a borda fina), centrado nas arestas de
  fora do bloco da página, também a qualquer escala; é o último desenho.
- **Intervalo**: sem área de impressão, de A1 à última célula usada,
  todas com linhas (planilha "Esparsa").

## office2pdf contra o Office

`cargo test -p visual-test --test engines -- --ignored --nocapture` converte
cada fixture com o office2pdf (`cargo install office2pdf-cli`; aqui a
0.11.1, com `--xlsx-ui-script latin` e, nas planilhas, `--paper a4`) e
grava `target/visual-office2pdf/summary.tsv` ao lado das pontuações do
nosso conversor. Medido em 2026-12-03, Jaccard médio / SSIM médio:

| Fixture | Nosso | office2pdf |
|---|---|---|
| pptx/corpus-features (10 slides) | — | 0,8669 / 0,9058 |
| pptx/probe-kerning | — | 0,8006 / 0,9671 |
| pptx/probe-line-spacing | — | 0,7653 / 0,9003 |
| xlsx (14 fixtures) | 0,18–0,98 | 0,00–0,63; abaixo do nosso em todas |

No PPTX, por slide do `corpus-features`: SmartArt 1,00, fundo com imagem
1,00, imagens 1,00, tabela 0,98, formas 0,97, gráfico 0,93, título 0,90,
texto 0,90, gradiente 0,79, marcadores 0,21. O que erra:

- **Marcadores**: ignora o espaço antes dos parágrafos do `bodyStyle` do
  mestre (`spcBef` de 10 pt): as linhas saem coladas, e o resto do slide
  sobe.
- **Gradiente de fundo**: interpola as cores de outro jeito (o meio sai
  mais claro que no PowerPoint).
- **Texto**: encolheu uma caixa com `spAutoFit` (ajustar a forma ao
  texto) e formatação mista como se fosse `normAutofit`; a última linha
  cheia de um parágrafo justificado não sai justificada.
- **Gráfico**: certo, com o eixo e a legenda alguns pontos deslocados.

No XLSX ele não segue a impressão do Excel (larguras de coluna, alturas
de linha, paginação, cabeçalhos e rodapés), e algumas páginas saem em
paisagem: `probe-pagination` dá 16 páginas contra 19.

O corpus é sintético (um slide por recurso de P1 a P7).

### Corpus real (2026-12-24)

Quatro apresentações reais (86 slides), fora do repositório, com as
referências exportadas pelo PowerPoint desta máquina:
`OFFICE_PDF_CORPUS=<pasta>` no mesmo teste (uma pasta por caso com
`input.pptx` e `reference.pdf`; saída em `target/visual-corpus/`).
Jaccard médio / SSIM médio, todas com o número de páginas do PowerPoint;
"depois do P8" é antes das fontes embutidas:

| Apresentação | Depois do P8 | Nosso | office2pdf |
|---|---|---|---|
| A: 11 slides, fontes embutidas (Exo 2, Roboto Condensed Light) | 0,7719 / 0,8960 | 0,9081 / 0,9637 | 0,7242 / 0,8702 |
| B: 54 slides, fontes embutidas (Josefin Sans, Fauna One, Calibri) | 0,9227 / 0,8785 | 0,9660 / 0,9553 | 0,7560 / 0,8368 |
| C: 12 slides, fontes embutidas (Poppins só em negrito), 42 MB de imagens | 0,9176 / 0,9160 | 0,9817 / 0,9782 | 0,8904 / 0,8842 |
| D: 9 slides, fontes instaladas (Arial Nova) | 0,9944 / 0,9892 | 0,9944 / 0,9892 | 0,9836 / 0,9394 |

Tempo de conversão (release): 0,8 / 1,0 / 4,5 / 0,7 s, contra 0,6 /
0,9 / 2,3 / 0,9 s do office2pdf (decodificar as fontes custa de 2 a
40 ms cada). As piores páginas agora ficam entre 0,78 e 0,84 (A e B):
quebras de linha diferentes em caixas estreitas, o desenho das linhas da
rede em A e trechos em negrito sem a face negrito.

### Fontes embutidas

Caso `pptx/probe-embedded-fonts` (Fauna One e Poppins Bold, instaladas
só durante a geração) e as apresentações A–C do corpus.

- **Formato**: `p:embeddedFontLst` lista cada família (`p:font
  typeface`) com até quatro faces (`p:regular`, `p:bold`, `p:italic`,
  `p:boldItalic`), cada uma uma parte `ppt/fonts/*.fntdata`. São Embedded
  OpenType (assinatura `LP` no byte 34) com `TTEMBED_TTCOMPRESSED`: a
  fonte vem em MicroType Express (três blocos LZCOMP; o primeiro tem as
  tabelas, com o `glyf` em tripletos como o do WOFF2, sem `loca`; os
  outros dois, as instruções). O `office_fonts::eot` reconstrói um
  TrueType sem hinting (sem `cvt`, `fpgm`, `prep`, `hdmx`, `VDMX`), que
  basta para medir e desenhar: os contornos da Calibri embutida em B
  saem iguais aos do `calibri.ttf` instalado (428 glifos).
- **Qual face**: uma fonte instalada vence a cópia embutida (a Calibri
  não é nem embutida pelo PowerPoint). Uma fonte do cache de nuvem do
  Office (`FontCache\4\CloudFonts`) não conta como instalada para uma
  família que o arquivo traz: com a Poppins regular e negrito nesse cache,
  o texto sai na Poppins Bold embutida (o PowerPoint desta máquina não usa
  o cache: a Aptos pedida sai em Calibri). Sem a face pedida, vale outra
  face embutida da família, inclusive o negrito para o texto regular, sem
  negrito ou itálico sintético.
- **Proporção da linha** (onde fica a primeira baseline, ver "Texto em
  caixa"): com `USE_TYPO_METRICS` no `fsSelection` do OS/2, o PowerPoint
  usa as métricas typo com o `typoLineGap` em cima: `(typoAscender +
  typoLineGap) / (typoAscender − typoDescender + typoLineGap)`. Fauna One
  (987/243, sem gap): 0,802, primeira baseline a 38,52 pt de 40 pt
  (medido 38,54; pelo `usWin`, 0,788, daria 37,8). Poppins Bold
  (1050/350, gap 100): 0,767, baseline a 36,8 pt de 40 pt e 25,76 de 28
  (medidos 36,86 e 25,82; sem o gap, 0,75, daria 36,0). Sem o bit, segue
  o `usWin` (Calibri 0,78). A Aptos também liga o bit, mas o Office
  daqui não a acha, e ela ficou sem medição.

## Estrutura da apresentação

Caso `pptx/probe-structure` (slide 4:3, três slides, o segundo oculto):
o PDF do PowerPoint tem 2 páginas (o oculto fica de fora) de exatamente
720 × 540 pt, o tamanho do `sldSz`.

## Formas

Caso `pptx/probe-shapes` (5 slides sem texto: predefinições e
preenchimentos, linhas e setas, grupos e imagens, formas do mestre e do
layout). Ler os caminhos: `mutool clean -d -a reference.pdf limpo.pdf` e
`mutool show -b limpo.pdf <objeto do /Contents>`.

- **Estilo do tema**: sem `a:ln`/preenchimento próprios, a forma usa o
  `p:style` (`fillRef idx="1"` accent1, `lnRef idx="2"` accent1 com
  `shade 15%`): preenchimento 156082, contorno 042433 de 1,5 pt, o
  segundo `a:ln` do `lnStyleLst`. Um `a:ln` da forma só troca o que traz
  (`<a:ln w="9525"><a:tailEnd type="triangle"/></a:ln>` mantém a cor, o
  `cap="flat"` e a junção do tema). Sem `a:miter`/`a:round`/`a:bevel` em
  lugar nenhum, a junção é redonda (`1 j`).
- **Preenchimento**: regra par-ímpar (`f*`). As faces das predefinições
  com `fill="lighten|darken…"` no `presetShapeDefinitions.xml` saem com a
  cor alterada: de 156082, `lighten` 73A0B4 (cilindro), `lightenLess`
  437F9B e `darkenLess` 114D69 (cubo): 40 % e 20 % de mistura com o
  branco e ×0,8 por canal sRGB, a uma unidade por canal.
- **Transparência**: `a:alpha 50%` vira um ExtGState `/ca .50196`
  (128/255: a opacidade vai em 8 bits); no contorno, `/CA`. O conversor
  grava em centésimos (`/ca 0.5`).
- **Gradiente linear de 2 paradas**: função amostrada (512 amostras) num
  eixo de comprimento duplo, espelhada; na metade usada, a cor segue a
  curva em sino de "Gradientes e contornos" (de 4472C4 ao branco:
  89,125,199 a 1/8; 120,145,206 a 1/4; 191,200,228 a 1/2). **3 paradas**: funções exponenciais `N 1` costuradas em
  DeviceRGB (linear em sRGB), paradas fora de ordem no XML ordenadas.
  Com `scaled="1"`, o ângulo vale no quadrado unitário esticado à caixa:
  45° numa caixa 140 × 100 dá o eixo a 54,46° (`atan(140/100)`).
- **Traços** (linha de 3 pt): `[12 9]` para `dash` (4,3 × largura),
  `[12 9 3 9]` `dashDot`, `[24 9]` `lgDash`; `dot` com `cap="sq"` sai
  `2 J [0 12]` e com `cap="rnd"` `1 J [0 12]`: com ponta quadrada ou
  redonda, cada traço perde uma largura e cada vão ganha uma.
- **Pontas de seta**: comprimento e largura são 2, 3 ou 5 vezes
  `e = max(largura, 2 pt)` para `sm`, `med`, `lg` (linha de 0,75 e 1,5 pt
  com `med`: 6 pt; 4,5 pt: 13,5; 9 pt: 27). A linha com ponta sai como
  polígonos preenchidos: o corpo vai até `e/2` além da base do
  triângulo; até o entalhe da `stealth` (a 0,5, 2/3 e 0,6 do comprimento
  a partir da ponta para `sm`, `med`, `lg`: só medido com largura igual ao
  comprimento); até o vértice interno da `arrow` aberta, cujas asas são
  traços da largura da linha com pontas redondas e o vértice externo no
  fim da linha. Losango e oval ficam centrados no fim, sem encurtar a
  linha. Linhas sem ponta são traçadas (`S`).
- **Grupos**: um grupo de 240 × 60 pt esticado para 300 × 120 e girado 15°
  desenha a elipse filha como elipse 75 × 120 girada, sem cisalhamento.
- **Imagens**: o contorno fica todo por fora (a moldura cresce meia
  largura de cada lado: uma linha de 4 pt numa imagem girada tem os
  cantos a 2√2 pt dos da imagem). Recorte (`srcRect`) e espelhamento
  (`flipV`) vão na matriz da imagem.
- **Mestre e layout**: as formas do mestre e do layout saem sob as do
  slide; com "ocultar gráficos de fundo" (`showMasterSp="0"` no slide),
  nenhuma delas.

Conversor (`pptx-pdf`): Jaccard 0,9991 e SSIM 0,9994 neste caso.

## Herança de texto e placeholders

Caso `pptx/probe-text-inheritance`: cada nível da cadeia muda um tamanho,
uma cor, o negrito ou o itálico, e o `pdf-probe ops` dá a fonte (o
`BaseFont`), o corpo e a cor de cada trecho do PDF do PowerPoint. O
`otherStyle` do mestre, os `lstStyle` dos placeholders e o `fontRef` de
uma forma não têm acesso pelo modelo de objetos: o `generate.ps1` os
grava no XML (`Edit-PackageParts`) e exporta o arquivo reaberto.

- **Ordem**, do mais próximo: `a:rPr`, `a:pPr`; o `lstStyle` da forma; o
  do placeholder do layout; o do placeholder do mestre; o `titleStyle`
  (`title`, `ctrTitle`) ou o `bodyStyle` (qualquer outro placeholder) do
  mestre. Os níveis 2 do corpo saem com 23 pt (placeholder do mestre)
  sobre os 22 do `bodyStyle`; o nível 3, laranja pelo `lstStyle` do
  layout; o itálico do `lstStyle` do slide só no nível 1.
- **Onde a cadeia para**: o `defaultTextStyle` da apresentação, com
  nível 1 em itálico, não aparece sob títulos e corpos (saem retos). Ele é
  a base da data, do rodapé, do número do slide e das formas que não são
  placeholders: o rodapé sai em itálico com os 12 pt e o cinza (`tx1`
  `tint 82%`, 767676) do placeholder do mestre. O `otherStyle` do mestre
  (11 pt, negrito, roxo) não aparece em nenhuma forma do slide; ele vale
  no texto das tabelas ("Tabelas").
- **Formas que não são placeholders**: caixa de texto com 13 pt, vermelho
  e itálico do nível 1 do `defaultTextStyle` e 15 pt no nível 2. Num
  retângulo com `p:style`, o `fontRef` fica acima dele: texto branco
  (`lt1`), ainda em itálico e 13 pt; com `idx="major"`, Cambria.
- **Tema**: `+mj-lt` é a fonte de títulos (Cambria), `+mn-lt` a de corpo
  (Calibri).
- **Placeholders**: o do slide sem `a:xfrm` fica onde o do layout está (o
  corpo movido para x = 480 pt e preenchido de FFF2CC sai assim, com o
  preenchimento); o rodapé, sem `xfrm` no layout, onde está o do mestre.
  Em "Duas Partes de Conteúdo", o segundo corpo (`idx="2"`) vai para a
  coluna direita do layout: a associação é pelo `idx`.

## Texto em caixa

Caso `pptx/probe-text-box` (Calibri 18 pt, caixas de texto com contorno
fino) e o slide 10 de `pptx/corpus-features`. Posições pelo `pdf-probe
ops`; sublinhados, tachados e `spc` pelo `mutool trace`.

- **Proporção da linha**: a Calibri põe a primeira baseline a 16,81 pt
  do topo útil (1,2 × 18 × 0,78): a proporção vem do `usWin` do OS/2
  (1950/550), não do hhea (1536/512, 0,75). Uma fonte com
  `USE_TYPO_METRICS` usa as métricas typo (ver "Fontes embutidas").
- **Margens internas** padrão 7,2 pt dos lados e 3,6 pt em cima e embaixo;
  `lIns` etc. trocam cada uma.
- **Ancoragem**: `ctr` centra o bloco de linhas na área útil e transborda
  para os dois lados; `b` assenta a última linha (descent natural) na base.
- **`wrap="none"`**: uma linha só; centralizada, ela se espalha em volta
  do centro da caixa.
- **Giro e espelho**: o texto gira com a forma (o PowerPoint exporta o
  texto a 30° como contornos, não como texto); `flipV` gira o texto 180°;
  `flipH` não muda o texto.
- **Entrelinha reduzida** (`lnSpc` de 90 a 50 %, Calibri e Arial a 20 pt):
  a primeira baseline fica em `max(altura − descent natural, 0,75 × altura)`
  (Calibri: 16,33; 14,41; 12,61; 10,81; 9,01 pt; Arial: 17,05; 14,65; e
  depois os mesmos da Calibri). Numa linha de altura natural (com um
  subscrito que aumenta o descent), a baseline segue o ascent.
- **Espaço antes e depois**: em pontos, somam ao passo; em `spcPct`, a
  fração da linha natural do primeiro trecho (50 % a 18 pt: 10,8 pt). O
  espaço antes do primeiro parágrafo não entra, nem o depois do último
  (`probe-smartart`: texto centrado com `spcAft` 35 % a 56 pt fica onde
  ficaria sem ele; contando-o, subia 12 pt). Com `spcFirstLastPara="1"`
  (o que o Google Slides grava) os dois contam, também no alto de cada
  coluna.
- **Parágrafo vazio**: a altura do seu `endParaRPr` (36 pt: 43,2 pt).
  `a:br` abre linha no mesmo parágrafo.
- **Tabulação**: ver "Tabulações, colunas e texto vertical".
- **Marcadores**: o marcador fica em `marL + indent` e o texto da primeira
  linha em `marL`, ou logo depois do marcador quando ele é mais largo
  (`W` a 200 %: o texto começa no fim do `W`; `•` em `marL` com `indent=0`:
  o texto vem depois do `•`). Com `marL + indent < 0`, tudo anda para a
  direita até o marcador ficar em 0 (`marL` 9, `indent` −27: marcador em
  0, texto em 27). `buSzPct` 150 e 200 % não mudam a altura da linha;
  `buClr` pinta só o marcador; `buFontTx` usa a fonte do texto; `buFont`
  nomeado desenha sem negrito nem itálico.
- **Numeração**: continua enquanto o tipo e o início se repetem no mesmo
  nível (`3.`, `4.`), recomeça quando mudam (`a)`, `I.`, `(1)`), e um
  subnível no meio não a interrompe (`1.`, `a.`, `b.`, `2.`).
- **`normAutofit`**: o corpo vira `fontScale` × tamanho arredondado ao
  ponto (90 % de 18: 16; 62,5 %: 11; 40 %: 7; 70 %: 13) e o
  `lnSpcReduction` sai da entrelinha (100 % − 20 % = 80 %). O PowerPoint
  usa os valores gravados.
- **`spAutoFit`**: a caixa já vem com a altura ajustada no `xfrm`.
- **Sobrescrito e subscrito** (`baseline` 30 % e −25 %): o trecho sai com
  2/3 do corpo (12 pt), deslocado `baseline` × 18 pt; a linha não cresce.
- **Versal e versalete**: `cap="all"` desenha maiúsculas; `cap="small"`
  desenha as minúsculas como maiúsculas a 0,8 do corpo (14,4 pt).
- **`spc="300"`**: 3 pt a mais depois de cada caractere.
- **Sublinhado**: retângulo de 1,2 pt de altura com o topo ~1,94 pt
  abaixo da baseline (a Calibri dá 1,18 pt e 2,04 pt no `post`); duplo:
  duas linhas de meia espessura, a de baixo na mesma base do simples e a
  outra 1,5 espessura acima. **Tachado**: 1,2 pt com o topo 4,66 pt acima
  da baseline (OS/2: 4,5); duplo: o simples deslocado uma espessura para
  baixo e outra para cima. O conversor usa as métricas da fonte (erro de
  até ~0,15 pt).
- **Corpo no PDF**: o Office grava o corpo em 1/600" (20 pt sai 20,04).

Conversor (`pptx-pdf`): Jaccard 0,917 neste caso; 0,95 em
`probe-text-inheritance`; 0,86 em `probe-kerning` e `probe-line-spacing`.

## Tabulações, colunas e texto vertical

Caso `pptx/probe-text-layout` (Arial 18 pt, seis slides). As posições dos
glifos do conversor ficam a até 0,35 pt das do PowerPoint, salvo onde
indicado.

- **Tabulações**: a próxima parada própria; o recuo esquerdo conta como
  parada enquanto o texto está antes dele; depois da última parada própria,
  os múltiplos de `defTabSz` (72 pt sem ele). Tudo a partir da margem
  interna esquerda, não do recuo. Paradas centradas, à direita e decimais
  sem espaço para o texto o põem logo depois do anterior. A decimal alinha
  pela vírgula (o Office em pt-BR); um texto sem vírgula alinha à direita.
  Quando a parada passa da largura, a tabulação vai para a linha de baixo e
  vale lá. As linhas centradas e à direita andam inteiras.
- **Texto vertical**: `vert` e `eaVert` giram o texto 90° no sentido
  horário, `vert270` no anti-horário; as margens internas continuam nos
  lados físicos da caixa. `mongolianVert` gira como o `vert`, com as linhas
  da esquerda para a direita (0,53 pt de diferença nossa). `wordArtVert` e
  `wordArtVertRtl` empilham as letras em pé, com passo de 1,307 em (medido
  num corpo só).
- **`bodyPr rot`** soma ao giro da forma. **`upright`** deixa o texto na
  horizontal; entre 45° e 135° a caixa troca largura e altura.
- **Colunas** (`numCol`): largura (w − (n − 1) × `spcCol`) / n; a linha que
  não cabe vai para a seguinte e a última transborda. O espaço antes de um
  parágrafo não conta no alto da coluna. A ancoragem usa a coluna mais alta.
- **`anchorCtr`**: o bloco tem a largura da linha mais comprida, com os
  recuos dela, e é centrado; as linhas mantêm o alinhamento dentro dele.
- **Alinhamento `dist`**: toda linha se espalha entre todos os caracteres (o
  PowerPoint dá uns 4 pt a mais aos espaços; o conversor, não). `justLow`
  sai como `just`.
- **Hiperlinks**: a cor `hlink` do tema e sublinhado simples, também sobre a
  cor do próprio trecho (a extensão `hlinkClr val="tx"` mantém a do trecho).
  O conversor desenha a aparência, sem a anotação de link no PDF.
- **Realce**: a altura é o ascent mais o descent do texto mais alto da linha,
  sem a entrelinha; cobre os espaços do fim do trecho.
- **Sublinhados** (t = espessura do simples): os grossos têm 1,5 t e começam
  t acima. Traços e vãos: pontilhado 1/1, tracejado 3/2, longo 7/4,
  traço-ponto 3 2 1 2, traço-ponto-ponto 3 2 1 2 1 2. O ondulado é um
  zigue-zague de meia onda 1,91 t; o grosso 1,45 t; o duplo 0,91 t. O
  `uFill` dá a cor.
- **Gradiente no texto**: uma caixa por linha, com a largura do trecho e a
  altura da linha. Transparência, contorno (`a:ln`) e `noFill` valem como
  numa forma.
- **Efeitos do trecho** (`a:rPr`): os da forma, com todas as distâncias
  vezes (corpo / 74,6)^0,695, ajuste sobre medidas de 14 a 96 pt; o ponto
  fixo da escala usa a caixa da tinta. O reflexo com `dist` fica mais perto
  do texto que no PowerPoint.

## Fundos

Caso `pptx/probe-backgrounds` (11 slides sem texto; o mestre tem fundo
cinza e uma faixa). O PowerPoint desenha o fundo como um retângulo da
página inteira, antes das formas do mestre.

- **Herança**: o slide sem `p:bg` usa o do layout, e este o do mestre (o
  layout "Somente título" com fundo próprio passa o verde aos slides
  dele). "Ocultar gráficos de fundo" (`showMasterSp="0"`) esconde as
  formas do mestre, não o fundo.
- **Cor e transparência**: `alpha 50%` vira `/ca .50196` sobre o branco
  da página.
- **`p:bgRef idx="1003"`**: o terceiro `bgFillStyleLst` do tema com
  `phClr` = a cor da referência. O Office grava esse gradiente
  (`lin 90°`, `scaled="0"`) num eixo de altura dupla, espelhado; a metade
  visível é o gradiente de cima para baixo, como numa forma.
- **Imagem esticada** (`a:stretch`): a imagem na página inteira.
- **Ladrilho** (`a:tile`): padrão de ladrilho da imagem. O ladrilho mede
  pixels × 72 / dpi do arquivo × `sx`/`sy` (PNG de 64 × 48 px: a 96 dpi,
  48 × 36 pt; a 192 dpi e 150 %, 36 × 27 pt). O primeiro ladrilho fica em
  `algn` na moldura (`ctr`: centrado), deslocado por `tx`/`ty`; `flip` não
  sai no PDF. Numa forma, os ladrilhos partem do canto da forma.

Conversor (`pptx-pdf`): Jaccard 0,9973 e SSIM 0,9965 neste caso. Os
slides de cor, gradiente, imagem e padrão batem 1,0000. O slide 11 dá
0,97, nas emendas dos ladrilhos.

## Gradientes e contornos

Caso `pptx/probe-gradients` (caixas de 140 × 90 pt): preenchimentos de
caminho, opacidade nas paradas, contornos com gradiente e compostos. Lido
com `mutool show` e `mutool trace`.

- **Curva das duas paradas**: a do sino do GDI+: a integral de uma
  gaussiana centrada no meio com σ = 0,25, normalizada para ir de 0 a 1,
  misturando as cores em luz de gama 2,2 (erro médio de 0,28 em 255 nas 256
  amostras). Com três ou mais paradas, ou com alguma transparência, as
  rampas são lineares em sRGB.
- **`path="circle"`**: sombreado radial do centro até os cantos (raio =
  meia diagonal). Ignora o `fillToRect`: o centro é sempre o do
  `a:tileRect`, que o PowerPoint grava com o dobro da forma para "do
  canto".
- **`path="rect"`** (e `shape` fora da elipse): imagem a 96 dpi; a cor segue
  a maior das distâncias, em x e em y, do foco ao lado, como fração. O foco
  é o ponto do meio do `fillToRect`, também quando ele tem área. `shape`
  numa elipse é radial, esticado à caixa.
- **Opacidade**: a cor sai opaca sob uma máscara de luminosidade com o mesmo
  sombreado em cinza (a opacidade de cada parada).
- **`rotWithShape="0"`**: o gradiente ocupa a caixa reta que contém a forma
  girada e não gira.
- **Contorno**: o gradiente ocupa a caixa da forma crescida de meia
  espessura para cada lado.
- **Contorno composto** (frações da espessura, da esquerda do traçado, o
  lado de fora nas predefinidas): `dbl` 1/3, vão 1/3, 1/3; `thickThin` 0,6,
  vão 0,2, 0,2; `thinThick` o inverso; `tri` 1/6, vão 1/6, 1/3, vão 1/6,
  1/6.
- **Padrão com cor transparente**: a opacidade entra célula a célula.

Conversor: Jaccard 0,9947 e SSIM 0,9963.

## Padrões

Caso `pptx/probe-patterns`: os 54 `a:pattFill @prst` em preto sobre
branco, em posições fora da grade, e no slide 2 o mesmo padrão numa forma
girada, numa espelhada, numa alta e em duas cores.

- **Grade**: cada padrão é um bitmap 8 × 8, com 0,75 pt por célula (1 px
  a 96 dpi), gravado como imagem 16 × 16 (2 × 2 px por célula) num padrão
  de ladrilho de 16 unidades com escala 0,375. O padrão não gira nem
  espelha com a forma. A origem é o ponto da grade de 6 pt da página, a
  partir do canto superior esquerdo, logo antes do canto superior
  esquerdo da forma já transformada. Exemplos: forma em (13,5; 17,25) →
  (12, 528); girada 30° com o canto em (116,08; 10,72) → (114, 534);
  espelhada na horizontal → a partir da borda direita. A fase é a do
  ladrilho a partir do canto da página; o conversor usa a mesma origem
  porque os renderizadores arredondam conforme ela.
- **Bitmaps**: os 54 estão em `drawingml::pattern`, lidos do PDF. Três
  diagonais finas (`dnDiag`, `upDiag`, `diagCross`) saem suavizadas:
  234/255 de tinta na célula do traço e 64/255 nas vizinhas da mesma
  linha.
- **Cor**: cada célula mistura fundo e frente em sRGB pela tinta
  (`dnDiag` em C02040 sobre FFF0C0: 197,49,74 e 239,188,160).

Conversor (`pptx-pdf`): Jaccard 0,9838 neste caso. A página 1 bate
1,0000; na 2 sobram as bordas da forma girada.

## Tabelas

Caso `pptx/probe-tables` (5 slides; fontes do tema Calibri; o
`defaultTextStyle` nível 1 com 16 pt e o `otherStyle` do mestre com 11 pt,
gravados no XML). Medido com `mutool trace` e `pdf-probe ops`.

- **Texto da célula**: 11 pt, o `otherStyle` do mestre, não o
  `defaultTextStyle` das formas. A cadeia é o `a:lstStyle` da célula, o
  `a:tcTxStyle` das partes do estilo (negrito, itálico, `fontRef`, cor) e
  o `otherStyle`. As margens do `a:tcPr` (7,2 pt à esquerda e à direita,
  3,6 pt em cima e embaixo) e a ancoragem (`anchor`) fazem o papel dos
  insets e da ancoragem do `a:bodyPr`; o resto é como numa forma
  (entrelinha, quebra, alinhamento).
- **Grade**: a tabela fica no canto do `p:xfrm`, com as larguras do
  `a:tblGrid`. A altura da linha é o `h` ou a do texto mais alto mais as
  margens: linhas de 1 pt no XML saem com 20,4 pt (13,2 + 7,2) e 33,6 pt
  com dois parágrafos.
- **Preenchimentos**: o fundo (`a:tblPr` com preenchimento próprio, senão o
  `a:tblBg` do estilo) é um retângulo da tabela inteira. O `fillRef idx=2`
  do "Estilo com Tema 1" sai como o gradiente do tema, com o eixo de altura
  dupla de "Fundos". Depois vem cada célula, linha por linha, como um
  retângulo; uma célula mesclada é um retângulo só.
- **Estilo**: as partes valem na ordem do `a:tblStyle`: `wholeTbl`,
  `band1H`, `band2H`, `band1V`, `band2V`, `lastCol`, `firstCol`, `lastRow`,
  `seCell`, `swCell`, `firstRow`, `neCell`, `nwCell`. Cada parte cobre uma
  região (a tabela, uma linha, uma coluna, uma célula). `left`, `right`,
  `top` e `bottom` valem no contorno da região, `insideH` e `insideV`
  dentro dela, e uma parte posterior ganha a aresta e o preenchimento. Por
  exemplo, o `top` de 3 pt da última linha ganha do `insideH` de 1 pt, e o
  `nwCell` sem contorno tira o `right` do `firstCol` da célula do canto.
  As faixas de linha contam a partir da linha sob o cabeçalho, e as de
  coluna a partir da coluna depois da primeira. `lnRef` usa as linhas do
  tema (1 e 1,5 pt nesta, junção em esquadria).
- **Bordas da célula**: numa aresta interna só valem o `lnB` da célula de
  cima e o `lnR` da da esquerda. O `lnT` vermelho de 3 pt e o `lnL`
  tracejado de C2.3 perdem para o estilo. No contorno vale o lado da
  própria célula.
- **Traços**: linhas inteiras ao longo da grade, na ordem: verticais
  internas, horizontais internas, borda esquerda, direita, de cima e de
  baixo. Arestas seguidas com o mesmo contorno formam uma linha só, que
  passa da ponta pela metade da largura da linha mais larga que a cruza
  ali (0,5 pt com bordas de 1 pt, 1,5 pt junto do cabeçalho de 3 pt, nada
  onde a borda é `noFill`). Onde dois contornos se encontram, o mais largo
  avança essa metade e o outro para ali. Exemplo: a borda verde de 2,25 pt
  entre linhas brancas de 1 pt vai de 320,5 a 259,5. Dentro de células
  mescladas não há linha. Pontas retas; junção redonda nas linhas próprias.
- **Diagonais** (`lnTlToBr`, `lnBlToTr`): de canto a canto da célula,
  depois da grade, antes do texto.
- **Sem `a:tableStyleId`**: grade preta de 1 pt, sem preenchimentos e sem
  cabeçalho em negrito, mesmo com `firstRow="1"`. É o "Nenhum Estilo,
  Grade de Tabela" (`{5940675A-B579-460E-94D1-54222C63F5DA}`).
- **Objeto COM**: `Cell.Borders.Item(n)` grava toda borda como `lnT` (e
  espelha um `lnB` na célula de cima): por isso o caso grava as bordas no
  XML.

Conversor (`pptx-pdf`): Jaccard 0,9916 e SSIM 0,9931 neste caso. Os
preenchimentos, as linhas e as diagonais batem a 0,01 pt; o que sobra é o
texto, com os mesmos desvios do texto em forma (tamanho 11 contra 11,04,
linha de base a 0,05 pt). A tabela do `corpus-features` (slide 7) dá
0,9997.

## Sombra e brilho

Sombra externa e brilho: casos `pptx/probe-effects` e `xlsx/probe-effects`, e um arquivo de rascunho
com 34 raios de 0,5 a 100 pt de cada efeito. O PowerPoint e o Excel exportam
igual.

- **Ordem**: a sombra, o brilho e a forma por cima. A sombra é a da forma já
  com o brilho. Um grupo com efeito faz uma sombra só, a dos membros juntos.
- **Sombra sem desfoque** (`blurRad="0"`): em vetor, a forma na cor da
  sombra. As outras são imagens de uma cor com máscara (`/SMask`).
- **Desfoque**: gaussiana de σ = `blurRad`/3. A 4 pt e 100 ppi a borda vai
  de 1, 7, 22, 52, 100 a 155, 203, 233, 248, 254.
- **Brilho**: a forma cresce `rad`/2, em pixels inteiros (a fração cai), e
  desfoca por `rad`/2.
- **Resolução**: 200 ppi / k, com k = teto(desfoque em pixels de 200 ppi / 8):
  até 2,88 pt sai a 200, 4 pt a 100, 10 pt a 50, 30 pt a 18,2. No brilho
  conta `rad`/2. Exata nos raios medidos até 60 pt; acima, o k lido da imagem
  fica até 1 abaixo. No Excel conta o tamanho impresso: 10 pt numa planilha
  a 60 % são 6 pt, 66,7 ppi.
- A silhueta sai 0,4 pixel (0,3 a 0,5, em qualquer resolução) mais curta à
  direita e embaixo, sem afinar os traços. Não sabemos de onde vem.
- **Opacidade**: a da cor vezes a da forma (preenchimento a 50 % com sombra a
  40 %: 20 %). Contam só o preenchimento, o contorno, as pontas de seta e a
  transparência do PNG; a imagem recortada pela transparência faz a sombra
  do que se vê.
- **Texto**: faz sombra própria, também sob uma forma preenchida (por baixo
  dela). Não faz brilho.
- **Posição**: `sx`/`sy` e `kx`/`ky` valem em torno do ponto `algn` e não
  mudam o desfoque; `kx` positivo inclina o topo para a esquerda pela altura
  inteira, antes do `sy`. Com `rotWithShape="1"`, a direção gira e espelha
  com a forma; com 0, não.
- **Tema**: `effectRef` escolhe o `a:effectStyle`, com a cor da referência no
  `phClr`. Um `a:effectLst` vazio na forma tira o do tema.
- **Desvio**: as áreas das máscaras diferem até 2 % nas formas cheias e
  até 5 % em traços finos e texto. No tracejado, o PowerPoint distribui os
  traços da sombra de outro jeito.

Sombra interna, borda suave e reflexo: `pptx/probe-effects-more` e a
planilha "Outros" do `xlsx/probe-effects`.

- **Sombra interna**: vai sobre o preenchimento (ou a imagem) e sob o
  contorno, em 200 ppi: cor × opacidade do preenchimento × (1 − a silhueta
  do preenchimento deslocada e desfocada, σ = `blurRad`/3). A silhueta anda
  no sentido oposto a `dir`: 45° escurece a direita e o pé. A direção gira e
  espelha com a forma. Não sai em linha, em caixa de texto sem preenchimento
  nem no `grpSpPr`.
- **Borda suave**: multiplica preenchimento, contorno e sombra interna por
  uma máscara: a silhueta encolhida em `rad` (em pixels inteiros da
  resolução com k de `rad`), desfocada com σ = `rad`/3. O texto fica
  nítido. Um raio que come a forma toda a apaga. No grupo, vale para os
  membros juntos.
- **Com os outros**: a sombra é a da forma já suavizada (mais o brilho); o
  brilho não muda com a borda suave.
- **Reflexo**: sai por baixo de tudo e mostra tudo (sombra, brilho, forma e
  texto), pela mesma conta de posição da sombra. A caixa do ponto `algn`
  inclui o contorno, não o brilho nem a sombra. O texto entra no reflexo
  mesmo numa forma sem preenchimento, que usa a caixa da forma.
- **Esmaecimento do reflexo**: linear de `stA` em `stPos` a `endA` em
  `endPos`, em frações da altura h do que o reflexo mostra, a partir do pé;
  a distância entra pela metade: a posição é (y + `dist`/2) / (h + `dist`/2).
  Com h = 60 pt e `stA` 100 %, a primeira linha tem 245, 237, 234, 217 e 189
  de 255 a 4, 8, 10, 20 e 40 pt; a conta dá 247, 239, 235, 219 e 191.
- **Grupo**: com borda suave e reflexo, só a borda suave sai.
- **Recorte no Excel**: as células impressas são as que os desenhos ocupam,
  sem os efeitos, mas os efeitos passam delas (o recorte vai até o fim da
  linha onde o efeito acaba, contando o reflexo inteiro).
- **Diferenças nossas**: a forma suavizada e o reflexo continuam em vetor,
  sob uma máscara (o Office os exporta como imagens de 200 ppi); o desfoque
  do próprio reflexo (`blurRad`; 0,5 pt nos modelos prontos) não sai, nem
  o `fadeDir`.

## SmartArt

Caso `pptx/probe-smartart` (Calibri; lista em blocos, processo, ciclo,
organograma, lista vertical com um subitem em marcador, e uma lista movida
depois do layout com um nó laranja e outro em negrito) e o slide 9 de
`pptx/corpus-features`. O `defaultTextStyle` (níveis 1 e 2 vermelhos e
itálicos) e o `otherStyle` (verdes e sublinhados) foram mudados no XML.

- **Layout refeito**: o PowerPoint monta o diagrama de novo, a partir do
  `dataN.xml` e do `layoutN.xml`, quando abre o arquivo. Num experimento,
  trocar a cor de uma forma e o texto de outra no `drawingN.xml` não mudou
  nada na exportação, enquanto trocar `tx1` no `clrMap` do mestre mudou.
  O `drawingN.xml` (`dsp:drawing`) é o último layout que ele salvou:
  num arquivo salvo pelo PowerPoint, é o que a exportação desenha. O
  conversor desenha esse cache; sem ele, o diagrama fica em branco.
- **Caminho do cache**: o `dgm:relIds @r:dm` do quadro aponta o
  `dataN.xml`, e o `dsp:dataModelExt @relId` dele é uma relação do slide
  para o `drawingN.xml`.
- **Posição**: o `a:xfrm` de cada `dsp:sp` conta a partir do canto do
  quadro, sem escala (o quadro movido depois do layout leva as formas
  junto).
- **Texto**: fica no `dsp:txXfrm`, sem girar com a forma (as setas giradas
  do ciclo). As margens do `bodyPr` valem dentro dele. O texto herda só o
  próprio `lstStyle` e o `fontRef`: nem o `defaultTextStyle` nem o
  `otherStyle` chegam ao nó (o subitem sem cor no `fontRef` sai preto, sem
  itálico e sem sublinhado), e a cor que falta é `tx1` (segue o `clrMap`).

Conversor (`pptx-pdf`): Jaccard 0,9945 e SSIM 0,9973 neste caso; o slide
do `corpus-features` dá 1,0000. O que sobra é texto: 0,15 pt nos centrados
e 0,7 pt no subitem com `lnSpc` 90 %, ancorado em cima.

## Gráficos

Caso `pptx/probe-charts`: nove gráficos criados pelo `AddChart2` com os
dados que o PowerPoint dá a um gráfico novo (três séries, quatro
categorias), 600 × 360 pt, um de 360 × 220 pt, e o slide 8 de
`pptx/corpus-features`. Geometria pelo `mutool trace`, texto pelo
`pdf-probe ops`. O texto dos eixos e da legenda tem 11,97 pt (`sz="1197"`)
e o título, 18,62 pt. As distâncias são as mesmas nos dois tamanhos: são
fixas, não proporcionais ao quadro.

- **Margem**: 11 pt em volta do gráfico (de cima, da direita, de baixo e
  dos rótulos que passam da borda da plotagem).
- **Título**: faixa de 31,73 pt sob a margem, com a linha de base 14,28 pt
  abaixo dela, centrado no quadro. Sem `c:title`, um gráfico de uma série
  só (pizza, rosca, dispersão) mostra o nome dela como título, se
  `autoTitleDeleted` não for 1. É kerned como o texto de forma (a partir de
  12 pt).
- **Legenda embaixo**: faixa de 26,46 pt acima da margem, a linha de base
  1,71 pt abaixo da borda da margem. Chave quadrada de 6,57 pt centrada
  3,48 pt acima da linha de base, texto 2,95 pt depois dela; chave de
  linha de 19,2 pt com o marcador no meio e o texto 2,06 pt depois. Entre
  entradas, 10,55 pt com os nomes das séries (11,3 depois de uma chave de
  linha); com chave quadrada o vão depende dos textos (ver "Legenda
  horizontal" em "Gráficos no Excel"). O conjunto fica
  ~2,2 pt à direita do centro do quadro (nos quatro gráficos medidos). A
  dispersão sem linha usa a chave quadrada, só com o marcador.
- **Legenda à direita**: entradas a 20,47 pt, centradas na altura que
  sobra sob o título; o texto termina 1,06 pt além da margem (0,97 no
  Excel, a qualquer tamanho) e a plotagem para 16,54 pt antes da chave.
- **Ordem da legenda**: invertida nas barras horizontais e nas pilhas com
  legenda vertical (bate com a ordem da pilha).
- **Eixo vertical**: os rótulos começam 4,49 pt dentro da margem esquerda
  e terminam 11,06 pt antes da plotagem, alinhados à direita; o centro da
  linha (3,48 pt acima da linha de base) fica na marca. Com rótulos de
  valor, a plotagem desce 1,31 pt.
- **Eixo horizontal**: faixa de 17,71 pt; linha de base 19,08 pt abaixo da
  plotagem. Rótulos nas bordas (eixo de valores, datas em `midCat`)
  empurram a plotagem para que fiquem na margem (as datas da área, a
  dispersão e as barras).
- **Escala automática**: começa em zero, soma 5 % da faixa ao maior valor
  e usa o primeiro passo de 1, 2 ou 5 × 10ⁿ com até 10 intervalos (5 → 0 a
  6 de 1; 12,3 empilhado → 0 a 14 de 2; 32 → 0 a 35 de 5; 3,2 → 0 a 3,5 de
  0,5; 2,6 → 0 a 3 de 0,5).
- **Barras**: largura = categoria ÷ (n − (n − 1) × overlap + gapWidth),
  com `gapWidth` 219 e `overlap` −27 nas agrupadas; a primeira começa meio
  vão depois do início da categoria. Na pilha, uma barra por categoria.
- **Ordem de desenho**: grade, séries preenchidas (barras, áreas), linhas
  de eixo e marcas, séries de linha e marcadores, texto. A linha de grade
  onde passa uma linha de eixo visível não é desenhada.
- **Linhas e marcadores**: linha de 2,25 pt com pontas e junções
  redondas; marcador círculo de 5 pt preenchido e contornado (0,75 pt) na
  cor da série. Marcas de eixo "out" de 3,8 pt.
- **Pizza e rosca**: o círculo inscrito na área que sobra (largura da
  margem, altura sob o título e sobre a legenda), começando às 12 h no
  sentido horário; contorno branco de 1,5 pt em cada fatia e chave. O furo
  da rosca é `holeSize` % do raio.
- **Números**: os rótulos seguem o `numFmt` do eixo ou o formato dos dados
  (`General` com vírgula: 0,5); `m/d/yyyy` é a data curta do idioma
  (05/01/2002).

Conversor (`pptx-pdf`): Jaccard 0,9883 e SSIM 0,9944 neste caso; o
gráfico do `corpus-features` dá 0,9921. Os caminhos batem a 0,05 pt; o que
sobra são as legendas (até 0,5 pt, larguras de texto) e a página de
dispersão, quase vazia, onde qualquer meio ponto pesa.

### Detalhes dos gráficos

Caso `pptx/probe-chart-details`: 38 gráficos de 420 × 260 pt, um por
slide, com o que um gráfico mostra além das séries, mais rascunhos com
outros tamanhos, textos e números de categorias. L é o tamanho do texto, T
o do título, e a linha de texto tem 1,2207 L; o centro da linha fica
0,346 L acima da linha de base.

- **Rótulos de dados**: a caixa é o texto mais 3 pt dos lados e 1,5 pt em
  cima e embaixo, a 3 pt do que rotula: da ponta ou da base da barra
  (`outEnd`, `inEnd`, `inBase`), ou do marcador (2,5 pt do ponto, também sem
  marcador). Sem posição: fora da ponta nas agrupadas, no meio nas
  empilhadas, à direita nas linhas e na dispersão, no meio do anel e da
  área. O separador é "; "; categoria com porcentagem quebram a linha. O
  leiaute de um rótulo é um deslocamento em frações do gráfico.
- **Porcentagens**: arredondadas para somarem 100 (58,57, 22,86, 10 e
  8,57 % saem 58, 23, 10 e 9).
- **Pizza com rótulos**: fora da pizza, no melhor ajuste ou na rosca, o
  raio cai para 0,875 R − 1,37, seja qual for o texto. `inEnd`: a caixa
  para 3,3 pt antes da borda, na bissetriz da fatia; `outEnd`: a 0,05 R
  depois dela; `ctr`: a meio raio. O melhor ajuste é `inEnd` se a caixa
  cabe na fatia, senão `outEnd`.
- **Títulos de eixo**: faixa de 9 + 1,221 T, como a do título, centrados na
  plotagem; o vertical a −90°.
- **Linhas suavizadas**: cúbicas pelos pontos com controles a um sexto da
  corda entre os vizinhos, e a um terço do segmento nas pontas.
- **Leiaute manual**: `inner` é a plotagem em frações do gráfico; `outer`,
  a caixa com os rótulos, 6 pt para dentro à esquerda, em cima e embaixo.
  O título e a legenda movidos continuam ocupando a faixa deles. O modo
  `factor` desloca a partir do lugar automático.
- **Eixo secundário**: rótulos à direita, a 11,06 pt da plotagem, com
  escala própria; as barras dele saem por cima, com a própria largura.
- **Legenda com linhas**: havendo uma chave de linha, as quadradas ficam
  com 19,2 pt de largura; com uma linha de tendência, todas têm 25,2 pt, o
  texto a 2,8 pt e 15,47 pt entre entradas.
- **Escala logarítmica**: potências inteiras da base, a partir de 1 ou da
  potência abaixo do menor valor; as barras começam no mínimo.
- **Passo do eixo**: até 10 intervalos, cada um com pelo menos uma linha
  de texto de altura no eixo vertical; no horizontal, com o rótulo e mais
  ~2 L.
- **Linhas de tendência**: mínimos quadrados sobre 1, 2, 3 … (na dispersão,
  sobre o x), por cima dos eixos; a média móvel passa pelo centro das
  barras da série. **Barras de erro**: por cima das barras e sob as linhas
  de eixo, com remates de 4,5 pt.
- **Categorias que não cabem**: quebram nos espaços e hifens se cada
  palavra (a com hífen conta inteira) cabe na faixa da categoria e as
  linhas ficam em até ~0,35 da altura do gráfico; senão giram a −45° se
  0,7071 da faixa comporta uma linha, senão a −90°, e aí sai um rótulo a
  cada tantos quantos se tocariam. Uma linha a mais soma 1,2207 L à faixa do
  eixo; giradas, ela é 0,638 L + a altura do texto girado − 4,5. O rótulo
  girado mais longo empurra a plotagem para a direita e termina em "..."
  quando passa de ~0,4 da altura.
- **Cruzamento**: os rótulos ficam junto do eixo onde ele cruza o outro,
  sem reservar faixa no meio da plotagem; `low` e `high` os levam às
  bordas, e a escala invertida, ao lado oposto (linha de base 1,0117 L
  acima da plotagem).
- **Grade secundária**: a cada quinto do passo, sob a principal. **Linhas
  de máximo e mínimo** e **de projeção**: por cima das séries.
- **Radar**: centrado na largura do gráfico; anéis poligonais nas marcas,
  sem raios; os rótulos a 3,7 pt do vértice.
- **Bolhas**: a maior tem diâmetro de 7,16 + 0,2308 do menor lado da
  plotagem e a área das outras segue o tamanho; a escala ganha 25 % da
  faixa de cada lado.
- **Tabela de dados**: sai 6 pt da margem, cabeçalho de 18,41 pt e linhas
  de 17,98 pt (L 11,97), com a chave antes do nome.

Conversor: Jaccard 0,9707 e SSIM 0,9858. Não medidos: os nomes das linhas
de tendência polinomial, de potência e de média móvel, e o melhor ajuste
com linhas de chamada. A legenda à direita com muitas linhas de tendência
sai mais espaçada no Office, que corta as que não cabem.

## Gráficos no Excel

Caso `xlsx/probe-charts`: onze planilhas com os dados em A1:D5 e um
gráfico do `AddChart2` a 20 pt da esquerda e 100 pt do topo, quase todos
de 450 × 270 pt (um de 300 × 180, uma pizza de 300 × 180 e outra de
260 × 400). O texto padrão é 9 pt e o título, 14 pt; o script fixa as
fontes do tema em Calibri (o Excel desta máquina não acha a Aptos Narrow
e imprime o texto dos gráficos em Calibri).

- **Leiaute**: as regras do PowerPoint; as distâncias que dependem do
  tamanho do texto não são proporcionais a ele (abaixo, "Texto dos
  gráficos").
- **Pizza**: o círculo inscrito na área que sobra, como no PowerPoint
  (203,74 pt de diâmetro a 450 × 270, 110,48 a 300 × 180, 249,76 a
  260 × 400). A área termina na faixa da legenda, sem eixo embaixo.
- **Pizza de várias séries**: mostra só a primeira, e o título automático
  é o nome dela (conta como gráfico de uma série).
- **Rosca de várias séries**: um anel por série, a primeira por dentro; os
  anéis dividem por igual a faixa entre o furo (`holeSize` 75) e a borda.
  A legenda segue os pontos do primeiro anel.

Conversor (`xlsx-pdf`): Jaccard 0,9819 e SSIM 0,9943. As pizzas batem a
0,05 pt no diâmetro e a rosca de várias séries a 0,02 pt nos anéis; o
que sobra são as linhas finas (dispersão, linhas).

### Texto dos gráficos

Caso `xlsx/probe-chart-text`: o gráfico de colunas de 450 × 270 pt com o
texto dos eixos e da legenda a 7, 9, 12 e 16 pt (título a 14) e o título a
10, 14 e 20 pt (texto a 9), sem título, com a legenda à direita a 7, 9,
12 e 16 pt, pizzas e linhas com marcadores a 7, 9, 12 e 16 pt, e pizzas
com categorias de larguras diferentes e em quadros de 140 a 550 pt
(a legenda horizontal). Distâncias do quadro impresso (470,28 × 272,28 pt), em pontos, para o
tamanho L do texto e T do título:

| distância | 7 | 9 | 12 | 16 | reta |
|---|---|---|---|---|---|
| base da plotagem acima da borda | 39,95 | 46,07 | 55,27 | 67,52 | 18,50 + 3,064 L |
| linha de base da legenda acima da borda | 11,10 | 11,85 | 12,78 | 14,01 | 8,91 + 0,32 L |
| linha de base das categorias sob a plotagem | 11,23 | 14,28 | 19,06 | 25,46 | 1,59 L |
| topo da plotagem sob a borda (título 14) | 37,09 | 37,09 | 38,42 | 40,86 | ver abaixo |
| rótulos de valor: início | 6,52 | 6,52 | 6,52 | 6,52 | fixo |
| rótulos de valor: fim até a plotagem | 6,49 | 8,33 | 11,11 | 14,84 | 0,925 L |
| faixa da legenda embaixo (pizza) | 20,45 | 22,87 | 26,51 | 31,33 | 11,98 + 1,21 L |
| legenda à direita: entre entradas | 14,46 | 16,87 | 20,51 | 25,35 | 5,98 + 1,21 L |
| legenda à direita: da plotagem à chave | 15,18 | 15,72 | 16,55 | 17,64 | 13,26 + 0,274 L |
| legenda à direita: fim do texto à borda | 10,03 | 10,04 | 10,04 | 10,03 | fixo |
| chave de linha: entre entradas | 9,24 | 10,07 | 11,31 | 12,96 | 6,34 + 0,414 L |

| título | 10 | 14 | 20 | reta |
|---|---|---|---|---|
| linha de base sob a borda | 17,00 | 20,84 | 26,60 | 7,40 + 0,96 T |
| topo da plotagem sob a borda (texto 9) | 32,21 | 37,09 | 44,42 | 20,00 + 1,221 T |

- Sem título, a plotagem começa na margem (11,00): o rótulo de valor do
  topo, centrado na linha de grade, não a empurra a 9 pt. A 12 e 16 pt ela
  desce 1,33 e 3,77 pt: o que meia linha do rótulo (0,61 L) passa de
  5,99 pt. O PowerPoint a 11,97 pt dá os 1,31 pt medidos lá.
- A base da plotagem se divide entre a faixa da legenda (11,98 + 1,21 L,
  medida nas pizzas, que não têm eixo embaixo) e a dos rótulos de
  categoria (1,854 L − 4,48, o resto); as duas dão as do PowerPoint a
  11,97 pt (26,46 e 17,71).
- A chave de linha (19,2 pt) e o vão até o texto (2,06 pt) não mudam com
  o tamanho; uma legenda que começa por chave de linha fica 1,71 pt à
  direita do centro, a qualquer tamanho.

#### Legenda horizontal

Com chaves quadradas, as entradas (chave, vão e texto) se espalham com
vãos iguais por uma extensão, da primeira chave ao fim do último texto,
que depende de todos os textos: para n entradas de larguras wᵢ no tamanho
L, 1,1206 Σwᵢ + (1,4632 n − 1,2416) L. O vão entre "A", "Categoria
longa", "WW" e "i" (0,845 L) não é o de "Categoria 1", "A", "Categoria
longa" e "i" (0,961 L), nem o de quatro "Categoria N" (1,229 L). Nos
casos medidos a reta erra até 0,1 pt (7 a 16 pt, 3 e 4 entradas, e o
"1º Tri" do PowerPoint a 11,97 pt).

Num gráfico estreito, a extensão para em 0,5418 W + 0,399 Σeᵢ + 0,157 L
(W a largura do quadro, eᵢ as entradas inteiras; quadros de 146 a 575
pt, erro até 0,12 pt). Se o vão fica abaixo de 0,302 L, a legenda quebra
em linhas com esse vão: o máximo de colunas que cabe, reduzido ao mínimo
que mantém o mesmo número de linhas (quatro entradas em 2 × 2, não 3 + 1),
as colunas da largura da maior entrada delas. As linhas ficam a 5,98 +
1,21 L, como as da legenda à direita; a última desce 1,49 pt, e a faixa
cresce o passo menos esses 1,49 pt por linha.

| legenda | quadro | vão | |
|---|---|---|---|
| 4 × "Categoria N", 16 pt | 574,84 | 1,222 L | natural |
| 4 × "Categoria N", 16 pt | 470,28 | 1,004 L | limitado |
| 4 × "Categoria N", 16 pt | 365,84 | 0,303 L | 2 × 2 |
| 4 × "Categoria N", 12 pt | 313,56 | 0,422 L | limitado |
| 4 × "Série N", 9 pt | 167,20 | 0,565 L | limitado |
| 4 × "Série N", 9 pt | 146,36 | 0,302 L | 2 × 2 |
- As retas reproduzem as distâncias medidas no PowerPoint (título de
  18,62 pt, texto de 11,97 pt) a 0,05 pt: o motor de gráficos é o mesmo, e
  o conversor as usa nos dois.

Conversor (`xlsx-pdf`): a plotagem a 0,02 pt e o texto a 0,05 pt nas
colunas, as pizzas a 0,05 pt, as legendas à direita a 0,16 pt, as de
linha a 0,02 pt e as horizontais a 0,3 pt (0,6 quebradas a 16 pt);
Jaccard 0,9722 e SSIM 0,9825 nas 41 páginas (as linhas, finas, ficam em
~0,95, e a sobra do gráfico de 550 pt na página seguinte, quase vazia,
em 0,71).

## Formas no Excel

Caso `xlsx/probe-shapes`: cinco planilhas com formas do `AddShape` no
estilo padrão (retângulo, elipse, retângulo arredondado, seta, estrela),
caixas de texto do `AddTextbox`, linhas e um conector com pontas, um grupo,
formas giradas e espelhadas, e a ordem entre imagens e formas e o texto
que não cabe; fonte Normal e fontes do tema em Calibri.
O Excel grava o DrawingML inteiro (`bodyPr anchor="t"`, `algn="l"`,
`sz="1100"`, o `xdr:style` com `fontRef minor lt1`): a geometria, o
preenchimento e o contorno saem como no PowerPoint.

- **Texto**: as regras do texto em caixa do PowerPoint (margens internas
  de 7,2 e 3,6 pt, ancoragem, quebra), mas nos pixels de 600 dpi da
  impressora, como as células:
  - o tamanho arredonda a pixels de ppem (11 pt sai a 92 px, 11,04 pt;
    18 pt fica 150 px);
  - uma linha é a caixa da fonte (a de onde sai a divisão, usWin na
    Calibri: 2500/2048) no ppem, arredondada a pixels: 112 px, 13,44 pt
    entre linhas (o PowerPoint daria 1,2 × 11 = 13,2; o GDI, 88 + 25 =
    113); a linha de base fica a 1950/2500 dela;
  - os avanços são pixels inteiros (o `n` da Calibri, 48 px), do `hdmx`
    quando a fonte tem.

  Com isso as linhas das caixas (duas linhas, parágrafo quebrado,
  centrado no meio, 18 pt negrito, à direita embaixo) caem a 0,05 pt.
- **Recorte e página**: os gráficos e as formas são recortados no canto
  das margens (0,96 pt antes da grade), não na grade: o retângulo que
  termina na borda da coluna K mostra meio contorno na página da coluna
  K. E a âncora de uma forma alcança a célula onde termina mesmo com
  deslocamento 0 (a mesma forma faz a área impressa ir até K; a de uma
  imagem não, `probe-images`). Um caso só: pode ser o contorno que passa
  da borda.
- **Linhas**: a âncora de uma linha horizontal tem altura 0 e é
  desenhada.
- **Ordem**: imagens, gráficos e formas se empilham na ordem das âncoras
  no desenho (retângulo, imagem por cima, elipse por cima da imagem).
- **Texto que não cabe** (`vertOverflow="clip"`, o que o Excel grava nas
  caixas de texto): nada é recortado, as linhas que terminam abaixo da
  margem interna de baixo ficam de fora inteiras. Três linhas de 13,44 pt
  a partir de 3,6 pt: numa caixa de 30 pt e numa de 32 pt sai só a
  primeira (a segunda termina a 30,48 pt, dentro da caixa de 32 mas depois
  de 32 − 3,6); numa de 40 pt, duas. Uma palavra mais larga que a caixa
  quebra entre letras, como no PowerPoint.

Conversor (`xlsx-pdf`): Jaccard 0,9861 e SSIM 0,9906. O
`xlsx/probe-theme-colors`, que tem formas nas cores do tema, foi de 0,66
para 0,93.
