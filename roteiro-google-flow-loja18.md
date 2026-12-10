# Loja 18 — códigos do planograma + roteiro 3D (Google Flow)

Use este arquivo junto com:

- o vídeo atual `SPK_28_VIDEO_01_LR.mp4`
- a capa do planograma: https://planograma-loja-18.vercel.app/planograma/capa.html
- o briefing visual: https://planograma-loja-18.vercel.app/planograma/briefing.html

**Objetivo no Google Flow:** refazer o acabamento do 3D e gerar um **vídeo novo** que represente o planograma proposto (Excel 09-09-26, aba Mercadológico-LJ01). Cortes ignorado. SuperMarket Santa Cruz, 1º pavimento.

O overlay “imagens meramente ilustrativas” pode permanecer, mas o layout, as alturas e as quantidades **têm de bater com os códigos abaixo**.

---

## 1. Como ler os códigos

Todo equipamento tem um código de **duas letras + número**.

| Prefixo | Significado | Onde fica na loja |
| --- | --- | --- |
| **GO** | Gôndola de mercearia (ilha central, 1,85 m) | Centro do salão, GO-09 no topo até GO-01 na base |
| **GB** | Gôndola de perfumaria / cosméticos (parede, 1,50 m) | À direita das GO |
| **BR** | Gôndola de bebidas (ilha baixa, 1,50 m) | Inferior esquerdo |
| **BA** | Gôndola de **parede** de bebidas / leite (1,85 m) | Parede junto às BR |
| **BP** | Expositor de pães | Padaria, esquerda |
| **GP** | Gôndola de padaria | Padaria |
| **GS** | Expositor de salgados | Padaria |
| **MQ** | Mesa quente | Padaria |
| **IC** | Ilha de congelados | Duas colunas junto ao açougue |
| **MH** | Mesa de hortifruti | Inferior centro |
| **MM** | Mesa / ponto extra de mercearia | Entre GO e BR |
| **MS** | Mesa de salgados | Hortifruti |
| **EC** | Expositor de carvão | Junto ao açougue |
| **EX** | Expositor de ovos | Perto da entrada |
| **PDV** | Check-out / caixa | Coluna direita, **16** unidades |

**Não existem neste planograma:** BR-03, BR-04, BR-06, BR-07, BR-08, BR-09, GC-01 (o carvão é **EC-01**).

### Endereço de módulo

`TIPO-NN.LADO.MÓDULO` — exemplo: `BR-01.A.3` = gôndola bebidas 01, face A, 3º módulo.

Lados: **A** e **B** (ilhas de dois lados), **P** (parede), **C** (mesa / centro).

---

## 2. Parque a modelar (57 equipamentos)

Dimensões no formato **altura × largura do módulo × profundidade**, em metros.

### Mercearia — GO (9) · 1,85 × 1,30 × 0,40

| Código | Módulos | Função visual |
| --- | ---: | --- |
| GO-01 | 22 | Mercearia / empório |
| GO-02 | 22 | Pet / limpeza |
| GO-03 | 22 | Limpeza |
| GO-04 | 16 | Biscoito salgado |
| GO-05 | 16 | Biscoito doce / chocolate |
| GO-06 | 16 | Condimentos / açúcar |
| GO-07 | 16 | Café / cereais |
| GO-08 | 16 | Molhos / café cápsula |
| GO-09 | 16 | Farinhas / atomatados |

### Perfumaria — GB (4) · 1,50 × 1,00 × 0,35 · prateleira slim

| Código | Módulos (A+B) | Observação |
| --- | ---: | --- |
| GB-01 | 4+4 = 8 | Quarto módulo por face (teste de espaço) |
| GB-02 | 4+4 = 8 | Idem |
| GB-03 | 3+3 = 6 | |
| GB-04 | 3+3 = 6 | |

GB **não** pode parecer GO de 1,85 m.

### Bebidas ilha — BR (3) · 1,50 × 1,30 × 0,40 · prateleira slim

| Código | Módulos | Categoria |
| --- | ---: | --- |
| BR-01 | 8+8 = 16 | Sucos, energéticos, chás |
| BR-02 | 8+8 = 16 | Isotônicos, bebidas vegetais |
| BR-05 | 4+4 = 8 | Leite / bebidas UHT |

**Sem cestos de vinho.** Alcoólicos não ficam nestas ilhas.

### Bebidas parede — BA (4) · altura 1,85 m

| Código | Módulos | Prof. | Categoria |
| --- | ---: | ---: | --- |
| BA-01 | 17 (P) | 0,60 | Cerveja, água, refrigerante |
| BA-02 | 6 (P) | 0,40 | Destilados / aperitivos |
| BA-03 | 3 (P) | 0,40 | Alcoólicos (vinho/espumante na **parede**, prateleira lisa) |
| BA-04 | 5 (P) | 0,40 | Leite UHT (endereço de parede, não ilha) |

### Padaria

| Código | Módulos | Tipo |
| --- | ---: | --- |
| BP-01, BP-02, BP-03 | 12 cada | Expositor de pães |
| GP-01 | 5 | Gôndola padaria 1,85 × 1,30 × 0,40 |
| GP-02 | 9 | Gôndola padaria |
| GP-03 | 3 | Gôndola padaria |
| MQ-01 | 1 | Mesa quente 1,20 × 1,20 |
| GS-01 | 4 | Expositor salgados |

### Congelados — IC (8 ilhas, duas colunas no açougue)

| Coluna esquerda | Módulos | Coluna direita | Módulos |
| --- | ---: | --- | ---: |
| IC-08 | 4 | IC-07 | 8 |
| IC-06 | 12 | IC-03 | 8 |
| IC-05 | 12 | IC-02 | 8 |
| IC-04 | 12 | IC-01 | 8 |

Comprimento visual proporcional ao número de módulos. Não um bloco genérico de baús.

### Hortifruti — MH (12 mesas)

| Código | Peça | Medida |
| --- | --- | --- |
| MH-01 a MH-04 | Mesa pequena | 1,00 × 1,00 |
| MH-05, MH-06 | Mesa média (2 módulos cada) | **3,00 × 1,20** (não 5,00 × 2,00) |
| MH-07, MH-08 | Mesa pequena | 1,00 × 1,00 |
| MH-09 a MH-12 | Mesa | 2,00 × 1,00 |

MS-01, MS-02, MS-03 = mesas pequenas de salgados ao lado do hortifruti.  
EX-01 = 8 módulos de ovos, perto da entrada.  
MM-01 a MM-04 = 4 cubos de ponto extra entre GO e BR (já ok no vídeo atual).

### Açougue

- Balcão de atendimento no topo.
- **EC-01**: 1 módulo de parede, cesto de carvão quantidade 5, ~1,85 m. O mural de churrasco **não** substitui este expositor.

### Check-outs

**16 PDVs**, numerados 01 a 16, em coluna à direita da área de vendas.

---

## 3. O que o vídeo atual erra (críticas para o Flow)

Partir do `SPK_28` e **corrigir**, não inventar outro layout.

1. PDVs: o filme mostra ~8–11 caixas (placas 1, 4–7, 9–11) → passar para **16**.
2. COSMÉTICOS: ilhas altas tipo GO 1,85 m → **GB a 1,50 m**; GB-01 e GB-02 com **4 módulos por face**.
3. VINHOS: ilha alta com 4 níveis e cara de mercearia → **não** usar cesto de vinho; alcoólicos na **BA-03** de parede; BR só 1,50 m (BR-01, BR-02, BR-05).
4. Congelados: 4–5 baús em linha → **8 ilhas IC** nas duas colunas e nos comprimentos da tabela.
5. Hortifruti: 2 mesas grandes → **12 mesas MH**, MH-05/06 menores (3,00 × 1,20).
6. Carvão: só mural → incluir **EC-01** no açougue.
7. Padaria: garantir GP-01, GP-02, GP-03, BP-01…03, MQ-01, GS-01.

Manter: identidade SuperMarket, iluminação, madeira/preto da Aço Móveis, 4 pontos extras MM, tom realista de loja.

---

## 4. Prompt para colar no Google Flow

Copie o bloco abaixo no Flow, anexe o vídeo SPK_28 e um print da capa.

```text
Supermarket Santa Cruz, Loja 18, 1º pavimento. Refaça o vídeo 3D do walkthrough a partir do filme anexado (SPK_28), corrigindo o layout para o planograma oficial 09-09-26.

Câmera: travelling suave pela loja, ~2 minutos, começando na entrada / check-outs, depois hortifruti, mercearia central, perfumaria, bebidas, padaria, açougue e ilhas de congelados. Estilo fotorealista de mobiliário de supermercado (Aço Móveis), gôndolas vazias ou com pouco produto, iluminação de loja, overlay discreto “imagens meramente ilustrativas”.

Layout obrigatório:
- 16 check-outs (PDV 01 a 16) em coluna à direita.
- 9 gôndolas centrais GO-09 no fundo até GO-01 na frente; altura 1,85 m, profundidade 0,40 m, módulos 1,30 m.
- 4 gôndolas de perfumaria GB à direita das GO: altura 1,50 m, profundidade 0,35 m. GB-01 e GB-02 com 4 módulos em cada face; GB-03 e GB-04 com 3.
- Bebidas no inferior esquerdo: duas ilhas longas BR-01 e BR-02 (8 módulos por face) e uma ilha menor BR-05 (4 por face), todas com 1,50 m de altura e 0,40 m de profundidade. Sem BR-03, BR-04, BR-09.
- Parede de bebidas: BA-01 com 17 módulos profundidade 0,60; BA-02 destilados; BA-03 alcoólicos/vinho na PAREDE sem cesto de vinho; BA-04 leite UHT.
- Padaria à esquerda: BP-01 BP-02 BP-03, GP-01 GP-02 GP-03, mesa quente MQ-01, expositor GS-01.
- Açougue no topo com expositor de carvão EC-01 (um módulo com cesto, não só um mural).
- 8 ilhas de congelados IC em duas colunas: esquerda IC-08 curta, IC-06/05/04 longas; direita IC-07/03/02/01 médias.
- Hortifruti com 12 mesas (MH-01 a MH-12); as duas maiores (MH-05 e MH-06) médias 3,0 × 1,2 m, não mesas enormes. Três mesas de salgados MS e expositor de ovos EX-01 na entrada.
- Quatro cubos de ponto extra MM-01 a MM-04 entre mercearia e bebidas.

Negativo / não fazer:
- não modelar cestos de vinho
- não usar gôndola de 1,85 m na perfumaria nem nas ilhas BR
- não reduzir os PDVs para 7, 8 ou 11
- não fundir as 8 ilhas de congelados num único bloco de baús
- não omitir EC-01
- não desenhar BR-03, BR-04, BR-06 a BR-09, nem GC-01
```

---

## 5. Referências oficiais

| Peça | Link |
| --- | --- |
| Capa (planta com os códigos) | https://planograma-loja-18.vercel.app/planograma/capa.html |
| Análise módulo a módulo | https://planograma-loja-18.vercel.app/planograma/index.html |
| Briefing 3D (punch list + frames) | https://planograma-loja-18.vercel.app/planograma/briefing.html |

No Flow: anexe este Markdown + o MP4 + um print da capa. Peça **um take contínuo** do walkthrough já corrigido, não um clipe genérico de supermercado.
