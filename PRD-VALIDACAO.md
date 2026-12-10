# PRD de validação — Planograma Loja 18

Use este arquivo como contrato. **Não** validar contra vídeo 3D, Word comercial, Notion (`Versão Final`) nem a aba Cortes.

## Produto

App estático HTML/CSS/JS do planograma da Loja 18 (Supermarket Santa Cruz, 1º pavimento).

- Capa: `planograma/capa.html`
- Análise: `planograma/index.html` (`app.js` + `data.test.js`)
- Especificação: `planograma/briefing.html`
- Site: https://planograma-loja-18.vercel.app/planograma/capa.html
- Git: `adilsonposia-glitch/Planograma-Loja-18` (branch `main`)

## Fonte de verdade

Excel **09-09-26 (Adilson.Tati-comercial)**, aba **Mercadológico-LJ01**. Cortes ignorado.

Totais oficiais do LJ01 (não incluir PDVs nesses números):

| Indicador | Valor |
| --- | ---: |
| Equipamentos | 57 |
| Módulos | 421 |
| Prateleiras | 1.519 |

Check-outs **não vêm do Excel**. Regra vigente:

- **14 PDVs atendidos** (01–14)
- **+ 5 self-checkouts** (S01–S05)
- **Total 19**, coluna à direita da capa

## Parque que a validação deve conferir

- GO-01…09 · GB-01…04 (GB-01/02 = 4+4, altura 1,50 m) · BR-01, BR-02, BR-05 (1,50 m, sem cesto de vinho)
- Não existem BR-03, BR-04, BR-06…09, GC-01
- BA-01…04 (alcoólicos na parede BA-03) · IC-01…08 · MH-01…12 (MH-05/06 = 3,00×1,20)
- GP-01/02/03, BP-01…03, MQ-01, GS-01, EC-01, EX-01, MM-01…04, MS-01…03
- UI em português

## Padrão visual (obrigatório)

Skill `supermarket-visual` / Método GAN:

- Paleta `#0A9C13` `#DB3129` `#0F2444`
- Logo Supermarket no cabeçalho (`planograma/assets/logo_supermarket.png`)
- Logo Adilson Baptista **último bloco**, placa branca (`planograma/assets/logo_adilson_baptista.jpeg`)
- JS progressivo: página completa sem JS; `prefers-reduced-motion`; `data-contar` + `smkt.js`; `textContent` seguro

## O que o agente deve fazer

1. Abrir capa, análise e especificação (local ou URL da Vercel).
2. Confrontar capa/especificação com este PRD (PDVs 14+5, parque, totais LJ01).
3. Confrontar `data.test.js` com o Excel LJ01 (equipamentos/módulos/prateleiras — não PDVs).
4. Auditar visual GAN e regressão (nada quebrado nas três páginas).
5. Entregar lista de **bloqueios** vs **avisos**. Não “corrigir no escuro”: se for alterar código, dizer o que e por quê.

## Fora de escopo

- `SPK_28_VIDEO_01_LR.mp4` e `extracted/spk28_frames/`
- `Versão Final.html` e `Versão Final_files/`
- Duplicar a pasta do projeto (usar o mesmo diretório ou o clone do GitHub)
- Alterar o Excel

## Como abrir no Antigravity

Preferência: **File → Open Folder** neste caminho (não copiar):

`C:\Users\escri\Downloads\Pós IA Anhanguera\Planograma Loja 18`

No chat: *“Valide o projeto contra `PRD-VALIDACAO.md`. Não use vídeo. Liste bloqueios e avisos.”*
