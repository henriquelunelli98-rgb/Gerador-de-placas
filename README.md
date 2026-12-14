# GeraPeças

Aplicativo web (um único arquivo HTML, funciona offline) para gerar peças planas e planos de corte em **DXF (mm)**.

## Como usar

Abra `index.html` no Chrome ou no Edge. Não precisa instalar nada.

### Seção 1 · Gerar peças
- Planilha editável: quantidade, largura, altura, raio do canto, furo (Ø, posição, X, Y), Campo 1/2/3 (fixos) e Sequencial (crescente: P-001, P-002…).
- Texto vazado (corte passante) em fonte stencil, gravado (contorno) ou gravado em traço simples.
- Fontes stencil embutidas e opção de carregar fontes do computador (.ttf, .otf, .woff).
- Abrir planilha (.xlsx ou .csv), salvar CSV e baixar o modelo Excel (`modelo_pecas_GeraPecas.xlsx`).
- Encaixe automático na chapa e exportação DXF com camadas CORTE, GRAVACAO e CHAPA.

### Seção 2 · Plano de corte
- Importa DXF (ex.: SolidWorks), define quantidades e gira peças.
- Encaixe por retângulo (0°/90°) em várias chapas; exporta um DXF único ou um por chapa.

### Configurações e aparência
- Perfis salvos (ex.: "Corte passante", "Gravação").
- Menu Aparência: tema claro/escuro/grafite/alto contraste, cores, letra e tamanho.

## Estrutura
- `index.html` — app pronto (gerado pelo build).
- `src/app.html` — código-fonte do app.
- `src/build.py` — monta o `index.html` (embute fontes, opentype.js e o modelo Excel).
- `src/gerar_modelo.py` — gera `modelo_pecas_GeraPecas.xlsx` (requer `openpyxl`).
- `src/fontes.js` — fontes stencil (subconjunto latino) em base64.
- `src/fonts/` — fontes e licenças.
- `src/vendor/` — opentype.js.

Para recompilar:

```bash
pip install openpyxl
python3 src/build.py
```

## Licenças de terceiros
- [opentype.js](https://github.com/opentypejs/opentype.js) — MIT (`src/vendor/opentype.LICENSE`).
- Saira Stencil One, Allerta Stencil, Stardos Stencil — SIL Open Font License 1.1 (`src/fonts/OFL-*.txt`).
