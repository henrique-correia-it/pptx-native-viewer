<div align="center">
  <img src="media/icon.png" alt="PowerPoint Native Viewer Icon" width="96" height="96" />
  <h1>PowerPoint Native Viewer</h1>
  <p>
    <strong>Leitor rápido e direto de ficheiros <code>.pptx</code> para VS Code</strong> — renderização vetorial em SVG puro (sem PowerPoint nem LibreOffice), zoom sem distorções e atualização automática em tempo real.
  </p>
  <p>
    <img src="https://img.shields.io/badge/VS%20Code-%5E1.75.0-007ACC?style=flat-square&logo=visualstudiocode" alt="VS Code ^1.75.0" />
    <img src="https://img.shields.io/badge/Zero%20Dependencies-Pure%20Node.js%20%2B%20SVG-2EA44F?style=flat-square" alt="Zero Dependencies" />
    <img src="https://img.shields.io/badge/Live%20Reload-Real--Time-3FB950?style=flat-square" alt="Live Reload" />
    <img src="https://img.shields.io/badge/License-MIT-blue?style=flat-square" alt="MIT License" />
  </p>
</div>

---

## Porquê esta extensão?

Muitas extensões de PowerPoint para o VS Code sofrem de arranque lento, dependência do LibreOffice/PowerPoint em segundo plano, *zoom* com cortes na barra de deslocamento (`transform: scale`) ou deformação de texto.

O **PowerPoint Native Viewer** lê o arquivo `.pptx` (ZIP + OpenXML) diretamente em **Node.js puro** sem dependências externas e gera **SVG vetorial de alta precisão** em dezenas de milissegundos — tal como um leitor de PDF nativo.

---

## Funcionalidades principais

- **Renderização direta ultrarrápida (~30–140 ms):** sem invocar `POWERPNT.EXE`, `soffice` nem processos externos.
- **Zoom vetorial perfeito (`25%`–`500%`):** dimensionamento real de *layout* (nunca `CSS transform: scale`), mantendo texto selecionável, gráficos nítidos e *scroll* funcional em qualquer ampliação. Inclui `Ctrl + Roda` centrado no cursor e menu rápido (`Ajustar à página`, `Ajustar à largura`, `50%`–`300%`).
- **Atualização em tempo real automática:**
  - Deteta alterações feitas por IAs, `python-pptx`, PowerPoint ou scripts externos (incluindo substituições atómicas e ficheiros fora do *workspace*).
  - Faz *retry* silencioso caso o ficheiro esteja bloqueado a meio da gravação, evitando flashes de erro.
  - Aplica *diff patching* no DOM: preserva o slide atual, o zoom e a posição de *scroll*, destacando brevemente os slides modificados.
- **Suporte OOXML abrangente:**
  - Herança completa de *placeholders* (`p:ph`), layouts e `txStyles` do *Slide Master*.
  - Temas, `clrMap` / `clrMapOvr`, gradientes lineares e radiais, sombras (`outerShdw`) e ~30 formas e conectores (`bentConnector`, `curvedConnector`, setas, estrelas, chavetas e `custGeom`).
  - Texto dentro de formas invertidas (`flipH`/`flipV`) permanece sempre legível e alinhado.
  - Tabelas estilizadas (`ppt/tableStyles.xml` e estilos nativos integrados), listas numeradas (`buAutoNum`), tabulações com alinhamento direito/esquerdo, campos `slidenum` e hiperligações externas clicáveis.
  - Imagens embutidas, `svgBlip`, recortes em forma (`ellipse`/`roundRect`) e *fallback* gracioso para `EMF/WMF`.
  - Descoberta portátil de fontes locais (Windows/macOS/Linux) e extração automática de fontes embutidas no `.pptx` (`.ttf`/`.odttf`).
- **Notas do orador & slides ocultos:** painel recolhível de notas (`N`) com indicador automático e identificação discreta de slides marcados como ocultos (`show="0"`).

---

## Atalhos de teclado e rato

| Atalho / Ação | Função |
| --- | --- |
| `Roda do rato` ou `←` / `→` / `PageUp` / `PageDown` | Trocar um slide de cada vez |
| `Home` / `End` | Primeiro / último slide |
| `Ctrl + Roda do rato` | Zoom focado no ponteiro |
| `+` / `-` | Aumentar / reduzir zoom |
| `0` ou `F` | Ajustar slide inteiro à página |
| `W` | Ajustar à largura |
| `B` | Mostrar / ocultar barra de miniaturas |
| `N` | Abrir / fechar painel de notas do orador |
| `Espaço + arrastar` ou botão do meio | Arrastar vista (*pan*) quando ampliado |

---

## Instalação e build local

### Requisitos
- **VS Code** `>= 1.75.0`
- **Python 3** (apenas para empacotar o `.vsix` com a biblioteca padrão)

### Construir e instalar

```bash
git clone https://github.com/henrique-correia-it/pptx-native-viewer.git
cd pptx-native-viewer
python scripts/build_vsix.py
code --install-extension dist/pptx-native-viewer-2.1.0.vsix --force
```

Depois de instalar, execute **`Developer: Reload Window`** no VS Code (`Ctrl+Shift+P`) e abra qualquer ficheiro `.pptx`.

*(Opcional)* Para definir como leitor predefinido de `.pptx` no `settings.json`:

```json
"workbench.editorAssociations": {
  "*.pptx": "pptxNativeViewer.editor"
}
```

---

## Configuração

| Definição | Predefinição | Descrição |
| --- | --- | --- |
| `pptxNativeViewer.autoReload` | `true` | Atualiza os slides em tempo real quando o ficheiro `.pptx` muda no disco. |

---

## Estrutura do projeto

```text
pptx-native-viewer/
├── extension.js           # CustomReadonlyEditorProvider + vigilância dupla em tempo real
├── lib/
│   ├── zip_xml.js         # Leitor ZIP (Stored/Deflate/ZIP64) e parser XML puro em Node.js
│   └── pptx_renderer.js   # Motor OOXML → SVG (temas, formas, tabelas, texto e fontes)
├── media/
│   ├── icon.svg / .png    # Ícone vetorial e rasterizado (256×256) da extensão
│   ├── viewer.css         # Tema integrado nas variáveis nativas do VS Code
│   └── viewer.js          # Zoom de layout, diff patching, notas, atalhos e navegação
├── scripts/
│   └── build_vsix.py      # Empacotador .vsix portátil sem dependências npm
└── package.json           # Manifesto da extensão VS Code
```

---

## Limitações conhecidas

- **Ficheiros `.ppt` binários antigos (OLE):** o formato legado pré-2007 não usa OpenXML/ZIP; nestes casos o leitor apresenta um aviso claro com atalho direto para abrir no PowerPoint (`PowerPoint ↗`).
- **Gráficos/SmartArt complexos e metafiles `EMF/WMF`:** elementos `EMF/WMF` sem imagem alternativa embutida apresentam um marcador discreto em vez de imagem partida.

---

## Licença

Distribuído sob licença [MIT](LICENSE).
