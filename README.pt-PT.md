<div align="center">
  <img src="https://raw.githubusercontent.com/henrique-correia-it/pptx-native-viewer/main/media/icon.png" alt="PowerPoint Native Viewer" width="112" height="112" />
  <h1>PowerPoint Native Viewer</h1>
  <p><strong>Abra ficheiros <code>.pptx</code> dentro do VS Code: nítido, instantâneo e sempre atualizado.</strong></p>
  <p>
    <img src="https://img.shields.io/badge/VS%20Code-1.75%2B-007ACC?style=flat-square&logo=visualstudiocode" alt="VS Code 1.75+" />
    <img src="https://img.shields.io/badge/Sem%20Office-✓-D74322?style=flat-square" alt="Sem Office" />
    <img src="https://img.shields.io/badge/Depend%C3%AAncias-0-2EA44F?style=flat-square" alt="Zero dependências" />
    <img src="https://img.shields.io/badge/Licen%C3%A7a-MIT-blue?style=flat-square" alt="Licença MIT" />
  </p>
  <p><a href="https://github.com/henrique-correia-it/pptx-native-viewer/blob/main/README.md">Read in English</a></p>
</div>

<p align="center">
  <img src="https://raw.githubusercontent.com/henrique-correia-it/pptx-native-viewer/main/docs/screenshot.png" alt="PowerPoint Native Viewer com um gráfico nativo, miniaturas e notas do orador" width="100%" />
</p>

## Os seus slides à distância de um clique

Deixe de alternar entre janelas para ver uma apresentação. O **PowerPoint Native Viewer** abre qualquer `.pptx` num separador do VS Code e desenha cada slide em gráficos vetoriais nítidos. Não precisa do PowerPoint, do LibreOffice nem de internet.

É ideal quando **cria ou edita apresentações com agentes de IA, Python ou scripts**: grava o ficheiro e o slide atualiza-se numa fração de segundo, ao lado do código.

## Porque vai gostar

**⚡ Instantâneo**
As apresentações abrem num piscar de olhos e o render corre em segundo plano, por isso o VS Code nunca bloqueia.

**🔄 Ao vivo enquanto edita**
Cada gravação aparece de imediato. Só os slides alterados são redesenhados, e o leitor salta diretamente para o slide que acabou de ser editado.

**🔍 Nítido em qualquer zoom**
Render vetorial de 25% a 500%. O texto fica nítido e selecionável, e os gráficos também ficam nítidos.

**📊 Gráficos a sério, não caixas vazias**
Gráficos de colunas, barras, linhas, áreas, circulares, de anel e de dispersão são desenhados a partir dos dados da própria apresentação, a par de SmartArt, tabelas, imagens e formas.

**🎬 Apresentar em ecrã inteiro**
Carregue em **Apresentar** (ou `F5`) e a apresentação ocupa o ecrã todo, tal como no PowerPoint: fundo preto, sem separadores nem barras, e o cursor esconde-se sozinho. Clique, use as setas ou a roda do rato para avançar, `B`/`W` para ecrã preto ou branco, escreva um número + `Enter` para saltar e `Esc` para terminar.

**🗒️ Notas do orador e miniaturas**
Navegue pela barra de miniaturas, leia as notas do orador num painel lateral e identifique os slides ocultos num relance.

**🔒 Privado por natureza**
Os ficheiros nunca saem do seu computador e o leitor funciona totalmente offline.

**🌍 Fala a sua língua**
A interface segue o idioma do VS Code e recorre ao inglês quando não é suportado. Está disponível em English, Português, Español, Français, Deutsch, Italiano, 中文, 日本語, 한국어 e Русский, e pode mudar a qualquer momento no seletor de idioma da barra de ferramentas.

## O que mostra com fidelidade

- Temas, slide masters, layouts e placeholders
- Formatação de texto, marcadores, numeração, tabulações e hiperligações
- Formas, conectores, setas, gradientes e sombras
- Imagens (incluindo ícones SVG), recortes e máscaras de forma
- Tabelas com estilos integrados e personalizados
- Gráficos nativos, SmartArt e conteúdo moderno do Office
- Fontes embutidas na apresentação e as fontes instaladas no seu computador

## Atalhos

| Ação | Atalho |
| --- | --- |
| Iniciar a apresentação (desde o início / a partir deste slide) | `F5` / `Shift+F5` |
| Slide seguinte / anterior | `→` `←` · `PageDown` `PageUp` · roda do rato |
| Primeiro / último slide | `Home` / `End` |
| Zoom no ponteiro | `Ctrl` + roda do rato |
| Aumentar / reduzir / ajustar | `+` / `-` / `0` |
| Mostrar / ocultar miniaturas | `B` |
| Mostrar / ocultar notas | `N` |
| Arrastar a vista com zoom | `Espaço` + arrastar, ou botão do meio |

O botão **Abrir no PowerPoint** (também na barra do editor e no menu de contexto do Explorador) passa o ficheiro à aplicação de secretária sempre que o quiser editar.

### Durante a apresentação

| Ação | Atalho |
| --- | --- |
| Slide seguinte | clique · `→` `↓` `Espaço` `Enter` `PageDown` `N` · roda para baixo |
| Slide anterior | clique direito · `←` `↑` `Backspace` `PageUp` `P` · roda para cima |
| Primeiro / último slide | `Home` / `End` |
| Ir para o slide *n* | escreva o número e `Enter` |
| Ecrã preto / branco | `B` ou `.` / `W` ou `,` |
| Terminar a apresentação | `Esc` |

Durante a apresentação, a janela do VS Code passa a ecrã inteiro e o Modo Zen esconde os separadores e todas as barras. Tudo é desfeito quando a apresentação termina, e as suas definições do Modo Zen são repostas tal como estavam. Os slides ocultos são saltados, como no PowerPoint.

## Definições

| Definição | Predefinição | O que faz |
| --- | --- | --- |
| `pptxNativeViewer.autoReload` | `true` | Atualiza os slides automaticamente quando o ficheiro muda no disco. |
| `pptxNativeViewer.language` | `auto` | Idioma da interface. `auto` segue o idioma do VS Code (inglês se não for suportado). Também pode ser alterado no seletor de idioma da barra de ferramentas. |
| `pptxNativeViewer.followEditedSlide` | `true` | Quando outro slide é editado, salta automaticamente para ele. |

## Começar

1. Instale o **PowerPoint Native Viewer** a partir do [VS Code Marketplace](https://marketplace.visualstudio.com/items?itemName=henrique-correia-it.pptx-native-viewer), ou pesquise-o na vista **Extensões** (`Ctrl+Shift+X`).
2. Abra qualquer ficheiro `.pptx`. É só isso.

Quer que seja o leitor predefinido das apresentações? Adicione ao `settings.json`:

```json
"workbench.editorAssociations": {
  "*.pptx": "pptxNativeViewer.editor"
}
```

## Bom saber

- Os ficheiros binários antigos `.ppt` (PowerPoint 97–2003) não são suportados. Guarde-os primeiro como `.pptx`.
- Os gráficos 3D e de radar são apresentados na forma 2D mais próxima.
- As imagens no formato antigo do Windows (EMF/WMF) aparecem como um marcador discreto.

## Compilar a partir do código

```bash
git clone https://github.com/henrique-correia-it/pptx-native-viewer.git
cd pptx-native-viewer
npm test                       # corre os testes (Node.js 22+)
python scripts/build_vsix.py   # cria dist/pptx-native-viewer-<versão>.vsix
```

O ícone é gerado por código: edite `scripts/make_icon.py` e execute-o (precisa de Pillow e NumPy).

## Licença

[MIT](LICENSE). Gratuito para uso pessoal e comercial.
