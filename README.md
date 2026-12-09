# Corretor LLM para Word

Suplemento do Microsoft Word que revisa ortografia, gramática e estilo com um LLM (Claude ou qualquer API compatível com OpenAI). Abre um painel com as sugestões; **Aceitar** corrige o texto pelo próprio Word (Ctrl+Z e Controlar Alterações continuam funcionando).

- **Instalação no Windows:** [INSTALAR-WINDOWS.md](INSTALAR-WINDOWS.md)
- **Instalador (Windows):** [instalar.cmd](https://github.com/lucasfstmd/corrector-word/blob/main/instalar.cmd), que baixa o manifest e registra no Word

Cada pessoa usa a própria chave de API, salva só no computador dela. O texto verificado é enviado ao provedor escolhido.

## Arquivos
| Arquivo | Papel |
|---|---|
| `taskpane.html` | Carregador: lê `version.json` (sem cache) e carrega o resto nessa versão |
| `ui.html` / `taskpane.js` / `taskpane.css` | Painel: lê parágrafos, localiza e sublinha os trechos, aplica correções, avisa de versão nova |
| `version.json` + `publicar.sh` | Publicar uma atualização: `./publicar.sh "o que mudou"` |
| `llm.js` | Chamada à API (Claude ou compatível com OpenAI) com saída em JSON Schema |
| `manifest.template.xml` + `configurar.mjs` | Gera o `manifest.xml` para outro endereço: `node configurar.mjs https://...` |
| `teste/mock.html` | Testa o painel no navegador com um Word simulado |
