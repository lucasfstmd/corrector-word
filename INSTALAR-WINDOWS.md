# Corretor LLM para Word — instalação no Windows

Suplemento do Word que revisa ortografia, gramática e estilo usando um LLM (Claude ou compatível com OpenAI). Abre um painel na guia **Página Inicial › Revisar texto**, lista as sugestões e corrige com um clique (Ctrl+Z e Controlar Alterações continuam funcionando).

Funciona no Word 2016 ou mais novo, no Microsoft 365, no Mac e no Word na web.

---

## Parte 1 — Baixar o manifest

O painel já está publicado em `https://lucasfstmd.github.io/corrector-word`. Só é preciso o arquivo `manifest.xml`, que diz ao Word onde o painel está.

1. Baixe o manifest: https://lucasfstmd.github.io/corrector-word/manifest.xml
   (se o navegador abrir o XML em vez de baixar, use **Ctrl+S** e salve como `manifest.xml`).
2. Coloque o `manifest.xml` numa **pasta compartilhada da rede** do laboratório (ex.: `\\SERVIDOR\suplementos`).
   - Sem servidor? Cada pessoa pode criar uma pasta no próprio PC (ex.: `C:\Suplementos`), clicar com o botão direito › **Propriedades › Compartilhamento › Compartilhar…**, compartilhar consigo mesma, e copiar o `manifest.xml` para lá. O endereço fica `\\NOME-DO-PC\Suplementos`.

> Atualizações do suplemento chegam sozinhas: quando o repositório é atualizado, o Word carrega a versão nova na próxima vez que abrir o painel.

---

## Parte 2 — Cada pessoa do laboratório

### Adicionar a pasta como catálogo confiável
1. Abra o Word.
2. **Arquivo › Opções › Central de Confiabilidade › Configurações da Central de Confiabilidade…**
3. Clique em **Catálogos de Suplementos Confiáveis**.
4. Em **URL do Catálogo**, cole o endereço da pasta compartilhada (ex.: `\\SERVIDOR\suplementos`) e clique em **Adicionar catálogo**.
5. Marque **Mostrar no Menu** na linha adicionada e clique em **OK** duas vezes.
6. **Feche e abra o Word de novo.**

> O catálogo precisa ser um caminho de rede (começando com `\\`). Um caminho como `C:\...` não funciona.

### Instalar o suplemento
1. Na guia **Página Inicial**, clique em **Suplementos** e depois em **Mais Suplementos** (em algumas versões: **Inserir › Meus Suplementos**, ou **Suplementos › Avançado…**).
2. Abra a aba **PASTA COMPARTILHADA**.
3. Selecione **Corretor LLM** e clique em **Adicionar**.
4. O botão **Revisar texto** aparece na guia **Página Inicial**.

### Configurar a chave de API
1. Clique em **Revisar texto**. O painel abre à direita.
2. Em **Configurações**, cole sua chave de API e clique em **Salvar**.
   - Claude: crie a chave em https://platform.claude.com/settings/keys. É cobrado por uso, em conta separada do plano do claude.ai.
   - A chave fica salva só no seu computador.
3. Clique em **Verificar documento** ou selecione um trecho e clique em **Verificar seleção**.

---

## Uso
- Clique numa sugestão para o Word selecionar o trecho.
- **Aceitar** troca o texto; **Ignorar** descarta a sugestão; **Aceitar todas** aplica tudo de uma vez.
- **Destacar trechos no documento** (em Configurações) pinta os trechos com marca-texto até você aceitar ou ignorar. Use **Limpar** para remover os destaques antes de salvar, se não aceitar todas.
- Documentos longos (teses) são enviados em blocos. Para economizar, prefira **Verificar seleção** num capítulo por vez.

## Custo e privacidade
- O texto verificado é enviado ao provedor escolhido (Anthropic, OpenAI etc.). Não use em documentos que não podem sair do computador. Uma alternativa é um modelo local (Ollama ou LM Studio) pelo provedor **Compatível com OpenAI**.
- Claude Haiku 5.5 é o modelo mais barato para revisão; o Opus 5.5 é o mais cuidadoso. Troque em **Configurações › Modelo**.
- Se o laboratório usar **uma chave só para todos**, qualquer pessoa com o suplemento instalado consegue ver a chave. Prefira uma chave por pessoa, ou uma chave com limite de gastos no Console.

## Problemas comuns
| Sintoma | Solução |
|---|---|
| Não aparece a aba PASTA COMPARTILHADA | Confira se marcou **Mostrar no Menu** e se reiniciou o Word. |
| O painel abre em branco ou com erro | Abra o endereço do `taskpane.html` no navegador; se não abrir, o GitHub Pages ainda não publicou ou o endereço no manifest está errado. |
| "Configure sua chave de API" | Cole a chave em Configurações e clique em **Salvar**. |
| "Your credit balance is too low" | A conta da API está sem créditos; adicione em Billing no Console. |
| "Esse trecho mudou desde a verificação" | O texto foi editado depois de verificar; clique em verificar de novo. |

## Mac (opcional)
Copie o `manifest.xml` para `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` (crie a pasta `wef` se não existir), reabra o Word e use **Página Inicial › Suplementos**.

## Word na web
**Página Inicial › Suplementos › Mais Suplementos › Meus Suplementos › Carregar Meu Suplemento** e escolha o `manifest.xml`.
