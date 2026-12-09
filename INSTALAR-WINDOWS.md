# Corretor LLM para Word — instalação no Windows

Suplemento do Word que revisa ortografia, gramática e estilo usando um LLM (Claude ou compatível com OpenAI). Abre um painel na guia **Página Inicial › Revisar texto**, lista as sugestões e corrige com um clique (Ctrl+Z e Controlar Alterações continuam funcionando).

Funciona no Word 2016 ou mais novo, no Microsoft 365, no Mac e no Word na web.

---

## Instalação (recomendado): instalador

O painel fica hospedado no GitHub (`https://lucasfstmd.github.io/corrector-word`). Não precisa de servidor nem de pasta compartilhada.

1. Abra https://github.com/lucasfstmd/corrector-word/blob/main/instalar.cmd e clique no botão **Download raw file** (ícone de download, à direita).
2. Dê dois cliques no `instalar.cmd` baixado.
   - Se aparecer "O Windows protegeu o computador", clique em **Mais informações › Executar assim mesmo**.
   - Ele baixa o `manifest.xml` do GitHub para `%LOCALAPPDATA%\CorretorLLM` e registra o suplemento no seu Word. Não precisa ser administrador.
3. **Feche todas as janelas do Word e abra de novo.**
4. O botão **Revisar texto** aparece na guia **Página Inicial**.
   - Se não aparecer: **Página Inicial › Suplementos** e procure em **Suplementos do Desenvolvedor**.

Para remover: baixe e execute o [`desinstalar.cmd`](https://github.com/lucasfstmd/corrector-word/blob/main/desinstalar.cmd) do mesmo jeito.

> **Atualizações chegam sozinhas.** Quem abrir o painel já recebe a versão nova; com o painel aberto aparece **"Nova versão disponível · Atualizar"**. A chave de API e as configurações continuam salvas. Não precisa reinstalar nem limpar o cache do Office (limpar o cache apaga a chave salva). A versão aparece no rodapé do painel.

<details>
<summary><b>Alternativa: pasta compartilhada da rede</b> (se o instalador for bloqueado pela TI)</summary>

1. Baixe https://lucasfstmd.github.io/corrector-word/manifest.xml (se abrir como texto, **Ctrl+S** e salve como `manifest.xml`).
2. Coloque numa pasta compartilhada (ex.: `\\SERVIDOR\suplementos`). Sem servidor, compartilhe uma pasta do próprio PC consigo mesmo (**Propriedades › Compartilhamento**) e use `\\NOME-DO-PC\Pasta`.
3. No Word: **Arquivo › Opções › Central de Confiabilidade › Configurações da Central de Confiabilidade › Catálogos de Suplementos Confiáveis**.
4. Cole o caminho em **URL do Catálogo**, clique em **Adicionar catálogo**, marque **Mostrar no Menu**, **OK** e reinicie o Word.
5. **Página Inicial › Suplementos › Mais Suplementos › PASTA COMPARTILHADA › Corretor LLM › Adicionar**.

O catálogo precisa ser um caminho de rede (`\\...`); um link da internet ou `C:\...` não funciona.
</details>

---

## Primeiro uso

### Configurar a chave de API
1. Clique em **Revisar texto**. O painel abre à direita.
2. Em **Configurações**, cole sua chave de API e clique em **Salvar**.
   - Claude: crie a chave em https://platform.claude.com/settings/keys. É cobrado por uso, em conta separada do plano do claude.ai.
   - A chave fica salva só no seu computador.
3. Clique em **Verificar documento** ou selecione um trecho e clique em **Verificar seleção**.

---

## Uso
- Os trechos com sugestão ficam **sublinhados no texto**: vermelho para ortografia e gramática, rosa para pontuação, azul para estilo e clareza. O sublinhado não altera o documento. Clicar nele destaca o cartão correspondente no painel.
  - Em Word mais antigo (Office 2016/2019) o sublinhado não existe; os trechos são pintados com marca-texto até você aceitar ou ignorar. Use **Limpar** para tirar as marcas antes de salvar.
  - Dá para desligar em **Configurações › Marcar os trechos no texto**.
- Clique num cartão para o Word **ir até o trecho** e selecioná-lo.
- **Aceitar** troca o texto; **Ignorar** descarta a sugestão; **Aceitar todas** aplica tudo de uma vez.
- Se você editar o texto depois de verificar, a sugestão daquele trecho pode aparecer como "não encontrei mais esse trecho". Verifique de novo.
- Documentos longos (teses) são enviados em blocos. Para economizar, prefira **Verificar seleção** num capítulo por vez.

## Custo e privacidade
- O texto verificado é enviado ao provedor escolhido (Anthropic, OpenAI etc.). Não use em documentos que não podem sair do computador. Uma alternativa é um modelo local (Ollama ou LM Studio) pelo provedor **Compatível com OpenAI**.
- Claude Haiku 5.5 é o modelo mais barato para revisão; o Opus 5.5 é o mais cuidadoso. Troque em **Configurações › Modelo**.
- Se o laboratório usar **uma chave só para todos**, qualquer pessoa com o suplemento instalado consegue ver a chave. Prefira uma chave por pessoa, ou uma chave com limite de gastos no Console.

## Problemas comuns
| Sintoma | Solução |
|---|---|
| O botão Revisar texto não aparece | Feche **todas** as janelas do Word e abra de novo; depois veja em **Suplementos › Suplementos do Desenvolvedor**. Se ainda não aparecer, rode o `instalar.cmd` de novo. |
| O painel abre em branco ou com erro | Abra o endereço do `taskpane.html` no navegador; se não abrir, o GitHub Pages ainda não publicou ou o endereço no manifest está errado. |
| "Configure sua chave de API" | Cole a chave em Configurações e clique em **Salvar**. |
| "Your credit balance is too low" | A conta da API está sem créditos; adicione em Billing no Console. |
| "Esse trecho mudou desde a verificação" | O texto foi editado depois de verificar; clique em verificar de novo. |

## Mac (opcional)
Copie o `manifest.xml` para `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` (crie a pasta `wef` se não existir), reabra o Word e use **Página Inicial › Suplementos**.

## Word na web
**Página Inicial › Suplementos › Mais Suplementos › Meus Suplementos › Carregar Meu Suplemento** e escolha o `manifest.xml`.
