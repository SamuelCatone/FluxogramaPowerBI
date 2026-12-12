# Fluxo do Power BI

Aplicação web estática que desenha o caminho dos dados de um relatório Power BI, da origem até o visual:

**Origens → Consultas do Power Query → Tabelas do modelo → Medidas → Páginas e visuais**

Há dois jeitos de usar, e o .pbit também pode ser editado:

- **A partir de um .pbit:** o fluxo é montado sozinho a partir do arquivo, com diagnóstico, boas práticas de DAX, linhagem de colunas, comparação entre versões e dicionário de dados.
- **Fluxo próprio:** você monta o fluxo do zero, arrastando cards modelo para as cinco etapas e ligando um card no outro.

Tudo roda no navegador. O arquivo .pbit é lido na memória e **não é enviado para nenhum servidor**. Posições, anotações, checklist e o fluxo próprio ficam salvos no `localStorage` do navegador de quem usa.

## Como gerar o .pbit

No Power BI Desktop: **Arquivo → Exportar → Modelo do Power BI**. O .pbix não funciona, porque o modelo vem compactado num formato binário.

## Editar o .pbit

Com um .pbit aberto, selecione um bloco no fluxo e use os botões do painel:

- **Editar fórmula** (medidas) e **Editar código M** (consultas): o editor confere o básico antes de salvar (parênteses, aspas, tabelas e medidas que não existem).
- **Excluir** (origem, consulta, tabela, pasta de medidas, medida, página ou visual): antes de confirmar, o painel mostra tudo o que sai junto para o arquivo abrir sem nada quebrado. Isso inclui consultas, tabelas, medidas que dependem do item, relacionamentos, datas automáticas e visuais. Também dá para selecionar vários blocos e excluir de uma vez.
  - Consultas que **acrescentam** os dados do que sai (`Table.Combine`) são ajustadas e continuam com o resto. Consultas que dependem de outro jeito (mesclagem, fonte direta) saem junto.
  - Visuais que ainda têm outros campos só perdem o campo excluído. Os que ficariam vazios, ou que ainda citam o item em formatação condicional, saem inteiros.
- **Excluir coluna** (no painel da coluna) e **Excluir colunas sem uso** (no painel da tabela): a coluna sai do modelo e também do Power Query, com uma etapa `Table.RemoveColumns` no fim da consulta, para não voltar na próxima atualização. Colunas de tabelas que outra consulta lê no Power Query (acrescentar, mesclar, usar como fonte) ficam, e a prévia diz por quê.
- **Corrigir referências quebradas** (no painel do visual ou da página): tira só o que aponta para tabela, coluna ou medida que não existe mais, inclusive formatação (por exemplo, cor fixa para um valor de uma coluna que mudou de nome). Para manter o campo, o painel do visual oferece **Trocar** por uma coluna com o mesmo nome em outra tabela.
- **Limpeza em lote no Diagnóstico:** excluir todas as tabelas, medidas ou colunas sem uso e corrigir todas as referências quebradas, sempre com a prévia antes. Uma tabela em que nenhuma coluna é usada (e que nenhuma consulta lê) sai inteira.
- Todo código M alterado passa por uma conferência de estrutura (parênteses e o `in` apontando para uma etapa que existe). Se não passar, a alteração não é feita e a prévia avisa. Comentários no código M são respeitados.
- O botão **Alterações** lista o que foi feito, permite **desfazer** e **baixar o .pbit editado** (`Nome_editado.pbit`).

Tudo acontece numa cópia em memória. O arquivo original nunca é alterado. O arquivo gerado não leva o `SecurityBindings` do original, por isso o Power BI Desktop pode pedir as credenciais das fontes de novo ao abrir. Depois, atualize os dados e confira as páginas afetadas. Erros finos de DAX ou M só aparecem no Desktop.

A edição funciona nos dois formatos de relatório do .pbit: o novo (pasta `Report/definition`, PBIR) e o antigo (`Report/Layout`). No formato antigo, um visual que perderia um campo sai inteiro.

## Rodar localmente

Não há build nem dependências para instalar. Duas opções:

- Abrir o `index.html` direto no navegador; ou
- Servir a pasta, o que é mais próximo da Vercel:

```bash
python -m http.server 8080
# depois abra http://localhost:8080
```

## Subir para o GitHub

Repositório: `SamuelCatone/MapaPowerBI`. Nesta pasta:

```bash
git remote add origin https://github.com/SamuelCatone/MapaPowerBI.git   # só na primeira vez
git add -A
git commit -m "Mensagem"
git push -u origin main
```

O `.gitignore` já impede que arquivos `.pbit`/`.pbix` e desenhos `.json` exportados entrem no repositório, porque eles carregam dados do modelo.

## Publicar na Vercel

O site está ligado à Vercel pelo repositório do GitHub: cada `git push` na `main` publica sozinho.

- Projeto na Vercel: **Framework Preset** = Other, **Build Command** vazio, **Output Directory** = `.` (a raiz).
- O `vercel.json` aplica cabeçalhos de segurança, inclusive uma Content Security Policy que só permite scripts do próprio site, e faz a página ser revalidada a cada visita.

## Estrutura

```
index.html                 página e marcação
favicon.svg
vercel.json                cabeçalhos de segurança e cache na Vercel
css/
  app.css                  estilos, com tema claro e escuro
js/
  vendor/
    jszip.min.js           JSZip 3.10.1 (leitura do .pbit e geração do .xlsx)
  analise/                 análise do modelo, sem tocar na tela
    leitura.js             lê o ZIP, o modelo e o relatório e monta o grafo
    uso-colunas.js         onde cada coluna é usada
    boas-praticas-regras.js  regras de DAX e de modelo
    diagnostico.js         pontos de atenção
    comparacao.js          diferenças entre duas versões
  edicao/
    edicao.js              excluir em cascata, editar DAX e M, desfazer e gerar o .pbit novo
  interface/
    estado.js              constantes, estado e salvamento no navegador
    canvas.js              layout, caminho aceso, blocos e ligações
    desenho-livre.js       molduras, setas e rótulos
    exportar.js            PNG, SVG e desenho em .json
    fluxo-proprio.js       raias, paleta de modelos e cards editáveis
    boas-praticas.js       aba Boas práticas
    dicionario.js          dicionário de dados em Excel e Markdown
    vista.js               zoom e enquadramento
    painel.js              painel de detalhes, diagnóstico e linhagem de coluna
    editar.js              telas da edição: botões, editor, prévia da exclusão e lista de alterações
    arquivos.js            abrir o .pbit e comparar versões
    eventos.js             mouse, teclado e botões
    tutorial.js            tour da Ajuda
  main.js                  inicia o app
```

Os scripts são carregados em ordem com `defer` e compartilham o escopo global (sem bundler). Ao criar um arquivo novo, inclua no `index.html` na posição certa: `js/vendor` primeiro, depois `js/analise`, depois `js/edicao`, depois `js/interface`, e o `js/main.js` sempre por último.

Os arquivos de texto usam UTF-8 e quebra de linha LF (definido no `.gitattributes` e no `.editorconfig`), para o Git não marcar o arquivo inteiro como alterado quando alguém edita no Windows.

## Cuidados com dados

- O diagnóstico, o dicionário e as imagens exportadas mostram nomes de tabelas, colunas, fórmulas e endereços de servidores. Trate como material interno.
- O dicionário de dados não inclui o código M completo, só o servidor de cada origem, para não espalhar endereços de links públicos.
- Desenhos e fluxos abertos de arquivos `.json` passam por uma validação antes de aparecer na tela.

## Licenças

JSZip é distribuído sob a licença MIT (ou GPLv3, à escolha). As fontes IBM Plex são carregadas do Google Fonts sob a SIL Open Font License.
