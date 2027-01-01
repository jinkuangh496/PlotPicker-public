# PlotPicker 1.0.0 · Manual do usuário

> Na versão 1.0.0, arraste a imagem e inicie o reconhecimento. Compare as séries com o original, corrija se necessário e exporte os dados. A ação combinada das versões anteriores agora tem duas etapas. Os lotes são exportados automaticamente. Pressione F1 para abrir a ajuda.

[简体中文](guide-zh-CN.md) · [繁體中文](guide-zh-TW.md) · [English](guide-en.md) · [日本語](guide-ja.md) · [한국어](guide-ko.md) · [Deutsch](guide-de.md) · [Français](guide-fr.md) · [Español](guide-es.md) · **Português (Brasil)** · [Русский](guide-ru.md)

[PlotPicker](../README.md) · [Baixar · Windows x64](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v1.0.0) · [SHA-256](../README.md#install)

Extraia dados de gráficos em imagens e PDFs e compare as curvas com o original no Excel.

**[05a · Marcar o primeiro ponto](#first)** · [Exportação automática](#guide) · [Excel, TXT, DAT](#export)

Salve o trabalho e feche o PlotPicker. Execute o EXE diretamente ou extraia todo o ZIP primeiro. O instalador sugere o idioma de exibição do Windows. F1 abre a ajuda no idioma da interface.

[Do gráfico à tabela de coordenadas](#intro) · [Idioma da interface e ajuda rápida](#language) · [Navegação e exportação automática para Excel](#guide) · [Corrigir fotos e salvar várias cópias](#photos) · [Tolerância automática, de 3 ou de 5 pixels](#recognition-precision) · [Pontos ausentes e símbolos sobrepostos](#overlap) · [Interpretar gráficos e reconstruir mapas de calor](#graphs) · [Colunas, barras e linhas em um segundo eixo](#bars) · [Rever leituras, exportar observações e recuperar o trabalho](#review) · [Extrair figuras de documentos e imagens](#document-batch) · [Salvar, retomar e compartilhar projetos](#library) · [Escolher um modelo e controlar o compartilhamento](#assistant) · [Conectar WorkBuddy, Codex e PowerShell](#automation) · [Conferir todos os painéis e os dois eixos Y](#whole) · [Datas, escalas de tensão e marcadores encobertos](#readings) · [Primeira leitura no exemplo 05a](#first) · [Seguir um ramo e preservar lacunas](#journey) · [Conferir sugestões de um modelo visual](#vision) · [Captura rápida e seleção de páginas de PDF](#literature) · [Importar imagens, trocar de projeto e fechar](#files)

[Ler eixos e calibrar manualmente](#axes) · [Cinco exercícios de calibração](#scales) · [Eixos internos, quadros e escalas especiais](#special)

[Associar legenda, caso e série](#legend) · [Marcar, inserir, ordenar e apagar pontos](#pick) · [Reconhecer o C14 e confirmar o rascunho](#auto) · [Corrigir cruzamentos e refazer trechos](#repair) · [Reamostrar curvas de previsão](#sample) · [Comparar ensaios e previsões](#compare) · [Vincular e revisar vários painéis](#multi) · [Associar dois gráficos pelo mesmo valor de q](#pair) · [Separar curvas CU e adaptar a amostragem](#cu-density) · [Registrar decisões e lidar com retornos ausentes](#cu-active) · [Reavaliar trajetórias, picos e vales](#cu-feedback)

[Exportar Excel, TXT e DAT](#export) · [Reproduzir uma extração em lote](#batch) · [Atalhos, período de teste e ativação](#keys) · [Instalar e atualizar no Windows x64](#updates) · [Resolver problemas e conferir a entrega](#faq)

<a name="intro"></a>

## Do gráfico à tabela de coordenadas

O PlotPicker extrai valores de gráficos em imagens e documentos. Cada **série** reúne os pontos de um conjunto de marcadores ou de uma curva. O campo **Caso** agrupa as séries de um mesmo ensaio. Por exemplo, dê nomes distintos aos círculos vermelhos e à curva de previsão vermelha e atribua o caso VC a ambos. A calibração converte pixels em coordenadas.

Para obter uma tabela rapidamente, use **Autoexportar**. Para medir um ponto, siga o exercício 05a. Para várias curvas, confira os eixos, associe a legenda, revise o rascunho e salve o projeto antes de exportar. A resolução e a espessura dos traços limitam a precisão. Mantenha os cruzamentos duvidosos sinalizados.

<a name="language"></a>

## Idioma da interface e ajuda rápida

**设置 → 语言 / Language → Português (Brasil)**

Configurações → Idioma → Português (Brasil) · Ajuda → Ajuda rápida

O instalador sugere o idioma de exibição do Windows. F1 abre a ajuda no idioma da interface.

<a name="guide"></a>

## Navegação e exportação automática para Excel

Pressione Ctrl+I, escolha uma imagem de até 160 MiB e 40 milhões de pixels e clique em **Autoexportar**. A leitura local usa a imagem inteira, mesmo com zoom. Com o exemplo inicial intocado ou sem projeto, selecione um arquivo. Para exportar correções manuais, confirme o rascunho e use Ctrl+E. A dica azul no canto inferior esquerdo leva à próxima etapa. Use **Mais** para revelar os exemplos e arraste as divisórias para ajustar a largura dos painéis.

Na pasta de trabalho, veja os avisos em **识图摘要**. Em **读数 1**, a primeira linha identifica os grupos, a segunda mostra os campos e as unidades e a terceira inicia os dados. No C14 original, espere quatro casos e oito séries. Procure o arquivo junto à imagem ou ao projeto. Para colagens e exemplos, consulte `Documents\PlotPicker` na pasta do usuário.

<a name="photos"></a>

## Corrigir fotos e salvar várias cópias

Fotografe uma página por vez sobre um fundo contrastante, mantendo os quatro cantos e as bordas visíveis. Evite reflexos e sombras. Ao importar com Ctrl+I ou colar com Ctrl+V, o programa tenta corrigir a perspectiva e a curvatura da página. Verifique se as linhas da grade estão retas e se as marcas continuam equidistantes nos eixos lineares. Os pixels u e v passam a se referir à imagem corrigida.

Se houver cortes ou distorção, reimporte o original com Ctrl+Alt+I. Para corrigir várias fotos, selecione-as com Ctrl ou Shift em Ctrl+I e indique a pasta de saída. Confira as cópias PNG numeradas e o relatório CSV. O lote preserva os originais e apenas salva imagens. Guarde as fotos originais para refazer o processo.

<a name="recognition-precision"></a>

## Tolerância automática, de 3 ou de 5 pixels

Em **Configurações → Tolerância de reconhecimento**, comece com **Automático (padrão)**. O programa compara alcances de 3, 4 e 5 pixels e pode testar de 2 a 7 conforme a nitidez. Cada curva ou caso pode receber um alcance diferente. Em caso de empate, o programa prefere 3 pixels.

Se houver trocas entre séries próximas, tente **3 pixels**. Para marcadores ocultos ou pequenos desalinhamentos após corrigir uma foto, tente **5 pixels**. Repita a exportação e compare as posições nas curvas e os avisos em **识图摘要**. Essa distância define a área de busca e não garante um limite de erro nas coordenadas. Alterar a configuração mantém os pontos e arquivos já criados.

<a name="overlap"></a>

## Pontos ausentes e símbolos sobrepostos

Importe juntos os painéis de um mesmo ensaio em uma única imagem legível, com eixos e legenda completos. Clique em **Autoexportar**. O programa compara cores, símbolos e grandezas comuns para localizar marcadores parcialmente encobertos, inclusive quando o eixo muda de direção entre painéis.

Por exemplo, compare a tensão desviadora q no gráfico de deformação com a mesma q na trajetória de tensões. Use a poropressão e a razão de tensões para conferir o ramo. Ordenar apenas por q pode misturar trajetórias. Em **Configurações → Colunas Excel**, inclua **Método de extração** e **Notas de revisão** antes de exportar. Diferencie bordas visíveis de estimativas por interpolação. Verifique se as séries originais tinham a mesma amostragem antes de atribuir diferenças de contagem a falhas.

<a name="graphs"></a>

## Interpretar gráficos e reconstruir mapas de calor

Compare **重绘图表** com **导入原图**. Confira eixos interrompidos, ampliações e comentários em amarelo. Células vazias podem indicar incerteza. Barras de erro fornecem os extremos. Para obter os desvios, subtraia o centro do máximo e o mínimo do centro. Em gráficos polares, verifique a origem e o sentido angular. Em ternários, as três parcelas devem somar aproximadamente 100.

Para mapas de calor, escolha **Configurações → Gráficos especiais no Excel → Imagem HD (padrão)** e use **Autoexportar**. Em **读数 1**, confira X na linha 2, Y na coluna A e o primeiro valor em B3. Para alterar cores ao editar B3, exporte novamente com **Pixels em células**. Em gráficos compatíveis, copie toda a coluna indicada de **Python 复原 1**, inclusive os comentários, para `plot.py` em UTF-8. O script usa os valores exportados e salva um PNG.

~~~powershell
python -m pip install -U numpy matplotlib
python plot.py
~~~

<a name="bars"></a>

## Colunas, barras e linhas em um segundo eixo

Com marcas legíveis e uma base comum, clique em **Autoexportar**. Compare as categorias nas linhas e as séries nas colunas. Em **Configurações → Colunas Excel**, habilite **Método de extração** antes de exportar para distinguir valores lidos na ponta da barra daqueles obtidos de uma anotação.

Para 50, 300, 1000 e 3000 iterações, por exemplo, os rótulos podem indicar 7, 36, 123 e 332 minutos. Confira a barra mais curta e o comentário da célula, pois um contorno grosso afeta a leitura. Preserve lacunas quando a extremidade estiver encoberta. Para uma linha percentual sobre colunas, verifique o eixo direito e a série correspondente em **重绘数据 1**.

<a name="review"></a>

## Rever leituras, exportar observações e recuperar o trabalho

Em **Arquivo → Revisão e recuperação**, use Ctrl+Alt+S para salvar o último resultado com a imagem e Ctrl+Alt+R para reabri-lo na janela atual. Na tabela, clique em uma célula e confira a origem e o marcador na imagem. F4 percorre as dúvidas. Ctrl+PageDown e Ctrl+PageUp mudam de página. Ctrl+Alt+E exporta observações diretas rastreáveis, sem alterações nem dúvidas. Se nenhuma atender aos critérios, nenhum arquivo será criado.

A cada 30 segundos, aproximadamente, o programa verifica se há alterações aplicadas para gravar em `Recovery`. Após uma interrupção, pressione Ctrl+Alt+O, escolha a cópia pela data, confira o conteúdo e salve com outro nome. Edições pendentes, prévias e alterações recentes podem faltar.

<a name="document-batch"></a>

## Extrair figuras de documentos e imagens

Em **Assistente → Em lote**, selecione com Ctrl os documentos ou imagens e escolha uma pasta com permissão de gravação. A extração é local e dispensa chave de modelo. Com uma base conectada, escolha se quer incluir os projetos concluídos. **Parar** mantém os resultados já gravados.

Teste inserindo C14 em um DOCX vazio, com uma legenda numerada abaixo. Procure a legenda no relatório JSON e confira a origem, a página e a figura. Abra cada XLSX. Se houver um `.plotdraft`, use Ctrl+O para conferir os pontos. Em tabelas especiais, verifique a imagem no Excel. Arquivos DOC ou WPS antigos podem exigir conversão. Se uma figura faltar, tente DOCX ou PDF, ou importe um recorte de alta resolução com eixos e legenda.

<a name="library"></a>

## Salvar, retomar e compartilhar projetos

Use Ctrl+S para salvar o projeto confirmado em `.plotpicker`, Ctrl+Shift+S para salvar como outro arquivo e **Revisar → Rascunho** para preservar uma revisão em `.plotdraft`. Para reunir projetos, abra **Arquivo → Projetos → Nova base** e crie um arquivo `.plotlibrary`.

Informe um nome e notas, salve o projeto na base e procure pelo título, pelas notas ou pelo nome original. Dê dois cliques em uma linha para retomar. Para substituir a entrada, selecione-a e confirme **Atualizar**. Salvar uma cópia separada mantém a entrada anterior. Você pode copiar a base inteira mantendo a original conectada. Desconecte antes de mover o arquivo. Proteja a base SQLite, que não é criptografada. A exclusão de uma entrada não pode ser desfeita.

Os projetos excluídos vão para a **Lixeira** da biblioteca. Selecione o projeto e clique em **Restaurar como cópia** para recuperá-lo com um novo identificador.

<a name="assistant"></a>

## Escolher um modelo e controlar o compartilhamento

Abra **Assistente → Modelo**. Escolha o provedor, confira o endereço e o identificador, informe sua chave e clique em **Salvar e voltar**. Ao reiniciar, verifique se a chave aparece mascarada. Ao salvar, o programa usa a proteção DPAPI da conta atual do Windows e não consulta o provedor.

O limite padrão do DeepSeek é 1.048.576 tokens, incluindo respostas. Defina um inteiro menor, como 32768, se necessário. **Máx** restaura o padrão. Pergunte quantos pontos existem com Ctrl+Enter e confira o plano antes de confirmar ações. Parar mantém alterações já realizadas. Use `/clear` para limpar a conversa. O serviço pode receber mensagens recentes, estado, controles e resultados. Prefira um serviço local confiável para dados sensíveis e mantenha chaves fora das conversas.

<a name="automation"></a>

## Conectar WorkBuddy, Codex e PowerShell

Na mesma conta do Windows, abra **Assistente → MCP / CLI** e confira o PID. Use **Copiar configuração do WorkBuddy / MCP** e cole o JSON em uma configuração vazia ou mescle a entrada `plotpicker` em `mcpServers`. Para o Codex, copie a configuração correspondente para `config.toml`. Gere outra após mudar a pasta de instalação.

Compare `plotpicker_sessions` e `plotpicker_state` com a janela. Se houver várias sessões, especifique o PID. No PowerShell, execute os comandos abaixo na pasta instalada. Depois de uma alteração, aguarde o término e consulte novamente o estado. Um cliente externo pode acessar trabalho ainda não salvo e transmitir resultados. Para desabilitar o controle externo, defina `PLOTPICKER_AUTOMATION=0` antes da inicialização.

~~~powershell
.\plotpicker.cmd ui audit
.\plotpicker.cmd ui sessions
.\plotpicker.cmd ui state
.\plotpicker.cmd ui describe
.\plotpicker.cmd mcp-config
~~~

<a name="whole"></a>

## Conferir todos os painéis e os dois eixos Y

Depois de importar ou colar uma imagem, pressione Ctrl+Shift+A. A verificação procura quadros, eixos, legendas e marcadores. Em **Pendente**, percorra as páginas e confira o lado e a unidade de cada eixo Y. Uma figura com três painéis pode produzir cinco páginas de leitura se dois painéis tiverem um segundo eixo.

Por exemplo, um painel com datas pode mostrar o deslocamento de uma junta em mm à esquerda e a temperatura diária em °C à direita. Antes da confirmação, Ctrl+S salva o conjunto como rascunho. Corrija erros e examine painéis vazios. Confirme todas as páginas e salve de novo como projeto.

<a name="readings"></a>

## Datas, escalas de tensão e marcadores encobertos

Após conferir a imagem inteira, pressione Ctrl+Shift+J. Para séries temporais, separe as datas para ver cada observação ou agrupe os registros por série e dia arredondado para obter um representante diário. Confira os valores mínimo e máximo antes de usar o resultado. Consulte os nós da curva para ver os vértices. Datas em branco indicam incerteza.

Na ausência de escala radial, confira as unidades, o caso e o gráfico associado ou informe um raio conhecido diferente de zero. Sem referência confiável, mantenha os valores em pixels. Distinga leituras reconstruídas por bordas visíveis de estimativas pela direção dos traços vizinhos e preserve o intervalo de referência.

<a name="first"></a>

## Primeira leitura no exemplo 05a

Salve o trabalho e escolha **Ajuda → Exemplos → 05a**. Em **Quadro**, arraste do canto superior esquerdo ao inferior direito do primeiro painel, pelo centro das linhas pretas, excluindo textos. Em **Eixos**, mantenha os pixels. Defina X linear, εₐ de 0 a 12% da esquerda para a direita, e Y linear, q de 0 a 150 kPa de baixo para cima.

Clique em **Manual**. No centro, espere (6, 75). Escolha o ensaio VC, amplie a região à direita de X=6 e clique no centro do círculo vermelho vazado. Espere **6,2% e 135 kPa**. Se obtiver 132, use Ctrl+Z e evite a linha contínua. Salve com Ctrl+S, exporte com Ctrl+E e confira A3 e B3 em **读数 1** com as colunas padrão.

<a name="journey"></a>

## Seguir um ramo e preservar lacunas

Pressione Ctrl+Shift+R, escolha uma linha da lista e use **Tudo** para ver o trecho completo. Observe como a curva chega ao cruzamento e como sai dele. Em **Continuar**, clique em um traço claramente separado para indicar o caminho. Confira a prévia laranja antes de clicar em **Aplicar**. Cancele se o traçado passar para outra série.

Quando duas curvas coincidirem, preserve o trecho comum ou deixe uma lacuna se a saída for incerta. Use Ctrl+Shift+U para revisar rapidamente ramos de descarregamento e inícios ocultos por um eixo. Antes de confirmar, verifique também as extremidades e as mudanças de direção.

<a name="vision"></a>

## Conferir sugestões de um modelo visual

Confirme a calibração e pressione Ctrl+Shift+I. Antes de compartilhar dados, examine os recortes, os números de referência e os textos incluídos na prévia. Para trabalhar localmente, inicie primeiro um serviço de visão compatível e verifique a porta e o modelo em **Visão**.

Compare cada sugestão com o original. Confira títulos, unidades, setas, marcadores, linhas de previsão e ramos ainda indefinidos. Use **Aceitar**, **Recusar** ou **Adiar** de acordo com a evidência. Se a sugestão contrariar a leitura local, volte à imagem e examine o detalhe. Após clicar em **Para legenda**, confira os pares e confirme as séries.

<a name="literature"></a>

## Captura rápida e seleção de páginas de PDF

Com uma imagem aberta, pressione Ctrl+Q ou use Ctrl+Shift+V para colar e iniciar a captura. Selecione o traço e confira os limites dos trechos antes de interpolar. Ao copiar, preserve a distinção entre observações, amostras de uma tendência e valores interpolados.

Para vários painéis de um artigo, pressione Ctrl+B, escolha o PDF e a pasta de saída, informe as páginas e clique em **Buscar**. Confira os quadros e marque à mão os que faltarem. Vincule uma tabela de origem somente se séries e unidades coincidirem. Execute os selecionados, abra o rascunho e repita apenas o item com problema. Para uma figura vetorial de página única, use Ctrl+Alt+I.

<a name="files"></a>

## Importar imagens, trocar de projeto e fechar

Use Ctrl+I para arquivos e Ctrl+V para a área de transferência. Inclua títulos, marcas e legenda na captura. Se um campo de texto estiver ativo, a colagem acontece nele. A transparência aparece em branco e arquivos com vários quadros usam o primeiro. HEIC e HEIF exigem codecs do Windows. Ctrl+Alt+I permite importar diretamente PDF de página única, SVG ou WMF. Confira os nós e os símbolos com zoom.

Para trocar o exemplo, escolha-o na lista e clique em **Exemplo**. Ctrl+O recupera o projeto, a imagem e a calibração aplicada mesmo que o original tenha mudado de pasta. Ctrl+W fecha o projeto e Alt+F4 sai. No aviso de salvamento, **Cancelar** mantém o trabalho atual.

<a name="axes"></a>

## Ler eixos e calibrar manualmente

Clique em **Ler eixos** e selecione **Escolher painel**. Confira os quatro limites do quadro, unidades, sinais negativos, casas decimais e tipos de escala. Em **Conferir escala**, o contorno azul indica a marca atual, ! uma marca excluída e * uma edição. Um erro grande em pixels ao omitir uma marca indica que as demais apontam para outra posição.

Digite o valor correto e pressione Enter ou **Recalcular**. Apague títulos confundidos com números. Para calibrar à mão, marque a área de dados e fixe duas referências conhecidas e bem afastadas em cada eixo. Teste uma interseção que ficou fora da calibração. Para converter MPa em kPa, multiplique os valores das referências por 1000 além de trocar a unidade.

<a name="scales"></a>

## Cinco exercícios de calibração

Escolha a escala, salve o PNG do exercício e importe a imagem. Desative o ajuste automático aos pontos e delimite o retângulo. Insira os valores impressos, inclusive em eixos logarítmicos, que exigem números positivos. Leia o círculo central.

Com X de 0 a 20 e Y de 0 a 100, o centro linear é (10, 50). Se X for logarítmico de 1 a 10000, espere (100, 50). Com X linear e Y logarítmico de 0,01 a 100, espere (10, 1). Com ambos logarítmicos, espere (100, 1). Inverta X de 20 a 0 e Y de 60 a −20 em escala linear para obter (10, 20). Se apenas o centro divergir, reveja o tipo de escala.

<a name="special"></a>

## Eixos internos, quadros e escalas especiais

Alterne entre **Tudo**, para localizar o quadro, e **Painel**, para examinar um gráfico. Quando os eixos se cruzarem dentro da área de dados, imagine o retângulo externo e escolha marcas internas legíveis como referências. Se uma extremidade não tiver rótulo, evite atribuir a ela um valor incerto.

Em perfis de profundidade, mantenha os sinais negativos e verifique se os valores aumentam para baixo. Um eixo horizontal superior pode crescer em qualquer sentido. Calibre separadamente ampliações e trechos com interrupções na escala. Confira se uma ampliação repete pontos do painel principal. Salve o projeto de vários painéis antes de iniciar o rascunho de um gráfico isolado.

<a name="legend"></a>

## Associar legenda, caso e série

Clique em **Confirmar e ver legenda**. Selecione uma linha, localize o símbolo ou a seta na imagem e confira cor, estilo, função e caso. Use **Editar linha** para registrar cada mudança e **Excluir** para remover entradas falsas. Mantenha pelo menos uma série.

Por exemplo, nomeie as séries como VC Ensaio e VC Previsão. Use o mesmo caso VC e atribua as funções **Ensaio** e **Previsão** às respectivas séries. Clique em **Confirmar pares e séries**. Se já houver pontos, faça os ajustes individualmente em **Gerir séries**. Para um exemplo preparado ou séries já corretas, clique em **Usar séries**.

<a name="pick"></a>

## Marcar, inserir, ordenar e apagar pontos

Mostre a sobreposição e desbloqueie a série. Em **Dados**, use **Ponto** para adicionar e **Escolher** para selecionar. Amplie com a roda e arraste com o botão direito ou central. As setas movem um pixel e Shift+seta move 0,1 pixel. Use **Aplicar XY** para coordenadas exatas. Selecione o primeiro ponto após uma lacuna e clique em **Dividir**. **Unir** reconecta os trechos.

Na imagem, I insere entre vizinhos, P retoma a marcação e Tab fixa a lupa para um clique duplo. Pressione R e arraste na ordem desejada ou E para apagar. Shift e arrasto vertical ajustam o raio. Esc cancela e Ctrl+Z desfaz. V alterna a exibição. Após confirmar, Ctrl+C copia XY originais, Ctrl+Shift+C inclui detalhes e Ctrl+Alt+C abrange todas as séries com dados do painel.

<a name="auto"></a>

## Reconhecer o C14 e confirmar o rascunho

Carregue C14 e clique em **Ler eixos**. Confira X de 0 a 20% e Y de 0 a 14000 kPa. Clique em **Usar séries**. Na aba **Auto**, revise os oito estilos dos quatro casos. Selecione todas as séries visíveis desbloqueadas ou apenas a atual. Um lote comum aceita até 12 séries.

Se uma amostra da legenda virar um ponto, delimite-a com **Excluir área**. Inicie o reconhecimento e aguarde **Pendente**. Em **Revisar**, use **Outra dúvida** para localizar marcas laranja. Corrija erros e confira picos e extremos mesmo sem aviso. Clique em **Confirmar** e leia qualquer aviso de substituição antes de prosseguir.

<a name="repair"></a>

## Corrigir cruzamentos e refazer trechos

Na aba **Revisar**, percorra os grupos de dúvidas e confira os pontos na imagem. **Revisado** registra a conferência e preserva o aviso original sem mover o ponto. Em **Dados**, arraste um ponto isolado para corrigir sua posição.

Para refazer um trecho, escolha uma curva visível e desbloqueada. Em **Refazer**, clique em um nó correto, indique até 32 pontos guia com Shift+clique e encerre em outro nó correto do mesmo trecho contínuo. Para pontas trocadas, selecione outra curva editável com a mesma função. Use **Trocar** no cruzamento real e confira os dois ramos destacados antes de aplicar.

<a name="sample"></a>

## Reamostrar curvas de previsão

Em **Amostra**, escolha uma previsão confirmada, visível, desbloqueada e com pelo menos dois nós. Defina a quantidade ou o intervalo. Em um trecho monotônico de X=0 a X=20, 101 pontos dão um intervalo de 0,2. Em eixo percentual, são 0,2 ponto percentual. Para trechos quase verticais, use Y. Para laços, tente **Comprimento de arco** em pixels da imagem.

Clique em **Prévia**. Se o desvio em qualquer direção ultrapassar um pixel, reduza o intervalo ou aumente a quantidade. A distância indica a fidelidade ao traçado. A amostragem preserva as extremidades de cada trecho, respeita as lacunas e mantém os dados experimentais. Use **Aplicar** para confirmar ou **Restaurar nós** para voltar aos originais.

<a name="compare"></a>

## Comparar ensaios e previsões

Atribua o mesmo caso às séries de ensaio e de previsão. Em **Comparar**, fixe X para comparar Y ou fixe Y para comparar X. Localize a observação e confira a interseção prevista. A diferença é sempre **previsão menos ensaio**. O cálculo utiliza os nós originais, independentemente da densidade de saída.

Se houver um laço, examine as alternativas em roxo na ordem do traçado e clique em **Usar ramo**. A escolha vale apenas para aquela linha e direção. **Limpar** restaura a seleção automática. Deixe em branco valores fora do intervalo, lacunas e interseções ambíguas. Confira novamente após alterar eixos ou pontos.

<a name="multi"></a>

## Vincular e revisar vários painéis

Na aba **Painel**, crie painéis a partir dos quadros ou una projetos individuais. Experimente 05a e 05b com X comum. Em **Vincular**, associe os casos, confirme unidades e defina A e B. Selecione um nó de A e confira a posição correspondente em B. Veja se há lacunas ou várias interseções perto de uma mudança de direção.

Salve o conjunto. Ctrl+Shift+E exporta o par selecionado. Percorra os pontos na página de revisão local. Em **三列配读**, copie três grandezas por série, como εₐ, q e p′. Confira a grandeza compartilhada e o ramo em **双图配读**. As linhas de mesmo número podem representar instantes diferentes. Repita a associação se mudar algum ponto ou eixo.

<a name="pair"></a>

## Associar dois gráficos pelo mesmo valor de q

Prepare dois projetos confirmados com eixos lineares e pixels originais idênticos. Este procedimento usa q em MPa. O exercício comum 05a usa kPa. Na imagem completa, prepare primeiro B com p′ em MPa ou índice de vazios e adimensional no eixo horizontal e q no vertical. Confirme as trajetórias experimentais, com ao menos dois nós em uma delas. Salve `B.plotpicker`.

Reimporte a mesma imagem e prepare A com εₐ (%) e q (MPa). Confira as setas e a pressão ou o índice de vazios inicial. Confirme e salve A. Pressione Ctrl+Shift+E, selecione B e uma nova pasta de trabalho. B permanece somente para leitura. Em **按 q 配读**, confira os nós vizinhos e a ordem de carregamento, descarregamento e recarga. Preserve o q real de B ao usar estimativas por etapa.

<a name="cu-density"></a>

## Separar curvas CU e adaptar a amostragem

Para ensaios CU de areia de Toyoura com várias curvas da mesma cor, prepare os painéis A e B conforme a associação por q. Confira a ponta de cada seta e siga separadamente os ramos de subida, descida e recarga. Preserve a ordem do traçado em cada caso.

Em **CU自适应取样**, o limite padrão é de 49 nós originais por caso. Revise primeiro as linhas de maior risco e compare a associação estrita por q com a leitura limitada à vizinhança de um pico ou vale. Na varredura ou exportação do par, use `--cu-points` para alterar a quantidade ou `--cu-uniform` para intervalos iguais ao longo do arco.

<a name="cu-active"></a>

## Registrar decisões e lidar com retornos ausentes

Abra `主动复核.html` na saída da varredura. Compare as duas trajetórias completas antes e depois do cruzamento. Registre apenas as escolhas apoiadas pelos traços visíveis. Na nova varredura, informe o arquivo de respostas com `--cu-answers` e mantenha as decisões confirmadas em uma biblioteca com `--cu-library`. Confira cada escolha reaproveitada em outra imagem.

Quando o ramo de retorno estiver oculto ou ausente, compare separadamente as hipóteses de trajetória e a referência de pressão constante. Se a evidência não permitir escolher, deixe p′ em branco na tabela principal. Preserve os casos pendentes para revisão posterior.

<a name="cu-feedback"></a>

## Reavaliar trajetórias, picos e vales

Abra `候选复核.html` na pasta de varredura da imagem e percorra as alternativas com as setas. Examine os dois lados de uma mudança de direção antes de fixar uma referência. Em `折返复核.html`, selecione o caminho de retorno e use `--cu-route` para informar a decisão. Em `峰谷复核.html`, marque os picos e vales e use `--cu-pins`.

Execute novamente em uma pasta nova. Uma decisão local pode alterar a trajetória em uma região maior. Compare as sobreposições antiga e nova, os ramos vizinhos e os nós próximos dos extremos. Ao transferir decisões de outra figura, confirme se os símbolos, as condições e o sentido do percurso continuam compatíveis.

<a name="export"></a>

## Exportar Excel, TXT e DAT

Aplique ou cancele prévias, confirme o rascunho com pelo menos um ponto e salve. A exportação inclui séries ocultas e bloqueadas com dados e respeita a amostragem aplicada às previsões. Ctrl+E cria um XLSX mesmo sem Excel. Edite as leituras, preservando as fórmulas de reconstrução.

Em **Configurações → Colunas Excel**, habilite opcionalmente u (pixels à direita), v (para baixo), método e notas. No C14 padrão, as colunas A/B contêm o ensaio 800, C/D a previsão, E separa os casos e F inicia o seguinte. Confira a imagem incorporada antes de compartilhar.

Em **Arquivo**, TXT gera UTF-8 com BOM, tabulações e cabeçalhos. Importe nomes como texto. DAT usa UTF-8 sem BOM. Ignore linhas iniciadas por #. Cada linha contém X e Y separados por tabulação. Linhas vazias separam trechos. Na escala de 0 a 12%, o extremo vale 12.

<a name="batch"></a>

## Reproduzir uma extração em lote

Abra o PowerShell na pasta de instalação. Estes comandos processam a imagem completa do exemplo, incluindo todos os painéis, e criam uma pasta de saída nova. Confira o XLSX, o rascunho editável e a lista JSON. Na versão 0.3.0, o teste produziu 1.629 candidatos em três planilhas de leitura.

~~~powershell
$out = Join-Path $env:TEMP ("PlotPicker-" + [guid]::NewGuid())
.\plotpicker.cmd documents ".\resources\05_VC_HC_试验与预测.png" -o $out
Get-ChildItem -LiteralPath $out
~~~

Use `whole` para reunir páginas em um rascunho e `scan` para obter `index.json`, `overlay.svg` e `draft.json`. Reabra `.plotdraft` na interface. A varredura visita o primeiro nível de pastas. Para reproduzir escolhas, use a imagem inalterada e um arquivo de seleções de até 256 KiB. Se tiver salvo `practice.plotpicker`, exporte assim.

~~~powershell
.\plotpicker.cmd export ".\practice.plotpicker" -o ".\result.xlsx"
.\plotpicker.cmd scan --help
~~~

<a name="keys"></a>

## Atalhos, período de teste e ativação

Use Alt+F, Alt+E, Alt+V e Alt+H para abrir **Arquivo**, **Editar**, **Exibir** e **Ajuda**. Ctrl+I importa, Ctrl+O abre e Ctrl+S salva. Ctrl+Z desfaz, Ctrl+Y refaz e Esc cancela uma edição ou prévia. Ctrl+Shift+A confere a imagem inteira e Ctrl+Shift+R revisa um trecho. F1 abre o manual. No navegador, Ctrl+F busca e Ctrl+P imprime.

A barra de título mostra os dias restantes do teste de 30 dias ou a situação da licença. Em **Ajuda → Registro e licença**, copie o ID da máquina, siga as instruções e clique em **Ativar**. Mantenha os códigos privados. Após o vencimento, ainda é possível visualizar e salvar. Marcação, criação e confirmação de rascunhos, exportação e processamento pela linha de comando exigem licença válida.

<a name="updates"></a>

## Instalar e atualizar no Windows x64

Na seção Assets da versão no GitHub, baixe o EXE independente ou o ZIP completo. Compare o SHA-256 com o valor publicado para o arquivo escolhido. Em caso de divergência, interrompa a instalação e baixe de novo. Extraia todo o ZIP antes de executar o instalador. Os arquivos automáticos de código-fonte contêm somente documentação pública.

O programa instalado procura atualizações cerca de quatro segundos após iniciar. Para conferir manualmente, abra **Ajuda → Sobre o PlotPicker → Buscar atualizações**. Confira a versão e o tamanho antes de baixar. Salve seu trabalho. Após verificar o manifesto assinado e o resumo do instalador, o programa pede confirmação separada para instalar. Mantenha a pasta de instalação anterior e confira a versão após reiniciar.

<a name="faq"></a>

## Resolver problemas e conferir a entrega

**O clique não adiciona pontos.** Volte a **Dados**, confirme a calibração, mostre a sobreposição, desbloqueie a série e ative **Ponto**. **A exportação está desabilitada.** Aplique as edições, feche as prévias, confirme pelo menos um ponto e conclua o rascunho. Aguarde o fim do processamento.

**O Excel não abriu.** Localize o XLSX no caminho informado e use Abrir com para escolher Excel ou WPS. Se o destino estiver ocupado, feche a pasta de trabalho ou salve com outro nome.

**A contagem diverge.** Confira o painel, o lado do eixo, a amostragem aplicada e as divisões. Antes de compartilhar, compare o primeiro e o último ponto, os máximos e os mínimos com o original. Guarde o projeto junto aos dados exportados.
