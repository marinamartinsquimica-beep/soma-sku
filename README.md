# Soma SKU — Sala de Ovos
Aplicativo estático para GitHub Pages (HTML, CSS e JavaScript). Não depende de servidor, API, conta, CDN ou instalação. A planilha permanece no navegador.

## Uso
1. Abra index.html em um navegador atualizado ou acesse o endereço GitHub Pages.
2. Selecione a planilha Excel .xlsx no mesmo layout do arquivo modelo.
3. Clique em **Gerar planilha com somas**.
4. Confira os SKUs e total geral e clique em **Baixar Excel**.

O arquivo de saída recebe o sufixo _soma_sku.xlsx. A planilha de entrada não é sobrescrita. A aba Resumo recebe uma linha cinza #D9D9D9 acima de cada grupo de SKU; a coluna Qtd. Cxs usa SUM e o total geral referencia somente os subtotais. As linhas de detalhe são preservadas e deslocadas. As outras abas não são modificadas. Subtotais já aplicados não são duplicados.

## GitHub Pages
Crie um repositório novo (por exemplo, soma-sku), envie o conteúdo desta pasta à raiz do repositório. Em Settings > Pages, escolha Deploy from a branch, branch main, / (root). Abra o endereço oferecido pelo GitHub. Nenhuma planilha deve ser enviada ao repositório.

## Escopo
- Formato .xlsx, aba Resumo, cabeçalhos Cód.Item, Item, Postura Máxima e Qtd. Cxs.
- Os SKUs devem estar agrupados em linhas consecutivas; quantidade de caixas deve ser inteira não negativa.
- A rotina Office.js recebida foi adaptada para uso fora do Excel. A aplicação oferece a mesma lógica para o layout modelo.
- Planilhas com tabelas, células mescladas ou estruturas complexas na aba Resumo, fórmulas nos detalhes, ou dependências entre outras abas e Resumo podem ser bloqueadas preventivamente.
- A soma é gravada como fórmula Excel com valor em cache e marcada para recálculo na abertura.
- Arquivos protegidos e ZIP64 não são suportados. Limites: 60 MB de entrada e 300 MB descompactados.
