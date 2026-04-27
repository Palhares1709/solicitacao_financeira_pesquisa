function abrirPesquisa() {
  var html = HtmlService.createTemplateFromFile('Pesquisa')
      .evaluate()
      .setTitle('Consulta de Devedores - Palhares')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  SpreadsheetApp.getUi().showModalDialog(html, 'Pesquisa de Pendências');
}

function buscarDevedor(nome, d1, d2) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName("Lancamentos"); 
  const dados = aba.getDataRange().getValues();
  
  const inicio = new Date(d1 + "T00:00:00");
  const fim = new Date(d2 + "T23:59:59");
  
  let totalDevido = 0;
  let listaItens = [];

  for (let i = 1; i < dados.length; i++) {
    let nomePlanilha = dados[i][1];  // Coluna B: Nome
    let descricao = dados[i][2];     // Coluna C: Descrição
    let valor = dados[i][5];         // Coluna F: Valor R$
    let status = dados[i][7];        // Coluna H: Status
    let vencimento = new Date(dados[i][8]); // Coluna I: Vencimento

    if (nomePlanilha === nome && status === "Aberto" && vencimento >= inicio && vencimento <= fim) {
      totalDevido += parseFloat(valor) || 0;
      listaItens.push({
        data: Utilities.formatDate(vencimento, "GMT-3", "dd/MM/yyyy"),
        desc: descricao,
        valor: valor.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
      });
    }
  }

  return {
    encontrou: totalDevido > 0,
    total: totalDevido.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
    itens: listaItens
  };
}
