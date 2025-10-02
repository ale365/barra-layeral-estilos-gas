// este e um teste para atualização do app script
var estilos_sheet = PropertiesService.getDocumentProperties();

function onOpen() 
{
  SpreadsheetApp.getUi().createMenu('Mais Menu')
  .addItem('Mostrar Barra Lateral', 'mostraBarraLateral')
  .addToUi();
}

function mostraBarraLateral()
{
  var barra = HtmlService.createTemplateFromFile('BarraLateral')
  .evaluate()
  .setTitle('Barra Lateral Aula');
  SpreadsheetApp.getUi().showSidebar(barra);
}

function aplicarEstilo(estilo)
{
  var folhaAtual = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var celulas = folhaAtual.getActiveRange();

  celulas.setFontColor(estilos_sheet.getProperty('corLetra'+estilo));
  celulas.setBackground(estilos_sheet.getProperty('corFundo'+estilo));
  celulas.setFontSize(estilos_sheet.getProperty('fontSize'+estilo));
  celulas.setFontWeight(estilos_sheet,getProperty('fontWeight'+estilo));
};

function salvarEstilo(estilo)
{
  var celula = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getActiveCell();
  var corFonteObj = celula.getFontColorObject();

  // Converte para string no formato HEX
  var corFonte = corFonteObj ? corFonteObj.asRgbColor().asHexString() : '#000000'; // Ex: "#ff0000"
  
  estilos_sheet.setProperty('corLetra'+estilo, corFonte);
  estilos_sheet.setProperty('corFundo'+estilo, celula.getBackground());
  estilos_sheet.setProperty('fontSize'+estilo, celula.getFontSize() + '');
    // Salva se está negrito: "bold" ou "normal"
  estilos_sheet.setProperty('fontWeight'+estilo, celula.getFontWeight());

  return{
    corFundo: estilos_sheet.getProperty('corFundo'+estilo),
    corLetra: estilos_sheet.getProperty('corLetra'+estilo),
    tamanhoLetra: estilos_sheet.getProperty('fontSize'+estilo),
    fontWeight: estilos_sheet.getProperty('fontWeight'+estilo)
  };
}

function carregarEstilos()
{
  return estilos_sheet.getProperties();
}

function apagarEstilos()
{
  SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getActiveRange().clear({formatOnly: true});
}

function apagarTudo()
{
  SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getActiveRange().clear();
}
