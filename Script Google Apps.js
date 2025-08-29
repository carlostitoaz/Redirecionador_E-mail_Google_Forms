// ID da planilha vinculada ao formulário
var planilhaId = "ID-PLANILHA-AQUI";

function enviarEmail(e) {
  // Se for teste manual, cria respostas fictícias
  if (!e) {
    e = { values: ["Resposta teste 1", "Resposta teste 2"] };
  }

  // E-mails de destino (pode ter mais de um, separados por vírgula)
  var emails = "teste1@teste.com.br, teste2@teste.com.br";

  // Abre a planilha e pega os títulos das perguntas
  var planilha = SpreadsheetApp.openById(planilhaId);
  var aba = planilha.getSheets()[0];
  var perguntas = aba.getRange(1, 1, 1, aba.getLastColumn()).getValues()[0];

  // Corpo em HTML
  var corpo = `
    <div style="font-family: Arial, sans-serif;">
      <h2 style="color:#333;">Novo Pedido de Itens de Cozinha Recebido</h2>
      <p>Um novo pedido foi enviado através do formulário:</p>
      <ul>
  `;

  for (var i = 0; i < e.values.length; i++) {
    var pergunta = perguntas[i] ? perguntas[i] : "Pergunta " + (i + 1);
    corpo += `<li><b>${pergunta}:</b> ${e.values[i]}</li>`;
  }

  corpo += `
      </ul>
      <p style="font-size:12px; color:#888;">Mensagem automática - não responder</p>
    </div>
  `;

  var assunto = "Novo Pedido Itens de Cozinha";

  // Envia o e-mail com HTML
  MailApp.sendEmail({
    to: emails,
    subject: assunto,
    htmlBody: corpo
  });
}

// Cria o gatilho baseado na PLANILHA (não no formulário)
function criarGatilho() {
  var planilha = SpreadsheetApp.openById(planilhaId);
  ScriptApp.newTrigger("enviarEmail")
           .forSpreadsheet(planilha)
           .onFormSubmit()
           .create();
}

// Função de teste manual
function testeEnviarEmail() {
  enviarEmail();
}
