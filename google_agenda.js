/**
 * Cria o menu personalizado quando a planilha é aberta.
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Google Agenda & Tarefas')
      .addItem('Processar Planilha (Criar)', 'processarCriacao')
      .addSeparator()
      .addItem('Coletar Tudo (Importar)', 'coletarEventosETarefas')
      .addToUi();
}

/**
 * Função para criar Eventos ou Tarefas.
 * Layout esperado na aba "Criar Eventos":
 * A:Título | B:Início | C:Fim | D:Descrição | E:Convidados | F:Cor | G:Tipo (Evento/Tarefa) | H:Status
 */
function processarCriacao() {
  var aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Criar Eventos');
  if (!aba) { SpreadsheetApp.getUi().alert('Crie uma aba chamada "Criar Eventos"'); return; }
  
  var dados = aba.getDataRange().getValues();
  var agenda = CalendarApp.getDefaultCalendar();
  
  for (var i = 1; i < dados.length; i++) {
    var linha = dados[i];
    
    // Pula se título vazio ou se já estiver "Criado"
    if (!linha[0] || linha[7] === "Criado") continue;

    var tipo = linha[6] ? linha[6].toString().toLowerCase() : "evento";

    try {
      if (tipo === "tarefa") {
        // --- CRIAÇÃO DE TAREFA ---
        var tarefa = {
          title: linha[0],
          notes: linha[3],
          due: new Date(linha[1]).toISOString() // Tarefas usam apenas data de vencimento
        };
        Tasks.Tasks.insert(tarefa, "@default");
        
      } else {
        // --- CRIAÇÃO DE EVENTO ---
        var evento = agenda.createEvent(linha[0], new Date(linha[1]), new Date(linha[2]), {
          description: linha[3],
          guests: linha[4],
          sendInvites: true
        });
        if (linha[5]) evento.setColor(linha[5].toString());
      }

      // Escreve "Criado" na Coluna H (índice 7)
      aba.getRange(i + 1, 8).setValue("Criado");
      
    } catch (e) {
      aba.getRange(i + 1, 8).setValue("Erro: " + e.message);
    }
  }
  SpreadsheetApp.getUi().alert('Processamento concluído!');
}

/**
 * Função para Coletar eventos e tarefas solicitando período.
 * Layout na aba "Buscar Eventos":
 * A:Título | B:Início | C:Fim | D:Descrição | E:Tipo | F:Convidados | G:Cor | H:Status
 */
function coletarEventosETarefas() {
  var ui = SpreadsheetApp.getUi();
  var aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Buscar Eventos');
  
  if (!aba) {
    ui.alert('Erro: A aba "Buscar Eventos" não foi encontrada.');
    return;
  }

  var respostaInicio = Browser.inputBox('Coletar', 'DATA DE INÍCIO (ex: 2024-01-01):', Browser.Buttons.OK_CANCEL);
  if (respostaInicio == 'cancel' || respostaInicio == "") return;

  var respostaFim = Browser.inputBox('Coletar', 'DATA DE FIM (ex: 2024-01-31):', Browser.Buttons.OK_CANCEL);
  if (respostaFim == 'cancel' || respostaFim == "") return;

  try {
    var dataInicio = new Date(respostaInicio);
    var dataFim = new Date(respostaFim);
    dataFim.setHours(23, 59, 59);

    // 1. Coletar EVENTOS
    var eventos = CalendarApp.getDefaultCalendar().getEvents(dataInicio, dataFim);
    eventos.forEach(ev => {
      aba.appendRow([
        ev.getTitle(), 
        ev.getStartTime(), 
        ev.getEndTime(), 
        ev.getDescription(), 
        "Evento", // Coluna E: Tipo
        ev.getGuestList().map(g => g.getEmail()).join(", "), 
        ev.getColor(), 
        "Importado"
      ]);
    });

    // 2. Coletar TAREFAS
    // Nota: A API de Tasks não filtra por data nativamente na busca simples, filtramos no loop.
    var taskLists = Tasks.Tasklists.list();
    if (taskLists.items) {
      taskLists.items.forEach(list => {
        var tasks = Tasks.Tasks.list(list.id);
        if (tasks.items) {
          tasks.items.forEach(t => {
            if (t.due) {
              var dataTarefa = new Date(t.due);
              if (dataTarefa >= dataInicio && dataTarefa <= dataFim) {
                aba.appendRow([
                  t.title, 
                  dataTarefa, 
                  "-", // Tarefa não tem data de fim
                  t.notes || "", 
                  "Tarefa", // Coluna E: Tipo
                  "", // Sem convidados
                  "", // Sem cor
                  "Importado"
                ]);
              }
            }
          });
        }
      });
    }
    
    ui.alert('Sucesso! Eventos e Tarefas coletados.');

  } catch (e) {
    ui.alert('Erro: ' + e.message);
  }
}