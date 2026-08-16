/**
 * BACKEND DO APP DE MÁQUINAS
 * ---------------------------------------------------------
 * Como instalar:
 * 1. Crie uma Planilha Google nova.
 * 2. Renomeie a primeira aba para exatamente:  Maquinas
 * 3. Na linha 1, cole estes cabeçalhos (uma coluna cada, na ordem):
 *    id | tag | name | type | status | address | lat | lng | lastUpdate | photoUrl | photoInitials | photoColor | horimetro | pesoTon | dataHorimetro
 * 4. Menu Extensões > Apps Script.
 * 5. Apague o conteúdo padrão de Code.gs e cole este arquivo inteiro.
 * 6. Clique em "Implantar" > "Nova implantação" > tipo "App da Web".
 *    - Executar como: Eu (seu usuário)
 *    - Quem pode acessar: Qualquer pessoa
 * 7. Copie a URL gerada (termina em /exec) e cole em config.js no front-end.
 *
 * Sem controle de login nesta versão — acesso livre para quem tiver o link.
 * ---------------------------------------------------------
 */

const SHEET_NAME = "Maquinas";
const MAINTENANCE_SHEET_NAME = "Manutencoes";
const PHOTOS_FOLDER_NAME = "Fotos Maquinas App";
const PALETTE = ["#d4a35a", "#3a6ea5", "#c23b3b", "#e0a300", "#5aa06c", "#8a5ac2"];

// E-mails que recebem aviso de novo ticket de manutenção.
const MAINTENANCE_CONTACTS = ["engenharia15@comdarpe.com.br"];

// ---------- entrypoints ----------

function doGet(e) {
  const action = (e.parameter.action || "list").toLowerCase();

  if (action === "checkin" || action === "field-checkin") {
    return checkinPage_(e.parameter.id);
  }
  if (action === "update-location") {
    return updateLocationAndRespond_(e.parameter);
  }
  if (action === "field-menu") {
    return fieldMenuPage_(e.parameter.id);
  }
  if (action === "field-abastecimento") {
    return fieldAbastecimentoPage_(e.parameter.id);
  }
  if (action === "field-horimetro") {
    return fieldHorimetroPage_(e.parameter.id);
  }
  if (action === "field-manutencao") {
    return fieldManutencaoPage_(e.parameter.id);
  }
  if (action === "list-tickets") {
    return listTicketsResponse_(e.parameter.machineId, e.parameter.callback);
  }
  if (action === "list") {
    return listResponse_(e.parameter.callback);
  }
  return jsonResponse_({ error: "ação desconhecida" });
}

function doPost(e) {
  let body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonResponse_({ error: "corpo inválido" });
  }

  if (body.action === "create-ticket") {
    return jsonResponse_(createTicket_(body));
  }
  if (body.action === "save-abastecimento") {
    return jsonResponse_(saveAbastecimento_(body));
  }
  if (body.action === "save-horimetro-reading") {
    return jsonResponse_(saveHorimetroReading_(body));
  }
  if (body.action === "create") {
    return jsonResponse_(createMachine_(body));
  }
  if (body.action === "update") {
    return jsonResponse_(updateMachine_(body));
  }
  if (body.action === "update-status") {
    return jsonResponse_(updateStatus_(body));
  }
  return jsonResponse_({ error: "ação desconhecida" });
}

// ---------- tickets de manutenção ----------

const TICKET_HEADERS = [
  "id", "machineId", "machineName", "machineTag", "horimetro",
  "tipo", "descricao", "fotos", "status", "dataAbertura", "responsavel",
];

function getMaintenanceSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(MAINTENANCE_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(MAINTENANCE_SHEET_NAME);
    sheet.appendRow(TICKET_HEADERS);
  }
  return sheet;
}

function nextTicketId_(sheet) {
  const lastRow = sheet.getLastRow();
  return "TCK-" + String(lastRow).padStart(4, "0");
}

function rowToTicket_(r) {
  const obj = {};
  TICKET_HEADERS.forEach((h, i) => (obj[h] = r[i]));
  obj.horimetro = Number(obj.horimetro) || 0;
  obj.fotos = obj.fotos ? String(obj.fotos).split(",").filter(Boolean) : [];
  if (obj.dataAbertura instanceof Date) {
    obj.dataAbertura = Utilities.formatDate(obj.dataAbertura, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
  }
  return obj;
}

function createTicket_(body) {
  const sheet = getMaintenanceSheet_();
  const id = nextTicketId_(sheet);

  const photoUrls = [];
  if (body.photos && body.photos.length) {
    body.photos.forEach((p, i) => {
      try {
        const url = uploadPhoto_(p.base64, p.mimeType || "image/jpeg", id + "-" + (i + 1) + ".jpg");
        photoUrls.push(url);
      } catch (err) {
        // se uma foto falhar, continua salvando o ticket com as demais
      }
    });
  }

  const row = [
    id,
    body.machineId || "",
    body.machineName || "",
    body.machineTag || "",
    body.horimetro || 0,
    body.tipo || "Corretiva",
    body.descricao || "",
    photoUrls.join(","),
    "Aberto",
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss"),
    body.responsavel || "",
  ];

  sheet.appendRow(row);
  const ticket = rowToTicket_(row);
  sendTicketEmail_(ticket);

  return { success: true, ticket: ticket };
}

function listTickets_(machineId) {
  const sheet = getMaintenanceSheet_();
  const values = sheet.getDataRange().getValues();
  let tickets = values.slice(1).filter((r) => r[0]).map((r) => rowToTicket_(r));
  if (machineId) tickets = tickets.filter((t) => t.machineId === machineId);
  return tickets.reverse(); // mais recentes primeiro
}

function listTicketsResponse_(machineId, callback) {
  return jsonpOrJson_({ tickets: listTickets_(machineId) }, callback);
}

function sendTicketEmail_(ticket) {
  if (!MAINTENANCE_CONTACTS || !MAINTENANCE_CONTACTS.length) return;

  const subject = "Novo ticket de manutenção - " + ticket.machineName + " (" + ticket.machineTag + ")";
  const lines = [
    "Novo chamado de manutenção registrado no app de máquinas.",
    "",
    "Máquina: " + ticket.machineName,
    "TAG: " + ticket.machineTag,
    "Horímetro: " + ticket.horimetro + " h",
    "Tipo: " + ticket.tipo,
    "Descrição: " + (ticket.descricao || "(sem descrição)"),
    "Aberto em: " + ticket.dataAbertura,
    "Responsável: " + (ticket.responsavel || "não informado"),
  ];
  if (ticket.fotos.length) {
    lines.push("");
    lines.push("Fotos:");
    ticket.fotos.forEach((url) => lines.push(url));
  }

  MAINTENANCE_CONTACTS.forEach((email) => {
    try {
      MailApp.sendEmail({ to: email, subject: subject, body: lines.join("\n") });
    } catch (err) {
      // ignora falha de envio pra um contato específico e segue tentando os demais
    }
  });
}

// ---------- sheet helpers ----------

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("Aba '" + SHEET_NAME + "' não encontrada.");
  return sheet;
}

const HEADERS = [
  "id", "tag", "name", "type", "status", "address",
  "lat", "lng", "lastUpdate", "photoUrl", "photoInitials", "photoColor",
  "horimetro", "pesoTon", "dataHorimetro", "marca",
  "ultimoAbastecimentoLitros", "ultimoAbastecimentoTipo", "ultimoAbastecimentoData",
];

function listMachines_() {
  const sheet = getSheet_();
  const values = sheet.getDataRange().getValues();
  const rows = values.slice(1); // remove cabeçalho
  return rows
    .filter((r) => r[0]) // ignora linhas vazias
    .map((r) => rowToMachine_(r));
}

function rowToMachine_(r) {
  const obj = {};
  HEADERS.forEach((h, i) => (obj[h] = r[i]));
  obj.lat = Number(obj.lat);
  obj.lng = Number(obj.lng);
  obj.horimetro = Number(obj.horimetro) || 0;
  obj.pesoTon = Number(obj.pesoTon) || 0;
  if (obj.dataHorimetro instanceof Date) {
    obj.dataHorimetro = Utilities.formatDate(obj.dataHorimetro, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  if (obj.lastUpdate instanceof Date) {
    obj.lastUpdate = Utilities.formatDate(obj.lastUpdate, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  obj.ultimoAbastecimentoLitros = Number(obj.ultimoAbastecimentoLitros) || 0;
  if (obj.ultimoAbastecimentoData instanceof Date) {
    obj.ultimoAbastecimentoData = Utilities.formatDate(obj.ultimoAbastecimentoData, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return obj;
}

function findRowIndexById_(sheet, id) {
  const ids = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 0), 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (ids[i][0] === id) return i + 2; // +2: cabeçalho + índice base 1
  }
  return -1;
}

function nextId_(sheet) {
  const lastRow = sheet.getLastRow();
  const n = lastRow;
  return "MAQ-" + String(n).padStart(3, "0");
}

function initialsFrom_(name) {
  return name
    .split(" ")
    .slice(0, 2)
    .map((w) => w[0])
    .join("")
    .toUpperCase();
}

function colorFor_(name) {
  let hash = 0;
  for (let i = 0; i < name.length; i++) hash = name.charCodeAt(i) + ((hash << 5) - hash);
  return PALETTE[Math.abs(hash) % PALETTE.length];
}

// ---------- create / update ----------

function createMachine_(body) {
  const sheet = getSheet_();
  const id = nextId_(sheet);

  let photoUrl = "";
  if (body.photoBase64) {
    photoUrl = uploadPhoto_(body.photoBase64, body.photoMimeType || "image/jpeg", id + ".jpg");
  }

  const row = [
    id,
    body.tag || "",
    body.name || "",
    body.type || "",
    "operando",
    body.address || "Localização não informada",
    body.lat || "",
    body.lng || "",
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd"),
    photoUrl,
    initialsFrom_(body.name || "??"),
    colorFor_(body.name || id),
    body.horimetro || 0,
    body.pesoTon || 0,
    body.dataHorimetro || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd"),
    body.marca || "",
  ];

  sheet.appendRow(row);
  return { success: true, machine: rowToMachine_(row) };
}

function updateMachine_(body) {
  const sheet = getSheet_();
  const rowIndex = findRowIndexById_(sheet, body.id);
  if (rowIndex === -1) return { error: "máquina não encontrada" };

  const textFields = ["tag", "name", "type", "address", "status", "marca"];
  textFields.forEach((field) => {
    if (body[field] !== undefined && body[field] !== "") {
      sheet.getRange(rowIndex, HEADERS.indexOf(field) + 1).setValue(body[field]);
    }
  });

  if (body.lat !== undefined && body.lat !== "") {
    sheet.getRange(rowIndex, HEADERS.indexOf("lat") + 1).setValue(Number(body.lat));
  }
  if (body.lng !== undefined && body.lng !== "") {
    sheet.getRange(rowIndex, HEADERS.indexOf("lng") + 1).setValue(Number(body.lng));
  }
  if (body.horimetro !== undefined && body.horimetro !== "") {
    sheet.getRange(rowIndex, HEADERS.indexOf("horimetro") + 1).setValue(Number(body.horimetro));
  }
  if (body.pesoTon !== undefined && body.pesoTon !== "") {
    sheet.getRange(rowIndex, HEADERS.indexOf("pesoTon") + 1).setValue(Number(body.pesoTon));
  }
  if (body.dataHorimetro !== undefined && body.dataHorimetro !== "") {
    sheet.getRange(rowIndex, HEADERS.indexOf("dataHorimetro") + 1).setValue(body.dataHorimetro);
  }

  if (body.name) {
    sheet.getRange(rowIndex, HEADERS.indexOf("photoInitials") + 1).setValue(initialsFrom_(body.name));
  }

  if (body.photoBase64) {
    const photoUrl = uploadPhoto_(body.photoBase64, body.photoMimeType || "image/jpeg", body.id + ".jpg");
    sheet.getRange(rowIndex, HEADERS.indexOf("photoUrl") + 1).setValue(photoUrl);
  }

  sheet.getRange(rowIndex, HEADERS.indexOf("lastUpdate") + 1).setValue(
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd")
  );

  return { success: true };
}

function updateStatus_(body) {
  const sheet = getSheet_();
  const rowIndex = findRowIndexById_(sheet, body.id);
  if (rowIndex === -1) return { error: "máquina não encontrada" };
  sheet.getRange(rowIndex, HEADERS.indexOf("status") + 1).setValue(body.status);
  return { success: true };
}

function uploadPhoto_(base64Data, mimeType, fileName) {
  let folder = null;
  const folders = DriveApp.getFoldersByName(PHOTOS_FOLDER_NAME);
  folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(PHOTOS_FOLDER_NAME);

  const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType, fileName);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return "https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w200";
}

// ---------- menu de ações via QR (abastecimento, horímetro, check-in, manutenção) ----------

function pageShell_(title, bodyHtml, extraStyle) {
  return `
    <!doctype html><html><head><meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <style>
      * { box-sizing: border-box; }
      body{font-family:-apple-system,Segoe UI,Roboto,sans-serif;background:#0b0b0e;color:#f2f2f4;
           margin:0;padding:20px;min-height:100vh;}
      .card{max-width:420px;margin:0 auto;}
      h1{font-size:19px;margin-bottom:4px;}
      .sub{color:#9a9aa5;font-size:13px;margin-bottom:20px;}
      .tag-badge{display:inline-block;background:#1a1a1e;border:1px solid #26262e;color:#f97316;
                 font-weight:700;font-size:13px;padding:6px 12px;border-radius:20px;margin-bottom:18px;}
      .menu-btn{display:flex;align-items:center;gap:12px;width:100%;background:#16161b;
                border:1px solid #26262e;color:#f2f2f4;border-radius:12px;padding:16px;
                font-size:15px;font-weight:600;margin-bottom:10px;cursor:pointer;text-decoration:none;}
      .menu-btn .ic{width:34px;height:34px;border-radius:8px;display:flex;align-items:center;
                     justify-content:center;font-size:17px;flex-shrink:0;}
      input, select, textarea{width:100%;background:#16161b;border:1px solid #26262e;color:#f2f2f4;
             border-radius:10px;padding:12px;font-size:14px;margin-bottom:12px;font-family:inherit;}
      textarea{resize:vertical;}
      label.radio{display:flex;align-items:center;gap:8px;background:#16161b;border:1px solid #26262e;
             border-radius:10px;padding:12px;margin-bottom:10px;font-size:14px;cursor:pointer;}
      button.primary{background:#f97316;color:#1a0f00;border:none;border-radius:12px;padding:14px 22px;
             font-weight:700;font-size:15px;cursor:pointer;width:100%;}
      #status{margin-top:14px;font-size:13px;color:#9a9aa5;text-align:center;}
      .charcount{color:#6b6b75;font-size:11px;text-align:right;margin-top:-8px;margin-bottom:12px;}
      ${extraStyle || ""}
    </style></head>
    <body><div class="card">${bodyHtml}</div></body></html>`;
}

function fieldMenuPage_(id) {
  const sheet = getSheet_();
  const rowIndex = findRowIndexById_(sheet, id);
  if (rowIndex === -1) return HtmlService.createHtmlOutput("<h2>Máquina não encontrada.</h2>");
  const machine = rowToMachine_(sheet.getRange(rowIndex, 1, 1, HEADERS.length).getValues()[0]);
  const scriptUrl = ScriptApp.getService().getUrl();

  const body = `
    <h1>${machine.name || machine.type}</h1>
    <div class="sub">${machine.type}</div>
    <div class="tag-badge">TAG ${machine.tag}</div>

    <a class="menu-btn" href="${scriptUrl}?action=field-abastecimento&id=${id}">
      <span class="ic" style="background:#3a6ea533;">⛽</span> Abastecimento
    </a>
    <a class="menu-btn" href="${scriptUrl}?action=field-horimetro&id=${id}">
      <span class="ic" style="background:#f9731633;">⏱️</span> Horímetro
    </a>
    <a class="menu-btn" href="${scriptUrl}?action=field-checkin&id=${id}">
      <span class="ic" style="background:#22c55e33;">📍</span> Check-in de localização
    </a>
    <a class="menu-btn" href="${scriptUrl}?action=field-manutencao&id=${id}">
      <span class="ic" style="background:#eab30833;">🔧</span> Manutenção
    </a>
  `;
  return HtmlService.createHtmlOutput(pageShell_("Ações", body));
}

function fieldAbastecimentoPage_(id) {
  const sheet = getSheet_();
  const rowIndex = findRowIndexById_(sheet, id);
  if (rowIndex === -1) return HtmlService.createHtmlOutput("<h2>Máquina não encontrada.</h2>");
  const machine = rowToMachine_(sheet.getRange(rowIndex, 1, 1, HEADERS.length).getValues()[0]);
  const scriptUrl = ScriptApp.getService().getUrl();

  const body = `
    <h1>Abastecimento</h1>
    <div class="sub">${machine.name || machine.type} · TAG ${machine.tag}</div>

    <input id="litros" type="number" step="0.1" min="0" placeholder="Litros abastecidos" />
    <label class="radio"><input type="radio" name="tipo" value="S10" checked /> Diesel S10</label>
    <label class="radio"><input type="radio" name="tipo" value="S500" /> Diesel S500</label>

    <button class="primary" onclick="enviar()">Salvar abastecimento</button>
    <div id="status"></div>
    <script>
      function enviar() {
        var litros = document.getElementById('litros').value;
        var tipo = document.querySelector('input[name="tipo"]:checked').value;
        if (!litros || Number(litros) <= 0) {
          document.getElementById('status').textContent = 'Informe a quantidade de litros.';
          return;
        }
        document.getElementById('status').textContent = 'Salvando...';
        fetch("${scriptUrl}", {
          method: "POST",
          headers: { "Content-Type": "text/plain;charset=utf-8" },
          body: JSON.stringify({ action: "save-abastecimento", machineId: "${id}", litros: litros, tipoCombustivel: tipo })
        }).then(r => r.json()).then(function(res) {
          if (res.success) {
            document.querySelector('.card').innerHTML =
              '<h1 style="color:#22c55e">Abastecimento registrado ✓</h1><p class="sub">' + litros + ' L de ' + tipo + ' registrados. Pode fechar esta página.</p>';
          } else {
            document.getElementById('status').textContent = 'Erro ao salvar. Tente novamente.';
          }
        }).catch(function() {
          document.getElementById('status').textContent = 'Erro de conexão. Tente novamente.';
        });
      }
    </script>
  `;
  return HtmlService.createHtmlOutput(pageShell_("Abastecimento", body));
}

function fieldHorimetroPage_(id) {
  const sheet = getSheet_();
  const rowIndex = findRowIndexById_(sheet, id);
  if (rowIndex === -1) return HtmlService.createHtmlOutput("<h2>Máquina não encontrada.</h2>");
  const machine = rowToMachine_(sheet.getRange(rowIndex, 1, 1, HEADERS.length).getValues()[0]);
  const scriptUrl = ScriptApp.getService().getUrl();

  const body = `
    <h1>Atualizar horímetro</h1>
    <div class="sub">${machine.name || machine.type} · TAG ${machine.tag}</div>
    <div class="sub">Horímetro atual: ${(machine.horimetro || 0).toLocaleString("pt-BR")} h</div>

    <input id="horas" type="number" step="0.1" min="0" placeholder="Novo horímetro (horas)" />

    <button class="primary" onclick="enviar()">Salvar horímetro</button>
    <div id="status"></div>
    <script>
      function enviar() {
        var horas = document.getElementById('horas').value;
        if (!horas || Number(horas) <= 0) {
          document.getElementById('status').textContent = 'Informe o horímetro atual.';
          return;
        }
        document.getElementById('status').textContent = 'Salvando...';
        fetch("${scriptUrl}", {
          method: "POST",
          headers: { "Content-Type": "text/plain;charset=utf-8" },
          body: JSON.stringify({ action: "save-horimetro-reading", machineId: "${id}", horas: horas })
        }).then(r => r.json()).then(function(res) {
          if (res.success) {
            document.querySelector('.card').innerHTML =
              '<h1 style="color:#22c55e">Horímetro atualizado ✓</h1><p class="sub">Novo valor: ' + horas + ' h. Pode fechar esta página.</p>';
          } else {
            document.getElementById('status').textContent = 'Erro ao salvar. Tente novamente.';
          }
        }).catch(function() {
          document.getElementById('status').textContent = 'Erro de conexão. Tente novamente.';
        });
      }
    </script>
  `;
  return HtmlService.createHtmlOutput(pageShell_("Horímetro", body));
}

function fieldManutencaoPage_(id) {
  const sheet = getSheet_();
  const rowIndex = findRowIndexById_(sheet, id);
  if (rowIndex === -1) return HtmlService.createHtmlOutput("<h2>Máquina não encontrada.</h2>");
  const machine = rowToMachine_(sheet.getRange(rowIndex, 1, 1, HEADERS.length).getValues()[0]);
  const scriptUrl = ScriptApp.getService().getUrl();

  const body = `
    <h1>Ticket de manutenção</h1>
    <div class="sub">${machine.name || machine.type} · TAG ${machine.tag}</div>

    <input id="horimetro" type="number" step="0.1" min="0" placeholder="Horímetro atual" value="${machine.horimetro || ""}" />
    <textarea id="descricao" rows="5" maxlength="500" placeholder="Descreva o problema (até 500 caracteres)" oninput="updateCount()"></textarea>
    <div class="charcount"><span id="count">0</span>/500</div>
    <input id="fotos" type="file" accept="image/*" multiple />

    <button class="primary" onclick="enviar()">Enviar</button>
    <div id="status"></div>
    <script>
      function updateCount() {
        document.getElementById('count').textContent = document.getElementById('descricao').value.length;
      }
      function fileToBase64(file) {
        return new Promise(function(resolve, reject) {
          var reader = new FileReader();
          reader.onload = function() { resolve(reader.result.split(",")[1]); };
          reader.onerror = reject;
          reader.readAsDataURL(file);
        });
      }
      async function enviar() {
        var horimetro = document.getElementById('horimetro').value;
        var descricao = document.getElementById('descricao').value.trim();
        var files = Array.from(document.getElementById('fotos').files || []);
        if (!descricao) {
          document.getElementById('status').textContent = 'Descreva o problema.';
          return;
        }
        document.getElementById('status').textContent = 'Enviando...';
        try {
          var photos = [];
          for (var i = 0; i < files.length; i++) {
            var b64 = await fileToBase64(files[i]);
            photos.push({ base64: b64, mimeType: files[i].type });
          }
          var res = await fetch("${scriptUrl}", {
            method: "POST",
            headers: { "Content-Type": "text/plain;charset=utf-8" },
            body: JSON.stringify({
              action: "create-ticket", machineId: "${id}", machineName: "${machine.name || ''}",
              machineTag: "${machine.tag}", horimetro: horimetro, tipo: "Corretiva",
              descricao: descricao, photos: photos
            })
          }).then(function(r) { return r.json(); });
          if (res.success) {
            document.querySelector('.card').innerHTML =
              '<h1 style="color:#22c55e">Ticket enviado ✓</h1><p class="sub">A equipe de engenharia foi notificada por e-mail. Pode fechar esta página.</p>';
          } else {
            document.getElementById('status').textContent = 'Erro ao enviar. Tente novamente.';
          }
        } catch (err) {
          document.getElementById('status').textContent = 'Erro de conexão. Tente novamente.';
        }
      }
    </script>
  `;
  return HtmlService.createHtmlOutput(pageShell_("Manutenção", body));
}

// ---------- registros de abastecimento e horímetro (com histórico) ----------

const FUEL_HEADERS = ["id", "machineId", "machineTag", "litros", "tipoCombustivel", "data"];
const HORIMETRO_LOG_HEADERS = ["id", "machineId", "machineTag", "horas", "data"];

function getFuelSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Abastecimentos");
  if (!sheet) {
    sheet = ss.insertSheet("Abastecimentos");
    sheet.appendRow(FUEL_HEADERS);
  }
  return sheet;
}

function getHorimetroLogSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("HorimetroLog");
  if (!sheet) {
    sheet = ss.insertSheet("HorimetroLog");
    sheet.appendRow(HORIMETRO_LOG_HEADERS);
  }
  return sheet;
}

function saveAbastecimento_(body) {
  const fuelSheet = getFuelSheet_();
  const machSheet = getSheet_();
  const rowIndex = findRowIndexById_(machSheet, body.machineId);
  if (rowIndex === -1) return { error: "máquina não encontrada" };

  const tag = machSheet.getRange(rowIndex, HEADERS.indexOf("tag") + 1).getValue();
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  const id = "ABS-" + String(fuelSheet.getLastRow()).padStart(4, "0");

  fuelSheet.appendRow([id, body.machineId, tag, Number(body.litros) || 0, body.tipoCombustivel || "", today]);

  // atualiza o cache de "ultimo abastecimento" na planilha principal, pra tela mostrar na hora
  machSheet.getRange(rowIndex, HEADERS.indexOf("ultimoAbastecimentoLitros") + 1).setValue(Number(body.litros) || 0);
  machSheet.getRange(rowIndex, HEADERS.indexOf("ultimoAbastecimentoTipo") + 1).setValue(body.tipoCombustivel || "");
  machSheet.getRange(rowIndex, HEADERS.indexOf("ultimoAbastecimentoData") + 1).setValue(today);

  return { success: true };
}

function saveHorimetroReading_(body) {
  const logSheet = getHorimetroLogSheet_();
  const machSheet = getSheet_();
  const rowIndex = findRowIndexById_(machSheet, body.machineId);
  if (rowIndex === -1) return { error: "máquina não encontrada" };

  const tag = machSheet.getRange(rowIndex, HEADERS.indexOf("tag") + 1).getValue();
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  const id = "HRM-" + String(logSheet.getLastRow()).padStart(4, "0");

  logSheet.appendRow([id, body.machineId, tag, Number(body.horas) || 0, today]);

  machSheet.getRange(rowIndex, HEADERS.indexOf("horimetro") + 1).setValue(Number(body.horas) || 0);
  machSheet.getRange(rowIndex, HEADERS.indexOf("dataHorimetro") + 1).setValue(today);
  machSheet.getRange(rowIndex, HEADERS.indexOf("lastUpdate") + 1).setValue(today);

  return { success: true };
}

// ---------- QR check-in flow ----------

function checkinPage_(id) {
  const sheet = getSheet_();
  const rowIndex = findRowIndexById_(sheet, id);
  if (rowIndex === -1) {
    return HtmlService.createHtmlOutput("<h2>Máquina não encontrada.</h2>");
  }
  const machine = rowToMachine_(sheet.getRange(rowIndex, 1, 1, HEADERS.length).getValues()[0]);
  const scriptUrl = ScriptApp.getService().getUrl();

  const html = `
    <!doctype html><html><head><meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <style>
      body{font-family:-apple-system,Segoe UI,Roboto,sans-serif;background:#0b0b0e;color:#f2f2f4;
           display:flex;align-items:center;justify-content:center;height:100vh;margin:0;padding:20px;text-align:center}
      .card{max-width:360px}
      h1{font-size:20px;margin-bottom:6px}
      p{color:#9a9aa5;font-size:14px;margin-bottom:24px}
      button{background:#f97316;color:#1a0f00;border:none;border-radius:12px;padding:14px 22px;
             font-weight:700;font-size:15px;cursor:pointer;width:100%}
      #status{margin-top:16px;font-size:13px;color:#9a9aa5}
    </style></head>
    <body>
      <div class="card">
        <h1>Check-in: ${machine.name}</h1>
        <p>TAG ${machine.tag} · ${machine.type}</p>
        <button id="btn" onclick="doCheckin()">Confirmar minha localização</button>
        <div id="status"></div>
      </div>
      <script>
        function doCheckin() {
          document.getElementById('status').textContent = 'Obtendo localização...';
          navigator.geolocation.getCurrentPosition(function(pos) {
            var url = "${scriptUrl}?action=update-location&id=${id}"
              + "&lat=" + pos.coords.latitude
              + "&lng=" + pos.coords.longitude;
            window.location.href = url;
          }, function() {
            document.getElementById('status').textContent = 'Permissão de localização negada.';
          });
        }
      </script>
    </body></html>`;
  return HtmlService.createHtmlOutput(html);
}

function updateLocationAndRespond_(params) {
  const sheet = getSheet_();
  const rowIndex = findRowIndexById_(sheet, params.id);
  if (rowIndex === -1) {
    return HtmlService.createHtmlOutput("<h2>Máquina não encontrada.</h2>");
  }

  sheet.getRange(rowIndex, HEADERS.indexOf("lat") + 1).setValue(Number(params.lat));
  sheet.getRange(rowIndex, HEADERS.indexOf("lng") + 1).setValue(Number(params.lng));
  sheet.getRange(rowIndex, HEADERS.indexOf("address") + 1).setValue("Atualizado via check-in (GPS)");
  sheet.getRange(rowIndex, HEADERS.indexOf("lastUpdate") + 1).setValue(
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd")
  );
  sheet.getRange(rowIndex, HEADERS.indexOf("status") + 1).setValue("operando");

  return HtmlService.createHtmlOutput(
    `<!doctype html><html><head><meta charset="utf-8">
     <meta name="viewport" content="width=device-width, initial-scale=1"></head>
     <body style="font-family:-apple-system,sans-serif;background:#0b0b0e;color:#f2f2f4;
       display:flex;align-items:center;justify-content:center;height:100vh;margin:0;text-align:center">
       <div><h1 style="color:#22c55e">Check-in realizado ✓</h1>
       <p style="color:#9a9aa5">Localização atualizada com sucesso. Pode fechar esta página.</p></div>
     </body></html>`
  );
}

// ---------- utils ----------

function listResponse_(callback) {
  const machines = listMachines_();
  if (callback) {
    return ContentService
      .createTextOutput(callback + "(" + JSON.stringify({ machines: machines }) + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return jsonResponse_({ machines: machines });
}

function jsonpOrJson_(obj, callback) {
  if (callback) {
    return ContentService
      .createTextOutput(callback + "(" + JSON.stringify(obj) + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return jsonResponse_(obj);
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
