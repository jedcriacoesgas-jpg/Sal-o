/**
 * SISTEMA: GESTÃO SALÃO DE BELEZA
 * BANCO DE DADOS: Google Planilhas
 */

// LINHA TEMPORÁRIA PARA FORÇAR AUTORIZAÇÃO
function autorizarAgora() {
  DriveApp.getFolderById("1ZB8PC_ISV8ROoLOoW6CsEh5-2JOX4yrv");
  SpreadsheetApp.openById("124mfCaXymdtkfz0LhLhUekrQ7m0FHNkudXeSJlE9J4M");
}

// 1. CONSTANTES GLOBAIS (Verifique se o ID está correto)
const ID_PLANILHA = "124mfCaXymdtkfz0LhLhUekrQ7m0FHNkudXeSJlE9J4M";
const ID_PASTA_FOTOS = "1ZB8PC_ISV8ROoLOoW6CsEh5-2JOX4yrv";

// Exemplo de como formatar data e hora corretamente no servidor
function formatarDataBrasil(data) {
  // "GMT-3" força o horário de Brasília
  return Utilities.formatDate(data, "GMT-3", "dd/MM/yyyy HH:mm:ss");
}

/**
 * Função obrigatória para servir a página inicial (Index)
 * Ajustada para injetar configurações no template inicial
 */
function doGet(e) {
  const config = buscarConfiguracoesParaInjecao();
  
  // Define qual template base carregar
  const pagina = (e.parameter.p === 'mobile') ? 'MobileProfissional' : 'index';
  
  const template = HtmlService.createTemplateFromFile(pagina);
  
  // Injeta as configurações globais (Cores, nome do salão, etc)
  template.configInicial = config; 

  return template.evaluate()
    .setTitle(pagina === 'MobileProfissional' ? 'Agenda do Profissional' : 'Sistema de Gestão - Salão')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * FUNÇÃO AUXILIAR: Busca os dados na planilha para injeção direta
 */
function buscarConfiguracoesParaInjecao() {
  try {
    const ss = SpreadsheetApp.openById(ID_PLANILHA);
    const sheet = ss.getSheetByName("Configuracoes");
    if (!sheet) return { cores: {} };

    const data = sheet.getRange(2, 1, 1, 7).getValues()[0];
    return {
      nomeEmpresa: data[0] || "",
      cnpj: data[1] || "",
      endereco: data[2] || "",
      telefone: data[3] || "",
      msgLembrete: data[4] || "",
      msgBoasVindas: data[5] || "",
      cores: data[6] ? JSON.parse(data[6]) : {}
    };
  } catch (e) {
    console.error("Erro na injeção de config: " + e.message);
    return { cores: {} };
  }
}

function include(filename) {
  try {
    const config = buscarConfiguracoesParaInjecao();
    // Criamos o template a partir do arquivo
    const template = HtmlService.createTemplateFromFile(filename);
    
    // Injetamos a config para que o HTML/Script possa usar
    template.configInicial = config || { cores: {} }; 
    
    // O .evaluate() é o que processa o arquivo. Se falhar aqui, o erro aparece.
    return template.evaluate().getContent();
    
  } catch (err) {
    // EM VEZ DE RETORNAR VAZIO, VAMOS RETORNAR O ERRO PARA A TELA
    console.error("Erro crítico no include [" + filename + "]: " + err.message);
    return `<script>console.error("Erro ao carregar o arquivo ${filename}: ${err.message}");</script>
            <div style="color:red; background:yellow; padding:10px; border:2px solid red;">
               <b>Erro no arquivo: ${filename}</b><br>
               Detalhe: ${err.message}
            </div>`;
  }
}

/**
 * Retorna o conteúdo HTML processado (SEGURA)
 * Ajustada para repassar o objeto configInicial para as sub-páginas
 */
function obterPaginaHtml(nomeArquivo) {
  const paginasPermitidas = [
    "dashboard",
    "usuarios",
    "financeiro",
    "configuracoes",
    "agendamentos",
    "clientes" 
  ];

  if (!paginasPermitidas.includes(nomeArquivo)) {
    return `<div style="padding:20px;color:red;">Acesso negado: ${nomeArquivo}</div>`;
  }

  try {
    const config = buscarConfiguracoesParaInjecao();
    // Cria o template do arquivo solicitado (ex: clientes.html)
    const template = HtmlService.createTemplateFromFile(nomeArquivo);
    template.configInicial = config; 
    
    let html = template.evaluate().getContent();

    // O PULO DO GATO: Se a página for clientes, força a inclusão do script dela
    // Isso evita que o navegador ignore o seu JavaScript
    if (nomeArquivo === "clientes") {
       html += include("clientes-js"); // Se o seu script estiver em clientes-js.html
       // OU apenas garanta que o script esteja no final do arquivo clientes.html
    }

    return html;
  } catch (e) {
    return `<div style="padding:20px;color:red;">Erro: ${e.message}</div>`;
  }
}

/**
 * Retorna a URL do Script
 */
function getScriptURL() {
  return ScriptApp.getService().getUrl();
}

/* ==========================================================================
   Valida as credenciais e retorna os dados do usuário se correto
   ========================================================================== */
function validarLogin(email, senha) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Usuarios"); // Verifique se é "Usuarios" ou "USUARIOS"
  const dados = sheet.getDataRange().getValues();
  
  // Gera o Hash da senha digitada para comparar com o banco
  const senhaHashDigitada = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, senha));

  for (let i = 1; i < dados.length; i++) {
    const emailBanco = dados[i][2].toString().toLowerCase();
    const senhaBanco = dados[i][3].toString();
    const nivelBanco = dados[i][4].toString();
    const nomeBanco  = dados[i][1].toString();

    if (emailBanco === email.toLowerCase() && senhaBanco === senhaHashDigitada) {
      return {
        sucesso: true,
        nome: nomeBanco,
        nivel: nivelBanco,
        email: emailBanco
      };
    }
  }
  return { sucesso: false, msg: "E-mail ou senha incorretos." };
}
/* ==========================================================================
   Função Única e Otimizada de Recuperação de Senha
   ========================================================================== */
/**
 * Recupera a senha do usuário, atualiza na planilha e dispara notificações.
 * @param {string} emailEnviado Email digitado no front-end.
 * @return {object} Objeto de resposta para o callback do front-end.
 */
function recuperarSenha(emailEnviado, metodo) {
  // Limpeza inicial
  const emailLimpo = (emailEnviado || "").toString().trim().toLowerCase();
  const metodoLimpo = (metodo || "email").toString().toLowerCase();

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const abaUser = ss.getSheetByName("Usuarios"); 
    
    if (!abaUser) {
      return { sucesso: false, msg: "ERRO: TABELA DE USUÁRIOS NÃO ENCONTRADA." };
    }

    const dados = abaUser.getDataRange().getValues();
    let usuario = null;
    let linhaUsuario = -1;

    // 1. Localiza o usuário
    for (let i = 1; i < dados.length; i++) {
      const emailPlanilha = (dados[i][2] || "").toString().trim().toLowerCase();
      if (emailLimpo !== "" && emailPlanilha === emailLimpo) {
        usuario = {
          nome: dados[i][1],      // Coluna B
          email: emailPlanilha,   // Coluna C
          whatsapp: dados[i][5]   // Coluna F
        };
        linhaUsuario = i + 1;
        break;
      }
    }

    if (!usuario) {
      return { sucesso: false, msg: "E-MAIL NÃO LOCALIZADO NO SISTEMA." }; 
    }

    // 2. Gera a senha temporária e o Hash
    const novaSenhaTexto = Math.random().toString(36).slice(-6).toUpperCase();
    const novaSenhaHash = Utilities.base64Encode(
      Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, novaSenhaTexto)
    );
    
    // 3. Atualiza a planilha (Coluna D)
    abaUser.getRange(linhaUsuario, 4).setValue(novaSenhaHash);

    // 4. Disparo Condicional
    let emailEnviadoStatus = false;

    if (metodoLimpo === "email") {
      try {
        emailEnviadoStatus = enviarEmailRecuperacao(usuario.email, usuario.nome, novaSenhaTexto);
      } catch (e) {
        console.error("Erro ao enviar e-mail: " + e.message);
      }
    } else {
      console.log("Método WhatsApp selecionado. E-mail não será enviado pelo servidor.");
    }

    // 5. Retorna sucesso
    // Nota: O disparo do WhatsApp geralmente ocorre no Front-end via window.open(api.whatsapp...)
    // usando os dados retornados aqui.
    return { 
      sucesso: true, 
      msg: metodoLimpo === "email" ? "E-MAIL ENVIADO COM SUCESSO!" : "DADOS PARA WHATSAPP GERADOS!",
      metodoUsado: metodoLimpo,
      novaSenha: novaSenhaTexto,
      whatsapp: usuario.whatsapp ? usuario.whatsapp.toString() : "",
      nome: usuario.nome 
    };

  } catch (err) {
    console.error("Erro Crítico em recuperarSenha: " + err.stack);
    return { sucesso: false, msg: "ERRO INTERNO NO SERVIDOR." };
  }
}

/**
 * Função unificada para envio de e-mail de recuperação.
 * Certifique-se de que o e-mail passado não seja nulo ou vazio.
 */
function enviarEmailRecuperacao(email, nome, senha) {
  if (!email || !email.includes('@')) {
    Logger.log("Erro: E-mail inválido para envio (" + email + ")");
    return false;
  }

  try {
    const assunto = "🔑 Chave de Acesso Temporária - Sistema de Gestão";
    
    // Design moderno e responsivo para o corpo do e-mail
    const corpoHtml = `
      <div style="font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; padding: 30px; border: 1px solid #e0e0e0; border-radius: 12px; max-width: 550px; margin: 0 auto; background-color: #ffffff;">
        <div style="text-align: center; margin-bottom: 25px;">
           <h2 style="color: #1a73e8; margin-top: 0;">Olá, ${nome}!</h2>
           <p style="color: #5f6368; font-size: 16px;">Recebemos uma solicitação para recuperar o seu acesso ao sistema.</p>
        </div>
        
        <div style="background-color: #f8f9fa; padding: 25px; text-align: center; border-radius: 8px; border: 1px dashed #dadce0; margin: 25px 0;">
          <span style="font-size: 12px; color: #70757a; font-weight: bold; text-transform: uppercase; letter-spacing: 1px; display: block; margin-bottom: 10px;">Sua Senha Temporária</span>
          <div style="font-size: 32px; font-family: monospace; font-weight: bold; color: #202124; letter-spacing: 4px;">${senha}</div>
        </div>

        <div style="padding: 10px 0; border-top: 1px solid #eee; margin-top: 20px;">
          <p style="font-size: 14px; color: #3c4043; line-height: 1.5;">
            <strong>Atenção:</strong> Por motivos de segurança, recomendamos que você altere esta senha imediatamente após realizar o login.
          </p>
          <p style="font-size: 13px; color: #9aa0a6; font-style: italic;">
            Se você não solicitou esta alteração, pode ignorar este e-mail com segurança.
          </p>
        </div>
        
        <div style="text-align: center; margin-top: 30px; font-size: 11px; color: #bdc1c6;">
          © ${new Date().getFullYear()} Sistema de Gestão Igreja • Notificação Automática
        </div>
      </div>`;

    // MailApp é preferível para envios simples; GmailApp oferece mais recursos de personalização
    MailApp.sendEmail({
      to: email,
      subject: assunto,
      name: "Sistema de Gestão", // Nome que aparece no remetente
      htmlBody: corpoHtml
    });

    Logger.log("E-mail enviado com sucesso para: " + email);
    return true;

  } catch (e) {
    Logger.log("FALHA CRÍTICA NO ENVIO DE E-MAIL: " + e.toString());
    // Se o MailApp falhar, tentamos o GmailApp como fallback
    try {
      GmailApp.sendEmail(email, "Chave de Acesso Temporária", "", {
        htmlBody: corpoHtml,
        name: "Sistema de Gestão"
      });
      return true;
    } catch (err) {
      Logger.log("Fallback também falhou: " + err.toString());
      return false;
    }
  }
}

/**
 * Salva ou atualiza as configurações na aba "Configuracoes"
 * Mantém apenas um registro na Linha 2
 */
function salvarConfiguracoesServidor(config) {
  try {
    // NOVA TRAVA: Verifica se campos obrigatórios estão vazios
    if (!config.nomeEmpresa || !config.cnpj || !config.telefone) {
      return { 
        sucesso: false, 
        erro: "Campos obrigatórios (Nome, CNPJ/CPF e Telefone) não preenchidos." 
      };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("Configuracoes");

    // Definição dos cabeçalhos atualizada (10 colunas agora)
    const cabecalhos = [
      "nomeEmpresa", "cnpj", "endereco", "telefone", 
      "msgLembrete", "msgBoasVindas", "cores", 
      "agendaInicio", "agendaFim", "agendaIntervalo"
    ];

    if (!sheet) {
      sheet = ss.insertSheet("Configuracoes");
      sheet.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
      sheet.getRange("1:1").setFontWeight("bold").setBackground("#f3f3f3");
      sheet.setFrozenRows(1);
    }

    // Montagem da linha com os novos campos da Timeline
    const dadosLinha = [
      config.nomeEmpresa,
      config.cnpj,
      config.endereco || "",
      config.telefone,
      config.msgLembrete || "",
      config.msgBoasVindas || "",
      typeof config.cores === 'string' ? config.cores : JSON.stringify(config.cores),
      config.agendaInicio || "08:00",    // Valor padrão se vier vazio
      config.agendaFim || "20:00",       // Valor padrão se vier vazio
      config.agendaIntervalo || "30"     // Valor padrão se vier vazio
    ];

    // Salva sempre na linha 2 (sobrescrevendo a configuração anterior)
    sheet.getRange(2, 1, 1, dadosLinha.length).setValues([dadosLinha]);

    return { sucesso: true, mensagem: "Configurações atualizadas com sucesso!" };

  } catch (e) {
    console.error("Erro ao salvar config: " + e.toString());
    return { sucesso: false, erro: e.message };
  }
}

/**
 * Busca as configurações da LINHA 2
 * Centralizada para ser usada tanto na injeção inicial quanto no salvamento
 */
function buscarConfiguracoesServidor() {
  try {
    const ss = SpreadsheetApp.openById(ID_PLANILHA);
    const sheet = ss.getSheetByName("Configuracoes");
    
    // Pega os dados da Linha 2
    const valores = sheet.getRange(2, 1, 1, 10).getDisplayValues()[0];
    const valoresRaw = sheet.getRange(2, 1, 1, 10).getValues()[0];

    const config = {
      nomeEmpresa: valores[0] || "",
      cnpj: valores[1] || "",
      endereco: valores[2] || "",
      telefone: valores[3] || "",
      msgLembrete: valores[4] || "",
      msgBoasVindas: valores[5] || "",
      cores: valoresRaw[6] ? JSON.parse(valoresRaw[6]) : {},
      agendaInicio: valores[7] || "08:00",
      agendaFim: valores[8] || "20:00",
      agendaIntervalo: valores[9] || "30"
    };

    // O ERRO ESTAVA AQUI: Você precisa retornar o objeto 'config'
    return config; 

  } catch (e) {
    return { cores: {}, agendaInicio: "08:00", agendaFim: "20:00", agendaIntervalo: "30" };
  }
}

/**
 * Ajuste a buscarConfiguracoesParaInjecao para usar a mesma lógica
 */
function buscarConfiguracoesParaInjecao() {
  return buscarConfiguracoesServidor();
}

/**
 * Busca todos os usuários da planilha para listar na tabela
 */
function buscarUsuarios() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Usuarios");
    
    if (!sheet) {
      throw new Error("A aba 'Usuarios' não foi encontrada!");
    }
    
    const dados = sheet.getDataRange().getValues();
    
    if (dados.length <= 1) return [];
    
    return dados.slice(1).map(r => {
      return {
        id: r[0] ? r[0].toString() : "",
        nome: r[1] ? r[1].toString() : "",
        email: r[2] ? r[2].toString() : "",
        whatsapp: r[5] ? r[5].toString() : "", // Coluna F (índice 5)
        nivel: r[4] ? r[4].toString() : "Leitura"
      };
    });
  } catch (e) {
    Logger.log("Erro em buscarUsuarios: " + e.message);
    return [];
  }
}

/**
 * Busca um usuário específico por ID para o formulário de edição
 */
function buscarUsuarioPorId(id) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Usuarios");
    const dados = sheet.getDataRange().getValues();
    
    for (let i = 1; i < dados.length; i++) {
      if (dados[i][0].toString() === id.toString()) {
        return {
          id: dados[i][0].toString(),
          nome: dados[i][1].toString(),
          email: dados[i][2].toString(),
          whatsapp: dados[i][5] ? dados[i][5].toString() : "", // Coluna F
          nivel: dados[i][4].toString()
        };
      }
    }
    return null;
  } catch (e) {
    return null;
  }
}

function salvarUsuario(dados) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Usuarios");
  const valores = sheet.getDataRange().getValues();
  
  const senhaHash = dados.senha ? Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, dados.senha)) : null;

  if (dados.id) {
    // Editar existente
    for (let i = 1; i < valores.length; i++) {
      if (valores[i][0].toString() === dados.id) {
        sheet.getRange(i + 1, 2).setValue(dados.nome);
        sheet.getRange(i + 1, 3).setValue(dados.email);
        sheet.getRange(i + 1, 5).setValue(dados.nivel);
        sheet.getRange(i + 1, 6).setValue(dados.whatsapp); // Salva na Coluna F (6)
        if (senhaHash) sheet.getRange(i + 1, 4).setValue(senhaHash);
        return { sucesso: true, msg: "Usuário atualizado com sucesso!" };
      }
    }
  } else {
    // Novo usuário
    const novoId = "U" + Utilities.formatDate(new Date(), "GMT-3", "yyyyMMddHHmmss");
    // Ordem: ID, Nome, Email, Senha, Nível, Whatsapp
    sheet.appendRow([novoId, dados.nome, dados.email, senhaHash, dados.nivel, dados.whatsapp]);
    return { sucesso: true, msg: "Novo usuário cadastrado!" };
  }
}

function excluirUsuario(id) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Usuarios");
  const dados = sheet.getDataRange().getValues();
  for (let i = 1; i < dados.length; i++) {
    if (dados[i][0].toString() === id) {
      sheet.deleteRow(i + 1);
      return { sucesso: true, msg: "Usuário removido!" };
    }
  }
}

/**
 * GARANTE A ESTRUTURA DA PLANILHA
 */
function getSheetClientes() {
  const ss = SpreadsheetApp.openById(ID_PLANILHA);
  let sheet = ss.getSheetByName("Clientes");
  
  if (!sheet) {
    sheet = ss.insertSheet("Clientes");
    const cabecalhos = ["ID", "NOME", "DATA_NASC", "TELEFONE", "DOCUMENTO", "CEP", "ENDERECO", "NUMERO", "BAIRRO", "CIDADE", "OBSERVACOES", "FOTO_URL"];
    sheet.appendRow(cabecalhos);
    sheet.getRange("A1:L1").setFontWeight("bold").setBackground("#f3f3f3");
  }
  return sheet;
}

/**
 * BUSCA TODOS OS CLIENTES (Sincronizado com Column L para Foto)
 */
function buscarClientes() {
  try {
    const sheet = getSheetClientes();
    const dados = sheet.getDataRange().getValues();
    if (dados.length <= 1) return [];
    
    return dados.slice(1).map(r => ({
      id:       r[0] ? r[0].toString() : "",
      nome:     r[1] ? r[1].toString() : "",
      datanasc: r[2] instanceof Date 
                ? Utilities.formatDate(r[2], "GMT-3", "dd/MM/yyyy") 
                : (r[2] ? r[2].toString() : ""),
      telefone: r[3] ? r[3].toString() : "",
      documento: r[4] ? r[4].toString() : "",
      cidade:   r[9] ? r[9].toString() : "", 
      obs:      r[10] ? r[10].toString() : "",    
      foto:     r[11] ? r[11].toString() : ""  // Coluna L
    }));
  } catch (e) {
    console.error("Erro em buscarClientes: " + e.message);
    return [];
  }
}

/**
 * BUSCA CLIENTE POR ID (Garante que retorne .foto para o Modal)
 */
function buscarClientePorId(id) {
  try {
    const sheet = SpreadsheetApp.openById(ID_PLANILHA).getSheetByName("CLIENTES");
    const dados = sheet.getDataRange().getValues();
    const idBusca = id ? id.toString().trim() : "";

    for (let i = 1; i < dados.length; i++) {
      if (dados[i][0] && dados[i][0].toString().trim() === idBusca) {
        const r = dados[i];
        return {
          id: r[0], nome: r[1],
          datanasc: r[2] instanceof Date ? Utilities.formatDate(r[2], "GMT-3", "dd/MM/yyyy") : r[2],
          telefone: r[3], documento: r[4], cep: r[5], endereco: r[6],
          numero: r[7], bairro: r[8], cidade: r[9], obs: r[10],
          foto: r[11] // Coluna L
        };
      }
    }
    return null;
  } catch (e) { return null; }
}

/**
 * SALVA OU ATUALIZA CLIENTE (Sincronizado com ID_PASTA_FOTOS)
 */
function salvarCliente(dados) {
  try {
    const sheet = SpreadsheetApp.openById(ID_PLANILHA).getSheetByName("CLIENTES");
    const valores = sheet.getDataRange().getValues();
    
    // 1. TRATAMENTO DA DATA
    let dataParaGravar = "";
    if (dados.datanasc) {
      const partes = dados.datanasc.split('/');
      if(partes.length === 3) dataParaGravar = new Date(partes[2], partes[1] - 1, partes[0]);
    }

    // 2. LÓGICA DA FOTO (BASE64 DIRETO)
    // Se houver uma foto nova em base64, usa ela. Senão, mantém a existente.
    let fotoBase64Completa = dados.fotoBase64Full || dados.fotoUrlExistente || "";

    const novaLinha = [
      dados.id,        // A
      dados.nome,      // B
      dataParaGravar,  // C
      dados.telefone,  // D
      dados.documento, // E
      dados.cep,       // F
      dados.endereco,  // G
      dados.numero,    // H
      dados.bairro,    // I
      dados.cidade,    // J
      dados.obs,       // K
      fotoBase64Completa // L (Coluna 12 - Aqui vai o textão do Base64)
    ];

    if (dados.id && dados.id !== "") {
      for (let i = 1; i < valores.length; i++) {
        if (valores[i][0] && valores[i][0].toString() === dados.id.toString()) {
          sheet.getRange(i + 1, 1, 1, 12).setValues([novaLinha]);
          return { sucesso: true, msg: "Cliente atualizado com sucesso!", foto: fotoBase64Completa };
        }
      }
    } 
    
    const novoId = "CLI-" + Utilities.formatDate(new Date(), "GMT-3", "yyyyMMddHHmmss");
    novaLinha[0] = novoId; 
    sheet.appendRow(novaLinha);
    
    return { sucesso: true, msg: "Novo cliente cadastrado!", foto: fotoBase64Completa };
  } catch (e) {
    return { sucesso: false, msg: e.message };
  }
}

function excluirCliente(id) {
  try {
    const sheet = getSheetClientes();
    const dados = sheet.getDataRange().getValues();
    for (let i = 1; i < dados.length; i++) {
      if (dados[i][0].toString().trim() === id.toString().trim()) {
        sheet.deleteRow(i + 1); 
        return { sucesso: true, msg: "Cliente removido!" };
      }
    }
    return { sucesso: false, msg: "Não encontrado." };
  } catch (e) {
    return { sucesso: false, msg: e.message };
  }
}

/* =========================================
   Busca todos os profissionais para a tabela
========================================= */

/**
 * MÓDULO DE PROFISSIONAIS - BACKEND (REVISADO)
 */

function buscarProfissionais() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Profissionais");
  if (!sheet) return []; // Retorna vazio se a aba não existir
  
  const dados = sheet.getDataRange().getValues();
  if (dados.length <= 1) return []; // Retorna vazio se só tiver cabeçalho

  const lista = [];
  for (let i = 1; i < dados.length; i++) {
    // Garante que não pegue linhas totalmente vazias
    if (dados[i][0]) {
      lista.push({
        id:        dados[i][0],
        nome:      dados[i][1],
        telefone:  dados[i][2],
        categoria: dados[i][3],
        foto:      dados[i][4],
        status:    dados[i][5],
        escala:    String(dados[i][6]), // GARANTE QUE SEJA TEXTO (Ex: "8,9,10")
        pin:       dados[i][7] || "" // ADICIONADO PIN (Coluna H)
      });
    }
  }
  return lista;
}

function buscarProfissionalPorId(id) {
  // FORÇA A ATUALIZAÇÃO DOS DADOS ANTES DE LER
  // Isso garante que o que você mudou no PC segundos atrás já esteja disponível
  SpreadsheetApp.flush(); 

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Profissionais");
  const dados = sheet.getDataRange().getValues();

  for (let i = 1; i < dados.length; i++) {
    if (dados[i][0].toString() === id.toString()) {
      return {
        id:        dados[i][0],
        nome:      dados[i][1],
        telefone:  dados[i][2],
        categoria: dados[i][3],
        foto:      dados[i][4],
        status:    dados[i][5],
        escala:    dados[i][6],
        pin:       dados[i][7] || "" 
      };
    }
  }
  return null;
}

function salvarProfissional(dados) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Profissionais");
    const valores = sheet.getDataRange().getValues();
    
    let linhaDestino = -1;
    const id = dados.id || "PROF-" + new Date().getTime(); 
    
    if (dados.id) {
      for (let i = 1; i < valores.length; i++) {
        if (valores[i][0].toString() === dados.id.toString()) {
          linhaDestino = i + 1;
          break;
        }
      }
    }

    const fotoFinal = dados.fotoNova || dados.fotoVelha || "";

    // Agora temos 8 colunas (A, B, C, D, E, F, G, H)
    const linhaDados = [
      id,                                    // A
      dados.nome.toString().toUpperCase(),   // B
      dados.telefone || "",                  // C
      dados.categoria || "",                 // D
      fotoFinal,                             // E
      dados.status || "Ativo",               // F
      dados.escala || "",                    // G
      dados.pin || ""                        // H (O PIN que faltava)
    ];

    if (linhaDestino > -1) {
      // CORREÇÃO AQUI: Mudei de 7 para 8 para aceitar o PIN
      sheet.getRange(linhaDestino, 1, 1, 8).setValues([linhaDados]);
      return { sucesso: true, msg: "Profissional atualizado com sucesso!" };
    } else {
      // O appendRow já identifica automaticamente as 8 colunas
      sheet.appendRow(linhaDados);
      return { sucesso: true, msg: "Profissional cadastrado com sucesso!" };
    }
  } catch (e) {
    return { sucesso: false, msg: "Erro no servidor: " + e.toString() };
  }
}

function excluirProfissional(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Profissionais");
  const dados = sheet.getDataRange().getValues();

  for (let i = 1; i < dados.length; i++) {
    if (dados[i][0].toString() === id.toString()) {
      sheet.deleteRow(i + 1);
      return { sucesso: true, msg: "Profissional removido com sucesso!" };
    }
  }
  return { sucesso: false, msg: "Profissional não encontrado." };
}

/**
 * ATUALIZA O PERFIL DIRETAMENTE PELO PAINEL DO PROFISSIONAL
 * Usa o PIN como chave de busca para segurança
 */
/**
 * ATUALIZA O PERFIL DIRETAMENTE PELO PAINEL DO PROFISSIONAL
 */
function atualizarPerfilProfissional(dados) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Profissionais");
    const valores = sheet.getDataRange().getValues();
    const pinBusca = dados.pin ? dados.pin.toString().trim() : "";

    if (!pinBusca) return { sucesso: false, msg: "Sessão inválida. Faça login novamente." };

    let linhaEncontrada = -1;

    // 1. Localiza a linha pelo PIN (Coluna H - Índice 7)
    for (let i = 1; i < valores.length; i++) {
      if (valores[i][7] && valores[i][7].toString().trim() === pinBusca) {
        linhaEncontrada = i + 1;
        break;
      }
    }

    if (linhaEncontrada === -1) {
      return { sucesso: false, msg: "Profissional não localizado." };
    }

    // 2. ATUALIZAÇÕES INDIVIDUAIS (Garante que não apague colunas erradas)
    
    // Nome na Coluna B (2)
    sheet.getRange(linhaEncontrada, 2).setValue(dados.nome.toString().toUpperCase()); 
    
    // Telefone na Coluna C (3)
    sheet.getRange(linhaEncontrada, 3).setValue(dados.telefone || ""); 
    
    // Foto na Coluna E (5) - Corrigi de 6 para 5 para bater com sua Coluna E
    if (dados.fotoBase64 && dados.fotoBase64.startsWith("http")) {
       sheet.getRange(linhaEncontrada, 5).setValue(dados.fotoBase64);
    }

    // Retorna os dados atualizados para o App atualizar a tela sem precisar deslogar
    return { 
      sucesso: true, 
      nomeNovo: dados.nome.toUpperCase(),
      telefoneNovo: dados.telefone || "",
      fotoNova: dados.fotoBase64 || "",
      msg: "Perfil atualizado com sucesso!" 
    };

  } catch (e) {
    return { sucesso: false, msg: "Erro no servidor: " + e.toString() };
  }
}

// FUNÇÃO AUXILIAR PARA O SELECT DE CATEGORIAS
function buscarCategoriasProf() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Categorias");
  if (!sheet) return [];
  const dados = sheet.getDataRange().getValues();
  const categorias = [];
  for (let i = 1; i < dados.length; i++) {
    if (dados[i][1]) categorias.push(dados[i][1]);
  }
  return categorias.sort();
}

function atualizarSomenteStatusProf(id, novoStatus) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Profissionais"); 
    if (!sheet) return { sucesso: false, msg: "Aba 'Profissionais' não encontrada." };

    const dados = sheet.getDataRange().getValues();
    const cabecalho = dados[0];
    
    // Busca a coluna pelo nome exato que você informou: "Status/Ativo"
    let colStatus = -1;
    for (let c = 0; c < cabecalho.length; c++) {
      const nomeColuna = cabecalho[c].toString().trim();
      // Verifica se o nome é exatamente "Status/Ativo" ou contém "Status"
      if (nomeColuna === "Status/Ativo" || nomeColuna.toUpperCase() === "STATUS") {
        colStatus = c;
        break;
      }
    }

    if (colStatus === -1) {
      return { sucesso: false, msg: "Coluna 'Status/Ativo' não encontrada. Verifique o cabeçalho." };
    }

    // Busca o profissional pelo ID na Coluna A
    const idBusca = id ? id.toString().trim() : "";
    for (let i = 1; i < dados.length; i++) {
      const idPlanilha = dados[i][0] ? dados[i][0].toString().trim() : "";
      
      if (idPlanilha === idBusca) {
        // Altera APENAS a célula do Status, preservando a coluna 'Escala'
        sheet.getRange(i + 1, colStatus + 1).setValue(novoStatus);
        return { sucesso: true };
      }
    }
    
    return { sucesso: false, msg: "Profissional não encontrado." };
  } catch (e) {
    return { sucesso: false, msg: e.message };
  }
}

function atualizarEscalaProf(id, novaEscala) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Profissionais");
  const dados = sheet.getDataRange().getValues();
  
  // Encontrar a coluna 'Escala' dinamicamente pelo cabeçalho
  const colEscala = dados[0].indexOf("Escala") + 1; 

  if (colEscala === 0) return { sucesso: false, msg: "Coluna Escala não encontrada" };

  for (let i = 1; i < dados.length; i++) {
    if (dados[i][0].toString() === id.toString()) {
      // Salva o JSON completo enviado pelo front
      sheet.getRange(i + 1, colEscala).setValue(novaEscala);
      return { sucesso: true };
    }
  }
}

/* =========================================
   MÓDULO DE CATEGORIAS - BACKEND REVISADO
========================================= */

function buscarCategoriasCompleto() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Categorias");
    if (!sheet) return [];

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return []; 

    // ALTERAÇÃO: Pegar 3 colunas (ID, NOME, ÍCONE)
    const dados = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
    
    return dados.map(linha => ({
      id: linha[0],
      nome: linha[1],
      icone: linha[2] || "bi-tag" // Pega a Coluna C. Se estiver vazia, usa 'bi-tag'
    })).filter(c => c.id); 
    
  } catch (e) {
    console.error("Erro ao buscar categorias: " + e.message);
    return [];
  }
}

function buscarCategoriasComIcones() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName("Categorias");
  if (!aba) return {};
  
  const dados = aba.getDataRange().getValues();
  let mapa = {};
  
  // i = 1 pula o cabeçalho (ID, NOME, ÍCONE)
  for (let i = 1; i < dados.length; i++) {
    let nome = String(dados[i][1] || "").toUpperCase().trim(); // Coluna B (NOME)
    let icone = String(dados[i][2] || "bi-person").trim();      // Coluna C (ÍCONE)
    
    if (nome) {
      mapa[nome] = icone;
    }
  }
  return mapa;
}

function salvarCategoria(dados) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("Categorias");
    
    // Se a aba não existir, cria
    if (!sheet) {
      sheet = ss.insertSheet("Categorias");
      sheet.appendRow(["ID", "NOME"]);
    }

    const valores = sheet.getDataRange().getValues();
    let linhaDestino = -1;
    const id = dados.id || "CAT-" + new Date().getTime();

    // Procurar se o ID já existe (Edição)
    if (dados.id) {
      for (let i = 1; i < valores.length; i++) {
        if (valores[i][0].toString() === dados.id.toString()) {
          linhaDestino = i + 1;
          break;
        }
      }
    }

    const linhaDados = [id, dados.nome.toString().toUpperCase()];

    if (linhaDestino > -1) {
      sheet.getRange(linhaDestino, 1, 1, 2).setValues([linhaDados]);
      return { sucesso: true, msg: "Categoria atualizada com sucesso!" };
    } else {
      sheet.appendRow(linhaDados);
      return { sucesso: true, msg: "Categoria criada com sucesso!" };
    }
  } catch (e) {
    return { sucesso: false, msg: "Erro no servidor: " + e.toString() };
  }
}

function buscarCategoriaPorId(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Categorias");
  const dados = sheet.getDataRange().getValues();
  for (let i = 1; i < dados.length; i++) {
    if (dados[i][0].toString() === id.toString()) {
      return { id: dados[i][0], nome: dados[i][1] };
    }
  }
  return null;
}

function excluirCategoria(id) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Categorias");
    const dados = sheet.getDataRange().getValues();
    for (let i = 1; i < dados.length; i++) {
      if (dados[i][0].toString() === id.toString()) {
        sheet.deleteRow(i + 1);
        return { sucesso: true, msg: "Categoria removida!" };
      }
    }
    return { sucesso: false, msg: "Categoria não encontrada." };
  } catch (e) {
    return { sucesso: false, msg: e.toString() };
  }
}

/* =========================================
   MÓDULO DE SERVIÇOS - BACKEND REVISADO
========================================= */

// 1. BUSCAR TODOS OS SERVIÇOS
function buscarServicos() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Serviços");
    if (!sheet) return [];

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return []; // Apenas cabeçalho

    const dados = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
    
    return dados.map(linha => ({
      id:        linha[0],
      nome:      linha[1],
      categoria: linha[2],
      duracao:   linha[3],
      preco:     linha[4]
    })).filter(s => s.id); // Remove linhas vazias ou sem ID
    
  } catch (e) {
    console.error("Erro ao buscar serviços: " + e.message);
    return [];
  }
}

// 2. SALVAR OU ATUALIZAR SERVIÇO
function salvarServico(dados) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("Serviços");
    
    // Se a aba não existir, cria com o cabeçalho correto
    if (!sheet) {
      sheet = ss.insertSheet("Serviços");
      sheet.appendRow(["ID", "NOME", "CATEGORIA", "DURACAO", "PRECO"]);
    }

    const valores = sheet.getDataRange().getValues();
    let linhaDestino = -1;
    const id = dados.id || "SERV-" + new Date().getTime();

    // Procurar se o ID já existe (Edição)
    if (dados.id) {
      for (let i = 1; i < valores.length; i++) {
        if (valores[i][0].toString() === dados.id.toString()) {
          linhaDestino = i + 1;
          break;
        }
      }
    }

    // Formata os dados antes de salvar
    const linhaDados = [
      id, 
      dados.nome.toString().toUpperCase(), 
      dados.categoria, 
      dados.duracao, 
      dados.preco
    ];

    if (linhaDestino > -1) {
      sheet.getRange(linhaDestino, 1, 1, 5).setValues([linhaDados]);
      return { sucesso: true, msg: "Serviço atualizado com sucesso!" };
    } else {
      sheet.appendRow(linhaDados);
      return { sucesso: true, msg: "Serviço cadastrado com sucesso!" };
    }
    
  } catch (e) {
    return { sucesso: false, msg: "Erro no servidor ao salvar serviço: " + e.toString() };
  }
}

// 3. BUSCAR SERVIÇO POR ID (PARA EDIÇÃO)
function buscarServicoPorId(id) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Serviços");
    if (!sheet) return null;
    
    const dados = sheet.getDataRange().getValues();
    for (let i = 1; i < dados.length; i++) {
      if (dados[i][0].toString() === id.toString()) {
        return { 
          id:        dados[i][0], 
          nome:      dados[i][1], 
          categoria: dados[i][2], 
          duracao:   dados[i][3], 
          preco:     dados[i][4] 
        };
      }
    }
    return null;
  } catch (e) {
    return null;
  }
}

// 4. EXCLUIR SERVIÇO
function excluirServico(id) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Serviços");
    if (!sheet) return { sucesso: false, msg: "Aba não encontrada." };
    
    const dados = sheet.getDataRange().getValues();
    for (let i = 1; i < dados.length; i++) {
      if (dados[i][0].toString() === id.toString()) {
        sheet.deleteRow(i + 1);
        return { sucesso: true, msg: "Serviço removido com sucesso!" };
      }
    }
    return { sucesso: false, msg: "Serviço não encontrado." };
  } catch (e) {
    return { sucesso: false, msg: "Erro ao excluir: " + e.toString() };
  }
}

/* =========================================
   MÓDULO DE AGENDAMENTOS - BACKEND BLINDADO

// 1. BUSCAR TODOS OS AGENDAMENTOS (CORRIGIDO PARA FUSO HORÁRIO)
========================================= */
function buscarAgendamentos() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetAgendamentos = ss.getSheetByName("Agendamentos");
    const sheetComandas = ss.getSheetByName("Comandas"); 
    
    if (!sheetAgendamentos) return [];

    const dadosAgend = sheetAgendamentos.getDataRange().getValues();
    const dadosComandas = sheetComandas ? sheetComandas.getDataRange().getValues() : [];
    const fusoBR = "GMT-3"; 
    const linhas = dadosAgend.slice(1);
    
    return linhas.map((linha) => {
      if (!linha[0] || !linha[1]) return null;
      
      const idAgendamento = String(linha[0]);
      let servicosComanda = [];
      let somaComanda = 0;
      let duracaoTotalComanda = 0; // <-- Nova variável para o tempo

      // 1. SOMA VALORES E TEMPOS NA TABELA COMANDAS
      if (dadosComandas.length > 1) {
        for (let i = 1; i < dadosComandas.length; i++) {
          if (String(dadosComandas[i][5]) === idAgendamento) {
            servicosComanda.push(String(dadosComandas[i][2]));
            
            // Soma o Valor (Coluna D - index 3)
            let v = String(dadosComandas[i][3]).replace('R$', '').replace(/\s/g, '').replace(/\./g, '').replace(',', '.');
            somaComanda += (parseFloat(v) || 0);

            // Soma a Duração (Coluna E da Comanda - index 4)
            // Certifique-se que na sua aba Comandas, a coluna E tem o tempo em minutos (ex: 30)
            let d = parseInt(String(dadosComandas[i][4]).replace(/\D/g, "")) || 0;
            duracaoTotalComanda += d;
          }
        }
      }

      // 2. LÓGICA DE DEFINIÇÃO (Comanda vs Agendamento)
      let servicoFinal = servicosComanda.length > 0 ? servicosComanda.join("<br>") : String(linha[2]);
      let valorFinal = somaComanda > 0 ? somaComanda : (parseFloat(String(linha[6]).replace('R$', '').replace(/\s/g, '').replace(/\./g, '').replace(',', '.')) || 0);
      
      // Se a comanda somou tempo, usa o da comanda. Se não, usa o da coluna H (index 7) do Agendamento.
      let duracaoFinal = duracaoTotalComanda > 0 ? duracaoTotalComanda : (parseInt(String(linha[7]).replace(/\D/g, "")) || 30);

      // 3. Formatação Data/Hora
      let dataFormatada = linha[4] instanceof Date ? Utilities.formatDate(linha[4], fusoBR, "yyyy-MM-dd") : String(linha[4]).split(" ")[0].trim();
      let vHora = linha[5];
      let horaFormatada = vHora instanceof Date ? Utilities.formatDate(vHora, fusoBR, "HH:mm") : (String(vHora).match(/\d{2}:\d{2}/) ? String(vHora).match(/\d{2}:\d{2}/)[0] : String(vHora));

      return {
        id: idAgendamento,
        cliente: String(linha[1]),
        servico: servicoFinal, 
        profissional: String(linha[3]),
        data: dataFormatada,
        hora: horaFormatada, 
        valor: valorFinal,
        duracao: duracaoFinal, // <-- Agora o tempo volta a ser dinâmico
        status: String(linha[8] || "Agendado"),
        obs: String(linha[9] || "")
      };
    }).filter(item => item !== null);
    
  } catch (e) {
    return [];
  }
}

// 2. SALVAR OU ATUALIZAR AGENDAMENTO
function salvarAgendamento(dados) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("Agendamentos");
    
    if (!sheet) {
      sheet = ss.insertSheet("Agendamentos");
      sheet.appendRow(["ID", "CLIENTE", "SERVICO", "PROFISSIONAL", "DATA", "HORA", "VALOR", "DURACAO", "STATUS", "OBS"]);
    }

    const valores = sheet.getDataRange().getValues();
    let linhaDestino = -1;
    const id = dados.id || "AGEN-" + new Date().getTime();

    if (dados.id) {
      for (let i = 1; i < valores.length; i++) {
        if (valores[i][0] && valores[i][0].toString() === dados.id.toString()) {
          linhaDestino = i + 1;
          break;
        }
      }
    }

    // AJUSTE: Forçamos o prefixo "'" para que o Google Sheets trate como TEXTO puro
    // Isso mata o erro do 11:06 e o erro da data pulando dia.
    const linhaDados = [
      id.toString(),
      dados.cliente.toString(),
      dados.servico.toString(),
      dados.profissional.toString(),
      "'" + dados.data.toString(), // Força texto
      "'" + dados.hora.toString(), // Força texto (MUITO IMPORTANTE)
      dados.valor.toString(),
      dados.duracao.toString(),
      dados.status.toString(),
      (dados.obs || "").toString()
    ];

    if (linhaDestino > -1) {
      sheet.getRange(linhaDestino, 1, 1, 10).setValues([linhaDados]);
      return { sucesso: true, msg: "Agendamento atualizado!" };
    } else {
      sheet.appendRow(linhaDados);
      return { sucesso: true, msg: "Agendamento realizado com sucesso!" };
    }
    
  } catch (e) {
    return { sucesso: false, msg: "Erro ao salvar: " + e.message };
  }
}

// 3. BUSCAR AGENDAMENTO POR ID
function buscarAgendamentoPorId(id) {
  try {
    const agendamentos = buscarAgendamentos(); 
    const encontrado = agendamentos.find(a => String(a.id).trim() === String(id).trim());
    
    if (!encontrado) {
      console.error("Agendamento não encontrado para o ID: " + id);
      return null;
    }
    
    return encontrado;
  } catch (e) {
    console.error("Erro ao buscar por ID: " + e.toString());
    return null;
  }
}

// 4. EXCLUIR AGENDAMENTO (Versão Blindada)
function excluirAgendamento(id) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Agendamentos");
    const dados = sheet.getDataRange().getValues();
    
    // Converte o ID recebido para String e limpa espaços
    const idBusca = id ? id.toString().trim() : "";
    
    if (!idBusca) return { sucesso: false, msg: "ID enviado está vazio." };

    for (let i = 1; i < dados.length; i++) {
      // Pega o valor da Coluna A (índice 0), converte para String e limpa
      const idPlanilha = dados[i][0] ? dados[i][0].toString().trim() : "";
      
      // Comparação TRIPLA para garantir (valor e tipo convertido)
      if (idPlanilha === idBusca) {
        sheet.deleteRow(i + 1);
        return { sucesso: true, msg: "Agendamento cancelado com sucesso!" };
      }
    }
    
    // Se não achou, vamos dar um erro detalhado para você ver no Modal
    return { sucesso: false, msg: "ID '" + idBusca + "' não existe na Coluna A." };

  } catch (e) { 
    return { sucesso: false, msg: "Erro no Servidor: " + e.message }; 
  }
}

// FUNÇÕES DE APOIO
function buscarDadosParaAgendamento() {
  try {
    return {
      clientes: buscarClientesParaSelect(),
      servicos: buscarServicosParaSelect(),
      profissionais: buscarProfissionaisParaSelect()
    };
  } catch (e) { return { clientes: [], servicos: [], profissionais: [] }; }
}

function obterTemposServicos(nomes) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Serviços");
  const dados = sheet.getDataRange().getValues();
  
  let mapa = {};
  
  // Criamos um mapa de Nome -> Duração
  dados.slice(1).forEach(linha => {
    let nomePlanilha = linha[1].toString().trim().toUpperCase();
    mapa[nomePlanilha] = parseInt(linha[3]) || 30;
  });
  
  // Retornamos um objeto apenas com os serviços solicitados
  let resultado = {};
  nomes.forEach(n => {
    let busca = n.toString().trim().toUpperCase();
    resultado[n] = mapa[busca] || 30;
  });
  
  return resultado;
}

function atualizarDuracaoAgendamento(id, novaDuracao, novoValor) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Agendamentos");
  const dados = sheet.getDataRange().getValues();
  
  for (let i = 1; i < dados.length; i++) {
    if (dados[i][0].toString() === id.toString()) {
      // Coluna G (índice 6) é VALOR
      // Coluna H (índice 7) é DURACAO
      sheet.getRange(i + 1, 7).setValue(novoValor);
      sheet.getRange(i + 1, 8).setValue(novaDuracao);
      return { sucesso: true };
    }
  }
}

function buscarClientesParaSelect() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Clientes");
  if (!sheet) return [];
  const dados = sheet.getDataRange().getValues();
  return dados.slice(1).map(r => r[1]).filter(String).sort();
}

function buscarServicosParaSelect() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Serviços");
  if (!sheet) return [];
  const dados = sheet.getDataRange().getValues();
  return dados.slice(1).map(r => ({ nome: r[1], categoria: r[2], duracao: r[3], preco: r[4] })).filter(s => s.nome);
}

function buscarProfissionaisParaSelect() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Profissionais");
  if (!sheet) return [];
  
  const dados = sheet.getDataRange().getValues();
  
  // r[1] é Nome, r[3] é Categoria
  return dados.slice(1)
    .filter(r => r[1]) // Remove linhas sem nome
    .map(r => {
      return {
        nome: r[1],      // Coluna B
        categoria: r[3]  // Coluna D
      };
    })
    .sort((a, b) => a.nome.localeCompare(b.nome));
}
/* =========================================
   MOBILE
   ========================================= */

function buscarAgendamentosDoProfissional(nomeProfissional) {
  try {
    const hoje = Utilities.formatDate(
      new Date(),
      "GMT-3",
      "yyyy-MM-dd"
    );
    const lista = buscarAgendamentos();
    return (lista || []).filter(a =>
      a.profissional.toString().trim().toLowerCase() === nomeProfissional.toString().trim().toLowerCase()
      &&
      a.data === hoje
    );
  } catch(e) {
    return [];
  }
}

function buscarExtratoConcluido(nomeProfissional) {
  try {
    // Se não vier nome, retorna vazio em vez de erro
    if (!nomeProfissional || nomeProfissional === "undefined") return [];

    // 1. Pega todos os agendamentos já cruzados com a comanda
    const todos = buscarAgendamentos(); 
    
    const busca = nomeProfissional.toString().toLowerCase().trim();

    // 2. Filtra pelo profissional e pelo status de finalizado
    const extrato = todos.filter(a => {
      const nomeMatch = a.profissional.toString().toLowerCase().trim() === busca;
      
      // Limpa o status para ignorar acentos e maiúsculas
      const statusLimpo = a.status.toString().toUpperCase().trim()
                           .normalize("NFD").replace(/[\u0300-\u036f]/g, "");
                           
      const estaConcluido = (statusLimpo === "CONCLUIDO" || statusLimpo === "FINALIZADO" || statusLimpo === "PAGO");
      
      return nomeMatch && estaConcluido;
    });

    // 3. Ordena pela data (mais recente primeiro)
    return extrato.sort((a, b) => b.data.localeCompare(a.data));

  } catch (e) {
    console.error("Erro no extrato: " + e.toString());
    return [];
  }
}


/* =========================================
   CRUD DE PRODUTOS - BACKEND AJUSTADO
   Colunas: ID | NOME | PREÇO | BARCODE | FOTO | STATUS
   ========================================= */

// 1. SALVAR OU ATUALIZAR PRODUTO
function salvarProduto(dados) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Produtos");
  
  // Cria a aba se ela não existir com a nova estrutura
  if (!sheet) {
    sheet = ss.insertSheet("Produtos");
    sheet.appendRow(["ID", "NOME", "PREÇO", "BARCODE", "FOTO", "STATUS"]);
  }
  
  const valores = sheet.getDataRange().getValues();
  const idProcurado = String(dados.id).trim();
  let linhaDestino = -1;

  // Verifica se o ID já existe para EDITAR
  if (idProcurado !== "") {
    for (let i = 1; i < valores.length; i++) {
      if (String(valores[i][0]).trim() === idProcurado) {
        linhaDestino = i + 1;
        break;
      }
    }
  }

  // Define qual foto usar: a nova (Base64) ou a que já existia (URL)
  const fotoFinal = dados.fotoBase64Full || dados.fotoUrlExistente || "";

  const novaLinha = [
    idProcurado || "PROD_" + new Date().getTime(), 
    dados.nome,
    dados.preco,
    dados.barcode,
    fotoFinal,
    dados.status || "Ativo"
  ];

  if (linhaDestino !== -1) {
    // EDITAR: Atualiza as colunas específicas
    sheet.getRange(linhaDestino, 1, 1, novaLinha.length).setValues([novaLinha]);
    return { sucesso: true, msg: "Produto atualizado com sucesso!" };
  } else {
    // NOVO: Adiciona no final
    sheet.appendRow(novaLinha);
    return { sucesso: true, msg: "Produto cadastrado com sucesso!" };
  }
}

// 2. BUSCAR TODOS OS PRODUTOS
function buscarProdutos() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Produtos");
    if (!sheet) return [];
    
    const dados = sheet.getDataRange().getValues();
    if (dados.length <= 1) return []; 
    
    return dados.slice(1).map(linha => ({
      id: linha[0],
      nome: linha[1],
      preco: linha[2],
      barcode: linha[3],
      foto: linha[4] || "",
      status: linha[5] || "Ativo"
    }));
  } catch(e) {
    return [];
  }
}

function buscarProdutoPorCodigo(codigo) {
  const produtos = buscarProdutos(); // Usa a sua função existente
  if (produtos.length === 0) return null;

  // Procura o produto que tenha o barcode igual ao código bipado
  const encontrado = produtos.find(p => p.barcode.toString().trim() === codigo.toString().trim());
  
  return encontrado || null;
}

// 3. BUSCAR UM ÚNICO PRODUTO (Para edição)
function buscarProdutoPorId(id) {
  const produtos = buscarProdutos();
  return produtos.find(p => String(p.id) === String(id)) || null;
}

// 4. EXCLUIR PRODUTO
function excluirProduto(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Produtos");
  const dados = sheet.getDataRange().getValues();
  
  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][0]).trim() === String(id).trim()) {
      sheet.deleteRow(i + 1);
      return { sucesso: true, msg: "Produto removido com sucesso!" };
    }
  }
  return { sucesso: false, msg: "Erro: Produto não encontrado." };
}

function processarFechamentoComanda(dados) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hoje = new Date();
    const idAgendamento = dados.idAgendamento.toString();
    
    // 1. Verificações das abas
    const sheetComandas = ss.getSheetByName("Comandas");
    const sheetFin = ss.getSheetByName("Financeiro");
    const sheetAgenda = ss.getSheetByName("Agendamentos");

    if (!sheetComandas || !sheetFin || !sheetAgenda) {
      throw new Error("Uma das abas (Comandas, Financeiro ou Agendamentos) não foi encontrada.");
    }

    // --- PASSO 2: LIMPEZA DE RASCUNHO (Essencial para não duplicar) ---
    const dadosComandas = sheetComandas.getDataRange().getValues();
    for (let i = dadosComandas.length - 1; i >= 1; i--) {
      // Coluna F (índice 5) é o ID_AGENDAMENTO
      if (dadosComandas[i][5].toString() === idAgendamento) {
        sheetComandas.deleteRow(i + 1);
      }
    }

    // --- PASSO 3: SALVAR ITENS DEFINITIVOS NA COMANDA (COM COLUNA G - DURAÇÃO) ---
    dados.itens.forEach(item => {
      sheetComandas.appendRow([
        hoje,               // A: DATA
        dados.cliente,      // B: CLIENTE
        item.nome,          // C: ITEM
        item.preco,         // D: VALOR
        item.tipo,          // E: TIPO
        idAgendamento,      // F: ID_AGENDAMENTO
        item.tempo || 0     // G: DURAÇÃO (Nova Coluna adicionada!)
      ]);
    });

    // --- PASSO 4: LANÇAR NO FINANCEIRO ---
    sheetFin.appendRow([
      hoje, 
      dados.cliente, 
      "Fechamento Comanda - Ref: " + idAgendamento, 
      "Receita", 
      dados.total, 
      "Entrada",
      dados.pagamento 
    ]);
   
    // --- PASSO 5: ATUALIZAR STATUS, VALOR E DURAÇÃO (TIMELINE GENDO STYLE) ---
    const dadosAgenda = sheetAgenda.getDataRange().getValues();
    let encontrou = false;
    
    for (let i = 1; i < dadosAgenda.length; i++) {
      // Coluna A (índice 0) é o ID
      if (dadosAgenda[i][0].toString() === idAgendamento) {
        
        // 1. Atualiza o Valor Total (Coluna G / índice 7)
        sheetAgenda.getRange(i + 1, 7).setValue(dados.total);
        
        // 2. Atualiza a Duração Total (Coluna H / índice 8) para esticar a timeline
        // Aqui o valor 'dados.duracaoTotal' vem do cálculo feito no JavaScript
        sheetAgenda.getRange(i + 1, 8).setValue(dados.duracaoTotal);
        
        // 3. Define o Status como "Concluído" (Coluna I / índice 9)
        sheetAgenda.getRange(i + 1, 9).setValue("Concluído"); 
        
        encontrou = true;
        break;
      }
    }
    
    if(!encontrou) throw new Error("ID do agendamento não encontrado na planilha Agendamentos.");

    return true;

  } catch (erro) {
    console.error("Erro no processarFechamentoComanda: " + erro.toString());
    throw erro; 
  }
}

function finalizarComanda() {
  if (itensComandaAtual.length === 0) {
    alert("A comanda está vazia!");
    return;
  }

  const btn = event.target;
  const textoOriginal = btn.innerText;
  btn.disabled = true;
  btn.innerText = "Processando...";

  const total = itensComandaAtual.reduce((acc, item) => acc + item.preco, 0);
  
  const dadosParaEnvio = {
    idAgendamento: idAgendamentoAtual,
    cliente: document.getElementById('nomeClienteComanda').innerText,
    itens: itensComandaAtual,
    total: total
  };

  google.script.run
    .withSuccessHandler(function() {
      btn.disabled = false;
      btn.innerText = textoOriginal;
      
      // Fecha o modal
      const modal = bootstrap.Modal.getInstance(document.getElementById('modalComanda'));
      modal.hide();
      
      // Feedback e Atualização
      alert("Atendimento finalizado com sucesso!");
      carregarAgendamentos(); // Recarrega a timeline para mostrar o novo status (cor do card)
    })
    .withFailureHandler(err => {
      alert("Erro ao finalizar: " + err);
      btn.disabled = false;
      btn.innerText = textoOriginal;
    })
    .processarFechamentoComanda(dadosParaEnvio);
}

function buscarItensComandaSalva(idAgendamento) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const idProcurado = idAgendamento.toString().trim();
    
    // 1. BUSCAR STATUS NO AGENDAMENTO (Índice 8)
    const sheetAge = ss.getSheetByName("Agendamentos");
    const dadosAge = sheetAge.getDataRange().getValues();
    let statusEncontrado = "Agendado";

    for (let i = 1; i < dadosAge.length; i++) {
      if (dadosAge[i][0].toString().trim() === idProcurado) {
        statusEncontrado = dadosAge[i][8] ? dadosAge[i][8].toString().trim() : "Agendado";
        break;
      }
    }

    // 2. BUSCAR FORMA DE PAGAMENTO NO FINANCEIRO (Pela Descrição que contém o ID)
    const sheetFin = ss.getSheetByName("Financeiro");
    let formaPagtoEncontrada = "";
    if (sheetFin) {
      const dadosFin = sheetFin.getDataRange().getValues();
      for (let j = 1; j < dadosFin.length; j++) {
        let descricao = dadosFin[j][2].toString(); // Coluna Descrição
        // Verifica se o ID do agendamento está dentro da descrição do financeiro
        if (descricao.indexOf(idProcurado) !== -1) {
          formaPagtoEncontrada = dadosFin[j][6] ? dadosFin[j][6].toString().trim() : ""; // Coluna Pagamento
          break;
        }
      }
    }

    // 3. BUSCAR ITENS NA COMANDA (Índice 5 é o ID de ligação)
    const sheetCom = ss.getSheetByName("Comandas");
    let itens = [];
    if (sheetCom) {
      const dadosCom = sheetCom.getDataRange().getValues();
      itens = dadosCom
        .filter(linha => linha[5].toString().trim() === idProcurado)
        .map(linha => ({
          nome: linha[2],
          preco: linha[3],
          tipo: linha[4]
        }));
    }

    return {
      itens: itens,
      status: statusEncontrado,
      pagamento: formaPagtoEncontrada
    };

  } catch (e) {
    return { itens: [], status: "Erro", erro: e.toString() };
  }
}

function buscarItensComandaDashboard(idAgendamento) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const idProcurado = idAgendamento ? idAgendamento.toString().trim() : "";
    if (!idProcurado) return { itens: [], status: "Erro", pagamento: "" };

    let statusEncontrado = "Agendado";
    let formaPagtoEncontrada = "";
    let itens = [];

    // 1. Status
    const sheetAge = ss.getSheetByName("Agendamentos");
    if (sheetAge) {
      const dadosAge = sheetAge.getDataRange().getValues();
      for (let i = 1; i < dadosAge.length; i++) {
        if (dadosAge[i][0] && dadosAge[i][0].toString().trim() === idProcurado) {
          statusEncontrado = dadosAge[i][8] ? dadosAge[i][8].toString().trim() : "Agendado";
          break;
        }
      }
    }

    // 2. Financeiro
    const sheetFin = ss.getSheetByName("Financeiro");
    if (sheetFin && sheetFin.getLastRow() > 1) {
      const dadosFin = sheetFin.getDataRange().getValues();
      for (let j = 1; j < dadosFin.length; j++) {
        let descricao = dadosFin[j][2] ? dadosFin[j][2].toString() : ""; 
        if (descricao.indexOf(idProcurado) !== -1) {
          formaPagtoEncontrada = dadosFin[j][6] ? dadosFin[j][6].toString().trim() : ""; 
          break;
        }
      }
    }

    // 3. Comandas
    const sheetCom = ss.getSheetByName("Comandas");
    if (sheetCom && sheetCom.getLastRow() > 1) {
      const dadosCom = sheetCom.getDataRange().getValues();
      itens = dadosCom
        .filter(linha => linha[5] && linha[5].toString().trim() === idProcurado)
        .map(linha => ({
          nome: (linha[2] || "").toString().toUpperCase(),
          preco: parseFloat(linha[3]) || 0,
          tipo: linha[4] || "Serviço"
        }));
    }

    return { itens: itens, status: statusEncontrado, pagamento: formaPagtoEncontrada };
  } catch (e) {
    return { itens: [], status: "Erro", erro: e.toString(), pagamento: "" };
  }
}

function salvarComandaTemporaria(dados) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheetComandas = ss.getSheetByName("Comandas");
    const sheetAgenda = ss.getSheetByName("Agendamentos");
    
    // 1. Verificação/Criação da aba Comandas com cabeçalho atualizado
    if (!sheetComandas) {
      sheetComandas = ss.insertSheet("Comandas");
      sheetComandas.appendRow(["DATA", "CLIENTE", "ITEM", "VALOR", "TIPO", "ID_AGENDAMENTO", "DURAÇÃO"]);
    }

    const idAgendamento = dados.idAgendamento ? dados.idAgendamento.toString().trim() : "";
    if (!idAgendamento) throw new Error("ID de agendamento inválido.");

    const dadosComandas = sheetComandas.getDataRange().getValues();
    
    // 2. Limpeza de rascunhos antigos (Coluna F / índice 5)
    if (dadosComandas.length > 1) {
      for (let i = dadosComandas.length - 1; i >= 1; i--) {
        if (dadosComandas[i][5] && dadosComandas[i][5].toString().trim() === idAgendamento) {
          sheetComandas.deleteRow(i + 1);
        }
      }
    }

    // 3. Salva os novos itens incluindo a Duração na Coluna G
    if (dados.itens && dados.itens.length > 0) {
      dados.itens.forEach(item => {
        sheetComandas.appendRow([
          new Date(),
          dados.cliente || "", 
          item.nome,
          item.preco,
          item.tipo,
          idAgendamento,
          parseInt(item.tempo || 0) // G: DURAÇÃO (Força número)
        ]);
      });
    }

    // --- PASSO CRUCIAL: ATUALIZAÇÃO DA TIMELINE ---
    if (sheetAgenda && dados.duracaoTotal !== undefined) {
      const dadosAgenda = sheetAgenda.getDataRange().getValues();
      const novoTempoTotal = parseInt(dados.duracaoTotal) || 30;

      for (let j = 1; j < dadosAgenda.length; j++) {
        // Busca o ID na Coluna A (índice 0)
        if (dadosAgenda[j][0] && dadosAgenda[j][0].toString().trim() === idAgendamento) {
          
          // ATUALIZA COLUNA H (índice 8) - A que define a altura no seu CSS
          sheetAgenda.getRange(j + 1, 8).setValue(novoTempoTotal);
          
          // Log para controle interno do Google
          console.log("Timeline esticada para: " + novoTempoTotal + " min no ID: " + idAgendamento);
          break;
        }
      }
    }

    return "Sucesso";
  } catch (e) {
    console.error("Erro no salvarComandaTemporaria: " + e.message);
    throw "Erro no Servidor: " + e.message;
  }
}

/**
 * BUSCAR MOVIMENTAÇÕES FINANCEIRAS
 * Baseado nas colunas: Data | Cliente | Descrição | Categoria | Valor | Tipo Pagamento
 */
function buscarMovimentacoesFinanceiras(mesFiltro, anoFiltro) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Financeiro"); // Nome da sua aba
  const dados = sheet.getDataRange().getValues();
  const cabecalho = dados.shift();
  
  const resultado = [];

  dados.forEach((linha, index) => {
    const dataBruta = linha[0]; // Coluna A (Data)
    
    // Verifica se a linha tem uma data válida
    if (dataBruta instanceof Date) {
      const mesLinha = (dataBruta.getMonth() + 1).toString().padStart(2, '0');
      const anoLinha = dataBruta.getFullYear().toString();

      // FILTRO: Só adiciona se o mês e ano baterem com o selecionado
      if (mesLinha === mesFiltro && anoLinha === anoFiltro) {
        resultado.push({
          id: index + 2, // Guarda a linha para editar depois
          Data: Utilities.formatDate(dataBruta, "GMT-3", "dd/MM/yyyy"),
          Cliente: linha[1],
          Descrição: linha[2],
          Categoria: linha[3],
          Valor: linha[4],
          Tipo: linha[5],
          Pagamento: linha[6]
        });
      }
    }
  });

  // Retorna os dados ordenados pela data mais recente
  return resultado.reverse();
}

/**
 * SALVAR NOVO LANÇAMENTO
 * Segue a ordem exata da sua tabela
 */
function salvarLancamentoFinanceiro(obj) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Financeiro");
    
    // Converte data vinda do input (yyyy-mm-dd) para Objeto Date
    const dataObj = new Date(obj.data + "T12:00:00");
    
    // IMPORTANTE: Alinhando com as colunas da sua planilha:
    // A:Data | B:Cliente | C:Descrição | D:Categoria | E:Valor | F:Tipo | G:Pagamento
    sheet.appendRow([
      dataObj,       // Coluna A
      obj.cliente || "Lançamento Manual", // Coluna B
      obj.descricao, // Coluna C
      obj.categoria, // Coluna D
      obj.valor,     // Coluna E (O JS já vai mandar o sinal de - se for saída)
      obj.tipo,      // Coluna F (Ex: "Entrada" ou "Saída")
      obj.pagamento || "CONCLUÍDO" // Coluna G (O status que estava faltando)
    ]);

    return { sucesso: true };
  } catch (e) {
    console.error("Erro ao salvar:", e.message);
    return { sucesso: false, erro: e.message };
  }
}
function obterTotaisGeraisFinanceiro() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Financeiro"); 
  const dados = sheet.getDataRange().getValues();
  
  let totalReceitas = 0;
  let totalDespesas = 0;

  // Começa do 1 para pular o cabeçalho
  for (let i = 1; i < dados.length; i++) {
    // MAPEAMENTO CORRETO DAS COLUNAS:
    let valorOriginal = dados[i][4]; // Coluna E (Valor)
    let tipo = (dados[i][5] || "").toString().toUpperCase();  // Coluna F (Tipo)
    
    let valorNum = 0;
    
    // Tratamento de conversão numérica
    if (typeof valorOriginal === 'string') {
      valorNum = parseFloat(valorOriginal.replace("R$", "").trim().replace(/\./g, "").replace(',', '.')) || 0;
    } else {
      valorNum = parseFloat(valorOriginal) || 0;
    }

    // Lógica de soma baseada no Tipo (Entrada/Saída)
    if (tipo === "ENTRADA" || tipo === "RECEITA") {
      totalReceitas += Math.abs(valorNum);
    } else if (tipo === "SAÍDA" || tipo === "DESPESA") {
      totalDespesas += Math.abs(valorNum);
    }
  }

  return {
    receitas: totalReceitas,
    despesas: totalDespesas
  };
}

function validarPinProfissional(pin) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Profissionais");
    const dados = sheet.getDataRange().getValues();
    
    const pinDigitado = pin.toString().trim();

    // Começa em 1 para pular o cabeçalho
    for (let i = 1; i < dados.length; i++) {
      // Mapeamento baseado na sua planilha:
      // A=0, B=1, C=2, D=3, E=4, F=5, G=6, H=7
      let idProf      = dados[i][0] ? dados[i][0].toString().trim() : ""; // Coluna A
      let nomeProf    = dados[i][1] ? dados[i][1].toString().trim() : ""; // Coluna B
      let telefone    = dados[i][2] ? dados[i][2].toString().trim() : ""; // Coluna C (FALTAVA AQUI!)
      let categoria   = dados[i][3] ? dados[i][3].toString().trim() : "Profissional"; // Coluna D
      let fotoUrl     = dados[i][4] ? dados[i][4].toString().trim() : ""; // Coluna E
      let status      = dados[i][5] ? dados[i][5].toString().trim() : "Ativo"; // Coluna F
      let escala      = dados[i][6] ? dados[i][6].toString().trim() : ""; // Coluna G
      let pinPlanilha = dados[i][7] ? dados[i][7].toString().trim() : ""; // Coluna H

      if (pinPlanilha !== "" && pinPlanilha === pinDigitado) {
        // Retornamos TUDO para o JavaScript salvar nas variáveis globais
        return {
          sucesso: true,
          id: idProf,
          nome: nomeProf,
          telefone: telefone, 
          cargo: categoria,
          foto: fotoUrl,
          status: status,
          escala: escala
        };
      }
    }
    return { sucesso: false };
  } catch (e) {
    return { sucesso: false, erro: e.toString() };
  }
}

function enviarPinZap(nomeProfissional) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Profissionais");
  const dados = sheet.getDataRange().getValues();
  
  const busca = nomeProfissional.toString().toLowerCase().trim();
  
  for (let i = 1; i < dados.length; i++) {
    // Coluna B (Índice 1) é o Nome
    let nomePlanilha = dados[i][1].toString().toLowerCase().trim();

    if (nomePlanilha === busca) {
      const telefone = dados[i][2].toString().replace(/\D/g, ''); // Coluna C
      const pin = dados[i][7]; // Coluna H (Índice 7)

      if (!pin || pin === "") {
        return "Erro: O PIN para " + nomeProfissional + " não está preenchido na Coluna H da planilha.";
      }

      const msg = `Olá *${dados[i][1]}*! Seu código de acesso mobile é: *${pin}*`;
      return `https://api.whatsapp.com/send?phone=55${telefone}&text=${encodeURIComponent(msg)}`;
    }
  }
  return "Erro: Profissional não encontrado na planilha.";
}