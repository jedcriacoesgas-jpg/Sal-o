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
// CORRETO: Apenas o código, sem o link do navegador
var pastaId = "1ZB8PC_ISV8ROoLOoW6CsEh5-2JOX4yrv"; 

// O resto do código continua igual:
var pasta = DriveApp.getFolderById(pastaId);


/**
 * Recebe o Base64 do Front-end e salva como arquivo no Google Drive
 */
function salvarImagemNoDrive(base64Data, nomeProfissional) {
  try {
    if (!base64Data || !base64Data.includes("base64,")) return "";

    const pasta = DriveApp.getFolderById(ID_PASTA_FOTOS);
    
    // Extrai os dados puros da imagem
    const splitData = base64Data.split(",");
    const contentType = splitData[0].match(/:(.*?);/)[1]; // Ex: image/png
    const bytes = Utilities.base64Decode(splitData[1]);
    
    // Nome do arquivo limpo (sem espaços)
    const nomeArquivo = "foto_" + nomeProfissional.replace(/\s+/g, "_").toLowerCase() + "_" + new Date().getTime();
    
    const blob = Utilities.newBlob(bytes, contentType, nomeArquivo);

    // Cria o arquivo na pasta do seu ID
    const arquivo = pasta.createFile(blob);
    
    // IMPORTANTE: Define como visível para quem tem o link (para aparecer no sistema)
    arquivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  

    return arquivo.getId(); 
  } catch (e) {
    console.error("Erro ao salvar imagem no Drive: " + e.message);
    return "";
  }
}


// VARIÁVEL DE MEMÓRIA (Crucial para o include não falhar)
var CACHE_CONFIG = null;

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
    // 1. Criamos como TEMPLATE para que as tags <?!= ?> funcionem
    var template = HtmlService.createTemplateFromFile(filename);
    
    // 2. Passamos a configInicial (pegando do cache se existir)
    // Isso evita que o erro de "configInicial is not defined" aconteça nos arquivos filhos
    template.configInicial = buscarConfiguracoesParaInjecao();
    
    // 3. Processamos e retornamos o conteúdo
    return template.evaluate().getContent();
    
  } catch (err) {
    console.error("Erro no include [" + filename + "]: " + err.message);
    // Retorna um aviso no console do navegador para facilitar o debug
    return `<script>console.error('Falha ao incluir arquivo: ${filename}');</script>`;
  }
}

/**
 * Retorna o conteúdo HTML processado (SEGURA)
 * Ajustada para repassar o objeto configInicial para as sub-páginas
 */
function obterPaginaHtml(nomeArquivo) {
  const paginasPermitidas = ["dashboard", "usuarios", "financeiro", "configuracoes", "agendamentos", "clientes"];

  if (!paginasPermitidas.includes(nomeArquivo)) {
    return `<div style="padding:20px;color:red;">Acesso negado: ${nomeArquivo}</div>`;
  }

  try {
    const config = buscarConfiguracoesParaInjecao();
    const template = HtmlService.createTemplateFromFile(nomeArquivo);
    template.configInicial = config; 
    
    let html = template.evaluate().getContent();

    // AUTOMATIZAÇÃO: Tenta incluir o script específico da página se ele existir
    // Se você seguir o padrão: nome-da-pagina + "-js"
    try {
      html += include(nomeArquivo + "-js");
    } catch(err) {
      // Se não houver um arquivo -js específico, apenas ignora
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
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Usuarios");
    if (!sheet) return { sucesso: false, msg: "Erro: Tabela de usuários não encontrada." };

    const emailDigitado = email.toString().toLowerCase().trim();
    
    // 1. BUSCA DIRETA (TextFinder): Localiza a linha do e-mail sem ler a aba toda
    const finder = sheet.getRange("C:C").createTextFinder(emailDigitado).matchEntireCell(true).findNext();

    if (!finder) {
      return { sucesso: false, msg: "E-mail ou senha incorretos." };
    }

    const linha = finder.getRow();
    // Pegamos apenas a linha necessária (Colunas A até E)
    const dadosUsuario = sheet.getRange(linha, 1, 1, 5).getValues()[0];

    const nomeBanco  = dadosUsuario[1].toString();
    const emailBanco = dadosUsuario[2].toString().toLowerCase();
    const senhaBanco = dadosUsuario[3].toString();
    const nivelBanco = dadosUsuario[4].toString();

    // 2. Gera o Hash da senha digitada para comparação
    const senhaHashDigitada = Utilities.base64Encode(
      Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, senha)
    );

    // 3. Validação final
    if (emailBanco === emailDigitado && senhaBanco === senhaHashDigitada) {
      return {
        sucesso: true,
        nome: nomeBanco,
        nivel: nivelBanco,
        email: emailBanco
      };
    }

    return { sucesso: false, msg: "E-mail ou senha incorretos." };

  } catch (e) {
    console.error("Erro no validarLogin: " + e.message);
    return { sucesso: false, msg: "Erro interno no servidor." };
  }
}

/* ==========================================================================
   Função Única e Otimizada de Recuperação de Senha
   ========================================================================== */
function recuperarSenha(emailEnviado, metodo) {
  const emailLimpo = (emailEnviado || "").toString().trim().toLowerCase();
  const metodoLimpo = (metodo || "email").toString().toLowerCase();

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const abaUser = ss.getSheetByName("Usuarios"); 
    
    if (!abaUser) return { sucesso: false, msg: "ERRO: TABELA DE USUÁRIOS NÃO ENCONTRADA." };

    // 1. BUSCA DIRETA (TextFinder): Evita carregar todos os usuários na memória
    const finder = abaUser.getRange("C:C").createTextFinder(emailLimpo).matchEntireCell(true).findNext();

    if (!finder) {
      return { sucesso: false, msg: "E-MAIL NÃO LOCALIZADO NO SISTEMA." }; 
    }

    const linhaUsuario = finder.getRow();
    const dadosLinha = abaUser.getRange(linhaUsuario, 1, 1, 6).getValues()[0];
    
    const usuario = {
      nome: dadosLinha[1],     // Coluna B
      email: emailLimpo,       // Coluna C
      whatsapp: dadosLinha[5]  // Coluna F
    };

    // 2. GERA SENHA TEMPORÁRIA E HASH
    const novaSenhaTexto = Math.random().toString(36).slice(-6).toUpperCase();
    const novaSenhaHash = Utilities.base64Encode(
      Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, novaSenhaTexto)
    );
    
    // 3. ATUALIZA APENAS A CÉLULA DA SENHA (Coluna D / 4)
    abaUser.getRange(linhaUsuario, 4).setValue(novaSenhaHash);

    // 4. DISPARO DE E-MAIL
    if (metodoLimpo === "email") {
      try {
        // Assume que a função enviarEmailRecuperacao existe no seu Code.gs
        enviarEmailRecuperacao(usuario.email, usuario.nome, novaSenhaTexto);
      } catch (e) {
        console.error("Erro ao enviar e-mail: " + e.message);
        // Opcional: mesmo se o e-mail falhar, retornamos os dados para o Front tentar WhatsApp
      }
    }

    return { 
      sucesso: true, 
      msg: metodoLimpo === "email" ? "NOVA SENHA ENVIADA POR E-MAIL!" : "DADOS DE RECUPERAÇÃO GERADOS!",
      metodoUsado: metodoLimpo,
      novaSenha: novaSenhaTexto, // Importante para o Front-end montar o link do Whats
      whatsapp: usuario.whatsapp ? usuario.whatsapp.toString().replace(/\D/g, "") : "",
      nome: usuario.nome 
    };

  } catch (err) {
    console.error("Erro Crítico em recuperarSenha: " + err.message);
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

  // Definimos o assunto e o corpo fora do try principal para que o fallback (catch) tenha acesso a eles
  const assunto = "🔑 Chave de Acesso Temporária - Sistema de Gestão";
  const anoAtual = new Date().getFullYear();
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
        © ${anoAtual} Sistema de Gestão • Notificação Automática
      </div>
    </div>`;

  try {
    MailApp.sendEmail({
      to: email,
      subject: assunto,
      name: "Sistema de Gestão",
      htmlBody: corpoHtml
    });
    return true;
  } catch (e) {
    Logger.log("Falha no MailApp: " + e.message);
    try {
      // Fallback usando GmailApp
      GmailApp.sendEmail(email, assunto, "", {
        htmlBody: corpoHtml,
        name: "Sistema de Gestão"
      });
      return true;
    } catch (err) {
      Logger.log("Falha total no envio: " + err.message);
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
    // 1. Validação de campos obrigatórios
    if (!config.nomeEmpresa || !config.cnpj || !config.telefone) {
      return { 
        sucesso: false, 
        erro: "Campos obrigatórios (Nome, CNPJ/CPF e Telefone) não preenchidos." 
      };
    }

    const ss = SpreadsheetApp.openById(ID_PLANILHA);
    let sheet = ss.getSheetByName("Configuracoes"); // Mantenha o nome exato da aba na planilha

    const cabecalhos = [
      "nomeEmpresa", "cnpj", "endereco", "telefone", 
      "msgLembrete", "msgBoasVindas", "cores", 
      "agendaInicio", "agendaFim", "agendaIntervalo"
    ];

    if (!sheet) {
      sheet = ss.insertSheet("Configuracoes");
      sheet.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
    }

    // 2. Montagem dos dados
    const dadosLinha = [
      config.nomeEmpresa,
      config.cnpj,
      config.endereco || "",
      config.telefone,
      config.msgLembrete || "",
      config.msgBoasVindas || "",
      typeof config.cores === 'string' ? config.cores : JSON.stringify(config.cores),
      config.agendaInicio || "08:00",
      config.agendaFim || "20:00",
      config.agendaIntervalo || "30"
    ];

    // 3. Salva na linha 2
    sheet.getRange(2, 1, 1, dadosLinha.length).setValues([dadosLinha]);

    // >>> 4. O PULO DO GATO: LIMPAR O CACHE GLOBAL <<<
    // Isso força a função 'buscarConfiguracoesParaInjecao' a ler o novo nome/cores no próximo include
    CACHE_CONFIG = null;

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
 * Busca apenas os dados necessários para a tabela de usuários
 */
function buscarUsuarios() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Usuarios");
    if (!sheet) throw new Error("Aba Usuarios não encontrada");
    
    const dados = sheet.getDataRange().getValues();
    if (dados.length <= 1) return [];
    
    // Filtramos e mapeamos para não enviar o Hash da senha para o navegador (Segurança!)
    return dados.slice(1).map(r => ({
      id: String(r[0] || ""),
      nome: String(r[1] || ""),
      email: String(r[2] || ""),
      nivel: String(r[4] || "Leitura"),
      whatsapp: String(r[5] || "")
    }));
  } catch (e) {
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

/**
 * Salva ou Atualiza Usuário (Otimizada)
 */
function salvarUsuario(dados) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Usuarios");
    const senhaHash = dados.senha ? Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, dados.senha)) : null;

    if (dados.id) {
      // Busca a linha exata pelo ID na Coluna A
      const finder = sheet.getRange("A:A").createTextFinder(dados.id).matchEntireCell(true).findNext();
      if (finder) {
        const linha = finder.getRow();
        // Atualiza campos específicos (evita sobrescrever o ID)
        sheet.getRange(linha, 2, 1, 2).setValues([[dados.nome, dados.email]]); // Col B e C
        sheet.getRange(linha, 5, 1, 2).setValues([[dados.nivel, dados.whatsapp]]); // Col E e F
        
        if (senhaHash) sheet.getRange(linha, 4).setValue(senhaHash); // Col D
        return { sucesso: true, msg: "Usuário atualizado com sucesso!" };
      }
    } else {
      // Novo usuário
      const novoId = "U" + Utilities.formatDate(new Date(), "GMT-3", "yyyyMMddHHmmss");
      sheet.appendRow([novoId, dados.nome, dados.email, senhaHash, dados.nivel, dados.whatsapp]);
      return { sucesso: true, msg: "Novo usuário cadastrado!" };
    }
  } catch (e) {
    return { sucesso: false, msg: "Erro: " + e.message };
  }
}

/**
 * Exclui Usuário (Busca Direta)
 */
function excluirUsuario(id) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Usuarios");
  const finder = sheet.getRange("A:A").createTextFinder(id).matchEntireCell(true).findNext();
  
  if (finder) {
    sheet.deleteRow(finder.getRow());
    return { sucesso: true, msg: "Usuário removido!" };
  }
  return { sucesso: false, msg: "Usuário não encontrado." };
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
    const ss = SpreadsheetApp.openById(ID_PLANILHA);
    const sheet = ss.getSheetByName("CLIENTES"); // Mantive o nome original da sua aba
    if (!sheet) return null;

    const idBusca = id ? id.toString().trim() : "";
    if (!idBusca) return null;

    // USA O FINDER: Vai direto na linha certa sem ler a planilha toda
    const finder = sheet.getRange("A:A").createTextFinder(idBusca).matchEntireCell(true).findNext();
    
    if (!finder) return null;
    
    const linha = finder.getRow();
    // Pega apenas a linha encontrada (da coluna 1 até a 12, que é a coluna L da foto)
    const r = sheet.getRange(linha, 1, 1, 12).getValues()[0];
    
    return {
      id: r[0], 
      nome: r[1],
      datanasc: r[2] instanceof Date ? Utilities.formatDate(r[2], "GMT-3", "dd/MM/yyyy") : r[2],
      telefone: r[3], 
      documento: r[4], 
      cep: r[5], 
      endereco: r[6],
      numero: r[7], 
      bairro: r[8], 
      cidade: r[9], 
      obs: r[10],
      foto: r[11] // Coluna L (Foto)
    };

  } catch (e) { 
    console.error("Erro ao buscar cliente: " + e.message);
    return null; 
  }
}

/**
 * SALVA OU ATUALIZA CLIENTE (Sincronizado com ID_PASTA_FOTOS)
 */
function salvarCliente(dados) {
  try {
    const ss = SpreadsheetApp.openById(ID_PLANILHA);
    const sheet = ss.getSheetByName("CLIENTES");
    
    // 1. TRATAMENTO DA DATA
    let dataParaGravar = "";
    if (dados.datanasc) {
      const partes = dados.datanasc.split('/');
      if(partes.length === 3) dataParaGravar = new Date(partes[2], partes[1] - 1, partes[0]);
    }

    // 2. LÓGICA DA FOTO
    let fotoBase64Completa = dados.fotoBase64Full || dados.fotoUrlExistente || "";

    // Prepara a linha (Array)
    let novaLinha = [
      dados.id,           // A
      dados.nome,         // B
      dataParaGravar,     // C
      dados.telefone,     // D
      dados.documento,    // E
      dados.cep,          // F
      dados.endereco,     // G
      dados.numero,       // H
      dados.bairro,       // I
      dados.cidade,       // J
      dados.obs,          // K
      fotoBase64Completa  // L
    ];

    // 3. EDIÇÃO (Usa TextFinder para não ler a planilha toda)
    if (dados.id && dados.id !== "") {
      const finder = sheet.getRange("A:A").createTextFinder(dados.id).matchEntireCell(true).findNext();
      
      if (finder) {
        const linha = finder.getRow();
        // Grava apenas na linha específica encontrada
        sheet.getRange(linha, 1, 1, 12).setValues([novaLinha]);
        return { sucesso: true, msg: "Cliente atualizado com sucesso!", foto: fotoBase64Completa };
      }
    } 
    
    // 4. NOVO CADASTRO
    const novoId = "CLI-" + Utilities.formatDate(new Date(), "GMT-3", "yyyyMMddHHmmss");
    novaLinha[0] = novoId; 
    sheet.appendRow(novaLinha);
    
    return { sucesso: true, msg: "Novo cliente cadastrado!", foto: fotoBase64Completa };
    
  } catch (e) {
    return { sucesso: false, msg: "Erro ao salvar cliente: " + e.message };
  }
}

function excluirCliente(id) {
  try {
    const ss = SpreadsheetApp.openById(ID_PLANILHA);
    const sheet = ss.getSheetByName("CLIENTES");
    
    const idBusca = id ? id.toString().trim() : "";
    if (!idBusca) return { sucesso: false, msg: "ID inválido." };

    // Localiza a célula do ID na coluna A
    const finder = sheet.getRange("A:A").createTextFinder(idBusca).matchEntireCell(true).findNext();
    
    if (finder) {
      sheet.deleteRow(finder.getRow());
      return { sucesso: true, msg: "Cliente removido com sucesso!" };
    }
    
    return { sucesso: false, msg: "Cliente não encontrado para exclusão." };
  } catch (e) {
    return { sucesso: false, msg: "Erro ao excluir: " + e.message };
  }
}

/* =========================================
   Busca todos os profissionais para a tabela
========================================= */
function limparCacheGeral() {
  CacheService.getScriptCache().remove("lista_profissionais");
  console.log("Cache limpo com sucesso!");
}
/**
 * MÓDULO DE PROFISSIONAIS - BACKEND (REVISADO)
 */

function buscarProfissionais(ignorarCache = false) { // Adicionado parâmetro
  const cache = CacheService.getScriptCache();
  
  // 1. Só tenta buscar no cache se NÃO for para ignorar
  if (!ignorarCache) {
    try {
      const cached = cache.get("lista_profissionais");
      if (cached) {
        const parsed = JSON.parse(cached);
        if (Array.isArray(parsed) && parsed.length > 0) return parsed;
      }
    } catch (e) { cache.remove("lista_profissionais"); }
  }

  // 2. Busca na Planilha
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Profissionais");
  if (!sheet) return [];
  
  const dados = sheet.getDataRange().getValues();
  const lista = [];
  
  if (dados.length <= 1) return [];

  for (let i = 1; i < dados.length; i++) {
    if (dados[i][0]) { 
      lista.push({
        id: String(dados[i][0]),
        nome: String(dados[i][1] || "Sem Nome"),
        telefone: String(dados[i][2] || ""),
        categoria: String(dados[i][3] || ""),
        foto: String(dados[i][4] || ""), // Garante que o ID do Drive seja String
        status: String(dados[i][5] || "Agenda aberto"),
        escala: String(dados[i][6] || ""),
        pin: String(dados[i][7] || "")
      });
    }
  }
  
  // 3. Salva no cache
  try {
    const stringLista = JSON.stringify(lista);
    if (stringLista.length < 90000) {
      cache.put("lista_profissionais", stringLista, 1800);
    }
  } catch(e) { console.warn("Cache ignorado."); }

  return lista;
}

function buscarProfissionalPorId(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Profissionais");
  const dados = sheet.getDataRange().getValues();

  // Percorre os dados (mais seguro que TextFinder para IDs mistos)
  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][0]) === String(id)) {
      return {
        id: String(dados[i][0]),
        nome: dados[i][1],
        telefone: dados[i][2],
        categoria: dados[i][3],
        foto: String(dados[i][4] || ""), // ID da foto
        status: dados[i][5],
        escala: String(dados[i][6] || ""),
        pin: String(dados[i][7] || "")
      };
    }
  }
  return null;
}

function salvarProfissional(dados) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Profissionais"); 
    
    // 1. ID DA PASTA
    var pastaId = "1ZB8PC_ISV8ROoLOoW6CsEh5-2JOX4yrv"; 
    
    // idDrive começa com a foto que já existia (fotoVelha)
    var idDrive = dados.fotoVelha || ""; 

    // 2. Processamento da Foto Nova
    if (dados.fotoNova && dados.fotoNova.toString().indexOf("base64") > -1) {
      var pasta = DriveApp.getFolderById(pastaId);
      
      var partes = dados.fotoNova.split(',');
      var contentType = partes[0].substring(5, partes[0].indexOf(';'));
      var bytes = Utilities.base64Decode(partes[1]);
      
      var nomeArquivo = "foto_" + dados.nome.replace(/\s+/g, '_') + "_" + new Date().getTime() + ".jpg";
      var blob = Utilities.newBlob(bytes, contentType, nomeArquivo);
      
      var arquivoNovo = pasta.createFile(blob);
      var novoIdDrive = arquivoNovo.getId(); 

      // --- AQUI ENTRA A LIMPEZA ---
      // Se conseguimos criar a foto nova E existia uma foto antiga, deletamos a antiga
      if (dados.fotoVelha && dados.fotoVelha.length > 10 && !dados.fotoVelha.includes("http")) {
        try {
          // Move para a lixeira para não ocupar espaço
          DriveApp.getFileById(dados.fotoVelha).setTrashed(true);
        } catch (e) {
          console.warn("Não foi possível deletar a foto antiga (talvez já tenha sido removida): " + dados.fotoVelha);
        }
      }

      // Atualizamos a variável para salvar o NOVO ID na planilha
      idDrive = novoIdDrive;
    }

    // 3. Localiza ou Cria a Linha
    var dadosPlanilha = sheet.getDataRange().getValues();
    var linhaDestino = -1;

    for (var i = 1; i < dadosPlanilha.length; i++) {
      if (dadosPlanilha[i][0].toString() == dados.id.toString()) { 
        linhaDestino = i + 1;
        break;
      }
    }

    if (linhaDestino == -1) {
      linhaDestino = sheet.getLastRow() + 1;
      var novoId = dados.id || "PROF_" + Utilities.formatDate(new Date(), "GMT-3", "yyyyMMddHHmmss");
      sheet.getRange(linhaDestino, 1).setValue(novoId);
    }

    // 4. Grava os dados (B até H)
    var valoresRecolhidos = [
      dados.nome,      // B (2)
      dados.telefone,  // C (3)
      dados.categoria, // D (4)
      idDrive,         // E (5) - NOVO ID OU O ANTIGO SE NÃO MUDOU
      dados.status,    // F (6)
      dados.escala,    // G (7)
      dados.pin        // H (8)
    ];
    
    sheet.getRange(linhaDestino, 2, 1, 7).setValues([valoresRecolhidos]);

    // 5. LIMPEZA DE CACHE
    var cache = CacheService.getScriptCache();
    cache.remove("lista_profissionais"); 

    return "Sucesso";

  } catch (erro) {
    console.error("Erro ao salvar profissional: " + erro.message);
    return "Erro: " + erro.message;
  }
}

function excluirProfissional(id, idFoto) {
  try {
    // 1. Sua lógica atual de excluir da planilha
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Profissionais"); // Ajuste para o nome da sua aba
    const dados = sheet.getDataRange().getValues();
    
    for (let i = 1; i < dados.length; i++) {
      if (dados[i][0].toString() === id.toString()) {
        sheet.deleteRow(i + 1);
        break;
      }
    }

    // 2. Lógica para apagar a foto do Drive
    if (idFoto) {
      try {
        const arquivo = DriveApp.getFileById(idFoto);
        arquivo.setTrashed(true); // Move para a lixeira (mais seguro)
      } catch (e) {
        console.warn("Arquivo de foto não encontrado ou sem permissão:", idFoto);
      }
    }

    return { sucesso: true, msg: "Profissional e foto removidos!" };
  } catch (err) {
    return { sucesso: false, msg: "Erro ao excluir: " + err.message };
  }
}

function removerFotoProfJS() {
  // Apenas limpa as referências locais
  imgBase64Global = null; 
  
  const inputBtn = document.getElementById('prof_foto_file');
  const inputUrl = document.getElementById('prof_foto_url');
  const preview = document.getElementById('preview_prof_foto');

  if (inputBtn) inputBtn.value = "";
  if (inputUrl) inputUrl.value = ""; 
  
  if (preview) {
    preview.innerHTML = `<i class="bi bi-person-bounding-box text-muted" style="font-size: 3.5rem;"></i>`;
  }
}

/**
 * Função para apagar arquivo do Drive
 */
function deletarArquivoDrive(idArquivo) {
  if (!idArquivo) return;
  
  try {
    // Busca o arquivo pelo ID
    var arquivo = DriveApp.getFileById(idArquivo);
    
    // Envia para a lixeira (Trashed) - É mais seguro que deletar permanentemente
    arquivo.setTrashed(true);
    
    return { sucesso: true, msg: "Arquivo removido" };
  } catch (e) {
    console.error("Erro ao deletar: " + e.message);
    throw "Não foi possível encontrar ou deletar o arquivo no Drive.";
  }
}

function atualizarPerfilProfissional(dados) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Profissionais");
    const pinBusca = dados.pin ? dados.pin.toString().trim() : "";

    const finder = sheet.getRange("H:H").createTextFinder(pinBusca).matchEntireCell(true).findNext();

    if (!finder) return { sucesso: false, msg: "Profissional não localizado." };
    const linha = finder.getRow();

    // Em vez de 3 setValues, fazemos um ajuste cirúrgico nas colunas B, C, D, E
    // Nome (Col B), Telefone (Col C), Categoria (Col D), Foto (Col E)
    const nomeUp = dados.nome.toString().toUpperCase();
    sheet.getRange(linha, 2, 1, 4).setValues([[
      nomeUp, 
      dados.telefone || "", 
      dados.categoria || "", // mantendo a categoria atual
      dados.fotoBase64 || ""
    ]]);

    CacheService.getScriptCache().remove("lista_profissionais");

    return { 
      sucesso: true, 
      nomeNovo: nomeUp,
      msg: "Perfil atualizado com sucesso!" 
    };
  } catch (e) {
    return { sucesso: false, msg: "Erro: " + e.toString() };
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

    // 1. Localiza a coluna de Status dinamicamente
    const cabecalho = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const colStatus = cabecalho.findIndex(nome => 
      nome.toString().trim() === "Status/Ativo" || nome.toString().toUpperCase() === "STATUS"
    ) + 1;

    if (colStatus === 0) return { sucesso: false, msg: "Coluna de Status não encontrada." };

    // 2. Localiza a linha do profissional pelo ID (Coluna A)
    const finder = sheet.getRange("A:A").createTextFinder(id.toString().trim()).matchEntireCell(true).findNext();

    if (finder) {
      sheet.getRange(finder.getRow(), colStatus).setValue(novoStatus);
      CacheService.getScriptCache().remove("lista_profissionais");
      return { sucesso: true };
    }
    
    return { sucesso: false, msg: "Profissional não encontrado." };
  } catch (e) {
    return { sucesso: false, msg: e.message };
  }
}

function atualizarEscalaProf(id, novaEscala) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Profissionais");
  
  // TextFinder para ser mais rápido
  const finder = sheet.getRange("A:A").createTextFinder(id.toString()).matchEntireCell(true).findNext();
  if (!finder) return { sucesso: false, msg: "Profissional não encontrado" };

  const cabecalho = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const colEscala = cabecalho.indexOf("Escala") + 1;

  if (colEscala === 0) return { sucesso: false, msg: "Coluna Escala não encontrada" };

  sheet.getRange(finder.getRow(), colEscala).setValue(novaEscala);
  
  // LIMPA O CACHE para refletir a mudança na hora
  CacheService.getScriptCache().remove("lista_profissionais");
  return { sucesso: true };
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
  const cache = CacheService.getScriptCache();
  const cached = cache.get("lista_servicos");
  
  // Se estiver no cache, retorna o objeto pronto imediatamente
  if (cached) return JSON.parse(cached); 

  try {
    const ss = SpreadsheetApp.openById(ID_PLANILHA);
    const sheet = ss.getSheetByName("Serviços");
    if (!sheet) return [];

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];

    // Pegamos os dados (id, nome, categoria, duracao, preco)
    const dados = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
    
    // Mapeia para o formato de objeto que seu front-end já espera
    const resultado = dados.map(linha => ({
      id:        linha[0],
      nome:      linha[1],
      categoria: linha[2],
      duracao:   linha[3],
      preco:     linha[4]
    })).filter(s => s.id);

    // Salva no cache por 30 minutos (1800 segundos) para a próxima vez ser instantâneo
    cache.put("lista_servicos", JSON.stringify(resultado), 1800);
    
    return resultado;
    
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
    
    if (!sheet) {
      sheet = ss.insertSheet("Serviços");
      sheet.appendRow(["ID", "NOME", "CATEGORIA", "DURACAO", "PRECO"]);
    }

    const valores = sheet.getDataRange().getValues();
    let linhaDestino = -1;
    const id = dados.id || "SERV-" + new Date().getTime();

    if (dados.id) {
      for (let i = 1; i < valores.length; i++) {
        if (valores[i][0].toString() === dados.id.toString()) {
          linhaDestino = i + 1;
          break;
        }
      }
    }

    const linhaDados = [
      id, 
      dados.nome.toString().toUpperCase(), 
      dados.categoria, 
      dados.duracao, 
      dados.preco
    ];

    if (linhaDestino > -1) {
      sheet.getRange(linhaDestino, 1, 1, 5).setValues([linhaDados]);
      
      // >>> LIMPA O CACHE AQUI (ATUALIZAÇÃO) <<<
      CacheService.getScriptCache().remove("lista_servicos");
      
      return { sucesso: true, msg: "Serviço atualizado com sucesso!" };
    } else {
      sheet.appendRow(linhaDados);
      
      // >>> LIMPA O CACHE AQUI (NOVO CADASTRO) <<<
      CacheService.getScriptCache().remove("lista_servicos");
      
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
    
    // Em vez de baixar tudo, usamos o Finder para achar a célula exata com o ID
    const celula = sheet.getRange("A:A").createTextFinder(id).matchEntireCell(true).findNext();
    
    if (celula) {
      const linha = celula.getRow();
      // Lemos apenas as 5 colunas daquela linha específica
      const dadosLinha = sheet.getRange(linha, 1, 1, 5).getValues()[0];
      
      return { 
        id:        dadosLinha[0], 
        nome:      dadosLinha[1], 
        categoria: dadosLinha[2], 
        duracao:   dadosLinha[3], 
        preco:     dadosLinha[4] 
      };
    }
    return null;
  } catch (e) {
    console.error("Erro ao buscar serviço por ID: " + e.message);
    return null;
  }
}

// 4. EXCLUIR SERVIÇO
function excluirServico(id) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Serviços");
    if (!sheet) return { sucesso: false, msg: "Aba não encontrada." };
    
    // Também usamos o Finder aqui para evitar o loop 'for' lento
    const celula = sheet.getRange("A:A").createTextFinder(id).matchEntireCell(true).findNext();
    
    if (celula) {
      sheet.deleteRow(celula.getRow());
      
      // >>> LIMPA O CACHE AQUI <<<
      // Essencial para que a lista de serviços no front-end atualize sem o item deletado
      CacheService.getScriptCache().remove("lista_servicos");
      
      return { sucesso: true, msg: "Serviço removido com sucesso!" };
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
    const sheetAgend = ss.getSheetByName("Agendamentos");
    const sheetComandas = ss.getSheetByName("Comandas"); 
    if (!sheetAgend) return [];

    const dadosAgend = sheetAgend.getDataRange().getValues();
    const dadosComandas = sheetComandas ? sheetComandas.getDataRange().getValues() : [];
    const fusoBR = "GMT-3";

    // --- O PULO DO GATO: Criar um mapa de comandas primeiro ---
    // Agrupamos tudo o que é comanda por ID de Agendamento uma única vez
    const mapaComandas = {};
    if (dadosComandas.length > 1) {
      for (let i = 1; i < dadosComandas.length; i++) {
        const idAgend = String(dadosComandas[i][5]); // Coluna F
        if (!mapaComandas[idAgend]) {
          mapaComandas[idAgend] = { servicos: [], soma: 0, duracao: 0 };
        }
        mapaComandas[idAgend].servicos.push(String(dadosComandas[i][2]));
        
        let v = String(dadosComandas[i][3]).replace(/[R$\s.]/g, '').replace(',', '.');
        mapaComandas[idAgend].soma += (parseFloat(v) || 0);
        
        let d = parseInt(String(dadosComandas[i][4]).replace(/\D/g, "")) || 0;
        mapaComandas[idAgend].duracao += d;
      }
    }

    // Agora processamos os agendamentos consultando o mapa (muito rápido)
    return dadosAgend.slice(1).map((linha) => {
      if (!linha[0] || !linha[1]) return null;
      
      const idAgendamento = String(linha[0]);
      const comandaRelacionada = mapaComandas[idAgendamento] || null;

      let servicoFinal = (comandaRelacionada && comandaRelacionada.servicos.length > 0) 
                         ? comandaRelacionada.servicos.join("<br>") : String(linha[2]);
      
      let valorFinal = (comandaRelacionada && comandaRelacionada.soma > 0) 
                       ? comandaRelacionada.soma : (parseFloat(String(linha[6]).replace(/[R$\s.]/g, '').replace(',', '.')) || 0);
      
      let duracaoFinal = (comandaRelacionada && comandaRelacionada.duracao > 0) 
                         ? comandaRelacionada.duracao : (parseInt(String(linha[7]).replace(/\D/g, "")) || 30);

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
        duracao: duracaoFinal,
        status: String(linha[8] || "Agendado"),
        obs: String(linha[9] || "")
      };
    }).filter(item => item !== null);
    
  } catch (e) {
    console.error("Erro ao buscar agendamentos: " + e.message);
    return [];
  }
}

// 2. SALVAR OU ATUALIZAR AGENDAMENTO
function salvarAgendamento(dados) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("Agendamentos");
    if (!sheet) return { sucesso: false, msg: "Aba não encontrada" };

    const id = dados.id || "AGEN-" + new Date().getTime();
    const linhaDados = [
      id.toString(), dados.cliente.toString(), dados.servico.toString(),
      dados.profissional.toString(), "'" + dados.data.toString(),
      "'" + dados.hora.toString(), dados.valor.toString(),
      dados.duracao.toString(), dados.status.toString(), (dados.obs || "").toString()
    ];

    // Busca rápida pelo ID
    const finder = sheet.getRange("A:A").createTextFinder(id).matchEntireCell(true).findNext();

    if (finder) {
      sheet.getRange(finder.getRow(), 1, 1, 10).setValues([linhaDados]);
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
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetAgend = ss.getSheetByName("Agendamentos");
    if (!sheetAgend) return null;

    const idBusca = id ? id.toString().trim() : "";
    if (!idBusca) return null;

    // 1. Localiza a linha exata do agendamento sem ler o resto
    const finder = sheetAgend.getRange("A:A").createTextFinder(idBusca).matchEntireCell(true).findNext();
    
    if (!finder) return null;

    const linha = finder.getRow();
    const r = sheetAgend.getRange(linha, 1, 1, 10).getValues()[0];
    const fusoBR = "GMT-3";

    // 2. Busca informações complementares na aba Comandas apenas para este ID
    const sheetComandas = ss.getSheetByName("Comandas");
    let servicosComanda = [];
    let somaComanda = 0;
    let duracaoTotalComanda = 0;

    if (sheetComandas) {
      const dadosComandas = sheetComandas.getDataRange().getValues();
      for (let i = 1; i < dadosComandas.length; i++) {
        if (String(dadosComandas[i][5]) === idBusca) { // Coluna F da Comanda
          servicosComanda.push(String(dadosComandas[i][2]));
          
          let v = String(dadosComandas[i][3]).replace(/[R$\s.]/g, '').replace(',', '.');
          somaComanda += (parseFloat(v) || 0);

          let d = parseInt(String(dadosComandas[i][4]).replace(/\D/g, "")) || 0;
          duracaoTotalComanda += d;
        }
      }
    }

    // 3. Define valores finais (Igual à lógica da busca geral, mas apenas para este item)
    let servicoFinal = servicosComanda.length > 0 ? servicosComanda.join("<br>") : String(r[2]);
    let valorFinal = somaComanda > 0 ? somaComanda : (parseFloat(String(r[6]).replace(/[R$\s.]/g, '').replace(',', '.')) || 0);
    let duracaoFinal = duracaoTotalComanda > 0 ? duracaoTotalComanda : (parseInt(String(r[7]).replace(/\D/g, "")) || 30);

    let dataFormatada = r[4] instanceof Date ? Utilities.formatDate(r[4], fusoBR, "yyyy-MM-dd") : String(r[4]).split(" ")[0].trim();
    let vHora = r[5];
    let horaFormatada = vHora instanceof Date ? Utilities.formatDate(vHora, fusoBR, "HH:mm") : (String(vHora).match(/\d{2}:\d{2}/) ? String(vHora).match(/\d{2}:\d{2}/)[0] : String(vHora));

    return {
      id: idBusca,
      cliente: String(r[1]),
      servico: servicoFinal, 
      profissional: String(r[3]),
      data: dataFormatada,
      hora: horaFormatada, 
      valor: valorFinal,
      duracao: duracaoFinal,
      status: String(r[8] || "Agendado"),
      obs: String(r[9] || "")
    };

  } catch (e) {
    console.error("Erro ao buscar agendamento por ID: " + e.message);
    return null;
  }
}

// 4. EXCLUIR AGENDAMENTO (Versão Blindada)
function excluirAgendamento(id) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Agendamentos");
    const idBusca = id ? id.toString().trim() : "";
    if (!idBusca) return { sucesso: false, msg: "ID vazio." };

    const finder = sheet.getRange("A:A").createTextFinder(idBusca).matchEntireCell(true).findNext();

    if (finder) {
      sheet.deleteRow(finder.getRow());
      return { sucesso: true, msg: "Agendamento cancelado!" };
    }
    return { sucesso: false, msg: "Agendamento não encontrado." };
  } catch (e) { 
    return { sucesso: false, msg: "Erro: " + e.message }; 
  }
}

// FUNÇÕES DE APOIO
function buscarDadosParaAgendamento() {
  try {
    // Essa função centraliza as buscas. 
    // Certifique-se de que as funções abaixo também foram otimizadas com CacheService.
    return {
      clientes: buscarClientesParaSelect(),
      servicos: buscarServicosParaSelect(),
      profissionais: buscarProfissionaisParaSelect()
    };
  } catch (e) { 
    console.error("Erro ao carregar dados do formulário: " + e.message);
    return { clientes: [], servicos: [], profissionais: [] }; 
  }
}

function obterTemposServicos(nomes) {
  const cache = CacheService.getScriptCache();
  const cached = cache.get("mapa_tempos_servicos");
  let mapa;

  if (cached) {
    mapa = JSON.parse(cached);
  } else {
    // Se não estiver no cache, busca na planilha e constrói o mapa
    const ss = SpreadsheetApp.openById(ID_PLANILHA);
    const sheet = ss.getSheetByName("Serviços");
    const dados = sheet.getDataRange().getValues();
    
    mapa = {};
    dados.slice(1).forEach(linha => {
      let nomePlanilha = linha[1].toString().trim().toUpperCase();
      mapa[nomePlanilha] = parseInt(linha[3]) || 30;
    });
    
    // Guarda o mapa de tempos no cache por 30 minutos
    cache.put("mapa_tempos_servicos", JSON.stringify(mapa), 1800);
  }
  
  // Retorna apenas os tempos dos nomes solicitados
  let resultado = {};
  nomes.forEach(n => {
    let busca = n.toString().trim().toUpperCase();
    resultado[n] = mapa[busca] || 30;
  });
  
  return resultado;
}

function atualizarDuracaoAgendamento(id, novaDuracao, novoValor) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Agendamentos");
    if (!sheet) return { sucesso: false, msg: "Aba não encontrada" };

    const idBusca = id ? id.toString().trim() : "";
    if (!idBusca) return { sucesso: false, msg: "ID inválido" };

    // BUSCA RÁPIDA: Vai direto na linha sem ler a planilha toda
    const finder = sheet.getRange("A:A").createTextFinder(idBusca).matchEntireCell(true).findNext();
    
    if (finder) {
      const linha = finder.getRow();
      
      // OTIMIZAÇÃO: Atualizamos as colunas G e H (7 e 8) de uma só vez
      // getRange(linha, colunaInicial, numLinhas, numColunas)
      sheet.getRange(linha, 7, 1, 2).setValues([[novoValor, novaDuracao]]);
      
      return { sucesso: true };
    }
    
    return { sucesso: false, msg: "Agendamento não localizado" };
  } catch (e) {
    console.error("Erro ao atualizar duração: " + e.message);
    return { sucesso: false, msg: e.message };
  }
}

function buscarClientesParaSelect() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get("select_clientes");
  if (cached) return JSON.parse(cached);

  const ss = SpreadsheetApp.openById(ID_PLANILHA);
  const sheet = ss.getSheetByName("CLIENTES"); // Padronizado para maiúsculo
  if (!sheet) return [];
  
  const dados = sheet.getDataRange().getValues();
  const lista = dados.slice(1).map(r => r[1]).filter(String).sort();
  
  cache.put("select_clientes", JSON.stringify(lista), 1800);
  return lista;
}

function buscarServicosParaSelect() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get("select_servicos");
  if (cached) return JSON.parse(cached);

  const ss = SpreadsheetApp.openById(ID_PLANILHA);
  const sheet = ss.getSheetByName("Serviços");
  if (!sheet) return [];
  
  const dados = sheet.getDataRange().getValues();
  const lista = dados.slice(1)
    .map(r => ({ nome: r[1], categoria: r[2], duracao: r[3], preco: r[4] }))
    .filter(s => s.nome);
  
  cache.put("select_servicos", JSON.stringify(lista), 1800);
  return lista;
}

function buscarProfissionaisParaSelect() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get("select_profissionais");
  if (cached) return JSON.parse(cached);

  const ss = SpreadsheetApp.openById(ID_PLANILHA);
  const sheet = ss.getSheetByName("Profissionais");
  if (!sheet) return [];
  
  const dados = sheet.getDataRange().getValues();
  const lista = dados.slice(1)
    .filter(r => r[1])
    .map(r => ({
      nome: r[1],
      categoria: r[3]
    }))
    .sort((a, b) => a.nome.localeCompare(b.nome));
  
  cache.put("select_profissionais", JSON.stringify(lista), 1800);
  return lista;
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

function salvarProduto(dados) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("Produtos");
    
    if (!sheet) {
      sheet = ss.insertSheet("Produtos");
      sheet.appendRow(["ID", "NOME", "PREÇO", "BARCODE", "FOTO", "STATUS"]);
    }
    
    const idProcurado = dados.id ? String(dados.id).trim() : "";
    const fotoFinal = dados.fotoBase64Full || dados.fotoUrlExistente || "";

    const novaLinha = [
      idProcurado || "PROD_" + new Date().getTime(), 
      dados.nome,
      dados.preco,
      dados.barcode,
      fotoFinal,
      dados.status || "Ativo"
    ];

    // BUSCA RÁPIDA pelo ID na Coluna A
    const finder = sheet.getRange("A:A").createTextFinder(idProcurado).matchEntireCell(true).findNext();

    if (idProcurado !== "" && finder) {
      sheet.getRange(finder.getRow(), 1, 1, novaLinha.length).setValues([novaLinha]);
      
      // LIMPA CACHE
      CacheService.getScriptCache().remove("lista_produtos");
      return { sucesso: true, msg: "Produto atualizado com sucesso!" };
    } else {
      sheet.appendRow(novaLinha);
      
      // LIMPA CACHE
      CacheService.getScriptCache().remove("lista_produtos");
      return { sucesso: true, msg: "Produto cadastrado com sucesso!" };
    }
  } catch (e) {
    return { sucesso: false, msg: "Erro: " + e.message };
  }
}

function buscarProdutos() {
  try {
    const cache = CacheService.getScriptCache();
    const cached = cache.get("lista_produtos");
    if (cached) return JSON.parse(cached);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Produtos");
    if (!sheet) return [];
    
    const dados = sheet.getDataRange().getValues();
    if (dados.length <= 1) return []; 
    
    const lista = dados.slice(1).map(linha => ({
      id: linha[0],
      nome: linha[1],
      preco: linha[2],
      barcode: linha[3],
      foto: linha[4] || "",
      status: linha[5] || "Ativo"
    }));

    // Guarda no cache por 30 minutos
    cache.put("lista_produtos", JSON.stringify(lista), 1800);
    return lista;
  } catch(e) {
    return [];
  }
}

function buscarProdutoPorCodigo(codigo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Produtos");
  if (!sheet) return null;

  // Busca direto pelo Código de Barras na Coluna D (Coluna 4)
  const finder = sheet.getRange("D:D").createTextFinder(codigo).matchEntireCell(true).findNext();
  
  if (finder) {
    const r = sheet.getRange(finder.getRow(), 1, 1, 6).getValues()[0];
    return { id: r[0], nome: r[1], preco: r[2], barcode: r[3], foto: r[4], status: r[5] };
  }
  return null;
}

function buscarProdutoPorId(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Produtos");
  
  const finder = sheet.getRange("A:A").createTextFinder(id).matchEntireCell(true).findNext();
  
  if (finder) {
    const r = sheet.getRange(finder.getRow(), 1, 1, 6).getValues()[0];
    return { id: r[0], nome: r[1], preco: r[2], barcode: r[3], foto: r[4], status: r[5] };
  }
  return null;
}

function excluirProduto(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Produtos");
  const finder = sheet.getRange("A:A").createTextFinder(id).matchEntireCell(true).findNext();
  
  if (finder) {
    sheet.deleteRow(finder.getRow());
    CacheService.getScriptCache().remove("lista_produtos");
    return { sucesso: true, msg: "Produto removido!" };
  }
  return { sucesso: false, msg: "Produto não encontrado." };
}

function processarFechamentoComanda(dados) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hoje = new Date();
    const idAgendamento = dados.idAgendamento.toString();
    
    const sheetComandas = ss.getSheetByName("Comandas");
    const sheetFin = ss.getSheetByName("Financeiro");
    const sheetAgenda = ss.getSheetByName("Agendamentos");

    if (!sheetComandas || !sheetFin || !sheetAgenda) {
      throw new Error("Aba não encontrada.");
    }

    // --- PASSO 2: LIMPEZA OTIMIZADA ---
    // Em vez de deleteRow em loop (que é lento), filtramos e regravamos ou removemos
    const dadosComandas = sheetComandas.getDataRange().getValues();
    for (let i = dadosComandas.length - 1; i >= 1; i--) {
      if (dadosComandas[i][5].toString() === idAgendamento) {
        sheetComandas.deleteRow(i + 1);
      }
    }

    // --- PASSO 3: GRAVAÇÃO EM BLOCO (MUITO MAIS RÁPIDO) ---
    if (dados.itens && dados.itens.length > 0) {
      const novasLinhasComanda = dados.itens.map(item => [
        hoje, 
        dados.cliente, 
        item.nome, 
        item.preco, 
        item.tipo, 
        idAgendamento, 
        item.tempo || 0
      ]);
      // Grava todos os itens de uma só vez
      sheetComandas.getRange(sheetComandas.getLastRow() + 1, 1, novasLinhasComanda.length, 7).setValues(novasLinhasComanda);
    }

    // --- PASSO 4: FINANCEIRO ---
    sheetFin.appendRow([
      hoje, dados.cliente, "Fechamento Comanda - Ref: " + idAgendamento, 
      "Receita", dados.total, "Entrada", dados.pagamento 
    ]);
   
    // --- PASSO 5: ATUALIZAÇÃO CIRÚRGICA DA AGENDA ---
    const finder = sheetAgenda.getRange("A:A").createTextFinder(idAgendamento).matchEntireCell(true).findNext();
    
    if (finder) {
      const linha = finder.getRow();
      // Atualiza Valor (Col 7), Duração (Col 8) e Status (Col 9) de uma só vez!
      // Usamos getRange(linha, colunaInicial, numLinhas, numColunas)
      sheetAgenda.getRange(linha, 7, 1, 3).setValues([[
        dados.total, 
        dados.duracaoTotal, 
        "Concluído"
      ]]);
    } else {
      throw new Error("Agendamento não localizado para atualizar status.");
    }

    // LIMPA O CACHE DA AGENDA (Para refletir o status 'Concluído' e o novo valor na tela)
    CacheService.getScriptCache().remove("lista_agendamentos");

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

  // 1. Identifica o botão corretamente (Prevenção de erro de evento)
  const btn = document.getElementById('btnFinalizarComanda') || event.target;
  const textoOriginal = btn.innerText;
  
  // 2. Cálculo dos totais (Preço e Tempo)
  const total = itensComandaAtual.reduce((acc, item) => acc + (parseFloat(item.preco) || 0), 0);
  const duracaoTotal = itensComandaAtual.reduce((acc, item) => acc + (parseInt(item.tempo) || 0), 0);

  // 3. Captura da forma de pagamento (se houver um campo para isso no seu modal)
  const formaPagamento = document.getElementById('selectPagamento') ? document.getElementById('selectPagamento').value : "Não informado";

  // Bloqueia o botão para evitar cliques duplos (que gerariam cobranças duplicadas)
  btn.disabled = true;
  btn.innerText = "Processando...";

  const dadosParaEnvio = {
    idAgendamento: idAgendamentoAtual,
    cliente: document.getElementById('nomeClienteComanda').innerText,
    itens: itensComandaAtual,
    total: total,
    duracaoTotal: duracaoTotal, // Enviando a nova duração somada
    pagamento: formaPagamento  // Enviando a forma de pagamento para o financeiro
  };

  google.script.run
    .withSuccessHandler(function(resultado) {
      btn.disabled = false;
      btn.innerText = textoOriginal;
      
      // Fecha o modal de forma segura
      const modalElement = document.getElementById('modalComanda');
      const modal = bootstrap.Modal.getInstance(modalElement);
      if (modal) modal.hide();
      
      // Feedback visual
      Swal.fire({ // Se usar SweetAlert, ou use alert comum:
        icon: 'success',
        title: 'Sucesso!',
        text: 'Atendimento finalizado e financeiro atualizado.',
        timer: 2000
      });

      // Recarrega a timeline para mostrar o novo status e tamanho do card
      if (typeof carregarAgendamentos === "function") {
        carregarAgendamentos(); 
      }
    })
    .withFailureHandler(function(err) {
      console.error(err);
      alert("Erro ao finalizar comanda: " + err);
      btn.disabled = false;
      btn.innerText = textoOriginal;
    })
    .processarFechamentoComanda(dadosParaEnvio);
}

function buscarItensComandaSalva(idAgendamento) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const idProcurado = idAgendamento ? idAgendamento.toString().trim() : "";
    if (!idProcurado) return { itens: [], status: "ID Inválido" };

    let statusEncontrado = "Agendado";
    let formaPagtoEncontrada = "";
    let itens = [];

    // 1. BUSCAR STATUS (Otimizado com TextFinder)
    const sheetAge = ss.getSheetByName("Agendamentos");
    const finderAge = sheetAge.getRange("A:A").createTextFinder(idProcurado).matchEntireCell(true).findNext();
    if (finderAge) {
      statusEncontrado = sheetAge.getRange(finderAge.getRow(), 9).getValue() || "Agendado"; // Coluna I (Status)
    }

    // 2. BUSCAR FINANCEIRO (Otimizado com TextFinder na descrição)
    const sheetFin = ss.getSheetByName("Financeiro");
    if (sheetFin) {
      // Procura a descrição que contém o ID (indexOf via TextFinder)
      const finderFin = sheetFin.getRange("C:C").createTextFinder(idProcurado).findNext();
      if (finderFin) {
        formaPagtoEncontrada = sheetFin.getRange(finderFin.getRow(), 7).getValue() || ""; // Coluna G (Pagamento)
      }
    }

    // 3. BUSCAR ITENS NA COMANDA (Otimizado)
    const sheetCom = ss.getSheetByName("Comandas");
    if (sheetCom) {
      const dadosCom = sheetCom.getDataRange().getValues();
      // Como aqui podemos ter VÁRIOS itens para o mesmo ID, o filter ainda é útil, 
      // mas apenas se o volume de comandas "abertas/recentes" for gerenciável.
      itens = dadosCom
        .filter(linha => linha[5] && linha[5].toString().trim() === idProcurado)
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
    console.error("Erro buscarItensComandaSalva: " + e.toString());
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

    // 1. STATUS (Busca direta na Coluna A)
    const sheetAge = ss.getSheetByName("Agendamentos");
    if (sheetAge) {
      const finderAge = sheetAge.getRange("A:A").createTextFinder(idProcurado).matchEntireCell(true).findNext();
      if (finderAge) {
        // Pega o valor da Coluna I (índice 9) na linha encontrada
        statusEncontrado = sheetAge.getRange(finderAge.getRow(), 9).getValue() || "Agendado";
      }
    }

    // 2. FINANCEIRO (Busca por palavra-chave na Coluna C)
    const sheetFin = ss.getSheetByName("Financeiro");
    if (sheetFin) {
      const finderFin = sheetFin.getRange("C:C").createTextFinder(idProcurado).findNext();
      if (finderFin) {
        // Pega a forma de pagamento na Coluna G (índice 7)
        formaPagtoEncontrada = sheetFin.getRange(finderFin.getRow(), 7).getValue() || "";
      }
    }

    // 3. COMANDAS (Filtro otimizado)
    const sheetCom = ss.getSheetByName("Comandas");
    if (sheetCom && sheetCom.getLastRow() > 1) {
      const dadosCom = sheetCom.getDataRange().getValues();
      
      // Filtramos o array na memória (ainda é mais rápido que buscar um por um no Sheets se houver muitos itens)
      itens = dadosCom
        .filter(linha => linha[5] && linha[5].toString().trim() === idProcurado)
        .map(linha => ({
          nome: (linha[2] || "").toString().toUpperCase(),
          preco: parseFloat(linha[3]) || 0,
          tipo: linha[4] || "Serviço"
        }));
    }

    return { 
      itens: itens, 
      status: statusEncontrado, 
      pagamento: formaPagtoEncontrada 
    };

  } catch (e) {
    console.error("Erro Dashboard: " + e.toString());
    return { itens: [], status: "Erro", erro: e.toString(), pagamento: "" };
  }
}

function salvarComandaTemporaria(dados) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheetComandas = ss.getSheetByName("Comandas");
    const sheetAgenda = ss.getSheetByName("Agendamentos");
    
    // 1. Verificação/Criação da aba
    if (!sheetComandas) {
      sheetComandas = ss.insertSheet("Comandas");
      sheetComandas.appendRow(["DATA", "CLIENTE", "ITEM", "VALOR", "TIPO", "ID_AGENDAMENTO", "DURAÇÃO"]);
    }

    const idAgendamento = dados.idAgendamento ? dados.idAgendamento.toString().trim() : "";
    if (!idAgendamento) throw new Error("ID de agendamento inválido.");

    // 2. LIMPEZA OTIMIZADA: Remove rascunhos antigos de uma vez
    const dadosComandas = sheetComandas.getDataRange().getValues();
    // Removemos de baixo para cima para não perder a referência dos índices
    for (let i = dadosComandas.length - 1; i >= 1; i--) {
      if (dadosComandas[i][5] && dadosComandas[i][5].toString().trim() === idAgendamento) {
        sheetComandas.deleteRow(i + 1);
      }
    }

    // 3. GRAVAÇÃO EM BLOCO (Substitui o appendRow em loop)
    if (dados.itens && dados.itens.length > 0) {
      const agora = new Date();
      const matrizDados = dados.itens.map(item => [
        agora,
        dados.cliente || "", 
        item.nome,
        item.preco,
        item.tipo,
        idAgendamento,
        parseInt(item.tempo || 0)
      ]);
      
      // Grava todos os itens de uma única vez no final da planilha
      sheetComandas.getRange(sheetComandas.getLastRow() + 1, 1, matrizDados.length, 7).setValues(matrizDados);
    }

    // 4. ATUALIZAÇÃO DA TIMELINE (Uso de TextFinder em vez de loop for)
    if (sheetAgenda && dados.duracaoTotal !== undefined) {
      const novoTempoTotal = parseInt(dados.duracaoTotal) || 30;
      
      // Busca direta na Coluna A
      const finder = sheetAgenda.getRange("A:A").createTextFinder(idAgendamento).matchEntireCell(true).findNext();
      
      if (finder) {
        const linha = finder.getRow();
        // Atualiza apenas a Coluna H (Coluna 8)
        sheetAgenda.getRange(linha, 8).setValue(novoTempoTotal);
        console.log("Timeline esticada para: " + novoTempoTotal + " min no ID: " + idAgendamento);
      }
    }

    // 5. LIMPEZA DE CACHE: Garante que a timeline mostre o novo tamanho imediatamente
    CacheService.getScriptCache().remove("lista_agendamentos");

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
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Financeiro");
    if (!sheet) return [];
    
    const dados = sheet.getDataRange().getValues();
    const resultado = [];

    // Processamos os dados (pulando cabeçalho)
    for (let i = 1; i < dados.length; i++) {
      const linha = dados[i];
      const dataBruta = linha[0];

      if (dataBruta instanceof Date) {
        const mesLinha = (dataBruta.getMonth() + 1).toString().padStart(2, '0');
        const anoLinha = dataBruta.getFullYear().toString();

        if (mesLinha === mesFiltro && anoLinha === anoFiltro) {
          resultado.push({
            id: i + 1, // Referência real da linha na planilha
            Data: Utilities.formatDate(dataBruta, "GMT-3", "dd/MM/yyyy"),
            Cliente: linha[1] || "",
            Descrição: linha[2] || "",
            Categoria: linha[3] || "",
            Valor: linha[4] || 0,
            Tipo: linha[5] || "",
            Pagamento: linha[6] || ""
          });
        }
      }
    }

    return resultado.reverse(); // Mais recentes primeiro
  } catch (e) {
    console.error("Erro ao buscar financeiro: " + e.message);
    return [];
  }
}

/**
 * SALVAR NOVO LANÇAMENTO
 * Segue a ordem exata da sua tabela
 */
function salvarLancamentoFinanceiro(obj) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Financeiro");
    
    // Evita erro de data salvando no dia anterior por causa do fuso
    const dataPartes = obj.data.split("-");
    const dataObj = new Date(dataPartes[0], dataPartes[1] - 1, dataPartes[2], 12, 0, 0);

    sheet.appendRow([
      dataObj,
      obj.cliente || "Lançamento Manual",
      obj.descricao,
      obj.categoria,
      obj.valor,
      obj.tipo,
      obj.pagamento || "CONCLUÍDO"
    ]);

    return { sucesso: true };
  } catch (e) {
    return { sucesso: false, erro: e.message };
  }
}

function obterTotaisGeraisFinanceiro() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Financeiro");
    if (!sheet) return { receitas: 0, despesas: 0 };
    
    const dados = sheet.getDataRange().getValues();
    let totalReceitas = 0;
    let totalDespesas = 0;

    // Função interna rápida para limpar números
    const limparNum = (val) => {
      if (typeof val === 'number') return val;
      if (!val) return 0;
      const limpo = val.toString().replace(/[R$\s.]/g, '').replace(',', '.');
      return parseFloat(limpo) || 0;
    };

    for (let i = 1; i < dados.length; i++) {
      const valorNum = limparNum(dados[i][4]); // Coluna E
      const tipo = (dados[i][5] || "").toString().toUpperCase(); // Coluna F

      if (tipo === "ENTRADA" || tipo === "RECEITA") {
        totalReceitas += Math.abs(valorNum);
      } else if (tipo === "SAÍDA" || tipo === "DESPESA") {
        totalDespesas += Math.abs(valorNum);
      }
    }

    return {
      receitas: totalReceitas,
      despesas: totalDespesas,
      saldo: totalReceitas - totalDespesas
    };
  } catch (e) {
    return { receitas: 0, despesas: 0, erro: e.message };
  }
}

function validarPinProfissional(pin) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Profissionais");
    const pinDigitado = pin ? pin.toString().trim() : "";

    if (!pinDigitado) return { sucesso: false, erro: "PIN não informado." };

    // BUSCA OTIMIZADA: Procura o PIN apenas na Coluna H (Coluna 8)
    const finder = sheet.getRange("H:H").createTextFinder(pinDigitado).matchEntireCell(true).findNext();
    
    if (finder) {
      const linha = finder.getRow();
      // Lê apenas a linha encontrada (Colunas A até H)
      const r = sheet.getRange(linha, 1, 1, 8).getValues()[0];
      
      const status = r[5] ? r[5].toString().trim() : "Ativo";

      if (status === "Inativo") {
        return { sucesso: false, erro: "Este profissional está inativo." };
      }

      return {
        sucesso: true,
        id:       r[0] ? r[0].toString() : "",
        nome:     r[1] ? r[1].toString() : "",
        telefone: r[2] ? r[2].toString() : "", 
        cargo:    r[3] ? r[3].toString() : "Profissional",
        foto:     r[4] ? r[4].toString() : "",
        status:   status,
        escala:   r[6] ? r[6].toString() : ""
      };
    }
    
    return { sucesso: false, erro: "PIN incorreto." };
  } catch (e) {
    return { sucesso: false, erro: "Erro no servidor: " + e.toString() };
  }
}

function enviarPinZap(nomeProfissional) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Profissionais");
    const busca = nomeProfissional ? nomeProfissional.toString().trim() : "";

    if (!busca) return "Erro: Nome não informado.";

    // Busca o nome na Coluna B
    const finder = sheet.getRange("B:B").createTextFinder(busca).matchEntireCell(true).findNext();
    
    if (finder) {
      const linha = finder.getRow();
      const r = sheet.getRange(linha, 1, 1, 8).getValues()[0];
      
      const nomeReal = r[1];
      const telefone = r[2].toString().replace(/\D/g, ''); // Limpa o telefone (apenas números)
      const pin = r[7]; // Coluna H

      if (!pin) {
        return "Erro: O PIN para " + nomeReal + " não está cadastrado.";
      }

      const msg = `Olá *${nomeReal}*! Seu código de acesso mobile é: *${pin}*`;
      return `https://api.whatsapp.com/send?phone=55${telefone}&text=${encodeURIComponent(msg)}`;
    }
    
    return "Erro: Profissional não encontrado na planilha.";
  } catch (e) {
    return "Erro técnico: " + e.message;
  }
}