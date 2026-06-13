// ==========================================
// BACKEND COMPLETO - AUTENTIKO SAAS E VISTORIAS
// ==========================================

const ID_PLANILHA = '1bs2hGPyYRpe8X1hzLYpHB_4ense7ca7T79hMyWJqqSk';

function doGet() {
  garantirEstruturaDoSistema();
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Palmer Imóveis - Vistorias')
    .setFaviconUrl('https://img.icons8.com/fluency/48/000000/ok.png') 
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .addMetaTag('mobile-web-app-capable', 'yes')
    .addMetaTag('apple-mobile-web-app-capable', 'yes');
}

// ==========================================
// MENU CUSTOMIZADO NA PLANILHA
// ==========================================
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('⚙️ Autentiko SaaS')
    .addItem('✅ Aprovar Usuário Selecionado', 'aprovarUsuarioViaPlanilha')
    .addSeparator()
    .addItem('🔄 Instalar / Atualizar Estruturas', 'garantirEstruturaMenu')
    .addToUi();
}

function garantirEstruturaMenu() {
  const ui = SpreadsheetApp.getUi();
  try {
    garantirEstruturaDoSistema();
    ui.alert('✅ Sistema Atualizado!', 'Todas as abas, cabeçalhos, configurações da Palmer Imóveis e banco de Anamnese foram checados e instalados.', ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('❌ Erro', 'Houve um problema ao atualizar: ' + e.message, ui.ButtonSet.OK);
  }
}

function aprovarUsuarioViaPlanilha() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();

  if (sheet.getName() !== 'USUARIOS') {
    ui.alert('⚠️ Atenção', 'Você precisa estar na aba "USUARIOS" para aprovar alguém.', ui.ButtonSet.OK);
    return;
  }
  const linhaSelecionada = sheet.getActiveCell().getRow();
  if (linhaSelecionada <= 1) return;

  const nomeUsuario = sheet.getRange(linhaSelecionada, 1).getValue();
  const statusAtual = sheet.getRange(linhaSelecionada, 8).getValue();

  if (!nomeUsuario || statusAtual === 'Aprovado') return;

  const confirmacao = ui.alert('Aprovar Acesso', 'Deseja realmente aprovar e liberar o acesso de: ' + nomeUsuario + '?', ui.ButtonSet.YES_NO);
  if (confirmacao == ui.Button.YES) {
    const perfil = sheet.getRange(linhaSelecionada, 7).getValue();
    if (!perfil || perfil === '') sheet.getRange(linhaSelecionada, 7).setValue('Suporte Técnico');
    sheet.getRange(linhaSelecionada, 8).setValue('Aprovado');
    ui.alert('🎉 Sucesso!', 'O acesso de ' + nomeUsuario + ' foi liberado!', ui.ButtonSet.OK);
  }
}

// ==========================================
// MOTOR DE INSTALAÇÃO DE ABAS
// ==========================================
function garantirEstruturaDoSistema() {
  try {
    const ss = SpreadsheetApp.openById(ID_PLANILHA);
    const corHeaderBg = '#151a2d'; 
    const corHeaderText = '#f8fafc';

    // 1. USUÁRIOS
    let sheetUsuarios = ss.getSheetByName('USUARIOS');
    if (!sheetUsuarios) {
      sheetUsuarios = ss.insertSheet('USUARIOS');
      const cabecalhoUsuarios = ['NOME', 'DATA_NASCIMENTO', 'CONTATO', 'EMAIL', 'USUARIO', 'SENHA_HASH', 'PERFIL', 'STATUS', 'DATA_CADASTRO'];
      sheetUsuarios.appendRow(cabecalhoUsuarios);
      sheetUsuarios.getRange(1, 1, 1, cabecalhoUsuarios.length).setFontWeight('bold').setBackground(corHeaderBg).setFontColor(corHeaderText).setHorizontalAlignment('center');
      sheetUsuarios.setFrozenRows(1);
    }

    // 2. BASE DE DADOS
    let sheetDados = ss.getSheetByName('BASE DE DADOS');
    if (!sheetDados) {
      sheetDados = ss.insertSheet('BASE DE DADOS');
      const cabecalhoDados = ['NOME', 'TELEFONE', 'FASE DO FUNIL', 'STATUS DE VIDA', 'ORIGEM', 'INTERESSE', 'TIPO IMÓVEL', 'CIDADE', 'OBSERVAÇÃO'];
      sheetDados.appendRow(cabecalhoDados);
      sheetDados.getRange(1, 1, 1, cabecalhoDados.length).setFontWeight('bold').setBackground(corHeaderBg).setFontColor(corHeaderText).setHorizontalAlignment('center');
      sheetDados.setFrozenRows(1);
    }

    // 3. CONFIGURAÇÕES
    let sheetConfig = ss.getSheetByName('CONFIGURACOES');
    if (!sheetConfig) {
      sheetConfig = ss.insertSheet('CONFIGURACOES');
      const cabecalhoConfig = ['NOME_SISTEMA', 'LOGO_BASE64', 'MANUTENCAO', 'SITE', 'ENDERECO', 'CORRETOR', 'CRECI'];
      sheetConfig.appendRow(cabecalhoConfig);
      sheetConfig.appendRow([
        'LAUDO DE VISTORIA', 
        'https://drive.google.com/file/d/1ZnF0J2QlwxU_MvLjMX3U4JMyZoviOQud/view?usp=sharing', 
        'FALSE',
        'WWW.PALMERIMOVEIS.COM.BR',
        'TV SÃO SEBASTIÃO, 1746, JOÃO PAULO II, SALINÓPOLIS-PA CEP: 68721000',
        'RYCKY DE PALMER DIAS',
        '12.596'
      ]); 
      sheetConfig.getRange(1, 1, 1, cabecalhoConfig.length).setFontWeight('bold').setBackground(corHeaderBg).setFontColor(corHeaderText).setHorizontalAlignment('center');
      sheetConfig.setFrozenRows(1);
    }

    // 4. REGISTRO DE VISTORIA
    let sheetVistoria = ss.getSheetByName('REGISTRO DE VISTORIA');
    if (!sheetVistoria) {
      sheetVistoria = ss.insertSheet('REGISTRO DE VISTORIA');
      const cabecalhoVistoria = ['ID_LAUDO', 'NUMERO_LAUDO', 'DATA_VISTORIA', 'RESPONSAVEL', 'PROPRIETARIO', 'LOCATARIO', 'ENDERECO_IMOVEL', 'PAYLOAD_JSON', 'DATA_REGISTRO'];
      sheetVistoria.appendRow(cabecalhoVistoria);
      sheetVistoria.getRange(1, 1, 1, cabecalhoVistoria.length).setFontWeight('bold').setBackground(corHeaderBg).setFontColor(corHeaderText).setHorizontalAlignment('center');
      sheetVistoria.setFrozenRows(1);
    }

    // 5. ANAMINESE
    let sheetAnamnese = ss.getSheetByName('ANAMINESE');
    if (!sheetAnamnese) {
      sheetAnamnese = ss.insertSheet('ANAMINESE');
      const cabecalhoAnamnese = ['CATEGORIA', 'CLAUSULA_DE_ANALISE'];
      sheetAnamnese.appendRow(cabecalhoAnamnese);
      const padroes = [
        ['Áreas Sociais', 'Sala de Estar (Living Room): Ambiente principal de recepção e descanso.'],
        ['Áreas Sociais', 'Varanda / Sacada / Terraço: Extensões cobertas ou descobertas.'],
        ['Áreas Íntimas', 'Quarto / Dormitório Padrão: Quarto convencional para solteiro ou casal.'],
        ['Estrutura', 'Pintura descascando ou danificada.'],
        ['Estrutura', 'Infiltração ou umidade excessiva aparente.']
      ];
      padroes.forEach(function(p) { sheetAnamnese.appendRow(p); });
      sheetAnamnese.getRange(1, 1, 1, cabecalhoAnamnese.length).setFontWeight('bold').setBackground(corHeaderBg).setFontColor(corHeaderText).setHorizontalAlignment('center');
      sheetAnamnese.setFrozenRows(1);
    }
  } catch (erro) {
    Logger.log('Erro no instalador automático: ' + erro.message);
  }
}

// ==========================================
// INTEGRAÇÃO COM GOOGLE DRIVE (UPLOAD DE FOTOS)
// ==========================================
function obterPastaVistorias() {
  var NOME_PASTA = "Autentiko - Fotos Vistorias";
  var pastas = DriveApp.getFoldersByName(NOME_PASTA);
  if (pastas.hasNext()) return pastas.next();
  return DriveApp.createFolder(NOME_PASTA);
}

function uploadImagemVistoria(base64Data, nomeArquivo) {
  try {
    if (!base64Data || !nomeArquivo) {
      return { sucesso: false, msg: 'Dados da imagem ou nome do arquivo ausentes.' };
    }

    var pasta = obterPastaVistorias();
    var partes = base64Data.split(';');
    if (partes.length < 2) {
      return { sucesso: false, msg: 'Formato base64 inválido.' };
    }
    var tipo = partes[0].split(':')[1];
    var dadosPuros = base64Data.split(',')[1];
    if (!dadosPuros) {
      return { sucesso: false, msg: 'Dados base64 corrompidos.' };
    }

    var blob = Utilities.newBlob(Utilities.base64Decode(dadosPuros), tipo, nomeArquivo);
    var arquivo = pasta.createFile(blob);
    
    try {
      arquivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch(errCompartilhamento) {
      Logger.log("Aviso: Conta não permite link público. Salvo restrito.");
    }

    return { sucesso: true, url: arquivo.getUrl() };
  } catch(err) {
    return { sucesso: false, msg: err.message }; 
  }
}

// ==========================================
// CONFIGURAÇÕES GLOBAIS E LOGO
// ==========================================
function obterLogoBase64(idOuUrl) {
  try {
    if (!idOuUrl || idOuUrl.trim() === "") return "https://img.icons8.com/fluency/96/000000/ok.png";
    if (idOuUrl.indexOf("drive.google.com") === -1) return idOuUrl.trim();
    var id = idOuUrl;
    if (idOuUrl.indexOf("id=") > -1) id = idOuUrl.split("id=")[1].split("&")[0];
    else if (idOuUrl.indexOf("/d/") > -1) id = idOuUrl.split("/d/")[1].split("/")[0];
    var file = DriveApp.getFileById(id);
    var blob = file.getBlob();
    return "data:" + blob.getContentType() + ";base64," + Utilities.base64Encode(blob.getBytes());
  } catch (e) { return idOuUrl; }
}

function getConfiguracoesGlobais() {
  try {
    garantirEstruturaDoSistema();
    var ss = SpreadsheetApp.openById(ID_PLANILHA);
    var sheet = ss.getSheetByName('CONFIGURACOES');
    if (!sheet) return { sucesso: false };
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { sucesso: false };
    var data = sheet.getRange(2, 1, 1, 7).getValues()[0]; 
    var logoRaw = data[1];
    return {
      sucesso: true, nome: data[0], logoRaw: logoRaw, logoBase64: obterLogoBase64(logoRaw),
      manutencao: (data[2] === true || data[2] === 'TRUE'), site: data[3], endereco: data[4], corretor: data[5], creci: data[6]
    };
  } catch(err) { return { sucesso: false }; }
}

function salvarConfiguracoesGlobais(n, l, m, s, end, c, cr) {
  try {
    var ss = SpreadsheetApp.openById(ID_PLANILHA);
    var sheet = ss.getSheetByName('CONFIGURACOES');
    if (!sheet) return { sucesso: false, msg: 'Aba CONFIGURACOES não encontrada.' };
    sheet.getRange(2, 1, 1, 7).setValues([[n, l, (m ? 'TRUE' : 'FALSE'), s, end, c, cr]]);
    return { sucesso: true, msg: 'Parâmetros atualizados!' };
  } catch(err) { return { sucesso: false, msg: 'Erro ao salvar: ' + err.message }; }
}

// ==========================================
// BUSCADOR DO BANCO DE ANAMNESE E LAUDOS
// ==========================================
function getClausulasAnamnese() {
  try {
    var ss = SpreadsheetApp.openById(ID_PLANILHA);
    var sheet = ss.getSheetByName('ANAMINESE');
    if (!sheet) return { sucesso: false, dados: [] };
    var data = sheet.getDataRange().getValues();
    var lista = [];
    var tracker = {};
    for (var i = 1; i < data.length; i++) {
      var categoria = data[i][0] ? data[i][0].toString().trim() : "Geral";
      var texto = data[i][1] ? data[i][1].toString().trim() : "";
      if (texto && !tracker[texto]) {
        tracker[texto] = true;
        lista.push({ categoria: categoria, texto: texto });
      }
    }
    return { sucesso: true, dados: lista };
  } catch (e) { return { sucesso: false, dados: [] }; }
}

function getMeusLaudos() {
  try {
    var ss = SpreadsheetApp.openById(ID_PLANILHA);
    var sheet = ss.getSheetByName('REGISTRO DE VISTORIA');
    if (!sheet) return { sucesso: false, dados: [] };
    var data = sheet.getDataRange().getValues();
    var lista = [];
    for (var i = data.length - 1; i >= 1; i--) {
      lista.push({ 
        id: data[i][0], 
        dataVistoria: data[i][2], 
        responsavel: data[i][3], 
        proprietario: data[i][4], 
        locatario: data[i][5], 
        endereco: data[i][6], 
        dataRegistro: data[i][8] 
      });
    }
    return { sucesso: true, dados: lista };
  } catch(e) { 
    return { sucesso: false, dados: [] }; 
  }
}

// ==========================================
// REGISTRO, LOGIN E PERMISSÕES
// ==========================================
function registrarUsuario(dados) {
  try {
    if (!dados || !dados.email || !dados.usuario || !dados.senhaHash || !dados.nome) {
      return { sucesso: false, msg: 'Dados obrigatórios não preenchidos.' };
    }

    var emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    if (!emailRegex.test(dados.email)) {
      return { sucesso: false, msg: 'E-mail com formato inválido.' };
    }

    if (dados.usuario.length < 3) {
      return { sucesso: false, msg: 'Nome de usuário deve ter pelo menos 3 caracteres.' };
    }

    var ss = SpreadsheetApp.openById(ID_PLANILHA);
    var sheet = ss.getSheetByName('USUARIOS');
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][3] && data[i][3].toString().toLowerCase() === dados.email.toLowerCase()) {
        return { sucesso: false, msg: 'E-mail já cadastrado.' };
      }
      if (data[i][4] && data[i][4].toString().toLowerCase() === dados.usuario.toLowerCase()) {
        return { sucesso: false, msg: 'Nome de usuário já existe.' };
      }
    }
    sheet.appendRow([dados.nome, dados.nascimento || '', dados.contato || '', dados.email, dados.usuario, dados.senhaHash, 'Suporte Técnico', 'Pendente', new Date().toLocaleString('pt-BR')]);
    return { sucesso: true, msg: 'Cadastro realizado! Aguarde aprovação.' };
  } catch (e) { return { sucesso: false, msg: 'Erro interno: ' + e.message }; }
}

function validarLogin(usuario, senhaHash) {
  try {
    if (!usuario || !senhaHash) {
      return { sucesso: false, msg: 'Credenciais não informadas.' };
    }

    var ss = SpreadsheetApp.openById(ID_PLANILHA);

    // Verifica credenciais de admin na aba CONFIGURACOES ou via PropertiesService
    var props = PropertiesService.getScriptProperties();
    var adminHash = props.getProperty('ADMIN_HASH');
    if (!adminHash) {
      // Fallback: hash padrão do admin123 (troque após o primeiro uso via Propriedades do Script)
      adminHash = '240be518fabd2724ddb6f04eeb1da5967448d7e831c08c8fa822809f74c720a9';
    }
    if (usuario === 'admin' && senhaHash === adminHash) {
      return { sucesso: true, msg: 'Acesso Mestre!', nome: 'Administrador Mestre', perfil: 'Desenvolvedor' };
    }

    var configs = getConfiguracoesGlobais();
    var data = ss.getSheetByName('USUARIOS').getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][4] === usuario && data[i][5] === senhaHash) {
        if (data[i][7] === 'Aprovado') {
          if (configs.manutencao && data[i][6] !== 'Desenvolvedor') {
            return { sucesso: false, msg: 'Sistema em Manutenção.' };
          }
          return { sucesso: true, msg: 'Login efetuado!', nome: data[i][0], perfil: data[i][6] };
        } else {
          return { sucesso: false, msg: 'Acesso pendente ou bloqueado.' };
        }
      }
    }
    return { sucesso: false, msg: 'Usuário ou senha incorretos.' };
  } catch (e) { return { sucesso: false, msg: 'Erro no login.' }; }
}

function getTodosUsuarios() {
  try {
    var data = SpreadsheetApp.openById(ID_PLANILHA).getSheetByName('USUARIOS').getDataRange().getValues();
    var lista = [];
    for (var i = 1; i < data.length; i++) {
      lista.push({ linha: i + 1, nome: data[i][0], email: data[i][3], usuario: data[i][4], perfil: data[i][6], status: data[i][7] });
    }
    return { sucesso: true, dados: lista };
  } catch (e) { return { sucesso: false, msg: 'Erro ao buscar.' }; }
}

function alterarMembroCompleto(linha, perfil, status) {
  try {
    if (!linha || linha < 2) {
      return { sucesso: false, msg: 'Linha inválida.' };
    }
    var perfisValidos = ['Suporte Técnico', 'Desenvolvedor'];
    var statusValidos = ['Pendente', 'Aprovado', 'Bloqueado'];
    if (perfisValidos.indexOf(perfil) === -1) {
      return { sucesso: false, msg: 'Perfil inválido.' };
    }
    if (statusValidos.indexOf(status) === -1) {
      return { sucesso: false, msg: 'Status inválido.' };
    }

    var sheet = SpreadsheetApp.openById(ID_PLANILHA).getSheetByName('USUARIOS');
    var lastRow = sheet.getLastRow();
    if (linha > lastRow) {
      return { sucesso: false, msg: 'Linha não existe.' };
    }
    sheet.getRange(linha, 7).setValue(perfil); 
    sheet.getRange(linha, 8).setValue(status); 
    return { sucesso: true, msg: 'Membro atualizado!' };
  } catch (e) { return { sucesso: false, msg: 'Erro ao salvar.' }; }
}

// ==========================================
// PERSISTÊNCIA DE VISTORIAS (JSON + DRIVE URLS)
// ==========================================
function salvarLaudoVistoria(laudoCompleto) {
  try {
    if (!laudoCompleto) {
      return { sucesso: false, msg: 'Dados do laudo não recebidos.' };
    }

    garantirEstruturaDoSistema();
    var ss = SpreadsheetApp.openById(ID_PLANILHA);
    var sheet = ss.getSheetByName('REGISTRO DE VISTORIA');
    
    var idUnico = laudoCompleto.etapa1_numeroLaudo || Math.floor(10000000 + Math.random() * 90000000).toString();
    var dataRegistro = new Date().toLocaleString('pt-BR');
    var enderecoCompleto = laudoCompleto.etapa2_rua ? (laudoCompleto.etapa2_rua + ", " + (laudoCompleto.etapa2_numero || "")) : "";
    
    sheet.appendRow([
      idUnico, idUnico, 
      laudoCompleto.etapa1_data || "", laudoCompleto.etapa1_vistoriador || "",
      laudoCompleto.etapa1_proprietario || "", laudoCompleto.etapa1_locatario || "",
      enderecoCompleto, JSON.stringify(laudoCompleto), dataRegistro
    ]);
    
    return { sucesso: true, id: idUnico, msg: 'Laudo técnico trancado e salvo com sucesso!' };
  } catch(e) {
    return { sucesso: false, msg: 'Falha ao persistir laudo: ' + e.message };
  }
}

// ==========================================
// VALIDAÇÃO DA CHAVE MESTRA (SERVER-SIDE)
// ==========================================
function validarChaveMestra(chave) {
  try {
    var props = PropertiesService.getScriptProperties();
    var chaveSalva = props.getProperty('CHAVE_MESTRA');
    if (!chaveSalva) {
      chaveSalva = '240be518fabd2724ddb6f04eeb1da5967448d7e831c08c8fa822809f74c720a9';
    }
    return { sucesso: chave === chaveSalva };
  } catch(e) {
    return { sucesso: false };
  }
}
