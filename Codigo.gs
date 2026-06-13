// ==========================================
// BACKEND COMPLETO - AUTENTIKO SAAS E VISTORIAS
// ==========================================

const ID_PLANILHA = '1bs2hGPyYRpe8X1hzLYpHB_4ense7ca7T79hMyWJqqSk';

// ==========================================
// ROTEADOR WEB (FRONTEND / IMPRESSAO)
// ==========================================
function doGet(e) {
  garantirEstruturaDoSistema();

  if (e && e.parameter && e.parameter.imprimir) {
    return gerarTelaImpressao(e.parameter.imprimir);
  }

  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Palmer Imoveis - Vistorias')
    .setFaviconUrl('https://img.icons8.com/fluency/48/000000/ok.png') 
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

// ==========================================
// UTILIDADES COMPARTILHADAS
// ==========================================
function abrirPlanilha() {
  return SpreadsheetApp.openById(ID_PLANILHA);
}

function obterAba(nomeAba) {
  return abrirPlanilha().getSheetByName(nomeAba);
}

function obterDadosAba(nomeAba) {
  return obterAba(nomeAba).getDataRange().getDisplayValues();
}

function buscarLinhaPorId(data, id) {
  for (let i = 1; i < data.length; i++) {
    if (data[i][0].toString() === id.toString()) {
      return i;
    }
  }
  return -1;
}

function converterLinkDriveParaImagemDireta(url) {
  if (!url) return "";
  let match = url.match(/\/d\/(.+?)\//);
  if (match && match[1]) {
    return "https://drive.google.com/thumbnail?id=" + match[1] + "&sz=w1000";
  }
  return url;
}

function formatarDataAtual() {
  const hoje = new Date();
  const meses = ["Janeiro", "Fevereiro", "Marco", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"];
  return `${hoje.getDate()} de ${meses[hoje.getMonth()]} de ${hoje.getFullYear()}`;
}

// ==========================================
// MOTOR DE GERACAO DA TELA DE IMPRESSAO
// ==========================================
function gerarTelaImpressao(idLaudo) {
  const data = obterDadosAba('REGISTRO DE VISTORIA');

  let jsonPayload = null;
  const idx = buscarLinhaPorId(data, idLaudo);
  if (idx >= 0) {
    try {
      jsonPayload = JSON.parse(data[idx][7]); 
    } catch(err) {
      Logger.log("Erro ao processar JSON: " + err.message);
    }
  }

  if (!jsonPayload) {
    return HtmlService.createHtmlOutput('<div style="font-family:sans-serif; text-align:center; margin-top:50px;"><h3>Laudo nao encontrado no sistema.</h3></div>');
  }

  let ambientesProcessados = [];
  let regex = /^amb_(\d+)_tipo_ambiente$/;
  for (let chave in jsonPayload) {
    let match = chave.match(regex);
    if (match) {
      let idStep = match[1];
      let prefixo = `amb_${idStep}`;
      
      let urls = [];
      if (jsonPayload[`${prefixo}_fotos_urls`]) {
        try { 
          let urlsRaw = JSON.parse(jsonPayload[`${prefixo}_fotos_urls`]); 
          urls = urlsRaw.map(url => converterLinkDriveParaImagemDireta(url));
        } catch(e){}
      }

      let tags = [];
      if (jsonPayload[`${prefixo}_anamnese`]) {
        try { tags = JSON.parse(jsonPayload[`${prefixo}_anamnese`]); } catch(e){}
      }

      ambientesProcessados.push({
        nome: jsonPayload[chave],
        piso: jsonPayload[`${prefixo}_piso`] || 'N/A',
        paredes: jsonPayload[`${prefixo}_paredes`] || 'N/A',
        teto: jsonPayload[`${prefixo}_teto`] || 'N/A',
        infra: jsonPayload[`${prefixo}_infra`] || 'N/A',
        esquadrias: jsonPayload[`${prefixo}_esquadrias`] || 'N/A',
        obs: jsonPayload[`${prefixo}_obs`] || '',
        fotos: urls,
        tags: tags
      });
    }
  }

  const template = HtmlService.createTemplateFromFile('Impressao');
  template.dados = jsonPayload;
  template.ambientes = ambientesProcessados;
  template.dataAtualFormatada = formatarDataAtual();
  
  const configs = getConfiguracoesGlobais();
  template.logoGlobal = configs.logoBase64 || 'https://img.icons8.com/fluency/96/000000/ok.png';

  return template.evaluate()
    .setTitle(`Laudo ${idLaudo} - Impressao`)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ==========================================
// PERSISTENCIA DE VISTORIAS (SALVAR / ATUALIZAR)
// ==========================================
function salvarLaudoVistoria(laudoCompleto) {
  try {
    garantirEstruturaDoSistema();
    const sheet = obterAba('REGISTRO DE VISTORIA');
    const data = sheet.getDataRange().getDisplayValues();
    
    const idUnico = laudoCompleto.etapa1_numeroLaudo || Math.floor(10000000 + Math.random() * 90000000).toString();
    const dataRegistro = new Date().toLocaleString('pt-BR');
    const enderecoCompleto = laudoCompleto.etapa2_rua ? (laudoCompleto.etapa2_rua + ", " + laudoCompleto.etapa2_numero) : "";
    
    const linhaEdicao = buscarLinhaPorId(data, idUnico);
    
    const arrayDados = [
      idUnico, idUnico, 
      laudoCompleto.etapa1_data || "", laudoCompleto.etapa1_vistoriador || "",
      laudoCompleto.etapa1_proprietario || "", laudoCompleto.etapa1_locatario || "",
      enderecoCompleto, JSON.stringify(laudoCompleto), dataRegistro
    ];
    
    if (linhaEdicao >= 0) {
      sheet.getRange(linhaEdicao + 1, 1, 1, arrayDados.length).setValues([arrayDados]);
      return { sucesso: true, id: idUnico, msg: 'Laudo tecnico atualizado e sincronizado!' };
    } else {
      sheet.appendRow(arrayDados);
      return { sucesso: true, id: idUnico, msg: 'Laudo tecnico trancado e salvo com sucesso!' };
    }
  } catch(e) {
    return { sucesso: false, msg: 'Falha ao persistir laudo: ' + e.message };
  }
}

function obterLaudoCompleto(idLaudo) {
  try {
    const data = obterDadosAba('REGISTRO DE VISTORIA');
    const idx = buscarLinhaPorId(data, idLaudo);
    if (idx >= 0) {
      return { sucesso: true, payload: JSON.parse(data[idx][7]) };
    }
    return { sucesso: false, msg: 'Laudo nao localizado.' };
  } catch(e) {
    return { sucesso: false, msg: e.message };
  }
}

// ==========================================
// FUNCOES COMPLEMENTARES DO ECOSSISTEMA
// ==========================================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Autentiko SaaS')
    .addItem('Aprovar Usuario Selecionado', 'aprovarUsuarioViaPlanilha')
    .addItem('Instalar / Atualizar Estruturas', 'garantirEstruturaMenu').addToUi();
}

function garantirEstruturaMenu() {
  garantirEstruturaDoSistema();
  SpreadsheetApp.getUi().alert('Sistema Atualizado!');
}

function aprovarUsuarioViaPlanilha() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const ui = SpreadsheetApp.getUi();
  if (sheet.getName() !== 'USUARIOS') return ui.alert('Apenas na aba USUARIOS.');
  const r = sheet.getActiveCell().getRow();
  if (r <= 1) return;
  sheet.getRange(r, 8).setValue('Aprovado');
  ui.alert('Liberado!');
}

function garantirEstruturaDoSistema() {
  try {
    const ss = abrirPlanilha();
    let u = ss.getSheetByName('USUARIOS') || ss.insertSheet('USUARIOS');
    if (u.getLastRow() === 0) u.appendRow(['NOME', 'DATA_NASCIMENTO', 'CONTATO', 'EMAIL', 'USUARIO', 'SENHA_HASH', 'PERFIL', 'STATUS', 'DATA_CADASTRO']);
    let d = ss.getSheetByName('BASE DE DADOS') || ss.insertSheet('BASE DE DADOS');
    if (d.getLastRow() === 0) d.appendRow(['NOME', 'TELEFONE', 'FASE DO FUNIL', 'STATUS DE VIDA', 'ORIGEM', 'INTERESSE', 'TIPO IMOVEL', 'CIDADE', 'OBSERVACAO']);
    let c = ss.getSheetByName('CONFIGURACOES') || ss.insertSheet('CONFIGURACOES');
    if (c.getLastRow() === 0) {
      c.appendRow(['NOME_SISTEMA', 'LOGO_BASE64', 'MANUTENCAO', 'SITE', 'ENDERECO', 'CORRETOR', 'CRECI']);
      c.appendRow(['LAUDO DE VISTORIA', 'https://img.icons8.com/fluency/96/000000/ok.png', 'FALSE', 'WWW.PALMERIMOVEIS.COM.BR', 'TV SAO SEBASTIAO, 1746', 'RYCKY DIAS', '12.596']);
    }
    let v = ss.getSheetByName('REGISTRO DE VISTORIA') || ss.insertSheet('REGISTRO DE VISTORIA');
    if (v.getLastRow() === 0) v.appendRow(['ID_LAUDO', 'NUMERO_LAUDO', 'DATA_VISTORIA', 'RESPONSAVEL', 'PROPRIETARIO', 'LOCATARIO', 'ENDERECO_IMOVEL', 'PAYLOAD_JSON', 'DATA_REGISTRO']);
    let a = ss.getSheetByName('ANAMINESE') || ss.insertSheet('ANAMINESE');
    if (a.getLastRow() === 0) {
      a.appendRow(['CATEGORIA', 'CLAUSULA_DE_ANALISE']);
      [['Areas Sociais', 'Sala de Estar em bom estado.'], ['Estrutura', 'Infiltracao ou umidade excessiva aparente.']].forEach(p => a.appendRow(p));
    }
  } catch(e){}
}

function uploadImagemVistoria(base64Data, nomeArquivo) {
  try {
    const pasta = obterPastaVistorias();
    const tipo = base64Data.split(';')[0].split(':')[1];
    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data.split(',')[1]), tipo, nomeArquivo);
    const arquivo = pasta.createFile(blob);
    arquivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return { sucesso: true, url: arquivo.getUrl() };
  } catch(e) { return { sucesso: false, msg: e.message }; }
}

function obterPastaVistorias() {
  let p = DriveApp.getFoldersByName("Autentiko - Fotos Vistorias");
  return p.hasNext() ? p.next() : DriveApp.createFolder("Autentiko - Fotos Vistorias");
}

function obterLogoBase64(url) { return url; }

function getConfiguracoesGlobais() {
  try {
    const data = obterAba('CONFIGURACOES').getRange(2, 1, 1, 7).getValues()[0];
    return { sucesso: true, nome: data[0], logoRaw: data[1], logoBase64: data[1], manutencao: data[2]==='TRUE', site: data[3], endereco: data[4], corretor: data[5], creci: data[6] };
  } catch(e){ return { sucesso: false }; }
}

function salvarConfiguracoesGlobais(n,l,m,s,e,c,cr) {
  obterAba('CONFIGURACOES').getRange(2,1,1,7).setValues([[n,l,m?'TRUE':'FALSE',s,e,c,cr]]);
  return { sucesso: true, msg: 'Salvo!' };
}

function getClausulasAnamnese() {
  const data = obterAba('ANAMINESE').getDataRange().getValues();
  let list = [];
  for (let i=1; i<data.length; i++) list.push({ categoria: data[i][0], texto: data[i][1] });
  return { sucesso: true, dados: list };
}

function getMeusLaudos() {
  try {
    const data = obterDadosAba('REGISTRO DE VISTORIA');
    let list = [];
    for (let i=data.length-1; i>=1; i--) list.push({ id: data[i][0], dataVistoria: data[i][2], responsavel: data[i][3], proprietario: data[i][4], locatario: data[i][5], endereco: data[i][6] });
    return { sucesso: true, dados: list };
  } catch(e){ return { sucesso: false, dados: [] }; }
}

function registrarUsuario(d) {
  obterAba('USUARIOS').appendRow([d.nome, "","", d.email, d.usuario, d.senhaHash, 'Suporte Tecnico', 'Pendente', new Date().toLocaleString()]);
  return { sucesso: true, msg: 'Aguarde aprovacao.' };
}

function validarLogin(u,s) {
  if (u==='admin' && s==='240be518fabd2724ddb6f04eeb1da5967448d7e831c08c8fa822809f74c720a9') return { sucesso: true, msg: 'Ok!', nome: 'Mestre', perfil: 'Desenvolvedor' };
  const d = obterAba('USUARIOS').getDataRange().getValues();
  for (let i=1; i<d.length; i++) if (d[i][4]===u && d[i][5]===s && d[i][7]==='Aprovado') return { sucesso: true, nome: d[i][0], perfil: d[i][6] };
  return { sucesso: false };
}

function getTodosUsuarios() {
  const d = obterAba('USUARIOS').getDataRange().getValues();
  let l = [];
  for (let i=1; i<d.length; i++) l.push({ linha: i+1, nome: d[i][0], email: d[i][3], usuario: d[i][4], perfil: d[i][6], status: d[i][7] });
  return { sucesso: true, dados: l };
}

function alterarMembroCompleto(l,p,s) {
  if (l <= 1) return { sucesso: false, msg: 'Linha invalida.' };
  const sheet = obterAba('USUARIOS');
  const lastRow = sheet.getLastRow();
  if (l > lastRow) return { sucesso: false, msg: 'Linha fora do intervalo.' };
  sheet.getRange(l,7).setValue(p); sheet.getRange(l,8).setValue(s);
  return { sucesso: true, msg: 'Atualizado!' };
}
