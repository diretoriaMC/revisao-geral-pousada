// ═══════════════════════════════════════════════════════════════════════
// GOOGLE APPS SCRIPT — Controle de Revisão Geral de Apartamentos
// Pousada Marie Claire
// ═══════════════════════════════════════════════════════════════════════

const EMAIL_DESTINO       = 'diretoria@pousadamarieclaire.com';
const NOME_ABA_HISTORICO  = 'Histórico';
const NOME_ABA_PAINEL     = 'Painel';
const NOME_ABA_PENDENCIAS = 'Pendências';
const NOME_ABA_HIST_PEND  = 'Histórico Pendências';
const NOME_ABA_DIRETRIZES = 'Diretrizes';
const NOME_ABA_COMPRAS    = 'Compras e Orçamentos';
const NOME_ABA_TROCAS     = 'Trocas Cartuchos';
const NOME_ABA_OFUROS     = 'Ofurôs';
const NOME_ABA_AGENDA     = 'Agenda Gerência';

// ID da pasta raiz no Google Drive onde ficarão as fotos
// Crie uma pasta chamada "Revisões - Pousada Marie Claire" no Drive
// e cole o ID dela aqui (está na URL: drive.google.com/drive/folders/ESTE_ID_AQUI)
const PASTA_RAIZ_DRIVE = '1RO4_T-FlwKr2XuGh04j7EICUd_2OJ-cl';

// ── Congelamento dos dados migrados ──────────────────────────────────────
// Revisão, pendências, diretrizes, serviços gerais, trocas de cartucho, compras
// e agenda foram migrados para o app de gestão. As abas ficam como arquivo
// (leitura via GET continua funcionando). Ofurôs e fotos continuam aqui.
const MSG_MIGRADO = 'Esta parte foi migrada para o app de gestão (pousada-marie-claire.web.app). A planilha ficou como arquivo.';
const ACOES_MIGRADAS = [
  'agenda_salvar', 'agenda_excluir',
  'resolver_pendencia', 'atualizar_destinacao', 'adicionar_comentario_pendencia',
  'marcar_urgente', 'editar_pendencia', 'excluir_pendencia',
  'salvar_diretriz', 'excluir_diretriz',
  'registrar_servicos_gerais', 'registrar_troca_cartucho',
  'salvar_compra', 'excluir_compra', 'marcar_urgente_compra',
  'adicionar_comentario_compra', 'marcar_concluida_compra'
];
function respostaMigrada() {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'erro', msg: MSG_MIGRADO }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── POST ─────────────────────────────────────────────────────────────────
function doPost(e) {
  try {
    const dados = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // Log de debug
    if (!dados.action) {
      const tamanho = e.postData.contents.length;
      Logger.log('=== NOVA REVISÃO ===');
      Logger.log('Payload size: ' + tamanho + ' bytes (' + Math.round(tamanho/1024) + ' KB)');
      Logger.log('Apartamento: ' + dados.apartamento);
      const secFotos = ['hid','ele','mob','ele2','por','jan','pis','for','par','pin','ref','int','psc','obs'];
      secFotos.forEach(function(s) {
        const arr = dados['fotos_' + s];
        if (arr && arr.length > 0) {
          const kb = arr.reduce(function(t,f){ return t + (f.base64 ? f.base64.length : 0); }, 0) / 1024;
          Logger.log('fotos_' + s + ': ' + arr.length + ' foto(s), ~' + Math.round(kb) + ' KB base64');
        }
      });
    }

    // Upload de foto — salva no Drive e opcionalmente atualiza célula da planilha
    if (dados.action === 'upload_foto' || dados.action === 'upload_foto_pendencia') {
      return uploadFoto(dados, ss);
    }

    // Ofurôs (agendamentos) — substitui o antigo banco Supabase
    if (dados.action === 'ofuro_criar')     return ofuroCriar(dados.registro);
    if (dados.action === 'ofuro_atualizar') return ofuroAtualizar(dados.id, dados.campos);
    if (dados.action === 'ofuro_excluir')   return ofuroExcluir(dados.id);
    if (dados.action === 'ofuro_importar')  return ofuroImportar(dados.registros);

    // E-mail de aviso de revisão salva no app de gestão (só envia e-mail; não grava nada)
    if (dados.action === 'notificar_revisao') return notificarRevisao(dados);

    // Partes migradas para o app de gestão (pousada-marie-claire.web.app):
    // a planilha ficou como arquivo, então estas ações NÃO gravam mais nada.
    if (ACOES_MIGRADAS.indexOf(dados.action) !== -1) return respostaMigrada();

    // Ação desconhecida: nunca tratar como revisão (evita gravar linhas vazias)
    if (dados.action) {
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'erro', msg: 'Ação desconhecida: ' + dados.action }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (!dados.apartamento) {
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'erro', msg: 'Revisão sem apartamento' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Salvar revisão (caminho padrão antigo): congelado, a revisão agora é gravada no app de gestão
    return respostaMigrada();

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'erro', msg: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── GET ───────────────────────────────────────────────────────────────────
function doGet(e) {
  const params = e && e.parameter ? e.parameter : {};

  if (params.action === 'historico') return retornarHistorico();
  if (params.action === 'pendencias') return retornarPendencias(params.apartamento || '');
  if (params.action === 'pendencias_geral') return retornarPendenciasGeral();
  if (params.action === 'historico_pendencia') return retornarHistoricoPendencia(params.id || '');
  if (params.action === 'historico_apartamento') return retornarHistoricoApartamento(params.apartamento || '');
  if (params.action === 'diretrizes') return retornarDiretrizes();
  if (params.action === 'compras') return retornarCompras();
  if (params.action === 'historico_compra') return retornarHistoricoCompra(params.id || '');
  if (params.action === 'trocas_cartuchos') return retornarTrocasCartucho();
  if (params.action === 'ofuros') return ofuroListar();
  if (params.action === 'agenda') return agendaListar();
  if (params.action === 'pendencias_planilha') return retornarPlanilhaPendencias();
  if (params.action === 'exportar_migracao') return exportarParaMigracao();
  if (params.action === 'contar_pendencias') {
    try {
      const ss  = SpreadsheetApp.getActiveSpreadsheet();
      const aba = ss.getSheetByName(NOME_ABA_PENDENCIAS);
      const total = aba ? Math.max(0, aba.getLastRow() - 1) : 0; // -1 cabeçalho
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'ok', total: total }))
        .setMimeType(ContentService.MimeType.JSON);
    } catch(e) {
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'erro', total: null }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', msg: 'Script ativo.' }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── Upload de foto para o Google Drive ───────────────────────────────────
// Se dados.linha_planilha existir, atualiza a coluna L da aba Pendências com o link
function uploadFoto(dados, ss) {
  try {
    // dados.foto_base64 : string base64 da imagem
    // dados.nome_arquivo: ex. "foto_1.jpg"
    // dados.apartamento : ex. "Apto 101"
    // dados.secao       : ex. "💧 Hidráulico"
    // dados.tipo        : "pendencia" ou "resolucao"

    const pastaRaiz = DriveApp.getFolderById(PASTA_RAIZ_DRIVE);

    // Pasta do apartamento
    let pastaApto;
    const foldersApto = pastaRaiz.getFoldersByName(dados.apartamento);
    if (foldersApto.hasNext()) {
      pastaApto = foldersApto.next();
    } else {
      pastaApto = pastaRaiz.createFolder(dados.apartamento);
    }

    // Pasta da data (DD-MM-AAAA)
    const hoje = new Date();
    const dia  = String(hoje.getDate()).padStart(2, '0');
    const mes  = String(hoje.getMonth() + 1).padStart(2, '0');
    const ano  = hoje.getFullYear();
    const nomeData = `${dia}-${mes}-${ano}`;

    let pastaData;
    const foldersData = pastaApto.getFoldersByName(nomeData);
    if (foldersData.hasNext()) {
      pastaData = foldersData.next();
    } else {
      pastaData = pastaApto.createFolder(nomeData);
    }

    // Subpasta: "Pendências" ou "Resoluções"
    const subNome = dados.tipo === 'resolucao' ? 'Resoluções' : 'Pendências';
    let subPasta;
    const foldersSub = pastaData.getFoldersByName(subNome);
    if (foldersSub.hasNext()) {
      subPasta = foldersSub.next();
    } else {
      subPasta = pastaData.createFolder(subNome);
    }

    // Decodificar base64 e criar arquivo
    const base64 = dados.foto_base64.replace(/^data:image\/\w+;base64,/, '');
    const blob = Utilities.newBlob(
      Utilities.base64Decode(base64),
      dados.mime_type || 'image/jpeg',
      dados.nome_arquivo || ('foto_' + new Date().getTime() + '.jpg')
    );

    const arquivo = subPasta.createFile(blob);
    try {
      arquivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch(shareErr) {
      Logger.log('Aviso compartilhamento: ' + shareErr.message);
    }

    const linkVisualizacao = 'https://drive.google.com/file/d/' + arquivo.getId() + '/view';

    // Se linha_planilha foi fornecida, atualiza coluna L da aba Pendências
    if (ss && dados.linha_planilha) {
      try {
        const linhaNum = parseInt(dados.linha_planilha);
        const abaPend = ss.getSheetByName(NOME_ABA_PENDENCIAS);
        if (abaPend && linhaNum >= 2) {
          const celula = abaPend.getRange(linhaNum, 12);
          const valorAtual = celula.getValue();
          const novosLinks = (valorAtual && valorAtual !== '—')
            ? valorAtual + '\n' + linkVisualizacao
            : linkVisualizacao;
          celula.setValue(novosLinks);
        }
      } catch(e) {
        Logger.log('Erro ao atualizar célula: ' + e.message);
      }
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok', link: linkVisualizacao, id: arquivo.getId() }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'erro', msg: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── Resolver pendência ────────────────────────────────────────────────────
function resolverPendencia(ss, dados) {
  try {
    const aba = ss.getSheetByName(NOME_ABA_PENDENCIAS);
    if (!aba) throw new Error('Aba Pendências não encontrada');

    const linhaNum = parseInt(dados.linha_planilha);
    if (!linhaNum || linhaNum < 2) throw new Error('Linha inválida');

    const hoje = new Date();
    const dataFormatada = formatarData(hoje);

    aba.getRange(linhaNum, 8).setValue('Resolvida');
    aba.getRange(linhaNum, 9).setValue(dataFormatada);
    aba.getRange(linhaNum, 10).setValue(dados.tecnico_resolve || '—');

    // Registra resolução no histórico da pendência
    try {
      const idPend = aba.getRange(linhaNum, 1).getValue();
      const obsTxt = dados.obs_resolucao ? ' Obs: ' + dados.obs_resolucao : '';
      registrarHistoricoPendencia(ss, idPend, 'resolucao',
        'Pendência resolvida.' + obsTxt,
        dados.tecnico_resolve || '—');
    } catch(eH) { Logger.log('Erro hist resolução: ' + eH.message); }

    // Fazer upload das fotos de resolução e salvar links (coluna 13)
    if (dados.fotos_resolucao && dados.fotos_resolucao.length > 0) {
      const aptNome = aba.getRange(linhaNum, 2).getValue() || 'Geral';
      const linksResolucao = uploadFotosBase64(dados.fotos_resolucao, aptNome, 'resolucao');
      if (linksResolucao && linksResolucao !== '—') aba.getRange(linhaNum, 13).setValue(linksResolucao);
    }

    // Observação da resolução (coluna 14)
    if (dados.obs_resolucao) {
      aba.getRange(linhaNum, 14).setValue(dados.obs_resolucao);
      const cab14 = aba.getRange(1, 14);
      if (!cab14.getValue()) {
        cab14.setValue('Observação Resolução');
        cab14.setFontWeight('bold');
      }
    }

    // Atualizar aba Painel se não restam pendências abertas para esse apartamento+seção
    try {
      const aptNome   = aba.getRange(linhaNum, 2).getValue();
      const secaoNome = aba.getRange(linhaNum, 4).getValue();

      const mapaPainel = {
        '💧 Hidráulico':      7,
        '⚡ Elétrica':        8,
        '🛋️ Móveis':          9,
        '🍳 Eletrodomésticos': 10,
        '🚪 Portas':          11,
        '🪟 Janelas / Cortinas': 12,
        '🟫 Piso':            13,
        '🔲 Forro/Teto':      14,
        '🖼️ Paredes':         15,
        '🌐 Internet':        16,
      };

      const colPainel = mapaPainel[secaoNome];
      if (colPainel) {
        // Verifica se ainda há pendências abertas para este apartamento+seção
        const todosDados = aba.getDataRange().getValues();
        const aindaAberta = todosDados.slice(1).some(function(row) {
          return row[1] === aptNome && row[3] === secaoNome && row[7] === 'Aberta';
        });

        if (!aindaAberta) {
          const abaPainel = ss.getSheetByName(NOME_ABA_PAINEL);
          if (abaPainel) {
            const painelDados = abaPainel.getDataRange().getValues();
            for (var i = 1; i < painelDados.length; i++) {
              if (painelDados[i][2] === aptNome) {
                abaPainel.getRange(i + 1, colPainel).setValue('✅ Sem pendências');
                break;
              }
            }
          }
        }
      }
    } catch(ePainel) {
      Logger.log('Erro ao atualizar Painel: ' + ePainel.message);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'erro', msg: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── Retornar histórico ────────────────────────────────────────────────────
function retornarHistorico() {
  try {
    const ss  = SpreadsheetApp.getActiveSpreadsheet();
    const aba = ss.getSheetByName(NOME_ABA_PAINEL);

    if (!aba) {
      return ContentService
        .createTextOutput(JSON.stringify([]))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const dados     = aba.getDataRange().getValues();
    const cabecalho = dados[0];

    const iApartamento   = cabecalho.indexOf('Apartamento');
    const iAndar         = cabecalho.indexOf('Andar');
    const iUltimaRevisao = cabecalho.indexOf('Última Revisão');
    const iProxRevisao   = cabecalho.indexOf('Próxima Revisão');
    const iUltimoTecnico = cabecalho.indexOf('Último Técnico');

    const resultado = [];

    for (let i = 1; i < dados.length; i++) {
      const linha = dados[i];
      const ultimaRevisao = linha[iUltimaRevisao];
      const proxRevisao   = linha[iProxRevisao];

      if (!ultimaRevisao || ultimaRevisao === '—' || ultimaRevisao === '') continue;

      resultado.push({
        apartamento:     linha[iApartamento]   || '',
        andar:           linha[iAndar]         || '',
        data_revisao:    formatarData(ultimaRevisao),
        proxima_revisao: formatarData(proxRevisao),
        tecnico:         linha[iUltimoTecnico] || '',
      });
    }

    return ContentService
      .createTextOutput(JSON.stringify(resultado))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ erro: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── Retornar pendências abertas ───────────────────────────────────────────
function retornarPendencias(apartamento) {
  try {
    const ss  = SpreadsheetApp.getActiveSpreadsheet();
    const aba = ss.getSheetByName(NOME_ABA_PENDENCIAS);

    if (!aba) {
      return ContentService
        .createTextOutput(JSON.stringify([]))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const dados     = aba.getDataRange().getValues();
    const cabecalho = dados[0];

    const iId           = cabecalho.indexOf('ID');
    const iApartamento  = cabecalho.indexOf('Apartamento');
    const iSecao        = cabecalho.indexOf('Seção');
    const iDescricao    = cabecalho.indexOf('Descrição');
    const iDataAbertura = cabecalho.indexOf('Data Abertura');
    const iTecnicoAbre  = cabecalho.indexOf('Técnico Abertura');
    const iStatus       = cabecalho.indexOf('Status');
    const iFotosPend    = cabecalho.indexOf('Fotos Pendência') !== -1
      ? cabecalho.indexOf('Fotos Pendência')
      : 11; // coluna L como fallback

    const resultado = [];

    for (let i = 1; i < dados.length; i++) {
      const linha = dados[i];
      if (linha[iStatus] !== 'Aberta') continue;
      if (apartamento && linha[iApartamento] !== apartamento) continue;

      resultado.push({
        id:             linha[iId]           || '',
        apartamento:    linha[iApartamento]  || '',
        secao:          linha[iSecao]        || '',
        descricao:      linha[iDescricao]    || '',
        data_abertura:  formatarData(linha[iDataAbertura]),
        tecnico_abre:   linha[iTecnicoAbre]  || '',
        fotos:          linha[iFotosPend]    || '',
        destinacao:     linha[14] || '',
        responsavel:    linha[15] || '',
        urgente:        !!(linha[16] && String(linha[16]).toLowerCase().indexOf('sim') !== -1),
        data_prevista:  linha[17] ? (linha[17] instanceof Date ? formatarData(linha[17]) : String(linha[17]).substring(0,10)) : '',
        linha_planilha: i + 1,
      });
    }

    return ContentService
      .createTextOutput(JSON.stringify(resultado))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ erro: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── Upload de array de fotos base64 ──────────────────────────────────────
function uploadFotosBase64(fotosArr, apartamento, tipo) {
  if (!Array.isArray(fotosArr) || fotosArr.length === 0) return '—';

  // Verifica se os itens têm base64 (objetos) ou são strings (links prontos)
  if (typeof fotosArr[0] === 'string') {
    // Já são links — só junta
    const links = fotosArr.filter(function(l){ return l && l.trim() !== ''; });
    return links.length > 0 ? links.join('\n') : '—';
  }

  try {
    const pastaRaiz = DriveApp.getFolderById(PASTA_RAIZ_DRIVE);

    let pastaApto;
    const foldersApto = pastaRaiz.getFoldersByName(apartamento);
    if (foldersApto.hasNext()) { pastaApto = foldersApto.next(); }
    else { pastaApto = pastaRaiz.createFolder(apartamento); }

    const hoje = new Date();
    const nomeData = String(hoje.getDate()).padStart(2,'0') + '-' + String(hoje.getMonth()+1).padStart(2,'0') + '-' + hoje.getFullYear();

    let pastaData;
    const foldersData = pastaApto.getFoldersByName(nomeData);
    if (foldersData.hasNext()) { pastaData = foldersData.next(); }
    else { pastaData = pastaApto.createFolder(nomeData); }

    const subNome = tipo === 'resolucao' ? 'Resoluções' :
                    tipo === 'trocas'    ? 'Trocas Cartuchos' :
                    tipo === 'observacoes' ? 'Observações Gerais' :
                    'Pendências';
    let subPasta;
    const foldersSub = pastaData.getFoldersByName(subNome);
    if (foldersSub.hasNext()) { subPasta = foldersSub.next(); }
    else { subPasta = pastaData.createFolder(subNome); }

    const links = [];
    fotosArr.forEach(function(f, idx) {
      try {
        if (!f || !f.base64) {
          Logger.log('Foto ' + idx + ' sem base64 — ignorada');
          return;
        }
        const base64str = f.base64.replace(/^data:image\/\w+;base64,/, '');
        Logger.log('Foto ' + idx + ': ' + Math.round(base64str.length / 1024) + ' KB base64');
        const blob = Utilities.newBlob(
          Utilities.base64Decode(base64str),
          f.mime || 'image/jpeg',
          f.nome || ('foto_' + idx + '_' + Date.now() + '.jpg')
        );
        const arquivo = subPasta.createFile(blob);
        try {
          arquivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        } catch(shareErr) {
          Logger.log('Aviso compartilhamento foto ' + idx + ': ' + shareErr.message);
        }
        const link = 'https://drive.google.com/file/d/' + arquivo.getId() + '/view';
        links.push(link);
        Logger.log('Foto ' + idx + ' salva: ' + link);
      } catch(errFoto) {
        Logger.log('Erro foto ' + idx + ': ' + errFoto.message);
      }
    });

    if (links.length === 0) return 'ERRO: nenhuma foto salva (ver logs Apps Script)';
    return links.join('\n');
  } catch(err) {
    Logger.log('Erro uploadFotosBase64: ' + err.message);
    return 'ERRO: ' + err.message;
  }
}

// ── Upload de foto para pendência já salva ────────────────────────────────
// Chamado pelo formulário após salvar a revisão, foto por foto
function uploadFotoPendencia(ss, dados) {
  try {
    const aba = ss.getSheetByName(NOME_ABA_PENDENCIAS);
    if (!aba) throw new Error('Aba Pendências não encontrada');

    const linhaNum = parseInt(dados.linha_planilha);
    if (!linhaNum || linhaNum < 2) throw new Error('Linha inválida: ' + dados.linha_planilha);

    // Faz upload da foto
    const pastaRaiz = DriveApp.getFolderById(PASTA_RAIZ_DRIVE);
    const aptNome = dados.apartamento || aba.getRange(linhaNum, 2).getValue() || 'Geral';

    let pastaApto;
    const fA = pastaRaiz.getFoldersByName(aptNome);
    pastaApto = fA.hasNext() ? fA.next() : pastaRaiz.createFolder(aptNome);

    const hoje = new Date();
    const nomeData = String(hoje.getDate()).padStart(2,'0') + '-' + String(hoje.getMonth()+1).padStart(2,'0') + '-' + hoje.getFullYear();
    let pastaData;
    const fD = pastaApto.getFoldersByName(nomeData);
    pastaData = fD.hasNext() ? fD.next() : pastaApto.createFolder(nomeData);

    let subPasta;
    const fS = pastaData.getFoldersByName('Pendências');
    subPasta = fS.hasNext() ? fS.next() : pastaData.createFolder('Pendências');

    const base64str = dados.foto_base64.replace(/^data:image\/\w+;base64,/, '');
    const blob = Utilities.newBlob(
      Utilities.base64Decode(base64str),
      'image/jpeg',
      dados.nome_arquivo || ('foto_' + Date.now() + '.jpg')
    );
    const arquivo = subPasta.createFile(blob);
    try {
      arquivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch(shareErr) {
      Logger.log('Aviso compartilhamento: ' + shareErr.message);
    }
    const novoLink = 'https://drive.google.com/file/d/' + arquivo.getId() + '/view';

    // Adiciona o link na célula da coluna L (col 12), preservando links existentes
    const celula = aba.getRange(linhaNum, 12);
    const valorAtual = celula.getValue();
    const novosLinks = (valorAtual && valorAtual !== '—')
      ? valorAtual + '\n' + novoLink
      : novoLink;
    celula.setValue(novosLinks);

    Logger.log('Foto salva na linha ' + linhaNum + ': ' + novoLink);

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok', link: novoLink }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    Logger.log('Erro uploadFotoPendencia: ' + err.message);
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'erro', msg: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── Criar pendências ──────────────────────────────────────────────────────
// Retorna objeto { hid: linhaNum, ele: linhaNum, ... } para cada seção criada
function criarPendencias(ss, d) {
  let aba = ss.getSheetByName(NOME_ABA_PENDENCIAS);

  if (!aba) {
    aba = ss.insertSheet(NOME_ABA_PENDENCIAS);
    const cabecalhos = [
      'ID', 'Apartamento', 'Andar', 'Seção', 'Descrição',
      'Data Abertura', 'Técnico Abertura',
      'Status', 'Data Resolução', 'Técnico Resolução',
      'ID Revisão Origem', 'Fotos Pendência', 'Fotos Resolução', 'Observação Resolução',
      'Destinação', 'Responsável', 'Urgente', 'Data Prevista'
    ];
    aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
    aba.getRange(1, 1, 1, cabecalhos.length).setFontWeight('bold');
    aba.setFrozenRows(1);
  }
  // Garante coluna 18 (Data Prevista) em planilhas antigas
  if (!aba.getRange(1, 18).getValue()) {
    aba.getRange(1, 18).setValue('Data Prevista').setFontWeight('bold');
  }

  const secoes = [
    { chave: 'hid',  secao: '💧 Hidráulico',       obs: d.hid_obs  },
    { chave: 'ele',  secao: '⚡ Elétrica',          obs: d.ele_obs  },
    { chave: 'mob',  secao: '🛋️ Móveis',            obs: d.mob_obs  },
    { chave: 'ele2', secao: '🍳 Eletrodomésticos',  obs: d.ele2_obs },
    { chave: 'por',  secao: '🚪 Portas',            obs: d.por_obs  },
    { chave: 'jan',  secao: '🪟 Janelas / Cortinas', obs: d.jan_obs  },
    { chave: 'pis',  secao: '🟫 Piso',              obs: d.pis_obs  },
    { chave: 'for',  secao: '🔲 Forro/Teto',        obs: d.for_obs  },
    { chave: 'par',  secao: '🖼️ Paredes',           obs: d.par_obs  },
    { chave: 'pin',  secao: '🎨 Pintura',            obs: d.pin_obs  },
    { chave: 'ref',  secao: '❄️ Refrigeração',       obs: d.ref_obs  },
    { chave: 'int',  secao: '🌐 Internet',           obs: d.int_obs  },
    { chave: 'psc',  secao: '🏊 Piscina',            obs: d.psc_obs  },
    // Observações Gerais: cria pendência se houver texto OU fotos adicionais
    {
      chave: 'obs',
      secao: '📋 Observações Gerais',
      obs: (d.observacoes && d.observacoes !== '—' && d.observacoes.trim() !== '')
        ? d.observacoes.trim()
        : (d.fotos_obs && Array.isArray(d.fotos_obs) && d.fotos_obs.length > 0 ? 'Fotos adicionais registradas' : '')
    },
  ];

  let proximaLinha = aba.getLastRow() + 1;
  const linhasCriadas = {};

  secoes.forEach(function(s) {
    if (!s.obs || s.obs === '—' || s.obs.trim() === '') return;

    const linhaNum = proximaLinha;
    const idPendencia = 'PEN-' + String(linhaNum - 1).padStart(4, '0');

    // Processar fotos desta seção já no momento de criar a pendência
    let linksFotos = '—';
    const fotosSecao = d['fotos_' + s.chave];
    if (fotosSecao && Array.isArray(fotosSecao) && fotosSecao.length > 0) {
      try {
        linksFotos = uploadFotosBase64(fotosSecao, d.apartamento || 'Geral', 'pendencia');
      } catch(errF) {
        Logger.log('Erro ao fazer upload de fotos da seção ' + s.chave + ': ' + errF.message);
      }
    }

    aba.appendRow([
      idPendencia,
      d.apartamento  || '—',
      d.andar        || '—',
      s.secao,
      s.obs.trim(),
      d.data_revisao || '—',
      d.tecnico      || '—',
      'Aberta',
      '—',
      '—',
      'REV-' + String(linhaNum - 1).padStart(3, '0'),
      linksFotos,
      '—',
      '—',
      d['dest_' + s.chave] || '',
      d['resp_' + s.chave] || '',
      d['urgente_' + s.chave] ? 'Sim' : '',
      d['data_' + s.chave] || '',
    ]);

    // Registra abertura no histórico da pendência
    try {
      registrarHistoricoPendencia(ss, idPendencia, 'abertura',
        'Pendência aberta na revisão do ' + (d.apartamento || '—') + '.',
        d.tecnico || '—');
    } catch(eH) { Logger.log('Erro hist abertura: ' + eH.message); }

    linhasCriadas[s.chave] = linhaNum;
    Logger.log('Pendência criada: ' + idPendencia + ' na linha ' + linhaNum + ' | fotos: ' + linksFotos);
    proximaLinha++;
  });

  return linhasCriadas;
}

// ── Salvar no Histórico ───────────────────────────────────────────────────
function salvarHistorico(ss, d) {
  let aba = ss.getSheetByName(NOME_ABA_HISTORICO);

  if (!aba) {
    aba = ss.insertSheet(NOME_ABA_HISTORICO);
    const cabecalhos = [
      'ID Revisão', 'Andar', 'Apartamento', 'Data Revisão', 'Próx. Revisão',
      'Técnico',
      'Hidráulico', 'Elétrica', 'Móveis', 'Eletrodomést.',
      'Portas', 'Janelas', 'Piso', 'Forro', 'Paredes', 'Internet',
      'Problemas', 'Observações Gerais',
      'Obs Hidráulico', 'Obs Elétrica', 'Obs Móveis', 'Obs Eletrodomést.',
      'Obs Portas', 'Obs Janelas', 'Obs Piso', 'Obs Forro', 'Obs Paredes', 'Obs Internet'
    ];
    aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
    aba.getRange(1, 1, 1, cabecalhos.length).setFontWeight('bold');
    aba.setFrozenRows(1);
  }

  const ultimaLinha = aba.getLastRow() + 1;
  const idRevisao   = 'REV-' + String(ultimaLinha - 1).padStart(3, '0');

  aba.getRange(ultimaLinha, 1, 1, 28).setValues([[
    idRevisao,
    d.andar               || '—',
    d.apartamento         || '—',
    d.data_revisao        || '—',
    d.proxima_revisao     || '—',
    d.tecnico             || '—',
    d.status_hidraulico   || '—',
    d.status_eletrica     || '—',
    d.status_mobiliario   || '—',
    d.status_eletrodomest || '—',
    d.status_portas       || '—',
    d.status_janelas      || '—',
    d.status_piso         || '—',
    d.status_forro        || '—',
    d.status_paredes      || '—',
    d.status_internet     || '—',
    '—',
    d.observacoes         || '—',
    d.hid_obs             || '—',
    d.ele_obs             || '—',
    d.mob_obs             || '—',
    d.ele2_obs            || '—',
    d.por_obs             || '—',
    d.jan_obs             || '—',
    d.pis_obs             || '—',
    d.for_obs             || '—',
    d.par_obs             || '—',
    d.int_obs             || '—',
  ]]);
}

// ── Atualizar Painel ──────────────────────────────────────────────────────
function atualizarPainel(ss, d) {
  let aba = ss.getSheetByName(NOME_ABA_PAINEL);

  if (!aba) {
    aba = ss.insertSheet(NOME_ABA_PAINEL);
    const cabecalhos = [
      'Nº', 'Andar', 'Apartamento', 'Última Revisão', 'Próxima Revisão',
      'Status', 'Hidráulico', 'Elétrica', 'Móveis', 'Eletrodomést.',
      'Portas', 'Janelas', 'Piso', 'Forro', 'Paredes', 'Internet', 'Último Técnico'
    ];
    aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
    aba.getRange(1, 1, 1, cabecalhos.length).setFontWeight('bold');
    aba.setFrozenRows(1);

    const aptos = [
      [1,'Térreo','Área Comum - Térreo'],
      [2,'Térreo','Apto 01'],[3,'Térreo','Apto 02'],[4,'Térreo','Apto 03'],
      [5,'Térreo','Apto 04'],[6,'Térreo','Apto 05'],[7,'Térreo','Apto 06'],
      [8,'Térreo','Apto 07'],[9,'Térreo','Apto 08'],[10,'Térreo','Apto 09'],
      [11,'Térreo','Apto 10'],[12,'Térreo','Apto 11'],[13,'Térreo','Apto 12'],
      [14,'Térreo','Apto 13'],
      [15,'1º Andar','Área Comum - 1º Andar'],
      [16,'1º Andar','Apto 101'],[17,'1º Andar','Apto 102'],[18,'1º Andar','Apto 103'],
      [19,'1º Andar','Apto 104'],[20,'1º Andar','Apto 105'],[21,'1º Andar','Apto 106'],
      [22,'1º Andar','Apto 107'],[23,'1º Andar','Apto 108'],[24,'1º Andar','Apto 109'],
      [25,'1º Andar','Apto 110'],[26,'1º Andar','Apto 111'],[27,'1º Andar','Apto 112'],
      [28,'2º Andar','Área Comum - 2º Andar'],
      [29,'2º Andar','Apto 201'],[30,'2º Andar','Apto 202'],[31,'2º Andar','Apto 203'],
      [32,'2º Andar','Apto 204'],[33,'2º Andar','Apto 205'],[34,'2º Andar','Apto 206'],
      [35,'2º Andar','Apto 207'],[36,'2º Andar','Apto 208'],[37,'2º Andar','Apto 209'],
      [38,'2º Andar','Apto 210'],[39,'2º Andar','Apto 211'],[40,'2º Andar','Apto 212'],
      [41,'2º Andar','Apto 213'],[42,'2º Andar','Apto 214'],
      [43,'3º Andar','Área Comum - 3º Andar'],
      [44,'3º Andar','Apto 301'],[45,'3º Andar','Apto 302'],[46,'3º Andar','Apto 303'],
      [47,'3º Andar','Apto 304'],[48,'3º Andar','Apto 305'],[49,'3º Andar','Apto 306'],
      [50,'Cobertura','Área Comum - Cobertura'],
    ];
    aptos.forEach(([num, andar, nome]) => {
      aba.getRange(num + 1, 1, 1, 17).setValues([[
        num, andar, nome,
        '—', '—', '⏳ Sem revisão',
        '—', '—', '—', '—', '—', '—', '—', '—', '—', '—', '—'
      ]]);
    });
  }

  // Buscar a linha do apartamento pelo NOME (coluna 3) — robusto a estruturas antigas/novas
  const aptNome = d.apartamento || '';
  if (!aptNome) return;

  const todosDados = aba.getDataRange().getValues();
  let linhaApt = -1;
  for (let i = 1; i < todosDados.length; i++) {
    if (todosDados[i][2] === aptNome) { linhaApt = i + 1; break; }
  }

  // Se não existe (ex.: Painel antigo sem áreas comuns), insere na posição correta
  if (linhaApt === -1) {
    const andarAtual = d.andar || '—';
    const numApt = parseInt(d.apartamento_num) || 0;

    // Procura a primeira linha do mesmo andar (para inserir antes dela)
    let posInsert = -1;
    for (let i = 1; i < todosDados.length; i++) {
      if (todosDados[i][1] === andarAtual) { posInsert = i + 1; break; }
    }

    if (posInsert !== -1) {
      // Insere uma linha em branco antes do primeiro apto do andar e preenche
      aba.insertRowBefore(posInsert);
      aba.getRange(posInsert, 1, 1, 17).setValues([[
        numApt, andarAtual, aptNome,
        '—', '—', '⏳ Sem revisão',
        '—', '—', '—', '—', '—', '—', '—', '—', '—', '—', '—'
      ]]);
      linhaApt = posInsert;
    } else {
      // Andar não existe na planilha (ex.: Cobertura ausente) — adiciona no fim
      const novaLinha = aba.getLastRow() + 1;
      aba.getRange(novaLinha, 1, 1, 17).setValues([[
        numApt, andarAtual, aptNome,
        '—', '—', '⏳ Sem revisão',
        '—', '—', '—', '—', '—', '—', '—', '—', '—', '—', '—'
      ]]);
      linhaApt = novaLinha;
    }

    // Renumera a coluna Nº sequencialmente após inserir/criar linha nova
    try { renumerarPainel(aba); } catch(eR) { Logger.log('Erro renumeração: ' + eR.message); }
  }

  const hoje = new Date();
  const partes = (d.proxima_revisao || '').split('/');
  const dataProx = partes.length === 3 ? new Date(partes[2], partes[1] - 1, partes[0]) : new Date();
  const diasRestantes = Math.round((dataProx - hoje) / (1000 * 60 * 60 * 24));
  let status = '';
  if (diasRestantes < 0)        status = '🔴 Vencido';
  else if (diasRestantes <= 14) status = '⚠️ Próximo';
  else                          status = '✅ Em Dia';

  aba.getRange(linhaApt, 4, 1, 14).setValues([[
    d.data_revisao,
    d.proxima_revisao,
    status,
    d.status_hidraulico   || '—',
    d.status_eletrica     || '—',
    d.status_mobiliario   || '—',
    d.status_eletrodomest || '—',
    d.status_portas       || '—',
    d.status_janelas      || '—',
    d.status_piso         || '—',
    d.status_forro        || '—',
    d.status_paredes      || '—',
    d.status_internet     || '—',
    d.tecnico             || '—',
  ]]);
}

// ── Enviar e-mail ─────────────────────────────────────────────────────────
function enviarEmail(d) {
  const secoes = [
    { nome: '💧 Hidráulico',       obs: d.hid_obs  },
    { nome: '⚡ Elétrica',         obs: d.ele_obs  },
    { nome: '🛋️ Móveis',           obs: d.mob_obs  },
    { nome: '🍳 Eletrodomésticos', obs: d.ele2_obs },
    { nome: '🚪 Portas',           obs: d.por_obs  },
    { nome: '🪟 Janelas / Cortinas', obs: d.jan_obs  },
    { nome: '🟫 Piso',             obs: d.pis_obs  },
    { nome: '🔲 Forro/Teto',       obs: d.for_obs  },
    { nome: '🖼️ Paredes',          obs: d.par_obs  },
    { nome: '🎨 Pintura',          obs: d.pin_obs  },
    { nome: '❄️ Refrigeração',     obs: d.ref_obs  },
    { nome: '🌐 Internet',         obs: d.int_obs  },
    { nome: '🏊 Piscina',          obs: d.psc_obs  },
  ];
  const pendencias = secoes
    .filter(s => s.obs && s.obs !== '—' && s.obs.trim() !== '')
    .map(s => `• ${s.nome}: ${s.obs}`)
    .join('\n');

  const assunto = `✅ Revisão registrada — ${d.apartamento} | Pousada Marie Claire`;
  const corpo = corpoEmailRevisao_({
    apartamento: d.apartamento, andar: d.andar, data: d.data_revisao, tecnico: d.tecnico,
    pendencias: pendencias, proxima: d.proxima_revisao, observacoes: d.observacoes,
    rodape: 'Os dados foram salvos automaticamente no Google Sheets.'
  });

  GmailApp.sendEmail(EMAIL_DESTINO, assunto, corpo);
}

// Corpo do e-mail de revisão (compartilhado por enviarEmail e notificarRevisao)
function corpoEmailRevisao_(x) {
  return `
Olá, Leonardo!

Uma nova revisão geral foi registrada:

━━━━━━━━━━━━━━━━━━━━━━━━━━
🏨 ${x.apartamento}  (${x.andar})
📅 Data: ${x.data}
👷 Técnico: ${x.tecnico}
━━━━━━━━━━━━━━━━━━━━━━━━━━

${x.pendencias ? `🔧 PENDÊNCIAS ABERTAS NESTA REVISÃO:\n${x.pendencias}\n\n` : '✅ Nenhuma pendência registrada.\n\n'}
📅 Próxima revisão programada: ${x.proxima}

━━━━━━━━━━━━━━━━━━━━━━━━━━
📝 OBSERVAÇÕES GERAIS:
${x.observacoes || '—'}

${x.rodape}

Atenciosamente,
Sistema de Controle de Revisões
Pousada Marie Claire
  `;
}

// ── Aviso de revisão salva no app de gestão ──────────────────────────────
// POST {action:'notificar_revisao', local, andar, data, proxima, tecnico, itens, obs,
//       problemas, obsGerais, pendencias:[{secao, descricao}]}
// Só envia o e-mail para EMAIL_DESTINO; não grava nada na planilha.
function notificarRevisao(d) {
  try {
    const fmt = function(v) {
      const m = String(v || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
      return m ? m[3] + '/' + m[2] + '/' + m[1] : (v || '—');
    };
    const lista = (d.pendencias || [])
      .filter(function(p) { return p && p.descricao && String(p.descricao).trim() !== ''; })
      .map(function(p) { return '• ' + (p.secao || 'Geral') + ': ' + p.descricao; });
    if (d.problemas && String(d.problemas).trim() !== '' && d.problemas !== '—') {
      lista.push('• Problemas: ' + d.problemas);
    }
    const local = d.local || '—';
    const corpo = corpoEmailRevisao_({
      apartamento: local, andar: d.andar || '—', data: fmt(d.data), tecnico: d.tecnico || '—',
      pendencias: lista.join('\n'), proxima: fmt(d.proxima), observacoes: d.obsGerais,
      rodape: 'Os dados foram salvos no app de gestão (pousada-marie-claire.web.app).'
    });
    GmailApp.sendEmail(EMAIL_DESTINO, '✅ Revisão registrada — ' + local + ' | Pousada Marie Claire', corpo);
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'erro', msg: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── Teste diagnóstico — execute manualmente no editor do Apps Script ─────
// Selecione esta função e clique em ▶ Executar para ver se a pasta do Drive está OK
function testarPastaDrive() {
  try {
    const pasta = DriveApp.getFolderById(PASTA_RAIZ_DRIVE);
    Logger.log('✅ Pasta encontrada: ' + pasta.getName());
    Logger.log('URL: ' + pasta.getUrl());

    // Testa criar subpasta
    const teste = pasta.createFolder('_TESTE_DELETAR');
    Logger.log('✅ Subpasta criada: ' + teste.getName());
    teste.setTrashed(true);
    Logger.log('✅ Subpasta deletada — tudo OK!');

    // Testa criar arquivo de texto
    const blob = Utilities.newBlob('teste', 'text/plain', 'teste.txt');
    const arq = pasta.createFile(blob);
    arq.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    Logger.log('✅ Arquivo criado: ' + arq.getUrl());
    arq.setTrashed(true);
    Logger.log('✅ Arquivo deletado — DRIVE FUNCIONANDO CORRETAMENTE');
  } catch(err) {
    Logger.log('❌ ERRO: ' + err.message);
  }
}

// ═════════════════════════════════════════════════════════════════════════
// ATUALIZAR DESTINAÇÃO (Interno / Terceirizado)
// ═════════════════════════════════════════════════════════════════════════
function atualizarDestinacao(ss, dados) {
  try {
    const aba = ss.getSheetByName(NOME_ABA_PENDENCIAS);
    if (!aba) throw new Error('Aba Pendências não encontrada');

    // Garantir cabeçalhos das colunas 15 e 16
    const cab15 = aba.getRange(1, 15);
    if (!cab15.getValue()) { cab15.setValue('Destinação').setFontWeight('bold'); }
    const cab16 = aba.getRange(1, 16);
    if (!cab16.getValue()) { cab16.setValue('Responsável').setFontWeight('bold'); }

    let linhaNum = parseInt(dados.linha_planilha);
    // Se linha não veio ou inválida, busca pela ID
    if (!linhaNum || linhaNum < 2) {
      const todos = aba.getDataRange().getValues();
      for (let i = 1; i < todos.length; i++) {
        if (todos[i][0] === dados.id_pendencia) { linhaNum = i + 1; break; }
      }
    }
    if (!linhaNum || linhaNum < 2) throw new Error('Pendência não encontrada');

    const destAtual = aba.getRange(linhaNum, 15).getValue() || '';
    const respAtual = aba.getRange(linhaNum, 16).getValue() || '';

    const destNovo = (dados.destinacao || '').toLowerCase();
    const respNovo = dados.responsavel || '';

    aba.getRange(linhaNum, 15).setValue(destNovo);
    aba.getRange(linhaNum, 16).setValue(respNovo);

    // Registra mudança no histórico
    try {
      const idPend = aba.getRange(linhaNum, 1).getValue();
      const tipoLabel = destNovo === 'interno' ? '🏨 Interno' : destNovo === 'terceirizado' ? '🛠️ Terceirizado' : '—';
      let desc = 'Destinação definida: ' + tipoLabel;
      if (respNovo) desc += ' · Responsável: ' + respNovo;
      if (destAtual && destAtual.toLowerCase() !== destNovo) {
        desc = 'Destinação alterada de "' + destAtual + '" para "' + tipoLabel + '"';
        if (respNovo) desc += ' · Responsável: ' + respNovo;
      }
      registrarHistoricoPendencia(ss, idPend, 'destinacao', desc, respNovo || '—');
    } catch(eH) { Logger.log('Erro hist destinação: ' + eH.message); }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'erro', msg: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ═════════════════════════════════════════════════════════════════════════
// MARCAR/DESMARCAR PENDÊNCIA COMO URGENTE
// ═════════════════════════════════════════════════════════════════════════
function marcarUrgente(ss, dados) {
  try {
    const aba = ss.getSheetByName(NOME_ABA_PENDENCIAS);
    if (!aba) throw new Error('Aba Pendências não encontrada');

    // Garante cabeçalho na coluna 17
    const cab17 = aba.getRange(1, 17);
    if (!cab17.getValue()) { cab17.setValue('Urgente').setFontWeight('bold'); }

    let linhaNum = parseInt(dados.linha_planilha);
    if (!linhaNum || linhaNum < 2) {
      const todos = aba.getDataRange().getValues();
      for (let i = 1; i < todos.length; i++) {
        if (todos[i][0] === dados.id_pendencia) { linhaNum = i + 1; break; }
      }
    }
    if (!linhaNum || linhaNum < 2) throw new Error('Pendência não encontrada');

    const novoValor = dados.urgente ? 'Sim' : '';
    aba.getRange(linhaNum, 17).setValue(novoValor);

    // Histórico
    try {
      const idPend = aba.getRange(linhaNum, 1).getValue();
      const desc = dados.urgente
        ? '🚨 Pendência marcada como URGENTE'
        : 'Marcação de urgência removida';
      registrarHistoricoPendencia(ss, idPend, 'urgente', desc, dados.autor || '—');
    } catch(eH) { Logger.log('Erro hist urgente: ' + eH.message); }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'erro', msg: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ═════════════════════════════════════════════════════════════════════════
// EDITAR PENDÊNCIA (descrição e/ou data prevista)
// ═════════════════════════════════════════════════════════════════════════
function editarPendencia(ss, dados) {
  try {
    const aba = ss.getSheetByName(NOME_ABA_PENDENCIAS);
    if (!aba) throw new Error('Aba Pendências não encontrada');

    let linhaNum = parseInt(dados.linha_planilha);
    if (!linhaNum || linhaNum < 2) {
      const todos = aba.getDataRange().getValues();
      for (let i = 1; i < todos.length; i++) {
        if (todos[i][0] === dados.id_pendencia) { linhaNum = i + 1; break; }
      }
    }
    if (!linhaNum || linhaNum < 2) throw new Error('Pendência não encontrada');

    const descAtual = aba.getRange(linhaNum, 5).getValue();
    const destAtual = String(aba.getRange(linhaNum, 15).getValue() || '');
    const respAtual = String(aba.getRange(linhaNum, 16).getValue() || '');

    if (typeof dados.descricao === 'string') {
      aba.getRange(linhaNum, 5).setValue(dados.descricao);
    }
    if (typeof dados.destinacao === 'string') {
      if (!aba.getRange(1, 15).getValue()) {
        aba.getRange(1, 15).setValue('Destinação').setFontWeight('bold');
      }
      aba.getRange(linhaNum, 15).setValue(String(dados.destinacao).toLowerCase());
    }
    if (typeof dados.responsavel === 'string') {
      if (!aba.getRange(1, 16).getValue()) {
        aba.getRange(1, 16).setValue('Responsável').setFontWeight('bold');
      }
      aba.getRange(linhaNum, 16).setValue(dados.responsavel);
    }
    if (typeof dados.data_prevista === 'string') {
      // Garante cabeçalho da coluna 18
      if (!aba.getRange(1, 18).getValue()) {
        aba.getRange(1, 18).setValue('Data Prevista').setFontWeight('bold');
      }
      aba.getRange(linhaNum, 18).setValue(dados.data_prevista || '');
    }

    // Histórico — descreve o que efetivamente mudou
    try {
      const idPend = aba.getRange(linhaNum, 1).getValue();
      const mudancas = [];
      if (typeof dados.descricao === 'string' && dados.descricao !== descAtual) {
        mudancas.push('descrição atualizada');
      }
      const destNovo = typeof dados.destinacao === 'string' ? dados.destinacao.toLowerCase() : null;
      if (destNovo !== null && destNovo !== destAtual.toLowerCase()) {
        const rotulo = destNovo === 'interno' ? '🏨 Equipe Interna'
                     : destNovo === 'terceirizado' ? '🤝 Terceirizado' : '— sem destinação —';
        mudancas.push('destinação alterada para ' + rotulo);
      }
      if (typeof dados.responsavel === 'string' && dados.responsavel !== respAtual) {
        mudancas.push('responsável alterado para "' + (dados.responsavel || '—') + '"');
      }
      if (dados.data_prevista) mudancas.push('data prevista: ' + dados.data_prevista);

      registrarHistoricoPendencia(ss, idPend, 'edicao',
        mudancas.length > 0 ? 'Pendência editada — ' + mudancas.join(' · ') : 'Pendência editada',
        dados.autor || '—');
    } catch(eH) { Logger.log('Erro hist edição: ' + eH.message); }

    return ContentService.createTextOutput(JSON.stringify({ status: 'ok' })).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'erro', msg: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

// ═════════════════════════════════════════════════════════════════════════
// EXCLUIR PENDÊNCIA (remove a linha da planilha)
// ═════════════════════════════════════════════════════════════════════════
function excluirPendencia(ss, dados) {
  try {
    const aba = ss.getSheetByName(NOME_ABA_PENDENCIAS);
    if (!aba) throw new Error('Aba Pendências não encontrada');

    let linhaNum = parseInt(dados.linha_planilha);
    // Sempre confirma pela ID (linhas podem mudar de posição)
    const todos = aba.getDataRange().getValues();
    let achou = false;
    if (linhaNum >= 2 && todos[linhaNum - 1] && todos[linhaNum - 1][0] === dados.id_pendencia) {
      achou = true;
    } else {
      for (let i = 1; i < todos.length; i++) {
        if (todos[i][0] === dados.id_pendencia) { linhaNum = i + 1; achou = true; break; }
      }
    }
    if (!achou) throw new Error('Pendência não encontrada');

    // Registra no histórico antes de remover
    try {
      registrarHistoricoPendencia(ss, dados.id_pendencia, 'exclusao',
        '🗑️ Pendência excluída do sistema.',
        dados.autor || '—');
    } catch(eH) {}

    aba.deleteRow(linhaNum);

    return ContentService.createTextOutput(JSON.stringify({ status: 'ok' })).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'erro', msg: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

// ═════════════════════════════════════════════════════════════════════════
// COMENTÁRIO/ATUALIZAÇÃO NO HISTÓRICO DE UMA PENDÊNCIA
// ═════════════════════════════════════════════════════════════════════════
function adicionarComentarioPendencia(ss, dados) {
  try {
    if (!dados.id_pendencia) throw new Error('ID da pendência não informada');
    if (!dados.descricao)    throw new Error('Descrição vazia');

    registrarHistoricoPendencia(ss, dados.id_pendencia, 'comentario',
      dados.descricao, dados.autor || '—');

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'erro', msg: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ═════════════════════════════════════════════════════════════════════════
// HELPER: registra uma entrada no histórico de uma pendência
// ═════════════════════════════════════════════════════════════════════════
function registrarHistoricoPendencia(ss, idPend, tipo, descricao, autor) {
  let aba = ss.getSheetByName(NOME_ABA_HIST_PEND);
  if (!aba) {
    aba = ss.insertSheet(NOME_ABA_HIST_PEND);
    const cabecalhos = ['ID Histórico', 'ID Pendência', 'Data/Hora', 'Tipo', 'Descrição', 'Autor'];
    aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
    aba.getRange(1, 1, 1, cabecalhos.length).setFontWeight('bold');
    aba.setFrozenRows(1);
  }
  const proxLinha = aba.getLastRow() + 1;
  const idHist = 'HIST-' + String(proxLinha - 1).padStart(5, '0');
  const agora = new Date();
  const dataHora = formatarDataHora(agora);
  aba.appendRow([idHist, idPend, dataHora, tipo, descricao, autor || '—']);
}

function formatarDataHora(d) {
  const dia = String(d.getDate()).padStart(2,'0');
  const mes = String(d.getMonth()+1).padStart(2,'0');
  const ano = d.getFullYear();
  const hh  = String(d.getHours()).padStart(2,'0');
  const mm  = String(d.getMinutes()).padStart(2,'0');
  return dia + '/' + mes + '/' + ano + ' ' + hh + ':' + mm;
}

// ═════════════════════════════════════════════════════════════════════════
// RETORNAR PENDÊNCIAS GERAL (todas em aberto, com destinação/responsável)
// ═════════════════════════════════════════════════════════════════════════
function retornarPendenciasGeral() {
  try {
    const ss  = SpreadsheetApp.getActiveSpreadsheet();
    const aba = ss.getSheetByName(NOME_ABA_PENDENCIAS);
    if (!aba) {
      return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);
    }

    const dados = aba.getDataRange().getValues();
    const hoje = new Date(); hoje.setHours(0,0,0,0);
    const resultado = [];
    for (let i = 1; i < dados.length; i++) {
      const linha = dados[i];
      if (linha[7] !== 'Aberta') continue;

      // Oculta pendências cuja data prevista ainda não chegou
      const dataPrev = linha[17];
      if (dataPrev) {
        let dp = null;
        if (dataPrev instanceof Date) dp = new Date(dataPrev);
        else if (typeof dataPrev === 'string' && dataPrev.length >= 10) {
          // formato esperado: YYYY-MM-DD
          const parts = dataPrev.substring(0,10).split('-');
          if (parts.length === 3) dp = new Date(parts[0], parts[1]-1, parts[2]);
        }
        if (dp) {
          dp.setHours(0,0,0,0);
          if (dp.getTime() > hoje.getTime()) continue; // ainda não chegou
        }
      }

      resultado.push({
        id:             linha[0]  || '',
        apartamento:    linha[1]  || '',
        andar:          linha[2]  || '',
        secao:          linha[3]  || '',
        descricao:      linha[4]  || '',
        data_abertura:  formatarData(linha[5]),
        tecnico_abre:   linha[6]  || '',
        fotos:          linha[11] || '',
        destinacao:     linha[14] || '',
        responsavel:    linha[15] || '',
        urgente:        !!(linha[16] && String(linha[16]).toLowerCase().indexOf('sim') !== -1),
        data_prevista:  dataPrev ? (dataPrev instanceof Date ? formatarData(dataPrev) : String(dataPrev).substring(0,10)) : '',
        linha_planilha: i + 1,
      });
    }
    return ContentService
      .createTextOutput(JSON.stringify(resultado))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService
      .createTextOutput(JSON.stringify({ erro: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ═════════════════════════════════════════════════════════════════════════
// HISTÓRICO COMPLETO DE UM APARTAMENTO / ÁREA COMUM
// Retorna TODAS as pendências (abertas e resolvidas) + o histórico de eventos
// de cada uma, para geração do relatório em PDF.
// ═════════════════════════════════════════════════════════════════════════
function retornarHistoricoApartamento(apartamento) {
  try {
    if (!apartamento) {
      return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);
    }

    const ss  = SpreadsheetApp.getActiveSpreadsheet();
    const aba = ss.getSheetByName(NOME_ABA_PENDENCIAS);
    if (!aba) {
      return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);
    }

    // Carrega o histórico de eventos uma única vez, indexado por ID de pendência
    const eventosPorId = {};
    try {
      const abaHist = ss.getSheetByName(NOME_ABA_HIST_PEND);
      if (abaHist && abaHist.getLastRow() > 1) {
        const dadosHist = abaHist.getDataRange().getValues();
        for (let i = 1; i < dadosHist.length; i++) {
          const idPend = dadosHist[i][1];
          if (!idPend) continue;
          if (!eventosPorId[idPend]) eventosPorId[idPend] = [];
          const dv = dadosHist[i][2];
          eventosPorId[idPend].push({
            data:      (dv instanceof Date) ? formatarDataHora(dv) : String(dv || ''),
            tipo:      dadosHist[i][3] || '',
            descricao: dadosHist[i][4] || '',
            autor:     dadosHist[i][5] || '',
          });
        }
      }
    } catch(eH) { Logger.log('Erro ao ler histórico: ' + eH.message); }

    const dados = aba.getDataRange().getValues();
    const resultado = [];

    for (let i = 1; i < dados.length; i++) {
      const linha = dados[i];
      if (String(linha[1]).trim() !== String(apartamento).trim()) continue;

      const id = linha[0] || '';
      const dataAbertura = linha[5];

      resultado.push({
        id:                 id,
        apartamento:        linha[1]  || '',
        andar:              linha[2]  || '',
        secao:              linha[3]  || '',
        descricao:          linha[4]  || '',
        data_abertura:      formatarData(dataAbertura),
        ordem:              _timestampOrdenacao(dataAbertura, id),
        tecnico_abre:       linha[6]  || '',
        status:             linha[7]  || 'Aberta',
        data_resolucao:     linha[8] && linha[8] !== '—' ? formatarData(linha[8]) : '',
        tecnico_resolucao:  linha[9] && linha[9] !== '—' ? linha[9] : '',
        fotos:              linha[11] || '',
        fotos_resolucao:    linha[12] && linha[12] !== '—' ? linha[12] : '',
        obs_resolucao:      linha[13] && linha[13] !== '—' ? linha[13] : '',
        destinacao:         linha[14] || '',
        responsavel:        linha[15] || '',
        urgente:            !!(linha[16] && String(linha[16]).toLowerCase().indexOf('sim') !== -1),
        data_prevista:      linha[17] ? (linha[17] instanceof Date ? formatarData(linha[17]) : String(linha[17]).substring(0,10)) : '',
        eventos:            eventosPorId[id] || [],
      });
    }

    // Mais recentes primeiro
    resultado.sort(function(a, b) { return b.ordem - a.ordem; });

    return ContentService
      .createTextOutput(JSON.stringify(resultado))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService
      .createTextOutput(JSON.stringify({ erro: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// Converte a data de abertura em número ordenável.
// Se a data estiver ausente/inválida, usa o número sequencial do ID (PEN-0007).
function _timestampOrdenacao(valorData, id) {
  if (valorData instanceof Date && !isNaN(valorData.getTime())) return valorData.getTime();
  const s = String(valorData || '');
  const m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})/);
  if (m) {
    const d = new Date(parseInt(m[3]), parseInt(m[2]) - 1, parseInt(m[1]));
    if (!isNaN(d.getTime())) return d.getTime();
  }
  const mid = String(id || '').match(/(\d+)/);
  return mid ? parseInt(mid[1]) : 0;
}

// ═════════════════════════════════════════════════════════════════════════
// RETORNAR HISTÓRICO DE UMA PENDÊNCIA
// ═════════════════════════════════════════════════════════════════════════
function retornarHistoricoPendencia(idPend) {
  try {
    const ss  = SpreadsheetApp.getActiveSpreadsheet();
    const aba = ss.getSheetByName(NOME_ABA_HIST_PEND);
    if (!aba) {
      return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);
    }

    const dados = aba.getDataRange().getValues();
    const resultado = [];
    for (let i = 1; i < dados.length; i++) {
      if (dados[i][1] !== idPend) continue;
      const dataVal = dados[i][2];
      let dataFmt = String(dataVal);
      if (dataVal instanceof Date) dataFmt = formatarDataHora(dataVal);
      resultado.push({
        id_hist:   dados[i][0] || '',
        data:      dataFmt,
        tipo:      dados[i][3] || '',
        descricao: dados[i][4] || '',
        autor:     dados[i][5] || '',
      });
    }
    return ContentService
      .createTextOutput(JSON.stringify(resultado))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService
      .createTextOutput(JSON.stringify({ erro: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ═════════════════════════════════════════════════════════════════════════
// DIRETRIZES — salvar / excluir / listar
// ═════════════════════════════════════════════════════════════════════════
function obterAbaDiretrizes(ss) {
  let aba = ss.getSheetByName(NOME_ABA_DIRETRIZES);
  if (!aba) {
    aba = ss.insertSheet(NOME_ABA_DIRETRIZES);
    const cabecalhos = ['ID', 'Título', 'Subtítulo', 'Conteúdo', 'Data Atualização', 'Autor'];
    aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
    aba.getRange(1, 1, 1, cabecalhos.length).setFontWeight('bold');
    aba.setFrozenRows(1);
  }
  return aba;
}

function salvarDiretriz(ss, dados) {
  try {
    const aba = obterAbaDiretrizes(ss);
    const agora = formatarDataHora(new Date());

    if (dados.id) {
      // Atualizar existente
      const todos = aba.getDataRange().getValues();
      for (let i = 1; i < todos.length; i++) {
        if (todos[i][0] === dados.id) {
          aba.getRange(i + 1, 2).setValue(dados.titulo || '');
          aba.getRange(i + 1, 3).setValue(dados.subtitulo || '');
          aba.getRange(i + 1, 4).setValue(dados.conteudo || '');
          aba.getRange(i + 1, 5).setValue(agora);
          aba.getRange(i + 1, 6).setValue(dados.autor || '—');
          return ContentService.createTextOutput(JSON.stringify({ status: 'ok', id: dados.id })).setMimeType(ContentService.MimeType.JSON);
        }
      }
    }

    // Criar nova
    const proxLinha = aba.getLastRow() + 1;
    const novoId = 'DIR-' + String(proxLinha - 1).padStart(4, '0');
    aba.appendRow([
      novoId,
      dados.titulo || '',
      dados.subtitulo || '',
      dados.conteudo || '',
      agora,
      dados.autor || '—',
    ]);

    return ContentService.createTextOutput(JSON.stringify({ status: 'ok', id: novoId })).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'erro', msg: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

function excluirDiretriz(ss, dados) {
  try {
    const aba = obterAbaDiretrizes(ss);
    const todos = aba.getDataRange().getValues();
    for (let i = 1; i < todos.length; i++) {
      if (todos[i][0] === dados.id) {
        aba.deleteRow(i + 1);
        return ContentService.createTextOutput(JSON.stringify({ status: 'ok' })).setMimeType(ContentService.MimeType.JSON);
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ status: 'erro', msg: 'Diretriz não encontrada' })).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'erro', msg: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

function retornarDiretrizes() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const aba = ss.getSheetByName(NOME_ABA_DIRETRIZES);
    if (!aba) {
      return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);
    }
    const dados = aba.getDataRange().getValues();
    const resultado = [];
    for (let i = 1; i < dados.length; i++) {
      const dataVal = dados[i][4];
      let dataFmt = String(dataVal);
      if (dataVal instanceof Date) dataFmt = formatarDataHora(dataVal);
      resultado.push({
        id:                dados[i][0] || '',
        titulo:            dados[i][1] || '',
        subtitulo:         dados[i][2] || '',
        conteudo:          dados[i][3] || '',
        data_atualizacao:  dataFmt,
        autor:             dados[i][5] || '',
      });
    }
    return ContentService.createTextOutput(JSON.stringify(resultado)).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ erro: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

// ═════════════════════════════════════════════════════════════════════════
// GERÊNCIA — COMPRAS E ORÇAMENTOS
// ═════════════════════════════════════════════════════════════════════════
function obterAbaCompras(ss) {
  let aba = ss.getSheetByName(NOME_ABA_COMPRAS);
  if (!aba) {
    aba = ss.insertSheet(NOME_ABA_COMPRAS);
    const cabecalhos = ['ID', 'Título', 'Subtítulo', 'Descrição', 'Fotos', 'Urgente', 'Data Atualização', 'Autor', 'Status'];
    aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
    aba.getRange(1, 1, 1, cabecalhos.length).setFontWeight('bold');
    aba.setFrozenRows(1);
  }
  // Garante coluna 9 (Status)
  if (!aba.getRange(1, 9).getValue()) {
    aba.getRange(1, 9).setValue('Status').setFontWeight('bold');
  }
  return aba;
}

function marcarConcluidaCompra(ss, dados) {
  try {
    const aba = obterAbaCompras(ss);
    const todos = aba.getDataRange().getValues();
    for (let i = 1; i < todos.length; i++) {
      if (todos[i][0] === dados.id) {
        aba.getRange(i + 1, 9).setValue(dados.concluida ? 'Concluída' : '');
        try {
          registrarHistoricoCompraInterno(ss, dados.id,
            dados.concluida ? 'concluida' : 'reaberta',
            dados.concluida ? '✅ Marcada como concluída' : 'Reaberta',
            dados.autor || '—');
        } catch(eH) {}
        return ContentService.createTextOutput(JSON.stringify({ status: 'ok' })).setMimeType(ContentService.MimeType.JSON);
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ status: 'erro', msg: 'Item não encontrado' })).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'erro', msg: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

function salvarCompra(ss, dados) {
  try {
    const aba = obterAbaCompras(ss);
    const agora = formatarDataHora(new Date());

    // Upload de fotos (se houver)
    let linksFotos = '';
    if (dados.fotos && Array.isArray(dados.fotos) && dados.fotos.length > 0) {
      try {
        linksFotos = uploadFotosBase64(dados.fotos, 'Compras e Orçamentos', 'pendencia');
        if (linksFotos === '—') linksFotos = '';
      } catch(eF) { Logger.log('Erro fotos compra: ' + eF.message); }
    }

    if (dados.id) {
      // Atualiza existente
      const todos = aba.getDataRange().getValues();
      for (let i = 1; i < todos.length; i++) {
        if (todos[i][0] === dados.id) {
          aba.getRange(i + 1, 2).setValue(dados.titulo || '');
          aba.getRange(i + 1, 3).setValue(dados.subtitulo || '');
          aba.getRange(i + 1, 4).setValue(dados.descricao || '');
          // Se novas fotos vieram, anexa aos links existentes
          if (linksFotos) {
            const fotosAtuais = aba.getRange(i + 1, 5).getValue() || '';
            const novos = fotosAtuais ? (fotosAtuais + '\n' + linksFotos) : linksFotos;
            aba.getRange(i + 1, 5).setValue(novos);
          }
          aba.getRange(i + 1, 6).setValue(dados.urgente ? 'Sim' : '');
          aba.getRange(i + 1, 7).setValue(agora);
          aba.getRange(i + 1, 8).setValue(dados.autor || '—');

          try {
            registrarHistoricoCompraInterno(ss, dados.id, 'atualizacao',
              'Item atualizado: ' + (dados.titulo || ''),
              dados.autor || '—');
          } catch(eH) { Logger.log('Erro hist compra: ' + eH.message); }

          return ContentService.createTextOutput(JSON.stringify({ status: 'ok', id: dados.id })).setMimeType(ContentService.MimeType.JSON);
        }
      }
    }

    // Cria novo
    const proxLinha = aba.getLastRow() + 1;
    const novoId = 'CO-' + String(proxLinha - 1).padStart(4, '0');
    aba.appendRow([
      novoId,
      dados.titulo || '',
      dados.subtitulo || '',
      dados.descricao || '',
      linksFotos || '',
      dados.urgente ? 'Sim' : '',
      agora,
      dados.autor || '—',
    ]);

    try {
      registrarHistoricoCompraInterno(ss, novoId, 'abertura',
        'Item criado: ' + (dados.titulo || ''),
        dados.autor || '—');
    } catch(eH) { Logger.log('Erro hist compra abertura: ' + eH.message); }

    return ContentService.createTextOutput(JSON.stringify({ status: 'ok', id: novoId })).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'erro', msg: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

function excluirCompra(ss, dados) {
  try {
    const aba = obterAbaCompras(ss);
    const todos = aba.getDataRange().getValues();
    for (let i = 1; i < todos.length; i++) {
      if (todos[i][0] === dados.id) {
        aba.deleteRow(i + 1);
        return ContentService.createTextOutput(JSON.stringify({ status: 'ok' })).setMimeType(ContentService.MimeType.JSON);
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ status: 'erro', msg: 'Item não encontrado' })).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'erro', msg: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

function marcarUrgenteCompra(ss, dados) {
  try {
    const aba = obterAbaCompras(ss);
    const todos = aba.getDataRange().getValues();
    for (let i = 1; i < todos.length; i++) {
      if (todos[i][0] === dados.id) {
        aba.getRange(i + 1, 6).setValue(dados.urgente ? 'Sim' : '');
        try {
          registrarHistoricoCompraInterno(ss, dados.id, 'urgente',
            dados.urgente ? '🚨 Marcado como URGENTE' : 'Urgência removida',
            dados.autor || '—');
        } catch(eH) {}
        return ContentService.createTextOutput(JSON.stringify({ status: 'ok' })).setMimeType(ContentService.MimeType.JSON);
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ status: 'erro', msg: 'Item não encontrado' })).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'erro', msg: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

function adicionarComentarioCompra(ss, dados) {
  try {
    if (!dados.id)        throw new Error('ID não informado');
    if (!dados.descricao) throw new Error('Descrição vazia');
    registrarHistoricoCompraInterno(ss, dados.id, 'comentario', dados.descricao, dados.autor || '—');
    return ContentService.createTextOutput(JSON.stringify({ status: 'ok' })).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'erro', msg: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

// Registra entrada no Histórico Pendências (compartilhado) com ID CO-XXXX
function registrarHistoricoCompraInterno(ss, idCompra, tipo, descricao, autor) {
  registrarHistoricoPendencia(ss, idCompra, tipo, descricao, autor);
}

function retornarCompras() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const aba = ss.getSheetByName(NOME_ABA_COMPRAS);
    if (!aba) {
      return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);
    }
    const dados = aba.getDataRange().getValues();
    const resultado = [];
    for (let i = 1; i < dados.length; i++) {
      const dataVal = dados[i][6];
      let dataFmt = String(dataVal);
      if (dataVal instanceof Date) dataFmt = formatarDataHora(dataVal);
      resultado.push({
        id:                dados[i][0] || '',
        titulo:            dados[i][1] || '',
        subtitulo:         dados[i][2] || '',
        descricao:         dados[i][3] || '',
        fotos:             dados[i][4] || '',
        urgente:           !!(dados[i][5] && String(dados[i][5]).toLowerCase().indexOf('sim') !== -1),
        data_atualizacao:  dataFmt,
        autor:             dados[i][7] || '',
        concluida:         !!(dados[i][8] && String(dados[i][8]).toLowerCase().indexOf('conclu') !== -1),
      });
    }
    // Ordena: concluídas no fim, urgentes primeiro
    resultado.sort((a, b) => {
      if (a.concluida !== b.concluida) return a.concluida ? 1 : -1;
      if (a.urgente !== b.urgente) return a.urgente ? -1 : 1;
      return 0;
    });
    return ContentService.createTextOutput(JSON.stringify(resultado)).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ erro: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

function retornarHistoricoCompra(idCompra) {
  return retornarHistoricoPendencia(idCompra);
}

// ═════════════════════════════════════════════════════════════════════════
// SERVIÇOS GERAIS — cria uma pendência para cada observação enviada
// ═════════════════════════════════════════════════════════════════════════
function registrarServicosGerais(ss, dados) {
  try {
    let aba = ss.getSheetByName(NOME_ABA_PENDENCIAS);
    if (!aba) {
      aba = ss.insertSheet(NOME_ABA_PENDENCIAS);
      const cabecalhos = [
        'ID', 'Apartamento', 'Andar', 'Seção', 'Descrição',
        'Data Abertura', 'Técnico Abertura',
        'Status', 'Data Resolução', 'Técnico Resolução',
        'ID Revisão Origem', 'Fotos Pendência', 'Fotos Resolução', 'Observação Resolução',
        'Destinação', 'Responsável', 'Urgente'
      ];
      aba.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]);
      aba.getRange(1, 1, 1, cabecalhos.length).setFontWeight('bold');
      aba.setFrozenRows(1);
    }

    const observacoes = dados.observacoes || [];
    const secaoUsar   = dados.secao || '📋 Serviços Gerais';
    let criadas = 0;

    observacoes.forEach(function(obs) {
      if (!obs.descricao || !obs.descricao.trim()) return;
      const linhaNum = aba.getLastRow() + 1;
      const idPendencia = 'PEN-' + String(linhaNum - 1).padStart(4, '0');

      let linksFotos = '—';
      if (obs.fotos && obs.fotos.length > 0) {
        try {
          linksFotos = uploadFotosBase64(obs.fotos, dados.apartamento || 'Serviços Gerais', 'pendencia');
        } catch(eF) { Logger.log('Erro upload fotos: ' + eF.message); }
      }

      aba.appendRow([
        idPendencia,
        dados.apartamento || 'Serviços Gerais',
        dados.andar || 'Serviços Gerais',
        secaoUsar,
        obs.descricao.trim(),
        dados.data_revisao || '—',
        dados.tecnico || '—',
        'Aberta',
        '—',
        '—',
        '',
        linksFotos,
        '—',
        '—',
        obs.destinacao || '',
        obs.responsavel || '',
        obs.urgente ? 'Sim' : '',
        obs.data_prevista || '',
      ]);

      try {
        registrarHistoricoPendencia(ss, idPendencia, 'abertura',
          'Pendência aberta — ' + (dados.apartamento || 'Serviços Gerais') + '.',
          dados.tecnico || '—');
      } catch(eH) { Logger.log('Erro hist: ' + eH.message); }

      criadas++;
    });

    // Email de notificação
    try {
      const assunto = '🧰 Serviços Gerais — ' + criadas + ' pendência(s) registrada(s)';
      const corpo = 'Olá!\n\n' +
        criadas + ' nova(s) observação(ões) de serviços gerais foram registradas.\n' +
        '📅 Data: ' + (dados.data_revisao || '—') + '\n' +
        '👷 Técnico: ' + (dados.tecnico || '—') + '\n\n' +
        observacoes.filter(o => o.descricao).map((o, i) =>
          (i+1) + '. ' + (o.urgente ? '🚨 ' : '') + o.descricao
        ).join('\n\n') +
        '\n\nAtenciosamente,\nSistema de Controle';
      GmailApp.sendEmail(EMAIL_DESTINO, assunto, corpo);
    } catch(eMail) { Logger.log('Erro email SG: ' + eMail.message); }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok', total: criadas }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'erro', msg: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ═════════════════════════════════════════════════════════════════════════
// DESSALINIZADOR — TROCAS DE CARTUCHOS
// ═════════════════════════════════════════════════════════════════════════
function obterAbaTrocas(ss) {
  let aba = ss.getSheetByName(NOME_ABA_TROCAS);
  if (!aba) {
    aba = ss.insertSheet(NOME_ABA_TROCAS);
    const cab = ['ID', 'Data/Hora', 'Técnico', 'Observação', 'Fotos'];
    aba.getRange(1, 1, 1, cab.length).setValues([cab]);
    aba.getRange(1, 1, 1, cab.length).setFontWeight('bold');
    aba.setFrozenRows(1);
  }
  return aba;
}

function registrarTrocaCartucho(ss, dados) {
  try {
    const aba = obterAbaTrocas(ss);
    const proxLinha = aba.getLastRow() + 1;
    const id = 'TC-' + String(proxLinha - 1).padStart(4, '0');
    const agora = formatarDataHora(new Date());

    let linksFotos = '';
    if (dados.fotos && Array.isArray(dados.fotos) && dados.fotos.length > 0) {
      try {
        linksFotos = uploadFotosBase64(dados.fotos, 'Dessalinizador', 'trocas');
        if (linksFotos === '—') linksFotos = '';
      } catch(eF) { Logger.log('Erro fotos troca: ' + eF.message); }
    }

    aba.appendRow([id, agora, dados.tecnico || '—', dados.observacao || '', linksFotos]);
    return ContentService.createTextOutput(JSON.stringify({ status: 'ok', id: id })).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'erro', msg: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

function retornarTrocasCartucho() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const aba = ss.getSheetByName(NOME_ABA_TROCAS);
    if (!aba) return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);
    const dados = aba.getDataRange().getValues();
    const resultado = [];
    for (let i = 1; i < dados.length; i++) {
      const dataVal = dados[i][1];
      let dataFmt = String(dataVal);
      if (dataVal instanceof Date) dataFmt = formatarDataHora(dataVal);
      resultado.push({
        id: dados[i][0] || '',
        data: dataFmt,
        tecnico: dados[i][2] || '',
        observacao: dados[i][3] || '',
        fotos: dados[i][4] || '',
      });
    }
    // Mais recentes primeiro
    resultado.sort((a, b) => String(b.id).localeCompare(String(a.id)));
    return ContentService.createTextOutput(JSON.stringify(resultado)).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ erro: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

// ═════════════════════════════════════════════════════════════════════════
// RENUMERAR PAINEL — garante que a coluna Nº fique sequencial (1, 2, 3, ...)
// ═════════════════════════════════════════════════════════════════════════
function renumerarPainel(aba) {
  const totalLinhas = aba.getLastRow() - 1; // exclui o cabeçalho
  if (totalLinhas <= 0) return;
  const nums = [];
  for (let i = 1; i <= totalLinhas; i++) nums.push([i]);
  aba.getRange(2, 1, totalLinhas, 1).setValues(nums);
}

// ─────────────────────────────────────────────────────────────────────────
// FUNÇÃO MANUAL: Corrige a numeração de toda a aba Painel
// Selecione esta função e clique em ▶ Executar no editor do Apps Script
// para resolver o problema de números duplicados ou fora de ordem.
// ─────────────────────────────────────────────────────────────────────────
function corrigirNumeracaoPainel() {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(NOME_ABA_PAINEL);
  if (!aba) { Logger.log('❌ Aba Painel não encontrada'); return; }
  renumerarPainel(aba);
  Logger.log('✅ Coluna Nº do Painel renumerada com sucesso');
}

// ── Formatar data ─────────────────────────────────────────────────────────
function formatarData(valor) {
  if (!valor || valor === '—') return '—';
  const d = (valor instanceof Date) ? valor : new Date(valor);
  if (isNaN(d.getTime())) return String(valor);
  const dia = String(d.getDate()).padStart(2, '0');
  const mes = String(d.getMonth() + 1).padStart(2, '0');
  const ano = d.getFullYear();
  return `${dia}/${mes}/${ano}`;
}


// ═══════════════════════════════════════════════════════════════════════
// OFURÔS — agendamentos guardados na aba "Ofurôs"
// Todas as células são texto puro (datas e horários não viram Date).
// ═══════════════════════════════════════════════════════════════════════
const OFURO_COLUNAS = ['id','ofuro','dc','dr','apto','hr','taxa','descricao','func','status','liga','desliga','created_at','obs'];
const OFURO_TITULOS = ['ID','Ofurô','Data cadastro','Data reserva','Apto','Horário','Taxa','Descrição','Funcionário','Status','Liga','Desliga','Criado em','Observações'];

function _ofuroJson(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function _abaOfuros() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let aba = ss.getSheetByName(NOME_ABA_OFUROS);
  if (!aba) {
    aba = ss.insertSheet(NOME_ABA_OFUROS);
    aba.getRange(1, 1, 1, OFURO_TITULOS.length).setValues([OFURO_TITULOS])
       .setFontWeight('bold').setBackground('#185FA5').setFontColor('#ffffff');
    aba.setFrozenRows(1);
    aba.getRange('A:N').setNumberFormat('@');
  }
  return aba;
}

function _ofuroLinha(r) {
  return OFURO_COLUNAS.map(function(c) { return (r && r[c] != null) ? String(r[c]) : ''; });
}

function _ofuroAcharLinha(aba, id) {
  const n = aba.getLastRow() - 1;
  if (n < 1) return -1;
  const ids = aba.getRange(2, 1, n, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) if (ids[i][0] === String(id)) return i + 2;
  return -1;
}

function ofuroListar() {
  try {
    const aba = _abaOfuros();
    const n = aba.getLastRow() - 1;
    const lista = [];
    if (n > 0) {
      aba.getRange(2, 1, n, OFURO_COLUNAS.length).getDisplayValues().forEach(function(l) {
        if (!l[0]) return;
        const r = {};
        OFURO_COLUNAS.forEach(function(c, i) { r[c] = l[i]; });
        lista.push(r);
      });
    }
    lista.sort(function(a, b) { return String(b.created_at).localeCompare(String(a.created_at)); });
    return _ofuroJson({ status: 'ok', registros: lista });
  } catch (e) {
    return _ofuroJson({ status: 'erro', msg: e.message });
  }
}

function ofuroCriar(r) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const aba = _abaOfuros();
    if (!r || !r.id) throw new Error('Registro sem ID');
    if (_ofuroAcharLinha(aba, r.id) !== -1) return _ofuroJson({ status: 'ok', msg: 'já existia' });
    if (!r.created_at) r.created_at = new Date().toISOString();
    const linha = aba.getLastRow() + 1;
    aba.getRange(linha, 1, 1, OFURO_COLUNAS.length).setNumberFormat('@').setValues([_ofuroLinha(r)]);
    return _ofuroJson({ status: 'ok' });
  } catch (e) {
    return _ofuroJson({ status: 'erro', msg: e.message });
  } finally { lock.releaseLock(); }
}

function ofuroAtualizar(id, campos) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const aba = _abaOfuros();
    const linha = _ofuroAcharLinha(aba, id);
    if (linha === -1) throw new Error('Agendamento não encontrado');
    Object.keys(campos || {}).forEach(function(c) {
      const col = OFURO_COLUNAS.indexOf(c);
      if (col > 0) aba.getRange(linha, col + 1).setNumberFormat('@').setValue(campos[c] == null ? '' : String(campos[c]));
    });
    return _ofuroJson({ status: 'ok' });
  } catch (e) {
    return _ofuroJson({ status: 'erro', msg: e.message });
  } finally { lock.releaseLock(); }
}

function ofuroExcluir(id) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const aba = _abaOfuros();
    const linha = _ofuroAcharLinha(aba, id);
    if (linha !== -1) aba.deleteRow(linha);
    return _ofuroJson({ status: 'ok' });
  } catch (e) {
    return _ofuroJson({ status: 'erro', msg: e.message });
  } finally { lock.releaseLock(); }
}

// Importação em lote (recuperação de histórico). Ignora IDs que já existem.
function ofuroImportar(lista) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const aba = _abaOfuros();
    const n = aba.getLastRow() - 1;
    const existentes = {};
    if (n > 0) aba.getRange(2, 1, n, 1).getDisplayValues().forEach(function(l) { existentes[l[0]] = true; });
    const novas = (lista || []).filter(function(r) { return r && r.id && !existentes[String(r.id)]; }).map(_ofuroLinha);
    if (novas.length) {
      aba.getRange(aba.getLastRow() + 1, 1, novas.length, OFURO_COLUNAS.length).setNumberFormat('@').setValues(novas);
    }
    return _ofuroJson({ status: 'ok', importados: novas.length, ignorados: (lista || []).length - novas.length });
  } catch (e) {
    return _ofuroJson({ status: 'erro', msg: e.message });
  } finally { lock.releaseLock(); }
}


// ═══════════════════════════════════════════════════════════════════════
// AGENDA DA GERÊNCIA — ações periódicas ou agendadas, com lembretes
// Aba "Agenda Gerência". Todas as células em texto puro.
// recorrencia: nenhuma | diaria | semanal | mensal | anual
// lembretes  : lista separada por vírgula de 1s (1 semana), 1d (1 dia), 1h (1 hora)
// concluidas : datas (AAAA-MM-DD) das ocorrências já concluídas, separadas por vírgula
// ═══════════════════════════════════════════════════════════════════════
const AGENDA_COLUNAS = ['id','titulo','descricao','data','hora','recorrencia','lembretes','responsavel','ativo','concluidas','criado_por','criado_em','atualizado_em'];
const AGENDA_TITULOS = ['ID','Título','Descrição','Data','Hora','Recorrência','Lembretes','Responsável','Ativo','Ocorrências concluídas','Criado por','Criado em','Atualizado em'];

function _abaAgenda() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let aba = ss.getSheetByName(NOME_ABA_AGENDA);
  if (!aba) {
    aba = ss.insertSheet(NOME_ABA_AGENDA);
    aba.getRange(1, 1, 1, AGENDA_TITULOS.length).setValues([AGENDA_TITULOS])
       .setFontWeight('bold').setBackground('#1F3864').setFontColor('#ffffff');
    aba.setFrozenRows(1);
    aba.getRange('A:M').setNumberFormat('@');
  }
  return aba;
}

function agendaListar() {
  try {
    const aba = _abaAgenda();
    const n = aba.getLastRow() - 1;
    const lista = [];
    if (n > 0) {
      aba.getRange(2, 1, n, AGENDA_COLUNAS.length).getDisplayValues().forEach(function(l) {
        if (!l[0]) return;
        const r = {};
        AGENDA_COLUNAS.forEach(function(c, i) { r[c] = l[i]; });
        lista.push(r);
      });
    }
    return _ofuroJson({ status: 'ok', registros: lista });
  } catch (e) {
    return _ofuroJson({ status: 'erro', msg: e.message });
  }
}

// Cria (se o ID não existir) ou atualiza os campos enviados
function agendaSalvar(r) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (!r || !r.id) throw new Error('Registro sem ID');
    const aba = _abaAgenda();
    const linha = _ofuroAcharLinha(aba, r.id);
    r.atualizado_em = new Date().toISOString();
    if (linha === -1) {
      if (!r.criado_em) r.criado_em = r.atualizado_em;
      if (!r.ativo) r.ativo = 'sim';
      const valores = AGENDA_COLUNAS.map(function(c) { return r[c] != null ? String(r[c]) : ''; });
      aba.getRange(aba.getLastRow() + 1, 1, 1, AGENDA_COLUNAS.length).setNumberFormat('@').setValues([valores]);
    } else {
      Object.keys(r).forEach(function(c) {
        const col = AGENDA_COLUNAS.indexOf(c);
        if (col > 0) aba.getRange(linha, col + 1).setNumberFormat('@').setValue(r[c] == null ? '' : String(r[c]));
      });
    }
    return _ofuroJson({ status: 'ok' });
  } catch (e) {
    return _ofuroJson({ status: 'erro', msg: e.message });
  } finally { lock.releaseLock(); }
}

function agendaExcluir(id) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const aba = _abaAgenda();
    const linha = _ofuroAcharLinha(aba, id);
    if (linha !== -1) aba.deleteRow(linha);
    return _ofuroJson({ status: 'ok' });
  } catch (e) {
    return _ofuroJson({ status: 'erro', msg: e.message });
  } finally { lock.releaseLock(); }
}


// Exportação: aba Pendências completa (abertas e resolvidas) + link da planilha
function retornarPlanilhaPendencias() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const aba = ss.getSheetByName(NOME_ABA_PENDENCIAS);
    const valores = aba ? aba.getDataRange().getDisplayValues() : [];
    return _ofuroJson({ status: 'ok', url: ss.getUrl() + '#gid=' + (aba ? aba.getSheetId() : 0), linhas: valores });
  } catch (e) {
    return _ofuroJson({ status: 'erro', msg: e.message });
  }
}

// Exportação somente leitura de todas as abas (menos Ofurôs) para a migração ao app de gestão.
function exportarParaMigracao() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const out = { status: 'ok', gerado_em: new Date().toISOString(), abas: {} };
  ss.getSheets().forEach(function (aba) {
    const nome = aba.getName();
    if (nome === NOME_ABA_OFUROS) return;
    out.abas[nome] = aba.getLastRow() ? aba.getDataRange().getDisplayValues() : [];
  });
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
