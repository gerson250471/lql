/**
 * Módulo de Gestão de Chave J Emprestada e Reatribuição de Contratos
 */
const ABA_CHAVE_J = 'ChaveJ_Emprestada';

const CONFIG_PRODUCAO = {
  nomeAba: 'bd_Producao',
  colContrato: 'CONTRATO',
  colChaveJ: 'CHAVE J',
  colPromotor: 'PROMOTOR',
  colPerfil: 'PERFIL'
};

function getAbaChaveJ_() {
  const ss = getDatabaseConnection();
  let sheet = ss.getSheetByName(ABA_CHAVE_J);
  if (!sheet) {
    sheet = ss.insertSheet(ABA_CHAVE_J);
    sheet.appendRow([
      'ID',
      'DATA_REGISTRO',
      'NUMERO_CONTRATO',
      'CHAVE_J_EMPRESTADA',
      'DONO_CHAVE_EMPRESTADA',
      'RESPONSAVEL_CONTRATO',
      'CHAVE_J_PROVISORIA',
      'PERFIL_COMISSAO',
      'STATUS',
      'USUARIO_LANCAMENTO',
      'OBSERVACAO'
    ]);
  }
  return sheet;
}

/**
 * Lista todos os registros para a tabela do Admin no Index.html
 */
function listarChavesJEmprestadas() {
  const sheet = getAbaChaveJ_();
  const dados = sheet.getDataRange().getValues();
  if (dados.length <= 1) return [];

  const cabecalho = dados[0];
  return dados.slice(1).map(linha => {
    const obj = {};
    cabecalho.forEach((col, i) => {
      obj[col] = linha[i] instanceof Date
        ? Utilities.formatDate(linha[i], Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm')
        : linha[i];
    });
    return obj;
  }).reverse();
}

/**
 * Salva um novo vínculo ou atualiza um existente (apenas se ainda estiver PENDENTE)
 */
function salvarChaveJEmprestada(payload) {
  const idEdicao = String(payload.id || '').trim();
  const contrato = String(payload.numeroContrato || '').trim();
  const chaveEmprestada = String(payload.chaveJEmprestada || '').trim().toUpperCase();
  const responsavel = String(payload.responsavelContrato || '').trim();
  const perfilComissao = String(payload.perfilComissao || '').trim().toUpperCase();

  if (!contrato || !chaveEmprestada || !responsavel || !perfilComissao) {
    throw new Error('Preencha Número do Contrato, Chave J Emprestada, Responsável e Perfil de Comissão.');
  }

  const sheet = getAbaChaveJ_();
  const dados = sheet.getDataRange().getValues();

  // Impede duplicidade de contrato (ignorando a própria linha em caso de edição)
  const jaExiste = dados.slice(1).some(linha => {
    const mesmoContrato = String(linha[2]).trim() === contrato;
    const mesmoId = idEdicao && String(linha[0]).trim() === idEdicao;
    return mesmoContrato && !mesmoId;
  });
  if (jaExiste) {
    throw new Error(`O contrato ${contrato} já possui uma reatribuição cadastrada.`);
  }

  // MODO EDIÇÃO
  if (idEdicao) {
    for (let i = 1; i < dados.length; i++) {
      if (String(dados[i][0]).trim() === idEdicao) {
        if (String(dados[i][8]).trim().toUpperCase() === 'APLICADO') {
          throw new Error('Este vínculo já foi aplicado na produção e não pode mais ser editado.');
        }
        const linhaPlanilha = i + 1;
        sheet.getRange(linhaPlanilha, 3, 1, 6).setValues([[
          contrato,
          chaveEmprestada,
          String(payload.donoChaveEmprestada || '').trim(),
          responsavel,
          String(payload.chaveJProvisoria || '').trim().toUpperCase(),
          perfilComissao
        ]]);
        sheet.getRange(linhaPlanilha, 11).setValue(String(payload.observacao || '').trim());
        return { sucesso: true, id: idEdicao, editado: true };
      }
    }
    throw new Error('Registro não encontrado para edição.');
  }

  // MODO NOVO REGISTRO
  const novoId = 'CHJ-' + Date.now();
  sheet.appendRow([
    novoId,
    new Date(),
    contrato,
    chaveEmprestada,
    String(payload.donoChaveEmprestada || '').trim(),
    responsavel,
    String(payload.chaveJProvisoria || '').trim().toUpperCase(),
    perfilComissao,
    'PENDENTE',
    String(payload.usuarioLancamento || 'ADMIN').trim(),
    String(payload.observacao || '').trim()
  ]);

  return { sucesso: true, id: novoId, editado: false };
}

/**
 * Exclui um vínculo (permitido apenas enquanto estiver PENDENTE)
 */
function excluirChaveJEmprestada(id) {
  const sheet = getAbaChaveJ_();
  const dados = sheet.getDataRange().getValues();

  for (let i = 1; i < dados.length; i++) {
    if (String(dados[i][0]).trim() === String(id).trim()) {
      if (String(dados[i][8]).trim().toUpperCase() === 'APLICADO') {
        throw new Error('Não é possível excluir um vínculo que já foi aplicado na produção.');
      }
      sheet.deleteRow(i + 1);
      return { sucesso: true };
    }
  }
  throw new Error('Registro não encontrado.');
}

/**
 * Helper opcional para consulta rápida de vínculos em memória
 */
function carregarMapaChaveJEmprestada_() {
  const sheet = getAbaChaveJ_();
  const dados = sheet.getDataRange().getValues();
  const mapa = {};

  for (let i = 1; i < dados.length; i++) {
    const contrato = String(dados[i][2]).trim();
    if (!contrato) continue;
    mapa[contrato] = {
      rowIndex: i + 1,
      chaveJEmprestada: String(dados[i][3]).trim().toUpperCase(),
      responsavelContrato: String(dados[i][5]).trim(),
      chaveJProvisoria: String(dados[i][6]).trim().toUpperCase(),
      perfilComissao: String(dados[i][7]).trim().toUpperCase(),
      status: String(dados[i][8]).trim()
    };
  }
  return mapa;
}

/**
 * Executada automaticamente via Gatilho diário (22h) configurado em Gatilhos.js.
 * Procura vínculos PENDENTES e atualiza os contratos correspondentes na aba bd_Producao.
 */
function processarGatilhoChaveJEmprestada() {
  const ss = getDatabaseConnection();
  const sheetChaveJ = getAbaChaveJ_();
  const dadosChaveJ = sheetChaveJ.getDataRange().getValues();

  if (dadosChaveJ.length <= 1) return { atualizados: 0, pendentes: 0 };

  // 1. Filtra apenas os registros que ainda estão PENDENTES
  const pendentes = {};
  let totalPendentes = 0;

  for (let i = 1; i < dadosChaveJ.length; i++) {
    const status = String(dadosChaveJ[i][8] || '').trim().toUpperCase();
    const contrato = String(dadosChaveJ[i][2] || '').trim();

    if (status === 'PENDENTE' && contrato) {
      pendentes[contrato] = {
        rowIndexChaveJ: i + 1,
        chaveJEmprestada: String(dadosChaveJ[i][3] || '').trim().toUpperCase(),
        responsavel: String(dadosChaveJ[i][5] || '').trim(),
        chaveJProvisoria: String(dadosChaveJ[i][6] || '').trim().toUpperCase(),
        perfilComissao: String(dadosChaveJ[i][7] || '').trim().toUpperCase()
      };
      totalPendentes++;
    }
  }

  // Se não há nada pendente, encerra imediatamente (economiza cota)
  if (totalPendentes === 0) return { atualizados: 0, pendentes: 0 };

  // 2. Localiza a aba bd_Producao e os índices das colunas pelo nome do cabeçalho
  const sheetProd = ss.getSheetByName(CONFIG_PRODUCAO.nomeAba);
  if (!sheetProd) {
    throw new Error(`Aba "${CONFIG_PRODUCAO.nomeAba}" não encontrada.`);
  }

  const dadosProd = sheetProd.getDataRange().getValues();
  if (dadosProd.length <= 1) return { atualizados: 0, pendentes: totalPendentes };

  const cabecalhoProd = dadosProd[0].map(c => String(c).trim().toUpperCase());
  const idxContrato = cabecalhoProd.indexOf(CONFIG_PRODUCAO.colContrato.toUpperCase());
  const idxChaveJ   = cabecalhoProd.indexOf(CONFIG_PRODUCAO.colChaveJ.toUpperCase());
  const idxPromotor = cabecalhoProd.indexOf(CONFIG_PRODUCAO.colPromotor.toUpperCase());
  const idxPerfil   = cabecalhoProd.indexOf(CONFIG_PRODUCAO.colPerfil.toUpperCase());

  if (idxContrato === -1 || idxChaveJ === -1 || idxPromotor === -1 || idxPerfil === -1) {
    throw new Error('Colunas obrigatórias (CONTRATO, CHAVE J, PROMOTOR ou PERFIL) não encontradas em bd_Producao.');
  }

  let atualizados = 0;
  const agoraFormatado = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');

  // 3. Cruza CONTRATO + CHAVE J e atualiza apenas as células correspondentes
  for (let j = 1; j < dadosProd.length; j++) {
    const contratoProd = String(dadosProd[j][idxContrato] || '').trim();
    const vinculo = pendentes[contratoProd];
    if (!vinculo) continue;

    const chaveJProd = String(dadosProd[j][idxChaveJ] || '').trim().toUpperCase();

    // Só aplica se a Chave J da produção bater com a Chave J Emprestada informada
    if (!chaveJProd || chaveJProd === vinculo.chaveJEmprestada) {
      const linhaPlanilha = j + 1;

      sheetProd.getRange(linhaPlanilha, idxPromotor + 1).setValue(vinculo.responsavel);
      sheetProd.getRange(linhaPlanilha, idxPerfil + 1).setValue(vinculo.perfilComissao);

      if (vinculo.chaveJProvisoria) {
        sheetProd.getRange(linhaPlanilha, idxChaveJ + 1).setValue(vinculo.chaveJProvisoria);
      }

      // Marca como APLICADO na aba ChaveJ_Emprestada (Coluna I = 9, Observação Coluna K = 11)
      sheetChaveJ.getRange(vinculo.rowIndexChaveJ, 9).setValue('APLICADO');
      const obsAtual = sheetChaveJ.getRange(vinculo.rowIndexChaveJ, 11).getValue();
      sheetChaveJ.getRange(vinculo.rowIndexChaveJ, 11).setValue(
        `${obsAtual ? obsAtual + ' | ' : ''}Aplicado automaticamente em ${agoraFormatado}`
      );

      delete pendentes[contratoProd];
      atualizados++;
    }
  }

  return {
    atualizados: atualizados,
    pendentes: totalPendentes - atualizados
  };
}
// 261207 1113 Correção acesso ao Banco de Dados