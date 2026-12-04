// ==UserScript==
// @name         eSIAPE - Lancador de rubricas (FPATMOVFIN)
// @namespace    rh.orgao.fpatmovfin
// @version      0.1.78
// @description  Lancamento automatizado de movimentacao financeira no eSIAPE a partir de planilha, com simulacao, acompanhamento e relatorio das rubricas nao lancadas
// @author       Vinicius Leal
// @match        https://esiape.sigepe.gov.br/modsiape/servlet/StartCISPage*
// @match        https://siape.sigepe.gov.br/modsiape/servlet/StartCISPage*
// @match        https://homsiape.sigepe.gov.br/modsiape/servlet/StartCISPage*
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_deleteValue
// @run-at       document-idle
// @noframes
// @updateURL    https://raw.githubusercontent.com/LealVinic/SIPEC_auto_js/main/fpatmovfin/esiape-fpatmovfin.meta.js
// @downloadURL  https://raw.githubusercontent.com/LealVinic/SIPEC_auto_js/main/fpatmovfin/esiape-fpatmovfin.user.js
// ==/UserScript==

/* Versao publicada. Gerado por build.js/publicar.js - nao edite este arquivo.
   Montado em 2026-12-04T18:50:59.778Z a partir de:
     contrato-telas.js
     planilha.js
     xlsx.js
     cis.js
     motor.js
     painel.js
     main.js */

/* A versao fica visivel para o painel (canto do titulo) e para o
   motor, que a grava em cada lote. */
(typeof globalThis !== 'undefined' ? globalThis : this).FPATMOVFIN_VERSAO = '0.1.78';

/* ====== src/contrato-telas.js ====== */
/* =====================================================================
 * CONTRATO DAS TELAS DO FPATMOVFIN
 * ---------------------------------------------------------------------
 * Extraido dos HAR de referencia em DOC_REFERENCIA/ (sessao real de
 * 30/11/2026). Todo nome aqui e uma PROPRIEDADE DO MODELO NATURAL, lida
 * do atributo data-testtoolid de cada controle - nao e seletor CSS.
 *
 * Os ids do DOM (F_131, B_169, CF_130) sao gerados por ordem de
 * renderizacao e mudam a cada alteracao de layout. Nunca usar.
 *
 * Este arquivo e a UNICA fonte de verdade sobre o eSIAPE. O motor nao
 * conhece nenhum nome de campo: so pergunta ao contrato.
 * ===================================================================== */

(function (raiz) {
  'use strict';

  var CONTRATO = {

    /* Transacao, como aparece em C.getPropertyValue('w_menu_transacao') */
    transacao: 'FPATMOVFIN',
    rotuloTransacao: 'MOVIMENTACAO FINANCEIRA - FPATMOVFIN',

    /* Campo de navegacao rapida presente no topo de toda tela. E como o
       motor volta a um estado conhecido entre um lancamento e outro. */
    navegacao: {
      campoTransacao: 'w_transacao',
      eventoIr: 'onMenuClickBtnIr',
      rotuloTransacaoAtual: 'w_menu_transacao',
    },

    /* -------------------------------------------------------------
     * TELA 1 - Pesquisa do servidor
     * ------------------------------------------------------------- */
    X54100FP: {
      nome: 'Pesquisa de servidor',
      campos: {
        orgao: 'w_orgao_infor',
        matriculaSiape: 'w_matr_infor_alfa',
        matriculaSiapecad: 'w_matr_siapecad',
        nome: 'w_nome_inform',
        cpf: 'w_cpf_inform_alfa',
        identUnica: 'w_nu_ident_unica_alfa',
      },
      eventos: {
        pesquisar: 'onClickbtnPesquisar',
        retornar: 'onClickbtnRetorno',
        sair: 'onClickbtnSair',
      },
    },

    /* -------------------------------------------------------------
     * TELA 1b - Relacao de servidores encontrados
     * Aparece quando a pesquisa devolve lista (ex.: busca por nome).
     * Pode ser pulada quando a matricula identifica um unico servidor.
     *
     * Selecionar a linha N exige escrever QUATRO propriedades antes do
     * evento - foi exatamente isso que o clique humano enviou no HAR.
     * ------------------------------------------------------------- */
    X54110NX: {
      nome: 'Relacao de servidores',
      grid: {
        prefixo: 'w_grid_dados',
        contagem: 'w_grid_dados.rowCount',
        propsSelecao: function (n) {
          var p = {};
          p['w_grid_dados.dspIts[' + n + '].selected'] = 'true';
          p['w_grid_dados.items[' + n + '].selected'] = 'true';
          p['w_grid_dados.lastSelectedIndex'] = String(n);
          p['w_grid_dados.selectIndex'] = '-1';
          return p;
        },
      },
      eventos: {
        selecionarLinha: 'onClickDRID',
        recuar: 'onClickbtnrRecua',
        retornar: 'onClickbtnRetornar',
        avancar: 'onClickbtnAvancar',
        sair: 'onClickbtnSair',
      },
    },

    /* -------------------------------------------------------------
     * TELA 2 - Dados da rubrica
     *
     * ATENCAO: os dois combos e o checkbox disparam round-trip proprio
     * (onChangeRD, onChangeOper, onCheckOpcao1). O servidor Natural usa
     * esses eventos para carregar dominio e validar. Nao da para apenas
     * escrever as propriedades e clicar em Avancar.
     * ------------------------------------------------------------- */
    X54120KW: {
      nome: 'Dados da rubrica',
      leitura: {
        matricula: 'w_ax_matricula',
        nome: 'w_no_serv',
        regimeJuridico: 'w_no_reg_jurid',
        identUnica: 'w_iden_unica',
        situacao: 'w_it_no_situacao_servidor',
      },
      campos: {
        rendimentoDesconto: 'w_rend_desc',   // combo: R | D
        operacao: 'w_in_operacao',           // combo: I | A | E
        codigoRubrica: 'w_it_co_rubrica',    // 5 posicoes, zeros a esquerda
        sequencia: 'w_nu_seq_rub',           // 1 digito, 1 a 9
        valorInformado: 'w_opcao1',          // checkbox
        parametrizada: 'w_opcao2',           // checkbox
      },
      eventos: {
        aoMudarRD: 'onChangeRD',
        aoMudarOperacao: 'onChangeOper',
        aoMarcarValorInformado: 'onCheckOpcao1',
        aoMarcarParametrizada: 'onCheckOpcao2',
        avancar: 'onClickBtnAvanca',
        retornar: 'onClickBtnRetorna',
        sair: 'onClickBtnSair',
      },
    },

    /* -------------------------------------------------------------
     * TELA 3 - Valores informados (grid de periodos)
     *
     * O grid tem 12 linhas. Confirmado em uso: a coluna Rubrica NAO
     * aceita rubrica diferente da informada na tela 2 - o sistema
     * critica "atencao rubrica informada deve ser ...". O grid serve
     * para varios PERIODOS da mesma rubrica, cada um com seu valor.
     *
     * O evento e ENTR (tecla Enter).
     *
     * O VALOR EXIGE CENTAVOS: "100" e recusado, "100,00" passa. No HAR
     * de referencia aparecem dois ENTR seguidos (100, depois 100,00) -
     * nao era o servidor formatando sozinho, era a critica e a
     * redigitacao. Por isso planilha.js sempre emite 2 casas.
     * ------------------------------------------------------------- */
    D54120ZN: {
      nome: 'Valores informados',
      leitura: {
        nome: 'w_nome',
        regimeJuridico: 'w_no_reg_jurid',
        identUnica: 'w_iden_unica',
      },
      grid: {
        linhas: 12,
        item: function (i) {
          return {
            rubrica: 'lines.items[' + i + '].w_rub_inf',
            diaInicio: 'lines.items[' + i + '].w_ini_dd',
            mesInicio: 'lines.items[' + i + '].w_ini_mm',
            anoInicio: 'lines.items[' + i + '].w_ini_aa',
            diaFim: 'lines.items[' + i + '].w_fim_dd',
            mesFim: 'lines.items[' + i + '].w_fim_mm',
            anoFim: 'lines.items[' + i + '].w_fim_aa',
            valor: 'lines.items[' + i + '].w_val_dev_aa',
          };
        },
      },
      campos: {
        docLegal: 'w_doc_legal',
      },
      justificativa: {
        linhas: 6,
        item: function (i) { return 'lines2.items[' + i + '].w_just_info'; },
      },
      eventos: {
        confirmar: 'ENTR',
        avancar: 'onClickBtnAvanca',
        retornar: 'onClickBtnRetorna',
        sair: 'onClickBtnSair',
      },
    },

    /* -------------------------------------------------------------
     * TELA 4 - Resumo antes da confirmacao
     *
     * E aqui que o eSIAPE pergunta a que MES o lancamento se refere,
     * mesmo quando ha varios periodos. O campo e obrigatorio e quem
     * responde e o operador: a regra combinada com o RH e usar o mes
     * MAIS ANTIGO entre os periodos (jan e fev -> janeiro).
     *
     * Prazo e valor vem calculados pelo servidor; o motor so os le, e
     * sao a evidencia de que ele entendeu o que foi informado.
     * ------------------------------------------------------------- */
    X54120UR: {
      nome: 'Resumo do lancamento',
      leitura: {
        matricula: 'w_ax_matricula',
        nome: 'w_no_serv',
        rendimentoDesconto: 'w_rend_desc',
        descricaoRD: 'w_it_no_rd',
        operacao: 'w_it_in_oper',
        descricaoOperacao: 'w_it_no_operacao',
        codigoRubrica: 'w_it_co_rubrica',
        descricaoRubrica: 'w_it_no_rubrica',
        sequencia: 'w_nu_seq_rub',
        sequenciasUtilizadas: 'w_ax_tx_rubrica',
      },
      campos: {
        prazo: 'w_it_pz_rub',
        mesAnoReferencia: 'w_ax_a_m_rub',
        valor: 'w_ax_va_rub',
      },
      eventos: {
        avancar: 'onClickBtnAvanca',
        retornar: 'onClickBtnRetorna',
        sair: 'onClickBtnSair',
      },
    },

    /* =============================================================
     * RAMO PARAMETRIZADO
     * O fluxo se separa na tela 2: marcar "Parametrizada" (onCheckOpcao2)
     * leva para X54120K4 em vez de D54120ZN, e dali para telas proprias
     * ate a confirmacao - que NAO e popup, fica na propria tela.
     *
     *   X54120KW -> X54120K4 -> X54120Q2 -> X54120Q4
     *
     * Nao ha grid de periodos: o parametrizado tem um lancamento so,
     * com prazo e mes/ano de referencia informados diretamente.
     * Fonte: DOC_REFERENCIA/esiape.sigepe.gov.br_param_3.har
     * ============================================================= */

    /* -------------------------------------------------------------
     * TELA 3P - Parametrizacao de rubrica
     *
     * No HAR de referencia so foram enviados mes/ano, valor e assunto
     * de calculo: o prazo ja vinha preenchido e foi aceito como estava.
     * O motor faz o mesmo - so mexe no prazo se a planilha mandar.
     *
     * Os campos de parametrizacao variam conforme o assunto de calculo.
     * O rotulo de "pontoMinimo" e DINAMICO: vem do proprio modelo em
     * w_cab_pon_muin (com assunto 44 ele le "TABELA VALE TRANSP.").
     * ------------------------------------------------------------- */
    X54120K4: {
      nome: 'Parametrizacao de rubrica',
      leitura: {
        matricula: 'w_ax_matricula',
        nome: 'w_no_serv',
        regimeJuridico: 'w_no_reg_jurid',
        identUnica: 'w_iden_unica',
        situacao: 'w_it_no_situacao_servidor',
        rendimentoDesconto: 'w_rend_desc',
        descricaoRD: 'w_it_no_rd',
        operacao: 'w_it_in_oper',
        descricaoOperacao: 'w_it_no_operacao',
        codigoRubrica: 'w_it_co_rubrica',
        descricaoRubrica: 'w_it_no_rubrica',
        sequencia: 'w_nu_seq_rub',
        sequenciasUtilizadas: 'w_ax_tx_rubrica',
        rotuloPontoMinimo: 'w_cab_pon_muin',   // legenda dinamica
      },
      campos: {
        prazo: 'w_it_pz_rub',
        mesAnoReferencia: 'w_ax_a_m_rub',
        valor: 'w_ax_va_rub',
        assuntoCalculo: 'w_assu_calc',
        simboloCalcPensao: 'w_it_sim_calc',
        montanteDivida: 'w_va_mont',
        fracaoNumerador: 'w_nu_num',
        fracaoDenominador: 'w_nu_den',
        pontoMinimo: 'w_tl_pont_min',          // ver rotuloPontoMinimo
        percentual: 'w_pe_rub',
        sistemaSalarial: 'w_co_sit',
        nivelSalarial: 'w_co_iden',
      },
      rubricasParaCalculo: ['w_it_rub_calc', 'w_it_rub_calc_1', 'w_it_rub_calc_2',
                            'w_it_rub_calc_3', 'w_it_rub_calc_4', 'w_it_rub_calc_5'],
      eventos: {
        confirmar: 'ENTR',
        avancar: 'onClickBtnAvanca',
        retornar: 'onClickBtnRetorna',
        sair: 'onClickBtnSair',
      },
    },

    /* -------------------------------------------------------------
     * TELA 4P - Documento legal e justificativa
     * Mesmas propriedades do ramo informativo, em tela separada.
     * ------------------------------------------------------------- */
    X54120Q2: {
      nome: 'Documento legal e justificativa',
      leitura: {
        matricula: 'w_ax_matricula',
        nome: 'w_no_serv',
        regimeJuridico: 'w_no_reg_jurid',
        identUnica: 'w_iden_unica',
        situacao: 'w_it_no_situacao_servidor',
      },
      campos: {
        docLegal: 'w_doc_legal',
      },
      justificativa: {
        linhas: 6,
        item: function (i) { return 'lines2.items[' + i + '].w_just_info'; },
      },
      eventos: {
        confirmar: 'ENTR',
        avancar: 'onClickBtnAvanca',
        retornar: 'onClickBtnRetorna',
        sair: 'onClickBtnSair',
      },
    },

    /* -------------------------------------------------------------
     * TELA 5P - Confirmacao
     * Diferente do ramo informativo: aqui NAO ha popup. Os botoes
     * Confirma / Nao confirma / Altera ficam na propria tela, e tem
     * nomes de evento proprios.
     * ------------------------------------------------------------- */
    X54120Q4: {
      nome: 'Confirmacao (parametrizado)',
      leitura: {
        matricula: 'w_ax_matricula',
        nome: 'w_no_serv',
        docLegal: 'w_doc_legal',
        transacao: 'w_tl_transacao',
      },
      eventos: {
        confirma: 'onClickBtnConfirma',
        naoConfirma: 'onClickBtnNaoConfirma',
        altera: 'onClickBtnAltera',
      },
    },

    /* -------------------------------------------------------------
     * TELA 5 - Popup "Confirma INCLUSAO?"
     * Renderizado em frame proprio (StartCISPage com blankpage).
     *
     * E aqui que a simulacao para: em modo simulacao o motor clica em
     * "Nao confirma", exercitando o fluxo inteiro sem gravar nada.
     * ------------------------------------------------------------- */
    X54100BZ: {
      nome: 'Confirmacao',
      leitura: {
        mensagem: 'w_tl_mensagem2',
        transacao: 'w_tl_transacao',
      },
      eventos: {
        confirma: 'onClickBtnSim',
        naoConfirma: 'onClickBtnNao',
        altera: 'onClickBtnAlter',
      },
    },
  };

  /* Telas que podem aparecer e nao fazem parte do fluxo de lancamento.
     O motor as reconhece para dar mensagem util em vez de "tela
     inesperada, nao sei o que fazer". */
  /* AVISOS QUE O MOTOR PASSA SOZINHO
   * -------------------------------------------------------------
   * Telas que o eSIAPE poe na frente ANTES do Confirma e que nao
   * decidem nada: repetem de volta um dado que o operador ja informou
   * e pedem ENTER. Nao ha escolha a fazer nelas - o unico caminho e
   * seguir ou abandonar o lancamento inteiro.
   *
   * A regra geral do projeto continua valendo: o motor NUNCA aperta
   * ENTER numa tela DESCONHECIDA antes de confirmar. Estas nao sao
   * desconhecidas. Cada uma esta aqui porque foi vista em producao e
   * conferida no HAR da sessao - o que ela e, o que ela mostra e qual
   * evento a dispensa, disparado NELA MESMA.
   *
   * Nada aqui grava. O Confirma e a tela SEGUINTE, e continua sendo
   * do motor (modo real) ou respondido com "Nao confirma" (simulacao).
   *
   * 'mensagem' e obrigatoria: se a tela aparecer dizendo outra coisa,
   * nao e este aviso, e o motor volta a parar e perguntar.
   * ------------------------------------------------------------- */
  var AVISOS_AUTOMATICOS = {
    /* Visto em producao em 02/12/2026. A pagina inteira e UM campo
       (w_tl_mensagem4), sem botao nenhum:
       "Valor excedeu ao limite de R$ 943,74 >>>>>>>>>> CONFIRME".

       CORRIGIDO em 02/12/2026, terceira tentativa. Antes estava escrito
       aqui que quem dispensava era o evento do resumo (X54120UR) atras
       dela. Estava errado, e errou tres lotes em producao: no HAR, o
       onClickBtnAvanca da X54120UR e o que ABRE este aviso - a resposta
       dele traz popupOpening=true e a pagina X54100AA. Repetir o mesmo
       evento nao fecha nada.

       Quem fecha esta na PROPRIA pagina. A X54100AA.html capturada no
       HAR declara os atalhos dela:

         HOTKEY(C.m_hotKeysPAGE, "13;ENTR;112;PF1;113;PF2;...")

       ENTER (13) chama o metodo ENTR no modelo DELA, e o CIS faz isso
       com invokeMethodInModel (visto em reactOnKeyDownHOTKEY, no
       cisbasic da propria aplicacao). E a mesma API que o motor usa.

       O atalho nao esta no DOM - nao e botao - e por isso varrer a tela
       nao achava acao nenhuma. O contrato e que carrega esse saber.

       O limite e baixo, entao num lote comum o aviso aparece em varias
       rubricas: perguntar em cada uma so treinava o operador a clicar
       em "continuar" sem ler. */
    X54100AA: {
      nome: 'Aviso de valor acima do limite',
      mensagem: /VALOR\s+EXCEDEU\s+AO\s+LIMITE/,
      /* Na PROPRIA tela do aviso, nao na de tras. */
      evento: 'ENTR',
    },
  };

  var FORA_DO_FLUXO = {
    D5411099: 'Menu principal do SIAPE',
    X57100AB: 'Avisos e mensagens do sistema',
    X54100B2: 'Tela de logon',
  };

  /* Ordem esperada de cada ramo, do inicio a confirmacao. */
  var ORDEM_FLUXO = {
    INFORMATIVA: ['X54100FP', 'X54110NX', 'X54120KW', 'D54120ZN', 'X54120UR', 'X54100BZ'],
    PARAMETRIZADA: ['X54100FP', 'X54110NX', 'X54120KW', 'X54120K4', 'X54120Q2', 'X54120Q4'],
  };

  raiz.FPATMOVFIN_CONTRATO = { CONTRATO: CONTRATO, FORA_DO_FLUXO: FORA_DO_FLUXO,
                               ORDEM_FLUXO: ORDEM_FLUXO, AVISOS_AUTOMATICOS: AVISOS_AUTOMATICOS };
  if (typeof module !== 'undefined' && module.exports) module.exports = raiz.FPATMOVFIN_CONTRATO;

})(typeof globalThis !== 'undefined' ? globalThis : this);


/* ====== src/planilha.js ====== */
/* =====================================================================
 * PLANILHA - leitura, validacao e normalizacao
 * ---------------------------------------------------------------------
 * Entrada aceita: colagem direta do Excel (TSV), CSV com ; ou , e
 * arquivo .csv. Nada sai da maquina: tudo e processado no navegador.
 *
 * Colunas do MODELO_PLANILHA.xlsx:
 *   NOME | MATRICULA | R/D | OPERACAO | COD RUBRICA | SEQ. |
 *   INFO/PARAMETRIZADO | ASSUNT. CALC | DATA INICIO | DATA FIM |
 *   VALOR | DOC. LEGAL | JUSTIFICATIVA
 *
 * Uma linha invalida nunca entra na fila: ela ja nasce no relatorio de
 * rejeitadas, com o motivo. Melhor barrar aqui do que descobrir no meio
 * de um lote de 300 lancamentos.
 * ===================================================================== */

(function (raiz) {
  'use strict';

  /* ----------------------------------------------------------------
   * Mapa de cabecalhos. A chave e o nome normalizado (sem acento,
   * maiusculo, sem pontuacao); o valor e o campo interno.
   * Varios sinonimos por campo para a planilha poder evoluir sem
   * quebrar o script.
   * ---------------------------------------------------------------- */
  var CABECALHOS = {
    NOME: 'nome',
    MATRICULA: 'matricula',
    'MATRICULA SIAPE': 'matricula',
    'RD': 'rendimentoDesconto',
    'R D': 'rendimentoDesconto',
    'RENDIMENTO DESCONTO': 'rendimentoDesconto',
    OPERACAO: 'operacao',
    'COD RUBRICA': 'codigoRubrica',
    'CODIGO RUBRICA': 'codigoRubrica',
    RUBRICA: 'codigoRubrica',
    'SEQ': 'sequencia',
    'SEQUENCIA': 'sequencia',
    'INFO PARAMETRIZADO': 'tipoLancamento',
    'TIPO': 'tipoLancamento',
    'ASSUNT CALC': 'assuntoCalculo',
    'ASSUNTO CALCULO': 'assuntoCalculo',

    /* Opcionais, so usadas no lancamento PARAMETRIZADO. Acrescente a
       coluna na planilha quando a rubrica exigir o campo; o que nao
       vier preenchido o motor nao toca. */
    PRAZO: 'prazo',
    PERCENTUAL: 'percentual',
    'FRACAO NUMERADOR': 'fracaoNumerador',
    'FRACAO NUM': 'fracaoNumerador',
    'FRACAO DENOMINADOR': 'fracaoDenominador',
    'FRACAO DEN': 'fracaoDenominador',
    'SIMBOLO CALC PENSAO': 'simboloCalcPensao',
    'SIMBOLO PENSAO': 'simboloCalcPensao',
    'MONTANTE DA DIVIDA': 'montanteDivida',
    'MONTANTE DIVIDA': 'montanteDivida',
    'RUBRICAS P CALCULO': 'rubricasParaCalculo',
    'RUBRICAS CALCULO': 'rubricasParaCalculo',
    'SISTEMA SALARIAL': 'sistemaSalarial',
    'NIVEL SALARIAL': 'nivelSalarial',
    'TABELA': 'pontoMinimo',
    'PONTO MINIMO': 'pontoMinimo',
    'DATA INICIO': 'dataInicio',
    'DATA FIM': 'dataFim',
    VALOR: 'valor',
    'DOC LEGAL': 'docLegal',
    'DOCUMENTO LEGAL': 'docLegal',
    JUSTIFICATIVA: 'justificativa',
  };

  var OBRIGATORIAS = ['matricula', 'rendimentoDesconto', 'operacao', 'codigoRubrica',
                      'sequencia', 'tipoLancamento', 'dataInicio', 'dataFim', 'valor'];

  function semAcento(s) {
    return String(s == null ? '' : s)
      .normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  }

  function chaveCabecalho(s) {
    return semAcento(s).toUpperCase().replace(/[^A-Z0-9 ]+/g, ' ').replace(/\s+/g, ' ').trim();
  }

  /* ----------------------------------------------------------------
   * Separacao em linhas e colunas
   * ---------------------------------------------------------------- */

  function detectarSeparador(texto) {
    var primeira = texto.split(/\r?\n/)[0] || '';
    var tab = (primeira.match(/\t/g) || []).length;
    var pv = (primeira.match(/;/g) || []).length;
    var vg = (primeira.match(/,/g) || []).length;
    if (tab >= pv && tab >= vg && tab > 0) return '\t';
    if (pv >= vg && pv > 0) return ';';
    if (vg > 0) return ',';
    return '\t';
  }

  /* Parser que respeita aspas duplas (campo com separador dentro). */
  function partirLinhas(texto, sep) {
    var linhas = [], campo = '', linha = [], dentroAspas = false;
    for (var i = 0; i < texto.length; i++) {
      var c = texto[i];
      if (dentroAspas) {
        if (c === '"') {
          if (texto[i + 1] === '"') { campo += '"'; i++; }
          else dentroAspas = false;
        } else campo += c;
        continue;
      }
      /* Aspa so abre citacao no INICIO do campo, que e a regra do CSV.
         Tratando qualquer aspa como abertura, um 15" no meio de uma
         justificativa fundia todas as linhas seguintes numa so e os
         servidores de baixo sumiam sem nenhum aviso. */
      if (c === '"' && campo === '') { dentroAspas = true; continue; }
      if (c === sep) { linha.push(campo); campo = ''; continue; }
      if (c === '\n') { linha.push(campo); linhas.push(linha); linha = []; campo = ''; continue; }
      if (c === '\r') continue;
      campo += c;
    }
    if (campo.length || linha.length) { linha.push(campo); linhas.push(linha); }
    return linhas.filter(function (l) { return l.some(function (c) { return String(c).trim() !== ''; }); });
  }

  /* ----------------------------------------------------------------
   * Normalizadores por campo. Cada um devolve {ok, valor} ou {erro}.
   * ---------------------------------------------------------------- */

  function soDigitos(s) { return String(s == null ? '' : s).replace(/\D+/g, ''); }

  function normMatricula(v) {
    var d = soDigitos(v);
    if (!d) return { erro: 'matricula vazia' };
    if (d.length > 7) return { erro: 'matricula com ' + d.length + ' digitos (maximo 7)' };
    return { valor: d.padStart(7, '0') };
  }

  function normRD(v) {
    var s = semAcento(v).toUpperCase().trim();
    if (s.startsWith('R')) return { valor: 'R' };
    if (s.startsWith('D')) return { valor: 'D' };
    return { erro: 'R/D invalido: "' + v + '" (esperado R ou D)' };
  }

  function normOperacao(v) {
    var s = semAcento(v).toUpperCase().trim();
    if (s.startsWith('I')) return { valor: 'I' };
    if (s.startsWith('A')) return { valor: 'A' };
    if (s.startsWith('E')) return { valor: 'E' };
    return { erro: 'operacao invalida: "' + v + '" (esperado I, A ou E)' };
  }

  function normRubrica(v) {
    /* "951,00" (coluna formatada como numero com 2 casas) virava 95100,
       que e uma rubrica existente e errada. Melhor recusar. */
    var bruto = String(v == null ? '' : v).trim();
    if (/[.,]/.test(bruto)) {
      return { erro: 'codigo de rubrica com decimais: "' + bruto + '". Formate a coluna como texto.' };
    }
    var d = soDigitos(v);
    if (!d) return { erro: 'codigo de rubrica vazio' };
    if (d.length > 5) return { erro: 'rubrica com ' + d.length + ' digitos (maximo 5)' };
    return { valor: d.padStart(5, '0') };
  }

  function normSequencia(v) {
    var d = soDigitos(v);
    if (!d) return { erro: 'sequencia vazia' };
    var n = parseInt(d, 10);
    if (!(n >= 1 && n <= 9)) return { erro: 'sequencia fora da faixa: ' + v + ' (permitido 1 a 9)' };
    return { valor: String(n) };
  }

  function normTipo(v) {
    var s = semAcento(v).toUpperCase().replace(/[^A-Z]/g, '');
    if (s.startsWith('INFO')) return { valor: 'INFORMATIVA' };
    if (s.startsWith('PARAM')) return { valor: 'PARAMETRIZADA' };
    return { erro: 'tipo invalido: "' + v + '" (esperado INFORMATIVA ou PARAMETRIZADA)' };
  }

  /* Datas: aceita serial do Excel, dd/mm/aaaa, aaaa-mm-dd e ddmmaaaa. */
  function normData(v, rotulo) {
    var bruto = String(v == null ? '' : v).trim();
    if (!bruto) return { erro: rotulo + ' vazia' };

    // Serial do Excel (dias desde 1899-12-30)
    /* Faixa fechada: 20000 e 1954, 60000 e 2064. Sem o teto, "112026"
       (alguem digitando 11/2026 sem as barras) virava 18/09/2206. */
    if (/^\d{1,6}([.,]\d+)?$/.test(bruto) &&
        parseFloat(bruto.replace(',', '.')) > 20000 && parseFloat(bruto.replace(',', '.')) < 60000) {
      var serial = Math.floor(parseFloat(bruto.replace(',', '.')));
      var ms = Date.UTC(1899, 11, 30) + serial * 86400000;
      var d = new Date(ms);
      return { valor: { dd: pad2(d.getUTCDate()), mm: pad2(d.getUTCMonth() + 1), aaaa: String(d.getUTCFullYear()) } };
    }

    var m = bruto.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/);
    if (m) return montarData(m[1], m[2], m[3], rotulo);

    m = bruto.match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})$/);
    if (m) return montarData(m[3], m[2], m[1], rotulo);

    m = bruto.match(/^(\d{2})(\d{2})(\d{4})$/);
    if (m) return montarData(m[1], m[2], m[3], rotulo);

    return { erro: rotulo + ' nao reconhecida: "' + bruto + '"' };
  }

  function pad2(n) { return String(n).padStart(2, '0'); }

  var MESES_ABREV = ['JAN', 'FEV', 'MAR', 'ABR', 'MAI', 'JUN', 'JUL', 'AGO', 'SET', 'OUT', 'NOV', 'DEZ'];

  function montarData(dd, mm, aaaa, rotulo) {
    var D = parseInt(dd, 10), M = parseInt(mm, 10), A = parseInt(aaaa, 10);
    if (A < 100) A += 2000;
    /* "01/11/206" (um digito faltando) era aceito com ano 206. Uma faixa
       plausivel barra erro de digitacao sem atrapalhar ninguem. */
    var ANO_MAX = new Date().getFullYear() + 10;
    if (!(A >= 1990 && A <= ANO_MAX)) {
      return { erro: rotulo + ': ano fora da faixa (' + aaaa + '); use entre 1990 e ' + ANO_MAX };
    }
    if (!(M >= 1 && M <= 12)) return { erro: rotulo + ': mes invalido (' + mm + ')' };
    var ultimo = new Date(Date.UTC(A, M, 0)).getUTCDate();
    if (!(D >= 1 && D <= ultimo)) return { erro: rotulo + ': dia invalido (' + dd + '/' + pad2(M) + ')' };
    return { valor: { dd: pad2(D), mm: pad2(M), aaaa: String(A) } };
  }

  /* Valor: aceita 1234.56, 1.234,56, 1234,56, R$ 1.234,56 -> "1234,56" */
  function normValor(v) {
    /* So o prefixo R$ sai. Removendo R e r de qualquer posicao, "1R2"
       virava 12,00. */
    var s = String(v == null ? '' : v).replace(/\s+/g, '').replace(/^R\$?/i, '').trim();
    if (!s) return { erro: 'valor vazio' };

    /* O sinal, em SIAPE, e a coluna R/D - nao o valor. Mas as planilhas
       de calculo de onde esses numeros vem escrevem desconto como
       negativo, e o Excel carrega o sinal ao copiar. Entao aqui so
       REGISTRAMOS que veio negativo; quem decide e ler(), cruzando com
       a coluna R/D: se as duas dizem desconto, concordam e passa; se
       discordam, a linha e recusada em vez de alguem escolher calado. */
    var negativo = /^-/.test(s);
    if (negativo) s = s.replace(/^-\s*/, '');

    var temVirgula = s.indexOf(',') >= 0, temPonto = s.indexOf('.') >= 0;
    if (temVirgula && temPonto) {
      // o ultimo separador manda
      s = s.lastIndexOf(',') > s.lastIndexOf('.')
        ? s.replace(/\./g, '').replace(',', '.')
        : s.replace(/,/g, '');
    } else if (temVirgula) {
      s = s.replace(',', '.');
    } else if (temPonto) {
      /* "1.234" e mil duzentos e trinta e quatro; "1.23" e um e vinte e
         tres centavos. Ja "1234.567" e ambiguo, e adivinhar multiplicava
         o valor por mil na folha de alguem: recusa em vez de chute. */
      var dep = s.split('.').pop();
      if (dep.length === 3) {
        var partes = s.split('.');
        var ehMilhar = partes.length > 1 && partes[0].length >= 1 && partes[0].length <= 3 &&
                       partes.slice(1).every(function (p) { return p.length === 3; });
        if (!ehMilhar) {
          return { erro: 'valor ambiguo "' + v + '": escreva com virgula decimal, como 1.234,57' };
        }
        s = s.replace(/\./g, '');
      }
    }

    if (!/^\d+(\.\d+)?$/.test(s)) return { erro: 'valor nao numerico: "' + v + '"' };
    var n = parseFloat(s);
    if (!isFinite(n)) return { erro: 'valor nao numerico: "' + v + '"' };
    if (n <= 0) return { erro: 'valor deve ser maior que zero' };

    var texto = n.toFixed(2).replace('.', ',');
    if (texto.length > 11) return { erro: 'valor excede 11 posicoes do campo: ' + texto };
    return { valor: texto, numero: n, negativo: negativo };
  }

  function textoCurto(v, max) {
    return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max).toUpperCase();
  }

  /* Campo do bloco parametrizado.
     Fatiar em silencio e o pior dos mundos: "12.345.678,90" virava
     "12.345.678," e esse texto ia inteiro para o eSIAPE como montante
     da divida. Agora o que nao cabe e recusado, com o tamanho dito. */
  function campoParam(v, max, rotulo, erros) {
    var t = String(v == null ? '' : v).replace(/\s+/g, ' ').trim().toUpperCase();
    if (t.length > max) {
      erros.push(rotulo + ' tem ' + t.length + ' caracteres e o campo do eSIAPE aceita ' + max +
                 ': "' + t + '"');
      return '';
    }
    return t;
  }

  function normTexto(v, max, rotulo) {
    var s = String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
    if (s.length > max) return { erro: rotulo + ' tem ' + s.length + ' caracteres (maximo ' + max + ')' };
    return { valor: s };
  }

  /* Justificativa vira ate 6 linhas de 60 caracteres, quebrando em
     espacos para nao cortar palavra no meio. */
  function quebrarJustificativa(texto, linhas, largura) {
    var palavras = String(texto || '').replace(/\s+/g, ' ').trim().split(' ').filter(Boolean);
    var saida = [], atual = '';
    for (var i = 0; i < palavras.length; i++) {
      var p = palavras[i];
      if (p.length > largura) {                       // palavra maior que a linha
        if (atual) { saida.push(atual); atual = ''; }
        while (p.length > largura) { saida.push(p.slice(0, largura)); p = p.slice(largura); }
      }
      if (!atual) atual = p;
      else if ((atual + ' ' + p).length <= largura) atual += ' ' + p;
      else { saida.push(atual); atual = p; }
      if (saida.length > linhas) break;
    }
    if (atual) saida.push(atual);
    return { linhas: saida.slice(0, linhas), sobrou: saida.length > linhas };
  }

  /* ----------------------------------------------------------------
   * Chave de idempotencia
   * ---------------------------------------------------------------- */
  function hash(s) {
    var h = 0x811c9dc5;
    for (var i = 0; i < s.length; i++) {
      h ^= s.charCodeAt(i);
      h = (h + ((h << 1) + (h << 4) + (h << 7) + (h << 8) + (h << 24))) >>> 0;
    }
    return ('0000000' + h.toString(16)).slice(-8);
  }

  /* ----------------------------------------------------------------
   * Leitura principal
   * ---------------------------------------------------------------- */
  function ler(texto, opcoes) {
    opcoes = opcoes || {};
    var agrupar = opcoes.agruparPeriodos !== false;
    var juntarServidores = opcoes.agruparServidores !== false;

    var sep = detectarSeparador(texto);
    var linhas = partirLinhas(texto, sep);
    if (!linhas.length) return { erro: 'Nada para ler: a area esta vazia.' };

    // cabecalho
    var cab = linhas[0].map(chaveCabecalho);
    var indice = {};
    cab.forEach(function (c, i) { if (CABECALHOS[c] && indice[CABECALHOS[c]] === undefined) indice[CABECALHOS[c]] = i; });

    var faltando = OBRIGATORIAS.filter(function (c) { return indice[c] === undefined; });
    if (faltando.length) {
      var legivel = { matricula: 'MATRICULA', rendimentoDesconto: 'R/D', operacao: 'OPERACAO',
        codigoRubrica: 'COD RUBRICA', sequencia: 'SEQ.', tipoLancamento: 'INFO/PARAMETRIZADO',
        dataInicio: 'DATA INICIO', dataFim: 'DATA FIM', valor: 'VALOR' };
      return { erro: 'Colunas obrigatorias nao encontradas no cabecalho: ' +
                     faltando.map(function (f) { return legivel[f]; }).join(', ') +
                     '. Cabecalho lido: ' + cab.join(' | ') };
    }

    var validos = [], rejeitados = [];

    for (var li = 1; li < linhas.length; li++) {
      var bruta = linhas[li];
      var nLinha = li + 1;                   // numero visivel na planilha
      var pegar = function (campo) { var i = indice[campo]; return i === undefined ? '' : bruta[i]; };
      var erros = [];
      var reg = { linhaPlanilha: nLinha, bruta: bruta.slice() };

      /* Linha com numero de campos diferente do cabecalho quase sempre
         significa que o separador partiu onde nao devia - um CSV por
         virgula com "1234,56" no valor, por exemplo. Sem esta conferencia
         o 56 virava documento legal e o lancamento entrava com R$ 1234,00
         sem reclamar de nada. */
      if (bruta.length !== linhas[0].length) {
        erros.push('a linha tem ' + bruta.length + ' campos e o cabecalho tem ' + linhas[0].length +
                   '. Confira o separador: valor com virgula decimal em arquivo separado por virgula ' +
                   'parte a linha no lugar errado. Salve como .xlsx ou use ponto e virgula.');
      }

      function aplicar(campo, resultado) {
        if (resultado.erro) erros.push(resultado.erro);
        else reg[campo] = resultado.valor;
        return resultado;
      }

      reg.nome = String(pegar('nome') || '').trim();
      aplicar('matricula', normMatricula(pegar('matricula')));
      aplicar('rendimentoDesconto', normRD(pegar('rendimentoDesconto')));
      aplicar('operacao', normOperacao(pegar('operacao')));
      aplicar('codigoRubrica', normRubrica(pegar('codigoRubrica')));
      aplicar('sequencia', normSequencia(pegar('sequencia')));
      aplicar('tipoLancamento', normTipo(pegar('tipoLancamento')));
      aplicar('dataInicio', normData(pegar('dataInicio'), 'DATA INICIO'));
      aplicar('dataFim', normData(pegar('dataFim'), 'DATA FIM'));
      var rv = aplicar('valor', normValor(pegar('valor')));
      if (rv.numero !== undefined) reg.valorNumero = Math.abs(rv.numero);

      /* Valor negativo: o sinal e a coluna R/D tem de CONCORDAR.
         As planilhas de calculo escrevem desconto como negativo, e o
         Excel mantem o sinal ao copiar - entao negativo com R/D = D e o
         caso normal e passa, so registrando o que foi feito. Negativo
         com R/D = R e contradicao: pode ser o sinal errado, pode ser a
         coluna errada, e escolher por conta propria lancaria rendimento
         onde era desconto, ou o contrario. A linha para aqui. */
      if (rv.negativo) {
        if (reg.rendimentoDesconto === 'D') {
          reg.avisoValor = 'valor veio negativo (' + String(pegar('valor')).trim() +
            ') e a coluna R/D diz Desconto: lancado como ' + rv.valor + ' em desconto';
        } else if (reg.rendimentoDesconto === 'R') {
          erros.push('valor negativo (' + String(pegar('valor')).trim() + ') com R/D = R. ' +
            'O sinal diz desconto e a coluna diz rendimento. Corrija um dos dois: ' +
            'para desconto, R/D = D com o valor positivo.');
        } else {
          erros.push('valor negativo (' + String(pegar('valor')).trim() +
            ') e nao da para conferir com a coluna R/D, que tambem esta invalida.');
        }
      }
      aplicar('docLegal', normTexto(pegar('docLegal'), 40, 'DOC. LEGAL'));
      reg.assuntoCalculo = String(pegar('assuntoCalculo') || '').trim();

      var just = quebrarJustificativa(pegar('justificativa'), 6, 60);
      if (just.sobrou) erros.push('JUSTIFICATIVA nao cabe em 6 linhas de 60 caracteres');
      reg.justificativa = just.linhas;

      // coerencia entre as datas
      if (reg.dataInicio && reg.dataFim) {
        var ini = reg.dataInicio.aaaa + reg.dataInicio.mm + reg.dataInicio.dd;
        var fim = reg.dataFim.aaaa + reg.dataFim.mm + reg.dataFim.dd;
        if (fim < ini) erros.push('DATA FIM anterior a DATA INICIO');

        /* Regra do proprio eSIAPE, dita por ele no primeiro lote de
           producao (02/12/2026): "Mes de inicio e fim de cada linha
           devem ser o mesmo". Um periodo nao atravessa o mes. Barrar
           aqui poupa um lancamento inteiro indo e voltando. */
        if (reg.dataInicio.aaaa !== reg.dataFim.aaaa || reg.dataInicio.mm !== reg.dataFim.mm) {
          erros.push('o periodo atravessa o mes (' +
            reg.dataInicio.dd + '/' + reg.dataInicio.mm + '/' + reg.dataInicio.aaaa + ' a ' +
            reg.dataFim.dd + '/' + reg.dataFim.mm + '/' + reg.dataFim.aaaa +
            '). O eSIAPE exige que inicio e fim caiam no MESMO mes: ' +
            'use uma linha por mes, cada uma com sua sequencia.');
        }
      }

      /* Campos do ramo parametrizado. Todos opcionais: o motor so
         preenche o que a planilha trouxer, igual ao que o operador faz
         - cada assunto de calculo exige um subconjunto diferente. */
      if (reg.tipoLancamento === 'PARAMETRIZADA') {
        if (!reg.assuntoCalculo) erros.push('ASSUNT. CALC e obrigatorio no lancamento PARAMETRIZADO');
        /* O montante da divida e dinheiro: passa pelo mesmo tratamento
           do VALOR, senao os pontos de milhar iriam para o eSIAPE como
           estao. Em branco continua valendo - so os assuntos 36 e 38 o
           exigem, e quem cobra isso e o proprio sistema. */
        var montante = '';
        var brutoMontante = String(pegar('montanteDivida') || '').trim();
        if (brutoMontante) {
          var rm = normValor(brutoMontante);
          if (rm.erro) erros.push('MONTANTE DIVIDA: ' + rm.erro);
          else if (rm.valor.length > 11) {
            erros.push('MONTANTE DIVIDA tem ' + rm.valor.length +
                       ' caracteres e o campo do eSIAPE aceita 11: "' + rm.valor + '"');
          } else montante = rm.valor;
        }

        reg.parametrizacao = {
          assuntoCalculo: reg.assuntoCalculo,
          prazo: soDigitos(pegar('prazo')),
          percentual: campoParam(pegar('percentual'), 5, 'PERCENTUAL', erros),
          fracaoNumerador: soDigitos(pegar('fracaoNumerador')),
          fracaoDenominador: soDigitos(pegar('fracaoDenominador')),
          simboloCalcPensao: campoParam(pegar('simboloCalcPensao'), 6, 'SIMBOLO PENSAO', erros),
          montanteDivida: montante,
          pontoMinimo: campoParam(pegar('pontoMinimo'), 5, 'TABELA / PONTO MINIMO', erros),
          sistemaSalarial: campoParam(pegar('sistemaSalarial'), 1, 'SISTEMA SALARIAL', erros),
          nivelSalarial: campoParam(pegar('nivelSalarial'), 10, 'NIVEL SALARIAL', erros),
          rubricasParaCalculo: String(pegar('rubricasParaCalculo') || '')
            .split(/[\s,;/]+/).filter(Boolean).map(function (r) {
              var d = soDigitos(r);
              if (d.length > 5) erros.push('RUBRICAS CALCULO tem o codigo "' + r + '", que nao cabe em 5 digitos');
              return d.padStart(5, '0');
            }),
        };
        if (reg.parametrizacao.rubricasParaCalculo.length > 6) {
          erros.push('RUBRICAS P/ CALCULO tem ' + reg.parametrizacao.rubricasParaCalculo.length + ' codigos (maximo 6)');
        }
        if ((reg.parametrizacao.fracaoNumerador && !reg.parametrizacao.fracaoDenominador) ||
            (!reg.parametrizacao.fracaoNumerador && reg.parametrizacao.fracaoDenominador)) {
          erros.push('FRACAO precisa de numerador e denominador');
        }
      }

      if (reg.operacao && reg.operacao !== 'I') {
        erros.push('operacao "' + reg.operacao + '" ainda nao implementada (esta versao so faz INCLUSAO)');
      }

      if (erros.length) {
        /* Guarda o texto ORIGINAL de cada coluna conhecida, do jeito que
           a pessoa digitou. A linha foi recusada justamente porque algum
           campo nao passou na conversao, entao os campos convertidos nao
           existem - e sem isto a linha sai no CSV de nao lancados so com
           nome e motivo, inutil para corrigir e reprocessar. */
        var comoVeio = {};
        ['nome', 'matricula', 'rendimentoDesconto', 'operacao', 'codigoRubrica', 'sequencia',
         'tipoLancamento', 'dataInicio', 'dataFim', 'valor', 'docLegal', 'justificativa',
         'assuntoCalculo', 'prazo', 'percentual', 'fracaoNumerador', 'fracaoDenominador',
         'simboloCalcPensao', 'montanteDivida', 'rubricasParaCalculo', 'sistemaSalarial',
         'nivelSalarial', 'pontoMinimo']
          .forEach(function (campo) {
            comoVeio[campo] = String(pegar(campo) == null ? '' : pegar(campo)).trim();
          });
        rejeitados.push({
          linhaPlanilha: nLinha,
          nome: reg.nome || comoVeio.nome,
          matricula: reg.matricula || comoVeio.matricula,
          erros: erros, comoVeio: comoVeio, bruta: bruta.slice(),
        });
      } else validos.push(reg);
    }

    var lancamentos = agrupar ? umLancamentoPorLinha(validos, rejeitados)
                               : validos.map(function (r) { return montar(r, [r]); });

    /* Periodo repetido dentro do MESMO lancamento.
       Duas linhas identicas da mesma rubrica viram um lancamento com o
       periodo duas vezes no grid, e o eSIAPE SOMA os periodos: a pessoa
       recebe o dobro. Como ninguem pede isso de proposito, o lancamento
       inteiro e recusado com a linha apontada, em vez de avisado. */
    lancamentos = lancamentos.filter(function (l) {
      var vistosPeriodos = {}, repetida = null;
      for (var i = 0; i < l.periodos.length; i++) {
        var p = l.periodos[i];
        var k = [p.inicio.aaaa, p.inicio.mm, p.inicio.dd,
                 p.fim.aaaa, p.fim.mm, p.fim.dd, p.valor].join('|');
        if (vistosPeriodos[k] !== undefined) { repetida = [vistosPeriodos[k], l.linhasPlanilha[i]]; break; }
        vistosPeriodos[k] = l.linhasPlanilha[i];
      }
      if (!repetida) return true;
      var p0 = l.periodos[0];
      rejeitados.push({
        linhaPlanilha: repetida[1], nome: l.nome, matricula: l.matricula,
        erros: ['periodo repetido: esta linha e igual a linha ' + repetida[0] +
                ' (mesma rubrica, mesmas datas, mesmo valor). O eSIAPE somaria os dois e o ' +
                'servidor receberia em dobro. Apague a repetida ou corrija o periodo.'],
        comoVeio: {
          nome: l.nome, matricula: l.matricula, rendimentoDesconto: l.rendimentoDesconto,
          operacao: l.operacao, codigoRubrica: l.codigoRubrica, sequencia: l.sequencia,
          tipoLancamento: l.tipoLancamento,
          dataInicio: p0.inicio.dd + '/' + p0.inicio.mm + '/' + p0.inicio.aaaa,
          dataFim: p0.fim.dd + '/' + p0.fim.mm + '/' + p0.fim.aaaa,
          valor: p0.valor, docLegal: l.docLegal, justificativa: (l.justificativa || []).join(' '),
        },
        bruta: [],
      });
      return false;
    });

    // duplicidade de chave dentro do proprio lote
    var vistos = {};
    lancamentos.forEach(function (l) {
      if (vistos[l.chave]) l.avisos.push('lancamento identico ao da linha ' + vistos[l.chave]);
      else vistos[l.chave] = l.linhasPlanilha.join(', ');
    });

    var ordenado = juntarServidores ? agruparPorServidor(lancamentos)
                                    : { lancamentos: lancamentos, reagrupados: 0 };

    return { lancamentos: ordenado.lancamentos, reagrupados: ordenado.reagrupados,
             rejeitados: rejeitados, totalLinhas: linhas.length - 1, separador: sep };
  }

  /* Varias linhas do mesmo servidor + mesma rubrica + mesma sequencia
     viram UM lancamento com varios periodos no grid da tela 3. O grid
     aceita ate 12 e nao aceita rubrica diferente da informada na tela 2
     - por isso a chave de agrupamento e exatamente essa. */
  /* UMA LINHA, UM LANCAMENTO.
   *
   * O grid de periodos da tela 3 existe para discriminar um valor que
   * cobre varios meses, mas na pratica o RH lanca um periodo so por
   * rubrica - confirmado pelo usuario em 01/12/2026. Antes o script
   * juntava linhas com a mesma matricula, rubrica e sequencia num
   * lancamento de varios periodos, SOMANDO os valores: duas linhas de
   * R$ 500 viravam R$ 1.000. Quando isso disparava, era quase sempre
   * engano na planilha, e o engano saia caro.
   *
   * Agora cada linha segue sozinha. Duas linhas com a mesma chave sao
   * recusadas na conferencia: o eSIAPE aceitaria so a primeira e
   * recusaria a segunda com "sequencia ja utilizada", entao e melhor
   * parar antes de tocar no sistema e deixar a pessoa decidir.
   */
  function umLancamentoPorLinha(registros, rejeitados) {
    var porChave = {};
    registros.forEach(function (r) {
      var k = [r.matricula, r.codigoRubrica, r.sequencia].join('|');
      (porChave[k] = porChave[k] || []).push(r);
    });

    var saida = [];
    registros.forEach(function (r) {
      var k = [r.matricula, r.codigoRubrica, r.sequencia].join('|');
      var iguais = porChave[k];
      if (iguais.length === 1) { saida.push(montar(r, [r])); return; }

      rejeitados.push({
        linhaPlanilha: r.linhaPlanilha,
        nome: r.nome, matricula: r.matricula,
        erros: ['a rubrica ' + r.codigoRubrica + '/' + r.sequencia + ' do servidor ' +
                r.matricula + ' aparece em ' + iguais.length + ' linhas (' +
                iguais.map(function (x) { return x.linhaPlanilha; }).join(', ') +
                '). O eSIAPE aceita uma sequencia por rubrica: a segunda seria recusada. ' +
                'Deixe so uma linha, ou use sequencias diferentes.'],
        comoVeio: r.comoVeio || null,
        bruta: (r.bruta || []).slice(),
      });
    });
    return saida;
  }

  /* Lancar duas rubricas seguidas do mesmo servidor economiza quatro
     idas ao servidor, mas so funciona se elas estiverem juntas na fila.
     A planilha vem de muita gente e cada um organiza do seu jeito, entao
     o script junta em vez de pedir disciplina de quem preenche.

     AGRUPA, nao ordena. A ordem em que cada matricula aparece pela
     primeira vez e preservada, e a ordem das rubricas dentro de cada
     servidor tambem. Planilha ja organizada sai identica; planilha
     embaralhada so tem as linhas do mesmo servidor reunidas no lugar
     onde aquele servidor apareceu primeiro.

     Isso muda a ordem de execucao, nao o conteudo: cada lancamento e
     independente dos outros. A coluna "L" da lista no painel e as
     linhasPlanilha do relatorio continuam apontando para a linha
     original, que e por onde o operador confere. */
  function agruparPorServidor(lancamentos) {
    var mapa = {}, ordem = [];
    lancamentos.forEach(function (l) {
      var k = soDigitos(l.matricula);
      if (!mapa[k]) { mapa[k] = []; ordem.push(k); }
      mapa[k].push(l);
    });

    var saida = [];
    ordem.forEach(function (k) {
      mapa[k].forEach(function (l) { saida.push(l); });
    });

    // quantos sairam do lugar - so para o painel poder dizer que mexeu
    var mexidos = 0;
    for (var i = 0; i < saida.length; i++) if (saida[i] !== lancamentos[i]) mexidos++;

    return { lancamentos: saida, reagrupados: mexidos };
  }

  function montar(base, periodos) {
    var l = {
      nome: base.nome,
      matricula: base.matricula,
      rendimentoDesconto: base.rendimentoDesconto,
      operacao: base.operacao,
      codigoRubrica: base.codigoRubrica,
      sequencia: base.sequencia,
      tipoLancamento: base.tipoLancamento,
      assuntoCalculo: base.assuntoCalculo,
      parametrizacao: base.parametrizacao || null,
      docLegal: base.docLegal,
      justificativa: base.justificativa,
      periodos: periodos.map(function (p) {
        return { inicio: p.dataInicio, fim: p.dataFim, valor: p.valor, valorNumero: p.valorNumero };
      }),
      linhasPlanilha: periodos.map(function (p) { return p.linhaPlanilha; }),
      avisos: [],
    };
    l.total = l.periodos.reduce(function (s, p) { return s + (p.valorNumero || 0); }, 0);

    /* Mes/ano de referencia da tela de resumo. O eSIAPE pergunta a que
       mes o lancamento se refere, mesmo quando ha varios periodos; a
       regra combinada e usar o MAIS ANTIGO (jan e fev -> janeiro). */
    var maisAntigo = l.periodos.reduce(function (a, p) {
      var k = p.inicio.aaaa + p.inicio.mm;
      return (!a || k < a.chave) ? { chave: k, inicio: p.inicio } : a;
    }, null);
    l.mesAnoReferencia = maisAntigo
      ? MESES_ABREV[parseInt(maisAntigo.inicio.mm, 10) - 1] + maisAntigo.inicio.aaaa
      : '';

    // doc legal e justificativa sao do lancamento inteiro: se divergirem
    // entre as linhas agrupadas, avisa e usa o da primeira.
    periodos.forEach(function (p) {
      if (p.avisoValor) l.avisos.push('linha ' + p.linhaPlanilha + ': ' + p.avisoValor);
      if (p.docLegal !== base.docLegal) l.avisos.push('linha ' + p.linhaPlanilha + ' tem DOC. LEGAL diferente; usado o da linha ' + base.linhaPlanilha);
      if (p.justificativa.join('\n') !== base.justificativa.join('\n')) l.avisos.push('linha ' + p.linhaPlanilha + ' tem JUSTIFICATIVA diferente; usada a da linha ' + base.linhaPlanilha);
    });

    l.chave = hash([l.matricula, l.rendimentoDesconto, l.operacao, l.codigoRubrica, l.sequencia,
      l.periodos.map(function (p) { return p.inicio.aaaa + p.inicio.mm + p.inicio.dd + '-' +
        p.fim.aaaa + p.fim.mm + p.fim.dd + '=' + p.valor; }).join(';')].join('|'));
    return l;
  }

  raiz.FPATMOVFIN_PLANILHA = {
    ler: ler,
    hash: hash,
    quebrarJustificativa: quebrarJustificativa,
    _normalizadores: { normMatricula: normMatricula, normRD: normRD, normOperacao: normOperacao,
      normRubrica: normRubrica, normSequencia: normSequencia, normTipo: normTipo,
      normData: normData, normValor: normValor },
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = raiz.FPATMOVFIN_PLANILHA;

})(typeof globalThis !== 'undefined' ? globalThis : this);


/* ====== src/xlsx.js ====== */
/* ------------------------------------------------------------------
 * Leitor de .xlsx sem dependencia externa.
 *
 * Um .xlsx e um zip com XMLs dentro. Aqui a gente:
 *   1. le o diretorio central do zip para achar os arquivos;
 *   2. descomprime com DecompressionStream('deflate-raw'), que o
 *      proprio Chrome oferece - nenhuma biblioteca de inflate;
 *   3. le workbook.xml para achar a aba pelo NOME (nao pela ordem,
 *      que muda quando alguem arrasta uma aba de lugar);
 *   4. le a planilha e devolve as celulas como texto, em TSV.
 *
 * O que sai daqui e exatamente o que sairia de uma colagem do Excel,
 * entao o parser de planilha.js nao precisa saber que veio de arquivo.
 *
 * Datas voltam como serial do Excel (46357) e numeros com ponto
 * decimal (501.02) - as duas coisas que normData e normValor de
 * planilha.js ja aceitam.
 * ------------------------------------------------------------------ */
(function (raiz) {
  'use strict';

  var ASSINATURA_EOCD = 0x06054b50;   // fim do diretorio central
  var ASSINATURA_CEN = 0x02014b50;    // entrada do diretorio central
  var ASSINATURA_LOC = 0x04034b50;    // cabecalho local do arquivo

  function u16(b, o) { return b[o] | (b[o + 1] << 8); }
  function u32(b, o) { return ((b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0); }

  function ErroXlsx(msg) {
    var e = new Error(msg);
    e.nome = 'ErroXlsx';
    return e;
  }

  /* ---------------- zip ---------------- */

  function lerZip(bytes) {
    /* O EOCD fica no fim, mas pode ter comentario depois dele. */
    var fim = -1;
    var limite = Math.max(0, bytes.length - 22 - 65535);
    for (var i = bytes.length - 22; i >= limite; i--) {
      if (u32(bytes, i) === ASSINATURA_EOCD) { fim = i; break; }
    }
    if (fim < 0) throw ErroXlsx('o arquivo nao parece um .xlsx (nao achei o fim do zip)');

    var total = u16(bytes, fim + 10);
    var inicioCen = u32(bytes, fim + 16);
    if (inicioCen === 0xffffffff) throw ErroXlsx('planilha em formato zip64, que este leitor nao abre');

    var entradas = {};
    var p = inicioCen;
    for (var k = 0; k < total; k++) {
      if (u32(bytes, p) !== ASSINATURA_CEN) throw ErroXlsx('zip do .xlsx esta inconsistente');
      var metodo = u16(bytes, p + 10);
      var tamComp = u32(bytes, p + 20);
      var nomeLen = u16(bytes, p + 28);
      var extraLen = u16(bytes, p + 30);
      var comentLen = u16(bytes, p + 32);
      var offset = u32(bytes, p + 42);

      var nome = '';
      for (var j = 0; j < nomeLen; j++) nome += String.fromCharCode(bytes[p + 46 + j]);

      if (u32(bytes, offset) !== ASSINATURA_LOC) throw ErroXlsx('zip do .xlsx esta inconsistente');
      var locNome = u16(bytes, offset + 26);
      var locExtra = u16(bytes, offset + 28);
      var dados = offset + 30 + locNome + locExtra;

      entradas[nome] = { metodo: metodo, inicio: dados, tamanho: tamComp };
      p += 46 + nomeLen + extraLen + comentLen;
    }
    return entradas;
  }

  function descomprimir(bytes, entrada) {
    var pedaco = bytes.subarray(entrada.inicio, entrada.inicio + entrada.tamanho);
    if (entrada.metodo === 0) {
      return Promise.resolve(new TextDecoder('utf-8').decode(pedaco));
    }
    if (entrada.metodo !== 8) {
      return Promise.reject(ErroXlsx('compressao ' + entrada.metodo + ' nao suportada'));
    }
    if (typeof DecompressionStream !== 'function') {
      return Promise.reject(ErroXlsx('este navegador nao descomprime .xlsx; salve a planilha como .csv'));
    }
    var fluxo = new Blob([pedaco]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Response(fluxo).text();
  }

  /* ---------------- xml ---------------- */

  function desescapar(s) {
    return String(s)
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"').replace(/&apos;/g, "'")
      .replace(/&#x([0-9a-fA-F]+);/g, function (_, h) { return String.fromCharCode(parseInt(h, 16)); })
      .replace(/&#(\d+);/g, function (_, d) { return String.fromCharCode(parseInt(d, 10)); })
      .replace(/&amp;/g, '&');   // por ultimo, senao desfaz os de cima
  }

  /* Texto de um <si> da tabela de strings: junta todos os <t>, porque
     texto com formatacao parcial vem partido em varios <r><t>. */
  function textoDeNo(xml) {
    var saida = '', re = /<t[^>]*>([\s\S]*?)<\/t>|<t[^>]*\/>/g, m;
    while ((m = re.exec(xml)) !== null) saida += desescapar(m[1] || '');
    return saida;
  }

  function lerStringsCompartilhadas(xml) {
    if (!xml) return [];
    var lista = [], re = /<si>([\s\S]*?)<\/si>|<si\/>/g, m;
    while ((m = re.exec(xml)) !== null) lista.push(m[1] ? textoDeNo(m[1]) : '');
    return lista;
  }

  /* ---------------- planilha ---------------- */

  function colunaParaIndice(ref) {
    var letras = String(ref).replace(/[^A-Za-z]/g, '').toUpperCase();
    var n = 0;
    for (var i = 0; i < letras.length; i++) n = n * 26 + (letras.charCodeAt(i) - 64);
    return n - 1;
  }

  function lerLinhas(xml, strings) {
    var linhas = [];
    /* Os quantificadores tem de ser PREGUICOSOS. Guloso, o [^>]* engole
       a barra de <row r="4"/> e a alternativa de tag vazia nunca casa:
       o parser le a linha seguinte inteira como conteudo da vazia. */
    var reLinha = /<row[^>]*?>([\s\S]*?)<\/row>|<row[^>]*?\/>/g;
    var mLinha;
    while ((mLinha = reLinha.exec(xml)) !== null) {
      var corpo = mLinha[1] || '';
      var celulas = [];
      /* Mesmo motivo, e aqui o estrago e maior: <c r="K2" s="4"/> e o
         que o Excel grava para celula VAZIA COM ESTILO, e o modelo tem
         estilo por coluna. Guloso, o valor da celula seguinte caia na
         coluna da vazia e o t="s" dela se perdia - um texto saia como o
         numero cru do indice da tabela de strings compartilhadas. */
      var reCel = /<c([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
      var mCel;
      while ((mCel = reCel.exec(corpo)) !== null) {
        var atributos = mCel[1] || '';
        var dentro = mCel[2] || '';

        var mRef = atributos.match(/r="([A-Z]+)\d+"/);
        var col = mRef ? colunaParaIndice(mRef[1]) : celulas.length;

        var mTipo = atributos.match(/t="([^"]+)"/);
        var tipo = mTipo ? mTipo[1] : 'n';

        var valor = '';
        if (tipo === 'inlineStr') {
          valor = textoDeNo(dentro);
        } else {
          var mV = dentro.match(/<v[^>]*>([\s\S]*?)<\/v>/);
          var bruto = mV ? desescapar(mV[1]) : '';
          if (tipo === 's') {
            var idx = parseInt(bruto, 10);
            valor = (isFinite(idx) && strings[idx] !== undefined) ? strings[idx] : '';
          } else {
            valor = bruto;
          }
        }

        while (celulas.length < col) celulas.push('');
        celulas[col] = valor;
      }
      linhas.push(celulas);
    }
    return linhas;
  }

  /* Qual XML e a aba pedida: workbook.xml tem nome + r:id, e o .rels
     diz qual arquivo cada r:id e. */
  function acharAba(xmlWorkbook, xmlRels, nomeDesejado) {
    var abas = [], re = /<sheet\b([^>]*)\/?>/g, m;
    while ((m = re.exec(xmlWorkbook)) !== null) {
      var at = m[1];
      var mn = at.match(/name="([^"]*)"/);
      var mr = at.match(/r:id="([^"]*)"/);
      if (mn && mr) abas.push({ nome: desescapar(mn[1]), rid: mr[1] });
    }
    if (!abas.length) throw ErroXlsx('nao achei nenhuma aba na planilha');

    var escolhida = null;
    if (nomeDesejado) {
      var alvo = String(nomeDesejado).trim().toUpperCase();
      for (var i = 0; i < abas.length; i++) {
        if (abas[i].nome.trim().toUpperCase() === alvo) { escolhida = abas[i]; break; }
      }
    }
    if (!escolhida) escolhida = abas[0];

    var caminho = null;
    var reRel = /<Relationship\b([^>]*)>/g, mRel;
    while ((mRel = reRel.exec(xmlRels || '')) !== null) {
      var atr = mRel[1];
      var mid = atr.match(/Id="([^"]*)"/);
      var mtg = atr.match(/Target="([^"]*)"/);
      if (mid && mtg && mid[1] === escolhida.rid) { caminho = desescapar(mtg[1]); break; }
    }
    if (!caminho) throw ErroXlsx('nao achei o arquivo da aba "' + escolhida.nome + '" dentro do .xlsx');

    caminho = caminho.replace(/^\/?xl\//, '').replace(/^\//, '');
    return { nome: escolhida.nome, caminho: 'xl/' + caminho, abas: abas.map(function (a) { return a.nome; }) };
  }

  /* ---------------- api ---------------- */

  function paraTsv(linhas) {
    return linhas.map(function (l) {
      return l.map(function (c) { return String(c == null ? '' : c).replace(/[\t\r\n]+/g, ' '); }).join('\t');
    }).join('\n');
  }

  /* Recebe ArrayBuffer, devolve Promise de { tsv, aba, abas, linhas }. */
  function ler(buffer, opcoes) {
    opcoes = opcoes || {};
    var bytes = new Uint8Array(buffer);

    if (!(bytes[0] === 0x50 && bytes[1] === 0x4b)) {
      return Promise.reject(ErroXlsx('o arquivo nao e um .xlsx valido'));
    }

    var entradas;
    try { entradas = lerZip(bytes); } catch (e) { return Promise.reject(e); }

    if (!entradas['xl/workbook.xml']) {
      return Promise.reject(ErroXlsx('o zip nao tem xl/workbook.xml: isso nao e uma planilha do Excel'));
    }

    var pacote = {};
    return descomprimir(bytes, entradas['xl/workbook.xml'])
      .then(function (xmlWb) {
        pacote.wb = xmlWb;
        var rels = entradas['xl/_rels/workbook.xml.rels'];
        return rels ? descomprimir(bytes, rels) : '';
      })
      .then(function (xmlRels) {
        pacote.aba = acharAba(pacote.wb, xmlRels, opcoes.aba);
        var ss = entradas['xl/sharedStrings.xml'];
        return ss ? descomprimir(bytes, ss) : '';
      })
      .then(function (xmlSs) {
        pacote.strings = lerStringsCompartilhadas(xmlSs);
        var alvo = entradas[pacote.aba.caminho];
        if (!alvo) throw ErroXlsx('nao achei ' + pacote.aba.caminho + ' dentro do .xlsx');
        return descomprimir(bytes, alvo);
      })
      .then(function (xmlAba) {
        var linhas = lerLinhas(xmlAba, pacote.strings);
        return {
          tsv: paraTsv(linhas),
          aba: pacote.aba.nome,
          abas: pacote.aba.abas,
          linhas: linhas.length,
        };
      });
  }

  raiz.FPATMOVFIN_XLSX = { ler: ler, _lerZip: lerZip, _lerLinhas: lerLinhas, _acharAba: acharAba };
  if (typeof module !== 'undefined' && module.exports) module.exports = raiz.FPATMOVFIN_XLSX;

})(typeof globalThis !== 'undefined' ? globalThis : this);


/* ====== src/cis.js ====== */
/* =====================================================================
 * PONTE COM O RUNTIME CIS (Software AG Natural for Ajax, CIS V8.4.1)
 * ---------------------------------------------------------------------
 * O eSIAPE nao usa form POST comum. Toda interacao vira um POST para
 * /modsiape/servlet/Connector com payload proprietario e um contador
 * STAMP sequencial. Reproduzir esse protocolo na mao e frageil e pularia
 * as validacoes do cliente.
 *
 * Em vez disso falamos com a API JS da propria aplicacao:
 *
 *   C.getPropertyValue(nome)        le uma propriedade do modelo
 *   C.setPropertyValue(nome, valor) escreve e marca como suja (dirty),
 *                                   exatamente como digitar no campo
 *   C.invokeMethodInModel(evento)   dispara o evento no servidor; e o
 *                                   mesmo caminho do clique humano
 *
 * Nada e contornado: o proprio eSIAPE monta o payload, com STAMP valido
 * e checkAllValidations rodando antes do envio.
 *
 * Estrutura de frames:
 *   servlet/StartCISPage          topo, persiste a sessao inteira
 *     +- iframe WA0 / WA1 / WA2   buffer de 3 frames, as telas rodam aqui
 *          +- iframe csciframe    JLIBS: e AQUI que mora o objeto C
 *          +- iframe cscform      form oculto que faz o POST
 *
 * Na janela da tela existe "var C = csciframe", ou seja C e a WINDOW do
 * frame JLIBS. Por isso basta procurar frames que tenham w.C com
 * getPropertyValue - e so a tela ativa tem.
 * ===================================================================== */

(function (raiz) {
  'use strict';

  var CT = raiz.FPATMOVFIN_CONTRATO;

  var MAX_PROFUNDIDADE = 6;
  var INTERVALO_SONDA = 120;      // ms entre verificacoes
  var ESTABILIDADE = 2;           // sondas iguais seguidas para considerar pronto
  var CARENCIA_INICIO = 1500;     // ms de espera por um round-trip que talvez nem ocorra

  /* ----------------------------------------------------------------
   * Descoberta da tela ativa
   * ---------------------------------------------------------------- */

  function visivel(el) {
    if (!el) return false;
    try {
      if (el.offsetWidth <= 0 || el.offsetHeight <= 0) return false;
      var cs = el.ownerDocument.defaultView.getComputedStyle(el);
      if (cs.display === 'none' || cs.visibility === 'hidden') return false;
      return parseFloat(cs.opacity) !== 0;
    } catch (e) { return false; }
  }

  function desabilitado(el) {
    try {
      if (el.disabled) return true;
      if (el.getAttribute('aria-disabled') === 'true') return true;
      if (el.closest && el.closest('[disabled],[aria-disabled="true"]')) return true;
      var cs = el.ownerDocument.defaultView.getComputedStyle(el);
      return cs.pointerEvents === 'none';
    } catch (e) { return false; }
  }

  function codigoDaTela(w) {
    try {
      var m = String(w.location.pathname).match(/\/uicSIAPE\/([A-Z0-9]+)\.html$/i);
      return m ? m[1].toUpperCase() : null;
    } catch (e) { return null; }
  }

  function temRuntime(w) {
    try { return !!(w && w.C && typeof w.C.getPropertyValue === 'function'); }
    catch (e) { return false; }
  }

  /* Percorre iframes a partir do topo e devolve todas as telas CIS
     vivas e visiveis, na ordem em que aparecem no DOM. */
  function telasVivas() {
    var achadas = [];
    (function anda(doc, profundidade) {
      if (profundidade > MAX_PROFUNDIDADE || !doc) return;
      var iframes;
      try { iframes = doc.querySelectorAll('iframe'); } catch (e) { return; }
      for (var i = 0; i < iframes.length; i++) {
        var el = iframes[i], w, d;
        try { w = el.contentWindow; d = el.contentDocument; } catch (e) { continue; }
        if (!w || !d) continue;
        if (!visivel(el)) continue;
        var cod = codigoDaTela(w);
        if (cod && temRuntime(w)) achadas.push({ janela: w, documento: d, codigo: cod, elemento: el });
        anda(d, profundidade + 1);
      }
    })(raiz.document, 0);
    return achadas;
  }

  /* A tela "corrente" e a do popup quando houver um, senao a ultima
     visivel no DOM (o buffer de frames empilha a mais nova por cima). */
  function telaAtual() {
    var vivas = telasVivas();
    if (!vivas.length) return null;
    var popup = vivas.filter(function (t) { return t.codigo === 'X54100BZ'; });
    var escolhida = popup.length ? popup[popup.length - 1] : vivas[vivas.length - 1];
    escolhida.contrato = CT.CONTRATO[escolhida.codigo] || null;
    escolhida.foraDoFluxo = CT.FORA_DO_FLUXO[escolhida.codigo] || null;
    return escolhida;
  }

  /* ----------------------------------------------------------------
   * Leitura e escrita de propriedades
   * ---------------------------------------------------------------- */

  function ler(tela, prop) {
    try {
      var v = tela.janela.C.getPropertyValue(prop);
      return v == null ? '' : String(v);
    } catch (e) { return ''; }
  }

  function escrever(tela, prop, valor) {
    tela.janela.C.setPropertyValue(prop, valor == null ? '' : String(valor));
  }

  function escreverVarias(tela, mapa) {
    Object.keys(mapa).forEach(function (k) { escrever(tela, k, mapa[k]); });
  }

  /* Reflete no DOM o que foi escrito no modelo. Nao e necessario para o
     envio (o modelo e a fonte da verdade), mas sem isso o operador ve a
     tela vazia enquanto o motor trabalha, o que assusta. */
  function refletirNoDom(tela, prop, valor) {
    try {
      var el = tela.documento.querySelector('[data-testtoolid="' + prop.replace(/"/g, '\\"') + '"]');
      if (!el) return;
      if (el.type === 'checkbox') el.checked = (String(valor) === 'true');
      else if ('value' in el) el.value = valor;
    } catch (e) { /* cosmetico: nunca derruba o lancamento */ }
  }

  function preencher(tela, prop, valor) {
    escrever(tela, prop, valor);
    refletirNoDom(tela, prop, valor);
  }

  /* ----------------------------------------------------------------
   * Mensagens do sistema (criticas, avisos, sucesso)
   * ---------------------------------------------------------------- */
  function mensagem(tela, soResposta) {
    var partes = [];
    try {
      var cx = tela.documento.querySelector('[id^="msg-summary-"]');
      var dt = tela.documento.querySelector('[id^="msg-detail-"]');
      // so conta se o balao estiver realmente visivel
      var cont = cx && cx.closest ? cx.closest('div') : null;
      // o resumo costuma ser so um rotulo generico ("Atencao!"); nesse
      // caso fica de fora, para o relatorio nao carregar ruido
      var limpar = function (s) { return String(s || '').replace(/\s+/g, ' ').trim(); };
      var resumo = cx && visivel(cx) ? limpar(cx.textContent) : '';
      if (resumo && !/^(aten[c\u00e7][a\u00e3]o|aviso|erro|sucesso|mensagem|informa[c\u00e7][a\u00e3]o)\s*!?$/i.test(resumo)) {
        partes.push(resumo);
      }
      var detalhe = dt && visivel(dt) ? limpar(dt.textContent) : '';
      if (detalhe && partes.indexOf(detalhe) < 0) partes.push(detalhe);
      void cont;
    } catch (e) { /* ignora */ }

    /* Campo Natural tem tamanho fixo e vem cheio de espacos de
       preenchimento. Comparando cru, "ATENCAO X   " nunca batia com o
       "ATENCAO X" ja lido do balao, e a mesma critica entrava duas
       vezes. Pior que o ruido: 'A | A' marcado como visto nunca mais
       batia com o 'A' das leituras seguintes, entao mensagemNova()
       devolvia a critica do item ANTERIOR como se fosse do novo. */
    /* statusbarLongtext fica de fora quando a mensagem vai ser usada
       para DECIDIR. Em Natural a barra de status carrega a instrucao
       permanente da tela ("tecle ENTER para continuar"), nao a resposta
       ao que o motor acabou de fazer: lida como resposta, ela faria o
       motor parar e perguntar em todo lancamento. No relatorio ela
       continua entrando, porque ali e contexto util. */
    /* w_tl_mensagem4: o HAR de 02/12/2026 mostrou que a X54100AA -
       o aviso de valor acima do limite - e uma tela de UM campo so,
       <input data-testtoolid='w_tl_mensagem4' maxlength='78'>, e o
       aviso esta no VALOR dele. */
    var props = soResposta
      ? ['xciErrorMessage', 'w_msg', 'w_erro_msg', 'w_tl_mensagem2', 'w_tl_mensagem4']
      : ['xciErrorMessage', 'statusbarLongtext', 'w_msg', 'w_erro_msg',
         'w_tl_mensagem2', 'w_tl_mensagem4'];
    props.forEach(function (p) {
      var v = String(ler(tela, p) || '').replace(/\s+/g, ' ').trim();
      if (v && partes.indexOf(v) < 0) partes.push(v);
    });

    var junto = partes.join(' | ').replace(/\s+/g, ' ').trim();
    if (junto) return junto;

    /* Popup pequeno que o eSIAPE abre so para dizer uma coisa, fora do
       contrato e sem os ids de mensagem que procuramos acima. Foi o
       caso da X54100AA: "Valor excedeu ao limite de R$ 943,74 CONFIRME"
       estava la na cara e o motor registrou mensagem vazia. Numa tela
       assim o texto dela E a mensagem.

       Texto solto NAO basta: no Natural o aviso costuma vir dentro de
       um campo, e innerText de um <input> e vazio. Lemos os dois. */
    try {
      if (!tela.contrato && tela.documento && tela.documento.body) {
        var achados = [];
        var campos = tela.documento.querySelectorAll('input, textarea');
        for (var ic = 0; ic < campos.length; ic++) {
          var tipo = String(campos[ic].type || '').toLowerCase();
          if (tipo === 'hidden' || tipo === 'password') continue;
          var vc = String(campos[ic].value || '').replace(/\s+/g, ' ').trim();
          if (vc && achados.indexOf(vc) < 0) achados.push(vc);
        }
        var solto = (tela.documento.body.innerText || tela.documento.body.textContent || '')
          .replace(/\s+/g, ' ').trim();
        if (solto && achados.indexOf(solto) < 0) achados.push(solto);
        var texto = achados.join(' | ').replace(/\s+/g, ' ').trim();
        if (texto.length > 400) texto = texto.slice(0, 400) + '...';
        if (texto) return texto;
      }
    } catch (e) { /* ignora */ }

    return '';
  }

  /* O balao de mensagem do eSIAPE permanece na tela depois de trocar de
     item. Sem zerar, o lancamento seguinte leria a critica do anterior
     como se fosse dele - e falharia sem motivo.

     Nao mexemos nas propriedades do modelo de proposito: escrever nelas
     as marcaria como sujas e elas iriam para o servidor no proximo
     evento. Em vez disso escondemos o balao e guardamos a mensagem
     corrente como "ja vista". */
  var mensagemJaVista = '';

  function marcarMensagemVista(tela) {
    mensagemJaVista = mensagem(tela, true);
    /* Esconder "div[id]" era perigoso: no eSIAPE real o CIS poe id em
       quase toda div de layout, entao o ancestral mais proximo com id
       pode ser um bloco grande da tela - e o motor apagaria pedaco da
       tela que ele proprio manda o operador ler na hora da pergunta.
       Agora so some a caixa de mensagem, ou os proprios textos. */
    try {
      var doc = tela.documento;
      var cx = doc.querySelector('[id^="msg-summary-"]');
      var dt = doc.querySelector('[id^="msg-detail-"]');
      var caixa = cx && cx.closest ? cx.closest('.msg') : null;
      if (caixa) caixa.style.display = 'none';
      else { if (cx) cx.style.display = 'none'; if (dt) dt.style.display = 'none'; }
    } catch (e) { /* cosmetico */ }
  }

  /* Mensagem que surgiu DEPOIS da ultima marcacao. E a unica que pode
     ser atribuida ao que o motor acabou de fazer. */
  /* Mensagem que surgiu DEPOIS da ultima marcacao. E a unica que pode
     ser atribuida ao que o motor acabou de fazer - e por isso ela le
     so as fontes de RESPOSTA, sem a barra de status. */
  function mensagemNova(tela) {
    var m = mensagem(tela, true);
    return (m && m !== mensagemJaVista) ? m : '';
  }

  /* Uma critica do SIAPE normalmente comeca com "ATENCAO" ou contem
     "invalid"/"nao "/"deve ser". Como nao ha codigo de severidade
     confiavel, classificamos pelo texto e deixamos o texto cru no log. */
  /* Mensagens que o eSIAPE devolve quando RECUSA alguma coisa.

     A lista nasceu de chute e quase toda recusa real passava batido. No
     primeiro lote de producao (02/12/2026) quatro das cinco criticas
     nao foram reconhecidas:

       (0467) RUBRICA DESATIVADA
       VALOR INFORMADO EXCEDE O VALOR MAXIMO PERMITIDO P/ SEQ.
       Mes de inicio e fim de cada linha devem ser o mesmo
       RUBRICA INCOMPATIVEL COM A SITUACAO FUNCIONAL

     O item falhava do mesmo jeito, mas por esgotar as tentativas: o
     operador lia "o sistema ficou preso" em vez do motivo, e cada um
     custava uns 12 segundos de repeticao inutil. Pior, e esta funcao
     que decide, DEPOIS do Confirma, entre "gravado" e "confira no
     eSIAPE": um falso negativo ali marca como gravado o que o sistema
     recusou.

     Agora alem das palavras ha o prefixo de codigo "(0467)", que o
     Natural poe em toda mensagem de sistema e nao aparece em texto de
     tela. E o motor tem uma segunda rede: quando desiste de uma tela
     que nao avanca, usa a mensagem que estiver la como a critica, com
     o texto literal - entao o que escapar daqui aparece assim mesmo. */
  function pareceCritica(texto) {
    if (!texto) return false;
    var t = texto.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase();
    if (/MENSAGEM DE SUCESSO|TEXTO DA MENSAGEM DE INFORMACAO/.test(t) && t.length < 60) return false;
    if (/EFETUAD[AO] COM SUCESSO|REALIZAD[AO] COM SUCESSO/.test(t)) return false;

    // (0467), (1234): prefixo de mensagem do sistema no Natural
    if (/^\s*\(\d{3,5}\)/.test(t)) return true;

    return new RegExp([
      'ATENCAO', 'ERRO', 'INVALID', 'INCONSISTEN', 'OBRIGATORI',
      'NAO EXISTE', 'NAO ENCONTRAD', 'NAO CADASTRAD', 'NAO PERMIT', 'NAO AUTORIZ',
      'JA EXISTE', 'JA UTILIZAD', 'JA CADASTRAD',
      'DEVE SER', 'DEVEM SER', 'DEVE ESTAR', 'DEVEM ESTAR',
      'DESATIVAD', 'INATIV', 'BLOQUEAD', 'SUSPENS',
      'INCOMPATIVEL', 'EXCEDE', 'EXCEDID', 'ULTRAPASS',
      'MAXIMO PERMITID', 'SEM DIREITO', 'INSUFICIENTE', 'IMPOSSIVEL',
      'NAO E POSSIVEL', 'RECUSAD', 'REJEITAD', 'NEGAD',
    ].join('|')).test(t);
  }

  /* Mensagem que PEDE algo em vez de recusar.
     O SIAPE as vezes interrompe o lancamento com um aviso que nao e
     recusa - valor elevado, por exemplo - e segue adiante com ENTER.
     Tratar isso como critica reprovaria um lancamento que estava a uma
     tecla de ser gravado.

     O padrao e estreito de proposito. E ele nunca autoriza nada sozinho:
     so serve para o motor PERGUNTAR ao operador em vez de reprovar. Um
     falso positivo aqui custa um clique; um ENTER automatico no escuro
     custaria um lancamento que ninguem leu. */
  function pareceConfirmacao(texto) {
    if (!texto) return false;
    var t = texto.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase();
    return /CONFIRMA\s*\?|CONFIRMA(CAO|R)\b|DESEJA\s|TECLE\s+ENTER|PRESSIONE\s+ENTER|ENTER\s+PARA|PROSSEGUIR|CONTINUAR\s*\?/.test(t);
  }

  /* ----------------------------------------------------------------
   * Assinatura de estado e espera pela resposta do servidor
   * ---------------------------------------------------------------- */

  function assinatura(tela) {
    if (!tela) return 'sem-tela';
    var partes = [tela.codigo];
    var c = tela.contrato;
    if (c) {
      [c.leitura, c.campos].forEach(function (grupo) {
        if (!grupo) return;
        Object.keys(grupo).forEach(function (k) { partes.push(k + '=' + ler(tela, grupo[k])); });
      });
    }
    partes.push('msg=' + mensagem(tela));
    return partes.join(';');
  }

  /* Esta e a peca que mais importa para o motor saber quando o servidor
     respondeu.

     switchToOccupiedPAGE() do CIS faz "parent.m_blockIO = true" logo no
     inicio de cada invokeMethodInModel, e switchToFreePAGE() devolve
     para false quando a resposta chega. Como "parent", ali, e a janela
     da TELA, o sinalizador fica legivel de fora: tela.janela.m_blockIO.
     (cisbasicCIS_V841, linhas 476 e 497.)

     O overlay JUSTLOADING e o OPA do frame de topo entram como reforco
     visual, caso alguma tela nao use o bloqueio de IO. */
  function ocupado(tela) {
    try { if (tela.janela.m_blockIO === true) return true; } catch (e) { /* ignora */ }
    try {
      var jl = tela.documento.getElementById('JUSTLOADING');
      if (jl && visivel(jl)) return true;
      var opa = raiz.document.getElementById('OPA');
      if (opa && visivel(opa)) return true;
    } catch (e) { /* ignora */ }
    return false;
  }

  function dormir(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  /* Espera o servidor responder.
   *
   * Nao da para exigir que a tela mude: eventos como onChangeRD so
   * revalidam e podem devolver um modelo identico. Exigir mudanca fazia
   * o motor ficar esperando ate o timeout num round-trip que deu certo.
   *
   * Entao a ordem de confianca e:
   *   1. o frame ficou ocupado -> espera desocupar e estabilizar
   *   2. a assinatura mudou    -> espera estabilizar
   *   3. nem um nem outro ate o fim da carencia -> o evento nao gerou
   *      ida ao servidor; devolve a tela como esta
   */
  async function esperarResposta(assinaturaAnterior, timeoutMs, abortado) {
    var limite = Date.now() + (timeoutMs || 30000);
    var fimDaCarencia = Date.now() + CARENCIA_INICIO;
    var viuOcupado = false, ultima = null, iguais = 0;

    while (Date.now() < limite) {
      if (abortado && abortado()) throw new ErroMotor('interrompido pelo operador', 'INTERROMPIDO');
      await dormir(INTERVALO_SONDA);

      var tela = telaAtual();
      if (!tela) { viuOcupado = true; ultima = null; iguais = 0; continue; }  // frame trocando
      if (ocupado(tela)) { viuOcupado = true; ultima = null; iguais = 0; continue; }

      var a = assinatura(tela);
      var mudou = a !== assinaturaAnterior;

      // ainda pode ser que o round-trip nem tenha comecado
      if (!mudou && !viuOcupado && Date.now() < fimDaCarencia) { ultima = null; iguais = 0; continue; }

      if (a === ultima) { if (++iguais >= ESTABILIDADE) return tela; }
      else { ultima = a; iguais = 1; }
    }
    throw new ErroMotor('o sistema nao respondeu em ' + Math.round((timeoutMs || 30000) / 1000) + 's', 'TIMEOUT');
  }

  /* Dispara um evento e espera a resposta. E a unica forma de o motor
     avancar: nunca clicamos no DOM nem montamos POST na mao. */
  /* ------------------------------------------------------------------
   * O que esta tela oferece.
   *
   * Para telas que nao estao no contrato - um aviso, um comprovante -
   * nao da para chutar o nome do evento. Mas o proprio eSIAPE marca
   * cada controle com data-testtoolid, entao da para PERGUNTAR a tela
   * em vez de adivinhar. O que sai daqui vai para o log, e e assim que
   * uma tela nova entra no contrato depois.
   * ---------------------------------------------------------------- */
  function pareceEvento(nome) {
    return /^on[A-Z]/.test(nome) || /^(ENTR|PF?\d{1,2})$/i.test(nome);
  }

  function eventosDisponiveis(tela) {
    var achados = [];
    try {
      var nos = tela.documento.querySelectorAll('[data-testtoolid]');
      for (var i = 0; i < nos.length; i++) {
        var nome = nos[i].getAttribute('data-testtoolid') || '';
        if (!pareceEvento(nome) || achados.indexOf(nome) >= 0) continue;
        if (!visivel(nos[i])) continue;
        /* O motor aciona por invokeMethodInModel, que passa por cima do
           bloqueio da interface: um botao desabilitado seria acionado
           assim mesmo. Se a tela desabilitou, ha motivo. */
        if (desabilitado(nos[i])) continue;
        achados.push(nome);
      }
    } catch (e) {}
    return achados;
  }

  async function disparar(tela, evento, opcoes) {
    opcoes = opcoes || {};
    var antes = assinatura(tela);
    tela.janela.C.invokeMethodInModel(evento);
    return esperarResposta(antes, opcoes.timeout, opcoes.abortado);
  }

  /* ----------------------------------------------------------------
   * Estado da sessao
   * ---------------------------------------------------------------- */

  function transacaoAtual(tela) {
    return ler(tela, CT.CONTRATO.navegacao.rotuloTransacaoAtual);
  }

  /* Olha TODAS as telas vivas, nao so a de cima.
     Um popup do eSIAPE costuma nao trazer o rotulo da transacao, e
     perguntando so a ele a resposta vinha "nao estamos no FPATMOVFIN" -
     o painel entao sumia justamente quando o operador precisava dele
     para entender o que o sistema estava pedindo. */
  function estaNoFpatmovfin(tela) {
    var alvo = CT.CONTRATO.transacao;
    var vivas = [];
    try { vivas = telasVivas(); } catch (e) { vivas = []; }
    if (tela) {
      var jaTem = false;
      for (var k = 0; k < vivas.length; k++) if (vivas[k].codigo === tela.codigo) jaTem = true;
      if (!jaTem) vivas = vivas.concat([tela]);
    }

    var temRotulo = false;
    for (var i = 0; i < vivas.length; i++) {
      var rot = transacaoAtual(vivas[i]).toUpperCase();
      if (!rot) continue;
      temRotulo = true;
      if (rot.indexOf(alvo) >= 0) return true;
    }

    /* Algum rotulo foi lido e nenhum e o nosso: estamos em OUTRA
       transacao, e o codigo da tela nao desmente isso.

       O FPCOFICHAF (relato de 02/12/2026) usa a MESMA tela de pesquisa
       X54100FP do FPATMOVFIN - mesmo leiaute, mesmo codigo. Aceitar o
       codigo como prova fazia o painel aparecer la, oferecendo carregar
       planilha numa transacao que nem lanca nada. O rotulo da tela
       ("FICHA FINA SERVIDOR 1989/ATUAL - FPCOFICHAF") e que distingue. */
    if (temRotulo) return false;

    /* Nenhuma tela viva sabe dizer onde estamos. E o caso dos popups do
       eSIAPE, que nao trazem o rotulo: perguntando so a eles a resposta
       vinha "nao estamos no FPATMOVFIN" e o painel sumia justamente
       quando o operador precisava dele. Aqui o codigo da tela vale. */
    for (var j = 0; j < vivas.length; j++) {
      if (CT.CONTRATO[vivas[j].codigo]) return true;
    }
    return false;
  }

  /* Volta a transacao a um estado conhecido usando a caixa de navegacao
     rapida presente no topo de toda tela. */
  async function irParaTransacao(tela, opcoes) {
    var nav = CT.CONTRATO.navegacao;
    preencher(tela, nav.campoTransacao, CT.CONTRATO.transacao);
    return disparar(tela, nav.eventoIr, opcoes);
  }

  function ErroMotor(mensagem, codigo, detalhe) {
    var e = new Error(mensagem);
    e.name = 'ErroMotor';
    e.codigo = codigo || 'ERRO';
    e.detalhe = detalhe || '';
    return e;
  }

  raiz.FPATMOVFIN_CIS = {
    telaAtual: telaAtual,
    telasVivas: telasVivas,
    eventosDisponiveis: eventosDisponiveis,
    ler: ler,
    escrever: escrever,
    escreverVarias: escreverVarias,
    preencher: preencher,
    mensagem: mensagem,
    mensagemNova: mensagemNova,
    marcarMensagemVista: marcarMensagemVista,
    pareceCritica: pareceCritica,
    pareceConfirmacao: pareceConfirmacao,
    assinatura: assinatura,
    ocupado: ocupado,
    esperarResposta: esperarResposta,
    disparar: disparar,
    dormir: dormir,
    transacaoAtual: transacaoAtual,
    estaNoFpatmovfin: estaNoFpatmovfin,
    irParaTransacao: irParaTransacao,
    ErroMotor: ErroMotor,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = raiz.FPATMOVFIN_CIS;

})(typeof globalThis !== 'undefined' ? globalThis : this);


/* ====== src/motor.js ====== */
/* =====================================================================
 * MOTOR - fila persistente e maquina de estados por tela
 * ---------------------------------------------------------------------
 * O motor nao conhece nenhum nome de campo do eSIAPE: tudo vem do
 * contrato. Ele so sabe "em que tela estou" e "o que falta fazer neste
 * item".
 *
 * Por que maquina de estados e nao um laco: cada acao no eSIAPE e um
 * round-trip que troca o frame da tela. Um for() nao sobrevive a isso.
 * A cada volta o motor reobserva a tela e decide - o que tambem faz ele
 * lidar naturalmente com critica, tela inesperada e sessao caida.
 *
 * Um lancamento de INCLUSAO com valor informado custa cerca de 10
 * round-trips (confirmado no HAR de referencia).
 * ===================================================================== */

(function (raiz) {
  'use strict';

  var CT = raiz.FPATMOVFIN_CONTRATO;
  var CIS = raiz.FPATMOVFIN_CIS;
  var C = CT.CONTRATO;

  var MAX_PASSOS_POR_ITEM = 40;
  var MAX_VISITAS_POR_TELA = 4;
  var CHAVE_ESTADO = 'fpatmovfin.lote';
  var CHAVE_ARQUIVO = 'fpatmovfin.arquivo';
  var MAX_ARQUIVADOS = 10;

  /* ----------------------------------------------------------------
   * Estado
   * ---------------------------------------------------------------- */
  var estado = criarEstadoVazio();
  var ouvintes = [];
  var resolverPasso = null;        // usado no modo passo a passo
  var resolverPergunta = null;     // usado quando o motor para e pergunta

  function criarEstadoVazio() {
    return {
      id: null,
      criadoEm: null,
      operador: '',
      modo: 'simulacao',           // 'simulacao' | 'real'
      passoAPasso: false,
      sempreVoltarAoInicio: false,   // true = nao encadeia, refaz a pesquisa a cada rubrica
      pausaEntreItensMs: 500,
      status: 'vazio',             // vazio | pronto | rodando | aguardando | pausado | concluido
      pergunta: null,              // tela parada esperando decisao do operador
      indice: 0,
      itens: [],
      rejeitados: [],
      log: [],
    };
  }

  function notificar() { ouvintes.forEach(function (f) { try { f(estado); } catch (e) {} }); }
  function aoMudar(f) { ouvintes.push(f); }

  /* ----------------------------------------------------------------
   * Persistencia. O frame de topo do eSIAPE nao recarrega durante a
   * navegacao, entao na pratica o estado em memoria basta. Isto aqui e
   * a rede de seguranca para F5, queda de sessao e fechar sem querer.
   * ---------------------------------------------------------------- */
  var guardar = function () {}, recuperar = function () { return null; }, limparArmazenado = function () {};

  function configurarArmazenamento(api) {
    guardar = api.guardar; recuperar = api.recuperar; limparArmazenado = api.limpar;
  }

  function salvar() { try { guardar(CHAVE_ESTADO, estado); } catch (e) {} }

  /* Versao do script que esta rodando agora. O build.js escreve
     FPATMOVFIN_VERSAO no topo do .user.js; fora dele (clone, testes)
     pode nao existir. */
  function versaoAtual() { return raiz.FPATMOVFIN_VERSAO || 'sem versao'; }

  function restaurar() {
    var s = null;
    try { s = recuperar(CHAVE_ESTADO); } catch (e) { s = null; }
    if (!s || !s.itens || !s.itens.length) return false;
    estado = s;
    if (estado.status === 'rodando' || estado.status === 'aguardando') estado.status = 'pausado';
    estado.pergunta = null;   // a tela que gerou a pergunta ja nao esta la
    estado.recuperado = true;   // o painel avisa que este lote veio de antes

    /* O Tampermonkey atualiza o script sozinho. Se a atualizacao chegou
       entre o comeco do lote e este F5, quem vai retomar e um codigo
       diferente do que comecou. O lote ja volta pausado; aqui ele ganha
       a marca para o painel avisar o operador antes do Retomar, e o
       registro guarda a troca. Lote de antes da 0.1.51 nao tem a marca
       de versao: conta como diferente, que e o lado seguro. */
    var atual = versaoAtual();
    if (estado.versaoScript !== atual) {
      estado.versaoAnterior = estado.versaoScript || 'anterior a 0.1.51';
      registrar('o script mudou desde que este lote comecou: era a versao ' + estado.versaoAnterior +
                ', agora e a ' + atual, 'aviso');
    } else {
      estado.versaoAnterior = null;
    }

    /* Item que ficou "rodando" no disco e um item que o F5 pegou no
       meio. Sem normalizar, o laco o pula (so executa "pendente") e ele
       some de tudo: nao e lancado, nao conta como erro, nao sai no CSV.
       Volta para a fila, a menos que o Confirma dele ja tenha saido - ai
       so uma conferencia na mao resolve. */
    estado.itens.forEach(function (i) {
      if (i.status !== 'rodando') return;
      if (i.confirmaEnviado) {
        i.status = 'erro';
        i.mensagem = 'o Confirma foi enviado e a sessao caiu antes da resposta. ' +
                     'CONFIRA ESTE LANCAMENTO NO eSIAPE antes de relancar.';
      } else {
        i.status = 'pendente';
        registrar('item ' + i.ordem + ': estava em andamento quando a sessao caiu; ' +
                  'nada tinha sido confirmado, entao volta para a fila', 'aviso');
      }
    });
    notificar();
    return true;
  }

  /* ----------------------------------------------------------------
   * Carga do lote
   * ---------------------------------------------------------------- */
  /* ----------------------------------------------------------------
   * Arquivo morto dos lotes anteriores.
   *
   * So um lote fica carregado por vez, entao comecar outro apagava o
   * registro do anterior - e esse registro e a unica prova do que foi
   * gravado na folha de pessoas reais. Ja aconteceu uma vez aqui.
   *
   * O painel barra a troca enquanto o registro nao foi baixado, mas
   * essa barreira depende de o download ter dado certo, coisa que o
   * navegador nao conta para a pagina. Entao, em vez de confiar nela,
   * o lote que sai e guardado: fica recuperavel depois, pelo painel.
   * ---------------------------------------------------------------- */
  function lerArquivo() {
    try { return recuperar(CHAVE_ARQUIVO) || []; } catch (e) { return []; }
  }

  function arquivarLoteCorrente() {
    if (!estado.itens || !estado.itens.length) return;
    var processados = estado.itens.filter(function (i) { return i.status !== 'pendente'; }).length;
    if (!processados) return;        // nada aconteceu: nao ha o que guardar

    var lista = lerArquivo();
    lista.unshift({
      id: estado.id,
      criadoEm: estado.criadoEm,
      guardadoEm: new Date().toISOString(),
      operador: estado.operador,
      modo: estado.modo,
      resumo: resumo(),
      relatorio: relatorioJson(),
    });
    while (lista.length > MAX_ARQUIVADOS) lista.pop();
    try { guardar(CHAVE_ARQUIVO, lista); }
    catch (e) {
      /* Sem espaco: guarda menos, mas nunca deixa de guardar o ultimo. */
      try { guardar(CHAVE_ARQUIVO, lista.slice(0, 3)); } catch (e2) {}
    }
  }

  function lotesArquivados() {
    return lerArquivo().map(function (a) {
      return { id: a.id, criadoEm: a.criadoEm, guardadoEm: a.guardadoEm,
               operador: a.operador, modo: a.modo, resumo: a.resumo };
    });
  }

  function relatorioArquivado(id) {
    var achado = lerArquivo().filter(function (a) { return a.id === id; })[0];
    return achado ? achado.relatorio : null;
  }

  function esquecerArquivados() {
    try { limparArmazenado(CHAVE_ARQUIVO); } catch (e) {}
    notificar();
  }

  function carregar(resultadoPlanilha, opcoes) {
    opcoes = opcoes || {};
    arquivarLoteCorrente();
    estado = criarEstadoVazio();
    estado.id = 'lote-' + new Date().toISOString().replace(/[:.]/g, '-');
    estado.criadoEm = new Date().toISOString();
    estado.operador = opcoes.operador || '';
    estado.modo = opcoes.modo || 'simulacao';
    estado.sempreVoltarAoInicio = !!opcoes.sempreVoltarAoInicio;
    estado.versaoScript = versaoAtual();
    estado.rejeitados = resultadoPlanilha.rejeitados || [];
    estado.itens = (resultadoPlanilha.lancamentos || []).map(function (l, i) {
      return {
        ordem: i + 1,
        dados: l,
        status: 'pendente',          // pendente | rodando | ok | simulado | erro | pulado
        mensagem: '',
        criticaDoSistema: '',
        evidencia: null,
        telas: [],
        iniciadoEm: null,
        concluidoEm: null,
      };
    });
    estado.status = estado.itens.length ? 'pronto' : 'vazio';
    estado.indice = 0;
    registrar('lote carregado: ' + estado.itens.length + ' lancamentos, ' +
              estado.rejeitados.length + ' linhas rejeitadas na validacao (script versao ' +
              estado.versaoScript + ')');
    estado.reagrupados = resultadoPlanilha.reagrupados || 0;
    if (estado.reagrupados) {
      registrar('as rubricas foram reunidas por matricula para poder encadear: ' + estado.reagrupados +
                ' lancamento(s) mudaram de posicao na fila. A ordem dentro de cada servidor foi ' +
                'preservada e a coluna L aponta a linha original da planilha.');
    }
    salvar(); notificar();
    return estado;
  }

  function registrar(texto, nivel) {
    estado.log.push({ em: new Date().toISOString(), nivel: nivel || 'info', texto: texto });
    if (estado.log.length > 5000) estado.log.splice(0, 1000);
  }

  /* ----------------------------------------------------------------
   * Controles
   * ---------------------------------------------------------------- */
  var pedidoParar = false, pedidoPausar = false, pedidoPular = false;

  function abortado() { return pedidoParar; }

  /* Ha o que retomar? O laco so executa item "pendente": um lote sem
     nenhum pendente nao tem o que retomar, por mais que o estado diga
     "pausado". O painel decidia so pelo sinalizador "recuperado" e,
     num lote ja terminado, dizia "esta pausado" e oferecia um Retomar
     que nao fazia nada - em modo real ainda fazia o operador passar
     pela tela vermelha de confirmacao para coisa nenhuma. */
  function temPendentes(e) {
    var est = e || estado;
    if (!est || !est.itens) return false;
    for (var i = 0; i < est.itens.length; i++) {
      if (est.itens[i].status === 'pendente') return true;
    }
    return false;
  }

  async function iniciar() {
    if (estado.status === 'rodando' || estado.status === 'aguardando') return;
    if (!estado.itens.length) return;
    pedidoParar = false; pedidoPausar = false;
    if (estado.versaoAnterior) {
      /* O operador viu o aviso da troca de versao e decidiu retomar.
         Daqui em diante quem processa e a versao atual. */
      registrar('lote retomado na versao ' + versaoAtual() + ' (tinha comecado na ' +
                estado.versaoAnterior + ')', 'aviso');
      estado.versaoScript = versaoAtual();
      estado.versaoAnterior = null;
    }
    estado.status = 'rodando';
    registrar('execucao iniciada em modo ' + (estado.modo === 'real' ? 'REAL' : 'SIMULACAO'));
    notificar();
    try {
      await laco();
    } catch (e) {
      registrar('execucao interrompida: ' + e.message, 'erro');
    }
    if (estado.status === 'rodando') {
      estado.status = estado.indice >= estado.itens.length ? 'concluido' : 'pausado';
    }
    salvar(); notificar();
  }

  function pausar() { pedidoPausar = true; registrar('pausa solicitada'); }
  function parar() {
    pedidoParar = true; destravarPasso(); responder('abandonar');
    registrar('parada solicitada', 'aviso');
  }
  function pularAtual() { pedidoPular = true; destravarPasso(); responder('abandonar'); }

  /* Resposta do operador a uma pergunta do motor (ver perguntarAoOperador) */
  function responder(escolha) {
    if (!resolverPergunta) return;
    var r = resolverPergunta;
    resolverPergunta = null;
    r(escolha === 'seguir' ? 'seguir' : 'abandonar');
  }

  function liberarPasso() { destravarPasso(); }
  function destravarPasso() { if (resolverPasso) { var r = resolverPasso; resolverPasso = null; r(); } }

  function esperarLiberacao() {
    if (!estado.passoAPasso) return Promise.resolve();
    return new Promise(function (r) { resolverPasso = r; });
  }

  /* ----------------------------------------------------------------
   * Laco principal
   * ---------------------------------------------------------------- */
  async function laco() {
    while (estado.indice < estado.itens.length) {
      if (pedidoParar) { estado.status = 'pausado'; return; }
      if (pedidoPausar) { pedidoPausar = false; estado.status = 'pausado'; registrar('pausado'); notificar(); return; }

      var item = estado.itens[estado.indice];
      if (item.status !== 'pendente') { estado.indice++; continue; }

      pedidoPular = false;
      item.status = 'rodando';
      item.iniciadoEm = new Date().toISOString();
      notificar();

      try {
        await executarItem(item);
        if (item.status === 'rodando') item.status = (estado.modo === 'real' ? 'ok' : 'simulado');
      } catch (e) {
        var codigo = (e && e.codigo) || '';
        var parou = codigo === 'INTERROMPIDO' || codigo === 'PRESO_EM_TELA';

        /* Depois do Confirma o lancamento JA esta na folha. Qualquer
           falha daqui para a frente e das telas seguintes, nao do
           lancamento: devolver o item a fila faria o lote relancar o que
           ja existe, e marca-lo como nao lancado mandaria o operador
           relancar na mao. A unica excecao e o sistema ter criticado
           DEPOIS do Confirma - ai ninguem sabe o que ficou gravado, e
           isso tem de aparecer como erro para conferencia manual. */
        if (item.concluido && codigo !== 'CRITICA_APOS_CONFIRMAR') {
          item.status = estado.modo === 'real' ? 'ok' : 'simulado';
          item.mensagem = (item.mensagem || 'confirmado') +
            ' | o lote parou nas telas seguintes: ' + ((e && e.message) || String(e));
          registrar('item ' + item.ordem + ': o Confirma ja tinha sido enviado, entao ele NAO ' +
                    'volta para a fila - seria relancar o que ja esta na folha', 'aviso');

        } else if (item.confirmaEnviado) {
          /* O Confirma saiu, mas a resposta nunca chegou: o operador
             parou, a sessao caiu, ou o SIAPE demorou demais. Ninguem
             sabe se gravou. Nao volta para a fila (relancaria uma
             possivel duplicata) nem passa por gravado (mentiria no
             relatorio): sai como erro pedindo conferencia na mao. */
          item.status = 'erro';
          item.mensagem = 'o Confirma foi enviado e a resposta nao chegou (' +
            ((e && e.message) || String(e)) + '). CONFIRA ESTE LANCAMENTO NO eSIAPE ' +
            'antes de relancar.';
          item.criticaDoSistema = (e && e.detalhe) || '';
          registrar('item ' + item.ordem + ': Confirma enviado sem resposta; fica para ' +
                    'conferencia manual e NAO volta para a fila', 'erro');

        } else if (parou) {
          /* Antes do Confirma nada foi gravado: volta para a fila e sera
             refeito do zero quando o operador retomar. */
          item.status = 'pendente';
          if (codigo === 'PRESO_EM_TELA') registrar(e.message, 'erro');
          estado.status = 'pausado';
          salvar(); notificar();
          return;
        } else if (codigo === 'PULADO') {
          item.status = 'pulado';
          item.mensagem = 'pulado pelo operador';
        } else {
          item.status = 'erro';
          item.mensagem = (e && e.message) || String(e);
          item.criticaDoSistema = (e && e.detalhe) || '';
        }

        if ((item.concluido || item.confirmaEnviado) && parou) {
          item.concluidoEm = new Date().toISOString();
          estado.indice++;
          estado.status = 'pausado';
          salvar(); notificar();
          return;
        }
      }

      item.concluidoEm = new Date().toISOString();
      registrar('item ' + item.ordem + ' (' + item.dados.matricula + ' rubrica ' +
                item.dados.codigoRubrica + '/' + item.dados.sequencia + '): ' + item.status +
                (item.mensagem ? ' - ' + item.mensagem : ''),
                item.status === 'erro' ? 'erro' : 'info');

      estado.indice++;
      salvar(); notificar();

      // devolve o sistema a um estado conhecido antes do proximo item -
      // a menos que a tela onde ele parou ja sirva para o proximo, que
      // e o caso de outra rubrica do mesmo servidor
      if (estado.indice < estado.itens.length && !pedidoParar) {
        var proximo = estado.itens[estado.indice];
        var ondeParou = CIS.telaAtual();
        var aproveita = item.status !== 'erro' && proximo && ondeParou &&
                        podeAproveitarTela(ondeParou, proximo);
        if (!aproveita) {
          /* Sem conseguir voltar, os itens seguintes falhariam um a um
             contra a mesma tela. Melhor parar e dizer o que fazer. */
          try { await voltarParaPesquisa(item.concluido || item.confirmaEnviado); }
          catch (e) {
            registrar('nao consegui voltar a tela de pesquisa: ' + e.message, 'erro');
            registrar('lote PAUSADO em ' + (estado.indice) + '/' + estado.itens.length +
                      '. Deixe o eSIAPE na tela inicial do FPATMOVFIN e clique em Retomar.', 'erro');
            estado.status = 'pausado';
            salvar(); notificar();
            return;
          }
        }
        await CIS.dormir(estado.pausaEntreItensMs);
      }
    }
    estado.status = 'concluido';
    registrar('lote concluido');
  }

  /* ----------------------------------------------------------------
   * Execucao de um item
   * ---------------------------------------------------------------- */
  async function executarItem(item) {
    var visitas = {};
    var passos = 0;

    /* Rascunho da TENTATIVA, nao do item. Um item interrompido no meio
       volta para a fila e e refeito do zero contra uma tela nova e
       vazia; se estas marcas sobrevivessem, o motor acharia que ja
       tinha preenchido o grid e mandaria confirmar em branco. */
    delete item._gridPreenchido;
    delete item._tentativasGrid;

    var tela = CIS.telaAtual();
    if (!tela) throw CIS.ErroMotor('nenhuma tela do eSIAPE encontrada na pagina', 'SEM_TELA');

    /* Depois de gravar, o eSIAPE nao volta para a pesquisa: fica na
       tela de rubrica do MESMO servidor. Se o proximo lancamento e
       dele, aproveitamos - sao quatro idas ao servidor a menos. */
    if (tela.codigo !== 'X54100FP') {
      if (podeAproveitarTela(tela, item)) {
        item.encadeado = true;
        registrar('item ' + item.ordem + ': aproveitando a tela de rubrica do servidor ' +
                  item.dados.matricula + ' (sem repetir a pesquisa)');
      } else {
        /* A tela em que estamos e heranca do item ANTERIOR. Se ele ja
           tinha confirmado, sair dela por um botao que avanca e
           inofensivo - e as vezes o unico jeito, porque o comprovante
           so oferece ENTER. */
        var anterior = estado.itens[estado.indice - 1];
        tela = await voltarParaPesquisa(!!(anterior && (anterior.concluido || anterior.confirmaEnviado)));
      }
    }

    // a critica do item anterior ainda esta no balao: zera antes de
    // comecar, senao este item seria reprovado pelo erro do outro
    CIS.marcarMensagemVista(tela);

    while (passos++ < MAX_PASSOS_POR_ITEM) {
      /* Parar e pular so valem ANTES do Confirma. Depois dele o
         lancamento ja esta na folha, e sair no meio deixaria o item na
         fila para ser relancado. O que falta a essa altura sao as telas
         de comprovante, que levam um round-trip e terminam sozinhas. */
      if (!item.concluido) {
        if (pedidoParar) throw CIS.ErroMotor('interrompido pelo operador', 'INTERROMPIDO');
        if (pedidoPular) throw CIS.ErroMotor('pulado pelo operador', 'PULADO');
      }

      tela = CIS.telaAtual();
      if (!tela) { await CIS.dormir(200); continue; }

      if (item.telas[item.telas.length - 1] !== tela.codigo) item.telas.push(tela.codigo);

      visitas[tela.codigo] = (visitas[tela.codigo] || 0) + 1;
      if (visitas[tela.codigo] > MAX_VISITAS_POR_TELA) {
        /* Segunda rede da deteccao de critica. Se a tela nao avanca e ha
           uma mensagem nela, essa mensagem E o motivo - mesmo que o
           pareceCritica nao tenha reconhecido o texto. Sem isto o
           operador lia "o sistema ficou preso" quando o SIAPE tinha
           dito, por exemplo, "(0467) RUBRICA DESATIVADA". */
        var oQueDiz = CIS.mensagem(tela, true) || CIS.mensagem(tela);
        if (oQueDiz) {
          throw CIS.ErroMotor('o eSIAPE recusou na tela ' + rotulo(tela) + ': ' + oQueDiz,
                              'CRITICA', oQueDiz);
        }
        throw CIS.ErroMotor('o sistema ficou preso na tela ' + rotulo(tela) +
                            ' e nao avancou, sem dizer por que', 'SEM_AVANCO', '');
      }

      var msg = CIS.mensagemNova(tela);
      var tratador = TRATADORES[tela.codigo];

      /* ---- (a) depois da confirmacao enviada ----
         Nada aqui ainda pode mudar o que foi gravado; o que vier e
         consequencia. Uma critica nesta altura nao significa que nada
         foi gravado - significa que ninguem sabe, e por isso o item vai
         para o relatorio com o texto literal e um pedido de conferencia
         na mao, em vez de ser relancado. */
      if (item.concluido) {
        if (CIS.pareceCritica(msg)) {
          throw CIS.ErroMotor('a confirmacao foi enviada, mas o sistema respondeu com uma critica. ' +
                              'CONFIRA ESTE LANCAMENTO NO eSIAPE antes de relancar.',
                              'CRITICA_APOS_CONFIRMAR', msg);
        }
        /* So tela FORA do contrato e dispensada apertando botao.
           Numa tela conhecida o motor sabe o que cada botao faz - e
           varias delas tem um botao de AVANCAR que dispensarAviso
           escolheria, porque ele prefere seguir. Em simulacao isso
           chegaria a confirmar de verdade o que acabou de ser recusado;
           em modo real, a gravar a mesma rubrica outra vez. Numa tela
           conhecida o item termina aqui, e quem recua e a volta para a
           pesquisa entre um item e outro, que so usa botao de recuo. */
        if (tratador || tela.codigo === 'X54100FP' || tela.codigo === 'X54120KW') {
          item.telaFinal = tela.codigo;
          return;
        }
        if (!(await dispensarAviso(tela, item))) {
          item.telaFinal = tela.codigo;
          return;
        }
        continue;
      }

      /* ---- (b) tela que o contrato nao conhece ----
         Antes de confirmar, uma tela fora do contrato e quase sempre um
         aviso intercalado que o SIAPE mostra so em certos casos. Nao da
         para prever o texto de cada um, entao o motor para e pergunta em
         vez de reprovar o item. */
      if (!tratador) {
        /* A tela acabou de abrir. Esperar ANTES de decidir: era aqui
           que o aviso conhecido passava batido, por ser avaliado
           enquanto a mensagem dele ainda nao tinha sido renderizada. */
        var assentada = await assentarTela(tela, msg);
        tela = assentada.tela;
        msg = assentada.msg;

        /* Aviso conhecido, que nao decide nada: o motor passa sozinho.
           So antes do Confirma - depois dele o caminho e outro - e so
           enquanto o aviso nao se repetir alem do esperado. */
        var aviso = avisoAutomatico(tela, msg);
        if (aviso && !item.concluido && !item.confirmaEnviado) {
          item._avisosPassados = (item._avisosPassados || 0) + 1;
          if (item._avisosPassados <= MAX_AVISOS_POR_ITEM && await passarAviso(tela, item, msg, aviso)) {
            continue;
          }
          registrar('item ' + item.ordem + ': o aviso "' + tela.codigo + '" nao saiu sozinho; ' +
                    'passando a decisao para o operador', 'aviso');
        }

        if (tela.foraDoFluxo) {
          throw CIS.ErroMotor('o sistema saiu do FPATMOVFIN e foi para "' + tela.foraDoFluxo +
                              '". Verifique se a sessao continua ativa.', 'FORA_DO_FLUXO', msg);
        }
        await perguntarAoOperador(tela, item, msg, 'o eSIAPE mostrou uma tela que nao esta no contrato (' +
                                  tela.codigo + ')', assentada.eventos);
        continue;
      }

      /* ---- (c) mensagem do sistema numa tela conhecida ----
         Recusa (ja existe lancamento, falta autorizacao, campo invalido)
         reprova o item e o lote segue. Pedido de confirmacao para o lote
         e pergunta ao operador - mas nunca nas duas telas cuja funcao JA
         e confirmar, senao o motor perguntaria em todo lancamento. */
      if (!TELAS_QUE_JA_CONFIRMAM[tela.codigo] && CIS.pareceConfirmacao(msg)) {
        await perguntarAoOperador(tela, item, msg, 'o sistema pediu uma confirmacao a mais');
        continue;
      }
      if (CIS.pareceCritica(msg) && tela.codigo !== 'D54120ZN') {
        throw CIS.ErroMotor('critica do sistema na tela ' + rotulo(tela), 'CRITICA', msg);
      }

      await esperarLiberacao();
      await tratador(tela, item);
    }

    throw CIS.ErroMotor('excedeu ' + MAX_PASSOS_POR_ITEM + ' passos sem concluir', 'EXCESSO_PASSOS');
  }

  function rotulo(tela) {
    return (tela.contrato && tela.contrato.nome) || tela.foraDoFluxo || tela.codigo;
  }

  /* A tela onde o lancamento anterior deixou o sistema serve para este
     item? So se for a tela de rubrica E o servidor for o mesmo - a
     conferencia de matricula continua valendo, nao e atalho cego. */
  function podeAproveitarTela(tela, item) {
    if (estado.sempreVoltarAoInicio) return false;
    if (tela.codigo !== 'X54120KW') return false;
    try {
      var naTela = CIS.ler(tela, C.X54120KW.leitura.matricula).replace(/\D+/g, '');
      if (!naTela) return false;
      return naTela === String(item.dados.matricula).replace(/\D+/g, '');
    } catch (e) { return false; }
  }

  /* Tela que aparece depois de confirmar e nao esta no contrato: o
     comprovante. Em vez de chutar o nome do botao, pergunta a tela
     quais eventos ela tem e escolhe por preferencia. O que foi achado
     vai para o log - e assim que esta tela entra no contrato depois. */
  var SAIDAS_PREFERIDAS = ['ENTR', 'onClickBtnOk', 'onClickbtnOk', 'onClickBtnConfirma',
                           'onClickBtnSim', 'onClickbtnSim', 'onClickBtnAvanca', 'onClickbtnAvancar',
                           'onClickBtnRetorna', 'onClickbtnRetorno', 'onClickBtnRetornar'];

  async function dispensarAviso(tela, item) {
    var eventos = CIS.eventosDisponiveis(tela);
    var texto = CIS.mensagem(tela);

    item.comprovante = item.comprovante || [];
    item.comprovante.push({ tela: tela.codigo, mensagem: texto, eventos: eventos });
    registrar('item ' + item.ordem + ': tela "' + tela.codigo + '" depois de confirmar' +
              (texto ? ' - ' + texto : '') + ' | eventos: ' + (eventos.join(', ') || 'nenhum'));

    var escolhido = null;
    for (var i = 0; i < SAIDAS_PREFERIDAS.length && !escolhido; i++) {
      if (eventos.indexOf(SAIDAS_PREFERIDAS[i]) >= 0) escolhido = SAIDAS_PREFERIDAS[i];
    }
    if (!escolhido && eventos.length === 1) escolhido = eventos[0];
    if (!escolhido) {
      registrar('item ' + item.ordem + ': nao sei sair da tela "' + tela.codigo +
                '"; o proximo item volta pela transacao', 'aviso');
      return false;
    }

    CIS.marcarMensagemVista(tela);
    await CIS.disparar(tela, escolhido, op());
    return true;
  }

  /* As telas cuja razao de existir e confirmar. Nelas o texto sempre
     pede confirmacao, e quem responde e o contrato (Confirma em modo
     real, Nao confirma em simulacao) - nao o operador, item a item. */
  var TELAS_QUE_JA_CONFIRMAM = { X54100BZ: 1, X54120Q4: 1 };

  /* O motor para o lote e pergunta.
   *
   * Existe para o caso que nao se pode prever: o SIAPE interrompe o
   * lancamento com algo que nao esta no contrato - um aviso de valor
   * elevado, uma tela que aparece so as vezes. Apertar ENTER no escuro
   * seria confirmar em nome do operador algo que ninguem leu; reprovar o
   * item jogaria fora um lancamento que estava a uma tecla do fim.
   *
   * Entao mostra o texto literal, diz qual botao vai acionar, e espera.
   * O lote fica parado - nao perdido: "seguir" continua este mesmo item
   * de onde estava, "abandonar" reprova so ele e passa ao proximo.
   *
   * Tudo o que foi visto (tela, mensagem, eventos encontrados) vai para
   * o item e para o log. E assim que isto deixa de ser pergunta e passa
   * a ser regra no contrato, com evidencia em vez de chute. */
  /* Quantas vezes o mesmo aviso pode ser passado sozinho no mesmo
     lancamento antes de o motor desconfiar e chamar o operador. Dois
     ja e folga: o aviso aparece uma vez. Se ele insiste, alguma coisa
     esta diferente do que conhecemos. */
  var MAX_AVISOS_POR_ITEM = 2;

  /* Depois que o OPERADOR mexe na tela do eSIAPE, nada do que o motor
     digitou esta garantido. Foi o que aconteceu em 02/12/2026: ele
     respondeu "Nao confirma" no proprio sistema, que devolveu a tela de
     valores LIMPA; o motor achava que ja tinha preenchido o grid,
     mandou avancar assim mesmo e levou "Doc. Legal deve ser informado".
     A marca de "ja preenchi" so vale dentro de uma tentativa do motor. */
  function esquecerOQueFoiDigitado(item) {
    delete item._gridPreenchido;
    delete item._tentativasGrid;
  }

  /* O sistema recuou depois da intervencao do operador?

     Se ele ANDOU - esta numa tela adiante da mais longe que este item
     ja alcancou - retomar dali e seguro: o lancamento continua de onde
     estava. Se RECUOU, o operador cancelou, e retomar refaria na marra
     um lancamento que ele acabou de desfazer. Essa e a pior coisa que
     este programa pode fazer, entao na duvida ele nao faz: o item sai
     para conferencia na mao e o lote segue para o proximo. */
  function sistemaRecuou(item, depois) {
    if (!depois) return false;
    var ramo = item.dados.tipoLancamento === 'PARAMETRIZADA' ? 'PARAMETRIZADA' : 'INFORMATIVA';
    var ordem = (CT.ORDEM_FLUXO && CT.ORDEM_FLUXO[ramo]) || [];
    var agora = ordem.indexOf(depois.codigo);
    if (agora < 0) return false;   // tela fora do fluxo: nao da para comparar
    var maisLonge = -1;
    (item.telas || []).forEach(function (t) {
      var p = ordem.indexOf(t);
      if (p > maisLonge) maisLonge = p;
    });
    return maisLonge >= 0 && agora < maisLonge;
  }

  /* Deixa a tela assentar antes de DECIDIR sobre ela.

     Uma tela recem-aberta pode ser lida antes de o frame dela existir:
     zero eventos, zero mensagem, tudo no mesmo milissegundo. Com a
     X54100AA isso aconteceu duas vezes em producao, e da segunda vez
     de um jeito traicoeiro: a espera existia, mas DENTRO de
     perguntarAoOperador - isto e, depois de ja ter decidido perguntar.
     O painel entao mostrava o aviso corretamente ("Valor excedeu ao
     limite...") e mesmo assim parava o lote, porque na hora de decidir
     a mensagem ainda estava vazia e nenhum padrao casa com vazio.

     Quem espera para DESCREVER a tela tambem precisa esperar para
     DECIDIR sobre ela. */
  async function assentarTela(tela, msg) {
    var eventos = CIS.eventosDisponiveis(tela);
    for (var i = 0; i < 4 && !eventos.length && !msg; i++) {
      await CIS.dormir(500);
      if (pedidoParar) break;
      var agora = CIS.telaAtual();
      if (agora && agora.codigo === tela.codigo) tela = agora;
      eventos = CIS.eventosDisponiveis(tela);
      msg = msg || CIS.mensagem(tela);
    }
    return { tela: tela, msg: msg, eventos: eventos };
  }

  /* Esta tela e um aviso conhecido, que so pede ENTER? */
  function avisoAutomatico(tela, msg) {
    var a = CT.AVISOS_AUTOMATICOS && CT.AVISOS_AUTOMATICOS[tela.codigo];
    if (!a) return null;
    var t = String(msg || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase();
    if (!a.mensagem.test(t)) return null;
    return a;
  }

  /* Passa o aviso usando o evento de avancar da tela que continua viva
     atras dele - o caminho ja conferido no HAR. Devolve false quando
     nao da para passar, e ai o operador decide. */
  /* O evento vai na PROPRIA tela do aviso.

     As duas primeiras tentativas dispararam na tela de TRAS, e as duas
     falharam em producao: com o popup aberto, o evento mandado a tela
     de tras nao move o fluxo - ele foi, inclusive, o que abriu o aviso.
     A tela do aviso nao tem botao, mas tem atalho de teclado declarado
     nela, e e esse atalho que o contrato guarda. */
  async function passarAviso(tela, item, msg, aviso) {
    if (!aviso.evento) return false;
    item.avisosDoSistema = item.avisosDoSistema || [];
    item.avisosDoSistema.push({ tela: tela.codigo, nome: aviso.nome, mensagem: msg,
                       passadoCom: aviso.evento + ' na tela ' + tela.codigo,
                       em: new Date().toISOString() });
    registrar('item ' + item.ordem + ': ' + aviso.nome + ' (' + tela.codigo + ') - ' + msg +
              ' | passado automaticamente, nada foi gravado ainda', 'aviso');
    notificar();
    CIS.marcarMensagemVista(tela);
    await CIS.disparar(tela, aviso.evento, op());
    return true;
  }

  async function perguntarAoOperador(tela, item, msg, motivo, eventosJaLidos) {
    /* Quem chama do laco ja esperou a tela assentar e traz os eventos
       lidos; quem chama de dentro de um tratador, nao. */
    var eventos = eventosJaLidos;
    if (!eventos) {
      var assentou = await assentarTela(tela, msg);
      tela = assentou.tela; msg = assentou.msg; eventos = assentou.eventos;
    }

    var sugerido = null;
    var telaDaAcao = tela;
    for (var i = 0; i < SAIDAS_PREFERIDAS.length && !sugerido; i++) {
      if (eventos.indexOf(SAIDAS_PREFERIDAS[i]) >= 0) sugerido = SAIDAS_PREFERIDAS[i];
    }
    if (!sugerido && eventos.length === 1) sugerido = eventos[0];

    /* REMOVIDO em 02/12/2026: a sugestao de acionar a tela DE TRAS.

       Ela dizia ao operador que, num popup sem botao, a acao estava na
       tela de tras - e o motor disparava o "avancar" dela. Isso nasceu
       de uma leitura errada do HAR e nunca funcionou: com um popup
       aberto, o evento mandado a tela de tras nao move o fluxo. No HAR
       de 02/12/2026 esse mesmo evento e o que ABRE o aviso X54100AA, e
       repeti-lo volta so com cISAddons.popupOpening zerado.

       Em producao isso custou tres lotes: o motor disparava, nada
       acontecia, ele perguntava de novo - e so saia dali quando o
       operador apertava ENTER na tela, na mao.

       Sem a sugestao, cai no caminho de baixo: o motor nao dispara
       nada, espera o operador resolver no eSIAPE e confere ONDE o
       sistema ficou. Tela que nao mudou vira "nao resolvido", em vez de
       mais uma pergunta igual.

       Uma tela sem botao PODE ter atalho de teclado declarado nela
       (foi assim que se descobriu o ENTR da X54100AA). Quando se souber
       disso por evidencia, o lugar e o contrato - AVISOS_AUTOMATICOS -,
       nao um palpite aqui. */

    item.perguntas = item.perguntas || [];
    item.perguntas.push({ tela: tela.codigo, motivo: motivo, mensagem: msg,
                          eventos: eventos, sugerido: sugerido, em: new Date().toISOString() });
    registrar('item ' + item.ordem + ': ' + motivo + (msg ? ' - ' + msg : '') +
              ' | eventos na tela: ' + (eventos.join(', ') || 'nenhum'), 'aviso');

    /* Mesmo sem botao reconhecido o lote PARA e pergunta, em vez de
       reprovar o item e sair tropecando. Quem resolve na tela do eSIAPE
       e o operador; o painel so precisa esperar por ele e dizer o que
       esta vendo. Reprovar aqui tirava o painel da frente justamente
       quando ele tinha de explicar o que estava acontecendo. */
    estado.pergunta = {
      itemOrdem: item.ordem,
      matricula: item.dados.matricula,
      nome: item.dados.nome,
      rubrica: item.dados.codigoRubrica + '/' + item.dados.sequencia,
      tela: tela.codigo, motivo: motivo, mensagem: msg,
      sugerido: sugerido, eventos: eventos,
      telaDaAcao: telaDaAcao === tela ? null : telaDaAcao.codigo,
      semBotao: !sugerido,
    };
    estado.status = 'aguardando';
    salvar(); notificar();

    var escolha = await new Promise(function (r) { resolverPergunta = r; });

    estado.pergunta = null;
    estado.status = 'rodando';

    if (pedidoParar) throw CIS.ErroMotor('interrompido pelo operador', 'INTERROMPIDO');
    if (pedidoPular) throw CIS.ErroMotor('pulado pelo operador', 'PULADO');
    if (escolha !== 'seguir') {
      registrar('item ' + item.ordem + ': operador decidiu nao lancar', 'aviso');
      throw CIS.ErroMotor('o operador optou por nao lancar diante da mensagem do sistema na tela "' +
                          tela.codigo + '"', 'ABANDONADO_PELO_OPERADOR', msg);
    }

    if (!sugerido) {
      /* O operador resolveu na propria tela do eSIAPE. O motor nao
         dispara nada: so reconhece onde o sistema ficou e segue dali.

         Se a tela continua a mesma, nada foi resolvido - e voltar ao
         laco so faria o motor perguntar de novo, em circulo. Melhor
         dizer isso e deixar este lancamento para a mao. */
      var depois = CIS.telaAtual();
      if (depois && depois.codigo === tela.codigo) {
        throw CIS.ErroMotor('a tela "' + tela.codigo + '" continua na frente, entao o lancamento ' +
                            'nao foi resolvido. Termine ou cancele no eSIAPE; este item sai na ' +
                            'lista de nao lancados para voce relancar depois.',
                            'TELA_NAO_MUDOU', msg);
      }
      if (sistemaRecuou(item, depois)) {
        throw CIS.ErroMotor('voce resolveu este lancamento no eSIAPE e o sistema voltou para a tela "' +
                            rotulo(depois) + '". O motor nao refaz o que acabou de ser feito na mao: ' +
                            'CONFIRA ESTE LANCAMENTO NO eSIAPE - se ele nao entrou, relance pela ' +
                            'lista dos nao lancados.', 'RESOLVIDO_NA_MAO', msg);
      }

      registrar('item ' + item.ordem + ': operador resolveu na tela do eSIAPE; retomando dali');
      esquecerOQueFoiDigitado(item);
      CIS.marcarMensagemVista(depois || tela);
      notificar();
      return;
    }

    registrar('item ' + item.ordem + ': operador autorizou seguir, acionando ' + sugerido +
              (telaDaAcao === tela ? '' : ' na tela ' + telaDaAcao.codigo));
    /* O operador esteve na tela enquanto o motor esperava; pode ter
       mexido nela. O que o motor digitou antes deixa de valer. */
    esquecerOQueFoiDigitado(item);
    notificar();
    CIS.marcarMensagemVista(tela);
    await CIS.disparar(telaDaAcao, sugerido, op());
  }

  /* Botao que RECUA, entre os que a tela oferece. Nunca um que avance:
     "seguir" numa tela desconhecida pode ser exatamente a confirmacao
     que nao se quer dar. ENTR e onMenuClickBtnIr nao entram aqui. */
  var RECUA = /(retorn|recua|cancel|sair|fecha|nao)/i;

  function saidaQueRecua(tela) {
    var eventos = CIS.eventosDisponiveis(tela);
    /* Retornar antes de Sair: os dois recuam, mas Sair encerra a
       transacao e obriga a entrar nela de novo. */
    for (var i = 0; i < eventos.length; i++) {
      if (/^PF?12$/i.test(eventos[i]) || /(retorn|recua|cancel|nao)/i.test(eventos[i])) return eventos[i];
    }
    for (var j = 0; j < eventos.length; j++) {
      if (/^PF?3$/i.test(eventos[j]) || RECUA.test(eventos[j])) return eventos[j];
    }
    return null;
  }

  /* So e chamado depois do Confirma, quando nenhum clique pode mais
     gravar nada. Serve para sair de um comprovante que so tem ENTER. */
  function saidaQueSegue(tela) {
    var eventos = CIS.eventosDisponiveis(tela);
    for (var i = 0; i < SAIDAS_PREFERIDAS.length; i++) {
      if (eventos.indexOf(SAIDAS_PREFERIDAS[i]) >= 0) return SAIDAS_PREFERIDAS[i];
    }
    return null;
  }

  /* REMOVIDA em 02/12/2026: telaDoContratoViva, que devolvia a tela do
     contrato viva ATRAS de um popup para o motor acionar os botoes
     dela.

     A premissa estava errada. O eSIAPE empilha frames e a tela de tras
     continua existindo, mas com um popup aberto o evento mandado a ela
     NAO move o fluxo - no HAR de 02/12/2026 ele volta so com
     cISAddons.popupOpening zerado. Era daqui que saia o "jeito" de
     dispensar o aviso de valor, e ele nunca funcionou em producao.

     Nao traga de volta sem evidencia de que o eSIAPE aceita: o caminho
     certo para um popup e a acao DELE - botao, ou atalho de teclado
     declarado na propria pagina, registrado em AVISOS_AUTOMATICOS. */

  function op(timeoutMs) { return { timeout: timeoutMs || 30000, abortado: abortado }; }

  /* ----------------------------------------------------------------
   * Tratadores por tela
   * ---------------------------------------------------------------- */
  var TRATADORES = {

    /* Tela 1 - pesquisa pelo numero da matricula SIAPE */
    X54100FP: async function (tela, item) {
      var campos = C.X54100FP.campos;
      // limpa os demais criterios para nao herdar pesquisa anterior
      [campos.matriculaSiapecad, campos.nome, campos.cpf, campos.identUnica].forEach(function (p) {
        CIS.preencher(tela, p, '');
      });
      CIS.preencher(tela, campos.matriculaSiape, item.dados.matricula);
      await CIS.disparar(tela, C.X54100FP.eventos.pesquisar, op());
    },

    /* Tela 1b - relacao de servidores. So aparece quando a pesquisa
       devolve lista. Escolhemos a linha cuja matricula bate; se nao der
       para identificar, paramos em vez de chutar um servidor. */
    X54110NX: async function (tela, item) {
      var grid = C.X54110NX.grid;
      var total = parseInt(CIS.ler(tela, grid.contagem) || '0', 10);
      var alvo = localizarLinhaDoServidor(tela, item.dados.matricula, total);
      if (alvo < 0) {
        throw CIS.ErroMotor('servidor nao localizado na relacao devolvida pela pesquisa',
                            'SERVIDOR_NAO_ENCONTRADO', CIS.mensagem(tela));
      }
      CIS.escreverVarias(tela, grid.propsSelecao(alvo));
      await CIS.disparar(tela, C.X54110NX.eventos.selecionarLinha, op());
    },

    /* Tela 2 - dados da rubrica.
       Cada combo e o checkbox tem round-trip proprio: o Natural usa
       esses eventos para carregar dominio e validar. Nao da para so
       escrever as propriedades e clicar em Avancar. */
    X54120KW: async function (tela, item) {
      var d = item.dados, f = C.X54120KW.campos, e = C.X54120KW.eventos;

      conferirServidor(tela, item);

      CIS.preencher(tela, f.rendimentoDesconto, d.rendimentoDesconto);
      tela = await CIS.disparar(tela, e.aoMudarRD, op());
      barrarCritica(tela, 'ao informar Rendimento/Desconto');

      CIS.preencher(tela, f.operacao, d.operacao);
      tela = await CIS.disparar(tela, e.aoMudarOperacao, op());
      barrarCritica(tela, 'ao informar a Operacao');

      CIS.preencher(tela, f.codigoRubrica, d.codigoRubrica);
      CIS.preencher(tela, f.sequencia, d.sequencia);

      if (d.tipoLancamento === 'PARAMETRIZADA') {
        CIS.preencher(tela, f.parametrizada, 'true');
        tela = await CIS.disparar(tela, e.aoMarcarParametrizada, op());
      } else {
        CIS.preencher(tela, f.valorInformado, 'true');
        tela = await CIS.disparar(tela, e.aoMarcarValorInformado, op());
      }
      barrarCritica(tela, 'ao informar codigo, sequencia e tipo da rubrica');

      await CIS.disparar(tela, e.avancar, op());
    },

    /* Tela 3 - grid de periodos, documento legal e justificativa.
       O grid aceita ate 12 periodos, todos da MESMA rubrica informada
       na tela 2 (o sistema critica rubrica diferente).
       O valor exige centavos: "100" e recusado pelo eSIAPE. planilha.js
       ja emite sempre 2 casas, entao o motor nao precisa tratar isso -
       mas o clone critica, para flagrar se um dia deixar de emitir. */
    D54120ZN: async function (tela, item) {
      var d = item.dados, g = C.D54120ZN.grid;

      if (!item._gridPreenchido) {
        if (d.periodos.length > g.linhas) {
          throw CIS.ErroMotor('o lancamento tem ' + d.periodos.length + ' periodos e o grid aceita ' +
                              g.linhas, 'GRID_CHEIO');
        }
        d.periodos.forEach(function (p, i) {
          var cel = g.item(i);
          CIS.preencher(tela, cel.rubrica, d.codigoRubrica);
          CIS.preencher(tela, cel.diaInicio, p.inicio.dd);
          CIS.preencher(tela, cel.mesInicio, p.inicio.mm);
          CIS.preencher(tela, cel.anoInicio, p.inicio.aaaa);
          CIS.preencher(tela, cel.diaFim, p.fim.dd);
          CIS.preencher(tela, cel.mesFim, p.fim.mm);
          CIS.preencher(tela, cel.anoFim, p.fim.aaaa);
          CIS.preencher(tela, cel.valor, p.valor);
        });
        CIS.preencher(tela, C.D54120ZN.campos.docLegal, d.docLegal || '');
        d.justificativa.forEach(function (linha, i) {
          if (i < C.D54120ZN.justificativa.linhas) CIS.preencher(tela, C.D54120ZN.justificativa.item(i), linha);
        });
        item._gridPreenchido = true;
        item._tentativasGrid = 0;
      }

      item._tentativasGrid = (item._tentativasGrid || 0) + 1;
      var depois = await CIS.disparar(tela, C.D54120ZN.eventos.confirmar, op());

      // continuou na mesma tela: normalizacao de valor (esperado) ou critica
      if (depois && depois.codigo === 'D54120ZN') {
        var msg = CIS.mensagemNova(depois);
        /* Valor elevado, se o aviso vier aqui: pergunta e devolve o
           controle ao laco, que reentra sem repreencher o grid. */
        if (CIS.pareceConfirmacao(msg)) {
          await perguntarAoOperador(depois, item, msg, 'o sistema pediu uma confirmacao nos valores');
          return;
        }
        if (CIS.pareceCritica(msg)) {
          throw CIS.ErroMotor('critica do sistema ao informar os valores', 'CRITICA', msg);
        }
        if (item._tentativasGrid >= 3) {
          /* Mesma rede: a mensagem que estiver na tela e o motivo. */
          var diz = msg || CIS.mensagem(depois, true) || CIS.mensagem(depois);
          if (diz) {
            throw CIS.ErroMotor('o eSIAPE recusou os valores: ' + diz, 'CRITICA', diz);
          }
          throw CIS.ErroMotor('a tela de valores nao avancou apos 3 tentativas, sem dizer por que',
                              'SEM_AVANCO', '');
        }
      }
    },

    /* Tela 4 - resumo.
       O eSIAPE pergunta aqui a que mes o lancamento se refere, mesmo
       quando ha varios periodos. A regra combinada com o RH e usar o
       MAIS ANTIGO: janeiro e fevereiro viram janeiro.

       Prazo e valor ficam como o sistema calculou - o motor so os le,
       porque sao a evidencia de que ele entendeu o que foi informado. */
    X54120UR: async function (tela, item) {
      var l = C.X54120UR.leitura, f = C.X54120UR.campos;

      /* Ultima tela antes do Confirma, e ela mostra matricula e nome.
         Era lida so para a evidencia; conferir aqui custa nada e pega
         qualquer desvio que tenha acontecido depois da tela 2. */
      conferirServidor(tela, item, l);

      var mesAnoDoSistema = CIS.ler(tela, f.mesAnoReferencia);
      if (item.dados.mesAnoReferencia) {
        CIS.preencher(tela, f.mesAnoReferencia, item.dados.mesAnoReferencia);
      }

      item.evidencia = {
        mesAnoQueOSistemaTrouxe: mesAnoDoSistema,
        mesAnoInformado: item.dados.mesAnoReferencia,
        matricula: CIS.ler(tela, l.matricula),
        nome: CIS.ler(tela, l.nome),
        rendimentoDesconto: CIS.ler(tela, l.rendimentoDesconto),
        descricaoRD: CIS.ler(tela, l.descricaoRD),
        operacao: CIS.ler(tela, l.operacao),
        descricaoOperacao: CIS.ler(tela, l.descricaoOperacao),
        codigoRubrica: CIS.ler(tela, l.codigoRubrica),
        descricaoRubrica: CIS.ler(tela, l.descricaoRubrica),
        sequencia: CIS.ler(tela, l.sequencia),
        sequenciasUtilizadas: CIS.ler(tela, l.sequenciasUtilizadas),
        prazo: CIS.ler(tela, f.prazo),
        mesAnoReferencia: CIS.ler(tela, f.mesAnoReferencia),
        valor: CIS.ler(tela, f.valor),
        lidoEm: new Date().toISOString(),
      };
      conferirResumo(item);
      await CIS.disparar(tela, C.X54120UR.eventos.avancar, op());
    },

    /* ---------- ramo parametrizado ----------
       Tela 3P - parametrizacao da rubrica.

       Nao ha grid: o lancamento tem um periodo so, e prazo, mes/ano e
       valor vao direto. No HAR de referencia o operador enviou apenas
       mes/ano, valor e assunto de calculo - o prazo ja vinha preenchido
       e foi aceito como estava. O motor faz igual: so mexe no prazo se
       a planilha trouxer a coluna.

       Os demais campos variam conforme o assunto de calculo; o motor
       preenche somente o que a planilha informou. */
    X54120K4: async function (tela, item) {
      var f = C.X54120K4.campos, d = item.dados;
      var par = d.parametrizacao || {};

      item.rotuloPontoMinimo = CIS.ler(tela, C.X54120K4.leitura.rotuloPontoMinimo);
      var prazoDoSistema = CIS.ler(tela, f.prazo);

      if (d.mesAnoReferencia) CIS.preencher(tela, f.mesAnoReferencia, d.mesAnoReferencia);
      CIS.preencher(tela, f.valor, d.periodos[0].valor);
      if (par.prazo) CIS.preencher(tela, f.prazo, par.prazo.padStart(3, '0'));

      preencherSePreenchido(tela, f.assuntoCalculo, par.assuntoCalculo);
      preencherSePreenchido(tela, f.percentual, par.percentual);
      preencherSePreenchido(tela, f.fracaoNumerador, par.fracaoNumerador);
      preencherSePreenchido(tela, f.fracaoDenominador, par.fracaoDenominador);
      preencherSePreenchido(tela, f.simboloCalcPensao, par.simboloCalcPensao);
      preencherSePreenchido(tela, f.montanteDivida, par.montanteDivida);
      preencherSePreenchido(tela, f.pontoMinimo, par.pontoMinimo);
      preencherSePreenchido(tela, f.sistemaSalarial, par.sistemaSalarial);
      preencherSePreenchido(tela, f.nivelSalarial, par.nivelSalarial);

      (par.rubricasParaCalculo || []).forEach(function (codigo, i) {
        if (i < C.X54120K4.rubricasParaCalculo.length) {
          CIS.preencher(tela, C.X54120K4.rubricasParaCalculo[i], codigo);
        }
      });

      item.evidencia = Object.assign(item.evidencia || {}, {
        prazoQueOSistemaTrouxe: prazoDoSistema,
        prazoInformado: par.prazo || '(mantido o do sistema)',
        mesAnoInformado: d.mesAnoReferencia,
        rotuloPontoMinimo: item.rotuloPontoMinimo,
        descricaoRubrica: CIS.ler(tela, C.X54120K4.leitura.descricaoRubrica),
        sequenciasUtilizadas: CIS.ler(tela, C.X54120K4.leitura.sequenciasUtilizadas),
      });

      conferirServidor(tela, item, C.X54120K4.leitura);
      await CIS.disparar(tela, C.X54120K4.eventos.confirmar, op());
    },

    /* Tela 4P - documento legal e justificativa, em tela propria. */
    X54120Q2: async function (tela, item) {
      var d = item.dados;
      CIS.preencher(tela, C.X54120Q2.campos.docLegal, d.docLegal || '');
      d.justificativa.forEach(function (linha, i) {
        if (i < C.X54120Q2.justificativa.linhas) {
          CIS.preencher(tela, C.X54120Q2.justificativa.item(i), linha);
        }
      });
      await CIS.disparar(tela, C.X54120Q2.eventos.confirmar, op());
    },

    /* Tela 5P - confirmacao do parametrizado.
       Aqui nao ha popup: os botoes ficam na propria tela e tem nomes de
       evento proprios. A simulacao responde "Nao confirma", igual ao
       ramo informativo. */
    X54120Q4: async function (tela, item) {
      var e = C.X54120Q4.eventos;
      /* Ultima tela antes de gravar no ramo parametrizado: mesma
         conferencia de matricula que o informativo faz no resumo. */
      conferirServidor(tela, item, C.X54120Q4.leitura);

      item.evidencia = Object.assign(item.evidencia || {}, {
        docLegalNaConfirmacao: CIS.ler(tela, C.X54120Q4.leitura.docLegal),
        lidoEm: new Date().toISOString(),
      });
      var real = estado.modo === 'real';
      /* O Confirma e irreversivel: a marca TEM de ser feita antes de
         enviar. Se o operador parar, ou a resposta demorar, a excecao
         sobe de dentro do await e a linha depois dele nunca roda - e o
         item voltaria para a fila para ser lancado de novo. */
      if (real) item.confirmaEnviado = true;
      await CIS.disparar(tela, real ? e.confirma : e.naoConfirma, op());
      item.concluido = true;
      item.mensagem = real ? 'inclusao parametrizada confirmada'
                           : 'simulado: respondido "Nao confirma", nada foi gravado';
    },

    /* Tela 5 - popup de confirmacao.
       Em SIMULACAO clicamos em "Nao confirma": o fluxo inteiro foi
       exercitado, inclusive as validacoes do servidor, e nada foi
       gravado. E o teste mais fiel possivel sem gravar. */
    X54100BZ: async function (tela, item) {
      var e = C.X54100BZ.eventos;
      item.textoConfirmacao = CIS.ler(tela, C.X54100BZ.leitura.mensagem);
      var real = estado.modo === 'real';
      /* O Confirma e irreversivel: a marca TEM de ser feita antes de
         enviar. Se o operador parar, ou a resposta demorar, a excecao
         sobe de dentro do await e a linha depois dele nunca roda - e o
         item voltaria para a fila para ser lancado de novo. */
      if (real) item.confirmaEnviado = true;
      await CIS.disparar(tela, real ? e.confirma : e.naoConfirma, op());
      item.concluido = true;
      item.mensagem = real ? 'inclusao confirmada' : 'simulado: respondido "Nao confirma", nada foi gravado';
    },
  };

  /* ----------------------------------------------------------------
   * Auxiliares
   * ---------------------------------------------------------------- */

  /* So escreve o que a planilha informou. Campo em branco fica como o
     sistema deixou - cada assunto de calculo usa um subconjunto. */
  function preencherSePreenchido(tela, propriedade, valor) {
    if (valor !== undefined && valor !== null && String(valor).trim() !== '') {
      CIS.preencher(tela, propriedade, String(valor).trim());
    }
  }

  function barrarCritica(tela, contexto) {
    var msg = CIS.mensagemNova(tela);
    if (CIS.pareceCritica(msg)) throw CIS.ErroMotor('critica do sistema ' + contexto, 'CRITICA', msg);
  }

  /* Procura na relacao a linha cuja matricula bate com a do item. As
     celulas do grid sao renderizadas pelo modelo, entao varremos o DOM
     do grid em vez de propriedades fixas. */
  function localizarLinhaDoServidor(tela, matricula, total) {
    var alvo = String(parseInt(matricula, 10));
    var linhas;
    try {
      linhas = tela.documento.querySelectorAll('[data-testtoolid^="w_grid_dados.dspIts["], tr');
    } catch (e) { linhas = []; }

    // caminho 1: propriedades indexadas do modelo
    for (var i = 0; i < (total || 0); i++) {
      var candidatos = ['w_grid_dados.items[' + i + '].w_matricula',
                        'w_grid_dados.items[' + i + '].w_ax_matricula',
                        'w_grid_dados.dspIts[' + i + '].w_matricula'];
      for (var k = 0; k < candidatos.length; k++) {
        var v = CIS.ler(tela, candidatos[k]);
        if (v && String(parseInt(v, 10)) === alvo) return i;
      }
    }

    // caminho 2: texto das linhas renderizadas
    for (var j = 0; j < linhas.length; j++) {
      var txt = (linhas[j].textContent || '').replace(/\D+/g, ' ');
      if (txt.split(/\s+/).some(function (n) { return n && String(parseInt(n, 10)) === alvo; })) {
        var idx = indiceDaLinha(linhas[j]);
        if (idx >= 0) return idx;
      }
    }

    // caminho 3: relacao com uma unica linha
    if (total === 1) return 0;
    return -1;
  }

  function indiceDaLinha(el) {
    var no = el;
    for (var d = 0; d < 6 && no; d++, no = no.parentElement) {
      var filhos = no.querySelectorAll ? no.querySelectorAll('[data-testtoolid*="items["]') : [];
      for (var i = 0; i < filhos.length; i++) {
        var m = (filhos[i].getAttribute('data-testtoolid') || '').match(/items\[(\d+)\]/);
        if (m) return parseInt(m[1], 10);
      }
    }
    return -1;
  }

  /* Confere que o servidor na tela e mesmo o do item. Protege contra o
     pior erro possivel: lancar o valor de um servidor em outro. */
  function conferirServidor(tela, item, leitura) {
    leitura = leitura || C.X54120KW.leitura;
    var naTela = CIS.ler(tela, leitura.matricula).replace(/\D+/g, '');
    var esperada = item.dados.matricula.replace(/\D+/g, '');

    /* Falha FECHADO. CIS.ler engole qualquer excecao e devolve '', entao
       uma propriedade renomeada numa versao nova do eSIAPE faria esta
       conferencia - a unica que impede lancar o valor de um servidor na
       matricula de outro - ser pulada em silencio. */
    if (!naTela) {
      throw CIS.ErroMotor('nao consegui ler a matricula na tela ' + rotulo(tela) +
                          ' para conferir se e mesmo o servidor ' + esperada +
                          '. Lote interrompido por seguranca.', 'SERVIDOR_NAO_CONFERIVEL');
    }
    if (String(parseInt(naTela, 10)) !== String(parseInt(esperada, 10))) {
      throw CIS.ErroMotor('a tela esta no servidor ' + naTela + ' e o lancamento e do ' + esperada +
                          '. Lote interrompido por seguranca.', 'SERVIDOR_DIVERGENTE');
    }
    item.nomeNoSistema = CIS.ler(tela, leitura.nome);
    item.situacaoNoSistema = CIS.ler(tela, leitura.situacao);
  }

  /* Confere o resumo contra o que a planilha pediu. Divergencia aqui
     nao interrompe: fica registrada como aviso na evidencia, porque o
     sistema legitimamente reformata valor e calcula prazo. */
  function conferirResumo(item) {
    var e = item.evidencia, d = item.dados, avisos = [];
    if (e.codigoRubrica && e.codigoRubrica.replace(/\D+/g, '') !== d.codigoRubrica.replace(/^0+/, '').padStart(1, '')) {
      if (parseInt(e.codigoRubrica, 10) !== parseInt(d.codigoRubrica, 10)) {
        avisos.push('rubrica no resumo (' + e.codigoRubrica + ') difere da planilha (' + d.codigoRubrica + ')');
      }
    }
    if (e.sequencia && parseInt(e.sequencia, 10) !== parseInt(d.sequencia, 10)) {
      avisos.push('sequencia no resumo (' + e.sequencia + ') difere da planilha (' + d.sequencia + ')');
    }
    if (d.periodos.length === 1 && e.valor) {
      var naTela = parseFloat(e.valor.replace(/\./g, '').replace(',', '.'));
      if (isFinite(naTela) && Math.abs(naTela - d.periodos[0].valorNumero) > 0.005) {
        avisos.push('valor no resumo (' + e.valor + ') difere da planilha (' + d.periodos[0].valor + ')');
      }
    }
    e.avisos = avisos;
  }

  /* Volta a transacao a um estado conhecido entre um item e outro.
   *
   * Nada e gravado no SIAPE antes do "Confirma" do popup, entao
   * abandonar um lancamento pela metade e seguro - e e exatamente o que
   * precisa acontecer quando um item deu critica no meio do caminho.
   *
   * Dois caminhos, nesta ordem:
   *   1. caixa de transacao do topo (FPATMOVFIN + Ir). Funciona de
   *      qualquer tela e tem destino conhecido.
   *   2. RETORNAR da propria tela, repetidamente. Serve de plano B caso
   *      a caixa de transacao se recuse a sair de um formulario a meio
   *      preenchimento.
   */
  /* jaConfirmou: o lancamento que acabou de sair ja tinha enviado o
     Confirma. Nesse caso nada mais pode ser gravado por um clique, e
     apertar "seguir" para sair de um comprovante e inofensivo - sem
     isso o lote ficava parado numa tela de aviso que so tem ENTER. */
  async function voltarParaPesquisa(jaConfirmou) {
    var tela = CIS.telaAtual();
    if (!tela) throw CIS.ErroMotor('nenhuma tela do eSIAPE encontrada', 'SEM_TELA');
    if (tela.codigo === 'X54100FP') return tela;

    /* Tela fora do contrato - tipicamente um popup intercalado. A caixa
       de transacao fica ATRAS dele e nao responde, entao so da para sair
       pelo botao da propria tela. Antes do Confirma so serve um botao
       que RECUE: chegamos aqui justamente quando o lancamento foi
       abandonado, e apertar "seguir" confirmaria o que foi recusado. */
    var saidas = 0;
    while (tela && !tela.contrato && !tela.foraDoFluxo && saidas++ < 4) {
      var recuo = saidaQueRecua(tela) || (jaConfirmou ? saidaQueSegue(tela) : null);
      if (!recuo) {
        throw CIS.ErroMotor('o eSIAPE ficou na tela "' + tela.codigo + '", que nao esta no contrato e ' +
                            'nao oferece nenhum botao de voltar. Feche essa tela no eSIAPE, deixe o ' +
                            'FPATMOVFIN na tela inicial e clique em Retomar.', 'PRESO_EM_TELA');
      }
      registrar('saindo da tela "' + tela.codigo + '" por ' + recuo, 'aviso');
      try { tela = await CIS.disparar(tela, recuo, op()); }
      catch (e) { break; }
      tela = tela || CIS.telaAtual();
    }
    if (!tela) tela = CIS.telaAtual();
    if (tela && tela.codigo === 'X54100FP') return tela;

    try {
      tela = await CIS.irParaTransacao(tela, op());
      if (tela.codigo === 'X54100FP') return tela;
    } catch (e) {
      registrar('caixa de transacao nao resolveu (' + e.message + '); tentando RETORNAR', 'aviso');
    }

    for (var i = 0; i < 6; i++) {
      tela = CIS.telaAtual();
      if (!tela) { await CIS.dormir(250); continue; }
      if (tela.codigo === 'X54100FP') return tela;

      var evento = tela.contrato && tela.contrato.eventos &&
                   (tela.contrato.eventos.retornar || tela.contrato.eventos.naoConfirma);
      if (!evento) break;

      registrar('voltando pela tela ' + rotulo(tela) + ' (' + evento + ')', 'aviso');
      try { tela = await CIS.disparar(tela, evento, op()); }
      catch (e) { break; }
    }

    tela = CIS.telaAtual();
    if (tela && tela.codigo === 'X54100FP') return tela;
    throw CIS.ErroMotor('nao consegui voltar a tela de pesquisa; parei em ' +
                        (tela ? rotulo(tela) : 'nenhuma tela'), 'ESTADO_INESPERADO',
                        tela ? CIS.mensagem(tela) : '');
  }

  /* ----------------------------------------------------------------
   * Resumo e relatorios
   * ---------------------------------------------------------------- */
  function resumo() {
    var r = { total: estado.itens.length, pendente: 0, rodando: 0, ok: 0, simulado: 0, erro: 0, pulado: 0, valor: 0 };
    estado.itens.forEach(function (i) {
      r[i.status] = (r[i.status] || 0) + 1;
      r.valor += i.dados.total || 0;
    });
    r.servidores = Object.keys(estado.itens.reduce(function (a, i) { a[i.dados.matricula] = 1; return a; }, {})).length;
    r.rejeitados = estado.rejeitados.length;
    return r;
  }

  /* Planilha do que NAO entrou.
   *
   * Tem de servir para a pessoa corrigir e resubir direto, sem voltar
   * ao arquivo original: por isso sai com as MESMAS colunas da entrada,
   * incluindo o bloco do parametrizado, mais LINHA PLANILHA na frente e
   * o motivo no fim. Essas tres colunas extras sao ignoradas na
   * releitura, entao o arquivo volta inteiro.
   */
  var COLUNAS_CSV = [
    'NOME', 'MATRICULA', 'R/D', 'OPERACAO', 'COD RUBRICA', 'SEQ.', 'INFO/PARAMETRIZADO',
    'DATA INICIO', 'DATA FIM', 'VALOR', 'DOC. LEGAL', 'JUSTIFICATIVA',
    'ASSUNT. CALC', 'PRAZO', 'PERCENTUAL', 'FRACAO NUM', 'FRACAO DEN', 'SIMBOLO PENSAO',
    'MONTANTE DIVIDA', 'RUBRICAS CALCULO', 'SISTEMA SALARIAL', 'NIVEL SALARIAL', 'TABELA',
  ];

  function csvNaoLancados() {
    var linhas = [];

    /* Linha recusada na conferencia: sai com o texto COMO A PESSOA
       DIGITOU, porque a conversao e que falhou. */
    estado.rejeitados.forEach(function (r) {
      var v = r.comoVeio || {};
      linhas.push({
        ordem: Number(r.linhaPlanilha) || 0,
        campos: [r.linhaPlanilha, r.nome || v.nome || '', r.matricula || v.matricula || '',
                 v.rendimentoDesconto || '', v.operacao || '', v.codigoRubrica || '',
                 v.sequencia || '', v.tipoLancamento || '', v.dataInicio || '', v.dataFim || '',
                 v.valor || '', v.docLegal || '', v.justificativa || '',
                 v.assuntoCalculo || '', v.prazo || '', v.percentual || '',
                 v.fracaoNumerador || '', v.fracaoDenominador || '', v.simboloCalcPensao || '',
                 v.montanteDivida || '', v.rubricasParaCalculo || '',
                 v.sistemaSalarial || '', v.nivelSalarial || '', v.pontoMinimo || '',
                 'rejeitado na conferencia: ' + r.erros.join('; '), ''],
      });
    });

    /* Lancamento que entrou na fila e nao foi gravado. Uma linha por
       periodo, como na entrada - assim o agrupamento se refaz igual. */
    estado.itens.filter(function (i) {
      return i.status === 'erro' || i.status === 'pulado' || i.status === 'pendente';
    }).forEach(function (i) {
      var d = i.dados, par = d.parametrizacao || {};
      d.periodos.forEach(function (pe, k) {
        var nLinha = d.linhasPlanilha[k] || d.linhasPlanilha[0];
        linhas.push({
          ordem: Number(nLinha) || 0,
          campos: [nLinha, d.nome, d.matricula, d.rendimentoDesconto, d.operacao,
                   d.codigoRubrica, d.sequencia, d.tipoLancamento,
                   pe.inicio.dd + '/' + pe.inicio.mm + '/' + pe.inicio.aaaa,
                   pe.fim.dd + '/' + pe.fim.mm + '/' + pe.fim.aaaa,
                   pe.valor, d.docLegal, d.justificativa.join(' '),
                   par.assuntoCalculo || '', par.prazo || '', par.percentual || '',
                   par.fracaoNumerador || '', par.fracaoDenominador || '',
                   par.simboloCalcPensao || '', par.montanteDivida || '',
                   (par.rubricasParaCalculo || []).join(' '),
                   par.sistemaSalarial || '', par.nivelSalarial || '', par.pontoMinimo || '',
                   i.status === 'pendente' ? 'nao executado (lote interrompido)' : i.mensagem,
                   i.criticaDoSistema || ''],
        });
      });
    });

    /* Na ordem da planilha de origem: e por esse numero que a pessoa
       confere linha a linha contra o arquivo dela. */
    linhas.sort(function (a, b) { return a.ordem - b.ordem; });

    var saida = [['LINHA PLANILHA'].concat(COLUNAS_CSV, ['MOTIVO', 'CRITICA DO SISTEMA'])]
      .concat(linhas.map(function (l) { return l.campos; }));

    return saida.map(function (l) {
      return l.map(function (c) {
        var s = String(c == null ? '' : c);
        return /[";\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
      }).join(';');
    }).join('\r\n');
  }

  function relatorioJson() {
    return JSON.stringify({
      lote: estado.id,
      criadoEm: estado.criadoEm,
      operador: estado.operador,
      modo: estado.modo,
      versaoScript: estado.versaoScript || null,
      sempreVoltarAoInicio: !!estado.sempreVoltarAoInicio,
      lancamentosReagrupadosPorMatricula: estado.reagrupados || 0,
      ambiente: raiz.location.host,
      resumo: resumo(),
      itens: estado.itens.map(function (i) {
        return {
          ordem: i.ordem, status: i.status, mensagem: i.mensagem,
          criticaDoSistema: i.criticaDoSistema, chave: i.dados.chave,
          matricula: i.dados.matricula, nome: i.dados.nome,
          nomeNoSistema: i.nomeNoSistema, situacaoNoSistema: i.situacaoNoSistema,
          rubrica: i.dados.codigoRubrica, sequencia: i.dados.sequencia,
          rendimentoDesconto: i.dados.rendimentoDesconto, operacao: i.dados.operacao,
          periodos: i.dados.periodos, docLegal: i.dados.docLegal,
          justificativa: i.dados.justificativa, linhasPlanilha: i.dados.linhasPlanilha,
          avisosDaConferencia: i.dados.avisos || [],
          /* Com que evento o motor dispensou cada aviso do SIAPE.
             Sem isso no arquivo baixado, so da para ver QUE houve
             aviso, nao por onde ele saiu - e foi essa a pergunta
             que travou tres lotes em producao. */
          avisosDoSistema: i.avisosDoSistema || [],
          telasPercorridas: i.telas, evidencia: i.evidencia,
          textoConfirmacao: i.textoConfirmacao,
          comprovante: i.comprovante || [], telaFinal: i.telaFinal || '',
          perguntas: i.perguntas || [],
          encadeado: !!i.encadeado,
          iniciadoEm: i.iniciadoEm, concluidoEm: i.concluidoEm,
        };
      }),
      rejeitadosNaValidacao: estado.rejeitados,
      log: estado.log,
    }, null, 2);
  }

  function limpar() {
    /* Limpar tira o lote da tela, nao da historia: ele vai para o
       arquivo morto como qualquer outro que sai. */
    arquivarLoteCorrente();
    estado = criarEstadoVazio();
    try { limparArmazenado(CHAVE_ESTADO); } catch (e) {}
    notificar();
  }

  raiz.FPATMOVFIN_MOTOR = {
    get estado() { return estado; },
    configurarArmazenamento: configurarArmazenamento,
    restaurar: restaurar,
    temPendentes: temPendentes,
    carregar: carregar,
    iniciar: iniciar,
    pausar: pausar,
    parar: parar,
    pularAtual: pularAtual,
    liberarPasso: liberarPasso,
    responder: responder,
    aoMudar: aoMudar,
    notificar: notificar,
    resumo: resumo,
    csvNaoLancados: csvNaoLancados,
    relatorioJson: relatorioJson,
    lotesArquivados: lotesArquivados,
    relatorioArquivado: relatorioArquivado,
    esquecerArquivados: esquecerArquivados,
    limpar: limpar,
    salvar: salvar,
    _tratadores: TRATADORES,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = raiz.FPATMOVFIN_MOTOR;

})(typeof globalThis !== 'undefined' ? globalThis : this);


/* ====== src/painel.js ====== */
/* =====================================================================
 * PAINEL - interface do operador
 * ---------------------------------------------------------------------
 * Vive no frame de topo (servlet/StartCISPage), que nao recarrega
 * durante a navegacao: por isso o painel sobrevive ao lote inteiro.
 * Usa shadow DOM para nao herdar nem contaminar o CSS do eSIAPE.
 *
 * DESENHO (modelo C, escolhido depois de comparar quatro propostas):
 * a lista de lancamentos E o painel. Em cima dela fica uma cabeca que
 * muda conforme a fase - escolher planilha, conferir o lote, acompanhar,
 * ver o resultado - e nada mais. Opcoes, registro e acoes destrutivas
 * ficam atras de links, porque sao raras e competiam por atencao.
 *
 * Duas regras de ouro deste desenho:
 *   1. Na hora da PERGUNTA o painel encolhe sozinho. Ele manda o
 *      operador ler a tela do eSIAPE; nao pode estar tapando ela.
 *   2. Nada de "ok" / "erro" / "pendente". O operador le "gravado",
 *      "nao lancado", "na fila".
 *
 * Os textos da interface levam acento. Os comentarios do codigo nao,
 * por convencao do projeto - e e isso que deixa o build.js escapar os
 * acentos para \uXXXX sem tornar o arquivo gerado ilegivel.
 * ===================================================================== */

(function (raiz) {
  'use strict';

  var PL = raiz.FPATMOVFIN_PLANILHA;
  var MT = raiz.FPATMOVFIN_MOTOR;
  var CIS = raiz.FPATMOVFIN_CIS;
  var XL = raiz.FPATMOVFIN_XLSX;

  var raizSombra = null, el = {}, ultimoResultado = null;
  var compacto = false;        // mostra so o que esta acontecendo agora
  var compactoAntesDaPergunta = null;   // devolve o tamanho depois da resposta
  var confirmandoReal = null;           // 'novo' ou 'retomar' enquanto a tela de confirmar esta aberta
  var mostrarLog = false;
  var mostrarOpcoes = false;

  var AMBIENTES = {
    'esiape.sigepe.gov.br': { nome: 'PRODU\u00c7\u00c3O', cor: '#b3261e', real: true },
    'siape.sigepe.gov.br': { nome: 'PRODU\u00c7\u00c3O', cor: '#b3261e', real: true },
    'homsiape.sigepe.gov.br': { nome: 'HOMOLOGA\u00c7\u00c3O', cor: '#8a6100' },
    'devsiape.sigepe.serpro': { nome: 'DESENVOLVIMENTO', cor: '#1a5e9a' },
  };

  function ambiente() {
    var h = raiz.location.host;
    if (AMBIENTES[h]) return AMBIENTES[h];
    if (/^localhost(:\d+)?$|^127\.0\.0\.1(:\d+)?$/.test(h)) return { nome: 'CLONE DE TESTE', cor: '#1a7f4b' };
    return { nome: h.toUpperCase(), cor: '#444' };
  }

  /* Palavra que o operador le. O estado interno continua sendo
     ok/erro/pendente; isto e so a traducao para a tela. */
  var PALAVRA = {
    pendente: 'na fila', rodando: 'lan\u00e7ando', ok: 'gravado',
    simulado: 'simulado', erro: 'n\u00e3o lan\u00e7ado', pulado: 'pulado',
  };

  var CSS = [
    ':host{all:initial}',
    '*{box-sizing:border-box;font-family:Segoe UI,Roboto,system-ui,sans-serif}',
    '.caixa{position:fixed;right:16px;top:16px;bottom:16px;width:446px;',
    '  display:flex;flex-direction:column;background:#fff;border:1px solid #c6ccd6;border-radius:10px;',
    '  box-shadow:0 12px 36px rgba(16,24,40,.26);z-index:2147483000;font-size:13px;color:#1b2430;overflow:hidden}',
    /* compacto e minimizado: o painel sai da frente sem sumir */
    '.caixa.compacto{top:auto;height:auto!important;max-height:calc(100vh - 32px)}',
    /* Sem lote carregado nao ha lista para mostrar: o painel encolhe
       para o tamanho do conteudo em vez de ocupar a lateral inteira. */
    '.caixa.curto{top:auto;height:auto;max-height:calc(100vh - 32px)}',
    '.caixa.compacto .corpo,.caixa.compacto .rodape,.caixa.compacto .gaveta{display:none}',
    /* !important porque o arrasto grava uma altura inline; sem isto,
       minimizar deixava um retangulo branco do tamanho do painel. */
    '.caixa.min{top:auto;height:auto!important}',
    '.caixa.min .corpo,.caixa.min .rodape,.caixa.min .gaveta,.caixa.min .cabeca,',
    '.caixa.min .faixa{display:none}',

    '.topo{display:flex;align-items:center;gap:8px;padding:9px 13px;background:#15559a;color:#fff;',
    '  cursor:grab;user-select:none;touch-action:none;flex:none}',
    '.topo.vivo{background:#17643c}',
    '.topo.parado{background:#8a5d05}',
    '.topo b{font-size:13px;font-weight:600;flex:1;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}',
    '.versao{font-family:Consolas,monospace;font-size:10px;opacity:.75;white-space:nowrap}',
    '.selo{font-size:9.5px;font-weight:700;letter-spacing:.6px;padding:2.5px 8px;border-radius:10px;',
    '  background:#fff;white-space:nowrap}',
    '.selo.gravando{background:#ffd9d5;color:#8c1d16!important}',
    '.topo button{background:transparent;border:0;color:#fff;font-size:15px;cursor:pointer;line-height:1;',
    '  padding:3px 5px;border-radius:4px}',
    '.topo button:hover{background:rgba(255,255,255,.18)}',

    /* faixas que interrompem: pergunta e lote recuperado */
    '.faixa{flex:none;padding:12px 13px;border-bottom:1px solid #e2e5ea}',
    '.faixa.alerta{background:#fdf7e8;border-bottom-color:#dcb55c}',

    '.cabeca{flex:none;padding:12px 13px;border-bottom:1px solid #e2e5ea;background:#fafbfc}',
    '.gaveta{flex:none;padding:12px 13px;border-bottom:1px solid #e2e5ea;background:#f4f6f9}',
    '.corpo{flex:1;min-height:0;overflow:auto}',
    '.rodape{flex:none;padding:7px 13px;border-top:1px solid #e2e5ea;background:#fafbfc;',
    '  display:flex;align-items:center;gap:10px;font-size:11px;color:#6e7886}',

    'h4{margin:0 0 8px;font-size:10.5px;letter-spacing:.8px;text-transform:uppercase;color:#5a6472;font-weight:700}',
    '.linha{display:flex;gap:7px;align-items:center;flex-wrap:wrap}',
    '.col{display:flex;flex-direction:column;gap:8px}',

    'button.b{border:1px solid #c6ccd6;background:#f5f7fa;border-radius:6px;padding:7px 13px;cursor:pointer;',
    '  font-size:12px;font-weight:500;color:#1b2430;line-height:1.2}',
    'button.b:hover:not(:disabled){background:#e9edf3}',
    'button.b:disabled{opacity:.4;cursor:not-allowed}',
    'button.p{background:#15559a;border-color:#15559a;color:#fff}',
    'button.p:hover:not(:disabled){background:#124985}',
    'button.v{background:#17643c;border-color:#17643c;color:#fff}',
    'button.v:hover:not(:disabled){background:#135331}',
    'button.d{background:#a32016;border-color:#a32016;color:#fff}',
    'button.d:hover:not(:disabled){background:#8c1d16}',
    'button.gde{padding:10px 16px;font-size:13px;font-weight:600;width:100%}',

    '.link{color:#15559a;text-decoration:underline;text-underline-offset:2px;font-size:11.5px;',
    '  cursor:pointer;background:none;border:0;padding:0;font-family:inherit}',
    '.link.vermelho{color:#a32016}',

    '.numeros{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;text-align:center}',
    '.numeros div{background:#fff;border:1px solid #e2e5ea;border-radius:7px;padding:8px 4px}',
    '.numeros b{display:block;font-family:Consolas,monospace;font-size:17px;line-height:1.2;font-weight:600}',
    '.numeros span{font-size:9.5px;color:#5a6472;letter-spacing:.2px}',

    '.trilho{height:7px;background:#e3e7ed;border-radius:4px;overflow:hidden}',
    '.trilho i{display:block;height:100%;background:#17643c;border-radius:4px;transition:width .25s}',

    /* o bloco "agora": clicar nele recolhe e expande o painel */
    '.agora{background:#eef4fc;border:1px solid #bdd4ef;border-radius:8px;padding:10px 12px;cursor:pointer}',
    '.agora:hover{background:#e6eefa}',
    '.agora .q{font-size:12.5px;font-weight:600}',
    '.agora .r{font-family:Consolas,monospace;font-size:11.5px;color:#39465a;margin-top:2px}',
    '.agora .f{font-size:11px;color:#45617f;margin-top:6px;display:flex;align-items:center;gap:6px}',
    '.ponto{width:7px;height:7px;border-radius:50%;background:#15559a;flex:none}',
    '@media (prefers-reduced-motion:no-preference){',
    '  .ponto{animation:bat 1.1s ease-in-out infinite}',
    '  @keyframes bat{0%,100%{opacity:1}50%{opacity:.25}}}',

    /* a lista */
    '.it{display:grid;grid-template-columns:30px 1fr auto;gap:9px;align-items:center;',
    '  padding:7px 9px 7px 7px;border-bottom:1px solid #f0f2f5;font-size:11.5px;border-left:3px solid transparent}',
    '.it:last-child{border-bottom:0}',
    '.it .ord{font-family:Consolas,monospace;font-size:10px;color:#8d97a5;text-align:right;line-height:1.3;position:relative}',
    '.it .ord i{display:block;font-style:normal;font-size:8.5px;color:#aab3bf}',
    '.it .quem{min-width:0}',
    '.it .quem b{display:block;font-weight:500;font-size:11.5px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}',
    '.it .quem span{display:block;font-family:Consolas,monospace;font-size:10px;color:#6e7886;margin-top:1px;',
    '  white-space:nowrap;overflow:hidden;text-overflow:ellipsis}',
    '.it .dir{text-align:right;white-space:nowrap}',
    '.it .dir .v{display:block;font-family:Consolas,monospace;font-size:11px;margin-bottom:2px}',
    '.it.ativo{background:#eef4fc;border-left-color:#15559a}',
    '.it.falhou{background:#fdf1f0;border-left-color:#a32016}',
    '.it.enc .ord::after{content:"\\21B3";position:absolute;left:-2px;top:0;color:#15559a;font-size:11px}',

    '.e{display:inline-block;padding:1.5px 7px;border-radius:10px;font-size:10px;font-weight:600;white-space:nowrap}',
    '.e-pendente{background:#eceff3;color:#5a6472}',
    '.e-rodando{background:#15559a;color:#fff}',
    '.e-ok{background:#d8f1e3;color:#115c37}',
    '.e-simulado{background:#dfe8fb;color:#2b4b86}',
    '.e-erro{background:#fbdcda;color:#8c1d16}',
    '.e-pulado{background:#f6e6c8;color:#7a5600}',

    '.marca{display:inline-block;font-size:8.5px;font-weight:700;letter-spacing:.3px;padding:1px 4px;',
    '  border-radius:3px;background:#f2e8fb;color:#66309c;margin-left:4px}',

    '.aviso{background:#fff5d6;border:1px solid #e8d08a;border-radius:7px;padding:8px 10px;font-size:11.5px;line-height:1.5}',
    '.perigo{background:#fdeceb;border:1px solid #e9b3ae;border-radius:7px;padding:8px 10px;font-size:11.5px;line-height:1.5}',
    '.alerta-forte{background:#fdf7e8;border:1px solid #dcb55c;border-left:5px solid #c7920f;',
    '  border-radius:7px;padding:11px 12px;font-size:12.3px;line-height:1.55}',
    '.marca.av{background:#fdf3d7;color:#7a5a05;border-color:#e8d08a;cursor:help}',
    '.cit{display:block;font-family:Consolas,monospace;font-size:11.5px;background:#fff;',
    '  border:1px solid #e3d4a8;border-radius:5px;padding:7px 9px;margin:8px 0;color:#5f4405;word-break:break-word}',

    '.falhas{border:1px solid #efc9c5;background:#fdf6f5;border-radius:7px;padding:10px 12px;',
    '  font-size:11.5px;line-height:1.5;margin:11px 13px}',
    '.falhas > div + div{margin-top:8px;padding-top:8px;border-top:1px solid #f3dedb}',
    '.falhas b{font-family:Consolas,monospace;font-size:11px}',
    '.falhas i{display:block;font-style:normal;color:#8c1d16;margin-top:2px}',

    '.log{max-height:150px;overflow:auto;font-family:Consolas,monospace;font-size:10.5px;color:#39414c;',
    '  background:#fff;border:1px solid #e2e5ea;border-radius:6px;padding:6px 8px}',
    '.log div{padding:1px 0;border-bottom:1px solid #f4f6f8}',
    '.log .erro{color:#8c1d16}.log .aviso{color:#7a5600;background:none;border:0;padding:1px 0}',

    'label.chk{display:flex;align-items:center;gap:6px;font-size:12px;cursor:pointer;line-height:1.35}',
    'select{font-family:inherit;font-size:12px;padding:4px 6px;border:1px solid #c6ccd6;border-radius:5px;background:#fff}',
    '.mono{font-family:Consolas,monospace}',
    '.sutil{font-size:11px;color:#6e7886;line-height:1.5}',
    '.erro-txt{color:#8c1d16;font-size:11.5px;line-height:1.5}',
    '.ok-txt{color:#17643c;font-size:11.5px;line-height:1.5}',
    '.vazio{padding:28px 20px;text-align:center;color:#8d97a5;font-size:12px;line-height:1.6}',
  ].join('\n');

  /* O esqueleto so tem o que NAO pode ser redesenhado: o campo de
     arquivo (perderia o valor), as opcoes (perderiam o foco) e os
     recipientes. O resto e montado a cada desenho. */
  var HTML = [
    '<div class="caixa" id="caixa">',
    '  <div class="topo" id="topo" title="Arraste para mover. Duplo clique volta ao canto.">',
    '    <b>Lan\u00e7ador FPATMOVFIN</b>',
    '    <span class="versao" id="versao"></span>',
    '    <span class="selo" id="selo"></span>',
    '    <button id="btnCompacto" title="Mostrar s\u00f3 o que est\u00e1 acontecendo">&#9650;</button>',
    '    <button id="btnMin" title="Minimizar">&minus;</button>',
    '  </div>',
    '  <input type="file" id="arquivo" accept=".xlsx,.csv,.txt,.tsv" style="display:none">',

    '  <div class="faixa alerta" id="faixaRecuperado" style="display:none"></div>',
    '  <div class="faixa alerta" id="faixaPergunta" style="display:none"></div>',
    '  <div class="cabeca" id="cabeca"></div>',

    '  <div class="gaveta" id="gavOpcoes" style="display:none">',
    '    <h4>Op\u00e7\u00f5es avan\u00e7adas</h4>',
    '    <div class="col">',
    '      <label class="chk" title="Para a cada tela e espera voc\u00ea liberar. Serve para conferir o roteiro.">',
    '        <input type="checkbox" id="optPasso"> Passo a passo, conferindo cada tela</label>',
    '      <label class="chk" title="Mais lento: refaz a pesquisa do servidor a cada rubrica.">',
    '        <input type="checkbox" id="optSemEncadear"> Voltar \u00e0 tela inicial a cada lan\u00e7amento</label>',
    '      <label class="chk">Esperar entre um lan\u00e7amento e outro:',
    '        <select id="optPausa">',
    '          <option value="300">0,3 s</option>',
    '          <option value="500" selected>0,5 s</option>',
    '          <option value="1000">1 s</option>',
    '          <option value="2000">2 s</option>',
    '          <option value="4000">4 s</option>',
    '        </select></label>',
    '      <div style="border-top:1px solid #e2e5ea;margin-top:5px;padding-top:8px">',
    '        <button class="b" id="btnSimular" data-acao="simular">Ensaiar o lote sem gravar nada</button>',
    '        <div class="sutil" style="margin-top:4px">Percorre as mesmas telas e responde ' +
      '&ldquo;N\u00e3o confirma&rdquo; no fim de cada lan\u00e7amento. Serve para experimentar o script, ou ' +
      'para provar uma rubrica/sequ\u00eancia que voc\u00ea nunca usou. N\u00e3o substitui conferir a planilha: ' +
      'um valor errado passa no ensaio.</div>',
    '      </div>',
    '      <div class="linha" style="margin-top:3px">',
    '        <button class="b" data-acao="json">Baixar o registro completo</button>',
    '        <button class="b d" data-acao="limpar">Limpar o lote</button>',
    '      </div>',
    '      <div class="sutil">O registro completo \u00e9 a prova do que foi lan\u00e7ado no SIAPE.</div>',
    '      <div id="arquivoMorto"></div>',
    '    </div>',
    '  </div>',

    '  <div class="corpo" id="corpo"></div>',

    '  <div class="gaveta" id="gavLog" style="display:none">',
    '    <h4>Registro</h4><div class="log" id="log"></div>',
    '  </div>',

    '  <div class="rodape" id="rodape" style="display:none">',
    '    <span id="notaRodape" style="flex:1"></span>',
    '    <button class="link" data-acao="log">registro</button>',
    '  </div>',
    '</div>',
  ].join('\n');

  /* ---------------------------------------------------------------- */

  function montar() {
    if (raizSombra) return;
    var hospedeiro = document.createElement('div');
    hospedeiro.id = 'fpatmovfin-painel';
    document.documentElement.appendChild(hospedeiro);
    raizSombra = hospedeiro.attachShadow({ mode: 'open' });
    var estilo = document.createElement('style');
    estilo.textContent = CSS;
    raizSombra.appendChild(estilo);
    var div = document.createElement('div');
    div.innerHTML = HTML;
    raizSombra.appendChild(div);

    ['caixa', 'topo', 'versao', 'selo','btnCompacto', 'btnMin', 'arquivo', 'faixaRecuperado', 'faixaPergunta',
     'cabeca', 'gavOpcoes', 'optPasso', 'optSemEncadear', 'optPausa', 'arquivoMorto', 'btnSimular',
     'corpo', 'gavLog', 'log',
     'rodape', 'notaRodape']
      .forEach(function (id) { el[id] = raizSombra.getElementById(id); });

    /* A versao fica a vista: quando um colega relata um problema, a
       primeira pergunta e qual versao ele esta rodando. */
    el.versao.textContent = 'v' + (raiz.FPATMOVFIN_VERSAO || '?');
    el.versao.title = 'Vers\u00e3o do script. O Tampermonkey atualiza sozinho.';

    var amb = ambiente();
    el.selo.textContent = amb.nome;
    el.selo.style.color = amb.cor;

    ligarEventos();
    arrastar();
    MT.aoMudar(desenhar);
    desenhar(MT.estado);
  }

  /* Os botoes que nascem e morrem a cada desenho sao tratados por
     delegacao: um ouvinte so, lendo data-acao. Sem isso seria preciso
     reconectar uma duzia de onclick a cada redesenho. */
  var ACOES = {
    escolher: function () { el.arquivo.value = ''; el.arquivo.click(); },
    real: function () { confirmandoReal = 'novo'; desenhar(MT.estado); },
    /* Fim de um ensaio: "lan\u00e7ar de verdade" recome\u00e7a o lote do zero, da
       mesma planilha que j\u00e1 est\u00e1 lida. O carregar aqui serve \u00e0 tela
       vermelha de confirma\u00e7\u00e3o, que conta o que AINDA falta lan\u00e7ar - e
       num ensaio terminado n\u00e3o falta nada, todos os itens est\u00e3o
       "simulado". Carregar manda o ensaio para o arquivo morto, ent\u00e3o
       o registro dele n\u00e3o se perde. */
    relancarReal: function () {
      if (!ultimoResultado) return;
      MT.carregar(ultimoResultado, opcoesDeCarga());
      confirmandoReal = 'novo';
      desenhar(MT.estado);
    },
    simular: function () { iniciar('simulacao'); },
    retomar: function () {
      if (MT.estado.modo === 'real') { confirmandoReal = 'retomar'; desenhar(MT.estado); return; }
      iniciar(null);
    },
    cancelarReal: function () { confirmandoReal = null; desenhar(MT.estado); },
    confirmarReal: function () {
      var oQue = confirmandoReal;
      confirmandoReal = null;
      iniciar(oQue === 'retomar' ? null : 'real', true);
    },
    pausar: function () { MT.pausar(); },
    parar: function () { MT.parar(); },
    pular: function () { MT.pularAtual(); },
    liberar: function () { MT.liberarPasso(); },
    seguir: function () { MT.responder('seguir'); },
    abandonar: function () { MT.responder('abandonar'); },
    csv: function () { baixar('nao-lancados-' + carimbo() + '.csv', MT.csvNaoLancados(), 'text/csv'); },
    json: function () {
      baixar('log-lancamento-' + carimbo() + '.json', MT.relatorioJson(), 'application/json');
      MT.estado.relatorioBaixado = true;
      desenhar(MT.estado);
    },
    limpar: function () { limparLote(false); },
    baixarArquivado: function (alvo) {
      var id = alvo && alvo.getAttribute('data-id');
      var rel = id && MT.relatorioArquivado(id);
      if (!rel) return;
      baixar('log-lancamento-' + String(id).replace(/[^0-9A-Za-z-]/g, '') + '.json',
             rel, 'application/json');
    },
    esquecerArquivados: function () {
      if (!raiz.confirm('Apagar o registro dos lotes anteriores?\n\n' +
                        'Eles s\u00e3o a prova do que foi lan\u00e7ado no SIAPE. Isto n\u00e3o tem volta.')) return;
      MT.esquecerArquivados();
      desenhar(MT.estado);
    },
    descartar: function () { limparLote(true); },
    opcoes: function () { mostrarOpcoes = !mostrarOpcoes; desenhar(MT.estado); },
    log: function () { mostrarLog = !mostrarLog; desenhar(MT.estado); },
    dobrar: function () { compacto = !compacto; desenhar(MT.estado); },
  };

  function ligarEventos() {
    el.caixa.addEventListener('click', function (ev) {
      var alvo = ev.target.closest ? ev.target.closest('[data-acao]') : null;
      if (!alvo) return;
      var f = ACOES[alvo.getAttribute('data-acao')];
      if (f) { ev.preventDefault(); f(alvo); }
    });

    el.btnMin.onclick = function () { el.caixa.classList.toggle('min'); };
    el.btnCompacto.onclick = function () { ACOES.dobrar(); };

    el.arquivo.onchange = function () {
      var f = el.arquivo.files && el.arquivo.files[0];
      if (!f) return;
      nomeArquivo = f.name;
      lerArquivo(f);
    };

    el.optPasso.onchange = function () { MT.estado.passoAPasso = el.optPasso.checked; desenhar(MT.estado); };
    el.optSemEncadear.onchange = function () {
      MT.estado.sempreVoltarAoInicio = el.optSemEncadear.checked;
      desenhar(MT.estado);
    };
    el.optPausa.onchange = function () {
      MT.estado.pausaEntreItensMs = parseInt(el.optPausa.value, 10) || 500;
    };
  }

  /* ----------------------------------------------------------------
   * Leitura do arquivo
   * ---------------------------------------------------------------- */
  var nomeArquivo = '', recadoArquivo = '', recadoErro = false;

  function recado(texto, erro) {
    recadoArquivo = texto; recadoErro = !!erro;
    desenhar(MT.estado);
  }

  function lerArquivo(f) {
    recadoArquivo = ''; recadoErro = false;

    /* .xlsx e um zip: tem de ser lido como bytes e descomprimido.
       Lido como texto, o cabecalho sairia "PK ... CONTENT TYPES XML". */
    if (/\.xlsx?m?$/i.test(f.name) && !/\.xls$/i.test(f.name)) {
      var frb = new FileReader();
      frb.onload = function () {
        XL.ler(frb.result, { aba: 'LANCAMENTOS' }).then(function (r) {
          if (lerPlanilha(r.tsv)) {
            var outras = r.abas.filter(function (a) { return a !== r.aba; });
            recado('Aba "' + r.aba + '", ' + (r.linhas - 1) + ' linhas de dados.' +
              (outras.length ? ' Ignoradas: ' + outras.join(', ') + '.' : ''), false);
          }
        }).catch(function (e) {
          recado('N\u00e3o consegui abrir o .xlsx: ' + (e && e.message ? e.message : e), true);
        });
      };
      frb.onerror = function () { recado('N\u00e3o consegui ler o arquivo do disco.', true); };
      frb.readAsArrayBuffer(f);
      return;
    }

    if (/\.xls$/i.test(f.name)) {
      recado('.xls (formato antigo) n\u00e3o \u00e9 lido. Salve como .xlsx ou .csv.', true);
      return;
    }

    var fr = new FileReader();
    fr.onload = function () {
      var texto = String(fr.result || '');
      if (/^PK\x03\x04/.test(texto)) {
        recado('Este arquivo \u00e9 um zip, provavelmente um .xlsx com outra extens\u00e3o. ' +
               'Renomeie para .xlsx e escolha de novo.', true);
        return;
      }
      lerPlanilha(texto);
    };
    fr.onerror = function () { recado('N\u00e3o consegui ler o arquivo do disco.', true); };
    fr.readAsText(f, 'utf-8');
  }

  /* Carregar outra planilha cria um lote novo e o anterior se perde.
     Se o anterior ja rodou e o log nao foi baixado, isso apaga a unica
     prova do que foi lancado - entao nao acontece por acidente. */
  function registroEmRisco() {
    var e = MT.estado;
    if (!e || !e.itens || !e.itens.length) return 0;
    if (e.relatorioBaixado) return 0;
    return e.itens.filter(function (i) { return i.status !== 'pendente'; }).length;
  }

  function lerPlanilha(texto) {
    var processados = registroEmRisco();
    if (processados) {
      nomeArquivo = '';
      recado('O lote atual tem ' + processados + ' lan\u00e7amento(s) j\u00e1 processado(s) e o registro ' +
             'ainda n\u00e3o foi baixado \u2014 ele \u00e9 a prova do que entrou no SIAPE. Baixe o registro antes ' +
             'de trocar de planilha, ou descarte este lote se n\u00e3o precisar dele.', true);
      return false;
    }
    texto = String(texto == null ? '' : texto);
    if (!texto.trim()) { recado('A planilha escolhida est\u00e1 vazia.', true); return false; }

    var r;
    try { r = PL.ler(texto); }
    catch (e) { recado('Falha ao ler: ' + e.message, true); return false; }
    if (r.erro) { recado(r.erro, true); return false; }
    if (!r.lancamentos.length && !r.rejeitados.length) {
      recado('Nenhuma linha de dados encontrada abaixo do cabe\u00e7alho.', true); return false;
    }

    ultimoResultado = r;
    compacto = false;
    MT.carregar(r, opcoesDeCarga());

    /* Carregou, mas nada passou. Devolver false impede que o caminho do
       .xlsx escreva por cima um recado verde de "N linhas lidas" - o
       arquivo foi lido mesmo, so que nada dele serve. */
    if (!r.lancamentos.length) {
      recadoArquivo = ''; recadoErro = false;   // a propria fase ja explica
      desenhar(MT.estado);
      return false;
    }
    return true;
  }

  function opcoesDeCarga() {
    return {
      modo: 'simulacao',
      operador: operadorNaTela(),
      sempreVoltarAoInicio: !!el.optSemEncadear.checked,
    };
  }

  function operadorNaTela() {
    var t = CIS.telaAtual();
    return t ? CIS.ler(t, 'w_menu_usuario') : '';
  }

  /* ----------------------------------------------------------------
   * Comecar / retomar
   * ---------------------------------------------------------------- */
  /* jaConfirmado: so vem true do botao vermelho da tela de confirmacao.
     Sem ele, um lancamento real nao comeca. */
  function iniciar(modo, jaConfirmado) {
    var e = MT.estado;

    // retomada: o lote ja existe, com o modo que ele tinha
    if (modo === null) {
      if (e.modo === 'real' && !jaConfirmado) { confirmandoReal = 'retomar'; desenhar(e); return; }
      e.recuperado = false;
      MT.iniciar();
      return;
    }
    /* Lote que veio do armazenamento depois de um F5: os itens ja estao
       no motor, mas a planilha lida nao esta mais em memoria. Comecar
       dali e legitimo - so nao da para remontar o lote. */
    if (!ultimoResultado) {
      if (!e.itens.length) return;
      if (modo === 'real' && !jaConfirmado) { confirmandoReal = 'novo'; desenhar(e); return; }
      e.modo = modo;
      e.passoAPasso = !!el.optPasso.checked;
      e.pausaEntreItensMs = parseInt(el.optPausa.value, 10) || 500;
      e.recuperado = false;
      MT.iniciar();
      return;
    }

    if (modo === 'real' && !jaConfirmado) { confirmandoReal = 'novo'; desenhar(e); return; }

    var o = opcoesDeCarga();
    o.modo = modo;
    MT.carregar(ultimoResultado, o);
    MT.estado.passoAPasso = !!el.optPasso.checked;
    MT.estado.pausaEntreItensMs = parseInt(el.optPausa.value, 10) || 500;
    MT.estado.recuperado = false;
    MT.iniciar();
  }

  /* A ultima porta antes de mexer na folha de gente de verdade.
   *
   * Era um confirm() do navegador, e ali o OK e o botao padrao: um
   * Enter solto - e no eSIAPE se tecla Enter o tempo todo - bastava
   * para comecar a gravar. Agora e uma tela do proprio painel: nada
   * responde ao Enter, o botao que grava e vermelho e fica depois do
   * cancelar, e antes dele estao as pessoas que vao ser afetadas.
   *
   * Os numeros sao os do que VAI SER LANCADO AGORA, nao os do lote
   * inteiro: numa retomada, somar tudo mostrava R$ 48.000 quando
   * faltavam R$ 2.100. */
  function telaConfirmarReal(e) {
    var faltantes = e.itens.filter(function (i) { return i.status === 'pendente'; });
    var soma = faltantes.reduce(function (s, i) { return s + (i.dados.total || 0); }, 0);
    var jaFeitos = e.itens.length - faltantes.length;
    var servidores = {};
    faltantes.forEach(function (i) { servidores[i.dados.matricula] = 1; });
    var amb = ambiente();

    return '<div class="perigo">' +
        '<div style="font-size:13px;font-weight:700;margin-bottom:6px">' +
          'Lan\u00e7ar de verdade em ' + escapar(amb.nome) + '</div>' +
        'Isto grava na folha de pagamento. N\u00e3o h\u00e1 desfazer pelo painel: ' +
        'o que entrar s\u00f3 sai por outro lan\u00e7amento no eSIAPE.' +
      '</div>' +
      '<div class="numeros" style="margin-top:9px">' +
        '<div><b>' + faltantes.length + '</b><span>rubricas</span></div>' +
        '<div><b>' + Object.keys(servidores).length + '</b><span>servidores</span></div>' +
        '<div><b>' + formatarValor(soma) + '</b><span>soma R$</span></div></div>' +
      (jaFeitos ? '<div class="sutil" style="margin-top:7px">' + jaFeitos +
        ' lan\u00e7amento(s) deste lote j\u00e1 foram processados e n\u00e3o ser\u00e3o refeitos.</div>' : '') +
      '<div style="border:1px solid #e2e5ea;border-radius:8px;margin-top:9px;overflow:hidden">' +
        faltantes.slice(0, 4).map(function (i) {
          var d = i.dados;
          return '<div class="it"><div class="ord">' + i.ordem + '</div>' +
            '<div class="quem"><b>' + escapar((d.nome || '(sem nome)').slice(0, 28)) + '</b>' +
              '<span>' + escapar(d.matricula) + ' \u00b7 ' + d.rendimentoDesconto + ' ' +
              d.codigoRubrica + '/' + d.sequencia + '</span></div>' +
            '<div class="dir"><span class="v">' + formatarValor(d.total) + '</span></div></div>';
        }).join('') +
        (faltantes.length > 4 ? '<div class="sutil" style="padding:6px 9px;background:#fafbfc">e mais ' +
          (faltantes.length - 4) + '.</div>' : '') +
      '</div>' +
      '<div class="col" style="margin-top:11px">' +
        '<button class="b gde" data-acao="cancelarReal">N\u00e3o lan\u00e7ar agora</button>' +
        '<button class="b d gde" data-acao="confirmarReal">Confirmar e gravar na folha</button>' +
      '</div>';
  }

  function limparLote(eraRecuperado) {
    if (MT.estado.status === 'rodando' || MT.estado.status === 'aguardando') return;
    var emRisco = registroEmRisco();
    var pergunta = (eraRecuperado ? 'Descartar o lote recuperado e come\u00e7ar outro?' : 'Limpar o lote atual?') +
      (emRisco ? '\n\nATEN\u00c7\u00c3O: ' + emRisco + ' lan\u00e7amento(s) j\u00e1 foram processados e o registro n\u00e3o foi ' +
                 'baixado. Essa prova se perde.' : '');
    if (!raiz.confirm(pergunta)) return;
    ultimoResultado = null;
    confirmandoReal = null;
    nomeArquivo = ''; recadoArquivo = ''; recadoErro = false;
    compacto = false; mostrarOpcoes = false; mostrarLog = false;
    el.arquivo.value = '';
    MT.limpar();
  }

  /* ----------------------------------------------------------------
   * Desenho
   * ---------------------------------------------------------------- */
  function desenhar(e) {
    if (!raizSombra) return;
    desenharConteudo(e);
    manterNaTela();
  }

  function itemCorrente(e) {
    for (var i = 0; i < e.itens.length; i++) if (e.itens[i].status === 'rodando') return e.itens[i];
    return e.itens[e.indice] || null;
  }

  function fase(e) {
    /* Nenhuma linha passou na conferencia. Antes isso caia em "vazio",
       que e a tela de quem ainda nao escolheu arquivo: o operador via
       uma mensagem verde de sucesso, lista vazia e nenhum caminho para
       descobrir o motivo. */
    if (!e.itens.length && e.rejeitados.length) return 'rejeitado';
    if (!e.itens.length) return 'vazio';
    if (e.status === 'rodando' || e.status === 'aguardando') return 'rodando';
    if (e.status === 'concluido') return 'fim';
    if (e.status === 'pausado') return 'pausado';
    return 'pronto';
  }

  function desenharConteudo(e) {
    var f = fase(e);
    var vivo = f === 'rodando';
    var parado = e.status === 'aguardando';

    /* A pergunta manda ler a tela do eSIAPE: o painel tem de sair da
       frente. Encolhe sozinho, e devolve o tamanho de antes assim que o
       operador responde. */
    if (parado && compactoAntesDaPergunta === null) {
      compactoAntesDaPergunta = compacto;
      compacto = true;
    } else if (!parado && compactoAntesDaPergunta !== null) {
      compacto = compactoAntesDaPergunta;
      compactoAntesDaPergunta = null;
    }

    el.caixa.classList.toggle('compacto', compacto && e.itens.length > 0);
    el.caixa.classList.toggle('curto', !e.itens.length);
    el.topo.classList.toggle('vivo', vivo && !parado && e.modo === 'real');
    el.topo.classList.toggle('parado', parado);

    var amb = ambiente();
    var gravando = vivo && e.modo === 'real';
    /* O selo dizia so o ambiente, nunca o modo. Um ensaio terminado
       ficava entao com "PRODUCAO" em vermelho ao lado de um numero
       verde - do jeito mais parecido possivel com um lote gravado de
       verdade, e a unica coisa separando as duas telas era a legenda
       miuda embaixo do numero. Um ensaio tem de se anunciar.

       So depois de comecar: em "pronto" o modo ainda e simulacao por
       padrao, e ali nada foi ensaiado. */
    var ensaio = e.modo !== 'real' && e.itens.length > 0 && f !== 'pronto';
    el.selo.textContent = gravando ? 'GRAVANDO EM ' + amb.nome
                        : (ensaio ? 'SIMULA\u00c7\u00c3O' : amb.nome);
    el.selo.classList.toggle('gravando', !!gravando);
    el.selo.style.color = gravando ? '' : (ensaio ? '#2b4b86' : amb.cor);
    el.selo.title = ensaio ? 'Ensaio em ' + amb.nome + ': nada \u00e9 gravado na folha' : '';

    el.topo.querySelector('b').textContent = tituloTopo(e, f);
    el.btnCompacto.innerHTML = compacto ? '&#9660;' : '&#9650;';
    el.btnCompacto.title = compacto ? 'Mostrar a lista toda' : 'Mostrar s\u00f3 o que est\u00e1 acontecendo';
    el.btnCompacto.style.display = e.itens.length ? '' : 'none';

    desenharRecuperado(e);
    desenharPergunta(e);
    el.cabeca.innerHTML = montarCabeca(e, f);

    el.gavOpcoes.style.display = mostrarOpcoes ? '' : 'none';
    if (mostrarOpcoes) desenharArquivoMorto();
    el.optPasso.checked = !!e.passoAPasso;
    el.optSemEncadear.checked = !!e.sempreVoltarAoInicio;
    el.optPasso.disabled = el.optSemEncadear.disabled = vivo;
    el.optSemEncadear.disabled = vivo || e.indice > 0;
    el.btnSimular.disabled = f !== 'pronto';
    el.btnSimular.title = f === 'pronto' ? ''
      : 'Dispon\u00edvel antes de come\u00e7ar o lote: ensaiar recome\u00e7a a planilha do zero.';
    if (e.pausaEntreItensMs) el.optPausa.value = String(e.pausaEntreItensMs);

    el.corpo.innerHTML = montarCorpo(e, f);
    rolarAteOCorrente(e);

    el.gavLog.style.display = mostrarLog && e.log.length ? '' : 'none';
    if (mostrarLog) {
      el.log.innerHTML = e.log.slice(-60).map(function (l) {
        return '<div class="' + l.nivel + '">' + l.em.slice(11, 19) + ' ' + escapar(l.texto) + '</div>';
      }).join('');
      el.log.scrollTop = el.log.scrollHeight;
    }

    el.rodape.style.display = (e.itens.length || e.rejeitados.length) ? '' : 'none';
    el.notaRodape.innerHTML = notaRodape(e, f);
  }

  function tituloTopo(e, f) {
    if (f === 'vazio') return 'Lan\u00e7ador FPATMOVFIN';
    if (f === 'rejeitado') return 'Nada a lan\u00e7ar nesta planilha';
    var r = MT.resumo();
    var feitos = r.ok + r.simulado + r.erro + r.pulado;
    /* "Lan\u00e7ando" e "Lote terminado" num ensaio nomeiam justamente o
       que nao aconteceu. O titulo e a primeira coisa que o operador le
       e, com o painel recolhido, quase a unica. */
    var ensaio = e.modo !== 'real';
    if (e.status === 'aguardando') return 'Preciso de voc\u00ea \u2014 ' + (e.indice + 1) + ' de ' + r.total;
    if (f === 'rodando') return (ensaio ? 'Simulando \u2014 ' : 'Lan\u00e7ando \u2014 ') +
      Math.min(e.indice + 1, r.total) + ' de ' + r.total;
    if (f === 'fim') return ensaio ? 'Ensaio terminado \u2014 nada lan\u00e7ado' : 'Lote terminado';
    if (f === 'pausado') return (ensaio ? 'Ensaio pausado \u2014 ' : 'Pausado \u2014 ') + feitos + ' de ' + r.total;
    return 'Conferir o lote';
  }

  /* ---------- cabeca, uma por fase ---------- */
  /* Recado sobre a LEITURA DO ARQUIVO. Aparece em qualquer fase: a
     recusa de trocar de planilha com lote processado chega justamente
     quando ja ha um lote na tela. */
  function blocoRecado(margemAbaixo) {
    if (!recadoArquivo) return '';
    return '<div class="' + (recadoErro ? 'erro-txt' : 'ok-txt') + '" style="margin-' +
      (margemAbaixo ? 'bottom' : 'top') + ':9px">' + escapar(recadoArquivo) + '</div>';
  }

  function montarCabeca(e, f) {
    /* Enquanto a confirmacao esta aberta ela e a unica coisa na cabeca:
       nenhum outro botao compete com ela. */
    if (confirmandoReal) return telaConfirmarReal(e);

    if (f === 'vazio') {
      return '<button class="b p gde" data-acao="escolher">Escolher a planilha de lan\u00e7amento</button>' +
        blocoRecado(false) +
        '<div class="sutil" style="margin-top:9px">Aceita .xlsx (aba LANCAMENTOS), .csv e .txt. ' +
        'Nada \u00e9 enviado para fora: a planilha \u00e9 lida aqui no navegador.</div>';
    }

    if (f === 'rejeitado') {
      return '<div class="perigo"><b>Nenhuma linha desta planilha p\u00f4de ser lan\u00e7ada.</b><br>' +
          'As ' + e.rejeitados.length + ' linha(s) n\u00e3o passaram na confer\u00eancia. Os motivos est\u00e3o ' +
          'na lista abaixo e na planilha de n\u00e3o lan\u00e7ados.</div>' +
        blocoRecado(false) +
        '<div class="col" style="margin-top:10px">' +
          '<button class="b p gde" data-acao="csv">Baixar a lista com os motivos</button>' +
          '<button class="b gde" data-acao="escolher">Escolher outra planilha</button></div>';
    }

    var r = MT.resumo();

    if (f === 'pronto') {
      return '<div class="linha" style="margin-bottom:9px">' +
          '<span class="sutil mono" style="flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap" ' +
            'title="' + escapar(nomeArquivo) + '">' + escapar(nomeArquivo || 'planilha carregada') + '</span>' +
          '<button class="link" data-acao="escolher">trocar planilha</button></div>' +
        blocoRecado(true) +
        blocoNumeros(r) +
        avisoRejeitadas(e) + blocoAvisos(e) + notaReagrupamento(e) +
        '<div class="col" style="margin-top:10px">' +
          '<button class="b v gde" data-acao="real">Lan\u00e7ar de verdade as ' + r.total +
            ' rubricas</button></div>' +
        linkOpcoes();
    }

    if (f === 'rodando' || f === 'pausado') {
      var feitos = r.ok + r.simulado + r.erro + r.pulado;
      var pct = r.total ? Math.round(feitos / r.total * 100) : 0;
      var ehPausa = f === 'pausado';
      return blocoRecado(true) + (e.status === 'aguardando' ? '' : blocoAgora(e, ehPausa)) +
        '<div class="trilho" style="margin:10px 0 7px"><i style="width:' + pct + '%"></i></div>' +
        '<div class="sutil" style="margin-bottom:9px">' + feitos + ' de ' + r.total + ' processados' +
          (r.erro ? ' \u00b7 <b style="color:#8c1d16">' + r.erro + ' n\u00e3o lan\u00e7ado(s)</b>' : '') +
          ' \u00b7 ' + (e.modo === 'real' ? 'gravando de verdade' : 'ensaio, nada \u00e9 gravado') + '</div>' +
        ultimaRecusa(e) +
        '<div class="linha">' +
          (ehPausa
            ? '<button class="b v" data-acao="retomar">Retomar</button>'
            : '<button class="b" data-acao="pausar">Pausar</button>') +
          '<button class="b" data-acao="pular"' + (ehPausa ? ' disabled' : '') + '>Pular esta</button>' +
          (e.passoAPasso ? '<button class="b" data-acao="liberar"' +
            (ehPausa || e.status === 'aguardando' ? ' disabled' : '') + '>Pr\u00f3ximo passo</button>' : '') +
          '<button class="b d" data-acao="parar"' + (ehPausa ? ' disabled' : '') + '>Parar</button>' +
        '</div>' + linkOpcoes();
    }

    // fim
    var ensaioFeito = e.modo !== 'real';
    var concluidos = r.ok + r.simulado;
    var falhou = r.erro + r.pulado + r.pendente;
    /* O aviso de valor do SIAPE e passado automaticamente, entao o
       operador nao o viu passar. Ele tem de saber que houve. */
    var comAviso = e.itens.filter(function (i) { return (i.avisosDoSistema || []).length; });
    var notaAviso = comAviso.length
      ? '<div class="aviso" style="margin-top:10px">' +
          '<b>' + comAviso.length + ' lan\u00e7amento(s) passaram por um aviso do SIAPE</b> ' +
          '\u2014 valor acima do limite. O sistema apenas pediu confirma\u00e7\u00e3o do valor que ' +
          'voc\u00ea informou; o texto de cada um est\u00e1 na lista e no registro completo.</div>'
      : '';
    /* Um ensaio NAO e um lote feito, e a tela tem de dizer isso antes
       do numero. Verde quer dizer "pronto, esta na folha"; num ensaio
       nada esta na folha. E o ensaio terminava num beco: a pessoa
       ficava com uma tela de "pronto" sem nada indicando que faltava
       a metade do trabalho. O passo seguinte fica aqui. */
    var podeRelancar = ensaioFeito && !!ultimoResultado && concluidos > 0;
    var temCsv = falhou || e.rejeitados.length;
    return blocoRecado(true) +
      (ensaioFeito
        ? '<div class="aviso" style="margin-bottom:10px"><b>Isto foi um ensaio: nada entrou ' +
            'na folha.</b> O script percorreu todas as telas e respondeu &ldquo;N\u00e3o ' +
            'confirma&rdquo; no fim de cada lan\u00e7amento.</div>'
        : '') +
      '<div class="numeros" style="grid-template-columns:repeat(2,1fr)">' +
        '<div style="background:' + (ensaioFeito ? '#dfe8fb;border-color:#c2d2f2'
                                                 : '#eaf7f0;border-color:#bfe3cf') + '">' +
          '<b style="color:' + (ensaioFeito ? '#2b4b86' : '#115c37') + '">' + concluidos + '</b>' +
          '<span>' + (ensaioFeito ? 'passariam, nada gravado' : 'gravados no SIAPE') + '</span></div>' +
        '<div style="background:' + (falhou ? '#fdeceb;border-color:#efc9c5' : '#fff') + '">' +
          '<b style="color:' + (falhou ? '#8c1d16' : '#5a6472') + '">' + falhou + '</b>' +
          '<span>' + (ensaioFeito ? 'o SIAPE recusou' : 'n\u00e3o lan\u00e7ados') + '</span></div></div>' +
      (ensaioFeito && falhou
        ? '<div class="sutil" style="margin-top:7px">' + falhou + ' linha(s) o SIAPE recusou no ' +
          'ensaio e vai recusar de novo: corrija a planilha antes de lan\u00e7ar de verdade.</div>'
        : '') +
      '<div class="col" style="margin-top:10px">' +
        (podeRelancar
          ? '<button class="b v gde" data-acao="relancarReal">Lan\u00e7ar de verdade as ' + r.total +
            ' rubricas</button>' : '') +
        (temCsv
          ? '<button class="b' + (podeRelancar ? '' : ' p') + ' gde" data-acao="csv">Baixar a lista ' +
            (ensaioFeito ? 'das recusadas' : 'dos n\u00e3o lan\u00e7ados') + '</button>' : '') +
        '<button class="b' + (podeRelancar || temCsv ? '' : ' p') + ' gde" data-acao="json">' +
          'Baixar o registro completo</button>' +
        '<button class="b gde" data-acao="limpar">Come\u00e7ar outro lote</button>' +
      '</div>' + notaAviso + linkOpcoes();
  }

  function linkOpcoes() {
    return '<div style="margin-top:10px;text-align:center">' +
      '<button class="link" data-acao="opcoes">' +
      (mostrarOpcoes ? 'fechar as op\u00e7\u00f5es' : 'op\u00e7\u00f5es avan\u00e7adas') + '</button></div>';
  }

  /* O lote corre a 8-12 segundos por rubrica, e a linha que falhou rola
     para longe antes de o operador conseguir ler. Esta faixa prende o
     ultimo que o eSIAPE recusou, com o texto dele, ate outro falhar. */
  function ultimaRecusa(e) {
    var falhos = e.itens.filter(function (i) { return i.status === 'erro'; });
    if (!falhos.length) return '';
    var i = falhos[falhos.length - 1];
    var motivo = i.criticaDoSistema || i.mensagem || '';
    return '<div class="perigo" style="margin-bottom:9px">' +
      '<b>\u00daltimo n\u00e3o lan\u00e7ado</b> &mdash; #' + i.ordem + ' <span class="mono">' +
      escapar(i.dados.matricula) + ' ' + i.dados.codigoRubrica + '/' + i.dados.sequencia +
      '</span>' + (falhos.length > 1 ? ' <span class="sutil">(' + falhos.length + ' no total)</span>' : '') +
      '<br>' + escapar(motivo.slice(0, 160)) + '</div>';
  }

  function blocoNumeros(r) {
    return '<div class="numeros">' +
      '<div><b>' + r.total + '</b><span>rubricas</span></div>' +
      '<div><b>' + r.servidores + '</b><span>servidores</span></div>' +
      '<div><b>' + formatarValor(r.valor) + '</b><span>soma R$</span></div></div>';
  }

  /* O que esta acontecendo agora. Clicar aqui recolhe e expande o
     painel - e o jeito mais direto de pedir "me mostra so o essencial". */
  function blocoAgora(e, ehPausa) {
    var it = itemCorrente(e);
    if (!it) return '';
    var d = it.dados;
    return '<div class="agora" data-acao="dobrar" title="Clique para ' +
        (compacto ? 'ver a lista toda' : 'ver s\u00f3 o que est\u00e1 acontecendo') + '">' +
      '<div class="q">' + escapar((d.nome || '(sem nome na planilha)').slice(0, 34)) + '</div>' +
      '<div class="r">' + escapar(d.matricula) + ' \u00b7 ' + d.rendimentoDesconto + ' ' +
        d.codigoRubrica + '/' + d.sequencia + ' \u00b7 R$ ' + formatarValor(d.total) + '</div>' +
      '<div class="f">' + (ehPausa ? '' : '<span class="ponto"></span>') +
        (ehPausa ? 'parado neste lan\u00e7amento' : 'lan\u00e7ando no eSIAPE') +
        ' \u00b7 ' + (compacto ? 'clique para ver a lista' : 'clique para recolher') + '</div>' +
    '</div>';
  }

  function avisoRejeitadas(e) {
    if (!e.rejeitados.length) return '';
    return '<div class="aviso" style="margin-top:9px"><b>' + e.rejeitados.length +
      ' linha(s) n\u00e3o entraram no lote</b> porque n\u00e3o passaram na confer\u00eancia: ' +
      e.rejeitados.slice(0, 3).map(function (x) {
        return 'linha ' + x.linhaPlanilha + ' (' + escapar(x.erros[0]) + ')';
      }).join('; ') + (e.rejeitados.length > 3 ? '; e mais ' + (e.rejeitados.length - 3) + '.' : '.') +
      ' Todas saem na lista dos n\u00e3o lan\u00e7ados.</div>';
  }

  /* Os lotes anteriores. Comecar outro lote nao apaga mais o registro
     do que saiu: ele fica aqui, recuperavel, ate dar lugar ao decimo
     primeiro. E a rede embaixo da rede - a trava de "baixe antes de
     trocar" depende de o download ter funcionado, e o navegador nao
     conta isso para a pagina. */
  function desenharArquivoMorto() {
    var lista = [];
    try { lista = MT.lotesArquivados(); } catch (e) { lista = []; }
    if (!lista.length) {
      el.arquivoMorto.innerHTML = '<div class="sutil" style="margin-top:8px">' +
        'Nenhum lote anterior guardado ainda. Ao come\u00e7ar outro lote, este fica aqui.</div>';
      return;
    }
    el.arquivoMorto.innerHTML =
      '<h4 style="margin:12px 0 7px">Lotes anteriores</h4>' +
      '<div class="sutil" style="margin-bottom:6px">Os ' + lista.length +
        ' \u00faltimo(s) lotes que sa\u00edram da tela. O registro de cada um continua aqui.</div>' +
      lista.map(function (a) {
        var r = a.resumo || {};
        var gravou = (r.ok || 0) + (r.simulado || 0);
        return '<div class="linha" style="padding:5px 0;border-top:1px solid #e2e5ea">' +
          '<div style="flex:1;min-width:0">' +
            '<b style="font-size:11.5px">' + escapar(dataCurta(a.criadoEm)) + '</b>' +
            '<span class="sutil"> &middot; ' + (a.modo === 'real' ? 'real' : 'simula\u00e7\u00e3o') + '</span>' +
            '<div class="sutil">' + gravou + ' gravado(s), ' + ((r.erro || 0) + (r.pulado || 0)) +
              ' n\u00e3o lan\u00e7ado(s)' + (r.valor ? ' &middot; R$ ' + formatarValor(r.valor) : '') + '</div>' +
          '</div>' +
          '<button class="b" data-acao="baixarArquivado" data-id="' + escapar(a.id) + '">Baixar</button>' +
        '</div>';
      }).join('') +
      '<div class="linha" style="margin-top:8px">' +
        '<button class="link vermelho" data-acao="esquecerArquivados">apagar os lotes anteriores</button>' +
      '</div>';
  }

  /* Avisos que a conferencia da planilha gerou: a linha entrou no lote,
     mas com alguma ressalva que o operador precisa ver antes de mandar
     lancar - valor que veio negativo, doc legal divergente entre
     periodos, lancamento repetido. Eram calculados e descartados. */
  function blocoAvisos(e) {
    var todos = [];
    e.itens.forEach(function (i) {
      (i.dados.avisos || []).forEach(function (a) { todos.push({ ordem: i.ordem, texto: a }); });
    });
    if (!todos.length) return '';
    return '<div class="aviso" style="margin-top:9px"><b>' + todos.length +
      ' aviso(s) na confer\u00eancia</b> &mdash; estas linhas entram no lote, mas confira:' +
      '<ul style="margin:5px 0 0;padding-left:18px">' +
      todos.slice(0, 6).map(function (a) {
        return '<li>#' + a.ordem + ' ' + escapar(a.texto) + '</li>';
      }).join('') +
      (todos.length > 6 ? '<li>e mais ' + (todos.length - 6) + '.</li>' : '') +
      '</ul></div>';
  }

  function notaReagrupamento(e) {
    if (!e.reagrupados) return '';
    return '<div class="sutil" style="margin-top:9px">As rubricas foram reunidas por matr\u00edcula para ' +
      'lan\u00e7ar as do mesmo servidor em sequ\u00eancia (' + e.reagrupados + ' mudaram de posi\u00e7\u00e3o). ' +
      'A ordem dentro de cada servidor n\u00e3o mudou.</div>';
  }

  /* ---------- corpo: a lista ---------- */
  function montarCorpo(e, f) {
    if (f === 'rejeitado') {
      return '<div class="falhas">' +
        e.rejeitados.slice(0, 40).map(function (x) {
          return '<div><b>linha ' + escapar(x.linhaPlanilha) +
            (x.matricula ? ' \u00b7 ' + escapar(x.matricula) : '') + '</b>' +
            '<i>' + escapar(x.erros.join('; ')) + '</i></div>';
        }).join('') +
        (e.rejeitados.length > 40
          ? '<div class="sutil">e mais ' + (e.rejeitados.length - 40) + '. Baixe a lista completa.</div>'
          : '') +
      '</div>';
    }
    if (f === 'vazio') {
      return '<div class="vazio">Escolha a planilha para ver aqui a lista do que ser\u00e1 lan\u00e7ado,<br>' +
        'e acompanhar rubrica por rubrica enquanto roda.</div>';
    }

    var falhas = e.itens.filter(function (i) { return i.status === 'erro'; });
    var cabecaFalhas = '';
    if (f === 'fim' && falhas.length) {
      cabecaFalhas = '<div class="falhas"><b style="font-family:inherit;font-size:11.5px">' +
        'O que n\u00e3o entrou:</b>' +
        falhas.slice(0, 6).map(function (i) {
          return '<div><b>' + escapar(i.dados.matricula) + ' \u00b7 ' + i.dados.codigoRubrica + '/' +
            i.dados.sequencia + '</b>' +
            '<i>' + escapar(i.criticaDoSistema || i.mensagem) + '</i></div>';
        }).join('') +
        (falhas.length > 6 ? '<div class="sutil">e mais ' + (falhas.length - 6) +
          '. A lista completa sai no CSV.</div>' : '') +
      '</div>';
    }

    var anterior = null;
    return cabecaFalhas + e.itens.map(function (i) {
      var d = i.dados;
      /* A seta marca a rubrica que sera lancada sem refazer a pesquisa,
         por ser do mesmo servidor da anterior. */
      var encadeia = !e.sempreVoltarAoInicio && anterior &&
                     soDigitos(anterior.dados.matricula) === soDigitos(d.matricula);
      anterior = i;
      var linhas = (d.linhasPlanilha || []).join(',');
      var param = d.tipoLancamento === 'PARAMETRIZADA';
      /* Aviso que o motor passou sozinho. Passar sozinho nao pode ser
         passar em silencio: a linha diz que houve, e o texto literal
         do sistema fica no title, a um passar de mouse. */
      var avisos = i.avisosDoSistema || [];
      var marcaAviso = avisos.length
        ? '<span class="marca av" title="' +
            escapar(avisos.map(function (a) { return a.mensagem; }).join(' | ')) +
            '">aviso do SIAPE</span>'
        : '';
      return '<div class="it' + (i.status === 'rodando' ? ' ativo' : '') +
          (i.status === 'erro' ? ' falhou' : '') + (encadeia ? ' enc' : '') +
          '" data-ordem="' + i.ordem + '">' +
        '<div class="ord">' + i.ordem + (linhas ? '<i title="linha na planilha">L' + escapar(linhas) + '</i>' : '') + '</div>' +
        '<div class="quem"><b>' + escapar((d.nome || '(sem nome)').slice(0, 30)) + '</b>' +
          '<span>' + escapar(d.matricula) + ' \u00b7 ' + d.rendimentoDesconto + ' ' +
            d.codigoRubrica + '/' + d.sequencia + ' \u00b7 ' + periodoCurto(d) +
            (param ? '<span class="marca">param</span>' : '') + marcaAviso + '</span></div>' +
        '<div class="dir"><span class="v">' + formatarValor(d.total) + '</span>' +
          '<span class="e e-' + i.status + '">' + PALAVRA[i.status] + '</span></div>' +
      '</div>';
    }).join('');
  }

  /* A linha corrente tem de estar visivel sem o operador rolar atras
     dela - e o ponto de ter a lista na tela. */
  function rolarAteOCorrente(e) {
    if (compacto) return;
    var it = e.itens.filter(function (i) { return i.status === 'rodando'; })[0];
    if (!it) return;
    var no = el.corpo.querySelector('[data-ordem="' + it.ordem + '"]');
    if (!no) return;
    /* offsetTop e medido a partir do offsetParent, que aqui e a caixa
       inteira (position:fixed) e nao o corpo rolavel - ele inclui a
       barra de titulo, as faixas e a cabeca. Comparar isso com o
       scrollTop do corpo mandava a linha corrente para fora da vista.
       Medir pela diferenca entre os dois retangulos nao tem esse erro. */
    var rc = el.corpo.getBoundingClientRect();
    var rn = no.getBoundingClientRect();
    var alto = rn.top - rc.top + el.corpo.scrollTop;
    var baixo = alto + rn.height;
    if (alto < el.corpo.scrollTop || baixo > el.corpo.scrollTop + el.corpo.clientHeight) {
      el.corpo.scrollTop = Math.max(0, alto - el.corpo.clientHeight / 2 + rn.height / 2);
    }
  }

  function notaRodape(e, f) {
    if (f === 'fim') {
      return e.relatorioBaixado
        ? 'Registro baixado.'
        : '<b style="color:#8a5d05">Baixe o registro antes de limpar o lote.</b>';
    }
    if (e.reagrupados) return 'A seta \u21b3 marca quem segue o mesmo servidor, sem refazer a pesquisa.';
    return e.itens.length + ' lan\u00e7amento(s) \u00b7 L = linha na planilha';
  }

  /* ---------- faixas que interrompem ---------- */
  /* A faixa de lote recuperado nao pode mentir sobre a fase.
     Ela dizia "esta pausado" e oferecia "Retomar de onde parou" em
     QUALQUER lote vindo do armazenamento - inclusive num que ja tinha
     terminado, onde o Retomar nao fazia nada. O que decide e se sobrou
     item na fila, e quem sabe disso e o motor. */
  function desenharRecuperado(e) {
    if (!(e.recuperado && e.itens.length)) { el.faixaRecuperado.style.display = 'none'; return; }
    var feitos = e.itens.filter(function (i) { return i.status !== 'pendente'; }).length;
    var falta = MT.temPendentes(e);
    var quando = escapar(dataCurta(e.criadoEm));
    var corpo, botoes;

    if (!falta) {
      corpo = '<b>Este lote \u00e9 de antes</b>, de ' + quando + ', e j\u00e1 terminou. ' +
        'Os ' + e.itens.length + ' lan\u00e7amentos foram processados.<br>' +
        '<span class="sutil">O resultado e os downloads continuam logo abaixo. ' +
        'Para lan\u00e7ar outra planilha, descarte este.</span>';
      botoes = '';
    } else {
      corpo = '<b>Este lote \u00e9 de antes</b>, de ' + quando + ', e ' +
        (feitos
          ? 'parou no meio. ' + feitos + ' de ' + e.itens.length +
            ' lan\u00e7amentos j\u00e1 foram processados.'
          : 'n\u00e3o chegou a ser processado. Nenhum dos ' + e.itens.length +
            ' lan\u00e7amentos foi feito.') + '<br>' +
        '<span class="sutil">Retomar continua de onde parou. ' +
        'Para lan\u00e7ar outra planilha, descarte este.</span>';
      botoes = '<button class="b v" data-acao="retomar">Retomar de onde parou</button>';

      /* O script foi atualizado no meio deste lote. Quem vai retomar e
         um codigo diferente do que comecou: o operador precisa saber
         disso antes de apertar, e conferir no eSIAPE o ultimo
         lancamento feito. */
      if (e.versaoAnterior) {
        corpo += '<div class="alerta-forte" style="margin-top:8px">' +
          '<b>O script foi atualizado desde que este lote come\u00e7ou</b> ' +
          '(era a vers\u00e3o ' + escapar(e.versaoAnterior) + ', agora \u00e9 a ' +
          escapar(raiz.FPATMOVFIN_VERSAO || '?') + ').<br>' +
          'Antes de retomar, confira no eSIAPE o \u00faltimo lan\u00e7amento processado. ' +
          'Na d\u00favida, baixe a lista dos n\u00e3o lan\u00e7ados e comece um lote novo com ela.</div>';
        botoes = '<button class="b v" data-acao="retomar">Retomar mesmo assim</button>' +
                 '<button class="b" data-acao="csv">Baixar os n\u00e3o lan\u00e7ados</button>';
      }
    }

    el.faixaRecuperado.style.display = '';
    el.faixaRecuperado.innerHTML = corpo +
      '<div class="linha" style="margin-top:8px">' + botoes +
        '<button class="b d" data-acao="descartar">Descartar e come\u00e7ar outro</button></div>';
  }

  function desenharPergunta(e) {
    if (!e.pergunta) { el.faixaPergunta.style.display = 'none'; return; }
    var p = e.pergunta;
    el.faixaPergunta.style.display = '';
    el.faixaPergunta.innerHTML =
      '<div class="alerta-forte">' +
        '<b>O lote parou no lan\u00e7amento ' + p.itemOrdem + '.</b><br>' +
        '<span class="mono">' + escapar(p.matricula) + '</span> \u00b7 rubrica ' +
        '<span class="mono">' + escapar(p.rubrica) + '</span>' +
        (p.nome ? ' \u00b7 ' + escapar(String(p.nome).slice(0, 28)) : '') + '<br>' +
        escapar(p.motivo) + '.' +
        (p.mensagem ? '<span class="cit">' + escapar(p.mensagem) + '</span>' : '<br>') +
        '<b>Leia a tela do eSIAPE antes de decidir.</b> O painel encolheu para n\u00e3o tap\u00e1-la.' +
        (p.semBotao
          /* Tela que o script nao sabe operar: quem resolve e o operador,
             na propria tela. O painel so espera e explica. */
          ? '<div class="linha" style="margin-top:10px">' +
              '<button class="b p" data-acao="seguir">J\u00e1 resolvi no eSIAPE</button>' +
              '<button class="b d" data-acao="abandonar">N\u00e3o lan\u00e7ar este</button></div>' +
            '<div class="sutil" style="margin-top:7px">N\u00e3o reconheci nenhum bot\u00e3o nesta tela, ' +
              'ent\u00e3o n\u00e3o vou tocar nela. <b>Resolva o lan\u00e7amento no pr\u00f3prio eSIAPE</b> \u2014 confirme ' +
              'ou cancele por l\u00e1 \u2014 e ent\u00e3o clique em <i>J\u00e1 resolvi no eSIAPE</i>. Se o sistema ' +
              'tiver avan\u00e7ado, o lote continua da\u00ed; se voc\u00ea cancelou e ele voltou, este lan\u00e7amento ' +
              'fica para voc\u00ea conferir e o lote segue para o pr\u00f3ximo \u2014 eu n\u00e3o refa\u00e7o na marra o que ' +
              'voc\u00ea acabou de desfazer. <i>N\u00e3o lan\u00e7ar este</i> marca s\u00f3 este como n\u00e3o lan\u00e7ado.</div>'
          : '<div class="linha" style="margin-top:10px">' +
              '<button class="b p" data-acao="seguir">Confirmar e seguir</button>' +
              '<button class="b d" data-acao="abandonar">N\u00e3o lan\u00e7ar este</button></div>' +
            '<div class="sutil" style="margin-top:7px">Seguir aciona <span class="mono">' +
              escapar(p.sugerido) + '</span> e continua este mesmo lan\u00e7amento de onde parou. ' +
              'N\u00e3o lan\u00e7ar abandona s\u00f3 ele \u2014 nada foi gravado \u2014 e passa ao pr\u00f3ximo.</div>') +
      '</div>';
  }

  /* ----------------------------------------------------------------
   * Auxiliares
   * ---------------------------------------------------------------- */
  function soDigitos(s) { return String(s == null ? '' : s).replace(/\D+/g, ''); }

  /* "01/11 a 31/12/26" - o intervalo que o lancamento cobre, nao a
     ordem em que os periodos vieram na planilha. */
  function periodoCurto(d) {
    var ps = (d && d.periodos) || [];
    if (!ps.length) return '';
    var chave = function (x) { return x.aaaa + x.mm + x.dd; };
    var ini = ps[0].inicio, fim = ps[0].fim;
    for (var i = 1; i < ps.length; i++) {
      if (chave(ps[i].inicio) < chave(ini)) ini = ps[i].inicio;
      if (chave(ps[i].fim) > chave(fim)) fim = ps[i].fim;
    }
    return ini.dd + '/' + ini.mm + ' a ' + fim.dd + '/' + fim.mm + '/' + fim.aaaa.slice(2) +
           (ps.length > 1 ? ' (' + ps.length + ' per\u00edodos)' : '');
  }

  function dataCurta(iso) {
    if (!iso) return '';
    var d = new Date(iso);
    if (isNaN(d.getTime())) return '';
    var p2 = function (x) { return String(x).padStart(2, '0'); };
    return p2(d.getDate()) + '/' + p2(d.getMonth() + 1) + ' \u00e0s ' + p2(d.getHours()) + ':' + p2(d.getMinutes());
  }

  function formatarValor(n) {
    return (n || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function carimbo() {
    var d = new Date(), p = function (x) { return String(x).padStart(2, '0'); };
    return d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + '-' + p(d.getHours()) + p(d.getMinutes());
  }

  function baixar(nome, conteudo, tipo) {
    /* BOM so no CSV, onde o Excel precisa dele para ler os acentos. No
       JSON ele atrapalha: qualquer leitor que use JSON.parse engasga no
       primeiro caractere, e e assim que o relatorio e analisado. */
    var bom = /csv/i.test(tipo) ? '\ufeff' : '';
    var blob = new Blob([bom + conteudo], { type: tipo + ';charset=utf-8' });
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = nome;
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  }

  function escapar(s) {
    return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c];
    });
  }

  /* ------------------------------------------------------------------
   * Arrastar o painel.
   *
   * Com mousemove na janela o arrasto morre no primeiro iframe que o
   * cursor atravessa - e a tela do eSIAPE e toda feita de iframes.
   * setPointerCapture resolve: enquanto o botao esta apertado, todo
   * movimento do ponteiro vai para a barra de titulo, nao importa o
   * que estiver por baixo.
   * ---------------------------------------------------------------- */

  var posicaoManual = false;

  function manterNaTela() {
    if (!posicaoManual || !el.caixa) return;
    var r = el.caixa.getBoundingClientRect();
    var margem = 8;
    var maxX = Math.max(margem, raiz.innerWidth - r.width - margem);
    var maxY = Math.max(margem, raiz.innerHeight - r.height - margem);
    el.caixa.style.left = Math.min(Math.max(margem, r.left), maxX) + 'px';
    el.caixa.style.top = Math.min(Math.max(margem, r.top), maxY) + 'px';
  }

  function arrastar() {
    var dx = 0, dy = 0, idPonteiro = null, alturaTravada = false;

    el.topo.addEventListener('pointerdown', function (ev) {
      if (ev.target && ev.target.tagName === 'BUTTON') return;
      if (ev.button !== 0) return;

      var r = el.caixa.getBoundingClientRect();
      dx = ev.clientX - r.left;
      dy = ev.clientY - r.top;

      /* Troca a ancoragem direita/baixo por esquerda/topo ANTES do
         primeiro movimento, nas coordenadas atuais: sem isso o painel
         pula ao comecar o arrasto. */
      el.caixa.style.left = r.left + 'px';
      el.caixa.style.top = r.top + 'px';
      el.caixa.style.right = 'auto';
      el.caixa.style.bottom = 'auto';
      posicaoManual = true;
      /* A altura so e travada no PRIMEIRO movimento de verdade. Travar
         ja no clique fazia um clique simples na barra congelar a altura
         de entao - e depois de recolher e expandir o corpo ficava com
         zero pixel, com a lista invisivel e sem rolagem. */
      alturaTravada = false;

      idPonteiro = ev.pointerId;
      el.topo.setPointerCapture(idPonteiro);
      el.topo.style.cursor = 'grabbing';
      ev.preventDefault();
    });

    el.topo.addEventListener('pointermove', function (ev) {
      if (idPonteiro === null || ev.pointerId !== idPonteiro) return;
      var r = el.caixa.getBoundingClientRect();
      if (!alturaTravada) { el.caixa.style.height = r.height + 'px'; alturaTravada = true; }
      var margem = 8;
      var x = Math.min(Math.max(margem, ev.clientX - dx), Math.max(margem, raiz.innerWidth - r.width - margem));
      var y = Math.min(Math.max(margem, ev.clientY - dy), Math.max(margem, raiz.innerHeight - r.height - margem));
      el.caixa.style.left = x + 'px';
      el.caixa.style.top = y + 'px';
      ev.preventDefault();
    });

    function soltar(ev) {
      if (idPonteiro === null) return;
      try { el.topo.releasePointerCapture(idPonteiro); } catch (e) {}
      idPonteiro = null;
      el.topo.style.cursor = '';
      manterNaTela();
      if (ev) ev.preventDefault();
    }

    el.topo.addEventListener('pointerup', soltar);
    el.topo.addEventListener('pointercancel', soltar);
    el.topo.addEventListener('lostpointercapture', function () { soltar(null); });

    /* Duplo clique na barra devolve o painel ao canto de origem. */
    el.topo.addEventListener('dblclick', function (ev) {
      if (ev.target && ev.target.tagName === 'BUTTON') return;
      el.caixa.style.left = ''; el.caixa.style.top = '';
      el.caixa.style.right = ''; el.caixa.style.bottom = '';
      el.caixa.style.height = '';
      posicaoManual = false;
    });

    raiz.addEventListener('resize', manterNaTela);
  }

  raiz.FPATMOVFIN_PAINEL = { montar: montar, desenhar: desenhar, ambiente: ambiente };
  if (typeof module !== 'undefined' && module.exports) module.exports = raiz.FPATMOVFIN_PAINEL;

})(typeof globalThis !== 'undefined' ? globalThis : this);


/* ====== src/main.js ====== */
/* =====================================================================
 * BOOTSTRAP
 * ---------------------------------------------------------------------
 * Roda apenas no frame de topo (@noframes). Da ali ele alcanca os
 * iframes das telas, que sao do mesmo dominio.
 *
 * O painel so aparece quando a transacao corrente e FPATMOVFIN - ou
 * enquanto um lote estiver em andamento, para o operador nao perder o
 * controle se o sistema navegar sozinho.
 * ===================================================================== */

(function (raiz) {
  'use strict';

  /* Uma copia so por pagina.

     Na maquina de quem desenvolve convivem duas instalacoes: a
     publicada (a mesma dos colegas) e a [DEV]. Com as duas ligadas,
     seriam dois paineis e DOIS MOTORES olhando o mesmo eSIAPE - e cada
     um com o seu armazenamento, porque o Tampermonkey separa o GM_* por
     script. Um lote poderia ser retomado pelo motor que nao o comecou.
     A primeira que chega marca a pagina; a outra fica quieta. */
  var MARCA = 'data-fpatmovfin';
  var raizDoc = document.documentElement;
  if (raizDoc.hasAttribute(MARCA)) {
    console.warn('[FPATMOVFIN] outra copia do script ja esta rodando nesta pagina (versao ' +
                 raizDoc.getAttribute(MARCA) + '). Esta (versao ' + (raiz.FPATMOVFIN_VERSAO || '?') +
                 ') nao vai iniciar. Desligue uma das duas no Tampermonkey.');
    return;
  }
  raizDoc.setAttribute(MARCA, raiz.FPATMOVFIN_VERSAO || '?');

  var CIS = raiz.FPATMOVFIN_CIS;
  var MT = raiz.FPATMOVFIN_MOTOR;
  var PN = raiz.FPATMOVFIN_PAINEL;

  /* Armazenamento: GM_* quando disponivel (sobrevive a F5 e a fechar a
     aba), sessionStorage como alternativa no clone de teste. */
  MT.configurarArmazenamento({
    guardar: function (chave, valor) {
      var s = JSON.stringify(valor);
      if (typeof GM_setValue === 'function') GM_setValue(chave, s);
      else raiz.sessionStorage.setItem(chave, s);
    },
    recuperar: function (chave) {
      var s = (typeof GM_getValue === 'function') ? GM_getValue(chave, null)
                                                  : raiz.sessionStorage.getItem(chave);
      return s ? JSON.parse(s) : null;
    },
    limpar: function (chave) {
      if (typeof GM_deleteValue === 'function') GM_deleteValue(chave);
      else raiz.sessionStorage.removeItem(chave);
    },
  });

  var montado = false;
  var hospedeiro = function () { return document.getElementById('fpatmovfin-painel'); };

  function deveMostrar() {
    /* Fora do FPATMOVFIN o painel so aparece enquanto o lote esta EM
       ANDAMENTO - rodando, ou parado esperando resposta do operador.
       Nesses dois casos ele precisa estar a mao mesmo que o sistema
       navegue sozinho, porque e por ali que se manda parar.

       "pausado" e "concluido" duram a sessao inteira, e incluir os dois
       fazia o painel seguir o operador por toda transacao depois de
       qualquer lote. O estado sobrevive guardado: ao voltar ao
       FPATMOVFIN o lote reaparece inteiro, e o registro de quem ja
       terminou fica no arquivo morto. */
    var s = MT.estado.status;
    if (s === 'rodando' || s === 'aguardando') return true;
    var tela = CIS.telaAtual();
    if (!tela) return false;
    if (CIS.estaNoFpatmovfin(tela)) return true;
    // no clone de teste o painel fica sempre disponivel
    return /^localhost(:\d+)?$|^127\.0\.0\.1(:\d+)?$/.test(raiz.location.host);
  }

  function vigiar() {
    var mostrar = false;
    try { mostrar = deveMostrar(); } catch (e) { mostrar = false; }

    if (mostrar && !montado) { PN.montar(); montado = true; }
    var h = hospedeiro();
    if (h) h.style.display = mostrar ? '' : 'none';
  }

  function iniciar() {
    if (MT.restaurar()) {
      // nunca retoma sozinho: o operador decide, ja sabendo onde parou
      console.info('[FPATMOVFIN] lote anterior recuperado em pausa:', MT.estado.id);
    }
    vigiar();
    setInterval(vigiar, 1200);
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', iniciar);
  else iniciar();

  // atalho de depuracao: window.FPATMOVFIN no console do frame de topo
  raiz.FPATMOVFIN = { CIS: CIS, MOTOR: MT, PAINEL: PN, PLANILHA: raiz.FPATMOVFIN_PLANILHA,
                      CONTRATO: raiz.FPATMOVFIN_CONTRATO };

})(typeof globalThis !== 'undefined' ? globalThis : this);

