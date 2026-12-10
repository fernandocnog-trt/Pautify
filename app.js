/* =========================================================
   Pauta da Sessão — lógica da página
   Etapa 1: importa .docx/.xlsx → interpreta colunas → painel de confirmação
   Etapa 2: layout otimizado com "Decisão e observações",
            salvamento automático (localStorage), impressão A4 e exportação .xlsx
   ========================================================= */
(function () {
  'use strict';

  const STORAGE_KEY = 'pautaSessao.v1';
  const LABELS_KEY = 'pautaSessao.relatores.v1';
  const GUIDE_KEY = 'pautaSessao.guia.v1';
  const GUIDE_CLASSES = ['is-guide-active', 'is-guide-next', 'is-guide-upcoming'];
  const DEFAULT_OBS = 'Sem divergência lançada até às 15h00.';
  const OBS_PLACEHOLDER = 'Registre aqui eventuais divergências de outros vogais ou clique em “Usar padrão”…';
  const LIBS = {
    xlsx: 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js',
    mammoth: 'https://cdn.jsdelivr.net/npm/mammoth@1.8.0/mammoth.browser.min.js'
  };
  const EXPORT_HEADERS = [
    'ORDEM', 'PAUTA', 'RELATOR', 'PROCESSO', 'ADVOGADO',
    'MODALIDADE', 'PARTE', 'DECISÃO', 'OBSERVAÇÕES SOBRE DIVERGÊNCIAS'
  ];
  const MOD_NAMES = { V: 'Virtual', P: 'Presencial' };
  const COLUMN_NAMES = { ordem: 'Ordem', pauta: 'Pauta', relator: 'Relator', processo: 'Processo', advogado: 'Advogado', modalidade: 'Modalidade', parte: 'Parte' };
  const MAX_BACKUP_BYTES = 5 * 1024 * 1024; // 5 MB
  const FOCUSABLE_SELECTOR = 'a[href], button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])';

  /* ---------------------------------------------------------
     Funções puras (interpretação da tabela)
     --------------------------------------------------------- */
  const norm = s => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  const clean = s => String(s ?? '').replace(/ /g, ' ').replace(/[ \t]+/g, ' ').trim();
  const splitLines = s => String(s ?? '').split(/\r?\n/).map(clean).filter(Boolean);
  const oneLine = s => splitLines(s).join(' ');

  function headerKey(h) {
    const n = norm(h);
    if (!n) return null;
    if (n.startsWith('DESFECHO') || n.startsWith('DECISAO')) return 'desfecho';
    if (n.startsWith('OBS')) return 'obs';
    if (n.startsWith('ORDEM')) return 'ordem';
    if (n.startsWith('PAUTA')) return 'pauta';
    if (n.startsWith('RELATOR')) return 'relator';
    if (n.startsWith('PROCESSO')) return 'processo';
    if (n.startsWith('ADVOGAD')) return 'advogado';
    if (n.startsWith('MODALIDADE')) return 'modalidade';
    if (n.startsWith('PARTE')) return 'parte';
    return null;
  }

  function findHeader(rows) {
    for (let i = 0; i < Math.min(rows.length, 40); i++) {
      const map = {};
      (rows[i] || []).forEach((cell, j) => {
        const k = headerKey(cell);
        if (k && !(k in map)) map[k] = j;
      });
      if ('processo' in map && Object.keys(map).length >= 3) return { index: i, map };
    }
    return null;
  }

  function fmtOrdem(v) {
    const s = oneLine(v);
    const m = s.match(/^(\d+)\s*[°ºo]?\.?$/i);
    return m ? m[1] + 'º' : s;
  }

  function fmtPauta(v) {
    const s = oneLine(v);
    return /^\d$/.test(s) ? '0' + s : s;
  }

  /* Pareia, de cima para baixo, cada advogado com a sua parte (1 linha = 1 sustentação) */
  function pairUp(partes, advogados) {
    const n = Math.max(partes.length, advogados.length);
    const out = [];
    for (let i = 0; i < n; i++) out.push({ parte: partes[i] || '', advogado: advogados[i] || '', modalidade: '' });
    return out;
  }

  /* "v", "Virtual" → "V" · "p", "Presencial" → "P" · outros valores são mantidos */
  function normMod(v) {
    const n = norm(v);
    if (!n) return '';
    if (n === 'V' || n.startsWith('VIRT')) return 'V';
    if (n === 'P' || n.startsWith('PRES')) return 'P';
    return clean(v).toUpperCase();
  }

  /* Célula de modalidade → lista na ordem vertical ("V\nV\nP" ou "V V P" → [V, V, P]) */
  function splitMods(s) {
    return splitLines(s)
      .flatMap(l => (/^[vp]([\s,;\/]+[vp])+$/i.test(l) ? l.split(/[\s,;\/]+/) : [l]))
      .map(normMod)
      .filter(Boolean);
  }

  /* Regra da pauta: uma única marcação vale para todas as sustentações do processo;
     havendo mais de uma, segue estritamente a ordem vertical dos advogados.
     Retorna false quando a quantidade não fecha (para gerar aviso). */
  function assignMods(linhas, mods) {
    if (!linhas.length && mods.length) linhas.push({ parte: '', advogado: '', modalidade: '' });
    linhas.forEach((l, i) => { l.modalidade = (mods.length === 1 ? mods[0] : mods[i]) || ''; });
    return mods.length === 1 || mods.length === linhas.length;
  }

  /* 0 = fonte normal … 3 = mais compacta (muitas sustentações ou linhas longas) */
  function partyDensity(partes) {
    const n = partes.length;
    const longest = Math.max(0, ...partes.map(p => (p.advogado || '').length + (p.parte || '').length));
    if (n >= 7) return 3;
    if (n >= 5 || (n >= 3 && longest > 70)) return 2;
    if (n >= 3 || longest > 70) return 1;
    return 0;
  }

  /* Converte sessões salvas no formato antigo (modalidade única por processo) */
  function migrate(session) {
    (session.items || []).forEach(it => {
      it.partes = it.partes || [];
      if ('modalidade' in it) {
        assignMods(it.partes, splitMods(it.modalidade));
        delete it.modalidade;
      }
      it.partes.forEach(p => { if (p.modalidade == null) p.modalidade = ''; });
    });
    return session;
  }

  function rowsToSession(rows, fallbackTitle) {
    const header = findHeader(rows);
    if (!header) {
      throw new Error('Não encontrei o cabeçalho da tabela (ORDEM, PAUTA, RELATOR, PROCESSO, ADVOGADO, MODALIDADE, PARTE). Verifique se o arquivo contém a tabela da pauta.');
    }
    const { index, map } = header;

    let title = '';
    for (let i = 0; i < index && !title; i++) {
      const t = (rows[i] || []).map(oneLine).filter(Boolean).join(' ');
      if (t) title = t;
    }

    const get = (r, k) => (k in map ? String(r[map[k]] ?? '') : '');
    const items = [];
    const warnings = [];

    for (let i = index + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const processo = oneLine(get(r, 'processo'));
      const ordem = fmtOrdem(get(r, 'ordem'));
      const pairs = pairUp(splitLines(get(r, 'parte')), splitLines(get(r, 'advogado')));
      const mods = splitMods(get(r, 'modalidade'));

      // Linha de continuação (células mescladas): só partes/advogados → anexa ao processo anterior
      if (!processo && !ordem) {
        if (items.length) {
          items[items.length - 1].partes.push(...pairs);
          items[items.length - 1]._mods.push(...mods);
        }
        continue;
      }

      const item = {
        id: 'i' + items.length + '-' + Date.now().toString(36),
        ordem,
        pauta: fmtPauta(get(r, 'pauta')),
        relator: oneLine(get(r, 'relator')),
        processo,
        partes: pairs,
        _mods: mods,
        desfecho: String(get(r, 'desfecho')).trim(),
        obs: oneLine(get(r, 'obs'))
      };
      if (!processo) warnings.push(`Ordem ${ordem}: sem número de processo.`);
      items.push(item);
    }

    items.forEach(it => {
      const ref = `Ordem ${it.ordem || '?'} (${it.processo})`;
      const mods = it._mods;
      delete it._mods;
      const ok = assignMods(it.partes, mods);
      if (mods.length && !ok) {
        warnings.push(`${ref}: ${mods.length} modalidade(s) para ${it.partes.length} sustentação(ões) — atribuídas de cima para baixo; confira.`);
      } else if (!mods.length && 'modalidade' in map && it.partes.length) {
        warnings.push(`${ref}: modalidade não informada.`);
      }
      const nP = it.partes.filter(p => p.parte).length;
      const nA = it.partes.filter(p => p.advogado).length;
      if (nP && nA && nP !== nA) {
        warnings.push(`${ref}: ${nP} parte(s) e ${nA} advogado(s) — pareados pela ordem das linhas.`);
      }
    });

    if (!items.length) throw new Error('A tabela foi encontrada, mas não há processos abaixo do cabeçalho.');

    return {
      version: 1,
      title: title || fallbackTitle || 'Sessão',
      items,
      warnings,
      columns: Object.keys(map)
    };
  }

  /* Preserva decisões já digitadas ao reimportar a MESMA sessão (mesmo título) */
  function mergePrevious(next, prev) {
    if (!prev || !prev.items || norm(prev.title) !== norm(next.title)) return 0;
    const byProc = new Map(prev.items.map(it => [norm(it.processo), it]));
    let kept = 0;
    next.items.forEach(it => {
      const old = byProc.get(norm(it.processo));
      if (!old) return;
      let touched = false;
      if (!it.desfecho && old.desfecho) { it.desfecho = old.desfecho; touched = true; }
      if (!it.obs && old.obs) { it.obs = old.obs; touched = true; }
      if (touched) kept++;
    });
    return kept;
  }

  /* Próxima ordem crescente ("12º" → "13º"), imune a valores não numéricos */
  function nextOrdem(items) {
    const nums = (items || [])
      .map(it => parseInt(String(it.ordem || '').replace(/[^\d]/g, ''), 10))
      .filter(n => Number.isFinite(n) && n > 0);
    const max = nums.length ? Math.max(...nums) : (items ? items.length : 0);
    return (max + 1) + 'º';
  }

  /* Alternância determinística da modalidade: V ↔ P (vazio/desconhecido → V) */
  function nextModality(current) {
    return normMod(current) === 'V' ? 'P' : 'V';
  }

  /* Valida e constrói item manual mantendo a lógica pura testável em Node */
  function validateManualItem(draft, existingItems = []) {
    const processo = oneLine(draft.processo);
    if (!processo) {
      return { ok: false, field: 'processo', error: 'Informe o número do processo.' };
    }

    const ordem = fmtOrdem(draft.ordem) || nextOrdem(existingItems);
    const dupOrdem = existingItems.some(it => norm(it.ordem) && norm(it.ordem) === norm(ordem));
    if (dupOrdem) {
      return {
        ok: false,
        field: 'ordem',
        error: `A ordem ${ordem} já existe na pauta. Informe outra ou deixe o campo em branco para usar ${nextOrdem(existingItems)}.`
      };
    }

    const rawPartes = Array.isArray(draft.partes) ? draft.partes : [];
    const filled = rawPartes
      .map((p, idx) => ({
        idx,
        modalidade: normMod(p.modalidade) || 'V',
        advogado: oneLine(p.advogado),
        parte: oneLine(p.parte)
      }))
      .filter(p => p.advogado || p.parte);

    if (!filled.length) {
      return { ok: false, field: 'advogado', rowIndex: 0, error: 'Informe ao menos um advogado para a sustentação.' };
    }
    const missingAdv = filled.find(p => !p.advogado);
    if (missingAdv) {
      return { ok: false, field: 'advogado', rowIndex: missingAdv.idx, error: 'Informe o nome do advogado em todas as linhas preenchidas.' };
    }

    const duplicateProcesso = existingItems.some(it => norm(it.processo) && norm(it.processo) === norm(processo));
    const item = {
      id: 'm-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 6),
      ordem,
      pauta: fmtPauta(draft.pauta),
      relator: oneLine(draft.relator),
      processo,
      partes: filled.map(({ modalidade, advogado, parte }) => ({ modalidade, advogado, parte })),
      desfecho: '',
      obs: '',
      manual: true
    };

    return { ok: true, item, duplicateProcesso };
  }

  /* Envelope portável versionado para backup (.json) */
  function createBackupPayload(session, labels, guideOn) {
    return {
      app: 'pautaSessao',
      backupVersion: 1,
      exportedAt: new Date().toISOString(),
      session,
      relatorLabels: labels || {},
      guideEnabled: guideOn !== false
    };
  }

  /* Valida, sanitiza e migra um backup .json restaurado */
  function parseBackupPayload(raw) {
    if (!raw || typeof raw !== 'object') {
      throw new Error('Arquivo de backup inválido ou corrompido.');
    }
    const isEnvelope = raw.app === 'pautaSessao' && raw.session && typeof raw.session === 'object';
    const src = isEnvelope ? raw.session : raw;

    if (!Array.isArray(src.items) || !src.items.length) {
      throw new Error('O arquivo selecionado não contém uma sessão válida com processos.');
    }

    const session = migrate({
      version: 1,
      title: oneLine(src.title) || 'Sessão restaurada',
      sourceName: src.sourceName || 'Backup (.json)',
      importedAt: src.importedAt || new Date().toISOString(),
      updatedAt: src.updatedAt || raw.exportedAt || new Date().toISOString(),
      items: src.items.map((it, idx) => ({
        id: it.id || ('i' + idx + '-' + Date.now().toString(36)),
        ordem: fmtOrdem(it.ordem || String(idx + 1)),
        pauta: fmtPauta(it.pauta || ''),
        relator: oneLine(it.relator || ''),
        processo: oneLine(it.processo || ''),
        partes: Array.isArray(it.partes)
          ? it.partes.map(p => ({
              parte: oneLine(p.parte || ''),
              advogado: oneLine(p.advogado || ''),
              modalidade: normMod(p.modalidade || '')
            }))
          : [],
        ...('modalidade' in it ? { modalidade: it.modalidade } : {}),
        desfecho: String(it.desfecho ?? ''),
        obs: String(it.obs ?? ''),
        ...(it.manual ? { manual: true } : {})
      }))
    });

    return {
      session,
      relatorLabels: isEnvelope && raw.relatorLabels && typeof raw.relatorLabels === 'object' ? raw.relatorLabels : null,
      guideEnabled: isEnvelope && typeof raw.guideEnabled === 'boolean' ? raw.guideEnabled : null
    };
  }

  /* Pluralização elegante para textos formais da interface e do relatório */
  function plural(n, singular, pluralForm) {
    return `${n} ${n === 1 ? singular : pluralForm}`;
  }

  /* Fonte única de verdade: um processo está completo quando ambos os campos estão preenchidos */
  function isItemComplete(it) {
    return Boolean(String(it?.desfecho ?? '').trim() && String(it?.obs ?? '').trim());
  }

  function countCompleted(items) {
    return (items || []).reduce((acc, it) => acc + (isItemComplete(it) ? 1 : 0), 0);
  }

  /* Audita a pauta em O(n) e identifica Decisão e/ou Observações sobre divergências em branco */
  function collectPendingItems(items) {
    const out = [];
    (items || []).forEach((it, idx) => {
      const missingDesfecho = !String(it?.desfecho ?? '').trim();
      const missingObs = !String(it?.obs ?? '').trim();
      if (!missingDesfecho && !missingObs) return;

      const status = (missingDesfecho && missingObs)
        ? 'both'
        : (missingDesfecho ? 'desfecho' : 'obs');

      const statusLabel = status === 'both'
        ? 'Decisão e Observações sobre divergências em branco'
        : status === 'desfecho'
          ? 'Decisão em branco'
          : 'Observações sobre divergências em branco';

      out.push({
        index: idx + 1,
        id: it.id,
        ordem: it.ordem || `${idx + 1}º`,
        pauta: it.pauta || '',
        processo: it.processo || '—',
        relator: it.relator || '',
        missingDesfecho,
        missingObs,
        status,
        statusLabel
      });
    });
    return out;
  }

  /* Gera conteúdo de relatório .txt (CRLF) para conferência de pendências */
  function formatPendingReportTxt(session, pendings, generatedAt = new Date()) {
    const dt = generatedAt.toLocaleString('pt-BR');
    const total = (session?.items || []).length;
    const bothCount = pendings.filter(p => p.status === 'both').length;
    const decCount = pendings.filter(p => p.status === 'desfecho').length;
    const obsCount = pendings.filter(p => p.status === 'obs').length;

    const lines = [
      'RELATÓRIO DE PENDÊNCIAS DA PAUTA',
      '============================================================',
      `Sessão: ${session?.title || 'Sessão'}`,
      `Gerado em: ${dt}`,
      `Resumo: ${plural(pendings.length, 'processo pendente', 'processos pendentes')} de ${total}`,
      `  - Ambos os campos em branco: ${bothCount}`,
      `  - Apenas Decisão em branco: ${decCount}`,
      `  - Apenas Observações sobre divergências em branco: ${obsCount}`,
      '============================================================',
      ''
    ];

    pendings.forEach((p, i) => {
      const pautaTxt = p.pauta ? `Pauta ${p.pauta}` : 'Pauta não informada';
      lines.push(`${i + 1}. ${pautaTxt} | Ordem: ${p.ordem}`);
      lines.push(`   Processo: ${p.processo}`);
      if (p.relator) lines.push(`   Relator(a): ${p.relator}`);
      lines.push(`   Pendência: ${p.statusLabel}`);
      lines.push('');
    });

    return lines.join('\r\n');
  }

  const api = {
    norm, headerKey, findHeader, fmtOrdem, fmtPauta, pairUp, normMod, splitMods,
    assignMods, partyDensity, migrate, rowsToSession, mergePrevious,
    nextOrdem, nextModality, validateManualItem, createBackupPayload, parseBackupPayload,
    plural, isItemComplete, countCompleted, collectPendingItems, formatPendingReportTxt
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  if (typeof document === 'undefined') return; // execução em Node (testes)

  /* ---------------------------------------------------------
     Leitura de arquivos
     --------------------------------------------------------- */
  const loaded = {};
  function loadScript(key) {
    if (!loaded[key]) {
      loaded[key] = new Promise((resolve, reject) => {
        const s = document.createElement('script');
        s.src = LIBS[key];
        s.onload = resolve;
        s.onerror = () => { delete loaded[key]; reject(new Error('Não foi possível carregar a biblioteca de leitura. Verifique a conexão com a internet.')); };
        document.head.appendChild(s);
      });
    }
    return loaded[key];
  }

  function cellText(td) {
    const ps = td.querySelectorAll('p, li');
    if (ps.length) return Array.from(ps, p => p.textContent).join('\n');
    return td.textContent;
  }

  function tableToRows(table) {
    const grid = [];
    Array.from(table.rows).forEach((tr, ri) => {
      grid[ri] = grid[ri] || [];
      let ci = 0;
      Array.from(tr.cells).forEach(td => {
        while (grid[ri][ci] !== undefined) ci++;
        const text = cellText(td);
        const rs = Math.max(1, td.rowSpan || 1);
        const cs = Math.max(1, td.colSpan || 1);
        for (let r = 0; r < rs; r++) {
          grid[ri + r] = grid[ri + r] || [];
          for (let c = 0; c < cs; c++) grid[ri + r][ci + c] = (r === 0 && c === 0) ? text : '';
        }
        ci += cs;
      });
    });
    return grid.map(row => Array.from(row, v => v ?? ''));
  }

  async function readDocx(buf) {
    await loadScript('mammoth');
    const { value } = await window.mammoth.convertToHtml({ arrayBuffer: buf });
    const doc = new DOMParser().parseFromString(value, 'text/html');
    const tables = Array.from(doc.querySelectorAll('table'));
    for (const table of tables) {
      const rows = tableToRows(table);
      if (!findHeader(rows)) continue;
      // título: parágrafo antes da tabela que mencione "Sessão" (ou o 1º não vazio)
      const before = [];
      for (const el of doc.body.children) {
        if (el === table || el.contains(table)) break;
        const t = el.textContent.trim();
        if (t) before.push(t);
      }
      const title = before.find(t => /sess[aã]o/i.test(t)) || before[0] || '';
      return title ? [[title], ...rows] : rows;
    }
    throw new Error('Não encontrei, no documento Word, uma tabela com as colunas da pauta.');
  }

  async function readSheet(buf) {
    await loadScript('xlsx');
    const wb = window.XLSX.read(buf, { type: 'array' });
    for (const name of wb.SheetNames) {
      const rows = window.XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: false, defval: '', blankrows: false });
      if (findHeader(rows)) return rows;
    }
    throw new Error('Não encontrei, na planilha, uma aba com as colunas da pauta.');
  }

  /* ---------------------------------------------------------
     Estado e persistência
     --------------------------------------------------------- */
  const $ = (sel, el = document) => el.querySelector(sel);
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  function loadJSON(key) {
    try { return JSON.parse(localStorage.getItem(key)); } catch { return null; }
  }

  let state = null;     // sessão em edição (persistida)
  let pending = null;   // sessão recém-importada aguardando confirmação
  let relatorLabels = loadJSON(LABELS_KEY) || {};
  let saveTimer = null;
  let guideEnabled = loadJSON(GUIDE_KEY) !== false; // ativo por padrão
  let guideCursor = 0;
  let guideFields = [];   // cache ordenado dos textareas da sessão renderizada
  let guideMarked = [];   // até 3 nós estilizados atualmente (limpeza O(1))
  let guideRafId = null;  // controle de cancelamento do rAF pendente em focusout
  let pendingCheckContext = null; // { actionKey, pendings, origin, confirmed, reportDownloaded }

  const els = {
    fileInput: $('#fileInput'),
    dropzone: $('#dropzone'),
    panel: $('#confirmPanel'),
    stageUpload: $('#stageUpload'),
    stageEditor: $('#stageEditor'),
    title: $('#sessionTitle'),
    cards: $('#cards'),
    guideBar: $('#guideBar'),
    guideToggle: $('#guideToggle'),
    status: $('#saveStatus'),
    toast: $('#toast'),
    btnImport: $('#btnImport'),
    btnPrint: $('#btnPrint'),
    btnExport: $('#btnExport'),
    btnReset: $('#btnReset'),
    step1: $('#step1'),
    step2: $('#step2'),
    btnBackup: $('#btnBackup'),
    backupInput: $('#backupInput'),
    modalBackup: $('#modalBackup'),
    backupSummary: $('#backupSummary'),
    btnDownloadBackup: $('#btnDownloadBackup'),
    backupDropzone: $('#backupDropzone'),
    backupError: $('#backupError'),
    btnAddProcess: $('#btnAddProcess'),
    modalAddProcess: $('#modalAddProcess'),
    addProcessForm: $('#addProcessForm'),
    addOrdem: $('#addOrdem'),
    addPauta: $('#addPauta'),
    addProcesso: $('#addProcesso'),
    addRelator: $('#addRelator'),
    relatoresList: $('#relatoresList'),
    addPartiesList: $('#addPartiesList'),
    btnAddPartyRow: $('#btnAddPartyRow'),
    addProcessError: $('#addProcessError'),
    modalPendingCheck: $('#modalPendingCheck'),
    pendingTitle: $('#modalPendingTitle'),
    pendingDesc: $('#modalPendingDesc'),
    btnPendingConfirm: $('#btnPendingConfirm'),
    btnPendingExportTxt: $('#btnPendingExportTxt'),
    btnPendingCancel: $('#btnPendingCancel'),
    pendingNotice: $('#pendingNotice'),
    pendingSummary: $('#pendingSummary'),
    pendingList: $('#pendingList')
  };

  const BG_LANDMARKS = [
    document.querySelector('header.toolbar'),
    document.querySelector('nav.stepper'),
    document.querySelector('main')
  ].filter(Boolean);

  function hhmm(d = new Date()) {
    return d.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });
  }

  /* Centraliza download de Blobs e liberação segura de ObjectURL */
  function downloadBlob(blob, fileName) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 10000);
  }

  function progressHTML() {
    if (!state) return '';
    const total = state.items.length;
    const done = countCompleted(state.items);
    return `<span class="progress${total > 0 && done === total ? ' is-done' : ''}" title="Processos completos (Decisão e Observações sobre divergências preenchidas)">${done}/${total}</span>`;
  }

  function setStatus(kind, text) {
    if (!state) { els.status.innerHTML = ''; return; }
    const cls = kind === 'saving' ? ' is-saving' : kind === 'error' ? ' is-error' : '';
    els.status.innerHTML = `${progressHTML()}<span class="dot${cls}"></span><span>${esc(text)}</span>`;
  }

  function saveNow() {
    clearTimeout(saveTimer);
    saveTimer = null;
    if (!state) return;
    try {
      state.updatedAt = new Date().toISOString();
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
      setStatus('ok', 'Salvo às ' + hhmm());
    } catch (e) {
      setStatus('error', 'Falha ao salvar');
      toast('Não foi possível salvar no navegador. Exporte para Excel para não perder os dados.');
    }
  }

  function scheduleSave() {
    setStatus('saving', 'Salvando…');
    clearTimeout(saveTimer);
    saveTimer = setTimeout(saveNow, 400);
  }

  window.addEventListener('beforeunload', () => { if (saveTimer) saveNow(); });
  document.addEventListener('visibilitychange', () => { if (document.hidden && saveTimer) saveNow(); });
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});

  let toastTimer;
  function toast(msg) {
    els.toast.textContent = msg;
    els.toast.classList.add('is-visible');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => els.toast.classList.remove('is-visible'), 3200);
  }

  /* ---------------------------------------------------------
     Etapas
     --------------------------------------------------------- */
  function showStage(stage) {
    const editor = stage === 'editor';
    els.stageUpload.hidden = editor;
    els.stageEditor.hidden = !editor;
    els.btnPrint.disabled = !editor;
    els.btnExport.disabled = !editor;
    els.btnReset.disabled = !state;
    els.step1.className = 'step ' + (editor ? 'is-done' : 'is-active');
    els.step2.className = 'step ' + (editor ? 'is-active' : '');
    if (!editor) els.status.innerHTML = '';
    window.scrollTo(0, 0);
  }

  /* ---------- Etapa 1 ---------- */
  const ICON_OK = '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="m8 12 3 3 5-6"/></svg>';
  const ICON_ERR = '<svg viewBox="0 0 24 24"><path d="M12 9v4M12 17h.01"/><path d="M10.3 3.9 2 18a2 2 0 0 0 1.7 3h16.6a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0z"/></svg>';
  const ICON_ARROW = '<svg viewBox="0 0 24 24"><path d="M5 12h14M13 6l6 6-6 6"/></svg>';

  function panelBusy(name) {
    els.panel.hidden = false;
    els.panel.className = 'panel panel--busy';
    els.panel.innerHTML = `<div class="panel__head"><div class="panel__icon"><div class="spinner"></div></div>
      <div><h2 class="panel__title">Convertendo…</h2><p class="panel__sub">${esc(name)}</p></div></div>`;
  }

  function panelError(name, msg) {
    els.panel.hidden = false;
    els.panel.className = 'panel panel--error';
    els.panel.innerHTML = `<div class="panel__head"><div class="panel__icon">${ICON_ERR}</div>
      <div><h2 class="panel__title">Não foi possível converter</h2><p class="panel__sub">${esc(name)}</p></div></div>
      <ul class="notes notes--warn"><li>${esc(msg)}</li></ul>
      <div class="panel__actions">
        ${state ? '<button class="btn" data-act="back">Voltar à sessão atual</button>' : ''}
        <button class="btn btn--primary" data-act="pick">Escolher outro arquivo</button>
      </div>`;
  }

  function panelConfirm(session, kept) {
    const items = session.items;
    const relatores = new Set(items.map(i => i.relator).filter(Boolean));
    const partes = items.reduce((n, i) => n + i.partes.length, 0);
    const mods = {};
    items.forEach(i => i.partes.forEach(p => { const m = p.modalidade || '—'; mods[m] = (mods[m] || 0) + 1; }));
    const modTxt = Object.entries(mods).map(([m, n]) => `${MOD_NAMES[m] || m} × ${n}`).join(' · ');

    const chips = Object.keys(COLUMN_NAMES).map(k =>
      `<span class="chip${session.columns.includes(k) ? '' : ' chip--off'}">${COLUMN_NAMES[k]}</span>`).join('')
      + '<span class="chip chip--new">+ Decisão</span><span class="chip chip--new">+ Observações sobre divergências</span>';

    const notes = [];
    if (kept) notes.push(`<ul class="notes notes--info"><li>${kept} decisão(ões) já preenchida(s) desta sessão foram preservadas.</li></ul>`);
    if (session.warnings.length) notes.push(`<ul class="notes notes--warn">${session.warnings.map(w => `<li>${esc(w)}</li>`).join('')}</ul>`);
    const replacing = state && norm(state.title) !== norm(session.title)
      ? `<ul class="notes notes--warn"><li>Ao continuar, a sessão atual (“${esc(state.title)}”) será substituída. Exporte-a para Excel antes, se precisar.</li></ul>` : '';

    els.panel.hidden = false;
    els.panel.className = 'panel';
    els.panel.innerHTML = `
      <div class="panel__head"><div class="panel__icon">${ICON_OK}</div>
        <div><h2 class="panel__title">Conversão concluída</h2><p class="panel__sub">${esc(session.sourceName)}</p></div></div>
      <p class="panel__session">${esc(session.title)}</p>
      <div class="stats">
        <div class="stat"><b>${items.length}</b><span>processos</span></div>
        <div class="stat"><b>${relatores.size}</b><span>relatores</span></div>
        <div class="stat"><b>${partes}</b><span>sustentações</span></div>
        <div class="stat"><b style="font-size:16px;padding:3px 0">${esc(modTxt)}</b><span>modalidade</span></div>
      </div>
      <p class="panel__label">Colunas reconhecidas</p>
      <div class="chips">${chips}</div>
      ${notes.join('')}${replacing}
      <div class="panel__actions">
        <button class="btn" data-act="${state ? 'back' : 'pick'}">${state ? 'Cancelar' : 'Escolher outro arquivo'}</button>
        <button class="btn btn--primary" data-act="open">Abrir layout otimizado ${ICON_ARROW}</button>
      </div>`;
    els.panel.querySelector('[data-act="open"]').focus();
  }

  async function handleFile(file) {
    if (!file) return;
    const name = file.name;
    const ext = name.split('.').pop().toLowerCase();
    showStage('upload');
    if (ext === 'doc') {
      panelError(name, 'O formato .doc (Word antigo) não é suportado. Abra no Word e use “Salvar como” → .docx.');
      return;
    }
    if (!['docx', 'xlsx', 'xls', 'ods', 'csv'].includes(ext)) {
      panelError(name, 'Formato não suportado. Use .docx, .xlsx, .xls, .ods ou .csv.');
      return;
    }
    panelBusy(name);
    try {
      const buf = await file.arrayBuffer();
      const rows = ext === 'docx' ? await readDocx(buf) : await readSheet(buf);
      const session = rowsToSession(rows, name.replace(/\.[^.]+$/, ''));
      session.sourceName = name;
      session.importedAt = new Date().toISOString();
      const kept = mergePrevious(session, state);
      pending = session;
      panelConfirm(session, kept);
    } catch (err) {
      console.error(err);
      panelError(name, err.message || String(err));
    }
  }

  function openPending() {
    if (!pending) return;
    const { warnings, columns, ...data } = pending;
    state = data;
    pending = null;
    els.panel.hidden = true;
    renderEditor();
    saveNow();
    toast('Layout gerado. O preenchimento é salvo automaticamente.');
  }

  /* ---------- Etapa 2 ---------- */
  function relatorLabel(name) {
    if (relatorLabels[name]) return relatorLabels[name];
    if (/\b(desa\.?|desembargadora|ju[ií]za)\b/i.test(name)) return 'RELATORA';
    // palpite simples: primeiro nome terminado em "a" (Rosana, Maria…). Corrigível com um clique.
    const first = name.replace(/^(des\.?|desembargador|juiz|conv\.?|\s)+/gi, '').split(/\s+/)[0] || '';
    return /a$/i.test(first) ? 'RELATORA' : 'RELATOR';
  }

  function cardHTML(it) {
    const partes = it.partes.length ? it.partes : [{ parte: '', advogado: '', modalidade: '' }];
    // Uma linha por sustentação: [V|P] Nome do advogado (condição da parte)
    const partesHTML = partes.map((p, idx) => {
      const mod = p.modalidade || '';
      const modDesc = MOD_NAMES[mod] || (mod ? 'Modalidade: ' + mod : 'Modalidade não informada');
      return `
            <li class="party">
              <button
                type="button"
                class="mod-tag${mod ? '' : ' mod-tag--empty'}"
                data-act="toggle-mod"
                data-party-idx="${idx}"
                title="${esc(modDesc)} — clique para alternar V / P"
                aria-label="${esc(modDesc)}. Clique para alternar entre Virtual e Presencial"
              >${esc(mod || '?')}</button>
              <span class="party__text"><span class="party__name">${esc(p.advogado) || '—'}</span>${p.parte ? ` <span class="party__role">(${esc(p.parte)})</span>` : ''}</span>
            </li>`;
    }).join('');

    const manualTools = it.manual
      ? `<div class="card__manual-tools">
           <span class="manual-badge" title="Processo incluído manualmente">Manual</span>
           <button type="button" class="card-remove" data-act="remove-card" title="Excluir processo manual" aria-label="Excluir processo ${esc(it.ordem)} (${esc(it.processo)})">
             <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 6h18"/><path d="M8 6V4h8v2"/><path d="M19 6l-1 14a1 1 0 0 1-1 1H7a1 1 0 0 1-1-1L5 6"/><path d="M10 11v6M14 11v6"/></svg>
           </button>
         </div>`
      : '';

    const relatorHTML = it.relator
      ? `<button type="button" class="label-toggle" data-relator="${esc(it.relator)}" title="Clique para alternar Relator / Relatora">${relatorLabel(it.relator)}:</button>${esc(it.relator)}`
      : '<b>RELATOR:</b>—';

    const obsEmpty = !String(it.obs ?? '').trim();

    return `
    <section class="card${it.manual ? ' card--manual' : ''}" data-id="${esc(it.id)}">
      <div class="card__top">
        <div class="card__meta">
          <div class="card__meta-head">
            <div class="ordem-box"><span class="ordem">${esc(it.ordem)}</span>${it.pauta ? `<span class="pauta">PAUTA: ${esc(it.pauta)}</span>` : ''}</div>
            ${manualTools}
          </div>
          <div class="meta-row"><b>PROCESSO:</b>${esc(it.processo)}</div>
          <div class="meta-row">${relatorHTML}</div>
        </div>
        <div class="card__parties" data-density="${partyDensity(partes)}">
          <h3 class="bar">PARTES E PROCURADORES</h3>
          <ul class="parties">${partesHTML}
          </ul>
        </div>
      </div>
      <h3 class="bar bar--full">DECISÃO</h3>
      <div class="card__decision">
        <textarea class="field field--desfecho" data-field="desfecho" rows="2" placeholder="Digite a decisão…" aria-label="Decisão do processo ${esc(it.processo)}">${esc(it.desfecho)}</textarea>
        <div class="print-text print-text--desfecho" data-mirror="desfecho">${esc(it.desfecho)}</div>
      </div>
      <h3 class="bar bar--full">OBSERVAÇÕES SOBRE DIVERGÊNCIAS</h3>
      <div class="card__obs${obsEmpty ? ' is-empty' : ''}">
        <div class="obs-control">
          <textarea class="field field--obs" data-field="obs" rows="1" placeholder="${esc(OBS_PLACEHOLDER)}" aria-label="Observações sobre divergências do processo ${esc(it.processo)}">${esc(it.obs)}</textarea>
          <button type="button" class="obs-default" title="Preencher com: ${esc(DEFAULT_OBS)}"${obsEmpty ? '' : ' hidden'}>Usar padrão</button>
        </div>
        <div class="print-text print-text--obs" data-mirror="obs">${esc(it.obs)}</div>
      </div>
    </section>`;
  }

  /* Altura acompanha o conteúdo (quebras automáticas e Enter), tanto na decisão quanto na OBS. */
  function autosize(ta) {
    ta.style.height = 'auto';
    ta.style.height = ta.scrollHeight + 2 + 'px';
  }

  /* ---------- Guia visual sequencial ---------- */
  function clearFieldGuide() {
    for (let i = 0; i < guideMarked.length; i++) {
      guideMarked[i].classList.remove(...GUIDE_CLASSES);
    }
    guideMarked.length = 0;
  }

  function markField(el, cls) {
    if (!el) return;
    el.classList.add(cls);
    guideMarked.push(el);
  }

  function syncGuideUI() {
    if (!els.guideBar || !els.guideToggle) return;
    els.guideBar.classList.toggle('is-paused', !guideEnabled);
    els.guideToggle.setAttribute('aria-pressed', String(guideEnabled));
  }

  /* Retomada híbrida em 4 níveis:
     1. Nada preenchido → campo 0;
     2. Lacuna de Decisão antes do último preenchido → primeira Decisão vazia;
     3. Preenchimento em curso (ex.: decisões antes das 15h00) → avança após o último preenchido;
     4. Chegou ao fim da pauta com Observações pendentes atrás → volta para a 1ª pendência restante. */
  function computeInitialCursor(fields) {
    let firstEmptyDesfecho = -1;
    let firstEmptyAny = -1;
    let lastFilled = -1;
    for (let i = 0; i < fields.length; i++) {
      const el = fields[i];
      const filled = el.value.trim().length > 0;
      if (filled) {
        lastFilled = i;
      } else {
        if (firstEmptyAny === -1) firstEmptyAny = i;
        if (firstEmptyDesfecho === -1 && el.dataset.field === 'desfecho') {
          firstEmptyDesfecho = i;
        }
      }
    }
    if (lastFilled === -1) return 0;
    if (firstEmptyDesfecho !== -1 && firstEmptyDesfecho < lastFilled) return firstEmptyDesfecho;
    if (lastFilled + 1 < fields.length) return lastFilled + 1;
    if (firstEmptyAny !== -1) return firstEmptyAny;
    return fields.length;
  }

  function getFocusedGuideField() {
    const active = document.activeElement;
    return (active && els.cards.contains(active) && active.matches?.('textarea[data-field]'))
      ? active
      : null;
  }

  function applyFieldGuide(activeEl = null) {
    clearFieldGuide();
    if (!guideEnabled || !state || !guideFields.length) return;

    const activeIdx = activeEl ? guideFields.indexOf(activeEl) : -1;

    // Em digitação/foco: campo atual pulsa; +1 verde (próximo); +2 creme tracejado (a seguir)
    if (activeIdx >= 0) {
      markField(guideFields[activeIdx], 'is-guide-active');
      markField(guideFields[activeIdx + 1], 'is-guide-next');
      markField(guideFields[activeIdx + 2], 'is-guide-upcoming');
      return;
    }

    // Em espera (antes de iniciar ou fora de foco): próximo fica verde; seguinte fica creme
    const nextIdx = Math.max(0, guideCursor);
    markField(guideFields[nextIdx], 'is-guide-next');
    markField(guideFields[nextIdx + 1], 'is-guide-upcoming');
  }

  function initFieldGuide() {
    if (guideRafId !== null) {
      cancelAnimationFrame(guideRafId);
      guideRafId = null;
    }
    clearFieldGuide();
    guideFields = Array.from(els.cards.querySelectorAll('textarea[data-field]'));
    guideCursor = computeInitialCursor(guideFields);
    syncGuideUI();
    applyFieldGuide(null);
  }

  /* Atualiza cache do guia sem reter nós DOM removidos */
  function refreshFieldGuide(clampCursor = false) {
    guideFields = Array.from(els.cards.querySelectorAll('textarea[data-field]'));
    if (clampCursor) {
      guideCursor = Math.min(guideCursor, Math.max(0, guideFields.length - 1));
    }
    applyFieldGuide(getFocusedGuideField());
  }

  /* Limpa estado, referências DOM e rAF pendente ao desmontar a sessão */
  function teardownFieldGuide() {
    if (guideRafId !== null) {
      cancelAnimationFrame(guideRafId);
      guideRafId = null;
    }
    clearFieldGuide();
    guideFields = [];
    guideCursor = 0;
  }

  function renderEditor() {
    els.title.textContent = state.title;
    els.cards.innerHTML = state.items.map(cardHTML).join('');
    showStage('editor');
    els.cards.querySelectorAll('textarea').forEach(autosize);
    initFieldGuide();
    setStatus('ok', state.updatedAt ? 'Salvo às ' + hhmm(new Date(state.updatedAt)) : 'Salvo neste navegador');
  }

  function findItem(el) {
    const card = el.closest('.card');
    return card && state.items.find(it => it.id === card.dataset.id);
  }

  els.cards.addEventListener('input', e => {
    const field = e.target.dataset.field;
    if (!field) return;
    const it = findItem(e.target);
    if (!it) return;
    it[field] = e.target.value;
    const card = e.target.closest('.card');
    card.querySelector(`[data-mirror="${field}"]`).textContent = e.target.value;
    autosize(e.target);
    if (field === 'obs') {
      const empty = !e.target.value.trim();
      const box = e.target.closest('.card__obs');
      if (box) {
        box.classList.toggle('is-empty', empty);
        const defaultBtn = box.querySelector('.obs-default');
        if (defaultBtn) defaultBtn.hidden = !empty;
      }
    }
    scheduleSave();
  });

  els.cards.addEventListener('click', e => {
    const fill = e.target.closest('.obs-default');
    if (fill) {
      const ta = fill.closest('.card__obs')?.querySelector('[data-field="obs"]');
      if (ta) {
        ta.value = DEFAULT_OBS;
        ta.dispatchEvent(new Event('input', { bubbles: true }));
        ta.focus();
      }
      return;
    }

    const modBtn = e.target.closest('[data-act="toggle-mod"]');
    if (modBtn) {
      const card = modBtn.closest('.card');
      const partyIdx = parseInt(modBtn.dataset.partyIdx, 10);
      if (card && Number.isFinite(partyIdx)) {
        sessionStore.togglePartyModality(card.dataset.id, partyIdx, modBtn);
      }
      return;
    }

    const rmBtn = e.target.closest('[data-act="remove-card"]');
    if (rmBtn) {
      const card = rmBtn.closest('.card');
      const it = card && state?.items.find(x => x.id === card.dataset.id);
      if (it && it.manual) {
        const ok = window.confirm(`Excluir o processo manual ${it.ordem} (${it.processo})?`);
        if (ok) sessionStore.removeManualItem(it.id);
      }
      return;
    }

    const btn = e.target.closest('.label-toggle');
    if (!btn) return;
    const name = btn.dataset.relator;
    if (!name) return;
    const next = relatorLabel(name) === 'RELATOR' ? 'RELATORA' : 'RELATOR';
    relatorLabels[name] = next;
    try { localStorage.setItem(LABELS_KEY, JSON.stringify(relatorLabels)); } catch { /* ignora */ }
    els.cards.querySelectorAll('.label-toggle').forEach(b => {
      if (b.dataset.relator === name) b.textContent = next + ':';
    });
  });

  /* Impede perda prematura de foco no mousedown do botão "Usar padrão", eliminando piscada */
  els.cards.addEventListener('mousedown', e => {
    if (e.target.closest('.obs-default')) e.preventDefault();
  });

  els.cards.addEventListener('focusin', e => {
    if (!e.target.matches?.('textarea[data-field]')) return;
    if (guideRafId !== null) {
      cancelAnimationFrame(guideRafId);
      guideRafId = null;
    }
    const idx = guideFields.indexOf(e.target);
    if (idx >= 0) guideCursor = idx;
    applyFieldGuide(e.target);
  });

  els.cards.addEventListener('focusout', e => {
    if (!e.target.matches?.('textarea[data-field]')) return;
    const idx = guideFields.indexOf(e.target);
    if (idx >= 0) {
      guideCursor = e.target.value.trim() ? idx + 1 : idx;
    }
    if (guideRafId !== null) cancelAnimationFrame(guideRafId);
    guideRafId = requestAnimationFrame(() => {
      guideRafId = null;
      applyFieldGuide(getFocusedGuideField());
    });
  });

  if (els.guideToggle) {
    els.guideToggle.addEventListener('click', () => {
      guideEnabled = !guideEnabled;
      try { localStorage.setItem(GUIDE_KEY, JSON.stringify(guideEnabled)); } catch { /* ignora */ }
      syncGuideUI();
      applyFieldGuide(getFocusedGuideField());
    });
  }

  els.title.addEventListener('input', () => {
    state.title = els.title.textContent.replace(/\s+/g, ' ').trim();
    scheduleSave();
  });
  els.title.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); els.title.blur(); } });
  els.title.addEventListener('paste', e => {
    e.preventDefault();
    document.execCommand('insertText', false, (e.clipboardData || window.clipboardData).getData('text').replace(/\s+/g, ' '));
  });

  let resizeTimer;
  window.addEventListener('resize', () => {
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(() => els.cards.querySelectorAll('textarea').forEach(autosize), 150);
  });

  /* ---------- Impressão ---------- */
  function printSheet() {
    if (!state) return;
    saveNow();
    const prevTitle = document.title;
    document.title = state.title;           // vira o nome sugerido do PDF
    window.addEventListener('afterprint', () => { document.title = prevTitle; }, { once: true });
    window.print();
  }

  /* ---------- Exportação Excel ---------- */
  function slug(s) {
    return String(s).replace(/[ªº]/g, '').normalize('NFD').replace(/[̀-ͯ]/g, '')
      .toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 60) || 'pauta';
  }

  /* Mesma convenção da pauta original: uma letra só quando todas as sustentações coincidem */
  function modCell(it) {
    const mods = it.partes.map(p => p.modalidade || '');
    return new Set(mods).size <= 1 ? (mods[0] || '') : mods.join('\n');
  }

  async function exportExcel() {
    if (!state) return;
    saveNow();
    try {
      await loadScript('xlsx');
      const XLSX = window.XLSX;
      const aoa = [[state.title], [], EXPORT_HEADERS];
      state.items.forEach(it => {
        aoa.push([
          it.ordem, it.pauta, it.relator, it.processo,
          it.partes.map(p => p.advogado).join('\n'),
          modCell(it),
          it.partes.map(p => p.parte).join('\n'),
          it.desfecho, it.obs
        ]);
      });
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!cols'] = [6, 6, 26, 24, 34, 11, 26, 60, 36].map(wch => ({ wch }));
      ws['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: EXPORT_HEADERS.length - 1 } }];
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Pauta');
      const stamp = new Date().toISOString().slice(0, 10);
      XLSX.writeFile(wb, `${slug(state.title)}_${stamp}.xlsx`);
      toast('Arquivo Excel gerado.');
    } catch (err) {
      console.error(err);
      toast(err.message || 'Falha ao gerar o Excel.');
    }
  }

  /* ---------- Fachada centralizada de mutação da sessão ---------- */
  const sessionStore = {
    addManualItem(item) {
      if (!state) return null;
      state.items.push(item);
      els.cards.insertAdjacentHTML('beforeend', cardHTML(item));
      const newCard = els.cards.lastElementChild;
      newCard.querySelectorAll('textarea').forEach(autosize);
      refreshFieldGuide();
      saveNow();
      return newCard;
    },

    removeManualItem(itemId) {
      if (!state) return false;
      const idx = state.items.findIndex(it => it.id === itemId && it.manual);
      if (idx === -1) return false;
      const [removed] = state.items.splice(idx, 1);
      // Limpa referências do guia ANTES de remover o nó para evitar detached DOM
      clearFieldGuide();
      const cardEl = els.cards.querySelector(`.card[data-id="${CSS.escape(itemId)}"]`);
      if (cardEl) cardEl.remove();
      refreshFieldGuide(true);
      saveNow();
      toast(`Processo ${removed.ordem} removido.`);
      return true;
    },

    togglePartyModality(itemId, partyIdx, btnEl) {
      if (!state) return;
      const item = state.items.find(it => it.id === itemId);
      if (!item) return;
      if (!item.partes[partyIdx]) {
        item.partes[partyIdx] = { parte: '', advogado: '', modalidade: '' };
      }
      const next = nextModality(item.partes[partyIdx].modalidade);
      item.partes[partyIdx].modalidade = next;
      if (btnEl) {
        const desc = MOD_NAMES[next] || next;
        btnEl.textContent = next;
        btnEl.classList.remove('mod-tag--empty');
        btnEl.title = `${desc} — clique para alternar V / P`;
        btnEl.setAttribute('aria-label', `${desc}. Clique para alternar entre Virtual e Presencial`);
      }
      scheduleSave();
    },

    restoreFromBackup(restored) {
      if (restored.relatorLabels) {
        relatorLabels = { ...relatorLabels, ...restored.relatorLabels };
        try { localStorage.setItem(LABELS_KEY, JSON.stringify(relatorLabels)); } catch { /* ignora */ }
      }
      if (restored.guideEnabled !== null) {
        guideEnabled = restored.guideEnabled;
        try { localStorage.setItem(GUIDE_KEY, JSON.stringify(guideEnabled)); } catch { /* ignora */ }
      }
      state = restored.session;
      pending = null;
      els.panel.hidden = true;
      renderEditor();
      saveNow();
    }
  };

  /* ---------- Modais translúcidos com Focus Trap e isolamento de fundo ---------- */
  let activeModal = null;
  let lastFocusBeforeModal = null;

  function setBackgroundInert(flag) {
    BG_LANDMARKS.forEach(el => {
      el.inert = flag;
      if (flag) el.setAttribute('aria-hidden', 'true');
      else el.removeAttribute('aria-hidden');
    });
  }

  function getModalFocusables(modalEl) {
    return Array.from(modalEl.querySelectorAll(FOCUSABLE_SELECTOR))
      .filter(el => el.offsetParent !== null);
  }

  function trapModalTab(e) {
    if (!activeModal || e.key !== 'Tab') return;
    const focusables = getModalFocusables(activeModal);
    if (!focusables.length) {
      e.preventDefault();
      activeModal.querySelector('.modal')?.focus();
      return;
    }
    const first = focusables[0];
    const last = focusables[focusables.length - 1];
    const current = document.activeElement;

    if (e.shiftKey) {
      if (current === first || !activeModal.contains(current)) {
        e.preventDefault();
        last.focus();
      }
    } else if (current === last || !activeModal.contains(current)) {
      e.preventDefault();
      first.focus();
    }
  }

  function openModal(modalEl, focusTarget) {
    if (!modalEl) return;
    // Em transições Modal A → Modal B, preserva o foco original da página base (visível)
    const preservedFocus = activeModal ? lastFocusBeforeModal : document.activeElement;
    if (activeModal && activeModal !== modalEl) closeModal(activeModal, false);
    lastFocusBeforeModal = preservedFocus;
    activeModal = modalEl;
    modalEl.hidden = false;
    document.body.classList.add('has-modal');
    setBackgroundInert(true);

    const target = (focusTarget && !focusTarget.disabled)
      ? focusTarget
      : (getModalFocusables(modalEl)[0] || modalEl.querySelector('.modal'));
    if (target) requestAnimationFrame(() => target.focus());
  }

  function closeModal(modalEl = activeModal, restoreFocus = true) {
    if (!modalEl || modalEl.hidden) return;

    const pendingCtx = (modalEl === els.modalPendingCheck) ? pendingCheckContext : null;
    if (modalEl === els.modalPendingCheck) pendingCheckContext = null;

    modalEl.hidden = true;
    if (activeModal === modalEl) activeModal = null;

    // Se cancelou direto a partir do modal de Backup (sem baixar o TXT), retorna ao modal de Backup
    const shouldReturnToBackup = Boolean(
      restoreFocus && pendingCtx && !pendingCtx.confirmed && pendingCtx.origin === 'backup' && !pendingCtx.reportDownloaded
    );
    if (shouldReturnToBackup) {
      const savedBaseFocus = lastFocusBeforeModal;
      openBackupModal();
      lastFocusBeforeModal = savedBaseFocus;
      return;
    }

    if (!activeModal) {
      document.body.classList.remove('has-modal');
      setBackgroundInert(false);
    }
    if (restoreFocus && lastFocusBeforeModal?.isConnected && typeof lastFocusBeforeModal.focus === 'function') {
      lastFocusBeforeModal.focus();
    }
    lastFocusBeforeModal = null;
  }

  [els.modalBackup, els.modalAddProcess, els.modalPendingCheck].forEach(modal => {
    if (!modal) return;
    modal.addEventListener('click', e => {
      if (e.target === modal || e.target.closest('[data-close-modal]')) closeModal(modal);
    });
  });

  /* ---------- Backup e Restauração (.json) ---------- */
  function openBackupModal() {
    els.backupError.hidden = true;
    els.backupError.textContent = '';

    if (state) {
      const total = state.items.length;
      const done = countCompleted(state.items);
      els.backupSummary.innerHTML =
        `<strong>${esc(state.title)}</strong><br>${plural(total, 'processo', 'processos')} · ${done}/${total} completo(s)`;
      els.btnDownloadBackup.disabled = false;
    } else {
      els.backupSummary.textContent = 'Nenhuma sessão aberta neste navegador. Você pode restaurar um backup abaixo.';
      els.btnDownloadBackup.disabled = true;
    }

    openModal(els.modalBackup, state ? els.btnDownloadBackup : els.backupDropzone);
  }

  function downloadBackup() {
    if (!state) return;
    saveNow();
    const payload = createBackupPayload(state, relatorLabels, guideEnabled);
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' });
    const stamp = new Date().toISOString().slice(0, 10);
    downloadBlob(blob, `backup_${slug(state.title)}_${stamp}.json`);
    toast('Backup (.json) baixado com sucesso.');
  }

  async function handleBackupFile(file) {
    if (!file) return;
    els.backupError.hidden = true;
    els.backupError.textContent = '';
    try {
      const ext = file.name.split('.').pop().toLowerCase();
      if (['docx', 'doc', 'xlsx', 'xls', 'ods', 'csv'].includes(ext)) {
        throw new Error('Este parece ser um arquivo de pauta Word/Excel. Para importar pautas novas, use o botão “Importar arquivo” na barra superior.');
      }
      if (file.size > MAX_BACKUP_BYTES) {
        throw new Error('O arquivo excede o tamanho máximo esperado para um backup de pauta (5 MB).');
      }

      const text = await file.text();
      let parsed;
      try { parsed = JSON.parse(text); } catch {
        throw new Error('O arquivo selecionado não é um JSON válido.');
      }
      const restored = parseBackupPayload(parsed);

      if (state) {
        const ok = window.confirm(
          `Substituir a sessão atual (“${state.title}”) pelo backup “${restored.session.title}” (${restored.session.items.length} processos)?\n\nDica: baixe o backup da sessão atual antes, se precisar mantê-la.`
        );
        if (!ok) return;
      }

      closeModal(els.modalBackup, false);
      sessionStore.restoreFromBackup(restored);
      toast('Backup restaurado com sucesso.');
    } catch (err) {
      console.error(err);
      els.backupError.textContent = err.message || 'Não foi possível restaurar o backup.';
      els.backupError.hidden = false;
    }
  }

  /* ---------- Inclusão Manual de Processo ---------- */
  function partyRowHTML(mod = 'V') {
    const isV = mod !== 'P';
    return `
      <div class="party-row" data-party-row>
        <div class="mod-picker" role="group" aria-label="Modalidade da sustentação">
          <button type="button" class="mod-picker__btn" data-mod="V" aria-pressed="${isV}" title="Virtual">V</button>
          <button type="button" class="mod-picker__btn" data-mod="P" aria-pressed="${!isV}" title="Presencial">P</button>
        </div>
        <input type="text" class="form-input party-row__adv" placeholder="Nome do advogado *" aria-label="Nome do advogado" autocomplete="off">
        <input type="text" class="form-input party-row__parte" placeholder="Parte (opcional)" aria-label="Parte ou condição" autocomplete="off">
        <button type="button" class="party-row__remove" title="Remover sustentação" aria-label="Remover sustentação">&times;</button>
      </div>`;
  }

  function syncPartyRemoveButtons() {
    const rows = els.addPartiesList.querySelectorAll('[data-party-row]');
    rows.forEach(row => {
      row.querySelector('.party-row__remove').disabled = rows.length <= 1;
    });
  }

  function openAddProcessModal() {
    if (!state) return;
    els.addProcessError.hidden = true;
    els.addProcessError.textContent = '';

    els.addOrdem.value = nextOrdem(state.items);
    els.addPauta.value = '';
    els.addProcesso.value = '';
    els.addRelator.value = '';

    const relatores = Array.from(new Set(state.items.map(it => it.relator).filter(Boolean)));
    els.relatoresList.innerHTML = relatores.map(r => `<option value="${esc(r)}"></option>`).join('');

    els.addPartiesList.innerHTML = partyRowHTML('V');
    syncPartyRemoveButtons();
    openModal(els.modalAddProcess, els.addProcesso);
  }

  function submitManualProcess(e) {
    e.preventDefault();
    if (!state) return;

    const rows = Array.from(els.addPartiesList.querySelectorAll('[data-party-row]'));
    const draft = {
      ordem: els.addOrdem.value,
      pauta: els.addPauta.value,
      relator: els.addRelator.value,
      processo: els.addProcesso.value,
      partes: rows.map(row => ({
        modalidade: row.querySelector('.mod-picker__btn[aria-pressed="true"]')?.dataset.mod || 'V',
        advogado: row.querySelector('.party-row__adv').value,
        parte: row.querySelector('.party-row__parte').value
      }))
    };

    const result = validateManualItem(draft, state.items);
    if (!result.ok) {
      els.addProcessError.textContent = result.error;
      els.addProcessError.hidden = false;
      if (result.field === 'ordem') els.addOrdem.focus();
      else if (result.field === 'processo') els.addProcesso.focus();
      else if (result.field === 'advogado') rows[result.rowIndex || 0]?.querySelector('.party-row__adv')?.focus();
      return;
    }

    if (result.duplicateProcesso) {
      const ok = window.confirm(`O processo ${result.item.processo} já aparece nesta pauta. Deseja adicioná-lo novamente?`);
      if (!ok) return;
    }

    const newCard = sessionStore.addManualItem(result.item);
    closeModal(els.modalAddProcess, false);

    if (newCard) {
      newCard.scrollIntoView({ behavior: 'smooth', block: 'center' });
      newCard.querySelector('[data-field="desfecho"]')?.focus({ preventScroll: true });
    }
    toast(`Processo ${result.item.ordem} adicionado ao final da pauta.`);
  }

  /* ---------- Verificação Preventiva de Pendências ---------- */
  const GUARDED_ACTIONS = {
    print: {
      origin: 'toolbar',
      title: 'Existem campos em branco na pauta',
      desc: n => `${plural(n, 'pauta ainda está', 'pautas ainda estão')} com campos em branco antes de imprimir. Deseja continuar mesmo assim?`,
      confirmLabel: 'Continuar e imprimir',
      run: () => printSheet()
    },
    export: {
      origin: 'toolbar',
      title: 'Existem campos em branco na pauta',
      desc: n => `${plural(n, 'pauta ainda está', 'pautas ainda estão')} com campos em branco antes de exportar para Excel. Deseja continuar mesmo assim?`,
      confirmLabel: 'Continuar e exportar',
      run: () => exportExcel()
    },
    backup: {
      origin: 'backup',
      title: 'Salvar backup com campos ainda em branco?',
      desc: n => `O backup salvará todo o andamento atual. Ainda há ${plural(n, 'pauta', 'pautas')} com campos em aberto — deseja baixar o backup agora?`,
      confirmLabel: 'Continuar e baixar backup',
      run: () => downloadBackup()
    }
  };

  function renderPendingCheckModal(actionKey, pendings) {
    const cfg = GUARDED_ACTIONS[actionKey];
    const total = state.items.length;
    const bothCount = pendings.filter(p => p.status === 'both').length;
    const decOnlyCount = pendings.filter(p => p.status === 'desfecho').length;
    const obsOnlyCount = pendings.filter(p => p.status === 'obs').length;

    els.pendingTitle.textContent = cfg.title;
    els.pendingDesc.textContent = cfg.desc(pendings.length);
    els.btnPendingConfirm.textContent = cfg.confirmLabel;
    els.btnPendingCancel.textContent = 'Cancelar';
    els.pendingNotice.textContent = '';

    els.pendingSummary.innerHTML = `
      <span class="pending-stat">${plural(pendings.length, 'pauta pendente', 'pautas pendentes')} de ${total}</span>
      ${bothCount ? `<span class="pending-stat pending-stat--warn">${bothCount} sem ambos os campos</span>` : ''}
      ${decOnlyCount ? `<span class="pending-stat pending-stat--warn">${decOnlyCount} só sem Decisão</span>` : ''}
      ${obsOnlyCount ? `<span class="pending-stat pending-stat--warn">${obsOnlyCount} só sem Observações</span>` : ''}
    `;

    els.pendingList.innerHTML = pendings.map(p => {
      const pautaLabel = p.pauta ? `Pauta ${esc(p.pauta)}` : 'Sem nº de pauta';
      const badgeCls = p.status === 'both'
        ? 'pending-badge--both'
        : p.status === 'desfecho'
          ? 'pending-badge--dec'
          : 'pending-badge--obs';

      return `
        <li class="pending-item">
          <div class="pending-item__info">
            <div class="pending-item__head">
              <span class="pending-item__pauta">${pautaLabel}</span>
              <span>Ordem ${esc(p.ordem)}</span>
            </div>
            <p class="pending-item__proc">Processo: ${esc(p.processo)}</p>
          </div>
          <div class="pending-item__tags">
            <span class="pending-badge ${badgeCls}">${esc(p.statusLabel)}</span>
          </div>
        </li>`;
    }).join('');
  }

  function runWithPendingCheck(actionKey) {
    if (!state) return;
    const cfg = GUARDED_ACTIONS[actionKey];
    if (!cfg) return;

    const pendings = collectPendingItems(state.items);
    if (!pendings.length) {
      cfg.run();
      return;
    }

    pendingCheckContext = {
      actionKey,
      pendings,
      origin: cfg.origin,
      confirmed: false,
      reportDownloaded: false
    };
    renderPendingCheckModal(actionKey, pendings);
    // Foco inicial seguro em Cancelar (WAI-ARIA APG): protege contra Enter acidental após Ctrl+P
    openModal(els.modalPendingCheck, els.btnPendingCancel);
  }

  function confirmPendingAction() {
    if (!pendingCheckContext) return;
    const cfg = GUARDED_ACTIONS[pendingCheckContext.actionKey];
    pendingCheckContext.confirmed = true;
    closeModal(els.modalPendingCheck, true); // restaura foco ao elemento base visível antes da ação
    if (cfg) cfg.run(); // executa sincronamente para manter transient user activation
  }

  function downloadPendingReportTxt() {
    if (!state || !pendingCheckContext) return;
    const content = formatPendingReportTxt(state, pendingCheckContext.pendings);
    const stamp = new Date().toISOString().slice(0, 10);
    const fileName = `pendencias_${slug(state.title)}_${stamp}.txt`;

    // BOM UTF-8 (\uFEFF) + CRLF garante acentuação correta no Bloco de Notas do Windows
    const blob = new Blob(['\uFEFF' + content], { type: 'text/plain;charset=utf-8' });
    downloadBlob(blob, fileName);

    pendingCheckContext.reportDownloaded = true;
    els.btnPendingCancel.textContent = 'Voltar à pauta';
    els.pendingNotice.textContent =
      `Lista de pendências baixada (${fileName}). Consulte o arquivo para localizar e preencher os campos em branco.`;
    toast('Lista de pendências (.txt) baixada. Verifique o arquivo para completar a pauta.');
  }

  /* ---------- Limpar ---------- */
  function resetSession() {
    if (!state) return;
    const ok = window.confirm('Apagar a sessão atual deste navegador?\n\nDica: exporte para Excel antes, se quiser guardar o que foi preenchido.');
    if (!ok) return;
    closeModal(activeModal, false);
    state = null;
    pending = null;
    try { localStorage.removeItem(STORAGE_KEY); } catch { /* ignora */ }
    teardownFieldGuide();
    els.panel.hidden = true;
    els.cards.innerHTML = '';
    showStage('upload');
    toast('Sessão apagada.');
  }

  /* ---------------------------------------------------------
     Eventos gerais
     --------------------------------------------------------- */
  const pickFile = () => { els.fileInput.value = ''; els.fileInput.click(); };

  els.btnImport.addEventListener('click', pickFile);
  els.btnPrint.addEventListener('click', () => runWithPendingCheck('print'));
  els.btnExport.addEventListener('click', () => runWithPendingCheck('export'));
  els.btnReset.addEventListener('click', resetSession);
  els.fileInput.addEventListener('change', () => handleFile(els.fileInput.files[0]));

  els.dropzone.addEventListener('click', pickFile);
  els.dropzone.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); pickFile(); } });
  ['dragenter', 'dragover'].forEach(t => els.dropzone.addEventListener(t, e => { e.preventDefault(); els.dropzone.classList.add('is-over'); }));
  ['dragleave', 'drop'].forEach(t => els.dropzone.addEventListener(t, () => els.dropzone.classList.remove('is-over')));
  els.dropzone.addEventListener('drop', e => { e.preventDefault(); handleFile(e.dataTransfer.files[0]); });
  window.addEventListener('dragover', e => e.preventDefault());
  window.addEventListener('drop', e => e.preventDefault());

  els.panel.addEventListener('click', e => {
    const act = e.target.closest('[data-act]')?.dataset.act;
    if (act === 'pick') pickFile();
    if (act === 'open') openPending();
    if (act === 'back') { pending = null; els.panel.hidden = true; renderEditor(); }
  });

  const pickBackupFile = () => { els.backupInput.value = ''; els.backupInput.click(); };

  els.btnBackup.addEventListener('click', openBackupModal);
  els.btnDownloadBackup.addEventListener('click', () => runWithPendingCheck('backup'));
  els.btnPendingConfirm.addEventListener('click', confirmPendingAction);
  els.btnPendingExportTxt.addEventListener('click', downloadPendingReportTxt);
  els.backupInput.addEventListener('change', () => handleBackupFile(els.backupInput.files[0]));

  els.backupDropzone.addEventListener('click', pickBackupFile);
  els.backupDropzone.addEventListener('keydown', e => {
    if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); pickBackupFile(); }
  });
  ['dragenter', 'dragover'].forEach(t => els.backupDropzone.addEventListener(t, e => {
    e.preventDefault(); els.backupDropzone.classList.add('is-over');
  }));
  ['dragleave', 'drop'].forEach(t => els.backupDropzone.addEventListener(t, () => {
    els.backupDropzone.classList.remove('is-over');
  }));
  els.backupDropzone.addEventListener('drop', e => {
    e.preventDefault(); handleBackupFile(e.dataTransfer.files[0]);
  });

  els.btnAddProcess.addEventListener('click', openAddProcessModal);
  els.addProcessForm.addEventListener('submit', submitManualProcess);

  els.btnAddPartyRow.addEventListener('click', () => {
    els.addPartiesList.insertAdjacentHTML('beforeend', partyRowHTML('V'));
    syncPartyRemoveButtons();
    els.addPartiesList.lastElementChild.querySelector('.party-row__adv')?.focus();
  });

  els.addPartiesList.addEventListener('click', e => {
    const modBtn = e.target.closest('.mod-picker__btn');
    if (modBtn) {
      const group = modBtn.closest('.mod-picker');
      group.querySelectorAll('.mod-picker__btn').forEach(b => {
        b.setAttribute('aria-pressed', String(b === modBtn));
      });
      return;
    }
    const rmBtn = e.target.closest('.party-row__remove');
    if (rmBtn && !rmBtn.disabled) {
      rmBtn.closest('[data-party-row]').remove();
      syncPartyRemoveButtons();
    }
  });

  document.addEventListener('keydown', e => {
    if (activeModal) {
      if (e.key === 'Escape') {
        e.preventDefault();
        closeModal(activeModal);
        return;
      }
      if (e.key === 'Tab') {
        trapModalTab(e);
        return;
      }
    }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
      e.preventDefault();
      if (state) { saveNow(); toast('Salvo.'); }
    }
    if ((e.ctrlKey || e.metaKey) && !e.altKey && e.key.toLowerCase() === 'p') {
      if (state && !els.stageEditor.hidden && !activeModal) {
        e.preventDefault();
        runWithPendingCheck('print');
      }
    }
  });

  /* ---------- Inicialização ---------- */
  const saved = loadJSON(STORAGE_KEY);
  if (saved && Array.isArray(saved.items) && saved.items.length) {
    state = migrate(saved);
    renderEditor();
  } else {
    showStage('upload');
  }
})();
