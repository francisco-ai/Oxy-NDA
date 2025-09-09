// ================================
// Oxy Astro – app.js
// ================================
(function () {
  // ---------- Shortcuts ----------
  const $ = (sel) => document.querySelector(sel);

  // ---------- Elements ----------
  const appRoot        = $('#app');                      // tem data-excel e data-docx
  const nifInput       = $('#nifInput');
  const ownerInput     = $('#ownerInput');
  const ownerEmailInput= $('#ownerEmailInput');
  const generateBtn    = $('#generateBtn');
  const statusEl       = $('#status');
  const results        = $('#results');
  const recordPreview  = $('#recordPreview');

  const matchDialog    = $('#matchDialog');
  const matchList      = $('#matchList');
  const cancelMatchBtn = $('#cancelMatch');

  // Templates do HTML
  const tplPreviewRow  = $('#tpl-preview-row');
  const tplMatchItem   = $('#tpl-match-item');

  // ---------- State ----------
  let excelRows = [];
  let templateArrayBuffer = null;
  let headerMapping = null; // mapeamento de cabeçalhos

  // ---------- Config (dos data-* no HTML) ----------
  const excelPath = appRoot?.dataset?.excel || 'Dados Empresas NDA.xls';
  const docxPath  = appRoot?.dataset?.docx  || 'NDA_Oxy.docx';

  // ---------- Utils ----------
  const rmDiacritics = (s) => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  const normKey = (s) => rmDiacritics(String(s || '').toLowerCase().trim())
                          .replace(/-/g, ' ')
                          .replace(/\s+/g, ' ')
                          .trim();

  function setStatus(msg) {
    if (statusEl) statusEl.textContent = msg || '';
  }

  function normalizeNif(v) {
    return String(v || '').replace(/\D/g, '');
  }

  function ensureDeps() {
    if (typeof XLSX === 'undefined') throw new Error('SheetJS (XLSX) não carregado.');
    if (typeof PizZip === 'undefined') throw new Error('PizZip não carregado.');
    if (typeof saveAs === 'undefined') throw new Error('FileSaver (saveAs) não carregado.');
  }

  // Substitui (Campo) em document.xml + headers/footers do .docx
  function escapeXml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }
  function replaceInAllXml(zip, replacements) {
    const files = zip.file(/word\/(document|header\d*|footer\d*)\.xml/);
    files.forEach((f) => {
      let xml = f.asText();
      for (const [ph, val] of Object.entries(replacements)) {
        const safe = escapeXml(val);
        const re = new RegExp(`\\(${ph.replace(/[-/\\^$*+?.()|[\]{}]/g, '\\$&')}\\)`, 'g');
        xml = xml.replace(re, safe);
      }
      zip.file(f.name, xml);
    });
  }

  // ---------- Cabeçalhos exatos do teu Excel ----------
  // Empresa | NIF | localidade | Morada | código postal | Concelho | Distrito | capital social | Nome | E-mail portugues
  const EXPECTED = {
    empresa:        'Empresa',
    nif:            'NIF',
    localidade:     'localidade',
    morada:         'Morada',
    codigo_postal:  'código postal',
    concelho:       'Concelho',
    distrito:       'Distrito',
    capital_social: 'capital social',
    nome:           'Nome',
    email_pt:       'E-mail portugues'
  };

  function computeHeaderMapping(row) {
    // Cria mapa normalizado -> original para os cabeçalhos da primeira linha
    const originalKeys = Object.keys(row || {});
    const map = {};
    originalKeys.forEach((k) => (map[normKey(k)] = k));

    const m = {
      empresa:        map[normKey(EXPECTED.empresa)]        || null,
      nif:            map[normKey(EXPECTED.nif)]            || null,
      localidade:     map[normKey(EXPECTED.localidade)]     || null,
      morada:         map[normKey(EXPECTED.morada)]         || null,
      codigo_postal:  map[normKey(EXPECTED.codigo_postal)]  || null,
      concelho:       map[normKey(EXPECTED.concelho)]       || null,
      distrito:       map[normKey(EXPECTED.distrito)]       || null,
      capital_social: map[normKey(EXPECTED.capital_social)] || null,
      nome:           map[normKey(EXPECTED.nome)]           || null,
      email_pt:       map[normKey(EXPECTED.email_pt)]       || null
    };

    // Pequeno sanity check
    if (!m.nif) throw new Error('Cabeçalho "NIF" não encontrado no Excel.');
    if (!m.empresa) console.warn('Cabeçalho "Empresa" não encontrado.');
    return m;
  }

  function buildRecordMap(row, m) {
    const get = (field) => (m[field] ? (row[m[field]] ?? '') : '');
    return {
      Empresa: get('empresa'),
      Morada: get('morada'),
      Localidade: get('localidade'),
      Concelho: get('concelho'),
      Distrito: get('distrito'),
      NIF: normalizeNif(get('nif')),
      'capital social': get('capital_social'),
      Nome: get('nome'),
      // No Excel é "E-mail portugues"; no Word o placeholder é "email portugues"
      'email portugues': get('email_pt'),
      // No Excel é "código postal"; no Word o placeholder é "codigo postal"
      'codigo postal': get('codigo_postal')
    };
  }

  function renderPreview(map) {
    recordPreview.innerHTML = '';
    for (const [k, v] of Object.entries(map)) {
      const node = tplPreviewRow.content.cloneNode(true);
      node.querySelector('.k').textContent = k;
      node.querySelector('.v').textContent = v || '—';
      recordPreview.appendChild(node);
    }
    results.hidden = false;
  }

  async function openMatchDialog(options) {
    // options: [{label: string, index: number}]
    matchList.innerHTML = '';
    options.forEach((opt) => {
      const item = tplMatchItem.content.cloneNode(true);
      const btn = item.querySelector('.match-item');
      btn.textContent = opt.label;
      btn.value = String(opt.index);
      btn.addEventListener('click', () => matchDialog.close(btn.value));
      matchList.appendChild(item);
    });

    matchDialog.showModal();
    return new Promise((resolve) => {
      matchDialog.addEventListener('close', () => resolve(matchDialog.returnValue), { once: true });
      cancelMatchBtn.onclick = () => matchDialog.close('');
    });
  }

  // ---------- Fetch helpers ----------
  async function loadExcel() {
    const res = await fetch(excelPath);
    if (!res.ok) throw new Error(`Falha ao carregar Excel (${excelPath}): ${res.status}`);
    const ab = await res.arrayBuffer();
    const wb = XLSX.read(ab, { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws, { defval: '' });
    // Preserva as chaves exatamente como estão no ficheiro
    excelRows = rows.map((r) => {
      const out = {};
      Object.keys(r).forEach((k) => (out[String(k)] = r[k]));
      return out;
    });
    if (!excelRows.length) throw new Error('Excel sem linhas.');
    headerMapping = computeHeaderMapping(excelRows[0]);
  }

  async function loadTemplate() {
    const res = await fetch(docxPath);
    if (!res.ok) throw new Error(`Falha ao carregar template (${docxPath}): ${res.status}`);
    templateArrayBuffer = await res.arrayBuffer();
  }

  // ---------- Main flow ----------
  async function init() {
    try {
      ensureDeps();

      // Aviso se abrir via file:// (fetch a ficheiros locais é bloqueado)
      if (location.protocol === 'file:') {
        setStatus('Estás a abrir via file:// — usa um servidor local (ex.: python -m http.server 8080).');
        console.warn('Abra via http://, não file://, para o fetch funcionar.');
      }

      setStatus('A carregar base e template…');
      await Promise.all([loadExcel(), loadTemplate()]);
      setStatus('Pronto. Introduz NIF, Owner e Owner e-mail.');
    } catch (err) {
      console.error(err);
      setStatus(err.message || 'Erro a iniciar a aplicação.');
    }
  }

  async function handleGenerate() {
    try {
      setStatus('');

      if (!excelRows.length || !headerMapping) {
        setStatus('Excel não carregado.');
        return;
      }
      if (!templateArrayBuffer) {
        setStatus('Template não carregado.');
        return;
      }

      const nif = (nifInput.value || '').trim();
      const owner = (ownerInput.value || '').trim();
      const ownerEmail = (ownerEmailInput.value || '').trim();

      if (!nif || !owner || !ownerEmail) {
        setStatus('Preencha NIF, Owner e Owner e-mail.');
        return;
      }

      const nifCol = headerMapping.nif;
      const cleanNif = normalizeNif(nif);

      // Encontrar matches por NIF
      const matches = excelRows
        .map((r, i) => ({ row: r, idx: i }))
        .filter((o) => normalizeNif(o.row[nifCol]) === cleanNif);

      if (!matches.length) {
        setStatus('NIF não encontrado na base.');
        return;
      }

      let chosen = matches[0];
      if (matches.length > 1) {
        // Seleção pelo utilizador
        const options = matches.map((o) => {
          const m = buildRecordMap(o.row, headerMapping);
          const label = `${m.Empresa || 'Sem nome'} — NIF ${m.NIF}${m['codigo postal'] ? ' • ' + m['codigo postal'] : ''}`;
          return { label, index: o.idx };
        });
        const val = await openMatchDialog(options);
        if (!val) {
          setStatus('Operação cancelada.');
          return;
        }
        chosen = matches.find((m) => String(m.idx) === String(val)) || chosen;
      }

      const map = buildRecordMap(chosen.row, headerMapping);
      renderPreview(map);

      // Placeholders no .docx (entre parênteses, sem estilos dentro dos parênteses)
      const placeholders = {
        'Empresa': map.Empresa,
        'Morada': map.Morada,
        'localidade': map.Localidade,
        'Concelho': map.Concelho,
        'Distrito': map.Distrito,
        'NIF': map.NIF,
        'capital social': map['capital social'],
        'Nome': map.Nome,
        // Excel usa "E-mail portugues", placeholder pede "email portugues"
        'email portugues': map['email portugues'],
        // Excel usa "código postal", placeholder pede "codigo postal"
        'codigo postal': map['codigo postal'],
        // Inputs adicionais
        'Owner': owner,
        'OwnerEmail': ownerEmail
      };

      setStatus('A gerar documento…');
      const zip = new PizZip(templateArrayBuffer);
      replaceInAllXml(zip, placeholders);
      const blob = zip.generate({ type: 'blob' });

      const safeName = (map.Empresa || map.NIF || 'NDA').replace(/[^\p{L}0-9 _.-]+/gu, '');
      saveAs(blob, `NDA_${safeName}.docx`);
      setStatus('Documento gerado com sucesso.');
    } catch (err) {
      console.error(err);
      setStatus('Erro ao gerar o documento. Verifica se o template contém os marcadores (Empresa) … (OwnerEmail) sem formatação dentro dos parênteses.');
    }
  }

  // ---------- Events ----------
  generateBtn.addEventListener('click', handleGenerate);

  // ---------- Boot ----------
  document.addEventListener('DOMContentLoaded', init);
})();
