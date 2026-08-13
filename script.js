const MAX_FILES = 20;
let files = [];
let history = [];

const dropzone = document.getElementById('dropzone');
const fileInput = document.getElementById('fileInput');
const filelistEl = document.getElementById('filelist');
const filecountEl = document.getElementById('filecount');
const selectRowEl = document.getElementById('selectRow');
const selectAllBtn = document.getElementById('selectAll');
const selectNoneBtn = document.getElementById('selectNone');
const poolWrap = document.getElementById('poolWrap');
const emptyMsg = document.getElementById('emptyMsg');
const poolCountEl = document.getElementById('poolCount');
const btnSortear = document.getElementById('btnSortear');
const ticketEl = document.getElementById('ticket');
const dedupeToggle = document.getElementById('dedupe');
const histList = document.getElementById('histList');
const flapBoard = document.getElementById('flapBoard');

dropzone.addEventListener('click', () => fileInput.click());
dropzone.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); fileInput.click(); } });
dropzone.addEventListener('dragover', e => { e.preventDefault(); dropzone.classList.add('drag'); });
dropzone.addEventListener('dragleave', () => dropzone.classList.remove('drag'));
dropzone.addEventListener('drop', e => {
  e.preventDefault();
  dropzone.classList.remove('drag');
  handleFiles(e.dataTransfer.files);
});
fileInput.addEventListener('change', e => { handleFiles(e.target.files); fileInput.value=''; });

document.getElementById('clearAll').addEventListener('click', () => {
  files = [];
  renderFiles();
  updatePool();
});
document.getElementById('clearHist').addEventListener('click', () => {
  history = [];
  renderHistory();
  updatePool();
});
selectAllBtn.addEventListener('click', () => {
  files.forEach(f => { if (!f.error) f.included = true; });
  renderFiles();
  updatePool();
});
selectNoneBtn.addEventListener('click', () => {
  files.forEach(f => { if (!f.error) f.included = false; });
  renderFiles();
  updatePool();
});
dedupeToggle.addEventListener('change', updatePool);

function normCpf(cpf){
  return String(cpf).replace(/[^\d]/g, '');
}

function maskCpf(cpf){
  const d = normCpf(cpf).padStart(11, '0');
  return '***.' + d.slice(3,6) + '.' + d.slice(6,9) + '-**';
}

function excelToDate(v){
  if (v instanceof Date) return v;
  if (v && typeof v === 'object' && v.result !== undefined) return excelToDate(v.result);
  return null;
}

function isNumberLike(v){
  return typeof v === 'number' && !isNaN(v);
}

function stripAccents(s){
  return String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '');
}

function classifyRow(row){
  const F = excelToDate(row.getCell(6).value);
  const O = row.getCell(15).value;
  const Praw = row.getCell(16).value;
  const R = excelToDate(row.getCell(18).value);

  const P = (Praw && typeof Praw === 'object' && Praw.richText)
    ? Praw.richText.map(t => t.text).join('')
    : Praw;

  const obsNorm = typeof P === 'string' ? stripAccents(P).toLowerCase() : '';

  const bloqueado = obsNorm.includes('multa em atraso') || obsNorm.includes('nao emprestar');
  const acordo = obsNorm.includes('acordo');
  const o20 = isNumberLike(O) && O === 20;

  let delta = null;
  if (F instanceof Date && R instanceof Date){
    delta = Math.round((R - F) / (1000 * 60 * 60 * 24));
  }

  if (bloqueado) return 'BLOQUEADO';
  if (acordo) return 'LARANJA';
  if (o20) return 'VERDE';
  if (delta !== null && delta >= 1 && delta < 90) return 'AMARELO';
  if (delta !== null && delta >= 90) return 'VERMELHO';
  return 'BRANCO';
}

async function handleFiles(fileList){
  const incoming = Array.from(fileList).filter(f => /\.xlsx$/i.test(f.name));
  for (const f of incoming){
    if (files.length >= MAX_FILES){
      alert('Limite de ' + MAX_FILES + ' planilhas atingido.');
      break;
    }
    const id = Date.now() + '_' + Math.random().toString(36).slice(2,8);
    const entry = { id, name: f.name, alias: f.name, rows: [], counts: {}, error: null, included: true };
    files.push(entry);
    renderFiles();
    try{
      const buf = await f.arrayBuffer();
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(buf);
      const ws = wb.worksheets[0];
      const rows = [];
      const counts = {};
      ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
        if (rowNumber === 1) return;
        const cpfCell = row.getCell(2);
        const nomeCell = row.getCell(1);
        const cpfVal = cpfCell.value;
        if (cpfVal === null || cpfVal === undefined || String(cpfVal).trim() === '') return;
        const cat = classifyRow(row);
        counts[cat] = (counts[cat] || 0) + 1;
        if (cat !== 'BRANCO') return;
        rows.push({
          nome: nomeCell.value ? String(nomeCell.value).trim() : '(sem nome)',
          cpf: String(cpfVal).trim(),
          linha: rowNumber
        });
      });
      entry.rows = rows;
      entry.counts = counts;
    }catch(err){
      entry.error = 'Erro ao ler arquivo';
      console.error(err);
    }
    renderFiles();
    updatePool();
  }
}

function renderFiles(){
  filelistEl.innerHTML = '';
  if (files.length === 0){
    filecountEl.textContent = 'Nenhuma planilha carregada';
    selectRowEl.style.display = 'none';
  } else {
    filecountEl.innerHTML = '<b>' + files.length + '</b> / ' + MAX_FILES + ' planilhas carregadas';
    selectRowEl.style.display = 'flex';
  }
  files.forEach(f => {
    const li = document.createElement('li');
    if (f.included === false) li.classList.add('excluded');

    if (f.error){
      li.innerHTML = `<span class="fname">${escapeHtml(f.name)}</span><span class="err">${f.error}</span>`;
    } else {
      const finfo = document.createElement('div');
      finfo.className = 'finfo';

      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.className = 'finclude';
      cb.checked = f.included !== false;
      cb.title = 'Participa do sorteio agora';
      cb.addEventListener('change', () => {
        f.included = cb.checked;
        li.classList.toggle('excluded', !cb.checked);
        updatePool();
      });

      const fnameWrap = document.createElement('span');
      fnameWrap.className = 'fname-wrap';
      fnameWrap.title = 'Clique para editar o nome exibido no sorteio (útil se o nome do arquivo for sensível)';
      fnameWrap.addEventListener('click', () => startEditAlias(f, fnameWrap));

      const fname = document.createElement('span');
      fname.className = 'fname';
      fname.textContent = f.alias || f.name;

      const editIcon = document.createElement('span');
      editIcon.className = 'fname-edit-icon';
      editIcon.textContent = '✎';
      editIcon.setAttribute('aria-hidden', 'true');

      fnameWrap.appendChild(fname);
      fnameWrap.appendChild(editIcon);

      finfo.appendChild(cb);
      finfo.appendChild(fnameWrap);
      li.appendChild(finfo);

      const fstats = document.createElement('span');
      fstats.className = 'fstats';
      fstats.innerHTML = `<span class="n">${f.rows.length}</span><span class="t">elegíveis</span>`;
      li.appendChild(fstats);
    }
    const rm = document.createElement('button');
    rm.className = 'rm';
    rm.innerHTML = '✕';
    rm.setAttribute('aria-label', 'Remover ' + f.name);
    rm.addEventListener('click', () => {
      files = files.filter(x => x.id !== f.id);
      renderFiles();
      updatePool();
    });
    li.appendChild(rm);
    filelistEl.appendChild(li);
  });
}

function startEditAlias(f, fnameEl){
  const input = document.createElement('input');
  input.type = 'text';
  input.className = 'fname-edit';
  input.value = f.alias || f.name;
  input.maxLength = 80;

  fnameEl.replaceWith(input);
  input.focus();
  input.select();

  function commit(){
    const val = input.value.trim();
    f.alias = val || f.name;
    renderFiles();
    updatePool();
  }

  input.addEventListener('keydown', e => {
    if (e.key === 'Enter'){ e.preventDefault(); commit(); }
    if (e.key === 'Escape'){ e.preventDefault(); renderFiles(); }
  });
  input.addEventListener('blur', commit);
}

function getPool(){
  let pool = [];
  files.forEach(f => {
    if (f.error) return;
    if (f.included === false) return;
    f.rows.forEach(r => pool.push({ ...r, arquivo: f.alias || f.name }));
  });
  if (dedupeToggle.checked){
    const seen = new Set();
    pool = pool.filter(item => {
      const key = normCpf(item.cpf);
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
  }
  const drawn = new Set(history.map(h => normCpf(h.cpf)));
  pool = pool.filter(item => !drawn.has(normCpf(item.cpf)));
  return pool;
}

function updatePool(){
  const pool = getPool();
  if (pool.length === 0){
    poolWrap.style.display = 'none';
    emptyMsg.style.display = 'block';
    if (files.length === 0){
      emptyMsg.textContent = 'Anexe pelo menos uma planilha para começar.';
    } else if (history.length > 0){
      emptyMsg.textContent = 'Todos os clientes elegíveis já foram sorteados. Limpe o histórico para permitir novos sorteios ou adicione mais planilhas.';
    } else {
      emptyMsg.textContent = 'Nenhum cliente elegível foi encontrado nas planilhas marcadas para participar. Confira se há planilhas desmarcadas ou remova o filtro de duplicados.';
    }
  } else {
    poolWrap.style.display = 'flex';
    emptyMsg.style.display = 'none';
    poolCountEl.textContent = pool.length;
  }
}

function escapeHtml(s){
  return String(s).replace(/[&<>"']/g, m => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m]));
}

let flapCellRefs = [];
let currentFlapChars = [];

function ensureFlapBoard(sampleStr){
  if (flapBoard.dataset.len == String(sampleStr.length)) return;
  flapBoard.innerHTML = '';
  flapCellRefs = [];
  currentFlapChars = [];
  for (const ch of sampleStr){
    if (ch === '.' || ch === '-'){
      const sep = document.createElement('span');
      sep.className = 'flap-sep';
      sep.textContent = ch;
      flapBoard.appendChild(sep);
    } else {
      const cell = document.createElement('div');
      cell.className = 'flap-cell';
      flapBoard.appendChild(cell);
      flapCellRefs.push(cell);
      currentFlapChars.push('');
    }
  }
  flapBoard.dataset.len = String(sampleStr.length);
}

function setFlapValue(str){
  ensureFlapBoard(str);
  let ci = 0;
  for (const ch of str){
    if (ch === '.' || ch === '-') continue;
    const cell = flapCellRefs[ci];
    if (currentFlapChars[ci] !== ch){
      currentFlapChars[ci] = ch;
      cell.textContent = ch;
      cell.classList.remove('flip');
      void cell.offsetWidth;
      cell.classList.add('flip');
    }
    ci++;
  }
}

setFlapValue('***.***.***-**');

btnSortear.addEventListener('click', () => {
  const pool = getPool();
  if (pool.length === 0) return;
  btnSortear.disabled = true;
  ticketEl.classList.remove('show');
  flapBoard.classList.remove('won');

  const winner = pool[Math.floor(Math.random() * pool.length)];
  const reduced = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  const totalTicks = reduced ? 6 : (46 + Math.floor(Math.random() * 8));
  let tick = 0;

  function nextTick(){
    const r = pool[Math.floor(Math.random() * pool.length)];
    setFlapValue(maskCpf(r.cpf));
    tick++;

    if (tick >= totalTicks){
      setFlapValue(maskCpf(winner.cpf));
      flapBoard.classList.add('won');
      showResult(winner);
      btnSortear.disabled = false;
      return;
    }

    const progress = tick / totalTicks;
    const eased = Math.pow(progress, 2.4);
    const delay = 45 + eased * 215;
    setTimeout(nextTick, delay);
  }

  setTimeout(nextTick, 45);
});

document.getElementById('ticketClose').addEventListener('click', () => {
  ticketEl.classList.remove('show');
});

function showResult(winner){
  document.getElementById('tNome').textContent = winner.nome;
  document.getElementById('tCpf').textContent = maskCpf(winner.cpf);
  document.getElementById('tArquivo').textContent = winner.arquivo;
  document.getElementById('tLinha').textContent = winner.linha;
  ticketEl.classList.add('show');

  history.unshift({ nome: winner.nome, cpf: winner.cpf, arquivo: winner.arquivo, hora: new Date().toLocaleTimeString('pt-BR') });
  renderHistory();
  updatePool();

  if (window.__armIdleReturn) window.__armIdleReturn();
}

function renderHistory(){
  histList.innerHTML = '';
  if (history.length === 0){
    histList.innerHTML = '<li class="hist-empty" style="list-style:none;">Nenhum sorteio realizado ainda.</li>';
    return;
  }
  history.forEach(h => {
    const li = document.createElement('li');
    li.innerHTML = `<span class="hnome">${escapeHtml(h.nome)}</span><span class="hcpf">${escapeHtml(maskCpf(h.cpf))}</span>`;
    histList.appendChild(li);
  });
}
const btnTheme = document.getElementById('btnTheme');
const THEME_KEY = 'sorteio-theme';

function applyTheme(theme){
  if (theme === 'light'){
    document.body.classList.add('light-mode');
    btnTheme.textContent = 'Modo Escuro';
    btnTheme.classList.add('active');
  } else {
    document.body.classList.remove('light-mode');
    btnTheme.textContent = 'Modo Claro';
    btnTheme.classList.remove('active');
  }
}

let savedTheme = 'dark';
try{ savedTheme = localStorage.getItem(THEME_KEY) || 'dark'; }catch(e){}
applyTheme(savedTheme);

btnTheme.addEventListener('click', () => {
  const isLight = document.body.classList.contains('light-mode');
  const newTheme = isLight ? 'dark' : 'light';
  try{ localStorage.setItem(THEME_KEY, newTheme); }catch(e){}
  applyTheme(newTheme);
});

const btnLive = document.getElementById('btnLive');

btnLive.addEventListener('click', () => {
  document.body.classList.toggle('live-mode-active');
  btnLive.classList.toggle('active');
  
  if (document.body.classList.contains('live-mode-active')) {
    btnLive.textContent = 'Sair do Modo Live';
  } else {
    btnLive.textContent = 'Modo Live';
  }
});


updatePool();

(function(){
  const idleScreen = document.getElementById('idleScreen');
  if (!idleScreen) return;

  const IDLE_DELAY = 10000; 
  let idleTimer = null;

  function showIdle(){
    idleScreen.classList.remove('idle-hidden');
  }
  function hideIdle(){
    idleScreen.classList.add('idle-hidden');
  }
  function resetIdleTimer(){
    clearTimeout(idleTimer);
    idleTimer = setTimeout(showIdle, IDLE_DELAY);
  }

  function wake(){
    hideIdle();
    resetIdleTimer();
  }

  document.addEventListener('mousemove', wake);
  document.addEventListener('touchstart', wake, { passive: true });
  document.addEventListener('click', wake);
  document.addEventListener('keydown', wake);

  window.__armIdleReturn = function(){
    resetIdleTimer();
  };

  showIdle();
  resetIdleTimer();
})();
