
// Campos e estado em memória
const el = (id) => document.getElementById(id);
const tabela = document.getElementById('tabela').querySelector('tbody');

const SHEET_NAME = 'BASE_DADOS';
const HEADERS = [
  'ID','Item','Unidade','Ano','Mês','Consumo','Tipo_Consumo','Gasto','Tipo_Gasto'
];

let workbook = null;        // XLSX.WorkBook
let dados = [];             // Array de objetos {ID, Item, ...}
let proximoId = 1;          // Auto-incremento simples

// Normaliza números no padrão pt-BR (troca vírgula por ponto)
function toNumber(v) {
  if (v === null || v === undefined) return 0;
  if (typeof v === 'number') return v;
  const s = String(v).trim().replace(/\./g, '').replace(',', '.'); // "1.234,56" -> "1234.56"
  const n = parseFloat(s);
  return Number.isNaN(n) ? 0 : n;
}

// Cria um novo workbook com a planilha e cabeçalhos
function criaWorkbookVazio() {
  const ws = XLSX.utils.aoa_to_sheet([HEADERS]); // apenas a linha de cabeçalho
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, SHEET_NAME);
  return wb;
}

// Lê planilha do workbook para 'dados'
function carregarDadosDoWorkbook() {
  const ws = workbook.Sheets[SHEET_NAME];
  if (!ws) {
    // se não existir, cria
    const novo = XLSX.utils.aoa_to_sheet([HEADERS]);
    workbook.Sheets[SHEET_NAME] = novo;
  }
  // Converte para json preservando vazios
  const arr = XLSX.utils.sheet_to_json(workbook.Sheets[SHEET_NAME], {
    header: HEADERS,
    range: 0,
    defval: '',
  });

  // Remove a primeira linha se for cabeçalho duplicado
  // (sheet_to_json com header: HEADERS já trata, mas garantimos)
  dados = arr.filter((row, idx) => !(idx === 0 && row.ID === 'ID'));

  // Atualiza próximo ID
  const maxId = dados.reduce((m, r) => Math.max(m, Number(r.ID || 0)), 0);
  proximoId = maxId + 1;

  renderTabela();
}

// Escreve 'dados' no workbook (substitui sheet) e baixa arquivo
function salvarWorkbookEmDisco(nomeArquivo = 'base_dados.xlsx') {
  const rows = [HEADERS, ...dados.map(r => ([
    r.ID, r.Item, r.Unidade, r.Ano, r['Mês'], r.Consumo, r['Tipo_Consumo'], r.Gasto, r['Tipo_Gasto']
  ]))];
  const ws = XLSX.utils.aoa_to_sheet(rows);
  workbook.Sheets[SHEET_NAME] = ws;
  XLSX.writeFile(workbook, nomeArquivo);
}

// Renderiza tabela
function renderTabela() {
  tabela.innerHTML = '';
  dados.forEach(reg => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${reg.ID}</td>
      <td>${reg.Item}</td>
      <td>${reg.Unidade}</td>
      <td>${reg.Ano}</td>
      <td>${reg['Mês']}</td>
      <td>${reg.Consumo}</td>
      <td>${reg['Tipo_Consumo']}</td>
      <td>${reg.Gasto}</td>
      <td>${reg['Tipo_Gasto']}</td>
    `;
    // Clique para carregar no formulário
    tr.addEventListener('click', () => preencherFormulario(reg));
    tabela.appendChild(tr);
  });
}

// Preenche formulário para edição
function preencherFormulario(reg) {
  el('id').value = reg.ID;
  el('item').value = reg.Item;
  el('unidade').value = reg.Unidade;
  el('ano').value = reg.Ano;
  el('mes').value = String(reg['Mês']);
  el('consumo').value = reg.Consumo;
  el('tipo_consumo').value = reg['Tipo_Consumo'];
  el('gasto').value = reg.Gasto;
  el('tipo_gasto').value = reg['Tipo_Gasto'];
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

// Limpa formulário
function limparFormulario() {
  el('id').value = '';
  el('item').value = '';
  el('unidade').value = '';
  el('ano').value = '';
  el('mes').value = '';
  el('consumo').value = '';
  el('tipo_consumo').value = '';
  el('gasto').value = '';
  el('tipo_gasto').value = '';
}

// Validação básica
function validar() {
  const obrig = ['item','unidade','ano','mes','tipo_consumo','tipo_gasto'];
  for (const id of obrig) {
    if (!el(id).value) {
      alert('Preencha o campo: ' + id.replace('_',' '));
      el(id).focus();
      return false;
    }
  }
  return true;
}

// === AÇÕES PÚBLICAS (chamadas pelos botões) ===
window.salvar = function salvar() {
  if (!validar()) return;
  const reg = {
    ID: el('id').value ? Number(el('id').value) : proximoId++,
    Item: el('item').value,
    Unidade: el('unidade').value,
    Ano: Number(el('ano').value),
    'Mês': Number(el('mes').value),
    Consumo: toNumber(el('consumo').value),
    'Tipo_Consumo': el('tipo_consumo').value,
    Gasto: toNumber(el('gasto').value),
    'Tipo_Gasto': el('tipo_gasto').value,
  };

  // Se já existir, atualiza; senão insere
  const idx = dados.findIndex(r => Number(r.ID) === Number(reg.ID));
  if (idx >= 0) dados[idx] = reg;
  else dados.push(reg);

  renderTabela();
  salvarWorkbookEmDisco('base_dados.xlsx');
  limparFormulario();
  alert('Registro salvo com sucesso!');
};

window.atualizar = function atualizar() {
  const id = Number(el('id').value);
  if (!id) { alert('Selecione um registro (clique na tabela) antes de atualizar.'); return; }
  return window.salvar(); // salvar() já cobre atualizar
};

window.excluir = function excluir() {
  const id = Number(el('id').value);
  if (!id) { alert('Selecione um registro (clique na tabela) antes de excluir.'); return; }
  dados = dados.filter(r => Number(r.ID) !== id);
  renderTabela();
  salvarWorkbookEmDisco('base_dados.xlsx');
  limparFormulario();
  alert('Registro excluído.');
};

// === LEITURA DO ARQUIVO VIA INPUT ===
document.getElementById('arquivo').addEventListener('change', function (e) {
  const file = e.target.files?.[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = (evt) => {
    const data = evt.target.result;
    workbook = XLSX.read(data, { type: 'array' });
    carregarDadosDoWorkbook();
  };
  reader.readAsArrayBuffer(file);
});


// Inicialização: cria workbook vazio se o usuário não abrir arquivo
document.addEventListener('DOMContentLoaded', () => {
  workbook = criaWorkbookVazio();
  carregarDadosDoWorkbook();
});
