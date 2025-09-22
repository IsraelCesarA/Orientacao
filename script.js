const dataContainer = document.getElementById('data-container');
const addRowBtn = document.getElementById('add-row-btn');
const form = document.getElementById('excel-form');

function createDataRow(initial = false) {
  const newRow = document.createElement('div');
  newRow.className = 'data-row';

  newRow.innerHTML = `
    <div class="data-field">
      <label>Data</label>
      <input type="text" name="data_fortamo[]" placeholder="DD/MM/AAAA" required>
    </div>
    <div class="data-field">
      <label>Linha</label>
      <input type="text" name="linha[]" maxlength="3" required>
    </div>
    <div class="data-field">
      <label>Empresa</label>
      <input type="text" name="empresa[]" maxlength="2" required>
    </div>
    <div class="data-field">
      <label>Veículo</label>
      <input type="text" name="veiculo[]" maxlength="3" required>
    </div>
    <div class="data-field">
      <label>Motorista</label>
      <input type="text" name="motorista[]" maxlength="20" required>
    </div>
    <div class="data-field">
      <label>Matrícula</label>
      <input type="text" name="matricula[]" maxlength="10" required>
    </div>
    ${!initial ? '<button type="button" class="remove-row-btn" onclick="removeDataRow(this)">Remover</button>' : ''}
  `;
  dataContainer.appendChild(newRow);
}

function removeDataRow(button) {
  const rowToRemove = button.closest('.data-row');
  rowToRemove.remove();
}

document.addEventListener('DOMContentLoaded', () => {
  createDataRow(true);
});

addRowBtn.addEventListener('click', () => {
  createDataRow();
});

form.addEventListener('submit', (e) => {
  e.preventDefault();

  const titulo = document.getElementById('titulo').value;
  const orientacao = document.getElementById('orientacao').value;

  // Dados com título + cabeçalho
  const data = [
    [titulo], // título digitado
    [], // linha em branco
    ["Data", "Linha", "Empresa", "Veículo", "Motorista", "Matrícula"] // cabeçalho da tabela
  ];

  // Pega todas as linhas preenchidas
  const rows = document.querySelectorAll('.data-row');
  rows.forEach(row => {
    const inputs = row.querySelectorAll('input');
    const values = Array.from(inputs).map(i => i.value);
    data.push(values);
  });

  // Adiciona orientação no final
  if (orientacao.trim() !== "") {
    data.push([]);
    data.push(["Orientação:", orientacao]);
  }

  // Cria planilha
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(data);

  // Mescla título (A1 até F1)
  ws['!merges'] = [{ s: {r:0, c:0}, e: {r:0, c:5} }];

  // Estilo do título
  if (!ws['A1'].s) ws['A1'].s = {};
  ws['A1'].s = {
    font: { bold: true, sz: 16, color: { rgb: "FF0000" } },
    alignment: { horizontal: "center" }
  };

  // Estilo do cabeçalho (linha 3)
  const headers = ["A3","B3","C3","D3","E3","F3"];
  headers.forEach(cell => {
    if (!ws[cell]) return;
    if (!ws[cell].s) ws[cell].s = {};
    ws[cell].s = {
      font: { bold: true, sz: 12, color: { rgb: "000000" } },
      alignment: { horizontal: "center" }
    };
  });

  // Adiciona a aba
  XLSX.utils.book_append_sheet(wb, ws, "Dados");

  // Download
  XLSX.writeFile(wb, "dados_planilha.xlsx");
});
