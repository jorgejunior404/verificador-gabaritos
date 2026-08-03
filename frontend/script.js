const dropzoneOficial = document.getElementById("dropzone-oficial");
const dropzoneOficialText = document.getElementById("dropzone-oficial-text");
const fileOficial = document.getElementById("file-oficial");
const materiasOficialEl = document.getElementById("materias-oficial");

const dropzoneConferencia = document.getElementById("dropzone-conferencia");
const dropzoneConferenciaText = document.getElementById("dropzone-conferencia-text");
const fileConferencia = document.getElementById("file-conferencia");
const materiasConferenciaEl = document.getElementById("materias-conferencia");

const apenasDivergencias = document.getElementById("apenas-divergencias");
const restringirRevisado = document.getElementById("restringir-revisado");
const verifyBtn = document.getElementById("verify-btn");
const loading = document.getElementById("loading");
const resultEl = document.getElementById("result");
const errorEl = document.getElementById("error");

let arquivoOficial = null;
let arquivoConferencia = null;

const API_BASE = "";

function atualizarBotao() {
  verifyBtn.disabled = !(arquivoOficial && arquivoConferencia);
}

function configurarDropzone(dropzone, textEl, inputEl, aoSelecionar) {
  inputEl.addEventListener("change", (e) => {
    if (e.target.files.length) aoSelecionar(e.target.files[0]);
  });

  ["dragover", "dragleave", "drop"].forEach((evt) => {
    dropzone.addEventListener(evt, (e) => e.preventDefault());
  });

  dropzone.addEventListener("dragover", () => dropzone.classList.add("dragover"));
  dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
  dropzone.addEventListener("drop", (e) => {
    dropzone.classList.remove("dragover");
    if (e.dataTransfer.files.length) aoSelecionar(e.dataTransfer.files[0]);
  });
}

async function carregarMaterias(arquivo, containerEl) {
  containerEl.innerHTML = `<p class="materias-loading">Lendo matérias do arquivo...</p>`;
  containerEl.classList.remove("hidden");

  const formData = new FormData();
  formData.append("arquivo", arquivo);

  try {
    const res = await fetch(`${API_BASE}/materias`, { method: "POST", body: formData });
    const data = await res.json();

    if (!res.ok) {
      containerEl.innerHTML = `<p class="materias-erro">Não consegui ler as matérias: ${data.detail || "erro desconhecido"}</p>`;
      return;
    }

    if (!data.materias.length) {
      containerEl.innerHTML = `<p class="materias-erro">Nenhuma matéria reconhecida nesse arquivo.</p>`;
      return;
    }

    const itens = data.materias
      .map(
        (m, i) => `
        <label class="materia-item">
          <input type="checkbox" class="materia-checkbox" value="${m.nome.replace(/"/g, "&quot;")}" checked />
          ${m.nome} <span class="materia-count">(${m.total_questoes})</span>
        </label>
      `
      )
      .join("");

    containerEl.innerHTML = `
      <div class="materias-header">
        <span>${data.materias.length} matéria(s) encontrada(s) — desmarque as que não quer comparar:</span>
        <button type="button" class="materias-toggle-all" data-state="all">Desmarcar todas</button>
      </div>
      <div class="materias-lista">${itens}</div>
    `;

    const btnToggle = containerEl.querySelector(".materias-toggle-all");
    btnToggle.addEventListener("click", () => {
      const checkboxes = containerEl.querySelectorAll(".materia-checkbox");
      const marcarTodas = btnToggle.dataset.state === "none";
      checkboxes.forEach((cb) => (cb.checked = marcarTodas));
      btnToggle.dataset.state = marcarTodas ? "all" : "none";
      btnToggle.textContent = marcarTodas ? "Desmarcar todas" : "Marcar todas";
    });
  } catch (err) {
    containerEl.innerHTML = `<p class="materias-erro">Erro ao ler matérias: ${err.message}</p>`;
  }
}

function materiasSelecionadas(containerEl) {
  return Array.from(containerEl.querySelectorAll(".materia-checkbox:checked"))
    .map((cb) => cb.value)
    .join("||");
}

configurarDropzone(dropzoneOficial, dropzoneOficialText, fileOficial, (file) => {
  arquivoOficial = file;
  dropzoneOficialText.textContent = file.name;
  dropzoneOficial.classList.add("has-file");
  atualizarBotao();
  carregarMaterias(file, materiasOficialEl);
});

configurarDropzone(dropzoneConferencia, dropzoneConferenciaText, fileConferencia, (file) => {
  arquivoConferencia = file;
  dropzoneConferenciaText.textContent = file.name;
  dropzoneConferencia.classList.add("has-file");
  atualizarBotao();
  carregarMaterias(file, materiasConferenciaEl);
});

verifyBtn.addEventListener("click", async () => {
  if (!arquivoOficial || !arquivoConferencia) return;

  resultEl.classList.add("hidden");
  errorEl.classList.add("hidden");
  loading.classList.remove("hidden");
  verifyBtn.disabled = true;

  const formData = new FormData();
  formData.append("gabarito_oficial", arquivoOficial);
  formData.append("planilha_conferencia", arquivoConferencia);
  formData.append("apenas_divergencias", apenasDivergencias.checked);
  formData.append("restringir_ao_revisado", restringirRevisado.checked);
  formData.append("materias_manual_selecionadas", materiasSelecionadas(materiasOficialEl));
  formData.append("materias_conferencia_selecionadas", materiasSelecionadas(materiasConferenciaEl));

  try {
    const res = await fetch(`${API_BASE}/verificar`, {
      method: "POST",
      body: formData,
    });

    const data = await res.json();

    if (!res.ok) {
      throw new Error(data.detail || "Erro ao processar as planilhas.");
    }

    renderResultado(data);
  } catch (err) {
    errorEl.textContent = `Erro: ${err.message}`;
    errorEl.classList.remove("hidden");
  } finally {
    loading.classList.add("hidden");
    atualizarBotao();
  }
});

function renderResultado(data) {
  const { resumo, resultados, download_url, mensagem } = data;

  const avisoHtml = mensagem
    ? `<div class="aviso-box">${mensagem}</div>`
    : "";

  const detalhamentoHtml = resumo.detalhamento_por_materia
    .map(
      (m) => `
        <tr>
          <td>${m.materia}</td>
          <td>${m.total_questoes}</td>
          <td>${m.questoes_ok}</td>
          <td class="${m.questoes_divergentes > 0 ? "status-erro" : ""}">${m.questoes_divergentes}</td>
          <td>${m.ids_ausentes}</td>
          <td>${m.gabaritos_vazios}</td>
          <td>${m.percentual_acerto.toFixed(2)}%</td>
        </tr>
      `
    )
    .join("");

  const linhas = resultados
    .map(
      (q) => `
      <tr class="${q.status === "OK" ? "" : "divergente"}">
        <td>${q.materia}</td>
        <td>${q.id}</td>
        <td>${q.gabarito_oficial || "-"}</td>
        <td>${q.gabarito_conferencia || "-"}</td>
        <td class="${q.status === "OK" ? "status-ok" : "status-erro"}">${q.status}</td>
        <td>${q.observacao}</td>
      </tr>
    `
    )
    .join("");

  resultEl.innerHTML = `
    ${avisoHtml}

    <div class="summary">
      <div class="summary-item">
        <span class="num">${resumo.materias_comparadas}</span>
        <span class="label">Matérias</span>
      </div>
      <div class="summary-item">
        <span class="num">${resumo.total_questoes}</span>
        <span class="label">Questões</span>
      </div>
      <div class="summary-item divergencias">
        <span class="num">${resumo.questoes_divergentes}</span>
        <span class="label">Divergências</span>
      </div>
      <div class="summary-item">
        <span class="num">${resumo.percentual_acerto.toFixed(2)}%</span>
        <span class="label">Acerto</span>
      </div>
    </div>

    <a class="download-btn" href="${API_BASE}${download_url}" download>
      Baixar relatório completo (.xlsx)
    </a>

    <h3 class="section-title">Detalhamento por matéria</h3>
    <table>
      <thead>
        <tr>
          <th>Matéria</th>
          <th>Total</th>
          <th>OK</th>
          <th>Divergentes</th>
          <th>Ausentes</th>
          <th>Vazios</th>
          <th>% Acerto</th>
        </tr>
      </thead>
      <tbody>${detalhamentoHtml}</tbody>
    </table>

    <h3 class="section-title">Todas as questões</h3>
    <table>
      <thead>
        <tr>
          <th>Matéria</th>
          <th>ID</th>
          <th>Oficial</th>
          <th>Conferência</th>
          <th>Status</th>
          <th>Observação</th>
        </tr>
      </thead>
      <tbody>${linhas}</tbody>
    </table>
  `;
  resultEl.classList.remove("hidden");
}
