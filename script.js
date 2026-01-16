let globalData = [];
let shiftChartInstance = null;
let statusChartInstance = null;

const toggleSwitch = document.getElementById("checkbox");
toggleSwitch.addEventListener("change", toggleTheme);

function toggleTheme(e) {
  const root = document.documentElement;
  const isDark = e.target.checked;
  const newTheme = isDark ? "dark" : "light";
  root.setAttribute("data-theme", newTheme);

  // Atualizar gráficos se houver dados
  if (globalData.length > 0) processData(globalData);
}

document.getElementById("excelInput").addEventListener("change", handleFile);

function handleFile(e) {
  const file = e.target.files[0];
  const reader = new FileReader();

  reader.onload = function (event) {
    const data = new Uint8Array(event.target.result);
    const workbook = XLSX.read(data, { type: "array" });
    const firstSheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheetName];
    // cellDates: true converte células de data do Excel para objetos Date do JS
    globalData = XLSX.utils.sheet_to_json(worksheet, { cellDates: true });

    processData(globalData);
  };
  reader.readAsArrayBuffer(file);
}

function processData(data) {
  document.getElementById("dashboard").style.display = "block";

  // 1. Métricas Básicas
  document.getElementById("totalRecords").innerText = data.length;

  // 2. Cálculo de Status e Absenteísmo
  let statusCounts = { Presente: 0, Falta: 0, Atestado: 0 };
  data.forEach((row) => {
    const status = row["Status"] || "Presente";
    statusCounts[status] = (statusCounts[status] || 0) + 1;
  });

  const totalAbsences =
    (statusCounts["Falta"] || 0) + (statusCounts["Atestado"] || 0);
  const absenceRate = ((totalAbsences / data.length) * 100).toFixed(1);
  document.getElementById("absenceRate").innerText = absenceRate + "%";

  // 3. Detecção de Conflitos (Mesma pessoa, mesma data, mesmo turno)
  // Simplificado para demonstração
  let conflicts = 0;
  const uniqueEntries = new Set();
  data.forEach((row) => {
    const key = `${row["Nome"]}-${row["Data"]}-${row["Turno"]}`;
    if (uniqueEntries.has(key)) conflicts++;
    else uniqueEntries.add(key);
  });
  document.getElementById("conflictsCount").innerText = conflicts;

  // 4. Renderizar Gráficos
  renderCharts(data, statusCounts);

  // 5. Renderizar Tabela de Faltas
  renderAbsenteeismTable(data);

  // 6. Renderizar Tabela de Atestados
  renderMedicalCertificatesTable(data);

  // 7. Renderizar Tabela de Conflitos
  renderConflictsTable(data);
}

function renderCharts(data, statusCounts) {
  // Destruir gráficos anteriores para evitar sobreposição
  if (shiftChartInstance) shiftChartInstance.destroy();
  if (statusChartInstance) statusChartInstance.destroy();

  // Configurar cores baseadas no tema
  const isDark = document.documentElement.getAttribute("data-theme") === "dark";
  Chart.defaults.color = isDark ? "#e0e0e0" : "#666";
  Chart.defaults.borderColor = isDark ? "#444" : "#ddd";

  // Gráfico de Turnos
  const turnos = {};
  data.forEach((row) => {
    const t = row["Turno"] || "Indefinido";
    turnos[t] = (turnos[t] || 0) + 1;
  });

  // Gerar Legenda Quantitativa - Turnos
  const shiftLegend = document.getElementById("shiftLegend");
  shiftLegend.innerHTML = Object.entries(turnos)
    .map(
      ([key, value]) => `
      <div class="legend-item">
        <span class="legend-color" style="background-color: #007bff"></span>
        <span>${key}: <strong>${value}</strong></span>
      </div>
    `,
    )
    .join("");

  shiftChartInstance = new Chart(document.getElementById("shiftChart"), {
    type: "bar",
    data: {
      labels: Object.keys(turnos),
      datasets: [
        {
          label: "Profissionais por Turno",
          data: Object.values(turnos),
          backgroundColor: "#007bff",
        },
      ],
    },
    options: {
      plugins: {
        title: { display: true, text: "Distribuição por Turno" },
      },
    },
  });

  // Gerar Legenda Quantitativa - Status
  const statusLegend = document.getElementById("statusLegend");
  const statusColors = ["#28a745", "#dc3545", "#ffc107"];

  statusLegend.innerHTML = Object.keys(statusCounts)
    .map((key, index) => {
      const color = statusColors[index % statusColors.length];
      return `
      <div class="legend-item">
        <span class="legend-color" style="background-color: ${color}"></span>
        <span>${key}: <strong>${statusCounts[key]}</strong></span>
      </div>
    `;
    })
    .join("");

  // Gráfico de Status
  statusChartInstance = new Chart(document.getElementById("statusChart"), {
    type: "doughnut",
    data: {
      labels: Object.keys(statusCounts),
      datasets: [
        {
          data: Object.values(statusCounts),
          backgroundColor: ["#28a745", "#dc3545", "#ffc107"],
          borderColor: isDark ? "#1e1e1e" : "#ffffff",
        },
      ],
    },
    options: {
      plugins: { title: { display: true, text: "Status da Equipe" } },
    },
  });
}

function renderAbsenteeismTable(data) {
  const tbody = document.getElementById("absenteeismTableBody");
  tbody.innerHTML = "";

  const absentees = data.filter((row) => row["Status"] === "Falta");

  if (absentees.length > 0) {
    document.getElementById("absenteeismTableContainer").style.display =
      "block";
    absentees.forEach((row) => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td>${row["Nome"] || "-"}</td>
        <td>${row["Data"] instanceof Date ? row["Data"].toLocaleDateString() : row["Data"] || "-"}</td>
        <td>${row["Turno"] || "-"}</td>
      `;
      tbody.appendChild(tr);
    });
  } else {
    document.getElementById("absenteeismTableContainer").style.display = "none";
  }
}

function renderMedicalCertificatesTable(data) {
  const tbody = document.getElementById("medicalCertificatesTableBody");
  tbody.innerHTML = "";

  const certificates = data.filter((row) => row["Status"] === "Atestado");

  if (certificates.length > 0) {
    document.getElementById("medicalCertificatesTableContainer").style.display =
      "block";
    certificates.forEach((row) => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td>${row["Nome"] || "-"}</td>
        <td>${
          row["Data"] instanceof Date
            ? row["Data"].toLocaleDateString()
            : row["Data"] || "-"
        }</td>
        <td>${row["Turno"] || "-"}</td>
      `;
      tbody.appendChild(tr);
    });
  } else {
    document.getElementById("medicalCertificatesTableContainer").style.display =
      "none";
  }
}

function renderConflictsTable(data) {
  const tbody = document.getElementById("conflictsTableBody");
  tbody.innerHTML = "";

  const uniqueEntries = new Set();
  const conflicts = [];

  data.forEach((row) => {
    const key = `${row["Nome"]}-${row["Data"]}-${row["Turno"]}`;
    if (uniqueEntries.has(key)) {
      conflicts.push(row);
    } else {
      uniqueEntries.add(key);
    }
  });

  if (conflicts.length > 0) {
    document.getElementById("conflictsTableContainer").style.display = "block";
    conflicts.forEach((row) => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td>${row["Nome"] || "-"}</td>
        <td>${
          row["Data"] instanceof Date
            ? row["Data"].toLocaleDateString()
            : row["Data"] || "-"
        }</td>
        <td>${row["Turno"] || "-"}</td>
      `;
      tbody.appendChild(tr);
    });
  } else {
    document.getElementById("conflictsTableContainer").style.display = "none";
  }
}
