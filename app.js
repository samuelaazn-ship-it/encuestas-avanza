const els = {
  status: document.querySelector("#status"),
  total: document.querySelector("#total"),
  goalTotal: document.querySelector("#goalTotal"),
  overallPercent: document.querySelector("#overallPercent"),
  reachedCount: document.querySelector("#reachedCount"),
  lastUpdate: document.querySelector("#lastUpdate"),
  careerList: document.querySelector("#careerList"),
  refresh: document.querySelector("#refresh"),
};

const formatNumber = new Intl.NumberFormat("es-CL");

function setStatus(text, isError = false) {
  els.status.textContent = text;
  els.status.classList.toggle("error", isError);
}

function careerRow(item) {
  const pct = Number.isFinite(item.percent) ? item.percent : 0;
  const width = Math.min(100, Math.max(0, pct));
  const row = document.createElement("article");
  row.className = `career${item.reached ? " reached" : ""}`;

  row.innerHTML = `
    <div class="careerName">
      <strong></strong>
      <span></span>
    </div>
    <div class="progressWrap">
      <div class="progressLabel">
        <span></span>
        <span></span>
      </div>
      <div class="track"><div class="bar"></div></div>
    </div>
    <div class="number"></div>
    <div class="badge"></div>
  `;

  row.querySelector(".careerName strong").textContent = item.name;
  row.querySelector(".careerName span").textContent = `${formatNumber.format(item.current)} de ${formatNumber.format(item.goal)}`;
  row.querySelector(".progressLabel span:first-child").textContent = `${pct}%`;
  row.querySelector(".progressLabel span:last-child").textContent = item.reached ? "Meta cumplida" : `Faltan ${formatNumber.format(item.missing)}`;
  row.querySelector(".bar").style.width = `${width}%`;
  row.querySelector(".number").textContent = formatNumber.format(item.current);
  row.querySelector(".badge").textContent = item.reached ? "Alcanzada" : "En curso";

  return row;
}

function render(data) {
  els.total.textContent = formatNumber.format(data.total);
  els.goalTotal.textContent = formatNumber.format(data.goalTotal);
  els.overallPercent.textContent = `${data.overallPercent}% completado`;
  els.reachedCount.textContent = `${data.reachedCount}/${data.careerCount}`;
  els.lastUpdate.textContent = `Actualizado: ${data.generatedAt} | Excel: ${data.excelLastWrite}`;

  els.careerList.replaceChildren(...data.careers.map(careerRow));
  setStatus("Datos al día");
}

async function loadData() {
  setStatus("Actualizando...");
  const localHosts = ["localhost", "127.0.0.1", ""];
  const staticSource = `data/progreso.json?ts=${Date.now()}`;
  const sources = localHosts.includes(window.location.hostname)
    ? [`/api/progreso?ts=${Date.now()}`, staticSource]
    : [staticSource];

  try {
    let lastError = null;
    for (const source of sources) {
      try {
        const response = await fetch(source, { cache: "no-store" });
        if (!response.ok) throw new Error(await response.text());
        render(await response.json());
        return;
      } catch (error) {
        lastError = error;
      }
    }
    throw lastError || new Error("No se pudo cargar la información.");
  } catch (error) {
    setStatus("Error al leer datos", true);
    els.lastUpdate.textContent = error.message;
  }
}

els.refresh.addEventListener("click", loadData);
loadData();
setInterval(loadData, 15000);
