const $ = (id) => document.getElementById(id);
const state = { jobId: null, timer: null, executando: false };

const planilha = $("planilha");
const analisar = $("analisar");
const iniciar = $("iniciar");
const cancelar = $("cancelar");

function toast(message, success = false) {
  const el = $("toast");
  el.textContent = message;
  el.className = success ? "show success" : "show";
  clearTimeout(el._timer);
  el._timer = setTimeout(() => el.className = "", 5000);
}

function atualizarArquivos() {
  const selecionado = planilha.files[0];
  $("planilhaNome").textContent = selecionado ? selecionado.name : "Nenhum arquivo selecionado";
  analisar.disabled = !selecionado || state.executando;
  $("analiseStatus").textContent = selecionado
    ? "Planilha pronta para análise."
    : "Selecione a planilha para começar.";
}

planilha.addEventListener("change", atualizarArquivos);

async function respostaJson(response) {
  const body = await response.json().catch(() => ({}));
  if (!response.ok) throw new Error(body.detail || `Erro HTTP ${response.status}`);
  return body;
}

analisar.addEventListener("click", async () => {
  if (!planilha.files[0]) return;
  analisar.disabled = true;
  $("analiseStatus").textContent = "Lendo chaves da planilha…";
  const form = new FormData();
  form.append("planilha", planilha.files[0]);

  try {
    const data = await respostaJson(await fetch("/api/analisar", { method: "POST", body: form }));
    descartarJobAnterior();
    state.jobId = data.id;
    $("processamento").classList.remove("hidden");
    $("total").textContent = data.total;
    $("concluidas").textContent = "0";
    $("falhas").textContent = "0";
    $("progresso").value = 0;
    $("logs").innerHTML = `<li class="info">Planilha analisada: ${data.total} chave(s) encontrada(s). Clique em "Iniciar downloads".</li>`;
    $("analiseStatus").textContent = `${data.total} chave(s) única(s) encontrada(s).`;
    window.scrollTo({ top: document.body.scrollHeight, behavior: "smooth" });
  } catch (error) {
    $("analiseStatus").textContent = "Falha na análise da planilha.";
    toast(error.message);
  } finally {
    analisar.disabled = state.executando;
  }
});

iniciar.addEventListener("click", async () => {
  const payload = {
    intervalo: Number($("intervalo").value),
    tentativas: Number($("tentativas").value),
  };
  try {
    await respostaJson(await fetch(`/api/jobs/${state.jobId}/iniciar`, {
      method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(payload),
    }));
    definirExecucao(true);
    $("baixarZip").classList.add("hidden");
    $("logs").innerHTML = '<li class="info">Processamento iniciado.</li>';
    consultar();
  } catch (error) { toast(error.message); }
});

cancelar.addEventListener("click", async () => {
  cancelar.disabled = true;
  await fetch(`/api/jobs/${state.jobId}/cancelar`, { method: "POST" });
});

function definirExecucao(executando) {
  state.executando = executando;
  iniciar.disabled = executando;
  cancelar.disabled = !executando;
  analisar.disabled = executando || !planilha.files[0];
}

function descartarJobAnterior() {
  if (!state.jobId) return;
  // Libera os arquivos temporários do job anterior no servidor.
  fetch(`/api/jobs/${state.jobId}`, { method: "DELETE" }).catch(() => {});
  $("baixarZip").classList.add("hidden");
}

async function consultar() {
  try {
    const data = await respostaJson(await fetch(`/api/jobs/${state.jobId}`, { cache: "no-store" }));
    $("concluidas").textContent = data.concluidas;
    $("falhas").textContent = data.falhas;
    $("progresso").value = data.total ? Math.min(100, ((data.concluidas + data.falhas) / data.total) * 100) : 0;
    $("processamentoStatus").textContent = statusTexto(data);
    renderLogs(data.logs);
    if (["completed", "cancelled", "failed"].includes(data.status)) {
      definirExecucao(false);
      if (data.download_disponivel) {
        const link = $("baixarZip");
        link.href = `/api/jobs/${state.jobId}/download`;
        link.classList.remove("hidden");
      }
      return;
    }
    state.timer = setTimeout(consultar, 700);
  } catch (error) {
    toast(error.message);
    definirExecucao(false);
  }
}

function renderLogs(logs) {
  const recentes = logs.slice(-8).reverse();
  $("logs").replaceChildren(...recentes.map(log => {
    const li = document.createElement("li");
    li.className = log.nivel;
    li.textContent = log.mensagem;
    return li;
  }));
}

function statusTexto(data) {
  if (data.status === "running") return data.atual ? `Baixando ${data.atual}` : "Abrindo navegador…";
  if (data.status === "completed") return `Finalizado · ${data.concluidas} concluída(s) · ${data.falhas} erro(s)`;
  if (data.status === "cancelled") return "Cancelado pelo usuário";
  if (data.status === "failed") return `Processamento interrompido · ${data.concluidas} concluída(s) · ${data.falhas} erro(s)`;
  return "Pronto para iniciar";
}

atualizarArquivos();
