/**
 * APLICAÇÃO WEB — MAPEAMENTO CURRICULAR E TAXONOMIA DE BLOOM (MULTI-SEMESTRES + IMPORTAÇÃO EXCEL)
 * Estrutura da Planilha Importada (.xlsx / .xls):
 * - Linha 8 (índice 7): Nome do curso (preenche automaticamente o campo "Nome do curso")
 * - Coluna A (índice 0): Nível da disciplina
 * - Coluna B (índice 1): Semestre de oferta (ignorado)
 * - Coluna C (índice 2): Codicred (ignorado)
 * - Coluna D (índice 3): Nome da disciplina
 * - Coluna E (índice 4): Carga horária (ignorado)
 */

(function () {
  "use strict";

  const STORAGE_KEY_V2 = "bloom_mapeamento_matriz_v2";
  const STORAGE_KEY_V1 = "bloom_mapeamento_reuniao_v1";

  /* ==========================================================================
     1. TAXONOMIA DE BLOOM REVISADA — DOMÍNIO COGNITIVO
     ========================================================================== */
  const BLOOM_NIVEIS = [
    {
      id: "LEMBRAR",
      ordem: 1,
      nome: "Lembrar",
      complexidade: "Básico",
      complexidadeKey: "basico",
      verbos: [
        "Conhecer", "Identificar", "Reconhecer", "Listar", "Definir", "Recordar",
        "Nomear", "Localizar", "Apontar", "Enumerar", "Reproduzir"
      ]
    },
    {
      id: "ENTENDER",
      ordem: 2,
      nome: "Entender",
      complexidade: "Básico",
      complexidadeKey: "basico",
      verbos: [
        "Compreender", "Explicar", "Descrever", "Interpretar", "Resumir",
        "Exemplificar", "Classificar", "Discutir", "Distinguir", "Relacionar", "Inferir"
      ]
    },
    {
      id: "APLICAR",
      ordem: 3,
      nome: "Aplicar",
      complexidade: "Intermediário",
      complexidadeKey: "intermediario",
      verbos: [
        "Aplicar", "Utilizar", "Executar", "Implementar", "Demonstrar",
        "Resolver", "Calcular", "Operar", "Empregar", "Realizar"
      ]
    },
    {
      id: "ANALISAR",
      ordem: 4,
      nome: "Analisar",
      complexidade: "Intermediário",
      complexidadeKey: "intermediario",
      verbos: [
        "Analisar", "Comparar", "Diferenciar", "Examinar", "Investigar",
        "Decompor", "Organizar", "Categorizar", "Diagnosticar"
      ]
    },
    {
      id: "AVALIAR",
      ordem: 5,
      nome: "Avaliar",
      complexidade: "Avançado",
      complexidadeKey: "avancado",
      verbos: [
        "Avaliar", "Justificar", "Criticar", "Validar", "Argumentar",
        "Verificar", "Julgar", "Recomendar", "Defender"
      ]
    },
    {
      id: "CRIAR",
      ordem: 6,
      nome: "Criar",
      complexidade: "Avançado",
      complexidadeKey: "avancado",
      verbos: [
        "Criar", "Elaborar", "Desenvolver", "Projetar", "Formular",
        "Planejar", "Construir", "Propor", "Produzir", "Estruturar"
      ]
    }
  ];

  function normalizeText(str) {
    return String(str || "")
      .toLowerCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .trim();
  }

  const VERB_MAP = new Map();
  BLOOM_NIVEIS.forEach((nivel) => {
    nivel.verbos.forEach((verbo) => {
      VERB_MAP.set(normalizeText(verbo), {
        verbo,
        dominio: "Cognitivo",
        nivelId: nivel.id,
        nivelNome: nivel.nome,
        complexidade: nivel.complexidade,
        complexidadeKey: nivel.complexidadeKey
      });
    });
  });

  function classifyVerb(verbo) {
    if (!verbo) return null;
    return VERB_MAP.get(normalizeText(verbo)) || null;
  }

  function formatNivelLabel(nivelStr) {
    if (!nivelStr) return "Sem nível";
    return `${nivelStr}º Nível / Semestre`;
  }

  function formatNivelShort(nivelStr) {
    if (!nivelStr) return "S/N";
    return `${nivelStr}º Nível`;
  }

  /* ==========================================================================
     2. ESTADO DA APLICAÇÃO E MIGRAÇÃO / ARMAZENAMENTO LOCAL
     ========================================================================== */
  function createEmptyState() {
    return {
      professor: "",
      curso: "",
      niveis: ["1"],
      activeNivel: "1",
      activeDiscId: null,
      analysisScope: "ALL",
      heatmapGenerated: false,
      disciplinas: []
    };
  }

  let state = loadState();
  let charts = {
    complexidade: null,
    bloom: null,
    semestres: null,
    disciplinas: null
  };
  let confirmRemoveSemPending = false;
  let pendingExcelImport = null;

  function sortNiveis(arr) {
    return Array.from(new Set(arr.map(String))).sort((a, b) => Number(a) - Number(b));
  }

  function loadState() {
    try {
      const rawV2 = localStorage.getItem(STORAGE_KEY_V2);
      if (rawV2) {
        const parsed = JSON.parse(rawV2);
        const niveis = sortNiveis(Array.isArray(parsed.niveis) && parsed.niveis.length ? parsed.niveis : ["1"]);
        const disciplinas = Array.isArray(parsed.disciplinas)
          ? parsed.disciplinas.map((d) => ({ ...d, nivel: String(d.nivel || niveis[0]) }))
          : [];
        disciplinas.forEach((d) => {
          if (!niveis.includes(d.nivel)) niveis.push(d.nivel);
        });
        const sortedNiveis = sortNiveis(niveis);
        return {
          ...createEmptyState(),
          ...parsed,
          niveis: sortedNiveis,
          activeNivel: sortedNiveis.includes(String(parsed.activeNivel)) ? String(parsed.activeNivel) : sortedNiveis[0],
          disciplinas
        };
      }

      const rawV1 = localStorage.getItem(STORAGE_KEY_V1);
      if (rawV1) {
        const old = JSON.parse(rawV1);
        const oldNivel = old.nivel ? String(old.nivel) : "1";
        const migratedDisciplinas = Array.isArray(old.disciplinas)
          ? old.disciplinas.map((d) => ({ ...d, nivel: oldNivel }))
          : [];
        return {
          professor: old.professor || "",
          curso: old.curso || "",
          niveis: [oldNivel],
          activeNivel: oldNivel,
          activeDiscId: old.activeDiscId || null,
          analysisScope: "ALL",
          heatmapGenerated: Boolean(old.heatmapGenerated),
          disciplinas: migratedDisciplinas
        };
      }

      return createEmptyState();
    } catch (e) {
      return createEmptyState();
    }
  }

  function saveState() {
    try {
      localStorage.setItem(STORAGE_KEY_V2, JSON.stringify(state));
      const now = new Date().toLocaleTimeString("pt-BR", { hour: "2-digit", minute: "2-digit" });
      document.getElementById("autosave-status").textContent = `Salvo localmente às ${now}`;
    } catch (e) {
      document.getElementById("autosave-status").textContent = "Não foi possível salvar no navegador";
    }
  }

  function showToast(msg) {
    const el = document.getElementById("toast");
    el.textContent = msg;
    el.hidden = false;
    clearTimeout(el._t);
    el._t = setTimeout(() => {
      el.hidden = true;
    }, 3800);
  }

  function escapeHTML(str) {
    if (!str) return "";
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  /* ==========================================================================
     3. IMPORTAÇÃO DA PLANILHA EXCEL DA MATRIZ CURRICULAR (.XLSX / .XLS)
        - Linha 8 (índice 7): Nome do curso
        - Coluna A (índice 0): Nível da disciplina
        - Coluna B (índice 1): Ignorada
        - Coluna C (índice 2): Ignorada
        - Coluna D (índice 3): Nome da disciplina
        - Coluna E (índice 4): Ignorada
     ========================================================================== */
  function extractCourseFromRow8(rows) {
    if (!rows || rows.length < 8) return "";
    const row8 = Array.isArray(rows[7]) ? rows[7] : [];
    const nonEmptyCells = row8
      .map((cell) => String(cell ?? "").trim())
      .filter(Boolean);

    if (nonEmptyCells.length === 0) return "";

    for (let i = 0; i < nonEmptyCells.length; i++) {
      if (/^curso\s*:?\s*$/i.test(nonEmptyCells[i]) && nonEmptyCells[i + 1]) {
        return nonEmptyCells[i + 1].trim();
      }
    }

    const rawCandidate = nonEmptyCells[0];
    return rawCandidate.replace(/^curso\s*[:\-–]\s*/i, "").trim();
  }

  function parseLevelNumber(rawColA) {
    const str = String(rawColA ?? "").trim();
    if (!str) return null;

    if (/^(n[ií]vel|etapa|per[ií]odo|s[eé]rie|total|subtotal|curso|disciplina)/i.test(str)) {
      return null;
    }

    const match = str.match(/\d+/);
    if (!match) return null;

    const num = parseInt(match[0], 10);
    if (Number.isNaN(num) || num <= 0 || num > 30) return null;
    return String(num);
  }

  function parseCurriculumExcelBuffer(arrayBuffer) {
    if (typeof XLSX === "undefined") {
      throw new Error("Biblioteca de leitura Excel indisponível.");
    }

    const workbook = XLSX.read(arrayBuffer, { type: "array" });
    const firstSheetName = workbook.SheetNames[0];
    if (!firstSheetName) {
      throw new Error("A planilha está vazia.");
    }

    const worksheet = workbook.Sheets[firstSheetName];
    // range: 0 garante que o índice 0 corresponda exatamente à linha 1 da planilha
    const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "", range: 0 });

    const curso = extractCourseFromRow8(rows);
    const parsedDisciplinas = [];
    const niveisSet = new Set();
    let lastValidNivel = null;

    // Lê a partir da linha 9 (índice 8)
    for (let r = 8; r < rows.length; r++) {
      const row = Array.isArray(rows[r]) ? rows[r] : [];
      const rawNivel = String(row[0] ?? "").trim(); // Coluna A
      const discNome = String(row[3] ?? "").trim(); // Coluna D

      const parsedNivelFromColA = parseLevelNumber(rawNivel);
      if (parsedNivelFromColA) {
        lastValidNivel = parsedNivelFromColA;
      }

      if (!discNome) continue;

      // Ignora linhas de cabeçalho da tabela ou totalizadores
      if (/^(disciplina|nome\s+da\s+disciplina|componente\s+curricular|atividade)/i.test(discNome)) {
        continue;
      }
      if (/^(total|subtotal|carga\s+hor[aá]ria\s+total|cr[eé]ditos\s+totais|observa[cç][aã]o)/i.test(rawNivel) ||
          /^(total|subtotal|carga\s+hor[aá]ria\s+total|cr[eé]ditos\s+totais)/i.test(discNome)) {
        continue;
      }

      // Usa o nível da linha ou herda o último nível válido em caso de células mescladas na Coluna A
      const nivel = parsedNivelFromColA || (!rawNivel ? lastValidNivel : null);
      if (!nivel) continue;

      niveisSet.add(nivel);

      parsedDisciplinas.push({
        id: generateId(),
        nivel,
        nome: discNome,
        geral: { descricao: "", verbo: "" },
        unidades: []
      });
    }

    if (parsedDisciplinas.length === 0) {
      throw new Error(
        "Não foram encontradas disciplinas válidas a partir da linha 9 (Coluna A = Nível e Coluna D = Nome da disciplina)."
      );
    }

    return {
      curso,
      niveis: sortNiveis([...niveisSet]),
      disciplinas: parsedDisciplinas
    };
  }

  function applyImportedExcelData(imported, mode = "replace") {
    if (mode === "merge") {
      if (imported.curso && !state.curso.trim()) {
        state.curso = imported.curso;
      }
      const existingSignatures = new Set(
        state.disciplinas.map((d) => `${d.nivel}::${normalizeText(d.nome)}`)
      );
      let addedCount = 0;
      imported.disciplinas.forEach((d) => {
        const sig = `${d.nivel}::${normalizeText(d.nome)}`;
        if (!existingSignatures.has(sig)) {
          state.disciplinas.push(d);
          existingSignatures.add(sig);
          addedCount++;
        }
      });
      state.niveis = sortNiveis([...state.niveis, ...imported.niveis]);
      if (!state.niveis.includes(state.activeNivel)) {
        state.activeNivel = state.niveis[0];
      }
      const semDiscs = getDisciplinasByNivel(state.activeNivel);
      if (!state.activeDiscId && semDiscs.length > 0) {
        state.activeDiscId = semDiscs[0].id;
      }
      saveState();
      renderAll();
      showToast(`${addedCount} nova(s) disciplina(s) adicionada(s) à matriz.`);
    } else {
      state.curso = imported.curso || state.curso;
      state.niveis = imported.niveis;
      state.activeNivel = imported.niveis[0];
      state.disciplinas = imported.disciplinas;
      const firstSemDiscs = getDisciplinasByNivel(state.activeNivel);
      state.activeDiscId = firstSemDiscs.length > 0 ? firstSemDiscs[0].id : null;
      state.analysisScope = "ALL";
      state.heatmapGenerated = false;
      saveState();
      renderAll();
      const cursoInfo = imported.curso ? `Curso "${imported.curso}" • ` : "";
      showToast(
        `Matriz importada: ${cursoInfo}${imported.niveis.length} nível(is) e ${imported.disciplinas.length} disciplina(s).`
      );
    }
  }

  function handleExcelFileSelection(file) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const parsed = parseCurriculumExcelBuffer(ev.target.result);
        if (state.disciplinas.length > 0) {
          pendingExcelImport = parsed;
          const summaryEl = document.getElementById("modal-import-summary");
          const cursoTxt = parsed.curso ? `<strong>Curso:</strong> ${escapeHTML(parsed.curso)}<br>` : "";
          summaryEl.innerHTML = `${cursoTxt}<strong>Identificados na planilha:</strong> ${parsed.niveis.length} nível(is) e ${parsed.disciplinas.length} disciplina(s).`;
          document.getElementById("excel-import-modal").hidden = false;
        } else {
          applyImportedExcelData(parsed, "replace");
        }
      } catch (err) {
        showToast(err.message || "Não foi possível ler a planilha Excel selecionada.");
      }
    };
    reader.readAsArrayBuffer(file);
  }

  /* ==========================================================================
     4. GERENCIAMENTO DE NÍVEIS / SEMESTRES E DISCIPLINAS
     ========================================================================== */
  function getDisciplinasByNivel(nivelStr) {
    return state.disciplinas.filter((d) => String(d.nivel) === String(nivelStr));
  }

  function getAllDisciplinasOrderedByNivel() {
    const ordered = [];
    sortNiveis(state.niveis).forEach((niv) => {
      getDisciplinasByNivel(niv).forEach((d) => ordered.push(d));
    });
    return ordered;
  }

  function addNivel(nivelStr) {
    const niv = String(nivelStr || "").trim();
    if (!niv) {
      showToast("Selecione um nível ou semestre para incluir.");
      return;
    }
    if (state.niveis.includes(niv)) {
      state.activeNivel = niv;
      confirmRemoveSemPending = false;
      saveState();
      renderAll();
      showToast(`O ${formatNivelLabel(niv)} já está incluído na matriz.`);
      return;
    }

    state.niveis = sortNiveis([...state.niveis, niv]);
    state.activeNivel = niv;
    confirmRemoveSemPending = false;

    const discsInNiv = getDisciplinasByNivel(niv);
    state.activeDiscId = discsInNiv.length > 0 ? discsInNiv[0].id : null;

    saveState();
    renderAll();
    showToast(`${formatNivelLabel(niv)} incluído na matriz.`);
  }

  function addMatrix8Semesters() {
    const base = ["1", "2", "3", "4", "5", "6", "7", "8"];
    state.niveis = sortNiveis([...state.niveis, ...base]);
    if (!state.activeNivel) state.activeNivel = "1";
    confirmRemoveSemPending = false;
    saveState();
    renderAll();
    showToast("Semestres do 1º ao 8º nível incluídos na matriz curricular.");
  }

  function removeActiveNivel() {
    if (state.niveis.length <= 1) {
      showToast("A matriz precisa manter ao menos um nível ativo.");
      return;
    }

    const discsInSem = getDisciplinasByNivel(state.activeNivel);
    if (discsInSem.length > 0 && !confirmRemoveSemPending) {
      confirmRemoveSemPending = true;
      const btn = document.getElementById("btn-remove-sem");
      btn.textContent = `Confirmar (${discsInSem.length} disc.)`;
      showToast(`Clique novamente para confirmar a exclusão do ${formatNivelShort(state.activeNivel)} e suas disciplinas.`);
      setTimeout(() => {
        confirmRemoveSemPending = false;
        const b = document.getElementById("btn-remove-sem");
        if (b) b.textContent = "Excluir Nível";
      }, 4500);
      return;
    }

    const removedNiv = state.activeNivel;
    state.disciplinas = state.disciplinas.filter((d) => String(d.nivel) !== String(removedNiv));
    state.niveis = state.niveis.filter((n) => String(n) !== String(removedNiv));
    state.activeNivel = state.niveis[0];
    confirmRemoveSemPending = false;

    if (state.analysisScope === removedNiv) {
      state.analysisScope = "ALL";
    }

    const nextDiscs = getDisciplinasByNivel(state.activeNivel);
    state.activeDiscId = nextDiscs.length > 0 ? nextDiscs[0].id : null;

    if (state.disciplinas.length === 0) {
      state.heatmapGenerated = false;
    }

    saveState();
    renderAll();
    showToast(`${formatNivelLabel(removedNiv)} removido da matriz.`);
  }

  function generateId() {
    return "disc_" + Date.now().toString(36) + "_" + Math.random().toString(36).slice(2, 6);
  }

  function addDisciplina(nome) {
    const trimmed = nome.trim();
    if (!trimmed) {
      showToast("Informe o nome da disciplina antes de adicionar.");
      return;
    }

    if (!state.activeNivel) {
      state.niveis = ["1"];
      state.activeNivel = "1";
    }

    const nova = {
      id: generateId(),
      nivel: String(state.activeNivel),
      nome: trimmed,
      geral: { descricao: "", verbo: "" },
      unidades: []
    };

    state.disciplinas.push(nova);
    state.activeDiscId = nova.id;
    saveState();
    renderAll();
    showToast(`"${trimmed}" adicionada ao ${formatNivelShort(state.activeNivel)}.`);
  }

  function removeActiveDisciplina() {
    const idx = state.disciplinas.findIndex((d) => d.id === state.activeDiscId);
    if (idx === -1) return;

    const removedName = state.disciplinas[idx].nome;
    const currentSem = state.disciplinas[idx].nivel;
    state.disciplinas.splice(idx, 1);

    const remainingInSem = getDisciplinasByNivel(currentSem);
    state.activeDiscId = remainingInSem.length > 0 ? remainingInSem[remainingInSem.length - 1].id : null;

    if (state.disciplinas.length === 0) {
      state.heatmapGenerated = false;
    }

    saveState();
    renderAll();
    showToast(`Disciplina "${removedName}" removida.`);
  }

  function isDisciplinaPreenchida(disc) {
    const geralOk = Boolean(disc.geral.descricao.trim() && classifyVerb(disc.geral.verbo));
    const unidadeOk = disc.unidades.some((u) => Boolean(u.descricao.trim() && classifyVerb(u.verbo)));
    return geralOk || unidadeOk;
  }

  function countClassifiedInDisciplina(disc) {
    let count = 0;
    if (classifyVerb(disc.geral.verbo)) count++;
    disc.unidades.forEach((u) => {
      if (classifyVerb(u.verbo)) count++;
    });
    return count;
  }

  /* ==========================================================================
     5. RENDERIZAÇÃO DA INTERFACE E COMBOBOX DE VERBOS
     ========================================================================== */
  function renderAll() {
    document.getElementById("input-professor").value = state.professor || "";
    document.getElementById("input-curso").value = state.curso || "";

    renderSemesterPillsBar();
    renderProgressBar();
    renderDisciplinasTabs();
    renderActiveDisciplinaEditor();
    renderReviewCards();

    if (state.heatmapGenerated && state.disciplinas.length > 0) {
      renderResultsDashboard(false);
    } else {
      document.getElementById("results-section").hidden = true;
    }
  }

  function renderSemesterPillsBar() {
    const bar = document.getElementById("semester-pills-bar");
    const workspace = document.getElementById("workspace-section");

    if (!state.niveis || state.niveis.length === 0) {
      bar.innerHTML = "";
      workspace.hidden = true;
      return;
    }

    workspace.hidden = false;
    if (!state.niveis.includes(String(state.activeNivel))) {
      state.activeNivel = state.niveis[0];
    }

    bar.innerHTML = "";
    state.niveis.forEach((niv) => {
      const discs = getDisciplinasByNivel(niv);
      const isActive = String(niv) === String(state.activeNivel);

      const pill = document.createElement("button");
      pill.type = "button";
      pill.className = `sem-pill ${isActive ? "active" : ""}`;
      pill.setAttribute("role", "tab");
      pill.setAttribute("aria-selected", isActive ? "true" : "false");
      pill.innerHTML = `
        <span>${formatNivelShort(niv)}</span>
        <span class="sem-pill-count">${discs.length} disc.</span>
      `;

      pill.addEventListener("click", () => {
        state.activeNivel = String(niv);
        confirmRemoveSemPending = false;
        const semDiscs = getDisciplinasByNivel(niv);
        state.activeDiscId = semDiscs.length > 0 ? semDiscs[0].id : null;
        saveState();
        renderAll();
      });

      bar.appendChild(pill);
    });

    document.getElementById("active-sem-title").textContent = formatNivelLabel(state.activeNivel);
    const btnRemoveSem = document.getElementById("btn-remove-sem");
    btnRemoveSem.disabled = state.niveis.length <= 1;
    if (!confirmRemoveSemPending) {
      btnRemoveSem.textContent = "Excluir Nível";
    }
  }

  function renderProgressBar() {
    const semDiscs = getDisciplinasByNivel(state.activeNivel);
    const semFilled = semDiscs.filter(isDisciplinaPreenchida).length;
    const semPct = semDiscs.length > 0 ? Math.round((semFilled / semDiscs.length) * 100) : 0;

    document.getElementById("progress-sem-text").textContent =
      `Neste nível: ${semFilled} de ${semDiscs.length} preenchida(s)`;
    document.getElementById("progress-sem-pct").textContent = `${semPct}%`;
    document.getElementById("progress-sem-bar").style.width = `${semPct}%`;

    const totalMatrix = state.disciplinas.length;
    const filledMatrix = state.disciplinas.filter(isDisciplinaPreenchida).length;
    const matrixPct = totalMatrix > 0 ? Math.round((filledMatrix / totalMatrix) * 100) : 0;

    document.getElementById("progress-matrix-text").textContent =
      `${filledMatrix} de ${totalMatrix} disciplinas (${matrixPct}%)`;
  }

  function renderDisciplinasTabs() {
    const emptyMsg = document.getElementById("empty-disciplinas-msg");
    const tabsContainer = document.getElementById("disciplinas-tabs");
    const semDiscs = getDisciplinasByNivel(state.activeNivel);

    if (semDiscs.length === 0) {
      emptyMsg.hidden = false;
      tabsContainer.innerHTML = "";
      state.activeDiscId = null;
      return;
    }

    emptyMsg.hidden = true;
    if (!state.activeDiscId || !semDiscs.some((d) => d.id === state.activeDiscId)) {
      state.activeDiscId = semDiscs[0].id;
    }

    tabsContainer.innerHTML = "";
    semDiscs.forEach((disc, index) => {
      const isActive = disc.id === state.activeDiscId;
      const preenchida = isDisciplinaPreenchida(disc);
      const totalClassificados = countClassifiedInDisciplina(disc);

      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = `disc-tab ${isActive ? "active" : ""}`;
      btn.setAttribute("role", "tab");
      btn.setAttribute("aria-selected", isActive ? "true" : "false");
      btn.innerHTML = `
        <div class="disc-tab-header">
          <span class="disc-tab-index">Disciplina ${index + 1}</span>
          <span class="disc-tab-status ${preenchida ? "st-done" : "st-pending"}">
            ${preenchida ? "Preenchida" : "Pendente"}
          </span>
        </div>
        <div class="disc-tab-name">${escapeHTML(disc.nome)}</div>
        <div class="disc-tab-meta">
          ${totalClassificados} resultado(s) classificado(s) • ${disc.unidades.length} unidade(s)
        </div>
      `;

      btn.addEventListener("click", () => {
        state.activeDiscId = disc.id;
        saveState();
        renderDisciplinasTabs();
        renderActiveDisciplinaEditor();
      });

      tabsContainer.appendChild(btn);
    });
  }

  function renderComplexityBadge(cls) {
    if (!cls) {
      return '<span class="comp-badge comp-empty">Aguardando verbo</span>';
    }
    return `<span class="comp-badge comp-${cls.complexidadeKey}">${cls.complexidade}</span>`;
  }

  function setupVerbCombobox(block, outcomeData, onVerbSelected) {
    const combobox = block.querySelector(".verb-combobox");
    const searchInput = block.querySelector(".verb-search-input");
    const clearBtn = block.querySelector(".verb-clear-btn");
    const dropdown = block.querySelector(".verb-dropdown-panel");

    let highlightedIndex = -1;

    function updateClearButtonVisibility() {
      clearBtn.hidden = !searchInput.value.trim();
    }

    function renderDropdownOptions(queryText = "") {
      const normQuery = normalizeText(queryText);
      dropdown.innerHTML = "";
      highlightedIndex = -1;

      let totalMatches = 0;

      BLOOM_NIVEIS.forEach((nivel) => {
        const matchedVerbs = nivel.verbos.filter((v) => {
          if (!normQuery) return true;
          return (
            normalizeText(v).includes(normQuery) ||
            normalizeText(nivel.nome).includes(normQuery)
          );
        });

        if (matchedVerbs.length === 0) return;

        const groupHeader = document.createElement("div");
        groupHeader.className = "verb-group-label";
        groupHeader.textContent = `${nivel.ordem}. ${nivel.nome} • ${nivel.complexidade}`;
        dropdown.appendChild(groupHeader);

        matchedVerbs.forEach((verbo) => {
          totalMatches++;
          const isSelected = normalizeText(outcomeData.verbo) === normalizeText(verbo);
          const optBtn = document.createElement("button");
          optBtn.type = "button";
          optBtn.className = `verb-option-item ${isSelected ? "is-selected" : ""}`;
          optBtn.dataset.verbo = verbo;
          optBtn.innerHTML = `
            <span>${escapeHTML(verbo)}</span>
            <span class="verb-option-badge comp-${nivel.complexidadeKey}">${nivel.nome}</span>
          `;

          optBtn.addEventListener("mousedown", (e) => {
            e.preventDefault();
            selectVerbValue(verbo);
          });

          dropdown.appendChild(optBtn);
        });
      });

      if (totalMatches === 0) {
        const empty = document.createElement("div");
        empty.className = "verb-no-results";
        empty.textContent = `Nenhum verbo encontrado para "${queryText}". Tente outro termo ou limpe a busca.`;
        dropdown.appendChild(empty);
      }
    }

    function openDropdown(showAll = false) {
      document.querySelectorAll(".verb-dropdown-panel").forEach((panel) => {
        if (panel !== dropdown) panel.hidden = true;
      });
      renderDropdownOptions(showAll ? "" : searchInput.value);
      dropdown.hidden = false;
    }

    function closeDropdown() {
      dropdown.hidden = true;
      highlightedIndex = -1;
      searchInput.value = outcomeData.verbo || "";
      updateClearButtonVisibility();
    }

    function selectVerbValue(verbo) {
      const cls = classifyVerb(verbo);
      outcomeData.verbo = cls ? cls.verbo : "";
      searchInput.value = outcomeData.verbo;
      updateClearButtonVisibility();
      dropdown.hidden = true;
      highlightedIndex = -1;
      onVerbSelected(outcomeData.verbo);
    }

    function updateHighlight(options) {
      options.forEach((opt, i) => {
        opt.classList.toggle("is-highlighted", i === highlightedIndex);
        if (i === highlightedIndex) {
          opt.scrollIntoView({ block: "nearest" });
        }
      });
    }

    searchInput.addEventListener("focus", () => {
      const isAlreadySelected =
        outcomeData.verbo &&
        normalizeText(searchInput.value) === normalizeText(outcomeData.verbo);
      openDropdown(isAlreadySelected);
      if (isAlreadySelected) {
        searchInput.select();
      }
    });

    searchInput.addEventListener("input", () => {
      updateClearButtonVisibility();
      openDropdown(false);
    });

    searchInput.addEventListener("keydown", (e) => {
      const options = Array.from(dropdown.querySelectorAll(".verb-option-item"));

      if (e.key === "ArrowDown") {
        e.preventDefault();
        if (dropdown.hidden) openDropdown(false);
        if (options.length > 0) {
          highlightedIndex = (highlightedIndex + 1) % options.length;
          updateHighlight(options);
        }
      } else if (e.key === "ArrowUp") {
        e.preventDefault();
        if (dropdown.hidden) openDropdown(false);
        if (options.length > 0) {
          highlightedIndex = (highlightedIndex - 1 + options.length) % options.length;
          updateHighlight(options);
        }
      } else if (e.key === "Enter") {
        e.preventDefault();
        if (!dropdown.hidden && highlightedIndex >= 0 && options[highlightedIndex]) {
          selectVerbValue(options[highlightedIndex].dataset.verbo);
        } else {
          const exact = classifyVerb(searchInput.value);
          if (exact) {
            selectVerbValue(exact.verbo);
          } else if (options.length === 1) {
            selectVerbValue(options[0].dataset.verbo);
          }
        }
      } else if (e.key === "Escape") {
        closeDropdown();
        searchInput.blur();
      }
    });

    searchInput.addEventListener("blur", () => {
      const typedExact = classifyVerb(searchInput.value);
      if (typedExact && normalizeText(typedExact.verbo) !== normalizeText(outcomeData.verbo)) {
        selectVerbValue(typedExact.verbo);
      } else {
        closeDropdown();
      }
    });

    clearBtn.addEventListener("mousedown", (e) => {
      e.preventDefault();
      searchInput.value = "";
      outcomeData.verbo = "";
      updateClearButtonVisibility();
      onVerbSelected("");
      openDropdown(true);
      searchInput.focus();
    });

    document.addEventListener("click", (e) => {
      if (!combobox.contains(e.target) && !dropdown.hidden) {
        closeDropdown();
      }
    });

    updateClearButtonVisibility();
  }

  function createOutcomeCard({ disc, isGeral, unidadeIndex, titulo, tagText, outcomeData }) {
    const block = document.createElement("div");
    block.className = `outcome-item ${isGeral ? "is-geral" : ""}`;

    const cls = classifyVerb(outcomeData.verbo);

    block.innerHTML = `
      <div class="outcome-item-top">
        <div class="outcome-item-title">
          <span>${escapeHTML(titulo)}</span>
          <span class="${isGeral ? "pill-geral" : "pill-unidade"}">${tagText}</span>
        </div>
        ${
          !isGeral
            ? `<button type="button" class="btn btn-ghost btn-sm btn-del-unit">Remover Unidade</button>`
            : ""
        }
      </div>

      <div class="form-group">
        <label>Descrição do resultado de aprendizagem</label>
        <textarea
          class="form-control txt-descricao"
          placeholder="Escreva ou cole aqui o resultado de aprendizagem..."
        >${escapeHTML(outcomeData.descricao)}</textarea>
      </div>

      <div class="outcome-auto-grid">
        <div class="form-group">
          <label>Pesquisar e selecionar verbo utilizado</label>
          <div class="verb-combobox">
            <div class="verb-input-wrap">
              <span class="verb-search-icon" aria-hidden="true">
                <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
                  <circle cx="11" cy="11" r="8"></circle>
                  <line x1="21" y1="21" x2="16.65" y2="16.65"></line>
                </svg>
              </span>
              <input
                type="text"
                class="form-control verb-search-input"
                placeholder="Digite o verbo (ex.: conhecer, compreender, analisar)..."
                value="${escapeHTML(outcomeData.verbo || "")}"
                autocomplete="off"
              />
              <button type="button" class="verb-clear-btn" title="Limpar verbo" hidden>✕</button>
            </div>
            <div class="verb-dropdown-panel" hidden></div>
          </div>
        </div>

        <div>
          <span class="auto-label">Domínio</span>
          <div class="auto-box">
            <strong>Cognitivo</strong>
          </div>
        </div>

        <div>
          <span class="auto-label">Nível da Taxonomia de Bloom</span>
          <div class="auto-box box-nivel">
            <strong>${cls ? cls.nivelNome : "—"}</strong>
          </div>
        </div>

        <div>
          <span class="auto-label">Complexidade</span>
          <div class="auto-box box-complexidade">
            ${renderComplexityBadge(cls)}
          </div>
        </div>
      </div>
    `;

    const textarea = block.querySelector(".txt-descricao");
    const boxNivel = block.querySelector(".box-nivel");
    const boxComp = block.querySelector(".box-complexidade");

    textarea.addEventListener("input", () => {
      outcomeData.descricao = textarea.value;
      saveState();
      renderProgressBar();
      renderDisciplinasTabs();
      renderReviewCards();
      if (state.heatmapGenerated) renderResultsDashboard(false);
    });

    setupVerbCombobox(block, outcomeData, (selectedVerb) => {
      const updatedCls = classifyVerb(selectedVerb);
      boxNivel.innerHTML = `<strong>${updatedCls ? updatedCls.nivelNome : "—"}</strong>`;
      boxComp.innerHTML = renderComplexityBadge(updatedCls);

      saveState();
      renderProgressBar();
      renderDisciplinasTabs();
      renderReviewCards();
      if (state.heatmapGenerated) renderResultsDashboard(false);
    });

    if (!isGeral) {
      block.querySelector(".btn-del-unit").addEventListener("click", () => {
        disc.unidades.splice(unidadeIndex, 1);
        saveState();
        renderAll();
      });
    }

    return block;
  }

  function renderActiveDisciplinaEditor() {
    const editorSection = document.getElementById("discipline-editor-section");
    const semDiscs = getDisciplinasByNivel(state.activeNivel);
    const discIndex = semDiscs.findIndex((d) => d.id === state.activeDiscId);

    if (discIndex === -1) {
      editorSection.hidden = true;
      return;
    }

    const disc = semDiscs[discIndex];
    editorSection.hidden = false;

    document.getElementById("disc-name-view-mode").hidden = false;
    document.getElementById("disc-name-edit-mode").hidden = true;

    document.getElementById("active-disc-sem-tag").textContent = formatNivelLabel(disc.nivel);
    document.getElementById("active-disc-counter").textContent =
      `Disciplina ${discIndex + 1} de ${semDiscs.length} neste nível`;
    document.getElementById("active-disc-heading").textContent = disc.nome;

    const moveSelect = document.getElementById("select-move-disc-sem");
    moveSelect.innerHTML = state.niveis
      .map(
        (n) =>
          `<option value="${n}" ${String(n) === String(disc.nivel) ? "selected" : ""}>${formatNivelLabel(n)}</option>`
      )
      .join("");

    document.getElementById("btn-prev-disc").disabled = discIndex === 0;
    document.getElementById("btn-next-disc").disabled = discIndex === semDiscs.length - 1;

    const outcomesContainer = document.getElementById("outcomes-container");
    outcomesContainer.innerHTML = "";

    outcomesContainer.appendChild(
      createOutcomeCard({
        disc,
        isGeral: true,
        titulo: "1. Resultado de Aprendizagem Geral",
        tagText: "Geral da Disciplina",
        outcomeData: disc.geral
      })
    );

    disc.unidades.forEach((unidade, idx) => {
      outcomesContainer.appendChild(
        createOutcomeCard({
          disc,
          isGeral: false,
          unidadeIndex: idx,
          titulo: `Unidade ${idx + 1}`,
          tagText: "Opcional",
          outcomeData: unidade
        })
      );
    });

    document.getElementById("unidades-count").textContent = disc.unidades.length;
    document.getElementById("btn-add-unidade").disabled = disc.unidades.length >= 6;
  }

  function renderReviewCards() {
    const reviewSection = document.getElementById("review-section");
    const container = document.getElementById("review-grouped-container");

    if (state.disciplinas.length === 0) {
      reviewSection.hidden = true;
      return;
    }

    reviewSection.hidden = false;
    container.innerHTML = "";

    sortNiveis(state.niveis).forEach((niv) => {
      const discs = getDisciplinasByNivel(niv);
      if (discs.length === 0) return;

      const groupDiv = document.createElement("div");
      groupDiv.className = "review-semester-group";

      groupDiv.innerHTML = `
        <div class="review-sem-heading">
          <span>${formatNivelLabel(niv)}</span>
          <span class="mini-tag">${discs.length} disciplina(s)</span>
        </div>
        <div class="review-cards-grid"></div>
      `;

      const grid = groupDiv.querySelector(".review-cards-grid");

      discs.forEach((disc, idx) => {
        const card = document.createElement("div");
        card.className = "review-card";

        const geralCls = classifyVerb(disc.geral.verbo);
        let linesHTML = `
          <div class="review-line">
            <div><strong>Resultado Geral:</strong> ${escapeHTML(disc.geral.descricao) || "<em>Não preenchido</em>"}</div>
            <div class="review-meta-tags">
              ${
                geralCls
                  ? `<span class="mini-tag">Verbo: ${geralCls.verbo}</span>
                     <span class="mini-tag">Cognitivo • ${geralCls.nivelNome}</span>
                     <span class="comp-badge comp-${geralCls.complexidadeKey}">${geralCls.complexidade}</span>`
                  : `<span class="comp-badge comp-empty">Sem verbo selecionado</span>`
              }
            </div>
          </div>
        `;

        disc.unidades.forEach((u, uIdx) => {
          const uCls = classifyVerb(u.verbo);
          linesHTML += `
            <div class="review-line">
              <div><strong>Unidade ${uIdx + 1}:</strong> ${escapeHTML(u.descricao) || "<em>Não preenchida</em>"}</div>
              <div class="review-meta-tags">
                ${
                  uCls
                    ? `<span class="mini-tag">Verbo: ${uCls.verbo}</span>
                       <span class="mini-tag">Cognitivo • ${uCls.nivelNome}</span>
                       <span class="comp-badge comp-${uCls.complexidadeKey}">${uCls.complexidade}</span>`
                    : `<span class="comp-badge comp-empty">Sem verbo selecionado</span>`
                }
              </div>
            </div>
          `;
        });

        card.innerHTML = `
          <div class="review-card-head">
            <strong>${idx + 1}. ${escapeHTML(disc.nome)}</strong>
            <button type="button" class="btn btn-ghost btn-sm btn-jump-disc">Editar</button>
          </div>
          ${linesHTML}
        `;

        card.querySelector(".btn-jump-disc").addEventListener("click", () => {
          state.activeNivel = String(disc.nivel);
          state.activeDiscId = disc.id;
          renderAll();
          document.getElementById("discipline-editor-section").scrollIntoView({ behavior: "smooth" });
        });

        grid.appendChild(card);
      });

      container.appendChild(groupDiv);
    });
  }

  /* ==========================================================================
     6. CONSOLIDAÇÃO E CÁLCULOS (MATRIZ COMPLETA E POR NÍVEL / SEMESTRE)
     ========================================================================== */
  function createZeroBloomMap() {
    const obj = {};
    BLOOM_NIVEIS.forEach((n) => {
      obj[n.id] = 0;
    });
    return obj;
  }

  function calculateConsolidatedData(scope = "ALL") {
    const totalComplexity = { basico: 0, intermediario: 0, avancado: 0 };
    const totalBloom = createZeroBloomMap();

    const orderedDisciplinas = getAllDisciplinasOrderedByNivel();
    const filteredDisciplinas =
      scope === "ALL"
        ? orderedDisciplinas
        : orderedDisciplinas.filter((d) => String(d.nivel) === String(scope));

    const perDisciplina = filteredDisciplinas.map((disc) => {
      const comp = { basico: 0, intermediario: 0, avancado: 0 };
      const bloom = createZeroBloomMap();

      const registros = [disc.geral, ...disc.unidades];
      registros.forEach((item) => {
        const cls = classifyVerb(item.verbo);
        if (!cls) return;

        comp[cls.complexidadeKey] += 1;
        bloom[cls.nivelId] += 1;

        totalComplexity[cls.complexidadeKey] += 1;
        totalBloom[cls.nivelId] += 1;
      });

      const totalDisc = comp.basico + comp.intermediario + comp.avancado;
      return {
        id: disc.id,
        nivel: String(disc.nivel),
        nome: disc.nome,
        total: totalDisc,
        comp,
        bloom,
        pct: {
          basico: totalDisc > 0 ? (comp.basico / totalDisc) * 100 : null,
          intermediario: totalDisc > 0 ? (comp.intermediario / totalDisc) * 100 : null,
          avancado: totalDisc > 0 ? (comp.avancado / totalDisc) * 100 : null
        }
      };
    });

    const perNivel = sortNiveis(state.niveis).map((niv) => {
      const discsOfNiv = perDisciplina.filter((d) => d.nivel === String(niv));
      const comp = { basico: 0, intermediario: 0, avancado: 0 };
      discsOfNiv.forEach((d) => {
        comp.basico += d.comp.basico;
        comp.intermediario += d.comp.intermediario;
        comp.avancado += d.comp.avancado;
      });
      const totalNiv = comp.basico + comp.intermediario + comp.avancado;
      return {
        nivel: String(niv),
        label: formatNivelLabel(niv),
        shortLabel: formatNivelShort(niv),
        disciplinasCount: discsOfNiv.length,
        total: totalNiv,
        comp,
        pct: {
          basico: totalNiv > 0 ? (comp.basico / totalNiv) * 100 : null,
          intermediario: totalNiv > 0 ? (comp.intermediario / totalNiv) * 100 : null,
          avancado: totalNiv > 0 ? (comp.avancado / totalNiv) * 100 : null
        }
      };
    });

    const grandTotal = totalComplexity.basico + totalComplexity.intermediario + totalComplexity.avancado;

    return {
      scope,
      grandTotal,
      totalComplexity,
      totalBloom,
      perNivel,
      perDisciplina
    };
  }

  function formatCountPct(count, total) {
    if (!total || total === 0) return "Sem dados";
    const pct = ((count / total) * 100).toFixed(1).replace(".0", "");
    return `${count} (${pct}%)`;
  }

  function getHeatLevelClass(pct) {
    if (pct === 0) return "hm-0";
    if (pct <= 25) return "hm-1";
    if (pct <= 50) return "hm-2";
    if (pct <= 75) return "hm-3";
    return "hm-4";
  }

  function populateAnalysisScopeSelect() {
    const select = document.getElementById("select-analysis-scope");
    const validScopes = ["ALL", ...state.niveis.map(String)];
    if (!validScopes.includes(String(state.analysisScope))) {
      state.analysisScope = "ALL";
    }

    let optionsHTML = `<option value="ALL">Matriz Curricular Completa (Todos os Níveis)</option>`;
    sortNiveis(state.niveis).forEach((niv) => {
      const count = getDisciplinasByNivel(niv).length;
      optionsHTML += `<option value="${niv}">Apenas ${formatNivelLabel(niv)} (${count} disc.)</option>`;
    });

    select.innerHTML = optionsHTML;
    select.value = state.analysisScope;
  }

  function renderResultsDashboard(scrollToResults = true) {
    if (state.disciplinas.length === 0) {
      showToast("Cadastre ao menos uma disciplina antes de gerar o mapa de calor.");
      return;
    }

    state.heatmapGenerated = true;
    saveState();

    const section = document.getElementById("results-section");
    section.hidden = false;

    populateAnalysisScopeSelect();
    const scope = state.analysisScope;
    const isFullMatrix = scope === "ALL";
    const data = calculateConsolidatedData(scope);

    const cursoTxt = state.curso.trim() || "Curso não informado";
    const scopeTxt = isFullMatrix
      ? `Matriz Curricular Completa (${state.niveis.length} nível(is))`
      : formatNivelLabel(scope);
    const profTxt = state.professor.trim() ? ` • ${state.professor.trim()}` : "";

    document.getElementById("results-context-subtitle").textContent = `${cursoTxt} • ${scopeTxt}${profTxt}`;
    document.getElementById("scope-filter-hint").textContent = isFullMatrix
      ? "Exibindo dados consolidados de todos os níveis cadastrados na matriz."
      : `Exibindo análise isolada do ${formatNivelLabel(scope)}.`;

    document.getElementById("kpi-total-resultados").textContent = data.grandTotal;
    document.getElementById("kpi-total-detail").textContent = isFullMatrix
      ? `Em ${data.perDisciplina.length} disciplina(s) da matriz`
      : `Em ${data.perDisciplina.length} disciplina(s) do ${formatNivelShort(scope)}`;

    document.getElementById("kpi-basico").textContent = formatCountPct(data.totalComplexity.basico, data.grandTotal);
    document.getElementById("kpi-inter").textContent = formatCountPct(data.totalComplexity.intermediario, data.grandTotal);
    document.getElementById("kpi-avancado").textContent = formatCountPct(data.totalComplexity.avancado, data.grandTotal);

    document.getElementById("g1-denom").textContent = `Total: ${data.grandTotal} resultado(s) classificado(s)`;
    document.getElementById("g2-denom").textContent = `Total: ${data.grandTotal} resultado(s) classificado(s)`;

    const semHeatmapCard = document.getElementById("semester-heatmap-card");
    const semChartCard = document.getElementById("semester-chart-card");

    if (isFullMatrix) {
      semHeatmapCard.hidden = false;
      semChartCard.hidden = false;
      renderSemesterHeatmapTable(data);
    } else {
      semHeatmapCard.hidden = true;
      semChartCard.hidden = true;
    }

    document.getElementById("disc-heatmap-title").textContent = isFullMatrix
      ? "Mapa de Calor Detalhado por Disciplina (Matriz Completa)"
      : `Mapa de Calor por Disciplina — ${formatNivelLabel(scope)}`;

    document.getElementById("disc-chart-title").textContent = isFullMatrix
      ? "Gráfico 4 — Comparativo de Complexidade por Disciplina"
      : `Gráfico 3 — Comparativo por Disciplina (${formatNivelShort(scope)})`;

    renderDisciplineHeatmapTable(data, isFullMatrix);
    renderCharts(data, isFullMatrix);

    if (scrollToResults) {
      section.scrollIntoView({ behavior: "smooth" });
    }
  }

  function buildHeatmapCellHTML(count, total) {
    if (!total || total === 0) {
      return '<td class="hm-cell hm-nodata">Sem dados</td>';
    }
    const pct = (count / total) * 100;
    const pctStr = pct.toFixed(1).replace(".0", "");
    const cls = getHeatLevelClass(pct);
    return `<td class="hm-cell ${cls}">${count} (${pctStr}%)</td>`;
  }

  function renderSemesterHeatmapTable(data) {
    const container = document.getElementById("semester-heatmap-container");

    let html = `
      <table class="heatmap-table">
        <thead>
          <tr>
            <th class="col-disc">Nível / Semestre</th>
            <th>Disciplinas</th>
            <th>Básico<br><small>Lembrar • Entender</small></th>
            <th>Intermediário<br><small>Aplicar • Analisar</small></th>
            <th>Avançado<br><small>Avaliar • Criar</small></th>
            <th>Total Classificado</th>
          </tr>
        </thead>
        <tbody>
    `;

    data.perNivel.forEach((row) => {
      html += `
        <tr>
          <td class="cell-disc">${escapeHTML(row.label)}</td>
          <td>${row.disciplinasCount}</td>
          ${buildHeatmapCellHTML(row.comp.basico, row.total)}
          ${buildHeatmapCellHTML(row.comp.intermediario, row.total)}
          ${buildHeatmapCellHTML(row.comp.avancado, row.total)}
          <td><strong>${row.total > 0 ? row.total : "Sem dados"}</strong></td>
        </tr>
      `;
    });

    html += "</tbody></table>";
    container.innerHTML = html;
  }

  function renderDisciplineHeatmapTable(data, showLevelTag) {
    const container = document.getElementById("heatmap-container");

    if (data.perDisciplina.length === 0) {
      container.innerHTML = `<div class="empty-box" style="border:none;border-radius:0;">Nenhuma disciplina cadastrada neste nível.</div>`;
      return;
    }

    let html = `
      <table class="heatmap-table">
        <thead>
          <tr>
            <th class="col-disc">Disciplina</th>
            <th>Básico<br><small>Lembrar • Entender</small></th>
            <th>Intermediário<br><small>Aplicar • Analisar</small></th>
            <th>Avançado<br><small>Avaliar • Criar</small></th>
            <th>Total Classificado</th>
          </tr>
        </thead>
        <tbody>
    `;

    data.perDisciplina.forEach((row) => {
      const levelPrefix = showLevelTag
        ? `<span class="table-sem-pill">${formatNivelShort(row.nivel)}</span>`
        : "";
      html += `
        <tr>
          <td class="cell-disc">${levelPrefix}${escapeHTML(row.nome)}</td>
          ${buildHeatmapCellHTML(row.comp.basico, row.total)}
          ${buildHeatmapCellHTML(row.comp.intermediario, row.total)}
          ${buildHeatmapCellHTML(row.comp.avancado, row.total)}
          <td><strong>${row.total > 0 ? row.total : "Sem dados"}</strong></td>
        </tr>
      `;
    });

    html += "</tbody></table>";
    container.innerHTML = html;
  }

  const whiteCanvasBgPlugin = {
    id: "whiteCanvasBg",
    beforeDraw: (chart) => {
      const { ctx, width, height } = chart;
      ctx.save();
      ctx.globalCompositeOperation = "destination-over";
      ctx.fillStyle = "#ffffff";
      ctx.fillRect(0, 0, width, height);
      ctx.restore();
    }
  };

  function renderCharts(data, isFullMatrix) {
    if (typeof Chart === "undefined") return;

    const hasData = data.grandTotal > 0;
    document.getElementById("empty-chart-1").hidden = hasData;
    document.getElementById("empty-chart-2").hidden = hasData;
    document.getElementById("empty-chart-3").hidden = hasData;
    const emptySem = document.getElementById("empty-chart-sem");
    if (emptySem) emptySem.hidden = hasData;

    Object.keys(charts).forEach((k) => {
      if (charts[k]) {
        charts[k].destroy();
        charts[k] = null;
      }
    });

    if (!hasData) return;

    // Gráfico 1: Distribuição Geral da Complexidade
    const ctx1 = document.getElementById("chart-complexidade").getContext("2d");
    charts.complexidade = new Chart(ctx1, {
      type: "doughnut",
      plugins: [whiteCanvasBgPlugin],
      data: {
        labels: ["Básico", "Intermediário", "Avançado"],
        datasets: [
          {
            data: [
              data.totalComplexity.basico,
              data.totalComplexity.intermediario,
              data.totalComplexity.avancado
            ],
            backgroundColor: ["#16a34a", "#d97706", "#1d4ed8"],
            borderColor: "#ffffff",
            borderWidth: 2
          }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: { position: "bottom" },
          tooltip: {
            callbacks: {
              label: (ctx) => {
                const val = ctx.raw;
                const pct = ((val / data.grandTotal) * 100).toFixed(1);
                return ` ${ctx.label}: ${val} resultados (${pct}% de ${data.grandTotal})`;
              }
            }
          }
        }
      }
    });

    // Gráfico 2: Seis Níveis da Taxonomia de Bloom
    const ctx2 = document.getElementById("chart-bloom").getContext("2d");
    charts.bloom = new Chart(ctx2, {
      type: "bar",
      plugins: [whiteCanvasBgPlugin],
      data: {
        labels: BLOOM_NIVEIS.map((n) => n.nome),
        datasets: [
          {
            label: "Quantidade de Resultados",
            data: BLOOM_NIVEIS.map((n) => data.totalBloom[n.id]),
            backgroundColor: ["#22c55e", "#16a34a", "#f59e0b", "#d97706", "#2563eb", "#1e3a8a"],
            borderRadius: 6
          }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          y: {
            beginAtZero: true,
            ticks: { precision: 0 }
          }
        },
        plugins: {
          legend: { display: false },
          tooltip: {
            callbacks: {
              label: (ctx) => {
                const val = ctx.raw;
                const pct = ((val / data.grandTotal) * 100).toFixed(1);
                return ` ${val} resultados (${pct}% de ${data.grandTotal})`;
              }
            }
          }
        }
      }
    });

    // Gráfico 3: Progressão por Nível / Semestre (apenas na visão Matriz Completa)
    if (isFullMatrix) {
      const ctxSem = document.getElementById("chart-semestres").getContext("2d");
      charts.semestres = new Chart(ctxSem, {
        type: "bar",
        plugins: [whiteCanvasBgPlugin],
        data: {
          labels: data.perNivel.map((n) => n.shortLabel),
          datasets: [
            {
              label: "Básico (%)",
              data: data.perNivel.map((n) => (n.pct.basico !== null ? Number(n.pct.basico.toFixed(1)) : 0)),
              backgroundColor: "#16a34a"
            },
            {
              label: "Intermediário (%)",
              data: data.perNivel.map((n) =>
                n.pct.intermediario !== null ? Number(n.pct.intermediario.toFixed(1)) : 0
              ),
              backgroundColor: "#d97706"
            },
            {
              label: "Avançado (%)",
              data: data.perNivel.map((n) => (n.pct.avancado !== null ? Number(n.pct.avancado.toFixed(1)) : 0)),
              backgroundColor: "#1d4ed8"
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          scales: {
            x: { stacked: true },
            y: {
              stacked: true,
              min: 0,
              max: 100,
              ticks: { callback: (v) => `${v}%` }
            }
          },
          plugins: {
            legend: { position: "bottom" },
            tooltip: {
              callbacks: {
                label: (ctx) => {
                  const n = data.perNivel[ctx.dataIndex];
                  if (n.total === 0) return " Sem dados classificados";
                  return ` ${ctx.dataset.label}: ${ctx.raw}% (base: ${n.total} resultados)`;
                }
              }
            }
          }
        }
      });
    }

    // Gráfico 4: Comparativo por Disciplina
    const discWrap = document.getElementById("chart-disciplinas-wrap");
    const dynamicHeight = Math.max(320, Math.min(1400, data.perDisciplina.length * 38 + 90));
    discWrap.style.height = `${dynamicHeight}px`;

    const ctx3 = document.getElementById("chart-disciplinas").getContext("2d");
    const discLabels = data.perDisciplina.map((d) =>
      isFullMatrix ? `[${formatNivelShort(d.nivel)}] ${d.nome}` : d.nome
    );

    charts.disciplinas = new Chart(ctx3, {
      type: "bar",
      plugins: [whiteCanvasBgPlugin],
      data: {
        labels: discLabels,
        datasets: [
          {
            label: "Básico (%)",
            data: data.perDisciplina.map((d) => (d.pct.basico !== null ? Number(d.pct.basico.toFixed(1)) : 0)),
            backgroundColor: "#16a34a"
          },
          {
            label: "Intermediário (%)",
            data: data.perDisciplina.map((d) =>
              d.pct.intermediario !== null ? Number(d.pct.intermediario.toFixed(1)) : 0
            ),
            backgroundColor: "#d97706"
          },
          {
            label: "Avançado (%)",
            data: data.perDisciplina.map((d) => (d.pct.avancado !== null ? Number(d.pct.avancado.toFixed(1)) : 0)),
            backgroundColor: "#1d4ed8"
          }
        ]
      },
      options: {
        indexAxis: "y",
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          x: {
            stacked: true,
            min: 0,
            max: 100,
            ticks: { callback: (v) => `${v}%` }
          },
          y: { stacked: true }
        },
        plugins: {
          legend: { position: "bottom" },
          tooltip: {
            callbacks: {
              label: (ctx) => {
                const d = data.perDisciplina[ctx.dataIndex];
                if (d.total === 0) return " Sem dados classificados";
                return ` ${ctx.dataset.label}: ${ctx.raw}% (base: ${d.total} resultados)`;
              }
            }
          }
        }
      }
    });
  }

  /* ==========================================================================
     7. EXPORTAÇÃO (PNG MAPAS DE CALOR, GRÁFICOS, EXCEL, CSV, PDF E BACKUP)
     ========================================================================== */
  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }

  function renderHeatmapCanvasToPNG({ title, subtitle, rowsData, firstColHeader, filename }) {
    if (!rowsData || rowsData.length === 0) return;

    const scale = 2;
    const width = 940;
    const headerHeight = 95;
    const tableHeadHeight = 46;
    const rowHeight = 44;
    const footerHeight = 40;
    const height = headerHeight + tableHeadHeight + rowsData.length * rowHeight + footerHeight;

    const canvas = document.createElement("canvas");
    canvas.width = width * scale;
    canvas.height = height * scale;
    const ctx = canvas.getContext("2d");
    ctx.scale(scale, scale);

    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, width, height);

    ctx.fillStyle = "#0f2547";
    ctx.font = "bold 18px sans-serif";
    ctx.fillText(title, 24, 34);

    ctx.fillStyle = "#475569";
    ctx.font = "13px sans-serif";
    ctx.fillText(subtitle, 24, 58);

    const cols = [24, 400, 540, 680, 820, 916];
    const headers = [firstColHeader, "Básico", "Intermediário", "Avançado", "Total"];
    let y = headerHeight;

    ctx.fillStyle = "#0f2547";
    ctx.fillRect(cols[0], y, cols[5] - cols[0], tableHeadHeight);
    ctx.fillStyle = "#ffffff";
    ctx.font = "bold 13px sans-serif";
    headers.forEach((h, i) => {
      const x = i === 0 ? cols[i] + 12 : (cols[i] + cols[i + 1]) / 2;
      ctx.textAlign = i === 0 ? "left" : "center";
      ctx.fillText(h, x, y + 28);
    });

    y += tableHeadHeight;

    const heatColors = {
      nodata: { bg: "#f8fafc", fg: "#94a3b8" },
      0: { bg: "#ffffff", fg: "#64748b" },
      1: { bg: "#dbeafe", fg: "#1e3a8a" },
      2: { bg: "#93c5fd", fg: "#1e3a8a" },
      3: { bg: "#3b82f6", fg: "#ffffff" },
      4: { bg: "#1d4ed8", fg: "#ffffff" }
    };

    const getPalette = (count, total) => {
      if (!total) return heatColors.nodata;
      const pct = (count / total) * 100;
      if (pct === 0) return heatColors[0];
      if (pct <= 25) return heatColors[1];
      if (pct <= 50) return heatColors[2];
      if (pct <= 75) return heatColors[3];
      return heatColors[4];
    };

    rowsData.forEach((row) => {
      ctx.fillStyle = "#f8fafc";
      ctx.fillRect(cols[0], y, cols[1] - cols[0], rowHeight);
      ctx.strokeStyle = "#cbd5e1";
      ctx.strokeRect(cols[0], y, cols[1] - cols[0], rowHeight);
      ctx.fillStyle = "#1e293b";
      ctx.font = "bold 12px sans-serif";
      ctx.textAlign = "left";
      const label = row.label.length > 48 ? row.label.slice(0, 45) + "..." : row.label;
      ctx.fillText(label, cols[0] + 12, y + 26);

      const values = [row.comp.basico, row.comp.intermediario, row.comp.avancado];
      values.forEach((val, idx) => {
        const pal = getPalette(val, row.total);
        const cStart = cols[idx + 1];
        const cEnd = cols[idx + 2];
        ctx.fillStyle = pal.bg;
        ctx.fillRect(cStart, y, cEnd - cStart, rowHeight);
        ctx.strokeRect(cStart, y, cEnd - cStart, rowHeight);
        ctx.fillStyle = pal.fg;
        ctx.font = row.total ? "bold 12px sans-serif" : "italic 12px sans-serif";
        ctx.textAlign = "center";
        const cellText = row.total ? `${val} (${((val / row.total) * 100).toFixed(0)}%)` : "Sem dados";
        ctx.fillText(cellText, (cStart + cEnd) / 2, y + 26);
      });

      ctx.fillStyle = "#ffffff";
      ctx.fillRect(cols[4], y, cols[5] - cols[4], rowHeight);
      ctx.strokeRect(cols[4], y, cols[5] - cols[4], rowHeight);
      ctx.fillStyle = "#0f172a";
      ctx.font = "bold 12px sans-serif";
      ctx.textAlign = "center";
      ctx.fillText(row.total ? String(row.total) : "Sem dados", (cols[4] + cols[5]) / 2, y + 26);

      y += rowHeight;
    });

    ctx.fillStyle = "#64748b";
    ctx.font = "11px sans-serif";
    ctx.textAlign = "left";
    ctx.fillText(`Gerado em ${new Date().toLocaleDateString("pt-BR")} • Taxonomia de Bloom Revisada (Domínio Cognitivo)`, 24, y + 24);

    const link = document.createElement("a");
    link.download = filename;
    link.href = canvas.toDataURL("image/png");
    link.click();
    showToast("Mapa de calor exportado como imagem PNG.");
  }

  function exportSemesterHeatmapAsPNG() {
    const data = calculateConsolidatedData("ALL");
    const cursoTxt = state.curso.trim() || "Curso não informado";
    renderHeatmapCanvasToPNG({
      title: "Mapa de Calor por Nível / Semestre — Matriz Curricular",
      subtitle: `Curso: ${cursoTxt} | Consolidado por semestre`,
      rowsData: data.perNivel.map((n) => ({
        label: `${n.label} (${n.disciplinasCount} disc.)`,
        comp: n.comp,
        total: n.total
      })),
      firstColHeader: "Nível / Semestre",
      filename: "mapa-de-calor-por-nivel.png"
    });
  }

  function exportDisciplineHeatmapAsPNG() {
    const scope = state.analysisScope;
    const isFull = scope === "ALL";
    const data = calculateConsolidatedData(scope);
    const cursoTxt = state.curso.trim() || "Curso não informado";
    const scopeLabel = isFull ? "Matriz Completa" : formatNivelLabel(scope);

    renderHeatmapCanvasToPNG({
      title: "Mapa de Calor por Disciplina — Taxonomia de Bloom",
      subtitle: `Curso: ${cursoTxt} | Escopo: ${scopeLabel}`,
      rowsData: data.perDisciplina.map((d) => ({
        label: isFull ? `[${formatNivelShort(d.nivel)}] ${d.nome}` : d.nome,
        comp: d.comp,
        total: d.total
      })),
      firstColHeader: "Disciplina",
      filename: isFull ? "mapa-de-calor-disciplinas-matriz.png" : `mapa-de-calor-nivel-${scope}.png`
    });
  }

  function exportChartPNG(chartKey) {
    const instance = charts[chartKey];
    if (!instance) {
      showToast("Não há dados classificados para exportar este gráfico.");
      return;
    }
    const link = document.createElement("a");
    link.download = `grafico-bloom-${chartKey}.png`;
    link.href = instance.toBase64Image("image/png", 1);
    link.click();
    showToast("Gráfico exportado como imagem PNG.");
  }

  function buildExportRows() {
    const rows = [];
    const curso = state.curso.trim() || "Não informado";
    const professor = state.professor.trim() || "Não informado";

    getAllDisciplinasOrderedByNivel().forEach((disc) => {
      const items = [
        { secao: "Resultado Geral", ...disc.geral },
        ...disc.unidades.map((u, idx) => ({ secao: `Unidade ${idx + 1}`, ...u }))
      ];

      items.forEach((it) => {
        const cls = classifyVerb(it.verbo);
        rows.push({
          Curso: curso,
          Nivel_Semestre: formatNivelLabel(disc.nivel),
          Disciplina: disc.nome,
          Responsavel: professor,
          Secao: it.secao,
          Descricao_Resultado: it.descricao.trim() || "",
          Verbo_Utilizado: cls ? cls.verbo : "",
          Dominio: cls ? cls.dominio : "Cognitivo",
          Nivel_Bloom: cls ? cls.nivelNome : "Não classificado",
          Complexidade: cls ? cls.complexidade : "Não classificado"
        });
      });
    });

    return rows;
  }

  function exportExcel() {
    const rows = buildExportRows();
    if (rows.length === 0) {
      showToast("Cadastre ao menos uma disciplina antes de exportar.");
      return;
    }

    if (typeof XLSX === "undefined") {
      exportCSV();
      return;
    }

    const wb = XLSX.utils.book_new();
    const consolidated = calculateConsolidatedData("ALL");

    // Aba 1: Mapa de Calor por Nível / Semestre
    const nivelRows = consolidated.perNivel.map((n) => ({
      Nivel_Semestre: n.label,
      Qtd_Disciplinas: n.disciplinasCount,
      Basico_Qtd: n.comp.basico,
      Basico_Pct: n.total ? `${((n.comp.basico / n.total) * 100).toFixed(1)}%` : "Sem dados",
      Intermediario_Qtd: n.comp.intermediario,
      Intermediario_Pct: n.total ? `${((n.comp.intermediario / n.total) * 100).toFixed(1)}%` : "Sem dados",
      Avancado_Qtd: n.comp.avancado,
      Avancado_Pct: n.total ? `${((n.comp.avancado / n.total) * 100).toFixed(1)}%` : "Sem dados",
      Total_Classificados: n.total
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(nivelRows), "Mapa_Calor_Por_Nivel");

    // Aba 2: Mapa de Calor por Disciplina
    const discRows = consolidated.perDisciplina.map((d) => ({
      Nivel_Semestre: formatNivelLabel(d.nivel),
      Disciplina: d.nome,
      Basico_Qtd: d.comp.basico,
      Basico_Pct: d.total ? `${((d.comp.basico / d.total) * 100).toFixed(1)}%` : "Sem dados",
      Intermediario_Qtd: d.comp.intermediario,
      Intermediario_Pct: d.total ? `${((d.comp.intermediario / d.total) * 100).toFixed(1)}%` : "Sem dados",
      Avancado_Qtd: d.comp.avancado,
      Avancado_Pct: d.total ? `${((d.comp.avancado / d.total) * 100).toFixed(1)}%` : "Sem dados",
      Total_Classificados: d.total
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(discRows), "Mapa_Calor_Disciplinas");

    // Aba 3: Todos os Resultados Detalhados
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), "Resultados_Detalhados");

    XLSX.writeFile(wb, "mapeamento-matriz-curricular-bloom.xlsx");
    showToast("Planilha Excel (.xlsx) exportada com as 3 abas de análise.");
  }

  function exportCSV() {
    const rows = buildExportRows();
    if (rows.length === 0) {
      showToast("Cadastre ao menos uma disciplina antes de exportar.");
      return;
    }

    const headers = Object.keys(rows[0]);
    const csvLines = [
      headers.join(";"),
      ...rows.map((r) =>
        headers
          .map((h) => `"${String(r[h] || "").replace(/"/g, '""')}"`)
          .join(";")
      )
    ];

    const blob = new Blob(["\uFEFF" + csvLines.join("\n")], { type: "text/csv;charset=utf-8;" });
    downloadBlob(blob, "mapeamento-matriz-curricular-bloom.csv");
    showToast("Arquivo CSV exportado com sucesso.");
  }

  function exportPDFReport() {
    const scope = state.analysisScope;
    const isFull = scope === "ALL";
    const data = calculateConsolidatedData(scope);
    const printArea = document.getElementById("print-report-area");

    const cursoTxt = escapeHTML(state.curso.trim() || "Não informado");
    const scopeTxt = isFull ? `Matriz Curricular Completa (${state.niveis.length} níveis)` : formatNivelLabel(scope);
    const profTxt = state.professor.trim() ? `<br><strong>Responsável:</strong> ${escapeHTML(state.professor.trim())}` : "";

    const fmt = (c, t) => (t ? `${c} (${((c / t) * 100).toFixed(1).replace(".0", "")}%)` : "Sem dados");

    let semSectionHTML = "";
    if (isFull) {
      let semRows = "";
      data.perNivel.forEach((n) => {
        semRows += `
          <tr>
            <td>${escapeHTML(n.label)}</td>
            <td>${n.disciplinasCount}</td>
            <td>${fmt(n.comp.basico, n.total)}</td>
            <td>${fmt(n.comp.intermediario, n.total)}</td>
            <td>${fmt(n.comp.avancado, n.total)}</td>
            <td>${n.total || "Sem dados"}</td>
          </tr>
        `;
      });
      semSectionHTML = `
        <div class="print-section">
          <h3>1. Mapa de Calor Consolidado por Nível / Semestre</h3>
          <table class="print-table">
            <thead>
              <tr>
                <th>Nível / Semestre</th>
                <th>Disciplinas</th>
                <th>Básico (Lembrar, Entender)</th>
                <th>Intermediário (Aplicar, Analisar)</th>
                <th>Avançado (Avaliar, Criar)</th>
                <th>Total</th>
              </tr>
            </thead>
            <tbody>${semRows}</tbody>
          </table>
        </div>
      `;
    }

    let hmRows = "";
    data.perDisciplina.forEach((d) => {
      hmRows += `
        <tr>
          <td>${escapeHTML(formatNivelShort(d.nivel))}</td>
          <td>${escapeHTML(d.nome)}</td>
          <td>${fmt(d.comp.basico, d.total)}</td>
          <td>${fmt(d.comp.intermediario, d.total)}</td>
          <td>${fmt(d.comp.avancado, d.total)}</td>
          <td>${d.total || "Sem dados"}</td>
        </tr>
      `;
    });

    const img1 = charts.complexidade ? `<div class="print-chart-box"><strong>Distribuição da Complexidade</strong><img src="${charts.complexidade.toBase64Image()}" /></div>` : "";
    const img2 = charts.bloom ? `<div class="print-chart-box"><strong>Seis Níveis de Bloom</strong><img src="${charts.bloom.toBase64Image()}" /></div>` : "";
    const imgSem = isFull && charts.semestres ? `<div class="print-chart-box" style="flex:1 1 100%"><strong>Progressão por Nível / Semestre</strong><img src="${charts.semestres.toBase64Image()}" /></div>` : "";
    const img3 = charts.disciplinas ? `<div class="print-chart-box" style="flex:1 1 100%"><strong>Comparativo por Disciplina</strong><img src="${charts.disciplinas.toBase64Image()}" /></div>` : "";

    let detailHTML = "";
    const filteredDiscs = isFull
      ? getAllDisciplinasOrderedByNivel()
      : getDisciplinasByNivel(scope);

    filteredDiscs.forEach((disc, idx) => {
      const items = [
        { label: "Resultado Geral", ...disc.geral },
        ...disc.unidades.map((u, i) => ({ label: `Unidade ${i + 1}`, ...u }))
      ];

      let rows = "";
      items.forEach((it) => {
        const cls = classifyVerb(it.verbo);
        rows += `
          <tr>
            <td>${it.label}</td>
            <td>${escapeHTML(it.descricao) || "<em>Não preenchido</em>"}</td>
            <td>${cls ? cls.verbo : "—"}</td>
            <td>${cls ? `${cls.nivelNome} (${cls.complexidade})` : "Não classificado"}</td>
          </tr>
        `;
      });

      detailHTML += `
        <div class="print-section">
          <h4>${idx + 1}. [${formatNivelShort(disc.nivel)}] ${escapeHTML(disc.nome)}</h4>
          <table class="print-table">
            <thead>
              <tr>
                <th style="width:16%">Seção</th>
                <th style="width:48%">Resultado de Aprendizagem</th>
                <th style="width:14%">Verbo</th>
                <th style="width:22%">Classificação Bloom</th>
              </tr>
            </thead>
            <tbody>${rows}</tbody>
          </table>
        </div>
      `;
    });

    printArea.innerHTML = `
      <div class="print-header">
        <h1>Relatório de Mapeamento Curricular — Taxonomia de Bloom</h1>
        <div class="print-meta">
          <strong>Curso:</strong> ${cursoTxt} &nbsp;|&nbsp; <strong>Escopo:</strong> ${scopeTxt}${profTxt}
          <br><strong>Data de geração:</strong> ${new Date().toLocaleString("pt-BR")} &nbsp;|&nbsp;
          <strong>Total de resultados classificados:</strong> ${data.grandTotal}
        </div>
      </div>

      ${semSectionHTML}

      <div class="print-section">
        <h3>${isFull ? "2." : "1."} Mapa de Calor por Disciplina</h3>
        <table class="print-table">
          <thead>
            <tr>
              <th>Nível</th>
              <th>Disciplina</th>
              <th>Básico (Lembrar, Entender)</th>
              <th>Intermediário (Aplicar, Analisar)</th>
              <th>Avançado (Avaliar, Criar)</th>
              <th>Total</th>
            </tr>
          </thead>
          <tbody>${hmRows}</tbody>
        </table>
      </div>

      <div class="print-section">
        <h3>${isFull ? "3." : "2."} Gráficos Analíticos</h3>
        <div class="print-charts-row">${img1}${img2}${imgSem}${img3}</div>
      </div>

      <div class="print-section">
        <h3>${isFull ? "4." : "3."} Detalhamento por Disciplina</h3>
        ${detailHTML}
      </div>
    `;

    window.print();
  }

  /* ==========================================================================
     8. INICIALIZAÇÃO E EVENTOS
     ========================================================================== */
  document.addEventListener("DOMContentLoaded", () => {
    document.getElementById("input-professor").addEventListener("input", (e) => {
      state.professor = e.target.value;
      saveState();
      if (state.heatmapGenerated) renderResultsDashboard(false);
    });

    document.getElementById("input-curso").addEventListener("input", (e) => {
      state.curso = e.target.value;
      saveState();
      if (state.heatmapGenerated) renderResultsDashboard(false);
    });

    // Importação de Planilha Excel (.xlsx / .xls / .csv)
    const inputExcel = document.getElementById("input-import-excel");
    inputExcel.addEventListener("change", (e) => {
      const file = e.target.files[0];
      handleExcelFileSelection(file);
      e.target.value = "";
    });

    const importModal = document.getElementById("excel-import-modal");
    document.getElementById("btn-modal-cancel").addEventListener("click", () => {
      pendingExcelImport = null;
      importModal.hidden = true;
    });

    document.getElementById("btn-modal-merge").addEventListener("click", () => {
      if (pendingExcelImport) {
        applyImportedExcelData(pendingExcelImport, "merge");
        pendingExcelImport = null;
      }
      importModal.hidden = true;
    });

    document.getElementById("btn-modal-replace").addEventListener("click", () => {
      if (pendingExcelImport) {
        applyImportedExcelData(pendingExcelImport, "replace");
        pendingExcelImport = null;
      }
      importModal.hidden = true;
    });

    // Inclusão de Nível / Semestre
    const selectAddNivel = document.getElementById("select-add-nivel");
    document.getElementById("btn-add-nivel").addEventListener("click", () => {
      addNivel(selectAddNivel.value);
      selectAddNivel.value = "";
    });

    document.getElementById("btn-add-matriz-8").addEventListener("click", () => {
      addMatrix8Semesters();
    });

    document.getElementById("btn-remove-sem").addEventListener("click", () => {
      removeActiveNivel();
    });

    // Adicionar Disciplina ao nível ativo
    const inputNovaDisc = document.getElementById("input-nova-disciplina");
    document.getElementById("btn-add-disciplina").addEventListener("click", () => {
      addDisciplina(inputNovaDisc.value);
      inputNovaDisc.value = "";
      inputNovaDisc.focus();
    });

    inputNovaDisc.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        addDisciplina(inputNovaDisc.value);
        inputNovaDisc.value = "";
      }
    });

    // Editar nome da disciplina
    document.getElementById("btn-edit-disc-name").addEventListener("click", () => {
      const disc = state.disciplinas.find((d) => d.id === state.activeDiscId);
      if (!disc) return;
      document.getElementById("disc-name-view-mode").hidden = true;
      document.getElementById("disc-name-edit-mode").hidden = false;
      const inp = document.getElementById("input-edit-disc-name");
      inp.value = disc.nome;
      inp.focus();
    });

    document.getElementById("btn-save-disc-name").addEventListener("click", () => {
      const disc = state.disciplinas.find((d) => d.id === state.activeDiscId);
      const novoNome = document.getElementById("input-edit-disc-name").value.trim();
      if (!disc || !novoNome) return;
      disc.nome = novoNome;
      saveState();
      renderAll();
      showToast("Nome da disciplina atualizado.");
    });

    document.getElementById("btn-cancel-disc-name").addEventListener("click", () => {
      document.getElementById("disc-name-view-mode").hidden = false;
      document.getElementById("disc-name-edit-mode").hidden = true;
    });

    // Mover disciplina para outro nível/semestre
    document.getElementById("select-move-disc-sem").addEventListener("change", (e) => {
      const disc = state.disciplinas.find((d) => d.id === state.activeDiscId);
      if (!disc) return;
      const targetNivel = String(e.target.value);
      disc.nivel = targetNivel;
      state.activeNivel = targetNivel;
      saveState();
      renderAll();
      showToast(`Disciplina movida para o ${formatNivelLabel(targetNivel)}.`);
    });

    // Navegação entre disciplinas do nível ativo
    document.getElementById("btn-prev-disc").addEventListener("click", () => {
      const semDiscs = getDisciplinasByNivel(state.activeNivel);
      const idx = semDiscs.findIndex((d) => d.id === state.activeDiscId);
      if (idx > 0) {
        state.activeDiscId = semDiscs[idx - 1].id;
        saveState();
        renderDisciplinasTabs();
        renderActiveDisciplinaEditor();
      }
    });

    document.getElementById("btn-next-disc").addEventListener("click", () => {
      const semDiscs = getDisciplinasByNivel(state.activeNivel);
      const idx = semDiscs.findIndex((d) => d.id === state.activeDiscId);
      if (idx >= 0 && idx < semDiscs.length - 1) {
        state.activeDiscId = semDiscs[idx + 1].id;
        saveState();
        renderDisciplinasTabs();
        renderActiveDisciplinaEditor();
      }
    });

    document.getElementById("btn-remove-disc").addEventListener("click", () => {
      removeActiveDisciplina();
    });

    document.getElementById("btn-add-unidade").addEventListener("click", () => {
      const disc = state.disciplinas.find((d) => d.id === state.activeDiscId);
      if (!disc) return;
      if (disc.unidades.length >= 6) {
        showToast("Limite máximo de 6 unidades atingido.");
        return;
      }
      disc.unidades.push({ descricao: "", verbo: "" });
      saveState();
      renderAll();
    });

    // Gerar Mapa de Calor e alternar escopo
    document.getElementById("btn-gerar-mapa").addEventListener("click", () => {
      renderResultsDashboard(true);
    });

    document.getElementById("select-analysis-scope").addEventListener("change", (e) => {
      state.analysisScope = e.target.value;
      saveState();
      renderResultsDashboard(false);
    });

    // Exportações
    document.getElementById("btn-export-sem-heatmap-png").addEventListener("click", exportSemesterHeatmapAsPNG);
    document.getElementById("btn-export-heatmap-png").addEventListener("click", exportDisciplineHeatmapAsPNG);
    document.getElementById("btn-export-xlsx").addEventListener("click", exportExcel);
    document.getElementById("btn-export-csv").addEventListener("click", exportCSV);
    document.getElementById("btn-export-pdf").addEventListener("click", exportPDFReport);

    document.querySelectorAll("[data-export-chart]").forEach((btn) => {
      btn.addEventListener("click", () => exportChartPNG(btn.dataset.exportChart));
    });

    // Backup JSON
    document.getElementById("btn-export-backup").addEventListener("click", () => {
      const blob = new Blob([JSON.stringify(state, null, 2)], { type: "application/json" });
      downloadBlob(blob, "copia-matriz-curricular-bloom.json");
      showToast("Cópia de segurança salva em arquivo.");
    });

    document.getElementById("input-import-backup").addEventListener("change", (e) => {
      const file = e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = (ev) => {
        try {
          const imported = JSON.parse(ev.target.result);
          if (!Array.isArray(imported.disciplinas)) throw new Error("Formato inválido");

          const fallbackNiv = imported.nivel ? String(imported.nivel) : "1";
          const disciplinas = imported.disciplinas.map((d) => ({
            ...d,
            nivel: String(d.nivel || fallbackNiv)
          }));
          const niveisSet = new Set(Array.isArray(imported.niveis) ? imported.niveis.map(String) : [fallbackNiv]);
          disciplinas.forEach((d) => niveisSet.add(d.nivel));
          const niveis = sortNiveis([...niveisSet]);

          state = {
            ...createEmptyState(),
            ...imported,
            niveis,
            activeNivel: niveis.includes(String(imported.activeNivel)) ? String(imported.activeNivel) : niveis[0],
            disciplinas
          };
          saveState();
          renderAll();
          showToast("Cópia carregada com sucesso.");
        } catch (err) {
          showToast("Arquivo inválido. Selecione um backup .json gerado por esta ferramenta.");
        }
      };
      reader.readAsText(file);
      e.target.value = "";
    });

    document.getElementById("btn-reset-all").addEventListener("click", () => {
      state = createEmptyState();
      localStorage.removeItem(STORAGE_KEY_V2);
      localStorage.removeItem(STORAGE_KEY_V1);
      renderAll();
      showToast("Formulário reiniciado.");
    });

    renderAll();
  });
})();