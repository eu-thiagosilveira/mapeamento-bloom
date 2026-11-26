/**
 * APLICAÇÃO WEB — MAPEAMENTO DOS RESULTADOS DE APRENDIZAGEM E TAXONOMIA DE BLOOM
 * Funcionalidades:
 * - Identificação inicial e cadastro manual dinâmico de disciplinas (1 a N)
 * - Resultado geral + até 6 unidades opcionais por disciplina
 * - Campo de pesquisa e seleção rápida dos verbos da Taxonomia de Bloom revisada
 * - Nível "Entender" atualizado com inclusão do verbo "Compreender"
 * - Classificação automática (Domínio Cognitivo, Nível de Bloom e Complexidade)
 * - Cálculo real sem dados fictícios, Mapa de Calor e 3 Gráficos (Chart.js)
 * - Exportação em PNG (Mapa de Calor + Gráficos), Excel (.xlsx), CSV, PDF e Backup JSON
 */

(function () {
  "use strict";

  const STORAGE_KEY = "bloom_mapeamento_reuniao_v1";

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

  // Mapa rápido por verbo normalizado (sem acentos e em minúsculas)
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

  /* ==========================================================================
     2. ESTADO DA APLICAÇÃO E ARMAZENAMENTO LOCAL (LOCALSTORAGE)
     ========================================================================== */
  function createEmptyState() {
    return {
      professor: "",
      curso: "",
      nivel: "",
      activeDiscId: null,
      heatmapGenerated: false,
      disciplinas: []
    };
  }

  let state = loadState();
  let charts = {
    complexidade: null,
    bloom: null,
    disciplinas: null
  };

  function loadState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return createEmptyState();
      const parsed = JSON.parse(raw);
      return {
        ...createEmptyState(),
        ...parsed,
        disciplinas: Array.isArray(parsed.disciplinas) ? parsed.disciplinas : []
      };
    } catch (e) {
      return createEmptyState();
    }
  }

  function saveState() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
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
    }, 3400);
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
     3. GERENCIAMENTO DE DISCIPLINAS E RESULTADOS DE APRENDIZAGEM
     ========================================================================== */
  function generateId() {
    return "disc_" + Date.now().toString(36) + "_" + Math.random().toString(36).slice(2, 6);
  }

  function addDisciplina(nome) {
    const trimmed = nome.trim();
    if (!trimmed) {
      showToast("Informe o nome da disciplina antes de adicionar.");
      return;
    }

    const nova = {
      id: generateId(),
      nome: trimmed,
      geral: { descricao: "", verbo: "" },
      unidades: []
    };

    state.disciplinas.push(nova);
    state.activeDiscId = nova.id;
    saveState();
    renderAll();
    showToast(`Disciplina "${trimmed}" adicionada.`);
  }

  function removeActiveDisciplina() {
    const idx = state.disciplinas.findIndex((d) => d.id === state.activeDiscId);
    if (idx === -1) return;

    const removedName = state.disciplinas[idx].nome;
    state.disciplinas.splice(idx, 1);

    if (state.disciplinas.length > 0) {
      const nextIdx = Math.min(idx, state.disciplinas.length - 1);
      state.activeDiscId = state.disciplinas[nextIdx].id;
    } else {
      state.activeDiscId = null;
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
     4. RENDERIZAÇÃO DA INTERFACE DO FORMULÁRIO E PESQUISA DE VERBOS
     ========================================================================== */
  function renderAll() {
    document.getElementById("input-professor").value = state.professor || "";
    document.getElementById("input-curso").value = state.curso || "";
    document.getElementById("select-nivel").value = state.nivel || "";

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

  function renderProgressBar() {
    const total = state.disciplinas.length;
    const filled = state.disciplinas.filter(isDisciplinaPreenchida).length;
    const pct = total > 0 ? Math.round((filled / total) * 100) : 0;

    document.getElementById("progress-text").textContent = `${filled} de ${total} disciplina(s) preenchida(s)`;
    document.getElementById("progress-pct").textContent = `${pct}%`;
    document.getElementById("progress-bar-fill").style.width = `${pct}%`;
  }

  function renderDisciplinasTabs() {
    const emptyMsg = document.getElementById("empty-disciplinas-msg");
    const tabsContainer = document.getElementById("disciplinas-tabs");

    if (state.disciplinas.length === 0) {
      emptyMsg.hidden = false;
      tabsContainer.innerHTML = "";
      return;
    }

    emptyMsg.hidden = true;
    if (!state.activeDiscId || !state.disciplinas.some((d) => d.id === state.activeDiscId)) {
      state.activeDiscId = state.disciplinas[0].id;
    }

    tabsContainer.innerHTML = "";
    state.disciplinas.forEach((disc, index) => {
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

  /**
   * Configura o campo pesquisável de verbos com filtragem instantânea e seleção
   */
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

          // mousedown dispara antes do blur do input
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
      // Fecha outros dropdowns abertos na página
      document.querySelectorAll(".verb-dropdown-panel").forEach((panel) => {
        if (panel !== dropdown) panel.hidden = true;
      });
      renderDropdownOptions(showAll ? "" : searchInput.value);
      dropdown.hidden = false;
    }

    function closeDropdown() {
      dropdown.hidden = true;
      highlightedIndex = -1;
      // Garante que o input exiba exatamente o verbo validado (ou vazio)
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
      // Se já houver um verbo selecionado, abre mostrando a lista completa para facilitar troca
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
      // Se o usuário digitou o nome exato do verbo e saiu do campo sem clicar, seleciona automaticamente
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

    // Fecha ao clicar fora do combobox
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
                placeholder="Digite o verbo (ex.: compreender, analisar)..."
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
    const discIndex = state.disciplinas.findIndex((d) => d.id === state.activeDiscId);

    if (discIndex === -1) {
      editorSection.hidden = true;
      return;
    }

    const disc = state.disciplinas[discIndex];
    editorSection.hidden = false;

    document.getElementById("disc-name-view-mode").hidden = false;
    document.getElementById("disc-name-edit-mode").hidden = true;

    document.getElementById("active-disc-counter").textContent =
      `Disciplina ${discIndex + 1} de ${state.disciplinas.length}`;
    document.getElementById("active-disc-heading").textContent = disc.nome;

    document.getElementById("btn-prev-disc").disabled = discIndex === 0;
    document.getElementById("btn-next-disc").disabled = discIndex === state.disciplinas.length - 1;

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
    const grid = document.getElementById("review-cards-grid");

    if (state.disciplinas.length === 0) {
      reviewSection.hidden = true;
      return;
    }

    reviewSection.hidden = false;
    grid.innerHTML = "";

    state.disciplinas.forEach((disc, idx) => {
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
        state.activeDiscId = disc.id;
        renderDisciplinasTabs();
        renderActiveDisciplinaEditor();
        document.getElementById("discipline-editor-section").scrollIntoView({ behavior: "smooth" });
      });

      grid.appendChild(card);
    });
  }

  /* ==========================================================================
     5. CONSOLIDAÇÃO E CÁLCULOS (ESTRITAMENTE COM DADOS REAIS INFORMADOS)
     ========================================================================== */
  function createZeroBloomMap() {
    const obj = {};
    BLOOM_NIVEIS.forEach((n) => {
      obj[n.id] = 0;
    });
    return obj;
  }

  function calculateConsolidatedData() {
    const totalComplexity = { basico: 0, intermediario: 0, avancado: 0 };
    const totalBloom = createZeroBloomMap();

    const perDisciplina = state.disciplinas.map((disc) => {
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

    const grandTotal = totalComplexity.basico + totalComplexity.intermediario + totalComplexity.avancado;

    return {
      grandTotal,
      totalComplexity,
      totalBloom,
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

  function renderResultsDashboard(scrollToResults = true) {
    if (state.disciplinas.length === 0) {
      showToast("Cadastre ao menos uma disciplina antes de gerar o mapa de calor.");
      return;
    }

    state.heatmapGenerated = true;
    saveState();

    const section = document.getElementById("results-section");
    section.hidden = false;

    const data = calculateConsolidatedData();

    const cursoTxt = state.curso.trim() || "Curso não informado";
    const nivelTxt = state.nivel ? `${state.nivel}º Nível / Semestre` : "Nível não informado";
    const profTxt = state.professor.trim() ? ` • Prof(a). ${state.professor.trim()}` : "";
    document.getElementById("results-context-subtitle").textContent = `${cursoTxt} • ${nivelTxt}${profTxt}`;

    document.getElementById("kpi-total-resultados").textContent = data.grandTotal;
    document.getElementById("kpi-basico").textContent = formatCountPct(data.totalComplexity.basico, data.grandTotal);
    document.getElementById("kpi-inter").textContent = formatCountPct(data.totalComplexity.intermediario, data.grandTotal);
    document.getElementById("kpi-avancado").textContent = formatCountPct(data.totalComplexity.avancado, data.grandTotal);

    document.getElementById("g1-denom").textContent = `Total: ${data.grandTotal} resultado(s) classificado(s)`;
    document.getElementById("g2-denom").textContent = `Total: ${data.grandTotal} resultado(s) classificado(s)`;

    renderHeatmapTable(data);
    renderCharts(data);

    if (scrollToResults) {
      section.scrollIntoView({ behavior: "smooth" });
    }
  }

  function renderHeatmapTable(data) {
    const container = document.getElementById("heatmap-container");

    const buildCell = (count, total) => {
      if (!total || total === 0) {
        return '<td class="hm-cell hm-nodata">Sem dados</td>';
      }
      const pct = (count / total) * 100;
      const pctStr = pct.toFixed(1).replace(".0", "");
      const cls = getHeatLevelClass(pct);
      return `<td class="hm-cell ${cls}">${count} (${pctStr}%)</td>`;
    };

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
      html += `
        <tr>
          <td class="cell-disc">${escapeHTML(row.nome)}</td>
          ${buildCell(row.comp.basico, row.total)}
          ${buildCell(row.comp.intermediario, row.total)}
          ${buildCell(row.comp.avancado, row.total)}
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

  function renderCharts(data) {
    if (typeof Chart === "undefined") return;

    const hasData = data.grandTotal > 0;
    document.getElementById("empty-chart-1").hidden = hasData;
    document.getElementById("empty-chart-2").hidden = hasData;
    document.getElementById("empty-chart-3").hidden = hasData;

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

    // Gráfico 3: Comparativo por Disciplina
    const ctx3 = document.getElementById("chart-disciplinas").getContext("2d");
    const discLabels = data.perDisciplina.map((d) => d.nome);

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
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          x: { stacked: true },
          y: {
            stacked: true,
            min: 0,
            max: 100,
            ticks: {
              callback: (v) => `${v}%`
            }
          }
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
     6. EXPORTAÇÃO (PNG MAPA DE CALOR, PNG GRÁFICOS, EXCEL, CSV, PDF E BACKUP)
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

  function exportHeatmapAsPNG() {
    const data = calculateConsolidatedData();
    if (data.perDisciplina.length === 0) return;

    const scale = 2;
    const width = 920;
    const headerHeight = 95;
    const tableHeadHeight = 46;
    const rowHeight = 44;
    const footerHeight = 40;
    const height = headerHeight + tableHeadHeight + data.perDisciplina.length * rowHeight + footerHeight;

    const canvas = document.createElement("canvas");
    canvas.width = width * scale;
    canvas.height = height * scale;
    const ctx = canvas.getContext("2d");
    ctx.scale(scale, scale);

    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, width, height);

    ctx.fillStyle = "#102a4c";
    ctx.font = "bold 18px sans-serif";
    ctx.fillText("Mapa de Calor — Resultados de Aprendizagem (Taxonomia de Bloom)", 24, 34);

    ctx.fillStyle = "#475569";
    ctx.font = "13px sans-serif";
    const cursoTxt = state.curso.trim() || "Curso não informado";
    const nivelTxt = state.nivel ? `${state.nivel}º Nível/Semestre` : "Nível não informado";
    const profTxt = state.professor.trim() ? ` | Prof(a).: ${state.professor.trim()}` : "";
    ctx.fillText(`Curso: ${cursoTxt} | ${nivelTxt}${profTxt}`, 24, 58);

    const cols = [24, 380, 520, 660, 800, 896];
    const headers = ["Disciplina", "Básico", "Intermediário", "Avançado", "Total"];
    let y = headerHeight;

    ctx.fillStyle = "#102a4c";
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

    data.perDisciplina.forEach((row) => {
      ctx.fillStyle = "#f8fafc";
      ctx.fillRect(cols[0], y, cols[1] - cols[0], rowHeight);
      ctx.strokeStyle = "#cbd5e1";
      ctx.strokeRect(cols[0], y, cols[1] - cols[0], rowHeight);
      ctx.fillStyle = "#1e293b";
      ctx.font = "bold 12px sans-serif";
      ctx.textAlign = "left";
      const label = row.nome.length > 44 ? row.nome.slice(0, 41) + "..." : row.nome;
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
    link.download = "mapa-de-calor-bloom.png";
    link.href = canvas.toDataURL("image/png");
    link.click();
    showToast("Mapa de calor exportado como imagem PNG.");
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
    const nivel = state.nivel ? `${state.nivel}º Nível` : "Não informado";
    const professor = state.professor.trim() || "Não informado";

    state.disciplinas.forEach((disc) => {
      const items = [
        { secao: "Resultado Geral", ...disc.geral },
        ...disc.unidades.map((u, idx) => ({ secao: `Unidade ${idx + 1}`, ...u }))
      ];

      items.forEach((it) => {
        const cls = classifyVerb(it.verbo);
        rows.push({
          Curso: curso,
          Nivel_Semestre: nivel,
          Professor: professor,
          Disciplina: disc.nome,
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
    const wsDados = XLSX.utils.json_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, wsDados, "Resultados_Bloom");

    const consolidated = calculateConsolidatedData();
    const resumoRows = consolidated.perDisciplina.map((d) => ({
      Disciplina: d.nome,
      Basico_Qtd: d.comp.basico,
      Basico_Pct: d.total ? `${((d.comp.basico / d.total) * 100).toFixed(1)}%` : "Sem dados",
      Intermediario_Qtd: d.comp.intermediario,
      Intermediario_Pct: d.total ? `${((d.comp.intermediario / d.total) * 100).toFixed(1)}%` : "Sem dados",
      Avancado_Qtd: d.comp.avancado,
      Avancado_Pct: d.total ? `${((d.comp.avancado / d.total) * 100).toFixed(1)}%` : "Sem dados",
      Total_Classificados: d.total
    }));
    const wsMapa = XLSX.utils.json_to_sheet(resumoRows);
    XLSX.utils.book_append_sheet(wb, wsMapa, "Mapa_de_Calor");

    XLSX.writeFile(wb, "mapeamento-resultados-bloom.xlsx");
    showToast("Planilha Excel (.xlsx) exportada com sucesso.");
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
    downloadBlob(blob, "mapeamento-resultados-bloom.csv");
    showToast("Arquivo CSV exportado com sucesso.");
  }

  function exportPDFReport() {
    const data = calculateConsolidatedData();
    const printArea = document.getElementById("print-report-area");

    const cursoTxt = escapeHTML(state.curso.trim() || "Não informado");
    const nivelTxt = state.nivel ? `${state.nivel}º Nível / Semestre` : "Não informado";
    const profTxt = state.professor.trim() ? `<br><strong>Professor(a):</strong> ${escapeHTML(state.professor.trim())}` : "";

    let hmRows = "";
    data.perDisciplina.forEach((d) => {
      const fmt = (c, t) => (t ? `${c} (${((c / t) * 100).toFixed(1).replace(".0", "")}%)` : "Sem dados");
      hmRows += `
        <tr>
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
    const img3 = charts.disciplinas ? `<div class="print-chart-box" style="flex:1 1 100%"><strong>Comparativo por Disciplina</strong><img src="${charts.disciplinas.toBase64Image()}" /></div>` : "";

    let detailHTML = "";
    state.disciplinas.forEach((disc, idx) => {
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
          <h4>${idx + 1}. ${escapeHTML(disc.nome)}</h4>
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
        <h1>Relatório de Mapeamento dos Resultados de Aprendizagem</h1>
        <div class="print-meta">
          <strong>Curso:</strong> ${cursoTxt} &nbsp;|&nbsp; <strong>Nível/Semestre:</strong> ${nivelTxt}${profTxt}
          <br><strong>Data de geração:</strong> ${new Date().toLocaleString("pt-BR")} &nbsp;|&nbsp;
          <strong>Total de resultados classificados:</strong> ${data.grandTotal}
        </div>
      </div>

      <div class="print-section">
        <h3>1. Mapa de Calor — Complexidade Cognitiva por Disciplina</h3>
        <table class="print-table">
          <thead>
            <tr>
              <th>Disciplina</th>
              <th>Básico (Lembrar, Entender)</th>
              <th>Intermediário (Aplicar, Analisar)</th>
              <th>Avançado (Avaliar, Criar)</th>
              <th>Total Classificado</th>
            </tr>
          </thead>
          <tbody>${hmRows}</tbody>
        </table>
      </div>

      <div class="print-section">
        <h3>2. Gráficos Analíticos</h3>
        <div class="print-charts-row">${img1}${img2}${img3}</div>
      </div>

      <div class="print-section">
        <h3>3. Detalhamento por Disciplina</h3>
        ${detailHTML}
      </div>
    `;

    window.print();
  }

  /* ==========================================================================
     7. INICIALIZAÇÃO E EVENTOS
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

    document.getElementById("select-nivel").addEventListener("change", (e) => {
      state.nivel = e.target.value;
      saveState();
      if (state.heatmapGenerated) renderResultsDashboard(false);
    });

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

    document.getElementById("btn-prev-disc").addEventListener("click", () => {
      const idx = state.disciplinas.findIndex((d) => d.id === state.activeDiscId);
      if (idx > 0) {
        state.activeDiscId = state.disciplinas[idx - 1].id;
        saveState();
        renderDisciplinasTabs();
        renderActiveDisciplinaEditor();
      }
    });

    document.getElementById("btn-next-disc").addEventListener("click", () => {
      const idx = state.disciplinas.findIndex((d) => d.id === state.activeDiscId);
      if (idx >= 0 && idx < state.disciplinas.length - 1) {
        state.activeDiscId = state.disciplinas[idx + 1].id;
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

    document.getElementById("btn-gerar-mapa").addEventListener("click", () => {
      renderResultsDashboard(true);
    });

    document.getElementById("btn-export-heatmap-png").addEventListener("click", exportHeatmapAsPNG);
    document.getElementById("btn-export-xlsx").addEventListener("click", exportExcel);
    document.getElementById("btn-export-csv").addEventListener("click", exportCSV);
    document.getElementById("btn-export-pdf").addEventListener("click", exportPDFReport);

    document.querySelectorAll("[data-export-chart]").forEach((btn) => {
      btn.addEventListener("click", () => exportChartPNG(btn.dataset.exportChart));
    });

    document.getElementById("btn-export-backup").addEventListener("click", () => {
      const blob = new Blob([JSON.stringify(state, null, 2)], { type: "application/json" });
      downloadBlob(blob, "copia-mapeamento-bloom.json");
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
          state = { ...createEmptyState(), ...imported };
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
      localStorage.removeItem(STORAGE_KEY);
      renderAll();
      showToast("Formulário reiniciado.");
    });

    renderAll();
  });
})();
