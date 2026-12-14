/*
 * Chamados Expansão RIO — suplemento do Excel
 * Lê e grava diretamente nas tabelas da planilha original (tbChamados / tbHistorico).
 * Não cria colunas, abas nem cópias: a planilha continua sendo a fonte oficial.
 */
(function () {
  "use strict";

  const CFG = window.CHAMADOS_CONFIG;
  const DIALOGO = new URLSearchParams(location.search).has("dialogo");
  const DATAS = ["Aberto em", "Iniciado em", "Pendente desde", "Encerrado em", "Data de Direcionamento", "Prazo"];
  const SO_DATA = ["Data de Direcionamento", "Prazo"];
  const NUMEROS = ["Horas pendente"];
  const AUTO = ["Iniciado em", "Pendente desde", "Horas pendente", "Encerrado em", "Data de Direcionamento"];
  const MARCADOR = { "Em aberto": "p-aberto", "Em backlog": "p-backlog", "Em andamento": "p-andamento",
                     "Pendente": "p-pendente", "Concluído": "p-concluido", "Cancelado": "p-cancelado" };
  const FECHADOS = ["Concluído", "Cancelado"];
  const COLS_PADRAO = ["Status", "ID_Chamado", "Demanda", "Categoria", "Superintendência", "Responsável",
                       "Solicitante", "Aberto em", "Encerrado em", "Prazo", "Link"];
  const LONGAS = ["Demanda", "Observações", "Link", "Tag Infra", "Nome do ponto / Nome da tela", "Equipamento"];

  /* ===================== utilidades ===================== */
  const $ = (s) => document.querySelector(s);
  const esc = (s) => String(s == null ? "" : s).replace(/[&<>"']/g, (m) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[m]));
  const semAcento = (s) => String(s || "").normalize("NFD").replace(/[̀-ͯ]/g, "").trim().toLowerCase();
  const iniciais = (n) => n ? n.split(/\s+/).filter((p) => p.length > 2).map((p) => p[0]).slice(0, 2).join("").toUpperCase() || n[0].toUpperCase() : "?";
  const marcador = (s) => MARCADOR[s] || "p-outro";
  const pad = (n, k) => String(n).padStart(k, "0");

  function serialParaData(v) {
    if (v === "" || v == null) return null;
    if (typeof v === "number") {
      const u = new Date(Math.round((v - 25569) * 864e5));
      return new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate(), u.getUTCHours(), u.getUTCMinutes(), u.getUTCSeconds());
    }
    if (typeof v === "string") {
      const m = v.trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
      if (m) return new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
      const d = new Date(v);
      return isNaN(d) ? null : d;
    }
    return null;
  }
  const dataParaSerial = (d) => d ? Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds()) / 864e5 + 25569 : "";

  function dataBR(d, comHora = true) {
    if (!d) return "—";
    const s = `${pad(d.getDate(), 2)}/${pad(d.getMonth() + 1, 2)}/${d.getFullYear()}`;
    return comHora && (d.getHours() || d.getMinutes()) ? `${s} ${pad(d.getHours(), 2)}:${pad(d.getMinutes(), 2)}` : s;
  }
  const hoje0 = () => { const d = new Date(); d.setHours(0, 0, 0, 0); return d; };
  const diasDesde = (d) => d ? Math.max(0, Math.floor((Date.now() - d) / 864e5)) : null;
  function fmtH(h) {
    if (h == null || isNaN(h)) return "—";
    if (h < 24) return h.toFixed(1).replace(".", ",") + "h";
    const t = Math.round(h);
    return Math.floor(t / 24) + "d " + (t % 24) + "h";
  }
  function mesmoValor(a, b) {
    const va = a == null ? "" : a, vb = b == null ? "" : b;
    if (typeof va === "number" && typeof vb === "number") return Math.abs(va - vb) < 1e-5;
    return String(va).trim() === String(vb).trim();
  }
  function paraCelula(col, v) {
    if (DATAS.includes(col)) return v instanceof Date ? dataParaSerial(v) : "";
    if (NUMEROS.includes(col)) return v ? Math.round(Number(v) * 100) / 100 : "";
    return v == null ? "" : String(v);
  }
  function erro(tipo, msg, extra) { const e = new Error(msg); e.tipo = tipo; Object.assign(e, extra || {}); return e; }

  /* ===================== modelo ===================== */
  function normalizarStatus(s) {
    const t = String(s || "").trim();
    const achado = CFG.status.find((x) => semAcento(x) === semAcento(t));
    return achado || t;
  }
  function linhaParaChamado(cols, row, origem, idx, url) {
    const c = { _origem: origem, _idx: idx, _raw: {}, _url: url || "" };
    cols.forEach((k, j) => {
      if (!k) return;
      const v = row[j];
      c._raw[k] = v;
      if (DATAS.includes(k)) c[k] = serialParaData(v);
      else if (NUMEROS.includes(k)) c[k] = v === "" || v == null ? 0 : Number(v) || 0;
      else c[k] = v == null ? "" : String(v).trim();
    });
    c.Status = normalizarStatus(c.Status);
    c.ID_Chamado = (c.ID_Chamado || "").toUpperCase();
    c._chave = c.ID_Chamado || `#${origem}:${idx}`;
    c._num = c.ID_Chamado ? Number((c.ID_Chamado.match(/(\d+)\s*$/) || [])[1] || 0) : 0;
    return c;
  }
  function montarDados(bruto) {
    const conv = (bloco, origem) => bloco.rows
      .map((r, i) => linhaParaChamado(bloco.cols, r, origem, i, bloco.links && bloco.links[i]))
      .filter((c) => c.ID_Chamado || c.Demanda);
    return {
      colsA: bruto.ativos.cols.filter(Boolean),
      ativos: conv(bruto.ativos, "ativos"),
      historico: conv(bruto.historico, "historico"),
      categorias: bruto.categorias || []
    };
  }

  /* Regras de status — idênticas à macro Worksheet_Change da aba Chamados */
  function mudarStatus(c, novo, agora) {
    const mud = [];
    if (c.Status === novo) return mud;
    if (novo !== "Pendente" && c["Pendente desde"]) {
      const h = (agora - c["Pendente desde"]) / 36e5;
      c["Horas pendente"] = Math.round(((Number(c["Horas pendente"]) || 0) + h) * 100) / 100;
      c["Pendente desde"] = null;
      mud.push("pausa de " + fmtH(h) + " somada");
    }
    const limpar = (...k) => k.forEach((x) => { c[x] = NUMEROS.includes(x) ? 0 : null; });
    switch (novo) {
      case "Em aberto":
        limpar("Iniciado em", "Pendente desde", "Horas pendente", "Encerrado em", "Data de Direcionamento");
        mud.push("datas de atendimento zeradas"); break;
      case "Em backlog":
        if (!c["Data de Direcionamento"]) { c["Data de Direcionamento"] = hoje0(); mud.push("Data de Direcionamento: " + dataBR(c["Data de Direcionamento"], false)); }
        limpar("Iniciado em", "Pendente desde", "Horas pendente", "Encerrado em"); break;
      case "Em andamento":
        if (!c["Iniciado em"]) { c["Iniciado em"] = agora; mud.push("Iniciado em: " + dataBR(agora)); }
        c["Encerrado em"] = null; break;
      case "Pendente":
        if (c["Iniciado em"] && !c["Pendente desde"]) { c["Pendente desde"] = agora; mud.push("relógio pausado"); }
        c["Encerrado em"] = null; break;
      case "Concluído": case "Cancelado":
        if (!c["Encerrado em"]) { c["Encerrado em"] = agora; mud.push("Encerrado em: " + dataBR(agora)); }
        break;
    }
    c.Status = novo;
    return mud;
  }

  function tempoAtendimento(c) {
    const inicio = c["Iniciado em"] || c["Aberto em"];
    if (!inicio) return null;
    const fim = c["Encerrado em"] || new Date();
    let pausa = Number(c["Horas pendente"] || 0);
    if (c.Status === "Pendente" && c["Pendente desde"]) pausa += (Date.now() - c["Pendente desde"]) / 36e5;
    return Math.max(0, (fim - inicio) / 36e5 - pausa);
  }

  /* ===================== fonte: Excel (Office.js) ===================== */
  const FonteExcel = {
    async carregar() {
      return Excel.run(async (ctx) => {
        const lidos = {};
        for (const [k, nome] of [["ativos", CFG.tabelas.ativos], ["historico", CFG.tabelas.historico]]) {
          const t = ctx.workbook.tables.getItem(nome);
          lidos[k] = { h: t.getHeaderRowRange().load("values"), b: t.getDataBodyRange().load("values") };
        }
        const tc = ctx.workbook.tables.getItemOrNullObject(CFG.tabelas.categorias);
        await ctx.sync();
        let cat = null;
        if (!tc.isNullObject) { cat = tc.getDataBodyRange().load("values"); await ctx.sync(); }
        const bloco = (x) => ({ cols: x.h.values[0].map((v) => String(v || "").trim()), rows: x.b.values });
        const r = { ativos: bloco(lidos.ativos), historico: bloco(lidos.historico) };
        r.ativos.links = await FonteExcel.lerLinks(CFG.tabelas.ativos, r.ativos.cols);
        r.historico.links = await FonteExcel.lerLinks(CFG.tabelas.historico, r.historico.cols);
        return {
          ativos: r.ativos,
          historico: r.historico,
          categorias: cat ? cat.values.map((r) => String(r[0] || "").trim()).filter(Boolean) : []
        };
      });
    },

    /* Endereços dos hiperlinks da coluna "Link" (a célula mostra o nome do arquivo; o endereço fica por trás) */
    async lerLinks(tabela, cols) {
      if (!cols.includes("Link")) return [];
      try {
        return await Excel.run(async (ctx) => {
          const p = ctx.workbook.tables.getItem(tabela).columns.getItem("Link").getDataBodyRange().getCellProperties({ hyperlink: true });
          await ctx.sync();
          return p.value.map((l) => (l[0] && l[0].hyperlink && l[0].hyperlink.address) || "");
        });
      } catch (e) { return []; }
    },

    /* op = { origem, id, linha, demanda, alteracoes:{col:valor}, base:{col:valorCelulaOriginal}, statusNovo } */
    async salvar(op) {
      return Excel.run(async (ctx) => {
        const t = ctx.workbook.tables.getItem(CFG.tabelas[op.origem]);
        const h = t.getHeaderRowRange().load("values");
        const b = t.getDataBodyRange().load("values");
        await ctx.sync();
        const cols = h.values[0].map((v) => String(v || "").trim());
        const ci = (k) => cols.indexOf(k);
        if (ci("ID_Chamado") < 0) throw erro("estrutura", "A coluna ID_Chamado não foi encontrada.");

        // 1) localizar a linha pelo ID (a posição muda quando a macro arquiva chamados)
        let i = -1;
        if (op.id) i = b.values.findIndex((r) => String(r[ci("ID_Chamado")] || "").trim().toUpperCase() === op.id);
        else if (op.linha != null && b.values[op.linha] && String(b.values[op.linha][ci("Demanda")] || "").trim() === op.demanda) i = op.linha;
        if (i < 0) throw erro("sumiu", "Este chamado não está mais nesta aba (pode ter sido arquivado ou excluído).");

        const atual = linhaParaChamado(cols, b.values[i], op.origem, i);

        // 2) conflito: alguém mudou estes campos desde que a tela foi carregada?
        const conflitos = Object.keys(op.base || {}).filter((k) => ci(k) >= 0 && !mesmoValor(atual._raw[k], op.base[k]));
        if (conflitos.length) throw erro("conflito", "Outra pessoa alterou este chamado enquanto você editava.", { campos: conflitos });

        // 3) aplicar as alterações sobre os valores ATUAIS da planilha
        const novo = Object.assign({}, atual);
        Object.entries(op.alteracoes || {}).forEach(([k, v]) => { novo[k] = v; });
        let mud = [];
        if (op.statusNovo && op.statusNovo !== atual.Status) mud = mudarStatus(novo, op.statusNovo, new Date());

        // 4) gravar: campos derivados primeiro, Status por último
        //    (se a macro também estiver rodando, ela encontra as datas já preenchidas e não duplica nada)
        const candidatos = new Set(Object.keys(op.alteracoes || {}));
        if (novo.Status !== atual.Status) AUTO.forEach((k) => candidatos.add(k));
        candidatos.delete("Status"); candidatos.delete("ID_Chamado");
        const escritas = [];
        candidatos.forEach((k) => {
          const j = ci(k); if (j < 0) return;
          const v = paraCelula(k, novo[k]);
          if (!mesmoValor(v, atual._raw[k])) escritas.push([k, j, v]);
        });
        if (novo.Status !== atual.Status) escritas.push(["Status", ci("Status"), novo.Status]);

        // coluna Link: o texto aparece na célula e o endereço fica no hiperlink
        const alt = op.alteracoes || {};
        let linkOp = null;
        if (ci("Link") >= 0 && ("Link" in alt || "__url" in alt)) {
          const cel = b.getCell(i, ci("Link"));
          cel.load("hyperlink");
          await ctx.sync();
          const urlAtual = (cel.hyperlink && cel.hyperlink.address) || "";
          const url = "__url" in alt ? String(alt.__url || "").trim() : urlAtual;
          const texto = "Link" in alt ? String(alt.Link || "") : String(atual.Link || "");
          linkOp = { cel, url, texto, tirar: !url && !!urlAtual };
          if (url) { const k = escritas.findIndex((e) => e[0] === "Link"); if (k >= 0) escritas.splice(k, 1); }
        }
        if (linkOp && linkOp.url) linkOp.cel.hyperlink = { address: linkOp.url, textToDisplay: linkOp.texto || linkOp.url };
        if (linkOp && linkOp.tirar) linkOp.cel.clear(Excel.ClearApplyTo.hyperlinks);
        if (linkOp && (linkOp.url || linkOp.tirar) && !escritas.some((e) => e[0] === "Link")) escritas.push(["Link", -1, null]);

        escritas.forEach(([k, j, v]) => {
          if (j < 0) return;
          const cel = b.getCell(i, j);
          if (DATAS.includes(k) && v !== "") cel.numberFormat = [[SO_DATA.includes(k) ? "dd/mm/yyyy" : "dd/mm/yyyy hh:mm"]];
          cel.values = [[v]];
        });
        await ctx.sync();
        return { mud, campos: escritas.map((e) => e[0]) };
      });
    },

    /* Gera ID (e Aberto em / Status) para chamados digitados quando a macro não estava rodando */
    async gerarIDs() {
      return Excel.run(async (ctx) => {
        const tA = ctx.workbook.tables.getItem(CFG.tabelas.ativos);
        const tH = ctx.workbook.tables.getItem(CFG.tabelas.historico);
        const hA = tA.getHeaderRowRange().load("values"), bA = tA.getDataBodyRange().load("values");
        const hH = tH.getHeaderRowRange().load("values"), bH = tH.getDataBodyRange().load("values");
        const nome = ctx.workbook.names.getItemOrNullObject("UltimoID");
        nome.load("formula");
        await ctx.sync();
        const colsA = hA.values[0].map((v) => String(v || "").trim()), colsH = hH.values[0].map((v) => String(v || "").trim());
        const prefixo = new RegExp("^" + CFG.prefixoID + "0*(\\d+)$", "i");
        let maior = 0;
        const varrer = (vals, cols) => vals.forEach((r) => {
          const m = String(r[cols.indexOf("ID_Chamado")] || "").trim().match(prefixo);
          if (m) maior = Math.max(maior, +m[1]);
        });
        varrer(bA.values, colsA); varrer(bH.values, colsH);
        if (!nome.isNullObject) { const g = Number(String(nome.formula || "").replace(/[^\d]/g, "")); if (g > maior) maior = g; }
        const iId = colsA.indexOf("ID_Chamado"), iDem = colsA.indexOf("Demanda"), iAb = colsA.indexOf("Aberto em"), iSt = colsA.indexOf("Status");
        const gerados = [];
        bA.values.forEach((r, i) => {
          if (String(r[iDem] || "").trim() && !String(r[iId] || "").trim()) {
            maior += 1;
            const id = CFG.prefixoID + pad(maior, CFG.digitosID);
            bA.getCell(i, iId).values = [[id]];
            if (iAb >= 0 && (r[iAb] === "" || r[iAb] == null)) {
              const c = bA.getCell(i, iAb); c.numberFormat = [["dd/mm/yyyy hh:mm"]]; c.values = [[dataParaSerial(new Date())]];
            }
            if (iSt >= 0 && !String(r[iSt] || "").trim()) bA.getCell(i, iSt).values = [["Em aberto"]];
            gerados.push(id);
          }
        });
        if (gerados.length && !nome.isNullObject) nome.formula = "=" + maior;
        await ctx.sync();
        return { gerados };
      });
    },

    async assinarMudancas(aoMudar) {
      try {
        await Excel.run(async (ctx) => {
          [CFG.tabelas.ativos, CFG.tabelas.historico].forEach((n) => ctx.workbook.tables.getItem(n).onChanged.add(async (ev) => { aoMudar(ev && ev.source); }));
          await ctx.sync();
        });
        return true;
      } catch (e) { return false; }
    }
  };

  /* ===================== fonte: janela de tela cheia (conversa com o painel) ===================== */
  const Mensageiro = {
    pendentes: {}, seq: 0, partes: {},
    enviar(alvo, obj) {             // divide em pedaços (mensagens do Office têm limite de tamanho)
      const s = JSON.stringify(obj), n = 24000, id = Math.random().toString(36).slice(2), total = Math.ceil(s.length / n) || 1;
      for (let k = 0; k < total; k++) alvo(JSON.stringify({ p: id, k, total, d: s.slice(k * n, (k + 1) * n) }));
    },
    receber(texto, cb) {
      let m; try { m = JSON.parse(texto); } catch (e) { return; }
      if (!m || !m.p) return;
      const g = (this.partes[m.p] = this.partes[m.p] || []);
      g[m.k] = m.d;
      if (g.filter((x) => x != null).length === m.total) { delete this.partes[m.p]; cb(JSON.parse(g.join(""))); }
    }
  };
  const FonteDialogo = {
    chamar(acao, arg) {
      return new Promise((ok, falha) => {
        const id = ++Mensageiro.seq;
        Mensageiro.pendentes[id] = { ok, falha };
        Mensageiro.enviar((s) => Office.context.ui.messageParent(s), { t: "rpc", id, acao, arg });
      });
    },
    carregar() { return Promise.resolve(estado.bruto); },
    salvar(op) { return this.chamar("salvar", op); },
    gerarIDs() { return this.chamar("gerarIDs"); },
    assinarMudancas() { return Promise.resolve(true); }
  };
  let fonte = FonteExcel;

  /* ===================== estado ===================== */
  const estado = {
    usuario: null, viaLogin: false, bruto: null, dados: { colsA: [], ativos: [], historico: [], categorias: [] },
    vista: "kanban", quem: "meus", base: "ativos", ord: { col: "Aberto em", dir: -1 }, statusEstreito: "Em aberto",
    colunas: COLS_PADRAO.slice(), aberto: null, ultima: null, carregando: false, falha: null, limite: 300
  };
  const pref = {
    chave: () => "chamadosRIO:" + semAcento(estado.usuario || "anon"),
    ler() { try { const p = JSON.parse(localStorage.getItem(this.chave()) || "{}"); ["vista", "quem", "base", "ord", "colunas"].forEach((k) => { if (p[k]) estado[k] = p[k]; }); } catch (e) { /* sem armazenamento */ } },
    gravar() { try { const { vista, quem, base, ord, colunas } = estado; localStorage.setItem(this.chave(), JSON.stringify({ vista, quem, base, ord, colunas })); } catch (e) { /* sem armazenamento */ } }
  };

  /* ===================== carga e sincronização ===================== */
  let agendado = null;
  function agendarRecarga(ms = 700) { clearTimeout(agendado); agendado = setTimeout(recarregar, ms); }

  async function recarregar() {
    if (estado.carregando) { agendarRecarga(800); return; }
    estado.carregando = true; marcarSync("trab", "Atualizando…");
    try {
      if (!DIALOGO) estado.bruto = await fonte.carregar();
      aplicarBruto();
      estado.falha = null;
      if (!DIALOGO) enviarParaDialogo();
    } catch (e) {
      estado.falha = e; marcarSync("erro", "Sem conexão com a planilha");
      renderFaixas();
    } finally { estado.carregando = false; }
  }
  function aplicarBruto() {
    estado.dados = montarDados(estado.bruto);
    estado.ultima = new Date();
    marcarSync("", "Sincronizado " + pad(estado.ultima.getHours(), 2) + ":" + pad(estado.ultima.getMinutes(), 2));
    render();
    verificarGavetaAberta();
  }
  function marcarSync(cls, txt) { const s = $("#sync"); s.className = "sync " + cls; $("#syncTxt").textContent = txt; }

  /* ===================== identificação ===================== */
  // Analistas: os do config.js; se a lista estiver vazia, os nomes da coluna "Responsável" da planilha.
  function analistas() {
    if (CFG.analistas && CFG.analistas.length) return CFG.analistas;
    const vistos = new Map();
    estado.dados.ativos.concat(estado.dados.historico).forEach((c) => {
      const n = (c["Responsável"] || "").trim();
      if (n && !vistos.has(semAcento(n))) vistos.set(semAcento(n), { nome: n, email: "" });
    });
    return [...vistos.values()].sort((a, b) => a.nome.localeCompare(b.nome, "pt-BR"));
  }
  function decodificarToken(tk) {
    const p = tk.split(".")[1].replace(/-/g, "+").replace(/_/g, "/");
    return JSON.parse(decodeURIComponent(escape(atob(p + "===".slice((p.length + 3) % 4)))));
  }
  async function identificar() {
    try {
      if (!Office.auth || !Office.auth.getAccessToken) throw new Error("sem SSO");
      const tk = await Office.auth.getAccessToken({ allowSignInPrompt: true, allowConsentPrompt: true });
      const c = decodificarToken(tk);
      const email = semAcento(c.preferred_username || c.upn || c.email || "");
      const a = analistas().find((x) => x.email && semAcento(x.email) === email);
      return a ? { nome: a.nome, viaLogin: true } : { negado: email || "conta desconhecida" };
    } catch (e) { return null; }
  }
  function telaEntrada(html) { $("#entradaConteudo").innerHTML = html; $("#telaEntrada").classList.remove("oculto"); }
  function telaEscolha() {
    const ativos = estado.dados.ativos;
    telaEntrada(`<h1>Gestão de Chamados</h1><p>Expansão RIO · quem está usando?</p>
      <div class="perfis">${analistas().map((a) => {
        const n = ativos.filter((c) => semAcento(c["Responsável"]) === semAcento(a.nome) && !FECHADOS.includes(c.Status)).length;
        return `<button data-a="${esc(a.nome)}"><div class="av g">${iniciais(a.nome)}</div><b>${esc(a.nome)}</b><small>${n} chamado${n === 1 ? "" : "s"} em aberto</small></button>`;
      }).join("")}</div>`);
    $("#entradaConteudo .perfis").onclick = (e) => {
      const b = e.target.closest("button"); if (!b) return;
      try { localStorage.setItem("chamadosRIO:ultimo", b.dataset.a); } catch (x) { /* ok */ }
      entrar(b.dataset.a, false);
    };
  }
  function entrar(nome, viaLogin) {
    estado.usuario = nome; estado.viaLogin = viaLogin;
    pref.ler();
    $("#avTopo").textContent = iniciais(nome); $("#nomeTopo").textContent = nome;
    $("#btnPerfil").title = viaLogin ? nome + " (reconhecido pelo login Microsoft)" : nome + " · clique para trocar";
    $("#telaEntrada").classList.add("oculto"); $("#app").classList.remove("oculto");
    render();
  }

  /* ===================== renderização ===================== */
  function listaStatus() {
    const extras = new Set();
    estado.dados.ativos.forEach((c) => { if (c.Status && !CFG.status.includes(c.Status)) extras.add(c.Status); });
    return CFG.status.concat([...extras]);
  }
  const ehMeu = (c) => semAcento(c["Responsável"]) === semAcento(estado.usuario);
  const textoBusca = (c) => semAcento(Object.keys(c).filter((k) => k[0] !== "_").map((k) => c[k] instanceof Date ? dataBR(c[k]) : c[k]).join(" "));

  function render() {
    if (!estado.usuario) return;
    $("#vKanban").style.display = estado.vista === "kanban" ? "flex" : "none";
    $("#vTabela").style.display = estado.vista === "tabela" ? "flex" : "none";
    document.querySelectorAll("#abas button").forEach((b) => b.classList.toggle("ativo", b.dataset.v === estado.vista));
    marcarSeg("#segQuem", "q", estado.quem); marcarSeg("#segBase", "b", estado.base);
    renderFaixas();
    if (estado.vista === "kanban") renderKanban(); else renderTabela();
  }
  function marcarSeg(sel, attr, val) { document.querySelectorAll(sel + " button").forEach((b) => b.classList.toggle("ativo", b.dataset[attr] === val)); }

  function renderFaixas() {
    const semId = estado.dados.ativos.filter((c) => !c.ID_Chamado);
    let h = "";
    if (estado.falha) h += `<div class="faixa erro"><span><b>Não foi possível ler a planilha.</b> ${esc(estado.falha.message || "")}</span><span class="esp"></span><button class="btn r" data-acao="recarregar">Tentar de novo</button></div>`;
    if (semId.length) h += `<div class="faixa"><span><b>${semId.length} chamado${semId.length > 1 ? "s" : ""} sem ID</b> (provavelmente aberto${semId.length > 1 ? "s" : ""} pela planilha no navegador, onde as macros não rodam).</span><span class="esp"></span><button class="btn r" data-acao="gerarIDs">Gerar ID${semId.length > 1 ? "s" : ""}</button></div>`;
    $("#faixas").innerHTML = h;
  }
  $("#faixas").addEventListener("click", async (e) => {
    const b = e.target.closest("[data-acao]"); if (!b) return;
    if (b.dataset.acao === "recarregar") return recarregar();
    if (b.dataset.acao === "gerarIDs") {
      b.disabled = true;
      try { const r = await fonte.gerarIDs(); avisar(r.gerados.length + " ID(s) gerado(s) na planilha", r.gerados.join(", ")); }
      catch (x) { avisar("Não foi possível gerar os IDs", x.message, true); }
      recarregar();
    }
  });

  const ICO = {
    pin: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 21s-7-6.2-7-11a7 7 0 0 1 14 0c0 4.8-7 11-7 11z"/><circle cx="12" cy="10" r="2.5"/></svg>',
    rel: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></svg>',
    clip: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="m21 11-8.5 8.5a5 5 0 0 1-7-7L14 4a3.5 3.5 0 0 1 5 5l-8.5 8.5a2 2 0 0 1-3-3L15 7"/></svg>',
    nota: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M4 5h16v11H8l-4 4z"/></svg>'
  };

  function filtradosKanban() {
    const q = semAcento($("#buscaK").value);
    return estado.dados.ativos.filter((c) => (estado.quem === "todos" || ehMeu(c)) && (!q || textoBusca(c).includes(q)));
  }
  function cardHTML(c) {
    const d = diasDesde(c["Aberto em"]), pz = c.Prazo, fechado = FECHADOS.includes(c.Status);
    const venc = pz && !fechado && pz < hoje0();
    const sup = c["Superintendência"] && !/^n\/?a$/i.test(c["Superintendência"]) ? c["Superintendência"] : "";
    return `<div class="card ${c.Status === "Cancelado" ? "cancel" : ""} ${c.ID_Chamado ? "" : "semid"}" ${c.ID_Chamado ? 'draggable="true"' : ""} data-chave="${esc(c._chave)}">
      <div class="l1">${c.ID_Chamado ? `<span class="id">${esc(c.ID_Chamado)}</span>` : `<span class="tag alerta">Sem ID</span>`}${c.Categoria ? `<span class="tag" title="${esc(c.Categoria)}">${esc(c.Categoria)}</span>` : ""}</div>
      <div class="dem">${esc(c.Demanda)}</div>
      <div class="meta">
        ${sup ? `<span>${ICO.pin}${esc(sup)}</span>` : ""}
        ${d != null ? `<span title="Aberto em ${dataBR(c["Aberto em"])}">${ICO.rel}${d === 0 ? "hoje" : d + "d"}</span>` : ""}
        ${c.Link || c._url ? (linksDoChamado(c).length ? `<a class="link-ext clip" data-url="${esc(linksDoChamado(c)[0].url)}" href="${esc(linksDoChamado(c)[0].url)}" title="Abrir: ${esc(linksDoChamado(c)[0].rotulo)}">${ICO.clip}</a>` : `<span title="Possui anexo">${ICO.clip}</span>`) : ""}
        ${c["Observações"] ? `<span title="Possui observações">${ICO.nota}</span>` : ""}
        ${pz ? `<span class="prazo ${venc ? "venc" : ""}">${venc ? "Vencido " : "Prazo "}${dataBR(pz, false).slice(0, 5)}</span>` : ""}
        ${estado.quem === "todos" ? `<div class="av ${c["Responsável"] ? "" : "sem"}" title="${esc(c["Responsável"] || "Sem responsável")}">${c["Responsável"] ? iniciais(c["Responsável"]) : "–"}</div>` : ""}
      </div></div>`;
  }
  function renderKanban() {
    const lst = filtradosKanban(), sts = listaStatus();
    if (!sts.includes(estado.statusEstreito)) estado.statusEstreito = sts[0];
    $("#tituloK").textContent = estado.quem === "meus" ? "Meus chamados" : "Chamados da equipe";
    $("#contK").textContent = lst.length + " chamado" + (lst.length === 1 ? "" : "s") + " na base ativa";
    const porStatus = (s) => lst.filter((c) => c.Status === s).sort((a, b) => (b["Aberto em"] || 0) - (a["Aberto em"] || 0));
    $("#kanban").innerHTML = sts.map((s) => {
      const cs = porStatus(s);
      return `<div class="coluna ${s === estado.statusEstreito ? "visivel" : ""}" data-s="${esc(s)}">
        <header><span class="ponto ${marcador(s)}"></span>${esc(s)}<span class="n">${cs.length}</span></header>
        <div class="lista">${cs.map(cardHTML).join("") || `<div class="vazio">Arraste um card para cá</div>`}</div></div>`;
    }).join("");
    $("#statusAbas").innerHTML = sts.map((s) => `<button class="${s === estado.statusEstreito ? "ativo" : ""}" data-s="${esc(s)}"><span class="ponto ${marcador(s)}"></span>${esc(s)} <b>${porStatus(s).length}</b></button>`).join("");
  }

  /* --- tabela --- */
  function todasColunas() { return ["Status", "ID_Chamado"].concat(estado.dados.colsA.filter((k) => k !== "Status" && k !== "ID_Chamado")); }
  function filtradosTabela() {
    const q = semAcento($("#buscaT").value), fs = $("#fStatus").value, fr = $("#fResp").value;
    let l = estado.base === "ativos" ? estado.dados.ativos : estado.base === "historico" ? estado.dados.historico : estado.dados.ativos.concat(estado.dados.historico);
    l = l.filter((c) => (!q || textoBusca(c).includes(q)) && (!fs || c.Status === fs) &&
      (!fr || (fr === "__sem" ? !c["Responsável"] : semAcento(c["Responsável"]) === semAcento(fr))));
    const { col, dir } = estado.ord, sts = listaStatus();
    const chave = (c) => {
      const v = c[col];
      if (col === "Status") return sts.indexOf(v);
      if (col === "ID_Chamado") return c._num || null;
      if (v instanceof Date) return v.getTime();
      return v === "" || v == null ? null : (typeof v === "number" ? v : semAcento(v));
    };
    return l.slice().sort((a, b) => {
      const x = chave(a), y = chave(b);
      if (x == null && y == null) return 0; if (x == null) return 1; if (y == null) return -1;
      return (x > y ? 1 : x < y ? -1 : 0) * dir;
    });
  }
  function celula(c, k) {
    const v = c[k];
    if (k === "Status") return `<span class="pill"><span class="ponto ${marcador(v)}"></span>${esc(v || "—")}</span>`;
    if (k === "ID_Chamado") return v ? `<span class="id">${esc(v)}</span>` : `<span class="tag alerta">Sem ID</span>`;
    if (k === "Responsável") return v ? `<div class="resp"><div class="av">${iniciais(v)}</div>${esc(v)}</div>` : `<span class="mutado">—</span>`;
    if (v instanceof Date) return dataBR(v, !SO_DATA.includes(k));
    if (k === "Horas pendente") return v ? fmtH(v) : "—";
    if (k === "Link") { const ls = linksDoChamado(c); if (ls.length) return `<div class="links">${ls.map(chipLink).join("")}</div>`; }
    if (LONGAS.includes(k)) return `<div>${esc(v || "—")}</div>`;
    return v ? esc(v) : `<span class="mutado">—</span>`;
  }
  function renderTabela() {
    const fs = $("#fStatus").value, fr = $("#fResp").value;
    $("#fStatus").innerHTML = `<option value="">Todos os status</option>` + listaStatus().map((s) => `<option ${s === fs ? "selected" : ""}>${esc(s)}</option>`).join("");
    $("#fResp").innerHTML = `<option value="">Todos os responsáveis</option>` + analistas().map((a) => `<option ${a.nome === fr ? "selected" : ""}>${esc(a.nome)}</option>`).join("") + `<option value="__sem" ${fr === "__sem" ? "selected" : ""}>Sem responsável</option>`;
    const cols = estado.colunas.filter((k) => todasColunas().includes(k));
    const l = filtradosTabela(), mostrar = l.slice(0, estado.limite);
    $("#contT").textContent = l.length + " chamado" + (l.length === 1 ? "" : "s");
    $("#cabT").innerHTML = cols.map((k) => `<th data-k="${esc(k)}" class="${estado.ord.col === k ? "ord" : ""}">${esc(k === "ID_Chamado" ? "ID" : k)}<span class="seta">${estado.ord.col === k ? (estado.ord.dir > 0 ? "↑" : "↓") : "↕"}</span></th>`).join("");
    $("#corpoT").innerHTML = mostrar.map((c) => `<tr data-chave="${esc(c._chave)}" data-origem="${c._origem}">${cols.map((k) => `<td class="${LONGAS.includes(k) ? "longo" : "curto"}">${celula(c, k)}</td>`).join("")}</tr>`).join("") +
      (l.length > mostrar.length ? `<tr><td colspan="${cols.length}" class="mais"><button class="btn s" data-acao="mais">Mostrar mais ${Math.min(300, l.length - mostrar.length)} de ${l.length - mostrar.length}</button></td></tr>` : "");
    $("#listaT").innerHTML = mostrar.map((c) => `<div class="mini" data-chave="${esc(c._chave)}" data-origem="${c._origem}"><div class="l1">${celula(c, "ID_Chamado")}${celula(c, "Status")}</div><div class="d">${esc(c.Demanda)}</div></div>`).join("") +
      (l.length > mostrar.length ? `<div class="mais"><button class="btn s" data-acao="mais">Mostrar mais</button></div>` : "");
    $("#painelColunas").innerHTML = todasColunas().map((k) => `<label><input type="checkbox" value="${esc(k)}" ${cols.includes(k) ? "checked" : ""}>${esc(k === "ID_Chamado" ? "ID" : k)}</label>`).join("");
  }

  /* ===================== gaveta de detalhes ===================== */
  const acharChamado = (chave, origem) => (origem === "historico" ? estado.dados.historico : origem === "ativos" ? estado.dados.ativos : estado.dados.ativos.concat(estado.dados.historico)).find((c) => c._chave === chave);

  function abrir(chave, origem) {
    const c = acharChamado(chave, origem); if (!c) return;
    estado.aberto = { chave, origem: c._origem, base: Object.assign({}, c._raw), aviso: null };
    desenharGaveta(c);
    $("#veu").classList.add("on"); $("#gaveta").classList.add("on");
  }
  function desenharGaveta(c, aviso) {
    const ativo = c._origem === "ativos", semId = !c.ID_Chamado;
    const t = tempoAtendimento(c);
    const tem = (k) => estado.dados.colsA.includes(k);
    const opt = (lst, v, vazio) => (vazio != null ? `<option value="">${vazio}</option>` : "") + lst.map((x) => `<option ${x === v ? "selected" : ""}>${esc(x)}</option>`).join("");
    const cats = [...new Set(estado.dados.categorias.concat(c.Categoria ? [c.Categoria] : []))];
    const resp = [...new Set(analistas().map((a) => a.nome).concat(c["Responsável"] ? [c["Responsável"]] : []))];
    const sups = [...new Set(estado.dados.ativos.concat(estado.dados.historico).map((x) => x["Superintendência"]).filter(Boolean))].sort();
    const bloq = semId ? "disabled" : "";
    const inp = (k, l2, tipo = "text", extra = "") => tem(k) ? `<div class="campo ${l2 ? "l2" : ""}"><label>${esc(k)}</label><input data-k="${esc(k)}" type="${tipo}" value="${esc(tipo === "date" ? isoData(c[k]) : c[k] || "")}" ${bloq} ${extra}></div>` : "";
    const txt = (k, rows, ph = "") => tem(k) ? `<div class="campo l2"><label>${esc(k)}</label><textarea data-k="${esc(k)}" rows="${rows}" placeholder="${ph}" ${bloq}>${esc(c[k] || "")}</textarea></div>` : "";
    const ro = (k, comHora = true) => tem(k) ? `<div class="campo"><label>${esc(k)}<span class="auto">automático</span></label><div class="ro">${dataBR(c[k], comHora)}</div></div>` : "";
    const saida = ativo && FECHADOS.includes(c.Status) && c["Encerrado em"] ? new Date(c["Encerrado em"].getTime() + CFG.diasArquivamento * 864e5) : null;
    const links = linksDoChamado(c);

    $("#gaveta").innerHTML = `
    <div class="g-topo">
      <div class="l1">${c.ID_Chamado ? `<span class="id">${esc(c.ID_Chamado)}</span>` : `<span class="tag alerta">Sem ID</span>`}
        <span class="pill"><span class="ponto ${marcador(c.Status)}"></span>${esc(c.Status || "—")}</span>
        ${!ativo ? '<span class="tag">Histórico</span>' : ""}
        <button class="fechar" data-acao="fechar" title="Fechar">✕</button></div>
      <h3>${esc(c.Demanda || "(sem demanda)")}</h3>
      ${aviso ? `<div class="g-aviso ${aviso.erro ? "erro" : ""}">${aviso.html}</div>` : ""}
      ${semId ? `<div class="g-aviso">Gere o ID deste chamado (faixa no topo da tela) para poder editá-lo.</div>` : ""}
    </div>
    <div class="g-corpo">
      <div class="grupo"><h4>Atendimento</h4><div class="campos">
        <div class="campo"><label>Status</label><select data-k="Status" ${ativo && !semId ? "" : "disabled"}>${opt(listaStatus(), c.Status)}</select></div>
        ${tem("Responsável") ? `<div class="campo"><label>Responsável</label><select data-k="Responsável" ${bloq}>${opt(resp, c["Responsável"], "Sem responsável")}</select></div>` : ""}
        ${tem("Categoria") ? `<div class="campo"><label>Categoria</label><select data-k="Categoria" ${bloq}>${opt(cats, c.Categoria, "—")}</select></div>` : ""}
        ${inp("Prazo", false, "date")}
      </div></div>
      <div class="grupo"><h4>Tempo</h4>
        <div class="tempo">
          <div class="dest"><small>Tempo de atendimento</small><b>${fmtH(t)}</b></div>
          <div><small>Em pendência</small><b>${fmtH(Number(c["Horas pendente"] || 0) + (c.Status === "Pendente" && c["Pendente desde"] ? (Date.now() - c["Pendente desde"]) / 36e5 : 0))}</b></div>
          <div><small>${saida ? "Vai para o histórico" : "Aberto há"}</small><b>${saida ? dataBR(saida, false).slice(0, 5) : (diasDesde(c["Aberto em"]) ?? "—") + "d"}</b></div>
        </div>
        <div class="campos">${ro("Aberto em")}${ro("Data de Direcionamento", false)}${ro("Iniciado em")}${ro("Encerrado em")}${c["Pendente desde"] ? ro("Pendente desde") : ""}</div>
      </div>
      <div class="grupo"><h4>Local e equipamento</h4><div class="campos">
        ${inp("Projeto")}
        ${tem("Superintendência") ? `<div class="campo"><label>Superintendência</label><input data-k="Superintendência" list="lSup" value="${esc(c["Superintendência"] || "")}" ${bloq}><datalist id="lSup">${sups.map((s) => `<option value="${esc(s)}">`).join("")}</datalist></div>` : ""}
        ${inp("Equipamento", true)}${inp("Tag Infra", true)}${inp("Nome do ponto / Nome da tela", true)}
      </div></div>
      <div class="grupo"><h4>Solicitação</h4><div class="campos">
        ${inp("Solicitante", true)}
        ${txt("Demanda", 4)}
        ${tem("Link") ? `<div class="campo l2"><label>Link / anexos</label>${links.length ? `<div class="links">${links.map(chipLink).join("")}</div>` : ""}<textarea data-k="Link" rows="2" placeholder="Nome do arquivo ou descrição" ${bloq}>${esc(c.Link || "")}</textarea></div>
        <div class="campo l2"><label>Endereço do link (URL)</label><input data-k="__url" type="url" placeholder="https://…" value="${esc(c._url || "")}" ${bloq}></div>` : ""}
        ${txt("Observações", 3, "Anotações do atendimento")}
        ${estado.dados.colsA.filter((k) => !["ID_Chamado", "Status", "Responsável", "Categoria", "Prazo", "Projeto", "Superintendência", "Equipamento", "Tag Infra", "Nome do ponto / Nome da tela", "Solicitante", "Demanda", "Link", "Observações", "Horas pendente"].concat(DATAS).includes(k)).map((k) => inp(k, true)).join("")}
      </div></div>
    </div>
    <div class="g-rodape"><small>Campos <b>automáticos</b> seguem as regras de status da planilha.</small>
      <button class="btn s" data-acao="fechar">Fechar</button><button class="btn p" data-acao="salvar" ${semId ? "disabled" : ""}>Salvar</button></div>`;
  }
  const isoData = (d) => d ? `${d.getFullYear()}-${pad(d.getMonth() + 1, 2)}-${pad(d.getDate(), 2)}` : "";
  function fechar() { $("#veu").classList.remove("on"); $("#gaveta").classList.remove("on"); estado.aberto = null; }

  function coletarAlteracoes(c) {
    const alt = {}, base = {};
    let statusNovo = null;
    document.querySelectorAll("#gaveta [data-k]").forEach((el) => {
      const k = el.dataset.k; if (el.disabled) return;
      let v = el.value;
      if (k === "Status") { if (v !== c.Status) { statusNovo = v; base.Status = estado.aberto.base.Status; } return; }
      if (el.type === "date") v = v ? new Date(+v.slice(0, 4), +v.slice(5, 7) - 1, +v.slice(8, 10)) : null;
      else v = v.replace(/\r/g, "").trim();
      const antes = k === "__url" ? (c._url || "") : DATAS.includes(k) ? (c[k] ? isoData(c[k]) : "") : (c[k] || "");
      const depois = DATAS.includes(k) ? (v ? isoData(v) : "") : v;
      if (antes !== depois) { alt[k] = v; if (k !== "__url") base[k] = estado.aberto.base[k]; }
    });
    return { alt, base, statusNovo };
  }

  async function salvarGaveta() {
    const c = acharChamado(estado.aberto.chave, estado.aberto.origem);
    if (!c) return;
    const { alt, base, statusNovo } = coletarAlteracoes(c);
    if (!Object.keys(alt).length && !statusNovo) { avisar("Nenhuma alteração para salvar"); return; }
    const btn = $('#gaveta [data-acao="salvar"]'); btn.disabled = true; btn.textContent = "Salvando…";
    try {
      const r = await fonte.salvar({ origem: c._origem, id: c.ID_Chamado, linha: c._idx, demanda: c.Demanda, alteracoes: alt, base, statusNovo });
      fechar();
      avisar(`${c.ID_Chamado}: ${r.campos.length} campo(s) gravado(s) na planilha`, r.campos.map((x) => (x === "Link" && "__url" in alt ? "Link (endereço)" : x)).join(", ") + (r.mud.length ? " · " + r.mud.join(" · ") : ""));
      await recarregar();
    } catch (e) {
      btn.disabled = false; btn.textContent = "Salvar";
      if (e.tipo === "conflito") {
        await recarregar();
        const novo = acharChamado(estado.aberto.chave, estado.aberto.origem);
        estado.aberto.base = Object.assign({}, novo ? novo._raw : {});
        mostrarAvisoGaveta(`<b>Outra pessoa alterou ${esc(e.campos.join(", "))} enquanto você editava.</b> Nada foi gravado. Os valores atuais da planilha foram carregados; refaça sua alteração e salve de novo.`, true, novo);
      } else {
        mostrarAvisoGaveta(`<b>Não foi possível salvar.</b> ${esc(e.message || e)}`, true);
      }
    }
  }
  function mostrarAvisoGaveta(html, erro, c) {
    const atual = c || acharChamado(estado.aberto.chave, estado.aberto.origem);
    if (atual) desenharGaveta(atual, { html, erro });
  }
  function verificarGavetaAberta() {
    if (!estado.aberto) return;
    const c = acharChamado(estado.aberto.chave, estado.aberto.origem);
    if (!c) {
      const h = acharChamado(estado.aberto.chave, "historico");
      if (h && estado.aberto.origem === "ativos") { estado.aberto.origem = "historico"; estado.aberto.base = Object.assign({}, h._raw); mostrarAvisoGaveta("Este chamado acabou de ser <b>arquivado no histórico</b>.", false, h); }
      else mostrarAvisoGaveta("Este chamado <b>não está mais na planilha</b> (foi excluído ou movido).", true);
      return;
    }
    const mudou = Object.keys(estado.aberto.base).some((k) => !mesmoValor(estado.aberto.base[k], c._raw[k]));
    if (mudou && !estado.aberto.avisado) {
      estado.aberto.avisado = true;
      const el = document.createElement("div");
      el.className = "g-aviso";
      el.innerHTML = `<b>Este chamado foi alterado na planilha por outra pessoa.</b><br><button class="btn s" data-acao="recarregarGaveta">Ver valores atuais</button>`;
      $("#gaveta .g-topo").appendChild(el);
    }
  }
  $("#gaveta").addEventListener("click", (e) => {
    const b = e.target.closest("[data-acao]"); if (!b) return;
    if (b.dataset.acao === "fechar") fechar();
    if (b.dataset.acao === "salvar") salvarGaveta();
    if (b.dataset.acao === "recarregarGaveta") abrir(estado.aberto.chave, estado.aberto.origem);
  });
  $("#gaveta").addEventListener("input", (e) => {
    const el = e.target.closest("[data-k]"); if (el) el.classList.add("mudou");
  });
  $("#veu").onclick = fechar;
  document.addEventListener("keydown", (e) => { if (e.key === "Escape") { fechar(); $("#painelColunas").classList.add("oculto"); } });

  /* ===================== arrastar e soltar ===================== */
  let arrastado = null;
  document.addEventListener("dragstart", (e) => {
    const c = e.target.closest && e.target.closest(".card[draggable]"); if (!c) return;
    arrastado = c.dataset.chave; c.classList.add("arrastando");
    e.dataTransfer.effectAllowed = "move"; e.dataTransfer.setData("text/plain", arrastado);
  });
  document.addEventListener("dragend", () => { document.querySelectorAll(".arrastando,.alvo").forEach((x) => x.classList.remove("arrastando", "alvo")); });
  document.addEventListener("dragover", (e) => {
    const z = e.target.closest && e.target.closest(".coluna,.statusabas button"); if (!z || !arrastado) return;
    e.preventDefault();
    document.querySelectorAll(".alvo").forEach((x) => { if (x !== z) x.classList.remove("alvo"); });
    z.classList.add("alvo");
  });
  document.addEventListener("drop", async (e) => {
    const z = e.target.closest && e.target.closest(".coluna,.statusabas button"); if (!z || !arrastado) return;
    e.preventDefault();
    const chave = arrastado; arrastado = null;
    document.querySelectorAll(".alvo,.arrastando").forEach((x) => x.classList.remove("alvo", "arrastando"));
    const c = acharChamado(chave, "ativos"), novo = z.dataset.s;
    if (!c || c.Status === novo) return;
    await moverCard(c, novo);
  });
  async function moverCard(c, novo) {
    const ant = c.Status;
    // atualização otimista na tela; a planilha é a palavra final
    c.Status = novo; render(); marcarSync("trab", "Gravando na planilha…");
    try {
      const r = await fonte.salvar({ origem: "ativos", id: c.ID_Chamado, alteracoes: {}, base: { Status: c._raw.Status }, statusNovo: novo });
      avisar(`${c.ID_Chamado}: ${ant} → ${novo}`, r.mud.length ? r.mud.join(" · ") : "Status gravado na planilha");
      await recarregar();
      const el = document.querySelector(`.card[data-chave="${CSS.escape(c._chave)}"]`); if (el) el.classList.add("recem");
    } catch (e) {
      c.Status = ant;
      await recarregar();
      avisar(e.tipo === "conflito" ? `${c.ID_Chamado} foi alterado por outra pessoa` : `Não foi possível mover ${c.ID_Chamado}`,
             e.tipo === "conflito" ? "Nada foi gravado. A tela foi atualizada com o status atual da planilha." : (e.message || ""), true);
    }
  }

  /* ===================== links ===================== */
  function abrirLink(url) {
    try {
      if (window.Office && Office.context && Office.context.ui && Office.context.ui.openBrowserWindow) { Office.context.ui.openBrowserWindow(url); return; }
    } catch (e) { /* usa o fallback */ }
    window.open(url, "_blank", "noopener");
  }
  const ehUrl = (u) => /^(https?:\/\/|mailto:)/i.test(String(u || "").trim());
  function linksDoChamado(c) {
    const lista = [];
    if (ehUrl(c._url)) lista.push({ url: c._url, rotulo: (c.Link || "").split(/\n/)[0].trim() || c._url });
    (String(c.Link || "").match(/https?:\/\/[^\s<]+/g) || []).forEach((u) => { if (!lista.some((l) => l.url === u)) lista.push({ url: u, rotulo: u }); });
    return lista;
  }
  const curto = (t, n = 60) => (t.length > n ? t.slice(0, n - 1) + "…" : t);
  const chipLink = (l) => `<a class="link-ext" href="${esc(l.url)}" data-url="${esc(l.url)}" title="${esc(l.url)}">↗ ${esc(curto(l.rotulo))}</a>`;
  document.addEventListener("click", (e) => {
    const a = e.target.closest && e.target.closest(".link-ext"); if (!a) return;
    e.preventDefault(); e.stopPropagation(); abrirLink(a.dataset.url);
  }, true);

  /* ===================== avisos ===================== */
  function avisar(t, sub, ehErro) {
    $("#toastTxt").innerHTML = esc(t) + (sub ? `<small>${esc(sub)}</small>` : "");
    $("#toastIco").textContent = ehErro ? "!" : "✓";
    const el = $("#toast"); el.classList.toggle("erro", !!ehErro); el.classList.add("on");
    clearTimeout(avisar.t); avisar.t = setTimeout(() => el.classList.remove("on"), ehErro ? 6500 : 3800);
  }

  /* ===================== eventos da interface ===================== */
  $("#abas").onclick = (e) => { const b = e.target.closest("button"); if (!b) return; estado.vista = b.dataset.v; pref.gravar(); render(); };
  $("#segQuem").onclick = (e) => { const b = e.target.closest("button"); if (!b) return; estado.quem = b.dataset.q; pref.gravar(); render(); };
  $("#segBase").onclick = (e) => { const b = e.target.closest("button"); if (!b) return; estado.base = b.dataset.b; estado.limite = 300; pref.gravar(); render(); };
  $("#buscaK").oninput = renderKanban;
  ["#buscaT", "#fStatus", "#fResp"].forEach((s) => { $(s).oninput = () => { estado.limite = 300; renderTabela(); }; });
  $("#kanban").addEventListener("click", (e) => { const c = e.target.closest(".card"); if (c) abrir(c.dataset.chave, "ativos"); });
  $("#statusAbas").addEventListener("click", (e) => { const b = e.target.closest("button"); if (!b) return; estado.statusEstreito = b.dataset.s; renderKanban(); });
  $("#cabT").onclick = (e) => {
    const th = e.target.closest("th"); if (!th) return; const k = th.dataset.k;
    estado.ord = estado.ord.col === k ? { col: k, dir: -estado.ord.dir } : { col: k, dir: 1 }; pref.gravar(); renderTabela();
  };
  $("#tabwrap").addEventListener("click", (e) => {
    if (e.target.closest('[data-acao="mais"]')) { estado.limite += 300; renderTabela(); return; }
    const r = e.target.closest("[data-chave]"); if (r) abrir(r.dataset.chave, r.dataset.origem);
  });
  $("#btnColunas").onclick = () => $("#painelColunas").classList.toggle("oculto");
  $("#painelColunas").addEventListener("change", () => {
    const marcadas = [...document.querySelectorAll("#painelColunas input:checked")].map((i) => i.value);
    estado.colunas = todasColunas().filter((k) => marcadas.includes(k)); pref.gravar(); renderTabela();
  });
  document.addEventListener("click", (e) => { if (!e.target.closest(".colmenu")) $("#painelColunas").classList.add("oculto"); });
  $("#btnAtualizar").onclick = () => (DIALOGO ? FonteDialogo.chamar("recarregar") : recarregar());
  $("#btnPerfil").onclick = () => { if (!estado.viaLogin && !DIALOGO && !CFG.exigirLogin) telaEscolha(); };

  /* layout: painel estreito (lateral do Excel) x tela larga */
  function ajustarLargura() { document.body.classList.toggle("estreito", window.innerWidth < 760); }
  window.addEventListener("resize", () => { ajustarLargura(); });
  ajustarLargura();

  /* ===================== janela de tela cheia ===================== */
  let dialogo = null;
  function enviarParaDialogo() {
    if (!dialogo) return;
    try { Mensageiro.enviar((s) => dialogo.messageChild(s), { t: "dados", bruto: estado.bruto, usuario: estado.usuario, viaLogin: estado.viaLogin }); }
    catch (e) { /* janela fechada */ }
  }
  function abrirTelaCheia() {
    const url = location.origin + location.pathname + "?dialogo=1";
    Office.context.ui.displayDialogAsync(url, { height: 100, width: 100, displayInIframe: true }, (r) => {
      if (r.status !== Office.AsyncResultStatus.Succeeded) { avisar("Não foi possível abrir a tela cheia", r.error && r.error.message, true); return; }
      dialogo = r.value;
      dialogo.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => Mensageiro.receber(arg.message, async (m) => {
        if (m.t === "pronto") enviarParaDialogo();
        if (m.t === "rpc") {
          let resp;
          try {
            if (m.acao === "recarregar") { await recarregar(); resp = { ok: true, res: {} }; }
            else resp = { ok: true, res: await FonteExcel[m.acao](m.arg) };
          } catch (e) { resp = { ok: false, erro: { message: e.message, tipo: e.tipo, campos: e.campos } }; }
          Mensageiro.enviar((s) => dialogo.messageChild(s), Object.assign({ t: "rpc-resp", id: m.id }, resp));
          if (m.acao !== "recarregar") recarregar();
        }
      }));
      dialogo.addEventHandler(Office.EventType.DialogEventReceived, () => { dialogo = null; recarregar(); });
    });
  }
  $("#btnTelaCheia").onclick = abrirTelaCheia;

  function iniciarDialogo() {
    fonte = FonteDialogo;
    Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, (arg) => Mensageiro.receber(arg.message, (m) => {
      if (m.t === "dados") {
        estado.bruto = m.bruto;
        if (!estado.usuario) { estado.dados = montarDados(m.bruto); entrar(m.usuario, m.viaLogin); }
        aplicarBruto();
      }
      if (m.t === "rpc-resp") {
        const p = Mensageiro.pendentes[m.id]; if (!p) return; delete Mensageiro.pendentes[m.id];
        if (m.ok) p.ok(m.res); else p.falha(erro(m.erro.tipo, m.erro.message, { campos: m.erro.campos }));
      }
    }), () => Mensageiro.enviar((s) => Office.context.ui.messageParent(s), { t: "pronto" }));
  }

  /* ===================== início ===================== */
  async function iniciarPainel() {
    try {
      estado.bruto = await FonteExcel.carregar();
      estado.dados = montarDados(estado.bruto);
    } catch (e) {
      telaEntrada(`<h1>Planilha não reconhecida</h1><p>Abra este suplemento na planilha de chamados. Não encontrei as tabelas <b>${esc(CFG.tabelas.ativos)}</b> e <b>${esc(CFG.tabelas.historico)}</b>.<br><small>${esc(e.message || "")}</small></p>`);
      return;
    }
    if (Office.context.requirements.isSetSupported("DialogApi", "1.2")) $("#btnTelaCheia").classList.remove("oculto");
    const id = await identificar();
    if (id && id.nome) entrar(id.nome, true);
    else if (id && id.negado) { telaEntrada(`<h1>Acesso restrito</h1><p>Esta interface é exclusiva dos analistas da Expansão RIO.<br>Conta conectada: <b>${esc(id.negado)}</b></p>`); return; }
    else if (CFG.exigirLogin) { telaEntrada(`<h1>Login necessário</h1><p>Não foi possível confirmar sua conta Microsoft. Feche e abra o suplemento novamente ou fale com o TI.</p>`); return; }
    else {
      let ultimo = null; try { ultimo = localStorage.getItem("chamadosRIO:ultimo"); } catch (e) { /* ok */ }
      if (ultimo && analistas().some((a) => a.nome === ultimo)) entrar(ultimo, false); else telaEscolha();
    }
    aplicarBruto();
    const comEventos = await FonteExcel.assinarMudancas(() => agendarRecarga());
    setInterval(() => { if (!document.hidden) recarregar(); }, (comEventos ? CFG.atualizarACada : 15) * 1000);
  }

  Office.onReady((info) => {
    if (info.host !== Office.HostType.Excel) {
      telaEntrada(`<h1>Abra pelo Excel</h1><p>Esta interface funciona dentro do Excel, na planilha de chamados: <b>Página Inicial › Chamados</b>.</p>`);
      return;
    }
    if (DIALOGO) iniciarDialogo(); else iniciarPainel();
  });

  // exposto para testes automatizados
  window.__chamados = { mudarStatus, serialParaData, dataParaSerial, estado };
})();
