
"use strict";
// ---- Bibliotecas carregadas só quando são precisas ----
// Excel (xlsx), PDF (jsPDF) e o mapa (Leaflet) já não atrasam a abertura da app.
// Carregam na primeira vez que se exporta / importa / abre um mapa. Logo depois de a app
// abrir, os ficheiros são descarregados em segundo plano (sem os executar) para a cache do
// service worker, para continuarem a funcionar sem internet no terreno.
const LAZY_LIBS = {
    xlsx: { g: "XLSX", js: "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js" },
    jspdf: { g: "jspdf", js: "https://cdnjs.cloudflare.com/ajax/libs/jspdf/4.2.1/jspdf.umd.min.js" },
    leaflet: { g: "L", js: "https://unpkg.com/leaflet@1.9.4/dist/leaflet.js", css: "https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" },
};
const _lazyLibP = {};
function _lazyTag(tag, attrs) {
    return new Promise((ok, fail) => {
        const el = document.createElement(tag);
        Object.assign(el, attrs);
        el.onload = ok;
        el.onerror = fail;
        document.head.appendChild(el);
    });
}
function needLib(name) {
    const lib = LAZY_LIBS[name];
    if (window[lib.g]) return Promise.resolve(window[lib.g]);
    if (_lazyLibP[name]) return _lazyLibP[name];
    const parts = [_lazyTag("script", { src: lib.js })];
    if (lib.css) parts.push(_lazyTag("link", { rel: "stylesheet", href: lib.css }).catch(() => { }));
    _lazyLibP[name] = Promise.all(parts).then(() => window[lib.g], () => {
        delete _lazyLibP[name];
        throw new Error("Não foi possível carregar o módulo (" + name + "). Verifique a internet e tente novamente.");
    });
    return _lazyLibP[name];
}
function libFail(e) { try { alert(e && e.message ? e.message : String(e)); } catch (x) { } }
// Aquecer a cache: descarrega (não executa) as bibliotecas quando o telemóvel está livre.
window.addEventListener("load", () => {
    const warm = () => Object.values(LAZY_LIBS).forEach((l) => [l.js, l.css].filter(Boolean).forEach((u) => fetch(u, { mode: "no-cors" }).catch(() => { })));
    setTimeout(() => (window.requestIdleCallback ? requestIdleCallback(warm, { timeout: 10000 }) : warm()), 4000);
});
var __rest = (this && this.__rest) || function (s, e) {
    var t = {};
    for (var p in s) if (Object.prototype.hasOwnProperty.call(s, p) && e.indexOf(p) < 0)
        t[p] = s[p];
    if (s != null && typeof Object.getOwnPropertySymbols === "function")
        for (var i = 0, p = Object.getOwnPropertySymbols(s); i < p.length; i++) {
            if (e.indexOf(p[i]) < 0 && Object.prototype.propertyIsEnumerable.call(s, p[i]))
                t[p[i]] = s[p[i]];
        }
    return t;
};
const { useState, useEffect, useCallback, useMemo, useRef } = React;
const DEFAULT_CLIENTS = [];
const DAY_INDEX_TO_NAME = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const TEST_SUPERVISOR = "Equipa de Teste";
const TEST_REP_NAME = "Conta de Teste";
const TEST_REP_SLUG = "conta_teste_vendedor";
const TEST_CLIENTS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"].map((day, i) => ({
    id: `TESTE-${i + 1}`,
    oldCode: `T0000${i + 1}`,
    name: `Cliente Teste ${i + 1}`,
    market: "ZONA TESTE",
    phone: "900000000",
    supervisor: TEST_SUPERVISOR,
    salesperson: TEST_REP_NAME,
    salespersonSlug: TEST_REP_SLUG,
    cycleType: "1-Week (repeats weekly)",
    weekLabel: null,
    dayOfWeek: day,
}));
const DAY_PT = {
    Monday: "Segunda-feira", Tuesday: "Terça-feira", Wednesday: "Quarta-feira",
    Thursday: "Quinta-feira", Friday: "Sexta-feira", Saturday: "Sábado", Sunday: "Domingo"
};
const PRODUCTS = ["Glória", "AMA", "Ultra", "Só Lava", "Outro"];
// ======================= EMPRESA: dados da empresa (editáveis em Administração → Empresa) =======================
// Tudo o que é próprio da empresa (nome, logótipo, marcas, canais, nomes dos códigos) fica aqui e
// no documento Firestore "settings/empresa" - não espalhado pelo código. Os valores por defeito são
// os atuais, por isso a app aparece exatamente igual até alguém mudar alguma coisa.
const EMPRESA_DEFAULT = {
    nome: "BASEL ANGOLA",
    logo: "", // imagem (data URL); vazio = icon-512.png
    marcas: [
        { nome: "Ultra", logo: "logo_ultra.png" },
        { nome: "Glória", logo: "logo_gloria.png" },
        { nome: "AMA", logo: "logo_ama.png" },
        { nome: "Só Lava", logo: "logo_solava.png" },
    ],
    grupos: { informal: "Informal Luanda", prov: "Províncias", cashvan: "Cash Van", formal: "Formal" },
    canais: [
        { codigo: "INFORMAL LUANDA", nome: "Informal Luanda", grupo: "informal" },
        { codigo: "CASHVAN", nome: "Cash Van", grupo: "cashvan" },
        { codigo: "CABINDA PROVINCE", nome: "Cabinda", grupo: "prov" },
        { codigo: "HUAMBO PROVINCE", nome: "Huambo", grupo: "prov" },
        { codigo: "LOBITO PROVINCE", nome: "Lobito", grupo: "prov" },
        { codigo: "LUBANGO PROVINCE", nome: "Lubango", grupo: "prov" },
        { codigo: "MALANJE PROVINCE", nome: "Malanje", grupo: "prov" },
        { codigo: "SAURIMO PROVINCE", nome: "Saurimo", grupo: "prov" },
    ],
    codigo1: { nome: "SAP", mostrar: true },       // código principal do cliente (client.id)
    codigo2: { nome: "Primavera", mostrar: true }, // código secundário / antigo (client.oldCode)
};
const EMPRESA_LS_KEY = "empresa_cache_v1";
const EMPRESA_GRUPOS = ["informal", "prov", "cashvan", "formal"];
function empresaClone(o) { return JSON.parse(JSON.stringify(o)); }
function empresaMerge(data) {
    const d = data || {}, D = EMPRESA_DEFAULT;
    const cod = (x, def) => ({ nome: (x && String(x.nome || "").trim()) || def.nome, mostrar: x && x.mostrar === false ? false : true });
    return {
        nome: typeof d.nome === "string" && d.nome.trim() ? d.nome.trim() : D.nome,
        logo: typeof d.logo === "string" ? d.logo : D.logo,
        marcas: Array.isArray(d.marcas) ? d.marcas.filter((m) => m && m.nome).map((m) => ({ nome: String(m.nome), logo: String(m.logo || "") })) : empresaClone(D.marcas),
        grupos: Object.assign({}, D.grupos, d.grupos || {}),
        canais: Array.isArray(d.canais) && d.canais.length ? d.canais.filter((c) => c && c.codigo).map((c) => ({ codigo: String(c.codigo).toUpperCase().trim(), nome: String(c.nome || c.codigo), grupo: EMPRESA_GRUPOS.includes(c.grupo) ? c.grupo : "formal" })) : empresaClone(D.canais),
        codigo1: cod(d.codigo1, D.codigo1),
        codigo2: cod(d.codigo2, D.codigo2),
    };
}
let EMPRESA = (() => { try { const c = localStorage.getItem(EMPRESA_LS_KEY); if (c) return empresaMerge(JSON.parse(c)); } catch (e) { } return empresaMerge(null); })();
// Aplica a configuração às listas que o resto da app já usa (alteradas no próprio sítio, para que
// todos os ecrãs vejam os novos nomes sem mais alterações). Chamado depois de todo o script carregar.
function empresaApply(data, fromServer) {
    EMPRESA = empresaMerge(data);
    if (fromServer) { try { localStorage.setItem(EMPRESA_LS_KEY, JSON.stringify(data || {})); } catch (e) { } }
    try { Object.assign(MT_GRP_LABEL, EMPRESA.grupos); } catch (e) { }
    try { LG_TABS.forEach((t) => { if (EMPRESA.grupos[t[0]]) t[1] = EMPRESA.grupos[t[0]]; }); } catch (e) { }
    try { ROUTE_CHANNELS.splice(0, ROUTE_CHANNELS.length, ...EMPRESA.canais.map((c) => [c.codigo, c.nome])); } catch (e) { }
}
// Colunas de código do cliente para os ficheiros Excel, com os nomes escolhidos pela empresa.
function empresaCodCols(oldCode, sapCode) {
    const o = {};
    if (EMPRESA.codigo2.mostrar) o["Código " + EMPRESA.codigo2.nome] = oldCode || "";
    if (EMPRESA.codigo1.mostrar) o["Código " + EMPRESA.codigo1.nome] = sapCode || "";
    return o;
}
// Reduz uma imagem escolhida pelo utilizador (máx. 256 px) para caber no documento da empresa.
function empresaResizeImage(file, max) {
    return new Promise((resolve, reject) => {
        const rd = new FileReader();
        rd.onerror = () => reject(new Error("Não foi possível ler a imagem."));
        rd.onload = () => {
            const img = new Image();
            img.onerror = () => reject(new Error("Ficheiro de imagem inválido."));
            img.onload = () => {
                const k = Math.min(1, (max || 256) / Math.max(img.naturalWidth, img.naturalHeight));
                const cv = document.createElement("canvas");
                cv.width = Math.max(1, Math.round(img.naturalWidth * k));
                cv.height = Math.max(1, Math.round(img.naturalHeight * k));
                cv.getContext("2d").drawImage(img, 0, 0, cv.width, cv.height);
                resolve(cv.toDataURL("image/png"));
            };
            img.src = rd.result;
        };
        rd.readAsDataURL(file);
    });
}
// Maximum number of "focus products" the admin can highlight for the team at once.
const FOCUS_MAX = 10;
function slugify(name) {
    return (name || "").toString().normalize("NFD").replace(/[\u0300-\u036f]/g, "")
        .toLowerCase().replace(/[^a-z0-9]+/g, "_").replace(/^_+|_+$/g, "");
}
function parseRouteDay(rd) {
    if (!rd)
        return { weekLabel: null, dayOfWeek: null };
    if (rd.startsWith("Week A - "))
        return { weekLabel: "Week A", dayOfWeek: rd.replace("Week A - ", "") };
    if (rd.startsWith("Week B - "))
        return { weekLabel: "Week B", dayOfWeek: rd.replace("Week B - ", "") };
    return { weekLabel: null, dayOfWeek: rd };
}
function localDateISO(d) {
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, "0");
    const day = String(d.getDate()).padStart(2, "0");
    return `${y}-${m}-${day}`;
}
function todayISO() { return localDateISO(new Date()); }
// Focus products: "none" (nothing saved), "upcoming" (start date in the future),
// "ended" (end date passed) or "active" (should be shown to the team today).
function focusWindowState(cfg) {
    if (!cfg || !Array.isArray(cfg.names) || cfg.names.length === 0)
        return "none";
    const t = todayISO();
    if (cfg.startDate && t < cfg.startDate)
        return "upcoming";
    if (cfg.endDate && t > cfg.endDate)
        return "ended";
    return "active";
}
function todayDayName() { return DAY_INDEX_TO_NAME[new Date().getDay()]; }
function getGreeting() {
    const hour = new Date().getHours();
    if (hour < 12)
        return "Bom dia";
    if (hour < 18)
        return "Boa tarde";
    return "Boa noite";
}
function lastNDates(n) {
    const dates = [];
    for (let i = 0; i < n; i++) {
        const d = new Date();
        d.setDate(d.getDate() - i);
        dates.push(localDateISO(d));
    }
    return dates;
}
function formatDatePT(iso) {
    const [y, m, d] = iso.split("-");
    return `${d}/${m}/${y}`;
}
function formatDurationMinutes(mins) {
    if (mins == null)
        return "—";
    const h = Math.floor(mins / 60);
    const m = Math.round(mins % 60);
    if (h > 0)
        return `${h}h ${m}min`;
    return `${m} min`;
}
function buildMarketBreakdown(rows) {
    const map = {};
    rows.forEach((r) => {
        if (r.status !== "visited")
            return;
        if (!map[r.market])
            map[r.market] = { market: r.market, count: 0, totalMinutes: 0, hasDuration: false };
        map[r.market].count += 1;
        if (r.durationMinutes != null) {
            map[r.market].totalMinutes += r.durationMinutes;
            map[r.market].hasDuration = true;
        }
    });
    return Object.values(map).sort((a, b) => b.totalMinutes - a.totalMinutes || b.count - a.count);
}
function formatTimeLocal(isoTimestamp) {
    if (!isoTimestamp)
        return "";
    try {
        return new Date(isoTimestamp).toLocaleTimeString("pt-PT", {
            hour: "2-digit", minute: "2-digit", hour12: false, timeZone: "Africa/Luanda",
        });
    }
    catch (e) {
        return isoTimestamp.slice(11, 16);
    }
}
function lsGet(key) { try {
    return localStorage.getItem(key);
}
catch (e) {
    return null;
} }
function lsSet(key, val) { try {
    localStorage.setItem(key, val);
}
catch (e) { } }
// ---- Firebase / Firestore (shared live data across devices) ----
const firebaseConfig = {
    apiKey: "AIzaSyAloA0i-Q-Ph9ywZMLdpXizFMrVjAAZpzM",
    authDomain: "rida-informal.firebaseapp.com",
    projectId: "rida-informal",
    storageBucket: "rida-informal.firebasestorage.app",
    messagingSenderId: "312724936568",
    appId: "1:312724936568:web:24e9cedc4f4d9b98025a8d",
};
// Chave do reCAPTCHA v3 para o Firebase App Check (opcional). Vazio = desligado.
const APP_CHECK_SITE_KEY = "";
let db = null;
let fbApp = null;
try {
    // Nome próprio ("v12") desde a atualização da biblioteca Firebase (10 -> 12): a cópia offline dos
    // dados fica numa base nova no telemóvel. Assim uma cópia antiga da app ainda aberta em segundo plano
    // (que segura a base antiga) nunca bloqueia o arranque da versão nova.
    fbApp = firebase.initializeApp(firebaseConfig, "v12");
    // Segurança (ver firestore.rules): cada telemóvel entra no Firebase com uma sessão anónima,
    // para que as regras possam recusar quem não usa a app. Se o "Anonymous" ainda não estiver
    // ativo no Firebase, a app continua a funcionar como antes.
    try {
        if (APP_CHECK_SITE_KEY && firebase.appCheck) fbApp.appCheck().activate(new firebase.appCheck.ReCaptchaV3Provider(APP_CHECK_SITE_KEY), true);
    }
    catch (e) { console.error("App Check init failed", e); }
    try {
        const auth = fbApp.auth();
        auth.onAuthStateChanged((u) => {
            if (u) return;
            auth.signInAnonymously().then(() => {
                // primeira entrada neste telemóvel: recarrega uma vez para que tudo seja lido já com sessão
                try { if (!localStorage.getItem("anon_auth_ok_v12")) { localStorage.setItem("anon_auth_ok_v12", "1"); location.reload(); } } catch (e) { }
            }).catch((e) => console.warn("Anonymous sign-in not available", e && e.code));
        });
    }
    catch (e) { console.error("Auth init failed", e); }
    db = fbApp.firestore();
    db.enablePersistence({ synchronizeTabs: true }).catch(() => { });
}
catch (e) {
    console.error("Firebase init failed", e);
}
// Bumped by hand on every delivered index.html. Lets the update-check below tell a
// genuinely stale open tab/PWA (still running old JS in memory) apart from a real bug —
// see the update banner set up at the bottom of this file.
const APP_BUILD = "2026-12-10-cumprimento-excel";
// Firestore rejects any single document over 1 MiB. Both the client list
// (clients/current) and the product list (products/current) are stored as ONE
// document, so imports are checked against this conservative limit up front
// instead of failing silently after the fact.
const FIRESTORE_DOC_LIMIT_BYTES = 900000;
function payloadBytes(obj) {
    try {
        return new Blob([JSON.stringify(obj)]).size;
    }
    catch (e) {
        return 0;
    }
}
function fmtKB(bytes) { return Math.round(bytes / 1024) + " KB"; }
// Scroll a client card into view after the "Visita em curso" banner is tapped.
// Waits a moment so the tab/card has time to render and expand first.
function scrollToCard(clientId) {
    setTimeout(() => {
        try {
            const el = document.getElementById("client-card-" + clientId);
            if (el)
                el.scrollIntoView({ behavior: "smooth", block: "start" });
        }
        catch (e) { }
    }, 80);
}
async function fsGetDoc(path) {
    try {
        const snap = await db.doc(path).get();
        return snap.exists ? snap.data() : null;
    }
    catch (e) {
        console.error("fsGetDoc failed", path, e);
        return null;
    }
}
function fsSubscribeDoc(path, callback) {
    try {
        return db.doc(path).onSnapshot((snap) => callback(snap.exists ? snap.data() : null), (err) => console.error("fsSubscribeDoc error", path, err));
    }
    catch (e) {
        console.error("fsSubscribeDoc failed", path, e);
        return () => { };
    }
}
// Aviso visível quando uma gravação falha (antes falhava em silêncio e a visita/encomenda perdia-se).
let fsFailTimer = null;
function fsReportFail(path, e) {
    try {
        let bar = document.getElementById("fs-fail-bar");
        if (!bar) {
            bar = document.createElement("div");
            bar.id = "fs-fail-bar";
            bar.setAttribute("role", "alert");
            bar.style.cssText = "position:fixed;left:12px;right:12px;bottom:max(16px,env(safe-area-inset-bottom));z-index:99998;background:#be123c;color:#fff;border-radius:12px;padding:12px 14px;font-size:14px;line-height:1.35;box-shadow:0 6px 20px rgba(0,0,0,.25)";
            bar.onclick = () => bar.remove();
            document.body.appendChild(bar);
        }
        const why = e && e.code === "permission-denied" ? "o servidor recusou a gravação. Feche e volte a abrir a app (pode haver uma versão nova)." : "verifique a internet e tente de novo.";
        bar.textContent = "Não foi possível gravar — " + why + " (toque para fechar)";
        clearTimeout(fsFailTimer);
        fsFailTimer = setTimeout(() => { try { bar.remove(); } catch (x) { } }, 15000);
    }
    catch (x) { }
}
// ---- Aviso "dados por enviar" ----
// As gravações (visitas, encomendas) ficam primeiro no telemóvel e só depois chegam ao servidor.
// Sem ligação (ou com a ligação "presa") podiam ficar horas só no telemóvel sem ninguém saber —
// e a Administração / o supervisor não as viam. Agora, se ao fim de 15 s ainda houver dados por
// enviar, aparece uma barra laranja; tocar nela força uma nova ligação ao servidor.
let fsSyncSeq = 0, fsSyncShown = false;
function fsSyncBar(state) {
    try {
        let bar = document.getElementById("fs-sync-bar");
        if (!state) {
            if (bar && fsSyncShown) {
                bar.style.background = "#047857";
                bar.textContent = "\u2713 Tudo enviado para o escritório.";
                setTimeout(() => { try { bar.remove(); } catch (x) { } }, 3000);
            }
            else if (bar) bar.remove();
            fsSyncShown = false;
            return;
        }
        if (!bar) {
            bar = document.createElement("div");
            bar.id = "fs-sync-bar";
            bar.setAttribute("role", "status");
            bar.style.cssText = "position:fixed;left:8px;right:8px;top:max(8px,env(safe-area-inset-top));z-index:99997;background:#b45309;color:#fff;border-radius:10px;padding:8px 12px;font-size:12.5px;line-height:1.35;font-weight:600;box-shadow:0 4px 14px rgba(0,0,0,.25);cursor:pointer;font-family:inherit;";
            bar.onclick = fsSyncRetry;
            document.body.appendChild(bar);
        }
        bar.style.background = "#b45309";
        bar.textContent = state === "retry" ? "\u23F3 A tentar enviar…" : "\u23F3 Há visitas/encomendas ainda NÃO enviadas ao escritório (ficam guardadas neste telemóvel). Verifique a internet e toque aqui para enviar agora.";
        fsSyncShown = true;
    }
    catch (x) { }
}
function fsWatchSync() {
    if (!db || typeof db.waitForPendingWrites !== "function") return;
    const seq = ++fsSyncSeq;
    let done = false;
    db.waitForPendingWrites().then(() => { done = true; if (seq === fsSyncSeq) fsSyncBar(null); }, () => { });
    setTimeout(() => { if (!done && seq === fsSyncSeq) fsSyncBar("pending"); }, 15000);
}
function fsSyncRetry() {
    if (!db) return;
    fsSyncBar("retry");
    // fecha e reabre a ligação ao Firestore: resolve ligações "presas" depois de mudar de rede
    Promise.resolve().then(() => db.disableNetwork()).then(() => db.enableNetwork()).catch(() => { }).then(() => {
        const seq = ++fsSyncSeq;
        let done = false;
        db.waitForPendingWrites().then(() => { done = true; if (seq === fsSyncSeq) fsSyncBar(null); }, () => { });
        setTimeout(() => { if (!done && seq === fsSyncSeq) fsSyncBar("pending"); }, 12000);
    });
}
window.addEventListener("load", () => setTimeout(fsWatchSync, 3000)); // dados que ficaram por enviar de antes
window.addEventListener("online", () => { if (fsSyncShown) fsSyncRetry(); });
async function fsSet(path, data, merge) {
    fsWatchSync();
    try {
        await db.doc(path).set(data, merge ? { merge: true } : undefined);
        return true;
    }
    catch (e) {
        console.error("fsSet failed", path, e);
        fsReportFail(path, e);
        return false;
    }
}
async function fsUpdate(path, fields) {
    fsWatchSync();
    try {
        await db.doc(path).update(fields);
        return true;
    }
    catch (e) {
        console.error("fsUpdate failed", path, e);
        fsReportFail(path, e);
        return false;
    }
}
// Grava UMA entrada de um documento do dia (visita/encomenda) sem tocar nas outras.
// Antes gravava-se o dia inteiro a partir da cópia do telemóvel, o que podia apagar
// entradas feitas noutro telemóvel. Cria o documento se ainda não existir.
async function fsSetEntry(path, id, record) {
    fsWatchSync();
    try {
        await db.doc(path).set({ entries: { [id]: record } }, { mergeFields: [new firebase.firestore.FieldPath("entries", String(id))] });
        return true;
    }
    catch (e) {
        console.error("fsSetEntry failed", path, id, e);
        fsReportFail(path, e);
        return false;
    }
}
// Apaga UMA entrada de um documento do dia.
async function fsDeleteEntry(path, id) {
    fsWatchSync();
    try {
        await db.doc(path).update(new firebase.firestore.FieldPath("entries", String(id)), firebase.firestore.FieldValue.delete());
        return true;
    }
    catch (e) {
        if (e && e.code === "not-found") return true; // o dia ainda não existe: nada para apagar
        console.error("fsDeleteEntry failed", path, id, e);
        fsReportFail(path, e);
        return false;
    }
}
// Lê do servidor quando há rede (dados mais recentes); sem rede usa a cópia do telemóvel.
async function fsGetDocFresh(path) {
    try { const s = await db.doc(path).get({ source: "server" }); return s.exists ? s.data() : null; }
    catch (e) { return fsGetDoc(path); }
}
function fsDeleteFieldValue() {
    return firebase.firestore.FieldValue.delete();
}
// ---- Listas grandes repartidas por vários documentos ----
// Um documento do Firestore guarda no máximo 1 MiB. A lista de rotas (clients/current) e as tabelas das
// metas (metas_sales / metas_forecast / metas_targets) crescem com a empresa; quando passam de ~700 KB são
// gravadas em várias partes. Enquanto cabem num documento, tudo fica exatamente como antes (sem partes).
const PART_TARGET_BYTES = 700000;
const MAX_PARTS = 8;
const BIG_LIST_LIMIT_BYTES = PART_TARGET_BYTES * MAX_PARTS;
const jsonBytesEnc = new TextEncoder();
function jsonBytes(x) { try { return jsonBytesEnc.encode(JSON.stringify(x)).length; } catch (e) { return 0; } }
// divide uma lista em pedaços de no máximo ~PART_TARGET_BYTES cada (pela ordem original)
function splitBySize(list, target) {
    const parts = []; let cur = [], size = 0;
    for (const it of list || []) {
        const b = jsonBytes(it) + 1;
        if (cur.length && size + b > target) { parts.push(cur); cur = []; size = 0; }
        cur.push(it); size += b;
    }
    parts.push(cur);
    return parts;
}
const sleepMs = (ms) => new Promise((r) => setTimeout(r, ms));
// Lista de rotas: clients/current (+ clients/current_1, current_2, ... quando é grande).
// Devolve { data: [todos os clientes], v } ou null. Lança erro se não conseguir ler (como antes).
async function routesRead(source) {
    const opt = source ? { source } : undefined;
    for (let attempt = 0; ; attempt++) {
        const s = await db.doc("clients/current").get(opt);
        if (!s.exists) return null;
        const d = s.data();
        if (!d || !Array.isArray(d.data)) return null;
        const n = Number(d.parts) || 1;
        if (n <= 1) return d;
        const rest = await Promise.all(Array.from({ length: n - 1 }, (_, i) => db.doc("clients/current_" + (i + 1)).get(opt)));
        let all = d.data.slice(), ok = true;
        for (const r of rest) {
            const x = r.exists ? r.data() : null;
            if (!x || !Array.isArray(x.data) || x.v !== d.v) { ok = false; break; }
            all = all.concat(x.data);
        }
        if (ok) return Object.assign({}, d, { data: all });
        // outra pessoa está a gravar a lista neste momento, ou a cópia do telemóvel está incompleta
        if (source === "cache" || attempt >= 2) throw new Error("A lista de rotas está incompleta. Tente novamente.");
        await sleepMs(1500);
    }
}
// Grava a lista de rotas inteira. As partes extra são gravadas primeiro e o documento principal
// por último, para que ninguém leia uma lista meio gravada.
async function routesWrite(list, v) {
    const parts = splitBySize(list, PART_TARGET_BYTES);
    if (parts.length > MAX_PARTS) return false;
    if (parts.length === 1) return fsSet("clients/current", v ? { data: list, v } : { data: list }, false);
    if (!v) return false;
    for (let i = 1; i < parts.length; i++) {
        if (!(await fsSet("clients/current_" + i, { data: parts[i], v }, false))) return false;
    }
    return fsSet("clients/current", { data: parts[0], v, parts: parts.length }, false);
}
async function fsDeleteCollection(collectionName) {
    try {
        const snap = await db.collection(collectionName).get();
        const docs = snap.docs;
        let deleted = 0;
        for (let i = 0; i < docs.length; i += 400) {
            const batch = db.batch();
            docs.slice(i, i + 400).forEach((d) => batch.delete(d.ref));
            await batch.commit();
            deleted += Math.min(400, docs.length - i);
        }
        return { success: true, count: deleted };
    }
    catch (e) {
        console.error("fsDeleteCollection failed", collectionName, e);
        return { success: false, count: 0 };
    }
}
async function fsDeleteDocsBySlug(collectionName, slug) {
    try {
        const snap = await db.collection(collectionName).get();
        const matching = snap.docs.filter((d) => d.id.endsWith(`_${slug}`));
        let deleted = 0;
        for (let i = 0; i < matching.length; i += 400) {
            const batch = db.batch();
            matching.slice(i, i + 400).forEach((d) => batch.delete(d.ref));
            await batch.commit();
            deleted += Math.min(400, matching.length - i);
        }
        return { success: true, count: deleted };
    }
    catch (e) {
        console.error("fsDeleteDocsBySlug failed", collectionName, slug, e);
        return { success: false, count: 0 };
    }
}
function buildRoster(clients) {
    const bySupervisor = {};
    clients.forEach((c) => {
        if (!bySupervisor[c.supervisor])
            bySupervisor[c.supervisor] = {};
        if (!bySupervisor[c.supervisor][c.salesperson]) {
            bySupervisor[c.supervisor][c.salesperson] = { name: c.salesperson, slug: c.salespersonSlug, count: 0 };
        }
        bySupervisor[c.supervisor][c.salesperson].count += 1;
    });
    const result = {};
    Object.keys(bySupervisor).sort().forEach((sup) => {
        result[sup] = Object.values(bySupervisor[sup]).sort((a, b) => b.count - a.count);
    });
    return result;
}
function mapsUrl(gps) {
    if (!gps)
        return null;
    return `https://www.google.com/maps?q=${gps.lat},${gps.lng}`;
}
function dateRangeArray(fromISO, toISO) {
    const dates = [];
    let d = new Date(fromISO + "T00:00:00");
    const end = new Date(toISO + "T00:00:00");
    if (d > end)
        return [toISO];
    while (d <= end) {
        dates.push(localDateISO(d));
        d.setDate(d.getDate() + 1);
    }
    return dates.reverse();
}
async function buildEntityReport(collectionName, entitySlug, dates, clients) {
    const rows = [];
    let visited = 0, skipped = 0;
    const docs = await Promise.all(dates.map((dateISO) => fsGetDoc(`${collectionName}/${dateISO}_${entitySlug}`).then((data) => ({ dateISO, data }))));
    docs.forEach(({ dateISO, data }) => {
        if (!data)
            return;
        const obj = data.entries || {};
        const dayOnly = collectionName === "admin_visits";
        Object.entries(obj).forEach(([clientId, rec0]) => {
            const rec = dayOnly ? Object.assign({}, rec0, { timestamp: null, gps: null, gpsSkipped: false, durationMinutes: null }) : rec0;
            const client = clients.find((c) => c.id === clientId);
            rows.push({
                date: dateISO,
                clientId,
                client: client ? client.name : clientId,
                market: client ? client.market : "",
                salesperson: client ? client.salesperson : "",
                oldCode: client ? client.oldCode || "" : "",
                status: rec.status || "visited",
                reason: rec.reason || "",
                notes: rec.notes || "",
                time: rec.timestamp ? formatTimeLocal(rec.timestamp) : (rec.startTime ? formatTimeLocal(rec.startTime) : ""),
                gps: rec.gps || null,
                gpsSkipped: rec.gpsSkipped || false,
                order: rec.order || null,
                payment: rec.payment || null,
                durationMinutes: rec.durationMinutes != null ? rec.durationMinutes : null,
                orderItems: rec.orderItems || [],
                orderTotal: rec.orderTotal || 0,
            });
            if ((rec.status || "visited") === "visited")
                visited++;
            else if (rec.status === "skipped")
                skipped++;
        });
    });
    rows.sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : 0));
    const totalSalesKz = rows.reduce((a, r) => a + (r.orderTotal || 0), 0);
    return { rows, visited, skipped, totalSalesKz };
}
async function fetchOrdersForSlugDates(slug, dates) {
    const docs = await Promise.all(dates.map((dateISO) => fsGetDoc(`orders/${dateISO}_${slug}`).then((data) => ({ dateISO, data }))));
    const result = {};
    docs.forEach(({ dateISO, data }) => {
        if (!data)
            return;
        Object.entries(data.entries || {}).forEach(([orderKey, rec]) => {
            result[`${dateISO}_${orderKey}`] = { items: rec.items || [], total: rec.total || 0, contactPhone: rec.contactPhone || "", orderKey, clientId: rec.clientId || orderKey, timestamp: rec.timestamp || null, orderNumber: rec.orderNumber || null };
        });
    });
    return result;
}
function appendStandaloneOrders(report, orderMap, clients) {
    const matchedKeys = new Set(report.rows.map((r) => `${r.date}_${r.clientId}`));
    Object.entries(orderMap).forEach(([key, val]) => {
        if (matchedKeys.has(key))
            return;
        const idx = key.indexOf("_");
        const date = key.slice(0, idx);
        const clientId = val.clientId;
        const client = clients.find((c) => c.id === clientId);
        report.rows.push({
            date, clientId, orderKey: val.orderKey, client: client ? client.name : clientId, market: client ? client.market : "",
            salesperson: client ? client.salesperson : "", oldCode: client ? client.oldCode || "" : "",
            status: "order_only", reason: "", notes: "", time: "", gps: null, order: "Sim", payment: null,
            durationMinutes: null, orderItems: val.items, orderTotal: val.total, contactPhone: val.contactPhone || "",
            orderTimestamp: val.timestamp || null, orderNumber: val.orderNumber || null,
        });
    });
    report.rows.sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : 0));
}
async function buildRepReport(repSlug, dates, clients) {
    const report = await buildEntityReport("visits", repSlug, dates, clients);
    const orderMap = await fetchOrdersForSlugDates(repSlug, dates);
    report.rows.forEach((r) => {
        const match = orderMap[`${r.date}_${r.clientId}`];
        if (match) {
            r.orderItems = match.items;
            r.orderTotal = match.total;
            r.contactPhone = match.contactPhone;
            r.orderTimestamp = match.timestamp || null;
            r.orderNumber = match.orderNumber || null;
        }
    });
    appendStandaloneOrders(report, orderMap, clients);
    report.totalSalesKz = report.rows.reduce((a, r) => a + (r.orderTotal || 0), 0);
    return report;
}
async function buildSupVisitReport(supSlug, dates, clients) {
    const report = await buildEntityReport("sup_visits", supSlug, dates, clients);
    const orderMap = await fetchOrdersForSlugDates(supSlug, dates);
    report.rows.forEach((r) => {
        const match = orderMap[`${r.date}_${r.clientId}`];
        if (match) {
            r.orderItems = match.items;
            r.orderTotal = match.total;
            r.contactPhone = match.contactPhone;
            r.orderTimestamp = match.timestamp || null;
            r.orderNumber = match.orderNumber || null;
        }
    });
    appendStandaloneOrders(report, orderMap, clients);
    report.totalSalesKz = report.rows.reduce((a, r) => a + (r.orderTotal || 0), 0);
    return report;
}
async function buildOrdersTabData(reportBuilderFn, slug, dates, clients) {
    const report = await reportBuilderFn(slug, dates, clients);
    let pendingFill = report.rows.filter((r) => r.status === "visited" && r.order === "Sim" && (!r.orderItems || r.orderItems.length === 0));
    if (pendingFill.length > 0) {
        // The person who took the order (marked "Pedido: Sim" during their visit) isn't always
        // the one who ends up entering the products - e.g. a supervisor takes the order, the
        // salesperson fills it in later from their own Encomendas tab. That order is saved under
        // the OTHER person's own orders/{date}_{slug} doc, so it's invisible to the report we just
        // built. Before giving up on a still-empty row, check whether the client's other side (the
        // client's own salesperson, or their supervisor) already has a matching order for that day.
        const otherSlugsNeeded = new Set();
        pendingFill.forEach((r) => {
            const client = clients.find((c) => c.id === r.clientId);
            if (!client)
                return;
            if (client.salespersonSlug && client.salespersonSlug !== slug)
                otherSlugsNeeded.add(client.salespersonSlug);
            const supSlug = client.supervisor ? slugify(client.supervisor) : null;
            if (supSlug && supSlug !== slug)
                otherSlugsNeeded.add(supSlug);
        });
        const otherOrderMaps = {};
        await Promise.all(Array.from(otherSlugsNeeded).map(async (otherSlug) => {
            otherOrderMaps[otherSlug] = await fetchOrdersForSlugDates(otherSlug, dates);
        }));
        pendingFill = pendingFill.filter((r) => {
            const client = clients.find((c) => c.id === r.clientId);
            if (!client)
                return true;
            const candidateSlugs = [client.salespersonSlug, client.supervisor ? slugify(client.supervisor) : null].filter((s) => s && s !== slug);
            const filledElsewhere = candidateSlugs.some((cSlug) => otherOrderMaps[cSlug] && otherOrderMaps[cSlug][`${r.date}_${r.clientId}`]);
            return !filledElsewhere;
        });
    }
    const history = report.rows
        .filter((r) => r.orderItems && r.orderItems.length > 0)
        .map((r) => (Object.assign(Object.assign({}, r), { source: r.status === "order_only" ? "whatsapp" : "visita", orderKey: r.orderKey || r.clientId })));
    return { pendingFill, history };
}
function daysBetween(dateISOa, dateISOb) {
    const a = new Date(dateISOa + "T00:00:00");
    const b = new Date(dateISOb + "T00:00:00");
    return Math.round((b - a) / (1000 * 60 * 60 * 24));
}
let overdueReportCache = null;
async function buildOverdueReportCached(clients, allReps, allSupervisorSlugs) {
    const key = todayISO() + "|" + clients.length + "|" + allReps.map((r) => r.slug).sort().join(",");
    if (overdueReportCache && overdueReportCache.key === key && Date.now() - overdueReportCache.at < 30 * 60000) return overdueReportCache.data;
    const data = await buildOverdueReport(clients, allReps, allSupervisorSlugs);
    overdueReportCache = { key, at: Date.now(), data };
    return data;
}
async function buildOverdueReport(clients, allReps, allSupervisorSlugs) {
    const today = todayISO();
    const lookbackDates = lastNDates(30);
    const lastVisitByClient = {};
    const repReports = await Promise.all(allReps.map((rep) => buildRepReport(rep.slug, lookbackDates, clients)));
    const supReports = await Promise.all((allSupervisorSlugs || []).map((slug) => buildSupVisitReport(slug, lookbackDates, clients)));
    const adminReport = await buildEntityReport("admin_visits", "admin", lookbackDates, clients);
    [...repReports, ...supReports, adminReport].forEach(({ rows }) => {
        rows.forEach((r) => {
            if (r.status !== "visited")
                return;
            if (!lastVisitByClient[r.clientId] || r.date > lastVisitByClient[r.clientId]) {
                lastVisitByClient[r.clientId] = r.date;
            }
        });
    });
    const overdue = [];
    clients.forEach((c) => {
        const threshold = c.cycleType && c.cycleType.startsWith("2-Week") ? 14 : 7;
        const lastDate = lastVisitByClient[c.id] || null;
        const daysSince = lastDate ? daysBetween(lastDate, today) : null;
        const isOverdue = daysSince === null ? true : daysSince > threshold;
        if (isOverdue) {
            overdue.push({
                client: c.name, clientId: c.id, market: c.market, salesperson: c.salesperson,
                supervisor: c.supervisor, oldCode: c.oldCode || "", lastDate, daysSince, threshold,
            });
        }
    });
    overdue.sort((a, b) => {
        if (a.daysSince === null && b.daysSince === null)
            return 0;
        if (a.daysSince === null)
            return -1;
        if (b.daysSince === null)
            return 1;
        return b.daysSince - a.daysSince;
    });
    return overdue;
}
function loadImageAsDataURL(src) {
    return new Promise((resolve, reject) => {
        const img = new Image();
        img.onload = () => {
            try {
                const canvas = document.createElement("canvas");
                canvas.width = img.naturalWidth;
                canvas.height = img.naturalHeight;
                const ctx = canvas.getContext("2d");
                ctx.drawImage(img, 0, 0);
                resolve(canvas.toDataURL("image/png"));
            }
            catch (e) {
                reject(e);
            }
        };
        img.onerror = (e) => reject(e);
        img.src = src;
    });
}
async function exportOrderAsPDF(order, client, performerName, performerRole, productCatalog) { try { await needLib("jspdf"); } catch (libErr) { libFail(libErr); return; }
    // item.code is whatever was on the product catalog at the moment that item's quantity was
    // set in the order editor - if the catalog didn't have a code yet (e.g. the "Material Code"
    // Excel column was only imported later), it's baked in as "" forever, even after the catalog
    // is fixed. To avoid that, fall back to a live lookup by product name against the CURRENT
    // catalog whenever an item has no code of its own - so a code import fixes old orders' PDFs
    // too, not just orders created after the import.
    const codeByProductName = {};
    (productCatalog || []).forEach((p) => { if (p.code)
        codeByProductName[p.name] = p.code; });
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF();
    const pageWidth = doc.internal.pageSize.getWidth();
    const pageHeight = doc.internal.pageSize.getHeight();
    const bottomMargin = 25;
    doc.setFillColor(30, 58, 138);
    doc.rect(0, 0, pageWidth, 32, "F");
    try {
        const logoDataUrl = await loadImageAsDataURL(EMPRESA.logo || "icon-512.png");
        doc.addImage(logoDataUrl, "PNG", 14, 5, 22, 22);
    }
    catch (e) {
        console.error("Failed to load logo for PDF", e);
    }
    doc.setTextColor(255, 255, 255);
    doc.setFontSize(15);
    doc.setFont(undefined, "bold");
    doc.text(String(EMPRESA.nome || "").toUpperCase(), 42, 16);
    doc.setFontSize(10);
    doc.setFont(undefined, "normal");
    doc.text("Fatura Proforma", 42, 23);
    doc.setFontSize(9);
    // order.orderTimestamp is the moment the order was actually saved (set by saveOrderEntry) -
    // not the visit's own start time, which can be much earlier if the order was filled in later
    // from the Encomendas tab. Blank for an order that hasn't been saved yet (a brand new draft).
    doc.text(`Data: ${formatDatePT(order.date)}${order.orderTimestamp ? " · " + formatTimeLocal(order.orderTimestamp) : ""}`, pageWidth - 14, 15, { align: "right" });
    // Replaced the old "Ref: {date}-{clientId}" line (redundant with Data/SAP already shown
    // elsewhere on the page, and not even unique between two same-day orders for the same
    // client) with this person's running daily order count instead - assigned once at save
    // time (see saveOrderEntry), so it never shifts. Blank until the order is actually saved.
    if (order.orderNumber) {
        doc.text(`Encomenda nº ${order.orderNumber}`, pageWidth - 14, 21, { align: "right" });
    }
    doc.setTextColor(0, 0, 0);
    let y = 44;
    doc.setFontSize(10);
    doc.setFont(undefined, "bold");
    doc.text("Cliente", 14, y);
    doc.setFont(undefined, "normal");
    y += 6;
    doc.text(client.name || "", 14, y);
    y += 5;
    if (client.oldCode && EMPRESA.codigo2.mostrar) {
        doc.text(`${EMPRESA.codigo2.nome}: ${client.oldCode}`, 14, y);
        y += 5;
    }
    if (client.id && EMPRESA.codigo1.mostrar) {
        doc.text(`${EMPRESA.codigo1.nome}: ${client.id}`, 14, y);
        y += 5;
    }
    if (client.market) {
        doc.text(`Mercado: ${client.market}`, 14, y);
        y += 5;
    }
    if (client.phone) {
        doc.text(`Telefone: ${client.phone}`, 14, y);
        y += 5;
    }
    if (order.contactPhone) {
        doc.text(`Contacto da encomenda: ${order.contactPhone}`, 14, y);
        y += 5;
    }
    const drawTableHeader = () => {
        y += 8;
        doc.setFillColor(30, 58, 138);
        doc.rect(14, y - 6, pageWidth - 28, 8, "F");
        doc.setTextColor(255, 255, 255);
        doc.setFontSize(8);
        doc.setFont(undefined, "bold");
        doc.text("Código", 17, y - 0.5);
        doc.text("Produto", 42, y - 0.5);
        doc.text("Qtd", 130, y - 0.5);
        doc.text("Preço Unit. (Kz)", 148, y - 0.5);
        doc.text("Total (Kz)", pageWidth - 17, y - 0.5, { align: "right" });
        doc.setTextColor(0, 0, 0);
        y += 8;
        doc.setFont(undefined, "normal");
    };
    drawTableHeader();
    // Body text is a notch smaller than before (8pt vs 9pt) to make room for the new Código
    // column - the data-entry team keys this code into their own system, and asked for it in
    // its own column next to the product name rather than as a small line underneath.
    doc.setFontSize(8);
    (order.orderItems || []).forEach((item, i) => {
        const itemCode = item.code || codeByProductName[item.product] || "";
        const codeLines = doc.splitTextToSize(String(itemCode), 23);
        const productLines = doc.splitTextToSize(String(item.product || ""), 85);
        const lineStep = 4.5;
        // Código and Produto now sit side by side on the same lines rather than stacked, so a
        // row's height/page-break math follows whichever of the two wraps to more lines.
        const totalLines = Math.max(codeLines.length, productLines.length, 1);
        const rowHeight = Math.max(7, totalLines * lineStep);
        // Check against where this row's LAST line would land, not just its top, so a wrapped
        // code or product name can't run past the bottom margin.
        if (y + (totalLines - 1) * lineStep > pageHeight - bottomMargin) {
            doc.addPage();
            y = 20;
            drawTableHeader();
            doc.setFontSize(8);
        }
        const unitPrice = item.quantity ? item.valueKz / item.quantity : 0;
        if (i % 2 === 1) {
            doc.setFillColor(245, 245, 244);
            doc.rect(14, y - 5, pageWidth - 28, rowHeight, "F");
        }
        doc.text(codeLines, 17, y);
        doc.text(productLines, 42, y);
        doc.text(String(item.quantity), 130, y);
        doc.text(unitPrice.toLocaleString("pt-PT", { maximumFractionDigits: 0 }), 148, y);
        doc.text(item.valueKz.toLocaleString("pt-PT", { maximumFractionDigits: 0 }), pageWidth - 17, y, { align: "right" });
        y += rowHeight;
    });
    if (y > pageHeight - bottomMargin - 40) {
        doc.addPage();
        y = 20;
    }
    y += 3;
    doc.setDrawColor(210, 210, 210);
    doc.line(14, y, pageWidth - 14, y);
    y += 10;
    doc.setFontSize(13);
    doc.setFont(undefined, "bold");
    doc.text("TOTAL", 130, y);
    doc.text(`${(order.orderTotal || 0).toLocaleString("pt-PT")} Kz`, pageWidth - 17, y, { align: "right" });
    y += 20;
    doc.setFontSize(8);
    doc.setFont(undefined, "italic");
    doc.setTextColor(120, 120, 120);
    doc.text("Este documento é uma fatura proforma e não substitui a fatura fiscal final.", 14, y);
    y += 5;
    doc.text(`Emitido por: ${performerName}${performerRole ? " (" + performerRole + ")" : ""}`, 14, y);
    const safeClientName = (client.name || "cliente").replace(/[^a-zA-Z0-9]+/g, "_");
    doc.save(`fatura_proforma_${safeClientName}_${order.date}.pdf`);
}
function exportOrdersHistoryToExcel(history, filenamePrefix) {
    if (!window.XLSX) { needLib("xlsx").then(() => exportOrdersHistoryToExcel(history, filenamePrefix)).catch(libFail); return; }
    const data = [];
    history.forEach((r) => {
        (r.orderItems || []).forEach((it, i) => {
            data.push(Object.assign(Object.assign({ Data: formatDatePT(r.date), Hora: r.orderTimestamp ? formatTimeLocal(r.orderTimestamp) : "", Cliente: r.client, "Código Primavera": r.oldCode || "", "Código SAP": r.clientId || "", Mercado: r.market }, (r.performedBy ? { "Realizado por": r.performedBy, Papel: r.role || "" } : {})), { Origem: r.source === "whatsapp" ? "Sem visita" : "Visita", "Telefone de Contacto": r.contactPhone || "", Produto: it.product, Quantidade: it.quantity, "Valor (Kz)": it.valueKz, "Total da Encomenda (Kz)": i === 0 ? r.orderTotal : "" }));
        });
    });
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Encomendas");
    XLSX.writeFile(wb, `${filenamePrefix}_${todayISO()}.xlsx`);
}
function exportOverdueToExcel(rows) {
    if (!window.XLSX) { needLib("xlsx").then(() => exportOverdueToExcel(rows)).catch(libFail); return; }
    const data = rows.map((r) => ({
        Cliente: r.client,
        ...empresaCodCols(r.oldCode, r.clientId),
        Mercado: r.market,
        Vendedor: r.salesperson,
        Supervisor: r.supervisor,
        "Última visita": r.lastDate ? formatDatePT(r.lastDate) : "Nunca (últimos 30 dias)",
        "Dias desde a última visita": r.daysSince != null ? r.daysSince : "30+",
        "Limite esperado (dias)": r.threshold,
    }));
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Clientes em Atraso");
    XLSX.writeFile(wb, `clientes_em_atraso_${todayISO()}.xlsx`);
}
function buildDayRoute(entries, clients) {
    return Object.entries(entries || {})
        .filter(([id, rec]) => rec.gps && (rec.status || "visited") === "visited")
        .map(([id, rec]) => {
        const client = clients.find((c) => c.id === id);
        return {
            lat: rec.gps.lat,
            lng: rec.gps.lng,
            time: rec.timestamp ? formatTimeLocal(rec.timestamp) : (rec.startTime ? formatTimeLocal(rec.startTime) : ""),
            label: client ? client.name : id,
            market: client ? client.market : "",
            timestamp: rec.timestamp || "",
        };
    })
        .sort((a, b) => a.timestamp.localeCompare(b.timestamp));
}
function buildWeeklyRoute(repName, clients) {
    const days = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
    const repClients = clients.filter((c) => c.salesperson === repName);
    const hasTwoWeek = repClients.some((c) => c.weekLabel);
    const buildDays = (weekLabel) => days.map((day) => {
        const dayClients = repClients.filter((c) => mtOnDay(c, day, clients) && (!weekLabel || c.weekLabel === weekLabel));
        const markets = [...new Set(dayClients.map((c) => c.market))];
        return { day, market: markets.join(" / "), clients: dayClients };
    });
    if (!hasTwoWeek) {
        return { type: "single", days: buildDays(null) };
    }
    return { type: "two-week", weekA: buildDays("Week A"), weekB: buildDays("Week B") };
}
function haversineKm(a, b) {
    const R = 6371;
    const dLat = ((b.lat - a.lat) * Math.PI) / 180;
    const dLng = ((b.lng - a.lng) * Math.PI) / 180;
    const lat1 = (a.lat * Math.PI) / 180;
    const lat2 = (b.lat * Math.PI) / 180;
    const h = Math.sin(dLat / 2) ** 2 + Math.cos(lat1) * Math.cos(lat2) * Math.sin(dLng / 2) ** 2;
    return 2 * R * Math.asin(Math.sqrt(h));
}
function totalRouteDistanceKm(points) {
    let total = 0;
    for (let i = 1; i < points.length; i++)
        total += haversineKm(points[i - 1], points[i]);
    return total;
}
function RouteMapView({ points }) {
    const containerRef = useRef(null);
    const mapRef = useRef(null);
    const [libTick, setLibTick] = useState(0);
    useEffect(() => {
        if (!containerRef.current)
            return;
        if (typeof L === "undefined") { needLib("leaflet").then(() => setLibTick((t) => t + 1)).catch(() => { }); return; }
        if (mapRef.current) {
            mapRef.current.remove();
            mapRef.current = null;
        }
        if (points.length === 0)
            return;
        const map = L.map(containerRef.current, { zoomControl: true });
        L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png", {
            attribution: "&copy; OpenStreetMap contributors",
            maxZoom: 19,
        }).addTo(map);
        const latlngs = points.map((p) => [p.lat, p.lng]);
        L.polyline(latlngs, { color: "#1e3a8a", weight: 3, dashArray: "6 6" }).addTo(map);
        points.forEach((p, i) => {
            const isFirst = i === 0;
            const isLast = i === points.length - 1 && points.length > 1;
            const bg = isFirst ? "#0f172a" : isLast ? "#e11d48" : "#1e3a8a";
            const icon = L.divIcon({
                className: "",
                html: `<div style="background:${bg};color:#fff;width:26px;height:26px;border-radius:50% 50% 50% 0;transform:rotate(-45deg);display:flex;align-items:center;justify-content:center;box-shadow:0 2px 4px rgba(0,0,0,.3);border:2px solid white;"><span style="transform:rotate(45deg);font-size:11px;font-weight:700;">${i + 1}</span></div>`,
                iconSize: [26, 26],
                iconAnchor: [13, 26],
            });
            const esc = (v) => String(v == null ? "" : v).replace(/[&<>"']/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[ch]));
            L.marker([p.lat, p.lng], { icon }).addTo(map).bindPopup(`<b>${i + 1}. ${esc(p.label)}</b><br/>${esc(p.market)} ${p.time ? "· " + esc(p.time) : ""}`);
        });
        if (latlngs.length === 1) {
            map.setView(latlngs[0], 15);
        }
        else {
            map.fitBounds(L.latLngBounds(latlngs), { padding: [30, 30] });
        }
        mapRef.current = map;
        return () => { map.remove(); mapRef.current = null; };
    }, [points, libTick]);
    if (points.length === 0) {
        return React.createElement("div", { className: "bg-stone-100 rounded-xl p-8 text-center text-stone-400 text-sm" }, "Sem visitas com localiza\u00E7\u00E3o registada neste dia.");
    }
    return React.createElement("div", { ref: containerRef, style: { height: "380px", width: "100%", borderRadius: "12px", position: "relative", isolation: "isolate", zIndex: 0 } });
}
function formatOrderItems(items) {
    if (!items || items.length === 0)
        return "";
    return items.map((it) => `${it.product} x${it.quantity} (${it.valueKz.toLocaleString("pt-PT")} Kz)`).join(", ");
}
function exportReportToExcel(rows, filenamePrefix) {
    if (!window.XLSX) { needLib("xlsx").then(() => exportReportToExcel(rows, filenamePrefix)).catch(libFail); return; }
    const data = rows.map((r) => ({
        Data: formatDatePT(r.date),
        Hora: r.time,
        Cliente: r.client,
        ...empresaCodCols(r.oldCode, r.clientId),
        Mercado: r.market,
        Vendedor: r.salesperson || "",
        Estado: r.status === "visited" ? "Visitado" : r.status === "skipped" ? "Não visitado" : r.status === "order_only" ? "Encomenda (sem visita)" : "Pendente",
        "Duração (min)": r.durationMinutes != null ? r.durationMinutes : "",
        Pedido: r.order === "Sim" ? "Sim" : r.order === "Não" ? "Não" : "",
        Produtos: formatOrderItems(r.orderItems),
        "Valor Total (Kz)": r.orderTotal || "",
        "Telefone de Contacto (encomenda)": r.contactPhone || "",
        Pagamento: r.payment === "Sim" ? "Sim" : r.payment === "Não" ? "Não" : "",
        Motivo: r.reason,
        "Notas / Pedido": r.notes,
        "Localização (Google Maps)": mapsUrl(r.gps) || "",
        // Appended at the end, after the Google Maps link column, so the hardcoded column
        // index below (which the hyperlink logic depends on) doesn't have to shift.
        "Hora do Pedido": r.orderTimestamp ? formatTimeLocal(r.orderTimestamp) : "",
    }));
    const ws = XLSX.utils.json_to_sheet(data);
    const range = XLSX.utils.decode_range(ws["!ref"]);
    for (let row = range.s.r + 1; row <= range.e.r; row++) {
        const cellRef = XLSX.utils.encode_cell({ r: row, c: 16 });
        const cell = ws[cellRef];
        if (cell && cell.v)
            cell.l = { Target: cell.v, Tooltip: "Abrir no Google Maps" };
    }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Relatório");
    XLSX.writeFile(wb, `${filenamePrefix}_${todayISO()}.xlsx`);
}
function exportCombinedReportToExcel(rows, filenamePrefix) {
    if (!window.XLSX) { needLib("xlsx").then(() => exportCombinedReportToExcel(rows, filenamePrefix)).catch(libFail); return; }
    const data = rows.map((r) => ({
        Data: formatDatePT(r.date),
        Hora: r.time,
        "Realizado por": r.performedBy || "",
        Papel: r.role || "",
        Cliente: r.client,
        ...empresaCodCols(r.oldCode, r.clientId),
        Mercado: r.market,
        Vendedor: r.salesperson || "",
        Estado: r.status === "visited" ? "Visitado" : r.status === "skipped" ? "Não visitado" : r.status === "order_only" ? "Encomenda (sem visita)" : "Pendente",
        "Duração (min)": r.durationMinutes != null ? r.durationMinutes : "",
        Pedido: r.order === "Sim" ? "Sim" : r.order === "Não" ? "Não" : "",
        Produtos: formatOrderItems(r.orderItems),
        "Valor Total (Kz)": r.orderTotal || "",
        "Telefone de Contacto (encomenda)": r.contactPhone || "",
        Pagamento: r.payment === "Sim" ? "Sim" : r.payment === "Não" ? "Não" : "",
        Motivo: r.reason,
        "Notas / Pedido": r.notes,
        "Localização (Google Maps)": mapsUrl(r.gps) || "",
        // Appended at the end, after the Google Maps link column, so the hardcoded column
        // index below (which the hyperlink logic depends on) doesn't have to shift.
        "Hora do Pedido": r.orderTimestamp ? formatTimeLocal(r.orderTimestamp) : "",
    }));
    const ws2 = XLSX.utils.json_to_sheet(data);
    const range2 = XLSX.utils.decode_range(ws2["!ref"]);
    for (let row = range2.s.r + 1; row <= range2.e.r; row++) {
        const cellRef = XLSX.utils.encode_cell({ r: row, c: 18 });
        const cell = ws2[cellRef];
        if (cell && cell.v)
            cell.l = { Target: cell.v, Tooltip: "Abrir no Google Maps" };
    }
    const wb2 = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb2, ws2, "Relatório Geral");
    XLSX.writeFile(wb2, `${filenamePrefix}_${todayISO()}.xlsx`);
}
// ---- tiny inline icon set (no external icon library needed) ----
const Icon = (_a) => {
    var { path, size = 18 } = _a, rest = __rest(_a, ["path", "size"]);
    return (React.createElement("svg", Object.assign({ width: size, height: size, viewBox: "0 0 24 24", fill: "none", stroke: "currentColor", strokeWidth: "2", strokeLinecap: "round", strokeLinejoin: "round" }, rest), path));
};
const ChevronLeft = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement("polyline", { points: "15 18 9 12 15 6" }) }));
const ChevronDown = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement("polyline", { points: "6 9 12 15 18 9" }) }));
const Target = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement(React.Fragment, null, React.createElement("circle", { cx: 12, cy: 12, r: 10 }), React.createElement("circle", { cx: 12, cy: 12, r: 6 }), React.createElement("circle", { cx: 12, cy: 12, r: 2 })) }));
const Package = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement(React.Fragment, null, React.createElement("path", { d: "M16.5 9.4 7.5 4.21" }), React.createElement("path", { d: "M21 16V8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16z" }), React.createElement("polyline", { points: "3.27 6.96 12 12.01 20.73 6.96" }), React.createElement("line", { x1: 12, y1: 22.08, x2: 12, y2: 12 })) }));
const ClipboardList = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement(React.Fragment, null, React.createElement("rect", { x: 8, y: 2, width: 8, height: 4, rx: 1 }), React.createElement("path", { d: "M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2" }), React.createElement("path", { d: "M12 11h4" }), React.createElement("path", { d: "M12 16h4" }), React.createElement("path", { d: "M8 11h.01" }), React.createElement("path", { d: "M8 16h.01" })) }));
const Star = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement("polygon", { points: "12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2", fill: "currentColor" }) }));
const CheckCircle2 = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement(React.Fragment, null,
        React.createElement("path", { d: "M22 11.08V12a10 10 0 1 1-5.93-9.14" }),
        React.createElement("polyline", { points: "22 4 12 14.01 9 11.01" })) }));
const XCircle = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement(React.Fragment, null,
        React.createElement("circle", { cx: "12", cy: "12", r: "10" }),
        React.createElement("line", { x1: "15", y1: "9", x2: "9", y2: "15" }),
        React.createElement("line", { x1: "9", y1: "9", x2: "15", y2: "15" })) }));
const Circle = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement("circle", { cx: "12", cy: "12", r: "10" }) }));
const Phone = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement("path", { d: "M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07 19.5 19.5 0 0 1-6-6 19.79 19.79 0 0 1-3.07-8.67A2 2 0 0 1 4.11 2h3a2 2 0 0 1 2 1.72c.127.96.361 1.903.7 2.81a2 2 0 0 1-.45 2.11L8.09 9.91a16 16 0 0 0 6 6l1.27-1.27a2 2 0 0 1 2.11-.45c.907.339 1.85.573 2.81.7A2 2 0 0 1 22 16.92z" }) }));
const MapPin = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement(React.Fragment, null,
        React.createElement("path", { d: "M21 10c0 7-9 13-9 13s-9-6-9-13a9 9 0 0 1 18 0z" }),
        React.createElement("circle", { cx: "12", cy: "10", r: "3" })) }));
const Upload = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement(React.Fragment, null,
        React.createElement("path", { d: "M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" }),
        React.createElement("polyline", { points: "17 8 12 3 7 8" }),
        React.createElement("line", { x1: "12", y1: "3", x2: "12", y2: "15" })) }));
const Download = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement(React.Fragment, null,
        React.createElement("path", { d: "M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" }),
        React.createElement("polyline", { points: "7 10 12 15 17 10" }),
        React.createElement("line", { x1: "12", y1: "15", x2: "12", y2: "3" })) }));
const Users = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement(React.Fragment, null,
        React.createElement("path", { d: "M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2" }),
        React.createElement("circle", { cx: "9", cy: "7", r: "4" }),
        React.createElement("path", { d: "M23 21v-2a4 4 0 0 0-3-3.87" }),
        React.createElement("path", { d: "M16 3.13a4 4 0 0 1 0 7.75" })) }));
const UserCircle2 = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement(React.Fragment, null,
        React.createElement("circle", { cx: "12", cy: "12", r: "10" }),
        React.createElement("circle", { cx: "12", cy: "10", r: "3" }),
        React.createElement("path", { d: "M6.168 18.849A4 4 0 0 1 10 16h4a4 4 0 0 1 3.834 2.855" })) }));

const BarChart2 = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement(React.Fragment, null,
        React.createElement("line", { x1: "18", y1: "20", x2: "18", y2: "10" }),
        React.createElement("line", { x1: "12", y1: "20", x2: "12", y2: "4" }),
        React.createElement("line", { x1: "6", y1: "20", x2: "6", y2: "14" })) }));
const CalendarIcon = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement(React.Fragment, null,
        React.createElement("rect", { x: "3", y: "4", width: "18", height: "18", rx: "2", ry: "2" }),
        React.createElement("line", { x1: "16", y1: "2", x2: "16", y2: "6" }),
        React.createElement("line", { x1: "8", y1: "2", x2: "8", y2: "6" }),
        React.createElement("line", { x1: "3", y1: "10", x2: "21", y2: "10" })) }));
const ShoppingCart = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement(React.Fragment, null,
        React.createElement("circle", { cx: "9", cy: "21", r: "1" }),
        React.createElement("circle", { cx: "20", cy: "21", r: "1" }),
        React.createElement("path", { d: "M1 1h4l2.68 13.39a2 2 0 0 0 2 1.61h9.72a2 2 0 0 0 2-1.61L23 6H6" })) }));
const Wallet = (p) => React.createElement(Icon, Object.assign({}, p, { path: React.createElement(React.Fragment, null,
        React.createElement("path", { d: "M20 12V8H6a2 2 0 0 1 0-4h12v4" }),
        React.createElement("path", { d: "M4 6v12a2 2 0 0 0 2 2h14v-4" }),
        React.createElement("path", { d: "M18 12a2 2 0 0 0 0 4h4v-4z" })) }));
// ======================================================================
// ---- METAS DE VENDAS (targets per salesperson, from forecast + SAP) ----
// Firestore collections used (separate from the route data):
//   metas_meta/index         { targetMonths:[], salesMonths:[] }
//   metas_items/current      { map: { code: { d, c, s, auto? } } }
//   metas_team/current       { map: { seller: { sup, ch, mgr, dir, m } }, updated }
//   metas_sales/YYYY-MM      { rows: [[seller, code, qty]], updated, file }
//   metas_forecast/YYYY-MM   { rows: [[code, boxes, desc, family, sub]], file, updated }
//   metas_targets/YYYY-MM    { rows: [[seller, code, target, basis]], histMonths, computed, notDistributed }
// ======================================================================
const MT_HIST_MONTHS = 6;
const mtH = React.createElement;
const MT_MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"];
function mtFmt(n) { return Math.round(n || 0).toLocaleString("pt-PT"); }
// tons: one decimal
function mtFmtT(n) { return (n || 0).toLocaleString("pt-PT", { minimumFractionDigits: 1, maximumFractionDigits: 1 }); }
function mtPct(a, t) { return t > 0 ? Math.round((a / t) * 100) + "%" : "—"; }
function mtTone(a, t) { const p = t > 0 ? a / t : 0; return p >= 1 ? "emerald" : p >= 0.7 ? "amber" : "rose"; }
function mtMonthLabel(m) { if (!m) return ""; const [y, mm] = m.split("-"); return MT_MESES[+mm - 1] + " " + y; }
function mtThisMonth() { const d = new Date(); return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0"); }
function mtWeeksLeft(month) {
    const cur = mtThisMonth();
    const [y, m] = month.split("-").map(Number);
    const last = new Date(y, m, 0).getDate();
    if (month < cur) return 0;
    if (month > cur) return Math.ceil(last / 7);
    return Math.max(1, Math.ceil((last - new Date().getDate() + 1) / 7));
}
function mtNorm(s) { return String(s == null ? "" : s).replace(/\s+/g, " ").trim().toUpperCase(); }
function mtCode(v) { if (v == null) return ""; const s = String(v).trim(); return /^\d+(\.0+)?$/.test(s) ? String(parseInt(s, 10)) : s; }
function mtGuessCat(desc, fam, sub) {
    const d = (desc || "").toUpperCase();
    if (/SABONETE|SABONRTE|SABO LIQ/.test(d)) return ["LIQUID", "SABONETE LIQUIDO"];
    if (/LAVA.?LOI/.test(d)) return ["LIQUID", "LAVA LOICA"];
    if (/AMBIENTADOR/.test(d)) return ["LIQUID", "AMBIENTADOR"];
    if (/AMACIADOR/.test(d)) return ["LIQUID", "AMACIADOR"];
    if (/LIXIVIA/.test(d)) return ["LIXIVIA", "LIXIVIA"];
    if (/SABAO|SAB EM BARRA/.test(d)) return ["SOAP", "SABAO"];
    return [mtNorm(fam || "OUTROS"), mtNorm(sub || fam || "OUTROS")];
}
// ---- storage (small in-memory cache on top of Firestore) ----
const mtCache = {};
// Live copies of the big report documents (vendas, metas, equipa, artigos...).
// Before: every time a report screen opened, its documents (200-400 KB each) were downloaded
// again from Firebase, even when nothing had changed — on mobile data that meant a long
// "A carregar...". Now the first read opens a Firestore listener that keeps a local copy
// up to date (Firebase only sends a document again when it changes), so opening the same
// report again is immediate and still shows the latest data.
const mtLive = {};
const MT_LIVE_WAIT_MS = 25000;
function mtWatch(path) {
    if (mtLive[path]) return mtLive[path];
    const w = mtLive[path] = { ok: false, raw: null, cached: undefined };
    w.ready = new Promise((resolve) => {
        let done = false;
        const finish = (ok) => { if (!done) { done = true; w.ok = ok; resolve(); } };
        const timer = setTimeout(() => {
            // no answer from the server: use the phone's saved copy if there is one, else the old way
            if (w.cached !== undefined) { w.raw = w.cached; finish(true); } else finish(false);
        }, MT_LIVE_WAIT_MS);
        try {
            w.unsub = db.doc(path).onSnapshot({ includeMetadataChanges: true }, (snap) => {
                const data = snap.exists ? snap.data() : null;
                if (snap.metadata.fromCache) {
                    w.cached = data;
                    if (navigator.onLine === false) { w.raw = data; clearTimeout(timer); finish(true); }
                    return;
                }
                w.raw = data;
                clearTimeout(timer);
                finish(true);
            }, (err) => {
                console.error("mtWatch error", path, err);
                clearTimeout(timer);
                delete mtLive[path];
                finish(false);
            });
        } catch (e) { clearTimeout(timer); delete mtLive[path]; finish(false); }
    });
    return w;
}
async function mtFetch(path) {
    const w = mtWatch(path);
    await w.ready;
    if (!w.ok) return fsGetDoc(path);
    return w.raw ? Object.assign({}, w.raw) : null;
}
// A table too big for one document is saved in parts: the main document keeps the first rows plus
// "parts" (how many) and "pv" (a stamp); the other rows go to "<path>_p1", "<path>_p2", ... with the same stamp.
async function mtGet(path, fresh) {
    if (!fresh && Object.prototype.hasOwnProperty.call(mtCache, path)) return mtCache[path];
    let d = await mtFetch(path);
    const n = d ? Number(d.parts) || 1 : 1;
    if (d && n > 1 && Array.isArray(d.rows)) {
        let rows = null;
        for (let attempt = 0; attempt < 3 && !rows; attempt++) {
            if (attempt) { await sleepMs(1500); d = await fsGetDoc(path); if (!d || !(Number(d.parts) > 1)) break; }
            const rest = await Promise.all(Array.from({ length: (Number(d.parts) || 1) - 1 }, (_, i) => (attempt ? fsGetDoc : mtFetch)(path + "_p" + (i + 1))));
            if (rest.every((x) => x && Array.isArray(x.rows) && x.pv === d.pv)) rows = d.rows.concat(...rest.map((x) => x.rows));
        }
        if (d && Number(d.parts) > 1) {
            if (!rows) throw new Error("Dados incompletos (" + path + "). Verifique a internet e tente novamente.");
            d = Object.assign({}, d, { rows });
        }
    }
    // Firestore cannot store arrays inside arrays, so table rows are saved as JSON strings.
    if (d && Array.isArray(d.rows)) d.rows = d.rows.map((r) => (typeof r === "string" ? JSON.parse(r) : r));
    if (d) { delete d.parts; delete d.pv; }
    mtCache[path] = d;
    return d;
}
async function mtPut(path, data) {
    const stored = Array.isArray(data.rows) ? Object.assign({}, data, { rows: data.rows.map((r) => JSON.stringify(r)) }) : data;
    const total = payloadBytes(stored);
    let ok;
    if (total <= PART_TARGET_BYTES || !Array.isArray(stored.rows)) {
        if (total > FIRESTORE_DOC_LIMIT_BYTES) throw new Error("Dados demasiado grandes para gravar (" + path + ", " + fmtKB(total) + ").");
        ok = await fsSet(path, stored, false);
    }
    else {
        const extra = payloadBytes(Object.assign({}, stored, { rows: [] }));
        const parts = splitBySize(stored.rows, PART_TARGET_BYTES - extra);
        if (parts.length > MAX_PARTS) throw new Error("Dados demasiado grandes para gravar (" + path + ", " + fmtKB(total) + ").");
        const pv = String(Date.now());
        ok = true;
        for (let i = 1; i < parts.length && ok; i++) ok = await fsSet(path + "_p" + i, { rows: parts[i], pv }, false);
        if (ok) ok = await fsSet(path, Object.assign({}, stored, { rows: parts[0], parts: parts.length, pv }), false);
    }
    if (!ok) throw new Error("Não foi possível gravar no Firebase (" + path + "). Verifique a ligação e as regras do Firestore.");
    mtCache[path] = data;
}
async function mtIndex(fresh) { return (await mtGet("metas_meta/index", fresh)) || { targetMonths: [], salesMonths: [] }; }
async function mtIndexAdd(field, months) {
    const idx = await mtIndex(true);
    const set = new Set([...(idx[field] || []), ...months]);
    await mtPut("metas_meta/index", Object.assign({}, idx, { [field]: [...set].sort() }));
}
async function mtItems(fresh) { return ((await mtGet("metas_items/current", fresh)) || {}).map || {}; }
// NB: Firestore rejects field names like __x__ (reserved), so a single underscore is used
const MT_CUST_KEY = "_CLIENTES_";
const MT_PRIM_KEY = "_PRIMAVERA_"; // SAP customer code -> Primavera code (from the client list)
async function mtTeamRaw(fresh) { return ((await mtGet("metas_team/current", fresh)) || {}).map || {}; }
// salespeople only (the client list is stored in the same record, under a reserved key)
// reserved entries kept in the same record as the team (client list, Primavera codes, review choices): "_NAME_"
function mtIsReserved(k) { return /^_[A-Z]+_$/.test(k); }
const MT_ALIAS_KEY = "_ALIAS_";   // salesperson name (slug) as written in a file -> salesperson in the app
const MT_IGNORE_KEY = "_IGNORAR_"; // customer codes left out of the client list on purpose
async function mtTeam(fresh) { const m = Object.assign({}, await mtTeamRaw(fresh)); Object.keys(m).forEach((k) => { if (mtIsReserved(k)) delete m[k]; }); return m; }
// whole-record write of the team: the keys that supervisor phones write field by field (closed clients, import dates)
// are taken again from the server just before writing, so a flag written meanwhile is not lost
async function mtPutTeam(map) {
    const m = Object.assign({}, map);
    try {
        let snap; try { snap = await db.doc("metas_team/current").get({ source: "server" }); } catch (e) { snap = await db.doc("metas_team/current").get(); }
        const live = (snap && snap.exists && snap.data().map) || {};
        [MT_CLOSED_KEY, MT_IMP_KEY].forEach((k) => { if (live[k]) m[k] = live[k]; else delete m[k]; });
    } catch (e) { }
    await mtPut("metas_team/current", { map: m, updated: new Date().toISOString() });
}
async function mtPrimavera(fresh) { return (await mtTeamRaw(fresh))[MT_PRIM_KEY] || {}; }
async function mtSavePrimavera(prim) {
    const raw = Object.assign({}, await mtTeamRaw(true));
    raw[MT_PRIM_KEY] = prim;
    await mtPutTeam(raw);
}
async function mtCustomers(fresh) { return (await mtTeamRaw(fresh))[MT_CUST_KEY] || {}; }
async function mtSaveCustomers(cust) {
    const raw = Object.assign({}, await mtTeamRaw(true));
    raw[MT_CUST_KEY] = cust;
    await mtPutTeam(raw);
}
// ---- the target calculation: forecast per product split by each seller's share of the last N months ----
async function mtComputeTargets(month) {
    const fc = await mtGet("metas_forecast/" + month, true);
    if (!fc) throw new Error("Não há previsão importada para " + mtMonthLabel(month) + ".");
    const it = await mtItems(true);
    const idx = await mtIndex(true);
    const hm = (idx.salesMonths || []).filter((m) => m < month).sort().reverse().slice(0, MT_HIST_MONTHS);
    if (!hm.length) throw new Error("Não há histórico de vendas antes de " + mtMonthLabel(month) + ".");
    const agg = { p: {}, s: {}, c: {} };
    const add = (lvl, key, sel, q) => { const o = agg[lvl][key] || (agg[lvl][key] = {}); o[sel] = (o[sel] || 0) + q; };
    for (const m of hm) {
        const doc = await mtGet("metas_sales/" + m, true);
        for (const [sel, code, q] of ((doc && doc.rows) || [])) {
            add("p", code, sel, q);
            const i = it[code];
            if (i) { add("s", i.c + "|" + i.s, sel, q); add("c", i.c, sel, q); }
        }
    }
    const share = (o) => {
        if (!o) return null;
        const e = Object.entries(o).filter(([, v]) => v > 0);
        const t = e.reduce((a, [, v]) => a + v, 0);
        return t > 0 ? e.map(([k, v]) => [k, v / t]) : null;
    };
    const rows = [];
    const notDistributed = [];
    for (const [code, boxes] of fc.rows) {
        if (!(boxes > 0)) continue;
        const i = it[code];
        let sh = share(agg.p[code]), basis = "produto";
        if (!sh && i) { sh = share(agg.s[i.c + "|" + i.s]); basis = "subcategoria"; }
        if (!sh && i) { sh = share(agg.c[i.c]); basis = "categoria"; }
        if (!sh) { notDistributed.push(code); continue; }
        const fl = sh.map(([k, f]) => { const v = f * boxes; return [k, Math.floor(v), v - Math.floor(v)]; });
        let rem = Math.round(boxes - fl.reduce((a, x) => a + x[1], 0));
        fl.sort((a, b) => b[2] - a[2]).forEach((x) => { if (rem > 0) { x[1]++; rem--; } });
        for (const [k, v] of fl) if (v > 0) rows.push([k, code, v, basis]);
    }
    const doc = { rows, histMonths: hm.sort(), computed: new Date().toISOString(), notDistributed };
    await mtPut("metas_targets/" + month, doc);
    await mtIndexAdd("targetMonths", [month]);
    return doc;
}
async function mtSaveForecast(month, rows, file) {
    const map = Object.assign({}, await mtItems(true));
    let changed = false;
    for (const [code, b, desc, fam, sub, kgb] of rows) {
        if (b > 0 && (!map[code] || map[code].c === "SEM CATEGORIA")) { const [c, s] = mtGuessCat(desc, fam, sub); map[code] = Object.assign({}, map[code] || {}, { d: (map[code] && map[code].d) || desc, c, s, auto: true }); changed = true; }
        // forecast "Kg per Box" only fills a missing weight (SAP sales weight is preferred)
        if (map[code] && !(map[code].w > 0) && kgb > 0) { map[code] = Object.assign({}, map[code], { w: kgb }); changed = true; }
    }
    if (changed) await mtPut("metas_items/current", { map });
    await mtPut("metas_forecast/" + month, { rows, file, updated: new Date().toISOString() });
}
// products sold but not in the categories file: keep their name so company sales can show them
async function mtAddUnknownItems(names, kg) {
    const map = Object.assign({}, await mtItems(true));
    let n = 0;
    for (const [code, d] of Object.entries(names)) {
        if (!map[code]) { map[code] = { d: d || code, c: "SEM CATEGORIA", s: "SEM CATEGORIA", auto: true }; if (kg && kg[code] > 0) map[code].w = kg[code]; n++; }
    }
    if (n) await mtPut("metas_items/current", { map });
    return n;
}
async function mtMergeWeights(kg, overwrite) {
    const map = Object.assign({}, await mtItems(true));
    let n = 0;
    for (const [code, w] of Object.entries(kg)) {
        if (map[code] && w > 0 && (overwrite || !(map[code].w > 0)) && map[code].w !== w) { map[code] = Object.assign({}, map[code], { w }); n++; }
    }
    if (n) await mtPut("metas_items/current", { map });
    return n;
}
async function mtMergeTeam(entries) {
    // entries: { seller: { sup, ch, mgr, dir, m } } — the most recent month wins
    const cur = Object.assign({}, await mtTeamRaw(true));
    let n = 0;
    for (const [s, v] of Object.entries(entries)) {
        if (mtIsReserved(s)) continue;
        if (!cur[s] || !cur[s].m || v.m >= cur[s].m) { cur[s] = v; n++; }
    }
    await mtPutTeam(cur);
    return n;
}
// ---- Excel reading helpers ----
function mtReadBook(file) {
    return needLib("xlsx").then(() => mtReadBookNow(file));
}
function mtReadBookNow(file) {
    return new Promise((res, rej) => {
        const r = new FileReader();
        r.onload = () => { try { res(XLSX.read(new Uint8Array(r.result), { type: "array", cellDates: true, dense: true })); } catch (e) { rej(e); } };
        r.onerror = () => rej(r.error);
        r.readAsArrayBuffer(file);
    });
}
function mtSheetRows(ws, maxCol) {
    if (!ws || !ws["!ref"]) return [];
    const rg = XLSX.utils.decode_range(ws["!ref"]);
    rg.e.c = Math.min(rg.e.c, maxCol || 90);
    return XLSX.utils.sheet_to_json(ws, { header: 1, range: rg, raw: true, defval: null });
}
function mtFindHeader(rows, need) {
    for (let i = 0; i < Math.min(rows.length, 60); i++) {
        const h = (rows[i] || []).map(mtNorm);
        const idx = {};
        for (const [k, names] of Object.entries(need)) {
            idx[k] = -1;
            for (const nm of names) { const j = h.indexOf(nm); if (j >= 0) { idx[k] = j; break; } }
        }
        if (Object.keys(need).every((k) => idx[k] >= 0 || k.endsWith("_opt"))) return { i, idx };
    }
    return null;
}
function mtToMonth(v) {
    if (v instanceof Date) return v.getFullYear() + "-" + String(v.getMonth() + 1).padStart(2, "0");
    if (typeof v === "number") { const d = XLSX.SSF.parse_date_code(v); return d ? d.y + "-" + String(d.m).padStart(2, "0") : null; }
    const s = String(v || "").trim();
    let m;
    if ((m = s.match(/^(\d{4})-(\d{1,2})/))) return m[1] + "-" + m[2].padStart(2, "0");
    if ((m = s.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})/))) return m[3] + "-" + m[2].padStart(2, "0");
    return null;
}
const mtTick = () => new Promise((r) => setTimeout(r, 60));
// ---- who belongs to a scope ----
// scope: { kind: "seller"|"sup"|"mgr"|"all", name, memberSlugs?: [], alias?: {sapSupSlug: routeSupName} }
function mtScopeMatch(scope, seller, team) {
    const t = team[seller] || {};
    if (!scope || scope.kind === "all") return true;
    if (scope.kind === "seller") return slugify(seller) === slugify(scope.name);
    if (scope.kind === "mgr") return slugify(t.mgr) === slugify(scope.name);
    if (scope.kind === "sup") {
        const ss = slugify(scope.name);
        if (t.sup && slugify(t.sup) === ss) return true;
        if (t.sup && scope.alias && scope.alias[slugify(t.sup)] && slugify(scope.alias[slugify(t.sup)]) === ss) return true;
        return !!(scope.memberSlugs && scope.memberSlugs.includes(slugify(seller)));
    }
    return false;
}
const MT_LEVELS = [["mgr", "Gestor"], ["ch", "Canal"], ["sup", "Supervisor"], ["seller", "Vendedor"]];
function mtLevelsFor(kind) {
    if (kind === "all") return MT_LEVELS;
    if (kind === "mgr") return MT_LEVELS.slice(1);
    if (kind === "sup") return MT_LEVELS.slice(3);
    return [];
}
// ---- small UI pieces ----
function MtBar({ a, t }) {
    const p = t > 0 ? Math.min(a / t, 1) : 0;
    const tone = mtTone(a, t);
    return mtH("div", { className: "h-1.5 bg-stone-200 rounded-full overflow-hidden mt-1" },
        mtH("div", { className: `h-full bg-${tone}-500`, style: { width: (p * 100) + "%" } }));
}
function MtSelect({ label, value, onChange, options }) {
    return mtH("label", { className: "flex-1 min-w-0" },
        mtH("span", { className: "block text-[10px] text-stone-500 uppercase tracking-wide font-semibold mb-0.5" }, label),
        mtH("select", { value, onChange: (e) => onChange(e.target.value), className: "w-full border border-stone-300 rounded-lg px-2 py-2 text-sm bg-white" },
            options.map(([v, l]) => mtH("option", { key: v, value: v }, l))));
}
// multi-select: a button that opens a checklist. Empty selection = "allLabel" (unless "required")
function MtMultiSelect({ label, values, onChange, options, allLabel, required }) {
    const [open, setOpen] = useState(false);
    const sel = new Set(values);
    const names = options.filter(([v]) => sel.has(v)).map(([, l]) => l);
    const summary = names.length === 0 ? (allLabel || "Todos") : names.length <= 2 ? names.join(" + ") : names.length + " selecionados";
    const toggle = (v) => {
        const next = sel.has(v) ? values.filter((x) => x !== v) : [...values, v];
        if (required && next.length === 0) return;
        onChange(options.map(([o]) => o).filter((o) => next.includes(o)));
    };
    return mtH("div", { className: "flex-1 min-w-0 relative" },
        mtH("span", { className: "block text-[10px] text-stone-500 uppercase tracking-wide font-semibold mb-0.5" }, label),
        mtH("button", { type: "button", onClick: () => setOpen(!open), className: `w-full border rounded-lg px-2 py-2 text-sm bg-white text-left flex items-center justify-between gap-1 ${open ? "border-blue-900" : "border-stone-300"}` },
            mtH("span", { className: "truncate" }, summary),
            mtH("span", { className: "text-stone-400 text-xs shrink-0" }, open ? "\u25B2" : "\u25BC")),
        open && mtH("div", { className: "absolute z-30 left-0 right-0 mt-1 bg-white border border-stone-300 rounded-lg shadow-lg" },
            mtH("div", { className: "max-h-64 overflow-y-auto py-1" },
                !required && mtH("button", { type: "button", onClick: () => onChange([]), className: `w-full text-left px-3 py-2 text-sm flex items-center gap-2 ${values.length === 0 ? "font-semibold text-blue-900" : "text-stone-700"}` },
                    mtH("span", { className: `w-4 h-4 rounded border flex items-center justify-center text-[10px] ${values.length === 0 ? "bg-blue-900 border-blue-900 text-white" : "border-stone-400"}` }, values.length === 0 ? "\u2713" : ""), allLabel || "Todos"),
                options.map(([v, l]) => mtH("button", { key: v, type: "button", onClick: () => toggle(v), className: "w-full text-left px-3 py-2 text-sm flex items-center gap-2 text-stone-800 active:bg-stone-100" },
                    mtH("span", { className: `w-4 h-4 rounded border flex items-center justify-center text-[10px] shrink-0 ${sel.has(v) ? "bg-blue-900 border-blue-900 text-white" : "border-stone-400"}` }, sel.has(v) ? "\u2713" : ""),
                    mtH("span", { className: "truncate" }, l)))),
            mtH("button", { type: "button", onClick: () => setOpen(false), className: "w-full border-t border-stone-200 py-2 text-sm font-semibold text-blue-900" }, "OK")));
}
// ---- the main view, used by salesperson / supervisor / manager / owner / admin ----
function MetasView({ scope }) {
    const [idx, setIdx] = useState(null);
    // Admin / Direção can pick several months, categories and subcategories (summed); others pick one
    const multi = scope.kind === "all";
    const [selMonths, setSelMonths] = useState([]);
    const month = selMonths.length ? selMonths[selMonths.length - 1] : null;
    const setMonth = (m) => setSelMonths(m ? [m] : []);
    const [data, setData] = useState(null);
    const [loadingData, setLoadingData] = useState(false);
    const [err, setErr] = useState(null);
    const [cats, setCats] = useState([]);
    const [subs, setSubs] = useState([]);
    const cat = cats.length === 1 ? cats[0] : "";
    const [path, setPath] = useState([]);
    const [openCat, setOpenCat] = useState(null);
    const [openSub, setOpenSub] = useState(null);
    const allowTons = scope.kind === "all";
    const [unit, setUnit] = useState("cx");
    const tons = allowTons && unit === "t";
    useEffect(() => {
        let dead = false;
        (async () => {
            try {
                const i = await mtIndex(true);
                if (dead) return;
                setIdx(i);
                const ms = (i.targetMonths || []).slice().sort().reverse();
                const cur = mtThisMonth();
                setMonth(ms.includes(cur) ? cur : (ms[0] || null));
            } catch (e) { if (!dead) setErr(String(e.message || e)); }
        })();
        return () => { dead = true; };
    }, []);
    const monthsKey = selMonths.slice().sort().join(",");
    useEffect(() => {
        if (!monthsKey) return;
        let dead = false;
        // keep showing the current numbers while the new months load, so an open month list stays open
        setLoadingData(true);
        (async () => {
            try {
                const ms = monthsKey.split(",");
                const [items, team, tds, sds] = await Promise.all([mtItems(false), mtTeam(true), Promise.all(ms.map((m) => mtGet("metas_targets/" + m, true))), Promise.all(ms.map((m) => mtGet("metas_sales/" + m, true)))]);
                // several months: targets and sales are added together
                const targets = { rows: [].concat(...tds.map((d) => (d && d.rows) || [])) };
                const ups = sds.map((d) => d && d.updated).filter(Boolean).sort();
                const sales = { rows: [].concat(...sds.map((d) => (d && d.rows) || [])), updated: ups[ups.length - 1] };
                if (!dead) { setData({ items, team, targets, sales }); setLoadingData(false); }
            } catch (e) { if (!dead) { setErr(String(e.message || e)); setLoadingData(false); } }
        })();
        return () => { dead = true; };
    }, [monthsKey]);
    const levels = mtLevelsFor(scope.kind);
    const calc = useMemo(() => {
        if (!data) return null;
        const { items, team, targets, sales } = data;
        const targetCats = new Set();
        targets.rows.forEach((r) => { const i = items[r[1]]; if (i) targetCats.add(i.c); });
        const inScope = {};
        const ok = (seller) => {
            if (!(seller in inScope)) {
                let v = mtScopeMatch(scope, seller, team);
                if (v) for (const p of path) { const tv = p.key === "seller" ? seller : ((team[seller] || {})[p.key] || "—"); if (tv !== p.val) { v = false; break; } }
                inScope[seller] = v;
            }
            return inScope[seller];
        };
        const catSet = new Set(cats), subSet = new Set(subs);
        const itemOk = (code) => { const i = items[code]; return i && targetCats.has(i.c) && (!catSet.size || catSet.has(i.c)) && (!subSet.size || subSet.has(i.s)); };
        const byCat = {};
        const groups = {};
        const nextLevel = levels[path.length];
        const gkey = (seller) => nextLevel ? (nextLevel[0] === "seller" ? seller : ((team[seller] || {})[nextLevel[0]] || "—")) : null;
        let T = 0, A = 0;
        const noW = {};
        const addRow = (seller, code, v, isT) => {
            if (!ok(seller) || !itemOk(code)) return;
            const i = items[code];
            if (tons) { if (!(i.w > 0)) { noW[code] = true; return; } v = (v * i.w) / 1000; }
            const k = i.c + "|" + i.s;
            const o = byCat[k] || (byCat[k] = { c: i.c, s: i.s, t: 0, a: 0, gs: {} });
            if (isT) { o.t += v; T += v; } else { o.a += v; A += v; }
            const gn = i.g || i.d || code; // item grouping (falls back to the product name)
            const og = o.gs[gn] || (o.gs[gn] = { t: 0, a: 0 });
            if (isT) og.t += v; else og.a += v;
            const g = gkey(seller);
            if (g != null) { const go = groups[g] || (groups[g] = { name: g, t: 0, a: 0, members: new Set() }); if (isT) go.t += v; else go.a += v; go.members.add(seller); }
        };
        targets.rows.forEach((r) => addRow(r[0], r[1], r[2], true));
        sales.rows.forEach((r) => addRow(r[0], r[1], r[2], false));
        const catList = [...targetCats].sort();
        const subList = [...new Set(Object.values(items).filter((i) => targetCats.has(i.c) && (!catSet.size || catSet.has(i.c))).map((i) => i.s))].sort();
        return { T, A, rows: Object.values(byCat).sort((a, b) => a.c.localeCompare(b.c) || a.s.localeCompare(b.s)), groups: Object.values(groups).filter((g) => g.t > 0 || g.a > 0).sort((a, b) => b.t - a.t), nextLevel, cats: catList, subs: subList, noW: Object.keys(noW).length, noWList: Object.keys(noW).map((c) => (items[c] && items[c].d ? items[c].d : c) + " (" + c + ")").sort() };
    }, [data, scope, path, cats, subs, tons]);
    if (err) return mtH("div", { className: "p-4" }, mtH("div", { className: "bg-rose-50 border border-rose-200 text-rose-800 text-sm rounded-lg p-3" }, err));
    if (idx && !month) return mtH("div", { className: "p-4" }, mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-4 text-sm text-stone-500 text-center" }, "Ainda não há metas definidas."));
    if (!calc) return mtH("div", { className: "p-6 text-center text-stone-400 text-sm" }, "A carregar metas...");
    const months = (idx.targetMonths || []).slice().sort().reverse();
    // weeks left: added over the chosen months that are not finished yet
    const w = selMonths.reduce((x, m) => x + mtWeeksLeft(m), 0);
    const F = tons ? mtFmtT : mtFmt;
    const U = tons ? "toneladas" : "caixas";
    const P = Math.max(calc.T - calc.A, 0);
    const tone = mtTone(calc.A, calc.T);
    const updated = data.sales && data.sales.updated;
    const byCat = {};
    calc.rows.forEach((r) => (byCat[r.c] = byCat[r.c] || []).push(r));
    const levelLabel = calc.nextLevel ? calc.nextLevel[1] : null;
    return mtH("div", { className: "p-4 flex flex-col gap-3" },
        allowTons && mtH("div", { className: "flex bg-white border border-stone-200 rounded-xl p-1 gap-1" },
            [["cx", "Caixas"], ["t", "Toneladas"]].map(([k, l]) => mtH("button", { key: k, onClick: () => setUnit(k), className: `flex-1 py-2 rounded-lg text-sm font-semibold ${unit === k ? "bg-blue-900 text-white" : "text-stone-600"}` }, l))),
        tons && calc.noW > 0 && mtH("details", { className: "text-[11px] text-amber-800 bg-amber-50 border border-amber-200 rounded-lg p-2" },
            mtH("summary", { className: "cursor-pointer font-semibold" }, calc.noW + " produto(s) sem peso por caixa ficam fora das toneladas \u2014 toque para ver"),
            mtH("ul", { className: "mt-1 list-disc pl-4" }, calc.noWList.map((n) => mtH("li", { key: n }, n))),
            mtH("div", { className: "mt-1" }, "Corrija o peso em Administra\u00E7\u00E3o \u2192 Metas de vendas \u2192 Produtos (filtro \u201cSem peso\u201d).")),
        mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3 flex flex-col gap-2" },
            mtH("div", { className: "flex gap-2" },
                multi ? mtH(MtMultiSelect, { label: "Mês", values: selMonths, onChange: setSelMonths, required: true, options: months.slice().reverse().map((m) => [m, mtMonthLabel(m)]) })
                    : mtH(MtSelect, { label: "Mês", value: month, onChange: (v) => { setMonth(v); }, options: months.map((m) => [m, mtMonthLabel(m)]) }),
                multi ? mtH(MtMultiSelect, { label: "Categoria", values: cats, onChange: (v) => { setCats(v); setSubs([]); }, allLabel: "Todas", options: calc.cats.map((c) => [c, c]) })
                    : mtH(MtSelect, { label: "Categoria", value: cat, onChange: (v) => { setCats(v ? [v] : []); setSubs([]); }, options: [["", "Todas"], ...calc.cats.map((c) => [c, c])] })),
            multi ? mtH(MtMultiSelect, { label: "Subcategoria", values: subs, onChange: setSubs, allLabel: "Todas", options: calc.subs.map((x) => [x, x]) })
                : mtH(MtSelect, { label: "Subcategoria", value: subs[0] || "", onChange: (v) => setSubs(v ? [v] : []), options: [["", "Todas"], ...calc.subs.map((x) => [x, x])] }),
            mtH("div", { className: "text-[11px] text-stone-400" }, loadingData ? "A atualizar..." : updated ? "Vendas atualizadas em " + new Date(updated).toLocaleString("pt-PT", { dateStyle: "short", timeStyle: "short" }) : "Ainda sem vendas deste mês")),
        path.length > 0 && mtH("div", { className: "flex flex-wrap items-center gap-1 text-xs" },
            mtH("button", { onClick: () => setPath([]), className: "px-2 py-1 rounded bg-white border border-stone-200 text-blue-900 font-semibold" }, "Início"),
            path.map((p, i) => mtH(React.Fragment, { key: i },
                mtH("span", { className: "text-stone-400" }, "›"),
                mtH("button", { onClick: () => setPath(path.slice(0, i + 1)), className: `px-2 py-1 rounded border font-semibold ${i === path.length - 1 ? "bg-blue-900 text-white border-blue-900" : "bg-white border-stone-200 text-blue-900"}` }, p.val)))),
        mtH("div", { className: "grid grid-cols-2 gap-2" },
            mtH("div", { className: "bg-white rounded-xl border border-stone-200 p-3" }, mtH("div", { className: "text-[10px] text-stone-500 uppercase tracking-wide font-semibold" }, "Meta"), mtH("div", { className: "text-xl font-bold text-stone-900" }, F(calc.T)), mtH("div", { className: "text-[10px] text-stone-400" }, U)),
            mtH("div", { className: "bg-white rounded-xl border border-stone-200 p-3" }, mtH("div", { className: "text-[10px] text-stone-500 uppercase tracking-wide font-semibold" }, "Realizado"), mtH("div", { className: "text-xl font-bold text-stone-900" }, F(calc.A)), mtH("div", { className: "text-[10px] text-stone-400" }, U)),
            mtH("div", { className: "bg-white rounded-xl border border-stone-200 p-3" }, mtH("div", { className: "text-[10px] text-stone-500 uppercase tracking-wide font-semibold" }, "Pendente"), mtH("div", { className: "text-xl font-bold text-stone-900" }, F(P)), mtH("div", { className: "text-[10px] text-stone-400" }, U)),
            mtH("div", { className: "bg-white rounded-xl border border-stone-200 p-3" }, mtH("div", { className: "text-[10px] text-stone-500 uppercase tracking-wide font-semibold" }, "Atingido"), mtH("div", { className: `text-xl font-bold text-${tone}-600` }, mtPct(calc.A, calc.T)), mtH(MtBar, { a: calc.A, t: calc.T }))),
        mtH("div", { className: "bg-stone-900 text-white rounded-xl p-3 text-center" },
            mtH("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Necessário por semana"),
            mtH("div", { className: "text-2xl font-bold text-amber-400" }, w ? F(P / w) + (tons ? " t" : " caixas") : "—"),
            mtH("div", { className: "text-[11px] text-stone-400" }, w ? w + (w === 1 ? " semana restante" : " semanas restantes") + (selMonths.length > 1 ? " nos meses escolhidos" : " no mês") : (selMonths.length > 1 ? "Meses terminados" : "Mês terminado"))),
        calc.nextLevel && calc.groups.length > 0 && mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3" },
            mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-1" }, "Por " + levelLabel.toLowerCase() + " · toque para abrir"),
            calc.groups.map((g) => {
                const gt = mtTone(g.a, g.t);
                return mtH("button", { key: g.name, onClick: () => setPath([...path, { key: calc.nextLevel[0], val: g.name }]), className: "w-full text-left py-2 border-b border-stone-100 last:border-0 active:bg-stone-50" },
                    mtH("div", { className: "flex items-center justify-between gap-2" },
                        mtH("div", { className: "min-w-0" },
                            mtH("div", { className: "text-sm font-semibold text-stone-800 truncate" }, g.name),
                            mtH("div", { className: "text-[11px] text-stone-500" }, F(g.a) + " / " + F(g.t) + " · falta " + F(Math.max(g.t - g.a, 0)) + (calc.nextLevel[0] !== "seller" ? " · " + g.members.size + " vend." : ""))),
                        mtH("div", { className: `text-sm font-bold text-${gt}-600 shrink-0` }, mtPct(g.a, g.t))),
                    mtH(MtBar, { a: g.a, t: g.t }));
            })),
        mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3" },
            mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-1" }, "Por categoria"),
            calc.rows.length === 0 ? mtH("div", { className: "text-sm text-stone-400 py-2" }, "Sem metas para esta seleção.") :
                mtH("table", { className: "w-full text-xs" },
                    mtH("thead", null, mtH("tr", { className: "text-stone-400" },
                        mtH("th", { className: "text-left font-semibold py-1" }, ""),
                        mtH("th", { className: "text-right font-semibold" }, "Meta"),
                        mtH("th", { className: "text-right font-semibold" }, "Real."),
                        mtH("th", { className: "text-right font-semibold" }, "Pend."),
                        mtH("th", { className: "text-right font-semibold" }, "%"),
                        mtH("th", { className: "text-right font-semibold" }, "/sem"))),
                    mtH("tbody", null, Object.entries(byCat).map(([c, rs]) => {
                        const t = rs.reduce((x, r) => x + r.t, 0), a = rs.reduce((x, r) => x + r.a, 0), p = Math.max(t - a, 0);
                        const open = openCat === c || cats.length === 1;
                        return mtH(React.Fragment, { key: c },
                            mtH("tr", { className: "bg-emerald-50 font-bold cursor-pointer", onClick: () => setOpenCat(openCat === c ? null : c) },
                                mtH("td", { className: "py-1.5 px-1 text-left" }, (open ? "▾ " : "▸ ") + c),
                                mtH("td", { className: "text-right" }, F(t)), mtH("td", { className: "text-right" }, F(a)), mtH("td", { className: "text-right" }, F(p)),
                                mtH("td", { className: `text-right text-${mtTone(a, t)}-600` }, mtPct(a, t)), mtH("td", { className: "text-right px-1" }, w ? F(p / w) : "—")),
                            open && rs.map((r) => {
                                const pp = Math.max(r.t - r.a, 0);
                                const sk = r.c + "|" + r.s;
                                const gl = Object.entries(r.gs || {}).filter(([, v]) => v.t || v.a).sort((x, y) => y[1].t - x[1].t);
                                const subOpen = openSub === sk;
                                return mtH(React.Fragment, { key: r.s },
                                    mtH("tr", { className: "border-b border-stone-100 cursor-pointer", onClick: () => setOpenSub(subOpen ? null : sk) },
                                        mtH("td", { className: "py-1.5 pl-3 text-left text-stone-700 font-semibold" }, (gl.length ? (subOpen ? "▾ " : "▸ ") : "") + r.s),
                                        mtH("td", { className: "text-right" }, F(r.t)), mtH("td", { className: "text-right" }, F(r.a)), mtH("td", { className: "text-right" }, F(pp)),
                                        mtH("td", { className: `text-right font-semibold text-${mtTone(r.a, r.t)}-600` }, mtPct(r.a, r.t)), mtH("td", { className: "text-right px-1" }, w ? F(pp / w) : "—")),
                                    subOpen && gl.map(([gn, v]) => {
                                        const gp = Math.max(v.t - v.a, 0);
                                        return mtH("tr", { key: gn, className: "border-b border-stone-50 bg-stone-50 text-stone-600" },
                                            mtH("td", { className: "py-1 pl-7 pr-1 text-left text-[11px] whitespace-normal leading-tight" }, gn),
                                            mtH("td", { className: "text-right text-[11px]" }, F(v.t)), mtH("td", { className: "text-right text-[11px]" }, F(v.a)), mtH("td", { className: "text-right text-[11px]" }, F(gp)),
                                            mtH("td", { className: `text-right text-[11px] text-${mtTone(v.a, v.t)}-600` }, mtPct(v.a, v.t)), mtH("td", { className: "text-right px-1 text-[11px]" }, w ? F(gp / w) : "—"));
                                    }));
                            }));
                    }))),
            mtH("div", { className: "text-[10px] text-stone-400 mt-2" }, "Toque na categoria e depois na subcategoria para ver o Item Grouping · Pendente = Meta − Realizado · /sem = Pendente ÷ semanas restantes")));
}
// ======================= METAS: RANKING (build ranking-foco-1) =======================
// % of target achieved vs % of the month gone. Salesperson: only her own position. Supervisor: own team + team position.
// Gestor de Canal: his channels. Admin / Direção: everything, by channel group, salespeople or supervisors, Excel.
const MT_GRP_LABEL = { informal: "Informal Luanda", prov: "Províncias", cashvan: "Cash Van", formal: "Formal" };
const MT_GRP_ORDER = ["informal", "prov", "cashvan", "formal"];
function mtMonthFrac(month, updated) {
    const cur = mtThisMonth();
    if (month < cur) return { f: 1, day: null };
    if (month > cur) return { f: 0, day: null };
    const [y, m] = month.split("-").map(Number), dim = new Date(y, m, 0).getDate();
    let d = new Date().getDate();
    if (updated) { const u = new Date(updated); if (u.getFullYear() === y && u.getMonth() + 1 === m) d = u.getDate(); }
    return { f: Math.min(1, d / dim), day: d + "/" + String(m).padStart(2, "0") };
}
// status vs. the month line: more than 5 points above = ahead, within 5 = on pace, more than 5 below = behind
function mtPace(p, f) { const d = (p - f) * 100; return d > 5 ? ["À frente", "emerald"] : d < -5 ? ["Atrás", "rose"] : ["No ritmo", "amber"]; }
const MT_PACE_CHIP = { emerald: "bg-emerald-50 text-emerald-700 border-emerald-200", amber: "bg-amber-50 text-amber-800 border-amber-200", rose: "bg-rose-50 text-rose-700 border-rose-200" };
function mtOrd(n) { return n + "º"; }
// boxes needed so that (A + x) / T is above pct
function mtGapTo(me, pct) { return Math.max(1, Math.floor(pct * me.T - me.A) + 1); }
function mtRankData(data, cat, scope) {
    const { items, team, targets, sales } = data;
    const mgr = {};
    Object.values(team).forEach((t) => { if (t && t.mgr) mgr[slugify(t.mgr)] = 1; if (t && t.dir) mgr[slugify(t.dir)] = 1; });
    const targetCats = new Set();
    targets.rows.forEach((r) => { const i = items[r[1]]; if (i) targetCats.add(i.c); });
    const per = {};
    const add = (seller, code, v, isT) => {
        const i = items[code];
        if (!i || !targetCats.has(i.c) || !team[seller] || mgr[slugify(seller)]) return;
        const o = per[seller] || (per[seller] = { name: seller, T: 0, A: 0, byC: {} });
        const c = o.byC[i.c] || (o.byC[i.c] = { T: 0, A: 0 });
        if (isT) { c.T += v; } else { c.A += v; }
        if (!cat || i.c === cat) { if (isT) o.T += v; else o.A += v; }
    };
    targets.rows.forEach((r) => add(r[0], r[1], r[2], true));
    sales.rows.forEach((r) => add(r[0], r[1], r[2], false));
    const alias = (scope && scope.alias) || {};
    const supOf = (t) => (t.sup && alias[slugify(t.sup)]) || t.sup || "—";
    // accounts whose supervisor is a manager/director (e.g. RIDA: CASH CUSTOMER, CORPORATE - DISTRIBUIDORES VENDAS)
    // are distributor / cash accounts, not salespeople: left out of the ranking (Formal keeps its manager-led sellers)
    const sellers = Object.values(per).filter((o) => o.T > 0).map((o) => {
        const t = team[o.name] || {};
        return Object.assign(o, { p: o.A / o.T, grp: lgTabOf(t.ch), ch: t.ch || "", sup: supOf(t), supRaw: t.sup || "", mgr: t.mgr || "" });
    }).filter((o) => { const t = team[o.name] || {}, ss = slugify(o.supRaw); return o.grp === "formal" || !(mgr[ss] || (ss && (ss === slugify(t.mgr) || ss === slugify(t.dir)))); });
    const byPct = (a, b) => (b.p - a.p) || (b.A - a.A) || a.name.localeCompare(b.name);
    const groups = {};
    sellers.forEach((s) => (groups[s.grp] = groups[s.grp] || []).push(s));
    Object.values(groups).forEach((g) => { g.sort(byPct); g.forEach((s, i) => { s.pos = i + 1; s.n = g.length; }); });
    return { sellers, groups, cats: [...targetCats].sort(), byPct };
}
function mtSupRows(list, keyOf) {
    const m = {};
    list.forEach((s) => { const k = keyOf(s); const o = m[k] || (m[k] = { name: k, T: 0, A: 0, members: [] }); o.T += s.T; o.A += s.A; o.members.push(s); });
    return Object.values(m).filter((o) => o.T > 0).map((o) => Object.assign(o, { p: o.A / o.T })).sort((a, b) => (b.p - a.p) || (b.A - a.A) || a.name.localeCompare(b.name));
}
function MtPaceBar({ p, f }) {
    const tone = mtPace(p, f)[1];
    return mtH("div", { className: "relative h-1.5 bg-stone-200 rounded-full mt-1" },
        mtH("div", { className: `h-full rounded-full bg-${tone}-500`, style: { width: Math.min(100, p * 100) + "%" } }),
        mtH("div", { className: "absolute bg-stone-900 rounded-sm", style: { left: "calc(" + Math.min(100, f * 100) + "% - 1px)", top: "-3px", bottom: "-3px", width: "2px" } }));
}
function MtRankRow({ s, f, pos, sub, me, onClick, open }) {
    const [lbl, tone] = mtPace(s.p, f);
    const medal = pos === 1 ? "🥇" : pos === 2 ? "🥈" : pos === 3 ? "🥉" : String(pos);
    return mtH(onClick ? "button" : "div", { onClick, className: "w-full text-left py-2 border-b border-stone-100 last:border-0 " + (me ? "bg-amber-50 -mx-3 px-3 border-l-4 border-l-amber-500 " : "") + (onClick ? "active:bg-stone-50" : "") },
        mtH("div", { className: "flex items-center gap-2" },
            mtH("div", { className: "w-6 text-xs font-bold text-center shrink-0 " + (pos <= 3 ? "text-amber-600" : "text-stone-400") }, medal),
            mtH("div", { className: "min-w-0 flex-1" },
                mtH("div", { className: "flex items-center gap-1.5 min-w-0" },
                    mtH("div", { className: "text-xs font-semibold text-stone-800 truncate" }, (onClick ? (open ? "▾ " : "▸ ") : "") + s.name),
                    mtH("span", { className: "text-[9px] font-semibold px-1 py-0.5 rounded border shrink-0 " + MT_PACE_CHIP[tone] }, lbl)),
                mtH(MtPaceBar, { p: s.p, f }),
                mtH("div", { className: "text-[10px] text-stone-500 mt-0.5" }, mtFmt(s.A) + " / " + mtFmt(s.T) + " cx" + (sub ? " · " + sub : ""))),
            mtH("div", { className: "text-sm font-bold text-stone-900 w-11 text-right shrink-0" }, Math.round(s.p * 100) + "%")));
}
function MetasWithRank({ scope }) {
    const [v, setV] = useState("meta");
    const first = scope.kind === "seller" ? "A minha meta" : scope.kind === "sup" ? "Equipa" : "Painel";
    return mtH("div", null,
        mtH("div", { className: "px-4 pt-4" },
            mtH("div", { className: "flex bg-white border border-stone-200 rounded-xl p-1 text-xs font-semibold" },
                [["meta", first], ["rank", "🏆 Ranking"]].map(([k, l]) => mtH("button", { key: k, onClick: () => setV(k), className: "flex-1 py-2 rounded-lg " + (v === k ? "bg-stone-900 text-white" : "text-stone-500") }, l)))),
        v === "meta" ? mtH(MetasView, { scope }) : mtH(MtRanking, { scope }));
}
function MtRanking({ scope }) {
    const [months, setMonths] = useState(null);
    const [month, setMonth] = useState(null);
    const [data, setData] = useState(null);
    const [err, setErr] = useState(null);
    const [cat, setCat] = useState("");
    const [grp, setGrp] = useState(() => { try { return localStorage.getItem("mtRankGrp") || ""; } catch (e) { return ""; } });
    // Direção: only the channel ranking (no salespeople / supervisors lists)
    const dirOnly = scope.kind === "all" && scope.name === "Direção";
    const [view, setView] = useState(dirOnly ? "chans" : "sellers");
    const [openSup, setOpenSup] = useState(null);
    useEffect(() => {
        let dead = false;
        mtIndex(true).then((i) => {
            if (dead) return;
            const ms = (i.targetMonths || []).slice().sort().reverse();
            setMonths(ms);
            const cur = mtThisMonth();
            setMonth(ms.includes(cur) ? cur : (ms[0] || null));
        }).catch((e) => { if (!dead) setErr(String(e.message || e)); });
        return () => { dead = true; };
    }, []);
    useEffect(() => {
        if (!month) return;
        let dead = false; setData(null);
        Promise.all([mtItems(false), mtTeam(true), mtGet("metas_targets/" + month, true), mtGet("metas_sales/" + month, true)]).then(([items, team, td, sd]) => {
            if (!dead) setData({ items, team, targets: { rows: (td && td.rows) || [] }, sales: { rows: (sd && sd.rows) || [], updated: sd && sd.updated } });
        }).catch((e) => { if (!dead) setErr(String(e.message || e)); });
        return () => { dead = true; };
    }, [month]);
    const rd = useMemo(() => data ? mtRankData(data, cat, scope) : null, [data, cat, scope]);
    const allCat = useMemo(() => data ? mtRankData(data, "", scope) : null, [data, scope]);
    // categories this person (or team / channel) really has targets in
    const myCats = useMemo(() => {
        if (!allCat) return [];
        let mine = scope.kind === "all" ? allCat.sellers : allCat.sellers.filter((s) => mtScopeMatch(scope, s.name, data.team));
        if ((scope.kind === "all" || scope.kind === "mgr") && view !== "chans") { // only the channel group on screen
            const gs = MT_GRP_ORDER.filter((g) => mine.some((s) => s.grp === g)); const g0 = gs.includes(grp) ? grp : gs[0];
            mine = mine.filter((s) => s.grp === g0);
        }
        const set = new Set();
        mine.forEach((s) => Object.keys(s.byC).forEach((c) => { if (s.byC[c].T > 0) set.add(c); }));
        return [...set].sort();
    }, [allCat, scope, data, grp, view]);
    useEffect(() => { if (cat && myCats.length && !myCats.includes(cat)) setCat(""); }, [myCats, cat]);
    if (err) return mtH("div", { className: "p-4" }, mtH("div", { className: "bg-rose-50 border border-rose-200 text-rose-800 text-sm rounded-lg p-3" }, err));
    if (months && !month) return mtH("div", { className: "p-4" }, mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-4 text-sm text-stone-500 text-center" }, "Ainda não há metas definidas."));
    if (!rd) return mtH("div", { className: "p-6 text-center text-stone-400 text-sm" }, "A carregar ranking...");
    const { f, day } = mtMonthFrac(month, data.sales.updated);
    const fPct = Math.round(f * 100);
    const filters = mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3 flex flex-col gap-2" },
        mtH("div", { className: "flex gap-2" },
            mtH(MtSelect, { label: "Mês", value: month, onChange: (m) => { setMonth(m); }, options: months.map((m) => [m, mtMonthLabel(m)]) }),
            mtH(MtSelect, { label: "Categoria", value: cat, onChange: setCat, options: [["", "Todas"], ...myCats.map((c) => [c, c])] })),
        mtH("div", { className: "text-[11px] text-stone-400" }, (data.sales.updated ? "Vendas atualizadas em " + new Date(data.sales.updated).toLocaleDateString("pt-PT") : "Ainda sem vendas deste mês") + " · ┃ = " + fPct + "% do mês" + (day ? " (até " + day + ")" : "")));
    const legend = mtH("div", { className: "text-[10px] text-stone-400 px-1" }, "Ordem pela % da meta atingida. À frente = mais de 5 pontos acima da linha do mês · No ritmo = até 5 pontos · Atrás = mais de 5 pontos abaixo.");
    // ---------- salesperson: own position only ----------
    if (scope.kind === "seller") {
        const me = rd.sellers.find((s) => slugify(s.name) === slugify(scope.name));
        const meAll = allCat && allCat.sellers.find((s) => slugify(s.name) === slugify(scope.name));
        let body;
        if (!me) body = mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-4 text-sm text-stone-500 text-center" }, cat ? "Sem meta em " + cat + " neste mês." : "Sem meta neste mês.");
        else {
            const list = rd.groups[me.grp], prev = me.pos > 1 ? list[me.pos - 2] : null;
            const [lbl, tone] = mtPace(me.p, f);
            const catPos = meAll ? myCats.map((c) => {
                const r = mtRankData(data, c, scope).sellers.find((s) => slugify(s.name) === slugify(scope.name));
                return r ? { c, r } : null;
            }).filter(Boolean) : [];
            body = mtH(React.Fragment, null,
                mtH("div", { className: "bg-stone-900 text-white rounded-xl p-3" },
                    mtH("div", { className: "flex items-center justify-between gap-2" },
                        mtH("div", null,
                            mtH("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "A tua posição · " + MT_GRP_LABEL[me.grp] + (cat ? " · " + cat : "")),
                            mtH("div", { className: "text-3xl font-bold text-amber-400" }, mtOrd(me.pos), mtH("span", { className: "text-base text-stone-400 font-semibold" }, " de " + me.n))),
                        mtH("div", { className: "text-right" },
                            mtH("div", { className: "text-xl font-bold" }, Math.round(me.p * 100) + "%"),
                            mtH("div", { className: "text-[11px] text-stone-400" }, "da meta · mês " + fPct + "%"))),
                    mtH("div", { className: "mt-2" }, mtH("span", { className: "text-[10px] font-semibold px-1.5 py-0.5 rounded border " + MT_PACE_CHIP[tone] }, lbl)),
                    mtH("div", { className: "text-[12px] text-stone-300 mt-2" }, prev ? mtH(React.Fragment, null, "Faltam ", mtH("b", { className: "text-white" }, mtFmt(mtGapTo(me, prev.p)) + " caixas"), " para passar ao " + mtOrd(prev.pos) + " lugar.") : "Estás em 1º lugar. Continua assim!")),
                catPos.length > 1 && mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3" },
                    mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-1" }, "Posição por categoria · toque para escolher"),
                    catPos.map(({ c, r }) => mtH("button", { key: c, onClick: () => setCat(cat === c ? "" : c), className: "w-full text-left py-2 border-b border-stone-100 last:border-0 " + (cat === c ? "bg-amber-50 -mx-3 px-3" : "") },
                        mtH("div", { className: "flex items-center justify-between gap-2" },
                            mtH("div", { className: "text-xs font-semibold text-stone-800 truncate" }, c),
                            mtH("div", { className: "text-xs text-stone-500 shrink-0" }, mtH("b", { className: "text-stone-900" }, mtOrd(r.pos)), " de " + r.n + " · " + Math.round(r.p * 100) + "%")),
                        mtH(MtPaceBar, { p: r.p, f })))));
        }
        return mtH("div", { className: "p-4 flex flex-col gap-3" }, filters, body, legend);
    }
    // ---------- supervisor: own team + team position ----------
    if (scope.kind === "sup") {
        const mine = (s) => mtScopeMatch(scope, s.name, data.team);
        const team = rd.sellers.filter(mine).sort(rd.byPct);
        const supPos = (r) => {
            const tm = r.sellers.filter(mine); if (!tm.length) return null;
            const ct = {}; tm.forEach((s) => { ct[s.grp] = (ct[s.grp] || 0) + 1; });
            const gg = Object.keys(ct).sort((a, b) => ct[b] - ct[a])[0];
            const ss = mtSupRows(r.groups[gg], (s) => mine(s) ? "\u0000me" : slugify(s.sup));
            const i = ss.findIndex((o) => o.name === "\u0000me");
            return i < 0 ? null : { pos: i + 1, n: ss.length, row: ss[i] };
        };
        const supCats = myCats.map((c) => { const r = supPos(mtRankData(data, c, scope)); return r ? { c, r } : null; }).filter(Boolean);
        if (!team.length) return mtH("div", { className: "p-4 flex flex-col gap-3" }, filters, mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-4 text-sm text-stone-500 text-center" }, "A sua equipa não tem metas" + (cat ? " em " + cat : "") + " neste mês."));
        const cnt = {}; team.forEach((s) => { cnt[s.grp] = (cnt[s.grp] || 0) + 1; });
        const g = Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a])[0];
        const ME = "\u0000me";
        const sups = mtSupRows(rd.groups[g], (s) => mine(s) ? ME : slugify(s.sup));
        const myPos = sups.findIndex((o) => o.name === ME) + 1, mineRow = sups[myPos - 1];
        const [lbl, tone] = mtPace(mineRow.p, f);
        return mtH("div", { className: "p-4 flex flex-col gap-3" }, filters,
            mtH("div", { className: "bg-stone-900 text-white rounded-xl p-3" },
                mtH("div", { className: "flex items-center justify-between gap-2" },
                    mtH("div", null,
                        mtH("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "A tua equipa · " + MT_GRP_LABEL[g] + (cat ? " · " + cat : "")),
                        mtH("div", { className: "text-3xl font-bold text-amber-400" }, mtOrd(myPos), mtH("span", { className: "text-base text-stone-400 font-semibold" }, " de " + sups.length + " supervisores"))),
                    mtH("div", { className: "text-right" },
                        mtH("div", { className: "text-xl font-bold" }, Math.round(mineRow.p * 100) + "%"),
                        mtH("div", { className: "text-[11px] text-stone-400" }, "da meta · mês " + fPct + "%"))),
                mtH("div", { className: "mt-2" }, mtH("span", { className: "text-[10px] font-semibold px-1.5 py-0.5 rounded border " + MT_PACE_CHIP[tone] }, lbl)),
                mtH("div", { className: "text-[12px] text-stone-300 mt-2" }, myPos > 1 ? mtH(React.Fragment, null, "Faltam ", mtH("b", { className: "text-white" }, mtFmt(mtGapTo(mineRow, sups[myPos - 2].p)) + " caixas"), " para a equipa passar ao " + mtOrd(myPos - 1) + " lugar.") : "A tua equipa está em 1º lugar.")),
            supCats.length > 1 && mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3" },
                mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-1" }, "Posição da equipa por categoria · toque para escolher"),
                supCats.map(({ c, r }) => mtH("button", { key: c, onClick: () => setCat(cat === c ? "" : c), className: "w-full text-left py-2 border-b border-stone-100 last:border-0 " + (cat === c ? "bg-amber-50 -mx-3 px-3" : "") },
                    mtH("div", { className: "flex items-center justify-between gap-2" },
                        mtH("div", { className: "text-xs font-semibold text-stone-800 truncate" }, c),
                        mtH("div", { className: "text-xs text-stone-500 shrink-0" }, mtH("b", { className: "text-stone-900" }, mtOrd(r.pos)), " de " + r.n + " · " + Math.round(r.row.p * 100) + "%")),
                    mtH(MtPaceBar, { p: r.row.p, f })))),
            mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3" },
                mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-1" }, "A tua equipa" + (cat ? " · " + cat : "")),
                team.map((s, i) => mtH(MtRankRow, { key: s.name, s, f, pos: i + 1, sub: mtOrd(s.pos) + " de " + s.n + " no canal" }))),
            legend);
    }
    // ---------- Gestor de Canal / Admin / Direção ----------
    const inScope = rd.sellers.filter((s) => scope.kind === "all" || mtScopeMatch(scope, s.name, data.team));
    const allIn = allCat.sellers.filter((s) => scope.kind === "all" || mtScopeMatch(scope, s.name, data.team));
    const grps = MT_GRP_ORDER.filter((g) => allIn.some((s) => s.grp === g));
    const G = grps.includes(grp) ? grp : grps[0];
    const pickGrp = (g) => { setGrp(g); setOpenSup(null); try { localStorage.setItem("mtRankGrp", g); } catch (e) { } };
    const list = inScope.filter((s) => s.grp === G).sort(rd.byPct);
    const sups = mtSupRows(list, (s) => s.supRaw || "—");
    // channel vs channel (each province on its own), across all channel groups
    const chans = mtSupRows(inScope, (s) => s.ch || "—").map((o) => Object.assign(o, { label: mtChannelLabel(o.name) }));
    const isCh = view === "chans";
    const counts = { emerald: 0, amber: 0, rose: 0 };
    list.forEach((s) => { counts[mtPace(s.p, f)[1]]++; });
    const exportXls = () => { if (!window.XLSX) { needLib("xlsx").then(() => exportXls()).catch(libFail); return; }
        const wb = XLSX.utils.book_new();
        const head = ["Mês: " + mtMonthLabel(month), "Categoria: " + (cat || "Todas"), "% do mês: " + fPct + "%" + (day ? " (até " + day + ")" : "")];
        grps.forEach((g) => {
            const l = inScope.filter((s) => s.grp === g).sort(rd.byPct);
            const aoa = [head, [], ["Posição", "Vendedor", "Supervisor", "Canal", "Meta (cx)", "Realizado (cx)", "% Atingido", "Situação"]];
            l.forEach((s, i) => aoa.push([i + 1, s.name, s.supRaw, s.ch, Math.round(s.T), Math.round(s.A), Math.round(s.p * 1000) / 10, mtPace(s.p, f)[0]]));
            aoa.push([], ["Posição", "Supervisor", "Vendedores", "", "Meta (cx)", "Realizado (cx)", "% Atingido", "Situação"]);
            mtSupRows(l, (s) => s.supRaw || "—").forEach((o, i) => aoa.push([i + 1, o.name, o.members.length, "", Math.round(o.T), Math.round(o.A), Math.round(o.p * 1000) / 10, mtPace(o.p, f)[0]]));
            const ws = XLSX.utils.aoa_to_sheet(aoa);
            ws["!cols"] = [{ wch: 8 }, { wch: 30 }, { wch: 22 }, { wch: 18 }, { wch: 10 }, { wch: 13 }, { wch: 11 }, { wch: 10 }];
            XLSX.utils.book_append_sheet(wb, ws, MT_GRP_LABEL[g]);
        });
        const ac = [head, [], ["Posição", "Canal", "Vendedores", "Meta (cx)", "Realizado (cx)", "% Atingido", "Situação"]];
        chans.forEach((o, i) => ac.push([i + 1, o.label, o.members.length, Math.round(o.T), Math.round(o.A), Math.round(o.p * 1000) / 10, mtPace(o.p, f)[0]]));
        const wsc = XLSX.utils.aoa_to_sheet(ac); wsc["!cols"] = [{ wch: 8 }, { wch: 24 }, { wch: 11 }, { wch: 10 }, { wch: 13 }, { wch: 11 }, { wch: 10 }];
        XLSX.utils.book_append_sheet(wb, wsc, "Canais");
        XLSX.writeFile(wb, "Ranking_" + month + (cat ? "_" + slugify(cat) : "") + ".xlsx");
    };
    return mtH("div", { className: "p-4 flex flex-col gap-3" },
        !isCh && grps.length > 1 && mtH("div", { className: "flex gap-1.5 flex-wrap" }, grps.map((g) => mtH("button", { key: g, onClick: () => pickGrp(g), className: "px-2.5 py-1 rounded-full text-[11px] font-semibold " + (g === G ? "bg-stone-900 text-white" : "bg-white border border-stone-300 text-stone-600") }, MT_GRP_LABEL[g] + " · " + allIn.filter((s) => s.grp === g).length))),
        filters,
        !dirOnly && mtH("div", { className: "flex bg-white border border-stone-200 rounded-xl p-1 text-xs font-semibold" },
            [["sellers", "Vendedores"], ["sups", "Supervisores"]].concat(chans.length > 1 ? [["chans", "Canais"]] : []).map(([k, l]) => mtH("button", { key: k, onClick: () => setView(k), className: "flex-1 py-2 rounded-lg " + (view === k ? "bg-blue-900 text-white" : "text-stone-500") }, l))),
        isCh ? mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3" },
            mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-1" }, "Canais · toque para ver os vendedores"),
            chans.map((o, i) => mtH(React.Fragment, { key: o.name },
                mtH(MtRankRow, { s: Object.assign({}, o, { name: o.label }), f, pos: i + 1, sub: o.members.length + (o.members.length === 1 ? " vendedor" : " vendedores"), open: openSup === "ch:" + o.name, onClick: () => setOpenSup(openSup === "ch:" + o.name ? null : "ch:" + o.name) }),
                openSup === "ch:" + o.name && mtH("div", { className: "pl-6 pb-1 bg-stone-50 -mx-3 px-3" }, o.members.slice().sort(rd.byPct).map((s, j) => mtH(MtRankRow, { key: s.name, s, f, pos: j + 1, sub: s.supRaw })))))) :
        list.length === 0 ? mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-4 text-sm text-stone-500 text-center" }, "Sem metas para esta seleção.") :
            mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3" },
                mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-1" }, (view === "sellers" ? "Vendedores" : "Supervisores · toque para ver a equipa") + " · " + MT_GRP_LABEL[G]),
                view === "sellers" ? list.map((s, i) => mtH(MtRankRow, { key: s.name, s, f, pos: i + 1, sub: s.supRaw }))
                    : sups.map((o, i) => mtH(React.Fragment, { key: o.name },
                        mtH(MtRankRow, { s: o, f, pos: i + 1, sub: o.members.length + (o.members.length === 1 ? " vendedor" : " vendedores"), open: openSup === o.name, onClick: () => setOpenSup(openSup === o.name ? null : o.name) }),
                        openSup === o.name && mtH("div", { className: "pl-6 pb-1 bg-stone-50 -mx-3 px-3" }, o.members.slice().sort(rd.byPct).map((s) => mtH(MtRankRow, { key: s.name, s, f, pos: s.pos, sub: mtOrd(s.pos) + " de " + s.n + " no canal" })))))),
        !isCh && list.length > 0 && mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3" },
            mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-2" }, "Resumo · " + MT_GRP_LABEL[G]),
            mtH("div", { className: "grid grid-cols-3 gap-2 text-center" },
                [["emerald", "À frente"], ["amber", "No ritmo"], ["rose", "Atrás"]].map(([t, l]) => mtH("div", { key: t, className: `bg-${t}-50 border border-${t}-200 rounded-lg py-2` },
                    mtH("div", { className: `text-lg font-bold text-${t}-700` }, counts[t]),
                    mtH("div", { className: `text-[10px] font-semibold text-${t}-700` }, l))))),
        (isCh ? chans.length > 0 : list.length > 0) && mtH("button", { onClick: exportXls, className: "w-full bg-emerald-600 text-white rounded-lg py-2.5 text-sm font-semibold active:bg-emerald-700" }, "⬇ Exportar ranking (Excel)"),
        legend);
}

// ======================= PRODUTOS FOCO: verificação na visita + relatório de ruptura (build ranking-foco-1) =======================
// The visit record keeps focus: [{p: product name, s: "v" (tem) | "x" (em falta)}]. Required before "Terminar Visita".
const MT_FOCUS_START = "2026-10-10"; // first day the check exists: the report never reads older days
function mtFocusMap(arr) { const m = {}; (arr || []).forEach((x) => { if (x && x.p) m[x.p] = x.s; }); return m; }
function mtFocusDone(names, arr) { const m = mtFocusMap(arr); return names.filter((n) => m[n] === "v" || m[n] === "x").length; }
function mtFocusLast(slug, clientId, names) {
    const lf = ((typeof window !== "undefined" && window.__mtLF) || {})[slug] || {};
    const r = lf[clientId];
    if (!r) return null;
    const act = new Set(names || []);
    return { d: r.d, miss: (r.miss || []).filter((n) => act.has(n)) };
}
function MtFocusCheck({ names, value, onChange, last }) {
    const m = mtFocusMap(value);
    const done = names.filter((n) => m[n]).length;
    const set = (n, s) => {
        const nm = Object.assign({}, m);
        if (nm[n] === s) delete nm[n]; else nm[n] = s;
        onChange(names.filter((k) => nm[k]).map((k) => ({ p: k, s: nm[k] })));
    };
    const complete = done === names.length;
    return mtH("div", { className: "bg-white border rounded-lg p-2.5 " + (complete ? "border-emerald-300" : "border-amber-300") },
        mtH("div", { className: "flex items-center justify-between" },
            mtH("div", { className: "text-xs font-bold text-stone-800" }, "⭐ Produtos foco na loja"),
            mtH("div", { className: "text-[10px] font-semibold " + (complete ? "text-emerald-700" : "text-stone-500") }, done + " de " + names.length)),
        mtH("div", { className: "text-[10px] text-stone-500 mb-1" }, "O cliente tem este produto à venda?"),
        mtH("div", { className: "flex flex-col divide-y divide-stone-100" }, names.map((n) => mtH("div", { key: n, className: "flex items-center justify-between gap-2 py-1.5" },
            mtH("div", { className: "text-xs text-stone-700 min-w-0 leading-snug" }, n),
            mtH("div", { className: "flex gap-1 shrink-0" },
                mtH("button", { "aria-label": "Tem " + n, onClick: () => set(n, "v"), className: "px-2 py-1 rounded text-[11px] font-semibold " + (m[n] === "v" ? "bg-emerald-600 text-white" : "bg-stone-100 text-stone-600 border border-stone-200") }, "✓ Tem"),
                mtH("button", { "aria-label": "Em falta " + n, onClick: () => set(n, "x"), className: "px-2 py-1 rounded text-[11px] font-semibold " + (m[n] === "x" ? "bg-rose-600 text-white" : "bg-stone-100 text-stone-600 border border-stone-200") }, "✗ Em falta"))))),
        last && last.miss.length > 0 && mtH("div", { className: "text-[10px] text-amber-700 mt-1" }, "Última visita (" + last.d.split("-").reverse().slice(0, 2).join("/") + "): " + last.miss.join(", ") + " em falta"));
}
function MtFocusNeed({ names, value }) {
    const d = mtFocusDone(names, value);
    return mtH("div", { className: "text-xs text-amber-800 bg-amber-50 border border-amber-200 rounded p-2" }, "Marque todos os produtos foco (" + d + " de " + names.length + ") para terminar a visita.");
}
function MtFocusSummary({ arr }) {
    if (!Array.isArray(arr) || !arr.length) return null;
    const miss = arr.filter((x) => x.s === "x").map((x) => x.p);
    return mtH("div", { className: "text-[11px] text-stone-600" }, "⭐ Foco: " + (arr.length - miss.length) + " tem · " + miss.length + " em falta" + (miss.length ? " (" + miss.join(", ") + ")" : ""));
}
// ---------- Relatórios › Produtos foco (ruptura) ----------
function mtFocusCacheGet() { try { return JSON.parse(localStorage.getItem("mtFR") || "{}") || {}; } catch (e) { return {}; } }
function mtFocusCachePut(c) { try { localStorage.setItem("mtFR", JSON.stringify(c)); } catch (e) { } }
async function mtFocusLoad(people, dates) {
    const cache = mtFocusCacheGet(), today = todayISO();
    const y = new Date(); y.setDate(y.getDate() - 1); const yest = localDateISO(y);
    const keepCache = {};
    const out = [];
    await Promise.all(people.flatMap((p) => dates.map(async (iso) => {
        const path = p.coll + "/" + iso + "_" + p.slug;
        let e = (iso < yest) ? cache[path] : undefined;
        if (e === undefined) {
            try {
                const s = await db.doc(path).get();
                const ent = (s.exists && s.data().entries) || {};
                e = {};
                Object.keys(ent).forEach((cid) => { const r = ent[cid]; if (r && r.status === "visited" && Array.isArray(r.focus) && r.focus.length) e[cid] = [r.focus.map((x) => [x.p, x.s]), r.endTime || r.timestamp || ""]; });
            } catch (err) { e = null; }
        }
        if (e && iso < yest) keepCache[path] = e;
        if (e) Object.keys(e).forEach((cid) => out.push({ cid, iso, t: e[cid][1], by: p.name, role: p.role, focus: e[cid][0] }));
    })));
    // keep only the days still inside the cache window (last 60 days) so the phone storage stays small
    const lim = new Date(); lim.setDate(lim.getDate() - 60); const limISO = localDateISO(lim);
    Object.keys(cache).forEach((k) => { const iso = (k.split("/")[1] || "").slice(0, 10); if (iso >= limISO && !(k in keepCache)) keepCache[k] = cache[k]; });
    mtFocusCachePut(keepCache);
    return out;
}
function MtFocusReport({ people, clients }) {
    const today = todayISO();
    const d0 = (() => { const d = new Date(); d.setDate(d.getDate() - 13); const s = localDateISO(d); return s < MT_FOCUS_START ? MT_FOCUS_START : s; })();
    const [from, setFrom] = useState(d0);
    const [to, setTo] = useState(today);
    const [rows, setRows] = useState(null);
    const [chan, setChan] = useState(() => { try { return localStorage.getItem("mtFocusChan") || "all"; } catch (e) { return "all"; } });
    const [prod, setProd] = useState(null);
    const [mk, setMk] = useState(null);
    const names = ((typeof window !== "undefined" && window.__mtFocus) || []).map((p) => p.name);
    const peopleKey = people.map((p) => p.coll + p.slug).join(",");
    useEffect(() => {
        let dead = false; setRows(null);
        const f = from < MT_FOCUS_START ? MT_FOCUS_START : from;
        const dates = f <= to ? dateRangeArray(f, to) : [];
        mtFocusLoad(people, dates).then((r) => { if (!dead) setRows(r); }).catch(() => { if (!dead) setRows([]); });
        return () => { dead = true; };
    }, [from, to, peopleKey]);
    const byId = useMemo(() => { const m = {}; (clients || []).forEach((c) => { m[c.id] = c; }); return m; }, [clients]);
    const calc = useMemo(() => {
        if (!rows) return null;
        // latest check of each client in the period (salesperson or supervisor)
        const last = {};
        rows.forEach((r) => { const k = r.iso + "|" + r.t; if (!last[r.cid] || k > last[r.cid].k) last[r.cid] = Object.assign({ k }, r); });
        const all = Object.values(last).filter((r) => byId[r.cid]);
        const chans = new Set(all.map((r) => lgTabOf(byId[r.cid].routeChannel)));
        const list = all.filter((r) => chan === "all" || lgTabOf(byId[r.cid].routeChannel) === chan);
        const prods = names.map((n) => {
            let ck = 0, miss = 0; const mkt = {};
            list.forEach((r) => {
                const hit = r.focus.find((x) => x[0] === n); if (!hit) return;
                const c = byId[r.cid], m = mtMk(c.market);
                const o = mkt[m] || (mkt[m] = { name: m, ck: 0, miss: 0, sellers: new Set(), missList: [] });
                ck++; o.ck++; o.sellers.add(c.salesperson || "");
                if (hit[1] === "x") { miss++; o.miss++; o.missList.push({ c, r }); }
            });
            const markets = Object.values(mkt).map((o) => Object.assign(o, { p: o.ck ? o.miss / o.ck : 0 })).sort((a, b) => (b.p - a.p) || (b.miss - a.miss) || a.name.localeCompare(b.name));
            return { name: n, ck, miss, p: ck ? miss / ck : 0, markets };
        });
        return { prods, n: list.length, chans: LG_TABS.filter(([k]) => chans.has(k)) };
    }, [rows, chan, byId, names.join("|")]);
    const tone = (p) => p >= 0.4 ? "rose" : p >= 0.2 ? "amber" : "emerald";
    const pickChan = (k) => { setChan(k); setMk(null); try { localStorage.setItem("mtFocusChan", k); } catch (e) { } };
    const dateBar = mtH("div", { className: "p-4 pb-0 flex gap-2 items-end" },
        mtH("div", { className: "flex-1 min-w-0" },
            mtH("label", { className: "text-[11px] text-stone-500 font-semibold" }, "De"),
            mtH("input", { type: "date", value: from, min: MT_FOCUS_START, max: to, onChange: (e) => setFrom(e.target.value || d0), className: "w-full min-w-0 border border-stone-300 rounded-lg p-2 text-sm bg-white" })),
        mtH("div", { className: "flex-1 min-w-0" },
            mtH("label", { className: "text-[11px] text-stone-500 font-semibold" }, "Até"),
            mtH("input", { type: "date", value: to, min: from, max: today, onChange: (e) => setTo(e.target.value || today), className: "w-full min-w-0 border border-stone-300 rounded-lg p-2 text-sm bg-white" })));
    if (!names.length) return mtH("div", null, mtH("div", { className: "p-4" }, mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-4 text-sm text-stone-500 text-center" }, "Não há produtos foco ativos. Escolha os produtos em ⭐ Foco para a equipa começar a verificar nas visitas.")));
    if (!calc) return mtH("div", null, dateBar, mtH("div", { className: "p-6 text-center text-stone-400 text-sm" }, "A carregar verificações..."));
    const P = calc.prods.find((x) => x.name === prod) || calc.prods.slice().sort((a, b) => b.miss - a.miss)[0];
    const M = P && mk ? P.markets.find((o) => o.name === mk) : null;
    const exportXls = () => { if (!window.XLSX) { needLib("xlsx").then(() => exportXls()).catch(libFail); return; }
        const wb = XLSX.utils.book_new();
        const head = ["Período: " + formatDatePT(from) + " a " + formatDatePT(to), "Canal: " + (chan === "all" ? "Todos" : (LG_TABS.find(([k]) => k === chan) || [0, chan])[1]), "Última verificação de cada cliente"];
        const a1 = [head, [], ["Produto", "Clientes verificados", "Em falta", "% em falta"]];
        calc.prods.forEach((x) => a1.push([x.name, x.ck, x.miss, Math.round(x.p * 1000) / 10]));
        const a2 = [head, [], ["Produto", "Mercado", "Clientes verificados", "Em falta", "% em falta", "Vendedores"]];
        calc.prods.forEach((x) => x.markets.forEach((o) => a2.push([x.name, o.name, o.ck, o.miss, Math.round(o.p * 1000) / 10, [...o.sellers].filter(Boolean).join(", ")])));
        const a3 = [head, [], ["Produto", "Cliente", "SAP", "Primavera", "Mercado", "Vendedor", "Supervisor", "Data da verificação", "Verificado por"]];
        calc.prods.forEach((x) => x.markets.forEach((o) => o.missList.forEach(({ c, r }) => a3.push([x.name, c.name, c.id || "", c.oldCode || "", mtMk(c.market), c.salesperson || "", c.supervisor || "", formatDatePT(r.iso), r.by + (r.role === "sup" ? " (supervisor)" : "")]))));
        [[a1, "Produtos"], [a2, "Por mercado"], [a3, "Clientes em falta"]].forEach(([a, n]) => XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(a), n));
        XLSX.writeFile(wb, "Ruptura_produtos_foco_" + to + ".xlsx");
    };
    return mtH("div", null, dateBar,
        mtH("div", { className: "p-4 flex flex-col gap-3" },
            calc.chans.length > 1 && mtH("div", { className: "flex gap-1.5 flex-wrap" }, [["all", "Todos"], ...calc.chans].map(([k, l]) => mtH("button", { key: k, onClick: () => pickChan(k), className: "px-2.5 py-1 rounded-full text-[11px] font-semibold " + (chan === k ? "bg-stone-900 text-white" : "bg-white border border-stone-300 text-stone-600") }, l))),
            mtH("div", { className: "text-[11px] text-stone-500" }, "Última verificação de cada cliente no período · ", mtH("b", null, calc.n), " clientes verificados"),
            calc.n === 0 ? mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-4 text-sm text-stone-500 text-center" }, "Ainda não há verificações neste período. Os vendedores e supervisores marcam os produtos foco durante a visita.") : mtH(React.Fragment, null,
                mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3" },
                    mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-1" }, "Por produto · toque para ver os mercados"),
                    calc.prods.map((x) => mtH("button", { key: x.name, onClick: () => { setProd(x.name); setMk(null); }, className: "w-full text-left py-2 border-b border-stone-100 last:border-0 " + (P && P.name === x.name ? "bg-amber-50 -mx-3 px-3 border-l-4 border-l-amber-500" : "") },
                        mtH("div", { className: "flex items-center justify-between gap-2" },
                            mtH("div", { className: "text-xs font-semibold text-stone-800 min-w-0" }, x.name),
                            mtH("div", { className: `text-sm font-bold text-${tone(x.p)}-600 shrink-0` }, x.ck ? Math.round(x.p * 100) + "%" : "—")),
                        mtH("div", { className: "h-1.5 bg-stone-100 rounded-full mt-1 overflow-hidden" }, mtH("div", { className: `h-full bg-${tone(x.p)}-500 rounded-full`, style: { width: (x.p * 100) + "%" } })),
                        mtH("div", { className: "text-[10px] text-stone-500 mt-0.5" }, x.ck ? "em falta em " + x.miss + " de " + x.ck + " clientes" : "ainda sem verificações")))),
                P && P.markets.length > 0 && mtH("div", { id: "mt-focus-mk", className: "bg-white border border-stone-200 rounded-xl p-3" },
                    mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-1" }, P.name + " · por mercado"),
                    P.markets.map((o) => mtH(React.Fragment, { key: o.name },
                        mtH("button", { onClick: () => setMk(mk === o.name ? null : o.name), className: "w-full text-left py-2 border-b border-stone-100 last:border-0 active:bg-stone-50" },
                            mtH("div", { className: "flex items-center justify-between gap-2" },
                                mtH("div", { className: "text-xs font-semibold text-stone-800 truncate" }, (o.miss ? (mk === o.name ? "▾ " : "▸ ") : "") + o.name),
                                mtH("div", { className: `text-sm font-bold text-${tone(o.p)}-600 shrink-0` }, Math.round(o.p * 100) + "%")),
                            mtH("div", { className: "h-1.5 bg-stone-100 rounded-full mt-1 overflow-hidden" }, mtH("div", { className: `h-full bg-${tone(o.p)}-500 rounded-full`, style: { width: (o.p * 100) + "%" } })),
                            mtH("div", { className: "text-[10px] text-stone-500 mt-0.5" }, o.miss + " de " + o.ck + " clientes · " + [...o.sellers].filter(Boolean).join(", "))),
                        M && M.name === o.name && o.missList.length > 0 && mtH("div", { className: "bg-stone-50 -mx-3 px-3 py-1 flex flex-col" }, o.missList.map(({ c, r }) => mtH("div", { key: c.id, className: "py-1.5 border-b border-stone-100 last:border-0" },
                            mtH("div", { className: "text-xs font-semibold text-stone-800" }, c.name),
                            mtH("div", { className: "text-[10px] text-stone-500" }, (c.salesperson || "") + (c.oldCode ? " · PV:" + c.oldCode : "") + (c.id ? " · SAP:" + c.id : "") + " · verificado " + r.iso.split("-").reverse().slice(0, 2).join("/") + " por " + r.by)))))),
                    mtH("div", { className: "text-[10px] text-stone-400 mt-1" }, "Toque num mercado para ver os clientes sem o produto.")),
                mtH("button", { onClick: exportXls, className: "w-full bg-emerald-600 text-white rounded-lg py-2.5 text-sm font-semibold active:bg-emerald-700" }, "⬇ Exportar (Excel)"))));
}

// ---- Admin: imports, dashboard, products, PINs, export ----
function MetasAdmin({ pins, onResetPin, onSetPin, alias, extraPeople }) {
    const [tab, setTab] = useState("painel");
    const [tidy, setTidy] = useState(null);
    useEffect(() => {
        let done = false; try { done = sessionStorage.getItem("mtTidyDone") === "1"; } catch (e) { }
        if (done) return;
        mtAutoTidyTeam(null).then((r) => { try { sessionStorage.setItem("mtTidyDone", "1"); } catch (e) { } const t = mtTidyText(r); if (t && r.done.length) setTidy(t); }).catch(() => { });
    }, []);
    const tabs = [["painel", "Painel"], ["ranking", "Ranking"], ["produtos", "Produtos"], ["exportar", "Exportar"]];
    return mtH("div", null,
        mtH("div", { className: "flex bg-white border-b border-stone-200 sticky top-[52px] z-10" }, tabs.map(([k, l]) => mtH("button", { key: k, onClick: () => setTab(k), className: `flex-1 py-2.5 text-xs font-semibold ${tab === k ? "text-blue-900 border-b-2 border-blue-900" : "text-stone-500"}` }, l))),
        tidy && mtH("div", { className: "px-4 pt-3" }, mtH(MtMsg, { m: { type: "ok", text: tidy } })),
        tab === "painel" && mtH(MetasView, { scope: { kind: "all", name: "Empresa" } }),
        tab === "ranking" && mtH(MtRanking, { scope: { kind: "all", name: "Empresa" } }),
        tab === "produtos" && mtH(MetasProducts, null),
        tab === "exportar" && mtH(MetasExport, null));
}
function MtMsg({ m }) {
    if (!m) return null;
    const cls = m.type === "ok" ? "bg-emerald-50 border-emerald-200 text-emerald-800" : m.type === "err" ? "bg-rose-50 border-rose-200 text-rose-800" : "bg-blue-50 border-blue-200 text-blue-900";
    return mtH("div", { className: `mt-2 text-sm rounded-lg p-3 border whitespace-pre-line ${cls}` }, m.text);
}
// ---- when each file was last imported (reserved key in metas_team/current, written with a dotted update) ----
const MT_IMP_KEY = "_IMPORTACOES_";
async function mtStampImport(key, file) {
    const v = { at: new Date().toISOString(), file: String(file || "") };
    try {
        await fsUpdate("metas_team/current", { ["map." + MT_IMP_KEY + "." + key]: v });
        const c = mtCache["metas_team/current"]; if (c && c.map) c.map[MT_IMP_KEY] = Object.assign({}, c.map[MT_IMP_KEY] || {}, { [key]: v });
    } catch (e) { }
    try { window.dispatchEvent(new Event("mt-imports")); } catch (e) { }
}
async function mtImportDates() {
    const raw = await mtTeamRaw(true), out = Object.assign({}, raw[MT_IMP_KEY] || {});
    const later = (k, d) => { if (d && d.updated && (!out[k] || String(d.updated) > String(out[k].at))) out[k] = { at: d.updated, file: d.file || "" }; };
    try {
        const idx = await mtIndex(true), sm = (idx.salesMonths || []).slice().sort();
        const [sd, ag, fi, fc] = await Promise.all([sm.length ? mtGet("metas_sales/" + sm[sm.length - 1], true) : null, mtGet(MT_AGING_DOC, false), mtGet("metas_sales/ful-index", false), mtGet("metas_forecast/" + mtThisMonth(), false)]);
        if (sd && sd.file !== "dados iniciais") later("vendas", sd); later("dividas", ag); later("cumprimento", fi); later("previsao", fc);
    } catch (e) { }
    return out;
}
function MtLastImp({ d, maxDays }) {
    if (!d || !d.at) return mtH("div", { className: "text-[11px] text-stone-400 mb-2" }, "Último: sem registo");
    const t = new Date(d.at); if (isNaN(t)) return null;
    const days = Math.floor((Date.now() - t.getTime()) / 86400000);
    const old = maxDays && days > maxDays;
    const when = t.toLocaleDateString("pt-PT", { day: "2-digit", month: "2-digit", year: "numeric" }) + " " + t.toLocaleTimeString("pt-PT", { hour: "2-digit", minute: "2-digit" });
    return mtH("div", { className: "text-[11px] mb-2 font-semibold " + (old ? "text-amber-700" : "text-emerald-700") },
        (old ? "\u26A0 " : "\u2713 ") + "Último: " + when + (days >= 1 ? " (há " + days + (days === 1 ? " dia" : " dias") + ")" : " (hoje)") + (d.file ? " · " + d.file : ""));
}
function MtImpSection({ icon, title, sub, open: open0, children }) {
    const [open, setOpen] = useState(!!open0);
    return mtH("div", { className: "flex flex-col gap-3" },
        mtH("button", { onClick: () => setOpen(!open), className: "flex items-center gap-2 text-left mt-1" },
            mtH("span", { className: "text-lg leading-none" }, icon),
            mtH("span", { className: "flex-1 min-w-0" }, mtH("span", { className: "block text-sm font-bold text-stone-800" }, title), sub && mtH("span", { className: "block text-[11px] text-stone-500" }, sub)),
            mtH("span", { className: "text-stone-400 text-sm" }, open ? "\u25BE" : "\u25B8")),
        open && children);
}
function MtFileCard({ title, help, accept, onFile, msg, msg2, children, last }) {
    return mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-4" },
        mtH("div", { className: "font-bold text-stone-800" }, title),
        last,
        mtH("div", { className: "text-xs text-stone-500 mt-1 mb-3" }, help),
        children,
        mtH("label", { className: "w-full bg-blue-900 text-white rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-blue-950 cursor-pointer" },
            mtH(Upload, { size: 16 }), " Escolher ficheiro",
            mtH("input", { type: "file", accept: accept || ".xlsx,.xls", className: "hidden", onChange: (e) => { const f = e.target.files && e.target.files[0]; e.target.value = ""; if (f) onFile(f); } })),
        mtH(MtMsg, { m: msg }),
        msg2 && mtH(MtMsg, { m: msg2 }));
}
function MetasImport({ clients, onPrices, pricesMsg, priceCount, clearPrices }) {
    const [dates, setDates] = useState({});
    useEffect(() => {
        let alive = true; const load = () => mtImportDates().then((d) => { if (alive) setDates(d); }).catch(() => { });
        load(); window.addEventListener("mt-imports", load);
        return () => { alive = false; window.removeEventListener("mt-imports", load); };
    }, []);
    const last = (k, max) => mtH(MtLastImp, { d: dates[k], maxDays: max });
    const [mSales, setMSales] = useState(null);
    const [mItems, setMItems] = useState(null);
    const [mFc, setMFc] = useState(null);
    const [mSeed, setMSeed] = useState(null);
    const [fcMonth, setFcMonth] = useState(mtThisMonth());
    const busy = (set) => set({ type: "info", text: "A processar... (ficheiros grandes podem demorar 1–2 minutos)" });
    const [pending, setPending] = useState(null); // { recs, fileName, unknown: [{cust,name,hint,kz,q}] }
    const [assign, setAssign] = useState({});
    const [mCli, setMCli] = useState(null);
    const [cliReview, setCliReview] = useState(null);
    const [sellers, setSellers] = useState([]);
    // turn parsed rows into monthly sales and save them; rows whose salesperson is unknown are held back
    const processSales = async (recs, fileName) => {
        const cust = Object.assign({}, await mtCustomers(true));
        const teamNow = await mtTeam(true);
        // the same name rules as the client list import: remembered choices, same person written differently, ignored clients
        const raw0 = await mtTeamRaw(true), alias0 = raw0[MT_ALIAS_KEY] || {}, ign0 = raw0[MT_IGNORE_KEY] || {};
        const bySlug0 = {}; Object.keys(teamNow).forEach((k) => { bySlug0[slugify(k)] = k; }); Object.values(cust).forEach((v) => { if (v && !bySlug0[slugify(v)]) bySlug0[slugify(v)] = v; });
        const resolveSel = (n) => (n ? (alias0[slugify(n)] || bySlug0[slugify(n)] || n) : "");
        const cl = {}, team = {}, kg = {}, names = {}, unknown = {}, learned = {};
        for (const r of recs) {
            if (r.kg > 0) kg[r.code] = r.kg;
            if (r.desc && !names[r.code]) names[r.code] = r.desc;
            const fileSel = resolveSel(r.sel && r.sel !== "0" ? r.sel : "");
            const isIgn = !!(r.cust && ign0[r.cust]);
            // the client list decides; a "Sales Person" column in the file only fills customers missing from the list (never ignored ones)
            if (r.cust && fileSel && !isIgn && !cust[r.cust] && !learned[r.cust]) learned[r.cust] = fileSel;
            const fb = r.cust ? "" : fileSel;
            const sel = (r.cust && (cust[r.cust] || learned[r.cust])) || fb;
            if (r.q || r.kz) { const M = cl[r.m] || (cl[r.m] = {}); const o = M[r.cust + "\u0001" + fb] || (M[r.cust + "\u0001" + fb] = {}); const e = o[r.code] || (o[r.code] = [0, 0, 0]); e[0] += r.q; e[1] += r.kz; e[2] += r.tn; }
            if (!sel) {
                if (r.cust && !isIgn) { const u = unknown[r.cust] || (unknown[r.cust] = { cust: r.cust, name: r.cname, hint: r.spn, kz: 0, q: 0 }); u.kz += r.kz; u.q += r.q; }
                continue;
            }
            if (r.sup && (!team[sel] || r.m >= team[sel].m)) team[sel] = { sup: r.sup, ch: r.ch, mgr: r.mgr, dir: r.dir, m: r.m };
        }
        if (Object.keys(learned).length) { Object.assign(cust, learned); await mtSaveCustomers(cust); }
        const now = new Date().toISOString();
        const enc = {}, sales = {};
        for (const m of Object.keys(cl)) { enc[m] = mtCliEncode(cl[m], [MT_R3, Math.round, MT_R4]); const rr = mtSalesFromCli(enc[m], cust); if (rr.length) sales[m] = rr; }
        const ms = Object.keys(sales).sort();
        if (!ms.length) throw new Error("Nenhuma linha de venda com vendedor encontrada. Importe primeiro a lista de clientes.");
        let out = "", warn = "";
        for (const m of ms) {
            const rr = sales[m];
            await mtPut("metas_sales/" + m, { rows: rr, updated: now, file: fileName });
            if (!warn) warn = await mtPutCli("metas_sales/cli-" + m, enc[m], now, fileName);
            out += mtMonthLabel(m) + ": " + mtFmt(rr.reduce((a, x) => a + x[2], 0)) + " caixas\n";
        }
        await mtIndexAdd("salesMonths", ms);
        let rc = []; try { rc = await mtRecalcOpenTargets(ms); } catch (e) { }
        const nt = Object.keys(team).length ? await mtMergeTeam(team) : 0;
        if (Object.keys(names).length) await mtAddUnknownItems(names, kg);
        if (Object.keys(kg).length) await mtMergeWeights(kg, true);
        const unk = Object.values(unknown).sort((a, b) => b.kz - a.kz);
        // suggest a salesperson when the SAP "Sales Person Name" matches someone in the team
        const bySlug = {}; Object.keys(teamNow).forEach((n) => { bySlug[slugify(n)] = n; });
        const sug = {}; unk.forEach((u) => { const g = bySlug[slugify(u.hint)]; if (g) sug[u.cust] = g; });
        setSellers(Object.keys(teamNow).sort((a, b) => a.localeCompare(b)));
        setAssign(sug);
        setPending(unk.length ? { recs, fileName, unknown: unk } : null);
        const unkKz = unk.reduce((a, u) => a + u.kz, 0);
        mtStampImport("vendas", fileName);
        setMSales({ type: unk.length ? "info" : "ok", text: "Importado com sucesso.\n" + out + (nt ? nt + " vendedores com estrutura atualizada.\n" : "") + (Object.keys(learned).length ? Object.keys(learned).length + " clientes novos acrescentados à lista de clientes (vendedor do ficheiro).\n" : "") + (rc.length ? "Metas recalculadas: " + rc.map(mtMonthLabel).join(", ") + ".\n" : "") + (unk.length ? "\n⚠ " + unk.length + " cliente(s) sem vendedor (" + mtFmt(unkKz) + " Kz) ainda não contam. Escolha o vendedor abaixo." : "") + warn });
    };
    const importSales = async (f) => {
        busy(setMSales); setPending(null); await mtTick();
        try {
            const wb = await mtReadBook(f);
            const rows = mtSheetRows(wb.Sheets[wb.SheetNames[0]]);
            const H = mtFindHeader(rows, {
                mat: ["MATERIAL"], qty: ["INVOICE QTY"], mon: ["MONTH", "BILLING DATE", "POSTING DATE"],
                sel_opt: ["SALES PERSON", "SALES PERSON1"], cust_opt: ["SAP CUST CODE", "CUSTOMER CODE"], cname_opt: ["CUSTOMER NAME"], spn_opt: ["SALES PERSON NAME"],
                sup_opt: ["SUPERVISOR"], ch_opt: ["CHANNEL", "CHANNEL1"], mgr_opt: ["MANAGER"], dir_opt: ["DIRECTOR"], kg_opt: ["SKU WEIGHT (PER PACK SIZE)", "SKU WEIGHT"],
                kz_opt: ["NET AMOUNT AFTER DISCOUNT (AOA)", "NET AMOUNT (AOA)"], desc_opt: ["MATERIAL DESCRIPTION"], tons_opt: ["TONS"], net_opt: ["ITEM NET WEIGHT"],
            });
            if (!H) throw new Error("Não encontrei as colunas Material, Invoice Qty e Billing Date/MONTH.");
            const X = H.idx;
            if (X.sel_opt < 0 && X.cust_opt < 0) throw new Error("O ficheiro não tem Sales Person nem Customer Code.");
            const cell = (r, j) => (j >= 0 ? String(r[j] == null ? "" : r[j]).trim() : "");
            const recs = [];
            for (let i = H.i + 1; i < rows.length; i++) {
                const r = rows[i];
                if (!r) continue;
                const code = mtCode(r[X.mat]), m = mtToMonth(r[X.mon]);
                if (!code || !m) continue;
                const tn = X.tons_opt >= 0 ? (Number(r[X.tons_opt]) || 0) : X.net_opt >= 0 ? (Number(r[X.net_opt]) || 0) / 1000 : 0;
                recs.push({ code, m, q: Number(r[X.qty]) || 0, kz: X.kz_opt >= 0 ? (Number(r[X.kz_opt]) || 0) : 0, tn,
                    sel: cell(r, X.sel_opt), cust: mtCode(X.cust_opt >= 0 ? r[X.cust_opt] : ""), cname: cell(r, X.cname_opt), spn: cell(r, X.spn_opt),
                    sup: cell(r, X.sup_opt), ch: cell(r, X.ch_opt), mgr: cell(r, X.mgr_opt), dir: cell(r, X.dir_opt),
                    kg: X.kg_opt >= 0 ? (Number(r[X.kg_opt]) || 0) : 0, desc: cell(r, X.desc_opt) });
            }
            if (!recs.length) throw new Error("Nenhuma linha de venda válida encontrada.");
            await processSales(recs, f.name);
        } catch (e) { setMSales({ type: "err", text: String(e.message || e) }); }
    };
    // assign salespeople to the unknown customers, remember them, and re-save the sales
    const applyAssign = async () => {
        const chosen = Object.entries(assign).filter(([c, v]) => v && pending.unknown.some((u) => u.cust === c));
        if (!chosen.length) return setMSales({ type: "err", text: "Escolha o vendedor de pelo menos um cliente." });
        busy(setMSales); await mtTick();
        try {
            const cust = Object.assign({}, await mtCustomers(true));
            chosen.forEach(([c, v]) => { cust[c] = v; });
            await mtSaveCustomers(cust);
            await processSales(pending.recs, pending.fileName);
        } catch (e) { setMSales({ type: "err", text: String(e.message || e) }); }
    };
    // client list: customer code -> salesperson (+ optional supervisor/channel/manager/director)
    const importClients = async (f) => {
        busy(setMCli); await mtTick();
        try {
            const wb = await mtReadBook(f);
            let best = null;
            for (const sn of wb.SheetNames) {
                const rows = mtSheetRows(wb.Sheets[sn], 40);
                const H = mtFindHeader(rows, { cust: ["SAP CUST CODE", "CUSTOMER CODE", "CODIGO CLIENTE", "CÓDIGO CLIENTE"], sel: ["SALES PERSON", "SALES PERSON1", "SALES PERSON NAME", "VENDEDOR"],
                    sup_opt: ["SUPERVISOR"], ch_opt: ["CHANNEL", "CANAL"], mgr_opt: ["MANAGER", "GESTOR"], dir_opt: ["DIRECTOR", "DIRETOR"], prim_opt: ["PRIMAVERA CUST CODE", "PRIMAVERA CODE", "CODIGO PRIMAVERA", "CÓDIGO PRIMAVERA", "PRIMAVERA", "OLD CUST CODE"],
                    market_opt: ["MARKET", "MERCADO"], day_opt: ["ROUTE DAY", "DIA DA ROTA", "DIA"], name_opt: ["CUSTOMER NAME", "CLIENT (ALVARA)", "NOME DO CLIENTE", "CLIENTE"], phone_opt: ["PHONE", "TELEFONE"] });
                if (H) { best = { rows, H }; break; }
            }
            if (!best) throw new Error("Não encontrei as colunas SAP Cust Code (ou Customer Code) e Sales Person.");
            const { rows, H } = best, X = H.idx;
            const cell = (r, j) => (j >= 0 ? String(r[j] == null ? "" : r[j]).trim() : "");
            const cust = Object.assign({}, await mtCustomers(true));
            const oldCust = Object.assign({}, cust);
            const team = {}; let n = 0;
            const prim = Object.assign({}, await mtPrimavera(true)); let np = 0;
            const m = mtThisMonth();
            const routeRows = [];
            // same person written differently (e.g. "ARBI Saha" / "ARBI SAHA") -> the name already in the team
            const bySlug = {}; Object.keys(await mtTeam(true)).forEach((k) => { bySlug[slugify(k)] = k; });
            Object.values(cust).forEach((v) => { if (v && !bySlug[slugify(v)]) bySlug[slugify(v)] = v; });
            // choices made before in the review: name in the file -> salesperson; clients left out on purpose
            const raw0 = await mtTeamRaw(true), alias = raw0[MT_ALIAS_KEY] || {}, ign = raw0[MT_IGNORE_KEY] || {};
            const noSel = [], unknown = {}; let nIgn = 0;
            for (let i = H.i + 1; i < rows.length; i++) {
                const r = rows[i]; if (!r) continue;
                const c = mtCode(r[X.cust]), sel0 = cell(r, X.sel);
                if (!c) continue;
                if (ign[c]) { nIgn++; continue; }
                const al = sel0 && sel0 !== "0" ? alias[slugify(sel0)] : "";
                // no salesperson in the file but one chosen before in the app: keep it
                const sel = al || bySlug[slugify(sel0)] || (sel0 && sel0 !== "0" ? sel0 : (oldCust[c] || ""));
                const info = { id: c, prim: cell(r, X.prim_opt), name: cell(r, X.name_opt), market: X.market_opt >= 0 ? mtMk(cell(r, X.market_opt)) : "", phone: cell(r, X.phone_opt), sup: cell(r, X.sup_opt), sel, day: cell(r, X.day_opt), ch: cell(r, X.ch_opt).toUpperCase() };
                // no salesperson: the admin chooses (or ignores) below
                if (!sel || sel === "0") { noSel.push(info); continue; }
                // a name the app does not know and the file gives no supervisor/channel for: held back for the admin
                if (!al && !bySlug[slugify(sel)] && !(cell(r, X.sup_opt) && cell(r, X.ch_opt))) { (unknown[sel] = unknown[sel] || []).push(info); continue; }
                cust[c] = sel; n++;
                if (X.prim_opt >= 0) { const pc = cell(r, X.prim_opt); if (pc && pc !== "0") { prim[c] = pc; np++; } }
                if (X.sup_opt >= 0 && cell(r, X.sup_opt)) team[sel] = { sup: cell(r, X.sup_opt), ch: cell(r, X.ch_opt), mgr: cell(r, X.mgr_opt), dir: cell(r, X.dir_opt), m };
                if (X.market_opt >= 0) routeRows.push({ id: c, prim: cell(r, X.prim_opt), name: cell(r, X.name_opt), market: mtMk(cell(r, X.market_opt)), phone: cell(r, X.phone_opt), sup: cell(r, X.sup_opt), sel, day: cell(r, X.day_opt), ch: cell(r, X.ch_opt).toUpperCase() });
            }
            if (!n) throw new Error("Nenhum cliente válido no ficheiro.");
            await mtSaveCustomers(cust);
            if (np) await mtSavePrimavera(prim);
            const nt = Object.keys(team).length ? await mtMergeTeam(team) : 0;
            const nUnk = Object.values(unknown).reduce((a, l) => a + l.length, 0);
            setCliReview(noSel.length || nUnk ? { noSel, unknown: Object.entries(unknown).map(([name, rows]) => ({ name, rows })).sort((a, b) => b.rows.length - a.rows.length) } : null);
            const head = n + " clientes importados. Lista total: " + Object.keys(cust).length + " clientes." + (nt ? "\n" + nt + " vendedores com estrutura atualizada." : "") +
                (nIgn ? "\n" + nIgn + " clientes ignorados (como decidido antes)." : "") +
                (noSel.length || nUnk ? "\n\u26A0 " + (noSel.length + nUnk) + " clientes à espera de decisão: veja \u201cClientes por decidir\u201d abaixo." : "");
            setMCli({ type: "info", text: head + "\nA atualizar Dívidas, Vendas e Cumprimento com a nova lista..." }); await mtTick();
            let re = "";
            if (routeRows.length) {
                setMCli({ type: "info", text: head + "\nA atualizar as rotas de todos os canais..." }); await mtTick();
                try { const rr = await mtSaveRouteFromClientList(routeRows); re += "Rotas atualizadas: " + rr.n + " clientes de " + rr.people + " vendedores (" + rr.withDay + " com dia fixo, " + rr.free + " em escolha livre do mercado)." + (rr.kept ? "\n" + rr.kept + " clientes da rota que não estão no ficheiro ficaram como estavam." : "") + (rr.placed ? "\n" + rr.placed + " clientes sem dia colocados nos dias do seu mercado (plano de rotas atual)." : "") + "\n\n"; }
                catch (e3) { re += "\u26A0 " + String(e3.message || e3) + "\n\n"; }
            }
            try { re += mtReapplyText(await mtReapplyClients()); const td = mtTidyText(await mtAutoTidyTeam(oldCust)); if (td) re += "\n\n" + td; } catch (e2) { re = "\u26A0 A lista foi gravada, mas não foi possível atualizar os dados: " + String(e2.message || e2) + " Use o botão \u201cReaplicar lista de clientes\u201d."; }
            mtStampImport("clientes", f.name);
            setMCli({ type: "ok", text: head + "\n\n" + re });
        } catch (e) { setMCli({ type: "err", text: String(e.message || e) }); }
    };
    const reapplyClients = async () => {
        setMCli({ type: "info", text: "A atualizar Dívidas, Vendas e Cumprimento com a lista de clientes..." }); await mtTick();
        try { setMCli({ type: "ok", text: mtReapplyText(await mtReapplyClients()) }); } catch (e) { setMCli({ type: "err", text: String(e.message || e) }); }
    };
    const exportClients = async () => { try { await needLib("xlsx"); } catch (libErr) { libFail(libErr); return; }
        const cust = await mtCustomers(true), team = await mtTeam(true), prim = await mtPrimavera(true);
        const aoa = [["SAP Cust Code", "Primavera Cust Code", "Sales Person", "Supervisor", "Channel", "Manager", "Director"]];
        Object.entries(cust).sort((a, b) => a[1].localeCompare(b[1]) || a[0].localeCompare(b[0])).forEach(([c, sel]) => { const t = team[sel] || {}; aoa.push([c, prim[c] || "", sel, t.sup || "", t.ch || "", t.mgr || "", t.dir || ""]); });
        const wb = XLSX.utils.book_new(); const ws = XLSX.utils.aoa_to_sheet(aoa); ws["!cols"] = [{ wch: 14 }, { wch: 16 }, { wch: 40 }, { wch: 28 }, { wch: 20 }, { wch: 16 }, { wch: 12 }];
        XLSX.utils.book_append_sheet(wb, ws, "Clientes"); XLSX.writeFile(wb, "Lista_de_clientes.xlsx");
    };
    // one file for both: categories (Metas) and prices (encomendas); each part only when its columns are there
    const importProducts = async (f) => {
        setMItems({ type: "info", text: "A ler o ficheiro..." }); if (clearPrices) clearPrices(); await mtTick();
        let hasCat = false, hasPrice = false;
        try {
            const wb = await mtReadBook(f);
            const rows = mtSheetRows(wb.Sheets[wb.SheetNames[0]], 60);
            hasCat = !!mtFindHeader(rows, { code: ["ITEM CODE-SAP", "MATERIAL CODE", "MATERIAL"], cat: ["CATEGORY"], sub: ["CATEGORY GROUPING"] });
            hasPrice = rows.some((r) => (r || []).some((v) => ["PREÇO", "PRECO", "PRICE", "VALOR", "PREÇO (KZ)", "W/IVA"].includes(mtNorm(v))));
        } catch (e) { return setMItems({ type: "err", text: String(e.message || e) }); }
        if (!hasCat && !hasPrice) return setMItems({ type: "err", text: "Não encontrei colunas de categorias (Material Code, Category, Category grouping) nem de preço (Price)." });
        if (hasCat) await importItems(f); else setMItems({ type: "info", text: "Sem colunas de categorias: as Metas ficam como estavam." });
        if (hasPrice && onPrices) await onPrices(f);
        else if (hasCat && clearPrices) clearPrices();
    };
    const importItems = async (f) => {
        busy(setMItems); await mtTick();
        try {
            const wb = await mtReadBook(f);
            const rows = mtSheetRows(wb.Sheets[wb.SheetNames[0]]);
            const H = mtFindHeader(rows, { code: ["ITEM CODE-SAP", "MATERIAL CODE", "MATERIAL"], desc_opt: ["ITEM DESCRIPTION", "MATERIAL DESCRIPTION", "DESCRIPTION", "PRODUTO"], cat: ["CATEGORY"], sub: ["CATEGORY GROUPING"], grp_opt: ["ITEM GROUPING"], brand_opt: ["BRAND", "MARCA"] });
            if (!H) throw new Error("Não encontrei as colunas Item Code-SAP (ou Material Code), Category e Category grouping.");
            const map = Object.assign({}, await mtItems(true));
            let n = 0;
            for (let i = H.i + 1; i < rows.length; i++) {
                const r = rows[i];
                const code = mtCode(r && r[H.idx.code]);
                if (!code || !r[H.idx.cat]) continue;
                map[code] = Object.assign({}, map[code] && map[code].w ? { w: map[code].w } : {}, { d: H.idx.desc_opt >= 0 ? String(r[H.idx.desc_opt] == null ? "" : r[H.idx.desc_opt]).replace(/\u00a0/g, " ").trim() : ((map[code] && map[code].d) || ""), c: mtNorm(r[H.idx.cat]), s: mtNorm(r[H.idx.sub] || r[H.idx.cat]) }, H.idx.grp_opt >= 0 && r[H.idx.grp_opt] ? { g: String(r[H.idx.grp_opt]).replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim() } : {}, H.idx.brand_opt >= 0 && r[H.idx.brand_opt] ? { b: mtNorm(r[H.idx.brand_opt]) } : (map[code] && map[code].b ? { b: map[code].b } : {}));
                n++;
            }
            await mtPut("metas_items/current", { map });
            mtStampImport("produtos", f.name);
            setMItems({ type: "ok", text: "Metas: " + n + " produtos com categoria. Se já existe previsão para o mês, clique em “Recalcular metas”." });
        } catch (e) { setMItems({ type: "err", text: String(e.message || e) }); }
    };
    const importFc = async (f) => {
        if (!fcMonth) return setMFc({ type: "err", text: "Escolha o mês." });
        busy(setMFc); await mtTick();
        try {
            const wb = await mtReadBook(f);
            const rows = mtSheetRows(wb.Sheets[wb.SheetNames[0]], 40);
            const H = mtFindHeader(rows, { code: ["ITEM CODE-SAP"], box: ["TOTAL BOXES"], desc_opt: ["DESIGNACAO", "DESIGNAÇÃO", "ITEM DESCRIPTION"], fam_opt: ["FAMILY"], sub_opt: ["SUB FAMILY"], kg_opt: ["KG PER BOX"] });
            if (!H) throw new Error("Não encontrei as colunas Item Code-SAP e Total Boxes.");
            const X = H.idx, fr = {};
            const cell = (r, j) => (j >= 0 ? String(r[j] == null ? "" : r[j]).trim() : "");
            for (let i = H.i + 1; i < rows.length; i++) {
                const r = rows[i];
                const code = mtCode(r && r[X.code]);
                if (!/^\d{6,}$/.test(code)) continue;
                const b = Number(r[X.box]) || 0;
                if (fr[code]) fr[code][1] += b;
                else fr[code] = [code, b, cell(r, X.desc_opt), cell(r, X.fam_opt), cell(r, X.sub_opt), X.kg_opt >= 0 ? (Number(r[X.kg_opt]) || 0) : 0];
            }
            const list = Object.values(fr);
            await mtSaveForecast(fcMonth, list, f.name);
            const t = await mtComputeTargets(fcMonth);
            mtStampImport("previsao", f.name);
            setMFc({ type: "ok", text: "Previsão de " + mtMonthLabel(fcMonth) + ": " + mtFmt(list.reduce((a, x) => a + x[1], 0)) + " caixas.\nMetas calculadas com base em " + t.histMonths.map(mtMonthLabel).join(", ") + "." + (t.notDistributed.length ? "\nAtenção: " + t.notDistributed.length + " produto(s) sem histórico não foram distribuídos." : "") });
        } catch (e) { setMFc({ type: "err", text: String(e.message || e) }); }
    };
    const recalc = async () => {
        setMFc({ type: "info", text: "A recalcular..." });
        try { const t = await mtComputeTargets(fcMonth); setMFc({ type: "ok", text: "Metas de " + mtMonthLabel(fcMonth) + " recalculadas (" + mtFmt(t.rows.reduce((a, r) => a + r[2], 0)) + " caixas, histórico " + t.histMonths.map(mtMonthLabel).join(", ") + ")." }); }
        catch (e) { setMFc({ type: "err", text: String(e.message || e) }); }
    };
    const importSeed = async (f) => {
        busy(setMSeed); await mtTick();
        try {
            const d = JSON.parse(await f.text());
            if (d.type !== "metas-seed") throw new Error("Ficheiro não reconhecido.");
            await mtPut("metas_items/current", { map: Object.assign({}, await mtItems(true), d.items) });
            const now = new Date().toISOString();
            for (const [m, rows] of Object.entries(d.sales)) await mtPut("metas_sales/" + m, { rows, updated: now, file: "dados iniciais" });
            await mtIndexAdd("salesMonths", Object.keys(d.sales));
            if (d.team) await mtMergeTeam(d.team);
            if (d.customers) await mtSaveCustomers(Object.assign({}, await mtCustomers(true), d.customers));
            await mtSaveForecast(d.forecast.month, d.forecast.rows, d.forecast.file);
            const t = await mtComputeTargets(d.forecast.month);
            mtStampImport("inicial", f.name);
            setMSeed({ type: "ok", text: "Dados iniciais carregados: " + Object.keys(d.sales).length + " meses de vendas, " + Object.keys(d.items).length + " produtos, " + Object.keys(d.team || {}).length + " vendedores.\nMetas de " + mtMonthLabel(d.forecast.month) + " calculadas (" + mtFmt(t.rows.reduce((a, r) => a + r[2], 0)) + " caixas)." });
        } catch (e) { setMSeed({ type: "err", text: String(e.message || e) }); }
    };
    return mtH("div", { className: "p-4 flex flex-col gap-4" },
        mtH(MtImpSection, { icon: "\uD83D\uDCC5", title: "Toda a semana", sub: "Vendas à segunda-feira; Dívidas e Cumprimento quando sair o relatório", open: true },
            mtH(MtFileCard, { title: "Vendas SAP", last: last("vendas", 7), help: "O relat\u00F3rio de vendas tal como sai do SAP, do dia 1 at\u00E9 hoje. N\u00E3o precisa de acrescentar colunas: o vendedor vem da lista de clientes (Customer Code), e o supervisor/canal/gestor da estrutura da equipa. Cada m\u00EAs no ficheiro substitui os dados desse m\u00EAs.", onFile: importSales, msg: mSales }),
            pending && mtH("div", { className: "bg-amber-50 border border-amber-300 rounded-xl p-3 flex flex-col gap-2" },
            mtH("div", { className: "font-bold text-amber-900 text-sm" }, "Clientes sem vendedor (" + pending.unknown.length + ")"),
            mtH("div", { className: "text-[11px] text-amber-800" }, "Escolha o vendedor de cada cliente e toque em \u201cGuardar\u201d. A app lembra-se para as pr\u00F3ximas importa\u00E7\u00F5es. Sugest\u00F5es pr\u00E9-escolhidas vieram do \u201cSales Person Name\u201d do SAP \u2014 confirme."),
            pending.unknown.map((u) => mtH("div", { key: u.cust, className: "bg-white border border-amber-200 rounded-lg p-2" },
                mtH("div", { className: "text-xs font-semibold text-stone-800" }, u.name || u.cust),
                mtH("div", { className: "text-[10px] text-stone-500" }, u.cust + " \u00B7 " + mtFmt(u.kz) + " Kz" + (u.hint ? " \u00B7 SAP: " + u.hint : "")),
                mtH("select", { value: assign[u.cust] || "", onChange: (e) => setAssign(Object.assign({}, assign, { [u.cust]: e.target.value })), className: "w-full mt-1 border border-stone-300 rounded px-2 py-1.5 text-xs bg-white" },
                    mtH("option", { value: "" }, "\u2014 escolher vendedor \u2014"),
                    sellers.map((n) => mtH("option", { key: n, value: n }, n))))),
            mtH("button", { onClick: applyAssign, className: "w-full bg-amber-600 text-white rounded-lg py-2.5 font-semibold active:bg-amber-700" }, "Guardar e atualizar vendas")),
            mtH(MtExtraImports, { part: "aging", last: last("dividas", 7) }),
            mtH(MtExtraImports, { part: "ful", last: last("cumprimento", 7) })),
        mtH(MtImpSection, { icon: "\uD83D\uDDD3\uFE0F", title: "Todo o mês", sub: "No início do mês", open: true },
            mtH(MtFileCard, { title: "Previsão do mês", last: last("previsao", 35), help: "Ficheiro de previsão com Item Code-SAP e Total Boxes. As metas são calculadas logo a seguir, pela quota de cada vendedor nos últimos " + MT_HIST_MONTHS + " meses.", onFile: importFc, msg: mFc },
            mtH("label", { className: "block mb-3" }, mtH("span", { className: "block text-[10px] text-stone-500 uppercase tracking-wide font-semibold mb-0.5" }, "Mês da previsão"),
                mtH("input", { type: "month", value: fcMonth, onChange: (e) => setFcMonth(e.target.value), className: "border border-stone-300 rounded-lg px-2 py-2 text-sm" })),
            mtH("button", { onClick: recalc, className: "w-full bg-white border-2 border-blue-900 text-blue-900 rounded-lg py-2.5 font-semibold mb-2 active:bg-blue-50" }, "Recalcular metas deste mês"))),
        mtH(MtImpSection, { icon: "\uD83D\uDD04", title: "Quando houver mudanças", sub: "Clientes, plano de mercados e produtos", open: true },
            mtH(MtFileCard, { title: "Lista de clientes", last: last("clientes"), help: "Excel com SAP Cust Code (ou Customer Code) e Sales Person; opcional: Supervisor, Channel, Manager, Director, Primavera Cust Code. Com a coluna Market (e Route Day opcional) também atualiza as rotas de todos os canais: com dia = rota fixa; sem dia = o vendedor escolhe o mercado no dia. Serve o ficheiro de 6 meses, os ficheiros de rotas, ou a lista exportada abaixo. Importar quando houver clientes novos ou mudan\u00E7as de vendedor: Dívidas, Vendas e Cumprimento passam logo para o novo vendedor (as vendas importadas antes desta versão só mudam se importar de novo o ficheiro SAP).", onFile: importClients, msg: mCli },
            mtH("button", { onClick: exportClients, className: "w-full bg-white border-2 border-blue-900 text-blue-900 rounded-lg py-2.5 font-semibold mb-2 active:bg-blue-50" }, "Exportar lista de clientes atual"),
            mtH("button", { onClick: reapplyClients, className: "w-full bg-white border-2 border-blue-900 text-blue-900 rounded-lg py-2.5 font-semibold mb-2 active:bg-blue-50" }, "Reaplicar lista de clientes aos dados")),
            cliReview && mtH(MtClientReview, { review: cliReview, onDone: (t) => { setCliReview(null); setMCli({ type: "ok", text: t }); } }),
            clients && mtH(MtMarketPlan, { clients, mode: "import", last: last("plano") }),
            mtH(MtFileCard, { title: "Produtos (categorias e preços)", last: mtH(MtLastImp, { d: [dates.produtos, dates.precos].filter(Boolean).sort((a, b) => String(b.at).localeCompare(String(a.at)))[0] }), help: "Um só Excel: Material Code (SAP), Material Description, Category, Category grouping, Item Grouping, Price, Peso, Brand, GROUP Description. As categorias vão para as Metas; os produtos com preço vão para as encomendas. Um ficheiro só com categorias, ou só com preços, atualiza só essa parte.", onFile: importProducts, msg: mItems, msg2: pricesMsg && { type: pricesMsg.type === "success" ? "ok" : pricesMsg.type === "error" ? "err" : "info", text: "Encomendas: " + pricesMsg.text } },
                mtH("div", { className: "text-[11px] text-stone-500 mb-2" }, "Encomendas: " + (priceCount || 0) + " produtos com preço na app."))),
        mtH(MtImpSection, { icon: "\uD83D\uDEE0\uFE0F", title: "Ajustes à lista de clientes", sub: "Mudar o vendedor de um cliente · juntar vendedores" },
            mtH(MtChangeSeller, null),
            mtH(MtMergeSellers, null)),
        mtH(MtImpSection, { icon: "\u2699\uFE0F", title: "Uma vez", sub: "Dados iniciais" },
            mtH(MtFileCard, { title: "Dados iniciais", last: last("inicial"), help: "Ficheiro dados_iniciais_metas.json já preparado (6 meses de vendas, estrutura da equipa, produtos e previsão). Carregar de preferência num computador.", accept: ".json", onFile: importSeed, msg: mSeed })));
}
function MetasProducts() {
    const [map, setMap] = useState(null);
    const [q, setQ] = useState("");
    const [saved, setSaved] = useState({});
    const [edit, setEdit] = useState({});
    const [msg, setMsg] = useState(null);
    const [busy, setBusy] = useState(false);
    const [onlyNoW, setOnlyNoW] = useState(false);
    useEffect(() => { mtItems(true).then(setMap); }, []);
    if (!map) return mtH("div", { className: "p-6 text-center text-stone-400 text-sm" }, "A carregar...");
    const Q = mtNorm(q);
    const noWCount = Object.keys(map).filter((c) => !(map[c].w > 0)).length;
    const codes = Object.keys(map).filter((c) => (!Q || c.includes(Q) || mtNorm(map[c].d).includes(Q)) && (!onlyNoW || (!(map[c].w > 0))))
        .sort((a, b) => (map[b].auto ? 1 : 0) - (map[a].auto ? 1 : 0) || map[a].c.localeCompare(map[b].c) || String(map[a].d).localeCompare(String(map[b].d))).slice(0, 200);
    // products whose boxes were changed and differ from what is saved
    const pending = Object.keys(edit).filter((c) => {
        const e = edit[c] || {}, m = map[c];
        return m && ((e.c != null && mtNorm(e.c) !== m.c) || (e.s != null && mtNorm(e.s) !== m.s) || (e.w != null && e.w !== "" && Number(String(e.w).replace(",", ".")) !== (m.w || 0)));
    });
    const apply = (m, c) => { const e = edit[c] || {}; const nw = e.w != null && e.w !== "" ? Number(String(e.w).replace(",", ".")) : m[c].w; const o = { d: m[c].d, c: mtNorm(e.c != null ? e.c : m[c].c), s: mtNorm(e.s != null ? e.s : m[c].s) }; if (nw > 0) o.w = nw; if (m[c].g) o.g = m[c].g; if (m[c].b) o.b = m[c].b; m[c] = o; };
    const save = async (c) => {
        const m = Object.assign({}, await mtItems(true));
        apply(m, c);
        await mtPut("metas_items/current", { map: m });
        setMap(m); setSaved(Object.assign({}, saved, { [c]: true }));
        setMsg({ type: "info", text: "Guardado. Para atualizar as metas, use \u201cGuardar tudo\u201d ou \u201cRecalcular metas\u201d em Importar." });
    };
    // save every changed product at once, then recalculate the most recent month's targets
    const saveAll = async () => {
        if (!pending.length) return;
        setBusy(true);
        setMsg({ type: "info", text: "A guardar " + pending.length + " produto(s) e a recalcular as metas..." });
        try {
            const m = Object.assign({}, await mtItems(true));
            pending.forEach((c) => apply(m, c));
            await mtPut("metas_items/current", { map: m });
            const ok = {}; pending.forEach((c) => { ok[c] = true; });
            setMap(m); setSaved(Object.assign({}, saved, ok)); setEdit({});
            const idx = await mtIndex(true);
            const months = (idx.targetMonths || []).slice().sort();
            const cur = mtThisMonth();
            const month = months.includes(cur) ? cur : months[months.length - 1];
            if (month) {
                const t = await mtComputeTargets(month);
                setMsg({ type: "ok", text: pending.length + " produto(s) guardado(s). Metas de " + mtMonthLabel(month) + " recalculadas (" + mtFmt(t.rows.reduce((a, r) => a + r[2], 0)) + " caixas)." });
            } else {
                setMsg({ type: "ok", text: pending.length + " produto(s) guardado(s)." });
            }
        } catch (e) { setMsg({ type: "err", text: String(e.message || e) }); }
        setBusy(false);
    };
    return mtH("div", { className: "p-4 pb-24 flex flex-col gap-2" },
        mtH("div", { className: "text-xs text-stone-500" }, "Produtos marcados \u201cauto\u201d vieram da previs\u00E3o sem estarem na lista de categorias \u2014 confirme a categoria. Altere as caixas e toque em \u201cGuardar tudo\u201d: grava todas as altera\u00E7\u00F5es e recalcula as metas do m\u00EAs."),
        mtH("input", { value: q, onChange: (e) => setQ(e.target.value), placeholder: "Procurar c\u00F3digo ou nome...", className: "w-full border border-stone-300 rounded-lg p-2.5 text-sm" }),
        mtH("div", { className: "flex gap-2" },
            mtH("button", { onClick: () => setOnlyNoW(false), className: `flex-1 rounded-lg py-2 text-xs font-semibold border ${!onlyNoW ? "bg-blue-900 text-white border-blue-900" : "bg-white text-stone-600 border-stone-200"}` }, "Todos"),
            mtH("button", { onClick: () => setOnlyNoW(true), className: `flex-1 rounded-lg py-2 text-xs font-semibold border ${onlyNoW ? "bg-amber-500 text-white border-amber-500" : "bg-white text-amber-700 border-amber-300"}` }, "Sem peso (" + noWCount + ")")),
        mtH("div", { className: "text-[10px] text-stone-400 -mb-1" }, "Categoria \u00B7 Subcategoria \u00B7 Kg por caixa"),
        codes.length === 0 && mtH("div", { className: "text-sm text-stone-400 text-center py-4" }, onlyNoW ? "Todos os produtos t\u00EAm peso." : "Nenhum produto."),
        codes.map((c) => mtH("div", { key: c, className: `bg-white border rounded-lg p-2.5 ${pending.includes(c) ? "border-amber-400" : "border-stone-200"}` },
            mtH("div", { className: "text-xs font-semibold text-stone-800" }, map[c].d, map[c].auto && mtH("span", { className: "ml-1 text-[10px] bg-amber-100 text-amber-800 px-1.5 py-0.5 rounded" }, "auto")),
            mtH("div", { className: "text-[10px] text-stone-400 mb-1" }, c),
            mtH("div", { className: "flex gap-1.5" },
                mtH("input", { defaultValue: map[c].c, onChange: (e) => setEdit(Object.assign({}, edit, { [c]: Object.assign({}, edit[c], { c: e.target.value }) })), className: "flex-1 min-w-0 border border-stone-300 rounded px-2 py-1 text-xs" }),
                mtH("input", { defaultValue: map[c].s, onChange: (e) => setEdit(Object.assign({}, edit, { [c]: Object.assign({}, edit[c], { s: e.target.value }) })), className: "flex-1 min-w-0 border border-stone-300 rounded px-2 py-1 text-xs" }),
                mtH("input", { defaultValue: map[c].w > 0 ? String(map[c].w) : "", inputMode: "decimal", placeholder: "kg/cx", onChange: (e) => setEdit(Object.assign({}, edit, { [c]: Object.assign({}, edit[c], { w: e.target.value.replace(/[^0-9.,]/g, "") }) })), className: `w-16 border rounded px-2 py-1 text-xs ${map[c].w > 0 ? "border-stone-300" : "border-amber-400 bg-amber-50"}` }),
                mtH("button", { onClick: () => save(c), className: "text-xs bg-blue-900 text-white px-2.5 rounded font-semibold" }, saved[c] && !pending.includes(c) ? "\u2713" : "Guardar")))),
        mtH("div", { className: "fixed bottom-0 left-0 right-0 z-20 bg-white border-t border-stone-200 p-3", style: { paddingBottom: "max(env(safe-area-inset-bottom), 0.75rem)" } },
            msg && mtH("div", { className: `text-xs mb-2 ${msg.type === "err" ? "text-rose-700" : msg.type === "ok" ? "text-emerald-700" : "text-blue-900"}` }, msg.text),
            mtH("button", { onClick: saveAll, disabled: busy || !pending.length, className: "w-full bg-emerald-600 disabled:bg-stone-300 text-white rounded-lg py-3 font-semibold active:bg-emerald-700" },
                busy ? "A guardar..." : pending.length ? "Guardar tudo (" + pending.length + ")" : "Guardar tudo")));
}
function MetasPins({ pins, onResetPin, onSetPin, alias, extraPeople, special, rosterMap }) {
    const [team, setTeam] = useState(null);
    const [msg, setMsg] = useState(null);
    const [q, setQ] = useState("");
    const [newPin, setNewPin] = useState({});
    const [adm1, setAdm1] = useState("");
    const [adm2, setAdm2] = useState("");
    const [dir1, setDir1] = useState("");
    const [ptab, setPtab] = useState(special ? "acesso" : "informal");
    useEffect(() => { mtTeam(true).then(setTeam); }, []);
    if (!team) return mtH("div", { className: "p-6 text-center text-stone-400 text-sm" }, "A carregar...");
    // everyone who can log in: SAP team (salespeople, supervisors, managers) + route teams + anyone who already has a PIN
    const people = {};
    const add = (name, role, ch) => { if (!name) return; const s = slugify(name); if (!s) return; if (!people[s]) people[s] = { name, slug: s, roles: new Set(), chs: {} }; if (role) people[s].roles.add(role); if (ch) people[s].chs[ch] = (people[s].chs[ch] || 0) + 1; };
    const teamBySlug = {}; Object.entries(team).forEach(([n, t]) => { teamBySlug[slugify(n)] = t; });
    Object.entries(team).forEach(([s, t]) => { add(s, "Vendedor", t.ch); add((alias && t.sup && alias[slugify(t.sup)]) || t.sup, "Supervisor", t.ch); add(t.mgr, "Gestor de Canal"); });
    // route teams: a supervisor belongs to the channel where their salespeople work
    Object.entries(rosterMap || {}).forEach(([sup, reps]) => reps.forEach((r) => { const ch = (teamBySlug[r.slug] || {}).ch || "INFORMAL LUANDA"; add(r.name, "Vendedor", ch); add(sup, "Supervisor", ch); }));
    (extraPeople || []).forEach(([n, r]) => add(n, r));
    Object.keys(pins || {}).forEach((s) => { if (!people[s]) people[s] = { name: s, slug: s, roles: new Set(["(outro)"]), chs: {} }; });
    // which channel tab each person is shown under
    Object.values(people).forEach((p) => {
        const top = Object.entries(p.chs).sort((a, b) => b[1] - a[1])[0];
        const ch = top ? top[0] : "";
        p.tab = p.roles.has("Gestor de Canal") ? "gestores" : (top ? lgTabOf(ch) : "outros");
        p.group = p.tab === "prov" ? lgProvLabel(ch) : "";
    });
    const PTABS = [...(special ? [["acesso", "Admin / Dire\u00E7\u00E3o"]] : []), ["informal", "Informal Luanda"], ["prov", "Prov\u00EDncias"], ["cashvan", "Cash Van"], ["formal", "Formal"], ["gestores", "Gestores"], ["outros", "Outros"]];
    const counts = {}; Object.values(people).forEach((p) => { counts[p.tab] = (counts[p.tab] || 0) + 1; });
    const Q = mtNorm(q);
    const list = Object.values(people).filter((p) => (Q ? mtNorm(p.name).includes(Q) : p.tab === ptab))
        .sort((a, b) => (a.group || "").localeCompare(b.group || "") || a.name.localeCompare(b.name));
    const setPin = async (p) => {
        const v = String(newPin[p.slug] || "").trim();
        if (!/^\d{4,6}$/.test(v)) return setMsg({ type: "err", text: "O PIN deve ter 4 a 6 d\u00EDgitos." });
        try { await onSetPin(p.slug, v); setNewPin(Object.assign({}, newPin, { [p.slug]: "" })); setMsg({ type: "ok", text: "Novo PIN de " + p.name + " guardado." }); }
        catch (e) { setMsg({ type: "err", text: "N\u00E3o foi poss\u00EDvel guardar o PIN. Verifique a liga\u00E7\u00E3o." }); }
    };
    const reset = async (p) => {
        if (!window.confirm("Repor o PIN de " + p.name + "? Na pr\u00F3xima entrada vai criar um PIN novo.")) return;
        try { await onResetPin(p.slug); setMsg({ type: "ok", text: "PIN de " + p.name + " reposto." }); }
        catch (e) { setMsg({ type: "err", text: "N\u00E3o foi poss\u00EDvel repor o PIN. Verifique a liga\u00E7\u00E3o." }); }
    };
    return mtH("div", { className: "p-4 flex flex-col gap-2" },
        mtH("div", { className: "text-xs text-stone-500" }, "Todos os utilizadores: vendedores, supervisores (incluindo prov\u00EDncias e Cash Van) e gestores de canal. Pode definir um PIN novo ou repor (a pessoa cria um novo na pr\u00F3xima entrada). \u00C9 o mesmo PIN do Plano de Rotas."),
        mtH("input", { value: q, onChange: (e) => setQ(e.target.value), placeholder: "Procurar nome em todos os canais...", className: "w-full border border-stone-300 rounded-lg p-2.5 text-sm" }),
        !Q && mtH("div", { className: "grid grid-cols-3 gap-1.5" }, PTABS.filter(([k]) => k === "acesso" || counts[k]).map(([k, l]) => mtH("button", { key: k, onClick: () => { setPtab(k); setMsg(null); }, className: `rounded-lg border py-2 px-1 text-center ${ptab === k ? "bg-blue-900 border-blue-900 text-white" : "bg-white border-stone-200 text-stone-700"}` },
            mtH("div", { className: "text-[12px] font-semibold leading-tight" }, l),
            k !== "acesso" && mtH("div", { className: `text-[10px] ${ptab === k ? "text-blue-200" : "text-stone-400"}` }, counts[k] + (counts[k] === 1 ? " pessoa" : " pessoas"))))),
        msg && mtH(MtMsg, { m: msg }),
        special && !Q && ptab === "acesso" && mtH("div", { className: "bg-stone-100 border border-stone-300 rounded-xl p-3 flex flex-col gap-3" },
            mtH("div", null,
                mtH("div", { className: "text-sm font-bold text-stone-800" }, "Administra\u00E7\u00E3o"),
                mtH("div", { className: "text-[11px] text-stone-500 mb-1.5" }, "Alterar o PIN de administrador"),
                mtH("div", { className: "flex gap-1.5" },
                    mtH("input", { type: "password", inputMode: "numeric", maxLength: 6, value: adm1, onChange: (e) => setAdm1(e.target.value.replace(/\D/g, "")), placeholder: "Novo PIN", className: "flex-1 min-w-0 border border-stone-300 rounded px-2 py-1.5 text-sm bg-white" }),
                    mtH("input", { type: "password", inputMode: "numeric", maxLength: 6, value: adm2, onChange: (e) => setAdm2(e.target.value.replace(/\D/g, "")), placeholder: "Confirmar", className: "flex-1 min-w-0 border border-stone-300 rounded px-2 py-1.5 text-sm bg-white" }),
                    mtH("button", { onClick: async () => {
                        if (!/^\d{4,6}$/.test(adm1)) return setMsg({ type: "err", text: "O PIN de administrador deve ter 4 a 6 d\u00EDgitos." });
                        if (adm1 !== adm2) return setMsg({ type: "err", text: "Os PINs n\u00E3o coincidem." });
                        try { await special.setAdminPin(adm1); setAdm1(""); setAdm2(""); setMsg({ type: "ok", text: "PIN de administrador atualizado." }); }
                        catch (e) { setMsg({ type: "err", text: "N\u00E3o foi poss\u00EDvel guardar o PIN." }); }
                    }, className: "text-xs bg-blue-900 text-white px-3 rounded font-semibold" }, "Guardar"))),
            mtH("div", { className: "border-t border-stone-300 pt-3" },
                mtH("div", { className: "flex items-center justify-between gap-2" },
                    mtH("div", null,
                        mtH("div", { className: "text-sm font-bold text-stone-800" }, "Dire\u00E7\u00E3o"),
                        mtH("div", { className: `text-[11px] ${special.ownerPin ? "text-emerald-600" : "text-amber-600"}` }, special.ownerPin ? "PIN definido" : "sem PIN")),
                    special.ownerPin && mtH("button", { onClick: async () => {
                        if (!window.confirm("Repor o PIN da Dire\u00E7\u00E3o? Ter\u00E1 de definir um novo na pr\u00F3xima entrada.")) return;
                        try { await special.resetOwnerPin(); setMsg({ type: "ok", text: "PIN da Dire\u00E7\u00E3o reposto." }); }
                        catch (e) { setMsg({ type: "err", text: "N\u00E3o foi poss\u00EDvel repor o PIN." }); }
                    }, className: "text-xs bg-rose-600 text-white px-3 py-2 rounded-lg font-semibold" }, "Repor")),
                mtH("div", { className: "flex gap-1.5 mt-2" },
                    mtH("input", { type: "password", inputMode: "numeric", maxLength: 6, value: dir1, onChange: (e) => setDir1(e.target.value.replace(/\D/g, "")), placeholder: special.ownerPin ? "Novo PIN" : "Definir PIN", className: "flex-1 min-w-0 border border-stone-300 rounded px-2 py-1.5 text-sm bg-white" }),
                    mtH("button", { onClick: async () => {
                        if (!/^\d{4,6}$/.test(dir1)) return setMsg({ type: "err", text: "O PIN da Dire\u00E7\u00E3o deve ter 4 a 6 d\u00EDgitos." });
                        try { await special.setOwnerPin(dir1); setDir1(""); setMsg({ type: "ok", text: "Novo PIN da Dire\u00E7\u00E3o guardado." }); }
                        catch (e) { setMsg({ type: "err", text: "N\u00E3o foi poss\u00EDvel guardar o PIN." }); }
                    }, className: "text-xs bg-blue-900 text-white px-3 rounded font-semibold" }, "Guardar")))),
        Q && list.length === 0 && mtH("div", { className: "text-sm text-stone-400 text-center py-4" }, "Ningu\u00E9m encontrado."),
        list.map((p, i) => mtH(React.Fragment, { key: p.slug },
            p.group && (i === 0 || list[i - 1].group !== p.group) && mtH("div", { className: "text-xs font-bold text-stone-500 uppercase tracking-wide mt-2" }, p.group),
            mtH("div", { className: "bg-white border border-stone-200 rounded-lg p-2.5" },
            mtH("div", { className: "flex items-center justify-between gap-2" },
                mtH("div", { className: "min-w-0" },
                    mtH("div", { className: "text-sm font-semibold text-stone-800 truncate" }, p.name),
                    mtH("div", { className: "text-[11px] text-stone-400" }, [...p.roles].join(" \u00B7 ") + " \u00B7 ", mtH("span", { className: pins[p.slug] ? "text-emerald-600" : "text-amber-600" }, pins[p.slug] ? "PIN definido" : "sem PIN"))),
                pins[p.slug] && mtH("button", { onClick: () => reset(p), className: "text-xs bg-rose-600 text-white px-3 py-2 rounded-lg font-semibold shrink-0" }, "Repor")),
            mtH("div", { className: "flex gap-1.5 mt-2" },
                mtH("input", { type: "password", inputMode: "numeric", maxLength: 6, value: newPin[p.slug] || "", onChange: (e) => setNewPin(Object.assign({}, newPin, { [p.slug]: e.target.value.replace(/\D/g, "") })), placeholder: pins[p.slug] ? "Novo PIN" : "Definir PIN", className: "flex-1 min-w-0 border border-stone-300 rounded px-2 py-1.5 text-sm tracking-widest" }),
                mtH("button", { onClick: () => setPin(p), className: "text-xs bg-blue-900 text-white px-3 rounded font-semibold" }, "Guardar"))))));
}
function mtSheetName(n, used) {
    let s = String(n).replace(/[\[\]:*?\/\\]/g, " ").slice(0, 31).trim() || "Folha";
    const b = s; let i = 2;
    while (used.has(s)) s = b.slice(0, 27) + " " + i++;
    used.add(s);
    return s;
}
function MetasExport() {
    const [idx, setIdx] = useState(null);
    const [month, setMonth] = useState("");
    const [who, setWho] = useState("");
    const [team, setTeam] = useState({});
    const [msg, setMsg] = useState(null);
    useEffect(() => { (async () => { const i = await mtIndex(true); setIdx(i); const ms = (i.targetMonths || []).slice().sort().reverse(); setMonth(ms[0] || ""); setTeam(await mtTeam(true)); })(); }, []);
    if (!idx) return mtH("div", { className: "p-6 text-center text-stone-400 text-sm" }, "A carregar...");
    const months = (idx.targetMonths || []).slice().sort().reverse();
    if (!months.length) return mtH("div", { className: "p-4 text-sm text-stone-500" }, "Ainda não há metas para exportar.");
    const load = async () => {
        const [items, targets, sales] = await Promise.all([mtItems(true), mtGet("metas_targets/" + month, true), mtGet("metas_sales/" + month, true)]);
        return { items, targets: targets || { rows: [] }, sales: sales || { rows: [] } };
    };
    const summaryFor = (d, seller) => {
        const out = {};
        const cats = new Set(d.targets.rows.map((r) => d.items[r[1]] && d.items[r[1]].c).filter(Boolean));
        const add = (s, code, v, isT) => { if (s !== seller) return; const i = d.items[code]; if (!i || !cats.has(i.c)) return; const k = i.c + "|" + i.s; const o = out[k] || (out[k] = { c: i.c, s: i.s, t: 0, a: 0, tt: 0, at: 0 }); const kgT = i.w > 0 ? (v * i.w) / 1000 : 0; if (isT) { o.t += v; o.tt += kgT; } else { o.a += v; o.at += kgT; } };
        d.targets.rows.forEach((r) => add(r[0], r[1], r[2], true));
        d.sales.rows.forEach((r) => add(r[0], r[1], r[2], false));
        return Object.values(out).sort((a, b) => a.c.localeCompare(b.c) || a.s.localeCompare(b.s));
    };
    const exportMain = async () => { try { await needLib("xlsx"); } catch (libErr) { libFail(libErr); return; }
        setMsg({ type: "info", text: "A preparar Excel..." });
        try {
            const d = await load();
            const w = mtWeeksLeft(month);
            const names = who ? [who] : [...new Set(d.targets.rows.map((r) => r[0]))].sort((a, b) => a.localeCompare(b));
            const cats = [...new Set(d.targets.rows.map((r) => d.items[r[1]] && d.items[r[1]].c).filter(Boolean))].sort();
            const wb = XLSX.utils.book_new(), used = new Set();
            const res = [["Vendedor", "Supervisor", "Canal", "Gestor", ...cats.flatMap((c) => [c + " Meta", c + " Realizado"]), "Meta total", "Realizado total", "Pendente", "% Atingido", "Meta (t)", "Realizado (t)", "% Atingido (t)"]];
            const sheets = [];
            for (const n of names) {
                const rows = summaryFor(d, n);
                const t = team[n] || {};
                const aoa = [["Metas de vendas — " + n], ["Mês: " + mtMonthLabel(month), "Supervisor: " + (t.sup || ""), "Canal: " + (t.ch || ""), "Semanas restantes: " + w], [], ["Categoria", "Subcategoria", "Meta (caixas)", "Realizado", "Pendente", "% Atingido", "Necessário por semana", "Meta (t)", "Realizado (t)"]];
                let T = 0, A = 0, TT = 0, AT = 0; const byC = {};
                for (const r of rows) {
                    const p = Math.max(r.t - r.a, 0);
                    aoa.push([r.c, r.s, Math.round(r.t), Math.round(r.a), Math.round(p), r.t ? Math.round((r.a / r.t) * 1000) / 10 : null, w ? Math.ceil(p / w) : null, Math.round(r.tt * 10) / 10, Math.round(r.at * 10) / 10]); TT += r.tt; AT += r.at;
                    T += r.t; A += r.a; byC[r.c] = byC[r.c] || [0, 0]; byC[r.c][0] += r.t; byC[r.c][1] += r.a;
                }
                aoa.push(["TOTAL", "", Math.round(T), Math.round(A), Math.round(Math.max(T - A, 0)), T ? Math.round((A / T) * 1000) / 10 : null, w ? Math.ceil(Math.max(T - A, 0) / w) : null, Math.round(TT * 10) / 10, Math.round(AT * 10) / 10]);
                const ws = XLSX.utils.aoa_to_sheet(aoa);
                ws["!cols"] = [{ wch: 16 }, { wch: 22 }, { wch: 14 }, { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 20 }];
                sheets.push([n, ws]);
                res.push([n, t.sup || "", t.ch || "", t.mgr || "", ...cats.flatMap((c) => [Math.round((byC[c] || [0])[0]), Math.round((byC[c] || [0, 0])[1])]), Math.round(T), Math.round(A), Math.round(Math.max(T - A, 0)), T ? Math.round((A / T) * 1000) / 10 : null, Math.round(TT * 10) / 10, Math.round(AT * 10) / 10, TT ? Math.round((AT / TT) * 1000) / 10 : null]);
            }
            if (!who) { const ws = XLSX.utils.aoa_to_sheet(res); ws["!cols"] = [{ wch: 40 }, { wch: 22 }, { wch: 18 }, { wch: 16 }]; XLSX.utils.book_append_sheet(wb, ws, mtSheetName("Resumo", used)); }
            for (const [n, ws] of sheets) XLSX.utils.book_append_sheet(wb, ws, mtSheetName(n, used));
            XLSX.writeFile(wb, "Metas_" + month + (who ? "_" + slugify(who) : "") + ".xlsx");
            setMsg({ type: "ok", text: "Excel exportado." });
        } catch (e) { setMsg({ type: "err", text: String(e.message || e) }); }
    };
    const exportDetail = async () => { try { await needLib("xlsx"); } catch (libErr) { libFail(libErr); return; }
        setMsg({ type: "info", text: "A preparar Excel..." });
        try {
            const d = await load();
            const act = {};
            d.sales.rows.forEach(([s, c, q]) => { act[s + "|" + c] = (act[s + "|" + c] || 0) + q; });
            const aoa = [["Vendedor", "Supervisor", "Canal", "Categoria", "Subcategoria", "Código SAP", "Produto", "Meta", "Realizado", "Pendente", "Base do cálculo", "Kg/caixa", "Meta (t)", "Realizado (t)"]];
            for (const [s, c, v, b] of d.targets.rows) {
                if (who && s !== who) continue;
                const a = act[s + "|" + c] || 0, i = d.items[c] || {}, t = team[s] || {};
                aoa.push([s, t.sup || "", t.ch || "", i.c, i.s, c, i.d, v, Math.round(a), Math.max(Math.round(v - a), 0), b, i.w || null, i.w ? Math.round(v * i.w) / 1000 : null, i.w ? Math.round(a * i.w) / 1000 : null]);
            }
            const wb = XLSX.utils.book_new();
            const ws = XLSX.utils.aoa_to_sheet(aoa);
            ws["!cols"] = [{ wch: 36 }, { wch: 20 }, { wch: 18 }, { wch: 12 }, { wch: 20 }, { wch: 13 }, { wch: 44 }];
            XLSX.utils.book_append_sheet(wb, ws, "Detalhe");
            XLSX.writeFile(wb, "Metas_detalhe_" + month + ".xlsx");
            setMsg({ type: "ok", text: "Excel exportado." });
        } catch (e) { setMsg({ type: "err", text: String(e.message || e) }); }
    };
    const sellers = Object.keys(team).sort((a, b) => a.localeCompare(b));
    return mtH("div", { className: "p-4 flex flex-col gap-3" },
        mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-4 flex flex-col gap-3" },
            mtH(MtSelect, { label: "Mês", value: month, onChange: setMonth, options: months.map((m) => [m, mtMonthLabel(m)]) }),
            mtH(MtSelect, { label: "Vendedor", value: who, onChange: setWho, options: [["", "Todos (resumo + uma folha por vendedor)"], ...sellers.map((s) => [s, s])] }),
            mtH("button", { onClick: exportMain, className: "w-full bg-emerald-600 text-white rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-emerald-700" }, mtH(Download, { size: 16 }), " Exportar Excel"),
            mtH("button", { onClick: exportDetail, className: "w-full bg-white border-2 border-emerald-600 text-emerald-700 rounded-lg py-3 font-semibold active:bg-emerald-50" }, "Exportar detalhe por produto"),
            mtH(MtMsg, { m: msg })));
}

// ---- Company sales (Dire\u00E7\u00E3o): everything in the SAP report, in Kz / tons / boxes ----
function mtTitle(s) { return String(s || "").toLowerCase().replace(/\b\w/g, (c) => c.toUpperCase()); }
function mtChannelLabel(ch) { const c = String(ch || "").trim(); if (!c) return "Outros"; return mtTitle(c.replace(/\s*PROVINCE\s*$/i, "")) + (/PROVINCE/i.test(c) ? " (Província)" : ""); }
function CompanySales() {
    const [idx, setIdx] = useState(null);
    const [all, setAll] = useState(null); // { month: rows }
    const [items, setItems] = useState({});
    const [team, setTeam] = useState({});
    const [prodBrand, setProdBrand] = useState({}); // product code -> brand, from the order price list (when Metas has no brand)
    const [selMonths, setSelMonths] = useState([]); // one or more months (summed)
    const [unit, setUnit] = useState("kz");
    // drill-down like Metas: Início > Gestor > Canal > Supervisor > Vendedor
    const [path, setPath] = useState([]); // [{ k: "mgr"|"ch"|"sup"|"seller", val }]
    const [chans, setChans] = useState([]); // channel filter (several allowed); empty = all
    const [cats, setCats] = useState([]); // category filter (several allowed); empty = all
    const [openCats, setOpenCats] = useState([]); // Por categoria: categories opened (several at once) to show their subcategories
    const [openSubs, setOpenSubs] = useState([]); // ... and subcategories opened to show their item groupings
    const [prodQ, setProdQ] = useState(""); // search in Produtos mais vendidos
    const [openT, setOpenT] = useState([]); // rows opened in the other tables (gestor / canal ...): "tabela\u0002chave"
    const [brands, setBrands] = useState([]); // brand filter (several allowed); empty = all
    const [bMode, setBMode] = useState("v"); // Por marca e canal: "v" = values, "p" = % of each channel
    const [fPanel, setFPanel] = useState(null); // filter panel open under the 2 buttons: "m" (meses) | "c" (categorias) | null
    // while a panel is open the choice is a draft; it is applied when the panel closes (OK, tap outside, scroll)
    const [dM, setDM] = useState([]); // draft months
    const [dC, setDC] = useState([]); // draft categories (explicit list; all ticked = Todas)
    const draftRef = useRef({});
    const stickRef = useRef(null), monthRowRef = useRef(null);
    const [stickTop, setStickTop] = useState(0);
    const month = selMonths.length ? selMonths[selMonths.length - 1] : "";
    const setMonth = (m) => setSelMonths(m ? [m] : []);
    const [err, setErr] = useState(null);
    const [topN, setTopN] = useState(15);
    useEffect(() => {
        let dead = false;
        (async () => {
            try {
                const [i, it, tm] = await Promise.all([mtIndex(true), mtItems(true), mtTeam(true)]);
                const ms = (i.salesMonths || []).slice().sort();
                const docs = await Promise.all(ms.map((m) => mtGet("metas_sales/" + m, true)));
                if (dead) return;
                const a = {}; ms.forEach((m, k) => { a[m] = (docs[k] && docs[k].rows) || []; a[m].updated = docs[k] && docs[k].updated; });
                setIdx(i); setItems(it); setTeam(tm); setAll(a); setSelMonths(ms.length ? [ms[ms.length - 1]] : []);
                // brands: Metas products keep the "Brand" column of the products file; older imports don't, so the
                // order price list (products/current) fills the gap by product code
                try {
                    const pc = await fsGetDoc("products/current"), pb = {};
                    ((pc && pc.data) || []).forEach((p) => { const c = mtCode(p.code), b = mtNorm(p.brand); if (c && b) pb[c] = b; });
                    if (!dead) setProdBrand(pb);
                } catch (e) { }
            } catch (e) { if (!dead) setErr(String(e.message || e)); }
        })();
        return () => { dead = true; };
    }, []);
    // tons: the SAP "Tons" column when present, otherwise boxes x kg per box
    const val = (r, it, u) => u === "kz" ? (r[3] || 0) : u === "t" ? (r[4] != null ? r[4] : (it && it.w > 0 ? (r[2] * it.w) / 1000 : 0)) : r[2];
    const chOf = (seller) => (team[seller] && team[seller].ch) || "";
    const brandOf = (code) => (items[code] && items[code].b) || prodBrand[code] || "SEM MARCA";
    const fieldOf = (seller, k) => (k === "seller" ? seller : ((team[seller] && team[seller][k]) || ""));
    const ch = (path.find((p) => p.k === "ch") || {}).val || "";
    const lastK = path.length ? path[path.length - 1].k : null;
    const nextLevel = MT_LEVELS[lastK ? MT_LEVELS.findIndex(([k]) => k === lastK) + 1 : 0] || null;
    const pickChannel = (c) => {
        setChans([]);
        if (!c) return setPath([]);
        // the channel's manager goes in front when the channel has a single manager
        const mgrs = [...new Set(Object.values(team).filter((t) => t.ch === c).map((t) => t.mgr || ""))];
        setPath(mgrs.length === 1 && mgrs[0] ? [{ k: "mgr", val: mgrs[0] }, { k: "ch", val: c }] : [{ k: "ch", val: c }]);
    };
    const calc = useMemo(() => {
        if (!all || !month) return null;
        const chSet = new Set(chans), catSet = new Set(cats), brSet = new Set(brands);
        const pass = (r) => { const it = items[r[1]]; return path.every((p) => fieldOf(r[0], p.k) === p.val) && (!chSet.size || chSet.has(chOf(r[0]))) && (!catSet.size || catSet.has((it && it.c) || "SEM CATEGORIA")) && (!brSet.size || brSet.has(brandOf(r[1]))); };
        const tot = (rows) => { const o = { kz: 0, t: 0, cx: 0 }; rows.forEach((r) => { if (!pass(r)) return; const it = items[r[1]]; o.kz += r[3] || 0; o.t += val(r, it, "t"); o.cx += r[2]; }); return o; };
        const months = Object.keys(all).sort();
        const perMonth = months.map((m) => [m, tot(all[m])]);
        const sm = selMonths.filter((m) => all[m]).sort();
        const rows = [].concat(...sm.map((m) => all[m]));
        const byCh = {}, byCat = {}, bySub = {}, byGrp = {}, byProd = {}, byLevel = {};
        // pivot for Por categoria: key ("categoria", "categoria|sub", "categoria|sub|grupo") -> month -> totals
        const piv = {};
        sm.forEach((m) => all[m].forEach((r) => {
            if (!pass(r)) return;
            const it = items[r[1]];
            const v = { kz: r[3] || 0, t: val(r, it, "t"), cx: r[2] };
            const c = (it && it.c) || "SEM CATEGORIA", sk = c + "|" + ((it && it.s) || "SEM SUBCATEGORIA"), gk = sk + "|" + ((it && (it.g || it.d)) || r[1]);
            [c, sk, gk].forEach((k) => { const o = piv[k] || (piv[k] = {}); const x = o[m] || (o[m] = { kz: 0, t: 0, cx: 0 }); x.kz += v.kz; x.t += v.t; x.cx += v.cx; });
        }));
        rows.forEach((r) => {
            if (!pass(r)) return;
            const it = items[r[1]];
            const v = { kz: r[3] || 0, t: val(r, it, "t"), cx: r[2] };
            const add = (o, k, extra) => { const x = o[k] || (o[k] = Object.assign({ kz: 0, t: 0, cx: 0 }, extra)); x.kz += v.kz; x.t += v.t; x.cx += v.cx; };
            add(byCh, chOf(r[0]) || "OUTROS");
            if (nextLevel) add(byLevel, fieldOf(r[0], nextLevel[0]));
            add(byCat, (it && it.c) || "SEM CATEGORIA");
            const ck = ((it && it.c) || "SEM CATEGORIA") + "|" + ((it && it.s) || "SEM SUBCATEGORIA");
            add(bySub, ck);
            add(byGrp, ck + "|" + ((it && (it.g || it.d)) || r[1])); // item grouping (falls back to the product name)
            add(byProd, r[1], { name: (it && it.d) || r[1], c: (it && it.c) || "" });
        });
        const cur = tot(rows);
        // tree tables (months as columns): key = labels joined with \u0001 down the chain -> month -> totals
        const tree = (fns) => {
            const o = {};
            sm.forEach((m) => all[m].forEach((r) => {
                if (!pass(r)) return;
                const it = items[r[1]], v = { kz: r[3] || 0, t: val(r, it, "t"), cx: r[2] };
                let k = "";
                fns.forEach((fn, i) => { k = i ? k + "\u0001" + fn(r) : String(fn(r)); const x = o[k] || (o[k] = {}), y = x[m] || (x[m] = { kz: 0, t: 0, cx: 0 }); y.kz += v.kz; y.t += v.t; y.cx += v.cx; });
            }));
            return o;
        };
        const lvlIdx = nextLevel ? MT_LEVELS.findIndex(([k]) => k === nextLevel[0]) : -1;
        const levelTree = nextLevel ? tree(MT_LEVELS.slice(lvlIdx).map(([k]) => (r) => fieldOf(r[0], k) || "")) : null;
        const levelKinds = nextLevel ? MT_LEVELS.slice(lvlIdx) : [];
        const chanTree = path.length === 0 ? tree([(r) => chOf(r[0]) || "OUTROS", (r) => fieldOf(r[0], "sup") || "", (r) => r[0]]) : null;
        const prodTree = tree([(r) => r[1]]);
        const byCatAll = {};
        rows.forEach((r) => {
            if (!path.every((p) => fieldOf(r[0], p.k) === p.val) || (chSet.size && !chSet.has(chOf(r[0]))) || (brSet.size && !brSet.has(brandOf(r[1])))) return;
            const it = items[r[1]], k = (it && it.c) || "SEM CATEGORIA", x = byCatAll[k] || (byCatAll[k] = { kz: 0, t: 0, cx: 0 });
            x.kz += r[3] || 0; x.t += val(r, it, "t"); x.cx += r[2];
        });
        // comparison: the same number of months just before (only when the chosen months are consecutive)
        const ix = sm.map((m) => months.indexOf(m));
        const consecutive = ix.length > 0 && ix.every((v, k) => k === 0 || v === ix[k - 1] + 1);
        const prevMs = consecutive && ix[0] - ix.length >= 0 ? months.slice(ix[0] - ix.length, ix[0]) : [];
        const prev = prevMs.length ? tot([].concat(...prevMs.map((m) => all[m]))) : null;
        // previous period per channel (for the per-channel lines in the black card)
        const prevByCh = {};
        if (prevMs.length) [].concat(...prevMs.map((m) => all[m])).forEach((r) => { if (!pass(r)) return; const it = items[r[1]], k = chOf(r[0]) || "OUTROS", x = prevByCh[k] || (prevByCh[k] = { kz: 0, t: 0, cx: 0 }); x.kz += r[3] || 0; x.t += val(r, it, "t"); x.cx += r[2]; });
        // previous period per brand (for ▲▼ in Por marca e canal)
        const brandPrev = {};
        if (prevMs.length) [].concat(...prevMs.map((m) => all[m])).forEach((r) => { if (!pass(r)) return; const it = items[r[1]], b = brandOf(r[1]), x = brandPrev[b] || (brandPrev[b] = { kz: 0, t: 0, cx: 0 }); x.kz += r[3] || 0; x.t += val(r, it, "t"); x.cx += r[2]; });
        const brandList = [...new Set([].concat(...Object.values(all)).map((r) => brandOf(r[1])))].sort((a, b) => (a === "SEM MARCA") - (b === "SEM MARCA") || a.localeCompare(b));
        // Por marca e canal: key "marca" / "marca\u0001categoria" -> channel -> totals (chosen months summed)
        const brandCh = {};
        rows.forEach((r) => {
            if (!pass(r)) return;
            const it = items[r[1]], v = { kz: r[3] || 0, t: val(r, it, "t"), cx: r[2] }, c = chOf(r[0]) || "OUTROS", b = brandOf(r[1]);
            const ck = b + "\u0001" + ((it && it.c) || "SEM CATEGORIA");
            [b, ck, ck + "\u0001" + ((it && it.s) || "SEM SUBCATEGORIA")].forEach((k) => { const o = brandCh[k] || (brandCh[k] = {}), x = o[c] || (o[c] = { kz: 0, t: 0, cx: 0 }); x.kz += v.kz; x.t += v.t; x.cx += v.cx; });
        });
        const channels = [...new Set(Object.values(all).flat().map((r) => chOf(r[0])).filter(Boolean))].sort();
        const levelTitle = nextLevel ? { mgr: "Por gestor", ch: "Por canal", sup: "Por supervisor", seller: "Por vendedor" }[nextLevel[0]] : "";
        const catList = [...new Set(Object.values(items).map((i) => i.c))].sort();
        return { cur, prev, prevMs, prevByCh, brandCh, brandPrev, brandList, sm, perMonth, byCh, byCat, bySub, byGrp, piv, byCatAll, levelTree, levelKinds, chanTree, prodTree, byProd, byLevel, levelTitle, channels, catList, months };
    }, [all, items, team, prodBrand, selMonths, path, chans, cats, brands]);
    useEffect(() => {
        const el = stickRef.current; if (!el) return;
        const measure = () => {
            let h = 0;
            document.querySelectorAll(".sticky, .mt-shell-top").forEach((x) => {
                if (x === el || x.contains(el) || !(x.compareDocumentPosition(el) & Node.DOCUMENT_POSITION_FOLLOWING)) return;
                const cs = getComputedStyle(x); if (cs.position !== "sticky" || cs.display === "none" || parseFloat(cs.top) > 1) return;
                h = Math.max(h, x.offsetHeight);
            });
            setStickTop(h);
        };
        measure(); window.addEventListener("resize", measure);
        const t = setTimeout(measure, 300);
        return () => { window.removeEventListener("resize", measure); clearTimeout(t); };
    }, [!!calc]);
    draftRef.current = { fPanel, dM, dC, catList: calc ? calc.catList : [] };
    const closePanel = () => {
        const { fPanel: k, dM: m, dC: c, catList } = draftRef.current;
        if (k === "m" && m.length) setSelMonths(m.slice().sort());
        if (k === "c" && c.length) setCats(catList.every((x) => c.includes(x)) ? [] : c.slice().sort());
        setFPanel(null);
    };
    const closeRef = useRef(closePanel); closeRef.current = closePanel;
    // the open filter panel closes (and applies) by itself when the page is scrolled or when tapping outside it
    useEffect(() => {
        if (!fPanel) return;
        const isDoc = (t) => t === document || t === document.documentElement || t === document.body;
        const pos = (t) => isDoc(t) ? (window.scrollY || document.documentElement.scrollTop || 0) : (t.scrollTop || 0);
        // positions when the panel opened, so the first scroll already counts
        const start = new Map([[document, pos(document)]]);
        document.querySelectorAll("*").forEach((x) => { if (x.scrollTop > 0) start.set(x, x.scrollTop); });
        const onScroll = (e) => {
            const t = isDoc(e.target) ? document : e.target, el = stickRef.current;
            if (el && t instanceof Node && t !== document && el.contains(t)) return;
            if (t && t.closest && t.closest("[data-hscroll]")) return; // sideways swipe in the table
            if (!start.has(t)) start.set(t, 0);
            if (Math.abs(pos(t) - start.get(t)) > 40) closeRef.current();
        };
        const onDown = (e) => { const el = stickRef.current; if (el && !el.contains(e.target)) closeRef.current(); };
        document.addEventListener("scroll", onScroll, true);
        document.addEventListener("pointerdown", onDown, true);
        return () => { document.removeEventListener("scroll", onScroll, true); document.removeEventListener("pointerdown", onDown, true); };
    }, [fPanel]);
    // newest months are on the right: keep them in view
    useEffect(() => { const r = monthRowRef.current; if (r) r.scrollLeft = r.scrollWidth; }, [!!calc]);
    if (err) return mtH("div", { className: "p-4" }, mtH("div", { className: "bg-rose-50 border border-rose-200 text-rose-800 text-sm rounded-lg p-3" }, err));
    if (!calc) return mtH("div", { className: "p-6 text-center text-stone-400 text-sm" }, idx && !month ? "Ainda não há vendas importadas." : "A carregar vendas...");
    const U = { kz: ["Kz", (n) => mtFmt(n) + " Kz"], t: ["Toneladas", (n) => mtFmtT(n) + " t"], cx: ["Caixas", (n) => mtFmt(n) + " cx"] };
    const fmtU = U[unit][1];
    // "Agosto 2026" / "Jul – Set 2026" / "Jun + Set 2026"
    const monthsLabel = (ms, short) => {
        if (!ms || !ms.length) return "";
        if (ms.length === 1) return short ? MT_MESES[+ms[0].split("-")[1] - 1] : mtMonthLabel(ms[0]);
        const ab = (m) => MT_MESES[+m.split("-")[1] - 1].slice(0, 3);
        const years = [...new Set(ms.map((m) => m.split("-")[0]))];
        const ix = ms.map((m) => calc.months.indexOf(m));
        const consecutive = ix.every((v, k) => k === 0 || v === ix[k - 1] + 1);
        const yr = years.length === 1 && !short ? " " + years[0] : "";
        if (years.length > 1) return consecutive ? ab(ms[0]) + " " + ms[0].slice(2, 4) + " – " + ab(ms[ms.length - 1]) + " " + ms[ms.length - 1].slice(2, 4) : ms.map((m) => ab(m) + " " + m.slice(2, 4)).join(" + ");
        return (consecutive && ms.length > 2 ? ab(ms[0]) + " – " + ab(ms[ms.length - 1]) : ms.map(ab).join(" + ")) + yr;
    };
    const chanValues = chans.length ? chans : (ch ? [ch] : []);
    const onChans = (vals) => {
        if (vals.length <= 1) return pickChannel(vals[0] || "");
        setPath([]); setChans(vals);
    };
    const catLabel = cats.length === 0 ? "" : cats.length <= 2 ? cats.join(" + ") : cats.length + " categorias";
    const chanLabel = chans.length > 1 ? (chans.length <= 2 ? chans.map(mtChannelLabel).join(" + ") : chans.length + " canais") : "";
    const chg = (a, b) => (b ? Math.round(((a - b) / Math.abs(b)) * 1000) / 10 : null);
    const Chg = ({ a, b }) => { const c = chg(a, b); if (c == null) return null; return mtH("span", { className: `text-[11px] font-semibold ${c >= 0 ? "text-emerald-400" : "text-rose-400"}` }, (c >= 0 ? "▲ " : "▼ ") + Math.abs(c).toLocaleString("pt-PT") + "% vs " + monthsLabel(calc.prevMs, true)); };
    const BarList = ({ title, entries, label, onPick }) => {
        const list = entries.filter(([, v]) => v[unit] !== 0).sort((a, b) => b[1][unit] - a[1][unit]);
        const max = Math.max(1, ...list.map(([, v]) => Math.abs(v[unit])));
        const total = list.reduce((a, [, v]) => a + v[unit], 0);
        return mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3" },
            mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-2" }, title),
            list.length === 0 ? mtH("div", { className: "text-sm text-stone-400" }, "Sem vendas.") : list.map(([k, v]) => mtH("button", { key: k, onClick: onPick ? () => onPick(k) : undefined, className: "w-full text-left py-1.5" },
                mtH("div", { className: "flex justify-between gap-2 text-xs" },
                    mtH("span", { className: "font-semibold text-stone-800 truncate" }, label(k, v)),
                    mtH("span", { className: "text-stone-600 shrink-0" }, fmtU(v[unit]), mtH("span", { className: "text-stone-400" }, total ? "  " + Math.round((v[unit] / total) * 100) + "%" : ""))),
                mtH("div", { className: "h-1.5 bg-stone-100 rounded-full overflow-hidden mt-1" }, mtH("div", { className: "h-full bg-blue-900", style: { width: (Math.max(0, v[unit]) / max) * 100 + "%" } })))));
    };
    // Por categoria as a table like the Excel pivot: rows = categoria > subcategoria > item grouping,
    // columns = the months chosen at the top (+ Total). Several categories / subcategories can be open at once.
    const CatList = () => {
        const ms = calc.sm, multi = ms.length > 1;
        const cell = (k, m) => ((calc.piv[k] || {})[m] || {})[unit] || 0;
        const rowTot = (k) => ms.reduce((a, m) => a + cell(k, m), 0);
        const kids = (pre, depth) => Object.keys(calc.piv).filter((k) => k.startsWith(pre) && k.split("|").length === depth && rowTot(k) !== 0).sort((a, b) => rowTot(b) - rowTot(a));
        const cats = Object.keys(calc.piv).filter((k) => k.indexOf("|") < 0 && rowTot(k) !== 0).sort((a, b) => rowTot(b) - rowTot(a));
        const num = (n) => !n ? "" : unit === "kz" ? (n / 1e6).toLocaleString("pt-PT", { minimumFractionDigits: 1, maximumFractionDigits: 1 }) : unit === "t" ? n.toLocaleString("pt-PT", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : mtFmt(n);
        const toggle = (list, set, k) => set(list.includes(k) ? list.filter((x) => x !== k) : [...list, k]);
        const td = "px-2 py-1.5 text-right whitespace-nowrap";
        const first = "sticky left-0 z-[1] px-2 py-1.5 text-left whitespace-nowrap max-w-[150px] truncate shadow-[3px_0_4px_-3px_rgba(0,0,0,0.25)]";
        const cells = (k, cls) => [...ms.map((m) => mtH("td", { key: m, className: td + " " + cls }, num(cell(k, m)))), multi && mtH("td", { key: "t", className: td + " font-semibold " + cls }, num(rowTot(k)))];
        const body = [];
        cats.forEach((c) => {
            const cOpen = openCats.includes(c);
            body.push(mtH("tr", { key: c, onClick: () => toggle(openCats, setOpenCats, c), className: "cursor-pointer font-bold text-stone-900" },
                mtH("td", { className: first + " bg-white border-t border-stone-200" }, mtH("span", { className: "text-blue-600" }, cOpen ? "\u25BE " : "\u25B8 "), c),
                ...ms.map((m) => mtH("td", { key: m, className: td + " bg-white border-t border-stone-200" }, num(cell(c, m)))),
                multi && mtH("td", { key: "t", className: td + " bg-white border-t border-stone-200 text-blue-900" }, num(rowTot(c)))));
            if (!cOpen) return;
            kids(c + "|", 2).forEach((sk) => {
                const sOpen = openSubs.includes(sk), gl = kids(sk + "|", 3);
                body.push(mtH("tr", { key: sk, onClick: () => toggle(openSubs, setOpenSubs, sk), className: "cursor-pointer text-stone-600" },
                    mtH("td", { className: first + " bg-slate-50 pl-5" }, mtH("span", { className: "text-blue-600" }, sOpen ? "\u25BE " : "\u25B8 "), sk.split("|")[1]), ...cells(sk, "bg-slate-50")));
                if (sOpen) gl.forEach((gk) => body.push(mtH("tr", { key: gk, className: "text-stone-500 text-[10.5px]" },
                    mtH("td", { className: first + " bg-slate-100 pl-8" }, gk.split("|")[2]), ...cells(gk, "bg-slate-100"))));
            });
        });
        const grand = (m) => cats.reduce((a, c) => a + cell(c, m), 0);
        return mtH("div", { className: "bg-white border border-stone-200 rounded-xl overflow-hidden" },
            mtH("div", { className: "flex justify-between items-baseline px-3 pt-3 pb-2" },
                mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide" }, "Por categoria \u00b7 toque para abrir"),
                mtH("div", { className: "text-[10px] text-stone-400" }, unit === "kz" ? "M Kz" : unit === "t" ? "Toneladas" : "Caixas")),
            cats.length === 0 ? mtH("div", { className: "text-sm text-stone-400 px-3 pb-3" }, "Sem vendas.") :
                mtH("div", { "data-hscroll": "1", className: "overflow-x-auto overflow-y-hidden", style: { overflowX: "auto", overflowY: "hidden", overscrollBehaviorX: "none", WebkitOverflowScrolling: "touch" } },
                    mtH("table", { className: "w-full text-[11px] border-separate", style: { borderSpacing: 0 } },
                        mtH("thead", null, mtH("tr", { className: "bg-blue-900 text-white" },
                            mtH("th", { className: first + " bg-blue-900 font-semibold" }, "Categoria"),
                            ms.map((m) => mtH("th", { key: m, className: td + " font-semibold" }, MT_MESES[+m.split("-")[1] - 1].slice(0, 3) + (calc.sm.some((x) => x.slice(0, 4) !== m.slice(0, 4)) ? " " + m.slice(2, 4) : ""))),
                            multi && mtH("th", { className: td + " font-semibold" }, "Total"))),
                        mtH("tbody", null, ...body,
                            mtH("tr", { key: "_tot", className: "font-bold text-white" },
                                mtH("td", { className: first + " bg-blue-900" }, "Total"),
                                ...ms.map((m) => mtH("td", { key: m, className: td + " bg-blue-900" }, num(grand(m)))),
                                multi && mtH("td", { key: "t", className: td + " bg-blue-900 text-white" }, num(ms.reduce((a, m) => a + grand(m), 0))))))),
            ms.length === 1 && mtH("div", { className: "text-[10px] text-stone-400 px-3 py-2" }, "Escolha mais meses no bot\u00e3o \uD83D\uDCC5 (ou Todos) para os ver lado a lado."));
    };
    // the other boxes, same look as Por categoria: rows (several can be opened in place) x chosen months + Total
    const TreeTable = ({ id, title, data, head, kinds, pct, limit, rank, label, search }) => {
        const ms = calc.sm, multi = ms.length > 1, SEP = "\u0001";
        const cell = (k, m) => ((data[k] || {})[m] || {})[unit] || 0;
        const rowTot = (k) => ms.reduce((a, m) => a + cell(k, m), 0);
        const depthOf = (k) => k.split(SEP).length;
        const kids = (pre) => Object.keys(data).filter((k) => k.startsWith(pre + SEP) && depthOf(k) === depthOf(pre) + 1 && rowTot(k) !== 0).sort((a, b) => rowTot(b) - rowTot(a));
        const allTops = Object.keys(data).filter((k) => k.indexOf(SEP) < 0 && rowTot(k) !== 0).sort((a, b) => rowTot(b) - rowTot(a));
        const rankOf = {}; allTops.forEach((k, i) => { rankOf[k] = i; });
        const norm = (x) => String(x || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
        const q = search ? norm(prodQ).trim() : "";
        // match the start of words in the name (so "750" or "1.5kg" find the size, not digits inside codes); a code needs 4+ digits
        const words = (x) => norm(x).split(/[^a-z0-9]+/).filter(Boolean);
        const qw = q ? words(q) : [];
        const tops = qw.length ? allTops.filter((k) => { const nw = words(label ? label(k, 0) : k); return qw.every((w) => nw.some((x) => x.startsWith(w)) || (/^\d{4,}$/.test(w) && String(k).includes(w))); }) : allTops;
        const grand = (m) => allTops.reduce((a, k) => a + cell(k, m), 0), G = ms.reduce((a, m) => a + grand(m), 0);
        const num = (n) => !n ? "" : unit === "kz" ? (n / 1e6).toLocaleString("pt-PT", { minimumFractionDigits: 1, maximumFractionDigits: 1 }) : unit === "t" ? n.toLocaleString("pt-PT", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : mtFmt(n);
        const td = "px-2 py-1.5 text-right whitespace-nowrap";
        const first = "sticky left-0 z-[1] px-2 py-1.5 text-left max-w-[170px] shadow-[3px_0_4px_-3px_rgba(0,0,0,0.25)]";
        const bg = ["bg-white", "bg-slate-50", "bg-slate-100", "bg-slate-100"], pad = ["", " pl-5", " pl-8", " pl-11"];
        const body = [];
        const add = (k, i) => {
            const d = depthOf(k) - 1, oid = id + "\u0002" + k, ch = d + 1 < (kinds ? kinds.length : 1) ? kids(k) : [], isOpen = openT.includes(oid), cls = bg[Math.min(d, 3)];
            const name = (label ? label(k.split(SEP)[d], d) : k.split(SEP)[d]) || "(sem nome)";
            body.push(mtH("tr", { key: k, onClick: ch.length ? () => setOpenT(isOpen ? openT.filter((x) => x !== oid) : [...openT, oid]) : undefined, className: (ch.length ? "cursor-pointer " : "") + (d ? "text-stone-600" : "font-bold text-stone-900") },
                mtH("td", { className: first + " " + cls + pad[Math.min(d, 3)] + (d ? "" : " border-t border-stone-200") + (rank ? " whitespace-normal leading-tight" : " whitespace-nowrap truncate") },
                    ch.length ? mtH("span", { className: "text-blue-600" }, isOpen ? "\u25BE " : "\u25B8 ") : null, rank && !d ? mtH("span", { className: "text-stone-400 font-semibold" }, ((rankOf[k] != null ? rankOf[k] : i) + 1) + " \u00b7 ") : null, name),
                ...ms.map((m) => mtH("td", { key: m, className: td + " " + cls + (d ? "" : " border-t border-stone-200") }, num(cell(k, m)))),
                multi && mtH("td", { key: "t", className: td + " " + cls + (d ? " font-semibold" : " border-t border-stone-200 text-blue-900") }, num(rowTot(k))),
                pct && mtH("td", { key: "p", className: td + " " + cls + " text-stone-400 font-normal" + (d ? "" : " border-t border-stone-200") }, G ? Math.round(rowTot(k) / G * 100) + "%" : "")));
            if (isOpen) ch.forEach((c) => add(c, 0));
        };
        tops.slice(0, limit || tops.length).forEach((k, i) => add(k, i));
        return mtH("div", { className: "bg-white border border-stone-200 rounded-xl overflow-hidden" },
            mtH("div", { className: "flex justify-between items-baseline px-3 pt-3 pb-2" },
                mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide" }, title),
                mtH("div", { className: "text-[10px] text-stone-400" }, unit === "kz" ? "M Kz" : unit === "t" ? "Toneladas" : "Caixas")),
            search && mtH("div", { className: "px-3 pb-2 relative" },
                mtH("input", { type: "search", value: prodQ, onChange: (e) => { setProdQ(e.target.value); }, placeholder: "\uD83D\uDD0D Procurar produto (nome ou c\u00f3digo)", className: "w-full border border-stone-300 rounded-lg px-3 py-2 text-sm focus:outline-none focus:border-blue-900" }),
                prodQ && mtH("button", { onClick: () => setProdQ(""), className: "absolute right-5 top-1/2 -translate-y-1/2 text-stone-400 text-lg leading-none px-1" }, "\u00d7")),
            tops.length === 0 ? mtH("div", { className: "text-sm text-stone-400 px-3 pb-3" }, q ? "Nenhum produto encontrado." : "Sem vendas.") :
                mtH("div", { "data-hscroll": "1", className: "overflow-x-auto overflow-y-hidden", style: { overflowX: "auto", overflowY: "hidden", overscrollBehaviorX: "none", WebkitOverflowScrolling: "touch" } },
                    mtH("table", { className: "w-full text-[11px] border-separate", style: { borderSpacing: 0 } },
                        mtH("thead", null, mtH("tr", { className: "bg-blue-900 text-white" },
                            mtH("th", { className: first + " bg-blue-900 font-semibold whitespace-nowrap" }, head),
                            ms.map((m) => mtH("th", { key: m, className: td + " font-semibold" }, MT_MESES[+m.split("-")[1] - 1].slice(0, 3) + (ms.some((x) => x.slice(0, 4) !== m.slice(0, 4)) ? " " + m.slice(2, 4) : ""))),
                            multi && mtH("th", { className: td + " font-semibold" }, "Total"),
                            pct && mtH("th", { className: td + " font-semibold" }, "%"))),
                        mtH("tbody", null, ...body,
                            (!limit || q) && mtH("tr", { key: "_tot", className: "font-bold text-white" },
                                mtH("td", { className: first + " bg-blue-900 whitespace-nowrap" }, q ? "Total (" + tops.length + ")" : "Total"),
                                ...ms.map((m) => mtH("td", { key: m, className: td + " bg-blue-900" }, num(q ? tops.reduce((a, k) => a + cell(k, m), 0) : grand(m)))),
                                multi && mtH("td", { key: "t", className: td + " bg-blue-900" }, num(q ? tops.reduce((a, k) => a + rowTot(k), 0) : G)),
                                pct && mtH("td", { key: "p", className: td + " bg-blue-900" }, "100%"))))),
            limit && tops.length > limit && mtH("button", { onClick: () => setTopN(topN + 20), className: "w-full text-sm text-blue-900 font-semibold py-2 border-t border-stone-100" }, "Ver mais"));
    };
    // Por marca e canal: rows = marca (tap to open its categories), columns = each channel in the data + Total (chosen months summed)
    const BrandMatrix = () => {
        const data = calc.brandCh, SEP = "\u0001";
        const sumK = (k) => Object.values(data[k] || {}).reduce((a, v) => a + (v[unit] || 0), 0);
        const chTot = {}; Object.keys(data).filter((k) => k.indexOf(SEP) < 0).forEach((k) => Object.entries(data[k]).forEach(([c, v]) => { chTot[c] = (chTot[c] || 0) + (v[unit] || 0); }));
        const cols = Object.keys(chTot).filter((c) => chTot[c] !== 0).sort((a, b) => chTot[b] - chTot[a]);
        const brands = Object.keys(data).filter((k) => k.indexOf(SEP) < 0 && sumK(k) !== 0).sort((a, b) => sumK(b) - sumK(a));
        const G = brands.reduce((a, k) => a + sumK(k), 0), multiCol = cols.length > 1;
        const num = (n) => !n ? "" : unit === "kz" ? (n / 1e6).toLocaleString("pt-PT", { minimumFractionDigits: 1, maximumFractionDigits: 1 }) : unit === "t" ? n.toLocaleString("pt-PT", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : mtFmt(n);
        const cell = (k, c) => ((data[k] || {})[c] || {})[unit] || 0;
        const pc = bMode === "p"; // % mode: each cell = share of that channel's total (the column adds up to 100%)
        const share = (n, of) => of ? (Math.round(n / of * 1000) / 10).toLocaleString("pt-PT") + "%" : "";
        const hasPrev = calc.prevMs.length > 0, pv = (k) => ((calc.brandPrev[k] || {})[unit]) || 0;
        const vsAnt = (k, cls) => { if (!hasPrev) return null; const c = k.indexOf(SEP) < 0 ? chg(sumK(k), pv(k)) : null; return mtH("td", { key: "_v", className: td + " " + cls }, c == null ? "" : mtH("span", { className: c >= 0 ? "text-emerald-600" : "text-rose-600" }, (c >= 0 ? "\u25B2 " : "\u25BC ") + Math.abs(c).toLocaleString("pt-PT") + "%")); };
        const td = "px-2 py-1.5 text-right whitespace-nowrap";
        const first = "sticky left-0 z-[1] px-2 py-1.5 text-left whitespace-nowrap max-w-[150px] truncate shadow-[3px_0_4px_-3px_rgba(0,0,0,0.25)]";
        const cells = (k, cls) => [...cols.map((c) => mtH("td", { key: c, className: td + " " + cls }, pc ? (cell(k, c) ? share(cell(k, c), chTot[c]) : "") : num(cell(k, c)))), multiCol && mtH("td", { key: "_t", className: td + " font-semibold " + cls }, pc ? share(sumK(k), G) : num(sumK(k))), !pc && mtH("td", { key: "_p", className: td + " text-stone-400 font-normal " + cls }, G ? Math.round(sumK(k) / G * 100) + "%" : ""), vsAnt(k, cls)];
        const exportB = () => { if (!window.XLSX) { needLib("xlsx").then(() => exportB()).catch(libFail); return; }
            const uL = unit === "kz" ? "Kz" : unit === "t" ? "Toneladas" : "Caixas", r2 = (n) => unit === "t" ? Math.round(n * 100) / 100 : Math.round(n);
            const head = ["Marca", "Categoria", "Subcategoria"].concat(cols.map((c) => mtChannelLabel(c === "OUTROS" ? "" : c) + " (" + uL + ")"), ["Total (" + uL + ")", "% do total"], hasPrev ? [monthsLabel(calc.prevMs) + " (" + uL + ")"] : []);
            const a1 = [head], a2 = [["Marca", "Categoria", "Subcategoria"].concat(cols.map((c) => mtChannelLabel(c === "OUTROS" ? "" : c) + " (% do canal)"), ["Total (% do total)"])];
            brands.forEach((b) => [b].concat(...kidsOf(b).map((c) => [c].concat(kidsOf(c)))).forEach((k) => {
                const nm = k.split(SEP);
                a1.push([nm[0], nm[1] || "(todas)", nm[2] || (nm[1] ? "(todas)" : "")].concat(cols.map((c) => r2(cell(k, c))), [r2(sumK(k)), G ? Math.round(sumK(k) / G * 1000) / 10 : 0], hasPrev ? [k.indexOf(SEP) < 0 ? r2(pv(k)) : ""] : []));
                a2.push([nm[0], nm[1] || "(todas)", nm[2] || (nm[1] ? "(todas)" : "")].concat(cols.map((c) => chTot[c] ? Math.round(cell(k, c) / chTot[c] * 1000) / 10 : 0), [G ? Math.round(sumK(k) / G * 1000) / 10 : 0]));
            }));
            a1.push(["Total", "", ""].concat(cols.map((c) => r2(chTot[c])), [r2(G), 100]));
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(a1), "Marca e canal");
            XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(a2), "% do canal");
            XLSX.writeFile(wb, "Vendas_marca_canal_" + calc.sm.join("_") + ".xlsx");
        };
        const body = [];
        // children of a row: brand -> its categories, category -> its subcategories
        const kidsOf = (pre) => Object.keys(data).filter((k) => k.startsWith(pre + SEP) && k.split(SEP).length === pre.split(SEP).length + 1 && sumK(k) !== 0).sort((x, y) => sumK(y) - sumK(x));
        brands.forEach((b) => {
            const oid = "brand\u0002" + b, isOpen = openT.includes(oid);
            body.push(mtH("tr", { key: b, onClick: () => setOpenT(isOpen ? openT.filter((x) => x !== oid) : [...openT, oid]), className: "cursor-pointer font-bold text-stone-900" },
                mtH("td", { className: first + " bg-white border-t border-stone-200" }, mtH("span", { className: "text-blue-600" }, isOpen ? "\u25BE " : "\u25B8 "), b), ...cells(b, "bg-white border-t border-stone-200")));
            if (isOpen) kidsOf(b).forEach((k) => {
                const cid = "brand\u0002" + k, cOpen = openT.includes(cid), subs = kidsOf(k);
                body.push(mtH("tr", { key: k, onClick: subs.length ? () => setOpenT(cOpen ? openT.filter((x) => x !== cid) : [...openT, cid]) : undefined, className: (subs.length ? "cursor-pointer " : "") + "font-semibold text-stone-700" },
                    mtH("td", { className: first + " bg-slate-50 pl-5" }, subs.length ? mtH("span", { className: "text-blue-600" }, cOpen ? "\u25BE " : "\u25B8 ") : null, k.split(SEP)[1]), ...cells(k, "bg-slate-50")));
                if (cOpen) subs.forEach((sk) => body.push(mtH("tr", { key: sk, className: "text-stone-500 text-[10.5px]" },
                    mtH("td", { className: first + " bg-slate-100 pl-8" }, sk.split(SEP)[2]), ...cells(sk, "bg-slate-100"))));
            });
        });
        return mtH("div", { className: "bg-white border border-stone-200 rounded-xl overflow-hidden" },
            mtH("div", { className: "flex justify-between items-baseline px-3 pt-3 pb-2" },
                mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide" }, (multiCol ? "Por marca e canal" : "Por marca") + " \u00b7 toque para abrir"),
                mtH("div", { className: "text-[10px] text-stone-400" }, pc ? "% do canal" : unit === "kz" ? "M Kz" : unit === "t" ? "Toneladas" : "Caixas")),
            brands.length > 0 && mtH("div", { className: "flex items-center gap-2 px-3 pb-2" },
                mtH("div", { className: "flex bg-stone-100 rounded-lg p-1 gap-1" },
                    [["v", "Valores"], ["p", "% do canal"]].map(([k, l]) => mtH("button", { key: k, onClick: () => setBMode(k), className: `px-3 py-1 rounded-md text-xs font-semibold ${bMode === k ? "bg-blue-900 text-white" : "text-stone-600"}` }, l))),
                mtH("button", { onClick: exportB, className: "ml-auto text-xs font-semibold text-emerald-700 border border-emerald-600 rounded-lg px-2.5 py-1 active:bg-emerald-50" }, "\u2B07 Excel")),
            brands.length === 0 ? mtH("div", { className: "text-sm text-stone-400 px-3 pb-3" }, "Sem vendas.") :
                mtH("div", { "data-hscroll": "1", className: "overflow-x-auto overflow-y-hidden", style: { overflowX: "auto", overflowY: "hidden", overscrollBehaviorX: "none", WebkitOverflowScrolling: "touch" } },
                    mtH("table", { className: "w-full text-[11px] border-separate", style: { borderSpacing: 0 } },
                        mtH("thead", null, mtH("tr", { className: "bg-blue-900 text-white" },
                            mtH("th", { className: first + " bg-blue-900 font-semibold" }, "Marca"),
                            cols.map((c) => mtH("th", { key: c, className: td + " font-semibold" }, mtChannelLabel(c === "OUTROS" ? "" : c))),
                            multiCol && mtH("th", { className: td + " font-semibold" }, "Total"),
                            !pc && mtH("th", { className: td + " font-semibold" }, "%"),
                            hasPrev && mtH("th", { className: td + " font-semibold" }, "vs ant."))),
                        mtH("tbody", null, ...body,
                            mtH("tr", { key: "_tot", className: "font-bold text-white" },
                                mtH("td", { className: first + " bg-blue-900" }, "Total"),
                                ...cols.map((c) => mtH("td", { key: c, className: td + " bg-blue-900" }, pc ? "100%" : num(chTot[c]))),
                                multiCol && mtH("td", { key: "_t", className: td + " bg-blue-900" }, pc ? "100%" : num(G)),
                                !pc && mtH("td", { key: "_p", className: td + " bg-blue-900" }, "100%"),
                                hasPrev && mtH("td", { key: "_v", className: td + " bg-blue-900" }, (() => { const c = chg(G, Object.values(calc.brandPrev).reduce((a, v) => a + (v[unit] || 0), 0)); return c == null ? "" : (c >= 0 ? "\u25B2 " : "\u25BC ") + Math.abs(c).toLocaleString("pt-PT") + "%"; })()))))),
            mtH("div", { className: "text-[10px] text-stone-400 px-3 py-2" }, (calc.sm.length > 1 ? "Meses escolhidos somados. " : "") + (brands.includes("SEM MARCA") ? "\u201cSEM MARCA\u201d = produtos sem marca no ficheiro de produtos: importe-o de novo com a coluna Brand. " : "") + (pc ? "% do canal = parte de cada marca nas vendas desse canal (cada coluna soma 100%). " : "") + (hasPrev ? "\u25B2\u25BC = total da marca vs " + monthsLabel(calc.prevMs) + (curOnly ? " (m\u00eas em curso: ainda incompleto)." : ".") : "")));
    };
    // filters: two buttons (\uD83D\uDCC5 meses / \uD83C\uDFF7\uFE0F categorias), each opens a small panel under them
    const allMonths = calc.months.length > 0 && calc.months.every((m) => selMonths.includes(m));
    const openPanel = (k) => {
        if (fPanel === k) return closePanel();
        if (fPanel) closePanel();
        setDM(selMonths.slice()); setDC(cats.length ? cats.slice() : calc.catList.slice()); setFPanel(k);
    };
    const toggle1 = (list, set, x) => set(list.includes(x) ? list.filter((y) => y !== x) : [...list, x]);
    const dAllM = calc.months.length > 0 && calc.months.every((m) => dM.includes(m));
    const dAllC = calc.catList.length > 0 && calc.catList.every((c) => dC.includes(c));
    const sameM = (arr) => !dAllM && dM.length === arr.length && arr.every((m) => dM.includes(m));
    const catOpts = calc.catList.slice().sort((a, b) => ((calc.byCatAll[b] || {})[unit] || 0) - ((calc.byCatAll[a] || {})[unit] || 0));
    const monthBtnLabel = allMonths ? "Todos os meses" : monthsLabel(calc.sm);
    const catBtnLabel = !cats.length ? "Todas" : cats.length === 1 ? cats[0] : cats.length + " categorias";
    const PBtn = ({ k, icon, label }) => mtH("button", { onClick: () => openPanel(k), className: `min-w-0 flex items-center justify-between gap-1 bg-white border rounded-xl px-3 py-2 text-sm active:bg-stone-100 ${fPanel === k ? "border-blue-900" : "border-stone-300"}` },
        mtH("span", { className: "truncate" }, icon + " ", mtH("b", { className: "font-semibold text-stone-800" }, label)), mtH("span", { className: "text-stone-400 text-xs shrink-0" }, fPanel === k ? "\u25B4" : "\u25BE"));
    const Opt = ({ on, onClick, children, cls }) => mtH("button", { onClick, className: `py-1.5 rounded-lg text-xs font-semibold ${on ? "bg-blue-900 text-white" : "bg-stone-100 text-stone-600 active:bg-stone-200"} ${cls || ""}` }, children);
    const pm = calc.perMonth.slice(-7);
    const pmMax = Math.max(1, ...pm.map(([, v]) => v[unit]));
    const prods = Object.entries(calc.byProd).filter(([, v]) => v[unit] > 0).sort((a, b) => b[1][unit] - a[1][unit]);
    const upd = all[month] && all[month].updated;
    // month in progress: compare the month's pace (projection to the full month), not a few days with a full month
    const curM = mtThisMonth(), curOnly = calc.sm.length === 1 && calc.sm[0] === curM;
    const dimCur = (() => { const [y, m] = curM.split("-").map(Number); return new Date(y, m, 0).getDate(); })();
    const domCur = (() => { const d = upd ? new Date(upd) : null; const t = new Date(); return d && localDateISO(d).slice(0, 7) === curM ? Math.max(1, d.getDate()) : t.getDate(); })();
    const proj = curOnly ? calc.cur[unit] * dimCur / domCur : null;
    return mtH("div", { className: "p-4 flex flex-col gap-3" },
        mtH("div", { className: "flex bg-white border border-stone-200 rounded-xl p-1 gap-1" },
            [["kz", "Valor (Kz)"], ["t", "Toneladas"], ["cx", "Caixas"]].map(([k, l]) => mtH("button", { key: k, onClick: () => setUnit(k), className: `flex-1 py-2 rounded-lg text-sm font-semibold ${unit === k ? "bg-blue-900 text-white" : "text-stone-600"}` }, l))),
        mtH("div", { ref: stickRef, className: "sticky z-10 -mx-4 px-4 py-2 bg-stone-50/95 backdrop-blur border-b border-stone-200 flex flex-col gap-2", style: { top: stickTop } },
            mtH("div", { className: "grid grid-cols-2 gap-2" },
                mtH(PBtn, { k: "m", icon: "\uD83D\uDCC5", label: monthBtnLabel }),
                mtH(PBtn, { k: "c", icon: "\uD83C\uDFF7\uFE0F", label: catBtnLabel })),
            fPanel === "m" && mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-2.5 flex flex-col gap-2 max-h-[60vh] overflow-y-auto" },
                mtH("div", { className: "text-[10px] font-bold text-stone-400 uppercase tracking-wide" }, "Atalhos"),
                mtH("div", { className: "grid grid-cols-4 gap-1.5" },
                    mtH(Opt, { on: sameM(calc.months.slice(-1)), onClick: () => setDM(calc.months.slice(-1)) }, "Este m\u00eas"),
                    mtH(Opt, { on: sameM(calc.months.slice(-3)), onClick: () => setDM(calc.months.slice(-3)) }, "3 meses"),
                    mtH(Opt, { on: sameM(calc.months.slice(-6)), onClick: () => setDM(calc.months.slice(-6)) }, "6 meses"),
                    mtH(Opt, { on: dAllM, onClick: () => setDM(dAllM ? [] : calc.months.slice()) }, "Todos")),
                mtH("div", { className: "text-[10px] font-bold text-stone-400 uppercase tracking-wide" }, "Ou toque nos meses"),
                mtH("div", { className: "grid grid-cols-4 gap-1.5" }, calc.months.map((m) => mtH(Opt, { key: m, on: dM.includes(m), onClick: () => toggle1(dM, setDM, m) }, MT_MESES[+m.split("-")[1] - 1].slice(0, 3) + " " + m.slice(2, 4)))),
                mtH("div", { className: "flex items-center justify-between gap-2" },
                    mtH("span", { className: "text-[11px] text-stone-400" }, dM.length ? "" : "Escolha pelo menos um m\u00eas"),
                    mtH("button", { onClick: closePanel, className: "bg-blue-900 text-white font-bold text-xs rounded-lg px-5 py-1.5" }, "OK"))),
            fPanel === "c" && mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-2.5 flex flex-col max-h-[60vh] overflow-y-auto" },
                mtH("button", { onClick: () => setDC(dAllC ? [] : calc.catList.slice()), className: "flex items-center gap-2 py-1.5 text-sm text-left" },
                    mtH("span", { className: `w-4 h-4 rounded flex items-center justify-center text-[10px] border ${dAllC ? "bg-blue-900 border-blue-900 text-white" : "border-stone-400"}` }, dAllC ? "\u2713" : ""),
                    mtH("span", { className: "font-semibold text-stone-800" }, "Todas")),
                catOpts.map((c) => mtH("button", { key: c, onClick: () => toggle1(dC, setDC, c), className: "flex items-center gap-2 py-1.5 text-sm text-left border-t border-stone-100" },
                    mtH("span", { className: `w-4 h-4 shrink-0 rounded flex items-center justify-center text-[10px] border ${dC.includes(c) ? "bg-blue-900 border-blue-900 text-white" : "border-stone-400"}` }, dC.includes(c) ? "\u2713" : ""),
                    mtH("span", { className: "text-stone-800 truncate" }, c),
                    mtH("span", { className: "ml-auto text-xs text-stone-400 shrink-0" }, fmtU((calc.byCatAll[c] || {})[unit] || 0)))),
                mtH("div", { className: "flex items-center justify-between gap-2 mt-1.5" },
                    mtH("span", { className: "text-[11px] text-stone-400" }, dC.length ? "" : "Escolha pelo menos uma categoria"),
                    mtH("button", { onClick: closePanel, className: "bg-blue-900 text-white font-bold text-xs rounded-lg px-5 py-1.5" }, "OK")))),
        mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3 flex flex-col gap-2" },
            mtH("div", { className: "flex gap-2" },
                mtH(MtMultiSelect, { label: "Canal", values: chanValues, onChange: onChans, allLabel: "Todos", options: calc.channels.map((c) => [c, mtChannelLabel(c)]) }),
                calc.brandList.length > 1 && mtH(MtMultiSelect, { label: "Marca", values: brands, onChange: setBrands, allLabel: "Todas", options: calc.brandList.map((b) => [b, b]) })),
            mtH("div", { className: "text-[11px] text-stone-400" }, upd ? "Relatório SAP atualizado em " + new Date(upd).toLocaleString("pt-PT", { dateStyle: "short", timeStyle: "short" }) : "")),
        path.length > 0 && mtH("div", { className: "flex flex-wrap items-center gap-1 text-xs" },
            mtH("button", { onClick: () => setPath([]), className: "px-2 py-1 rounded bg-white border border-stone-200 text-blue-900 font-semibold" }, "Início"),
            path.map((p, i) => mtH(React.Fragment, { key: i },
                mtH("span", { className: "text-stone-400" }, "›"),
                mtH("button", { onClick: () => setPath(path.slice(0, i + 1)), className: `px-2 py-1 rounded border font-semibold ${i === path.length - 1 ? "bg-blue-900 text-white border-blue-900" : "bg-white border-stone-200 text-blue-900"}` }, (p.k === "ch" ? mtChannelLabel(p.val) : p.val) || "(sem nome)")))),
        mtH("div", { className: "bg-stone-900 text-white rounded-2xl p-4" },
            mtH("div", { className: "text-stone-400 text-xs" }, monthsLabel(calc.sm) + (calc.sm.includes(mtThisMonth()) ? " (em curso)" : "") + (path.length ? " · " + ((path[path.length - 1].k === "ch" ? mtChannelLabel(path[path.length - 1].val) : path[path.length - 1].val) || "(sem nome)") : chanLabel ? " · " + chanLabel : " · Toda a empresa") + (catLabel ? " · " + catLabel : "") + (brands.length ? " · " + (brands.length <= 2 ? brands.join(" + ") : brands.length + " marcas") : "")),
            mtH("div", { className: "text-2xl font-bold mt-1 text-amber-400" }, fmtU(calc.cur[unit])),
            curOnly ? mtH("div", { className: "text-[11px] text-stone-300" }, "Até dia " + domCur + " de " + dimCur + " · ritmo do mês ≈ " + fmtU(proj) + " ", calc.prev && mtH(Chg, { a: proj, b: calc.prev[unit] }))
                : calc.prev && mtH(Chg, { a: calc.cur[unit], b: calc.prev[unit] }),
            chans.length > 1 && mtH("div", { className: "mt-3 flex flex-col gap-1.5" },
                Object.entries(calc.byCh).filter(([, v]) => v[unit] !== 0).sort((a, b) => b[1][unit] - a[1][unit]).map(([c, v]) => {
                    const pv = calc.prevByCh[c], pc = curOnly ? null : (pv && pv[unit] ? chg(v[unit], pv[unit]) : null), share = calc.cur[unit] ? Math.round(v[unit] / calc.cur[unit] * 100) : 0;
                    return mtH("div", { key: c },
                        mtH("div", { className: "flex justify-between gap-2 text-xs" },
                            mtH("span", { className: "font-semibold truncate" }, mtChannelLabel(c === "OUTROS" ? "" : c)),
                            mtH("span", { className: "shrink-0" }, fmtU(v[unit]), mtH("span", { className: "text-stone-400" }, "  " + share + "%"),
                                pc != null && mtH("span", { className: "text-[10px] font-semibold ml-1 " + (pc >= 0 ? "text-emerald-400" : "text-rose-400") }, (pc >= 0 ? "\u25B2" : "\u25BC") + Math.abs(pc).toLocaleString("pt-PT") + "%"))),
                        mtH("div", { className: "h-1 bg-stone-700 rounded-full overflow-hidden mt-0.5" }, mtH("div", { className: "h-full bg-amber-400", style: { width: Math.max(0, share) + "%" } })));
                })),
            mtH("div", { className: "grid grid-cols-3 gap-2 mt-3" },
                [["Valor", (calc.cur.kz / 1e6).toLocaleString("pt-PT", { maximumFractionDigits: 1 }) + " M Kz"], ["Toneladas", mtFmtT(calc.cur.t)], ["Caixas", mtFmt(calc.cur.cx)]].map(([l, v]) => mtH("div", { key: l, className: "bg-stone-800 rounded-xl p-2" },
                    mtH("div", { className: "text-[9px] text-stone-400 uppercase tracking-wide font-semibold" }, l),
                    mtH("div", { className: "text-[13px] font-bold mt-0.5" }, v))))),
        mtH("div", { className: "bg-white border border-stone-200 rounded-xl overflow-hidden" },
            mtH("div", { className: "flex justify-between items-baseline px-3 pt-3 pb-2" },
                mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide" }, "Compara\u00e7\u00e3o mensal"),
                mtH("div", { className: "text-[10px] text-stone-400" }, U[unit][0])),
            mtH("div", { className: "flex items-end gap-1.5 h-28 px-3" }, pm.map(([m, v]) => mtH("button", { key: m, onClick: () => setMonth(m), className: "flex-1 flex flex-col items-center justify-end h-full gap-1" },
                mtH("div", { className: `w-full rounded-t ${selMonths.includes(m) ? "bg-blue-900" : "bg-blue-200"}`, style: { height: Math.max(2, (Math.max(0, v[unit]) / pmMax) * 100) + "%" } }),
                mtH("div", { className: `text-[9px] ${selMonths.includes(m) ? "font-bold text-blue-900" : "text-stone-500"}` }, MT_MESES[+m.split("-")[1] - 1].slice(0, 3))))),
            mtH("div", { className: "text-[10px] text-stone-400 mt-1 mb-2 text-center" }, "Toque num m\u00eas para o ver"),
            mtH("table", { className: "w-full text-[11px] border-separate", style: { borderSpacing: 0 } },
                mtH("thead", null, mtH("tr", { className: "bg-blue-900 text-white" },
                    mtH("th", { className: "px-3 py-1.5 text-left font-semibold" }, "M\u00eas"),
                    mtH("th", { className: "px-2 py-1.5 text-right font-semibold" }, U[unit][0]),
                    mtH("th", { className: "px-3 py-1.5 text-right font-semibold" }, "vs m\u00eas ant."))),
                mtH("tbody", null, pm.slice().reverse().map(([m, v], i, arr) => { const on = selMonths.includes(m); return mtH("tr", { key: m, onClick: () => setMonth(m), className: "cursor-pointer " + (on ? "font-bold text-stone-900" : "text-stone-400") },
                    mtH("td", { className: "px-3 py-1.5 border-t border-stone-200" }, on ? mtH("span", { className: "text-blue-600" }, "\u25CF ") : null, mtMonthLabel(m)),
                    mtH("td", { className: "px-2 py-1.5 text-right border-t border-stone-200" }, fmtU(v[unit])),
                    mtH("td", { className: "px-3 py-1.5 text-right border-t border-stone-200" }, m === curM ? mtH("span", { className: "text-stone-400 font-normal" }, "em curso") : (() => { const c = arr[i + 1] ? chg(v[unit], arr[i + 1][1][unit]) : null; return c == null ? "" : mtH("span", { className: c >= 0 ? "text-emerald-600" : "text-rose-600" }, (c >= 0 ? "\u25B2 " : "\u25BC ") + Math.abs(c).toLocaleString("pt-PT") + "%"); })())); }),
                    mtH("tr", { className: "font-bold text-white" },
                        mtH("td", { className: "px-3 py-1.5 bg-blue-900" }, calc.sm.length > 1 ? "Total (" + calc.sm.length + " meses)" : "Total"),
                        mtH("td", { className: "px-2 py-1.5 text-right bg-blue-900" }, fmtU(calc.cur[unit])),
                        mtH("td", { className: "px-3 py-1.5 bg-blue-900" }, ""))))),
        mtH(CatList, null),
        mtH(BrandMatrix, null),
        nextLevel && TreeTable({ id: "lvl", title: calc.levelTitle + (nextLevel[0] === "seller" ? "" : " \u00b7 toque para abrir"), head: nextLevel[1], data: calc.levelTree, kinds: calc.levelKinds, pct: true,
            label: (v, d) => (calc.levelKinds[d] && calc.levelKinds[d][0] === "ch" ? (v ? mtChannelLabel(v) : "") : v) || "(sem " + ((calc.levelKinds[d] || ["", "nome"])[1]).toLowerCase() + ")" }),
        path.length === 0 && TreeTable({ id: "ch", title: "Por canal \u00b7 toque para abrir", head: "Canal", data: calc.chanTree, kinds: [1, 2, 3], pct: true,
            label: (v, d) => d === 0 ? mtChannelLabel(v === "OUTROS" ? "" : v) : (v || (d === 1 ? "(sem supervisor)" : "(sem nome)")) }),
        TreeTable({ id: "prod", title: "Produtos mais vendidos", head: "Produto", data: calc.prodTree, rank: true, limit: topN, search: true, label: (code) => (items[code] && items[code].d) || code }),
        mtH(MtMarketSales, { sm: calc.sm, prevMs: calc.prevMs, unit, fmtU, items, fkey: JSON.stringify([path, chans, cats, brands]), projF: curOnly && domCur ? dimCur / domCur : 1, curLabel: monthsLabel(calc.sm), prevLabel: monthsLabel(calc.prevMs), curOnly, chOf,
            passSeller: (s) => path.every((p) => fieldOf(s, p.k) === p.val) && (!chans.length || chans.includes(chOf(s))),
            passItem: (code) => (!cats.length || cats.includes((items[code] && items[code].c) || "SEM CATEGORIA")) && (!brands.length || brands.includes(brandOf(code))) }),
        mtH(MtClientSales, { sm: calc.sm, prevMs: calc.prevMs, unit, fmtU, items, fkey: JSON.stringify([path, chans, cats, brands]), projF: curOnly && domCur ? dimCur / domCur : 1, curLabel: monthsLabel(calc.sm), prevLabel: monthsLabel(calc.prevMs), curOnly, chOf,
            passSeller: (s) => path.every((p) => fieldOf(s, p.k) === p.val) && (!chans.length || chans.includes(chOf(s))),
            passItem: (code) => (!cats.length || cats.includes((items[code] && items[code].c) || "SEM CATEGORIA")) && (!brands.length || brands.includes(brandOf(code))) }));
}
// ---- the header + view used for metas-only people (and managers / owner) ----
// tabs as emoji tiles inside a black greeting card (same look as Admin / Direção)
const MT_TAB_EMOJI = { rota: "\uD83D\uDCCD", rotas: "\uD83D\uDDD3\uFE0F", "equipa-rotas": "\uD83D\uDDD3\uFE0F", encomendas: "\uD83D\uDED2", metas: "\uD83C\uDFAF", dividas: "\uD83D\uDCB0", cumprimento: "\uD83D\uDCE6", equipa: "\uD83D\uDC65", visitas: "\uD83D\uDCCD" };
function mtCardTiles(tabs, active, pick) {
    const n = tabs.length, cols = n >= 6 ? 3 : n, tight = cols >= 5;
    return mtH("div", { className: "border-t border-stone-700 mt-3 pt-3 grid gap-1.5", style: { gridTemplateColumns: "repeat(" + cols + ", minmax(0, 1fr))" } }, tabs.map((t) => {
        const on = t.id === active;
        return mtH("button", { key: t.id, "aria-label": t.label, onClick: () => pick(t.id), className: "relative rounded-xl " + (cols === 3 && n >= 6 ? "py-1.5 flex-row justify-center gap-1.5" : "py-2 flex-col gap-0.5") + " px-0 flex items-center " + (on ? "bg-amber-500 text-stone-900" : "bg-stone-800 text-white active:bg-stone-700") },
            mtH("span", { className: (n <= 2 ? "text-xl" : "text-lg") + " leading-none" }, MT_TAB_EMOJI[t.id] || "\u2022"),
            mtH("span", { className: (tight ? "text-[9.5px] tracking-tight" : n <= 2 ? "text-xs" : "text-[10.5px]") + " font-semibold leading-tight text-center whitespace-nowrap" }, t.label));
    }));
}
function MetasHome({ scope, onBack }) {
    const [view, setView] = useState("metas");
    const roleLabel = { seller: "Vendedor(a)", sup: "Supervisor", mgr: "Gestor de Canal", all: "Empresa" }[scope.kind] || "";
    return mtH("div", { className: "min-h-full bg-stone-100" },
        mtH("div", { className: "sticky top-0 z-20 bg-white shadow-sm", "data-shellhide": "1" },
            mtH("div", { className: "bg-blue-900 text-white px-3 pb-2 flex items-center gap-2", style: { paddingTop: "max(env(safe-area-inset-top), 0.5rem)" } },
                mtH("button", { onClick: onBack, className: "p-1 -ml-1" }, mtH(ChevronLeft, { size: 22 })),
                mtH("span", { className: "font-semibold text-sm" }, "Voltar")),
            mtH("div", { className: "px-4 pt-3 pb-3" },
                mtH("div", { className: "bg-stone-900 rounded-2xl p-4 shadow-md text-white" },
                    mtH("div", { className: "text-stone-400 text-xs" }, getGreeting()),
                    mtH("div", { className: "text-2xl font-bold mt-0.5" }, scope.name),
                    mtH("div", { className: "mt-3 inline-flex items-center gap-2 bg-amber-500 text-stone-900 rounded-full px-3 py-1 text-xs font-bold" }, roleLabel + " · Metas de vendas"),
                    // Direção has its own "Dívidas de Clientes" button on its panel: no second Dívidas tab here
                    // channel managers (and supervisors) also get Cumprimento: own people only, boxes only
                    scope.kind !== "all" && mtCardTiles([{ id: "metas", label: "Metas" }, { id: "dividas", label: "Dívidas" }].concat(scope.kind === "mgr" || scope.kind === "sup" ? [{ id: "cumprimento", label: "Cumprimento" }] : []), view, setView)))),
        (view === "metas" || scope.kind === "all") ? mtH(MetasWithRank, { scope }) : view === "cumprimento" ? mtH(FulfilmentView, { scope }) : mtH(DebtsView, { scope }));
}
// ======================= DIREÇÃO: resumo (vendas, metas, dívidas, cumprimento) =======================
// One black card with 4 tappable boxes + up to 3 automatic alerts. Reads the same documents as the reports.
function mtGroup(n) { const v = Math.round(n || 0); return (v < 0 ? "-" : "") + String(Math.abs(v)).replace(/\B(?=(\d{3})+(?!\d))/g, " "); }
function mtFmtM(n) { n = n || 0; return Math.abs(n) >= 1e6 ? mtGroup(n / 1e6) + " M Kz" : mtGroup(n) + " Kz"; }
async function mtDirSummaryData() {
    const [idx, items, team] = await Promise.all([mtIndex(false), mtItems(false), mtTeam(false)]);
    const cur = mtThisMonth(), [cy, cm] = cur.split("-").map(Number), dim = new Date(cy, cm, 0).getDate();
    const out = {};
    // vendas: month in progress (or the latest month) + pace vs previous month
    const sms = (idx.salesMonths || []).slice().sort();
    const sm = sms.includes(cur) ? cur : sms[sms.length - 1];
    if (sm) {
        const prevM = sms.filter((m) => m < sm).pop();
        const [d0, d1] = await Promise.all([mtGet("metas_sales/" + sm, false), prevM ? mtGet("metas_sales/" + prevM, false) : null]);
        const kz = (d) => ((d && d.rows) || []).reduce((a, r) => a + (r[3] || 0), 0);
        const v = kz(d0), pv = prevM ? kz(d1) : 0;
        let dom = null, proj = null;
        if (sm === cur) { const u = d0 && d0.updated ? new Date(d0.updated) : null; dom = u && localDateISO(u).slice(0, 7) === cur ? Math.max(1, u.getDate()) : new Date().getDate(); proj = v * dim / dom; }
        out.sales = { m: sm, v, prevM, pv, proj, dom, dim };
    }
    // metas: target vs achieved (boxes) for the current target month
    const tms = (idx.targetMonths || []).slice().sort();
    const tm = tms.includes(cur) ? cur : tms[tms.length - 1];
    if (tm) {
        const [td, sd] = await Promise.all([mtGet("metas_targets/" + tm, false), mtGet("metas_sales/" + tm, false)]);
        const cats = new Set(); ((td && td.rows) || []).forEach((r) => { const i = items[r[1]]; if (i) cats.add(i.c); });
        const ok = (code) => { const i = items[code]; return i && cats.has(i.c); };
        let T = 0, A = 0; const byCh = {};
        const add = (r, isT) => { if (!ok(r[1])) return; const ch = (team[r[0]] && team[r[0]].ch) || ""; const o = byCh[ch] || (byCh[ch] = { t: 0, a: 0 }); if (isT) { T += r[2]; o.t += r[2]; } else { A += r[2]; o.a += r[2]; } };
        ((td && td.rows) || []).forEach((r) => add(r, true)); ((sd && sd.rows) || []).forEach((r) => add(r, false));
        const frac = tm === cur ? new Date().getDate() / dim : tm < cur ? 1 : 0;
        out.metas = { m: tm, T, A, frac, byCh };
    }
    // dívidas
    const ag = await mtGet(MT_AGING_DOC, false);
    if (ag && ag.rows && ag.rows.length) {
        let tot = 0, od = 0, o90 = 0; ag.rows.forEach((r) => { tot += r[3] || 0; od += mtOverdue(r); const e = mtEff(r); o90 += e[4] + e[5]; });
        out.debts = { tot, od, o90, updated: ag.updated };
    }
    // cumprimento: latest fulfilment month
    const fi = await mtGet("metas_sales/ful-index", false);
    const fms = ((fi && fi.rows) || []).slice().sort(), fm = fms[fms.length - 1];
    if (fm) {
        const fd = await mtGet("metas_sales/ful-" + fm, false);
        let s = 0, i = 0; const byCh = {};
        ((fd && fd.rows) || []).forEach((r) => { if (r[0] !== "A") return; s += r[4] || 0; i += r[6] || 0; const ch = (team[r[1]] && team[r[1]].ch) || ""; const o = byCh[ch] || (byCh[ch] = { s: 0, i: 0 }); o.s += r[4] || 0; o.i += r[6] || 0; });
        out.ful = { m: fm, s, i, byCh };
    }
    // alerts (up to 3)
    const al = [];
    // every channel under 90% invoiced, in one line (lowest first)
    if (out.ful) { const w = Object.entries(out.ful.byCh).filter(([c, o]) => o.s > 0 && o.i / o.s < 0.9).map(([c, o]) => [c, o.i / o.s, o.s - o.i]).sort((a, b) => a[1] - b[1]); if (w.length) al.push(["⚠", "Por faturar: " + w.map(([c, p, v]) => mtChannelLabel(c) + " " + (Math.round(p * 1000) / 10).toLocaleString("pt-PT") + "% (" + mtFmtM(v) + ")").join(" · ")]); }
    if (out.debts && out.debts.o90 > 0) al.push(["⚠", mtFmtM(out.debts.o90) + " em dívidas com mais de 90 dias"]);
    if (out.metas && out.metas.frac > 0 && out.metas.frac < 1) {
        const r = Object.entries(out.metas.byCh).filter(([c, o]) => c && o.t > 0).map(([c, o]) => [c, o.a / o.t]);
        const worst = r.slice().sort((a, b) => a[1] - b[1])[0], best = r.slice().sort((a, b) => b[1] - a[1])[0];
        const pm = Math.round(out.metas.frac * 100);
        if (worst && worst[1] < out.metas.frac * 0.9) al.push(["▼", mtChannelLabel(worst[0]) + ": " + Math.round(worst[1] * 100) + "% da meta em " + pm + "% do mês"]);
        else if (best) al.push(["▲", mtChannelLabel(best[0]) + ": " + Math.round(best[1] * 100) + "% da meta em " + pm + "% do mês"]);
    }
    out.alerts = al.slice(0, 3);
    return out;
}
function MtDirSummary({ go }) {
    const [d, setD] = useState(null);
    const [err, setErr] = useState(null);
    useEffect(() => { let dead = false; mtDirSummaryData().then((x) => { if (!dead) setD(x); }).catch((e) => { if (!dead) setErr(String(e.message || e)); }); return () => { dead = true; }; }, []);
    const now = new Date();
    const dateTxt = (DAY_PT[MT_DAYS_EN[(now.getDay() + 6) % 7]] || "") + " · " + now.getDate() + " de " + MT_MESES[now.getMonth()];
    const box = (key, icon, title, big, bigCls, sub, bar, barCls) => mtH("button", { key, onClick: () => go(key), className: "text-left bg-stone-800 active:bg-stone-700 rounded-xl p-2.5 min-w-0" },
        mtH("div", { className: "text-[10px] text-stone-400 font-bold uppercase tracking-wide truncate" }, icon + " " + title),
        mtH("div", { className: "text-lg font-bold mt-1 leading-tight " + bigCls }, big),
        mtH("div", { className: "text-[10.5px] text-stone-300 mt-0.5 leading-snug" }, sub),
        bar != null && mtH("div", { className: "h-1.5 bg-stone-700 rounded-full overflow-hidden mt-1.5" }, mtH("div", { className: "h-full " + barCls, style: { width: Math.max(0, Math.min(100, bar)) + "%" } })));
    const S = d && d.sales, M = d && d.metas, D = d && d.debts, F = d && d.ful;
    const chg = (a, b) => (b ? Math.round(((a - b) / b) * 100) : null);
    const short = (m) => MT_MESES[+m.split("-")[1] - 1].slice(0, 3);
    return mtH("div", { className: "bg-stone-900 rounded-2xl p-4 shadow-md text-white" },
        mtH("div", { className: "text-stone-400 text-xs" }, getGreeting()),
        mtH("div", { className: "text-xl font-bold mt-0.5" }, "Direção"),
        mtH("div", { className: "mt-2 inline-flex bg-amber-500 text-stone-900 rounded-full px-3 py-1 text-xs font-bold" }, dateTxt),
        err ? mtH("div", { className: "text-xs text-rose-300 mt-3" }, err) : !d ? mtH("div", { className: "text-xs text-stone-400 mt-4" }, "A carregar o resumo...") :
        mtH(React.Fragment, null,
            mtH("div", { className: "grid grid-cols-2 gap-2 mt-3" },
                box("sales", "📈", "Vendas " + (S ? MT_MESES[+S.m.split("-")[1] - 1] : ""), S ? mtFmtM(S.v) : "—", "text-white",
                    S ? (S.proj != null ? mtH(React.Fragment, null, "ritmo ≈ " + mtFmtM(S.proj), S.pv ? mtH("span", { className: chg(S.proj, S.pv) >= 0 ? "text-emerald-400" : "text-rose-400" }, " " + (chg(S.proj, S.pv) >= 0 ? "▲ " : "▼ ") + Math.abs(chg(S.proj, S.pv)) + "% vs " + short(S.prevM)) : null)
                        : (S.pv ? mtH("span", { className: chg(S.v, S.pv) >= 0 ? "text-emerald-400" : "text-rose-400" }, (chg(S.v, S.pv) >= 0 ? "▲ " : "▼ ") + Math.abs(chg(S.v, S.pv)) + "% vs " + short(S.prevM)) : "")) : "Sem vendas importadas"),
                box("metas", "🎯", M && M.m !== mtThisMonth() ? "Metas " + MT_MESES[+M.m.split("-")[1] - 1] : "Metas do mês", M && M.T ? Math.round((M.A / M.T) * 100) + "%" : "—", "text-amber-400",
                    M && M.T ? mtFmtShortCx(M.A) + " / " + mtFmtShortCx(M.T) + " cx" + (M.frac > 0 && M.frac < 1 ? " · " + Math.round(M.frac * 100) + "% do mês" : "") : "Sem metas", M && M.T ? (M.A / M.T) * 100 : null, "bg-amber-500"),
                box("debts", "💰", "Dívidas", D ? mtFmtM(D.tot) : "—", "text-rose-400",
                    D ? mtH(React.Fragment, null, "vencido " + mtFmtM(D.od) + " · ", mtH("span", { className: "text-rose-400" }, "+90d " + mtFmtM(D.o90))) : "Sem Aging importado", D && D.tot ? (D.od / D.tot) * 100 : null, "bg-rose-500"),
                box("ful", "🧾", "Cumprimento", F && F.s ? (Math.round((F.i / F.s) * 1000) / 10).toLocaleString("pt-PT") + "%" : "—", "text-emerald-400",
                    F && F.s ? "faturado / vendas · " + short(F.m) + " · por faturar " + mtFmtM(F.s - F.i) : "Sem Fulfilment importado", F && F.s ? (F.i / F.s) * 100 : null, "bg-emerald-500")),
            d.alerts.length > 0 && mtH("div", { className: "border-t border-stone-700 mt-3 pt-2.5" },
                mtH("div", { className: "text-[10px] font-bold text-amber-400 uppercase tracking-wide mb-1" }, "A acompanhar"),
                d.alerts.map(([ic, t], k) => mtH("div", { key: k, className: "text-[11px] text-stone-300 leading-snug py-0.5" }, ic + " " + t))),
            mtH("div", { className: "text-[10px] text-stone-500 text-center mt-2" }, "Toque num quadro para abrir o relatório completo")));
}
function mtFmtShortCx(n) { n = n || 0; return n >= 1e4 ? mtGroup(n / 1000) + " k" : mtGroup(n); }
// ======================= fim METAS DE VENDAS =======================
// ======================= DÍVIDAS (Aging SAP) e CUMPRIMENTO (Sales Fulfilment SAP) =======================
// Kept in the metas_sales collection, so no Firebase rule change is needed:
//   metas_sales/aging      -> latest Aging: rows [cust, name, seller, total, notDue, 1-30, 31-60, 61-90, 91-180, +180, creditLimit]
//   metas_sales/ful-YYYY-MM -> month of fulfilment: rows ["A", seller, code, salesQty, salesKz, invQty, invKz, salesT, invT]
//                                                and ["P", saleOrder, day, cust, custName, seller, qtyToInvoice, kzToInvoice]
//   "Vendas" = sale orders "Completely processed" + "Partially processed" ("Not yet processed" = wrongly entered, ignored)
//   metas_sales/ful-index  -> rows = list of months
//   metas_sales/ful-ord-YYYY-MM -> every sale order of the month (for the order search):
//                                  ["#", codes...], then [saleOrder, day, cust, custName, fallbackSeller, status, i, saleQty, saleKz, invQty, invKz, i, ...]
const MT_AGING_DOC = "metas_sales/aging";
const MT_AGE_LABELS = ["Não vencido", "1–30 dias", "31–60 dias", "61–90 dias", "91–180 dias", "+180 dias"];
const MT_AGE_BG = ["bg-emerald-500", "bg-lime-500", "bg-amber-400", "bg-orange-500", "bg-rose-500", "bg-red-700"];
const MT_AGE_TX = ["text-emerald-700", "text-lime-700", "text-amber-700", "text-orange-700", "text-rose-700", "text-red-800"];
// Aging of one client exactly as in the SAP columns (Total Open Items = not due + overdue buckets)
function mtEff(r) { return [r[4], r[5], r[6], r[7], r[8], r[9]]; } // [notDue, 1-30, 31-60, 61-90, 91-180, +180]
function mtOverdue(r) { const e = mtEff(r); return e[1] + e[2] + e[3] + e[4] + e[5]; }
function mtOldest(r) { const e = mtEff(r); for (let k = 5; k >= 1; k--) if (e[k] > 0.5) return k; return 0; }
function mtFmtKz(n) { return mtFmt(Math.round(n)) + " Kz"; }
function mtRoutePrim() { return (typeof window !== "undefined" && window.__mtRoutePrim) || {}; }
function mtPrimOf(r) { return r[11] || mtRoutePrim()[r[0]] || ""; }
function mtAgingChanged(rows) {
    try { localStorage.setItem("agingDay", new Date().toDateString()); } catch (e) { }
    try { window.dispatchEvent(new CustomEvent("mt-aging", { detail: rows })); } catch (e) { }
}
async function mtImportAging(file) {
    const wb = await mtReadBook(file);
    let best = null;
    for (const sn of wb.SheetNames) {
        const rows = mtSheetRows(wb.Sheets[sn], 40);
        const H = mtFindHeader(rows, { cust: ["CUSTOMER", "CLIENTE"], name: ["CUSTOMER NAME", "NOME CLIENTE"], tot: ["TOTAL OPEN ITEMS"], nd: ["NOT DUE"],
            a1: ["< 11 D"], a2: ["11 D - 20 D"], a3: ["21 D - 30 D"], a4: ["31 D - 60 D"], a5: ["61 D - 90 D"], a6: ["91 D - 180 D"], a7_opt: ["181 D - 360 D"], a8_opt: ["361 D - 720 D"], a9_opt: ["721D+", "721 D+"], cl_opt: ["CREDIT LIMIT"] });
        if (H) { best = { rows, H }; break; }
    }
    if (!best) throw new Error("Não encontrei as colunas do Aging (Customer, Customer Name, Total Open Items, Not Due, < 11 D ...).");
    const { rows, H } = best, X = H.idx;
    const num = (r, j) => (j >= 0 ? Number(r[j]) || 0 : 0);
    const cust = await mtCustomers(true);
    const prim = Object.assign({}, mtRoutePrim(), await mtPrimavera(true));
    const by = {};
    for (let i = H.i + 1; i < rows.length; i++) {
        const r = rows[i]; if (!r) continue;
        const c = mtCode(r[X.cust]); const name = String(r[X.name] == null ? "" : r[X.name]).trim();
        if (!c || !name) continue; // sub-total and grand-total lines have no customer name
        const o = by[c] || (by[c] = [c, name, cust[c] || "", 0, 0, 0, 0, 0, 0, 0, 0]);
        if (/^-+$/.test(o[1]) && !/^-+$/.test(name)) o[1] = name;
        o[3] += num(r, X.tot); o[4] += num(r, X.nd);
        o[5] += num(r, X.a1) + num(r, X.a2) + num(r, X.a3); o[6] += num(r, X.a4); o[7] += num(r, X.a5); o[8] += num(r, X.a6);
        o[9] += num(r, X.a7_opt) + num(r, X.a8_opt) + num(r, X.a9_opt);
        o[10] = Math.max(o[10], num(r, X.cl_opt));
    }
    const list = Object.values(by).map((o) => o.map((v, k) => (k >= 3 ? Math.round(v) : v)).concat([prim[o[0]] || ""])).filter((o) => o.slice(3, 10).some((v) => v !== 0));
    if (!list.length) throw new Error("Nenhum cliente encontrado no ficheiro.");
    const updated = new Date().toISOString();
    await mtPut(MT_AGING_DOC, { rows: list, updated, file: file.name });
    mtAgingChanged(list);
    const tot = list.reduce((a, r) => a + r[3], 0);
    const miss = list.filter((r) => !r[2]).sort((a, b) => b[3] - a[3]);
    return { n: list.length, tot, pct: Math.round(((list.length - miss.length) / list.length) * 1000) / 10, miss };
}
async function mtImportFulfilment(file) {
    const wb = await mtReadBook(file);
    let best = null;
    for (const sn of wb.SheetNames) {
        const rows = mtSheetRows(wb.Sheets[sn], 40);
        const H = mtFindHeader(rows, { date: ["DATE", "DATA"], cust: ["CUSTOMER"], cname_opt: ["CUSTOMER NAME"], sno: ["SALE ORDER NUMBER", "SALES ORDER NUMBER"], sq: ["SALE ORDER QTY", "SALES ORDER QTY"], sv: ["SALE ORDER VALUE", "SALES ORDER VALUE"],
            sst_opt: ["SALE ORDER STATUS", "SALES ORDER STATUS"], iq: ["INVOICE QTY"], iv: ["INVOICE VALUE"], sp_opt: ["SALES PERSON"], code: ["ITEM CODE"], iname_opt: ["ITEM NAME"], w_opt: ["MATERIAL WEIGHT"] });
        if (H) { best = { rows, H }; break; }
    }
    if (!best) throw new Error("Não encontrei as colunas do Sales Fulfilment (Date, Customer, Sale Order Number/Qty/Value/Status, Invoice Qty/Value, Item Code).");
    const { rows, H } = best, X = H.idx;
    const cell = (r, j) => (j >= 0 && r[j] != null ? String(r[j]).trim() : "");
    const num = (r, j) => (j >= 0 ? Number(r[j]) || 0 : 0);
    const cust = await mtCustomers(true), team = await mtTeam(true), items = await mtItems(true);
    const bySlug = {}; Object.keys(team).forEach((n) => { bySlug[slugify(n)] = n; });
    const months = {}, names = {}, kg = {}, wmap = {}, orders = {};
    let skipped = 0, skippedKz = 0;
    // every order line (also the "Not yet processed" ones) is kept for the order search
    const keepOrder = (r, sno, dq, dv, iq, iv) => {
        const m = mtToMonth(r[X.date]), code = mtCode(r[X.code]); if (!m || !sno) return;
        const d = r[X.date] instanceof Date ? r[X.date] : null;
        const day = d ? d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0") : m;
        const OM = orders[m] || (orders[m] = {});
        const o = OM[sno] || (OM[sno] = { day, c: mtCode(r[X.cust]), n: cell(r, X.cname_opt), fb: bySlug[slugify(cell(r, X.sp_opt))] || cell(r, X.sp_opt), st: cell(r, X.sst_opt), l: {} });
        if (day < o.day) o.day = day;
        const a = o.l[code || "?"] || (o.l[code || "?"] = [0, 0, 0, 0]);
        a[0] += dq; a[1] += dv; a[2] += iq; a[3] += iv;
    };
    for (let i = H.i + 1; i < rows.length; i++) {
        const r = rows[i]; if (!r) continue;
        const sno = cell(r, X.sno), dq = num(r, X.sq), dv = num(r, X.sv); // the sale (order) line
        if (!sno && !dq && !dv) continue;
        // "Not yet processed" = order entered wrongly: not counted
        if (X.sst_opt >= 0 && /NOT\s*YET|NAO\s*PROCESS|NÃO\s*PROCESS/i.test(cell(r, X.sst_opt))) { skipped++; skippedKz += dv; keepOrder(r, sno, dq, dv, num(r, X.iq), num(r, X.iv)); continue; }
        const m = mtToMonth(r[X.date]); if (!m) continue;
        const c = mtCode(r[X.cust]), code = mtCode(r[X.code]);
        if (!code) continue;
        const fb = bySlug[slugify(cell(r, X.sp_opt))] || "";
        const seller = cust[c] || fb;
        const iq = num(r, X.iq), iv = num(r, X.iv);
        keepOrder(r, sno, dq, dv, iq, iv);
        const w = num(r, X.w_opt) || (items[code] && items[code].w) || 0;
        if (!items[code] && X.iname_opt >= 0 && cell(r, X.iname_opt)) { names[code] = cell(r, X.iname_opt); if (w) kg[code] = w; }
        if (w && !wmap[code]) wmap[code] = w;
        const M = months[m] || (months[m] = { cl: {}, pend: {} });
        const o = M.cl[c + "\u0001" + fb] || (M.cl[c + "\u0001" + fb] = {});
        const a = o[code] || (o[code] = [0, 0, 0, 0]);
        a[0] += dq; a[1] += dv; a[2] += iq; a[3] += iv;
        if (dv - iv > 0.5 || dq - iq > 0.001) {
            const d = r[X.date] instanceof Date ? r[X.date] : null;
            const day = d ? d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0") : m;
            const p = M.pend[sno] || (M.pend[sno] = [sno, day, c, cell(r, X.cname_opt), seller, 0, 0]);
            p[5] += dq - iq; p[6] += dv - iv;
        }
    }
    const ms = Object.keys(months).sort();
    if (!ms.length) throw new Error("Nenhuma venda (encomenda processada) encontrada no ficheiro.");
    const now = new Date().toISOString(), r3 = (v) => Math.round(v * 1000) / 1000;
    let out = "", warn = "", warnOrd = "";
    for (const m of ms) {
        const M = months[m];
        const enc = mtCliEncode(M.cl, [r3, Math.round, r3, Math.round], wmap);
        const agg = mtFulFromCli(enc, cust);
        const pend = Object.values(M.pend).filter((p) => p[6] > 0.5 || p[5] > 0.001).map((p) => ["P", p[0], p[1], p[2], p[3], p[4], r3(p[5]), Math.round(p[6])]);
        await mtPut("metas_sales/ful-" + m, { rows: agg.concat(pend), updated: now, file: file.name });
        if (!warn) warn = await mtPutCli("metas_sales/ful-cli-" + m, enc, now, file.name);
        if (!warnOrd) warnOrd = await mtPutCli("metas_sales/ful-ord-" + m, mtOrdEncode(orders[m] || {}), now, file.name);
        const dv = agg.reduce((x, a) => x + a[4], 0), iv = agg.reduce((x, a) => x + a[6], 0);
        out += mtMonthLabel(m) + ": vendas " + mtFmtKz(dv) + ", faturado " + mtFmtKz(iv) + " (" + (dv ? Math.round((iv / dv) * 1000) / 10 : 0) + "%)\n";
    }
    const idx = await mtGet("metas_sales/ful-index", true);
    const all = [...new Set([...((idx && idx.rows) || []), ...ms])].sort();
    await mtPut("metas_sales/ful-index", { rows: all, updated: now, file: file.name });
    if (Object.keys(names).length) await mtAddUnknownItems(names, kg);
    if (skipped) out += "Ignoradas " + skipped + " linhas \u201cNot yet processed\u201d (" + mtFmtKz(skippedKz) + ").";
    return (out.trim() + warn + (warnOrd ? warnOrd.replace("Detalhe por cliente", "Encomendas para a pesquisa") : "")).trim();
}
// ---- sale orders of one month, compact (product codes as indexes) ----
function mtOrdEncode(OM) {
    const codes = [], ix = {}, out = [];
    for (const [sno, o] of Object.entries(OM)) {
        const row = [sno, o.day, o.c, o.n, o.fb, o.st];
        for (const [code, v] of Object.entries(o.l)) {
            let i = ix[code]; if (i === undefined) { i = ix[code] = codes.length; codes.push(code); }
            row.push(i, MT_R3(v[0]), Math.round(v[1]), MT_R3(v[2]), Math.round(v[3]));
        }
        out.push(row);
    }
    return [["#"].concat(codes)].concat(out);
}
function mtOrdDecode(rows) {
    rows = rows || [];
    const hasHead = rows[0] && rows[0][0] === "#", codes = hasHead ? rows[0].slice(1) : [];
    return rows.slice(hasHead ? 1 : 0).map((r) => {
        const lines = []; let sq = 0, sv = 0, iq = 0, iv = 0;
        for (let j = 6; j < r.length; j += 5) { lines.push({ code: codes[r[j]], sq: r[j + 1], sv: r[j + 2], iq: r[j + 3], iv: r[j + 4] }); sq += r[j + 1]; sv += r[j + 2]; iq += r[j + 3]; iv += r[j + 4]; }
        return { sno: String(r[0]), day: r[1], cust: r[2], name: r[3], fb: r[4], st: r[5] || "", lines, sq, sv, iq, iv };
    });
}
// ---- client detail kept beside the monthly totals, so a new client list can re-assign the data ----
//   metas_sales/cli-YYYY-MM      sales:       ["#", codes...], then [cust, fallbackSeller, i, qty, kz, tons, i, ...]
//   metas_sales/ful-cli-YYYY-MM  fulfilment:  ["#", codes...], ["#w", weights...], then [cust, fallbackSeller, i, saleQty, saleKz, invQty, invKz, ...]
// Read only by the admin (import / re-assign); the screens keep using the per-salesperson documents.
// The salesperson of each customer = client list, otherwise the fallback (file column) saved at import.
const MT_R3 = (v) => Math.round(v * 1000) / 1000;
const MT_R4 = (v) => Math.round(v * 10000) / 10000;
function mtCliEncode(byKey, rnd, wmap) {
    const codes = [], ix = {}, out = [];
    for (const [k, o] of Object.entries(byKey)) {
        const [c, fb] = k.split("\u0001"); const row = [c, fb];
        for (const [code, v] of Object.entries(o)) {
            let i = ix[code]; if (i === undefined) { i = ix[code] = codes.length; codes.push(code); }
            row.push(i); v.forEach((x, j) => row.push(rnd[j](x)));
        }
        if (row.length > 2) out.push(row);
    }
    const head = [["#"].concat(codes)];
    if (wmap) head.push(["#w"].concat(codes.map((c) => wmap[c] || 0)));
    return head.concat(out);
}
function mtCliDecode(rows) {
    rows = rows || [];
    const codes = rows[0] && rows[0][0] === "#" ? rows[0].slice(1) : [];
    const hasW = rows[1] && rows[1][0] === "#w";
    return { codes, w: hasW ? rows[1].slice(1) : [], data: rows.slice(hasW ? 2 : 1) };
}
const mtCliSeller = (row, list) => (row[0] && list[row[0]]) || row[1] || "";
// sales month per salesperson x product  -> [seller, code, qty, kz, tons]
function mtSalesFromCli(rows, list) {
    const { codes, data } = mtCliDecode(rows), agg = {};
    for (const row of data) {
        const s = mtCliSeller(row, list); if (!s || s === "0") continue;
        for (let j = 2; j < row.length; j += 4) {
            const k = s + "\u0001" + codes[row[j]]; const o = agg[k] || (agg[k] = [0, 0, 0]);
            o[0] += row[j + 1]; o[1] += row[j + 2]; o[2] += row[j + 3];
        }
    }
    return Object.entries(agg).filter(([, v]) => v[0] !== 0 || v[1] !== 0).map(([k, v]) => { const [s, c] = k.split("\u0001"); return [s, c, MT_R3(v[0]), Math.round(v[1]), MT_R3(v[2])]; });
}
// fulfilment month per salesperson x product -> ["A", seller, code, salesQty, salesKz, invQty, invKz, salesT, invT]
function mtFulFromCli(rows, list) {
    const { codes, w, data } = mtCliDecode(rows), agg = {};
    for (const row of data) {
        const s = mtCliSeller(row, list);
        for (let j = 2; j < row.length; j += 5) {
            const k = s + "\u0001" + row[j]; const o = agg[k] || (agg[k] = [0, 0, 0, 0]);
            o[0] += row[j + 1]; o[1] += row[j + 2]; o[2] += row[j + 3]; o[3] += row[j + 4];
        }
    }
    return Object.entries(agg).map(([k, v]) => { const [s, i] = k.split("\u0001"); const wt = w[i] || 0; return ["A", s, codes[i], MT_R3(v[0]), Math.round(v[1]), MT_R3(v[2]), Math.round(v[3]), MT_R3((v[0] * wt) / 1000), MT_R3((v[2] * wt) / 1000)]; });
}
// save the client detail; a failure (e.g. Firebase rules not yet updated) does not stop the import
async function mtPutCli(path, rows, updated, file) {
    try { await mtPut(path, { rows, updated, file }); return ""; }
    catch (e) { return "\n⚠ Detalhe por cliente não gravado (" + path.replace("metas_sales/", "") + "): " + String(e.message || e) + " Atualize as regras do Firebase."; }
}
// re-assign Dívidas, sales months and fulfilment months to the salespeople of the current client list
async function mtReapplyClients() {
    const list = await mtCustomers(true);
    const prim = Object.assign({}, mtRoutePrim(), await mtPrimavera(true));
    const out = { aging: 0, sales: [], ful: [], noDetail: [], fulNoDetail: [] };
    const ag = await mtGet(MT_AGING_DOC, true);
    if (ag && Array.isArray(ag.rows)) {
        let ch = 0;
        const rows = ag.rows.map((r) => {
            const s = list[r[0]] || r[2] || "", p = prim[r[0]] || r[11] || "";
            if (s === (r[2] || "") && p === (r[11] || "")) return r;
            ch++; const n = r.slice(); while (n.length < 12) n.push(""); n[2] = s; n[11] = p; return n;
        });
        if (ch) { await mtPut(MT_AGING_DOC, { rows, updated: ag.updated || new Date().toISOString(), file: ag.file || "" }); mtAgingChanged(rows); }
        out.aging = ch;
    }
    const idx = await mtIndex(true);
    for (const m of (idx.salesMonths || [])) {
        const cli = await mtGet("metas_sales/cli-" + m, true);
        if (!cli || !Array.isArray(cli.rows)) { out.noDetail.push(m); continue; }
        const cur = await mtGet("metas_sales/" + m, true);
        const rows = mtSalesFromCli(cli.rows, list);
        const key = (a) => JSON.stringify(a.slice().sort((x, y) => (x[0] + x[1]).localeCompare(y[0] + y[1])));
        if (!cur || key(rows) !== key(cur.rows || [])) { await mtPut("metas_sales/" + m, { rows, updated: (cur && cur.updated) || cli.updated, file: (cur && cur.file) || cli.file }); out.sales.push(m); }
    }
    const fi = await mtGet("metas_sales/ful-index", true);
    for (const m of ((fi && fi.rows) || [])) {
        const cli = await mtGet("metas_sales/ful-cli-" + m, true);
        if (!cli || !Array.isArray(cli.rows)) { out.fulNoDetail.push(m); continue; }
        const cur = await mtGet("metas_sales/ful-" + m, true);
        const pend = ((cur && cur.rows) || []).filter((r) => r[0] === "P").map((p) => { const s = list[p[3]] || p[5] || ""; if (s === p[5]) return p; const n = p.slice(); n[5] = s; return n; });
        const rows = mtFulFromCli(cli.rows, list).concat(pend);
        if (!cur || JSON.stringify(rows) !== JSON.stringify(cur.rows || [])) { await mtPut("metas_sales/ful-" + m, { rows, updated: (cur && cur.updated) || cli.updated, file: (cur && cur.file) || cli.file }); out.ful.push(m); }
    }
    out.recalc = out.sales.length ? await mtRecalcOpenTargets(out.sales) : [];
    return out;
}
function mtReapplyText(r) {
    const L = (ms) => ms.map(mtMonthLabel).join(", ");
    let t = "Dados atualizados com a lista de clientes:\n• Dívidas: " + (r.aging ? r.aging + " clientes mudaram de vendedor" : "sem mudanças") +
        "\n• Vendas: " + (r.sales.length ? L(r.sales) : "sem mudanças") +
        "\n• Cumprimento: " + (r.ful.length ? L(r.ful) : r.fulNoDetail.length ? "por atualizar (ver abaixo)" : "sem mudanças");
    if (r.fulNoDetail.length) t += "\n\u26A0 Cumprimento importado antes desta versão (" + L(r.fulNoDetail) + "): importe de novo o ficheiro Sales Fulfilment para seguir a nova lista.";

    if (r.recalc && r.recalc.length) t += "\nMetas recalculadas: " + r.recalc.map(mtMonthLabel).join(", ") + ".";
    return t;
}
// ---- merge an old salesperson into another one (all months of sales, targets, debts, fulfilment) and drop the old name ----
// Used when a salesperson stops existing in the client list (e.g. "CORPORATE - MALIK" -> "CORPORATE"):
// months imported without client detail (the initial 6 months) cannot follow the client list by themselves.
async function mtSellerUsage() {
    const raw = await mtTeamRaw(true), cust = raw[MT_CUST_KEY] || {};
    const n = {}; Object.values(cust).forEach((v) => { n[v] = (n[v] || 0) + 1; });
    const team = Object.keys(raw).filter((k) => !mtIsReserved(k));
    return { team: team.sort((a, b) => a.localeCompare(b)), clients: n, info: raw };
}
// where a salesperson still has data ("" = nowhere)
async function mtSellerDataWhere(s) {
    const idx = await mtIndex(true);
    for (const m of (idx.salesMonths || [])) { const d = await mtGet("metas_sales/" + m, true); if (d && (d.rows || []).some((r) => r[0] === s)) return "vendas em " + mtMonthLabel(m); }
    for (const m of (idx.targetMonths || [])) { const d = await mtGet("metas_targets/" + m, true); if (d && (d.rows || []).some((r) => r[0] === s)) return "metas em " + mtMonthLabel(m); }
    const fi = await mtGet("metas_sales/ful-index", true);
    for (const m of ((fi && fi.rows) || [])) { const d = await mtGet("metas_sales/ful-" + m, true); if (d && (d.rows || []).some((r) => (r[0] === "A" && r[1] === s) || (r[0] === "P" && r[5] === s))) return "cumprimento em " + mtMonthLabel(m); }
    const ag = await mtGet(MT_AGING_DOC, true); if (ag && (ag.rows || []).some((r) => r[2] === s)) return "dívidas";
    return "";
}
// targets of this month and later months, recalculated after their sales history changed
async function mtRecalcOpenTargets(changed) {
    const idx = await mtIndex(true), cur = mtThisMonth(), out = [];
    for (const m of (idx.targetMonths || []).filter((x) => x >= cur).sort()) {
        if (changed && !changed.some((c) => c < m)) continue;
        try { await mtComputeTargets(m); out.push(m); } catch (e) { }
    }
    return out;
}
// salespeople left without clients in the client list: history goes to whoever took their clients
//   1) most of their former clients (when the old list is known, i.e. right after a client list import)
//   2) otherwise the only active salesperson of the same channel
//   3) no data at all -> just removed;  anything else is left for the "Juntar vendedores" card
async function mtAutoTidyTeam(oldCust) {
    const u = await mtSellerUsage(), cust = u.info[MT_CUST_KEY] || {};
    const none = u.team.filter((x) => !u.clients[x]), active = u.team.filter((x) => u.clients[x]);
    const out = { done: [], left: [], recalc: [] };
    for (const s of none) {
        let to = "";
        if (oldCust) {
            const n = {}; Object.keys(oldCust).forEach((c) => { if (oldCust[c] === s && cust[c] && cust[c] !== s) n[cust[c]] = (n[cust[c]] || 0) + 1; });
            const best = Object.entries(n).sort((a, b) => b[1] - a[1])[0]; if (best) to = best[0];
        }
        if (!to) { const ch = (u.info[s] || {}).ch; const same = active.filter((a) => ch && (u.info[a] || {}).ch === ch); if (same.length === 1) to = same[0]; }
        try {
            if (to) { await mtMergeSeller(s, to, true); out.done.push([s, to]); }
            else if (!(await mtSellerDataWhere(s))) { await mtMergeSeller(s, "", true); out.done.push([s, ""]); }
            else out.left.push(s);
        } catch (e) { out.left.push(s); }
    }
    if (out.done.some(([, t]) => t)) out.recalc = await mtRecalcOpenTargets(null);
    if (out.done.length) { try { window.dispatchEvent(new CustomEvent("mt-team")); } catch (e) { } }
    return out;
}
function mtTidyText(r) {
    if (!r || (!r.done.length && !r.left.length)) return "";
    let t = "";
    if (r.done.length) t += "Equipa arrumada automaticamente:\n" + r.done.map(([a, b]) => "\u2022 " + a + (b ? " \u2192 " + b + " (histórico passou)" : " removido (sem clientes nem dados)")).join("\n");
    if (r.recalc && r.recalc.length) t += "\nMetas recalculadas: " + r.recalc.map(mtMonthLabel).join(", ") + ".";
    if (r.left.length) t += (t ? "\n" : "") + "\u26A0 Sem clientes e sem destino claro: " + r.left.join(", ") + " (ver \u201cJuntar vendedores\u201d).";
    return t;
}
async function mtMergeSeller(from, to, noRecalc) {
    if (!from) throw new Error("Escolha o vendedor antigo.");
    if (from === to) throw new Error("Escolha dois vendedores diferentes.");
    const out = { sales: [], targets: [], ful: [], aging: 0, cust: 0, recalc: [] };
    // rows whose first field is the seller (after an optional tag), summed by seller + product
    const mergeRows = (rows, si, nums, keep) => {
        const by = new Map(), res = [];
        let hit = false;
        for (const r of rows) {
            if (keep && !keep(r)) { res.push(r); continue; }
            const n = r.slice();
            if (n[si] === from) { n[si] = to; hit = true; }
            const k = n[si] + "\u0001" + n[si + 1];
            const o = by.get(k);
            if (o) nums.forEach((j) => { o[j] = (Number(o[j]) || 0) + (Number(n[j]) || 0); });
            else { by.set(k, n); res.push(n); }
        }
        nums.forEach((j) => res.forEach((r) => { if (typeof r[j] === "number") r[j] = Math.round(r[j] * 1000) / 1000; }));
        return hit ? res : null;
    };
    if (to) {
        const idx = await mtIndex(true);
        for (const m of (idx.salesMonths || [])) {
            const d = await mtGet("metas_sales/" + m, true);
            const rows = d && mergeRows(d.rows || [], 0, [2, 3, 4]);
            if (rows) { await mtPut("metas_sales/" + m, { rows, updated: d.updated, file: d.file }); out.sales.push(m); }
            const c = await mtGet("metas_sales/cli-" + m, true);
            if (c && (c.rows || []).some((r, i) => i > 0 && r[1] === from)) await mtPut("metas_sales/cli-" + m, { rows: c.rows.map((r, i) => (i > 0 && r[1] === from ? [r[0], to].concat(r.slice(2)) : r)), updated: c.updated, file: c.file });
        }
        for (const m of (idx.targetMonths || [])) {
            const d = await mtGet("metas_targets/" + m, true);
            const rows = d && mergeRows(d.rows || [], 0, [2]);
            if (rows) { await mtPut("metas_targets/" + m, Object.assign({}, d, { rows })); out.targets.push(m); }
        }
        const fi = await mtGet("metas_sales/ful-index", true);
        for (const m of ((fi && fi.rows) || [])) {
            const d = await mtGet("metas_sales/ful-" + m, true);
            if (d) {
                let rows = mergeRows(d.rows || [], 1, [3, 4, 5, 6, 7, 8], (r) => r[0] === "A");
                const base = rows || d.rows || []; let hitP = false;
                const all = base.map((r) => (r[0] === "P" && r[5] === from ? (hitP = true, r.slice(0, 5).concat([to], r.slice(6))) : r));
                if (rows || hitP) { await mtPut("metas_sales/ful-" + m, { rows: all, updated: d.updated, file: d.file }); out.ful.push(m); }
            }
            const c = await mtGet("metas_sales/ful-cli-" + m, true);
            if (c && (c.rows || []).some((r) => r[0] !== "#" && r[0] !== "#w" && r[1] === from)) await mtPut("metas_sales/ful-cli-" + m, { rows: c.rows.map((r) => (r[0] !== "#" && r[0] !== "#w" && r[1] === from ? [r[0], to].concat(r.slice(2)) : r)), updated: c.updated, file: c.file });
        }
        const ag = await mtGet(MT_AGING_DOC, true);
        if (ag && (ag.rows || []).some((r) => r[2] === from)) {
            const rows = ag.rows.map((r) => (r[2] === from ? (out.aging++, r.slice(0, 2).concat([to], r.slice(3))) : r));
            await mtPut(MT_AGING_DOC, { rows, updated: ag.updated, file: ag.file }); mtAgingChanged(rows);
        }
    } else {
        // remove only: allowed when the name has no data at all
        const where = await mtSellerDataWhere(from);
        if (where) throw new Error(from + " tem " + where + ". Escolha para quem passa o histórico.");
    }
    // client list and team
    const raw = Object.assign({}, await mtTeamRaw(true));
    const cust = Object.assign({}, raw[MT_CUST_KEY] || {});
    Object.keys(cust).forEach((c) => { if (cust[c] === from) { if (to) cust[c] = to; else delete cust[c]; out.cust++; } });
    raw[MT_CUST_KEY] = cust;
    if (to && !raw[to] && raw[from]) raw[to] = raw[from];
    delete raw[from];
    await mtPutTeam(raw);
    // targets of this month and next months are recalculated with the merged history
    if (!noRecalc && (out.sales.length || out.targets.length)) out.recalc = await mtRecalcOpenTargets(null);
    return out;
}
function MtMergeSellers() {
    const [u, setU] = useState(null);
    const [from, setFrom] = useState("");
    const [to, setTo] = useState("");
    const [msg, setMsg] = useState(null);
    const [busy, setBusy] = useState(false);
    const load = () => mtSellerUsage().then(setU).catch(() => setU({ team: [], clients: {}, info: {} }));
    useEffect(() => { load(); const h = () => load(); window.addEventListener("mt-team", h); return () => window.removeEventListener("mt-team", h); }, []);
    if (!u) return null;
    const none = u.team.filter((s) => !u.clients[s]);
    if (!none.length && !msg) return null;
    const withCli = u.team.filter((s) => u.clients[s]);
    const sel = "w-full border border-stone-300 rounded-lg px-2 py-2 text-sm mb-2 bg-white";
    const go = async () => {
        if (!from) return setMsg({ type: "err", text: "Escolha o vendedor antigo." });
        if (!window.confirm(to ? "Passar todo o histórico de " + from + " para " + to + " e remover " + from + "?" : "Remover " + from + " da equipa?")) return;
        setBusy(true); setMsg({ type: "info", text: "A juntar..." }); await mtTick();
        try {
            const r = await mtMergeSeller(from, to);
            const L = (ms) => ms.map(mtMonthLabel).join(", ");
            setMsg({ type: "ok", text: (to ? from + " → " + to + "\n" : from + " removido.\n") +
                (r.sales.length ? "Vendas: " + L(r.sales) + "\n" : "") + (r.targets.length ? "Metas: " + L(r.targets) + "\n" : "") +
                (r.ful.length ? "Cumprimento: " + L(r.ful) + "\n" : "") + (r.aging ? "Dívidas: " + r.aging + " clientes\n" : "") +
                (r.recalc.length ? "Metas recalculadas: " + L(r.recalc) + "." : r.targets.length ? "Use “Recalcular metas deste mês”." : "") });
            setFrom(""); setTo(""); load();
        } catch (e) { setMsg({ type: "err", text: String(e.message || e) }); }
        setBusy(false);
    };
    return mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-4" },
        mtH("div", { className: "font-bold text-stone-800 mb-1" }, "Juntar vendedores"),
        mtH("div", { className: "text-xs text-stone-500 mb-2" }, "Quando um vendedor deixa de existir na lista de clientes (os clientes passaram para outro), passe o histórico dele para o novo vendedor. Vendas, metas, dívidas e cumprimento de todos os meses passam para o novo, o nome antigo sai da equipa e as metas do mês são recalculadas."),
        none.length ? mtH("div", { className: "text-xs bg-amber-50 border border-amber-200 text-amber-800 rounded-lg p-2 mb-2" }, "Sem clientes na lista: " + none.join(", ")) : mtH("div", { className: "text-xs text-emerald-700 mb-2" }, "Todos os vendedores da equipa têm clientes na lista."),
        mtH("select", { value: from, onChange: (e) => setFrom(e.target.value), className: sel },
            mtH("option", { value: "" }, "— vendedor antigo —"),
            none.map((s) => mtH("option", { key: "n" + s, value: s }, s + " (sem clientes)")),
            withCli.map((s) => mtH("option", { key: "c" + s, value: s }, s + " (" + u.clients[s] + " clientes)"))),
        mtH("select", { value: to, onChange: (e) => setTo(e.target.value), className: sel },
            mtH("option", { value: "" }, "— passa para (vazio = só remover) —"),
            withCli.filter((s) => s !== from).map((s) => mtH("option", { key: s, value: s }, s + " (" + u.clients[s] + " clientes)"))),
        mtH("button", { onClick: go, disabled: busy, className: "w-full bg-blue-900 text-white rounded-lg py-2.5 font-semibold active:bg-blue-800 disabled:opacity-50" }, to ? "Juntar" : "Remover"),
        mtH(MtMsg, { m: msg }));
}
// the two import cards (Admin -> Metas de vendas -> Importar)
function MtExtraImports({ part, last }) {
    const [mAg, setMAg] = useState(null);
    const [mFu, setMFu] = useState(null);
    const busy = (set) => set({ type: "info", text: "A processar... (ficheiros grandes podem demorar 1–2 minutos)" });
    const onAging = async (f) => {
        busy(setMAg); await mtTick();
        try {
            const r = await mtImportAging(f);
            mtStampImport("dividas", f.name);
            setMAg({ type: "ok", text: r.n + " clientes com saldo. Total em aberto: " + mtFmtKz(r.tot) + ".\n" + r.pct + "% dos clientes ligados a um vendedor (pela lista de clientes)." +
                (r.miss.length ? "\nSem vendedor (" + r.miss.length + "), os maiores: " + r.miss.slice(0, 5).map((x) => x[1] + " (" + x[0] + ") " + mtFmtKz(x[3])).join("; ") + ". Acrescente-os à lista de clientes e importe o Aging outra vez." : "") });
        } catch (e) { setMAg({ type: "err", text: String(e.message || e) }); }
    };
    const onFul = async (f) => {
        busy(setMFu); await mtTick();
        try { const t = await mtImportFulfilment(f); mtStampImport("cumprimento", f.name); setMFu({ type: "ok", text: t }); } catch (e) { setMFu({ type: "err", text: String(e.message || e) }); }
    };
    return mtH(React.Fragment, null,
        part !== "ful" && mtH(MtFileCard, { last, title: "Dívidas de clientes (Aging SAP)", help: "O relatório Aging tal como sai do SAP (Customer, Total Open Items, Not Due, < 11 D ... Credit Limit). Substitui o anterior. Cada cliente fica com o seu vendedor pela lista de clientes.", onFile: onAging, msg: mAg }),
        part !== "aging" && mtH(MtFileCard, { last, title: "Cumprimento (Sales Fulfilment SAP)", help: "O relatório Sales Fulfilment do SAP. Mostra as vendas (encomendas Completely e Partially processed) vs faturado por mês; as \u201cNot yet processed\u201d não contam. Importar o mês completo (ou até hoje); substitui os meses que vêm no ficheiro.", onFile: onFul, msg: mFu }));
}
// ---- small badge on the route client card ----
function MtDebtBadge({ row }) {
    if (!row || !row[3]) return null;
    const od = mtOverdue(row), old = mtOldest(row);
    if (row[3] < 0) return mtH("div", { className: "text-[11px] mt-0.5 text-emerald-700 font-semibold" }, "Crédito: " + mtFmtKz(-row[3]));
    return mtH("div", { className: "text-[11px] mt-0.5 font-semibold " + (od > 0.5 ? MT_AGE_TX[old] : "text-stone-600") },
        "Dívida: " + mtFmtKz(row[3]) + (od > 0.5 ? " · vencido " + mtFmtKz(od) + " (" + MT_AGE_LABELS[old] + ")" : " · não vencido"));
}
// aging for the route screens: from the server at most once a day, otherwise the copy kept on the phone
async function mtAgingForRoute() {
    const today = new Date().toDateString();
    let day = null; try { day = localStorage.getItem("agingDay"); } catch (e) { }
    let d = null;
    if (day === today) { try { const s = await db.doc(MT_AGING_DOC).get({ source: "cache" }); d = s.exists ? s.data() : null; } catch (e) { d = null; } }
    if (!d) {
        try { const s = await db.doc(MT_AGING_DOC).get({ source: "server" }); d = s.exists ? s.data() : null; if (d) { try { localStorage.setItem("agingDay", today); } catch (e) { } } }
        catch (e) { try { const s = await db.doc(MT_AGING_DOC).get(); d = s.exists ? s.data() : null; } catch (e2) { d = null; } }
    }
    const map = {};
    ((d && d.rows) || []).forEach((x) => { const r = typeof x === "string" ? JSON.parse(x) : x; map[r[0]] = r; });
    return map;
}
// inside an open route card: what the client owes, to ask for payment during the visit
function MtDebtBox({ row }) {
    if (!row || !row[3]) return null;
    if (row[3] < 0) return mtH("div", { className: "text-xs bg-emerald-50 border border-emerald-200 text-emerald-800 rounded-lg p-2" }, "Cliente com crédito de " + mtFmtKz(-row[3]) + ".");
    const e = mtEff(row), od = mtOverdue(row), old = mtOldest(row);
    return mtH("div", { className: `rounded-lg p-2.5 border ${od > 0.5 ? "bg-rose-50 border-rose-200" : "bg-white border-stone-200"}` },
        mtH("div", { className: "flex justify-between items-baseline gap-2" },
            mtH("span", { className: "text-[11px] font-bold uppercase tracking-wide text-stone-500" }, "Dívida do cliente"),
            mtH("span", { className: "text-sm font-bold text-stone-900" }, mtFmtKz(row[3]))),
        od > 0.5 && mtH("div", { className: "text-xs font-semibold mt-0.5 " + MT_AGE_TX[old] }, "Vencido: " + mtFmtKz(od) + " · mais antigo " + MT_AGE_LABELS[old]),
        mtH(MtAgeBar, { r: row }),
        mtH("div", { className: "mt-1.5 grid grid-cols-2 gap-x-3 gap-y-0.5" }, MT_AGE_LABELS.map((l, i) => Math.abs(e[i]) > 0.5 ? mtH("div", { key: l, className: "flex justify-between text-[11px]" },
            mtH("span", { className: MT_AGE_TX[i] }, l), mtH("span", { className: "font-semibold text-stone-700" }, mtFmtKz(e[i]))) : null)),
        row[10] > 0 && mtH("div", { className: "text-[10px] text-stone-500 mt-1" }, "Limite de crédito " + mtFmtKz(row[10]) + " (" + Math.round((row[3] / row[10]) * 100) + "% usado)"),
        od > 0.5 && mtH("div", { className: "text-[11px] text-rose-700 font-semibold mt-1" }, "Peça o pagamento do valor vencido nesta visita."));
}
// top of today's route: how much today's clients owe
function MtRouteDebtSummary({ clients, aging, onOpen }) {
    let n = 0, nOd = 0, tot = 0, od = 0;
    const seen = {};
    (clients || []).forEach((c) => {
        const k = mtCode(c.id); if (!k || seen[k]) return; seen[k] = 1;
        const r = aging[k]; if (!r || r[3] <= 0) return;
        n++; tot += r[3]; const o = mtOverdue(r); if (o > 0.5) { nOd++; od += o; }
    });
    if (!n) return null;
    return mtH("button", { onClick: onOpen, className: "mx-4 mt-4 w-[calc(100%-2rem)] text-left bg-rose-50 border border-rose-200 rounded-xl p-3 active:bg-rose-100" },
        mtH("div", { className: "text-[11px] font-bold uppercase tracking-wide text-rose-800" }, "Dívidas dos clientes de hoje"),
        mtH("div", { className: "text-sm text-stone-800 mt-0.5" }, n + (n === 1 ? " cliente deve " : " clientes devem ") + mtFmtKz(tot)),
        nOd > 0 && mtH("div", { className: "text-sm font-semibold text-rose-700" }, nOd + " com valor vencido: " + mtFmtKz(od)),
        mtH("div", { className: "text-[10px] text-stone-500 mt-1" }, "Veja o valor em cada cliente abaixo · toque para abrir Dívidas"));
}
function MtAgeBar({ r }) {
    const parts = mtEff(r).map((v) => Math.max(0, v));
    const t = parts.reduce((a, b) => a + b, 0);
    if (!t) return null;
    return mtH("div", { className: "flex h-2 rounded-full overflow-hidden bg-stone-100 mt-1" }, parts.map((v, i) => v > 0 ? mtH("div", { key: i, className: MT_AGE_BG[i], style: { width: (v / t) * 100 + "%" } }) : null));
}
// ---- the Dívidas screen (salesperson / supervisor / manager / admin / Direção) ----
function DebtsView({ scope }) {
    const [data, setData] = useState(null);
    const [err, setErr] = useState(null);
    const [path, setPath] = useState([]);
    const [q, setQ] = useState("");
    const [onlyOd, setOnlyOd] = useState(false);
    const [ageSel, setAgeSel] = useState(null); // tapped age band: only clients with an amount in it
    const listRef = useRef(null);
    const [open, setOpen] = useState(null);
    const [topN, setTopN] = useState(30);
    useEffect(() => {
        let dead = false;
        (async () => {
            try {
                const [ag, team] = await Promise.all([mtGet(MT_AGING_DOC, true), mtTeam(true)]);
                if (ag && ag.rows) mtAgingChanged(ag.rows);
                if (!dead) setData({ ag, team });
            } catch (e) { if (!dead) setErr(String(e.message || e)); }
        })();
        return () => { dead = true; };
    }, []);
    const levels = mtLevelsFor(scope.kind);
    const calc = useMemo(() => {
        if (!data) return null;
        const { ag, team } = data;
        const rows = ((ag && ag.rows) || []).filter((r) => {
            const s = r[2];
            if (!s) return scope.kind === "all";
            if (!mtScopeMatch(scope, s, team)) return false;
            for (const p of path) { const tv = p.key === "seller" ? s : ((team[s] || {})[p.key] || "—"); if (tv !== p.val) return false; }
            return true;
        }).filter((r) => !path.length || r[2]);
        // [net total (as SAP), notDue, 1-30, 31-60, 61-90, 91-180, +180, credits]
        const sum = (list) => { const o = [0, 0, 0, 0, 0, 0, 0, 0]; list.forEach((r) => { o[0] += r[3]; const e = mtEff(r); for (let k = 0; k < 6; k++) o[k + 1] += e[k]; if (r[3] < 0) o[7] += r[3]; }); return o; };
        const tot = sum(rows);
        // a level with only one entry (e.g. a manager with a single channel) is skipped, so a tap on a manager opens the supervisors
        let lvl = path.length, nextLevel = null, glist = [];
        const skipped = [];
        while (levels[lvl]) {
            nextLevel = levels[lvl];
            const groups = {};
            rows.forEach((r) => {
                const g = r[2] ? (nextLevel[0] === "seller" ? r[2] : ((data.team[r[2]] || {})[nextLevel[0]] || "—")) : "(sem vendedor)";
                const o = groups[g] || (groups[g] = { name: g, rows: [] }); o.rows.push(r);
            });
            glist = Object.values(groups).map((g) => { const s = sum(g.rows); return { name: g.name, t: s[0], od: s[2] + s[3] + s[4] + s[5] + s[6], n: g.rows.length }; }).sort((a, b) => b.od - a.od || b.t - a.t);
            if (glist.length === 1 && levels[lvl + 1] && glist[0].name !== "(sem vendedor)" && path.length > 0) { skipped.push({ key: nextLevel[0], val: glist[0].name }); lvl++; continue; }
            break;
        }
        return { rows, tot, od: tot[2] + tot[3] + tot[4] + tot[5] + tot[6], nextLevel, glist, skipped, updated: ag && ag.updated };
    }, [data, scope, path]);
    if (err) return mtH("div", { className: "p-4" }, mtH("div", { className: "bg-rose-50 border border-rose-200 text-rose-800 text-sm rounded-lg p-3" }, err));
    if (!calc) return mtH("div", { className: "p-6 text-center text-stone-400 text-sm" }, "A carregar dívidas...");
    if (!data.ag) return mtH("div", { className: "p-4" }, mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-4 text-sm text-stone-500 text-center" }, "Ainda não há relatório de dívidas (Aging) importado."));
    const Q = mtNorm(q);
    const clients = calc.rows.filter((r) => (!Q || mtNorm(r[1]).includes(Q) || String(r[0]).includes(Q) || mtNorm(mtPrimOf(r)).includes(Q)) && (!onlyOd || mtOverdue(r) > 0.5) && (ageSel == null || mtEff(r)[ageSel] > 0.5))
        .sort(ageSel != null ? (a, b) => mtEff(b)[ageSel] - mtEff(a)[ageSel] : (a, b) => mtOverdue(b) - mtOverdue(a) || b[3] - a[3]);
    const pickAge = (i) => { setAgeSel(ageSel === i ? null : i); setTopN(30); setTimeout(() => { try { listRef.current && listRef.current.scrollIntoView({ behavior: "smooth", block: "start" }); } catch (e) { } }, 50); };
    const T = calc.tot;
    return mtH("div", { className: "p-4 flex flex-col gap-3" },
        path.length > 0 && mtH("div", { className: "flex flex-wrap items-center gap-1 text-xs" },
            mtH("button", { onClick: () => setPath([]), className: "px-2 py-1 rounded bg-white border border-stone-200 text-blue-900 font-semibold" }, "Início"),
            path.map((p, i) => mtH(React.Fragment, { key: i },
                mtH("span", { className: "text-stone-400" }, "›"),
                mtH("button", { onClick: () => setPath(path.slice(0, i + 1)), className: `px-2 py-1 rounded border font-semibold ${i === path.length - 1 ? "bg-blue-900 text-white border-blue-900" : "bg-white border-stone-200 text-blue-900"}` }, p.val)))),
        mtH("div", { className: "bg-stone-900 text-white rounded-2xl p-4" },
            mtH("div", { className: "text-stone-400 text-xs" }, "Total em aberto" + (calc.updated ? " · Aging de " + new Date(calc.updated).toLocaleDateString("pt-PT") : "")),
            mtH("div", { className: "text-2xl font-bold mt-1 text-amber-400" }, mtFmtKz(T[0])),
            mtH("div", { className: "grid grid-cols-2 gap-2 mt-3" },
                mtH("div", { className: "bg-stone-800 rounded-xl p-2" }, mtH("div", { className: "text-[9px] text-stone-400 uppercase tracking-wide font-semibold" }, "Vencido"), mtH("div", { className: "text-[13px] font-bold mt-0.5 text-rose-300" }, mtFmtKz(calc.od) + (T[0] > 0 ? "  " + Math.round((calc.od / T[0]) * 100) + "%" : ""))),
                mtH("div", { className: "bg-stone-800 rounded-xl p-2" }, mtH("div", { className: "text-[9px] text-stone-400 uppercase tracking-wide font-semibold" }, "Não vencido"), mtH("div", { className: "text-[13px] font-bold mt-0.5 text-emerald-300" }, mtFmtKz(T[1])))),
            mtH("div", { className: "text-[11px] text-stone-400 mt-2" }, "Valores do Aging SAP (Total Open Items).")),
        mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3" },
            mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-2" }, "Por antiguidade · toque para ver os clientes"),
            MT_AGE_LABELS.map((l, i) => mtH("button", { key: l, onClick: () => pickAge(i), className: `w-full text-left flex items-center gap-2 py-1.5 px-1 -mx-1 rounded text-xs ${ageSel === i ? "bg-blue-50 ring-1 ring-blue-900" : "active:bg-stone-50"}` },
                mtH("span", { className: "w-2.5 h-2.5 rounded-full shrink-0 " + MT_AGE_BG[i] }),
                mtH("span", { className: "flex-1 text-stone-700" }, l),
                mtH("span", { className: "font-semibold text-stone-800" }, mtFmtKz(T[i + 1])),
                mtH("span", { className: "w-10 text-right text-stone-400" }, T[0] > 0 ? Math.round((T[i + 1] / T[0]) * 100) + "%" : "")))),
        calc.nextLevel && calc.glist.length > 0 && !(calc.glist.length === 1 && calc.glist[0].name === "(sem vendedor)") && mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3" },
            mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-1" }, "Por " + calc.nextLevel[1].toLowerCase() + " · toque para abrir"),
            calc.glist.map((g) => mtH("button", { key: g.name, onClick: () => g.name !== "(sem vendedor)" && setPath([...path, ...calc.skipped, { key: calc.nextLevel[0], val: g.name }]), className: "w-full text-left py-2 border-b border-stone-100 last:border-0 active:bg-stone-50" },
                mtH("div", { className: "flex items-center justify-between gap-2" },
                    mtH("div", { className: "min-w-0" },
                        mtH("div", { className: "text-sm font-semibold text-stone-800 truncate" }, g.name),
                        mtH("div", { className: "text-[11px] text-stone-500" }, mtFmtKz(g.t) + " · " + g.n + " clientes")),
                    mtH("div", { className: "text-right shrink-0" },
                        mtH("div", { className: "text-sm font-bold text-rose-700" }, mtFmtKz(g.od)),
                        mtH("div", { className: "text-[10px] text-stone-400" }, "vencido")))))),
        mtH("div", { ref: listRef, className: "bg-white border border-stone-200 rounded-xl p-3 scroll-mt-24" },
            mtH("div", { className: "flex items-center justify-between gap-2 mb-2" },
                mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide" }, "Clientes (" + clients.length + ")"),
                mtH("button", { onClick: () => setOnlyOd(!onlyOd), className: `text-[11px] font-semibold px-2 py-1 rounded-full border ${onlyOd ? "bg-rose-600 text-white border-rose-600" : "bg-white text-rose-700 border-rose-300"}` }, "Só vencidos")),
            ageSel != null && mtH("button", { onClick: () => setAgeSel(null), className: "mb-2 inline-flex items-center gap-1.5 text-[11px] font-semibold px-2 py-1 rounded-full bg-blue-900 text-white" },
                mtH("span", { className: "w-2 h-2 rounded-full " + MT_AGE_BG[ageSel] }), "Só " + MT_AGE_LABELS[ageSel] + " \u2715"),
            mtH("input", { value: q, onChange: (e) => setQ(e.target.value), placeholder: "Procurar cliente, código SAP ou Primavera", className: "w-full border border-stone-300 rounded-lg px-3 py-2 text-sm mb-2" }),
            clients.length === 0 && mtH("div", { className: "text-sm text-stone-400 py-2" }, "Nenhum cliente."),
            clients.slice(0, topN).map((r) => {
                const od = mtOverdue(r), old = mtOldest(r), isOpen = open === r[0];
                return mtH("button", { key: r[0], onClick: () => setOpen(isOpen ? null : r[0]), className: "w-full text-left py-2 border-b border-stone-100 last:border-0" },
                    mtH("div", { className: "flex items-start justify-between gap-2" },
                        mtH("div", { className: "min-w-0" },
                            mtH("div", { className: "text-xs font-semibold text-stone-800 leading-snug" }, r[1]),
                            mtH("div", { className: "text-[10px] text-stone-400" }, (mtPrimOf(r) ? "Primavera " + mtPrimOf(r) + " · " : "") + "SAP " + r[0] + (scope.kind !== "seller" && r[2] ? " · " + r[2] : "") + (r[10] > 0 ? " · limite " + mtFmtKz(r[10]) + " (" + Math.round((r[3] / r[10]) * 100) + "%)" : ""))),
                        mtH("div", { className: "text-right shrink-0" },
                            r[3] < 0 ? mtH("div", { className: "text-xs font-bold text-emerald-700" }, "Crédito " + mtFmtKz(-r[3]))
                                : mtH("div", { className: "text-xs font-bold text-stone-900" }, mtFmtKz(r[3])),
                            ageSel != null ? mtH("div", { className: "text-[10px] font-semibold " + MT_AGE_TX[ageSel] }, MT_AGE_LABELS[ageSel] + ": " + mtFmtKz(mtEff(r)[ageSel]))
                                : od > 0.5 && mtH("div", { className: "text-[10px] font-semibold " + MT_AGE_TX[old] }, "vencido " + mtFmtKz(od)))),
                    mtH(MtAgeBar, { r }),
                    isOpen && (() => { const e = mtEff(r); return mtH("div", { className: "mt-2 grid grid-cols-2 gap-x-3 gap-y-0.5" }, MT_AGE_LABELS.map((l, i) => Math.abs(e[i]) > 0.5 ? mtH("div", { key: l, className: "flex justify-between text-[11px]" },
                        mtH("span", { className: MT_AGE_TX[i] }, l), mtH("span", { className: "font-semibold text-stone-700" }, mtFmtKz(e[i]))) : null)); })());
            }),
            clients.length > topN && mtH("button", { onClick: () => setTopN(topN + 50), className: "w-full text-sm text-blue-900 font-semibold py-2" }, "Ver mais")));
}
// ---- Cumprimento: delivered vs invoiced (Admin / Direção) ----
// ---- order search (Cumprimento): by sale order number, client code or client name, over all imported months ----
function MtOrderSearch({ months, all, items, sellerOk, noKz }) {
    const [q, setQ] = useState("");
    const [data, setData] = useState(null); // { orders: [...], oldMonths: [...] }
    const [loading, setLoading] = useState(false);
    const [err, setErr] = useState(null);
    const [open, setOpen] = useState(null);
    const [lim, setLim] = useState(20);
    const [cust, setCust] = useState({});
    const [prim, setPrim] = useState({});
    const query = q.trim();
    useEffect(() => {
        if (data || loading || query.length < 2) return;
        let dead = false; setLoading(true);
        (async () => {
            try {
                const [docs, cu, pr] = await Promise.all([Promise.all(months.map((m) => mtGet("metas_sales/ful-ord-" + m, false).catch(() => null))), mtCustomers(false), mtPrimavera(false).catch(() => ({}))]);
                if (dead) return;
                const orders = [], oldMonths = [];
                months.forEach((m, k) => {
                    const d = docs[k];
                    if (d && Array.isArray(d.rows)) mtOrdDecode(d.rows).forEach((o) => { o.m = m; orders.push(o); });
                    else {
                        // imported before this version: only the orders still to invoice are known
                        oldMonths.push(m);
                        ((all[m] && all[m].pend) || []).forEach((p) => orders.push({ m, sno: String(p[1]), day: p[2], cust: p[3], name: p[4], fb: p[5], st: "", lines: [], sq: null, sv: null, iq: null, iv: null, pq: p[6], pkz: p[7], old: true }));
                    }
                });
                setCust(cu || {}); setPrim(Object.assign({}, mtRoutePrim(), pr || {})); setData({ orders, oldMonths });
            } catch (e) { if (!dead) setErr(String(e.message || e)); }
            finally { setLoading(false); }
        })();
        return () => { dead = true; };
    }, [query.length >= 2]);
    const norm = (x) => mtNorm(x).normalize("NFD").replace(/[\u0300-\u036f]/g, "");
    const res = useMemo(() => {
        if (!data || query.length < 2) return [];
        const nq = norm(query), digits = /^\d+$/.test(query);
        // order number, SAP code, Primavera code (exact, or part of it when it has letters) or client name
        const primOk = (o) => { const pc = norm(prim[o.cust]); return !!pc && (pc === nq || (!digits && pc.includes(nq))); };
        const mine = (o) => !sellerOk || sellerOk(cust[o.cust] || o.fb || "");
        return data.orders.filter((o) => mine(o) && (o.sno.includes(query) || primOk(o) || (digits ? o.cust === query : norm(o.name).includes(nq) || norm(o.cust) === nq)))
            .sort((a, b) => (b.sno.startsWith(query) - a.sno.startsWith(query)) || String(b.day).localeCompare(String(a.day)) || b.sno.localeCompare(a.sno));
    }, [data, query, cust, prim]);
    const dayTxt = (d) => String(d || "").split("-").reverse().join("/");
    const stateOf = (o) => {
        if (/NOT\s*YET|NAO\s*PROCESS|NÃO\s*PROCESS/i.test(o.st)) return ["Não processada (não conta)", "stone"];
        if (o.old) return ["Por faturar", "rose"];
        const due = o.sv - o.iv;
        if (due <= 0.5 && o.sq - o.iq <= 0.001) return ["Faturada", "emerald"];
        if (o.iv > 0.5 || o.iq > 0.001) return ["Parcialmente faturada", "amber"];
        return ["Por faturar", "rose"];
    };
    return mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3 flex flex-col gap-2" },
        mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide" }, "Procurar encomenda"),
        mtH("div", { className: "relative" },
            mtH("input", { type: "search", value: q, onChange: (e) => { setQ(e.target.value); setOpen(null); setLim(20); }, placeholder: "Nº da encomenda, código SAP/Primavera ou nome", className: "w-full border border-stone-300 rounded-lg px-3 py-2 text-sm pr-8" }),
            q && mtH("button", { onClick: () => { setQ(""); setOpen(null); }, className: "absolute right-2 top-1/2 -translate-y-1/2 text-stone-400 text-lg leading-none px-1", "aria-label": "Limpar" }, "×")),
        query.length > 0 && query.length < 2 && mtH("div", { className: "text-[11px] text-stone-400" }, "Escreva pelo menos 2 caracteres."),
        err && mtH("div", { className: "text-xs text-rose-700" }, err),
        query.length >= 2 && (loading || !data) && !err && mtH("div", { className: "text-xs text-stone-400" }, "A carregar encomendas..."),
        query.length >= 2 && data && mtH(React.Fragment, null,
            mtH("div", { className: "text-[11px] text-stone-500" }, res.length ? res.length + (res.length === 1 ? " encomenda encontrada" : " encomendas encontradas") + " · todos os meses importados" : "Nenhuma encomenda encontrada."),
            res.slice(0, lim).map((o) => {
                const k = o.m + "|" + o.sno, [st, tn] = stateOf(o), isOpen = open === k;
                const seller = cust[o.cust] || o.fb || "";
                const due = o.old ? o.pkz : Math.max(0, o.sv - o.iv);
                return mtH("div", { key: k, className: "border border-stone-200 rounded-lg" },
                    mtH("button", { onClick: () => setOpen(isOpen ? null : k), className: "w-full text-left p-2" },
                        mtH("div", { className: "flex justify-between gap-2 items-start" },
                            mtH("div", { className: "min-w-0" },
                                mtH("div", { className: "text-xs font-bold text-blue-900" }, "Enc. " + o.sno + " · " + dayTxt(o.day)),
                                mtH("div", { className: "text-xs font-semibold text-stone-800 leading-snug" }, o.name || o.cust),
                                mtH("div", { className: "text-[10px] text-stone-400" }, (prim[o.cust] ? "Primavera " + prim[o.cust] + " · " : "") + "SAP " + o.cust + (seller ? " · " + seller : ""))),
                            mtH("span", { className: `shrink-0 text-[10px] font-bold px-1.5 py-0.5 rounded bg-${tn}-100 text-${tn}-700` }, st)),
                        o.old
                            ? mtH("div", { className: "text-[10px] text-stone-500 mt-1" }, "Por faturar " + (noKz ? "" : mtFmtKz(o.pkz) + " · ") + mtFmt(o.pq) + " cx")
                            : noKz ? mtH("div", { className: "text-[10px] text-stone-500 mt-1" }, "Vendido " + mtFmt(o.sq) + " cx · Faturado " + mtFmt(o.iq) + " cx" + (o.sq - o.iq > 0.001 ? " · faltam " + mtFmt(o.sq - o.iq) + " cx" : "") + " · " + o.lines.length + (o.lines.length === 1 ? " produto" : " produtos"))
                            : mtH("div", { className: "text-[10px] text-stone-500 mt-1" }, "Vendas " + mtFmtKz(o.sv) + " · Faturado " + mtFmtKz(o.iv) + (due > 0.5 ? " · por faturar " + mtFmtKz(due) : "") + " · " + o.lines.length + (o.lines.length === 1 ? " produto" : " produtos"))),
                    isOpen && mtH("div", { className: "border-t border-stone-100 px-2 pb-2" },
                        o.old ? mtH("div", { className: "text-[11px] text-stone-400 pt-2" }, "Detalhe por produto não disponível: " + mtMonthLabel(o.m) + " foi importado antes desta versão. Importe de novo o Sales Fulfilment desse mês.") :
                            o.lines.slice().sort((a, b) => (b.sv - b.iv) - (a.sv - a.iv) || b.sv - a.sv).map((l, i) => {
                                const it = items[l.code], ld = l.sq - l.iq;
                                return mtH("div", { key: i, className: "flex justify-between gap-2 py-1.5 border-b border-stone-100 last:border-0" },
                                    mtH("div", { className: "min-w-0" },
                                        mtH("div", { className: "text-[11px] font-semibold text-stone-800 leading-snug" }, (it && it.d) || l.code),
                                        mtH("div", { className: "text-[10px] text-stone-400" }, l.code + " · vendido " + mtFmt(l.sq) + " cx · faturado " + mtFmt(l.iq) + " cx")),
                                    mtH("div", { className: "text-right shrink-0" },
                                        noKz ? null : mtH("div", { className: "text-[11px] font-bold text-stone-700" }, mtFmtKz(l.sv)),
                                        ld > 0.001 ? mtH("div", { className: "text-[10px] font-semibold text-rose-700" }, "faltam " + mtFmt(ld) + " cx") : mtH("div", { className: "text-[10px] text-emerald-700" }, "faturado")));
                            })));
            }),
            res.length > lim && mtH("button", { onClick: () => setLim(lim + 30), className: "w-full text-sm text-blue-900 font-semibold py-1" }, "Ver mais"),
            data.oldMonths.length > 0 && mtH("div", { className: "text-[10px] text-amber-700 bg-amber-50 rounded p-2" }, "⚠ " + data.oldMonths.map(mtMonthLabel).join(", ") + ": importado antes desta versão — só aparecem as encomendas por faturar. Importe de novo o Sales Fulfilment para procurar todas.")));
}
// ---- one product's fulfilment (Cumprimento -> tap a product) ----
function MtProductFul({ code, calc, items, unit, F, noKz, onClose }) {
    const [ord, setOrd] = useState(null); // { list: [...], old: [...] }
    const [lim, setLim] = useState(15);
    const it = items[code], name = (it && it.d) || code;
    const smKey = calc.sm.join(",");
    useEffect(() => {
        let dead = false; setOrd(null); setLim(15);
        (async () => {
            const [docs, cust, pr] = await Promise.all([Promise.all(calc.sm.map((m) => mtGet("metas_sales/ful-ord-" + m, false).catch(() => null))), mtCustomers(false).catch(() => ({})), mtPrimavera(false).catch(() => ({}))]);
            const prim = Object.assign({}, mtRoutePrim(), pr || {});
            if (dead) return;
            const by = {}, old = [];
            calc.sm.forEach((m, k) => {
                const d = docs[k];
                if (!d || !Array.isArray(d.rows)) { old.push(m); return; }
                mtOrdDecode(d.rows).forEach((o) => {
                    if (/NOT\s*YET|NAO\s*PROCESS|NÃO\s*PROCESS/i.test(o.st)) return;
                    const seller = (cust || {})[o.cust] || o.fb || "";
                    if (!calc.sellerOk(seller)) return;
                    o.lines.forEach((l) => {
                        if (l.code !== code) return;
                        const q = l.sq - l.iq, kz = l.sv - l.iv;
                        if (q <= 0.001 && kz <= 0.5) return;
                        const c = by[o.cust] || (by[o.cust] = { cust: o.cust, prim: prim[o.cust] || "", name: o.name, seller, q: 0, kz: 0, orders: [] });
                        c.q += q; c.kz += Math.max(0, kz); c.orders.push({ sno: o.sno, day: o.day, q });
                    });
                });
            });
            setOrd({ list: Object.values(by).sort((a, b) => b.q - a.q), old });
        })();
        return () => { dead = true; };
    }, [code, smKey, calc]);
    const V = (r) => unit === "kz" ? [r[4], r[6]] : unit === "t" ? [r[7], r[8]] : [r[3], r[5]];
    const rows = calc.rows.filter((r) => r[2] === code);
    const tot = [0, 0], cx = [0, 0], bySeller = {};
    rows.forEach((r) => { const v = V(r); tot[0] += v[0]; tot[1] += v[1]; cx[0] += r[3]; cx[1] += r[5]; const o = bySeller[r[1] || "(sem vendedor)"] || (bySeller[r[1] || "(sem vendedor)"] = { d: 0, i: 0 }); o.d += v[0]; o.i += v[1]; });
    const pct = (d, i) => (d ? Math.round((i / d) * 1000) / 10 : 0);
    const tone = (p) => (p >= 98 ? "emerald" : p >= 90 ? "amber" : "rose");
    const p0 = pct(tot[0], tot[1]);
    const sellers = Object.entries(bySeller).filter(([, v]) => v.d || v.i).sort((a, b) => (b[1].d - b[1].i) - (a[1].d - a[1].i) || b[1].d - a[1].d);
    const dayTxt = (d) => String(d || "").split("-").reverse().join("/");
    const head = "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-1";
    return mtH("div", { id: "mt-prod-ful", className: "bg-white border-2 border-blue-900 rounded-xl p-3 flex flex-col gap-3 scroll-mt-16" },
        mtH("div", { className: "flex justify-between items-start gap-2" },
            mtH("div", { className: "min-w-0" },
                mtH("div", { className: "text-sm font-bold text-stone-900 leading-snug" }, name),
                mtH("div", { className: "text-[10px] text-stone-400" }, code + (it && it.c ? " · " + it.c : "") + " · " + calc.sm.map(mtMonthLabel).join(" + "))),
            mtH("button", { onClick: onClose, className: "shrink-0 text-xs font-semibold text-blue-900 border border-stone-200 rounded-lg px-2 py-1" }, "Fechar")),
        mtH("div", { className: "bg-stone-900 text-white rounded-xl p-3" },
            mtH("div", { className: "flex items-end justify-between" },
                mtH("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Faturado / Vendas"),
                mtH("div", { className: `text-2xl font-bold text-${tone(p0)}-400` }, p0.toLocaleString("pt-PT") + "%")),
            mtH("div", { className: "grid grid-cols-3 gap-2 mt-2" },
                [["Vendas", tot[0]], ["Faturado", tot[1]], ["Por faturar", Math.max(0, tot[0] - tot[1])]].map(([l, v]) => mtH("div", { key: l, className: "bg-stone-800 rounded-lg p-2" },
                    mtH("div", { className: "text-[9px] text-stone-400 uppercase tracking-wide font-semibold" }, l),
                    mtH("div", { className: "text-[12px] font-bold mt-0.5" }, F(v))))),
            unit !== "cx" && mtH("div", { className: "text-[10px] text-stone-400 mt-2" }, "Caixas: vendidas " + mtFmt(cx[0]) + " · faturadas " + mtFmt(cx[1]) + (cx[0] - cx[1] > 0.001 ? " · faltam " + mtFmt(cx[0] - cx[1]) : ""))),
        mtH("div", null,
            mtH("div", { className: head }, "Por vendedor"),
            sellers.length === 0 ? mtH("div", { className: "text-sm text-stone-400" }, "Sem dados.") : sellers.map(([s, v]) => {
                const p = pct(v.d, v.i);
                return mtH("div", { key: s, className: "py-1.5 border-b border-stone-100 last:border-0" },
                    mtH("div", { className: "flex justify-between gap-2 text-xs" },
                        mtH("span", { className: "font-semibold text-stone-800 truncate" }, s),
                        mtH("span", { className: `font-bold shrink-0 text-${tone(p)}-600` }, p.toLocaleString("pt-PT") + "%")),
                    mtH("div", { className: "text-[10px] text-stone-500" }, "Vendas " + F(v.d) + " · Faturado " + F(v.i) + (v.d - v.i > 0 ? " · por faturar " + F(v.d - v.i) : "")));
            })),
        mtH("div", null,
            mtH("div", { className: head }, "Clientes com este produto por faturar" + (ord && ord.list.length ? " (" + ord.list.length + ")" : "")),
            !ord ? mtH("div", { className: "text-xs text-stone-400" }, "A carregar...") :
                ord.list.length === 0 ? mtH("div", { className: "text-sm text-stone-400" }, ord.old.length === calc.sm.length ? "Sem detalhe por encomenda nestes meses." : "Nenhuma encomenda deste produto por faturar.") :
                    ord.list.slice(0, lim).map((c) => mtH("div", { key: c.cust, className: "py-1.5 border-b border-stone-100 last:border-0" },
                        mtH("div", { className: "flex justify-between gap-2" },
                            mtH("div", { className: "min-w-0" },
                                mtH("div", { className: "text-xs font-semibold text-stone-800 leading-snug" }, c.name || c.cust),
                                mtH("div", { className: "text-[10px] text-stone-400" }, (c.prim ? "Primavera " + c.prim + " · " : "") + "SAP " + c.cust + (c.seller ? " · " + c.seller : ""))),
                            mtH("div", { className: "text-right shrink-0" },
                                mtH("div", { className: "text-xs font-bold text-rose-700" }, "faltam " + mtFmt(c.q) + " cx"),
                                noKz ? null : mtH("div", { className: "text-[10px] text-stone-400" }, mtFmtKz(c.kz)))),
                        mtH("div", { className: "text-[10px] text-stone-500 mt-0.5" }, c.orders.sort((a, b) => String(b.day).localeCompare(String(a.day))).map((o) => "Enc. " + o.sno + " (" + dayTxt(o.day) + ", " + mtFmt(o.q) + " cx)").join(" · ")))),
            ord && ord.list.length > lim && mtH("button", { onClick: () => setLim(lim + 30), className: "w-full text-sm text-blue-900 font-semibold py-1" }, "Ver mais"),
            ord && ord.old.length > 0 && mtH("div", { className: "text-[10px] text-amber-700 bg-amber-50 rounded p-2 mt-1" }, "⚠ " + ord.old.map(mtMonthLabel).join(", ") + ": importado antes da pesquisa de encomendas — clientes não disponíveis. Importe de novo o Sales Fulfilment desse mês.")));
}
// scope (optional): { kind: "sup", name, alias, memberSlugs } -> a supervisor sees only their team, in boxes only (no Kz)
function FulfilmentView({ scope } = {}) {
    const restricted = !!(scope && scope.kind && scope.kind !== "all");
    const [idx, setIdx] = useState(null);
    const [all, setAll] = useState(null); // { month: { agg: [...], pend: [...], updated } }
    const [items, setItems] = useState({});
    const [team, setTeam] = useState({});
    const [selMonths, setSelMonths] = useState([]);
    const [unit, setUnit] = useState(restricted ? "cx" : "kz");
    const [path, setPath] = useState([]);
    const [cats, setCats] = useState([]);
    const [chans, setChans] = useState([]); // channel filter (several allowed); empty = all
    const [openRes, setOpenRes] = useState([]); // Resumo table: channels opened to show their months
    const [prodBrandF, setProdBrandF] = useState({}); // product code -> brand from the order price list (fallback)
    const [err, setErr] = useState(null);
    const [topN, setTopN] = useState(15);
    const [topP, setTopP] = useState(20);
    const [prodQ, setProdQ] = useState("");
    const [selProd, setSelProd] = useState(null);
    useEffect(() => {
        let dead = false;
        (async () => {
            try {
                const [ix, it, tm] = await Promise.all([mtGet("metas_sales/ful-index", true), mtItems(true), mtTeam(true)]);
                const ms = ((ix && ix.rows) || []).slice().sort();
                const docs = await Promise.all(ms.map((m) => mtGet("metas_sales/ful-" + m, true)));
                if (dead) return;
                const a = {};
                ms.forEach((m, k) => { const rs = (docs[k] && docs[k].rows) || []; a[m] = { agg: rs.filter((r) => r[0] === "A"), pend: rs.filter((r) => r[0] === "P"), updated: docs[k] && docs[k].updated }; });
                setIdx(ms); setItems(it); setTeam(tm); setAll(a); setSelMonths(ms.length ? [ms[ms.length - 1]] : []);
                try {
                    const pc = await fsGetDoc("products/current"), pb = {};
                    ((pc && pc.data) || []).forEach((p) => { const c = mtCode(p.code), b = mtNorm(p.brand); if (c && b) pb[c] = b; });
                    if (!dead) setProdBrandF(pb);
                } catch (e) { }
            } catch (e) { if (!dead) setErr(String(e.message || e)); }
        })();
        return () => { dead = true; };
    }, []);
    const fieldOf = (seller, k) => (k === "seller" ? seller : ((team[seller] && team[seller][k]) || ""));
    const chOfF = (seller) => (team[seller] && team[seller].ch) || "OUTROS";
    const lastK = path.length ? path[path.length - 1].k : null;
    const LV = restricted ? mtLevelsFor(scope.kind) : MT_LEVELS;
    const nextLevel = LV[lastK ? LV.findIndex(([k]) => k === lastK) + 1 : 0] || null;
    const inScope = (s) => !restricted || mtScopeMatch(scope, s, team);
    const scopeKey = restricted ? JSON.stringify(scope) : "";
    const calc = useMemo(() => {
        if (!all || !selMonths.length) return null;
        const catSet = new Set(cats);
        const sellerOk = (s) => inScope(s) && path.every((p) => fieldOf(s, p.k) === p.val) && (!chans.length || chans.includes(chOfF(s)));
        const pass = (r) => { const it = items[r[2]]; return sellerOk(r[1]) && (!catSet.size || catSet.has((it && it.c) || "SEM CATEGORIA")); };
        const V = (r) => unit === "kz" ? [r[4], r[6]] : unit === "t" ? [r[7], r[8]] : [r[3], r[5]];
        const sm = selMonths.filter((m) => all[m]).sort();
        const rows = [].concat(...sm.map((m) => all[m].agg)).filter(pass);
        const tot = [0, 0], totAll = { kz: [0, 0], t: [0, 0], cx: [0, 0] }, byLevel = {}, byCat = {}, byProd = {}, byBrand = {};
        const add = (o, k, v, extra) => { const x = o[k] || (o[k] = Object.assign({ d: 0, i: 0 }, extra)); x.d += v[0]; x.i += v[1]; };
        rows.forEach((r) => {
            const v = V(r), it = items[r[2]];
            tot[0] += v[0]; tot[1] += v[1];
            totAll.kz[0] += r[4]; totAll.kz[1] += r[6]; totAll.t[0] += r[7]; totAll.t[1] += r[8]; totAll.cx[0] += r[3]; totAll.cx[1] += r[5];
            if (nextLevel) add(byLevel, fieldOf(r[1], nextLevel[0]) || (r[1] ? "—" : "(sem vendedor)"), v);
            add(byCat, (it && it.c) || "SEM CATEGORIA", v);
            add(byBrand, (it && it.b) || prodBrandF[r[2]] || "SEM MARCA", v);
            add(byProd, r[2], v, { name: (it && it.d) || r[2] });
        });
        // Resumo table: channel -> month -> [vendas, faturado] (and month totals)
        const resCh = {}, resM = {};
        sm.forEach((m) => all[m].agg.forEach((r) => {
            if (!pass(r)) return;
            const v = V(r), c = chOfF(r[1]);
            const x = (resCh[c] || (resCh[c] = {}))[m] || (resCh[c][m] = [0, 0]); x[0] += v[0]; x[1] += v[1];
            const y = resM[m] || (resM[m] = [0, 0]); y[0] += v[0]; y[1] += v[1];
        }));
        // channels the person can see (for the Canal filter)
        const chanList = [...new Set([].concat(...Object.values(all).map((o) => o.agg)).filter((r) => inScope(r[1])).map((r) => chOfF(r[1])))].sort();
        const pend = [].concat(...sm.map((m) => all[m].pend)).filter((p) => sellerOk(p[5]));
        const catList = [...new Set(Object.values(items).map((i) => i.c))].sort();
        const ups = sm.map((m) => all[m].updated).filter(Boolean).sort();
        return { tot, totAll, byLevel, byCat, byProd, byBrand, pend, catList, sm, updated: ups[ups.length - 1], rows, sellerOk, resCh, resM, chanList };
    }, [all, items, team, prodBrandF, selMonths, path, cats, chans, unit, scopeKey]);
    if (err) return mtH("div", { className: "p-4" }, mtH("div", { className: "bg-rose-50 border border-rose-200 text-rose-800 text-sm rounded-lg p-3" }, err));
    if (idx && !idx.length) return mtH("div", { className: "p-4" }, mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-4 text-sm text-stone-500 text-center" }, "Ainda não há relatório de cumprimento (Sales Fulfilment) importado."));
    if (!calc) return mtH("div", { className: "p-6 text-center text-stone-400 text-sm" }, "A carregar...");
    const F = unit === "kz" ? mtFmtKz : unit === "t" ? (n) => mtFmtT(n) + " t" : (n) => mtFmt(n) + " cx";
    const pct = (d, i) => (d ? Math.round((i / d) * 1000) / 10 : 0);
    const tone = (p) => (p >= 98 ? "emerald" : p >= 90 ? "amber" : "rose");
    const List = ({ title, entries, label, onPick, limit }) => {
        const list = entries.filter(([, v]) => v.d || v.i).sort((a, b) => (b[1].d - b[1].i) - (a[1].d - a[1].i) || b[1].d - a[1].d);
        return mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3" },
            mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-1" }, title),
            list.length === 0 ? mtH("div", { className: "text-sm text-stone-400" }, "Sem dados.") : list.slice(0, limit || 999).map(([k, v]) => {
                const p = pct(v.d, v.i);
                return mtH("button", { key: k, onClick: onPick ? () => onPick(k) : undefined, className: "w-full text-left py-1.5 border-b border-stone-100 last:border-0" },
                    mtH("div", { className: "flex justify-between gap-2 text-xs" },
                        mtH("span", { className: "font-semibold text-stone-800 truncate" }, label(k, v)),
                        mtH("span", { className: `font-bold shrink-0 text-${tone(p)}-600` }, p.toLocaleString("pt-PT") + "%")),
                    mtH("div", { className: "text-[10px] text-stone-500" }, "Vendas " + F(v.d) + " · Faturado " + F(v.i) + (v.d - v.i > 0 ? " · por faturar " + F(v.d - v.i) : "")),
                    mtH("div", { className: "h-1.5 bg-stone-100 rounded-full overflow-hidden mt-1" }, mtH("div", { className: `h-full bg-${tone(p)}-500`, style: { width: Math.min(100, p) + "%" } })));
            }));
    };
    // Resumo: Vendas | Faturado | Por faturar | % — one row per channel (tap to see its months) and/or per month
    const ResumoTable = () => {
        const ms = calc.sm, multiM = ms.length > 1, chs = Object.keys(calc.resCh), multiC = chans.length > 1 || (chans.length === 0 && path.length === 0 && chs.length > 1);
        if (!multiM && !multiC) return null;
        const sumCh = (c) => ms.reduce((a, m) => { const x = calc.resCh[c][m]; return x ? [a[0] + x[0], a[1] + x[1]] : a; }, [0, 0]);
        const num = (n) => unit === "kz" ? (n / 1e6).toLocaleString("pt-PT", { minimumFractionDigits: 1, maximumFractionDigits: 1 }) : unit === "t" ? n.toLocaleString("pt-PT", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : mtFmt(n);
        const td = "px-2 py-1.5 text-right whitespace-nowrap";
        const first = "sticky left-0 z-[1] px-2 py-1.5 text-left whitespace-nowrap max-w-[150px] truncate shadow-[3px_0_4px_-3px_rgba(0,0,0,0.25)]";
        const cells = (v, cls, tot) => { const p = pct(v[0], v[1]), left = Math.max(0, v[0] - v[1]); return [
            mtH("td", { key: "d", className: td + " " + cls }, num(v[0])),
            mtH("td", { key: "i", className: td + " " + cls }, num(v[1])),
            mtH("td", { key: "l", className: td + " " + cls + (left > 0 && !tot ? " text-rose-700" : "") }, left > 0 ? num(left) : "\u2014"),
            mtH("td", { key: "p", className: td + " font-bold " + cls + (tot ? "" : " text-" + tone(p) + "-600") }, v[0] ? p.toLocaleString("pt-PT") + "%" : "")]; };
        const mLab = (m) => MT_MESES[+m.split("-")[1] - 1].slice(0, 3) + " " + m.slice(2, 4);
        const exportR = () => { if (!window.XLSX) { needLib("xlsx").then(() => exportR()).catch(libFail); return; }
            const uL = unit === "kz" ? "Kz" : unit === "t" ? "Toneladas" : "Caixas", r2 = (n) => unit === "t" ? Math.round(n * 100) / 100 : Math.round(n);
            const line = (a, b, v) => [a, b, r2(v[0]), r2(v[1]), r2(Math.max(0, v[0] - v[1])), v[0] ? pct(v[0], v[1]) : ""];
            const a = [["Canal", "M\u00eas", "Vendas (" + uL + ")", "Faturado (" + uL + ")", "Por faturar (" + uL + ")", "% faturado"]];
            Object.keys(calc.resCh).sort((x, y) => sumCh(y)[0] - sumCh(x)[0]).forEach((c) => {
                const cl = mtChannelLabel(c === "OUTROS" ? "" : c);
                if (multiM) ms.forEach((m) => calc.resCh[c][m] && a.push(line(cl, mtMonthLabel(m), calc.resCh[c][m])));
                a.push(line(cl, multiM ? "Total" : mtMonthLabel(ms[0]), sumCh(c)));
            });
            if (multiM) ms.forEach((m) => calc.resM[m] && a.push(line("Todos", mtMonthLabel(m), calc.resM[m])));
            a.push(line("Total", "", calc.tot));
            const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(a), "Cumprimento");
            XLSX.writeFile(wb, "Cumprimento_resumo_" + ms.join("_") + ".xlsx");
        };
        const body = [];
        if (multiC) {
            chs.sort((a, b) => sumCh(b)[0] - sumCh(a)[0]).forEach((c) => {
                const isOpen = openRes.includes(c);
                body.push(mtH("tr", { key: c, onClick: multiM ? () => setOpenRes(isOpen ? openRes.filter((x) => x !== c) : [...openRes, c]) : undefined, className: (multiM ? "cursor-pointer " : "") + "font-bold text-stone-900" },
                    mtH("td", { className: first + " bg-white border-t border-stone-200" }, multiM ? mtH("span", { className: "text-blue-600" }, isOpen ? "\u25BE " : "\u25B8 ") : null, mtChannelLabel(c === "OUTROS" ? "" : c)), ...cells(sumCh(c), "bg-white border-t border-stone-200")));
                if (isOpen) ms.forEach((m) => calc.resCh[c][m] && body.push(mtH("tr", { key: c + "|" + m, className: "text-stone-600" },
                    mtH("td", { className: first + " bg-slate-50 pl-5" }, mLab(m)), ...cells(calc.resCh[c][m], "bg-slate-50"))));
            });
        } else ms.forEach((m) => calc.resM[m] && body.push(mtH("tr", { key: m, className: "font-semibold text-stone-800" },
            mtH("td", { className: first + " bg-white border-t border-stone-200" }, mtMonthLabel(m)), ...cells(calc.resM[m], "bg-white border-t border-stone-200"))));
        return mtH("div", { className: "bg-white border border-stone-200 rounded-xl overflow-hidden" },
            mtH("div", { className: "flex justify-between items-baseline px-3 pt-3 pb-2" },
                mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide" }, multiC ? "Resumo por canal" + (multiM ? " \u00b7 toque para ver os meses" : "") : "Resumo por m\u00eas"),
                mtH("div", { className: "flex items-center gap-2" },
                    mtH("span", { className: "text-[10px] text-stone-400" }, unit === "kz" ? "M Kz" : unit === "t" ? "Toneladas" : "Caixas"),
                    mtH("button", { onClick: exportR, className: "text-xs font-semibold text-emerald-700 border border-emerald-600 rounded-lg px-2.5 py-1 active:bg-emerald-50" }, "\u2B07 Excel"))),
            mtH("div", { "data-hscroll": "1", className: "overflow-x-auto overflow-y-hidden", style: { overflowX: "auto", overflowY: "hidden", overscrollBehaviorX: "none", WebkitOverflowScrolling: "touch" } },
                mtH("table", { className: "w-full text-[11px] border-separate", style: { borderSpacing: 0 } },
                    mtH("thead", null, mtH("tr", { className: "bg-blue-900 text-white" },
                        mtH("th", { className: first + " bg-blue-900 font-semibold" }, multiC ? "Canal" : "M\u00eas"),
                        ["Vendas", "Faturado", "Por faturar", "%"].map((h) => mtH("th", { key: h, className: td + " font-semibold" }, h)))),
                    mtH("tbody", null, ...body,
                        mtH("tr", { key: "_tot", className: "font-bold text-white" },
                            mtH("td", { className: first + " bg-blue-900" }, "Total"),
                            ...cells(calc.tot, "bg-blue-900", true))))));
    };
    const p0 = pct(calc.tot[0], calc.tot[1]);
    const levelTitle = nextLevel ? { mgr: "Por gestor", ch: "Por canal", sup: "Por supervisor", seller: "Por vendedor" }[nextLevel[0]] : "";
    // full export of what is on screen (months, filters, drill-down path); supervisors/managers never get Kz
    const exportAll = () => { if (!window.XLSX) { needLib("xlsx").then(() => exportAll()).catch(libFail); return; }
        const uL = unit === "kz" ? "Kz" : unit === "t" ? "Toneladas" : "Caixas", r2 = (n) => unit === "t" ? Math.round(n * 100) / 100 : Math.round(n);
        const vals = (v) => [r2(v[0]), r2(v[1]), r2(Math.max(0, v[0] - v[1])), v[0] ? pct(v[0], v[1]) : ""];
        const hd = ["Vendas (" + uL + ")", "Faturado (" + uL + ")", "Por faturar (" + uL + ")", "% faturado"];
        const sorted = (o) => Object.entries(o).filter(([, v]) => v.d || v.i).sort((a, b) => (b[1].d - b[1].i) - (a[1].d - a[1].i) || b[1].d - a[1].d);
        const wb = XLSX.utils.book_new(), sheet = (name, aoa) => XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), name);
        const where = path.length ? path.map((p) => (p.k === "ch" ? mtChannelLabel(p.val) : p.val)).join(" > ") : restricted ? "Equipa de " + scope.name : "Toda a empresa";
        // 1) Resumo
        const res = [["Cumprimento — " + calc.sm.map(mtMonthLabel).join(" + ") + " — " + where], ["Categoria: " + (cats.length ? cats.join(", ") : "Todas") + " · Canal: " + (chans.length ? chans.map((c) => mtChannelLabel(c === "OUTROS" ? "" : c)).join(", ") : "Todos")], [], ["Canal", "M\u00eas"].concat(hd)];
        Object.keys(calc.resCh).sort().forEach((c) => calc.sm.forEach((m) => calc.resCh[c][m] && res.push([mtChannelLabel(c === "OUTROS" ? "" : c), mtMonthLabel(m)].concat(vals(calc.resCh[c][m])))));
        res.push(["Total", ""].concat(vals(calc.tot)));
        sheet("Resumo", res);
        // 2) current drill-down level, brand, category, product
        const toV = (v) => [v.d, v.i];
        if (nextLevel) sheet(levelTitle.slice(0, 31), [[{ mgr: "Gestor", ch: "Canal", sup: "Supervisor", seller: "Vendedor" }[nextLevel[0]]].concat(hd)].concat(sorted(calc.byLevel).map(([k, v]) => [nextLevel[0] === "ch" ? mtChannelLabel(k) : k].concat(vals(toV(v))))));
        sheet("Por marca", [["Marca"].concat(hd)].concat(sorted(calc.byBrand).map(([k, v]) => [k].concat(vals(toV(v))))));
        sheet("Por categoria", [["Categoria"].concat(hd)].concat(sorted(calc.byCat).map(([k, v]) => [k].concat(vals(toV(v))))));
        sheet("Por produto", [["C\u00f3digo", "Produto", "Categoria", "Marca"].concat(hd)].concat(sorted(calc.byProd).map(([k, v]) => { const it = items[k]; return [k, v.name, (it && it.c) || "", (it && it.b) || prodBrandF[k] || ""].concat(vals(toV(v))); })));
        // 3) detail: month x salesperson x product, every unit (no Kz for supervisors/managers)
        const dh = ["M\u00eas", "Canal", "Supervisor", "Vendedor", "C\u00f3digo", "Produto", "Categoria", "Vendas (cx)", "Faturado (cx)", "Por faturar (cx)", "Vendas (t)", "Faturado (t)"].concat(restricted ? [] : ["Vendas (Kz)", "Faturado (Kz)", "Por faturar (Kz)"]);
        const det = [dh], catSet = new Set(cats);
        calc.sm.forEach((m) => all[m].agg.forEach((r) => {
            const it = items[r[2]];
            if (!calc.sellerOk(r[1]) || (catSet.size && !catSet.has((it && it.c) || "SEM CATEGORIA"))) return;
            det.push([mtMonthLabel(m), mtChannelLabel(chOfF(r[1]) === "OUTROS" ? "" : chOfF(r[1])), fieldOf(r[1], "sup"), r[1] || "(sem vendedor)", r[2], (it && it.d) || r[2], (it && it.c) || "SEM CATEGORIA",
                Math.round(r[3]), Math.round(r[5]), Math.round(Math.max(0, r[3] - r[5])), Math.round(r[7] * 100) / 100, Math.round(r[8] * 100) / 100]
                .concat(restricted ? [] : [Math.round(r[4]), Math.round(r[6]), Math.round(Math.max(0, r[4] - r[6]))]));
        }));
        sheet("Detalhe", det);
        // 4) orders still to invoice
        sheet("Por faturar", [["Encomenda", "Data", "SAP cliente", "Cliente", "Vendedor", "Caixas por faturar"].concat(restricted ? [] : ["Kz por faturar"])].concat(
            calc.pend.slice().sort((a, b) => (a[4] || "").localeCompare(b[4] || "") || (a[2] < b[2] ? -1 : 1)).map((p) => [p[1], p[2].split("-").reverse().join("/"), p[3], p[4], p[5], Math.round(p[6])].concat(restricted ? [] : [p[7]]))));
        XLSX.writeFile(wb, "Cumprimento_" + calc.sm.join("_") + (restricted ? "_" + String(scope.name || "").replace(/[^\w-]+/g, "_") : "") + ".xlsx");
    };
    const pendBy = {};
    calc.pend.forEach((p) => { const o = pendBy[p[3]] || (pendBy[p[3]] = { cust: p[3], name: p[4], seller: p[5], kz: 0, q: 0, n: 0, last: "" }); o.kz += p[7]; o.q += p[6]; o.n++; if (p[2] > o.last) o.last = p[2]; });
    const pendList = Object.values(pendBy).sort((a, b) => restricted ? b.q - a.q : b.kz - a.kz);
    return mtH("div", { className: "p-4 flex flex-col gap-3" },
        !restricted && mtH("div", { className: "flex bg-white border border-stone-200 rounded-xl p-1 gap-1" },
            [["kz", "Valor (Kz)"], ["t", "Toneladas"], ["cx", "Caixas"]].map(([k, l]) => mtH("button", { key: k, onClick: () => setUnit(k), className: `flex-1 py-2 rounded-lg text-sm font-semibold ${unit === k ? "bg-blue-900 text-white" : "text-stone-600"}` }, l))),
        mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3 flex flex-col gap-2" },
            mtH("div", { className: "flex gap-2" },
                mtH(MtMultiSelect, { label: "Mês", values: selMonths, onChange: setSelMonths, required: true, options: idx.map((m) => [m, mtMonthLabel(m)]) }),
                mtH(MtMultiSelect, { label: "Categoria", values: cats, onChange: setCats, allLabel: "Todas", options: calc.catList.map((c) => [c, c]) })),
            calc.chanList.length > 1 && mtH(MtMultiSelect, { label: "Canal", values: chans, onChange: (v) => { setChans(v); setPath([]); setOpenRes([]); }, allLabel: "Todos", options: calc.chanList.map((c) => [c, mtChannelLabel(c === "OUTROS" ? "" : c)]) }),
            mtH("div", { className: "flex items-center justify-between gap-2" },
                mtH("div", { className: "text-[11px] text-stone-400" }, calc.updated ? "Relatório SAP importado em " + new Date(calc.updated).toLocaleString("pt-PT", { dateStyle: "short", timeStyle: "short" }) : ""),
                mtH("button", { onClick: exportAll, className: "shrink-0 text-xs font-semibold text-emerald-700 border border-emerald-600 rounded-lg px-2.5 py-1 active:bg-emerald-50" }, "\u2B07 Exportar Excel"))),
        path.length > 0 && mtH("div", { className: "flex flex-wrap items-center gap-1 text-xs" },
            mtH("button", { onClick: () => setPath([]), className: "px-2 py-1 rounded bg-white border border-stone-200 text-blue-900 font-semibold" }, "Início"),
            path.map((p, i) => mtH(React.Fragment, { key: i },
                mtH("span", { className: "text-stone-400" }, "›"),
                mtH("button", { onClick: () => setPath(path.slice(0, i + 1)), className: `px-2 py-1 rounded border font-semibold ${i === path.length - 1 ? "bg-blue-900 text-white border-blue-900" : "bg-white border-stone-200 text-blue-900"}` }, (p.k === "ch" ? mtChannelLabel(p.val) : p.val) || "(sem nome)")))),
        mtH("div", { className: "bg-stone-900 text-white rounded-2xl p-4" },
            mtH("div", { className: "text-stone-400 text-xs" }, calc.sm.map(mtMonthLabel).join(" + ") + (path.length ? " · " + (path[path.length - 1].k === "ch" ? mtChannelLabel(path[path.length - 1].val) : path[path.length - 1].val) : chans.length ? " · " + (chans.length <= 2 ? chans.map((c) => mtChannelLabel(c === "OUTROS" ? "" : c)).join(" + ") : chans.length + " canais") : restricted ? " · Equipa de " + scope.name : " · Toda a empresa")),
            mtH("div", { className: "flex items-end justify-between gap-2 mt-1" },
                mtH("div", null, mtH("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Faturado / Vendas"), mtH("div", { className: `text-3xl font-bold text-${tone(p0)}-400` }, p0.toLocaleString("pt-PT") + "%"))),
            mtH("div", { className: "grid grid-cols-3 gap-2 mt-3" },
                [["Vendas", calc.tot[0]], ["Faturado", calc.tot[1]], ["Por faturar", Math.max(0, calc.tot[0] - calc.tot[1])]].map(([l, v]) => mtH("div", { key: l, className: "bg-stone-800 rounded-xl p-2" },
                    mtH("div", { className: "text-[9px] text-stone-400 uppercase tracking-wide font-semibold" }, l),
                    mtH("div", { className: "text-[12px] font-bold mt-0.5" }, unit === "kz" ? (v / 1e6).toLocaleString("pt-PT", { maximumFractionDigits: 1 }) + " M Kz" : F(v)))))),
        mtH(ResumoTable, null),
        nextLevel && mtH(List, { title: levelTitle + (nextLevel[0] === "seller" ? "" : " · toque para abrir"), entries: Object.entries(calc.byLevel), label: (k) => (nextLevel[0] === "ch" ? mtChannelLabel(k) : k), onPick: (k) => k !== "(sem vendedor)" && setPath([...path, { k: nextLevel[0], val: k }]) }),
        Object.keys(calc.byBrand).length > 1 && mtH(List, { title: "Por marca", entries: Object.entries(calc.byBrand), label: (k) => k }),
        cats.length !== 1 && mtH(List, { title: "Por categoria · toque para filtrar", entries: Object.entries(calc.byCat), label: (k) => k, onPick: (k) => setCats([k]) }),
        mtH(MtOrderSearch, { months: idx, all, items, sellerOk: restricted ? inScope : null, noKz: restricted }),
        selProd && mtH(MtProductFul, { code: selProd, calc, items, unit, F, noKz: restricted, onClose: () => setSelProd(null) }),
        (() => {
            const pq = mtNorm(prodQ).normalize("NFD").replace(/[\u0300-\u036f]/g, "");
            const words = pq.split(" ").filter(Boolean);
            const ents = Object.entries(calc.byProd).filter(([k, v]) => !words.length || words.every((w) => (mtNorm(v.name).normalize("NFD").replace(/[\u0300-\u036f]/g, "") + " " + mtNorm(k)).includes(w)));
            return mtH(React.Fragment, null,
                mtH("div", { className: "relative" },
                    mtH("input", { type: "search", value: prodQ, onChange: (e) => { setProdQ(e.target.value); setTopN(15); }, placeholder: "Procurar produto (nome ou código)", className: "w-full border border-stone-300 rounded-lg px-3 py-2 text-sm pr-8 bg-white" }),
                    prodQ && mtH("button", { onClick: () => setProdQ(""), className: "absolute right-2 top-1/2 -translate-y-1/2 text-stone-400 text-lg leading-none px-1", "aria-label": "Limpar" }, "\u00D7")),
                words.length && !ents.length ? mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3 text-sm text-stone-400" }, "Nenhum produto encontrado nos meses e filtros escolhidos.") :
                    mtH(List, { title: (words.length ? "Produtos encontrados (" + ents.length + ")" : "Produtos com mais por faturar") + " · toque para ver detalhe", entries: ents, label: (k, v) => v.name, limit: topN, onPick: (k) => { setSelProd(k); setTimeout(() => { try { document.getElementById("mt-prod-ful").scrollIntoView({ behavior: "smooth", block: "start" }); } catch (e) { } }, 60); } }),
                ents.filter(([, v]) => v.d || v.i).length > topN && mtH("button", { onClick: () => setTopN(topN + 30), className: "text-sm text-blue-900 font-semibold py-1" }, "Ver mais produtos"));
        })(),
        mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3" },
            mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-1" }, "Vendas por faturar · por cliente (" + pendList.length + ")"),
            pendList.length === 0 ? mtH("div", { className: "text-sm text-stone-400" }, "Todas as vendas estão faturadas.") :
                pendList.slice(0, topP).map((o) => mtH("div", { key: o.cust, className: "flex justify-between gap-2 py-1.5 border-b border-stone-100 last:border-0" },
                    mtH("div", { className: "min-w-0" },
                        mtH("div", { className: "text-xs font-semibold text-stone-800 leading-snug" }, o.name || o.cust),
                        mtH("div", { className: "text-[10px] text-stone-400" }, "SAP " + o.cust + (o.seller ? " · " + o.seller : "") + " · " + o.n + (o.n === 1 ? " encomenda" : " encomendas") + " · última " + o.last.split("-").reverse().join("/"))),
                    restricted ? mtH("div", { className: "text-right shrink-0 text-xs font-bold text-rose-700" }, mtFmt(o.q) + " cx") :
                    mtH("div", { className: "text-right shrink-0" },
                        mtH("div", { className: "text-xs font-bold text-rose-700" }, mtFmtKz(o.kz)),
                        mtH("div", { className: "text-[10px] text-stone-400" }, mtFmt(o.q) + " cx")))),
            pendList.length > topP && mtH("button", { onClick: () => setTopP(topP + 50), className: "w-full text-sm text-blue-900 font-semibold py-2" }, "Ver mais")));
}
// ======================= RELATÓRIOS › ROTAS DA EQUIPA (Admin) =======================
// Per salesperson: route compliance (planned clients/markets vs visited), working time, km (GPS), orders.
// Per supervisor: checks done, salespeople checked, days without checks. Day / week / month.
const MT_ROUTE_CACHE = {}; // "coll/date_slug" -> doc (past days only; today is always read again)
const MT_TRACK_COLORS = ["#1e3a8a", "#e11d48", "#059669", "#d97706", "#7c3aed", "#0891b2", "#be185d", "#4d7c0f", "#b45309", "#334155", "#dc2626", "#2563eb"];
function MtTeamMap({ tracks }) {
    const ref = useRef(null), mapRef = useRef(null);
    const [libTick, setLibTick] = useState(0);
    useEffect(() => {
        if (!ref.current) return;
        if (typeof L === "undefined") { needLib("leaflet").then(() => setLibTick((t) => t + 1)).catch(() => { }); return; }
        if (mapRef.current) { mapRef.current.remove(); mapRef.current = null; }
        const all = [].concat(...tracks.map((t) => t.points.map((p) => [p.lat, p.lng])));
        if (!all.length) return;
        const map = L.map(ref.current, { zoomControl: true });
        L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png", { attribution: "&copy; OpenStreetMap contributors", maxZoom: 19 }).addTo(map);
        const esc = (v) => String(v == null ? "" : v).replace(/[&<>"']/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[ch]));
        tracks.forEach((t) => {
            if (!t.points.length) return;
            L.polyline(t.points.map((p) => [p.lat, p.lng]), { color: t.color, weight: 3, opacity: 0.8 }).addTo(map);
            t.points.forEach((p, i) => L.circleMarker([p.lat, p.lng], { radius: 5, color: "#fff", weight: 1.5, fillColor: t.color, fillOpacity: 1 }).addTo(map)
                .bindPopup("<b>" + esc(t.name) + "</b><br/>" + (i + 1) + ". " + esc(p.label) + "<br/>" + esc(p.market) + (p.time ? " · " + esc(p.time) : "")));
        });
        if (all.length === 1) map.setView(all[0], 15); else map.fitBounds(L.latLngBounds(all), { padding: [25, 25] });
        mapRef.current = map;
        return () => { map.remove(); mapRef.current = null; };
    }, [tracks, libTick]);
    if (!tracks.some((t) => t.points.length)) return mtH("div", { className: "bg-stone-100 rounded-xl p-8 text-center text-stone-400 text-sm" }, "Sem visitas com localização neste dia.");
    return mtH("div", { ref, style: { height: "420px", width: "100%", borderRadius: "12px", position: "relative", isolation: "isolate", zIndex: 0 } });
}
function MtRouteReport({ clients, roster, weekLabel, onMap }) {
    const today = todayISO();
    const [mode, setMode] = useState("d"); // d = dia, w = semana, m = mês
    const [anchor, setAnchor] = useState(today);
    const [team, setTeam] = useState(""); // "" = all supervisors
    const [docs, setDocs] = useState(null);
    const [prog, setProg] = useState(0);
    const [openP, setOpenP] = useState([]);
    const [showMap, setShowMap] = useState(false);
    const sups = Object.keys(roster || {}).sort();
    // period dates (Mon-Sat, never after today)
    const period = useMemo(() => {
        const d = new Date(anchor + "T00:00:00");
        let from, to;
        if (mode === "d") { from = to = new Date(d); }
        else if (mode === "w") { from = new Date(d); from.setDate(d.getDate() - ((d.getDay() + 6) % 7)); to = new Date(from); to.setDate(from.getDate() + 5); }
        else { from = new Date(d.getFullYear(), d.getMonth(), 1); to = new Date(d.getFullYear(), d.getMonth() + 1, 0); }
        const out = [];
        for (const x = new Date(from); x <= to; x.setDate(x.getDate() + 1)) { const iso = localDateISO(x); if (iso <= today && (mode === "d" || x.getDay() !== 0)) out.push(iso); }
        return { dates: out, from: localDateISO(from), to: localDateISO(to) };
    }, [mode, anchor, today]);
    const move = (n) => { const d = new Date(anchor + "T00:00:00"); if (mode === "d") { d.setDate(d.getDate() + n); if (d.getDay() === 0) d.setDate(d.getDate() + n); } else if (mode === "w") d.setDate(d.getDate() + 7 * n); else d.setMonth(d.getMonth() + n, 1); const iso = localDateISO(d); setAnchor(iso > today ? today : iso); setOpenP([]); };
    const people = useMemo(() => {
        const out = [];
        sups.filter((s) => !team || s === team).forEach((s) => { out.push({ kind: "sup", name: s, slug: slugify(s), sup: s }); (roster[s] || []).forEach((r) => out.push({ kind: "rep", name: r.name, slug: r.slug, sup: s })); });
        return out;
    }, [roster, team]);
    useEffect(() => {
        let dead = false;
        setDocs(null); setProg(0);
        const paths = [];
        people.forEach((p) => period.dates.forEach((d) => paths.push((p.kind === "sup" ? "sup_visits/" : "visits/") + d + "_" + p.slug)));
        let done = 0;
        Promise.all(paths.map((path) => {
            const isToday = path.indexOf("/" + today + "_") > 0;
            if (!isToday && path in MT_ROUTE_CACHE) { done++; return Promise.resolve([path, MT_ROUTE_CACHE[path]]); }
            return fsGetDoc(path).catch(() => null).then((d) => { if (!isToday) MT_ROUTE_CACHE[path] = d || null; done++; if (!dead && done % 25 === 0) setProg(Math.round(done / paths.length * 100)); return [path, d || null]; });
        })).then((res) => { if (!dead) { const o = {}; res.forEach(([p, d]) => { o[p] = d; }); setDocs(o); } });
        return () => { dead = true; };
    }, [people, period, today]);
    // week label (Week A / B) of a date: the current week has weekLabel, then it alternates
    const wlOf = (iso) => {
        const mon = (s) => { const d = new Date(s + "T00:00:00"); d.setDate(d.getDate() - ((d.getDay() + 6) % 7)); return d; };
        const n = Math.round((mon(today) - mon(iso)) / (7 * 864e5));
        return n % 2 === 0 ? weekLabel : (weekLabel === "Week A" ? "Week B" : "Week A");
    };
    const DAYS_EN = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
    const byId = useMemo(() => { const m = {}; (clients || []).forEach((c) => { m[c.id] = c; }); return m; }, [clients]);
    const calc = useMemo(() => {
        if (!docs) return null;
        const avg = (a) => (a.length ? a.reduce((x, y) => x + y, 0) / a.length : null);
        const minsOf = (ts) => { const d = new Date(ts); return d.getHours() * 60 + d.getMinutes(); };
        const dayStats = (p, date) => {
            const doc = docs[(p.kind === "sup" ? "sup_visits/" : "visits/") + date + "_" + p.slug];
            const ent = Object.entries((doc && doc.entries) || {});
            const vis = ent.filter(([, r]) => (r.status || "visited") === "visited"), skp = ent.filter(([, r]) => r.status === "skipped");
            const ts = vis.map(([, r]) => r.timestamp).filter(Boolean).sort();
            const pts = vis.filter(([, r]) => r.gps && r.timestamp).sort((a, b) => a[1].timestamp.localeCompare(b[1].timestamp)).map(([id, r]) => ({ lat: r.gps.lat, lng: r.gps.lng, label: (byId[id] && byId[id].name) || id, market: (byId[id] && byId[id].market) || "", time: formatTimeLocal(r.timestamp) }));
            const durs = vis.map(([, r]) => r.durationMinutes).filter((x) => x != null && x > 0 && x < 300);
            const s = { date, n: vis.length, skipped: skp.length, km: pts.length > 1 ? totalRouteDistanceKm(pts) : 0, pts, first: ts[0] || null, last: ts[ts.length - 1] || null, durs, orders: vis.filter(([, r]) => r.order === "Sim" || r.orderTotal > 0).length, mkts: [...new Set(vis.map(([id]) => (byId[id] && byId[id].market) || "").filter(Boolean))] };
            if (p.kind === "rep") {
                const dn = DAYS_EN[new Date(date + "T00:00:00").getDay()];
                const plan = mtRepDayClients(clients, p.name, dn, wlOf(date), null, null), pset = new Set(plan.map((c) => c.id));
                s.planned = plan.length; s.planMkts = [...new Set(plan.map((c) => c.market))];
                s.onPlan = vis.filter(([id]) => pset.has(id)).length; s.off = vis.length - s.onPlan;
                s.skipPlan = skp.filter(([id]) => pset.has(id)).length;
                s.rightMkt = s.planMkts.length ? s.mkts.some((m) => s.planMkts.includes(m)) : null;
            } else {
                const teamNames = new Set((roster[p.sup] || []).map((r) => r.name));
                s.checked = [...new Set(vis.map(([id]) => byId[id] && byId[id].salesperson).filter((n) => n && teamNames.has(n)))];
            }
            return s;
        };
        const rows = people.map((p) => {
            const days = period.dates.map((d) => dayStats(p, d));
            const active = days.filter((d) => d.n + d.skipped > 0);
            const hrs = active.filter((d) => d.first && d.last && d.last > d.first).map((d) => (new Date(d.last) - new Date(d.first)) / 36e5);
            const o = { p, days, active: active.length, n: 0, skipped: 0, km: 0, orders: 0, durs: [], start: avg(active.filter((d) => d.first).map((d) => minsOf(d.first))), end: avg(active.filter((d) => d.last).map((d) => minsOf(d.last))), hours: avg(hrs) };
            days.forEach((d) => { o.n += d.n; o.skipped += d.skipped; o.km += d.km; o.orders += d.orders; o.durs.push(...d.durs); });
            o.minPer = avg(o.durs);
            if (p.kind === "rep") {
                o.planDays = days.filter((d) => d.planned > 0).length;
                o.missed = days.filter((d) => d.planned > 0 && d.n + d.skipped === 0 && d.date < today).length;
                o.planned = days.reduce((a, d) => a + (d.n + d.skipped > 0 || d.date < today ? d.planned : 0), 0);
                o.onPlan = days.reduce((a, d) => a + d.onPlan, 0); o.off = days.reduce((a, d) => a + d.off, 0);
                o.wrongMkt = days.filter((d) => d.rightMkt === false && d.n > 0).length;
                o.cov = o.planned ? o.onPlan / o.planned * 100 : null;
            } else {
                o.workDays = days.filter((d) => d.date < today || d.n > 0).length;
                o.noCheck = days.filter((d) => d.n === 0 && d.date < today).length;
                const ch = new Set(); days.forEach((d) => d.checked.forEach((n) => ch.add(n)));
                o.teamN = (roster[p.sup] || []).length; o.checked = [...ch]; o.unchecked = (roster[p.sup] || []).map((r) => r.name).filter((n) => !ch.has(n));
            }
            return o;
        });
        return { reps: rows.filter((r) => r.p.kind === "rep"), sups: rows.filter((r) => r.p.kind === "sup") };
    }, [docs, people, period, clients, byId, weekLabel]);
    const hm = (m) => (m == null ? "—" : String(Math.floor(m / 60)).padStart(2, "0") + ":" + String(Math.round(m % 60)).padStart(2, "0"));
    const tOf = (ts) => (ts ? formatTimeLocal(ts) : "—");
    const h1 = (h) => (h == null ? "—" : h.toLocaleString("pt-PT", { maximumFractionDigits: 1 }) + " h");
    const km = (k) => (k ? Math.round(k).toLocaleString("pt-PT") : "—");
    const pcS = (p) => (p == null ? "—" : Math.round(p) + "%");
    const tone = (p) => (p == null ? "text-stone-400" : p >= 90 ? "text-emerald-600" : p >= 70 ? "text-amber-600" : "text-rose-600");
    const single = period.dates.length === 1;
    const td = "px-2 py-1.5 text-right whitespace-nowrap";
    const first = "sticky left-0 z-[1] px-2 py-1.5 text-left whitespace-nowrap max-w-[150px] truncate shadow-[3px_0_4px_-3px_rgba(0,0,0,0.25)]";
    const toggle = (k) => setOpenP(openP.includes(k) ? openP.filter((x) => x !== k) : [...openP, k]);
    const dayLbl = (iso) => { const d = new Date(iso + "T00:00:00"); return ["Dom", "Seg", "Ter", "Qua", "Qui", "Sex", "Sáb"][d.getDay()] + " " + iso.slice(8, 10) + "/" + iso.slice(5, 7); };
    const periodLbl = mode === "d" ? formatDatePT(anchor) : mode === "w" ? "Semana " + formatDatePT(period.from) + " a " + formatDatePT(period.to) : MT_MESES[+anchor.slice(5, 7) - 1] + " " + anchor.slice(0, 4);
    const table = (heads, body) => mtH("div", { "data-hscroll": "1", className: "overflow-x-auto overflow-y-hidden", style: { overflowX: "auto", overflowY: "hidden", overscrollBehaviorX: "none", WebkitOverflowScrolling: "touch" } },
        mtH("table", { className: "w-full text-[11px] border-separate", style: { borderSpacing: 0 } },
            mtH("thead", null, mtH("tr", { className: "bg-blue-900 text-white" }, heads.map((h, i) => mtH("th", { key: i, className: (i ? td : first + " bg-blue-900") + " font-semibold" }, h)))),
            mtH("tbody", null, ...body)));
    const card = (title, sub, content) => mtH("div", { className: "bg-white border border-stone-200 rounded-xl overflow-hidden" },
        mtH("div", { className: "px-3 pt-3 pb-2" }, mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide" }, title), sub && mtH("div", { className: "text-[10px] text-stone-400 mt-0.5" }, sub)), content);
    const repCells = (o, cls, day) => [
        mtH("td", { key: "a", className: td + " " + cls }, day ? (day.planMkts && day.planMkts.length ? day.planMkts.join(" / ") : "—") : o.active + (o.planDays ? "/" + o.planDays : "")),
        mtH("td", { key: "b", className: td + " " + cls }, (day ? day.planned : o.planned) || "—"),
        mtH("td", { key: "c", className: td + " " + cls }, day ? day.onPlan : o.onPlan),
        mtH("td", { key: "d", className: td + " font-bold " + cls + " " + tone(day ? (day.planned ? day.onPlan / day.planned * 100 : null) : o.cov) }, pcS(day ? (day.planned ? day.onPlan / day.planned * 100 : null) : o.cov)),
        mtH("td", { key: "e", className: td + " " + cls + ((day ? day.off : o.off) ? " text-amber-700" : "") }, (day ? day.off : o.off) || "—"),
        mtH("td", { key: "f", className: td + " " + cls }, (day ? day.skipped : o.skipped) || "—"),
        mtH("td", { key: "g", className: td + " " + cls }, day ? tOf(day.first) : hm(o.start)),
        mtH("td", { key: "h", className: td + " " + cls }, day ? tOf(day.last) : hm(o.end)),
        mtH("td", { key: "i", className: td + " " + cls }, h1(day ? (day.first && day.last && day.last > day.first ? (new Date(day.last) - new Date(day.first)) / 36e5 : null) : o.hours)),
        mtH("td", { key: "j", className: td + " " + cls }, (() => { const a = day ? day.durs : o.durs; return a.length ? Math.round(a.reduce((x, y) => x + y, 0) / a.length) + " min" : "—"; })()),
        mtH("td", { key: "k", className: td + " " + cls }, km(day ? day.km : o.km)),
        mtH("td", { key: "l", className: td + " " + cls }, (day ? day.orders : o.orders) || "—"),
        mtH("td", { key: "m", className: td + " " + cls + (day && day.rightMkt === false && day.n > 0 ? " text-rose-600 font-semibold" : day && day.n + day.skipped === 0 && day.planned > 0 && day.date < today ? " text-rose-600 font-semibold" : "") },
            day ? (day.n + day.skipped === 0 ? (day.planned > 0 && day.date < today ? "sem registo" : "") : day.rightMkt === false ? "mercado errado" : day.mkts.join(" / ")) : [o.missed ? o.missed + " dia(s) sem registo" : "", o.wrongMkt ? o.wrongMkt + " mercado errado" : ""].filter(Boolean).join(" · ") || "—")];
    const repBody = [];
    if (calc) {
        let lastSup = null;
        calc.reps.slice().sort((a, b) => a.p.sup.localeCompare(b.p.sup) || (b.cov || 0) - (a.cov || 0)).forEach((o) => {
            if (!team && o.p.sup !== lastSup) { lastSup = o.p.sup; repBody.push(mtH("tr", { key: "s_" + o.p.sup }, mtH("td", { colSpan: 14, className: "px-2 py-1 bg-stone-100 text-[10px] font-bold text-stone-500 uppercase tracking-wide border-t border-stone-200" }, "Equipa " + o.p.sup))); }
            const k = "r" + o.p.slug, isOpen = !single && openP.includes(k);
            repBody.push(mtH("tr", { key: k, onClick: single ? (() => onMap && onMap({ kind: "visits", slug: o.p.slug, name: o.p.name, back: "admin-reports" }, period.dates[0])) : () => toggle(k), className: "cursor-pointer font-semibold text-stone-900" },
                mtH("td", { className: first + " bg-white border-t border-stone-200" }, mtH("span", { className: "text-blue-600" }, single ? "🗺️ " : isOpen ? "▾ " : "▸ "), o.p.name), ...repCells(o, "bg-white border-t border-stone-200", single ? o.days[0] : null)));
            if (isOpen) o.days.forEach((d) => repBody.push(mtH("tr", { key: k + d.date, onClick: () => onMap && onMap({ kind: "visits", slug: o.p.slug, name: o.p.name, back: "admin-reports" }, d.date), className: "cursor-pointer text-stone-600" },
                mtH("td", { className: first + " bg-slate-50 pl-5" }, "🗺️ " + dayLbl(d.date)), ...repCells(o, "bg-slate-50", d))));
        });
    }
    const supBody = [];
    if (calc) calc.sups.forEach((o) => {
        const k = "s" + o.p.slug, isOpen = openP.includes(k);
        const cells = (d, cls) => [
            mtH("td", { key: "a", className: td + " " + cls }, d ? (d.n ? "✔" : d.date < today ? "✖" : "") : (o.workDays - o.noCheck) + "/" + o.workDays),
            mtH("td", { key: "b", className: td + " " + cls }, (d ? d.n : o.n) || "—"),
            mtH("td", { key: "c", className: td + " font-bold " + cls + " " + (d ? "" : tone(o.teamN ? o.checked.length / o.teamN * 100 : null)) }, d ? (d.checked.length ? d.checked.length : "—") : o.checked.length + "/" + o.teamN),
            mtH("td", { key: "d", className: td + " " + cls }, d ? tOf(d.first) : hm(o.start)),
            mtH("td", { key: "e", className: td + " " + cls }, d ? tOf(d.last) : hm(o.end)),
            mtH("td", { key: "f", className: td + " " + cls }, h1(d ? (d.first && d.last && d.last > d.first ? (new Date(d.last) - new Date(d.first)) / 36e5 : null) : o.hours)),
            mtH("td", { key: "g", className: td + " " + cls }, km(d ? d.km : o.km)),
            mtH("td", { key: "h", className: td + " " + cls }, (d ? d.orders : o.orders) || "—"),
            mtH("td", { key: "i", className: td + " " + cls + (!d && o.noCheck ? " text-rose-600 font-semibold" : "") }, d ? d.checked.join(", ") : (o.noCheck ? o.noCheck + " dia(s) sem verificação" : "—"))];
        supBody.push(mtH("tr", { key: k, onClick: () => toggle(k), className: "cursor-pointer font-semibold text-stone-900" },
            mtH("td", { className: first + " bg-white border-t border-stone-200" }, mtH("span", { className: "text-blue-600" }, isOpen ? "▾ " : "▸ "), o.p.name), ...cells(null, "bg-white border-t border-stone-200")));
        if (isOpen) {
            if (o.unchecked.length) supBody.push(mtH("tr", { key: k + "_u" }, mtH("td", { colSpan: 10, className: "px-3 py-1.5 bg-rose-50 text-[10.5px] text-rose-800 whitespace-normal" }, "Não verificados no período: " + o.unchecked.join(", "))));
            o.days.forEach((d) => supBody.push(mtH("tr", { key: k + d.date, onClick: () => onMap && onMap({ kind: "sup_visits", slug: o.p.slug, name: o.p.name, back: "admin-reports" }, d.date), className: "cursor-pointer text-stone-600" },
                mtH("td", { className: first + " bg-slate-50 pl-5" }, "🗺️ " + dayLbl(d.date)), ...cells(d, "bg-slate-50"))));
        }
    });
    const exportX = () => { if (!window.XLSX) { needLib("xlsx").then(() => exportX()).catch(libFail); return; }
        if (!calc) return;
        const t = (ts) => (ts ? formatTimeLocal(ts) : ""), hh = (d) => (d.first && d.last && d.last > d.first ? Math.round((new Date(d.last) - new Date(d.first)) / 36e5 * 10) / 10 : "");
        const a1 = [["Equipa", "Vendedor", "Data", "Mercado planeado", "Clientes planeados", "Visitados da rota", "Cobertura %", "Fora da rota", "Não visitados", "Início", "Fim", "Horas", "Min/visita", "Km", "Pedidos", "Mercados visitados", "Nota"]];
        calc.reps.forEach((o) => o.days.forEach((d) => a1.push([o.p.sup, o.p.name, formatDatePT(d.date), (d.planMkts || []).join(" / "), d.planned, d.onPlan, d.planned ? Math.round(d.onPlan / d.planned * 100) : "", d.off, d.skipped, t(d.first), t(d.last), hh(d), d.durs.length ? Math.round(d.durs.reduce((x, y) => x + y, 0) / d.durs.length) : "", Math.round(d.km * 10) / 10, d.orders, d.mkts.join(" / "), d.n + d.skipped === 0 ? (d.planned > 0 && d.date < today ? "Sem registo" : "") : d.rightMkt === false ? "Mercado errado" : ""])));
        const a2 = [["Supervisor", "Data", "Visitas", "Vendedores verificados", "Início", "Fim", "Horas", "Km", "Pedidos"]];
        calc.sups.forEach((o) => o.days.forEach((d) => a2.push([o.p.name, formatDatePT(d.date), d.n, d.checked.join(", "), t(d.first), t(d.last), hh(d), Math.round(d.km * 10) / 10, d.orders])));
        const a3 = [["Supervisor", "Dias com verificação", "Dias úteis", "Visitas", "Vendedores verificados", "Vendedores na equipa", "Não verificados"]];
        calc.sups.forEach((o) => a3.push([o.p.name, o.workDays - o.noCheck, o.workDays, o.n, o.checked.length, o.teamN, o.unchecked.join(", ")]));
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(a1), "Vendedores");
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(a2), "Supervisores por dia");
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(a3), "Supervisores resumo");
        XLSX.writeFile(wb, "Rotas_" + period.from + "_" + period.to + ".xlsx");
    };
    const tot = calc && (() => { const r = calc.reps, pl = r.reduce((a, o) => a + o.planned, 0), on = r.reduce((a, o) => a + o.onPlan, 0); return { pl, on, cov: pl ? on / pl * 100 : null, off: r.reduce((a, o) => a + o.off, 0), km: r.reduce((a, o) => a + o.km, 0), missed: r.reduce((a, o) => a + o.missed, 0), noCheck: calc.sups.reduce((a, o) => a + o.noCheck, 0), supN: calc.sups.reduce((a, o) => a + o.n, 0) }; })();
    const tracks = calc && single ? calc.reps.map((o, i) => ({ name: o.p.name, color: MT_TRACK_COLORS[i % MT_TRACK_COLORS.length], points: o.days[0].pts })).concat(calc.sups.map((o) => ({ name: o.p.name + " (sup.)", color: "#000000", points: o.days[0].pts }))).filter((t) => t.points.length) : [];
    return mtH("div", { className: "p-4 flex flex-col gap-3" },
        mtH("div", { className: "flex bg-white border border-stone-200 rounded-xl p-1 gap-1" },
            [["d", "Dia"], ["w", "Semana"], ["m", "Mês"]].map(([k, l]) => mtH("button", { key: k, onClick: () => { setMode(k); setOpenP([]); setShowMap(false); }, className: `flex-1 py-2 rounded-lg text-sm font-semibold ${mode === k ? "bg-blue-900 text-white" : "text-stone-600"}` }, l))),
        mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3 flex flex-col gap-2" },
            mtH("div", { className: "flex items-center gap-2" },
                mtH("button", { onClick: () => move(-1), className: "px-3 py-1.5 rounded-lg border border-stone-300 text-sm font-bold text-stone-600 active:bg-stone-100" }, "◀"),
                mtH("div", { className: "flex-1 text-center text-sm font-semibold text-stone-800" }, periodLbl),
                mtH("button", { onClick: () => move(1), disabled: period.to >= today, className: "px-3 py-1.5 rounded-lg border border-stone-300 text-sm font-bold text-stone-600 active:bg-stone-100 disabled:opacity-50" }, "▶")),
            mtH("input", { type: "date", value: anchor, max: today, onChange: (e) => { if (e.target.value) { setAnchor(e.target.value); setOpenP([]); } }, className: "w-full border border-stone-300 rounded-lg p-2 text-sm bg-white" }),
            mtH("select", { value: team, onChange: (e) => { setTeam(e.target.value); setOpenP([]); }, className: "w-full border border-stone-300 rounded-lg p-2 text-sm bg-white" },
                mtH("option", { value: "" }, "Todas as equipas"), sups.map((s) => mtH("option", { key: s, value: s }, "Equipa " + s)))),
        !calc ? mtH("div", { className: "p-6 text-center text-stone-400 text-sm" }, "A carregar visitas" + (prog ? "... " + prog + "%" : "...")) : mtH(React.Fragment, null,
            mtH("div", { className: "bg-stone-900 text-white rounded-2xl p-4" },
                mtH("div", { className: "text-stone-400 text-xs" }, periodLbl + " · " + (team ? "Equipa " + team : "Todas as equipas")),
                mtH("div", { className: "grid grid-cols-3 gap-2 mt-2" },
                    [["Cobertura da rota", pcS(tot.cov), tot.cov == null ? "text-stone-300" : tot.cov >= 90 ? "text-emerald-400" : tot.cov >= 70 ? "text-amber-400" : "text-rose-400", tot.on + " de " + tot.pl + " clientes"],
                        ["Fora da rota", String(tot.off), "text-amber-400", "visitas"],
                        ["Km percorridos", km(tot.km), "text-white", "vendedores (GPS)"],
                        ["Dias sem registo", String(tot.missed), tot.missed ? "text-rose-400" : "text-emerald-400", "vendedores"],
                        ["Verificações", String(tot.supN), "text-white", "visitas de supervisores"],
                        ["Dias sem verificação", String(tot.noCheck), tot.noCheck ? "text-rose-400" : "text-emerald-400", "supervisores"]].map(([l, v, c, s]) => mtH("div", { key: l, className: "bg-stone-800 rounded-xl p-2" },
                        mtH("div", { className: "text-[9px] text-stone-400 uppercase tracking-wide font-semibold leading-tight" }, l),
                        mtH("div", { className: "text-lg font-bold " + c }, v),
                        mtH("div", { className: "text-[10px] text-stone-400 leading-tight" }, s))))),
            mtH("div", { className: "flex gap-2" },
                single && mtH("button", { onClick: () => setShowMap(!showMap), className: "flex-1 text-sm font-semibold rounded-lg py-2 border " + (showMap ? "bg-blue-900 text-white border-blue-900" : "bg-white text-blue-900 border-blue-900") }, "🗺️ Mapa da equipa"),
                mtH("button", { onClick: exportX, className: "flex-1 text-sm font-semibold text-emerald-700 border border-emerald-600 rounded-lg py-2 bg-white active:bg-emerald-50" }, "⬇ Excel")),
            single && showMap && mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-2 flex flex-col gap-2" },
                mtH(MtTeamMap, { tracks }),
                mtH("div", { className: "flex flex-wrap gap-x-3 gap-y-0.5 px-1" }, tracks.map((t) => mtH("span", { key: t.name, className: "text-[10.5px] text-stone-600" }, mtH("span", { style: { color: t.color } }, "● "), t.name + " · " + km(totalRouteDistanceKm(t.points)) + " km")))),
            card("Vendedores", single ? "Toque num vendedor para ver o mapa da rota." : "Toque num vendedor para ver os dias; toque num dia para ver o mapa.",
                table(["Vendedor", single ? "Mercado planeado" : "Dias ativos", "Planeados", "Visitados", "Cobertura", "Fora rota", "Não visit.", single ? "Início" : "Início méd.", single ? "Fim" : "Fim méd.", single ? "Horas" : "Horas/dia", "Min/visita", "Km", "Pedidos", "Notas"], repBody)),
            card("Supervisores", "Verificações = visitas dos supervisores aos clientes da equipa. Toque para ver os dias e quem não foi verificado.",
                table(["Supervisor", "Dias c/ verif.", "Visitas", "Vendedores verif.", single ? "Início" : "Início méd.", single ? "Fim" : "Fim méd.", single ? "Horas" : "Horas/dia", "Km", "Pedidos", single ? "Vendedores verificados" : "Notas"], supBody)),
            mtH("div", { className: "text-[10px] text-stone-400 px-1 leading-snug" },
                "Cobertura = clientes da rota do dia visitados / clientes planeados. Fora da rota = visitas a clientes que não eram desse dia. Horas = da primeira à última visita. Km = distância em linha reta entre visitas com GPS (a real é maior). Semana A/B dos dias passados calculada a partir da semana atual (" + weekLabel + ").")));
}
// ======================= META vs ENCOMENDADO vs FATURADO (Admin / Direção) =======================
// Shows whether a gap to the target comes from sales (not ordered) or from fulfilment (ordered but not invoiced).
// Meta = metas_targets (forecast split per salesperson, boxes); Encomendado / Faturado = Sales Fulfilment (ful-YYYY-MM).
// Boxes and tons only (the targets have no Kz).
function MtMetaVsFul() {
    const [months, setMonths] = useState(null); // all months with a target or fulfilment
    const [tg, setTg] = useState({}); // month -> target rows
    const [fc, setFc] = useState({}); // month -> forecast total boxes
    const [ful, setFul] = useState({}); // month -> { agg, updated }
    const [items, setItems] = useState({});
    const [team, setTeam] = useState({});
    const [prodBrand, setProdBrand] = useState({});
    const [err, setErr] = useState(null);
    const [selMonths, setSelMonths] = useState([]);
    const [chans, setChans] = useState([]);
    const [cats, setCats] = useState([]);
    const [brands, setBrands] = useState([]);
    const [unit, setUnit] = useState("cx");
    const [view, setView] = useState("eq"); // "eq" = canal > supervisor > vendedor, "cat" = categoria > subcategoria > produto
    const [openR, setOpenR] = useState([]);
    useEffect(() => {
        let dead = false;
        (async () => {
            try {
                const [ix, fi, it, tm] = await Promise.all([mtIndex(true), mtGet("metas_sales/ful-index", true), mtItems(true), mtTeam(true)]);
                const tMs = (ix.targetMonths || []).slice(), fMs = ((fi && fi.rows) || []).slice();
                const ms = [...new Set(tMs.concat(fMs))].sort();
                const [tds, fds, fcs] = await Promise.all([
                    Promise.all(tMs.map((m) => mtGet("metas_targets/" + m, true))),
                    Promise.all(fMs.map((m) => mtGet("metas_sales/ful-" + m, true))),
                    Promise.all(tMs.map((m) => mtGet("metas_forecast/" + m, false).catch(() => null)))]);
                if (dead) return;
                const T = {}, F = {}, FC = {};
                tMs.forEach((m, k) => { T[m] = (tds[k] && tds[k].rows) || []; FC[m] = ((fcs[k] && fcs[k].rows) || []).reduce((a, r) => a + (r[1] > 0 ? r[1] : 0), 0); });
                fMs.forEach((m, k) => { const rs = (fds[k] && fds[k].rows) || []; F[m] = { agg: rs.filter((r) => r[0] === "A"), updated: fds[k] && fds[k].updated }; });
                setTg(T); setFul(F); setFc(FC); setItems(it); setTeam(tm); setMonths(ms);
                // default: the latest month that has a target
                const last = tMs.sort().slice(-1)[0] || ms.slice(-1)[0];
                setSelMonths(last ? [last] : []);
                try {
                    const pc = await fsGetDoc("products/current"), pb = {};
                    ((pc && pc.data) || []).forEach((p) => { const c = mtCode(p.code), b = mtNorm(p.brand); if (c && b) pb[c] = b; });
                    if (!dead) setProdBrand(pb);
                } catch (e) { }
            } catch (e) { if (!dead) setErr(String(e.message || e)); }
        })();
        return () => { dead = true; };
    }, []);
    const chOf = (s) => (team[s] && team[s].ch) || "OUTROS";
    const supOf = (s) => (team[s] && team[s].sup) || "";
    const brandOf = (code) => (items[code] && items[code].b) || prodBrand[code] || "SEM MARCA";
    const catOf = (code) => (items[code] && items[code].c) || "SEM CATEGORIA";
    const calc = useMemo(() => {
        if (!months || !selMonths.length) return null;
        const sm = selMonths.slice().sort();
        const okS = (s) => !chans.length || chans.includes(chOf(s));
        const okI = (code) => (!cats.length || cats.includes(catOf(code))) && (!brands.length || brands.includes(brandOf(code)));
        const tons = (code, q) => { const it = items[code]; return it && it.w > 0 ? (q * it.w) / 1000 : 0; };
        const SEP = "\u0001";
        // key -> [meta, encomendado, faturado]
        const T = {}, tot = [0, 0, 0];
        const keysOf = (s, code) => {
            if (view === "eq") { const c = chOf(s), su = supOf(s) || "(sem supervisor)"; return [c, c + SEP + su, c + SEP + su + SEP + (s || "(sem vendedor)")]; }
            const it = items[code] || {}, c = catOf(code), sb = c + SEP + (it.s || "SEM SUBCATEGORIA"); return [c, sb, sb + SEP + code];
        };
        const add = (s, code, i, v) => { if (!v) return; keysOf(s, code).forEach((k) => { const x = T[k] || (T[k] = [0, 0, 0]); x[i] += v; }); tot[i] += v; };
        sm.forEach((m) => {
            (tg[m] || []).forEach(([s, code, q]) => { if (!okS(s) || !okI(code)) return; add(s, code, 0, unit === "cx" ? q : tons(code, q)); });
            ((ful[m] && ful[m].agg) || []).forEach((r) => {
                if (!okS(r[1]) || !okI(r[2])) return;
                add(r[1], r[2], 1, unit === "cx" ? r[3] : (r[7] || tons(r[2], r[3])));
                add(r[1], r[2], 2, unit === "cx" ? r[5] : (r[8] || tons(r[2], r[5])));
            });
        });
        const allRows = [].concat(...Object.values(ful).map((o) => o.agg));
        const chanList = [...new Set(allRows.map((r) => chOf(r[1])).concat(...Object.values(tg).map((rs) => rs.map((r) => chOf(r[0])))))].sort();
        const catList = [...new Set(Object.values(items).map((i) => i.c).filter(Boolean))].sort();
        const brandList = [...new Set(allRows.map((r) => brandOf(r[2])))].sort((a, b) => (a === "SEM MARCA") - (b === "SEM MARCA") || a.localeCompare(b));
        const noTarget = sm.filter((m) => !tg[m]), noFul = sm.filter((m) => !ful[m]);
        const fcTot = (chans.length || cats.length || brands.length) ? null : sm.reduce((a, m) => a + (fc[m] || 0), 0);
        const ups = sm.map((m) => ful[m] && ful[m].updated).filter(Boolean).sort();
        return { sm, T, tot, chanList, catList, brandList, noTarget, noFul, fcTot, updated: ups[ups.length - 1], SEP };
    }, [months, tg, ful, fc, items, team, prodBrand, selMonths, chans, cats, brands, unit, view]);
    if (err) return mtH("div", { className: "p-4" }, mtH("div", { className: "bg-rose-50 border border-rose-200 text-rose-800 text-sm rounded-lg p-3" }, err));
    if (!months) return mtH("div", { className: "p-6 text-center text-stone-400 text-sm" }, "A carregar...");
    if (!months.length) return mtH("div", { className: "p-4" }, mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-4 text-sm text-stone-500 text-center" }, "Ainda não há metas nem relatório de cumprimento importados."));
    if (!calc) return mtH("div", { className: "p-6 text-center text-stone-400 text-sm" }, "Escolha um mês.");
    const F = unit === "cx" ? (n) => mtFmt(n) + " cx" : (n) => mtFmtT(n) + " t";
    const num = (n) => !n ? "" : unit === "cx" ? mtFmt(n) : n.toLocaleString("pt-PT", { minimumFractionDigits: 1, maximumFractionDigits: 1 });
    const pc = (a, b) => (b > 0 ? Math.round((a / b) * 1000) / 10 : null);
    const pcS = (p) => (p == null ? "—" : p.toLocaleString("pt-PT") + "%");
    const toneT = (p) => (p == null ? "stone" : p >= 100 ? "emerald" : p >= 85 ? "amber" : "rose"); // vs meta
    const toneF = (p) => (p == null ? "stone" : p >= 98 ? "emerald" : p >= 90 ? "amber" : "rose"); // faturado / encomendado
    // month in progress: project orders and invoices to the end of the month (pace so far)
    const curM = mtThisMonth(), curOnly = calc.sm.length === 1 && calc.sm[0] === curM;
    const dim = (() => { const [y, m] = curM.split("-").map(Number); return new Date(y, m, 0).getDate(); })();
    const dom = (() => { const d = calc.updated ? new Date(calc.updated) : null; return d && localDateISO(d).slice(0, 7) === curM ? Math.max(1, d.getDate()) : new Date().getDate(); })();
    const projF = curOnly ? dim / dom : 1;
    const [M, E, I] = calc.tot, L = Math.max(0, E - I);
    const pE = pc(E, M), pI = pc(I, M), pFI = pc(I, E);
    // gap to target = not ordered (sales) + ordered but not invoiced (fulfilment)
    const gap = Math.max(0, M - I), gapNotOrd = Math.max(0, M - E), gapUnful = Math.max(0, gap - gapNotOrd);
    const SEP = calc.SEP;
    const lbl = (k, d) => { const p = k.split(SEP)[d]; if (view === "eq") return d === 0 ? mtChannelLabel(p === "OUTROS" ? "" : p) : p; if (d === 2) return (items[p] && items[p].d) || p; return p; };
    const kids = (pre) => Object.keys(calc.T).filter((k) => (pre == null ? k.indexOf(SEP) < 0 : k.startsWith(pre + SEP) && k.split(SEP).length === pre.split(SEP).length + 1)).filter((k) => calc.T[k].some((v) => v)).sort((a, b) => (calc.T[b][0] || calc.T[b][1]) - (calc.T[a][0] || calc.T[a][1]));
    const td = "px-2 py-1.5 text-right whitespace-nowrap";
    const first = "sticky left-0 z-[1] px-2 py-1.5 text-left whitespace-nowrap max-w-[170px] truncate shadow-[3px_0_4px_-3px_rgba(0,0,0,0.25)]";
    const bg = ["bg-white", "bg-slate-50", "bg-slate-100"], pad = ["", " pl-5", " pl-8"];
    const cells = (v, cls, tot) => {
        const [m, e, i] = v, l = Math.max(0, e - i), a = pc(e * projF, m), b = pc(i, e);
        const col = (t) => (tot ? "" : " text-" + t + "-600");
        return [
            mtH("td", { key: "m", className: td + " " + cls }, num(m)),
            mtH("td", { key: "e", className: td + " " + cls }, num(e)),
            mtH("td", { key: "pe", className: td + " font-bold " + cls + col(toneT(a)) }, a == null ? "" : pcS(a)),
            mtH("td", { key: "i", className: td + " " + cls }, num(i)),
            mtH("td", { key: "pi", className: td + " " + cls + col(toneT(pc(i, m))) }, pc(i, m) == null ? "" : pcS(pc(i, m))),
            mtH("td", { key: "l", className: td + " " + cls + (l > 0 && !tot ? " text-rose-700" : "") }, l > 0 ? num(l) : "—"),
            mtH("td", { key: "pf", className: td + " font-bold " + cls + col(toneF(b)) }, b == null ? "" : pcS(b))];
    };
    const body = [];
    const addRow = (k, d) => {
        const ch = d < 2 ? kids(k) : [], oid = view + "\u0002" + k, isOpen = openR.includes(oid), cls = bg[d] + (d ? "" : " border-t border-stone-200");
        body.push(mtH("tr", { key: k, onClick: ch.length ? () => setOpenR(isOpen ? openR.filter((x) => x !== oid) : [...openR, oid]) : undefined, className: (ch.length ? "cursor-pointer " : "") + (d ? (d === 1 ? "font-semibold text-stone-700" : "text-stone-500 text-[10.5px]") : "font-bold text-stone-900") },
            mtH("td", { className: first + " " + cls + pad[d] }, ch.length ? mtH("span", { className: "text-blue-600" }, isOpen ? "▾ " : "▸ ") : null, lbl(k, d) || "(sem nome)"), ...cells(calc.T[k], cls)));
        if (isOpen) ch.forEach((c) => addRow(c, d + 1));
    };
    kids(null).forEach((k) => addRow(k, 0));
    const exportX = () => { if (!window.XLSX) { needLib("xlsx").then(() => exportX()).catch(libFail); return; }
        const uL = unit === "cx" ? "cx" : "t", r2 = (n) => unit === "t" ? Math.round(n * 100) / 100 : Math.round(n);
        const lv = view === "eq" ? ["Canal", "Supervisor", "Vendedor"] : ["Categoria", "Subcategoria", "Produto"];
        const a = [lv.concat(["Meta (" + uL + ")", "Encomendado (" + uL + ")", "% Enc./Meta", "Faturado (" + uL + ")", "% Fat./Meta", "Por faturar (" + uL + ")", "% Fat./Enc."])];
        const walk = (k, d) => { const v = calc.T[k], nm = [0, 1, 2].map((i) => (i <= d ? lbl(k, i) : "(todos)")); a.push(nm.concat([r2(v[0]), r2(v[1]), pc(v[1], v[0]) == null ? "" : pc(v[1], v[0]), r2(v[2]), pc(v[2], v[0]) == null ? "" : pc(v[2], v[0]), r2(Math.max(0, v[1] - v[2])), pc(v[2], v[1]) == null ? "" : pc(v[2], v[1])])); if (d < 2) kids(k).forEach((c) => walk(c, d + 1)); };
        kids(null).forEach((k) => walk(k, 0));
        a.push(["Total", "", ""].concat([r2(M), r2(E), pE == null ? "" : pE, r2(I), pI == null ? "" : pI, r2(L), pFI == null ? "" : pFI]));
        const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(a), "Meta vs Encomendado");
        XLSX.writeFile(wb, "Meta_vs_Encomendado_" + calc.sm.join("_") + ".xlsx");
    };
    const seg = (v, cls) => mtH("div", { className: cls, style: { width: (M > 0 ? Math.min(100, v / Math.max(M, E) * 100) : 0) + "%" } });
    const bigCard = (l, p, t, sub) => mtH("div", { className: "bg-stone-800 rounded-xl p-2" },
        mtH("div", { className: "text-[9px] text-stone-400 uppercase tracking-wide font-semibold leading-tight" }, l),
        mtH("div", { className: "text-lg font-bold text-" + t + "-400" }, pcS(p)),
        mtH("div", { className: "text-[10px] text-stone-400 leading-tight" }, sub));
    const filterLbl = [chans.length ? (chans.length <= 2 ? chans.map((c) => mtChannelLabel(c === "OUTROS" ? "" : c)).join(" + ") : chans.length + " canais") : "Toda a empresa", cats.length ? (cats.length <= 2 ? cats.join(" + ") : cats.length + " categorias") : "", brands.length ? (brands.length <= 2 ? brands.join(" + ") : brands.length + " marcas") : ""].filter(Boolean).join(" · ");
    return mtH("div", { className: "p-4 flex flex-col gap-3" },
        mtH("div", { className: "flex bg-white border border-stone-200 rounded-xl p-1 gap-1" },
            [["cx", "Caixas"], ["t", "Toneladas"]].map(([k, l]) => mtH("button", { key: k, onClick: () => setUnit(k), className: `flex-1 py-2 rounded-lg text-sm font-semibold ${unit === k ? "bg-blue-900 text-white" : "text-stone-600"}` }, l))),
        mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3 flex flex-col gap-2" },
            mtH("div", { className: "flex gap-2" },
                mtH(MtMultiSelect, { label: "Mês", values: selMonths, onChange: setSelMonths, required: true, options: months.slice().reverse().map((m) => [m, mtMonthLabel(m)]) }),
                mtH(MtMultiSelect, { label: "Canal", values: chans, onChange: (v) => { setChans(v); setOpenR([]); }, allLabel: "Todos", options: calc.chanList.map((c) => [c, mtChannelLabel(c === "OUTROS" ? "" : c)]) })),
            mtH("div", { className: "flex gap-2" },
                mtH(MtMultiSelect, { label: "Categoria", values: cats, onChange: setCats, allLabel: "Todas", options: calc.catList.map((c) => [c, c]) }),
                calc.brandList.length > 1 && mtH(MtMultiSelect, { label: "Marca", values: brands, onChange: setBrands, allLabel: "Todas", options: calc.brandList.map((b) => [b, b]) })),
            mtH("div", { className: "text-[11px] text-stone-400" }, calc.updated ? "Cumprimento SAP importado em " + new Date(calc.updated).toLocaleString("pt-PT", { dateStyle: "short", timeStyle: "short" }) : "")),
        (calc.noTarget.length > 0 || calc.noFul.length > 0) && mtH("div", { className: "text-[11px] text-amber-800 bg-amber-50 border border-amber-200 rounded-lg p-2" },
            (calc.noTarget.length ? "Sem metas para " + calc.noTarget.map(mtMonthLabel).join(", ") + ". " : "") + (calc.noFul.length ? "Sem relatório de cumprimento para " + calc.noFul.map(mtMonthLabel).join(", ") + "." : "")),
        mtH("div", { className: "bg-stone-900 text-white rounded-2xl p-4" },
            mtH("div", { className: "text-stone-400 text-xs" }, calc.sm.map(mtMonthLabel).join(" + ") + (curOnly ? " (em curso)" : "") + " · " + filterLbl),
            mtH("div", { className: "grid grid-cols-3 gap-2 mt-2" },
                bigCard("Encomendado / Meta", pE, toneT(pE), "vendas"),
                bigCard("Faturado / Encomendado", pFI, toneF(pFI), "entregas"),
                bigCard("Faturado / Meta", pI, toneT(pI), "resultado")),
            mtH("div", { className: "grid grid-cols-2 gap-x-3 gap-y-0.5 text-[11px] mt-3" },
                mtH("span", { className: "text-stone-400" }, "Meta"), mtH("span", { className: "text-right font-semibold" }, F(M)),
                calc.fcTot != null && calc.fcTot !== M && mtH("span", { className: "text-stone-500" }, "Previsão (forecast)"), calc.fcTot != null && calc.fcTot !== M && mtH("span", { className: "text-right text-stone-400" }, unit === "cx" ? F(calc.fcTot) : "—"),
                mtH("span", { className: "text-stone-400" }, "Encomendado"), mtH("span", { className: "text-right font-semibold" }, F(E)),
                mtH("span", { className: "text-stone-400" }, "Faturado"), mtH("span", { className: "text-right font-semibold text-emerald-400" }, F(I)),
                mtH("span", { className: "text-stone-400" }, "Por faturar"), mtH("span", { className: "text-right font-semibold text-rose-400" }, F(L))),
            M > 0 && mtH("div", { className: "mt-3" },
                mtH("div", { className: "h-2 bg-stone-700 rounded-full overflow-hidden flex" }, seg(I, "h-full bg-emerald-500"), seg(L, "h-full bg-rose-500")),
                mtH("div", { className: "flex gap-3 text-[10px] text-stone-400 mt-1" },
                    mtH("span", null, mtH("span", { className: "text-emerald-400" }, "■"), " faturado"), mtH("span", null, mtH("span", { className: "text-rose-400" }, "■"), " por faturar"), mtH("span", null, mtH("span", { className: "text-stone-500" }, "■"), " falta encomendar"))),
            M > 0 && gap > 0 && mtH("div", { className: "text-[11px] text-stone-300 mt-2 leading-snug" },
                "Faltam " + F(gap) + " para a meta: ",
                mtH("b", { className: "text-rose-400" }, F(gapUnful) + " encomendado e por faturar"), " (entregas) e ",
                mtH("b", { className: "text-amber-400" }, F(gapNotOrd) + " não encomendado"), " (vendas)."),
            curOnly && M > 0 && mtH("div", { className: "text-[11px] text-stone-300 mt-2 border-t border-stone-700 pt-2" },
                "Até dia " + dom + " de " + dim + " · ritmo do mês: encomendado ≈ " + F(E * projF) + " (" + pcS(pc(E * projF, M)) + " da meta), faturado ≈ " + F(I * projF) + " (" + pcS(pc(I * projF, M)) + ")")),
        mtH("div", { className: "bg-white border border-stone-200 rounded-xl overflow-hidden" },
            mtH("div", { className: "flex items-center gap-2 px-3 pt-3 pb-2" },
                mtH("div", { className: "flex bg-stone-100 rounded-lg p-1 gap-1" },
                    [["eq", "Equipa"], ["cat", "Categoria"]].map(([k, l]) => mtH("button", { key: k, onClick: () => { setView(k); setOpenR([]); }, className: `px-3 py-1 rounded-md text-xs font-semibold ${view === k ? "bg-blue-900 text-white" : "text-stone-600"}` }, l))),
                mtH("span", { className: "text-[10px] text-stone-400" }, unit === "cx" ? "Caixas" : "Toneladas"),
                mtH("button", { onClick: exportX, className: "ml-auto text-xs font-semibold text-emerald-700 border border-emerald-600 rounded-lg px-2.5 py-1 active:bg-emerald-50" }, "⬇ Excel")),
            mtH("div", { "data-hscroll": "1", className: "overflow-x-auto overflow-y-hidden", style: { overflowX: "auto", overflowY: "hidden", overscrollBehaviorX: "none", WebkitOverflowScrolling: "touch" } },
                mtH("table", { className: "w-full text-[11px] border-separate", style: { borderSpacing: 0 } },
                    mtH("thead", null, mtH("tr", { className: "bg-blue-900 text-white" },
                        mtH("th", { className: first + " bg-blue-900 font-semibold" }, view === "eq" ? "Canal / Equipa" : "Categoria"),
                        ["Meta", "Encomend.", curOnly ? "% ritmo" : "% meta", "Faturado", "% meta", "Por faturar", "% fat."].map((h, i) => mtH("th", { key: i, className: td + " font-semibold" }, h)))),
                    mtH("tbody", null, ...body,
                        mtH("tr", { key: "_tot", className: "font-bold text-white" },
                            mtH("td", { className: first + " bg-blue-900" }, "Total"), ...cells(calc.tot, "bg-blue-900", true))))),
            mtH("div", { className: "text-[10px] text-stone-400 px-3 py-2 leading-snug" },
                "Meta = previsão dividida pelos vendedores (Metas). Encomendado = encomendas SAP “Completely” e “Partially processed”. % fat. = faturado / encomendado (entregas). " + (curOnly ? "% ritmo = encomendado projetado ao fim do mês / meta. " : "") + "Toque numa linha para abrir.")));
}
// ======================= ROTAS: lista completa de clientes, prioridades do dia, cobertura =======================
// The client list (Admin -> Metas de vendas -> Importar -> Lista de clientes) can carry Market and Route Day.
// Then it also becomes the route list of every channel (clients/current): clients with a Route Day appear on
// that day; clients without one are "escolha livre" — the salesperson picks the market of the day.
const MT_DAYS_EN = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"];
const MT_DAY_ALIAS = { SEGUNDA: "Monday", "SEGUNDA-FEIRA": "Monday", TERCA: "Tuesday", "TERÇA": "Tuesday", "TERCA-FEIRA": "Tuesday", "TERÇA-FEIRA": "Tuesday", QUARTA: "Wednesday", "QUARTA-FEIRA": "Wednesday", QUINTA: "Thursday", "QUINTA-FEIRA": "Thursday", SEXTA: "Friday", "SEXTA-FEIRA": "Friday", SABADO: "Saturday", "SÁBADO": "Saturday", DOMINGO: "Sunday" };
function mtParseDay(v) {
    const s = String(v == null ? "" : v).trim(); if (!s) return { weekLabel: null, dayOfWeek: "" };
    const p = parseRouteDay(s); const d = String(p.dayOfWeek || "").trim();
    const en = MT_DAYS_EN.find((x) => x.toUpperCase() === d.toUpperCase()) || MT_DAY_ALIAS[d.toUpperCase()] || "";
    return { weekLabel: en ? p.weekLabel : null, dayOfWeek: en };
}
// ---- shared market days: a market worked on several days shows ALL its clients on each of those days ----
// The days of a market (salesperson + market) = every day any of its clients has (client.days, or dayOfWeek).
// Two-week (Week A/B) clients keep their own single day.
const MT_DAY_ORDER = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"];
function mtDaysOf(c) { return (Array.isArray(c.days) && c.days.length) ? c.days : (c.dayOfWeek ? [c.dayOfWeek] : []); }
function mtSetDays(c, days) {
    const d = MT_DAY_ORDER.filter((x) => (days || []).includes(x));
    c.dayOfWeek = d[0] || "";
    if (d.length > 1) c.days = d; else delete c.days;
    return c;
}
const mtMkDaysCache = new WeakMap();
function mtMkKey(c) { return (c.salespersonSlug || c.salesperson || "") + "|" + mtMk(c.market); }
function mtMarketDays(list) {
    let m = mtMkDaysCache.get(list); if (m) return m;
    const tmp = {};
    (list || []).forEach((c) => { if (c.weekLabel) return; const k = mtMkKey(c); mtDaysOf(c).forEach((d) => { (tmp[k] = tmp[k] || {})[d] = 1; }); });
    m = {}; Object.keys(tmp).forEach((k) => { m[k] = MT_DAY_ORDER.filter((d) => tmp[k][d]); });
    mtMkDaysCache.set(list, m); return m;
}
function mtOnDay(c, day, list) {
    if (c.weekLabel) return c.dayOfWeek === day;
    const d = mtMarketDays(list)[mtMkKey(c)];
    return d && d.length ? d.includes(day) : c.dayOfWeek === day;
}
function mtMultiDay(c, list) { if (c.weekLabel) return false; const d = mtMarketDays(list)[mtMkKey(c)]; return !!(d && d.length > 1); }
// clients of a salesperson for a day, without those of shared markets already visited earlier this week
// (wd = ids visited Monday..yesterday; v = today's visits — a client visited today stays in the count)
function mtRepDayClients(list, name, day, weekLabel, wd, v) {
    const all = list.filter((c) => c.salesperson === name && mtOnDay(c, day, list) && (!c.weekLabel || c.weekLabel === weekLabel));
    if (!wd || !wd.size) return all;
    return all.filter((c) => !(wd.has(c.id) && !(v && v[c.id]) && mtMultiDay(c, list)));
}
function mtWeekStartISO() { const d = new Date(); d.setDate(d.getDate() - ((d.getDay() + 6) % 7)); return localDateISO(d); }
// ids visited by this salesperson from Monday to yesterday (past days kept on the phone; at most 6 reads)
async function mtRepWeekVisited(slug) { return mtWeekVisited("visits", slug, false); }
// the same for a supervisor (sup_visits); withToday also reads today's record (1 more read)
async function mtSupWeekVisited(slug, withToday) { return mtWeekVisited("sup_visits", slug, !!withToday); }
async function mtWeekVisited(coll, slug, withToday) {
    const off = (new Date().getDay() + 6) % 7;
    const out0 = new Set();
    if (withToday) { try { const s = await db.doc(coll + "/" + todayISO() + "_" + slug).get(); const e = (s.exists && s.data().entries) || {}; Object.keys(e).forEach((k) => { if (e[k] && e[k].status === "visited") out0.add(k); }); } catch (err) { } }
    if (!off) return out0;
    const key = (coll === "visits" ? "mtWV_" : "mtSWV_") + slug;
    let st = {}; try { st = JSON.parse(localStorage.getItem(key) || "{}") || {}; } catch (e) { st = {}; }
    const keep = {};
    await Promise.all(Array.from({ length: off }, (_, j) => j + 1).map(async (i) => {
        const d = new Date(); d.setDate(d.getDate() - i); const iso = localDateISO(d);
        if (st[iso] && i > 1) { keep[iso] = st[iso]; return; }
        try { const s = await db.doc(coll + "/" + iso + "_" + slug).get(); const e = (s.exists && s.data().entries) || {}; keep[iso] = Object.keys(e).filter((k) => e[k] && e[k].status === "visited"); }
        catch (err) { if (st[iso]) keep[iso] = st[iso]; }
    }));
    try { localStorage.setItem(key, JSON.stringify(keep)); } catch (e) { }
    const out = out0; Object.values(keep).forEach((l) => l.forEach((id) => out.add(id)));
    return out;
}
// ======================= SUPERVISORES: todos os clientes da equipa uma vez por semana =======================
function mtDaysLeftInWeek() { const d = new Date().getDay(); return d === 0 ? 0 : 7 - d; } // Mon=6 ... Sat=1 (today included)
// the supervisor's Visitas list: progress of the week, today's team markets first, the rest, visited this week collapsed
function MtSupWeekList({ team, shown, weekIds, todayEntries, inProgressId, renderCard, day, weekLabel, list, filtered }) {
    const [showDone, setShowDone] = useState(false);
    const [openMk, setOpenMk] = useState({});
    const done = new Set(weekIds || []);
    Object.entries(todayEntries || {}).forEach(([id, r]) => { if (r && r.status === "visited") done.add(id); });
    const N = team.length, D = team.filter((c) => done.has(c.id)).length, P = N ? Math.round((D / N) * 100) : 0, left = mtDaysLeftInWeek();
    const todayMk = {};
    team.forEach((c) => { if (mtOnDay(c, day, list) && (!c.weekLabel || c.weekLabel === weekLabel)) { const m = mtMk(c.market); (todayMk[m] = todayMk[m] || new Set()).add(c.salesperson); } });
    const open = shown.filter((c) => !done.has(c.id) && c.id !== inProgressId), vis = shown.filter((c) => done.has(c.id) && c.id !== inProgressId);
    const g = {}; open.forEach((c) => { const m = mtMk(c.market); (g[m] = g[m] || []).push(c); });
    const mks = Object.keys(g).sort((a, b) => (todayMk[b] ? 1 : 0) - (todayMk[a] ? 1 : 0) || g[b].length - g[a].length || a.localeCompare(b));
    const todayList = mks.filter((m) => todayMk[m]), other = mks.filter((m) => !todayMk[m]);
    const tone = P >= 80 ? "bg-emerald-500" : P >= 50 ? "bg-amber-500" : "bg-rose-500";
    const group = (m, startOpen) => {
        const isOpen = openMk[m] != null ? openMk[m] : (startOpen || filtered);
        return mtH("div", { key: m, className: "mt-2" },
            mtH("button", { onClick: () => setOpenMk(Object.assign({}, openMk, { [m]: !isOpen })), className: "w-full px-4 flex items-center justify-between text-xs font-bold text-stone-500 uppercase tracking-wide mb-1" },
                mtH("span", null, (isOpen ? "▾ " : "▸ ") + m + (todayMk[m] ? " · " + [...todayMk[m]].join(", ") : "")), mtH("span", { className: "text-stone-400" }, g[m].length)),
            isOpen && mtH("div", { className: "flex flex-col gap-2 px-4" }, g[m].map(renderCard)));
    };
    return mtH("div", null,
        mtH("div", { className: "mx-4 mt-1 bg-white border border-stone-200 rounded-xl p-3" },
            mtH("div", { className: "flex items-center justify-between" },
                mtH("div", { className: "text-sm font-bold text-stone-800" }, "Esta semana"),
                mtH("div", { className: "text-sm font-bold text-stone-800" }, D + " / " + N + " (" + P + "%)")),
            mtH("div", { className: "w-full h-2 bg-stone-100 rounded-full overflow-hidden mt-2" }, mtH("div", { className: "h-full " + tone, style: { width: P + "%" } })),
            mtH("div", { className: "text-[11px] text-stone-500 mt-1.5" }, N - D > 0 ? "Faltam " + (N - D) + " clientes · " + left + (left === 1 ? " dia (hoje)" : " dias com hoje") + (left ? " · ~" + Math.ceil((N - D) / left) + " por dia" : "") : "Todos os clientes da equipa visitados esta semana.")),
        todayList.length > 0 && mtH("div", { className: "px-4 mt-3 text-[11px] font-bold text-blue-900 uppercase tracking-wide" }, "Hoje a equipa está em"),
        todayList.map((m) => group(m, true)),
        other.length > 0 && mtH("div", { className: "px-4 mt-4 text-[11px] font-bold text-blue-900 uppercase tracking-wide" }, todayList.length ? "Outros mercados por visitar" : "Mercados por visitar"),
        other.length > 0 && todayList.length > 0 && mtH("div", { className: "px-4 text-[10px] text-stone-400" }, "Toque no mercado para ver os clientes."),
        other.map((m) => group(m, !todayList.length)),
        open.length === 0 && vis.length === 0 && mtH("div", { className: "mx-4 mt-2 bg-white rounded-xl border border-stone-200 shadow-sm text-center text-stone-400 text-sm py-8" }, "Nenhum cliente encontrado."),
        vis.length > 0 && mtH("div", { className: "px-4 mt-4 mb-4" },
            mtH("button", { onClick: () => setShowDone(!showDone), className: "w-full text-left text-xs font-bold text-emerald-700 uppercase tracking-wide py-2 border-t border-stone-200" }, (showDone ? "▾ " : "▸ ") + "Já visitados esta semana (" + vis.length + ")"),
            showDone && mtH("div", { className: "flex flex-col gap-2" }, vis.map(renderCard))));
}
// supervisor's week in admin "today" / reports: visited this week (incl. today) / team clients
function useMtSupWeek(slug, tick) {
    const [ids, setIds] = useState(null);
    useEffect(() => { let dead = false; if (!slug) return; mtSupWeekVisited(slug, true).then((s) => { if (!dead) setIds(s); }).catch(() => { }); return () => { dead = true; }; }, [slug, tick]);
    return ids;
}
function MtSupWeekBadge({ sup, clients, tick }) {
    const ids = useMtSupWeek(slugify(sup), tick);
    const team = useMemo(() => clients.filter((c) => c.supervisor === sup), [clients, sup]);
    if (!ids || !team.length) return null;
    const D = team.filter((c) => ids.has(c.id)).length, P = Math.round((D / team.length) * 100);
    return mtH("span", { className: "text-[10px] font-semibold " + (P >= 80 ? "text-emerald-700" : P >= 50 ? "text-amber-700" : "text-rose-700") }, "semana " + P + "%");
}
function MtSupCoverage({ clients, skip }) {
    const sups = useMemo(() => { const o = {}; clients.forEach((c) => { if (c.supervisor && !(skip && skip[slugify(c.supervisor)])) o[c.supervisor] = (o[c.supervisor] || 0) + 1; }); return Object.entries(o).sort((a, b) => a[0].localeCompare(b[0])); }, [clients, skip]);
    const [open, setOpen] = useState(false);
    return mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3 mb-3" },
        mtH("div", { className: "text-sm font-bold text-stone-800" }, "Supervisores — clientes visitados esta semana"),
        mtH("div", { className: "text-[11px] text-stone-500" }, "Cada supervisor deve visitar todos os clientes da equipa uma vez por semana (segunda a sábado)."),
        mtH("button", { onClick: () => setOpen(!open), className: "text-xs font-semibold text-blue-900 mt-2" }, (open ? "▾ " : "▸ ") + "Por supervisor (" + sups.length + ")"),
        open && mtH("div", { className: "mt-2 flex flex-col" }, sups.map(([sup, n]) => mtH(MtSupCoverageRow, { key: sup, sup, n, clients }))));
}
function MtSupCoverageRow({ sup, n, clients }) {
    const ids = useMtSupWeek(slugify(sup), 0);
    const team = useMemo(() => clients.filter((c) => c.supervisor === sup), [clients, sup]);
    const D = ids ? team.filter((c) => ids.has(c.id)).length : null, P = D == null ? null : Math.round((D / Math.max(1, n)) * 100);
    return mtH("div", { className: "flex items-center justify-between gap-2 py-1.5 border-b border-stone-100 last:border-0" },
        mtH("div", { className: "min-w-0" }, mtH("div", { className: "text-xs font-semibold text-stone-800 truncate" }, sup), mtH("div", { className: "text-[10px] text-stone-500" }, (D == null ? "..." : D) + " de " + n + " clientes")),
        mtH("div", { className: "text-sm font-bold shrink-0 " + (P == null ? "text-stone-300" : P >= 80 ? "text-emerald-700" : P >= 50 ? "text-amber-700" : "text-rose-700") }, P == null ? "…" : P + "%"));
}
// ======================= CLIENTES FECHADOS / QUE NÃO EXISTEM (marcados pelo supervisor na visita) =======================
// metas_team/current.map._FECHADOS_ = { sapCode: { kind: "fechado"|"nao_existe", by, date, name, sel, market, removed?, client? } }
// "removed" clients are taken out of the routes (sales history and debts stay); later client-list imports skip them.
const MT_CLOSED_KEY = "_FECHADOS_";
const MT_CLOSED_LABEL = { fechado: "Fechado", nao_existe: "Não existe" };
// supervisor visit in progress: mark the client as closed / not existing (asks to confirm on the same screen)
function MtClosedButtons({ onMark }) {
    const [ask, setAsk] = useState(null); const [busy, setBusy] = useState(false);
    if (ask) return mtH("div", { className: "bg-rose-50 border border-rose-200 rounded-lg p-2 mt-1" },
        mtH("div", { className: "text-xs text-rose-900 font-semibold mb-1.5" }, ask === "fechado" ? "Confirmar: o cliente está fechado (deixou de trabalhar)?" : "Confirmar: o cliente não existe neste local?"),
        mtH("div", { className: "grid grid-cols-2 gap-2" },
            mtH("button", { onClick: () => setAsk(null), className: "bg-white border border-stone-300 rounded-lg py-2 text-xs font-semibold text-stone-700" }, "Voltar"),
            mtH("button", { disabled: busy, onClick: async () => { setBusy(true); try { await onMark(ask); } finally { setBusy(false); setAsk(null); } }, className: "bg-rose-700 disabled:bg-stone-300 text-white rounded-lg py-2 text-xs font-semibold" }, "Confirmar")));
    return mtH("div", { className: "grid grid-cols-2 gap-2 mt-1" },
        mtH("button", { onClick: () => setAsk("fechado"), className: "bg-white border border-rose-300 text-rose-700 rounded-lg py-2 text-xs font-semibold" }, "Cliente fechado"),
        mtH("button", { onClick: () => setAsk("nao_existe"), className: "bg-white border border-rose-300 text-rose-700 rounded-lg py-2 text-xs font-semibold" }, "Cliente não existe"));
}
async function mtFlagClosed(c, kind, by) {
    const k = mtCode(c.id); if (!k) return false;
    return fsUpdate("metas_team/current", { ["map." + MT_CLOSED_KEY + "." + k]: { kind, by: by || "", date: todayISO(), name: c.name || "", prim: c.oldCode || "", sel: c.salesperson || "", market: c.market || "" } });
}
async function mtClosedMap(fresh) { return (await mtTeamRaw(fresh))[MT_CLOSED_KEY] || {}; }
async function mtRouteEdit(fn) {
    let server = [];
    try { const d = await routesRead("server"); server = d ? d.data : []; }
    catch (e) { throw new Error("Sem ligação ao servidor. Tente outra vez com internet."); }
    const out = mtCompactList(fn(server.slice()));
    const v = String(Date.now());
    let ok = await routesWrite(out, v);
    if (ok) await fsSet("settings/app", { routesVersion: v }, true);
    if (!ok) throw new Error("Não foi possível gravar no Firebase.");
}
function MtClosedReview() {
    const [map, setMap] = useState(null);
    const [prim, setPrim] = useState({});
    const [msg, setMsg] = useState(null);
    const [busy, setBusy] = useState(false);
    const [showRemoved, setShowRemoved] = useState(false);
    const load = async () => { try { const raw = await mtTeamRaw(true); setMap(raw[MT_CLOSED_KEY] || {}); setPrim(raw[MT_PRIM_KEY] || {}); } catch (e) { setMap({}); } };
    const primOf = (k, f) => { const v = String(f.prim || (f.client && f.client.oldCode) || prim[k] || "").trim(); return /^\d+$/.test(v) ? v.padStart(6, "0") : v; };
    useEffect(() => { load(); }, []);
    if (!map) return null;
    const all = Object.entries(map), pend = all.filter(([, f]) => f && !f.removed), rem = all.filter(([, f]) => f && f.removed);
    if (!all.length) return null;
    const act = async (what, ids, fn) => {
        setBusy(true); setMsg({ type: "info", text: "A gravar..." }); await mtTick();
        try { await fn(); await load(); setMsg({ type: "ok", text: what }); } catch (e) { setMsg({ type: "err", text: String(e.message || e) }); }
        setBusy(false);
    };
    const remove = (ids) => act(ids.length + (ids.length === 1 ? " cliente retirado" : " clientes retirados") + " das rotas. As vendas e dívidas antigas ficam.", ids, async () => {
        const set = new Set(ids), snap = {};
        await mtRouteEdit((list) => list.filter((c) => { const k = mtCode(c.id); if (set.has(k)) { snap[k] = c; return false; } return true; }));
        const f = {}; ids.forEach((k) => { f["map." + MT_CLOSED_KEY + "." + k + ".removed"] = todayISO(); if (snap[k]) f["map." + MT_CLOSED_KEY + "." + k + ".client"] = snap[k]; });
        if (!(await fsUpdate("metas_team/current", f))) throw new Error("Não foi possível gravar no Firebase.");
    });
    const keep = (k) => act("Marcação retirada: o cliente continua na rota.", [k], async () => {
        if (!(await fsUpdate("metas_team/current", { ["map." + MT_CLOSED_KEY + "." + k]: fsDeleteFieldValue() }))) throw new Error("Não foi possível gravar no Firebase.");
    });
    const restore = (k) => act("Cliente reposto nas rotas.", [k], async () => {
        const c = (map[k] || {}).client;
        if (c) await mtRouteEdit((list) => list.some((x) => mtCode(x.id) === k) ? list : list.concat([c]));
        if (!(await fsUpdate("metas_team/current", { ["map." + MT_CLOSED_KEY + "." + k]: fsDeleteFieldValue() }))) throw new Error("Não foi possível gravar no Firebase.");
    });
    const exportX = () => { if (!window.XLSX) { needLib("xlsx").then(() => exportX()).catch(libFail); return; }
        const aoa = [["SAP Cust Code", "Primavera Cust Code", "Customer Name", "Sales Person", "Market", "Estado", "Marcado por", "Data", "Retirado das rotas"]];
        all.forEach(([k, f]) => aoa.push([k, primOf(k, f), f.name, f.sel, f.market, MT_CLOSED_LABEL[f.kind] || f.kind, f.by, f.date, f.removed || ""]));
        const wb = XLSX.utils.book_new(), ws = XLSX.utils.aoa_to_sheet(aoa); ws["!cols"] = [{ wch: 12 }, { wch: 12 }, { wch: 34 }, { wch: 26 }, { wch: 20 }, { wch: 11 }, { wch: 16 }, { wch: 11 }, { wch: 16 }];
        XLSX.utils.book_append_sheet(wb, ws, "Clientes fechados"); XLSX.writeFile(wb, "Clientes_fechados.xlsx");
    };
    const row = (k, f, buttons) => mtH("div", { key: k, className: "py-2 border-b border-rose-100 last:border-0" },
        mtH("div", { className: "flex justify-between gap-2" },
            mtH("div", { className: "min-w-0" }, mtH("div", { className: "text-xs font-semibold text-stone-800 leading-snug" }, f.name || k),
                mtH("div", { className: "text-[10px] text-stone-500" }, (primOf(k, f) ? "Primavera " + primOf(k, f) + " · " : "") + "SAP " + k + " · " + (f.sel || "") + " · " + (f.market || ""))),
            mtH("div", { className: "text-right shrink-0" }, mtH("div", { className: "text-[11px] font-bold text-rose-700" }, MT_CLOSED_LABEL[f.kind] || f.kind),
                mtH("div", { className: "text-[10px] text-stone-400" }, (f.by ? f.by + " · " : "") + String(f.date || "").split("-").reverse().join("/")))),
        buttons);
    return mtH("div", { className: "bg-rose-50 border border-rose-200 rounded-xl p-3 mt-3" },
        mtH("div", { className: "font-bold text-rose-900 text-sm" }, "Clientes fechados ou que não existem (" + pend.length + ")"),
        mtH("div", { className: "text-[11px] text-rose-800 mb-2" }, "Marcados pelos supervisores durante a visita. “Retirar das rotas” tira o cliente das rotas e das visitas; as vendas e dívidas antigas ficam, e as próximas importações da lista de clientes não o voltam a pôr nas rotas."),
        pend.length > 1 && mtH("button", { disabled: busy, onClick: () => remove(pend.map(([k]) => k)), className: "w-full bg-rose-700 disabled:bg-stone-300 text-white rounded-lg py-2 text-sm font-semibold mb-1" }, "Retirar todos das rotas (" + pend.length + ")"),
        pend.map(([k, f]) => row(k, f, mtH("div", { className: "grid grid-cols-2 gap-2 mt-1.5" },
            mtH("button", { disabled: busy, onClick: () => keep(k), className: "bg-white border border-stone-300 rounded-lg py-1.5 text-xs font-semibold text-stone-700" }, "Manter (está ativo)"),
            mtH("button", { disabled: busy, onClick: () => remove([k]), className: "bg-rose-700 disabled:bg-stone-300 text-white rounded-lg py-1.5 text-xs font-semibold" }, "Retirar das rotas")))),
        mtH("div", { className: "flex items-center justify-between mt-2" },
            rem.length > 0 ? mtH("button", { onClick: () => setShowRemoved(!showRemoved), className: "text-xs font-semibold text-rose-900" }, (showRemoved ? "▾ " : "▸ ") + "Já retirados (" + rem.length + ")") : mtH("span"),
            mtH("button", { onClick: exportX, className: "text-xs font-semibold text-blue-900" }, "Exportar Excel")),
        showRemoved && rem.map(([k, f]) => row(k, f, mtH("button", { disabled: busy, onClick: () => restore(k), className: "mt-1 text-xs font-semibold text-blue-900" }, "Repor nas rotas"))),
        mtH(MtMsg, { m: msg }));
}
// admin / supervisor screens: load the week's visits only for salespeople who have a shared market today
function mtWeekLoad(list, rep, day, weekLabel, store, cb) {
    if (!list.some((c) => c.salesperson === rep.name && !c.weekLabel && mtMultiDay(c, list) && mtOnDay(c, day, list))) return false;
    // true = the caller waits for this before counting (otherwise the total first includes clients already visited this week)
    mtRepWeekVisited(rep.slug).then((s) => { store[rep.slug] = s; cb(undefined); }).catch(() => { store[rep.slug] = null; cb(undefined); });
    return true;
}
// rows: { id, prim, name, market, phone, sup, sel, day, ch }  -> replaces the route list of every channel
function mtMk(s) { return String(s == null ? "" : s).replace(/\s+/g, " ").trim().toUpperCase() || "SEM MERCADO"; }
// the route list is one Firestore document (1 MB max): fields with their default value are not stored
function mtCompactClient(c) {
    const o = Object.assign({}, c);
    if (!o.cycleType || o.cycleType === "1-Week (repeats weekly)") delete o.cycleType;
    if (o.weekLabel == null || o.weekLabel === "") delete o.weekLabel;
    if (!o.oldCode) delete o.oldCode;
    if (!o.phone) delete o.phone;
    if (!(Array.isArray(o.days) && o.days.length > 1)) delete o.days;
    return o;
}
function mtCompactList(list) { return (list || []).map(mtCompactClient); }
function mtCycleOf(weekLabel, old) { return weekLabel ? "2-Week (A/B)" : (old && !/^2-Week/.test(old) ? old : "1-Week (repeats weekly)"); }
async function mtSaveRouteFromClientList(rowsIn) {
    let server = [];
    try { const d = await routesRead("server"); server = d ? d.data : []; }
    catch (e) { throw new Error("Sem ligação ao servidor: as rotas não foram atualizadas (a lista de clientes foi gravada). Importe outra vez com internet."); }
    // the same client twice in the file: the last row wins (as in the client list)
    const byId = new Map();
    rowsIn.forEach((r) => { if (r.id && r.sel) { r.id = mtCode(r.id); byId.delete(r.id); byId.set(r.id, r); } });
    const rows = [...byId.values()];
    // a client without a channel takes its salesperson's channel; if none is known it is NOT put in Informal Luanda
    let teamNow = {}, closedNow = {}; try { const raw = await mtTeamRaw(true); closedNow = raw[MT_CLOSED_KEY] || {}; teamNow = await mtTeam(true); } catch (e) { }
    for (const k of [...byId.keys()]) { if (closedNow[k] && closedNow[k].removed) byId.delete(k); }
    rows.length = 0; byId.forEach((r) => rows.push(r));
    const chOfSel = {}; Object.entries(teamNow).forEach(([n, t]) => { if (t && t.ch) chOfSel[slugify(n)] = String(t.ch).toUpperCase(); });
    rows.forEach((r) => { if (r.ch) chOfSel[slugify(r.sel)] = chOfSel[slugify(r.sel)] || r.ch; });
    // keep the supervisor names already used by the route (PINs and visit history are kept under them)
    const supOf = {}, oldOf = {};
    server.forEach((c) => { if (c.salespersonSlug && c.supervisor && !supOf[c.salespersonSlug]) supOf[c.salespersonSlug] = c.supervisor; if (c.id) oldOf[mtCode(c.id)] = c; });
    // a client with no market that is not on the route yet (distributor, account without visits) stays off the route
    for (let i = rows.length - 1; i >= 0; i--) if (!String(rows[i].market || "").trim() && !oldOf[rows[i].id]) rows.splice(i, 1);
    // two-week clients (Week A/B) of the same salesperson + market keep their own day
    const oldTwoWeek = (r, sl, mk) => { const o = oldOf[r.id]; if (!o || !o.weekLabel || !o.dayOfWeek || o.salespersonSlug !== sl || mtMk(o.market) !== mk) return null; const d = mtParseDay(o.dayOfWeek); return d.dayOfWeek ? { weekLabel: o.weekLabel, dayOfWeek: d.dayOfWeek } : null; };
    // market plan (salesperson + market -> days): days written in the file win; otherwise the days of the current route.
    // Every client of a market gets ALL its days (shared market: visited once a week, on any of those days).
    const planFile = {}, planOld = {};
    const addPlan = (p, k, d) => { (p[k] = p[k] || {})[d] = 1; };
    rows.forEach((r) => { const d = mtParseDay(r.day); if (d.dayOfWeek && !d.weekLabel) addPlan(planFile, slugify(r.sel) + "|" + mtMk(r.market || (oldOf[r.id] || {}).market), d.dayOfWeek); });
    server.forEach((c) => { if (!c.salespersonSlug || c.weekLabel) return; mtDaysOf(c).forEach((x) => { const d = mtParseDay(x).dayOfWeek; if (d) addPlan(planOld, c.salespersonSlug + "|" + mtMk(c.market), d); }); });
    const plan = Object.assign({}, planOld, planFile);
    const daysFor = (sl, mk) => MT_DAY_ORDER.filter((d) => (plan[sl + "|" + mk] || {})[d]);
    const load = {};
    const out = [];
    let withDay = 0, placed = 0;
    rows.forEach((r) => {
        const slug = slugify(r.sel), o = oldOf[r.id] || {};
        let mk = mtMk(r.market || o.market), wl = null, days = [];
        const fd = mtParseDay(r.day);
        if (fd.dayOfWeek && fd.weekLabel) { wl = fd.weekLabel; days = [fd.dayOfWeek]; }
        else {
            days = daysFor(slug, mk);
            if (!days.length) { const od = oldTwoWeek(r, slug, mk); if (od) { wl = od.weekLabel; days = [od.dayOfWeek]; } }
            if (!days.length) {
                // the market has no days: its parts (e.g. "ZANGO" -> "ZANGO 1".."ZANGO 4"), the least loaded one
                const cand = [];
                Object.keys(plan).forEach((k) => { const i = k.indexOf("|"); if (k.slice(0, i) === slug && k.slice(i + 1).startsWith(mk + " ")) cand.push(k.slice(i + 1)); });
                if (cand.length) { cand.sort((x, y) => (load[slug + "|" + x] || 0) - (load[slug + "|" + y] || 0) || x.localeCompare(y)); mk = cand[0]; days = daysFor(slug, mk); placed++; }
            }
        }
        load[slug + "|" + mk] = (load[slug + "|" + mk] || 0) + 1;
        const prim = String(r.prim || o.oldCode || "").trim();
        const c = { id: o.id || r.id, oldCode: /^\d+$/.test(prim) ? prim.padStart(6, "0") : prim, name: r.name || o.name || r.id, market: mk,
            phone: r.phone || o.phone || "", supervisor: supOf[slug] || r.sup || (teamNow[r.sel] && teamNow[r.sel].sup) || r.sel, salesperson: r.sel, salespersonSlug: slug,
            cycleType: mtCycleOf(wl, o.cycleType), weekLabel: wl || null, dayOfWeek: "", routeChannel: r.ch || chOfSel[slug] || o.routeChannel || "OUTROS" };
        mtSetDays(c, days);
        if (c.dayOfWeek) withDay++;
        out.push(c);
    });
    if (!out.length) throw new Error("Nenhum cliente com vendedor para as rotas.");
    // clients of the current route that are not in this file stay as they are (a partial list never erases routes)
    const inFile = new Set(rows.map((r) => r.id));
    const keptOut = server.filter((c) => c.id && !inFile.has(mtCode(c.id)));
    const all = mtCompactList(out.concat(keptOut));
    const size = payloadBytes({ data: all });
    if (size > BIG_LIST_LIMIT_BYTES) throw new Error("A lista de rotas tem " + all.length + " clientes (" + fmtKB(size) + "), acima do limite. As rotas não foram alteradas.");
    const v = String(Date.now());
    let ok = await routesWrite(all, v);
    if (ok) await fsSet("settings/app", { routesVersion: v }, true);
    else ok = await routesWrite(all, null);
    if (!ok) throw new Error("Não foi possível gravar as rotas no Firebase.");
    const people = new Set(out.map((c) => c.salespersonSlug)).size;
    return { n: out.length, withDay, placed, free: out.length - withDay, people, kept: keptOut.length };
}
// ---- last visit of each client by this salesperson (28 days; past days are kept on the phone) ----
async function mtRepLastVisits(slug) {
    const key = "mtLV2_" + slug, days = 28;
    let st = {}; try { st = JSON.parse(localStorage.getItem(key) || "{}") || {}; } catch (e) { st = {}; }
    if (!Object.keys(st).length) { try { const old = JSON.parse(localStorage.getItem("mtLV_" + slug) || "{}") || {}; Object.keys(old).forEach((iso) => { if (Array.isArray(old[iso])) st[iso] = { v: old[iso], f: {} }; }); localStorage.removeItem("mtLV_" + slug); } catch (e) { } }
    const keep = {}, need = [];
    for (let i = 1; i <= days; i++) { const d = new Date(); d.setDate(d.getDate() - i); const iso = localDateISO(d); if (st[iso] && st[iso].v && i > 2) keep[iso] = st[iso]; else need.push(iso); }
    await Promise.all(need.map(async (iso) => {
        try {
            const s = await db.doc("visits/" + iso + "_" + slug).get(); const e = (s.exists && s.data().entries) || {};
            const v = Object.keys(e).filter((k) => e[k] && e[k].status === "visited"), f = {};
            v.forEach((k) => { if (Array.isArray(e[k].focus) && e[k].focus.length) f[k] = e[k].focus.filter((x) => x && x.s === "x").map((x) => x.p); });
            keep[iso] = { v, f };
        }
        catch (err) { /* offline: try again next time */ }
    }));
    try { localStorage.setItem(key, JSON.stringify(keep)); } catch (e) { }
    const last = {}, lf = {};
    Object.keys(keep).sort().forEach((iso) => { keep[iso].v.forEach((id) => { last[id] = iso; }); Object.keys(keep[iso].f || {}).forEach((id) => { lf[id] = { d: iso, miss: keep[iso].f[id] }; }); });
    try { window.__mtLF = window.__mtLF || {}; window.__mtLF[slug] = lf; } catch (e) { }
    return last;
}
// ---- sales per client (Kz): this month, last month, average of up to 3 previous months — once a day ----
async function mtClientSales() {
    const today = todayISO();
    try { const c = JSON.parse(localStorage.getItem("mtCliSales") || "null"); if (c && c.day === today) return c.data; } catch (e) { }
    const cur = mtThisMonth(), idx = await mtIndex(false);
    const prev = (idx.salesMonths || []).filter((m) => m < cur).sort().reverse().slice(0, 3);
    const sumOf = async (m) => { const d = await mtGet("metas_sales/cli-" + m, false); if (!d || !Array.isArray(d.rows)) return null; const { data } = mtCliDecode(d.rows), o = {}; data.forEach((r) => { let k = 0; for (let j = 2; j < r.length; j += 4) k += r[j + 2]; if (r[0]) o[r[0]] = (o[r[0]] || 0) + k; }); return o; };
    const [c0, ...ps] = await Promise.all([cur].concat(prev).map(sumOf));
    const have = ps.filter(Boolean), data = {};
    const all = new Set([].concat(...[c0 || {}].concat(have).map((o) => Object.keys(o))));
    const pm = (() => { const [y, m] = cur.split("-").map(Number); return m === 1 ? (y - 1) + "-12" : y + "-" + String(m - 1).padStart(2, "0"); })();
    const lastIsPrev = prev[0] === pm && !!ps[0];
    all.forEach((k) => { const p = have.map((o) => o[k] || 0); data[k] = [Math.round((c0 || {})[k] || 0), Math.round(lastIsPrev ? (ps[0][k] || 0) : 0), Math.round(p.length ? p.reduce((a, b) => a + b, 0) / p.length : 0), c0 ? 1 : 0, have.length]; });
    try { localStorage.setItem("mtCliSales", JSON.stringify({ day: today, data })); } catch (e) { }
    return data;
}
// ---- priority score (weekly cycle) ----
function mtRankClients(clients, ctx) {
    const today = todayISO(), now = new Date(), dom = now.getDate(), dim = new Date(now.getFullYear(), now.getMonth() + 1, 0).getDate();
    const sales = ctx.sales || {}, aging = ctx.aging || {}, last = ctx.last || {}, visits = ctx.visits || {};
    // big clients: top 20% of this list by average sales
    const avgs = clients.map((c) => (sales[mtCode(c.id)] || [])[2] || 0).filter((x) => x > 0).sort((a, b) => b - a);
    const bigMin = avgs.length >= 5 ? avgs[Math.max(0, Math.floor(avgs.length * 0.2) - 1)] : Infinity;
    return clients.map((c) => {
        const k = mtCode(c.id), chips = []; let score = 0;
        const v = visits[c.id], doneToday = v && (v.status === "visited" || v.status === "skipped");
        const lv = last[c.id], ds = lv ? daysBetween(lv, today) : null;
        if (ds == null) { score += 40; chips.push(["Sem visita há +28 dias", "rose"]); }
        else if (ds >= 14) { score += 40; chips.push(["Sem visita há " + ds + " dias", "rose"]); }
        else if (ds >= 7) { score += 25; chips.push(["Sem visita há " + ds + " dias", "amber"]); }
        const a = aging[k];
        if (a && a[3] > 0 && mtOverdue(a) >= 5000) {
            const e = mtEff(a), od = mtOverdue(a);
            if (e[4] + e[5] >= 5000) { score += 30; chips.push(["Vencido " + mtFmtShort(od) + " (+90 dias)", "rose"]); }
            else { score += 20; chips.push(["Vencido " + mtFmtShort(od), "amber"]); }
        }
        const s = sales[k];
        if (s && dom >= 7 && s[3]) {
            if (s[1] > 0 && s[0] <= 0) { score += 20; chips.push(["Ainda não comprou este mês", "amber"]); }
            else if (s[2] > 0 && s[0] > 0 && s[0] / (dom / dim) < 0.5 * s[2]) { score += 10; chips.push(["Compra abaixo do habitual", "amber"]); }
        }
        if (s && s[2] > 0 && s[2] >= bigMin) { score += 10; chips.push(["Cliente grande", "blue"]); }
        const fl = ctx.focus && ctx.focus[c.id];
        if (fl && fl.miss && fl.miss.length) {
            const act = new Set(((typeof window !== "undefined" && window.__mtFocus) || []).map((p) => p.name));
            const miss = fl.miss.filter((n) => act.has(n));
            if (miss.length) chips.push([miss.length <= 2 ? "⭐ Foco em falta: " + miss.join(", ") : "⭐ " + miss.length + " produtos foco em falta", "amber"]);
        }
        return { c, score, chips, doneToday: !!doneToday };
    }).sort((x, y) => (x.doneToday - y.doneToday) || (y.score - x.score) || String(x.c.name).localeCompare(String(y.c.name)));
}
function mtFmtShort(n) { n = Math.abs(n || 0); return n >= 1e6 ? (Math.round(n / 1e5) / 10).toLocaleString("pt-PT") + "M Kz" : n >= 1e3 ? Math.round(n / 1e3).toLocaleString("pt-PT") + " mil Kz" : Math.round(n) + " Kz"; }
const MT_CHIP = { rose: "bg-rose-50 text-rose-700 border-rose-200", amber: "bg-amber-50 text-amber-800 border-amber-200", blue: "bg-blue-50 text-blue-800 border-blue-200" };
// loads last visits + sales once and keeps them for the session
function useMtPriorityData(slug) {
    const [d, setD] = useState({ slug: null, last: null, sales: null });
    useEffect(() => {
        if (!slug) return; let dead = false;
        Promise.all([mtRepLastVisits(slug).catch(() => ({})), mtClientSales().catch(() => ({}))]).then(([last, sales]) => { if (!dead) setD({ slug, last, sales }); });
        return () => { dead = true; };
    }, [slug]);
    return d.slug === slug ? d : { slug, last: null, sales: null };
}
// the list of the day: priorities first (with the reasons), then the rest, visited ones at the bottom
function MtPriorityRoute({ clients, visits, aging, slug, renderCard, skipId, top, weekDone }) {
    const pd = useMtPriorityData(slug);
    const [showRest, setShowRest] = useState(false);
    const [showWeek, setShowWeek] = useState(false);
    const wk = (weekDone || []).filter((c) => c.id !== skipId);
    const N = top || 15;
    if (!pd.last) return mtH("div", { className: "px-4 pt-4 text-center text-stone-400 text-sm" }, "A preparar as prioridades...");
    const ranked = mtRankClients(clients.filter((c) => c.id !== skipId), { last: pd.last, sales: pd.sales || {}, aging: aging || {}, visits: visits || {}, focus: ((typeof window !== "undefined" && window.__mtLF) || {})[slug] });
    const open = ranked.filter((x) => !x.doneToday), done = ranked.filter((x) => x.doneToday);
    const pri = open.filter((x) => x.score > 0).slice(0, N), rest = open.filter((x) => !pri.includes(x));
    const card = (x) => mtH("div", { key: x.c.id },
        x.chips.length > 0 && mtH("div", { className: "flex flex-wrap gap-1 mb-1" }, x.chips.map(([t, tone], i) => mtH("span", { key: i, className: "text-[10px] font-semibold px-1.5 py-0.5 rounded border " + MT_CHIP[tone] }, t))),
        renderCard(x.c));
    const byMarket = (list) => { const g = {}; list.forEach((x) => { const m = mtMk(x.c.market); (g[m] = g[m] || []).push(x); }); return Object.keys(g).sort().map((m) => [m, g[m]]); };
    return mtH("div", null,
        mtH("div", { className: "mx-4 mt-4 bg-white border border-stone-200 rounded-xl p-3" },
            mtH("div", { className: "flex items-center justify-between" },
                mtH("div", { className: "text-sm font-bold text-stone-800" }, "Prioridades de hoje"),
                mtH("div", { className: "text-xs text-stone-500" }, pri.length + " de " + clients.length + " clientes")),
            mtH("div", { className: "text-[11px] text-stone-500 mt-0.5" }, "Ordem pelos dias sem visita, dívidas vencidas e compras do cliente. Pode visitar qualquer outro cliente do mercado.")),
        pri.length === 0 && mtH("div", { className: "mx-4 mt-2 text-center text-emerald-700 text-sm bg-emerald-50 border border-emerald-200 rounded-xl py-4" }, clients.length === 0 && wk.length ? "Todos os clientes do mercado de hoje já foram visitados esta semana." : "Sem prioridades em aberto."),
        pri.length > 0 && mtH("div", { className: "flex flex-col gap-3 px-4 mt-3" }, pri.map(card)),
        rest.length > 0 && mtH("div", { className: "px-4 mt-4" },
            mtH("button", { onClick: () => setShowRest(!showRest), className: "w-full text-left text-xs font-bold text-blue-900 uppercase tracking-wide py-2" }, (showRest ? "▾ " : "▸ ") + "Outros clientes do mercado (" + rest.length + ")"),
            showRest && byMarket(rest).map(([m, list]) => mtH("div", { key: m, className: "mt-2" },
                mtH("div", { className: "text-xs font-bold text-stone-400 uppercase tracking-wide mb-1" }, m + " · " + list.length),
                mtH("div", { className: "flex flex-col gap-2" }, list.map(card))))),
        done.length > 0 && mtH("div", { className: "px-4 mt-4" },
            mtH("div", { className: "text-xs font-bold text-emerald-700 uppercase tracking-wide mb-1" }, "Visitados hoje · " + done.length),
            mtH("div", { className: "flex flex-col gap-2" }, done.map((x) => renderCard(x.c)))),
        wk.length > 0 && mtH("div", { className: "px-4 mt-4" },
            mtH("button", { onClick: () => setShowWeek(!showWeek), className: "w-full text-left text-xs font-bold text-stone-500 uppercase tracking-wide py-2" }, (showWeek ? "▾ " : "▸ ") + "Já visitados esta semana (" + wk.length + ")"),
            showWeek && mtH("div", { className: "flex flex-col gap-2" }, wk.map((c) => mtH("div", { key: c.id },
                pd.last && pd.last[c.id] && mtH("div", { className: "text-[10px] font-semibold text-emerald-700 mb-1" }, "Visitado " + (MT_DAY_SHORT[MT_DAY_ORDER[(new Date(pd.last[c.id] + "T12:00:00").getDay() + 6) % 7]] || "") + " " + pd.last[c.id].split("-").reverse().slice(0, 2).join("/")),
                renderCard(c))))));
}
// no fixed route today: pick the market(s) of the day (remembered for today on this phone)
function MtMarketPicker(props) { return mtH(MtMarketPickerIn, Object.assign({ key: props.slug + "|" + todayISO() }, props)); }
function mtPickedMarkets(slug) { try { return JSON.parse(localStorage.getItem("mtMk_" + todayISO() + "_" + slug) || "[]"); } catch (e) { return []; } }
function MtMarketPickerIn({ clients, slug, visits, aging, renderCard, skipId, onPick }) {
    const key = "mtMk_" + todayISO() + "_" + slug;
    const [sel, setSel] = useState(() => mtPickedMarkets(slug));
    const save = (v) => {
        setSel(v); if (onPick) onPick(v);
        try {
            localStorage.setItem(key, JSON.stringify(v));
            const today = "mtMk_" + todayISO() + "_";
            for (let i = localStorage.length - 1; i >= 0; i--) { const k = localStorage.key(i); if (k && k.startsWith("mtMk_") && !k.startsWith(today)) localStorage.removeItem(k); }
        } catch (e) { }
    };
    const markets = useMemo(() => { const g = {}; clients.forEach((c) => { const m = mtMk(c.market); g[m] = (g[m] || 0) + 1; }); return Object.entries(g).sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0])); }, [clients]);
    const chosen = clients.filter((c) => sel.includes(mtMk(c.market)));
    return mtH("div", null,
        mtH("div", { className: "mx-4 mt-4 bg-white border border-stone-200 rounded-xl p-3" },
            mtH("div", { className: "text-sm font-bold text-stone-800" }, "Mercado de hoje"),
            mtH("div", { className: "text-[11px] text-stone-500 mb-2" }, "Sem rota fixa hoje: escolha o(s) mercado(s) onde vai trabalhar."),
            mtH("div", { className: "flex flex-wrap gap-1.5" }, markets.map(([m, n]) => {
                const on = sel.includes(m);
                return mtH("button", { key: m, onClick: () => save(on ? sel.filter((x) => x !== m) : sel.concat([m])), className: `text-xs font-semibold px-2.5 py-1.5 rounded-full border ${on ? "bg-blue-900 text-white border-blue-900" : "bg-white text-stone-700 border-stone-300"}` }, m + " · " + n);
            }))),
        chosen.length > 0 && mtH(MtPriorityRoute, { clients: chosen, visits, aging, slug, renderCard, skipId }));
}
// ---- coverage: % of each salesperson's clients visited within the cycle (from the overdue report data) ----
function MtCoverageSummary({ clients, overdue }) {
    const [open, setOpen] = useState(false);
    const rows = useMemo(() => {
        const tot = {}, late = {};
        clients.forEach((c) => { const k = c.salesperson; tot[k] = tot[k] || { name: k, sup: c.supervisor, n: 0, late: 0, never: 0 }; tot[k].n++; });
        (overdue || []).forEach((o) => { const t = tot[o.salesperson]; if (t) { t.late++; if (o.daysSince == null) t.never++; } });
        return Object.values(tot).map((t) => Object.assign(t, { pct: t.n ? Math.round(((t.n - t.late) / t.n) * 100) : 0 })).sort((a, b) => a.pct - b.pct || b.n - a.n);
    }, [clients, overdue]);
    const N = clients.length, L = (overdue || []).length, P = N ? Math.round(((N - L) / N) * 100) : 0;
    const tone = (p) => (p >= 80 ? "text-emerald-700" : p >= 50 ? "text-amber-700" : "text-rose-700");
    return mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3 mb-3" },
        mtH("div", { className: "flex items-center justify-between" },
            mtH("div", null, mtH("div", { className: "text-sm font-bold text-stone-800" }, "Cobertura"), mtH("div", { className: "text-[11px] text-stone-500" }, "Clientes visitados dentro do ciclo (7 dias)")),
            mtH("div", { className: "text-2xl font-bold " + tone(P) }, P + "%")),
        mtH("button", { onClick: () => setOpen(!open), className: "text-xs font-semibold text-blue-900 mt-2" }, (open ? "▾ " : "▸ ") + "Por vendedor (" + rows.length + ")"),
        open && mtH("div", { className: "mt-2 flex flex-col" }, rows.map((r) => mtH("div", { key: r.name, className: "flex items-center justify-between gap-2 py-1.5 border-b border-stone-100 last:border-0" },
            mtH("div", { className: "min-w-0" }, mtH("div", { className: "text-xs font-semibold text-stone-800 truncate" }, r.name), mtH("div", { className: "text-[10px] text-stone-500" }, r.sup + " · " + r.n + " clientes · " + r.late + " em atraso" + (r.never ? " (" + r.never + " sem visita em 30 dias)" : ""))),
            mtH("div", { className: "text-sm font-bold shrink-0 " + tone(r.pct) }, r.pct + "%")))));
}
// any other client of this salesperson (search, grouped by market) — collapsed under the day's list
function MtOtherClients({ clients, exclude, renderCard, skipId, title, startOpen }) {
    const [open, setOpen] = useState(!!startOpen);
    const [q, setQ] = useState("");
    const ex = useMemo(() => new Set((exclude || []).map((c) => c.id)), [exclude]);
    const list = useMemo(() => {
        const Q = q.trim().toLowerCase();
        return clients.filter((c) => !ex.has(c.id) && c.id !== skipId && (!Q || String(c.name).toLowerCase().includes(Q) || String(c.market).toLowerCase().includes(Q) || String(c.oldCode || "").toLowerCase().includes(Q) || String(c.id).includes(Q)));
    }, [clients, ex, q, skipId]);
    const groups = useMemo(() => { const g = {}; list.forEach((c) => { const m = mtMk(c.market); (g[m] = g[m] || []).push(c); }); return Object.keys(g).sort().map((m) => [m, g[m]]); }, [list]);
    if (!clients.length) return null;
    return mtH("div", { className: "px-4 mt-5 mb-4" },
        mtH("button", { onClick: () => setOpen(!open), className: "w-full text-left text-xs font-bold text-blue-900 uppercase tracking-wide py-2 border-t border-stone-200" }, (open ? "▾ " : "▸ ") + (title || "Visitar cliente de outro mercado")),
        open && mtH("div", null,
            mtH("input", { type: "text", value: q, onChange: (e) => setQ(e.target.value), placeholder: "Procurar por cliente, código ou mercado...", className: "w-full border border-stone-300 rounded-lg px-3 py-2 text-sm mb-2" }),
            q.trim() === "" && list.length > 60 ? mtH("div", { className: "text-[11px] text-stone-400 mb-2" }, list.length + " clientes — escreva para procurar, ou abra um mercado abaixo.") : null,
            groups.map(([m, l]) => mtH(MtMarketGroup, { key: m, market: m, list: l, renderCard, startOpen: q.trim() !== "" })),
            list.length === 0 && mtH("div", { className: "text-center text-stone-400 text-sm py-6" }, "Nenhum cliente encontrado.")));
}
function MtMarketGroup({ market, list, renderCard, startOpen }) {
    const [open, setOpen] = useState(!!startOpen);
    useEffect(() => { setOpen(!!startOpen); }, [startOpen]);
    return mtH("div", { className: "mb-2" },
        mtH("button", { onClick: () => setOpen(!open), className: "w-full flex items-center justify-between text-xs font-bold text-stone-500 uppercase tracking-wide py-1.5" },
            mtH("span", null, (open ? "▾ " : "▸ ") + market), mtH("span", { className: "text-stone-400" }, list.length)),
        open && mtH("div", { className: "flex flex-col gap-2" }, list.map(renderCard)));
}
// ======================= PLANO DE MERCADOS: which days each salesperson works each market =======================
// The plan lives in the route itself (the days of each client). Saving a plan for a salesperson:
// every client of a market gets all the days of that market (the whole market shows on each of those days,
// minus the clients already visited that week); markets with no days become "escolha livre".
const MT_WEEK = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const MT_DAY_SHORT = { Monday: "Seg", Tuesday: "Ter", Wednesday: "Qua", Thursday: "Qui", Friday: "Sex", Saturday: "Sáb" };
function mtPlanOf(clients) {
    const p = {};
    (clients || []).forEach((c) => {
        if (!c.salespersonSlug || c.weekLabel) return;   // Week A/B clients keep their own day: not part of the market plan
        const o = p[c.salespersonSlug] || (p[c.salespersonSlug] = { name: c.salesperson, sup: c.supervisor, markets: {} });
        const mk = mtMk(c.market);
        const m = o.markets[mk] || (o.markets[mk] = { n: 0, days: {} }); m.n++;
        mtDaysOf(c).forEach((x) => { const dd = mtParseDay(x).dayOfWeek; if (dd) m.days[dd] = (m.days[dd] || 0) + 1; });
    });
    return p;
}
// spec: { slug: { MARKET: [days] } } — complete for each salesperson listed
async function mtApplyPlan(spec) {
    let server = [];
    try { const d = await routesRead("server"); server = d ? d.data : []; }
    catch (e) { throw new Error("Sem ligação ao servidor. Tente outra vez com internet."); }
    let out = server.map((c) => Object.assign({}, c));
    let kept = 0, moved = 0, freed = 0;
    out.forEach((c) => {
        const sp = spec[c.salespersonSlug]; if (!sp || c.weekLabel) return;
        const days = MT_DAY_ORDER.filter((d) => (sp[mtMk(c.market)] || []).includes(d));
        const before = (c.weekLabel ? mtDaysOf(c) : (mtMarketDays(server)[mtMkKey(c)] || [])).join();
        mtSetDays(c, days); c.weekLabel = null; c.cycleType = mtCycleOf(null, c.cycleType);
        if (!days.length) { if (before) freed++; } else if (before === days.join()) kept++; else moved++;
    });
    out = mtCompactList(out);
    const size = payloadBytes({ data: out });
    if (size > BIG_LIST_LIMIT_BYTES) throw new Error("Lista demasiado grande (" + fmtKB(size) + "). Nada foi alterado.");
    const v = String(Date.now());
    let ok = await routesWrite(out, v);
    if (ok) await fsSet("settings/app", { routesVersion: v }, true);
    else ok = await routesWrite(out, null);
    if (!ok) throw new Error("Não foi possível gravar no Firebase.");
    return { kept, moved, freed, people: Object.keys(spec).length };
}
function mtPlanDiff(clients, spec) {
    const cur = mtPlanOf(clients), lines = [];
    Object.entries(spec).forEach(([slug, sp]) => {
        const o = cur[slug]; if (!o) return;
        Object.entries(o.markets).forEach(([mk, m]) => {
            const before = MT_WEEK.filter((d) => m.days[d]), after = MT_WEEK.filter((d) => (sp[mk] || []).includes(d));
            if (before.join() !== after.join()) lines.push(o.name + " · " + mk + " (" + m.n + "): " + (before.map((d) => MT_DAY_SHORT[d]).join("/") || "sem dia") + " → " + (after.map((d) => MT_DAY_SHORT[d]).join("/") || "sem dia (escolha livre)"));
        });
    });
    return lines;
}
function MtMarketPlan({ clients, mode, last }) {
    const imp = mode === "import";
    const plan = useMemo(() => mtPlanOf(clients), [clients]);
    const people = useMemo(() => Object.entries(plan).sort((a, b) => String(a[1].sup).localeCompare(String(b[1].sup)) || a[1].name.localeCompare(b[1].name)), [plan]);
    const [slug, setSlug] = useState("");
    const [edit, setEdit] = useState(null); // { MARKET: [days] } for the chosen salesperson
    const [msg, setMsg] = useState(null);
    const [busy, setBusy] = useState(false);
    const [preview, setPreview] = useState(null); // { spec, lines } from an Excel plan
    const pick = (s) => { setSlug(s); setMsg(null); setPreview(null); const o = plan[s]; if (!o) return setEdit(null); const e = {}; Object.entries(o.markets).forEach(([mk, m]) => { e[mk] = MT_WEEK.filter((d) => m.days[d]); }); setEdit(e); };
    const toggle = (mk, d) => { const e = Object.assign({}, edit); const cur = e[mk] || []; e[mk] = cur.includes(d) ? cur.filter((x) => x !== d) : cur.concat([d]); setEdit(e); };
    const apply = async (spec, what) => {
        setBusy(true); setMsg({ type: "info", text: "A gravar o plano..." }); await mtTick();
        try { const r = await mtApplyPlan(spec); if (what === "Plano") mtStampImport("plano", (preview && preview.file) || ""); setMsg({ type: "ok", text: what + " gravado. " + r.kept + " clientes mantêm os dias, " + r.moved + " mudaram de dias, " + r.freed + " ficaram em escolha livre. Os telemóveis atualizam sozinhos." }); setPreview(null); }
        catch (e) { setMsg({ type: "err", text: String(e.message || e) }); }
        setBusy(false);
    };
    const exportPlan = () => { if (!window.XLSX) { needLib("xlsx").then(() => exportPlan()).catch(libFail); return; }
        const aoa = [["Supervisor", "Sales Person Name", "Route Day", "Market", "Clientes"]];
        people.forEach(([s, o]) => {
            const rows = [];
            Object.entries(o.markets).forEach(([mk, m]) => MT_WEEK.forEach((d) => { if (m.days[d]) rows.push([o.sup, o.name, d, mk, m.days[d]]); }));
            rows.sort((a, b) => MT_WEEK.indexOf(a[2]) - MT_WEEK.indexOf(b[2]) || a[3].localeCompare(b[3])).forEach((r) => aoa.push(r));
        });
        const wb = XLSX.utils.book_new(), ws = XLSX.utils.aoa_to_sheet(aoa); ws["!cols"] = [{ wch: 16 }, { wch: 34 }, { wch: 12 }, { wch: 28 }, { wch: 9 }];
        XLSX.utils.book_append_sheet(wb, ws, "Plano de mercados"); XLSX.writeFile(wb, "Plano_de_mercados.xlsx");
    };
    const importPlan = async (f) => {
        setMsg(null); setPreview(null);
        try {
            const wb = await mtReadBook(f); let found = null;
            for (const sn of wb.SheetNames) { const rows = mtSheetRows(wb.Sheets[sn], 20); const H = mtFindHeader(rows, { sel: ["SALES PERSON NAME", "SALES PERSON", "VENDEDOR"], day: ["ROUTE DAY", "DIA", "DAY"], mk: ["MARKET", "MERCADO"] }); if (H) { found = { rows, H }; break; } }
            if (!found) throw new Error("Não encontrei as colunas Sales Person Name, Route Day e Market.");
            const { rows, H } = found, X = H.idx, cell = (r, j) => String(r[j] == null ? "" : r[j]).trim();
            const bySlug = {}; people.forEach(([s, o]) => { bySlug[s] = 1; });
            const spec = {}, unknown = new Set(), badDay = new Set(); let lastSel = "", lastDay = "";
            for (let i = H.i + 1; i < rows.length; i++) {
                const r = rows[i] || []; let sel = cell(r, X.sel), day = cell(r, X.day); const mk = cell(r, X.mk) ? mtMk(cell(r, X.mk)) : "";
                if (/^GRAND TOTAL|^TOTAL/i.test(sel)) break;
                if (sel) { if (sel !== lastSel) lastDay = ""; lastSel = sel; } else sel = lastSel;   // merged cells: same as the row above
                if (day) lastDay = day; else day = lastDay;
                if (!sel || !mk) continue;
                const s = slugify(sel); if (!bySlug[s]) { unknown.add(sel); continue; }
                const d = mtParseDay(day).dayOfWeek; if (!d || !MT_WEEK.includes(d)) { badDay.add(day || "(vazio)"); continue; }
                const o = spec[s] || (spec[s] = {}); const l = o[mk] || (o[mk] = []); if (!l.includes(d)) l.push(d);
            }
            if (!Object.keys(spec).length) throw new Error("Nenhuma linha válida no ficheiro.");
            const lines = mtPlanDiff(clients, spec);
            const notIn = []; Object.keys(spec).forEach((s) => Object.keys(spec[s]).forEach((mk) => { if (!plan[s].markets[mk]) notIn.push(plan[s].name + " · " + mk); }));
            setPreview({ spec, lines, unknown: [...unknown], badDay: [...badDay], notIn, file: f.name });
        } catch (e) { setMsg({ type: "err", text: String(e.message || e) }); }
    };
    const o = plan[slug];
    const dirty = o && edit && Object.entries(o.markets).some(([mk, m]) => MT_WEEK.filter((d) => m.days[d]).join() !== MT_WEEK.filter((d) => (edit[mk] || []).includes(d)).join());
    const sel = "w-full border border-stone-300 rounded-lg px-2 py-2.5 text-sm bg-white";
    return mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-4" + (imp ? "" : " mt-2") },
        mtH("div", { className: "font-bold text-stone-800" }, "Plano de mercados"),
        imp && last,
        imp && mtH("div", { className: "text-xs text-stone-500 mt-1 mb-1" }, "Excel com Sales Person Name, Route Day e Market. Antes de gravar, a app mostra o que vai mudar. Para mudar um vendedor à mão: \uD83D\uDDD3\uFE0F Rotas."),
        !imp && mtH("div", { className: "text-xs text-stone-500 mt-1 mb-3" }, "Os dias em que cada vendedor trabalha cada mercado. Todos os clientes do mercado aparecem em cada um desses dias; quem já foi visitado nessa semana sai da lista dos dias seguintes. Mercado sem dia = escolha livre."),
        !imp && mtH("select", { value: slug, onChange: (e) => pick(e.target.value), className: sel },
            mtH("option", { value: "" }, "— escolher vendedor —"),
            people.map(([s, p]) => mtH("option", { key: s, value: s }, p.name + "  (" + p.sup + ")"))),
        !imp && o && edit && mtH("div", { className: "mt-3" },
            mtH("div", { className: "grid gap-1 text-[10px] font-bold text-stone-400 uppercase mb-1", style: { gridTemplateColumns: "1fr repeat(6, 2rem)" } }, mtH("div", null, "Mercado"), MT_WEEK.map((d) => mtH("div", { key: d, className: "text-center" }, MT_DAY_SHORT[d]))),
            Object.entries(o.markets).sort((a, b) => b[1].n - a[1].n || a[0].localeCompare(b[0])).map(([mk, m]) => mtH("div", { key: mk, className: "grid gap-1 items-center py-1 border-b border-stone-100", style: { gridTemplateColumns: "1fr repeat(6, 2rem)" } },
                mtH("div", { className: "min-w-0" }, mtH("div", { className: "text-xs font-semibold text-stone-800 truncate" }, mk), mtH("div", { className: "text-[10px] text-stone-400" }, m.n + " clientes" + ((edit[mk] || []).length ? "" : " · livre"))),
                MT_WEEK.map((d) => { const on = (edit[mk] || []).includes(d); return mtH("button", { key: d, onClick: () => toggle(mk, d), className: `h-8 rounded-md text-[11px] font-bold border ${on ? "bg-blue-900 text-white border-blue-900" : "bg-white text-stone-300 border-stone-200"}` }, on ? "✓" : ""); }))),
            mtH("button", { onClick: () => apply({ [slug]: edit }, "Plano de " + o.name), disabled: busy || !dirty, className: "w-full mt-3 bg-blue-900 disabled:bg-stone-300 text-white rounded-lg py-2.5 font-semibold" }, dirty ? "Guardar plano de " + o.name : "Sem alterações")),
        !imp && mtH("button", { onClick: exportPlan, className: "w-full mt-4 bg-white border-2 border-blue-900 text-blue-900 rounded-lg py-2.5 text-sm font-semibold" }, "Exportar plano (Excel)"),
        !imp && mtH("div", { className: "text-[10px] text-stone-400 mt-1" }, "Para importar o plano em Excel: \uD83D\uDCE5 Importar \u203A Plano de mercados."),
        imp && mtH("div", { className: "grid grid-cols-2 gap-2 mt-2" },
            mtH("button", { onClick: exportPlan, className: "bg-white border-2 border-blue-900 text-blue-900 rounded-lg py-2.5 text-sm font-semibold" }, "Exportar plano"),
            mtH("label", { className: "bg-white border-2 border-blue-900 text-blue-900 rounded-lg py-2.5 text-sm font-semibold text-center cursor-pointer" }, "Importar plano",
                mtH("input", { type: "file", accept: ".xlsx,.xls", className: "hidden", onChange: (e) => { const f = e.target.files && e.target.files[0]; e.target.value = ""; if (f) importPlan(f); } }))),
        imp && mtH("div", { className: "text-[10px] text-stone-400 mt-1" }, "Excel com Sales Person Name, Route Day e Market (como o exportado). Só os vendedores que estão no ficheiro mudam; os mercados deles que não estão no ficheiro ficam em escolha livre."),
        preview && mtH("div", { className: "mt-3 bg-amber-50 border border-amber-200 rounded-lg p-3 text-xs text-amber-900" },
            mtH("div", { className: "font-bold mb-1" }, "O que vai mudar (" + Object.keys(preview.spec).length + " vendedores)"),
            preview.lines.length ? preview.lines.map((l, i) => mtH("div", { key: i }, "• " + l)) : mtH("div", null, "Nada muda: o plano é igual ao atual."),
            preview.notIn.length > 0 && mtH("div", { className: "mt-1" }, "Mercados sem clientes desse vendedor (ignorados): " + preview.notIn.join(", ")),
            preview.unknown.length > 0 && mtH("div", { className: "mt-1" }, "Vendedores não encontrados: " + preview.unknown.join(", ")),
            preview.badDay.length > 0 && mtH("div", { className: "mt-1" }, "Dias não reconhecidos: " + preview.badDay.join(", ")),
            preview.lines.length > 0 && mtH("div", { className: "grid grid-cols-2 gap-2 mt-2" },
                mtH("button", { onClick: () => setPreview(null), className: "bg-white border border-stone-300 rounded-lg py-2 font-semibold text-stone-700" }, "Cancelar"),
                mtH("button", { onClick: () => apply(preview.spec, "Plano"), disabled: busy, className: "bg-blue-900 text-white rounded-lg py-2 font-semibold" }, "Aplicar"))),
        mtH(MtMsg, { m: msg }));
}
// ======================= CLIENTES POR DECIDIR / MUDAR VENDEDOR =======================
// salespeople that can receive clients: everyone in the team or in the client list
async function mtSellerChoices() {
    const raw = await mtTeamRaw(true), cust = raw[MT_CUST_KEY] || {};
    const n = {}; Object.values(cust).forEach((v) => { n[v] = (n[v] || 0) + 1; });
    Object.keys(raw).forEach((k) => { if (!mtIsReserved(k) && !(k in n)) n[k] = 0; });
    return Object.entries(n).sort((a, b) => a[0].localeCompare(b[0]));
}
// assign clients to salespeople (rows: route rows with .sel = new salesperson), then route + data follow
async function mtAssignClients(rows, opts) {
    const o = opts || {};
    const raw = Object.assign({}, await mtTeamRaw(true));
    const cust = Object.assign({}, raw[MT_CUST_KEY] || {}), oldCust = Object.assign({}, cust);
    rows.forEach((r) => { cust[r.id] = r.sel; });
    (o.ignore || []).forEach((c) => { delete cust[c]; });
    raw[MT_CUST_KEY] = cust;
    if (o.alias) raw[MT_ALIAS_KEY] = Object.assign({}, raw[MT_ALIAS_KEY] || {}, o.alias);
    if (o.ignore && o.ignore.length) { const ig = Object.assign({}, raw[MT_IGNORE_KEY] || {}); o.ignore.forEach((c) => { ig[c] = 1; }); raw[MT_IGNORE_KEY] = ig; }
    await mtPutTeam(raw);
    let t = "";
    if (rows.length) { try { const rr = await mtSaveRouteFromClientList(rows); t += rr.withDay + " com dia fixo na rota, " + rr.free + " em escolha livre."; } catch (e) { t += "⚠ Rotas: " + String(e.message || e); } }
    try { const re = await mtReapplyClients(); const td = await mtAutoTidyTeam(oldCust); const tt = mtTidyText(td); if (re.recalc && re.recalc.length) t += "\nMetas recalculadas: " + re.recalc.map(mtMonthLabel).join(", ") + "."; if (tt) t += "\n" + tt; } catch (e) { }
    return t;
}
function MtClientReview({ review, onDone }) {
    const [sellers, setSellers] = useState([]);
    const [pick, setPick] = useState({}); // key -> salesperson | "__NEW__" | "__IGN__"
    const [busy, setBusy] = useState(false);
    const [msg, setMsg] = useState(null);
    useEffect(() => { mtSellerChoices().then(setSellers).catch(() => { }); }, []);
    const sel = "w-full border border-stone-300 rounded-lg px-2 py-2 text-sm bg-white mt-1";
    const opts = (extra) => [mtH("option", { key: "", value: "" }, "— escolher —")].concat(extra, sellers.map(([s, n]) => mtH("option", { key: s, value: s }, s + (n ? " (" + n + " clientes)" : ""))));
    const save = async () => {
        const rows = [], ignore = [], alias = {};
        review.unknown.forEach((u) => {
            const v = pick["u|" + u.name]; if (!v) return;
            if (v === "__IGN__") { u.rows.forEach((r) => ignore.push(r.id)); return; }
            const target = v === "__NEW__" ? u.name : v;
            alias[slugify(u.name)] = target;
            u.rows.forEach((r) => rows.push(Object.assign({}, r, { sel: target, sup: v === "__NEW__" ? r.sup : "" })));
        });
        review.noSel.forEach((r) => { const v = pick["c|" + r.id]; if (!v) return; if (v === "__IGN__") ignore.push(r.id); else rows.push(Object.assign({}, r, { sel: v, sup: "" })); });
        if (!rows.length && !ignore.length) return setMsg({ type: "err", text: "Escolha pelo menos uma opção." });
        setBusy(true); setMsg({ type: "info", text: "A gravar..." }); await mtTick();
        try {
            const t = await mtAssignClients(rows, { alias, ignore });
            onDone(rows.length + " clientes atribuídos" + (ignore.length ? ", " + ignore.length + " ignorados (não voltam a ser perguntados)" : "") + ".\n" + t);
        } catch (e) { setMsg({ type: "err", text: String(e.message || e) }); setBusy(false); }
    };
    const nUnk = review.unknown.reduce((a, u) => a + u.rows.length, 0);
    return mtH("div", { className: "bg-amber-50 border-2 border-amber-300 rounded-xl p-4" },
        mtH("div", { className: "font-bold text-amber-900" }, "Clientes por decidir (" + (review.noSel.length + nUnk) + ")"),
        mtH("div", { className: "text-xs text-amber-800 mt-1 mb-2" }, "Estes clientes ainda não entraram na lista. Escolha o vendedor, ou “ignorar” para contas que não são clientes de visita. A escolha fica gravada para as próximas importações."),
        review.unknown.map((u) => mtH("div", { key: u.name, className: "bg-white border border-amber-200 rounded-lg p-2 mb-2" },
            mtH("div", { className: "text-xs font-semibold text-stone-800" }, "Vendedor desconhecido: “" + u.name + "” · " + u.rows.length + " cliente(s)"),
            mtH("div", { className: "text-[10px] text-stone-500" }, u.rows.slice(0, 3).map((r) => r.name || r.id).join(", ") + (u.rows.length > 3 ? "…" : "")),
            mtH("select", { value: pick["u|" + u.name] || "", onChange: (e) => setPick(Object.assign({}, pick, { ["u|" + u.name]: e.target.value })), className: sel },
                opts([mtH("option", { key: "__NEW__", value: "__NEW__" }, "Manter “" + u.name + "” como vendedor novo"), mtH("option", { key: "__IGN__", value: "__IGN__" }, "Ignorar estes clientes")])))),
        review.noSel.length > 0 && mtH("div", { className: "text-[11px] font-bold text-amber-900 uppercase tracking-wide mt-2 mb-1" }, "Sem vendedor"),
        review.noSel.map((r) => mtH("div", { key: r.id, className: "bg-white border border-amber-200 rounded-lg p-2 mb-2" },
            mtH("div", { className: "text-xs font-semibold text-stone-800" }, (r.name || "Cliente") + " · SAP " + r.id),
            mtH("div", { className: "text-[10px] text-stone-500" }, (r.market || "") + (r.ch ? " · " + r.ch : "")),
            mtH("select", { value: pick["c|" + r.id] || "", onChange: (e) => setPick(Object.assign({}, pick, { ["c|" + r.id]: e.target.value })), className: sel },
                opts([mtH("option", { key: "__IGN__", value: "__IGN__" }, "Ignorar (não é cliente de visita)")])))),
        mtH("button", { onClick: save, disabled: busy, className: "w-full bg-amber-600 disabled:bg-stone-300 text-white rounded-lg py-2.5 font-semibold mt-1" }, "Guardar decisões"),
        mtH(MtMsg, { m: msg }));
}
// one client to another salesperson (debts, sales, fulfilment, route and targets follow)
function MtChangeSeller() {
    const [open, setOpen] = useState(false);
    const [data, setData] = useState(null); // { list: [{id,name,market,sel,prim}], sellers }
    const [q, setQ] = useState("");
    const [chosen, setChosen] = useState(null);
    const [to, setTo] = useState("");
    const [busy, setBusy] = useState(false);
    const [msg, setMsg] = useState(null);
    const load = async () => {
        const [raw, sellers] = await Promise.all([mtTeamRaw(true), mtSellerChoices()]);
        const cust = raw[MT_CUST_KEY] || {}, prim = raw[MT_PRIM_KEY] || {};
        let route = []; try { const d = await routesRead(); route = (d && d.data) || []; } catch (e) { }
        const r = {}; route.forEach((c) => { r[mtCode(c.id)] = c; });
        const list = Object.entries(cust).map(([id, sel]) => { const c = r[id] || {}; return { id, sel, name: c.name || "", market: c.market || "", phone: c.phone || "", prim: prim[id] || c.oldCode || "", ch: c.routeChannel || "" }; });
        setData({ list, sellers });
    };
    useEffect(() => { if (open && !data) load().catch((e) => setMsg({ type: "err", text: String(e.message || e) })); }, [open]);
    const Q = mtNorm(q);
    const hits = data && Q.length >= 2 ? data.list.filter((c) => mtNorm(c.name).includes(Q) || c.id.includes(Q) || mtNorm(c.prim).includes(Q)).slice(0, 20) : [];
    const save = async () => {
        if (!chosen || !to || to === chosen.sel) return;
        setBusy(true); setMsg({ type: "info", text: "A gravar..." }); await mtTick();
        try {
            const t = await mtAssignClients([{ id: chosen.id, prim: chosen.prim, name: chosen.name, market: chosen.market, phone: chosen.phone, sup: "", sel: to, day: "", ch: "" }]);
            setMsg({ type: "ok", text: (chosen.name || chosen.id) + ": " + chosen.sel + " → " + to + ".\nDívidas, vendas, cumprimento e rota passam para o novo vendedor. " + t });
            setChosen(null); setTo(""); setData(null); load();
        } catch (e) { setMsg({ type: "err", text: String(e.message || e) }); }
        setBusy(false);
    };
    return mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-4" },
        mtH("button", { onClick: () => setOpen(!open), className: "w-full flex items-center justify-between" },
            mtH("span", { className: "font-bold text-stone-800" }, "Mudar vendedor de um cliente"), mtH("span", { className: "text-stone-400 text-sm" }, open ? "▾" : "▸")),
        open && mtH("div", { className: "mt-2" },
            mtH("div", { className: "text-xs text-stone-500 mb-2" }, "Procure o cliente, escolha o novo vendedor e grave. Dívidas, vendas, cumprimento, rota e metas passam automaticamente."),
            !data ? mtH("div", { className: "text-sm text-stone-400" }, "A carregar...") : mtH(React.Fragment, null,
                mtH("input", { value: q, onChange: (e) => { setQ(e.target.value); setChosen(null); }, placeholder: "Nome, código SAP ou Primavera", className: "w-full border border-stone-300 rounded-lg px-3 py-2 text-sm" }),
                !chosen && hits.map((c) => mtH("button", { key: c.id, onClick: () => { setChosen(c); setTo(""); setMsg(null); }, className: "w-full text-left py-2 border-b border-stone-100" },
                    mtH("div", { className: "text-xs font-semibold text-stone-800" }, c.name || "(sem nome)"),
                    mtH("div", { className: "text-[10px] text-stone-500" }, "SAP " + c.id + (c.prim ? " · Primavera " + c.prim : "") + " · " + c.sel + (c.market ? " · " + c.market : "")))),
                chosen && mtH("div", { className: "mt-2 bg-stone-50 border border-stone-200 rounded-lg p-2" },
                    mtH("div", { className: "text-xs font-semibold text-stone-800" }, chosen.name || chosen.id),
                    mtH("div", { className: "text-[10px] text-stone-500 mb-1" }, "Vendedor atual: " + chosen.sel + (chosen.market ? " · " + chosen.market : "")),
                    mtH("select", { value: to, onChange: (e) => setTo(e.target.value), className: "w-full border border-stone-300 rounded-lg px-2 py-2 text-sm bg-white" },
                        mtH("option", { value: "" }, "— novo vendedor —"), data.sellers.filter(([s]) => s !== chosen.sel).map(([s, n]) => mtH("option", { key: s, value: s }, s + (n ? " (" + n + " clientes)" : "")))),
                    mtH("div", { className: "grid grid-cols-2 gap-2 mt-2" },
                        mtH("button", { onClick: () => setChosen(null), className: "bg-white border border-stone-300 rounded-lg py-2 text-sm font-semibold text-stone-700" }, "Cancelar"),
                        mtH("button", { onClick: save, disabled: busy || !to, className: "bg-blue-900 disabled:bg-stone-300 text-white rounded-lg py-2 text-sm font-semibold" }, "Gravar"))))),
        mtH(MtMsg, { m: msg }));
}

// ======================= TODAS AS ENCOMENDAS: produtos mais encomendados (orders entered in the app) =======================
// history rows: { clientId, client, orderItems: [{ product, quantity, valueKz }] } for the chosen dates — no extra reads
function MtTopOrdered({ history, clients, chan, setChan }) {
    const [all, setAll] = useState(false);
    const chOf = useMemo(() => { const m = {}; (clients || []).forEach((c) => { m[c.id] = lgTabOf(c.routeChannel); }); return m; }, [clients]);
    const rowCh = (r) => chOf[r.clientId] || "outros";
    const present = new Set((history || []).map(rowCh));
    const CH = [["all", "Todos"], ["informal", "Informal Luanda"], ["prov", "Prov\u00EDncias"], ["cashvan", "Cash Van"], ["formal", "Formal"], ["outros", "Outros"]].filter(([k]) => k === "all" || present.has(k));
    const ch = CH.some(([k]) => k === chan) ? chan : "all";
    const rows = ch === "all" ? (history || []) : (history || []).filter((r) => rowCh(r) === ch);
    const by = {};
    rows.forEach((r) => (r.orderItems || []).forEach((it) => {
        const name = String(it.product || "").replace(/\s+/g, " ").trim(); if (!name) return;
        const o = by[name.toUpperCase()] || (by[name.toUpperCase()] = { name, q: 0, kz: 0, cl: new Set(), n: 0 });
        o.q += Number(it.quantity) || 0; o.kz += Number(it.valueKz) || 0; o.cl.add(r.clientId || r.client); o.n++;
    }));
    const list = Object.values(by).sort((a, b) => b.q - a.q || b.kz - a.kz);
    const totQ = list.reduce((a, o) => a + o.q, 0), totKz = list.reduce((a, o) => a + o.kz, 0), max = list.length ? list[0].q : 1;
    const shown = all ? list : list.slice(0, 20);
    const exportX = () => { if (!window.XLSX) { needLib("xlsx").then(() => exportX()).catch(libFail); return; }
        const aoa = [["#", "Produto", "Caixas", "Valor (Kz)", "% caixas", "Clientes", "Encomendas"]];
        list.forEach((o, i) => aoa.push([i + 1, o.name, o.q, Math.round(o.kz), totQ ? Math.round(o.q / totQ * 1000) / 10 : 0, o.cl.size, o.n]));
        const wb = XLSX.utils.book_new(), ws = XLSX.utils.aoa_to_sheet(aoa); ws["!cols"] = [{ wch: 4 }, { wch: 44 }, { wch: 9 }, { wch: 14 }, { wch: 9 }, { wch: 9 }, { wch: 11 }];
        XLSX.utils.book_append_sheet(wb, ws, "Mais encomendados"); XLSX.writeFile(wb, "Produtos_mais_encomendados_" + todayISO() + ".xlsx");
    };
    return mtH("div", { className: "px-4 mb-3 flex flex-col gap-3" },
        CH.length > 2 && mtH("div", { className: "flex gap-1.5 overflow-x-auto -mx-4 px-4 pb-1" }, CH.map(([k, l]) => mtH("button", { key: k, onClick: () => setChan(k), className: `shrink-0 text-xs font-semibold px-3 py-1.5 rounded-full border ${ch === k ? "bg-blue-900 text-white border-blue-900" : "bg-white text-stone-600 border-stone-300"}` }, l))),
        mtH("div", { className: "bg-white border border-stone-200 rounded-xl p-3" },
            mtH("div", { className: "flex items-baseline justify-between mb-2" },
                mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide" }, "Produtos mais encomendados"),
                mtH("div", { className: "text-[11px] text-stone-500" }, mtFmt(totQ) + " cx · " + mtFmtM(totKz))),
            !list.length ? mtH("div", { className: "text-center text-stone-400 text-sm py-6" }, "Sem encomendas neste período.") :
                shown.map((o, i) => mtH("div", { key: o.name, className: "py-2 border-b border-stone-100 last:border-0" },
                    mtH("div", { className: "flex gap-2 items-start" },
                        mtH("div", { className: "w-6 text-xs font-bold text-stone-400 shrink-0 pt-0.5" }, i + 1),
                        mtH("div", { className: "min-w-0 flex-1" },
                            mtH("div", { className: "text-xs font-semibold text-stone-800 leading-snug" }, o.name),
                            mtH("div", { className: "text-[11px] text-stone-500 mt-0.5" }, o.cl.size + (o.cl.size === 1 ? " cliente" : " clientes") + " · " + mtFmtM(o.kz) + " · " + (totQ ? (Math.round(o.q / totQ * 1000) / 10).toLocaleString("pt-PT") : 0) + "%"),
                            mtH("div", { className: "h-1.5 bg-stone-100 rounded-full mt-1 overflow-hidden" }, mtH("div", { className: "h-full bg-amber-500 rounded-full", style: { width: Math.max(2, o.q / max * 100) + "%" } }))),
                        mtH("div", { className: "text-right shrink-0" }, mtH("div", { className: "text-sm font-bold text-stone-900" }, mtFmt(o.q)), mtH("div", { className: "text-[10px] text-stone-400" }, "caixas"))))),
            list.length > 20 && mtH("button", { onClick: () => setAll(!all), className: "w-full mt-2 text-xs font-semibold text-blue-900 py-1" }, all ? "Mostrar só os 20 primeiros" : "Ver todos (" + list.length + ")")),
        list.length > 0 && mtH("button", { onClick: exportX, className: "w-full bg-emerald-600 text-white rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-emerald-700" }, mtH(Download, { size: 16 }), " Exportar ranking para Excel"));
}

// supervisor report of someone who is also a salesperson: the orders are already in the salesperson report
function mtSelfSupNoOrders(res, supSlug, roster) {
    if (!Object.values(roster || {}).flat().some((x) => x.slug === supSlug)) return res;
    const rows = res.rows.filter((r) => r.status !== "order_only").map((r) => Object.assign({}, r, { orderItems: [], orderTotal: 0 }));
    return Object.assign({}, res, { rows, totalSalesKz: 0 });
}

// ======================= VENDAS DA EMPRESA: vendas SAP por mercado =======================
// Uses the per-customer SAP detail (metas_sales/cli-YYYY-MM, read only when opened) + the market of each
// customer from the route list. Per market: value, change vs the previous period, how many of the market's
// clients bought (and each product), clients who bought before but not now, focus products.
function mtCliPeriod(docs, months, custList, passSeller, passItem, items, routeById, keyOf) {
    const out = { mk: {}, cust: {} };
    months.forEach((m) => {
        const d = docs[m]; if (!d) return;
        const { codes, data } = mtCliDecode(d.rows);
        for (const row of data) {
            const seller = mtCliSeller(row, custList); if (!seller || seller === "0" || !passSeller(seller)) continue;
            const cid = row[0] || ""; const rc = routeById[cid];
            const mk0 = rc ? mtMk(rc.market) : "SEM MERCADO";
            const mk = keyOf ? keyOf(seller, mk0) : mk0; // "channel\u0001market" when grouped by channel
            for (let j = 2; j < row.length; j += 4) {
                const code = codes[row[j]]; if (!passItem(code)) continue;
                const it = items[code]; const q = row[j + 1] || 0, kz = row[j + 2] || 0;
                const t = row[j + 3] || (it && it.w > 0 ? (q * it.w) / 1000 : 0);
                if (!q && !kz) continue;
                const M = out.mk[mk] || (out.mk[mk] = { v: { kz: 0, t: 0, cx: 0 }, cust: new Set(), prod: {} });
                M.v.kz += kz; M.v.t += t; M.v.cx += q; if (cid) M.cust.add(cid);
                const P = M.prod[code] || (M.prod[code] = { v: { kz: 0, t: 0, cx: 0 }, cust: new Set() });
                P.v.kz += kz; P.v.t += t; P.v.cx += q; if (cid) P.cust.add(cid);
                if (cid) { const C = out.cust[cid] || (out.cust[cid] = { mk, seller, v: { kz: 0, t: 0, cx: 0 }, prod: {} }); C.v.kz += kz; C.v.t += t; C.v.cx += q; C.prod[code] = (C.prod[code] || 0) + kz; }
            }
        }
    });
    return out;
}
function mtScrollTo(id) { setTimeout(() => { try { const el = document.getElementById(id); if (el) el.scrollIntoView({ block: "start" }); } catch (e) { } }, 60); }
function MtMarketSales({ sm, prevMs, unit, fmtU, items, passSeller, passItem, fkey, projF, curLabel, prevLabel, curOnly, chOf }) {
    const [open, setOpen] = useState(false);
    const [openCh, setOpenCh] = useState({}); // channel -> how many of its markets are shown (0 = closed)
    const [docs, setDocs] = useState(null);
    const [missing, setMissing] = useState([]);
    const [custList, setCustList] = useState({});
    const [err, setErr] = useState(null);
    const [sel, setSel] = useState("");
    const [nMk, setNMk] = useState(15);
    const [nProd, setNProd] = useState(15);
    const [showLost, setShowLost] = useState(false);
    const months = useMemo(() => [...new Set(sm.concat(prevMs))].sort(), [sm.join(), prevMs.join()]);
    useEffect(() => {
        if (!open) return;
        let dead = false;
        (async () => {
            try {
                const [cl, ...ds] = await Promise.all([mtCustomers(false)].concat(months.map((m) => mtGet("metas_sales/cli-" + m, false))));
                if (dead) return;
                const o = {}, miss = []; months.forEach((m, i) => { if (ds[i] && Array.isArray(ds[i].rows)) o[m] = ds[i]; else miss.push(m); });
                setCustList(cl || {}); setDocs(o); setMissing(miss);
            } catch (e) { if (!dead) setErr(String(e.message || e)); }
        })();
        return () => { dead = true; };
    }, [open, months.join()]);
    const focus = (typeof window !== "undefined" && window.__mtFocus) || [];
    const calc = useMemo(() => {
        if (!docs) return null;
        const route = (typeof window !== "undefined" && window.__mtRouteClients) || [];
        const routeById = {}; route.forEach((c) => { if (c.id) routeById[mtCode(c.id)] = c; });
        // markets are kept per channel (channel of the customer's salesperson): "channel\u0001market"
        const keyOf = (s, mk) => ((chOf && chOf(s)) || "") + "\u0001" + mk;
        const cur = mtCliPeriod(docs, sm, custList, passSeller, passItem, items, routeById, keyOf);
        const prev = prevMs.length ? mtCliPeriod(docs, prevMs, custList, passSeller, passItem, items, routeById, keyOf) : null;
        // several months chosen: each market month by month (columns, like the product table)
        const perM = sm.length > 1 ? sm.map((m) => mtCliPeriod(docs, [m], custList, passSeller, passItem, items, routeById, keyOf).mk) : null;
        // clients of each market on the route (for "X of N clients bought"), with the same team filter
        const nOf = {};
        route.forEach((c) => { const id = mtCode(c.id); const s = custList[id] || c.salesperson; if (!s || !passSeller(s)) return; const mk = keyOf(s, mtMk(c.market)); nOf[mk] = (nOf[mk] || 0) + 1; });
        const mks = [...new Set(Object.keys(cur.mk).concat(prev ? Object.keys(prev.mk) : []))];
        const list = mks.map((mk) => {
            const c = cur.mk[mk], p = prev && prev.mk[mk];
            const lost = prev ? Object.entries(prev.cust).filter(([id, o]) => o.mk === mk && !(cur.cust[id] && cur.cust[id].v.kz > 0) && o.v.kz > 0).map(([id, o]) => ({ id, o })) : [];
            const fz = focus.map((f) => { const P = c && c.prod[mtCode(f.code || "")]; return { name: f.name, n: P ? P.cust.size : 0 }; });
            const fzAny = c ? [...c.cust].filter((id) => focus.some((f) => cur.cust[id] && cur.cust[id].prod[mtCode(f.code || "")])).length : 0;
            const sp = mk.indexOf("\u0001");
            return { mk, ch: mk.slice(0, sp), name: mk.slice(sp + 1), v: c ? c.v : { kz: 0, t: 0, cx: 0 }, pv: p ? p.v : null, buyers: c ? c.cust.size : 0, n: Math.max(nOf[mk] || 0, c ? c.cust.size : 0), lost, fz, fzAny, prod: c ? c.prod : {}, pprod: p ? p.prod : {}, mv: perM ? perM.map((o) => (o[mk] ? o[mk].v : null)) : null };
        });
        return { list, cur, prev, routeById };
    }, [docs, custList, fkey, sm.join(), prevMs.join(), items]);
    const vu = (v) => (v ? v[unit] : 0);
    const multi = sm.length > 1;
    // with month columns the numbers are shortened like the product table (M Kz)
    const numM = (n) => !n ? "" : unit === "kz" ? (n / 1e6).toLocaleString("pt-PT", { minimumFractionDigits: 1, maximumFractionDigits: 1 }) : unit === "t" ? n.toLocaleString("pt-PT", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : mtFmt(n);
    const fmtT = multi ? numM : fmtU;
    const mLab = (m) => MT_MESES[+m.split("-")[1] - 1].slice(0, 3) + (sm.some((x) => x.slice(0, 4) !== m.slice(0, 4)) ? " " + m.slice(2, 4) : "");
    const chgP = (a, b) => (b ? Math.round(((a * projF - b) / Math.abs(b)) * 1000) / 10 : null);
    const Ch = ({ a, b }) => { const c = chgP(a, b); if (c == null) return null; return mtH("span", { className: `text-[10px] font-semibold ${c >= 0 ? "text-emerald-600" : "text-rose-600"}` }, (c >= 0 ? "▲" : "▼") + Math.abs(c).toLocaleString("pt-PT") + "%"); };
    const Pen = ({ a, n }) => mtH("span", { className: "text-[10px] text-stone-500" }, a + " de " + n + " clientes" + (n ? " (" + Math.round(a / n * 100) + "%)" : ""));
    const lostTitle = curOnly ? "Ainda sem compra em " + curLabel + " (compraram em " + prevLabel + ")" : "Compraram em " + prevLabel + " e não em " + curLabel;
    const exportX = () => { if (!window.XLSX) { needLib("xlsx").then(() => exportX()).catch(libFail); return; }
        if (!calc) return;
        const wb = XLSX.utils.book_new();
        const a1 = [["Canal", "Mercado"].concat(multi ? sm.map((x) => "Valor " + mtMonthLabel(x) + " (Kz)") : [], ["Valor (Kz)", "Toneladas", "Caixas", prevLabel ? "Valor " + prevLabel + " (Kz)" : "Anterior (Kz)", "Clientes que compraram", "Clientes no mercado", "Sem compra (vs anterior)", "Compraram produtos em foco"])];
        calc.list.slice().sort((a, b) => b.v.kz - a.v.kz).forEach((m) => a1.push([mtChannelLabel(m.ch), m.name].concat(multi ? m.mv.map((v) => (v ? Math.round(v.kz) : "")) : [], [Math.round(m.v.kz), Math.round(m.v.t * 100) / 100, m.v.cx, m.pv ? Math.round(m.pv.kz) : "", m.buyers, m.n, m.lost.length, m.fzAny])));
        const a2 = [["Canal", "Mercado", "Código", "Produto", "Categoria", "Valor (Kz)", "Toneladas", "Caixas", "Clientes que compraram", "Clientes no mercado"]];
        calc.list.forEach((m) => Object.entries(m.prod).sort((x, y) => y[1].v.kz - x[1].v.kz).forEach(([code, p]) => { const it = items[code] || {}; a2.push([mtChannelLabel(m.ch), m.name, code, it.d || code, it.c || "", Math.round(p.v.kz), Math.round(p.v.t * 100) / 100, p.v.cx, p.cust.size, m.n]); }));
        const a3 = [["Canal", "Mercado", "Código SAP", "Cliente", "Vendedor", "Comprou em " + prevLabel + " (Kz)"]];
        calc.list.forEach((m) => m.lost.sort((x, y) => y.o.v.kz - x.o.v.kz).forEach(({ id, o }) => a3.push([mtChannelLabel(m.ch), m.name, id, (calc.routeById[id] || {}).name || "", o.seller, Math.round(o.v.kz)])));
        [[a1, "Mercados"], [a2, "Produtos por mercado"], [a3, "Sem compra"]].forEach(([a, n]) => XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(a), n));
        XLSX.writeFile(wb, "Vendas_por_mercado_" + sm.join("_") + ".xlsx");
    };
    const card = "bg-white border border-stone-200 rounded-xl p-3";
    const title = (t) => mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-2" }, t);
    if (!open) return mtH("button", { onClick: () => setOpen(true), className: "w-full bg-white border-2 border-blue-900 text-blue-900 rounded-xl py-3 font-semibold active:bg-blue-50" }, "📍 Ver vendas por mercado");
    if (err) return mtH("div", { className: "bg-rose-50 border border-rose-200 text-rose-800 text-sm rounded-lg p-3" }, err);
    if (!calc) return mtH("div", { className: card + " text-center text-stone-400 text-sm py-6" }, "A carregar vendas por mercado...");
    const note = missing.length ? mtH("div", { className: "text-[11px] text-amber-700 bg-amber-50 border border-amber-200 rounded-lg p-2" }, "Sem detalhe por cliente para " + missing.map(mtMonthLabel).join(", ") + ": importe de novo o ficheiro de vendas SAP desse mês.") : null;
    const M = sel && calc.list.find((m) => m.mk === sel);
    if (M) {
        const prods = Object.entries(M.prod).sort((a, b) => vu(b[1].v) - vu(a[1].v));
        return mtH("div", { id: "mt-mkt-sales", className: "flex flex-col gap-3 scroll-mt-40" },
            mtH("button", { onClick: () => { setSel(""); setNProd(15); setShowLost(false); mtScrollTo("mt-mkt-sales"); }, className: "self-start text-sm font-semibold text-blue-900" }, "‹ Todos os mercados"),
            mtH("div", { className: "bg-stone-900 text-white rounded-2xl p-4" },
                mtH("div", { className: "text-stone-400 text-xs" }, curLabel + (curOnly ? " (em curso)" : "") + (chOf ? " \u00b7 " + mtChannelLabel(M.ch) : "")),
                mtH("div", { className: "text-lg font-bold" }, M.name),
                mtH("div", { className: "text-2xl font-bold text-amber-400 mt-1" }, fmtU(vu(M.v))),
                M.pv && mtH("div", { className: "text-[11px] text-stone-300" }, (curOnly ? "ritmo do mês vs " : "vs ") + prevLabel + ": " + fmtU(vu(M.pv)) + " ", mtH(Ch, { a: vu(M.v), b: vu(M.pv) })),
                mtH("div", { className: "text-[11px] text-stone-300 mt-1" }, M.buyers + " de " + M.n + " clientes compraram" + (M.n ? " (" + Math.round(M.buyers / M.n * 100) + "%)" : ""))),
            mtH("div", { className: card },
                title("Produtos mais vendidos no mercado"),
                prods.slice(0, nProd).map(([code, p], i) => { const it = items[code] || {}; const pp = M.pprod[code]; return mtH("div", { key: code, className: "py-1.5 border-b border-stone-100 last:border-0" },
                    mtH("div", { className: "flex gap-2" },
                        mtH("div", { className: "w-6 text-xs font-bold text-stone-400 shrink-0" }, i + 1),
                        mtH("div", { className: "min-w-0 flex-1" },
                            mtH("div", { className: "text-xs font-semibold text-stone-800 leading-snug" }, it.d || code),
                            mtH("div", { className: "flex items-center gap-2" }, mtH(Pen, { a: p.cust.size, n: M.n }), pp && mtH(Ch, { a: vu(p.v), b: vu(pp.v) })),
                            mtH("div", { className: "h-1 bg-stone-100 rounded-full mt-1 overflow-hidden" }, mtH("div", { className: "h-full bg-emerald-500", style: { width: (M.n ? Math.min(100, p.cust.size / M.n * 100) : 0) + "%" } }))),
                        mtH("div", { className: "text-xs font-bold text-blue-900 shrink-0" }, fmtU(vu(p.v))))); }),
                prods.length > nProd && mtH("button", { onClick: () => setNProd(nProd + 20), className: "w-full text-sm text-blue-900 font-semibold py-2" }, "Ver mais"),
                mtH("div", { className: "text-[10px] text-stone-400 mt-1" }, "Barra verde = parte dos clientes do mercado que compraram o produto.")),
            focus.length > 0 && mtH("div", { className: card },
                title("⭐ Produtos em foco neste mercado"),
                M.fz.map((f) => mtH("div", { key: f.name, className: "py-1.5 border-b border-stone-100 last:border-0" },
                    mtH("div", { className: "flex justify-between gap-2 text-xs" }, mtH("span", { className: "font-semibold text-stone-800" }, f.name), mtH("span", { className: "text-stone-600 shrink-0" }, f.n + " / " + M.n)),
                    mtH("div", { className: "h-1 bg-stone-100 rounded-full mt-1 overflow-hidden" }, mtH("div", { className: "h-full bg-amber-500", style: { width: (M.n ? Math.min(100, f.n / M.n * 100) : 0) + "%" } }))))),
            M.pv && mtH("div", { className: card },
                title(lostTitle + " (" + M.lost.length + ")"),
                M.lost.length === 0 ? mtH("div", { className: "text-sm text-stone-400" }, "Nenhum.") :
                    M.lost.sort((a, b) => b.o.v.kz - a.o.v.kz).slice(0, showLost ? 999 : 10).map(({ id, o }) => { const rc = calc.routeById[id] || {}; const top = Object.entries(o.prod).sort((a, b) => b[1] - a[1]).slice(0, 2).map(([c]) => (items[c] && items[c].d) || c); return mtH("div", { key: id, className: "py-1.5 border-b border-stone-100 last:border-0" },
                        mtH("div", { className: "flex justify-between gap-2 text-xs" }, mtH("span", { className: "font-semibold text-stone-800 truncate" }, rc.name || ("Cliente " + id)), mtH("span", { className: "text-stone-600 shrink-0" }, mtFmt(o.v.kz) + " Kz")),
                        mtH("div", { className: "text-[10px] text-stone-500" }, o.seller + (rc.oldCode ? " · Primavera " + rc.oldCode : "") + " · SAP " + id),
                        top.length > 0 && mtH("div", { className: "text-[10px] text-stone-400 truncate" }, "Comprava: " + top.join(", "))); }),
                M.lost.length > 10 && mtH("button", { onClick: () => setShowLost(!showLost), className: "w-full text-sm text-blue-900 font-semibold py-2" }, showLost ? "Mostrar menos" : "Ver todos (" + M.lost.length + ")")));
    }
    const list = calc.list.filter((m) => vu(m.v) > 0 || m.lost.length).sort((a, b) => vu(b.v) - vu(a.v));
    const total = list.reduce((a, m) => a + vu(m.v), 0), max = Math.max(1, ...list.map((m) => vu(m.v)));
    const lostAll = list.reduce((a, m) => a + m.lost.length, 0);
    // channels: each one adds up its markets; tap a channel to see its markets
    const groups = (() => {
        const g = {}, z = () => ({ kz: 0, t: 0, cx: 0 }), addV = (a, b) => { if (b) { a.kz += b.kz; a.t += b.t; a.cx += b.cx; } };
        list.forEach((m) => {
            const o = g[m.ch] || (g[m.ch] = { ch: m.ch, items: [], v: z(), pv: null, mv: multi ? sm.map(z) : null, buyers: 0, n: 0, lost: 0, fzAny: 0 });
            o.items.push(m); addV(o.v, m.v); if (m.pv) { o.pv = o.pv || z(); addV(o.pv, m.pv); }
            if (multi) m.mv.forEach((v, i) => addV(o.mv[i], v));
            o.buyers += m.buyers; o.n += m.n; o.lost += m.lost.length; o.fzAny += m.fzAny;
        });
        return Object.values(g).sort((a, b) => vu(b.v) - vu(a.v));
    })();
    const byCh = !!chOf && groups.length > 1;
    const openMk = (m) => { setSel(m.mk); mtScrollTo("mt-mkt-sales"); };
    const row = (key, label, o, lostN, onClick, kind) => {
        const c = o.pv ? chgP(vu(o.v), vu(o.pv)) : null, sub = kind === "sub", bg = sub ? "bg-slate-50" : "bg-white";
        const td = "px-2 py-1.5 border-t border-stone-200 text-right whitespace-nowrap " + bg;
        return mtH("tr", { key, onClick, className: "cursor-pointer" },
            mtH("td", { className: "sticky left-0 z-[1] " + bg + " px-2 py-1.5 border-t border-stone-200 max-w-[170px] truncate shadow-[3px_0_4px_-3px_rgba(0,0,0,0.25)] " + (sub ? "pl-5 font-semibold text-stone-700" : "font-bold text-stone-900") },
                mtH("span", { className: "text-blue-600" }, kind === "ch" && openCh[key] ? "\u25BE " : "\u25B8 "), label),
            ...(multi ? o.mv.map((v, i) => mtH("td", { key: sm[i], className: td + " text-stone-700" }, numM(vu(v)))) : []),
            mtH("td", { className: td + " font-bold text-blue-900" }, fmtT(vu(o.v))),
            mtH("td", { className: td + " text-stone-400" }, total ? Math.round(vu(o.v) / total * 100) + "%" : ""),
            calc.prev && mtH("td", { className: td }, c == null ? "" : mtH("span", { className: c >= 0 ? "text-emerald-600" : "text-rose-600" }, (c >= 0 ? "\u25B2 " : "\u25BC ") + Math.abs(c).toLocaleString("pt-PT") + "%")),
            mtH("td", { className: td + " text-stone-600" }, o.buyers + " de " + o.n),
            lostAll > 0 && mtH("td", { className: td + " text-rose-600" }, lostN || ""),
            focus.length > 0 && mtH("td", { className: td + " text-amber-700" }, o.fzAny + "/" + o.n));
    };
    const body = byCh ? [].concat(...groups.map((g) => {
        const lim = openCh[g.ch] || 0, toggle = () => setOpenCh(Object.assign({}, openCh, { [g.ch]: lim ? 0 : 30 }));
        const r = [row(g.ch, mtChannelLabel(g.ch), g, g.lost, toggle, "ch")];
        if (lim) {
            g.items.slice(0, lim).forEach((m) => r.push(row(m.mk, m.name, m, m.lost.length, () => openMk(m), "sub")));
            if (g.items.length > lim) r.push(mtH("tr", { key: g.ch + "\u0002more" }, mtH("td", { colSpan: 99, onClick: () => setOpenCh(Object.assign({}, openCh, { [g.ch]: lim + 50 })), className: "sticky left-0 bg-slate-50 pl-5 px-2 py-1.5 border-t border-stone-200 text-blue-900 font-semibold cursor-pointer text-left" }, "Ver mais mercados (" + (g.items.length - lim) + ")")));
        }
        return r;
    })) : list.slice(0, nMk).map((m) => row(m.mk, m.name, m, m.lost.length, () => openMk(m), "mk"));
    return mtH("div", { id: "mt-mkt-sales", className: "flex flex-col gap-3 scroll-mt-40" },
        note,
        mtH("div", { className: "bg-white border border-stone-200 rounded-xl overflow-hidden" },
            mtH("div", { className: "flex justify-between items-baseline px-3 pt-3 pb-2" },
                mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide" }, byCh ? "Vendas por canal e mercado \u00b7 toque para abrir" : "Vendas por mercado \u00b7 toque para abrir"),
                mtH("div", { className: "text-[10px] text-stone-400" }, unit === "kz" ? (multi ? "M Kz" : "Kz") : unit === "t" ? "Toneladas" : "Caixas")),
            list.length === 0 ? mtH("div", { className: "text-sm text-stone-400 px-3 pb-3" }, "Sem vendas.") :
                mtH("div", { "data-hscroll": "1", className: "overflow-x-auto overflow-y-hidden", style: { overflowX: "auto", overflowY: "hidden", overscrollBehaviorX: "none" } },
                    mtH("table", { className: "w-full text-[11px] border-separate", style: { borderSpacing: 0 } },
                        mtH("thead", null, mtH("tr", { className: "bg-blue-900 text-white" },
                            mtH("th", { className: "sticky left-0 z-[1] bg-blue-900 px-2 py-1.5 text-left font-semibold whitespace-nowrap" }, byCh ? "Canal / Mercado" : "Mercado"),
                            ...(multi ? sm.map((x) => mtH("th", { key: x, className: "px-2 py-1.5 text-right font-semibold whitespace-nowrap" }, mLab(x))) : []),
                            mtH("th", { className: "px-2 py-1.5 text-right font-semibold" }, "Total"),
                            mtH("th", { className: "px-2 py-1.5 text-right font-semibold" }, "%"),
                            calc.prev && mtH("th", { className: "px-2 py-1.5 text-right font-semibold whitespace-nowrap" }, "vs ant."),
                            mtH("th", { className: "px-2 py-1.5 text-right font-semibold" }, "Clientes"),
                            lostAll > 0 && mtH("th", { className: "px-2 py-1.5 text-right font-semibold whitespace-nowrap" }, "Sem compra"),
                            focus.length > 0 && mtH("th", { className: "px-2 py-1.5 text-right font-semibold" }, "\u2B50"))),
                        mtH("tbody", null, ...body,
                            mtH("tr", { className: "font-bold text-white" },
                                mtH("td", { className: "sticky left-0 z-[1] bg-blue-900 px-2 py-1.5" }, "Total"),
                                ...(multi ? sm.map((x, i) => mtH("td", { key: x, className: "bg-blue-900 px-2 py-1.5 text-right whitespace-nowrap" }, numM(list.reduce((a, m) => a + vu(m.mv[i]), 0)))) : []),
                                mtH("td", { className: "bg-blue-900 px-2 py-1.5 text-right whitespace-nowrap" }, fmtT(total)),
                                mtH("td", { className: "bg-blue-900 px-2 py-1.5 text-right" }, "100%"),
                                calc.prev && mtH("td", { className: "bg-blue-900" }, ""),
                                mtH("td", { className: "bg-blue-900 px-2 py-1.5 text-right whitespace-nowrap" }, list.reduce((a, m) => a + m.buyers, 0) + " de " + list.reduce((a, m) => a + m.n, 0)),
                                lostAll > 0 && mtH("td", { className: "bg-blue-900 px-2 py-1.5 text-right" }, lostAll),
                                focus.length > 0 && mtH("td", { className: "bg-blue-900" }, ""))))),
            !byCh && list.length > nMk && mtH("button", { onClick: () => setNMk(nMk + 30), className: "w-full text-sm text-blue-900 font-semibold py-2 border-t border-stone-100" }, "Ver mais mercados (" + (list.length - nMk) + ")"),
            mtH("div", { className: "text-[10px] text-stone-400 px-3 py-2" }, "Clientes = clientes da rota nesse mercado. " + (calc.prev ? (curOnly ? "▲▼ = ritmo do mês vs " : "▲▼ vs ") + prevLabel + ". " + "“Sem compra” = compraram em " + prevLabel + (curOnly ? " e ainda não este mês. " : " e não neste período. ") : "") + (focus.length ? "⭐ = clientes que compraram pelo menos um produto em foco. " : "") + "“SEM MERCADO” = clientes fora das rotas (distribuidores, corporate...).")),
        lostAll > 0 && mtH("div", { className: "text-[11px] text-stone-500 text-center" }, lostAll + " clientes " + (curOnly ? "ainda sem compra este mês" : "sem compra neste período") + " · toque num mercado para ver quem"),
        mtH("button", { onClick: exportX, className: "w-full bg-emerald-600 text-white rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-emerald-700" }, mtH(Download, { size: 16 }), " Exportar vendas por mercado (Excel)"));
}

// ======================= VENDAS DA EMPRESA: vendas por cliente (só Admin / Direção) =======================
// Same per-customer SAP detail as "vendas por mercado" (metas_sales/cli-YYYY-MM, read only when opened).
// Search a client by name, SAP code or Primavera code; tap to see value per month and the products bought.
function mtCliByClient(docs, months, custList, passSeller, passItem, items) {
    const out = {};
    months.forEach((m) => {
        const d = docs[m]; if (!d) return;
        const { codes, data } = mtCliDecode(d.rows);
        for (const row of data) {
            const seller = mtCliSeller(row, custList); if (!seller || seller === "0" || !passSeller(seller)) continue;
            const cid = row[0] || ""; if (!cid) continue;
            for (let j = 2; j < row.length; j += 4) {
                const code = codes[row[j]]; if (!passItem(code)) continue;
                const it = items[code]; const q = row[j + 1] || 0, kz = row[j + 2] || 0;
                const t = row[j + 3] || (it && it.w > 0 ? (q * it.w) / 1000 : 0);
                if (!q && !kz) continue;
                const C = out[cid] || (out[cid] = { seller, v: { kz: 0, t: 0, cx: 0 }, mv: {}, prod: {} });
                C.v.kz += kz; C.v.t += t; C.v.cx += q;
                const MV = C.mv[m] || (C.mv[m] = { kz: 0, t: 0, cx: 0 }); MV.kz += kz; MV.t += t; MV.cx += q;
                const P = C.prod[code] || (C.prod[code] = { v: { kz: 0, t: 0, cx: 0 }, mv: {} });
                P.v.kz += kz; P.v.t += t; P.v.cx += q;
                const PM = P.mv[m] || (P.mv[m] = { kz: 0, t: 0, cx: 0 }); PM.kz += kz; PM.t += t; PM.cx += q;
            }
        }
    });
    return out;
}
function MtClientSales({ sm, prevMs, unit, fmtU, items, passSeller, passItem, fkey, projF, curLabel, prevLabel, curOnly, chOf }) {
    const [open, setOpen] = useState(false);
    const [docs, setDocs] = useState(null);
    const [missing, setMissing] = useState([]);
    const [custList, setCustList] = useState({});
    const [err, setErr] = useState(null);
    const [q, setQ] = useState("");
    const [sel, setSel] = useState("");
    const [nCli, setNCli] = useState(20);
    const months = useMemo(() => [...new Set(sm.concat(prevMs))].sort(), [sm.join(), prevMs.join()]);
    useEffect(() => {
        if (!open) return;
        let dead = false;
        (async () => {
            try {
                const [cl, ...ds] = await Promise.all([mtCustomers(false)].concat(months.map((m) => mtGet("metas_sales/cli-" + m, false))));
                if (dead) return;
                const o = {}, miss = []; months.forEach((m, i) => { if (ds[i] && Array.isArray(ds[i].rows)) o[m] = ds[i]; else miss.push(m); });
                setCustList(cl || {}); setDocs(o); setMissing(miss);
            } catch (e) { if (!dead) setErr(String(e.message || e)); }
        })();
        return () => { dead = true; };
    }, [open, months.join()]);
    const focus = (typeof window !== "undefined" && window.__mtFocus) || [];
    const calc = useMemo(() => {
        if (!docs) return null;
        const route = (typeof window !== "undefined" && window.__mtRouteClients) || [];
        const routeById = {}; route.forEach((c) => { if (c.id) routeById[mtCode(c.id)] = c; });
        const cur = mtCliByClient(docs, sm, custList, passSeller, passItem, items);
        const prev = prevMs.length ? mtCliByClient(docs, prevMs, custList, passSeller, passItem, items) : null;
        const ids = [...new Set(Object.keys(cur).concat(prev ? Object.keys(prev) : []))];
        const norm = (x) => String(x || "").toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");
        const list = ids.map((id) => {
            const c = cur[id], p = prev && prev[id], rc = routeById[id] || {};
            const name = rc.name || ("Cliente " + id);
            return { id, name, oldCode: rc.oldCode || "", market: rc.market ? mtMk(rc.market) : "", seller: (c || p).seller, ch: chOf ? chOf((c || p).seller) : "",
                v: c ? c.v : { kz: 0, t: 0, cx: 0 }, pv: p ? p.v : null, mv: c ? c.mv : {}, prod: c ? c.prod : {}, pprod: p ? p.prod : {},
                key: norm(name + " " + id + " " + (rc.oldCode || "") + " " + (c || p).seller) };
        });
        return { list, norm, hasPrev: !!prev };
    }, [docs, custList, fkey, sm.join(), prevMs.join(), items]);
    const vu = (v) => (v ? v[unit] : 0);
    const multi = sm.length > 1;
    const numM = (n) => !n ? "" : unit === "kz" ? (n / 1e6).toLocaleString("pt-PT", { minimumFractionDigits: 1, maximumFractionDigits: 1 }) : unit === "t" ? n.toLocaleString("pt-PT", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : mtFmt(n);
    const fmtT = multi ? numM : fmtU;
    const mLab = (m) => MT_MESES[+m.split("-")[1] - 1].slice(0, 3) + (sm.some((x) => x.slice(0, 4) !== m.slice(0, 4)) ? " " + m.slice(2, 4) : "");
    const chgP = (a, b) => (b ? Math.round(((a * projF - b) / Math.abs(b)) * 1000) / 10 : null);
    const Ch = ({ a, b }) => { const c = chgP(a, b); if (c == null) return null; return mtH("span", { className: `text-[10px] font-semibold ${c >= 0 ? "text-emerald-600" : "text-rose-600"}` }, (c >= 0 ? "▲" : "▼") + Math.abs(c).toLocaleString("pt-PT") + "%"); };
    const card = "bg-white border border-stone-200 rounded-xl p-3";
    const title = (t) => mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-2" }, t);
    const r2 = (n) => Math.round((n || 0) * 100) / 100;
    const exportClient = (C) => { if (!window.XLSX) { needLib("xlsx").then(() => exportClient(C)).catch(libFail); return; }
        const wb = XLSX.utils.book_new();
        const info = [["Cliente", C.name], ["Código SAP", C.id], ["Código Primavera", C.oldCode], ["Vendedor", C.seller], ["Canal", chOf ? mtChannelLabel(C.ch) : ""], ["Mercado", C.market], ["Período", curLabel], ["Valor (Kz)", Math.round(C.v.kz)], ["Toneladas", r2(C.v.t)], ["Caixas", C.v.cx]];
        if (C.pv) info.push(["Valor " + prevLabel + " (Kz)", Math.round(C.pv.kz)]);
        const a2 = [["Código", "Produto", "Categoria"].concat(multi ? sm.map((m) => "Kz " + mtMonthLabel(m)) : [], ["Valor (Kz)", "Toneladas", "Caixas"], C.pv ? ["Valor " + prevLabel + " (Kz)", "Caixas " + prevLabel] : [])];
        Object.entries(C.prod).sort((a, b) => b[1].v.kz - a[1].v.kz).forEach(([code, p]) => { const it = items[code] || {}; const pp = C.pprod[code];
            a2.push([code, it.d || code, it.c || ""].concat(multi ? sm.map((m) => (p.mv[m] ? Math.round(p.mv[m].kz) : "")) : [], [Math.round(p.v.kz), r2(p.v.t), p.v.cx], C.pv ? [pp ? Math.round(pp.v.kz) : "", pp ? pp.v.cx : ""] : [])); });
        if (C.pv) Object.entries(C.pprod).filter(([code]) => !C.prod[code]).sort((a, b) => b[1].v.kz - a[1].v.kz).forEach(([code, pp]) => { const it = items[code] || {};
            a2.push([code, it.d || code, it.c || ""].concat(multi ? sm.map(() => "") : [], [0, 0, 0, Math.round(pp.v.kz), pp.v.cx])); });
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(info), "Cliente");
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(a2), "Produtos");
        XLSX.writeFile(wb, "Vendas_cliente_" + C.id + "_" + sm.join("_") + ".xlsx");
    };
    const exportAll = (rows) => { if (!window.XLSX) { needLib("xlsx").then(() => exportAll(rows)).catch(libFail); return; }
        const wb = XLSX.utils.book_new();
        const a1 = [["Código SAP", "Código Primavera", "Cliente", "Vendedor", "Canal", "Mercado"].concat(multi ? sm.map((m) => "Valor " + mtMonthLabel(m) + " (Kz)") : [], ["Valor (Kz)", "Toneladas", "Caixas"], calc.hasPrev ? ["Valor " + prevLabel + " (Kz)"] : [])];
        rows.forEach((c) => a1.push([c.id, c.oldCode, c.name, c.seller, chOf ? mtChannelLabel(c.ch) : "", c.market].concat(multi ? sm.map((m) => (c.mv[m] ? Math.round(c.mv[m].kz) : "")) : [], [Math.round(c.v.kz), r2(c.v.t), c.v.cx], calc.hasPrev ? [c.pv ? Math.round(c.pv.kz) : ""] : [])));
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(a1), "Clientes");
        XLSX.writeFile(wb, "Vendas_por_cliente_" + sm.join("_") + ".xlsx");
    };
    if (!open) return mtH("button", { onClick: () => setOpen(true), className: "w-full bg-white border-2 border-blue-900 text-blue-900 rounded-xl py-3 font-semibold active:bg-blue-50" }, "👤 Ver vendas por cliente");
    if (err) return mtH("div", { className: "bg-rose-50 border border-rose-200 text-rose-800 text-sm rounded-lg p-3" }, err);
    if (!calc) return mtH("div", { className: card + " text-center text-stone-400 text-sm py-6" }, "A carregar vendas por cliente...");
    const note = missing.length ? mtH("div", { className: "text-[11px] text-amber-700 bg-amber-50 border border-amber-200 rounded-lg p-2" }, "Sem detalhe por cliente para " + missing.map(mtMonthLabel).join(", ") + ": importe de novo o ficheiro de vendas SAP desse mês.") : null;
    const C = sel && calc.list.find((c) => c.id === sel);
    if (C) {
        const prods = Object.entries(C.prod).sort((a, b) => vu(b[1].v) - vu(a[1].v));
        const stopped = C.pv ? Object.entries(C.pprod).filter(([code]) => !C.prod[code]).sort((a, b) => b[1].v.kz - a[1].v.kz) : [];
        const fz = focus.map((f) => ({ name: f.name, ok: !!C.prod[mtCode(f.code || "")] }));
        return mtH("div", { id: "mt-cli-sales", className: "flex flex-col gap-3 scroll-mt-40" },
            mtH("button", { onClick: () => { setSel(""); mtScrollTo("mt-cli-sales"); }, className: "self-start text-sm font-semibold text-blue-900" }, "‹ Todos os clientes"),
            note,
            mtH("div", { className: "bg-stone-900 text-white rounded-2xl p-4" },
                mtH("div", { className: "text-stone-400 text-xs" }, curLabel + (curOnly ? " (em curso)" : "")),
                mtH("div", { className: "text-lg font-bold leading-tight" }, C.name),
                mtH("div", { className: "text-[11px] text-stone-300" }, "SAP " + C.id + (C.oldCode ? " · Primavera " + C.oldCode : "")),
                mtH("div", { className: "text-[11px] text-stone-300" }, C.seller + (chOf ? " · " + mtChannelLabel(C.ch) : "") + (C.market ? " · " + C.market : "")),
                mtH("div", { className: "text-2xl font-bold text-amber-400 mt-1" }, fmtU(vu(C.v))),
                C.pv && mtH("div", { className: "text-[11px] text-stone-300" }, (curOnly ? "ritmo do mês vs " : "vs ") + prevLabel + ": " + fmtU(vu(C.pv)) + " ", mtH(Ch, { a: vu(C.v), b: vu(C.pv) })),
                !C.v.kz && !C.v.cx && mtH("div", { className: "text-[11px] text-rose-300 mt-1" }, curOnly ? "Ainda sem compra este mês." : "Sem compra neste período.")),
            multi && mtH("div", { className: card },
                title("Mês a mês"),
                sm.map((m) => mtH("div", { key: m, className: "flex justify-between text-xs py-1 border-b border-stone-100 last:border-0" },
                    mtH("span", { className: "text-stone-700" }, mtMonthLabel(m)), mtH("span", { className: "font-bold text-blue-900" }, C.mv[m] ? fmtU(vu(C.mv[m])) : "—")))),
            mtH("div", { className: card },
                title("Produtos comprados (" + prods.length + ")"),
                prods.length === 0 ? mtH("div", { className: "text-sm text-stone-400" }, "Nenhum.") :
                    prods.map(([code, p], i) => { const it = items[code] || {}; const pp = C.pprod[code]; return mtH("div", { key: code, className: "py-1.5 border-b border-stone-100 last:border-0" },
                        mtH("div", { className: "flex gap-2" },
                            mtH("div", { className: "w-6 text-xs font-bold text-stone-400 shrink-0" }, i + 1),
                            mtH("div", { className: "min-w-0 flex-1" },
                                mtH("div", { className: "text-xs font-semibold text-stone-800 leading-snug" }, it.d || code),
                                mtH("div", { className: "flex items-center gap-2" },
                                    mtH("span", { className: "text-[10px] text-stone-500" }, mtFmt(p.v.cx) + " cx · " + r2(p.v.t).toLocaleString("pt-PT") + " t" + (multi ? " · " + sm.filter((m) => p.mv[m]).length + " de " + sm.length + " meses" : "")),
                                    pp && mtH(Ch, { a: vu(p.v), b: vu(pp.v) }))),
                            mtH("div", { className: "text-xs font-bold text-blue-900 shrink-0" }, fmtU(vu(p.v))))); })),
            focus.length > 0 && mtH("div", { className: card },
                title("⭐ Produtos em foco"),
                fz.map((f) => mtH("div", { key: f.name, className: "flex justify-between gap-2 text-xs py-1 border-b border-stone-100 last:border-0" },
                    mtH("span", { className: "font-semibold text-stone-800" }, f.name),
                    mtH("span", { className: f.ok ? "text-emerald-600 font-semibold" : "text-rose-600 font-semibold" }, f.ok ? "✓ comprou" : "✗ em falta")))),
            stopped.length > 0 && mtH("div", { className: card },
                title("Comprou em " + prevLabel + " e não " + (curOnly ? "ainda este mês" : "neste período") + " (" + stopped.length + ")"),
                stopped.map(([code, pp]) => { const it = items[code] || {}; return mtH("div", { key: code, className: "flex justify-between gap-2 text-xs py-1 border-b border-stone-100 last:border-0" },
                    mtH("span", { className: "text-stone-800" }, it.d || code), mtH("span", { className: "text-stone-500 shrink-0" }, fmtU(vu(pp.v)))); })),
            mtH("button", { onClick: () => exportClient(C), className: "w-full bg-emerald-600 text-white rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-emerald-700" }, mtH(Download, { size: 16 }), " Exportar cliente (Excel)"));
    }
    const words = calc.norm(q).split(/\s+/).filter(Boolean);
    const found = calc.list.filter((c) => (vu(c.v) > 0 || c.pv) && words.every((w) => c.key.includes(w))).sort((a, b) => (vu(b.v) - vu(a.v)) || (vu(b.pv) - vu(a.pv)));
    const td = "px-2 py-1.5 border-t border-stone-200 text-right whitespace-nowrap bg-white";
    return mtH("div", { id: "mt-cli-sales", className: "flex flex-col gap-3 scroll-mt-40" },
        note,
        mtH("div", { className: "bg-white border border-stone-200 rounded-xl overflow-hidden" },
            mtH("div", { className: "flex justify-between items-baseline px-3 pt-3 pb-2" },
                mtH("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide" }, "Vendas por cliente · toque para abrir"),
                mtH("div", { className: "text-[10px] text-stone-400" }, unit === "kz" ? (multi ? "M Kz" : "Kz") : unit === "t" ? "Toneladas" : "Caixas")),
            mtH("div", { className: "px-3 pb-2" },
                mtH("input", { type: "search", value: q, onChange: (e) => { setQ(e.target.value); setNCli(20); }, placeholder: "🔍 Nome, código SAP ou Primavera", className: "w-full border border-stone-300 rounded-lg px-3 py-2 text-sm" })),
            found.length === 0 ? mtH("div", { className: "text-sm text-stone-400 px-3 pb-3" }, words.length ? "Nenhum cliente encontrado com os filtros atuais." : "Sem vendas.") :
                mtH("div", { "data-hscroll": "1", className: "overflow-x-auto overflow-y-hidden", style: { overflowX: "auto", overflowY: "hidden", overscrollBehaviorX: "none" } },
                    mtH("table", { className: "w-full text-[11px] border-separate", style: { borderSpacing: 0 } },
                        mtH("thead", null, mtH("tr", { className: "bg-blue-900 text-white" },
                            mtH("th", { className: "sticky left-0 z-[1] bg-blue-900 px-2 py-1.5 text-left font-semibold whitespace-nowrap" }, "Cliente"),
                            ...(multi ? sm.map((x) => mtH("th", { key: x, className: "px-2 py-1.5 text-right font-semibold whitespace-nowrap" }, mLab(x))) : []),
                            mtH("th", { className: "px-2 py-1.5 text-right font-semibold" }, "Total"),
                            calc.hasPrev && mtH("th", { className: "px-2 py-1.5 text-right font-semibold whitespace-nowrap" }, "vs ant."))),
                        mtH("tbody", null, found.slice(0, nCli).map((c) => { const ch = c.pv ? chgP(vu(c.v), vu(c.pv)) : null; return mtH("tr", { key: c.id, onClick: () => { setSel(c.id); mtScrollTo("mt-cli-sales"); }, className: "cursor-pointer" },
                            mtH("td", { className: "sticky left-0 z-[1] bg-white px-2 py-1.5 border-t border-stone-200 max-w-[170px] shadow-[3px_0_4px_-3px_rgba(0,0,0,0.25)]" },
                                mtH("div", { className: "font-semibold text-stone-900 truncate" }, mtH("span", { className: "text-blue-600" }, "▸ "), c.name),
                                mtH("div", { className: "text-[10px] text-stone-400 truncate" }, c.seller + " · SAP " + c.id)),
                            ...(multi ? sm.map((m) => mtH("td", { key: m, className: td + " text-stone-700" }, numM(vu(c.mv[m])))) : []),
                            mtH("td", { className: td + " font-bold text-blue-900" }, vu(c.v) ? fmtT(vu(c.v)) : "—"),
                            calc.hasPrev && mtH("td", { className: td }, ch == null ? "" : mtH("span", { className: ch >= 0 ? "text-emerald-600" : "text-rose-600" }, (ch >= 0 ? "▲ " : "▼ ") + Math.abs(ch).toLocaleString("pt-PT") + "%"))); })))),
            found.length > nCli && mtH("button", { onClick: () => setNCli(nCli + 30), className: "w-full text-sm text-blue-900 font-semibold py-2 border-t border-stone-100" }, "Ver mais clientes (" + (found.length - nCli) + ")"),
            mtH("div", { className: "text-[10px] text-stone-400 px-3 py-2" }, found.length + " clientes · segue os filtros acima (meses, canal, categoria, marca, equipa)." + (calc.hasPrev ? " ▲▼ " + (curOnly ? "ritmo do mês vs " : "vs ") + prevLabel + "; “—” = comprou em " + prevLabel + " e não agora." : ""))),
        found.length > 0 && mtH("button", { onClick: () => exportAll(found), className: "w-full bg-emerald-600 text-white rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-emerald-700" }, mtH(Download, { size: 16 }), " Exportar vendas por cliente (Excel)"));
}

// ---- Login picker: channel tabs -> team/province -> name ----
// Formal (and Corporate) do not log in as salesperson/supervisor: only their manager (Gestor de Canal) and admin see them
const LG_TABS = [["informal", "Informal Luanda"], ["prov", "Províncias"], ["cashvan", "Cash Van"]];
function lgTabOf(ch) {
    const c = String(ch || "").toUpperCase();
    const cfg = c && EMPRESA.canais.find((x) => x.codigo === c.trim());
    if (cfg) return cfg.grupo;
    if (!c || c.includes("INFORMAL")) return "informal";
    if (c.includes("PROVINC")) return "prov";
    if (c.includes("CASH")) return "cashvan";
    return "formal";
}
function lgProvLabel(ch) {
    const s = String(ch || "").toUpperCase().replace(/\s*PROVINCE\s*$/, "").trim().toLowerCase();
    return s ? s.charAt(0).toUpperCase() + s.slice(1) : "Outra";
}
// mode "rep": pick a salesperson; mode "sup": pick a supervisor
function LoginPicker({ mode, pickRoster, metasTeam, tab, setTab, group, setGroup, onPickRep, onPickSup, onBack }) {
    const teamBySlug = {}, mgrSet = {};
    Object.entries(metasTeam || {}).forEach(([n, t]) => { teamBySlug[slugify(n)] = t; if (t && t.mgr) mgrSet[slugify(t.mgr)] = 1; if (t && t.dir) mgrSet[slugify(t.dir)] = 1; });
    // every salesperson, with the tab and group ("where they work") they belong to
    const people = [];
    Object.entries(pickRoster).forEach(([supKey, reps]) => reps.forEach((r) => {
        const t = teamBySlug[r.slug] || {};
        const tb = lgTabOf(t.ch);
        if (tb === "formal" || mgrSet[r.slug] || mgrSet[slugify(supKey)]) return;
        people.push({ name: r.name, slug: r.slug, supKey, tab: tb, group: tb === "prov" ? lgProvLabel(t.ch) : supKey });
    }));
    const counts = {};
    let items;
    if (mode === "rep") {
        people.forEach((p) => { counts[p.tab] = (counts[p.tab] || 0) + 1; });
        items = people.filter((p) => p.tab === tab);
    } else {
        // a supervisor belongs to the tab where most of their team works
        const sups = {};
        people.forEach((p) => { const o = sups[p.supKey] || (sups[p.supKey] = { name: p.supKey, n: 0, tabs: {} }); o.n++; o.tabs[p.tab] = (o.tabs[p.tab] || 0) + 1; });
        const list = Object.values(sups).map((s) => Object.assign(s, { tab: Object.entries(s.tabs).sort((a, b) => b[1] - a[1])[0][0] }));
        list.forEach((s) => { counts[s.tab] = (counts[s.tab] || 0) + 1; });
        items = list.filter((s) => s.tab === tab).sort((a, b) => a.name.localeCompare(b.name));
    }
    const groups = {};
    if (mode === "rep") items.forEach((p) => { (groups[p.group] = groups[p.group] || []).push(p); });
    const groupNames = Object.keys(groups).sort((a, b) => a.localeCompare(b));
    // choose "where you work" first, unless there is only one place or everyone is alone in theirs
    const needGroup = mode === "rep" && groupNames.length > 1 && groupNames.some((g) => groups[g].length > 1);
    const showGroups = needGroup && !group;
    const names = mode === "rep" ? (needGroup ? (groups[group] || []) : items).slice().sort((a, b) => a.name.localeCompare(b.name)) : items;
    const btn = "w-full bg-white border border-stone-200 rounded-lg py-4 px-4 text-left active:bg-stone-100 flex items-center justify-between gap-2";
    const groupLabel = tab === "prov" ? "Escolha a sua província" : "Escolha a sua equipa";
    return mtH("div", { className: "min-h-full bg-stone-50" },
        mtH(BackHeader_, { title: mode === "rep" ? "Sou Vendedor(a)" : "Sou Supervisor", subtitle: "Escolha o seu canal", onBack }),
        mtH("div", { className: "flex bg-white border-b border-stone-200 sticky top-[52px] z-10" }, LG_TABS.map(([k, l]) => mtH("button", { key: k, onClick: () => { setTab(k); setGroup(null); }, className: `flex-1 py-2.5 text-[12px] leading-tight font-semibold ${tab === k ? "text-blue-900 border-b-2 border-blue-900" : "text-stone-500"}` },
            l, mtH("span", { className: "block text-[10px] font-normal text-stone-400" }, counts[k] || 0)))),
        mtH("div", { className: "p-4 flex flex-col gap-2" },
            showGroups && mtH("div", { className: "text-xs font-bold text-stone-400 uppercase tracking-wide" }, groupLabel),
            showGroups && groupNames.map((g) => mtH("button", { key: g, onClick: () => setGroup(g), className: btn },
                mtH("span", { className: "font-medium text-stone-800" }, g),
                mtH("span", { className: "text-xs text-stone-400 shrink-0" }, groups[g].length + (groups[g].length === 1 ? " vendedor" : " vendedores")))),
            !showGroups && needGroup && mtH("button", { onClick: () => setGroup(null), className: "self-start text-sm text-blue-900 font-semibold py-1" }, "‹ " + group),
            !showGroups && mode === "rep" && mtH("div", { className: "text-xs font-bold text-stone-400 uppercase tracking-wide" }, "Quem é você?"),
            !showGroups && names.map((p) => mode === "rep"
                ? mtH("button", { key: p.slug, onClick: () => onPickRep(p.supKey, p.name, p.slug), className: btn },
                    mtH("span", { className: "font-medium text-stone-800" }, p.name),
                    !needGroup && groupNames.length > 1 && mtH("span", { className: "text-xs text-stone-400 shrink-0" }, p.group))
                : mtH("button", { key: p.name, onClick: () => onPickSup(p.name), className: btn },
                    mtH("span", { className: "font-medium text-stone-800" }, p.name),
                    mtH("span", { className: "text-xs text-stone-400 shrink-0" }, p.n + (p.n === 1 ? " vendedor" : " vendedores")))),
            !showGroups && names.length === 0 && mtH("div", { className: "text-sm text-stone-400 text-center py-6" }, "Ninguém neste canal.")));
}
function BackHeader_({ title, subtitle, onBack }) {
    return mtH("div", { "data-shellhide": "1", className: "bg-blue-900 text-white px-4 pb-2.5 sticky top-0 z-20", style: { paddingTop: "max(env(safe-area-inset-top), 0.5rem)" } },
        mtH("div", { className: "flex items-center gap-2" },
            mtH("button", { onClick: onBack, className: "p-1 -ml-1 shrink-0 active:opacity-70" }, mtH(ChevronLeft, { size: 20 })),
            mtH("div", { className: "min-w-0" },
                mtH("h2", { className: "text-base font-bold leading-tight truncate" }, title),
                subtitle && mtH("p", { className: "text-blue-200 text-[11px] leading-tight truncate" }, subtitle))));
}

// Route files are imported per channel: each import replaces only that channel's clients
const ROUTE_CHANNELS = [["INFORMAL LUANDA", "Informal Luanda"], ["CASHVAN", "Cash Van"], ["CABINDA PROVINCE", "Cabinda"], ["HUAMBO PROVINCE", "Huambo"], ["LOBITO PROVINCE", "Lobito"], ["LUBANGO PROVINCE", "Lubango"], ["MALANJE PROVINCE", "Malanje"], ["SAURIMO PROVINCE", "Saurimo"]];
// ======================= EMPRESA: exportar todos os dados =======================
// Para entregar à empresa (por exemplo, no dia em que sair): descarrega TODOS os dados guardados no
// Firebase num ficheiro Excel legível + uma cópia completa em JSON. Os PINs de acesso não são incluídos.
const EXPORT_COLLECTIONS = ["clients", "products", "settings", "visits", "sup_visits", "admin_visits", "orders", "metas_team", "metas_items", "metas_meta", "metas_targets", "metas_sales", "metas_forecast"];
const EXPORT_PRIVATE_FIELDS = ["pins", "adminPin", "ownerPin"];
const EXPORT_SINGLE_DOCS = { clients: ["current", "current_1", "current_2", "current_3", "current_4", "current_5", "current_6", "current_7"], products: ["current"], settings: ["app", "empresa"], metas_meta: ["index"], metas_items: ["current"], metas_team: ["current"] };
const EXPORT_SHEET_NAMES = { clients: "Clientes", products: "Produtos", settings: "Definicoes", visits: "Visitas vendedores", sup_visits: "Visitas supervisores", admin_visits: "Visitas administracao", orders: "Encomendas", metas_team: "Equipa", metas_items: "Artigos metas", metas_meta: "Metas indice", metas_targets: "Metas", metas_sales: "Vendas", metas_forecast: "Previsoes" };
function exportCell(v) {
    if (v === null || v === undefined) return "";
    if (typeof v === "object" && typeof v.toDate === "function") { try { return v.toDate().toISOString(); } catch (e) { return ""; } }
    if (typeof v === "object") { const s = JSON.stringify(v); return s.length > 32000 ? s.slice(0, 32000) + "…(ver JSON)" : s; }
    if (typeof v === "string" && v.length > 32000) return v.slice(0, 32000) + "…(ver JSON)";
    return v;
}
function exportFlat(obj, prefix) {
    const o = {};
    Object.entries(obj || {}).forEach(([k, v]) => {
        const key = prefix ? prefix + "." + k : k;
        if (v && typeof v === "object" && !Array.isArray(v) && typeof v.toDate !== "function" && !prefix && Object.keys(v).length <= 30) Object.assign(o, exportFlat(v, key));
        else o[key] = exportCell(v);
    });
    return o;
}
function exportRows(coll, docs) {
    const rows = [];
    docs.forEach(({ id, data }) => {
        if (Array.isArray(data.data)) data.data.forEach((it) => rows.push(Object.assign({ Documento: id }, exportFlat(it && typeof it === "object" ? it : { valor: it }))));
        else if (data.entries && typeof data.entries === "object" && !Array.isArray(data.entries)) {
            const rest = Object.assign({}, data); delete rest.entries;
            Object.entries(data.entries).forEach(([k, e]) => rows.push(Object.assign({ Documento: id, Chave: k }, exportFlat(e && typeof e === "object" ? e : { valor: e }), exportFlat(rest, "doc"))));
            if (!Object.keys(data.entries).length) rows.push(Object.assign({ Documento: id }, exportFlat(rest)));
        }
        else rows.push(Object.assign({ Documento: id }, exportFlat(data)));
    });
    return rows;
}
// Colunas conhecidas (ver comentários junto a metas_sales / metas_forecast / metas_targets).
function exportRowHeaders(coll, id) {
    if (coll === "metas_targets") return ["Vendedor", "Código artigo", "Meta", "Base"];
    if (coll === "metas_forecast") return ["Código artigo", "Caixas", "Descrição", "Família", "Subfamília"];
    if (coll === "metas_sales") {
        if (id === "aging") return ["Cliente", "Nome", "Vendedor", "Total", "Não vencido", "1-30 dias", "31-60 dias", "61-90 dias", "91-180 dias", "+180 dias", "Limite de crédito"];
        if (id === "ful-index") return ["Mês"];
        if (/^ful-\d{4}-\d{2}$/.test(id)) return ["Tipo", "Vendedor", "Código artigo", "Qtd vendida", "Kz vendido", "Qtd faturada", "Kz faturado", "Vendido (T)", "Faturado (T)"];
        if (/^\d{4}-\d{2}$/.test(id)) return ["Vendedor", "Código artigo", "Quantidade"];
    }
    return [];
}
// Documentos com uma lista "rows" (cada linha guardada como lista) -> uma folha por documento.
function exportRowSheets(coll, docs) {
    const out = [];
    docs.forEach(({ id, data }) => {
        if (!Array.isArray(data.rows)) return;
        const head = exportRowHeaders(coll, id.replace(/_p\d+$/, ""));
        const rows = data.rows.map((r) => {
            let a = r;
            if (typeof a === "string" && a[0] === "[") { try { a = JSON.parse(a); } catch (e) { } }
            if (!Array.isArray(a)) a = [a];
            const o = {};
            a.forEach((v, i) => { o[head[i] || ("Coluna " + (i + 1))] = exportCell(v); });
            return o;
        });
        out.push({ name: (EXPORT_SHEET_NAMES[coll] || coll) + " " + id, rows });
    });
    return out;
}
// Documentos com um mapa "map" (equipa, artigos) -> uma linha por entrada.
function exportMapRows(docs, keyName) {
    const rows = [];
    docs.forEach(({ data }) => {
        if (!data.map || typeof data.map !== "object") return;
        Object.entries(data.map).forEach(([k, v]) => rows.push(Object.assign({ [keyName]: k }, exportFlat(v && typeof v === "object" ? v : { valor: v }))));
    });
    return rows;
}
function exportDownloadBlob(blob, name) {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
}
async function empresaExportAll(onProgress) { await needLib("xlsx");
    if (!db) throw new Error("Sem ligação ao Firebase.");
    const all = {}, counts = [];
    for (const c of EXPORT_COLLECTIONS) {
        onProgress && onProgress("A ler " + (EXPORT_SHEET_NAMES[c] || c) + "…");
        let docs;
        try {
            if (EXPORT_SINGLE_DOCS[c]) {
                // coleções de documento fixo: as regras do Firestore só deixam ler cada documento pelo nome
                docs = [];
                for (const id of EXPORT_SINGLE_DOCS[c]) { const d = await db.doc(c + "/" + id).get({ source: "server" }); if (d.exists) docs.push(d); }
            }
            else docs = (await db.collection(c).get({ source: "server" })).docs;
        }
        catch (e) { throw new Error("Não foi possível ler \"" + c + "\" do servidor. Verifique a internet e tente novamente."); }
        all[c] = docs.map((d) => {
            const data = Object.assign({}, d.data());
            if (c === "settings") Object.keys(data).forEach((f) => { if (EXPORT_PRIVATE_FIELDS.includes(f) || /^pins?[._]/i.test(f) || /pin$/i.test(f)) delete data[f]; });
            return { id: d.id, data };
        });
    }
    onProgress && onProgress("A criar o ficheiro Excel…");
    const stamp = todayISO();
    const safe = (EMPRESA.nome || "empresa").replace(/[^A-Za-z0-9]+/g, "_").replace(/^_|_$/g, "") || "empresa";
    const wb = XLSX.utils.book_new();
    const readme = [{ Item: "Empresa", Valor: EMPRESA.nome }, { Item: "Exportado em", Valor: new Date().toLocaleString("pt-PT") }, { Item: "Nota", Valor: "Cópia de todos os dados da empresa guardados na aplicação. Os PINs de acesso não estão incluídos. A cópia completa e exata está no ficheiro .json." }];
    const usedNames = new Set(["Leia-me"]);
    const sheetName = (n) => { let b = n.replace(/[\\\/\?\*\[\]:]/g, "-").slice(0, 31), x = b, i = 2; while (usedNames.has(x)) x = b.slice(0, 28) + " " + (i++); usedNames.add(x); return x; };
    EXPORT_COLLECTIONS.forEach((c) => {
        if (["metas_sales", "metas_targets", "metas_forecast"].includes(c)) {
            const sheets = exportRowSheets(c, all[c]);
            const n = sheets.reduce((t, x) => t + x.rows.length, 0);
            counts.push([EXPORT_SHEET_NAMES[c] || c, all[c].length, n]);
            readme.push({ Item: (EXPORT_SHEET_NAMES[c] || c), Valor: all[c].length + " documento(s), " + n + " linha(s), em folhas separadas" });
            sheets.forEach((x) => { if (x.rows.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(x.rows), sheetName(x.name)); });
            return;
        }
        const rows = c === "metas_team" ? exportMapRows(all[c], "Nome") : c === "metas_items" ? exportMapRows(all[c], "Código artigo") : exportRows(c, all[c]);
        counts.push([EXPORT_SHEET_NAMES[c] || c, all[c].length, rows.length]);
        readme.push({ Item: (EXPORT_SHEET_NAMES[c] || c), Valor: all[c].length + " documento(s), " + rows.length + " linha(s)" });
        if (rows.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), sheetName(EXPORT_SHEET_NAMES[c] || c));
    });
    const ws0 = XLSX.utils.json_to_sheet(readme);
    XLSX.utils.book_append_sheet(wb, ws0, "Leia-me");
    wb.SheetNames.unshift(wb.SheetNames.pop()); // "Leia-me" como primeira folha
    XLSX.writeFile(wb, "Dados_" + safe + "_" + stamp + ".xlsx");
    const json = JSON.stringify({ empresa: EMPRESA.nome, exportadoEm: new Date().toISOString(), colecoes: all }, (k, v) => (v && typeof v === "object" && typeof v.toDate === "function") ? v.toDate().toISOString() : v, 1);
    exportDownloadBlob(new Blob([json], { type: "application/json" }), "Dados_" + safe + "_" + stamp + ".json");
    return counts;
}
// ======================= EMPRESA: ecrã de definições =======================
function EmpresaSettings() {
    const [cfg, setCfg] = useState(() => empresaClone(EMPRESA));
    const [msg, setMsg] = useState(null);
    const [busy, setBusy] = useState(false);
    const [exp, setExp] = useState({ busy: false, text: "", err: false });
    const set = (patch) => { setCfg(Object.assign({}, cfg, patch)); setMsg(null); };
    const inp = "w-full border border-stone-300 rounded-lg px-3 py-2 text-sm bg-white";
    const card = "bg-white border border-stone-200 rounded-xl p-4 mb-3";
    const h = (t, sub) => mtH("div", { className: "mb-2" }, mtH("div", { className: "text-sm font-bold text-stone-800" }, t), sub && mtH("div", { className: "text-xs text-stone-500" }, sub));
    const pickImage = (onImg) => {
        const f = document.createElement("input"); f.type = "file"; f.accept = "image/*";
        f.onchange = async () => { const file = f.files && f.files[0]; if (!file) return; try { onImg(await empresaResizeImage(file, 256)); } catch (e) { setMsg({ err: true, text: String(e.message || e) }); } };
        f.click();
    };
    const save = async () => {
        const clean = empresaMerge(cfg);
        if (payloadBytes(clean) > FIRESTORE_DOC_LIMIT_BYTES) return setMsg({ err: true, text: "As imagens são grandes demais (" + fmtKB(payloadBytes(clean)) + "). Use logótipos mais pequenos." });
        const codes = clean.canais.map((c) => c.codigo);
        if (new Set(codes).size !== codes.length) return setMsg({ err: true, text: "Há dois canais com o mesmo código." });
        setBusy(true);
        const ok = await fsSet("settings/empresa", clean, false);
        setBusy(false);
        if (!ok) return setMsg({ err: true, text: "Não foi possível gravar no Firebase. Verifique a ligação e tente novamente." });
        empresaApply(clean, true);
        setCfg(empresaClone(EMPRESA));
        setMsg({ err: false, text: "Guardado. Todos os telemóveis vão ver as alterações." });
    };
    const reset = () => { if (confirm("Repor todos os valores originais? (Só fica definitivo depois de carregar em Guardar.)")) set(empresaClone(EMPRESA_DEFAULT)); };
    const runExport = async () => {
        setExp({ busy: true, text: "A começar…", err: false });
        try {
            const counts = await empresaExportAll((t) => setExp({ busy: true, text: t, err: false }));
            const total = counts.reduce((s, c) => s + c[1], 0);
            // lembrete mensal de cópia de segurança (Administração): guarda a data desta exportação
            fsSet("settings/app", { lastBackup: todayISO() }, true);
            setExp({ busy: false, err: false, text: "Concluído: " + total + " documentos exportados. Foram descarregados 2 ficheiros (Excel e JSON)." });
        }
        catch (e) { setExp({ busy: false, err: true, text: String(e.message || e) }); }
    };
    const marcas = cfg.marcas, canais = cfg.canais;
    const setMarca = (i, p) => set({ marcas: marcas.map((m, j) => j === i ? Object.assign({}, m, p) : m) });
    const setCanal = (i, p) => set({ canais: canais.map((c, j) => j === i ? Object.assign({}, c, p) : c) });
    const smallBtn = "text-xs border border-stone-300 bg-white rounded-lg px-2.5 py-1.5 font-semibold text-stone-700 active:bg-stone-100 shrink-0";
    return mtH("div", { className: "p-4 max-w-xl mx-auto" },
        mtH("div", { className: card },
            h("Nome da empresa", "Aparece nas encomendas em PDF."),
            mtH("input", { className: inp, value: cfg.nome, onChange: (e) => set({ nome: e.target.value }) })),
        mtH("div", { className: card },
            h("Logótipo", "Aparece no ecrã de entrada e nas encomendas em PDF."),
            mtH("div", { className: "flex items-center gap-3" },
                mtH("img", { src: cfg.logo || "icon-512.png", alt: "", className: "w-16 h-16 rounded-xl object-contain bg-white border border-stone-200" }),
                mtH("button", { className: smallBtn, onClick: () => pickImage((d) => set({ logo: d })) }, "Alterar"),
                cfg.logo && mtH("button", { className: smallBtn, onClick: () => set({ logo: "" }) }, "Usar o original"))),
        mtH("div", { className: card },
            h("Marcas", "Logótipos mostrados no topo do ecrã de entrada."),
            marcas.map((m, i) => mtH("div", { key: i, className: "flex items-center gap-2 mb-2" },
                mtH("img", { src: m.logo || "icon-192.png", alt: "", className: "w-12 h-8 object-contain bg-stone-50 border border-stone-200 rounded" }),
                mtH("input", { className: inp, value: m.nome, onChange: (e) => setMarca(i, { nome: e.target.value }) }),
                mtH("button", { className: smallBtn, onClick: () => pickImage((d) => setMarca(i, { logo: d })) }, "Logo"),
                mtH("button", { className: smallBtn + " text-rose-700", onClick: () => set({ marcas: marcas.filter((_, j) => j !== i) }) }, "✕"))),
            mtH("button", { className: smallBtn, onClick: () => set({ marcas: [...marcas, { nome: "Nova marca", logo: "" }] }) }, "+ Adicionar marca")),
        mtH("div", { className: card },
            h("Grupos de canais", "Nomes dos separadores usados nos rankings, rotas e relatórios."),
            EMPRESA_GRUPOS.map((g) => mtH("div", { key: g, className: "flex items-center gap-2 mb-2" },
                mtH("div", { className: "text-xs text-stone-400 w-16 shrink-0" }, g),
                mtH("input", { className: inp, value: cfg.grupos[g] || "", onChange: (e) => set({ grupos: Object.assign({}, cfg.grupos, { [g]: e.target.value }) }) })))),
        mtH("div", { className: card },
            h("Canais", "O código tem de ser igual ao que aparece nos ficheiros importados."),
            canais.map((c, i) => mtH("div", { key: i, className: "border border-stone-200 rounded-lg p-2 mb-2" },
                mtH("div", { className: "flex gap-2 mb-1.5" },
                    mtH("input", { className: inp, placeholder: "Código", value: c.codigo, onChange: (e) => setCanal(i, { codigo: e.target.value.toUpperCase() }) }),
                    mtH("button", { className: smallBtn + " text-rose-700", onClick: () => set({ canais: canais.filter((_, j) => j !== i) }) }, "✕")),
                mtH("div", { className: "flex gap-2" },
                    mtH("input", { className: inp, placeholder: "Nome", value: c.nome, onChange: (e) => setCanal(i, { nome: e.target.value }) }),
                    mtH("select", { className: inp, value: c.grupo, onChange: (e) => setCanal(i, { grupo: e.target.value }) }, EMPRESA_GRUPOS.map((g) => mtH("option", { key: g, value: g }, cfg.grupos[g] || g)))))),
            mtH("button", { className: smallBtn, onClick: () => set({ canais: [...canais, { codigo: "", nome: "", grupo: "formal" }] }) }, "+ Adicionar canal")),
        mtH("div", { className: card },
            h("Códigos do cliente", "Nomes das colunas de código nos PDF e ficheiros Excel."),
            [["codigo1", "Código principal"], ["codigo2", "Código secundário"]].map(([k, l]) => mtH("div", { key: k, className: "flex items-center gap-2 mb-2" },
                mtH("div", { className: "text-xs text-stone-400 w-24 shrink-0" }, l),
                mtH("input", { className: inp, value: cfg[k].nome, onChange: (e) => set({ [k]: Object.assign({}, cfg[k], { nome: e.target.value }) }) }),
                mtH("label", { className: "flex items-center gap-1 text-xs text-stone-600 shrink-0" },
                    mtH("input", { type: "checkbox", checked: cfg[k].mostrar, onChange: (e) => set({ [k]: Object.assign({}, cfg[k], { mostrar: e.target.checked }) }) }), "Mostrar")))),
        msg && mtH("div", { className: "text-sm rounded-lg p-3 border mb-3 " + (msg.err ? "bg-rose-50 border-rose-200 text-rose-800" : "bg-emerald-50 border-emerald-200 text-emerald-800") }, msg.text),
        mtH("div", { className: "flex gap-2 mb-6" },
            mtH("button", { disabled: busy, onClick: save, className: "flex-1 bg-blue-900 text-white rounded-lg py-3 text-sm font-semibold active:bg-blue-950 disabled:opacity-50" }, busy ? "A guardar…" : "Guardar"),
            mtH("button", { onClick: reset, className: "bg-white border border-stone-300 text-stone-700 rounded-lg px-4 py-3 text-sm font-semibold active:bg-stone-100" }, "Repor originais")),
        mtH("div", { className: "border-t-2 border-stone-200 pt-4" },
            h("Exportar todos os dados", "Descarrega tudo o que está guardado (clientes, rotas, visitas, encomendas, metas e vendas) num ficheiro Excel e numa cópia completa em JSON. Os PINs não são incluídos. Use-o, por exemplo, para entregar os dados à empresa."),
            exp.text && mtH("div", { className: "text-sm rounded-lg p-3 border mb-3 " + (exp.err ? "bg-rose-50 border-rose-200 text-rose-800" : "bg-stone-50 border-stone-200 text-stone-700") }, exp.text),
            mtH("button", { disabled: exp.busy, onClick: runExport, className: "w-full bg-emerald-700 text-white rounded-lg py-3 text-sm font-semibold flex items-center justify-center gap-2 active:bg-emerald-800 disabled:opacity-50" },
                mtH(Download, { size: 16 }), exp.busy ? "A exportar…" : "Exportar todos os dados")));
}
function routeChannelOf(c) { return (c && c.routeChannel) || "INFORMAL LUANDA"; }
function RouteApp() {
    var _a, _b;
    const [clients, setClientsRaw] = useState(DEFAULT_CLIENTS);
    const clientsJsonRef = useRef(null);
    const setClients = (next) => {
        let j = null;
        try { j = JSON.stringify(next); } catch (e) { }
        if (j !== null && j === clientsJsonRef.current) return;
        clientsJsonRef.current = j;
        setClientsRaw(next);
    };
    const [productCatalog, setProductCatalog] = useState(PRODUCTS.map((name) => ({ name, price: 0 })));
    const [weekLabel, setWeekLabel] = useState("Week A");
    const [settingsLoaded, setSettingsLoaded] = useState(false);
    const [screen, setScreen] = useState("home");
    const [activeSupervisor, setActiveSupervisor] = useState(null);
    const [activeRep, setActiveRep] = useState(null);
    const [visits, setVisits] = useState({});
    const [importMsg, setImportMsg] = useState(null);
    const [importProductsMsg, setImportProductsMsg] = useState(null);
    const [expandedClient, setExpandedClient] = useState(null);
    const [locationError, setLocationError] = useState(null);
    const [gpsCapturing, setGpsCapturing] = useState(false);
    // "gpsSlow" turns on when location takes >10 s, to tell the person the app is still trying.
    const [gpsSlow, setGpsSlow] = useState(false);
    const [draftNote, setDraftNote] = useState("");
    const [draftOrder, setDraftOrder] = useState(null);
    const [draftPayment, setDraftPayment] = useState(null);
    const [draftOrderItems, setDraftOrderItems] = useState([]);
    const [orderItemQty, setOrderItemQty] = useState("1");
    const [orderItemValue, setOrderItemValue] = useState("");
    const [reportFromDate, setReportFromDate] = useState(() => {
        const d = new Date();
        d.setDate(d.getDate() - 6);
        return localDateISO(d);
    });
    const [reportToDate, setReportToDate] = useState(() => todayISO());
    const reportDates = useMemo(() => dateRangeArray(reportFromDate, reportToDate), [reportFromDate, reportToDate]);
    const [overdueMarketFilter, setOverdueMarketFilter] = useState("");
    const [overdueSearch, setOverdueSearch] = useState("");
    const [repTab, setRepTab] = useState("rota");
    const [supTab, setSupTab] = useState("equipa");
    const [expandedRepSlug, setExpandedRepSlug] = useState(null);
    const [adminExpandedSup, setAdminExpandedSup] = useState(null);
    const [activeAdminReportTab, setActiveAdminReportTab] = useState("geral");
    const [encomendasView, setEncomendasView] = useState("historico");
    const [visibilityTick, setVisibilityTick] = useState(0);
    // client debts (Aging) for the route cards: loaded once a day on route screens
    const [routeAging, setRouteAging] = useState({});
    const routeAgingLoadedRef = useRef(false);
    useEffect(() => {
        const onAging = (e) => { const m = {}; ((e && e.detail) || []).forEach((r) => { m[r[0]] = r; }); routeAgingLoadedRef.current = true; setRouteAging(m); };
        window.addEventListener("mt-aging", onAging);
        return () => window.removeEventListener("mt-aging", onAging);
    }, []);
    const [resumeTick, setResumeTick] = useState(0);
    const hiddenAtRef = useRef(0);
    // ---- Route list download saver ----
    // The whole route list (clients/current) is big. Each import stamps it with a version "v" and
    // copies that version to settings/app.routesVersion (a tiny document). Phones compare versions
    // and download the list only when it changed, plus once per day as a safety net.
    // Without a version (older data, or if Firebase ever refuses the field) the app behaves exactly
    // like the previous version: download on every start/return + live listener.
    const [routesOn, setRoutesOn] = useState(false);
    const routesVersionRef = useRef(null);
    const clientsMetaRef = useRef({ v: null, day: null });
    const refreshRoutesRef = useRef(null);
    // Some mobile browsers can disrupt in-flight requests when the app is
    // backgrounded (e.g. switching away to view a downloaded Excel export).
    // Re-trigger data loads whenever the app becomes visible again, rather
    // than assuming an interrupted fetch recovered cleanly on its own.
    useEffect(() => {
        const onHidden = () => { if (document.visibilityState === "hidden") hiddenAtRef.current = Date.now(); };
        const onBlur = () => { if (!hiddenAtRef.current) hiddenAtRef.current = Date.now(); };
        const onVisible = () => {
            if (document.visibilityState === "visible") {
                // away for 2+ minutes -> refresh the report screens once
                if (hiddenAtRef.current && Date.now() - hiddenAtRef.current >= 120000) setResumeTick((t) => t + 1);
                hiddenAtRef.current = 0;
                if (!routesVersionRef.current) gotServerClientsRef.current = false;
                if (refreshRoutesRef.current) refreshRoutesRef.current();
                setVisibilityTick((t) => t + 1);
            }
        };
        document.addEventListener("visibilitychange", onHidden);
        window.addEventListener("blur", onBlur);
        document.addEventListener("visibilitychange", onVisible);
        window.addEventListener("focus", onVisible);
        return () => {
            document.removeEventListener("visibilitychange", onHidden);
            window.removeEventListener("blur", onBlur);
            document.removeEventListener("visibilitychange", onVisible);
            window.removeEventListener("focus", onVisible);
        };
    }, []);
    const [adminExpandedRep, setAdminExpandedRep] = useState(null);
    const [expandedWeekDay, setExpandedWeekDay] = useState(null);
    const [weeklyViewWeek, setWeeklyViewWeek] = useState("Week A");
    const [supRouteRepSlug, setSupRouteRepSlug] = useState(null);
    const [supRouteViewWeek, setSupRouteViewWeek] = useState("Week A");
    const [supRouteExpandedDay, setSupRouteExpandedDay] = useState(null);
    const [mapDate, setMapDate] = useState(() => todayISO());
    const [mapContext, setMapContext] = useState(null); // { kind: "visits"|"sup_visits", slug, name }
    const [mapEntries, setMapEntries] = useState([]);
    const [mapLoading, setMapLoading] = useState(false);
    const [spotSearch, setSpotSearch] = useState("");
    const [expandedSpotClient, setExpandedSpotClient] = useState(null);
    const [draftSpotNote, setDraftSpotNote] = useState("");
    const [draftSpotOrder, setDraftSpotOrder] = useState(null);
    const [draftSpotPayment, setDraftSpotPayment] = useState(null);
    const [adminVisitSearch, setAdminVisitSearch] = useState("");
    const [adminVisitSelectedClient, setAdminVisitSelectedClient] = useState(null);
    const [draftAdminVisitNote, setDraftAdminVisitNote] = useState("");
    const [draftAdminVisitOrder, setDraftAdminVisitOrder] = useState(null);
    const [draftAdminVisitPayment, setDraftAdminVisitPayment] = useState(null);
    const [adminVisitMsg, setAdminVisitMsg] = useState(null);
    const [adminMyVisitsData, setAdminMyVisitsData] = useState({ rows: [], visited: 0, skipped: 0, loading: true });
    const [adminAllVisitsData, setAdminAllVisitsData] = useState({ perPerson: [], allRows: [], perTeam: [], totalSalesKz: 0, loading: true });
    const [adminPersonOrdersData, setAdminPersonOrdersData] = useState({ history: [], loading: true });
    const [adminAllOrdersData, setAdminAllOrdersData] = useState({ history: [], pendingFill: [], loading: true });
    const [adminOverdueData, setAdminOverdueData] = useState({ overdue: [], loading: true });
    const [resetConfirmText, setResetConfirmText] = useState("");
    const [resetInProgress, setResetInProgress] = useState(false);
    const [resetResultMsg, setResetResultMsg] = useState(null);
    const [adminTodaySummary, setAdminTodaySummary] = useState({ perRep: [], perSup: [], loading: true });
    const [adminSupPickSlug, setAdminSupPickSlug] = useState(null);
    const [adminSupReportData, setAdminSupReportData] = useState({ rows: [], visited: 0, skipped: 0, loading: true });
    const [adminRepPickSlug, setAdminRepPickSlug] = useState(null);
    const [adminRepReportData, setAdminRepReportData] = useState({ rows: [], visited: 0, skipped: 0, loading: true });
    const [supDashData, setSupDashData] = useState([]);
    const [supDashLoading, setSupDashLoading] = useState(false);
    const [pins, setPins] = useState({});
    const [adminPin, setAdminPin] = useState(null);
    const [pendingAuth, setPendingAuth] = useState(null);
    const [pinField, setPinField] = useState("");
    const [pinConfirmField, setPinConfirmField] = useState("");
    const [pinError, setPinError] = useState("");
    const [adminField, setAdminField] = useState("");
    const [adminNewConfirmField, setAdminNewConfirmField] = useState("");
    const [adminError, setAdminError] = useState("");
    const [adminAuthed, setAdminAuthed] = useState(false);
    const adminAuthedRef = useRef(false);
    adminAuthedRef.current = adminAuthed;
    const [isTestSession, setIsTestSession] = useState(false);
    const [adminMsg, setAdminMsg] = useState(null);
    const [ownerPin, setOwnerPin] = useState(null);
    const [focusConfig, setFocusConfig] = useState(null);
    const [lastBackup, setLastBackup] = useState(null);
    const [ownerAuthed, setOwnerAuthed] = useState(false);
    const [ownerField, setOwnerField] = useState("");
    const [ownerNewConfirmField, setOwnerNewConfirmField] = useState("");
    const [ownerError, setOwnerError] = useState("");
    const roster = useMemo(() => buildRoster(clients), [clients]);
    const [adminChan, setAdminChanRaw] = useState(() => { try { return localStorage.getItem("adminChan") || "all"; } catch (e) { return "all"; } });
    const setAdminChan = (v) => { setAdminChanRaw(v); try { localStorage.setItem("adminChan", v); } catch (e) { } };
    // channel tab of each salesperson (from their clients) and of each supervisor (where most of the team works)
    const chanTabOf = useMemo(() => {
        const n = {};
        clients.forEach((c) => { const t = lgTabOf(c.routeChannel); const o = n[c.salespersonSlug] || (n[c.salespersonSlug] = {}); o[t] = (o[t] || 0) + 1; });
        const rep = {}; Object.entries(n).forEach(([s, o]) => { rep[s] = Object.entries(o).sort((a, b) => b[1] - a[1])[0][0]; });
        const sup = {}; Object.entries(roster).forEach(([sv, reps]) => { const o = {}; reps.forEach((r) => { const t = rep[r.slug] || "informal"; o[t] = (o[t] || 0) + 1; }); const top = Object.entries(o).sort((a, b) => b[1] - a[1])[0]; sup[slugify(sv)] = top ? top[0] : "informal"; });
        return { rep, sup };
    }, [clients, roster]);
    const [pinsLoaded, setPinsLoaded] = useState(false);
    const usedRosterRef = useRef({});
    const usedRoster = useMemo(() => {
        if (!pinsLoaded) return usedRosterRef.current;
        const o = {};
        Object.entries(roster).forEach(([sup, reps]) => { const r = reps.filter((x) => pins[x.slug]); if (r.length || pins[slugify(sup)]) o[sup] = r; });
        const key = JSON.stringify(o), prev = JSON.stringify(usedRosterRef.current);
        if (key !== prev) usedRosterRef.current = o;
        return usedRosterRef.current;
    }, [roster, pins, pinsLoaded]);
    // ---- Metas: SAP team structure (seller -> supervisor/channel/manager) ----
    const [metasTeam, setMetasTeam] = useState({});
    const mgrSlugs = useMemo(() => { const o = {}; Object.values(metasTeam).forEach((t) => { if (t && t.mgr) o[slugify(t.mgr)] = 1; if (t && t.dir) o[slugify(t.dir)] = 1; }); return o; }, [metasTeam]);
    const visitClients = useMemo(() => clients.filter((c) => !mgrSlugs[c.salespersonSlug] && lgTabOf(c.routeChannel) !== "formal"), [clients, mgrSlugs]);
    const [metasScope, setMetasScope] = useState(null);
    useEffect(() => {
        const unsub = fsSubscribeDoc("metas_team/current", (data) => setMetasTeam((() => { const m = Object.assign({}, (data && data.map) || {}); Object.keys(m).forEach((k) => { if (/^_[A-Z]+_$/.test(k)) delete m[k]; }); return m; })()));
        return unsub;
    }, []);
    // SAP supervisor (slug) -> route supervisor name, when they share salespeople (e.g. "ERMIAS YOUNAS" -> "Ermias")
    const metasAlias = useMemo(() => {
        const repToSup = {};
        Object.entries(roster).forEach(([sup, reps]) => reps.forEach((r) => { repToSup[r.slug] = sup; }));
        const alias = {};
        Object.entries(metasTeam).forEach(([seller, t]) => {
            if (t.sup && repToSup[slugify(seller)] && !alias[slugify(t.sup)]) alias[slugify(t.sup)] = repToSup[slugify(seller)];
        });
        return alias;
    }, [roster, metasTeam]);
    // Roster used by the login pickers: route teams + salespeople who only exist in SAP (Metas only)
    const pickRoster = useMemo(() => {
        const out = {};
        Object.entries(roster).forEach(([sup, reps]) => { out[sup] = reps.slice(); });
        const known = new Set();
        Object.values(out).forEach((reps) => reps.forEach((r) => known.add(r.slug)));
        Object.entries(metasTeam).forEach(([seller, t]) => {
            const s = slugify(seller);
            if (!s || known.has(s) || !t.sup) return;
            const key = metasAlias[slugify(t.sup)] || Object.keys(out).find((k) => slugify(k) === slugify(t.sup)) || t.sup;
            (out[key] = out[key] || []).push({ name: seller, slug: s, count: 0, metasOnly: true });
            known.add(s);
        });
        const sorted = {};
        Object.keys(out).sort((a, b) => a.localeCompare(b)).forEach((k) => { sorted[k] = out[k]; });
        return sorted;
    }, [roster, metasTeam, metasAlias]);
    const [loginTab, setLoginTab] = useState("informal");
    const [importChannel, setImportChannel] = useState("");
    const [loginGroup, setLoginGroup] = useState(null);
    const [remembered, setRemembered] = useState(() => { try { return JSON.parse(lsGet("pr_remember_user") || "null"); } catch (e) { return null; } });
    const [switchPinField, setSwitchPinField] = useState("");
    const [switchError, setSwitchError] = useState("");
    const rememberUser = (u) => { lsSet("pr_remember_user", JSON.stringify(u)); setRemembered(u); };
    const forgetUser = () => { try { localStorage.removeItem("pr_remember_user"); } catch (e) { } setRemembered(null); };
    const metasManagers = useMemo(() => [...new Set(Object.values(metasTeam).map((t) => t.mgr).filter(Boolean))].sort(), [metasTeam]);
    const clientsForLookup = useMemo(() => [...clients, ...TEST_CLIENTS], [clients]);
    useMemo(() => { const m = {}; clients.forEach((c) => { if (c.id && c.oldCode) m[mtCode(c.id)] = c.oldCode; }); window.__mtRoutePrim = m; window.__mtRouteClients = clients; }, [clients]);
    const dateISO = todayISO();
    const dayName = todayDayName();
    // ---- Load & subscribe: clients (shared reference data) ----
    // The route list must always come from the SERVER. After a day or more without opening the
    // app, the phone's offline copy can be an older route file; a cached copy must never replace
    // (or be shown instead of) the server version.
    const gotServerClientsRef = useRef(false);
    const routesDayKey = "routesDownloadedDay";
    const takeServerClients = (data) => {
        gotServerClientsRef.current = true;
        clientsMetaRef.current = { v: data.v || null, day: todayISO() };
        try { localStorage.setItem(routesDayKey, todayISO()); } catch (e) { }
        setClients(data.data);
        // one-time setup: a route list saved by the previous app version has no version yet
        if (!data.v && adminAuthedRef.current) initRoutesVersion();
    };
    const initRoutesBusyRef = useRef(false);
    const initRoutesVersion = async () => {
        if (initRoutesBusyRef.current) return;
        initRoutesBusyRef.current = true;
        try {
            const v = String(Date.now());
            if (await fsUpdate("clients/current", { v })) {
                clientsMetaRef.current = { v, day: todayISO() };
                await fsSet("settings/app", { routesVersion: v }, true);
            }
        }
        finally { initRoutesBusyRef.current = false; }
    };
    // one check at a time ("visibilitychange" and "focus" fire together); a request that arrives
    // during a check runs once more right after it, so a new import is never missed
    const refreshBusyRef = useRef(false);
    const refreshAgainRef = useRef(false);
    const refreshRoutes = async () => {
        if (refreshBusyRef.current) { refreshAgainRef.current = true; return; }
        refreshBusyRef.current = true;
        try {
            do { refreshAgainRef.current = false; await refreshRoutesNow(); } while (refreshAgainRef.current);
        }
        finally { refreshBusyRef.current = false; }
    };
    const refreshRoutesNow = async () => {
        const today = todayISO();
        // 1) ask the server for the current routes version (tiny document)
        let sv = null;
        try {
            const s = await db.doc("settings/app").get({ source: "server" });
            sv = s.exists ? (s.data().routesVersion || null) : null;
            routesVersionRef.current = sv;
        }
        catch (e) {
            // offline: keep what is on screen; if nothing yet, show the copy saved on this phone
            if (!gotServerClientsRef.current) {
                let data = null; try { data = await routesRead(); } catch (x) { }
                if (data && Array.isArray(data.data)) setClients(data.data);
            }
            return;
        }
        if (sv) {
            const meta = clientsMetaRef.current;
            // 2) the list on screen is already this version (and was confirmed today): nothing to do
            if (gotServerClientsRef.current && meta.v === sv && meta.day === today) return;
            // 3) app just opened: the copy saved on this phone is this exact version and was
            //    downloaded today -> use it, no download
            let lastDay = null;
            try { lastDay = localStorage.getItem(routesDayKey); } catch (e) { }
            if (lastDay === today) {
                try {
                    const d = await routesRead("cache");
                    if (d && d.v === sv && Array.isArray(d.data)) {
                        gotServerClientsRef.current = true;
                        clientsMetaRef.current = { v: sv, day: today };
                        setClients(d.data);
                        return;
                    }
                }
                catch (e) { /* no saved copy -> download below */ }
            }
        }
        // 4) download the full route list from the server
        try {
            const data = await routesRead("server");
            if (data && Array.isArray(data.data)) takeServerClients(data);
        }
        catch (e) {
            let data = null; try { data = await routesRead(); } catch (x) { }
            if (data && Array.isArray(data.data) && !gotServerClientsRef.current)
                setClients(data.data);
        }
    };
    refreshRoutesRef.current = refreshRoutes;
    useEffect(() => {
        if (adminAuthed && gotServerClientsRef.current && !clientsMetaRef.current.v && clients.length) initRoutesVersion();
    }, [adminAuthed]);
    useEffect(() => { refreshRoutes(); }, []);
    // Without a routes version: keep the previous behaviour (live listener, re-attached on return)
    useEffect(() => {
        if (!settingsLoaded || routesOn) return;
        let unsub = () => { };
        try {
            unsub = db.doc("clients/current").onSnapshot((snap) => {
                const fromCache = !!(snap.metadata && snap.metadata.fromCache);
                if (fromCache && gotServerClientsRef.current)
                    return;
                const data = snap.exists ? snap.data() : null;
                if (data && Number(data.parts) > 1) {
                    // lista em várias partes: lê também as outras partes
                    routesRead(fromCache ? undefined : "server").then((full) => {
                        if (!full) return;
                        if (!fromCache) takeServerClients(full); else setClients(full.data);
                    }).catch((e) => console.error("routes parts read failed", e));
                    return;
                }
                if (data && Array.isArray(data.data)) {
                    if (!fromCache) takeServerClients(data);
                    else setClients(data.data);
                }
            }, (err) => console.error("clients listener error", err));
        }
        catch (e) {
            console.error("clients listener failed", e);
        }
        return unsub;
    }, [settingsLoaded, routesOn, visibilityTick]);
    // A new day must never show yesterday's route: if the date changes while the app is open
    // (left open overnight, or across a holiday), refresh everything.
    useEffect(() => {
        let last = todayISO();
        const t = setInterval(() => {
            const now = todayISO();
            if (now !== last) {
                last = now;
                if (!routesVersionRef.current) gotServerClientsRef.current = false;
                if (refreshRoutesRef.current) refreshRoutesRef.current();
                setResumeTick((x) => x + 1);
                setVisibilityTick((x) => x + 1);
            }
        }, 60000);
        return () => clearInterval(t);
    }, []);
    // ---- Silent self-healing: if the app ever had real client data and then
    // finds itself empty later (the exact symptom of the background/export
    // disruption), automatically reload once rather than showing empty
    // screens. sessionStorage is used (not React state) because it survives
    // the kind of full in-place re-execution mobile browsers can do when
    // resuming a backgrounded tab. Scoped to admin/reports screens only, so
    // it never interrupts someone mid-task elsewhere (e.g. filling an order).
    useEffect(() => {
        if (clients.length > 0) {
            sessionStorage.setItem("hadClients", "1");
            sessionStorage.removeItem("autoReloadAttempted");
            return;
        }
        if (screen !== "admin-panel" && screen !== "admin-reports")
            return;
        if (sessionStorage.getItem("hadClients") !== "1")
            return;
        if (sessionStorage.getItem("autoReloadAttempted") === "1")
            return;
        const timer = setTimeout(() => {
            if (clients.length === 0) {
                sessionStorage.setItem("autoReloadAttempted", "1");
                window.location.reload();
            }
        }, 8000);
        return () => clearTimeout(timer);
    }, [clients, screen]);
    useEffect(() => {
        if (routeAgingLoadedRef.current || (screen !== "rep-dash" && screen !== "sup-dash")) return;
        routeAgingLoadedRef.current = true;
        mtAgingForRoute().then((m) => setRouteAging(m)).catch(() => { routeAgingLoadedRef.current = false; });
    }, [screen]);
    // ---- Load & subscribe: product catalog with prices ----
    useEffect(() => {
        const unsub = fsSubscribeDoc("products/current", (data) => {
            if (data && Array.isArray(data.data) && data.data.length > 0) {
                // Normalize brand/category text on read too (not just on import), so products already
                // saved with inconsistent case/spacing ("Ama" vs "AMA ") stop showing as separate,
                // mixed-together brands or categories in the pickers.
                const norm = (v) => String(v || "").replace(/\s+/g, " ").trim().toUpperCase();
                setProductCatalog(data.data.map((p) => (Object.assign(Object.assign({}, p), { brand: norm(p.brand), group: norm(p.group), materialGroup: norm(p.materialGroup) }))));
            }
        });
        return unsub;
    }, []);
    // ---- Load & subscribe: dados da empresa (nome, logótipos, canais...) ----
    const [, setEmpresaTick] = useState(0);
    useEffect(() => {
        empresaApply(EMPRESA, false);
        const unsub = fsSubscribeDoc("settings/empresa", (data) => { empresaApply(data, true); setEmpresaTick((t) => t + 1); });
        return unsub;
    }, []);
    // ---- Load & subscribe: settings (pins, adminPin, currentWeekLabel) ----
    useEffect(() => {
        const unsub = fsSubscribeDoc("settings/app", (data) => {
            setPins((data && data.pins) || {}); setPinsLoaded(true);
            setAdminPin((data && data.adminPin) || null);
            setOwnerPin((data && data.ownerPin) || null);
            setFocusConfig((data && data.focusProducts) || null);
            setLastBackup((data && data.lastBackup) || null);
            setWeekLabel((data && data.currentWeekLabel) || "Week A");
            const rv = (data && data.routesVersion) || null;
            routesVersionRef.current = rv;
            setRoutesOn(!!rv);
            if (rv && rv !== clientsMetaRef.current.v && refreshRoutesRef.current) refreshRoutesRef.current();
            setSettingsLoaded(true);
        });
        return unsub;
    }, []);
    const savePinsField = async (slug, pin) => {
        await fsSet("settings/app", { pins: { [slug]: pin } }, true);
    };
    // ---- Rep dashboard: live subscription to today's visits doc ----
    useEffect(() => {
        if (screen !== "rep-dash" || !activeRep)
            return;
        const unsub = fsSubscribeDoc(`visits/${dateISO}_${activeRep.slug}`, (data) => {
            setVisits((data && data.entries) || {});
        });
        return unsub;
    }, [screen, activeRep, dateISO]);
    const enterRepDashboard = (supervisor, repName, repSlug) => {
        if (repSlug !== TEST_REP_SLUG && !clientsForLookup.some((c) => c.salespersonSlug === repSlug || slugify(c.salesperson) === repSlug)) {
            setActiveSupervisor(supervisor);
            setMetasScope({ kind: "seller", name: repName, back: "rep-pick-sup", repSlug, repSup: supervisor });
            setScreen("metas-home");
            return;
        }
        setActiveSupervisor(supervisor);
        setActiveRep({ name: repName, slug: repSlug });
        setVisits({});
        setRepTab("rota");
        setOrderEditorTarget(null);
        setDraftOrderItems([]);
        setOrderFreeSearch("");
        setScreen("rep-dash");
    };
    useEffect(() => {
        if (screen !== "metas-home" || !metasScope || metasScope.kind !== "seller" || !metasScope.repSlug) return;
        const sl = metasScope.repSlug;
        if (clients.some((c) => c.salespersonSlug === sl || slugify(c.salesperson) === sl)) enterRepDashboard(metasScope.repSup, metasScope.name, sl);
    }, [clients, screen, metasScope]);
    const beginRepAuth = (supervisor, repName, repSlug) => {
        setPendingAuth({ type: "rep", name: repName, slug: repSlug, supervisor });
        setPinField("");
        setPinConfirmField("");
        setPinError("");
        setScreen("rep-auth");
    };
    const submitRepAuth = async () => {
        const { slug, supervisor, name } = pendingAuth;
        if (pins[slug]) {
            if (pinField === pins[slug])
                { rememberUser({ type: "rep", name, slug, supervisor }); enterRepDashboard(supervisor, name, slug); }
            else
                setPinError("PIN incorreto.");
        }
        else {
            if (pinField.length < 4)
                return setPinError("O PIN deve ter pelo menos 4 dígitos.");
            if (pinField !== pinConfirmField)
                return setPinError("Os PINs não coincidem.");
            await savePinsField(slug, pinField);
            { rememberUser({ type: "rep", name, slug, supervisor }); enterRepDashboard(supervisor, name, slug); }
        }
    };
    const saveVisit = async (clientId, record) => {
        const updated = Object.assign(Object.assign({}, visits), { [clientId]: record });
        setVisits(updated);
        await fsSetEntry(`visits/${dateISO}_${activeRep.slug}`, clientId, record);
    };
    const [repWeekVisited, setRepWeekVisited] = useState({ key: "", ids: null });
    useEffect(() => {
        if (!activeRep) return;
        let dead = false; const key = activeRep.slug + "|" + dateISO;
        mtRepWeekVisited(activeRep.slug).then((ids) => { if (!dead) setRepWeekVisited({ key, ids }); }).catch(() => { });
        return () => { dead = true; };
    }, [activeRep, dateISO]);
    const repWeekIds = activeRep && repWeekVisited.key === activeRep.slug + "|" + dateISO ? repWeekVisited.ids : null;
    const repClientsTodayAll = useMemo(() => {
        if (!activeRep)
            return [];
        return mtRepDayClients(clientsForLookup, activeRep.name, dayName, weekLabel, null, null);
    }, [clientsForLookup, activeRep, dayName, weekLabel]);
    const [repPicked, setRepPicked] = useState({ key: "", mk: [] });
    const repPickedKey = activeRep ? activeRep.slug + "|" + dateISO : "";
    const repPickedMk = repPicked.key === repPickedKey ? repPicked.mk : (activeRep ? mtPickedMarkets(activeRep.slug) : []);
    const repClientsToday = useMemo(() => {
        if (activeRep && !repClientsTodayAll.length)
            return repPickedMk.length ? clientsForLookup.filter((c) => c.salesperson === activeRep.name && repPickedMk.includes(mtMk(c.market))) : [];
        if (!activeRep || !repWeekIds || !repWeekIds.size)
            return repClientsTodayAll;
        return mtRepDayClients(clientsForLookup, activeRep.name, dayName, weekLabel, repWeekIds, visits);
    }, [repClientsTodayAll, repWeekIds, visits, clientsForLookup, activeRep, dayName, weekLabel, repPickedMk.join("|")]);
    const repWeekDoneToday = useMemo(() => { if (!repClientsTodayAll.length) return []; const ids = new Set(repClientsToday.map((c) => c.id)); return repClientsTodayAll.filter((c) => !ids.has(c.id)); }, [repClientsToday, repClientsTodayAll]);
    const allRepClients = useMemo(() => {
        if (!activeRep)
            return [];
        return clientsForLookup.filter((c) => c.salesperson === activeRep.name);
    }, [clientsForLookup, activeRep]);
    const weeklyRoute = useMemo(() => (activeRep ? buildWeeklyRoute(activeRep.name, clientsForLookup) : null), [activeRep, clientsForLookup]);
    const visitedCount = repClientsToday.filter((c) => { var _a; return ((_a = visits[c.id]) === null || _a === void 0 ? void 0 : _a.status) === "visited"; }).length;
    const skippedCount = repClientsToday.filter((c) => { var _a; return ((_a = visits[c.id]) === null || _a === void 0 ? void 0 : _a.status) === "skipped"; }).length;
    const totalToday = repClientsToday.length;
    const repScheduledIdsToday = new Set(repClientsToday.map((c) => c.id));
    const extraVisitedCount = Object.entries(visits).filter(([clientId, rec]) => !repScheduledIdsToday.has(clientId) && rec.status === "visited").length;
    const inProgressClientId = useMemo(() => {
        const entry = Object.entries(visits).find(([, rec]) => rec.status === "in_progress");
        return entry ? entry[0] : null;
    }, [visits]);
    // Location capture. One high-accuracy request alone often never finishes indoors or in covered
    // markets (the GPS chip has no view of the sky), which left people stuck on "A obter localização".
    // So we ask two ways at once: a fast "network" fix (Wi-Fi / mobile towers, usually 1-5 s) and a
    // high-accuracy GPS fix. The first fix that is precise enough wins; otherwise a few seconds after
    // the first fix arrives we settle for the best one we have. An error is reported only if neither
    // method produced a position (or the permission is denied, which needs no waiting).
    // Location warm-up. While a salesperson or supervisor has their dashboard open, the phone keeps
    // tracking location quietly in the background, so by the time they reach the shop and tap
    // "Iniciar Visita" a fresh fix is usually already waiting and the visit starts instantly.
    // Tracking stops when they leave the dashboard or the app goes to the background (saves battery).
    const gpsWarmRef = useRef(null); // { lat, lng, accuracy, at }
    // Anyone waiting for a position (an "Iniciar Visita" in progress) listens here, so a fix that the
    // background tracker gets while the person is waiting is used too, instead of being thrown away.
    const gpsListenersRef = useRef(new Set());
    const rememberFix = (fix) => {
        const prev = gpsWarmRef.current;
        const now = Date.now();
        gpsListenersRef.current.forEach((fn) => { try { fn(fix); } catch (e) { } });
        // Keep the newer fix, unless the previous one is only seconds old and clearly more precise.
        if (prev && now - prev.at < 20000 && prev.accuracy < fix.accuracy)
            return;
        gpsWarmRef.current = Object.assign({}, fix, { at: now });
    };
    useEffect(() => {
        if (!navigator.geolocation || (screen !== "rep-dash" && screen !== "sup-dash"))
            return;
        let watchId = null;
        const start = () => {
            if (watchId != null || document.visibilityState !== "visible")
                return;
            try {
                watchId = navigator.geolocation.watchPosition((pos) => rememberFix({ lat: pos.coords.latitude, lng: pos.coords.longitude, accuracy: Math.round(pos.coords.accuracy) }), () => { }, { enableHighAccuracy: true, maximumAge: 30000, timeout: 60000 });
            }
            catch (e) { watchId = null; }
        };
        const stop = () => {
            if (watchId != null) {
                try { navigator.geolocation.clearWatch(watchId); } catch (e) { }
                watchId = null;
            }
        };
        const onVis = () => (document.visibilityState === "visible" ? start() : stop());
        start();
        document.addEventListener("visibilitychange", onVis);
        return () => { document.removeEventListener("visibilitychange", onVis); stop(); };
    }, [screen]);
    // Location for "Iniciar Visita". Rules (strict: only positions from right now, never older ones):
    //  - a precise warm-up fix from the last 30 s is used at once;
    //  - otherwise we listen with a fast network request AND continuous GPS tracking (not a one-shot
    //    request that gives up after 30 s — a cold GPS indoors or with weak data often needs 30-90 s);
    //  - any fix that arrives while waiting (ours or the background tracker's) counts;
    //  - a fix within 150 m finishes at once; a rougher one finishes after a short grace period;
    //  - we give up only after 75 s, or earlier if location is blocked / switched off.
    const captureGPS = () => new Promise((resolve) => {
        if (!navigator.geolocation)
            return resolve({ gps: null, errorCode: null });
        const GOOD_ENOUGH_METERS = 150;
        const GRACE_MS = 6000;
        const HARD_LIMIT_MS = 75000;
        const SLOW_HINT_MS = 10000;
        const WARM_INSTANT_MS = 30000; // a precise warm-up fix this recent is used straight away (no older fallback, to keep visits tied to the real shop)
        const w = gpsWarmRef.current;
        if (w && Date.now() - w.at <= WARM_INSTANT_MS && w.accuracy <= GOOD_ENOUGH_METERS)
            return resolve({ gps: { lat: w.lat, lng: w.lng, accuracy: w.accuracy }, errorCode: null });
        let best = null, lastError = null, done = false, graceTimer = null, watchId = null;
        let netFailed = false, gpsFailed = false;
        const hardTimer = setTimeout(() => finish(), HARD_LIMIT_MS);
        const slowTimer = setTimeout(() => setGpsSlow(true), SLOW_HINT_MS);
        function finish() {
            if (done)
                return;
            done = true;
            gpsListenersRef.current.delete(consider);
            if (watchId != null) { try { navigator.geolocation.clearWatch(watchId); } catch (e) { } }
            clearTimeout(graceTimer);
            clearTimeout(hardTimer);
            clearTimeout(slowTimer);
            setGpsSlow(false);
            resolve(best ? { gps: best, errorCode: null } : { gps: null, errorCode: lastError || 3 });
        }
        function consider(fix) {
            if (done)
                return;
            if (!best || fix.accuracy < best.accuracy)
                best = { lat: fix.lat, lng: fix.lng, accuracy: fix.accuracy };
            if (best.accuracy <= GOOD_ENOUGH_METERS)
                return finish();
            if (!graceTimer)
                graceTimer = setTimeout(finish, GRACE_MS);
        }
        gpsListenersRef.current.add(consider);
        const toFix = (pos) => ({ lat: pos.coords.latitude, lng: pos.coords.longitude, accuracy: Math.round(pos.coords.accuracy) });
        const onError = (isNet) => (err) => {
            if (done)
                return;
            const code = err && err.code != null ? err.code : null;
            if (code != null && (lastError == null || lastError === 3))
                lastError = code;
            if (code === 1)
                return finish(); // blocked: waiting will not help
            if (isNet) netFailed = true;
            else if (code === 2) gpsFailed = true; // location switched off / unavailable (a timeout just keeps trying)
            if (netFailed && gpsFailed && !best)
                finish();
        };
        navigator.geolocation.getCurrentPosition((pos) => rememberFix(toFix(pos)), onError(true), { enableHighAccuracy: false, timeout: 15000, maximumAge: 30000 });
        try {
            watchId = navigator.geolocation.watchPosition((pos) => rememberFix(toFix(pos)), onError(false), { enableHighAccuracy: true, timeout: HARD_LIMIT_MS, maximumAge: 0 });
        }
        catch (e) { watchId = null; }
    });
    const gpsErrorMessage = (errorCode) => {
        if (errorCode === 1)
            return "A localização está bloqueada para esta app. iPhone: Definições > Privacidade e Segurança > Serviços de Localização > Safari (Websites) > \"Ao Usar a App\". Android: Definições > Apps > Chrome > Permissões > Localização > Permitir. Depois feche e abra a app outra vez.";
        if (errorCode === 3)
            return "Não foi possível obter a localização a tempo. Saia para a porta ou para o exterior e toque outra vez em Iniciar Visita. Se continuar: abra o Google Maps até aparecer o ponto azul e depois volte à app. Android: ative também Definições > Localização > Precisão da localização Google, e desligue a poupança de bateria.";
        return "Não foi possível obter a localização. Verifique se a localização do telemóvel está ativada (e o modo avião e a poupança de bateria desligados) e tente novamente. Android: ative também Definições > Localização > Precisão da localização Google.";
    };
    // Shown inside a client card while location is slow, or after it failed. Location is mandatory
    // for a visit, so there is no way to skip it: the person keeps waiting or taps "Iniciar Visita" again.
    const renderLocationHelp = (clientId, expandedId) => {
        if (expandedId !== clientId)
            return null;
        if (gpsCapturing && gpsSlow) {
            return (React.createElement("div", { className: "text-xs text-amber-800 bg-amber-50 border border-amber-200 rounded p-2" }, "A localização está a demorar (rede fraca ou pouco sinal). Pode levar até 1 minuto — não feche a app. Se estiver dentro de um edifício ou mercado coberto, vá para a porta ou para o exterior."));
        }
        if (locationError && !gpsCapturing) {
            return (React.createElement("div", { className: "text-xs text-rose-700 bg-rose-50 border border-rose-200 rounded p-2" }, locationError));
        }
        return null;
    };
    const setProductItemQty = (productName, newQty) => {
        const catalogEntry = productOptions.find((p) => p.name === productName) || {};
        const price = catalogEntry.price || 0;
        const weightPerUnit = catalogEntry.weightKg || 0;
        const category = catalogEntry.group || "";
        const materialGroup = catalogEntry.materialGroup || "";
        const code = catalogEntry.code || "";
        setDraftOrderItems((items) => {
            const idx = items.findIndex((it) => it.product === productName);
            if (newQty <= 0) {
                return idx === -1 ? items : items.filter((_, i) => i !== idx);
            }
            if (idx === -1) {
                return [...items, { product: productName, quantity: newQty, valueKz: newQty * price, weightKg: newQty * weightPerUnit, category, materialGroup, code }];
            }
            const updated = [...items];
            updated[idx] = Object.assign(Object.assign({}, updated[idx]), { quantity: newQty, valueKz: newQty * price, weightKg: newQty * weightPerUnit, category, materialGroup, code });
            return updated;
        });
    };
    const [customItemName, setCustomItemName] = useState("");
    const [orderContactPhone, setOrderContactPhone] = useState("");
    const [showCustomItem, setShowCustomItem] = useState(false);
    const [qtyDrafts, setQtyDrafts] = useState({});
    const commitQtyDraft = (productName, rawValue) => {
        const val = parseFloat(rawValue);
        setProductItemQty(productName, isNaN(val) ? 0 : val);
        setQtyDrafts((d) => {
            if (!(productName in d))
                return d;
            const next = Object.assign({}, d);
            delete next[productName];
            return next;
        });
    };
    const addCustomItem = () => {
        const qty = parseFloat(orderItemQty) || 0;
        const value = parseFloat(orderItemValue) || 0;
        const name = customItemName.trim();
        if (!name || (qty <= 0 && value <= 0))
            return;
        setDraftOrderItems((items) => [...items, { product: name, quantity: qty, valueKz: value, weightKg: 0, category: "Outro", materialGroup: "Outro" }]);
        setCustomItemName("");
        setOrderItemQty("1");
        setOrderItemValue("");
        setShowCustomItem(false);
    };
    const removeOrderItem = (index) => {
        setDraftOrderItems((items) => items.filter((_, i) => i !== index));
    };
    const orderItemsTotal = draftOrderItems.reduce((a, it) => a + (it.valueKz || 0), 0);
    const productOptions = useMemo(() => {
        const hasOutro = productCatalog.some((p) => p.name === "Outro");
        return hasOutro ? productCatalog : [...productCatalog, { name: "Outro", price: 0 }];
    }, [productCatalog]);
    const [orderBrandFilter, setOrderBrandFilter] = useState("");
    const [orderGroupFilter, setOrderGroupFilter] = useState("");
    const productBrands = useMemo(() => [...new Set(productCatalog.map((p) => p.brand).filter(Boolean))].sort(), [productCatalog]);
    const productGroups = useMemo(() => {
        const base = orderBrandFilter ? productCatalog.filter((p) => p.brand === orderBrandFilter) : productCatalog;
        return [...new Set(base.map((p) => p.group).filter(Boolean))].sort();
    }, [productCatalog, orderBrandFilter]);
    const [ordersFromDate, setOrdersFromDate] = useState(() => {
        const d = new Date();
        d.setDate(d.getDate() - 6);
        return localDateISO(d);
    });
    const [ordersToDate, setOrdersToDate] = useState(() => todayISO());
    const [ordersTabData, setOrdersTabData] = useState({ pendingFill: [], history: [], loading: true });
    const [orderEditorTarget, setOrderEditorTarget] = useState(null);
    // ---- Produtos em foco (focus products the admin wants the whole team to push) ----
    const [focusPromptOpen, setFocusPromptOpen] = useState(false);
    const [focusDraftNames, setFocusDraftNames] = useState([]);
    const [focusDraftStart, setFocusDraftStart] = useState("");
    const [focusDraftEnd, setFocusDraftEnd] = useState("");
    const [focusDraftMessage, setFocusDraftMessage] = useState("");
    const [focusSearch, setFocusSearch] = useState("");
    const [focusBrand, setFocusBrand] = useState("");
    const [focusCategory, setFocusCategory] = useState("");
    const [focusMsg, setFocusMsg] = useState(null);
    // The reminder is per order: opening a different order (or closing the editor) resets it.
    useEffect(() => { setFocusPromptOpen(false); }, [orderEditorTarget]);
    const activeFocusProducts = useMemo(() => {
        if (focusWindowState(focusConfig) !== "active")
            return [];
        return focusConfig.names.map((n) => productCatalog.find((p) => p.name === n)).filter(Boolean);
    }, [focusConfig, productCatalog, dateISO]);
    const focusNameSet = useMemo(() => new Set(activeFocusProducts.map((p) => p.name)), [activeFocusProducts]);
    useMemo(() => { window.__mtFocus = activeFocusProducts.map((p) => ({ name: p.name, code: p.code || "" })); }, [activeFocusProducts]);
    const focusNames = useMemo(() => activeFocusProducts.map((p) => p.name), [activeFocusProducts]);
    const focusOk = (rec) => !focusNames.length || mtFocusDone(focusNames, rec && rec.focus) === focusNames.length;
    // Only nudge on NEW orders (not when editing an already-saved one) and only if no focus product is in it yet.
    const focusReminderNeeded = activeFocusProducts.length > 0
        && !(orderEditorTarget && orderEditorTarget.isExisting)
        && !draftOrderItems.some((it) => focusNameSet.has(it.product));
    const openFocusAdmin = () => {
        const cfg = focusConfig || {};
        setFocusDraftNames(Array.isArray(cfg.names) ? cfg.names.slice() : []);
        setFocusDraftStart(cfg.startDate || "");
        setFocusDraftEnd(cfg.endDate || "");
        setFocusDraftMessage(cfg.message || "");
        setFocusSearch("");
        setFocusBrand("");
        setFocusCategory("");
        setFocusMsg(null);
        setScreen("admin-focus");
    };
    const toggleFocusDraft = (name) => {
        setFocusDraftNames((names) => {
            if (names.includes(name))
                return names.filter((n) => n !== name);
            if (names.length >= FOCUS_MAX)
                return names;
            return [...names, name];
        });
    };
    const saveFocusConfig = async () => {
        if (focusDraftNames.length === 0) {
            setFocusMsg({ type: "error", text: "Escolha pelo menos um produto (ou use \"Remover todos\")." });
            return;
        }
        if (focusDraftStart && focusDraftEnd && focusDraftEnd < focusDraftStart) {
            setFocusMsg({ type: "error", text: "A data final não pode ser anterior à data inicial." });
            return;
        }
        const payload = {
            names: focusDraftNames,
            startDate: focusDraftStart || "",
            endDate: focusDraftEnd || "",
            message: focusDraftMessage.trim().slice(0, 140),
            updatedAt: new Date().toISOString()
        };
        const ok = await fsSet("settings/app", { focusProducts: payload }, true);
        if (ok) {
            setFocusConfig(payload);
            setFocusMsg({ type: "ok", text: "Produtos em foco guardados. A equipa vai vê-los na próxima vez que abrir a app." });
        }
        else {
            setFocusMsg({ type: "error", text: "Não foi possível guardar. Verifique a ligação e as regras do Firebase (ver instruções) e tente novamente." });
        }
    };
    const clearFocusConfig = async () => {
        if (!window.confirm("Remover todos os produtos em foco? A equipa deixa de ver o aviso."))
            return;
        const ok = await fsUpdate("settings/app", { focusProducts: fsDeleteFieldValue() });
        if (ok) {
            setFocusConfig(null);
            setFocusDraftNames([]);
            setFocusDraftStart("");
            setFocusDraftEnd("");
            setFocusDraftMessage("");
            setFocusMsg({ type: "ok", text: "Produtos em foco removidos." });
        }
        else {
            setFocusMsg({ type: "error", text: "Não foi possível remover. Tente novamente." });
        }
    };
    const focusBanner = activeFocusProducts.length > 0 ? (React.createElement("div", { className: "bg-amber-50 border-b border-amber-200 px-4 py-2.5 flex items-start gap-2" },
        React.createElement(Star, { size: 16, className: "text-amber-600 shrink-0 mt-0.5" }),
        React.createElement("div", { className: "min-w-0" },
            React.createElement("div", { className: "text-xs font-bold text-amber-900" }, "Produtos em foco"),
            focusConfig && focusConfig.message && React.createElement("div", { className: "text-xs text-amber-800 leading-snug" }, focusConfig.message),
            React.createElement("div", { className: "text-xs text-amber-800 leading-snug mt-0.5" }, activeFocusProducts.map((p) => p.name).join(" · "))))) : null;
    const renderFocusOrderCard = () => activeFocusProducts.length === 0 ? null : (React.createElement("div", { className: "bg-amber-50 rounded-xl border border-amber-200 shadow-sm p-3" },
        React.createElement("div", { className: "text-xs font-bold text-amber-900 mb-2 flex items-center gap-1.5" },
            React.createElement(Star, { size: 14, className: "text-amber-600" }),
            "Produtos em foco — proponha ao cliente"),
        React.createElement("div", { className: "flex flex-col gap-1.5" }, activeFocusProducts.map((p) => {
            const existing = draftOrderItems.find((it) => it.product === p.name);
            return (React.createElement("div", { key: p.name, className: `flex items-center justify-between gap-2 rounded-lg p-2 ${existing ? "bg-emerald-50 border border-emerald-200" : "bg-white border border-amber-100"}` },
                React.createElement("div", { className: "min-w-0" },
                    React.createElement("div", { className: "text-sm text-stone-800 leading-snug" }, p.name),
                    p.price > 0 && React.createElement("div", { className: "text-[10px] text-stone-400" },
                        p.price.toLocaleString("pt-PT"),
                        " Kz/unidade")),
                React.createElement("input", { type: "number", min: "0", placeholder: "Qtd", value: p.name in qtyDrafts ? qtyDrafts[p.name] : (existing ? existing.quantity : ""), onChange: (e) => setQtyDrafts((d) => (Object.assign(Object.assign({}, d), { [p.name]: e.target.value }))), onBlur: (e) => commitQtyDraft(p.name, e.target.value), className: `w-16 text-sm font-bold text-center border rounded p-1.5 shrink-0 ${existing ? "text-emerald-800 border-emerald-300 bg-white" : "text-stone-600 border-stone-300 bg-white"}` })));
        }))));
    const renderFocusReminder = () => (focusPromptOpen && focusReminderNeeded) ? (React.createElement("div", { id: "focus-reminder", className: "bg-amber-50 border-2 border-amber-300 rounded-xl p-3" },
        React.createElement("div", { className: "text-sm font-bold text-amber-900 flex items-center gap-1.5" },
            React.createElement(Star, { size: 15, className: "text-amber-600" }),
            "Já propôs um produto em foco?"),
        React.createElement("div", { className: "text-xs text-amber-800 mt-1" }, "Esta encomenda ainda não tem nenhum. Toque para adicionar 1 unidade e ajuste a quantidade, ou guarde mesmo assim se o cliente não quiser."),
        React.createElement("div", { className: "flex flex-wrap gap-1.5 mt-2" }, activeFocusProducts.map((p) => (React.createElement("button", { key: p.name, onClick: () => setProductItemQty(p.name, 1), className: "bg-white border border-amber-300 text-amber-900 rounded-full px-3 py-1.5 text-xs font-semibold active:bg-amber-100" },
            "+ ",
            p.name)))))) : null;
    const [orderFreeSearch, setOrderFreeSearch] = useState("");
    const [orderProductSearch, setOrderProductSearch] = useState("");
    const orderingSlug = screen === "rep-dash" ? activeRep === null || activeRep === void 0 ? void 0 : activeRep.slug : (activeSupervisor ? slugify(activeSupervisor) : null);
    const orderableClients = screen === "rep-dash" ? allRepClients : clientsForLookup.filter((c) => c.supervisor === activeSupervisor);
    const saveOrderEntry = async (orderKey, clientId, dateISO, items, total, contactPhone) => {
        if (!orderingSlug)
            return;
        const key = `orders/${dateISO}_${orderingSlug}`;
        // latest copy from the server, so the "Encomenda nº" is not counted from an old copy on the phone
        const current = await fsGetDocFresh(key);
        const existingEntries = (current && current.entries) || {};
        // The order's position among this person's orders for the day (e.g. "Encomenda nº 11")
        // is assigned ONCE, the first time it's saved, and reused on every later edit - it must
        // never shift, or a number someone already wrote down would stop matching this order.
        const existingNumber = existingEntries[orderKey] && existingEntries[orderKey].orderNumber;
        const others = Object.keys(existingEntries).filter((k) => k !== orderKey);
        const orderNumber = existingNumber || Math.max(others.length, ...others.map((k) => Number(existingEntries[k] && existingEntries[k].orderNumber) || 0)) + 1;
        const updated = Object.assign(Object.assign({}, existingEntries), { [orderKey]: { items, total, contactPhone: contactPhone || "", clientId, timestamp: new Date().toISOString(), orderNumber } });
        await fsSetEntry(key, orderKey, updated[orderKey]);
    };
    const deleteOrderEntry = async (orderKey, dateISO) => {
        if (!orderingSlug)
            return;
        const key = `orders/${dateISO}_${orderingSlug}`;
        await fsDeleteEntry(key, orderKey);
    };
    const startNewStandaloneOrder = async (client) => {
        if (!orderingSlug)
            return;
        const dateISO = todayISO();
        const key = `orders/${dateISO}_${orderingSlug}`;
        const current = await fsGetDocFresh(key);
        const entries = (current && current.entries) || {};
        const clientHasOrder = Object.entries(entries).some(([k, v]) => (v.clientId || k) === client.id);
        let orderKey = client.id;
        if (clientHasOrder) {
            let n = 2;
            while (entries[`${client.id}__${n}`])
                n++;
            orderKey = `${client.id}__${n}`;
        }
        setOrderEditorTarget({ clientId: client.id, orderKey, date: dateISO, isExisting: false });
        setDraftOrderItems([]);
        setOrderFreeSearch("");
        setOrderProductSearch("");
        setOrderBrandFilter("");
        setOrderGroupFilter("");
        setShowCustomItem(false);
        setCustomItemName("");
        setQtyDrafts({});
        setOrderContactPhone("");
    };
    const startVisit = async (client) => {
        if (inProgressClientId && inProgressClientId !== client.id)
            return;
        setLocationError(null);
        setGpsCapturing(true);
        const { gps, errorCode } = await captureGPS();
        setGpsCapturing(false);
        if (!gps) {
            setLocationError(gpsErrorMessage(errorCode));
            return;
        }
        await saveVisit(client.id, { status: "in_progress", startTime: new Date().toISOString(), gps });
    };
    const finishVisit = async (client) => {
        const existing = visits[client.id] || {};
        if (!focusOk(existing)) return;
        const startTime = existing.startTime || new Date().toISOString();
        const endTime = new Date().toISOString();
        const durationMinutes = Math.max(0, Math.round((new Date(endTime) - new Date(startTime)) / 60000));
        await saveVisit(client.id, Object.assign({
            status: "visited", notes: draftNote, order: draftOrder, payment: draftPayment,
            gps: existing.gps || null, startTime, endTime, durationMinutes, timestamp: startTime,
        }, Array.isArray(existing.focus) && existing.focus.length ? { focus: existing.focus } : {}));
        setExpandedClient(null);
        setDraftNote("");
        setDraftOrder(null);
        setDraftPayment(null);
        setDraftOrderItems([]);
    };
    const cancelInProgress = async (client) => {
        const updated = Object.assign({}, visits);
        delete updated[client.id];
        setVisits(updated);
        await fsDeleteEntry(`visits/${dateISO}_${activeRep.slug}`, client.id);
    };
    const markSkipped = async (client) => {
        await saveVisit(client.id, { status: "skipped", notes: draftNote, timestamp: new Date().toISOString() });
        setExpandedClient(null);
        setDraftNote("");
        setDraftOrder(null);
        setDraftPayment(null);
    };
    // ---------- Supervisor dashboard: live listeners per rep ----------
    const enterSupervisorDashboard = (supervisor) => {
        if (supervisor !== TEST_SUPERVISOR && !roster[supervisor]) {
            setActiveSupervisor(supervisor);
            setMetasScope({ kind: "sup", name: supervisor, alias: metasAlias, memberSlugs: (pickRoster[supervisor] || []).map((r) => r.slug), back: "sup-pick" });
            setScreen("metas-home");
            return;
        }
        setActiveSupervisor(supervisor); setSupTab("equipa"); setExpandedRepSlug(null); setOrderEditorTarget(null); setDraftOrderItems([]); setOrderFreeSearch(""); setScreen("sup-dash"); };
    const beginSupAuth = (supervisor) => {
        setPendingAuth({ type: "sup", name: supervisor, slug: slugify(supervisor), supervisor });
        setPinField("");
        setPinConfirmField("");
        setPinError("");
        setScreen("sup-auth");
    };
    const submitSupAuth = async () => {
        const { slug, name } = pendingAuth;
        if (pins[slug]) {
            if (pinField === pins[slug])
                { rememberUser({ type: "sup", name, slug, supervisor: name }); enterSupervisorDashboard(name); }
            else
                setPinError("PIN incorreto.");
        }
        else {
            if (pinField.length < 4)
                return setPinError("O PIN deve ter pelo menos 4 dígitos.");
            if (pinField !== pinConfirmField)
                return setPinError("Os PINs não coincidem.");
            await savePinsField(slug, pinField);
            { rememberUser({ type: "sup", name, slug, supervisor: name }); enterSupervisorDashboard(name); }
        }
    };
    const beginMgrAuth = (mgr) => {
        setPendingAuth({ type: "mgr", name: mgr, slug: slugify(mgr), supervisor: null });
        setPinField("");
        setPinConfirmField("");
        setPinError("");
        setScreen("mgr-auth");
    };
    const enterManager = (name) => { setMetasScope({ kind: "mgr", name, back: "mgr-pick" }); setScreen("metas-home"); };
    const submitMgrAuth = async () => {
        const { slug, name } = pendingAuth;
        if (pins[slug]) {
            if (pinField === pins[slug])
                { rememberUser({ type: "mgr", name, slug, supervisor: null }); enterManager(name); }
            else
                setPinError("PIN incorreto.");
        }
        else {
            if (pinField.length < 4)
                return setPinError("O PIN deve ter pelo menos 4 dígitos.");
            if (pinField !== pinConfirmField)
                return setPinError("Os PINs não coincidem.");
            await savePinsField(slug, pinField);
            { rememberUser({ type: "mgr", name, slug, supervisor: null }); enterManager(name); }
        }
    };
    const resetPinFor = async (slug) => {
        const ok = await fsSet("settings/app", { pins: { [slug]: fsDeleteFieldValue() } }, true);
        if (!ok) throw new Error("reset failed");
    };
    const adminSetPin = async (slug, pin) => {
        const ok = await fsSet("settings/app", { pins: { [slug]: pin } }, true);
        if (!ok) throw new Error("set failed");
    };
    // ---------- Route map: fetch a day's GPS-tagged visits for a given context ----------
    const openRouteMap = (context, date) => {
        setMapContext(context);
        setMapDate(date || todayISO());
        setScreen("route-map");
    };
    useEffect(() => {
        if (screen !== "route-map" || !mapContext)
            return;
        setMapLoading(true);
        const unsub = fsSubscribeDoc(`${mapContext.kind}/${mapDate}_${mapContext.slug}`, (data) => {
            setMapEntries(buildDayRoute((data && data.entries) || {}, clients));
            setMapLoading(false);
        });
        return unsub;
    }, [screen, mapContext, mapDate, clients]);
    // ---------- Supervisor spot-check visits ----------
    const [spotMarketFilter, setSpotMarketFilter] = useState("");
    const spotTeamMarkets = useMemo(() => {
        if (!activeSupervisor)
            return [];
        return [...new Set(clientsForLookup.filter((c) => c.supervisor === activeSupervisor).map((c) => c.market))].sort();
    }, [clientsForLookup, activeSupervisor]);
    const spotCheckClients = useMemo(() => {
        if (!activeSupervisor)
            return [];
        const q = spotSearch.trim().toLowerCase();
        let teamClients = clientsForLookup.filter((c) => c.supervisor === activeSupervisor && !mgrSlugs[c.salespersonSlug]);
        if (spotMarketFilter)
            teamClients = teamClients.filter((c) => c.market === spotMarketFilter);
        if (!q)
            return teamClients;
        return teamClients.filter((c) => c.name.toLowerCase().includes(q) || c.market.toLowerCase().includes(q) || c.salesperson.toLowerCase().includes(q) || String(c.oldCode || "").toLowerCase().includes(q) || String(c.id || "").includes(q));
    }, [clientsForLookup, activeSupervisor, spotSearch, spotMarketFilter, mgrSlugs]);
    const spotTeamAll = useMemo(() => (activeSupervisor ? clientsForLookup.filter((c) => c.supervisor === activeSupervisor && !mgrSlugs[c.salespersonSlug]) : []), [clientsForLookup, activeSupervisor, mgrSlugs]);
    const [supWeek, setSupWeek] = useState({ key: "", ids: null });
    useEffect(() => {
        if (screen !== "sup-dash" || !activeSupervisor) return;
        let dead = false; const key = slugify(activeSupervisor) + "|" + todayISO();
        mtSupWeekVisited(slugify(activeSupervisor), false).then((ids) => { if (!dead) setSupWeek({ key, ids }); }).catch(() => { });
        return () => { dead = true; };
    }, [screen, activeSupervisor]);
    const spotCheckGroups = useMemo(() => {
        const groups = {};
        spotCheckClients.forEach((c) => { (groups[c.market] = groups[c.market] || []).push(c); });
        return Object.keys(groups).sort().map((market) => ({ market, clients: groups[market] }));
    }, [spotCheckClients]);
    const [supDayEntries, setSupDayEntries] = useState({});
    const supInProgressClientId = useMemo(() => {
        const entry = Object.entries(supDayEntries).find(([, rec]) => rec.status === "in_progress");
        return entry ? entry[0] : null;
    }, [supDayEntries]);
    const loadSupDayEntries = useCallback(async () => {
        if (!activeSupervisor)
            return {};
        const key = `sup_visits/${todayISO()}_${slugify(activeSupervisor)}`;
        const current = await fsGetDoc(key);
        const entries = (current && current.entries) || {};
        setSupDayEntries(entries);
        return entries;
    }, [activeSupervisor]);
    const saveSupVisitEntry = async (clientId, record) => {
        const key = `sup_visits/${todayISO()}_${slugify(activeSupervisor)}`;
        const updated = Object.assign(Object.assign({}, supDayEntries), { [clientId]: record });
        setSupDayEntries(updated);
        await fsSetEntry(key, clientId, record);
    };
    const startSupVisit = async (client) => {
        if (supInProgressClientId && supInProgressClientId !== client.id)
            return;
        setLocationError(null);
        setGpsCapturing(true);
        const { gps, errorCode } = await captureGPS();
        setGpsCapturing(false);
        if (!gps) {
            setLocationError(gpsErrorMessage(errorCode));
            return;
        }
        await saveSupVisitEntry(client.id, { status: "in_progress", startTime: new Date().toISOString(), gps });
    };
    const finishSupVisit = async (client) => {
        const existing = supDayEntries[client.id] || {};
        if (!focusOk(existing)) return;
        const startTime = existing.startTime || new Date().toISOString();
        const endTime = new Date().toISOString();
        const durationMinutes = Math.max(0, Math.round((new Date(endTime) - new Date(startTime)) / 60000));
        await saveSupVisitEntry(client.id, Object.assign({
            status: "visited", notes: draftSpotNote, order: draftSpotOrder, payment: draftSpotPayment,
            gps: existing.gps || null, startTime, endTime, durationMinutes, timestamp: startTime,
        }, Array.isArray(existing.focus) && existing.focus.length ? { focus: existing.focus } : {}));
        setDraftSpotNote("");
        setDraftSpotOrder(null);
        setDraftSpotPayment(null);
        setDraftOrderItems([]);
    };
    const closeSupVisit = async (client, kind) => {
        const existing = supDayEntries[client.id] || {};
        const startTime = existing.startTime || new Date().toISOString();
        const endTime = new Date().toISOString();
        await saveSupVisitEntry(client.id, { status: "visited", closed: kind, notes: draftSpotNote, order: null, payment: null,
            gps: existing.gps || null, startTime, endTime, durationMinutes: Math.max(0, Math.round((new Date(endTime) - new Date(startTime)) / 60000)), timestamp: startTime });
        await mtFlagClosed(client, kind, activeSupervisor);
        setDraftSpotNote(""); setDraftSpotOrder(null); setDraftSpotPayment(null); setDraftOrderItems([]);
    };
    const cancelSupInProgress = async (client) => {
        const updated = Object.assign({}, supDayEntries);
        delete updated[client.id];
        setSupDayEntries(updated);
        const key = `sup_visits/${todayISO()}_${slugify(activeSupervisor)}`;
        await fsDeleteEntry(key, client.id);
    };
    useEffect(() => {
        if (screen === "sup-dash") {
            loadSupDayEntries();
        }
    }, [screen, loadSupDayEntries]);
    // ---------- Admin's own visits (company-wide free choice) ----------
    const [adminVisitMarketFilter, setAdminVisitMarketFilter] = useState("");
    const allMarkets = useMemo(() => [...new Set(clients.map((c) => c.market))].sort(), [clients]);
    const adminVisitClients = useMemo(() => {
        const q = adminVisitSearch.trim().toLowerCase();
        let base = clients;
        if (adminVisitMarketFilter)
            base = base.filter((c) => c.market === adminVisitMarketFilter);
        if (!q)
            return base;
        const lc = (v) => String(v || "").toLowerCase();
        return base.filter((c) => lc(c.name).includes(q) || lc(c.market).includes(q) || lc(c.salesperson).includes(q) || lc(c.supervisor).includes(q) || lc(c.oldCode).includes(q) || String(c.id || "").includes(q));
    }, [clients, adminVisitSearch, adminVisitMarketFilter]);
    const adminVisitGroups = useMemo(() => {
        const groups = {};
        adminVisitClients.forEach((c) => { (groups[c.market] = groups[c.market] || []).push(c); });
        return Object.keys(groups).sort().map((market) => ({ market, clients: groups[market] }));
    }, [adminVisitClients]);
    const saveAdminVisit = async () => {
        // Administração: only the day is kept (no location, no time)
        const key = `admin_visits/${todayISO()}_admin`;
        const ok = await fsSetEntry(key, adminVisitSelectedClient.id, {
                status: "visited", notes: draftAdminVisitNote, order: draftAdminVisitOrder, payment: draftAdminVisitPayment,
                date: todayISO(),
            });
        if (!ok) return;
        setAdminVisitMsg("Visita registada com sucesso.");
        setDraftAdminVisitNote("");
        setDraftAdminVisitOrder(null);
        setDraftAdminVisitPayment(null);
        setDraftOrderItems([]);
    };
    // ---------- Admin: supervisor spot-check visits report ----------
    useEffect(() => {
        if (screen !== "admin-sup-visits" || !adminSupPickSlug)
            return;
        let cancelled = false;
        setAdminSupReportData((d) => (Object.assign(Object.assign({}, d), { loading: true })));
        buildSupVisitReport(adminSupPickSlug, reportDates, clients).then((res) => {
            if (!cancelled)
                setAdminSupReportData(Object.assign(Object.assign({}, res), { loading: false }));
        });
        return () => { cancelled = true; };
    }, [screen, adminSupPickSlug, reportDates, clients]);
    // ---------- Admin: salesperson full visit report ----------
    useEffect(() => {
        if (screen !== "admin-rep-visits" || !adminRepPickSlug)
            return;
        let cancelled = false;
        setAdminRepReportData((d) => (Object.assign(Object.assign({}, d), { loading: true })));
        buildRepReport(adminRepPickSlug, reportDates, clients).then((res) => {
            if (!cancelled)
                setAdminRepReportData(Object.assign(Object.assign({}, res), { loading: false }));
        });
        return () => { cancelled = true; };
    }, [screen, adminRepPickSlug, reportDates, clients]);
    // ---------- Admin: my own visits report ----------
    useEffect(() => {
        if (screen !== "admin-my-visits")
            return;
        let cancelled = false;
        setAdminMyVisitsData((d) => (Object.assign(Object.assign({}, d), { loading: true })));
        buildEntityReport("admin_visits", "admin", reportDates, clients).then((res) => {
            if (!cancelled)
                setAdminMyVisitsData(Object.assign(Object.assign({}, res), { loading: false }));
        });
        return () => { cancelled = true; };
    }, [screen, reportDates, clients]);
    // ---------- Admin: general report across everyone ----------
    useEffect(() => {
        if (screen !== "admin-reports" || activeAdminReportTab !== "geral")
            return;
        let cancelled = false;
        setAdminAllVisitsData((d) => (Object.assign(Object.assign({}, d), { loading: true })));
        const supEntries = Object.entries(usedRoster);
        Promise.all([
            Promise.all(supEntries.flatMap(([sup, reps]) => reps.map((rep) => buildRepReport(rep.slug, reportDates, clients).then((res) => (Object.assign(Object.assign({ name: rep.name, role: "Vendedor", supervisor: sup }, res), { rows: res.rows.map((r) => (Object.assign(Object.assign({}, r), { performedBy: rep.name, role: "Vendedor", teamSupervisor: sup }))) })))))),
            Promise.all(Object.keys(usedRoster).map((sup) => buildSupVisitReport(slugify(sup), reportDates, clients).then((res0) => mtSelfSupNoOrders(res0, slugify(sup), usedRoster)).then((res) => (Object.assign(Object.assign({ name: sup, role: "Supervisor", supervisor: sup }, res), { rows: res.rows.map((r) => (Object.assign(Object.assign({}, r), { performedBy: sup, role: "Supervisor (verificação)", teamSupervisor: sup }))) }))))),
        ]).then(([repResults, supResults]) => {
            if (cancelled)
                return;
            const byActivity = (a, b) => (b.visited + b.skipped) - (a.visited + a.skipped);
            const perPerson = [
                ...supResults.sort(byActivity),
                ...repResults.sort(byActivity),
            ];
            const allRows = perPerson.flatMap((p) => p.rows);
            const totalSalesKz = allRows.reduce((a, r) => a + (r.orderTotal || 0), 0);
            const teamMap = {};
            perPerson.forEach((p) => {
                if (!teamMap[p.supervisor])
                    teamMap[p.supervisor] = { supervisor: p.supervisor, visited: 0, skipped: 0, salesKz: 0, members: [] };
                teamMap[p.supervisor].visited += p.visited;
                teamMap[p.supervisor].skipped += p.skipped;
                const memberSalesKz = p.rows.reduce((a, r) => a + (r.orderTotal || 0), 0);
                teamMap[p.supervisor].salesKz += memberSalesKz;
                teamMap[p.supervisor].members.push({ name: p.name, role: p.role, visited: p.visited, skipped: p.skipped, salesKz: memberSalesKz });
            });
            const perTeam = Object.values(teamMap).sort((a, b) => b.salesKz - a.salesKz);
            setAdminAllVisitsData({ perPerson, allRows, perTeam, totalSalesKz, loading: false });
        });
        return () => { cancelled = true; };
    }, [screen, activeAdminReportTab, reportDates, clients, usedRoster, resumeTick]);
    // ---------- Admin: orders for one specific salesperson or supervisor ----------
    useEffect(() => {
        if (screen !== "admin-rep-orders" && screen !== "admin-sup-orders")
            return;
        let cancelled = false;
        setAdminPersonOrdersData((d) => (Object.assign(Object.assign({}, d), { loading: true })));
        const builder = screen === "admin-rep-orders" ? buildRepReport : buildSupVisitReport;
        const slug = screen === "admin-rep-orders" ? adminRepPickSlug : adminSupPickSlug;
        if (!slug) {
            setAdminPersonOrdersData({ history: [], loading: false });
            return;
        }
        buildOrdersTabData(builder, slug, reportDates, clients).then((res) => {
            if (cancelled)
                return;
            setAdminPersonOrdersData({ history: res.history, loading: false });
        });
        return () => { cancelled = true; };
    }, [screen, adminRepPickSlug, adminSupPickSlug, reportDates, clients]);
    // ---------- Admin: all orders company-wide ----------
    useEffect(() => {
        if (screen !== "admin-reports" || activeAdminReportTab !== "encomendas")
            return;
        let cancelled = false;
        setAdminAllOrdersData((d) => (Object.assign(Object.assign({}, d), { loading: true })));
        const supEntries = Object.entries(usedRoster);
        Promise.all([
            Promise.all(supEntries.flatMap(([sup, reps]) => reps.map((rep) => buildOrdersTabData(buildRepReport, rep.slug, reportDates, clients).then((res) => ({
                history: res.history.map((r) => (Object.assign(Object.assign({}, r), { performedBy: rep.name, role: "Vendedor" }))),
                pendingFill: res.pendingFill.map((r) => (Object.assign(Object.assign({}, r), { performedBy: rep.name, role: "Vendedor" }))),
            }))))),
            Promise.all(Object.keys(usedRoster).map((sup) => buildOrdersTabData(buildSupVisitReport, slugify(sup), reportDates, clients).then((res) => ({
                history: (Object.values(usedRoster).flat().some((x) => x.slug === slugify(sup)) ? [] : res.history).map((r) => (Object.assign(Object.assign({}, r), { performedBy: sup, role: "Supervisor" }))),
                pendingFill: res.pendingFill.map((r) => (Object.assign(Object.assign({}, r), { performedBy: sup, role: "Supervisor" }))),
            })))),
        ]).then(([repResults, supResults]) => {
            if (cancelled)
                return;
            const allResults = [...repResults, ...supResults];
            const history = allResults.flatMap((r) => r.history).sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : 0));
            const pendingFill = allResults.flatMap((r) => r.pendingFill).sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : 0));
            setAdminAllOrdersData({ history, pendingFill, loading: false });
        });
        return () => { cancelled = true; };
    }, [screen, activeAdminReportTab, reportDates, clients, usedRoster, resumeTick]);
    // ---------- Admin: clients overdue vs. their route cycle ----------
    useEffect(() => {
        if (screen !== "admin-reports" || activeAdminReportTab !== "atraso")
            return;
        let cancelled = false;
        setAdminOverdueData((d) => (Object.assign(Object.assign({}, d), { loading: true })));
        const allReps = Object.values(usedRoster).flat();
        const allSupervisorSlugs = Object.keys(usedRoster).map(slugify);
        buildOverdueReportCached(visitClients, allReps, allSupervisorSlugs).then((overdue) => {
            if (!cancelled)
                setAdminOverdueData({ overdue, loading: false });
        });
        return () => { cancelled = true; };
    }, [screen, activeAdminReportTab, visitClients, usedRoster, resumeTick]);
    // ---------- Admin: live "today" digest across every salesperson ----------
    useEffect(() => {
        if (screen !== "admin-panel") {
            return;
        }
        const allReps = Object.values(roster).flat();
        const allSups = Object.keys(roster);
        {
            const repSlugs = new Set(allReps.map((r) => r.slug)), supSlugs = new Set(allSups.map((s) => slugify(s)));
            setAdminTodaySummary((prev) => {
                const perRep = prev.perRep.filter((r) => repSlugs.has(r.slug)), perSup = prev.perSup.filter((r) => supSlugs.has(r.slug));
                return (perRep.length || perSup.length) ? Object.assign({}, prev, { perRep, perSup }) : { perRep: [], perSup: [], loading: true };
            });
        }
        const liveByRep = {}, weekByRep = {}, waitWeek = {}, effDead = { v: false };
        const unsubsRep = allReps.map((rep) => { const onVisits = (data) => {
            if (data !== undefined) liveByRep[rep.slug] = (data && data.entries) || {};
            if (!(rep.slug in liveByRep)) return;
            if (waitWeek[rep.slug] && !(rep.slug in weekByRep)) return;
            if (effDead.v) return;
            const v = liveByRep[rep.slug] || {};
            const repClients = mtRepDayClients(clients, rep.name, dayName, weekLabel, weekByRep[rep.slug], v);
            const visitedN = repClients.filter((c) => { var _a; return ((_a = v[c.id]) === null || _a === void 0 ? void 0 : _a.status) === "visited"; }).length;
            const skippedN = repClients.filter((c) => { var _a; return ((_a = v[c.id]) === null || _a === void 0 ? void 0 : _a.status) === "skipped"; }).length;
            const scheduledIds = new Set(repClients.map((c) => c.id));
            const extraVisitedN = Object.entries(v).filter(([clientId, rec]) => !scheduledIds.has(clientId) && rec.status === "visited").length;
            const inProgressE = Object.entries(v).find(([, rec]) => rec && rec.status === "in_progress");
            const inProgressInfo = inProgressE ? { clientId: inProgressE[0], startTime: inProgressE[1].startTime } : null;
            setAdminTodaySummary((prev) => {
                const existing = prev.perRep.find((r) => r.slug === rep.slug);
                const next = prev.perRep.filter((r) => r.slug !== rep.slug);
                next.push({ slug: rep.slug, name: rep.name, total: repClients.length, visited: visitedN, skipped: skippedN, extraVisited: extraVisitedN, inProgress: inProgressInfo, salesKz: (existing === null || existing === void 0 ? void 0 : existing.salesKz) || 0, orderCount: (existing && existing.orderCount) || 0 });
                return Object.assign(Object.assign({}, prev), { perRep: next, loading: false });
            });
        }; if (mtWeekLoad(clients, rep, dayName, weekLabel, weekByRep, onVisits)) waitWeek[rep.slug] = 1; return fsSubscribeDoc(`visits/${dateISO}_${rep.slug}`, onVisits); });
        const unsubsSup = allSups.map((sup) => {
            const supSlug = slugify(sup);
            return fsSubscribeDoc(`sup_visits/${dateISO}_${supSlug}`, (data) => {
                const entries = (data && data.entries) || {};
                const visitedN = Object.values(entries).filter((rec) => rec.status === "visited").length;
                const inProgressN = Object.values(entries).filter((rec) => rec.status === "in_progress").length;
                setAdminTodaySummary((prev) => {
                    const existing = prev.perSup.find((r) => r.slug === supSlug);
                    const next = prev.perSup.filter((r) => r.slug !== supSlug);
                    next.push({ slug: supSlug, name: sup, visited: visitedN, inProgress: inProgressN, salesKz: (existing === null || existing === void 0 ? void 0 : existing.salesKz) || 0, orderCount: (existing && existing.orderCount) || 0 });
                    return Object.assign(Object.assign({}, prev), { perSup: next, loading: false });
                });
            });
        });
        const unsubsRepOrders = allReps.map((rep) => fsSubscribeDoc(`orders/${dateISO}_${rep.slug}`, (data) => {
            const entries = (data && data.entries) || {};
            const salesKz = Object.values(entries).reduce((a, e) => a + (e.total || 0), 0);
            const orderCount = Object.keys(entries).length;
            setAdminTodaySummary((prev) => {
                const existing = prev.perRep.find((r) => r.slug === rep.slug);
                const next = prev.perRep.filter((r) => r.slug !== rep.slug);
                next.push(Object.assign(Object.assign({}, (existing || { slug: rep.slug, name: rep.name, total: 0, visited: 0, skipped: 0 })), { salesKz, orderCount }));
                return Object.assign(Object.assign({}, prev), { perRep: next });
            });
        }));
        const repSlugSetH = new Set(allReps.map((r) => r.slug));
        const unsubsSupOrders = allSups.map((sup) => {
            const supSlug = slugify(sup);
            if (repSlugSetH.has(supSlug)) return null;
            return fsSubscribeDoc(`orders/${dateISO}_${supSlug}`, (data) => {
                const entries = (data && data.entries) || {};
                const salesKz = Object.values(entries).reduce((a, e) => a + (e.total || 0), 0);
                const orderCount = Object.keys(entries).length;
                setAdminTodaySummary((prev) => {
                    const existing = prev.perSup.find((r) => r.slug === supSlug);
                    const next = prev.perSup.filter((r) => r.slug !== supSlug);
                    next.push(Object.assign(Object.assign({}, (existing || { slug: supSlug, name: sup, visited: 0, inProgress: 0 })), { salesKz, orderCount }));
                    return Object.assign(Object.assign({}, prev), { perSup: next });
                });
            });
        });
        return () => {
            effDead.v = true;
            unsubsRep.forEach((u) => u && u());
            unsubsSup.forEach((u) => u && u());
            unsubsRepOrders.forEach((u) => u && u());
            unsubsSupOrders.forEach((u) => u && u());
        };
    }, [screen, roster, clients, dayName, weekLabel, dateISO, resumeTick]);
    useEffect(() => {
        if (screen !== "sup-dash" || !activeSupervisor) {
            setSupDashData([]);
            return;
        }
        const reps = roster[activeSupervisor] || [];
        setSupDashLoading(true);
        const liveByRep = {}, weekByRep = {}, waitWeek = {}, effDead = { v: false };
        const unsubs = reps.map((rep) => { const onVisits = (data) => {
            if (data !== undefined) liveByRep[rep.slug] = (data && data.entries) || {};
            if (!(rep.slug in liveByRep)) return;
            if (waitWeek[rep.slug] && !(rep.slug in weekByRep)) return;
            if (effDead.v) return;
            const v = liveByRep[rep.slug] || {};
            const repClients = mtRepDayClients(clients, rep.name, dayName, weekLabel, weekByRep[rep.slug], v);
            const visitedN = repClients.filter((c) => { var _a; return ((_a = v[c.id]) === null || _a === void 0 ? void 0 : _a.status) === "visited"; }).length;
            const skippedN = repClients.filter((c) => { var _a; return ((_a = v[c.id]) === null || _a === void 0 ? void 0 : _a.status) === "skipped"; }).length;
            const scheduledIds = new Set(repClients.map((c) => c.id));
            const extraVisitedN = Object.entries(v).filter(([clientId, rec]) => !scheduledIds.has(clientId) && rec.status === "visited").length;
            setSupDashData((prev) => {
                const next = prev.filter((r) => r.rep.slug !== rep.slug);
                next.push({ rep, total: repClients.length, visited: visitedN, skipped: skippedN, extraVisited: extraVisitedN, inProgress: Object.values(v).filter((rec) => rec && rec.status === "in_progress").length, repClients, entries: v });
                next.sort((a, b) => (roster[activeSupervisor] || []).findIndex((r) => r.slug === a.rep.slug) - (roster[activeSupervisor] || []).findIndex((r) => r.slug === b.rep.slug));
                return next;
            });
            setSupDashLoading(false);
        }; if (mtWeekLoad(clients, rep, dayName, weekLabel, weekByRep, onVisits)) waitWeek[rep.slug] = 1; return fsSubscribeDoc(`visits/${dateISO}_${rep.slug}`, onVisits); });
        return () => { effDead.v = true; unsubs.forEach((u) => u && u()); };
    }, [screen, activeSupervisor, roster, clients, dayName, weekLabel, dateISO]);
    const toggleWeekLabel = async () => {
        const next = weekLabel === "Week A" ? "Week B" : "Week A";
        await fsSet("settings/app", { currentWeekLabel: next }, true);
    };
    const resetAllVisitData = async () => {
        if (resetConfirmText.trim().toUpperCase() !== "APAGAR")
            return;
        setResetInProgress(true);
        setResetResultMsg(null);
        const results = await Promise.all([
            fsDeleteCollection("visits"),
            fsDeleteCollection("sup_visits"),
            fsDeleteCollection("admin_visits"),
        ]);
        const totalDeleted = results.reduce((a, r) => a + r.count, 0);
        const allSuccess = results.every((r) => r.success);
        setResetInProgress(false);
        setResetConfirmText("");
        setResetResultMsg(allSuccess
            ? `Concluído: ${totalDeleted} registo(s) de visitas apagado(s). A aplicação está pronta para começar do zero.`
            : "Ocorreu um erro ao apagar alguns registos. Tente novamente.");
    };
    const resetRepHistory = async () => {
        if (resetConfirmText.trim().toUpperCase() !== "APAGAR")
            return;
        setResetInProgress(true);
        setResetResultMsg(null);
        const result = await fsDeleteDocsBySlug("visits", adminRepPickSlug);
        setResetInProgress(false);
        setResetConfirmText("");
        if (result.success) {
            setResetResultMsg(`Concluído: ${result.count} registo(s) apagado(s) para este vendedor.`);
            const res = await buildRepReport(adminRepPickSlug, reportDates, clients);
            setAdminRepReportData(Object.assign(Object.assign({}, res), { loading: false }));
        }
        else {
            setResetResultMsg("Ocorreu um erro ao apagar os registos. Tente novamente.");
        }
    };
    const resetSupHistory = async () => {
        if (resetConfirmText.trim().toUpperCase() !== "APAGAR")
            return;
        setResetInProgress(true);
        setResetResultMsg(null);
        const result = await fsDeleteDocsBySlug("sup_visits", adminSupPickSlug);
        setResetInProgress(false);
        setResetConfirmText("");
        if (result.success) {
            setResetResultMsg(`Concluído: ${result.count} registo(s) apagado(s) para este supervisor.`);
            const res = await buildSupVisitReport(adminSupPickSlug, reportDates, clients);
            setAdminSupReportData(Object.assign(Object.assign({}, res), { loading: false }));
        }
        else {
            setResetResultMsg("Ocorreu um erro ao apagar os registos. Tente novamente.");
        }
    };
    // ---------- Encomendas tab: load pending + history for the selected range (reps and supervisors) ----------
    const onEncomendasTab = (screen === "rep-dash" && repTab === "encomendas") || (screen === "sup-dash" && supTab === "encomendas");
    useEffect(() => {
        if (!onEncomendasTab || !orderingSlug)
            return;
        let cancelled = false;
        setOrdersTabData((d) => (Object.assign(Object.assign({}, d), { loading: true })));
        const dates = dateRangeArray(ordersFromDate, ordersToDate);
        const builder = screen === "rep-dash" ? buildRepReport : buildSupVisitReport;
        buildOrdersTabData(builder, orderingSlug, dates, clientsForLookup).then((res) => {
            if (!cancelled)
                setOrdersTabData(Object.assign(Object.assign({}, res), { pendingFill: res.pendingFill.filter((r) => r.date === todayISO()), loading: false }));
        });
        return () => { cancelled = true; };
    }, [onEncomendasTab, orderingSlug, screen, ordersFromDate, ordersToDate, clientsForLookup]);
    const refreshOrdersTabData = async () => {
        if (!orderingSlug)
            return;
        const dates = dateRangeArray(ordersFromDate, ordersToDate);
        const builder = screen === "rep-dash" ? buildRepReport : buildSupVisitReport;
        const res = await buildOrdersTabData(builder, orderingSlug, dates, clientsForLookup);
        setOrdersTabData(Object.assign(Object.assign({}, res), { pendingFill: res.pendingFill.filter((r) => r.date === todayISO()), loading: false }));
    };
    // ---------- Global "swipe from left edge" gesture, mimicking iOS swipe-back ----------
    const goBack = () => {
        switch (screen) {
            case "import":
                setScreen("admin-panel");
                break;
            case "rep-pick-sup":
                setScreen("home");
                break;
            case "rep-auth":
                setScreen(remembered ? "home" : "rep-pick-sup");
                break;
            case "sup-auth":
                setScreen(remembered ? "home" : "sup-pick");
                break;
            case "mgr-pick":
                setScreen("home");
                break;
            case "mgr-auth":
                setScreen(remembered ? "home" : "mgr-pick");
                break;
            case "switch-user":
                setScreen("home");
                break;
            case "metas-home":
                setScreen(metasScope && metasScope.kind === "all" ? (metasScope.back || "home") : (remembered ? "home" : ((metasScope && metasScope.back) || "home")));
                break;
            case "admin-metas":
                setScreen("admin-panel");
                break;
            case "admin-pins":
                setScreen("admin-panel");
                break;
            case "company-sales":
            case "company-debts":
            case "company-ful":
            case "company-mvf":
                setScreen(ownerAuthed ? "owner-panel" : "admin-panel");
                break;
            case "admin-gate":
                setScreen("home");
                break;
            case "owner-gate":
                setScreen("home");
                break;
            case "owner-panel":
                setOwnerAuthed(false);
                setScreen("home");
                break;
            case "admin-panel":
                setAdminAuthed(false);
                setScreen("home");
                break;
            case "admin-focus":
                setScreen("admin-panel");
                break;
            case "import-products":
                setScreen("admin-panel");
                break;
            case "admin-sup-visits":
                setScreen("admin-panel");
                break;
            case "admin-rep-visits":
                setScreen("admin-panel");
                break;
            case "admin-sup-orders":
                setScreen("admin-panel");
                break;
            case "admin-rep-orders":
                setScreen("admin-panel");
                break;
            case "admin-visit-pick":
                setScreen("admin-panel");
                break;
            case "admin-visit-detail":
                setScreen("admin-visit-pick");
                break;
            case "admin-my-visits":
            case "admin-import":
                setScreen("admin-panel");
                break;
            case "admin-reports":
                setScreen(ownerAuthed ? "owner-panel" : "admin-panel");
                break;
            case "rep-dash":
                setScreen(adminAuthed ? "admin-panel" : (remembered ? "home" : "rep-pick-sup"));
                break;
            case "sup-pick":
                setScreen("home");
                break;
            case "sup-dash":
                setScreen(adminAuthed ? "admin-panel" : (remembered ? "home" : "sup-pick"));
                break;
            case "route-map":
                if (mapContext && mapContext.back) { setScreen(mapContext.back); break; }
                setScreen((mapContext === null || mapContext === void 0 ? void 0 : mapContext.kind) === "sup_visits" ? "admin-sup-visits" : (mapContext === null || mapContext === void 0 ? void 0 : mapContext.kind) === "admin_visits" ? "admin-my-visits" : (adminAuthed ? "admin-rep-visits" : (activeRep ? "rep-dash" : "sup-dash")));
                break;
            default: break;
        }
    };
    const goBackRef = useRef(goBack);
    useEffect(() => { goBackRef.current = goBack; });
    useEffect(() => {
        let startX = 0, startY = 0, startTime = 0, tracking = false;
        const handleTouchStart = (e) => {
            if (e.touches.length !== 1)
                return;
            const t = e.touches[0];
            if (t.clientX > 30) {
                tracking = false;
                return;
            }
            startX = t.clientX;
            startY = t.clientY;
            startTime = Date.now();
            tracking = true;
        };
        const handleTouchEnd = (e) => {
            if (!tracking)
                return;
            tracking = false;
            const t = e.changedTouches[0];
            const dx = t.clientX - startX;
            const dy = t.clientY - startY;
            const dt = Date.now() - startTime;
            if (dx > 80 && Math.abs(dy) < 60 && dt < 700) {
                goBackRef.current();
            }
        };
        document.addEventListener("touchstart", handleTouchStart, { passive: true });
        document.addEventListener("touchend", handleTouchEnd, { passive: true });
        return () => {
            document.removeEventListener("touchstart", handleTouchStart);
            document.removeEventListener("touchend", handleTouchEnd);
        };
    }, []);
    const handleImportFile = async (e) => { try { await needLib("xlsx"); } catch (libErr) { libFail(libErr); return; }
        var _a;
        const file = (_a = e.target.files) === null || _a === void 0 ? void 0 : _a[0];
        try { e.target.value = ""; } catch (x) { }
        if (!file)
            return;
        if (!importChannel) {
            setImportMsg({ type: "error", text: "Escolha primeiro o canal do ficheiro de rotas." });
            return;
        }
        const channelLabel = (ROUTE_CHANNELS.find((c) => c[0] === importChannel) || [importChannel, importChannel])[1];
        setImportMsg({ type: "loading", text: "A processar ficheiro (" + channelLabel + ")..." });
        try {
            const buf = await file.arrayBuffer();
            const wb = XLSX.read(buf, { type: "array" });
            const norm = (s) => String(s || "").trim().toLowerCase();
            let sheetName = wb.SheetNames.find((n) => norm(n) === "client list by route day");
            if (!sheetName)
                sheetName = wb.SheetNames.find((n) => norm(n).includes("client list"));
            if (!sheetName)
                sheetName = wb.SheetNames[0];
            const rawRows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: "" });
            let headerRowIdx = rawRows.findIndex((row) => row.some((cell) => norm(cell) === "sap cust code"));
            if (headerRowIdx === -1)
                headerRowIdx = 0;
            const headers = rawRows[headerRowIdx].map((h) => String(h).trim());
            const rows = rawRows.slice(headerRowIdx + 1).map((rowArr) => {
                const obj = {};
                headers.forEach((h, i) => { if (h)
                    obj[h] = rowArr[i] !== undefined ? rowArr[i] : ""; });
                return obj;
            });
            const getField = (row, ...candidates) => {
                const keys = Object.keys(row);
                for (const cand of candidates) {
                    const exact = keys.find((k) => k === cand);
                    if (exact !== undefined)
                        return row[exact];
                    const loose = keys.find((k) => norm(k) === norm(cand));
                    if (loose !== undefined)
                        return row[loose];
                }
                return "";
            };
            let mapped = rows
                .filter((r) => getField(r, "SAP cust Code") || getField(r, "Sales Person Name"))
                .map((r) => {
                const { weekLabel: wl, dayOfWeek } = parseRouteDay(String(getField(r, "Route Day") || ""));
                const spName = String(getField(r, "Sales Person Name") || "").trim();
                const oldCodeRaw = String(getField(r, "Old Cust code", "Old Cust Code") || "").trim();
                return {
                    id: String(getField(r, "SAP cust Code") || "").trim(),
                    oldCode: oldCodeRaw ? oldCodeRaw.padStart(6, "0") : "",
                    name: String(getField(r, "Client (ALVARA)", "ALVARA") || "").trim(),
                    market: String(getField(r, "Market") || "").trim(),
                    phone: String(getField(r, "Phone") || "").trim(),
                    supervisor: String(getField(r, "Supervisor") || "").trim(),
                    salesperson: spName,
                    salespersonSlug: slugify(spName),
                    cycleType: String(getField(r, "Cycle Type", "RouteCycle") || "").trim(),
                    weekLabel: wl, dayOfWeek: dayOfWeek,
                    routeChannel: importChannel,
                };
            })
                .filter((c) => c.id && c.salesperson && c.dayOfWeek);
            if (mapped.length === 0) {
                setImportMsg({ type: "error", text: `Não foram encontradas linhas válidas na folha "${sheetName}". Colunas detetadas: ${headers.filter(Boolean).join(", ") || "(nenhuma)"}` });
                return;
            }
            // keep every other channel's clients untouched; replace only this channel
            // merge with the SERVER copy (never a possibly old copy kept on this phone)
            let serverClients = clients;
            try {
                const d = await routesRead("server");
                serverClients = d ? d.data : [];
            }
            catch (err) {
                setImportMsg({ type: "error", text: "Sem ligação ao servidor. Para não misturar rotas antigas, a importação só é feita com internet. Tente novamente." });
                return;
            }
            const others = serverClients.filter((c) => routeChannelOf(c) !== importChannel);
            const replacedCount = serverClients.length - others.length;
            const imported = mapped;
            mapped = others.concat(imported);
            const sizeBytes = payloadBytes({ data: mapped });
            if (sizeBytes > BIG_LIST_LIMIT_BYTES) {
                setImportMsg({ type: "error", text: `A lista tem ${mapped.length} clientes (${fmtKB(sizeBytes)}), o que excede o limite de armazenamento (~${fmtKB(BIG_LIST_LIMIT_BYTES)}). Nada foi alterado — divida o ficheiro ou contacte o programador.` });
                return;
            }
            const previousClients = clients;
            setClients(mapped);
            const newV = String(Date.now());
            let saved = await routesWrite(mapped, newV);
            if (saved) {
                clientsMetaRef.current = { v: newV, day: todayISO() };
                try { localStorage.setItem(routesDayKey, todayISO()); } catch (e) { }
                await fsSet("settings/app", { routesVersion: newV }, true);
            }
            else {
                // if the version field is ever refused, save the list exactly as before
                saved = await routesWrite(mapped, null);
                if (saved) clientsMetaRef.current = { v: null, day: todayISO() };
            }
            if (!saved) {
                // The write failed (permissions, size, network error): undo the local
                // change so this phone doesn't show data no other phone will ever get.
                setClients(previousClients);
                setImportMsg({ type: "error", text: "Não foi possível guardar a lista de clientes na base de dados. Nada foi alterado nos outros telemóveis — tente novamente." });
                return;
            }
            const withCodes = imported.filter((c) => c.oldCode).length;
            const nearLimit = sizeBytes > BIG_LIST_LIMIT_BYTES * 0.75;
            setImportMsg({ type: "success", text: `${channelLabel}: importado com sucesso — ${imported.length} clientes carregados (${withCodes} com código antigo), substituindo os ${replacedCount} anteriores deste canal. Os outros canais não foram alterados. A atualizar em todos os telemóveis.` + (nearLimit ? ` Atenção: a lista já ocupa ${fmtKB(sizeBytes)} do limite de ~${fmtKB(BIG_LIST_LIMIT_BYTES)}.` : "") });
        }
        catch (err) {
            setImportMsg({ type: "error", text: "Erro ao ler o ficheiro. Confirme que é um .xlsx válido." });
        }
    };
    const handleImportProducts = async (e) => { try { await needLib("xlsx"); } catch (libErr) { libFail(libErr); return; }
        var _a;
        const file = e && typeof e.arrayBuffer === "function" ? e : (_a = e.target.files) === null || _a === void 0 ? void 0 : _a[0];
        if (!file)
            return;
        setImportProductsMsg({ type: "loading", text: "A processar ficheiro..." });
        try {
            const buf = await file.arrayBuffer();
            const wb = XLSX.read(buf, { type: "array" });
            const norm = (s) => String(s || "").trim().toLowerCase();
            const sheetName = wb.SheetNames[0];
            const rawRows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: "" });
            let headerRowIdx = rawRows.findIndex((row) => row.some((cell) => ["produto", "nome", "item", "artigo", "material description", "code"].includes(norm(cell))));
            if (headerRowIdx === -1)
                headerRowIdx = 0;
            const headers = rawRows[headerRowIdx].map((h) => String(h).trim());
            const rows = rawRows.slice(headerRowIdx + 1).map((rowArr) => {
                const obj = {};
                headers.forEach((h, i) => { if (h)
                    obj[h] = rowArr[i] !== undefined ? rowArr[i] : ""; });
                return obj;
            });
            const getField = (row, ...candidates) => {
                const keys = Object.keys(row);
                for (const cand of candidates) {
                    const exact = keys.find((k) => k === cand);
                    if (exact !== undefined)
                        return row[exact];
                    const loose = keys.find((k) => norm(k) === norm(cand));
                    if (loose !== undefined)
                        return row[loose];
                }
                return "";
            };
            const mapped = rows
                .map((r) => ({
                name: String(getField(r, "Produto", "Nome", "Item", "Artigo", "MATERIAL DESCRIPTION", "Material Description") || "").replace(/\s+/g, " ").trim(),
                price: Math.round(parseFloat(getField(r, "Preço", "Preco", "Valor", "Price", "Preço (Kz)", "W/IVA")) || 0),
                code: String(getField(r, "Material Code", "ITEM Code", "Item Code", "Code", "Código") || "").trim(),
                // Normalized the same way as the category (trim, collapse spaces, uppercase) so
                // "Ama" / "AMA" / "Ama " in the spreadsheet do not become separate near-duplicate brands.
                brand: String(getField(r, "Brand", "Marca") || "").replace(/\s+/g, " ").trim().toUpperCase(),
                group: String(getField(r, "GROUP Description", "Group Description", "Material Description", "Categoria", "Grupo") || "").replace(/\s+/g, " ").trim().toUpperCase(),
                materialGroup: String(getField(r, "Material Group Description", "Material Group", "Grupo de Material", "Category") || "").replace(/\s+/g, " ").trim().toUpperCase(),
                weightKg: parseFloat(getField(r, "Peso (kg)", "Peso Kg", "Peso", "Weight", "Weight (kg)")) || 0,
            }))
                .filter((p) => p.name);
            if (headers.some((h) => ["category", "category grouping"].includes(norm(h))) && headers.some((h) => ["preço", "preco", "price", "valor", "w/iva"].includes(norm(h)))) {
                for (let k = mapped.length - 1; k >= 0; k--) if (!(mapped[k].price > 0)) mapped.splice(k, 1);
            }
            if (mapped.length === 0) {
                setImportProductsMsg({ type: "error", text: `Não foram encontradas linhas válidas. Colunas detetadas: ${headers.filter(Boolean).join(", ") || "(nenhuma)"}` });
                return;
            }
            const sizeBytes = payloadBytes({ data: mapped });
            if (sizeBytes > FIRESTORE_DOC_LIMIT_BYTES) {
                setImportProductsMsg({ type: "error", text: `A lista tem ${mapped.length} produtos (${fmtKB(sizeBytes)}), o que excede o limite de armazenamento (~${fmtKB(FIRESTORE_DOC_LIMIT_BYTES)}). Nada foi alterado.` });
                return;
            }
            const previousCatalog = productCatalog;
            setProductCatalog(mapped);
            const saved = await fsSet("products/current", { data: mapped }, false);
            if (!saved) {
                setProductCatalog(previousCatalog);
                setImportProductsMsg({ type: "error", text: "Não foi possível guardar a lista de produtos na base de dados. Nada foi alterado nos outros telemóveis — tente novamente." });
                return;
            }
            const withPrice = mapped.filter((p) => p.price > 0).length;
            const withWeight = mapped.filter((p) => p.weightKg > 0).length;
            const nearLimit = sizeBytes > FIRESTORE_DOC_LIMIT_BYTES * 0.75;
            mtStampImport("precos", file.name);
            setImportProductsMsg({ type: "success", text: `Importado com sucesso: ${mapped.length} produtos carregados (${withPrice} com preço, ${withWeight} com peso). A atualizar em todos os telemóveis.` + (nearLimit ? ` Atenção: a lista já ocupa ${fmtKB(sizeBytes)} do limite de ~${fmtKB(FIRESTORE_DOC_LIMIT_BYTES)}.` : "") });
        }
        catch (err) {
            setImportProductsMsg({ type: "error", text: "Erro ao ler o ficheiro. Confirme que é um .xlsx válido." });
        }
    };
    const StatusChip = ({ status }) => {
        if (status === "visited")
            return React.createElement("span", { className: "inline-flex items-center gap-1 text-emerald-700 bg-emerald-50 border border-emerald-200 px-2 py-0.5 rounded text-xs font-semibold" },
                React.createElement(CheckCircle2, { size: 13 }),
                " Visitado");
        if (status === "skipped")
            return React.createElement("span", { className: "inline-flex items-center gap-1 text-rose-700 bg-rose-50 border border-rose-200 px-2 py-0.5 rounded text-xs font-semibold" },
                React.createElement(XCircle, { size: 13 }),
                " N\u00E3o visitado");
        if (status === "in_progress")
            return React.createElement("span", { className: "inline-flex items-center gap-1 text-sky-700 bg-sky-50 border border-sky-200 px-2 py-0.5 rounded text-xs font-semibold" },
                React.createElement(Circle, { size: 13 }),
                " Em visita");
        if (status === "order_only")
            return React.createElement("span", { className: "inline-flex items-center gap-1 text-emerald-700 bg-emerald-50 border border-emerald-200 px-2 py-0.5 rounded text-xs font-semibold" },
                React.createElement(ShoppingCart, { size: 13 }),
                " Encomenda (sem visita)");
        return React.createElement("span", { className: "inline-flex items-center gap-1 text-amber-700 bg-amber-50 border border-amber-200 px-2 py-0.5 rounded text-xs font-semibold" },
            React.createElement(Circle, { size: 13 }),
            " Pendente");
    };
    const YesNoToggle = ({ label, value, onChange }) => (React.createElement("div", { className: "flex items-center justify-between bg-white border border-stone-200 rounded p-2" },
        React.createElement("span", { className: "text-sm text-stone-700" }, label),
        React.createElement("div", { className: "flex gap-1" },
            React.createElement("button", { type: "button", onClick: () => onChange("Sim"), className: `px-3 py-1 rounded text-xs font-semibold border ${value === "Sim" ? "bg-emerald-600 text-white border-emerald-600" : "bg-white text-stone-500 border-stone-200"}` }, "Sim"),
            React.createElement("button", { type: "button", onClick: () => onChange("Não"), className: `px-3 py-1 rounded text-xs font-semibold border ${value === "Não" ? "bg-rose-600 text-white border-rose-600" : "bg-white text-stone-500 border-stone-200"}` }, "N\u00E3o"))));
    const BackHeader = ({ title, subtitle, onBack }) => (React.createElement("div", { "data-shellhide": "1", className: "bg-blue-900 text-white px-4 pb-2.5 sticky top-0 z-10", style: { paddingTop: "max(env(safe-area-inset-top), 0.5rem)" } },
        React.createElement("div", { className: "flex items-center gap-2" },
            React.createElement("button", { onClick: onBack, className: "p-1 -ml-1 shrink-0 active:opacity-70" },
                React.createElement(ChevronLeft, { size: 20 })),
            React.createElement("div", { className: "min-w-0" },
                React.createElement("h2", { className: "text-base font-bold leading-tight truncate" }, title),
                subtitle && React.createElement("p", { className: "text-blue-200 text-[11px] leading-tight truncate" }, subtitle)))));
    const SHELL_ADMIN = [["admin-panel", "\uD83C\uDFE0", "Hoje"], ["admin-visit-pick", "\uD83D\uDCCD", "Visitas"], ["admin-reports", "\uD83D\uDCCA", "Relat\u00F3rios"], ["admin-metas", "\uD83C\uDFAF", "Metas"], ["admin-import", "\uD83D\uDCE5", "Importar"], ["import", "\uD83D\uDDD3\uFE0F", "Rotas"], ["admin-focus", "\u2B50", "Foco"]];
    const VISIT_SCREENS = ["admin-visit-pick", "admin-visit-detail", "admin-my-visits"];
    const shellGo = (k, active) => {
        if (k === active && k !== "admin-panel") return;
        if (k === "metas-home") { setMetasScope({ kind: "all", name: "Dire\u00E7\u00E3o", back: "owner-panel" }); setScreen("metas-home"); return; }
        if (k === "admin-visit-pick") { setAdminVisitSearch(""); setAdminVisitMarketFilter(""); setAdminVisitSelectedClient(null); setAdminVisitMsg(null); }
        if (k === "import") setImportMsg(null);
        if (k === "admin-import") setImportProductsMsg(null);
        if (k === "admin-focus") { openFocusAdmin(); return; }
        setScreen(k);
        try { window.scrollTo(0, 0); } catch (e) { }
    };
    // big = the tiles inside the admin "today" card; otherwise the compact tab row of the shell
    const renderTiles = (tabs, active, big) => React.createElement("div", { className: (big ? "border-t border-stone-700 mt-4 pt-3 gap-2 " : "mt-2.5 gap-1.5 ") + "grid " + (tabs.length === 5 ? "grid-cols-5" : "grid-cols-12") }, tabs.map(([k, ic, l], i) => {
        const on = k === active;
        const span = tabs.length === 5 ? "" : tabs.length === 6 ? " col-span-4" : (i < 4 ? " col-span-3" : " col-span-4");
        return React.createElement("button", { key: k, onClick: () => shellGo(k, active), className: "relative rounded-xl px-0.5 flex flex-col items-center " + (big ? "py-2.5 gap-1" : "py-2 gap-0.5") + span + " " + (on ? "bg-amber-500 text-stone-900" : k === "admin-visit-pick" ? "bg-emerald-600 text-white active:bg-emerald-700" : "bg-stone-800 text-white active:bg-stone-700") },
            k === "admin-focus" && activeFocusProducts.length > 0 && React.createElement("span", { className: "absolute top-0.5 right-1 text-[9px] font-bold bg-amber-500 text-stone-900 rounded-full px-1" }, activeFocusProducts.length),
            React.createElement("span", { className: (big ? "text-xl" : "text-lg") + " leading-none" }, ic),
            React.createElement("span", { className: (big ? "text-[10.5px]" : "text-[10px]") + " font-semibold leading-tight text-center" }, l));
    }));
    const SHELL_DIR = [["owner-panel", "\uD83C\uDFE0", "Resumo"], ["company-sales", "\uD83D\uDCC8", "Vendas"], ["metas-home", "\uD83C\uDFAF", "Metas"], ["company-debts", "\uD83D\uDCB0", "D\u00EDvidas"], ["company-ful", "\uD83E\uDDFE", "Cumprimento"], ["company-mvf", "\uD83D\uDCCA", "Meta vs Enc."]];
    const shellOf = () => {
        if (ownerAuthed && (["owner-panel", "company-sales", "company-debts", "company-ful", "company-mvf"].includes(screen) || (screen === "metas-home" && metasScope && metasScope.kind === "all"))) return "dir";
        if (adminAuthed && !isTestSession && ["admin-visit-pick", "admin-visit-detail", "admin-reports", "admin-metas", "admin-import", "import", "admin-focus", "import-products", "admin-my-visits"].includes(screen)) return "admin";
        return null;
    };
    const shellWrap = (el) => {
        const kind = shellOf();
        if (!kind || !el || screen === "owner-panel") return el;
        const tabs = kind === "dir" ? SHELL_DIR : SHELL_ADMIN;
        const active = VISIT_SCREENS.includes(screen) ? "admin-visit-pick" : screen === "import-products" ? "admin-import" : screen;
        const visitSub = kind === "admin" && active === "admin-visit-pick" && React.createElement("div", { className: "px-3 pt-2" },
            React.createElement("div", { className: "grid grid-cols-2 bg-white border border-stone-200 rounded-xl p-1 gap-1" }, [["admin-visit-pick", "\uD83D\uDCCD Fazer visita"], ["admin-my-visits", "\uD83E\uDDFE Minhas visitas"]].map(([k, l]) => {
                const on = k === "admin-my-visits" ? screen === "admin-my-visits" : screen !== "admin-my-visits";
                return React.createElement("button", { key: k, onClick: () => { if (k === "admin-my-visits") { setScreen("admin-my-visits"); } else if (screen !== "admin-visit-pick") { shellGo("admin-visit-pick", ""); } }, className: "rounded-lg py-2 text-xs font-bold " + (on ? "bg-emerald-600 text-white" : "text-stone-500 active:bg-stone-100") }, l);
            })));
        const title = kind === "dir" ? "Dire\u00E7\u00E3o" : "Administra\u00E7\u00E3o";
        const home = kind === "dir" ? "owner-panel" : "admin-panel";
        return React.createElement("div", { className: "mt-shell min-h-full bg-stone-50" + (screen === "admin-visit-detail" ? " mt-shell-keep" : "") },
            React.createElement("style", null, ".mt-shell:not(.mt-shell-keep) > :not(.mt-shell-top) [data-shellhide]{display:none!important} .mt-shell .mt-report-tabs{position:static!important;box-shadow:none!important}"),
            React.createElement("div", { className: "mt-shell-top sticky top-0 z-30" }, React.createElement(BackHeader, { title, subtitle: kind === "dir" ? "Relat\u00F3rios da empresa" : "Repor PINs e gerir acessos", onBack: () => setScreen(home) })),
            React.createElement("div", { className: "px-3 pt-3" },
                React.createElement("div", { className: "bg-stone-900 rounded-2xl p-3 shadow-md text-white" },
                    React.createElement("div", { className: "flex items-center justify-between" },
                        React.createElement("div", { className: "text-base font-bold" }, title),
                        React.createElement("div", { className: "bg-amber-500 text-stone-900 rounded-full px-2.5 py-0.5 text-[11px] font-bold" }, DAY_PT[dayName] || dayName)),
                    renderTiles(tabs, active, false))),
            visitSub,
            el);
    };
    const __screenEl = (() => {
    if (screen === "home") {
        return (React.createElement("div", { className: "h-full overflow-hidden bg-stone-50 flex flex-col items-center justify-center px-6 py-4 gap-4" },
            React.createElement("div", { className: "flex items-center justify-center gap-4 flex-wrap px-4" },
                EMPRESA.marcas.filter((m) => m.logo).map((m, i) => React.createElement("img", { key: i, src: m.logo, alt: m.nome, className: "h-8 object-contain" }))),
            React.createElement("div", { className: "text-center flex flex-col items-center gap-2" },
                React.createElement("img", { src: EMPRESA.logo || "icon-160.png", alt: EMPRESA.nome, width: 80, height: 80, className: "w-20 h-20 rounded-2xl shadow-md object-contain bg-white" }),
                React.createElement("h1", { className: "text-xl font-bold text-blue-900 tracking-tight" }, "Bem-vindo"),
                React.createElement("p", { className: "text-stone-500 text-sm" },
                    DAY_PT[dayName] || dayName,
                    ", hoje")),
            React.createElement("div", { className: "w-full max-w-xs flex flex-col gap-3" },
                remembered ? (React.createElement("div", { className: "flex flex-col gap-3" },
                    React.createElement("button", { onClick: () => { setPendingAuth({ type: remembered.type, name: remembered.name, slug: remembered.slug, supervisor: remembered.supervisor }); setPinField(""); setPinConfirmField(""); setPinError(""); setScreen(remembered.type + "-auth"); }, className: "w-full bg-blue-900 text-white rounded-lg py-4 px-4 flex flex-col items-center gap-1 active:bg-blue-950" },
                        React.createElement(UserCircle2, { size: 22 }),
                        React.createElement("span", { className: "text-xs text-blue-200" }, "Ol\u00E1"),
                        React.createElement("span", { className: "font-bold text-lg leading-tight text-center" }, remembered.name),
                        React.createElement("span", { className: "text-xs text-blue-200 mt-1" }, "Toque para entrar com o seu PIN")),
                    React.createElement("button", { onClick: () => { setSwitchPinField(""); setSwitchError(""); setScreen("switch-user"); }, className: "w-full text-stone-500 text-xs py-1 underline" }, "N\u00E3o \u00E9 voc\u00EA? Mudar de utilizador"))) : React.createElement(React.Fragment, null,
                React.createElement("button", { onClick: () => setScreen("rep-pick-sup"), className: "w-full bg-blue-900 text-white rounded-lg py-3.5 flex flex-row items-center justify-center gap-3 active:bg-blue-950" },
                    React.createElement(UserCircle2, { size: 22 }),
                    React.createElement("span", { className: "font-semibold" }, "Sou Vendedor(a)")),
                React.createElement("button", { onClick: () => setScreen("sup-pick"), className: "w-full bg-white border-2 border-blue-900 text-blue-900 rounded-lg py-3.5 flex flex-row items-center justify-center gap-3 active:bg-blue-50" },
                    React.createElement(Users, { size: 22 }),
                    React.createElement("span", { className: "font-semibold" }, "Sou Supervisor")),
                React.createElement("button", { onClick: () => setScreen("mgr-pick"), className: "w-full bg-white border-2 border-amber-500 text-amber-700 rounded-lg py-3.5 flex flex-row items-center justify-center gap-3 active:bg-amber-50" },
                    React.createElement(BarChart2, { size: 22 }),
                    React.createElement("span", { className: "font-semibold" }, "Sou Gestor de Canal"))),
                React.createElement("div", { className: "grid grid-cols-2 gap-2 mt-1" },
                    React.createElement("button", { onClick: () => { setAdminField(""); setAdminNewConfirmField(""); setAdminError(""); setAdminMsg(null); setAdminAuthed(false); setScreen("admin-gate"); }, className: "bg-white border-2 border-stone-700 text-stone-800 rounded-lg py-2.5 flex flex-col items-center gap-1 active:bg-stone-100" },
                        React.createElement("span", { className: "text-lg leading-none" }, "\uD83D\uDEE0\uFE0F"),
                        React.createElement("span", { className: "text-sm font-semibold" }, "Administra\u00E7\u00E3o")),
                    React.createElement("button", { onClick: () => { setOwnerField(""); setOwnerNewConfirmField(""); setOwnerError(""); setOwnerAuthed(false); setScreen("owner-gate"); }, className: "bg-white border-2 border-amber-500 text-amber-700 rounded-lg py-2.5 flex flex-col items-center gap-1 active:bg-amber-50" },
                        React.createElement("span", { className: "text-lg leading-none" }, "\uD83D\uDCCA"),
                        React.createElement("span", { className: "text-sm font-semibold" }, "Dire\u00E7\u00E3o"))),
                React.createElement("p", { className: "text-center text-[10px] text-stone-400" }, "Este \u00E9 um sistema partilhado \u2014 os dados sincronizam automaticamente entre todos os telem\u00F3veis da equipa."))));
    }
    if (screen === "admin-import") {
        if (!adminAuthed) {
            setScreen("admin-gate");
            return null;
        }
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement(BackHeader, { title: "Importar ficheiros", onBack: () => setScreen("admin-panel") }),
            React.createElement(MetasImport, { clients, onPrices: (f) => handleImportProducts(f), pricesMsg: importProductsMsg, priceCount: productCatalog.length, clearPrices: () => setImportProductsMsg(null) })));
    }
    if (screen === "import") {
        if (!adminAuthed) {
            setScreen("admin-gate");
            return null;
        }
        return (React.createElement("div", { className: "min-h-full bg-stone-50" },
            React.createElement(BackHeader, { title: "Rotas \u2014 plano de mercados", onBack: () => setScreen("admin-panel") }),
            React.createElement("div", { className: "p-4 flex flex-col gap-4" },
                React.createElement("p", { className: "text-sm text-stone-600" }, "Os clientes e os seus mercados v\u00EAm da Lista de clientes (\uD83D\uDCE5 Importar \u203A Lista de clientes). Aqui define os dias de cada mercado."),
                React.createElement(MtMarketPlan, { clients }))));
    }
    if (screen === "import-products") {
        if (!adminAuthed) {
            setScreen("admin-gate");
            return null;
        }
        return (React.createElement("div", { className: "min-h-full bg-stone-50" },
            React.createElement(BackHeader, { title: "Importar lista de produtos", onBack: () => setScreen("admin-panel") }),
            React.createElement("div", { className: "p-4 flex flex-col gap-4" },
                React.createElement("p", { className: "text-sm text-stone-600" },
                    "Carregue um Excel com a lista de produtos e pre\u00E7os (colunas: ",
                    React.createElement("span", { className: "font-semibold" }, "Produto"),
                    " e ",
                    React.createElement("span", { className: "font-semibold" }, "Pre\u00E7o"),
                    "). Depois de importado, os vendedores e supervisores s\u00F3 precisam de indicar a quantidade \u2014 o valor \u00E9 calculado automaticamente."),
                React.createElement("label", { className: "w-full bg-blue-900 text-white rounded-lg py-4 flex items-center justify-center gap-2 font-semibold cursor-pointer active:bg-blue-950" },
                    React.createElement(Upload, { size: 18 }),
                    " Escolher ficheiro .xlsx",
                    React.createElement("input", { type: "file", accept: ".xlsx,.xls", className: "hidden", onChange: handleImportProducts })),
                importProductsMsg && (React.createElement("div", { className: `text-sm rounded-lg p-3 border ${importProductsMsg.type === "success" ? "bg-emerald-50 border-emerald-200 text-emerald-800" : importProductsMsg.type === "error" ? "bg-rose-50 border-rose-200 text-rose-800" : "bg-stone-100 border-stone-200 text-stone-700"}` }, importProductsMsg.text)),
                React.createElement("div", null,
                    React.createElement("div", { className: "text-xs font-bold text-stone-400 uppercase tracking-wide mb-2" },
                        "Produtos atuais (",
                        productCatalog.length,
                        ")"),
                    React.createElement("div", { className: "flex flex-col gap-1.5" }, productCatalog.map((p, i) => (React.createElement("div", { key: i, className: "bg-white border border-stone-200 rounded-lg p-2.5 flex items-center justify-between gap-2 text-sm" },
                        React.createElement("span", { className: "text-stone-700 truncate min-w-0" }, p.name),
                        React.createElement("div", { className: "text-right shrink-0" },
                            React.createElement("div", { className: "font-semibold text-stone-800" }, p.price > 0 ? `${p.price.toLocaleString("pt-PT")} Kz` : "Sem preço"),
                            React.createElement("div", { className: "text-[11px] text-stone-400" }, p.weightKg > 0 ? `${p.weightKg} kg` : "Sem peso"))))))))));
    }
    if (screen === "admin-focus") {
        if (!adminAuthed) {
            setScreen("admin-gate");
            return null;
        }
        const fq = focusSearch.trim().toLowerCase();
        // Brand + category dropdowns (same layout as the order editor). Products without a category go under "SEM CATEGORIA".
        const focusCatOf = (p) => p.group || "SEM CATEGORIA";
        const focusBase = productCatalog
            .filter((p) => p.name !== "Outro")
            .filter((p) => !focusBrand || p.brand === focusBrand);
        const focusCats = [...new Set(focusBase.map(focusCatOf))].sort();
        const focusCatActive = focusCats.includes(focusCategory) ? focusCategory : "";
        const focusInCat = focusBase.filter((p) => !focusCatActive || focusCatOf(p) === focusCatActive);
        // Sorted alphabetically (brand, then name) so a brand+category pick reads as one clean list
        // instead of raw import order, which can jump between unrelated items.
        const focusResultsAll = (fq || focusBrand || focusCatActive) ? focusInCat.filter((p) => !fq || p.name.toLowerCase().includes(fq)) : [];
        const focusResults = focusResultsAll
            .slice()
            .sort((a, b) => (a.brand || "").localeCompare(b.brand || "", "pt") || a.name.localeCompare(b.name, "pt"))
            .slice(0, 200);
        const savedState = focusWindowState(focusConfig);
        const statusText = savedState === "none" ? "Neste momento não há produtos em foco."
            : savedState === "upcoming" ? `Guardado — começa a ${focusConfig.startDate}. Até lá a equipa não vê nada.`
                : savedState === "ended" ? "O período terminou — a equipa já não vê estes produtos."
                    : activeFocusProducts.length > 0 ? `A equipa está a ver ${activeFocusProducts.length} produto(s) em foco.`
                        : "Os produtos guardados já não existem na lista de preços importada.";
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement(BackHeader, { title: "Produtos em foco", subtitle: "A equipa é lembrada de propor estes produtos", onBack: () => setScreen("admin-panel") }),
            React.createElement("div", { className: "p-4 flex flex-col gap-4" },
                focusMsg && React.createElement("div", { className: `${focusMsg.type === "ok" ? "bg-emerald-50 border-emerald-200 text-emerald-800" : "bg-rose-50 border-rose-200 text-rose-800"} border text-sm rounded-lg p-3` }, focusMsg.text),
                React.createElement("div", { className: "bg-amber-50 border border-amber-200 text-amber-900 text-xs rounded-lg p-3" }, statusText),
                React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 shadow-sm p-3" },
                    React.createElement("div", { className: "flex items-center justify-between mb-2" },
                        React.createElement("div", { className: "text-xs font-semibold text-stone-600" }, "Produtos escolhidos"),
                        React.createElement("div", { className: "text-xs text-stone-400" }, `${focusDraftNames.length}/${FOCUS_MAX}`)),
                    focusDraftNames.length === 0 ? (React.createElement("div", { className: "text-xs text-stone-400 py-2" }, "Nenhum produto escolhido. Escolha abaixo a marca e a categoria para adicionar.")) : (React.createElement("div", { className: "flex flex-wrap gap-1.5" }, focusDraftNames.map((n) => {
                        const inCatalog = productCatalog.some((p) => p.name === n);
                        return (React.createElement("button", { key: n, onClick: () => toggleFocusDraft(n), className: `flex items-center gap-1.5 rounded-full px-3 py-1.5 text-xs font-semibold border ${inCatalog ? "bg-amber-100 border-amber-300 text-amber-900" : "bg-rose-50 border-rose-200 text-rose-700"}` },
                            n,
                            !inCatalog && " (não está na lista)",
                            React.createElement("span", { className: "font-bold" }, "×")));
                    })))),
                React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 shadow-sm p-3" },
                    React.createElement("div", { className: "text-xs font-semibold text-stone-600 mb-2" }, "Adicionar produtos"),
                    React.createElement("div", { className: "flex gap-1.5 mb-1.5" },
                        React.createElement("select", { id: "focus-brand-select", value: focusBrand, onChange: (e) => { setFocusBrand(e.target.value); setFocusCategory(""); }, className: "flex-1 min-w-0 border border-stone-200 rounded p-2 text-xs bg-white" },
                            React.createElement("option", { value: "" }, "Todas as marcas"),
                            productBrands.map((b) => React.createElement("option", { key: b, value: b }, b))),
                        React.createElement("select", { id: "focus-cat-select", value: focusCatActive, onChange: (e) => setFocusCategory(e.target.value), className: "flex-1 min-w-0 border border-stone-200 rounded p-2 text-xs bg-white" },
                            React.createElement("option", { value: "" }, "Todas as categorias"),
                            focusCats.map((c) => React.createElement("option", { key: c, value: c }, c)))),
                    React.createElement("input", { type: "text", value: focusSearch, onChange: (e) => setFocusSearch(e.target.value), placeholder: "Procurar produto...", className: "w-full border border-stone-200 rounded p-2 text-sm mb-2" }),
                    (fq || focusBrand || focusCatActive) ? (React.createElement("div", { id: "focus-results", className: "max-h-72 overflow-y-auto overscroll-contain flex flex-col gap-1.5" },
                        focusResults.length === 0 && React.createElement("div", { className: "text-xs text-stone-400 py-3 text-center" }, "Nenhum produto encontrado."),
                        focusResults.map((p) => {
                            const chosen = focusDraftNames.includes(p.name);
                            const full = !chosen && focusDraftNames.length >= FOCUS_MAX;
                            return (React.createElement("div", { key: p.name, className: `flex items-center justify-between gap-2 rounded-lg p-2 ${chosen ? "bg-amber-50 border border-amber-200" : "bg-stone-50"}` },
                                React.createElement("div", { className: "min-w-0" },
                                    React.createElement("div", { className: "text-sm text-stone-800 leading-snug" }, p.name),
                                    React.createElement("div", { className: "text-[10px] text-stone-400" }, [p.brand, !focusCatActive ? focusCatOf(p) : ""].filter(Boolean).join(" · "))),
                                React.createElement("button", { onClick: () => toggleFocusDraft(p.name), disabled: full, className: `shrink-0 text-xs font-semibold rounded px-3 py-1.5 ${chosen ? "bg-white border border-amber-300 text-amber-900" : "bg-blue-900 text-white disabled:bg-stone-300"}` }, chosen ? "Remover" : "Adicionar")));
                        }))) : (React.createElement("div", { className: "text-center text-xs text-stone-400 py-6 border border-dashed border-stone-200 rounded-lg" }, "Escolha uma marca ou categoria, ou pesquise, para ver os produtos"))),
                React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 shadow-sm p-3" },
                    React.createElement("div", { className: "text-xs font-semibold text-stone-600 mb-2" }, "Período (opcional)"),
                    React.createElement("div", { className: "flex gap-2" },
                        React.createElement("label", { className: "flex-1 text-[11px] text-stone-500" },
                            "Início",
                            React.createElement("input", { type: "date", value: focusDraftStart, onChange: (e) => setFocusDraftStart(e.target.value), className: "w-full border border-stone-200 rounded p-2 text-sm bg-white mt-0.5" })),
                        React.createElement("label", { className: "flex-1 text-[11px] text-stone-500" },
                            "Fim",
                            React.createElement("input", { type: "date", value: focusDraftEnd, onChange: (e) => setFocusDraftEnd(e.target.value), className: "w-full border border-stone-200 rounded p-2 text-sm bg-white mt-0.5" }))),
                    React.createElement("div", { className: "text-[11px] text-stone-400 mt-1.5" }, "Sem datas, os produtos ficam em foco até os remover.")),
                React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 shadow-sm p-3" },
                    React.createElement("div", { className: "text-xs font-semibold text-stone-600 mb-1.5" }, "Mensagem para a equipa (opcional)"),
                    React.createElement("input", { type: "text", maxLength: 140, value: focusDraftMessage, onChange: (e) => setFocusDraftMessage(e.target.value), placeholder: "Ex: Campanha de Setembro — propor em todas as encomendas", className: "w-full border border-stone-200 rounded p-2 text-sm bg-white" })),
                React.createElement("button", { onClick: saveFocusConfig, className: "w-full bg-emerald-600 text-white rounded-lg py-3 font-semibold active:bg-emerald-700" }, "Guardar produtos em foco"),
                focusConfig && React.createElement("button", { onClick: clearFocusConfig, className: "w-full bg-white border border-rose-300 text-rose-600 rounded-lg py-2.5 text-sm font-semibold active:bg-rose-50" }, "Remover todos os produtos em foco"))));
    }
    if (screen === "rep-pick-sup") {
        return React.createElement(LoginPicker, { mode: "rep", pickRoster, metasTeam, tab: loginTab, setTab: setLoginTab, group: loginGroup, setGroup: setLoginGroup,
            onPickRep: (sup, name, slug) => { setActiveSupervisor(sup); beginRepAuth(sup, name, slug); }, onBack: () => setScreen("home") });
    }
    if (screen === "rep-auth" || screen === "sup-auth" || screen === "mgr-auth") {
        const isRep = screen === "rep-auth";
        const isMgr = screen === "mgr-auth";
        const hasPin = pendingAuth && pins[pendingAuth.slug];
        const submit = isRep ? submitRepAuth : isMgr ? submitMgrAuth : submitSupAuth;
        if (!settingsLoaded) {
            return (React.createElement("div", { className: "min-h-full bg-stone-50 flex items-center justify-center" },
                React.createElement("p", { className: "text-stone-400 text-sm" }, "A carregar...")));
        }
        return (React.createElement("div", { className: "min-h-full bg-stone-50" },
            React.createElement(BackHeader, { title: pendingAuth === null || pendingAuth === void 0 ? void 0 : pendingAuth.name, subtitle: hasPin ? "Introduza o seu PIN" : "Crie o seu PIN de acesso", onBack: () => setScreen(remembered && pendingAuth && remembered.slug === pendingAuth.slug ? "home" : isRep ? "rep-pick-sup" : isMgr ? "mgr-pick" : "sup-pick") }),
            React.createElement("div", { className: "p-4 flex flex-col gap-3 max-w-xs mx-auto" },
                React.createElement("input", { type: "password", inputMode: "numeric", maxLength: 6, value: pinField, onChange: (e) => setPinField(e.target.value.replace(/\D/g, "")), placeholder: "PIN (m\u00EDnimo 4 d\u00EDgitos)", className: "w-full border border-stone-300 rounded-lg p-3 text-center text-lg tracking-widest", autoFocus: true }),
                !hasPin && React.createElement("input", { type: "password", inputMode: "numeric", maxLength: 6, value: pinConfirmField, onChange: (e) => setPinConfirmField(e.target.value.replace(/\D/g, "")), placeholder: "Confirmar PIN", className: "w-full border border-stone-300 rounded-lg p-3 text-center text-lg tracking-widest" }),
                pinError && React.createElement("div", { className: "text-rose-600 text-sm text-center" }, pinError),
                React.createElement("button", { onClick: submit, className: "w-full bg-blue-900 text-white rounded-lg py-3 font-semibold active:bg-blue-950" }, hasPin ? "Entrar" : "Guardar e continuar"),
                hasPin && React.createElement("p", { className: "text-center text-xs text-stone-400 mt-2" }, isRep ? "Esqueceu-se do PIN? Peça ao seu supervisor para o repor em \u201cGerir PINs da equipa\u201d." : "Esqueceu-se do PIN? Peça ao administrador para o repor."))));
    }
    if (screen === "switch-user") {
        const doSwitch = () => {
            if (adminPin && switchPinField !== adminPin)
                return setSwitchError("PIN de administrador incorreto.");
            forgetUser();
            setScreen("home");
        };
        return (React.createElement("div", { className: "min-h-full bg-stone-50" },
            React.createElement(BackHeader, { title: "Mudar de utilizador", subtitle: "Precisa do PIN de administrador", onBack: () => setScreen("home") }),
            React.createElement("div", { className: "p-4 flex flex-col gap-3 max-w-xs mx-auto" },
                React.createElement("p", { className: "text-xs text-stone-500" }, "Este telem\u00F3vel est\u00E1 ligado a ", React.createElement("strong", null, remembered ? remembered.name : ""), ". Para entrar com outro utilizador, pe\u00E7a ao administrador para introduzir o PIN de administrador."),
                React.createElement("input", { type: "password", inputMode: "numeric", maxLength: 6, value: switchPinField, onChange: (e) => setSwitchPinField(e.target.value.replace(/\D/g, "")), placeholder: "PIN de administrador", className: "w-full border border-stone-300 rounded-lg p-3 text-center text-lg tracking-widest", autoFocus: true }),
                switchError && React.createElement("div", { className: "text-rose-600 text-sm text-center" }, switchError),
                React.createElement("button", { onClick: doSwitch, className: "w-full bg-blue-900 text-white rounded-lg py-3 font-semibold active:bg-blue-950" }, "Mudar de utilizador"))));
    }
    if (screen === "mgr-pick") {
        return (React.createElement("div", { className: "min-h-full bg-stone-50" },
            React.createElement(BackHeader, { title: "Gestor de Canal", subtitle: "Escolha o seu nome", onBack: () => setScreen("home") }),
            React.createElement("div", { className: "p-4 flex flex-col gap-2" },
                metasManagers.length === 0 && React.createElement("div", { className: "text-sm text-stone-500 text-center py-6" }, "Ainda não há estrutura importada. Peça à administração para importar as vendas SAP em Metas de vendas."),
                metasManagers.map((m) => {
                    const chs = [...new Set(Object.values(metasTeam).filter((t) => t.mgr === m).map((t) => t.ch).filter(Boolean))];
                    return React.createElement("button", { key: m, onClick: () => beginMgrAuth(m), className: "w-full bg-white border border-stone-200 rounded-lg py-4 px-4 text-left active:bg-stone-100" },
                        React.createElement("div", { className: "font-medium text-stone-800" }, m),
                        React.createElement("div", { className: "text-xs text-stone-400 mt-0.5" }, chs.join(" · ")));
                }))));
    }
    if (screen === "metas-home") {
        if (!metasScope) {
            setScreen("home");
            return null;
        }
        return React.createElement(MetasHome, { scope: metasScope, onBack: () => setScreen(metasScope.kind === "all" ? (metasScope.back || "home") : (remembered ? "home" : (metasScope.back || "home"))) });
    }
    if (screen === "company-debts" || screen === "company-ful") {
        if (!ownerAuthed && !adminAuthed) {
            setScreen("home");
            return null;
        }
        const isDebts = screen === "company-debts";
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement(BackHeader, { title: isDebts ? "D\u00EDvidas de Clientes" : "Cumprimento", subtitle: isDebts ? "Aging SAP \u2014 todos os canais" : "Vendas vs faturado \u2014 Sales Fulfilment SAP", onBack: () => setScreen(ownerAuthed ? "owner-panel" : "admin-panel") }),
            isDebts ? React.createElement(DebtsView, { scope: { kind: "all", name: "Dire\u00E7\u00E3o" } }) : React.createElement(FulfilmentView, null)));
    }
    if (screen === "company-mvf") {
        if (!ownerAuthed && !adminAuthed) {
            setScreen("home");
            return null;
        }
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement(BackHeader, { title: "Meta vs Encomendas", subtitle: "Meta \u00b7 encomendado \u00b7 faturado \u00b7 por faturar", onBack: () => setScreen(ownerAuthed ? "owner-panel" : "admin-panel") }),
            React.createElement(MtMetaVsFul, null)));
    }
    if (screen === "company-sales") {
        if (!ownerAuthed && !adminAuthed) {
            setScreen("home");
            return null;
        }
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement(BackHeader, { title: "Vendas da Empresa", subtitle: "Relat\u00F3rio SAP \u2014 todos os canais", onBack: () => setScreen(ownerAuthed ? "owner-panel" : "admin-panel") }),
            React.createElement(CompanySales, null)));
    }
    if (screen === "admin-empresa") {
        if (!adminAuthed) {
            setScreen("admin-gate");
            return null;
        }
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement(BackHeader, { title: "Empresa", subtitle: "Nome, logótipos, canais e exportação de dados", onBack: () => setScreen("admin-panel") }),
            React.createElement(EmpresaSettings, null)));
    }
    if (screen === "admin-pins") {
        if (!adminAuthed) {
            setScreen("admin-gate");
            return null;
        }
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement(BackHeader, { title: "PINs de acesso", subtitle: "Vendedores, supervisores e gestores", onBack: () => setScreen("admin-panel") }),
            React.createElement(MetasPins, { pins, onResetPin: resetPinFor, onSetPin: adminSetPin, alias: metasAlias,
                rosterMap: pickRoster,
                special: {
                    ownerPin,
                    setAdminPin: async (p) => { const ok = await fsSet("settings/app", { adminPin: p }, true); if (!ok) throw new Error("x"); setAdminPin(p); },
                    setOwnerPin: async (p) => { const ok = await fsSet("settings/app", { ownerPin: p }, true); if (!ok) throw new Error("x"); setOwnerPin(p); },
                    resetOwnerPin: async () => { const ok = await fsSet("settings/app", { ownerPin: fsDeleteFieldValue() }, true); if (!ok) throw new Error("x"); setOwnerPin(null); },
                }, extraPeople: [...Object.keys(pickRoster).map((n) => [n, "Supervisor"]), ...Object.values(pickRoster).flat().map((r) => [r.name, "Vendedor"]), ...metasManagers.map((m) => [m, "Gestor de Canal"])] })));
    }
    if (screen === "admin-metas") {
        if (!adminAuthed) {
            setScreen("admin-gate");
            return null;
        }
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement(BackHeader, { title: "Metas de vendas", subtitle: "Administra\u00E7\u00E3o", onBack: () => setScreen("admin-panel") }),
            React.createElement(MetasAdmin, { pins, onResetPin: resetPinFor, onSetPin: adminSetPin, alias: metasAlias, extraPeople: [...Object.keys(pickRoster).map((n) => [n, "Supervisor"]), ...Object.values(pickRoster).flat().map((r) => [r.name, "Vendedor"]), ...metasManagers.map((m) => [m, "Gestor de Canal"])] })));
    }
    if (screen === "admin-gate") {
        if (!settingsLoaded) {
            return (React.createElement("div", { className: "min-h-full bg-stone-50 flex items-center justify-center" },
                React.createElement("p", { className: "text-stone-400 text-sm" }, "A carregar...")));
        }
        const needsSetup = !adminPin;
        const submitAdminGate = async () => {
            if (needsSetup) {
                if (adminField.length < 4)
                    return setAdminError("O PIN deve ter pelo menos 4 dígitos.");
                if (adminField !== adminNewConfirmField)
                    return setAdminError("Os PINs não coincidem.");
                setAdminPin(adminField);
                setAdminAuthed(true);
                setScreen("admin-panel");
                await fsSet("settings/app", { adminPin: adminField }, true);
            }
            else {
                if (adminField === adminPin) {
                    setAdminAuthed(true);
                    setScreen("admin-panel");
                }
                else
                    setAdminError("PIN de administrador incorreto.");
            }
        };
        return (React.createElement("div", { className: "min-h-full bg-stone-50" },
            React.createElement(BackHeader, { title: "Administra\u00E7\u00E3o", subtitle: needsSetup ? "Defina o PIN de administrador" : "Introduza o PIN de administrador", onBack: () => setScreen("home") }),
            React.createElement("div", { className: "p-4 flex flex-col gap-3 max-w-xs mx-auto" },
                needsSetup && React.createElement("p", { className: "text-xs text-stone-500" }, "Este PIN permite repor o PIN de qualquer vendedor ou supervisor, em qualquer telem\u00F3vel. Guarde-o em local seguro."),
                React.createElement("input", { type: "password", inputMode: "numeric", maxLength: 6, value: adminField, onChange: (e) => setAdminField(e.target.value.replace(/\D/g, "")), placeholder: "PIN de administrador", className: "w-full border border-stone-300 rounded-lg p-3 text-center text-lg tracking-widest", autoFocus: true }),
                needsSetup && React.createElement("input", { type: "password", inputMode: "numeric", maxLength: 6, value: adminNewConfirmField, onChange: (e) => setAdminNewConfirmField(e.target.value.replace(/\D/g, "")), placeholder: "Confirmar PIN", className: "w-full border border-stone-300 rounded-lg p-3 text-center text-lg tracking-widest" }),
                adminError && React.createElement("div", { className: "text-rose-600 text-sm text-center" }, adminError),
                React.createElement("button", { onClick: submitAdminGate, className: "w-full bg-blue-900 text-white rounded-lg py-3 font-semibold active:bg-blue-950" }, needsSetup ? "Guardar PIN de administrador" : "Entrar"))));
    }
    if (screen === "owner-gate") {
        if (!settingsLoaded) {
            return (React.createElement("div", { className: "min-h-full bg-stone-50 flex items-center justify-center" },
                React.createElement("p", { className: "text-stone-400 text-sm" }, "A carregar...")));
        }
        const needsOwnerSetup = !ownerPin;
        const submitOwnerGate = async () => {
            if (needsOwnerSetup) {
                if (ownerField.length < 4)
                    return setOwnerError("O PIN deve ter pelo menos 4 dígitos.");
                if (ownerField !== ownerNewConfirmField)
                    return setOwnerError("Os PINs não coincidem.");
                setOwnerPin(ownerField);
                setOwnerAuthed(true);
                setScreen("owner-panel");
                await fsSet("settings/app", { ownerPin: ownerField }, true);
            }
            else {
                if (ownerField === ownerPin) {
                    setOwnerAuthed(true);
                    setScreen("owner-panel");
                }
                else
                    setOwnerError("PIN incorreto.");
            }
        };
        return (React.createElement("div", { className: "min-h-full bg-stone-50" },
            React.createElement(BackHeader, { title: "Dire\u00E7\u00E3o", subtitle: needsOwnerSetup ? "Defina o PIN de acesso" : "Introduza o PIN de acesso", onBack: () => setScreen("home") }),
            React.createElement("div", { className: "p-4 flex flex-col gap-3 max-w-xs mx-auto" },
                needsOwnerSetup && React.createElement("p", { className: "text-xs text-stone-500" }, "Este PIN d\u00E1 acesso apenas aos relat\u00F3rios da empresa \u2014 sem poder importar dados, alterar PINs ou apagar informa\u00E7\u00E3o. Guarde-o em local seguro."),
                React.createElement("input", { type: "password", inputMode: "numeric", maxLength: 6, value: ownerField, onChange: (e) => setOwnerField(e.target.value.replace(/\D/g, "")), placeholder: "PIN", className: "w-full border border-stone-300 rounded-lg p-3 text-center text-lg tracking-widest", autoFocus: true }),
                needsOwnerSetup && React.createElement("input", { type: "password", inputMode: "numeric", maxLength: 6, value: ownerNewConfirmField, onChange: (e) => setOwnerNewConfirmField(e.target.value.replace(/\D/g, "")), placeholder: "Confirmar PIN", className: "w-full border border-stone-300 rounded-lg p-3 text-center text-lg tracking-widest" }),
                ownerError && React.createElement("div", { className: "text-rose-600 text-sm text-center" }, ownerError),
                React.createElement("button", { onClick: submitOwnerGate, className: "w-full bg-blue-900 text-white rounded-lg py-3 font-semibold active:bg-blue-950" }, needsOwnerSetup ? "Guardar PIN" : "Entrar"))));
    }
    if (screen === "owner-panel") {
        if (!ownerAuthed) {
            setScreen("owner-gate");
            return null;
        }
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement(BackHeader, { title: "Dire\u00E7\u00E3o", subtitle: "Relat\u00F3rios da empresa", onBack: () => { setOwnerAuthed(false); setScreen("home"); } }),
            React.createElement("div", { className: "p-4 flex flex-col gap-3" },
                React.createElement(MtDirSummary, { go: (k) => { if (k === "metas") { setMetasScope({ kind: "all", name: "Dire\u00E7\u00E3o", back: "owner-panel" }); setScreen("metas-home"); } else setScreen(k === "sales" ? "company-sales" : k === "debts" ? "company-debts" : "company-ful"); } }))));
    }
    if (screen === "admin-panel") {
        if (!adminAuthed) {
            setScreen("admin-gate");
            return null;
        }
        // managers / directors are not listed as salespeople (nor as supervisors when their whole "team" is themselves)
        const supOfRep = {}; Object.entries(roster).forEach(([sv, reps]) => reps.forEach((x) => { supOfRep[x.slug] = slugify(sv); }));
        const rosterRepIdx = {}; Object.values(roster).flat().forEach((r, i) => { if (!(r.slug in rosterRepIdx)) rosterRepIdx[r.slug] = i; });
        const rosterSupIdx = {}; Object.keys(roster).forEach((s, i) => { rosterSupIdx[slugify(s)] = i; });
        const byIdx = (m) => (a, b) => ((a.slug in m ? m[a.slug] : 1e9) - (b.slug in m ? m[b.slug] : 1e9)) || String(a.name).localeCompare(String(b.name));
        const repsAll = adminTodaySummary.perRep.slice().sort(byIdx(rosterRepIdx)).filter((r) => !mgrSlugs[r.slug] && !mgrSlugs[supOfRep[r.slug]] && chanTabOf.rep[r.slug] !== "formal"), supsAll = adminTodaySummary.perSup.slice().sort(byIdx(rosterSupIdx)).filter((r) => !mgrSlugs[r.slug] && chanTabOf.sup[r.slug] !== "formal");
        const fRep = adminChan === "all" ? repsAll : repsAll.filter((r) => (chanTabOf.rep[r.slug] || "informal") === adminChan);
        const fSup = adminChan === "all" ? supsAll : supsAll.filter((r) => (chanTabOf.sup[r.slug] || "informal") === adminChan);
        const chanCount = (k) => k === "all" ? repsAll.length : repsAll.filter((r) => (chanTabOf.rep[r.slug] || "informal") === k).length;
        const CHANS = [["all", "Todos"], ["informal", "Informal Luanda"], ["prov", "Províncias"], ["cashvan", "Cash Van"]].filter(([k]) => k === "all" || chanCount(k) > 0);
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement(BackHeader, { title: "Administra\u00E7\u00E3o", subtitle: "Repor PINs e gerir acessos", onBack: () => { setAdminAuthed(false); setScreen("home"); } }),
            React.createElement("div", { className: "p-4 flex flex-col gap-4" },
                adminMsg && React.createElement("div", { className: "bg-emerald-50 border border-emerald-200 text-emerald-800 text-sm rounded-lg p-3" }, adminMsg),
                (() => {
                    // Lembrete de cópia de segurança: aparece se nunca foi feita ou se já passaram 30 dias.
                    if (!settingsLoaded) return null;
                    const days = lastBackup ? Math.floor((Date.parse(todayISO()) - Date.parse(lastBackup)) / 86400000) : null;
                    if (days !== null && days < 30) return null;
                    return React.createElement("div", { className: "bg-amber-50 border border-amber-300 rounded-xl p-3 flex items-center gap-3" },
                        React.createElement("div", { className: "flex-1 min-w-0" },
                            React.createElement("div", { className: "text-sm font-bold text-amber-900" }, "C\u00F3pia de seguran\u00E7a"),
                            React.createElement("div", { className: "text-xs text-amber-800 mt-0.5" }, days === null
                                ? "Ainda n\u00E3o foi feita. Exporte todos os dados uma vez por m\u00EAs e guarde o ficheiro num lugar seguro."
                                : "A \u00FAltima foi h\u00E1 " + days + " dias. Exporte todos os dados e guarde o ficheiro num lugar seguro.")),
                        React.createElement("button", { onClick: () => setScreen("admin-empresa"), className: "shrink-0 bg-amber-500 text-stone-900 rounded-lg px-3 py-2 text-xs font-bold active:bg-amber-600" }, "Fazer agora"));
                })(),
                React.createElement(MtClosedReview, null),
                React.createElement("div", { className: "flex gap-1.5 overflow-x-auto -mx-4 px-4 pb-1" }, CHANS.map(([k, l]) => React.createElement("button", { key: k, onClick: () => setAdminChan(k), className: `shrink-0 text-xs font-semibold px-3 py-1.5 rounded-full border ${adminChan === k ? "bg-blue-900 text-white border-blue-900" : "bg-white text-stone-600 border-stone-300"}` }, l + " \u00B7 " + chanCount(k)))),
                React.createElement("div", { className: "bg-stone-900 rounded-2xl p-4 shadow-md text-white" },
                    React.createElement("div", { className: "text-stone-400 text-xs" }, getGreeting()),
                    React.createElement("div", { className: "text-xl font-bold mt-0.5" }, "Administra\u00E7\u00E3o"),
                    React.createElement("div", { className: "mt-3 inline-flex items-center gap-2 bg-amber-500 text-stone-900 rounded-full px-3 py-1 text-xs font-bold" },
                        React.createElement("span", null, DAY_PT[dayName] || dayName)),
                    adminTodaySummary.loading && fRep.length === 0 ? (React.createElement("div", { className: "text-xs text-stone-400 py-2 mt-4" }, "A carregar...")) : (React.createElement("div", { className: "grid grid-cols-2 gap-2 mt-4" },
                        React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                            React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Vendedores hoje"),
                            React.createElement("div", { className: "text-xl font-bold mt-1" },
                                fRep.reduce((a, r) => a + r.visited + r.skipped + r.extraVisited, 0),
                                "/",
                                fRep.reduce((a, r) => a + r.total, 0))),
                        React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                            React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Supervisores hoje"),
                            React.createElement("div", { className: "text-xl font-bold mt-1 text-amber-400" }, fSup.reduce((a, r) => a + r.visited, 0))),
                        React.createElement("div", { className: "bg-stone-800 rounded-xl p-3 col-span-2" },
                            React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Vendas hoje (Kz)"),
                            React.createElement("div", { className: "text-xl font-bold mt-1 text-emerald-400" }, (fRep.reduce((a, r) => a + (r.salesKz || 0), 0) + fSup.reduce((a, r) => a + (r.salesKz || 0), 0)).toLocaleString("pt-PT")),
                            React.createElement("div", { className: "text-[11px] text-stone-400 mt-0.5" },
                                fRep.reduce((a, r) => a + (r.orderCount || 0), 0) + fSup.reduce((a, r) => a + (r.orderCount || 0), 0),
                                " encomendas")))), renderTiles(SHELL_ADMIN, "admin-panel", true)),
                React.createElement("div", { className: "bg-white border border-stone-200 rounded-xl shadow-sm p-3" }, !(adminTodaySummary.loading && fRep.length === 0) && (React.createElement(React.Fragment, null,
                    React.createElement("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-1" }, "Vendedores (rota agendada)"),
                    React.createElement("div", { className: "flex gap-4 text-sm mb-2" },
                        React.createElement("span", { className: "text-emerald-600 font-semibold" },
                            fRep.reduce((a, r) => a + r.visited + r.extraVisited, 0),
                            " visitados"),
                        React.createElement("span", { className: "text-rose-500 font-semibold" },
                            fRep.reduce((a, r) => a + r.skipped, 0),
                            " n\u00E3o visitados"),
                        fRep.some((r) => r.inProgress) && React.createElement("span", { className: "text-sky-600 font-semibold" },
                            fRep.filter((r) => r.inProgress).length,
                            " em visita"),
                        React.createElement("span", { className: "text-stone-500" },
                            fRep.reduce((a, r) => a + r.total, 0),
                            " agendados")),
                    React.createElement("div", { className: "flex flex-col gap-1 mb-3" }, fRep.map((r) => {
                        const isOpen = adminExpandedRep === r.slug;
                        return (React.createElement("div", { key: r.slug, className: "border-b border-stone-100 last:border-0 pb-1 last:pb-0" },
                            React.createElement("button", { onClick: () => setAdminExpandedRep(isOpen ? null : r.slug), className: "w-full flex items-center justify-between text-xs text-stone-500 py-1" },
                                React.createElement("span", { className: "text-stone-700 text-left" }, r.name,
                                    r.inProgress && React.createElement("span", { className: "block text-[11px] text-sky-600 font-semibold" }, "\u25CF Em visita: " + ((visitClients.find((c) => c.id === r.inProgress.clientId) || clients.find((c) => c.id === r.inProgress.clientId) || {}).name || r.inProgress.clientId) + (r.inProgress.startTime ? " · desde " + formatTimeLocal(r.inProgress.startTime) : ""))),
                                React.createElement("span", { className: "flex items-center gap-1.5 shrink-0" },
                                    r.total ? r.visited + r.skipped + "/" + r.total : (r.extraVisited + (r.extraVisited === 1 ? " visita" : " visitas")),
                                    r.total > 0 && r.extraVisited > 0 && React.createElement("span", { className: "text-sky-600 font-semibold" },
                                        "+",
                                        r.extraVisited,
                                        " fora da rota"),
                                    React.createElement(ChevronDown, { size: 14, className: `text-stone-400 transition-transform ${isOpen ? "rotate-180" : ""}` }))),
                            isOpen && (React.createElement("div", { className: "flex flex-wrap gap-2 pt-1 pb-2" },
                                React.createElement("button", { onClick: () => { setAdminRepPickSlug(r.slug); setResetConfirmText(""); setResetResultMsg(null); setScreen("admin-rep-visits"); }, className: "text-xs bg-blue-900 text-white px-3 py-2 rounded-lg font-semibold active:bg-blue-950" }, "Ver visitas"),
                                React.createElement("button", { onClick: () => { setAdminRepPickSlug(r.slug); setScreen("admin-rep-orders"); }, className: "text-xs bg-cyan-700 text-white px-3 py-2 rounded-lg font-semibold active:bg-cyan-800" }, "Ver encomendas"),))));
                    })),
                    React.createElement("div", { className: "text-[11px] font-bold text-stone-400 uppercase tracking-wide mb-1 pt-2 border-t border-stone-100" }, "Supervisores (visitas de verifica\u00E7\u00E3o)"),
                    React.createElement("div", { className: "flex gap-4 text-sm mb-2" },
                        React.createElement("span", { className: "text-emerald-600 font-semibold" },
                            fSup.reduce((a, r) => a + r.visited, 0),
                            " visitados"),
                        fSup.reduce((a, r) => a + r.inProgress, 0) > 0 && (React.createElement("span", { className: "text-sky-600 font-semibold" },
                            fSup.reduce((a, r) => a + r.inProgress, 0),
                            " em curso"))),
                    React.createElement("div", { className: "flex flex-col gap-1" }, fSup.map((r) => {
                        const isOpen = adminExpandedSup === r.slug;
                        return (React.createElement("div", { key: r.slug, className: "border-b border-stone-100 last:border-0 pb-1 last:pb-0" },
                            React.createElement("button", { onClick: () => setAdminExpandedSup(isOpen ? null : r.slug), className: "w-full flex items-center justify-between text-xs text-stone-500 py-1" },
                                React.createElement("span", { className: "text-stone-700" }, r.name),
                                React.createElement("span", { className: "flex items-center gap-1.5" },
                                    r.visited,
                                    " visitados",
                                    r.inProgress > 0 ? ` · ${r.inProgress} em curso` : "",
                                    " · ",
                                    React.createElement(MtSupWeekBadge, { sup: r.name, clients: visitClients, tick: r.visited }),
                                    React.createElement(ChevronDown, { size: 14, className: `text-stone-400 transition-transform ${isOpen ? "rotate-180" : ""}` }))),
                            isOpen && (React.createElement("div", { className: "flex flex-wrap gap-2 pt-1 pb-2" },
                                React.createElement("button", { onClick: () => { setIsTestSession(false); setActiveSupervisor(r.name); setScreen("sup-dash"); }, className: "text-xs bg-emerald-600 text-white px-3 py-2 rounded-lg font-semibold active:bg-emerald-700" }, "Ver equipa"),
                                React.createElement("button", { onClick: () => { setAdminSupPickSlug(r.slug); setResetConfirmText(""); setResetResultMsg(null); setScreen("admin-sup-visits"); }, className: "text-xs bg-blue-900 text-white px-3 py-2 rounded-lg font-semibold active:bg-blue-950" }, "Ver visitas"),
                                React.createElement("button", { onClick: () => { setAdminSupPickSlug(r.slug); setScreen("admin-sup-orders"); }, className: "text-xs bg-cyan-700 text-white px-3 py-2 rounded-lg font-semibold active:bg-cyan-800" }, "Ver encomendas"),))));
                    }))))),
                React.createElement("div", { className: "border-t border-stone-200 pt-4 mt-2" },
                    React.createElement("button", { onClick: () => setScreen("admin-pins"), className: "w-full bg-white border border-stone-300 text-stone-700 rounded-lg py-2 text-sm font-semibold flex items-center justify-center gap-2 active:bg-stone-100" },
                        React.createElement(Users, { size: 14 }),
                        " PINs de acesso"),
                    React.createElement("button", { onClick: () => setScreen("admin-empresa"), className: "w-full mt-2 bg-white border border-stone-300 text-stone-700 rounded-lg py-2 text-sm font-semibold flex items-center justify-center gap-2 active:bg-stone-100" },
                        React.createElement(Download, { size: 14 }),
                        " Empresa e exportar dados")),
                React.createElement("div", { className: "border-t-2 border-rose-200 pt-4 mt-2" },
                    React.createElement("div", { className: "text-xs font-bold text-rose-500 uppercase tracking-wide mb-2" }, "Zona de Perigo"),
                    React.createElement("div", { className: "bg-rose-50 border border-rose-200 rounded-xl p-4" },
                        React.createElement("div", { className: "text-sm font-semibold text-rose-800 mb-1" }, "Apagar todo o hist\u00F3rico de visitas"),
                        React.createElement("div", { className: "text-xs text-rose-700 mb-3" }, "Apaga permanentemente todas as visitas registadas por vendedores, supervisores e administra\u00E7\u00E3o \u2014 para come\u00E7ar do zero antes do arranque oficial. Isto N\u00C3O apaga a lista de clientes/rotas nem os PINs de ningu\u00E9m. Esta a\u00E7\u00E3o n\u00E3o pode ser desfeita."),
                        resetResultMsg && (React.createElement("div", { className: `text-sm rounded-lg p-3 border mb-3 ${resetResultMsg.startsWith("Concluído") ? "bg-emerald-50 border-emerald-200 text-emerald-800" : "bg-rose-100 border-rose-300 text-rose-800"}` }, resetResultMsg)),
                        React.createElement("div", { className: "text-xs text-rose-700 mb-1" },
                            "Para confirmar, escreva ",
                            React.createElement("strong", null, "APAGAR"),
                            " abaixo:"),
                        React.createElement("input", { type: "text", value: resetConfirmText, onChange: (e) => setResetConfirmText(e.target.value), placeholder: "APAGAR", className: "w-full border border-rose-300 rounded-lg p-3 text-sm mb-3 bg-white" }),
                        React.createElement("button", { onClick: resetAllVisitData, disabled: resetConfirmText.trim().toUpperCase() !== "APAGAR" || resetInProgress, className: "w-full bg-rose-600 disabled:bg-stone-300 disabled:cursor-not-allowed text-white rounded-lg py-3 font-semibold active:bg-rose-700" }, resetInProgress ? "A apagar..." : "Apagar todo o histórico de visitas"))))));
    }
    if (screen === "admin-sup-visits") {
        if (!adminAuthed) {
            setScreen("admin-gate");
            return null;
        }
        const { rows, visited, loading } = adminSupReportData;
        const supName = Object.keys(roster).find((s) => slugify(s) === adminSupPickSlug) || adminSupPickSlug;
        const periodLabel = reportFromDate === reportToDate ? formatDatePT(reportFromDate) : `${formatDatePT(reportFromDate)} a ${formatDatePT(reportToDate)}`;
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement(BackHeader, { title: "Visitas do supervisor", subtitle: supName, onBack: () => setScreen("admin-panel") }),
            React.createElement("div", { className: "p-4 flex gap-2 items-end" },
                React.createElement("div", { className: "flex-1" },
                    React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "De"),
                    React.createElement("input", { type: "date", value: reportFromDate, max: reportToDate, onChange: (e) => setReportFromDate(e.target.value), className: "w-full border border-stone-300 rounded-lg p-2 text-sm bg-white" })),
                React.createElement("div", { className: "flex-1" },
                    React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "At\u00E9"),
                    React.createElement("input", { type: "date", value: reportToDate, min: reportFromDate, max: todayISO(), onChange: (e) => setReportToDate(e.target.value), className: "w-full border border-stone-300 rounded-lg p-2 text-sm bg-white" }))),
            React.createElement("div", { className: "px-4 mb-3" },
                React.createElement("div", { className: "bg-stone-900 rounded-2xl p-4 shadow-md text-white" },
                    React.createElement("div", { className: "text-stone-400 text-xs" }, periodLabel),
                    React.createElement("div", { className: "text-xl font-bold mt-0.5" }, supName),
                    React.createElement("div", { className: "grid grid-cols-3 gap-2 mt-3" },
                        React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                            React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Visitas"),
                            React.createElement("div", { className: "text-lg font-bold mt-1" }, visited)),
                        React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                            React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Tempo total"),
                            React.createElement("div", { className: "text-lg font-bold mt-1 text-amber-400" }, formatDurationMinutes(rows.reduce((a, r) => a + (r.durationMinutes || 0), 0)))),
                        React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                            React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Vendas (Kz)"),
                            React.createElement("div", { className: "text-lg font-bold mt-1 text-emerald-400" }, rows.reduce((a, r) => a + (r.orderTotal || 0), 0).toLocaleString("pt-PT")))),
                    (() => {
                        const marketBreakdown = buildMarketBreakdown(rows);
                        if (marketBreakdown.length === 0)
                            return null;
                        return (React.createElement("div", { className: "mt-3 pt-3 border-t border-stone-700" },
                            React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold mb-1" }, "Por mercado"),
                            marketBreakdown.map((m) => (React.createElement("div", { key: m.market, className: "flex items-center justify-between text-xs py-1" },
                                React.createElement("span", { className: "text-stone-200" }, m.market),
                                React.createElement("span", { className: "text-stone-400" },
                                    m.count,
                                    " visitas",
                                    m.hasDuration ? ` · ${formatDurationMinutes(m.totalMinutes)}` : ""))))));
                    })())),
            React.createElement("div", { className: "px-4 mb-3 flex gap-2" },
                React.createElement("button", { onClick: () => exportReportToExcel(rows, `visitas_supervisor_${adminSupPickSlug}`), disabled: rows.length === 0, className: "flex-1 bg-emerald-600 disabled:bg-stone-300 text-white rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-emerald-700" },
                    React.createElement(Download, { size: 16 }),
                    " Exportar Excel"),
                React.createElement("button", { onClick: () => openRouteMap({ kind: "sup_visits", slug: adminSupPickSlug, name: supName }, todayISO()), className: "flex-1 bg-white border-2 border-blue-900 text-blue-900 rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-blue-50" },
                    React.createElement(MapPin, { size: 16 }),
                    " Ver mapa da rota")),
            React.createElement("div", { className: "px-4 mb-3" },
                React.createElement("div", { className: "bg-rose-50 border border-rose-200 rounded-xl p-3" },
                    React.createElement("div", { className: "text-xs font-semibold text-rose-800 mb-1" }, "Zona de Perigo \u2014 apagar hist\u00F3rico deste supervisor"),
                    React.createElement("div", { className: "text-[11px] text-rose-700 mb-2" }, "Apaga permanentemente todas as visitas de verifica\u00E7\u00E3o deste supervisor (todos os per\u00EDodos, n\u00E3o s\u00F3 o intervalo selecionado). N\u00E3o afeta os PINs."),
                    resetResultMsg && (React.createElement("div", { className: `text-xs rounded-lg p-2 border mb-2 ${resetResultMsg.startsWith("Concluído") ? "bg-emerald-50 border-emerald-200 text-emerald-800" : "bg-rose-100 border-rose-300 text-rose-800"}` }, resetResultMsg)),
                    React.createElement("div", { className: "flex gap-2" },
                        React.createElement("input", { type: "text", value: resetConfirmText, onChange: (e) => setResetConfirmText(e.target.value), placeholder: "Escreva APAGAR", className: "flex-1 border border-rose-300 rounded-lg p-2 text-sm bg-white" }),
                        React.createElement("button", { onClick: resetSupHistory, disabled: resetConfirmText.trim().toUpperCase() !== "APAGAR" || resetInProgress, className: "bg-rose-600 disabled:bg-stone-300 disabled:cursor-not-allowed text-white rounded-lg px-4 text-sm font-semibold active:bg-rose-700" }, resetInProgress ? "..." : "Apagar")))),
            React.createElement("div", { className: "px-4 flex flex-col gap-2" },
                loading && React.createElement("div", { className: "text-center text-stone-400 text-sm py-6" }, "A carregar..."),
                !loading && rows.length === 0 && React.createElement("div", { className: "text-center text-stone-400 text-sm py-6" }, "Sem visitas de verifica\u00E7\u00E3o neste per\u00EDodo."),
                !loading && rows.map((r, i) => (React.createElement("div", { key: i, className: "bg-white border border-stone-200 rounded-lg p-3" },
                    React.createElement("div", { className: "flex items-center justify-between mb-1" },
                        React.createElement("div", { className: "font-medium text-sm text-stone-800" }, r.client),
                        React.createElement("span", { className: "inline-flex items-center gap-1 text-emerald-700 bg-emerald-50 border border-emerald-200 px-2 py-0.5 rounded text-xs font-semibold" }, "Visitado")),
                    React.createElement("div", { className: "text-xs text-stone-500" },
                        formatDatePT(r.date),
                        " ",
                        r.time && `· ${r.time}`,
                        " \u00B7 ",
                        r.market,
                        " \u00B7 ",
                        r.salesperson,
                        r.oldCode && ` · Primavera: ${r.oldCode}`,
                        r.clientId && ` · SAP: ${r.clientId}`,
                        r.durationMinutes != null && ` · ${r.durationMinutes} min`),
                    (r.order || r.payment) && (React.createElement("div", { className: "flex gap-3 text-[11px] mt-1" },
                        r.order && React.createElement("span", { className: r.order === "Sim" ? "text-emerald-600 font-medium" : "text-stone-400" },
                            "Pedido: ",
                            r.order),
                        r.payment && React.createElement("span", { className: r.payment === "Sim" ? "text-emerald-600 font-medium" : "text-stone-400" },
                            "Pagamento: ",
                            r.payment))),
                    r.orderItems && r.orderItems.length > 0 && (React.createElement("div", { className: "text-[11px] text-stone-600 mt-1" },
                        r.orderItems.map((it, i) => (React.createElement("span", { key: i },
                            i > 0 ? ", " : "",
                            it.product,
                            " x",
                            it.quantity,
                            " (",
                            it.valueKz.toLocaleString("pt-PT"),
                            " Kz)"))),
                        React.createElement("span", { className: "font-semibold text-stone-800" },
                            " \u00B7 Total: ",
                            (r.orderTotal || 0).toLocaleString("pt-PT"),
                            " Kz"),
                        r.contactPhone && React.createElement("span", { className: "text-sky-600" },
                            " \u00B7 \uD83D\uDCDE ",
                            r.contactPhone))),
                    r.notes && React.createElement("div", { className: "text-xs text-stone-600 mt-1" }, r.notes),
                    r.gpsSkipped && React.createElement("div", { className: "text-[11px] text-amber-600 font-semibold mt-1" }, "\u26A0 Sem localiza\u00E7\u00E3o (zona sem sinal)"),
                    React.createElement("div", { className: "flex gap-3 mt-1" },
                        r.gps && React.createElement("a", { href: mapsUrl(r.gps), target: "_blank", rel: "noreferrer", className: "text-[11px] text-blue-600" }, "Ver no Google Maps"),
                        React.createElement("button", { onClick: () => openRouteMap({ kind: "sup_visits", slug: adminSupPickSlug, name: supName }, r.date), className: "text-[11px] text-blue-600 underline" }, "Ver mapa do dia"))))))));
    }
    if (screen === "admin-rep-visits") {
        if (!adminAuthed) {
            setScreen("admin-gate");
            return null;
        }
        const { rows, visited, skipped, loading } = adminRepReportData;
        const repName = ((_a = Object.values(roster).flat().find((r) => r.slug === adminRepPickSlug)) === null || _a === void 0 ? void 0 : _a.name) || adminRepPickSlug;
        const periodLabel = reportFromDate === reportToDate ? formatDatePT(reportFromDate) : `${formatDatePT(reportFromDate)} a ${formatDatePT(reportToDate)}`;
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement(BackHeader, { title: "Visitas do vendedor", subtitle: repName, onBack: () => setScreen("admin-panel") }),
            React.createElement("div", { className: "p-4 flex gap-2 items-end" },
                React.createElement("div", { className: "flex-1" },
                    React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "De"),
                    React.createElement("input", { type: "date", value: reportFromDate, max: reportToDate, onChange: (e) => setReportFromDate(e.target.value), className: "w-full border border-stone-300 rounded-lg p-2 text-sm bg-white" })),
                React.createElement("div", { className: "flex-1" },
                    React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "At\u00E9"),
                    React.createElement("input", { type: "date", value: reportToDate, min: reportFromDate, max: todayISO(), onChange: (e) => setReportToDate(e.target.value), className: "w-full border border-stone-300 rounded-lg p-2 text-sm bg-white" }))),
            React.createElement("div", { className: "px-4 mb-3" },
                React.createElement("div", { className: "bg-stone-900 rounded-2xl p-4 shadow-md text-white" },
                    React.createElement("div", { className: "text-stone-400 text-xs" }, periodLabel),
                    React.createElement("div", { className: "text-xl font-bold mt-0.5" }, repName),
                    React.createElement("div", { className: "grid grid-cols-2 gap-2 mt-3" },
                        React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                            React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Visitados"),
                            React.createElement("div", { className: "text-lg font-bold mt-1" }, visited)),
                        React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                            React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "N\u00E3o visitados"),
                            React.createElement("div", { className: "text-lg font-bold mt-1 text-rose-400" }, skipped)),
                        React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                            React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Tempo total"),
                            React.createElement("div", { className: "text-lg font-bold mt-1 text-amber-400" }, formatDurationMinutes(rows.reduce((a, r) => a + (r.durationMinutes || 0), 0)))),
                        React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                            React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Vendas (Kz)"),
                            React.createElement("div", { className: "text-lg font-bold mt-1 text-emerald-400" }, rows.reduce((a, r) => a + (r.orderTotal || 0), 0).toLocaleString("pt-PT")))),
                    (() => {
                        const marketBreakdown = buildMarketBreakdown(rows);
                        if (marketBreakdown.length === 0)
                            return null;
                        return (React.createElement("div", { className: "mt-3 pt-3 border-t border-stone-700" },
                            React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold mb-1" }, "Por mercado"),
                            marketBreakdown.map((m) => (React.createElement("div", { key: m.market, className: "flex items-center justify-between text-xs py-1" },
                                React.createElement("span", { className: "text-stone-200" }, m.market),
                                React.createElement("span", { className: "text-stone-400" },
                                    m.count,
                                    " visitas",
                                    m.hasDuration ? ` · ${formatDurationMinutes(m.totalMinutes)}` : ""))))));
                    })())),
            React.createElement("div", { className: "px-4 grid grid-cols-3 gap-2 mb-2" },
                React.createElement("div", { className: "bg-white border border-stone-200 rounded-lg p-3 text-center" },
                    React.createElement("div", { className: "text-xl font-bold text-emerald-600" }, visited),
                    React.createElement("div", { className: "text-[11px] text-stone-500" }, "Visitados")),
                React.createElement("div", { className: "bg-white border border-stone-200 rounded-lg p-3 text-center" },
                    React.createElement("div", { className: "text-xl font-bold text-rose-500" }, skipped),
                    React.createElement("div", { className: "text-[11px] text-stone-500" }, "N\u00E3o visitados")),
                React.createElement("div", { className: "bg-white border border-stone-200 rounded-lg p-3 text-center" },
                    React.createElement("div", { className: "text-xl font-bold text-stone-700" }, rows.length),
                    React.createElement("div", { className: "text-[11px] text-stone-500" }, "Total registos"))),
            React.createElement("div", { className: "px-4 mb-3 flex gap-2" },
                React.createElement("button", { onClick: () => exportReportToExcel(rows, `visitas_vendedor_${adminRepPickSlug}`), disabled: rows.length === 0, className: "flex-1 bg-emerald-600 disabled:bg-stone-300 text-white rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-emerald-700" },
                    React.createElement(Download, { size: 16 }),
                    " Exportar Excel"),
                React.createElement("button", { onClick: () => openRouteMap({ kind: "visits", slug: adminRepPickSlug, name: repName }, todayISO()), className: "flex-1 bg-white border-2 border-blue-900 text-blue-900 rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-blue-50" },
                    React.createElement(MapPin, { size: 16 }),
                    " Ver mapa da rota")),
            React.createElement("div", { className: "px-4 mb-3" },
                React.createElement("div", { className: "bg-rose-50 border border-rose-200 rounded-xl p-3" },
                    React.createElement("div", { className: "text-xs font-semibold text-rose-800 mb-1" }, "Zona de Perigo \u2014 apagar hist\u00F3rico deste vendedor"),
                    React.createElement("div", { className: "text-[11px] text-rose-700 mb-2" }, "Apaga permanentemente todas as visitas deste vendedor (todos os per\u00EDodos, n\u00E3o s\u00F3 o intervalo selecionado). N\u00E3o afeta o PIN."),
                    resetResultMsg && (React.createElement("div", { className: `text-xs rounded-lg p-2 border mb-2 ${resetResultMsg.startsWith("Concluído") ? "bg-emerald-50 border-emerald-200 text-emerald-800" : "bg-rose-100 border-rose-300 text-rose-800"}` }, resetResultMsg)),
                    React.createElement("div", { className: "flex gap-2" },
                        React.createElement("input", { type: "text", value: resetConfirmText, onChange: (e) => setResetConfirmText(e.target.value), placeholder: "Escreva APAGAR", className: "flex-1 border border-rose-300 rounded-lg p-2 text-sm bg-white" }),
                        React.createElement("button", { onClick: resetRepHistory, disabled: resetConfirmText.trim().toUpperCase() !== "APAGAR" || resetInProgress, className: "bg-rose-600 disabled:bg-stone-300 disabled:cursor-not-allowed text-white rounded-lg px-4 text-sm font-semibold active:bg-rose-700" }, resetInProgress ? "..." : "Apagar")))),
            React.createElement("div", { className: "px-4 flex flex-col gap-2" },
                loading && React.createElement("div", { className: "text-center text-stone-400 text-sm py-6" }, "A carregar..."),
                !loading && rows.length === 0 && React.createElement("div", { className: "text-center text-stone-400 text-sm py-6" }, "Sem registos neste per\u00EDodo."),
                !loading && rows.map((r, i) => (React.createElement("div", { key: i, className: "bg-white border border-stone-200 rounded-lg p-3" },
                    React.createElement("div", { className: "flex items-center justify-between mb-1" },
                        React.createElement("div", { className: "font-medium text-sm text-stone-800" }, r.client),
                        React.createElement(StatusChip, { status: r.status })),
                    React.createElement("div", { className: "text-xs text-stone-500" },
                        formatDatePT(r.date),
                        " ",
                        r.time && `· ${r.time}`,
                        " \u00B7 ",
                        r.market,
                        r.oldCode && ` · Primavera: ${r.oldCode}`,
                        r.clientId && ` · SAP: ${r.clientId}`,
                        r.durationMinutes != null && ` · ${r.durationMinutes} min`),
                    (r.order || r.payment) && (React.createElement("div", { className: "flex gap-3 text-[11px] mt-1" },
                        r.order && React.createElement("span", { className: r.order === "Sim" ? "text-emerald-600 font-medium" : "text-stone-400" },
                            "Pedido: ",
                            r.order),
                        r.payment && React.createElement("span", { className: r.payment === "Sim" ? "text-emerald-600 font-medium" : "text-stone-400" },
                            "Pagamento: ",
                            r.payment))),
                    r.orderItems && r.orderItems.length > 0 && (React.createElement("div", { className: "text-[11px] text-stone-600 mt-1" },
                        r.orderItems.map((it, i) => (React.createElement("span", { key: i },
                            i > 0 ? ", " : "",
                            it.product,
                            " x",
                            it.quantity,
                            " (",
                            it.valueKz.toLocaleString("pt-PT"),
                            " Kz)"))),
                        React.createElement("span", { className: "font-semibold text-stone-800" },
                            " \u00B7 Total: ",
                            (r.orderTotal || 0).toLocaleString("pt-PT"),
                            " Kz"),
                        r.contactPhone && React.createElement("span", { className: "text-sky-600" },
                            " \u00B7 \uD83D\uDCDE ",
                            r.contactPhone))),
                    r.reason && React.createElement("div", { className: "text-xs text-rose-500 mt-1" },
                        "Motivo: ",
                        r.reason),
                    r.notes && React.createElement("div", { className: "text-xs text-stone-600 mt-1" }, r.notes),
                    r.gpsSkipped && React.createElement("div", { className: "text-[11px] text-amber-600 font-semibold mt-1" }, "\u26A0 Sem localiza\u00E7\u00E3o (zona sem sinal)"),
                    r.gps && (React.createElement("div", { className: "flex gap-3 mt-1" },
                        React.createElement("a", { href: mapsUrl(r.gps), target: "_blank", rel: "noreferrer", className: "text-[11px] text-blue-600" }, "Ver no Google Maps"),
                        React.createElement("button", { onClick: () => openRouteMap({ kind: "visits", slug: adminRepPickSlug, name: repName }, r.date), className: "text-[11px] text-blue-600 underline" }, "Ver mapa do dia")))))))));
    }
    if (screen === "admin-rep-orders" || screen === "admin-sup-orders") {
        if (!adminAuthed) {
            setScreen("admin-gate");
            return null;
        }
        const isRep = screen === "admin-rep-orders";
        const personName = isRep
            ? (((_b = Object.values(roster).flat().find((r) => r.slug === adminRepPickSlug)) === null || _b === void 0 ? void 0 : _b.name) || adminRepPickSlug)
            : (Object.keys(roster).find((sup) => slugify(sup) === adminSupPickSlug) || adminSupPickSlug);
        const { history, loading } = adminPersonOrdersData;
        const periodLabel = reportFromDate === reportToDate ? formatDatePT(reportFromDate) : `${formatDatePT(reportFromDate)} a ${formatDatePT(reportToDate)}`;
        const totalKz = history.reduce((a, r) => a + (r.orderTotal || 0), 0);
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement(BackHeader, { title: isRep ? "Encomendas do vendedor" : "Encomendas do supervisor", subtitle: personName, onBack: () => setScreen("admin-panel") }),
            React.createElement("div", { className: "p-4 flex gap-2 items-end" },
                React.createElement("div", { className: "flex-1 min-w-0" },
                    React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "De"),
                    React.createElement("input", { type: "date", value: reportFromDate, max: reportToDate, onChange: (e) => setReportFromDate(e.target.value), className: "w-full min-w-0 border border-stone-300 rounded-lg p-2 text-sm bg-white" })),
                React.createElement("div", { className: "flex-1 min-w-0" },
                    React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "At\u00E9"),
                    React.createElement("input", { type: "date", value: reportToDate, min: reportFromDate, max: todayISO(), onChange: (e) => setReportToDate(e.target.value), className: "w-full min-w-0 border border-stone-300 rounded-lg p-2 text-sm bg-white" }))),
            React.createElement("div", { className: "px-4 mb-3" },
                React.createElement("div", { className: "bg-stone-900 rounded-2xl p-4 shadow-md text-white" },
                    React.createElement("div", { className: "text-stone-400 text-xs" }, periodLabel),
                    React.createElement("div", { className: "text-xl font-bold mt-0.5" }, personName),
                    React.createElement("div", { className: "grid grid-cols-2 gap-2 mt-3" },
                        React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                            React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Encomendas"),
                            React.createElement("div", { className: "text-lg font-bold mt-1" }, history.length)),
                        React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                            React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Total (Kz)"),
                            React.createElement("div", { className: "text-lg font-bold mt-1 text-emerald-400" }, totalKz.toLocaleString("pt-PT")))))),
            React.createElement("div", { className: "px-4 mb-3" },
                React.createElement("button", { onClick: () => exportOrdersHistoryToExcel(history, `encomendas_${isRep ? "vendedor" : "supervisor"}_${adminRepPickSlug || adminSupPickSlug}`), disabled: history.length === 0, className: "w-full bg-emerald-600 disabled:bg-stone-300 text-white rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-emerald-700" },
                    React.createElement(Download, { size: 16 }),
                    " Exportar para Excel")),
            loading ? (React.createElement("div", { className: "text-center text-stone-400 text-sm py-10" }, "A carregar...")) : history.length === 0 ? (React.createElement("div", { className: "mx-4 bg-white rounded-xl border border-stone-200 shadow-sm text-center text-stone-400 text-sm py-8" }, "Sem encomendas neste per\u00EDodo.")) : (React.createElement("div", { className: "px-4 flex flex-col gap-2" }, history.map((r, i) => (React.createElement("div", { key: i, className: "bg-stone-900 rounded-2xl p-4 shadow-md text-white" },
                React.createElement("div", { className: "flex items-center justify-between gap-2" },
                    React.createElement("div", { className: "min-w-0" },
                        React.createElement("div", { className: "text-stone-400 text-[11px]" }, formatDatePT(r.date) + (r.orderTimestamp ? " · " + formatTimeLocal(r.orderTimestamp) : "")),
                        React.createElement("div", { className: "text-base font-bold truncate" }, r.client)),
                    React.createElement("span", { className: `text-[10px] font-bold px-2 py-1 rounded-full shrink-0 ${r.source === "whatsapp" ? "bg-emerald-500 text-white" : "bg-blue-600 text-white"}` }, r.source === "whatsapp" ? "Sem visita" : "Visita")),
                React.createElement("div", { className: "text-[11px] text-stone-400 mt-1" },
                    r.market,
                    r.oldCode ? ` · Primavera: ${r.oldCode}` : "",
                    r.clientId ? ` · SAP: ${r.clientId}` : ""),
                r.contactPhone && React.createElement("div", { className: "text-[11px] text-sky-400 mt-0.5" },
                    "\uD83D\uDCDE ",
                    r.contactPhone),
                React.createElement("div", { className: "mt-3 flex flex-col gap-1" }, (r.orderItems || []).map((it, j) => (React.createElement("div", { key: j, className: "flex items-start justify-between gap-2 text-xs bg-stone-800 rounded-lg px-2.5 py-1.5" },
                    React.createElement("span", { className: "min-w-0" },
                        it.product,
                        " \u00D7 ",
                        it.quantity),
                    React.createElement("span", { className: "text-stone-300 shrink-0" },
                        it.valueKz.toLocaleString("pt-PT"),
                        " Kz"))))),
                React.createElement("div", { className: "mt-3 pt-3 border-t border-stone-700 flex items-center justify-between" },
                    React.createElement("span", { className: "text-xs text-stone-400 font-semibold uppercase tracking-wide" }, "Total"),
                    React.createElement("span", { className: "text-lg font-bold text-amber-400" },
                        r.orderTotal.toLocaleString("pt-PT"),
                        " Kz")),
                React.createElement("button", { onClick: () => exportOrderAsPDF({ date: r.date, orderItems: r.orderItems, orderTotal: r.orderTotal, contactPhone: r.contactPhone, orderTimestamp: r.orderTimestamp, orderNumber: r.orderNumber }, { name: r.client, oldCode: r.oldCode, id: r.clientId, market: r.market }, personName, isRep ? "Vendedor" : "Supervisor", productCatalog), className: "w-full mt-3 bg-stone-800 text-white rounded-lg py-2 text-xs font-semibold flex items-center justify-center gap-2 active:bg-stone-700" },
                    React.createElement(Download, { size: 13 }),
                    " Baixar PDF"))))))));
    }
    if (screen === "admin-reports") {
        if (!adminAuthed && !ownerAuthed) {
            setScreen("admin-gate");
            return null;
        }
        const REPORT_TABS = [
            { id: "geral", label: "Relatório Geral" },
            { id: "vendas", label: "Vendas da Empresa" },
            { id: "dividas", label: "Dívidas de Clientes" },
            { id: "cumprimento", label: "Cumprimento" },
            { id: "metavs", label: "\uD83C\uDFAF Meta vs Encomendas" },
            { id: "rotas", label: "\uD83D\uDDFA\uFE0F Rotas da Equipa" },
            { id: "atraso", label: "Clientes em Atraso" },
            { id: "encomendas", label: "Todas as Encomendas" },
            { id: "foco", label: "⭐ Produtos Foco" },
        ];
        const renderGeral = () => {
            const { perPerson, allRows, perTeam, totalSalesKz, loading } = adminAllVisitsData;
            const periodLabel = reportFromDate === reportToDate ? formatDatePT(reportFromDate) : `${formatDatePT(reportFromDate)} a ${formatDatePT(reportToDate)}`;
            const totalVisited = perPerson.reduce((a, p) => a + p.visited, 0);
            const totalSkipped = perPerson.reduce((a, p) => a + p.skipped, 0);
            return (React.createElement(React.Fragment, null,
                React.createElement("div", { className: "p-4 flex gap-2 items-end" },
                    React.createElement("div", { className: "flex-1" },
                        React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "De"),
                        React.createElement("input", { type: "date", value: reportFromDate, max: reportToDate, onChange: (e) => setReportFromDate(e.target.value), className: "w-full border border-stone-300 rounded-lg p-2 text-sm bg-white" })),
                    React.createElement("div", { className: "flex-1" },
                        React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "At\u00E9"),
                        React.createElement("input", { type: "date", value: reportToDate, min: reportFromDate, max: todayISO(), onChange: (e) => setReportToDate(e.target.value), className: "w-full border border-stone-300 rounded-lg p-2 text-sm bg-white" }))),
                React.createElement("div", { className: "px-4 mb-3" },
                    React.createElement("div", { className: "bg-stone-900 rounded-2xl p-4 shadow-md text-white" },
                        React.createElement("div", { className: "text-stone-400 text-xs" }, periodLabel),
                        React.createElement("div", { className: "text-xl font-bold mt-0.5" }, "Toda a equipa"),
                        React.createElement("div", { className: "grid grid-cols-2 gap-2 mt-3" },
                            React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                                React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Visitados"),
                                React.createElement("div", { className: "text-lg font-bold mt-1" }, totalVisited)),
                            React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                                React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "N\u00E3o visitados"),
                                React.createElement("div", { className: "text-lg font-bold mt-1 text-rose-400" }, totalSkipped)),
                            React.createElement("div", { className: "bg-stone-800 rounded-xl p-3 col-span-2" },
                                React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Vendas totais (Kz)"),
                                React.createElement("div", { className: "text-xl font-bold mt-1 text-emerald-400" }, totalSalesKz.toLocaleString("pt-PT")))))),
                perTeam.length > 0 && (React.createElement("div", { className: "px-4 mb-3" },
                    React.createElement("div", { className: "text-xs font-bold text-stone-400 uppercase tracking-wide mb-2" }, "Vendas por equipa"),
                    React.createElement("div", { className: "flex flex-col gap-2" }, perTeam.map((t) => (React.createElement("div", { key: t.supervisor, className: "bg-white border border-stone-200 rounded-lg overflow-hidden" },
                        React.createElement("div", { className: "p-3 flex items-center justify-between bg-stone-50" },
                            React.createElement("div", null,
                                React.createElement("div", { className: "font-semibold text-sm text-stone-800" }, t.supervisor),
                                React.createElement("div", { className: "text-[11px] text-stone-500" },
                                    t.visited,
                                    " visitados \u00B7 ",
                                    t.skipped,
                                    " n\u00E3o visitados")),
                            React.createElement("div", { className: "text-sm font-bold text-emerald-600" },
                                t.salesKz.toLocaleString("pt-PT"),
                                " Kz")),
                        t.members.map((m, i) => (React.createElement("div", { key: i, className: "flex items-center justify-between px-3 py-2 pl-6 border-t border-stone-100" },
                            React.createElement("div", { className: "min-w-0" },
                                React.createElement("div", { className: "text-xs text-stone-700 truncate" }, m.name),
                                React.createElement("div", { className: "text-[10px] text-stone-400" },
                                    m.role,
                                    " \u00B7 ",
                                    m.visited,
                                    " visitados \u00B7 ",
                                    m.skipped,
                                    " n\u00E3o visitados")),
                            React.createElement("div", { className: "text-xs font-semibold text-stone-600 shrink-0" },
                                m.salesKz.toLocaleString("pt-PT"),
                                " Kz")))))))))),
                React.createElement("div", { className: "px-4 grid grid-cols-3 gap-2 mb-2" },
                    React.createElement("div", { className: "bg-white border border-stone-200 rounded-lg p-3 text-center" },
                        React.createElement("div", { className: "text-xl font-bold text-emerald-600" }, totalVisited),
                        React.createElement("div", { className: "text-[11px] text-stone-500" }, "Visitados")),
                    React.createElement("div", { className: "bg-white border border-stone-200 rounded-lg p-3 text-center" },
                        React.createElement("div", { className: "text-xl font-bold text-rose-500" }, totalSkipped),
                        React.createElement("div", { className: "text-[11px] text-stone-500" }, "N\u00E3o visitados")),
                    React.createElement("div", { className: "bg-white border border-stone-200 rounded-lg p-3 text-center" },
                        React.createElement("div", { className: "text-xl font-bold text-stone-700" }, allRows.length),
                        React.createElement("div", { className: "text-[11px] text-stone-500" }, "Total registos"))),
                React.createElement("div", { className: "px-4 mb-3" },
                    React.createElement("button", { onClick: () => exportCombinedReportToExcel(allRows, "relatorio_geral"), disabled: allRows.length === 0, className: "w-full bg-emerald-600 disabled:bg-stone-300 text-white rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-emerald-700" },
                        React.createElement(Download, { size: 16 }),
                        " Exportar tudo para Excel (",
                        periodLabel,
                        ")")),
                loading && React.createElement("div", { className: "px-4 text-center text-stone-400 text-sm py-6" }, "A carregar..."),
                !loading && perPerson.every((p) => p.rows.length === 0) && (React.createElement("div", { className: "px-4 text-center text-stone-400 text-sm py-6" }, "Sem registos neste per\u00EDodo."))));
        };
        const renderAtraso = () => {
            const { overdue: overdueAll, loading } = adminOverdueData;
            const chOfId = {}; visitClients.forEach((c) => { chOfId[c.id] = lgTabOf(c.routeChannel); });
            const ovCount = (k) => k === "all" ? overdueAll.length : overdueAll.filter((o) => (chOfId[o.clientId] || "informal") === k).length;
            const OV_CHANS = [["all", "Todos"], ["informal", MT_GRP_LABEL.informal], ["prov", MT_GRP_LABEL.prov], ["cashvan", MT_GRP_LABEL.cashvan]].filter(([k]) => k === "all" || visitClients.some((c) => lgTabOf(c.routeChannel) === k));
            const ch = OV_CHANS.some(([k]) => k === adminChan) ? adminChan : "all";
            const overdue = ch === "all" ? overdueAll : overdueAll.filter((o) => (chOfId[o.clientId] || "informal") === ch);
            const chClients = ch === "all" ? visitClients : visitClients.filter((c) => lgTabOf(c.routeChannel) === ch);
            const ovMf = overdue.some((o) => o.market === overdueMarketFilter) ? overdueMarketFilter : "";
            return (React.createElement("div", { className: "p-4" },
                React.createElement("div", { className: "flex gap-1.5 overflow-x-auto -mx-4 px-4 pb-1 mb-3" }, OV_CHANS.map(([k, l]) => React.createElement("button", { key: k, onClick: () => { setAdminChan(k); setOverdueMarketFilter(""); }, className: `shrink-0 text-xs font-semibold px-3 py-1.5 rounded-full border ${ch === k ? "bg-blue-900 text-white border-blue-900" : "bg-white text-stone-600 border-stone-300"}` }, l + (loading ? "" : " \u00B7 " + ovCount(k))))),
                !loading && (React.createElement("div", { className: "bg-amber-50 border border-amber-200 rounded-lg p-3 mb-3 flex items-center justify-between" },
                    React.createElement("span", { className: "text-sm font-semibold text-amber-800" }, "Clientes em atraso"),
                    React.createElement("span", { className: "text-xl font-bold text-amber-700" }, overdue.length))),
                !loading && React.createElement(MtCoverageSummary, { clients: chClients, overdue }),
                React.createElement(MtSupCoverage, { key: ch, clients: chClients, skip: mgrSlugs }),
                React.createElement("p", { className: "text-xs text-stone-500 mb-3" }, "Vendedores com ciclo semanal: limite de 7 dias sem visita. Vendedores com ciclo de 2 semanas: limite de 14 dias. Baseado nas visitas registadas nos \u00FAltimos 30 dias."),
                React.createElement("button", { onClick: () => exportOverdueToExcel(overdue), disabled: overdue.length === 0, className: "w-full bg-emerald-600 disabled:bg-stone-300 text-white rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-emerald-700 mb-3" },
                    React.createElement(Download, { size: 16 }),
                    " Exportar para Excel"),
                React.createElement("div", { className: "flex gap-2 mb-3" },
                    React.createElement("select", { value: ovMf, onChange: (e) => setOverdueMarketFilter(e.target.value), className: "flex-1 min-w-0 border border-stone-300 rounded-lg p-2 text-sm bg-white" },
                        React.createElement("option", { value: "" }, "Todos os mercados"),
                        [...new Set(overdue.map((o) => o.market).filter(Boolean))].sort().map((m) => (React.createElement("option", { key: m, value: m }, m)))),
                    React.createElement("input", { type: "text", value: overdueSearch, onChange: (e) => setOverdueSearch(e.target.value), placeholder: "Procurar cliente ou c\u00F3digo...", className: "flex-1 min-w-0 border border-stone-300 rounded-lg p-2 text-sm bg-white" })),
                loading && React.createElement("div", { className: "text-center text-stone-400 text-sm py-6" }, "A carregar..."),
                !loading && overdue.length === 0 && (React.createElement("div", { className: "text-center text-emerald-600 text-sm py-6 bg-emerald-50 rounded-lg border border-emerald-200" }, "Nenhum cliente em atraso \u2014 todos dentro do ciclo esperado.")),
                React.createElement("div", { className: "flex flex-col gap-4" }, !loading && (() => {
                    const q = overdueSearch.trim().toLowerCase();
                    const filtered = overdue
                        .filter((o) => !ovMf || o.market === ovMf)
                        .filter((o) => !q || o.client.toLowerCase().includes(q) || String(o.oldCode || "").toLowerCase().includes(q) || String(o.clientId || "").includes(q));
                    if (overdue.length > 0 && filtered.length === 0) {
                        return React.createElement("div", { className: "text-center text-stone-400 text-sm py-6" }, "Nenhum cliente corresponde ao filtro.");
                    }
                    const byMarket = {};
                    filtered.forEach((o) => {
                        const market = o.market || "Sem mercado";
                        if (!byMarket[market])
                            byMarket[market] = [];
                        byMarket[market].push(o);
                    });
                    const marketNames = Object.keys(byMarket).sort();
                    return marketNames.map((market) => (React.createElement("div", { key: market },
                        React.createElement("div", { className: "text-xs font-bold text-stone-500 uppercase tracking-wide mb-2" },
                            market,
                            " (",
                            byMarket[market].length,
                            ")"),
                        React.createElement("div", { className: "flex flex-col gap-2" }, byMarket[market].map((o) => (React.createElement("div", { key: o.clientId, className: "bg-white border border-amber-200 rounded-lg p-3" },
                            React.createElement("div", { className: "flex items-center justify-between mb-1" },
                                React.createElement("div", { className: "font-medium text-sm text-stone-800" }, o.client),
                                React.createElement("span", { className: "text-xs font-bold text-amber-700 bg-amber-50 border border-amber-200 px-2 py-0.5 rounded" }, o.daysSince != null ? `${o.daysSince} dias` : "30+ dias")),
                            (o.oldCode || o.clientId) && React.createElement("div", { className: "text-[11px] text-stone-400" },
                                o.oldCode && `Primavera: ${o.oldCode}`,
                                o.oldCode && o.clientId ? " · " : "",
                                o.clientId && `SAP: ${o.clientId}`),
                            React.createElement("div", { className: "text-xs text-stone-500" },
                                o.salesperson,
                                " \u00B7 ",
                                o.supervisor),
                            React.createElement("div", { className: "text-[11px] text-stone-400 mt-1" },
                                "\u00DAltima visita: ",
                                o.lastDate ? formatDatePT(o.lastDate) : "Sem registo nos últimos 30 dias",
                                " \u00B7 Limite esperado: ",
                                o.threshold,
                                " dias"))))))));
                })())));
        };
        const renderEncomendas = () => {
            const { history, pendingFill, loading } = adminAllOrdersData;
            const periodLabel = reportFromDate === reportToDate ? formatDatePT(reportFromDate) : `${formatDatePT(reportFromDate)} a ${formatDatePT(reportToDate)}`;
            const totalKz = history.reduce((a, r) => a + (r.orderTotal || 0), 0);
            return (React.createElement(React.Fragment, null,
                React.createElement("div", { className: "p-4 flex gap-2 items-end" },
                    React.createElement("div", { className: "flex-1 min-w-0" },
                        React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "De"),
                        React.createElement("input", { type: "date", value: reportFromDate, max: reportToDate, onChange: (e) => setReportFromDate(e.target.value), className: "w-full min-w-0 border border-stone-300 rounded-lg p-2 text-sm bg-white" })),
                    React.createElement("div", { className: "flex-1 min-w-0" },
                        React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "At\u00E9"),
                        React.createElement("input", { type: "date", value: reportToDate, min: reportFromDate, max: todayISO(), onChange: (e) => setReportToDate(e.target.value), className: "w-full min-w-0 border border-stone-300 rounded-lg p-2 text-sm bg-white" }))),
                React.createElement("div", { className: "px-4 mb-3" },
                    React.createElement("div", { className: "bg-stone-900 rounded-2xl p-4 shadow-md text-white" },
                        React.createElement("div", { className: "text-stone-400 text-xs" }, periodLabel),
                        React.createElement("div", { className: "text-xl font-bold mt-0.5" }, "Todas as Encomendas"),
                        React.createElement("div", { className: "grid grid-cols-3 gap-2 mt-3" },
                            React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                                React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Encomendas"),
                                React.createElement("div", { className: "text-lg font-bold mt-1" }, history.length)),
                            React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                                React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Total (Kz)"),
                                React.createElement("div", { className: "text-lg font-bold mt-1 text-emerald-400" }, totalKz.toLocaleString("pt-PT"))),
                            React.createElement("div", { className: "bg-stone-800 rounded-xl p-3" },
                                React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Por preencher"),
                                React.createElement("div", { className: "text-lg font-bold mt-1 text-amber-400" }, pendingFill.length))))),
                React.createElement("div", { className: "px-4 mb-3 flex gap-2" },
                    React.createElement("button", { onClick: () => setEncomendasView("historico"), className: `flex-1 rounded-lg py-2.5 text-xs font-bold border ${encomendasView === "historico" ? "bg-blue-900 border-blue-900 text-white" : "bg-white border-stone-300 text-stone-500"}` },
                        "Hist\u00F3rico (",
                        history.length,
                        ")"),
                    React.createElement("button", { onClick: () => setEncomendasView("pendente"), className: `flex-1 rounded-lg py-2.5 text-xs font-bold border ${encomendasView === "pendente" ? "bg-amber-600 border-amber-600 text-white" : "bg-white border-stone-300 text-stone-500"}` },
                        "Por preencher (",
                        pendingFill.length,
                        ")"),
                    React.createElement("button", { onClick: () => setEncomendasView("produtos"), className: `flex-1 rounded-lg py-2.5 text-xs font-bold border ${encomendasView === "produtos" ? "bg-emerald-600 border-emerald-600 text-white" : "bg-white border-stone-300 text-stone-500"}` }, "Mais encomendados")),
                encomendasView === "produtos" && (loading ? React.createElement("div", { className: "text-center text-stone-400 text-sm py-10" }, "A carregar...") : React.createElement(MtTopOrdered, { history, clients: clientsForLookup, chan: adminChan, setChan: setAdminChan })),
                encomendasView === "pendente" && (React.createElement("div", { className: "px-4 mb-3" }, loading ? (React.createElement("div", { className: "text-center text-stone-400 text-sm py-10" }, "A carregar...")) : pendingFill.length === 0 ? (React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 shadow-sm text-center text-stone-400 text-sm py-8" }, "Nada por preencher neste per\u00EDodo.")) : (React.createElement("div", { className: "flex flex-col gap-2" }, pendingFill.map((r, i) => (React.createElement("div", { key: i, className: "rounded-lg p-3 border bg-amber-50 border-amber-200" },
                        React.createElement("div", { className: "flex items-center justify-between gap-2" },
                            React.createElement("div", { className: "font-medium text-stone-800 text-sm truncate min-w-0" }, r.client),
                            React.createElement("span", { className: "text-[10px] text-stone-500 font-semibold shrink-0" }, formatDatePT(r.date))),
                        React.createElement("div", { className: "text-[11px] text-stone-500" },
                            r.market,
                            r.oldCode ? ` \u00B7 ${r.oldCode}` : ""),
                        React.createElement("div", { className: "text-[11px] text-amber-700 font-semibold mt-0.5" },
                            r.performedBy,
                            r.role ? ` (${r.role})` : "",
                            " disse que ia haver encomenda mas nunca a preencheu")))))))),
                encomendasView === "historico" && React.createElement(React.Fragment, null,
                React.createElement("div", { className: "px-4 mb-3" },
                    React.createElement("button", { onClick: () => exportOrdersHistoryToExcel(history, "todas_encomendas"), disabled: history.length === 0, className: "w-full bg-emerald-600 disabled:bg-stone-300 text-white rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-emerald-700" },
                        React.createElement(Download, { size: 16 }),
                        " Exportar para Excel")),
                loading ? (React.createElement("div", { className: "text-center text-stone-400 text-sm py-10" }, "A carregar...")) : history.length === 0 ? (React.createElement("div", { className: "mx-4 bg-white rounded-xl border border-stone-200 shadow-sm text-center text-stone-400 text-sm py-8" }, "Sem encomendas neste per\u00EDodo.")) : (React.createElement("div", { className: "px-4 flex flex-col gap-2" }, history.map((r, i) => (React.createElement("div", { key: i, className: "bg-stone-900 rounded-2xl p-4 shadow-md text-white" },
                    React.createElement("div", { className: "flex items-center justify-between gap-2" },
                        React.createElement("div", { className: "min-w-0" },
                            React.createElement("div", { className: "text-stone-400 text-[11px]" }, formatDatePT(r.date) + (r.orderTimestamp ? " · " + formatTimeLocal(r.orderTimestamp) : "")),
                            React.createElement("div", { className: "text-base font-bold truncate" }, r.client)),
                        React.createElement("span", { className: `text-[10px] font-bold px-2 py-1 rounded-full shrink-0 ${r.source === "whatsapp" ? "bg-emerald-500 text-white" : "bg-blue-600 text-white"}` }, r.source === "whatsapp" ? "Sem visita" : "Visita")),
                    React.createElement("div", { className: "text-[11px] text-stone-400 mt-1" },
                        r.market,
                        r.oldCode ? ` · Primavera: ${r.oldCode}` : "",
                        r.clientId ? ` · SAP: ${r.clientId}` : ""),
                    r.performedBy && React.createElement("div", { className: "text-[11px] text-stone-400 mt-0.5" },
                        "Por: ",
                        r.performedBy,
                        " ",
                        r.role ? `(${r.role})` : ""),
                    r.contactPhone && React.createElement("div", { className: "text-[11px] text-sky-400 mt-0.5" },
                        "\uD83D\uDCDE ",
                        r.contactPhone),
                    React.createElement("div", { className: "mt-3 flex flex-col gap-1" }, (r.orderItems || []).map((it, j) => (React.createElement("div", { key: j, className: "flex items-start justify-between gap-2 text-xs bg-stone-800 rounded-lg px-2.5 py-1.5" },
                        React.createElement("span", { className: "min-w-0" },
                            it.product,
                            " \u00D7 ",
                            it.quantity),
                        React.createElement("span", { className: "text-stone-300 shrink-0" },
                            it.valueKz.toLocaleString("pt-PT"),
                            " Kz"))))),
                    React.createElement("div", { className: "mt-3 pt-3 border-t border-stone-700 flex items-center justify-between" },
                        React.createElement("span", { className: "text-xs text-stone-400 font-semibold uppercase tracking-wide" }, "Total"),
                        React.createElement("span", { className: "text-lg font-bold text-amber-400" },
                            r.orderTotal.toLocaleString("pt-PT"),
                            " Kz")),
                    React.createElement("button", { onClick: () => exportOrderAsPDF({ date: r.date, orderItems: r.orderItems, orderTotal: r.orderTotal, contactPhone: r.contactPhone, orderTimestamp: r.orderTimestamp, orderNumber: r.orderNumber }, { name: r.client, oldCode: r.oldCode, id: r.clientId, market: r.market }, r.performedBy, r.role, productCatalog), className: "w-full mt-3 bg-stone-800 text-white rounded-lg py-2 text-xs font-semibold flex items-center justify-center gap-2 active:bg-stone-700" },
                        React.createElement(Download, { size: 13 }),
                        " Baixar PDF")))))))));
        };
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement("div", { className: "mt-report-tabs sticky top-0 z-20 bg-white shadow-sm" },
                React.createElement("div", { "data-shellhide": "1", className: "bg-blue-900 text-white px-3 pb-2 flex items-center gap-2", style: { paddingTop: "max(env(safe-area-inset-top), 0.5rem)" } },
                    React.createElement("button", { onClick: () => setScreen(ownerAuthed ? "owner-panel" : "admin-panel"), className: "p-1 -ml-1" },
                        React.createElement(ChevronLeft, { size: 22 })),
                    React.createElement("span", { className: "font-semibold text-sm" }, "Relat\u00F3rios")),
                React.createElement("div", { className: "grid grid-cols-2 border-b border-stone-200" }, REPORT_TABS.map((t) => (React.createElement("button", { key: t.id, onClick: () => setActiveAdminReportTab(t.id), className: `text-[11px] font-semibold py-2.5 px-1 leading-tight border-b-2 ${activeAdminReportTab === t.id ? "border-blue-900 text-blue-900" : "border-transparent text-stone-500"}` }, t.label))))),
            activeAdminReportTab === "geral" && renderGeral(),
            activeAdminReportTab === "vendas" && React.createElement(CompanySales, null),
            activeAdminReportTab === "dividas" && React.createElement(DebtsView, { scope: { kind: "all", name: "Administração" } }),
            activeAdminReportTab === "cumprimento" && React.createElement(FulfilmentView, null),
            activeAdminReportTab === "metavs" && React.createElement(MtMetaVsFul, null),
            activeAdminReportTab === "rotas" && React.createElement(MtRouteReport, { clients, roster: usedRoster, weekLabel, onMap: openRouteMap }),
            activeAdminReportTab === "atraso" && renderAtraso(),
            activeAdminReportTab === "encomendas" && renderEncomendas(),
            activeAdminReportTab === "foco" && React.createElement(MtFocusReport, { clients, people: (() => { const seen = {}, out = []; const push = (p) => { const k = p.coll + "|" + p.slug; if (!p.slug || seen[k]) return; seen[k] = 1; out.push(p); }; Object.entries(usedRoster).forEach(([sup, reps]) => { reps.forEach((r) => push({ coll: "visits", slug: r.slug, name: r.name, role: "rep" })); push({ coll: "sup_visits", slug: slugify(sup), name: sup, role: "sup" }); }); return out; })() })));
    }
    if (screen === "admin-visit-pick") {
        if (!adminAuthed) {
            setScreen("admin-gate");
            return null;
        }
        return (React.createElement("div", { className: "min-h-full bg-stone-50" },
            React.createElement(BackHeader, { title: "Fazer visita", subtitle: `${adminVisitClients.length} clientes no total`, onBack: () => setScreen("admin-panel") }),
            React.createElement("div", { className: "p-4" },
                React.createElement("input", { type: "text", value: adminVisitSearch, onChange: (e) => setAdminVisitSearch(e.target.value), placeholder: "Procurar por cliente, c\u00F3digo, mercado, vendedor ou supervisor...", className: "w-full border border-stone-300 rounded-lg p-3 text-sm mb-2", autoFocus: false }),
                React.createElement("select", { value: adminVisitMarketFilter, onChange: (e) => setAdminVisitMarketFilter(e.target.value), className: "w-full border border-stone-300 rounded-lg p-3 text-sm mb-3 bg-white" },
                    React.createElement("option", { value: "" }, "Todos os mercados"),
                    allMarkets.map((m) => React.createElement("option", { key: m, value: m }, m))),
                adminVisitGroups.map((group) => (React.createElement("div", { key: group.market, className: "mb-4" },
                    React.createElement("div", { className: "text-xs font-bold text-stone-400 uppercase tracking-wide mb-1" },
                        group.market,
                        " \u00B7 ",
                        group.clients.length),
                    React.createElement("div", { className: "flex flex-col gap-2" }, group.clients.map((c) => (React.createElement("button", { key: c.id, onClick: () => { setAdminVisitSelectedClient(c); setDraftAdminVisitNote(""); setDraftAdminVisitOrder(null); setDraftAdminVisitPayment(null); setAdminVisitMsg(null); setScreen("admin-visit-detail"); }, className: "w-full bg-white border border-stone-200 rounded-lg p-3 text-left active:bg-stone-100" },
                        React.createElement("div", { className: "font-medium text-sm text-stone-800" }, c.name),
                        (c.oldCode || c.id) && React.createElement("div", { className: "text-[11px] text-stone-400" },
                            c.oldCode && `Primavera: ${c.oldCode}`,
                            c.oldCode && c.id ? " · " : "",
                            c.id && `SAP: ${c.id}`),
                        React.createElement("div", { className: "text-xs text-stone-500" },
                            c.salesperson,
                            " \u00B7 ",
                            c.supervisor)))))))),
                adminVisitClients.length === 0 && React.createElement("div", { className: "text-center text-stone-400 text-sm py-6" }, "Nenhum cliente encontrado."))));
    }
    if (screen === "admin-visit-detail") {
        if (!adminAuthed) {
            setScreen("admin-gate");
            return null;
        }
        const c = adminVisitSelectedClient;
        return (React.createElement("div", { className: "min-h-full bg-stone-50" },
            React.createElement(BackHeader, { title: c === null || c === void 0 ? void 0 : c.name, subtitle: `${c === null || c === void 0 ? void 0 : c.market} · ${c === null || c === void 0 ? void 0 : c.salesperson}${(c === null || c === void 0 ? void 0 : c.oldCode) ? " · Primavera: " + c.oldCode : ""}${(c === null || c === void 0 ? void 0 : c.id) ? " · SAP: " + c.id : ""}`, onBack: () => setScreen("admin-visit-pick") }),
            React.createElement("div", { className: "p-4 flex flex-col gap-3" },
                (c === null || c === void 0 ? void 0 : c.phone) && React.createElement("a", { href: `tel:${c.phone}`, className: "text-sm text-blue-600 flex items-center gap-1" },
                    React.createElement(Phone, { size: 13 }),
                    " ",
                    c.phone),
                React.createElement("textarea", { value: draftAdminVisitNote, onChange: (e) => setDraftAdminVisitNote(e.target.value), placeholder: "Notas da visita...", className: "w-full border border-stone-200 rounded p-2 text-sm resize-none bg-white", rows: 3 }),
                React.createElement(YesNoToggle, { label: "Fez pedido?", value: draftAdminVisitOrder, onChange: setDraftAdminVisitOrder }),
                React.createElement(YesNoToggle, { label: "Fez pagamento?", value: draftAdminVisitPayment, onChange: setDraftAdminVisitPayment }),
                adminVisitMsg && (React.createElement("div", { className: `text-sm rounded-lg p-3 border ${adminVisitMsg.includes("sucesso") ? "bg-emerald-50 border-emerald-200 text-emerald-800" : "bg-rose-50 border-rose-200 text-rose-800"}` }, adminVisitMsg)),
                React.createElement("button", { onClick: saveAdminVisit, className: "w-full bg-emerald-600 disabled:bg-stone-300 text-white rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-emerald-700" },
                    React.createElement(CheckCircle2, { size: 16 }),
                    " Registar visita"),
                React.createElement("button", { onClick: () => setScreen("admin-panel"), className: "w-full text-stone-500 text-sm py-2" }, "Voltar \u00E0 Administra\u00E7\u00E3o"))));
    }
    if (screen === "admin-my-visits") {
        if (!adminAuthed) {
            setScreen("admin-gate");
            return null;
        }
        const { rows, visited, loading } = adminMyVisitsData;
        const periodLabel = reportFromDate === reportToDate ? formatDatePT(reportFromDate) : `${formatDatePT(reportFromDate)} a ${formatDatePT(reportToDate)}`;
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement(BackHeader, { title: "As minhas visitas", subtitle: "Registadas como Administra\u00E7\u00E3o", onBack: () => setScreen("admin-panel") }),
            React.createElement("div", { className: "p-4 flex gap-2 items-end" },
                React.createElement("div", { className: "flex-1" },
                    React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "De"),
                    React.createElement("input", { type: "date", value: reportFromDate, max: reportToDate, onChange: (e) => setReportFromDate(e.target.value), className: "w-full border border-stone-300 rounded-lg p-2 text-sm bg-white" })),
                React.createElement("div", { className: "flex-1" },
                    React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "At\u00E9"),
                    React.createElement("input", { type: "date", value: reportToDate, min: reportFromDate, max: todayISO(), onChange: (e) => setReportToDate(e.target.value), className: "w-full border border-stone-300 rounded-lg p-2 text-sm bg-white" }))),
            React.createElement("div", { className: "px-4 mb-3" },
                React.createElement("button", { onClick: () => exportReportToExcel(rows, "as_minhas_visitas_admin"), disabled: rows.length === 0, className: "w-full bg-emerald-600 disabled:bg-stone-300 text-white rounded-lg py-3 font-semibold flex items-center justify-center gap-2 active:bg-emerald-700" },
                    React.createElement(Download, { size: 16 }),
                    " Exportar para Excel (",
                    periodLabel,
                    ")")),
            React.createElement("div", { className: "px-4 flex flex-col gap-2" },
                loading && React.createElement("div", { className: "text-center text-stone-400 text-sm py-6" }, "A carregar..."),
                !loading && rows.length === 0 && React.createElement("div", { className: "text-center text-stone-400 text-sm py-6" }, "Sem visitas registadas neste per\u00EDodo."),
                !loading && rows.map((r, i) => (React.createElement("div", { key: i, className: "bg-white border border-stone-200 rounded-lg p-3" },
                    React.createElement("div", { className: "flex items-center justify-between mb-1" },
                        React.createElement("div", { className: "font-medium text-sm text-stone-800" }, r.client),
                        React.createElement("span", { className: "inline-flex items-center gap-1 text-emerald-700 bg-emerald-50 border border-emerald-200 px-2 py-0.5 rounded text-xs font-semibold" }, "Visitado")),
                    React.createElement("div", { className: "text-xs text-stone-500" },
                        formatDatePT(r.date),
                        " ",
                        r.time && `· ${r.time}`,
                        " \u00B7 ",
                        r.market,
                        r.oldCode && ` · Primavera: ${r.oldCode}`,
                        r.clientId && ` · SAP: ${r.clientId}`,
                        " \u00B7 ",
                        r.salesperson),
                    (r.order || r.payment) && (React.createElement("div", { className: "flex gap-3 text-[11px] mt-1" },
                        r.order && React.createElement("span", { className: r.order === "Sim" ? "text-emerald-600 font-medium" : "text-stone-400" },
                            "Pedido: ",
                            r.order),
                        r.payment && React.createElement("span", { className: r.payment === "Sim" ? "text-emerald-600 font-medium" : "text-stone-400" },
                            "Pagamento: ",
                            r.payment))),
                    r.orderItems && r.orderItems.length > 0 && (React.createElement("div", { className: "text-[11px] text-stone-600 mt-1" },
                        r.orderItems.map((it, i) => (React.createElement("span", { key: i },
                            i > 0 ? ", " : "",
                            it.product,
                            " x",
                            it.quantity,
                            " (",
                            it.valueKz.toLocaleString("pt-PT"),
                            " Kz)"))),
                        React.createElement("span", { className: "font-semibold text-stone-800" },
                            " \u00B7 Total: ",
                            (r.orderTotal || 0).toLocaleString("pt-PT"),
                            " Kz"),
                        r.contactPhone && React.createElement("span", { className: "text-sky-600" },
                            " \u00B7 \uD83D\uDCDE ",
                            r.contactPhone))),
                    r.notes && React.createElement("div", { className: "text-xs text-stone-600 mt-1" }, r.notes),
                    r.gpsSkipped && React.createElement("div", { className: "text-[11px] text-amber-600 font-semibold mt-1" }, "\u26A0 Sem localiza\u00E7\u00E3o (zona sem sinal)"),
                    r.gps && (React.createElement("div", { className: "flex gap-3 mt-1" },
                        React.createElement("a", { href: mapsUrl(r.gps), target: "_blank", rel: "noreferrer", className: "text-[11px] text-blue-600" }, "Ver no Google Maps"),
                        React.createElement("button", { onClick: () => openRouteMap({ kind: "admin_visits", slug: "admin", name: "Administração" }, r.date), className: "text-[11px] text-blue-600 underline" }, "Ver mapa do dia")))))))));
    }
    if (screen === "rep-dash") {
        const inProgressCount = repClientsToday.filter((c) => { var _a; return ((_a = visits[c.id]) === null || _a === void 0 ? void 0 : _a.status) === "in_progress"; }).length;
        const pendingCount = totalToday - visitedCount - skippedCount - inProgressCount;
        const todayMarkets = [...new Set((repClientsTodayAll.length ? repClientsTodayAll : repClientsToday).map((c) => c.market))].join(" / ");
        const percentVisited = totalToday ? Math.round((visitedCount / totalToday) * 100) : 0;
        const ordersCount = Object.values(visits).filter((v) => v.status === "visited" && v.order === "Sim").length;
        const percentOrders = visitedCount ? Math.round((ordersCount / visitedCount) * 100) : 0;
        return (React.createElement("div", { className: "min-h-full bg-stone-100" },
            React.createElement("div", { className: "sticky top-0 z-20 bg-white shadow-sm" },
                React.createElement("div", { className: "bg-blue-900 text-white px-3 pb-2 flex items-center gap-2", style: { paddingTop: "max(env(safe-area-inset-top), 0.5rem)" } },
                    React.createElement("button", { onClick: () => { setIsTestSession(false); setScreen(adminAuthed ? "admin-panel" : (remembered ? "home" : "rep-pick-sup")); }, className: "p-1 -ml-1" },
                        React.createElement(ChevronLeft, { size: 22 })),
                    React.createElement("span", { className: "font-semibold text-sm" }, "Voltar")),
                React.createElement("div", { className: "px-4 pt-3 pb-3" },
                    React.createElement("div", { className: "bg-stone-900 rounded-2xl p-4 shadow-md text-white" },
                        React.createElement("div", { className: "text-stone-400 text-xs" }, getGreeting()),
                        React.createElement("div", { className: "text-2xl font-bold mt-0.5" }, activeRep === null || activeRep === void 0 ? void 0 : activeRep.name),
                        React.createElement("div", { className: "mt-3 inline-flex items-center gap-2 bg-amber-500 text-stone-900 rounded-full px-3 py-1 text-xs font-bold" },
                            React.createElement("span", null, DAY_PT[dayName] || dayName),
                            todayMarkets && React.createElement(React.Fragment, null,
                                React.createElement("span", { className: "opacity-60" }, "\u00B7"),
                                React.createElement("span", null, todayMarkets))),
                        React.createElement("button", { onClick: () => setRepTab("relatorio"), className: "w-full grid grid-cols-2 gap-2 mt-4 text-left" },
                            React.createElement("div", { className: `bg-stone-800 rounded-xl p-3 ${repTab === "relatorio" ? "ring-2 ring-amber-400" : ""}` },
                                React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Conclu\u00EDdos"),
                                React.createElement("div", { className: "text-xl font-bold mt-1" },
                                    visitedCount + skippedCount + extraVisitedCount,
                                    "/",
                                    totalToday),
                                extraVisitedCount > 0 && React.createElement("div", { className: "text-[10px] text-sky-400 font-semibold mt-0.5" },
                                    "+",
                                    extraVisitedCount,
                                    " fora da rota")),
                            React.createElement("div", { className: `bg-stone-800 rounded-xl p-3 ${repTab === "relatorio" ? "ring-2 ring-amber-400" : ""}` },
                                React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Pendentes"),
                                React.createElement("div", { className: "text-xl font-bold mt-1 text-amber-400" }, pendingCount))),
                        React.createElement("div", { className: "text-center text-[10px] text-stone-500 mt-2" }, "Toque para ver o relat\u00F3rio"),
                        mtCardTiles([
                    { id: "rota", label: "Rota", Icon: MapPin },
                    { id: "rotas", label: "Rotas", Icon: CalendarIcon },
                    { id: "encomendas", label: "Encomendas", Icon: ShoppingCart },
                    { id: "metas", label: "Metas", Icon: BarChart2 },
                    { id: "dividas", label: "Dívidas", Icon: Wallet },
                ].filter((tab) => tab.id !== "rotas" || (weeklyRoute && (weeklyRoute.type === "single" ? weeklyRoute.days : weeklyRoute.weekA.concat(weeklyRoute.weekB)).some((d) => d.clients.length))), repTab, setRepTab))),
                inProgressClientId && (() => {
                    const inProgressClientObj = clientsForLookup.find((c) => c.id === inProgressClientId);
                    const rec = visits[inProgressClientId];
                    return (React.createElement("button", { onClick: () => { setRepTab("rota"); setExpandedClient(inProgressClientId); scrollToCard(inProgressClientId); }, className: "w-full bg-sky-100 border-t border-b border-sky-300 px-4 py-2 flex items-center justify-between text-left" },
                        React.createElement("div", { className: "flex items-center gap-2 min-w-0" },
                            React.createElement("span", { className: "w-2 h-2 rounded-full bg-sky-600 shrink-0 animate-pulse" }),
                            React.createElement("div", { className: "min-w-0" },
                                React.createElement("div", { className: "text-[10px] text-sky-700 font-bold uppercase tracking-wide" }, "Visita em curso"),
                                React.createElement("div", { className: "text-sm text-sky-900 font-semibold truncate" }, (inProgressClientObj === null || inProgressClientObj === void 0 ? void 0 : inProgressClientObj.name) || inProgressClientId))),
                        React.createElement("div", { className: "text-[10px] text-sky-700 shrink-0" }, (rec === null || rec === void 0 ? void 0 : rec.startTime) ? formatTimeLocal(rec.startTime) : "")));
                })()),
            React.createElement("div", { className: "bg-stone-100" },
                !(repTab === "encomendas" && orderEditorTarget) && focusBanner,
                repTab === "rota" && (() => {
                    const renderClientCard = (client) => {
                        const record = visits[client.id];
                        const status = (record === null || record === void 0 ? void 0 : record.status) || "pending";
                        const isOpen = expandedClient === client.id;
                        const borderColor = status === "visited" ? "border-emerald-500" : status === "skipped" ? "border-rose-500" : status === "in_progress" ? "border-sky-500" : "border-amber-400";
                        return (React.createElement("div", { key: client.id, id: "client-card-" + client.id, className: `bg-white rounded-xl border-l-4 ${borderColor} border border-stone-200 overflow-hidden shadow-sm` },
                            React.createElement("button", { className: "w-full text-left p-3 flex items-start justify-between gap-2", onClick: () => { setExpandedClient(isOpen ? null : client.id); setDraftNote((record === null || record === void 0 ? void 0 : record.notes) || ""); setDraftOrder((record === null || record === void 0 ? void 0 : record.order) || null); setDraftPayment((record === null || record === void 0 ? void 0 : record.payment) || null); setLocationError(null); } },
                                React.createElement("div", null,
                                    React.createElement("div", { className: "font-medium text-stone-800 text-sm leading-snug" }, client.name),
                                    (client.oldCode || client.id) && React.createElement("div", { className: "text-[11px] text-stone-400 mt-0.5" },
                                        client.oldCode && `Primavera: ${client.oldCode}`,
                                        client.oldCode && client.id ? " · " : "",
                                        client.id && `SAP: ${client.id}`),
                                    client.id && React.createElement(MtDebtBadge, { row: routeAging[mtCode(client.id)] }),
                                    client.phone && React.createElement("a", { href: `tel:${client.phone}`, onClick: (e) => e.stopPropagation(), className: "text-xs text-blue-600 flex items-center gap-1 mt-1" },
                                        React.createElement(Phone, { size: 11 }),
                                        " ",
                                        client.phone)),
                                React.createElement(StatusChip, { status: status })),
                            isOpen && (React.createElement("div", { className: "border-t border-stone-100 p-3 flex flex-col gap-2 bg-stone-50" },
                                client.id && React.createElement(MtDebtBox, { row: routeAging[mtCode(client.id)] }),
                                React.createElement("textarea", { value: draftNote, onChange: (e) => setDraftNote(e.target.value), placeholder: "Notas / pedido...", className: "w-full border border-stone-200 rounded p-2 text-sm resize-none", rows: 2 }),
                                React.createElement(YesNoToggle, { label: "Fez pedido?", value: draftOrder, onChange: setDraftOrder }),
                                React.createElement(YesNoToggle, { label: "Fez pagamento?", value: draftPayment, onChange: setDraftPayment }),
                                status === "in_progress" && focusNames.length > 0 && React.createElement(MtFocusCheck, { names: focusNames, value: record && record.focus, onChange: (arr) => saveVisit(client.id, Object.assign({}, visits[client.id] || {}, { focus: arr })), last: activeRep ? mtFocusLast(activeRep.slug, client.id, focusNames) : null }),
                                status === "in_progress" && !focusOk(record) && React.createElement(MtFocusNeed, { names: focusNames, value: record && record.focus }),
                                status === "visited" && React.createElement(MtFocusSummary, { arr: record && record.focus }),
                                status === "in_progress" ? (React.createElement(React.Fragment, null,
                                    React.createElement("div", { className: "text-xs text-sky-700 bg-sky-50 border border-sky-200 rounded p-2" },
                                        "Visita iniciada \u00E0s ",
                                        (record === null || record === void 0 ? void 0 : record.startTime) ? formatTimeLocal(record.startTime) : ""),
                                    React.createElement("div", { className: "flex gap-2 mt-1" },
                                        React.createElement("button", { onClick: () => finishVisit(client), disabled: !focusOk(record), className: "flex-1 bg-emerald-600 disabled:bg-stone-300 text-white rounded-lg py-2.5 text-sm font-semibold flex items-center justify-center gap-1 active:bg-emerald-700" },
                                            React.createElement(MapPin, { size: 15 }),
                                            " Terminar Visita"),
                                        React.createElement("button", { onClick: () => cancelInProgress(client), className: "flex-1 bg-stone-200 text-stone-600 rounded-lg py-2.5 text-sm font-semibold active:bg-stone-300" }, "Cancelar")))) : (React.createElement("div", { className: "flex flex-col gap-2 mt-1" },
                                    inProgressClientId && inProgressClientId !== client.id && (React.createElement("div", { className: "text-xs text-amber-700 bg-amber-50 border border-amber-200 rounded p-2" }, "Termine a visita em curso antes de iniciar outra.")),
                                    renderLocationHelp(client.id, expandedClient),
                                    React.createElement("div", { className: "flex gap-2" },
                                        React.createElement("button", { onClick: () => startVisit(client), disabled: gpsCapturing || !!(inProgressClientId && inProgressClientId !== client.id), className: "flex-1 bg-blue-900 disabled:bg-stone-300 disabled:cursor-not-allowed text-white rounded-lg py-2.5 text-sm font-semibold flex items-center justify-center gap-1 active:bg-blue-950" }, gpsCapturing ? "A obter localização..." : (React.createElement(React.Fragment, null,
                                            React.createElement(MapPin, { size: 15 }),
                                            " Iniciar Visita"))),
                                        React.createElement("button", { onClick: () => markSkipped(client), disabled: gpsCapturing, className: "flex-1 bg-rose-600 disabled:bg-stone-300 text-white rounded-lg py-2.5 text-sm font-semibold active:bg-rose-700" }, "N\u00E3o Visitado")),
                                    React.createElement("div", { className: "text-[10px] text-stone-400 text-center" }, "\uD83D\uDCCD A localiza\u00E7\u00E3o \u00E9 necess\u00E1ria para iniciar a visita. Pode demorar mais tempo sem rede."))),
                                status === "visited" && (record === null || record === void 0 ? void 0 : record.durationMinutes) != null && (React.createElement("div", { className: "text-xs text-emerald-700 font-medium" },
                                    "Dura\u00E7\u00E3o da visita: ",
                                    record.durationMinutes,
                                    " min"))))));
                    };
                    const pinnedClient = inProgressClientId ? clientsForLookup.find((c) => c.id === inProgressClientId) : null;
                    const pinnedSection = pinnedClient && (React.createElement("div", { className: "px-4 pt-4" },
                        React.createElement("div", { className: "text-xs font-bold text-sky-700 uppercase tracking-wide mb-1" }, "Visita em curso"),
                        React.createElement("div", { className: "mb-2" }, renderClientCard(pinnedClient))));
                    if (repClientsTodayAll.length > 0) {
                        return (React.createElement(React.Fragment, null,
                            pinnedSection,
                            React.createElement(MtRouteDebtSummary, { clients: repClientsToday, aging: routeAging, onOpen: () => setRepTab("dividas") }),
                            React.createElement(MtPriorityRoute, { clients: repClientsToday, visits, aging: routeAging, slug: activeRep.slug, renderCard: renderClientCard, skipId: inProgressClientId, weekDone: repWeekDoneToday })));
                    }
                    return (React.createElement(React.Fragment, null,
                        pinnedSection,
                        React.createElement(MtMarketPicker, { clients: allRepClients, slug: activeRep.slug, visits, aging: routeAging, renderCard: renderClientCard, skipId: inProgressClientId, onPick: (mk) => setRepPicked({ key: repPickedKey, mk }) }),
                        React.createElement(MtOtherClients, { clients: allRepClients, exclude: [], renderCard: renderClientCard, skipId: inProgressClientId, title: "Procurar qualquer cliente seu" })));
                })(),
                repTab === "rotas" && weeklyRoute && (React.createElement("div", { className: "p-4" },
                    weeklyRoute.type === "two-week" && (React.createElement("div", { className: "flex gap-2 mb-3" }, ["Week A", "Week B"].map((w) => (React.createElement("button", { key: w, onClick: () => setWeeklyViewWeek(w), className: `flex-1 py-2 rounded-lg text-sm font-semibold border ${weeklyViewWeek === w ? "bg-blue-900 text-white border-blue-900" : "bg-white text-stone-600 border-stone-200"}` }, w))))),
                    React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 overflow-hidden shadow-sm" }, (weeklyRoute.type === "single" ? weeklyRoute.days : (weeklyViewWeek === "Week A" ? weeklyRoute.weekA : weeklyRoute.weekB)).map((d, i, arr) => {
                        const isToday = d.day === dayName;
                        const isOpen = expandedWeekDay === d.day;
                        return (React.createElement("div", { key: d.day, className: i < arr.length - 1 ? "border-b border-stone-100" : "" },
                            React.createElement("button", { onClick: () => setExpandedWeekDay(isOpen ? null : d.day), className: `w-full text-left p-3 flex items-center justify-between ${isToday ? "bg-amber-50" : ""}` },
                                React.createElement("div", null,
                                    React.createElement("div", { className: "text-sm font-semibold text-stone-800 flex items-center gap-2" },
                                        DAY_PT[d.day],
                                        isToday && React.createElement("span", { className: "text-[10px] bg-blue-900 text-white px-1.5 py-0.5 rounded font-bold" }, "HOJE")),
                                    React.createElement("div", { className: "text-xs text-stone-500" }, d.market || "—")),
                                React.createElement("div", { className: "text-xs text-stone-400" },
                                    d.clients.length,
                                    " clientes")),
                            isOpen && (React.createElement("div", { className: "bg-stone-50 border-t border-stone-100 px-3 py-2 flex flex-col gap-2" },
                                d.clients.length === 0 && React.createElement("div", { className: "text-xs text-stone-400 py-1" }, "Sem clientes."),
                                d.clients.map((c) => (React.createElement("div", { key: c.id, className: "bg-white rounded-lg border border-stone-200 px-3 py-2" },
                                    React.createElement("div", { className: "text-sm font-semibold text-stone-800" }, c.name),
                                    React.createElement("div", { className: "flex items-center gap-1.5 mt-1 flex-wrap" },
                                        React.createElement("span", { className: "text-[10px] font-semibold bg-blue-50 text-blue-700 border border-blue-100 rounded px-1.5 py-0.5" }, c.market),
                                        c.oldCode && (React.createElement("span", { className: "text-[10px] font-mono font-semibold bg-stone-100 text-stone-500 border border-stone-200 rounded px-1.5 py-0.5" },
                                            c.oldCode ? `PV:${c.oldCode}` : "",
                                            c.oldCode && c.id ? " " : "",
                                            c.id ? `SAP:${c.id}` : ""))))))))));
                    })))),
                repTab === "encomendas" && (() => {
                    const editorClient = orderEditorTarget ? clientsForLookup.find((c) => c.id === orderEditorTarget.clientId) : null;
                    if (orderEditorTarget) {
                        return (React.createElement("div", { className: "p-4 flex flex-col gap-3" },
                            React.createElement("button", { onClick: () => { setOrderEditorTarget(null); setDraftOrderItems([]); setOrderProductSearch(""); setOrderBrandFilter(""); setOrderGroupFilter(""); setShowCustomItem(false); setCustomItemName(""); setQtyDrafts({}); setOrderContactPhone(""); }, className: "text-xs text-blue-700 font-semibold self-start" }, "\u2190 Voltar"),
                            React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 shadow-sm p-3" },
                                React.createElement("div", { className: "font-semibold text-stone-800 text-sm" }, editorClient ? editorClient.name : orderEditorTarget.clientId),
                                React.createElement("div", { className: "text-xs text-stone-500" }, editorClient === null || editorClient === void 0 ? void 0 :
                                    editorClient.market,
                                    (editorClient === null || editorClient === void 0 ? void 0 : editorClient.oldCode) ? ` · Primavera: ${editorClient.oldCode}` : "",
                                    (editorClient === null || editorClient === void 0 ? void 0 : editorClient.id) ? ` · SAP: ${editorClient.id}` : "",
                                    " \u00B7 ",
                                    formatDatePT(orderEditorTarget.date))),
                            React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 shadow-sm p-3" },
                                React.createElement("div", { className: "text-xs font-semibold text-stone-600 mb-1.5" }, "Telefone de contacto (se n\u00E3o for o cliente a atender)"),
                                React.createElement("input", { type: "tel", value: orderContactPhone, onChange: (e) => setOrderContactPhone(e.target.value), placeholder: "Ex: nome do gerente + n\u00FAmero", className: "w-full border border-stone-200 rounded p-2 text-sm bg-white" })),
                            renderFocusOrderCard(),
                            React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 shadow-sm p-3" },
                                React.createElement("div", { className: "text-xs font-semibold text-stone-600 mb-2" }, "Adicionar produtos"),
                                React.createElement("div", { className: "flex gap-1.5 mb-1.5" },
                                    React.createElement("select", { value: orderBrandFilter, onChange: (e) => { setOrderBrandFilter(e.target.value); setOrderGroupFilter(""); }, className: "flex-1 border border-stone-200 rounded p-2 text-xs bg-white" },
                                        React.createElement("option", { value: "" }, "Todas as marcas"),
                                        productBrands.map((b) => React.createElement("option", { key: b, value: b }, b))),
                                    React.createElement("select", { value: orderGroupFilter, onChange: (e) => setOrderGroupFilter(e.target.value), className: "flex-1 border border-stone-200 rounded p-2 text-xs bg-white" },
                                        React.createElement("option", { value: "" }, "Todas as categorias"),
                                        productGroups.map((g) => React.createElement("option", { key: g, value: g }, g)))),
                                React.createElement("input", { type: "text", value: orderProductSearch, onChange: (e) => setOrderProductSearch(e.target.value), placeholder: "Procurar produto...", className: "w-full border border-stone-200 rounded p-2 text-sm mb-2" }),
                                (orderGroupFilter || orderProductSearch.trim()) ? (React.createElement("div", { className: "max-h-56 overflow-y-auto overscroll-contain flex flex-col gap-1.5" }, productOptions
                                    .filter((p) => p.name !== "Outro")
                                    .filter((p) => !orderBrandFilter || p.brand === orderBrandFilter)
                                    .filter((p) => !orderGroupFilter || p.group === orderGroupFilter)
                                    .filter((p) => !orderProductSearch.trim() || p.name.toLowerCase().includes(orderProductSearch.trim().toLowerCase()))
                                    .slice(0, 20)
                                    .map((p) => {
                                    const existing = draftOrderItems.find((it) => it.product === p.name);
                                    return (React.createElement("div", { key: p.name, className: `flex items-center justify-between gap-2 rounded-lg p-2 ${existing ? "bg-blue-50 border border-blue-200" : "bg-stone-50"}` },
                                        React.createElement("div", { className: "min-w-0" },
                                            React.createElement("div", { className: "text-sm text-stone-800 leading-snug" }, p.name),
                                            p.price > 0 && React.createElement("div", { className: "text-[10px] text-stone-400" },
                                                p.price.toLocaleString("pt-PT"),
                                                " Kz/unidade")),
                                        React.createElement("input", { type: "number", min: "0", placeholder: "Qtd", value: p.name in qtyDrafts ? qtyDrafts[p.name] : (existing ? existing.quantity : ""), onChange: (e) => setQtyDrafts((d) => (Object.assign(Object.assign({}, d), { [p.name]: e.target.value }))), onBlur: (e) => commitQtyDraft(p.name, e.target.value), className: `w-16 text-sm font-bold text-center border rounded p-1.5 shrink-0 ${existing ? "text-blue-900 border-blue-300 bg-white" : "text-stone-600 border-stone-300 bg-white"}` })));
                                }))) : (React.createElement("div", { className: "text-center text-xs text-stone-400 py-6 border border-dashed border-stone-200 rounded-lg" }, "Escolha uma categoria ou pesquise para ver os produtos")),
                                React.createElement("button", { onClick: () => setShowCustomItem(!showCustomItem), className: "text-xs text-blue-700 font-semibold mt-2" }, showCustomItem ? "Cancelar item personalizado" : "+ Item personalizado (fora da lista)"),
                                showCustomItem && (React.createElement("div", { className: "flex flex-col gap-1.5 mt-2 bg-stone-50 border border-stone-200 rounded-lg p-2" },
                                    React.createElement("input", { type: "text", value: customItemName, onChange: (e) => setCustomItemName(e.target.value), placeholder: "Nome do produto", className: "w-full border border-stone-200 rounded p-2 text-sm bg-white" }),
                                    React.createElement("div", { className: "flex gap-1.5" },
                                        React.createElement("input", { type: "number", min: "0", value: orderItemQty, onChange: (e) => setOrderItemQty(e.target.value), placeholder: "Qtd", className: "w-16 border border-stone-200 rounded p-2 text-sm bg-white" }),
                                        React.createElement("input", { type: "number", min: "0", value: orderItemValue, onChange: (e) => setOrderItemValue(e.target.value), placeholder: "Kz", className: "flex-1 border border-stone-200 rounded p-2 text-sm bg-white" }),
                                        React.createElement("button", { onClick: addCustomItem, className: "bg-blue-900 text-white rounded px-3 text-sm font-semibold" }, "Adicionar"))))),
                            draftOrderItems.length > 0 && (React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 shadow-sm overflow-hidden" },
                                React.createElement("div", { className: "px-3 py-2 bg-stone-50 border-b border-stone-200 text-xs font-bold text-stone-500 uppercase tracking-wide" }, "Resumo da encomenda"),
                                React.createElement("div", { className: "divide-y divide-stone-100" }, draftOrderItems.map((item, i) => (React.createElement("div", { key: i, className: "flex items-center justify-between px-3 py-2.5 gap-2" },
                                    React.createElement("div", { className: "min-w-0" },
                                        React.createElement("div", { className: "text-sm text-stone-800 leading-snug" }, item.product),
                                        React.createElement("div", { className: "text-[11px] text-stone-400" },
                                            item.quantity,
                                            " \u00D7 ",
                                            (item.quantity ? item.valueKz / item.quantity : 0).toLocaleString("pt-PT", { maximumFractionDigits: 0 }),
                                            " Kz")),
                                    React.createElement("div", { className: "flex items-center gap-2 shrink-0" },
                                        React.createElement("span", { className: "text-sm font-semibold text-stone-800" },
                                            item.valueKz.toLocaleString("pt-PT"),
                                            " Kz"),
                                        React.createElement("button", { onClick: () => removeOrderItem(i), className: "text-rose-500 font-bold text-lg leading-none px-1" }, "\u00D7")))))),
                                React.createElement("div", { className: "px-3 py-3 bg-blue-900 flex items-center justify-between" },
                                    React.createElement("span", { className: "text-sm font-semibold text-blue-100" }, "Total"),
                                    React.createElement("span", { className: "text-lg font-bold text-white" },
                                        orderItemsTotal.toLocaleString("pt-PT"),
                                        " Kz")))),
                            renderFocusReminder(),
                            React.createElement("button", { onClick: async () => {
                                    if (focusReminderNeeded && !focusPromptOpen) {
                                        setFocusPromptOpen(true);
                                        setTimeout(() => { const el = document.getElementById("focus-reminder"); if (el) el.scrollIntoView({ behavior: "smooth", block: "center" }); }, 80);
                                        return;
                                    }
                                    await saveOrderEntry(orderEditorTarget.orderKey, orderEditorTarget.clientId, orderEditorTarget.date, draftOrderItems, orderItemsTotal, orderContactPhone);
                                    setOrderEditorTarget(null);
                                    setDraftOrderItems([]);
                                    setOrderProductSearch("");
                                    setOrderBrandFilter("");
                                    setOrderGroupFilter("");
                                    setShowCustomItem(false);
                                    setCustomItemName("");
                                    setQtyDrafts({});
                                    setOrderContactPhone("");
                                    await refreshOrdersTabData();
                                }, disabled: draftOrderItems.length === 0, className: `w-full ${(focusReminderNeeded && focusPromptOpen) ? "bg-amber-600 active:bg-amber-700" : "bg-emerald-600 active:bg-emerald-700"} disabled:bg-stone-300 text-white rounded-lg py-3 font-semibold` }, (focusReminderNeeded && focusPromptOpen) ? "Guardar mesmo assim" : "Guardar encomenda"),
                            React.createElement("button", { onClick: () => exportOrderAsPDF({ date: orderEditorTarget.date, orderItems: draftOrderItems, orderTotal: orderItemsTotal, contactPhone: orderContactPhone, orderTimestamp: orderEditorTarget.orderTimestamp, orderNumber: orderEditorTarget.orderNumber }, editorClient || { name: orderEditorTarget.clientId }, screen === "rep-dash" ? activeRep === null || activeRep === void 0 ? void 0 : activeRep.name : activeSupervisor, screen === "rep-dash" ? "Vendedor" : "Supervisor", productCatalog), disabled: draftOrderItems.length === 0, className: "w-full bg-white border-2 border-blue-900 text-blue-900 disabled:border-stone-300 disabled:text-stone-400 rounded-lg py-3 font-semibold active:bg-blue-50" }, "Exportar PDF (Fatura Proforma)"),
                            orderEditorTarget.isExisting && (React.createElement("button", { onClick: async () => {
                                    if (!window.confirm("Tem a certeza que quer apagar esta encomenda? Esta ação não pode ser desfeita."))
                                        return;
                                    await deleteOrderEntry(orderEditorTarget.orderKey, orderEditorTarget.date);
                                    setOrderEditorTarget(null);
                                    setDraftOrderItems([]);
                                    setOrderProductSearch("");
                                    setOrderBrandFilter("");
                                    setOrderGroupFilter("");
                                    setShowCustomItem(false);
                                    setCustomItemName("");
                                    setQtyDrafts({});
                                    setOrderContactPhone("");
                                    await refreshOrdersTabData();
                                }, className: "w-full bg-white border-2 border-rose-500 text-rose-600 rounded-lg py-3 font-semibold active:bg-rose-50" }, "Apagar encomenda"))));
                    }
                    const freeQuery = orderFreeSearch.trim().toLowerCase();
                    const freeResults = freeQuery
                        ? orderableClients.filter((c) => c.name.toLowerCase().includes(freeQuery) || c.market.toLowerCase().includes(freeQuery) || String(c.oldCode || "").toLowerCase().includes(freeQuery) || String(c.id || "").includes(freeQuery))
                        : [];
                    return (React.createElement("div", { className: "p-4 flex flex-col gap-3" },
                        React.createElement("div", { className: "flex gap-2 items-end" },
                            React.createElement("div", { className: "flex-1 min-w-0" },
                                React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "De"),
                                React.createElement("input", { type: "date", value: ordersFromDate, max: ordersToDate, onChange: (e) => setOrdersFromDate(e.target.value), className: "w-full min-w-0 border border-stone-300 rounded-lg p-2 text-sm bg-white" })),
                            React.createElement("div", { className: "flex-1 min-w-0" },
                                React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "At\u00E9"),
                                React.createElement("input", { type: "date", value: ordersToDate, min: ordersFromDate, max: todayISO(), onChange: (e) => setOrdersToDate(e.target.value), className: "w-full min-w-0 border border-stone-300 rounded-lg p-2 text-sm bg-white" }))),
                        React.createElement("div", null,
                            React.createElement("div", { className: "text-xs font-bold text-stone-400 uppercase tracking-wide mb-2" }, "Novo pedido (sem visita)"),
                            React.createElement("input", { type: "text", value: orderFreeSearch, onChange: (e) => setOrderFreeSearch(e.target.value), placeholder: "Procurar cliente por nome, c\u00F3digo ou mercado...", className: "w-full border border-stone-300 rounded-lg p-2.5 text-sm bg-white" }),
                            freeResults.length > 0 && (React.createElement("div", { className: "flex flex-col gap-1.5 mt-2" }, freeResults.slice(0, 8).map((c) => (React.createElement("button", { key: c.id, onClick: () => startNewStandaloneOrder(c), className: "w-full text-left bg-white border border-stone-200 rounded-lg p-2.5 text-sm active:bg-stone-50" },
                                React.createElement("div", { className: "font-medium text-stone-800" }, c.name),
                                React.createElement("div", { className: "text-[11px] text-stone-400" },
                                    c.market,
                                    c.oldCode ? ` · ${c.oldCode}` : ""))))))),
                        ordersTabData.loading ? (React.createElement("div", { className: "text-center text-stone-400 text-sm py-6" }, "A carregar...")) : (React.createElement(React.Fragment, null,
                            ordersTabData.pendingFill.length > 0 && (React.createElement("div", null,
                                React.createElement("div", { className: "text-xs font-bold text-amber-600 uppercase tracking-wide mb-2" },
                                    "Por preencher (",
                                    ordersTabData.pendingFill.length,
                                    ")"),
                                React.createElement("div", { className: "flex flex-col gap-2" }, ordersTabData.pendingFill.map((r, i) => {
                                    const isToday = r.date === todayISO();
                                    const Wrapper = isToday ? "button" : "div";
                                    return (React.createElement(Wrapper, { key: i, onClick: isToday ? () => { setOrderEditorTarget({ clientId: r.clientId, orderKey: r.clientId, date: r.date, isExisting: false }); setDraftOrderItems([]); setOrderProductSearch(""); setOrderBrandFilter(""); setOrderGroupFilter(""); setShowCustomItem(false); setCustomItemName(""); setQtyDrafts({}); setOrderContactPhone(""); } : undefined, className: `w-full text-left rounded-lg p-3 border ${isToday ? "bg-amber-50 border-amber-200" : "bg-stone-100 border-stone-200 opacity-70"}` },
                                        React.createElement("div", { className: "flex items-center justify-between gap-2" },
                                            React.createElement("div", { className: "font-medium text-stone-800 text-sm truncate min-w-0" }, r.client),
                                            !isToday && React.createElement("span", { className: "text-[10px] text-stone-500 font-semibold shrink-0" }, "Prazo expirado")),
                                        React.createElement("div", { className: "text-[11px] text-stone-500" },
                                            formatDatePT(r.date),
                                            " \u00B7 ",
                                            r.market,
                                            r.oldCode ? ` · ${r.oldCode}` : "")));
                                })))),
                            React.createElement("div", null,
                                React.createElement("div", { className: "text-xs font-bold text-stone-400 uppercase tracking-wide mb-2" },
                                    "Hist\u00F3rico (",
                                    ordersTabData.history.length,
                                    ")"),
                                ordersTabData.history.length === 0 ? (React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 shadow-sm text-center text-stone-400 text-sm py-8" }, "Sem encomendas neste per\u00EDodo.")) : (React.createElement("div", { className: "flex flex-col gap-2" }, ordersTabData.history.map((r, i) => {
                                    const isToday = r.date === todayISO();
                                    const Wrapper = isToday ? "button" : "div";
                                    return (React.createElement(Wrapper, { key: i, onClick: isToday ? () => { setOrderEditorTarget({ clientId: r.clientId, orderKey: r.orderKey || r.clientId, date: r.date, isExisting: true, orderTimestamp: r.orderTimestamp || null, orderNumber: r.orderNumber || null }); setDraftOrderItems(r.orderItems || []); setOrderProductSearch(""); setOrderBrandFilter(""); setOrderGroupFilter(""); setShowCustomItem(false); setCustomItemName(""); setQtyDrafts({}); setOrderContactPhone(r.contactPhone || ""); } : undefined, className: `w-full text-left rounded-2xl p-4 shadow-md text-white ${isToday ? "bg-stone-900" : "bg-stone-700 opacity-90"}` },
                                        React.createElement("div", { className: "flex items-center justify-between gap-2" },
                                            React.createElement("div", { className: "min-w-0" },
                                                React.createElement("div", { className: "text-stone-400 text-[11px]" }, formatDatePT(r.date) + (r.orderTimestamp ? " · " + formatTimeLocal(r.orderTimestamp) : "")),
                                                React.createElement("div", { className: "text-base font-bold truncate" }, r.client)),
                                            React.createElement("span", { className: `text-[10px] font-bold px-2 py-1 rounded-full shrink-0 ${r.source === "whatsapp" ? "bg-emerald-500 text-white" : "bg-blue-600 text-white"}` }, r.source === "whatsapp" ? "Sem visita" : "Visita")),
                                        React.createElement("div", { className: "text-[11px] text-stone-400 mt-1" },
                                            r.market,
                                            r.oldCode ? ` · ${r.oldCode}` : ""),
                                        r.contactPhone && React.createElement("div", { className: "text-[11px] text-sky-400 mt-0.5" },
                                            "\uD83D\uDCDE ",
                                            r.contactPhone),
                                        React.createElement("div", { className: "mt-3 flex flex-col gap-1" }, (r.orderItems || []).map((it, j) => (React.createElement("div", { key: j, className: "flex items-start justify-between gap-2 text-xs bg-stone-800 rounded-lg px-2.5 py-1.5" },
                                            React.createElement("span", { className: "min-w-0" },
                                                it.product,
                                                " \u00D7 ",
                                                it.quantity),
                                            React.createElement("span", { className: "text-stone-300 shrink-0" },
                                                it.valueKz.toLocaleString("pt-PT"),
                                                " Kz"))))),
                                        React.createElement("div", { className: "mt-3 pt-3 border-t border-stone-700 flex items-center justify-between" },
                                            React.createElement("span", { className: "text-xs text-stone-400 font-semibold uppercase tracking-wide" }, "Total"),
                                            React.createElement("span", { className: "text-lg font-bold text-amber-400" },
                                                r.orderTotal.toLocaleString("pt-PT"),
                                                " Kz")),
                                        !isToday && React.createElement("div", { className: "text-[10px] text-stone-400 mt-2 text-center" }, "S\u00F3 leitura \u2014 fora do prazo de edi\u00E7\u00E3o")));
                                }))))))));
                })(),
                repTab === "metas" && activeRep && React.createElement(MetasWithRank, { scope: { kind: "seller", name: activeRep.name } }),
                repTab === "dividas" && activeRep && React.createElement(DebtsView, { scope: { kind: "seller", name: activeRep.name } }),
                repTab === "relatorio" && (React.createElement("div", { className: "p-4 flex flex-col gap-3" },
                    React.createElement("div", { className: "grid grid-cols-2 gap-2" },
                        React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 p-4 text-center shadow-sm" },
                            React.createElement("div", { className: "text-2xl font-bold text-emerald-600" },
                                percentVisited,
                                "%"),
                            React.createElement("div", { className: "text-[11px] text-stone-500 mt-1" }, "Visitas conclu\u00EDdas"),
                            React.createElement("div", { className: "text-[10px] text-stone-400" },
                                visitedCount,
                                " de ",
                                totalToday)),
                        React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 p-4 text-center shadow-sm" },
                            React.createElement("div", { className: "text-2xl font-bold text-blue-700" },
                                percentOrders,
                                "%"),
                            React.createElement("div", { className: "text-[11px] text-stone-500 mt-1" }, "Pedidos por visita"),
                            React.createElement("div", { className: "text-[10px] text-stone-400" },
                                ordersCount,
                                " de ",
                                visitedCount))))))));
    }
    if (screen === "sup-pick") {
        return React.createElement(LoginPicker, { mode: "sup", pickRoster, metasTeam, tab: loginTab, setTab: setLoginTab, group: null, setGroup: () => { },
            onPickSup: (sup) => beginSupAuth(sup), onBack: () => setScreen("home") });
    }
    if (screen === "sup-dash") {
        const totalReps = (roster[activeSupervisor] || []).length;
        const totalClientsToday = supDashData.reduce((a, r) => a + r.total, 0);
        const totalDone = supDashData.reduce((a, r) => a + r.visited + r.skipped + r.extraVisited, 0);
        const supVisitedToday = Object.values(supDayEntries).filter((v) => v.status === "visited").length;
        const supOrdersToday = Object.values(supDayEntries).filter((v) => v.status === "visited" && v.order === "Sim").length;
        const supPercentOrders = supVisitedToday ? Math.round((supOrdersToday / supVisitedToday) * 100) : 0;
        const tabs = [
            { id: "equipa", label: "Equipa", Icon: Users },
            ...(clients.some((c) => c.supervisor === activeSupervisor && c.dayOfWeek) ? [{ id: "equipa-rotas", label: "Rotas", Icon: CalendarIcon }] : []),
            ...((!adminAuthed || isTestSession) ? [{ id: "visitas", label: "Visitas", Icon: MapPin }] : []),
            ...((!adminAuthed || isTestSession) ? [{ id: "encomendas", label: "Encomendas", Icon: ShoppingCart }] : []),
            { id: "metas", label: "Metas", Icon: BarChart2 },
            { id: "dividas", label: "Dívidas", Icon: Wallet },
            { id: "cumprimento", label: "Cumprimento", Icon: Package },
        ];
        const effectiveSupTab = supTab === "relatorio" ? "relatorio" : (tabs.some((t) => t.id === supTab) ? supTab : "equipa");
        return (React.createElement("div", { className: "min-h-full bg-stone-100" },
            React.createElement("div", { className: "sticky top-0 z-20 bg-white shadow-sm" },
                React.createElement("div", { className: "bg-blue-900 text-white px-3 pb-2 flex items-center gap-2", style: { paddingTop: "max(env(safe-area-inset-top), 0.5rem)" } },
                    React.createElement("button", { onClick: () => { setIsTestSession(false); setScreen(adminAuthed ? "admin-panel" : (remembered ? "home" : "sup-pick")); }, className: "p-1 -ml-1" },
                        React.createElement(ChevronLeft, { size: 22 })),
                    React.createElement("span", { className: "font-semibold text-sm" }, "Voltar")),
                React.createElement("div", { className: "px-4 pt-3 pb-3" },
                    React.createElement("div", { className: "bg-stone-900 rounded-2xl p-4 shadow-md text-white" },
                        React.createElement("div", { className: "text-stone-400 text-xs" }, getGreeting()),
                        React.createElement("div", { className: "text-2xl font-bold mt-0.5" }, activeSupervisor),
                        React.createElement("div", { className: "mt-3 inline-flex items-center gap-2 bg-amber-500 text-stone-900 rounded-full px-3 py-1 text-xs font-bold" },
                            React.createElement("span", null, DAY_PT[dayName] || dayName),
                            React.createElement("span", { className: "opacity-60" }, "\u00B7"),
                            React.createElement("span", null,
                                totalReps,
                                " vendedores")),
                        React.createElement("button", { onClick: () => setSupTab("relatorio"), className: "w-full grid grid-cols-2 gap-2 mt-4 text-left" },
                            React.createElement("div", { className: `bg-stone-800 rounded-xl p-3 ${effectiveSupTab === "relatorio" ? "ring-2 ring-amber-400" : ""}` },
                                React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Visitas hoje"),
                                React.createElement("div", { className: "text-xl font-bold mt-1" },
                                    totalClientsToday ? totalDone + "/" + totalClientsToday : totalDone)),
                            React.createElement("div", { className: `bg-stone-800 rounded-xl p-3 ${effectiveSupTab === "relatorio" ? "ring-2 ring-amber-400" : ""}` },
                                React.createElement("div", { className: "text-[10px] text-stone-400 uppercase tracking-wide font-semibold" }, "Vendedores"),
                                React.createElement("div", { className: "text-xl font-bold mt-1 text-amber-400" }, totalReps))),
                        React.createElement("div", { className: "text-center text-[10px] text-stone-500 mt-2" }, "Toque para ver o relat\u00F3rio"),
                        mtCardTiles(tabs, effectiveSupTab, setSupTab))),
                supInProgressClientId && !adminAuthed && (() => {
                    const inProgressClientObj = clientsForLookup.find((c) => c.id === supInProgressClientId);
                    const rec = supDayEntries[supInProgressClientId];
                    return (React.createElement("button", { onClick: () => { setSupTab("visitas"); setExpandedSpotClient(supInProgressClientId); scrollToCard(supInProgressClientId); }, className: "w-full bg-sky-100 border-t border-b border-sky-300 px-4 py-2 flex items-center justify-between text-left" },
                        React.createElement("div", { className: "flex items-center gap-2 min-w-0" },
                            React.createElement("span", { className: "w-2 h-2 rounded-full bg-sky-600 shrink-0 animate-pulse" }),
                            React.createElement("div", { className: "min-w-0" },
                                React.createElement("div", { className: "text-[10px] text-sky-700 font-bold uppercase tracking-wide" }, "Visita em curso"),
                                React.createElement("div", { className: "text-sm text-sky-900 font-semibold truncate" }, (inProgressClientObj === null || inProgressClientObj === void 0 ? void 0 : inProgressClientObj.name) || supInProgressClientId))),
                        React.createElement("div", { className: "text-[10px] text-sky-700 shrink-0" }, (rec === null || rec === void 0 ? void 0 : rec.startTime) ? formatTimeLocal(rec.startTime) : "")));
                })()),
            React.createElement("div", { className: "bg-stone-100" },
                (effectiveSupTab === "visitas" || (effectiveSupTab === "encomendas" && !orderEditorTarget)) && focusBanner,
                effectiveSupTab === "equipa" && (React.createElement(React.Fragment, null,
                    React.createElement("div", { className: "bg-emerald-50 border-b border-emerald-200 px-4 py-2 text-xs text-emerald-800" }, "Dados em tempo real \u2014 atualiza automaticamente quando os vendedores registam visitas."),
                    clients.some((c) => c.weekLabel) && (React.createElement("div", { className: "bg-white border-b border-stone-200 px-4 py-3 flex items-center justify-between gap-3" },
                        React.createElement("div", null,
                            React.createElement("div", { className: "text-xs text-stone-500" }, "Semana atual (ciclo de 2 semanas)"),
                            React.createElement("div", { className: "font-semibold text-stone-800" }, weekLabel)),
                        React.createElement("button", { onClick: toggleWeekLabel, className: "text-xs bg-blue-900 text-white px-3 py-2 rounded-lg font-semibold" },
                            "Mudar para ",
                            weekLabel === "Week A" ? "Week B" : "Week A"))),
                    React.createElement("div", { className: "px-4 py-3" },
                        React.createElement("div", { className: "text-sm text-stone-600" }, totalClientsToday ? totalDone + " de " + totalClientsToday + " visitas feitas hoje" : totalDone + " visitas feitas hoje (sem rota fixa)")),
                    React.createElement("div", { className: "px-4 flex flex-col gap-3" },
                        supDashLoading && supDashData.length === 0 && React.createElement("div", { className: "text-center text-stone-400 text-sm py-6" }, "A carregar..."),
                        supDashData.map((r) => {
                            const isOpen = expandedRepSlug === r.rep.slug;
                            return (React.createElement("div", { key: r.rep.slug, className: "bg-white rounded-xl border border-stone-200 shadow-sm overflow-hidden" },
                                React.createElement("button", { className: "w-full text-left p-3", onClick: () => setExpandedRepSlug(isOpen ? null : r.rep.slug) },
                                    React.createElement("div", { className: "flex items-center justify-between mb-1.5" },
                                        React.createElement("div", { className: "font-medium text-stone-800 text-sm" }, r.rep.name,
                                            r.inProgress > 0 && React.createElement("span", { className: "ml-2 inline-flex items-center text-[10px] font-bold text-sky-700 bg-sky-50 border border-sky-200 rounded px-1.5 py-0.5 align-middle" }, "\u25CF EM VISITA")),
                                        React.createElement("div", { className: "text-xs text-stone-500 flex items-center gap-1.5" },
                                            r.total ? r.visited + r.skipped + "/" + r.total : (r.extraVisited + (r.extraVisited === 1 ? " visita hoje" : " visitas hoje")),
                                            r.total > 0 && r.extraVisited > 0 && React.createElement("span", { className: "text-sky-600 font-semibold" },
                                                "+",
                                                r.extraVisited,
                                                " fora da rota"))),
                                    React.createElement("div", { className: "w-full h-1.5 bg-stone-100 rounded-full overflow-hidden flex mb-2" },
                                        React.createElement("div", { className: "h-full bg-emerald-500", style: { width: `${r.total ? (r.visited / r.total) * 100 : 0}%` } }),
                                        React.createElement("div", { className: "h-full bg-rose-400", style: { width: `${r.total ? (r.skipped / r.total) * 100 : 0}%` } })),
                                    React.createElement("div", { className: "flex gap-3 text-[11px] text-stone-400" },
                                        React.createElement("span", { className: "text-emerald-600 font-medium" },
                                            r.visited,
                                            " visitados"),
                                        React.createElement("span", { className: "text-rose-500 font-medium" },
                                            r.skipped,
                                            " n\u00E3o visitados"),
                                        React.createElement("span", null,
                                            r.total - r.visited - r.skipped,
                                            " pendentes")),
                                    React.createElement("div", { className: "text-[10px] text-blue-700 mt-1.5" }, isOpen ? "Ocultar clientes ▲" : "Ver clientes ▼")),
                                isOpen && (React.createElement("div", { className: "border-t border-stone-100 bg-stone-50 px-3 py-2 flex flex-col gap-1.5" },
                                    r.repClients.length === 0 && React.createElement("div", { className: "text-xs text-stone-400 py-2" }, "Sem clientes agendados hoje."),
                                    r.repClients.map((c) => {
                                        const rec = r.entries[c.id];
                                        const status = (rec === null || rec === void 0 ? void 0 : rec.status) || "pending";
                                        return (React.createElement("div", { key: c.id, className: "bg-white rounded-lg border border-stone-200 px-3 py-2 flex items-center justify-between gap-2" },
                                            React.createElement("div", { className: "min-w-0" },
                                                React.createElement("div", { className: "text-sm font-medium text-stone-800 truncate" }, c.name),
                                                React.createElement("div", { className: "text-[11px] text-stone-400" },
                                                    c.market,
                                                    c.oldCode ? ` · ${c.oldCode}` : ""),
                                                status === "visited" && (rec === null || rec === void 0 ? void 0 : rec.startTime) && (React.createElement("div", { className: "text-[11px] text-emerald-600 mt-0.5" },
                                                    formatTimeLocal(rec.startTime),
                                                    rec.endTime ? ` – ${formatTimeLocal(rec.endTime)}` : "",
                                                    rec.durationMinutes != null && ` · ${rec.durationMinutes} min`)),
                                                status === "in_progress" && (rec === null || rec === void 0 ? void 0 : rec.startTime) && (React.createElement("div", { className: "text-[11px] text-sky-600 mt-0.5" },
                                                    "Em curso desde ",
                                                    formatTimeLocal(rec.startTime))),
                                                (rec === null || rec === void 0 ? void 0 : rec.gpsSkipped) && (React.createElement("div", { className: "text-[11px] text-amber-600 mt-0.5 font-semibold" }, "\u26A0 Sem localiza\u00E7\u00E3o (zona sem sinal)"))),
                                            React.createElement(StatusChip, { status: status })));
                                    }),
                                    (() => {
                                        const scheduledIds = new Set(r.repClients.map((c) => c.id));
                                        const extraIds = Object.keys(r.entries || {}).filter((id) => { var _a; const st = (_a = r.entries[id]) === null || _a === void 0 ? void 0 : _a.status; return !scheduledIds.has(id) && (st === "visited" || st === "in_progress"); });
                                        if (extraIds.length === 0)
                                            return null;
                                        return (React.createElement(React.Fragment, null,
                                            React.createElement("div", { className: "text-[10px] font-bold text-sky-600 uppercase tracking-wide mt-2 mb-0.5" }, "Visitas fora da rota"),
                                            extraIds.map((id) => {
                                                const c = clients.find((cl) => cl.id === id);
                                                const rec = r.entries[id];
                                                return (React.createElement("div", { key: id, className: "bg-sky-50 rounded-lg border border-sky-200 px-3 py-2 flex items-center justify-between gap-2" },
                                                    React.createElement("div", { className: "min-w-0" },
                                                        React.createElement("div", { className: "text-sm font-medium text-stone-800 truncate" }, c ? c.name : id),
                                                        React.createElement("div", { className: "text-[11px] text-stone-400" }, c === null || c === void 0 ? void 0 :
                                                            c.market,
                                                            (c === null || c === void 0 ? void 0 : c.oldCode) ? ` · ${c.oldCode}` : ""),
                                                        (rec === null || rec === void 0 ? void 0 : rec.startTime) && (React.createElement("div", { className: "text-[11px] mt-0.5 " + (rec.status === "in_progress" ? "text-sky-600" : "text-emerald-600") },
                                                            rec.status === "in_progress" ? "Em curso desde " : "",
                                                            formatTimeLocal(rec.startTime),
                                                            rec.endTime ? ` – ${formatTimeLocal(rec.endTime)}` : "",
                                                            rec.durationMinutes != null && ` · ${rec.durationMinutes} min`))),
                                                    React.createElement(StatusChip, { status: rec && rec.status === "in_progress" ? "in_progress" : "visited" })));
                                            })));
                                    })()))));
                        }),
                        supDashData.length === 0 && React.createElement("div", { className: "text-center text-stone-400 text-sm py-6" }, "Sem vendedores nesta equipa.")),
                    adminAuthed && (React.createElement("div", { className: "px-4 mt-6 pb-4" },
                        React.createElement("div", { className: "text-xs font-bold text-stone-400 uppercase tracking-wide mb-2" }, "Gerir PINs da equipa"),
                        React.createElement("div", { className: "flex flex-col gap-2" }, (roster[activeSupervisor] || []).map((rep) => (React.createElement("div", { key: rep.slug, className: "bg-white border border-stone-200 rounded-xl shadow-sm p-3 flex items-center justify-between" },
                            React.createElement("div", null,
                                React.createElement("div", { className: "font-medium text-sm text-stone-800" }, rep.name),
                                React.createElement("div", { className: "text-xs text-stone-400" }, pins[rep.slug] ? "PIN definido" : "Ainda sem PIN")),
                            pins[rep.slug] && React.createElement("button", { onClick: () => resetPinFor(rep.slug), className: "text-xs bg-rose-600 text-white px-3 py-2 rounded-lg font-semibold active:bg-rose-700" }, "Repor PIN"))))))))),
                effectiveSupTab === "equipa-rotas" && (() => {
                    const teamReps = roster[activeSupervisor] || [];
                    const selectedRep = teamReps.find((r) => r.slug === supRouteRepSlug) || teamReps[0] || null;
                    const supWeeklyRoute = selectedRep ? buildWeeklyRoute(selectedRep.name, clients) : null;
                    return (React.createElement(React.Fragment, null,
                        React.createElement("div", { className: "bg-emerald-50 border-b border-emerald-200 px-4 py-2 text-xs text-emerald-800" }, "A rota completa da semana de cada vendedor — a mesma vista que o vendedor vê no seu telemóvel."),
                        teamReps.length === 0 ? (React.createElement("div", { className: "text-center text-stone-400 text-sm py-6" }, "Sem vendedores nesta equipa.")) : (React.createElement("div", { className: "p-4" },
                            React.createElement("select", { value: (selectedRep && selectedRep.slug) || "", onChange: (e) => { setSupRouteRepSlug(e.target.value); setSupRouteExpandedDay(null); }, className: "w-full border border-stone-200 rounded-lg p-2.5 text-sm bg-white mb-3 font-medium" }, teamReps.map((r) => React.createElement("option", { key: r.slug, value: r.slug }, r.name))),
                            supWeeklyRoute && (React.createElement(React.Fragment, null,
                                supWeeklyRoute.type === "two-week" && (React.createElement("div", { className: "flex gap-2 mb-3" }, ["Week A", "Week B"].map((w) => (React.createElement("button", { key: w, onClick: () => setSupRouteViewWeek(w), className: `flex-1 py-2 rounded-lg text-sm font-semibold border ${supRouteViewWeek === w ? "bg-blue-900 text-white border-blue-900" : "bg-white text-stone-600 border-stone-200"}` }, w))))),
                                React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 overflow-hidden shadow-sm" }, (supWeeklyRoute.type === "single" ? supWeeklyRoute.days : (supRouteViewWeek === "Week A" ? supWeeklyRoute.weekA : supWeeklyRoute.weekB)).map((d, i, arr) => {
                                    const isToday = d.day === dayName;
                                    const isOpen = supRouteExpandedDay === d.day;
                                    return (React.createElement("div", { key: d.day, className: i < arr.length - 1 ? "border-b border-stone-100" : "" },
                                        React.createElement("button", { onClick: () => setSupRouteExpandedDay(isOpen ? null : d.day), className: `w-full text-left p-3 flex items-center justify-between ${isToday ? "bg-amber-50" : ""}` },
                                            React.createElement("div", null,
                                                React.createElement("div", { className: "text-sm font-semibold text-stone-800 flex items-center gap-2" },
                                                    DAY_PT[d.day],
                                                    isToday && React.createElement("span", { className: "text-[10px] bg-blue-900 text-white px-1.5 py-0.5 rounded font-bold" }, "HOJE")),
                                                React.createElement("div", { className: "text-xs text-stone-500" }, d.market || "—")),
                                            React.createElement("div", { className: "text-xs text-stone-400" },
                                                d.clients.length,
                                                " clientes")),
                                        isOpen && (React.createElement("div", { className: "bg-stone-50 border-t border-stone-100 px-3 py-2 flex flex-col gap-2" },
                                            d.clients.length === 0 && React.createElement("div", { className: "text-xs text-stone-400 py-1" }, "Sem clientes."),
                                            d.clients.map((c) => (React.createElement("div", { key: c.id, className: "bg-white rounded-lg border border-stone-200 px-3 py-2" },
                                                React.createElement("div", { className: "text-sm font-semibold text-stone-800" }, c.name),
                                                React.createElement("div", { className: "flex items-center gap-1.5 mt-1 flex-wrap" },
                                                    React.createElement("span", { className: "text-[10px] font-semibold bg-blue-50 text-blue-700 border border-blue-100 rounded px-1.5 py-0.5" }, c.market),
                                                    c.oldCode && (React.createElement("span", { className: "text-[10px] font-mono font-semibold bg-stone-100 text-stone-500 border border-stone-200 rounded px-1.5 py-0.5" },
                                                        c.oldCode ? `PV:${c.oldCode}` : "",
                                                        c.oldCode && c.id ? " " : "",
                                                        c.id ? `SAP:${c.id}` : ""))))))))));
                                }))))))));
                })(),
                effectiveSupTab === "visitas" && (!adminAuthed || isTestSession) && (() => {
                    const renderSpotClientCard = (client) => {
                        const rec = supDayEntries[client.id];
                        const status = (rec === null || rec === void 0 ? void 0 : rec.status) || "pending";
                        const isOpen = expandedSpotClient === client.id;
                        const borderColor = status === "visited" ? "border-emerald-500" : status === "in_progress" ? "border-sky-500" : "border-stone-200";
                        return (React.createElement("div", { key: client.id, id: "client-card-" + client.id, className: `bg-white rounded-xl border-l-4 ${borderColor} border border-stone-200 overflow-hidden shadow-sm` },
                            React.createElement("button", { className: "w-full text-left p-3 flex items-start justify-between gap-2", onClick: () => { setExpandedSpotClient(isOpen ? null : client.id); setDraftSpotNote((rec === null || rec === void 0 ? void 0 : rec.notes) || ""); setDraftSpotOrder((rec === null || rec === void 0 ? void 0 : rec.order) || null); setDraftSpotPayment((rec === null || rec === void 0 ? void 0 : rec.payment) || null); setLocationError(null); } },
                                React.createElement("div", null,
                                    React.createElement("div", { className: "font-medium text-stone-800 text-sm leading-snug" }, client.name),
                                    (client.oldCode || client.id) && React.createElement("div", { className: "text-[11px] text-stone-400 mt-0.5" },
                                        client.oldCode && `Primavera: ${client.oldCode}`,
                                        client.oldCode && client.id ? " · " : "",
                                        client.id && `SAP: ${client.id}`),
                                    client.id && React.createElement(MtDebtBadge, { row: routeAging[mtCode(client.id)] }),
                                    React.createElement("div", { className: "text-xs text-stone-500 mt-1" }, client.salesperson),
                                    client.phone && React.createElement("a", { href: `tel:${client.phone}`, onClick: (e) => e.stopPropagation(), className: "text-xs text-blue-600 flex items-center gap-1 mt-1" },
                                        React.createElement(Phone, { size: 11 }),
                                        " ",
                                        client.phone)),
                                status === "visited" && React.createElement("span", { className: "inline-flex items-center gap-1 text-emerald-700 bg-emerald-50 border border-emerald-200 px-2 py-0.5 rounded text-xs font-semibold shrink-0" },
                                    React.createElement(CheckCircle2, { size: 13 }),
                                    " Visitado"),
                                status === "in_progress" && React.createElement("span", { className: "inline-flex items-center gap-1 text-sky-700 bg-sky-50 border border-sky-200 px-2 py-0.5 rounded text-xs font-semibold shrink-0" }, "Em curso")),
                            isOpen && (React.createElement("div", { className: "border-t border-stone-100 p-3 flex flex-col gap-2 bg-stone-50" },
                                client.id && React.createElement(MtDebtBox, { row: routeAging[mtCode(client.id)] }),
                                React.createElement("textarea", { value: draftSpotNote, onChange: (e) => setDraftSpotNote(e.target.value), placeholder: "Notas da visita de verifica\u00E7\u00E3o...", className: "w-full border border-stone-200 rounded p-2 text-sm resize-none", rows: 2 }),
                                React.createElement(YesNoToggle, { label: "Fez pedido?", value: draftSpotOrder, onChange: setDraftSpotOrder }),
                                (rec === null || rec === void 0 ? void 0 : rec.closed) && React.createElement("div", { className: "text-xs font-semibold text-rose-700 bg-rose-50 border border-rose-200 rounded p-2" }, "Marcado como: " + (MT_CLOSED_LABEL[rec.closed] || rec.closed)),
                                React.createElement(YesNoToggle, { label: "Fez pagamento?", value: draftSpotPayment, onChange: setDraftSpotPayment }),
                                status === "in_progress" && focusNames.length > 0 && React.createElement(MtFocusCheck, { names: focusNames, value: rec && rec.focus, onChange: (arr) => saveSupVisitEntry(client.id, Object.assign({}, supDayEntries[client.id] || {}, { focus: arr })), last: null }),
                                status === "in_progress" && !focusOk(rec) && React.createElement(MtFocusNeed, { names: focusNames, value: rec && rec.focus }),
                                status === "visited" && !(rec && rec.closed) && React.createElement(MtFocusSummary, { arr: rec && rec.focus }),
                                status === "in_progress" ? (React.createElement(React.Fragment, null,
                                    React.createElement("div", { className: "text-xs text-sky-700 bg-sky-50 border border-sky-200 rounded p-2" },
                                        "Visita iniciada \u00E0s ",
                                        (rec === null || rec === void 0 ? void 0 : rec.startTime) ? formatTimeLocal(rec.startTime) : ""),
                                    React.createElement("div", { className: "flex gap-2 mt-1" },
                                        React.createElement("button", { onClick: () => finishSupVisit(client), disabled: !focusOk(rec), className: "flex-1 bg-emerald-600 disabled:bg-stone-300 text-white rounded-lg py-2.5 text-sm font-semibold flex items-center justify-center gap-1 active:bg-emerald-700" },
                                            React.createElement(MapPin, { size: 15 }),
                                            " Terminar Visita"),
                                        React.createElement("button", { onClick: () => cancelSupInProgress(client), className: "flex-1 bg-stone-200 text-stone-600 rounded-lg py-2.5 text-sm font-semibold active:bg-stone-300" }, "Cancelar")),
                                    React.createElement(MtClosedButtons, { onMark: (k) => closeSupVisit(client, k) }))) : (React.createElement(React.Fragment, null,
                                    supInProgressClientId && supInProgressClientId !== client.id && (React.createElement("div", { className: "text-xs text-amber-700 bg-amber-50 border border-amber-200 rounded p-2" }, "Termine a visita em curso antes de iniciar outra.")),
                                    renderLocationHelp(client.id, expandedSpotClient),
                                    React.createElement("button", { onClick: () => startSupVisit(client), disabled: gpsCapturing || !!(supInProgressClientId && supInProgressClientId !== client.id), className: "w-full bg-blue-900 disabled:bg-stone-300 disabled:cursor-not-allowed text-white rounded-lg py-2.5 text-sm font-semibold flex items-center justify-center gap-1 active:bg-blue-950 mt-1" }, gpsCapturing ? "A obter localização..." : (React.createElement(React.Fragment, null,
                                        React.createElement(MapPin, { size: 15 }),
                                        " ",
                                        status === "visited" ? "Iniciar nova visita" : "Iniciar Visita"))),
                                    React.createElement("div", { className: "text-[10px] text-stone-400 text-center mt-1" }, "\uD83D\uDCCD A localiza\u00E7\u00E3o \u00E9 necess\u00E1ria para iniciar a visita. Pode demorar mais tempo sem rede."))),
                                status === "visited" && (rec === null || rec === void 0 ? void 0 : rec.durationMinutes) != null && (React.createElement("div", { className: "text-xs text-emerald-700 font-medium" },
                                    "\u00DAltima visita: ",
                                    rec.durationMinutes,
                                    " min"))))));
                    };
                    const supPinnedClient = supInProgressClientId ? clientsForLookup.find((c) => c.id === supInProgressClientId) : null;
                    return (React.createElement(React.Fragment, null,
                        React.createElement("div", { className: "p-4 pb-2 flex flex-col gap-2" },
                            React.createElement("input", { type: "text", value: spotSearch, onChange: (e) => setSpotSearch(e.target.value), placeholder: "Procurar por cliente, c\u00F3digo, mercado ou vendedor...", className: "w-full border border-stone-300 rounded-lg p-3 text-sm" }),
                            React.createElement("select", { value: spotMarketFilter, onChange: (e) => setSpotMarketFilter(e.target.value), className: "w-full border border-stone-300 rounded-lg p-3 text-sm bg-white" },
                                React.createElement("option", { value: "" }, "Todos os mercados"),
                                spotTeamMarkets.map((m) => React.createElement("option", { key: m, value: m }, m)))),
                        supPinnedClient && (React.createElement("div", { className: "px-4" },
                            React.createElement("div", { className: "text-xs font-bold text-sky-700 uppercase tracking-wide mb-1" }, "Visita em curso"),
                            React.createElement("div", { className: "mb-2" }, renderSpotClientCard(supPinnedClient)))),
                        React.createElement(MtSupWeekList, { team: spotTeamAll, shown: spotCheckClients, filtered: !!(spotSearch.trim() || spotMarketFilter), weekIds: supWeek.key === slugify(activeSupervisor || "") + "|" + todayISO() ? supWeek.ids : null, todayEntries: supDayEntries, inProgressId: supInProgressClientId, renderCard: renderSpotClientCard, day: dayName, weekLabel, list: clientsForLookup })));
                })(),
                effectiveSupTab === "encomendas" && (!adminAuthed || isTestSession) && (() => {
                    const editorClient = orderEditorTarget ? clientsForLookup.find((c) => c.id === orderEditorTarget.clientId) : null;
                    if (orderEditorTarget) {
                        return (React.createElement("div", { className: "p-4 flex flex-col gap-3" },
                            React.createElement("button", { onClick: () => { setOrderEditorTarget(null); setDraftOrderItems([]); setOrderProductSearch(""); setOrderBrandFilter(""); setOrderGroupFilter(""); setShowCustomItem(false); setCustomItemName(""); setQtyDrafts({}); setOrderContactPhone(""); }, className: "text-xs text-blue-700 font-semibold self-start" }, "\u2190 Voltar"),
                            React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 shadow-sm p-3" },
                                React.createElement("div", { className: "font-semibold text-stone-800 text-sm" }, editorClient ? editorClient.name : orderEditorTarget.clientId),
                                React.createElement("div", { className: "text-xs text-stone-500" }, editorClient === null || editorClient === void 0 ? void 0 :
                                    editorClient.market,
                                    (editorClient === null || editorClient === void 0 ? void 0 : editorClient.oldCode) ? ` · Primavera: ${editorClient.oldCode}` : "",
                                    (editorClient === null || editorClient === void 0 ? void 0 : editorClient.id) ? ` · SAP: ${editorClient.id}` : "",
                                    " \u00B7 ",
                                    formatDatePT(orderEditorTarget.date))),
                            React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 shadow-sm p-3" },
                                React.createElement("div", { className: "text-xs font-semibold text-stone-600 mb-1.5" }, "Telefone de contacto (se n\u00E3o for o cliente a atender)"),
                                React.createElement("input", { type: "tel", value: orderContactPhone, onChange: (e) => setOrderContactPhone(e.target.value), placeholder: "Ex: nome do gerente + n\u00FAmero", className: "w-full border border-stone-200 rounded p-2 text-sm bg-white" })),
                            renderFocusOrderCard(),
                            React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 shadow-sm p-3" },
                                React.createElement("div", { className: "text-xs font-semibold text-stone-600 mb-2" }, "Adicionar produtos"),
                                React.createElement("div", { className: "flex gap-1.5 mb-1.5" },
                                    React.createElement("select", { value: orderBrandFilter, onChange: (e) => { setOrderBrandFilter(e.target.value); setOrderGroupFilter(""); }, className: "flex-1 border border-stone-200 rounded p-2 text-xs bg-white" },
                                        React.createElement("option", { value: "" }, "Todas as marcas"),
                                        productBrands.map((b) => React.createElement("option", { key: b, value: b }, b))),
                                    React.createElement("select", { value: orderGroupFilter, onChange: (e) => setOrderGroupFilter(e.target.value), className: "flex-1 border border-stone-200 rounded p-2 text-xs bg-white" },
                                        React.createElement("option", { value: "" }, "Todas as categorias"),
                                        productGroups.map((g) => React.createElement("option", { key: g, value: g }, g)))),
                                React.createElement("input", { type: "text", value: orderProductSearch, onChange: (e) => setOrderProductSearch(e.target.value), placeholder: "Procurar produto...", className: "w-full border border-stone-200 rounded p-2 text-sm mb-2" }),
                                (orderGroupFilter || orderProductSearch.trim()) ? (React.createElement("div", { className: "max-h-56 overflow-y-auto overscroll-contain flex flex-col gap-1.5" }, productOptions
                                    .filter((p) => p.name !== "Outro")
                                    .filter((p) => !orderBrandFilter || p.brand === orderBrandFilter)
                                    .filter((p) => !orderGroupFilter || p.group === orderGroupFilter)
                                    .filter((p) => !orderProductSearch.trim() || p.name.toLowerCase().includes(orderProductSearch.trim().toLowerCase()))
                                    .slice(0, 20)
                                    .map((p) => {
                                    const existing = draftOrderItems.find((it) => it.product === p.name);
                                    return (React.createElement("div", { key: p.name, className: `flex items-center justify-between gap-2 rounded-lg p-2 ${existing ? "bg-blue-50 border border-blue-200" : "bg-stone-50"}` },
                                        React.createElement("div", { className: "min-w-0" },
                                            React.createElement("div", { className: "text-sm text-stone-800 leading-snug" }, p.name),
                                            p.price > 0 && React.createElement("div", { className: "text-[10px] text-stone-400" },
                                                p.price.toLocaleString("pt-PT"),
                                                " Kz/unidade")),
                                        React.createElement("input", { type: "number", min: "0", placeholder: "Qtd", value: p.name in qtyDrafts ? qtyDrafts[p.name] : (existing ? existing.quantity : ""), onChange: (e) => setQtyDrafts((d) => (Object.assign(Object.assign({}, d), { [p.name]: e.target.value }))), onBlur: (e) => commitQtyDraft(p.name, e.target.value), className: `w-16 text-sm font-bold text-center border rounded p-1.5 shrink-0 ${existing ? "text-blue-900 border-blue-300 bg-white" : "text-stone-600 border-stone-300 bg-white"}` })));
                                }))) : (React.createElement("div", { className: "text-center text-xs text-stone-400 py-6 border border-dashed border-stone-200 rounded-lg" }, "Escolha uma categoria ou pesquise para ver os produtos")),
                                React.createElement("button", { onClick: () => setShowCustomItem(!showCustomItem), className: "text-xs text-blue-700 font-semibold mt-2" }, showCustomItem ? "Cancelar item personalizado" : "+ Item personalizado (fora da lista)"),
                                showCustomItem && (React.createElement("div", { className: "flex flex-col gap-1.5 mt-2 bg-stone-50 border border-stone-200 rounded-lg p-2" },
                                    React.createElement("input", { type: "text", value: customItemName, onChange: (e) => setCustomItemName(e.target.value), placeholder: "Nome do produto", className: "w-full border border-stone-200 rounded p-2 text-sm bg-white" }),
                                    React.createElement("div", { className: "flex gap-1.5" },
                                        React.createElement("input", { type: "number", min: "0", value: orderItemQty, onChange: (e) => setOrderItemQty(e.target.value), placeholder: "Qtd", className: "w-16 border border-stone-200 rounded p-2 text-sm bg-white" }),
                                        React.createElement("input", { type: "number", min: "0", value: orderItemValue, onChange: (e) => setOrderItemValue(e.target.value), placeholder: "Kz", className: "flex-1 border border-stone-200 rounded p-2 text-sm bg-white" }),
                                        React.createElement("button", { onClick: addCustomItem, className: "bg-blue-900 text-white rounded px-3 text-sm font-semibold" }, "Adicionar"))))),
                            draftOrderItems.length > 0 && (React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 shadow-sm overflow-hidden" },
                                React.createElement("div", { className: "px-3 py-2 bg-stone-50 border-b border-stone-200 text-xs font-bold text-stone-500 uppercase tracking-wide" }, "Resumo da encomenda"),
                                React.createElement("div", { className: "divide-y divide-stone-100" }, draftOrderItems.map((item, i) => (React.createElement("div", { key: i, className: "flex items-center justify-between px-3 py-2.5 gap-2" },
                                    React.createElement("div", { className: "min-w-0" },
                                        React.createElement("div", { className: "text-sm text-stone-800 leading-snug" }, item.product),
                                        React.createElement("div", { className: "text-[11px] text-stone-400" },
                                            item.quantity,
                                            " \u00D7 ",
                                            (item.quantity ? item.valueKz / item.quantity : 0).toLocaleString("pt-PT", { maximumFractionDigits: 0 }),
                                            " Kz")),
                                    React.createElement("div", { className: "flex items-center gap-2 shrink-0" },
                                        React.createElement("span", { className: "text-sm font-semibold text-stone-800" },
                                            item.valueKz.toLocaleString("pt-PT"),
                                            " Kz"),
                                        React.createElement("button", { onClick: () => removeOrderItem(i), className: "text-rose-500 font-bold text-lg leading-none px-1" }, "\u00D7")))))),
                                React.createElement("div", { className: "px-3 py-3 bg-blue-900 flex items-center justify-between" },
                                    React.createElement("span", { className: "text-sm font-semibold text-blue-100" }, "Total"),
                                    React.createElement("span", { className: "text-lg font-bold text-white" },
                                        orderItemsTotal.toLocaleString("pt-PT"),
                                        " Kz")))),
                            renderFocusReminder(),
                            React.createElement("button", { onClick: async () => {
                                    if (focusReminderNeeded && !focusPromptOpen) {
                                        setFocusPromptOpen(true);
                                        setTimeout(() => { const el = document.getElementById("focus-reminder"); if (el) el.scrollIntoView({ behavior: "smooth", block: "center" }); }, 80);
                                        return;
                                    }
                                    await saveOrderEntry(orderEditorTarget.orderKey, orderEditorTarget.clientId, orderEditorTarget.date, draftOrderItems, orderItemsTotal, orderContactPhone);
                                    setOrderEditorTarget(null);
                                    setDraftOrderItems([]);
                                    setOrderProductSearch("");
                                    setOrderBrandFilter("");
                                    setOrderGroupFilter("");
                                    setShowCustomItem(false);
                                    setCustomItemName("");
                                    setQtyDrafts({});
                                    setOrderContactPhone("");
                                    await refreshOrdersTabData();
                                }, disabled: draftOrderItems.length === 0, className: `w-full ${(focusReminderNeeded && focusPromptOpen) ? "bg-amber-600 active:bg-amber-700" : "bg-emerald-600 active:bg-emerald-700"} disabled:bg-stone-300 text-white rounded-lg py-3 font-semibold` }, (focusReminderNeeded && focusPromptOpen) ? "Guardar mesmo assim" : "Guardar encomenda"),
                            React.createElement("button", { onClick: () => exportOrderAsPDF({ date: orderEditorTarget.date, orderItems: draftOrderItems, orderTotal: orderItemsTotal, contactPhone: orderContactPhone, orderTimestamp: orderEditorTarget.orderTimestamp, orderNumber: orderEditorTarget.orderNumber }, editorClient || { name: orderEditorTarget.clientId }, screen === "rep-dash" ? activeRep === null || activeRep === void 0 ? void 0 : activeRep.name : activeSupervisor, screen === "rep-dash" ? "Vendedor" : "Supervisor", productCatalog), disabled: draftOrderItems.length === 0, className: "w-full bg-white border-2 border-blue-900 text-blue-900 disabled:border-stone-300 disabled:text-stone-400 rounded-lg py-3 font-semibold active:bg-blue-50" }, "Exportar PDF (Fatura Proforma)"),
                            orderEditorTarget.isExisting && (React.createElement("button", { onClick: async () => {
                                    if (!window.confirm("Tem a certeza que quer apagar esta encomenda? Esta ação não pode ser desfeita."))
                                        return;
                                    await deleteOrderEntry(orderEditorTarget.orderKey, orderEditorTarget.date);
                                    setOrderEditorTarget(null);
                                    setDraftOrderItems([]);
                                    setOrderProductSearch("");
                                    setOrderBrandFilter("");
                                    setOrderGroupFilter("");
                                    setShowCustomItem(false);
                                    setCustomItemName("");
                                    setQtyDrafts({});
                                    setOrderContactPhone("");
                                    await refreshOrdersTabData();
                                }, className: "w-full bg-white border-2 border-rose-500 text-rose-600 rounded-lg py-3 font-semibold active:bg-rose-50" }, "Apagar encomenda"))));
                    }
                    const freeQuery = orderFreeSearch.trim().toLowerCase();
                    const freeResults = freeQuery
                        ? orderableClients.filter((c) => c.name.toLowerCase().includes(freeQuery) || c.market.toLowerCase().includes(freeQuery) || String(c.oldCode || "").toLowerCase().includes(freeQuery) || String(c.id || "").includes(freeQuery))
                        : [];
                    return (React.createElement("div", { className: "p-4 flex flex-col gap-3" },
                        React.createElement("div", { className: "flex gap-2 items-end" },
                            React.createElement("div", { className: "flex-1 min-w-0" },
                                React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "De"),
                                React.createElement("input", { type: "date", value: ordersFromDate, max: ordersToDate, onChange: (e) => setOrdersFromDate(e.target.value), className: "w-full min-w-0 border border-stone-300 rounded-lg p-2 text-sm bg-white" })),
                            React.createElement("div", { className: "flex-1 min-w-0" },
                                React.createElement("label", { className: "text-[11px] text-stone-500 font-semibold" }, "At\u00E9"),
                                React.createElement("input", { type: "date", value: ordersToDate, min: ordersFromDate, max: todayISO(), onChange: (e) => setOrdersToDate(e.target.value), className: "w-full min-w-0 border border-stone-300 rounded-lg p-2 text-sm bg-white" }))),
                        React.createElement("div", null,
                            React.createElement("div", { className: "text-xs font-bold text-stone-400 uppercase tracking-wide mb-2" }, "Novo pedido (sem visita)"),
                            React.createElement("input", { type: "text", value: orderFreeSearch, onChange: (e) => setOrderFreeSearch(e.target.value), placeholder: "Procurar cliente por nome, c\u00F3digo ou mercado...", className: "w-full border border-stone-300 rounded-lg p-2.5 text-sm bg-white" }),
                            freeResults.length > 0 && (React.createElement("div", { className: "flex flex-col gap-1.5 mt-2" }, freeResults.slice(0, 8).map((c) => (React.createElement("button", { key: c.id, onClick: () => startNewStandaloneOrder(c), className: "w-full text-left bg-white border border-stone-200 rounded-lg p-2.5 text-sm active:bg-stone-50" },
                                React.createElement("div", { className: "font-medium text-stone-800" }, c.name),
                                React.createElement("div", { className: "text-[11px] text-stone-400" },
                                    c.market,
                                    c.oldCode ? ` · ${c.oldCode}` : ""))))))),
                        ordersTabData.loading ? (React.createElement("div", { className: "text-center text-stone-400 text-sm py-6" }, "A carregar...")) : (React.createElement(React.Fragment, null,
                            ordersTabData.pendingFill.length > 0 && (React.createElement("div", null,
                                React.createElement("div", { className: "text-xs font-bold text-amber-600 uppercase tracking-wide mb-2" },
                                    "Por preencher (",
                                    ordersTabData.pendingFill.length,
                                    ")"),
                                React.createElement("div", { className: "flex flex-col gap-2" }, ordersTabData.pendingFill.map((r, i) => {
                                    const isToday = r.date === todayISO();
                                    const Wrapper = isToday ? "button" : "div";
                                    return (React.createElement(Wrapper, { key: i, onClick: isToday ? () => { setOrderEditorTarget({ clientId: r.clientId, orderKey: r.clientId, date: r.date, isExisting: false }); setDraftOrderItems([]); setOrderProductSearch(""); setOrderBrandFilter(""); setOrderGroupFilter(""); setShowCustomItem(false); setCustomItemName(""); setQtyDrafts({}); setOrderContactPhone(""); } : undefined, className: `w-full text-left rounded-lg p-3 border ${isToday ? "bg-amber-50 border-amber-200" : "bg-stone-100 border-stone-200 opacity-70"}` },
                                        React.createElement("div", { className: "flex items-center justify-between gap-2" },
                                            React.createElement("div", { className: "font-medium text-stone-800 text-sm truncate min-w-0" }, r.client),
                                            !isToday && React.createElement("span", { className: "text-[10px] text-stone-500 font-semibold shrink-0" }, "Prazo expirado")),
                                        React.createElement("div", { className: "text-[11px] text-stone-500" },
                                            formatDatePT(r.date),
                                            " \u00B7 ",
                                            r.market,
                                            r.oldCode ? ` · ${r.oldCode}` : "")));
                                })))),
                            React.createElement("div", null,
                                React.createElement("div", { className: "text-xs font-bold text-stone-400 uppercase tracking-wide mb-2" },
                                    "Hist\u00F3rico (",
                                    ordersTabData.history.length,
                                    ")"),
                                ordersTabData.history.length === 0 ? (React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 shadow-sm text-center text-stone-400 text-sm py-8" }, "Sem encomendas neste per\u00EDodo.")) : (React.createElement("div", { className: "flex flex-col gap-2" }, ordersTabData.history.map((r, i) => {
                                    const isToday = r.date === todayISO();
                                    const Wrapper = isToday ? "button" : "div";
                                    return (React.createElement(Wrapper, { key: i, onClick: isToday ? () => { setOrderEditorTarget({ clientId: r.clientId, orderKey: r.orderKey || r.clientId, date: r.date, isExisting: true, orderTimestamp: r.orderTimestamp || null, orderNumber: r.orderNumber || null }); setDraftOrderItems(r.orderItems || []); setOrderProductSearch(""); setOrderBrandFilter(""); setOrderGroupFilter(""); setShowCustomItem(false); setCustomItemName(""); setQtyDrafts({}); setOrderContactPhone(r.contactPhone || ""); } : undefined, className: `w-full text-left rounded-2xl p-4 shadow-md text-white ${isToday ? "bg-stone-900" : "bg-stone-700 opacity-90"}` },
                                        React.createElement("div", { className: "flex items-center justify-between gap-2" },
                                            React.createElement("div", { className: "min-w-0" },
                                                React.createElement("div", { className: "text-stone-400 text-[11px]" }, formatDatePT(r.date) + (r.orderTimestamp ? " · " + formatTimeLocal(r.orderTimestamp) : "")),
                                                React.createElement("div", { className: "text-base font-bold truncate" }, r.client)),
                                            React.createElement("span", { className: `text-[10px] font-bold px-2 py-1 rounded-full shrink-0 ${r.source === "whatsapp" ? "bg-emerald-500 text-white" : "bg-blue-600 text-white"}` }, r.source === "whatsapp" ? "Sem visita" : "Visita")),
                                        React.createElement("div", { className: "text-[11px] text-stone-400 mt-1" },
                                            r.market,
                                            r.oldCode ? ` · ${r.oldCode}` : ""),
                                        r.contactPhone && React.createElement("div", { className: "text-[11px] text-sky-400 mt-0.5" },
                                            "\uD83D\uDCDE ",
                                            r.contactPhone),
                                        React.createElement("div", { className: "mt-3 flex flex-col gap-1" }, (r.orderItems || []).map((it, j) => (React.createElement("div", { key: j, className: "flex items-start justify-between gap-2 text-xs bg-stone-800 rounded-lg px-2.5 py-1.5" },
                                            React.createElement("span", { className: "min-w-0" },
                                                it.product,
                                                " \u00D7 ",
                                                it.quantity),
                                            React.createElement("span", { className: "text-stone-300 shrink-0" },
                                                it.valueKz.toLocaleString("pt-PT"),
                                                " Kz"))))),
                                        React.createElement("div", { className: "mt-3 pt-3 border-t border-stone-700 flex items-center justify-between" },
                                            React.createElement("span", { className: "text-xs text-stone-400 font-semibold uppercase tracking-wide" }, "Total"),
                                            React.createElement("span", { className: "text-lg font-bold text-amber-400" },
                                                r.orderTotal.toLocaleString("pt-PT"),
                                                " Kz")),
                                        !isToday && React.createElement("div", { className: "text-[10px] text-stone-400 mt-2 text-center" }, "S\u00F3 leitura \u2014 fora do prazo de edi\u00E7\u00E3o")));
                                }))))))));
                })(),
                effectiveSupTab === "metas" && React.createElement(MetasWithRank, { scope: { kind: "sup", name: activeSupervisor, alias: metasAlias, memberSlugs: (pickRoster[activeSupervisor] || []).map((r) => r.slug) } }),
                effectiveSupTab === "dividas" && React.createElement(DebtsView, { scope: { kind: "sup", name: activeSupervisor, alias: metasAlias, memberSlugs: (pickRoster[activeSupervisor] || []).map((r) => r.slug) } }),
                effectiveSupTab === "cumprimento" && React.createElement(FulfilmentView, { scope: { kind: "sup", name: activeSupervisor, alias: metasAlias, memberSlugs: (pickRoster[activeSupervisor] || []).map((r) => r.slug) } }),
                effectiveSupTab === "relatorio" && (React.createElement("div", { className: "p-4 flex flex-col gap-3" },
                    React.createElement("div", { className: "grid grid-cols-2 gap-2" },
                        React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 p-4 text-center shadow-sm" },
                            React.createElement("div", { className: "text-2xl font-bold text-emerald-600" }, supVisitedToday),
                            React.createElement("div", { className: "text-[11px] text-stone-500 mt-1" }, "Visitas de verifica\u00E7\u00E3o hoje")),
                        React.createElement("div", { className: "bg-white rounded-xl border border-stone-200 p-4 text-center shadow-sm" },
                            React.createElement("div", { className: "text-2xl font-bold text-blue-700" },
                                supPercentOrders,
                                "%"),
                            React.createElement("div", { className: "text-[11px] text-stone-500 mt-1" }, "Pedidos por visita"),
                            React.createElement("div", { className: "text-[10px] text-stone-400" },
                                supOrdersToday,
                                " de ",
                                supVisitedToday))))))));
    }
    if (screen === "route-map") {
        const totalKm = totalRouteDistanceKm(mapEntries);
        return (React.createElement("div", { className: "min-h-full bg-stone-50 pb-8" },
            React.createElement(BackHeader, { title: "Mapa da rota", subtitle: mapContext === null || mapContext === void 0 ? void 0 : mapContext.name, onBack: () => setScreen((mapContext && mapContext.back) ? mapContext.back : (mapContext === null || mapContext === void 0 ? void 0 : mapContext.kind) === "sup_visits" ? "admin-sup-visits" : (mapContext === null || mapContext === void 0 ? void 0 : mapContext.kind) === "admin_visits" ? "admin-my-visits" : (adminAuthed ? "admin-rep-visits" : (activeRep ? "rep-dash" : "sup-dash"))) }),
            React.createElement("div", { className: "p-4 flex flex-col gap-3" },
                React.createElement("input", { type: "date", value: mapDate, onChange: (e) => setMapDate(e.target.value), className: "w-full border border-stone-300 rounded-lg p-2.5 text-sm bg-white" }),
                mapLoading ? (React.createElement("div", { className: "text-center text-stone-400 text-sm py-10" }, "A carregar mapa...")) : (React.createElement(RouteMapView, { points: mapEntries }))),
            mapEntries.length > 0 && (React.createElement("div", { className: "px-4 -mt-4" },
                React.createElement("div", { className: "bg-white rounded-xl shadow-lg border border-stone-200 p-4" },
                    React.createElement("div", { className: "flex items-center justify-between mb-3 pb-3 border-b border-stone-100" },
                        React.createElement("div", null,
                            React.createElement("div", { className: "text-[11px] text-stone-400 uppercase tracking-wide font-semibold" }, "Paragens"),
                            React.createElement("div", { className: "text-lg font-bold text-stone-800" }, mapEntries.length)),
                        React.createElement("div", { className: "text-right" },
                            React.createElement("div", { className: "text-[11px] text-stone-400 uppercase tracking-wide font-semibold" }, "Dist\u00E2ncia percorrida"),
                            React.createElement("div", { className: "text-lg font-bold text-stone-800" },
                                totalKm.toFixed(1),
                                " km"))),
                    React.createElement("div", { className: "flex flex-col gap-2 max-h-72 overflow-y-auto overscroll-contain" }, mapEntries.map((p, i) => {
                        const isFirst = i === 0;
                        const isLast = i === mapEntries.length - 1 && mapEntries.length > 1;
                        const badgeColor = isFirst ? "bg-slate-900" : isLast ? "bg-rose-600" : "bg-blue-900";
                        return (React.createElement("div", { key: i, className: "flex items-center gap-3 py-1.5" },
                            React.createElement("span", { className: `w-7 h-7 shrink-0 rounded-full ${badgeColor} text-white flex items-center justify-center text-xs font-bold` }, i + 1),
                            React.createElement("div", { className: "min-w-0 flex-1" },
                                React.createElement("div", { className: "text-sm font-medium text-stone-800 truncate" }, p.label),
                                React.createElement("div", { className: "text-xs text-stone-400" },
                                    p.market,
                                    p.time && ` · ${p.time}`))));
                    })))))));
    }
    return null;
    })();
    return shellWrap(__screenEl);
}
ReactDOM.createRoot(document.getElementById("root")).render(React.createElement(RouteApp, null));

// ---- Stale-app banner ----
// A PWA already open (especially on iOS, backgrounded rather than fully closed) keeps
// running the JS it loaded, even after a newer index.html is uploaded and the service
// worker has it ready for the NEXT load. That makes an already-fixed bug look like it's
// still happening. This checks the live file every so often (and whenever the app comes
// back to the foreground) for a newer APP_BUILD, and offers a one-tap reload instead of
// silently doing nothing.
(function () {
    function showBanner() {
        if (document.getElementById("app-update-banner"))
            return;
        const bar = document.createElement("div");
        bar.id = "app-update-banner";
        bar.textContent = "Nova versão disponível — toque para atualizar";
        bar.style.cssText = "position:fixed;top:0;left:0;right:0;z-index:99999;background:#b45309;color:#fff;text-align:center;padding:10px 12px;font-size:13px;font-weight:600;cursor:pointer;font-family:inherit;";
        bar.onclick = () => window.location.reload();
        document.body.appendChild(bar);
    }
    async function checkForUpdate() {
        try {
            // version.json is ~40 bytes (was: the whole index.html, ~200 KB on mobile data)
            const res = await fetch("version.json?_v=" + Date.now(), { cache: "no-store" });
            if (!res.ok)
                return;
            const remoteBuild = ((await res.json()) || {}).build || null;
            if (remoteBuild && remoteBuild !== APP_BUILD)
                showBanner();
        }
        catch (e) { /* offline or blocked — never interrupt the user for this */ }
    }
    document.addEventListener("visibilitychange", () => {
        if (document.visibilityState === "visible")
            checkForUpdate();
    });
    setTimeout(checkForUpdate, 15000);
    setInterval(checkForUpdate, 5 * 60 * 1000);
})();
