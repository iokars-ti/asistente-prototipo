// Prototipo de una pantalla: inicio de sesión con Microsoft (MSAL.js) + lista Urgentes de SharePoint (Graph).
// Solo lectura. Los datos se pintan con textContent (nunca innerHTML). Sin service worker, sin caché de datos.
(function () {
  "use strict";
  const cfg = window.CONFIG_PROTOTIPO || {};
  const $ = (s) => document.querySelector(s);
  const principal = $("#principal");
  const params = new URLSearchParams(location.search);
  const sinConfigurar = !cfg.clientId || /</.test(cfg.clientId + cfg.tenantId + cfg.sitioId);
  const demo = params.get("demo") === "1";
  const SCOPES = ["Sites.Selected"];

  // ------------------------------------------------------------------ utilidades
  function el(tag, clase, texto) {
    const e = document.createElement(tag);
    if (clase) e.className = clase;
    if (texto !== undefined) e.textContent = texto;
    return e;
  }
  const diag = [];
  function anotar(texto) {
    diag.push(texto);
    const ul = $("#diag-lista");
    ul.replaceChildren(...diag.map((t) => el("li", "", t)));
  }
  function hora(iso) {
    if (!iso) return "";
    const d = new Date(iso);
    if (isNaN(d)) return "";
    return d.toLocaleString("es-EC", { timeZone: "America/Guayaquil", day: "numeric", month: "short", hour: "2-digit", minute: "2-digit" });
  }
  function mostrar(...nodos) { principal.replaceChildren(...nodos); }

  // ------------------------------------------------------------------ pintar
  function pintar(items) {
    if (!items.length) { mostrar(el("div", "vacio tenue", "No hay urgentes. Todo al día.")); return; }
    items.sort((a, b) => String(b.Recibido || "").localeCompare(String(a.Recibido || "")));
    mostrar(...items.map((f) => {
      const t = el("article", "tarjeta");
      const fila = el("div", "fila");
      fila.append(el("b", "", f.Title || "(sin remitente)"), el("span", "hora", hora(f.Recibido)));
      t.append(fila, el("p", "", f.Cuerpo || ""));
      if (f.Motivo) t.append(el("p", "motivo", f.Motivo));
      if (f.Etiqueta) t.append(el("span", "chip", f.Etiqueta));
      t.append(el("span", f.Estado === "Atendido" ? "chip ok" : "chip urg", f.Estado || "Nuevo"));
      return t;
    }));
  }

  const FICTICIOS = [
    { Title: "Urgente: Karla Mendoza", Cuerpo: "Renovación de aval bancario. El aval vence mañana; piden confirmar fecha y hora para firmar.", Motivo: "VIP: banco · pide confirmación", Etiqueta: "Bancos y seguros", Recibido: new Date(Date.now() - 20 * 60e3).toISOString(), Estado: "Nuevo" },
    { Title: "Urgente: Irene Herrera", Cuerpo: "ROS pendiente. Pide su autorización para enviarlo a la UAFE.", Motivo: "VIP: Cumplimiento", Etiqueta: "Cumplimiento", Recibido: new Date(Date.now() - 65 * 60e3).toISOString(), Estado: "Nuevo" },
    { Title: "Urgente: Francis Calispa", Cuerpo: "Autorización para facturar 6 unidades antes del cierre de mes.", Motivo: "Pide autorización", Etiqueta: "Aprobar", Recibido: new Date(Date.now() - 3 * 3600e3).toISOString(), Estado: "Atendido" },
  ];

  // ------------------------------------------------------------------ autenticación
  let msalApp = null;

  async function iniciarAutenticacion() {
    if (!window.msal) throw new Error("No cargó MSAL.js (vendor/msal-browser.min.js).");
    msalApp = new window.msal.PublicClientApplication({
      auth: {
        clientId: cfg.clientId,
        authority: "https://login.microsoftonline.com/" + cfg.tenantId,
        redirectUri: new URL("./", location.href).href,
        navigateToLoginRequestUrl: false,
      },
      cache: { cacheLocation: "localStorage" },
    });
    await msalApp.initialize();
    const r = await msalApp.handleRedirectPromise();
    if (r && r.account) msalApp.setActiveAccount(r.account);
    if (!msalApp.getActiveAccount()) {
      const cuentas = msalApp.getAllAccounts();
      if (cuentas.length) msalApp.setActiveAccount(cuentas[0]);
    }
    anotar("Sesión: " + (msalApp.getActiveAccount() ? "iniciada" : "no iniciada"));
  }

  async function token() {
    const cuenta = msalApp.getActiveAccount();
    try {
      const r = await msalApp.acquireTokenSilent({ scopes: SCOPES, account: cuenta });
      anotar("Permiso de Graph: obtenido en silencio");
      return r.accessToken;
    } catch (e) {
      anotar("Permiso de Graph en silencio: " + (e.errorCode || e.name));
      if (window.msal.InteractionRequiredAuthError && e instanceof window.msal.InteractionRequiredAuthError) {
        await msalApp.acquireTokenRedirect({ scopes: SCOPES, account: cuenta });
        return null;
      }
      throw e;
    }
  }

  // ------------------------------------------------------------------ SharePoint (Graph)
  async function cargar() {
    mostrar(el("p", "tenue", "Cargando…"));
    const t = await token();
    if (!t) return;
    const url = "https://graph.microsoft.com/v1.0/sites/" + cfg.sitioId + "/lists/" + encodeURIComponent(cfg.lista) +
      "/items?$expand=fields($select=Title,Cuerpo,Etiqueta,Motivo,Recibido,Estado)&$top=100";
    const resp = await fetch(url, { headers: { Authorization: "Bearer " + t }, cache: "no-store" });
    let cuerpo = null;
    try { cuerpo = await resp.json(); } catch (_) { /* sin cuerpo */ }
    if (!resp.ok) {
      const g = cuerpo && cuerpo.error ? cuerpo.error : {};
      anotar("Consulta a SharePoint: error " + resp.status + (g.code ? " (" + g.code + ")" : ""));
      throw new Error("SharePoint respondió " + resp.status + (g.message ? ": " + g.message : ""));
    }
    const items = (cuerpo.value || []).map((x) => x.fields || {});
    anotar("Consulta a SharePoint: 200, " + items.length + " urgentes");
    pintar(items);
  }

  // ------------------------------------------------------------------ arranque
  async function arrancar() {
    $("#actualizar").hidden = false;
    $("#actualizar").addEventListener("click", () => { if (demo) pintar(FICTICIOS.slice()); else cargar().catch(mostrarError); });
    if (demo) { anotar("Modo demostración (datos ficticios, sin sesión)"); pintar(FICTICIOS.slice()); return; }
    if (sinConfigurar) {
      mostrar(el("div", "error", "Falta completar config.js (clientId, tenantId y sitioId). Use ?demo=1 para ver datos ficticios."));
      return;
    }
    await iniciarAutenticacion();
    $("#salir").hidden = false;
    $("#salir").addEventListener("click", () => msalApp.logoutRedirect({ postLogoutRedirectUri: new URL("./", location.href).href }));
    if (!msalApp.getActiveAccount()) {
      const caja = el("div", "acceso");
      const b = el("button", "principal", "Iniciar sesión con Microsoft");
      b.type = "button";
      b.addEventListener("click", () => msalApp.loginRedirect({ scopes: SCOPES }));
      caja.append(el("p", "tenue", "Use su cuenta de la empresa."), b);
      mostrar(caja);
      return;
    }
    await cargar();
  }

  function mostrarError(e) {
    anotar("Error: " + (e.errorCode || e.name || "desconocido"));
    mostrar(el("div", "error", "No se pudo cargar. " + (e.message || "")));
  }

  arrancar().catch(mostrarError);
})();
