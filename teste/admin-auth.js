(function () {
  const STORAGE_KEY = "figtree_admin_token";
  const DEFAULT_BACKEND_URL = "https://script.google.com/macros/s/AKfycbycjYy2UiWKMJAQcrFEs9IFJ42LTKtSJMgUufCYErjlX9U80m6V7M1pHvRb0gbH5TSF/exec";

  function getToken() {
    try {
      return sessionStorage.getItem(STORAGE_KEY) || "";
    } catch (e) {
      return "";
    }
  }

  function setToken(token) {
    try {
      if (token) {
        sessionStorage.setItem(STORAGE_KEY, token);
      } else {
        sessionStorage.removeItem(STORAGE_KEY);
      }
    } catch (e) {}
  }

  function getBackendUrl() {
    return (typeof window.BACKEND_URL === "string" && window.BACKEND_URL) ? window.BACKEND_URL : DEFAULT_BACKEND_URL;
  }

  // Intercepta fetch para injetar adminToken automaticamente nas chamadas ao Apps Script
  const originalFetch = window.fetch.bind(window);
  window.fetch = async function (input, init) {
    const url = typeof input === "string" ? input : (input && input.url) || "";
    const isAppsScript = url.includes("script.google.com/macros/");

    if (isAppsScript && init && typeof init.body === "string") {
      try {
        const parsed = JSON.parse(init.body);
        if (parsed && parsed.action && parsed.action !== "login_admin" && !parsed.adminToken) {
          parsed.adminToken = getToken();
          init = { ...init, body: JSON.stringify(parsed) };
        }
      } catch (e) {}
    }

    const response = await originalFetch(input, init);

    if (isAppsScript) {
      try {
        const cloned = response.clone();
        const data = await cloned.json();
        if (data && data.unauthorized) {
          setToken("");
          showLoginOverlay(data.error || "Sessão expirada. Faça login novamente.");
        }
      } catch (e) {}
    }

    return response;
  };

  let overlayEl = null;

  function showLoginOverlay(initialError) {
    if (!document.body) {
      document.addEventListener("DOMContentLoaded", () => showLoginOverlay(initialError), { once: true });
      return;
    }

    if (!overlayEl) {
      overlayEl = document.createElement("div");
      overlayEl.id = "figtreeAdminAuthOverlay";
      overlayEl.style.cssText = [
        "position:fixed", "inset:0", "z-index:99999",
        "background:rgba(43,26,17,0.86)", "backdrop-filter:blur(6px)",
        "display:flex", "align-items:center", "justify-content:center", "padding:16px"
      ].join(";");

      overlayEl.innerHTML = `
        <div style="width:min(400px,100%);background:#fff8ec;border:1px solid rgba(82,48,30,0.2);border-radius:14px;padding:28px;box-shadow:0 20px 50px rgba(0,0,0,0.25);font-family:Inter,Arial,sans-serif;color:#3a1d16;">
          <h2 style="margin:0 0 8px;font-family:'Cormorant Garamond',Georgia,serif;font-size:28px;">Acesso Administrativo</h2>
          <p style="margin:0 0 18px;font-size:14px;color:#76533f;line-height:1.45;">
            Esta área é restrita ao administrador da FigTree. Informe a senha de acesso para continuar.
          </p>
          <form id="figtreeAdminAuthForm">
            <input id="figtreeAdminPassInput" type="password" placeholder="Senha de administrador" autocomplete="current-password" required
              style="width:100%;padding:12px 14px;border-radius:8px;border:1px solid rgba(82,48,30,0.25);background:#fffdf7;font-size:15px;color:#3a1d16;margin-bottom:12px;box-sizing:border-box;" />
            <div id="figtreeAdminAuthErr" style="display:none;margin-bottom:12px;padding:10px 12px;border-radius:8px;background:#f8d7da;color:#721c24;font-size:13px;font-weight:600;"></div>
            <button id="figtreeAdminAuthBtn" type="submit"
              style="width:100%;padding:12px 16px;border:0;border-radius:8px;background:#53251b;color:#fff8ec;font-size:15px;font-weight:700;cursor:pointer;">
              Entrar
            </button>
          </form>
        </div>
      `;
      document.body.appendChild(overlayEl);

      const form = document.getElementById("figtreeAdminAuthForm");
      const input = document.getElementById("figtreeAdminPassInput");
      const errBox = document.getElementById("figtreeAdminAuthErr");
      const btn = document.getElementById("figtreeAdminAuthBtn");

      form.addEventListener("submit", async (e) => {
        e.preventDefault();
        const password = input.value.trim();
        if (!password) return;

        btn.disabled = true;
        btn.textContent = "Verificando...";
        errBox.style.display = "none";

        try {
          const res = await originalFetch(getBackendUrl(), {
            method: "POST",
            body: JSON.stringify({ action: "login_admin", adminToken: password })
          });
          const data = await res.json();
          if (!data.success) {
            throw new Error(data.error || "Senha incorreta.");
          }
          setToken(password);
          overlayEl.remove();
          overlayEl = null;
          window.location.reload();
        } catch (err) {
          errBox.textContent = err.message || "Falha ao validar senha.";
          errBox.style.display = "block";
        } finally {
          btn.disabled = false;
          btn.textContent = "Entrar";
        }
      });

      setTimeout(() => input.focus(), 50);
    }

    if (initialError) {
      const errBox = document.getElementById("figtreeAdminAuthErr");
      if (errBox) {
        errBox.textContent = initialError;
        errBox.style.display = "block";
      }
    }
  }

  function addLogoutButton() {
    if (!document.body || document.getElementById("figtreeAdminLogoutBtn")) return;
    const btn = document.createElement("button");
    btn.id = "figtreeAdminLogoutBtn";
    btn.type = "button";
    btn.textContent = "Sair (ADM)";
    btn.style.cssText = [
      "position:fixed", "right:16px", "bottom:16px", "z-index:9998",
      "padding:8px 14px", "border-radius:99px", "border:1px solid rgba(82,48,30,0.25)",
      "background:#fff8ec", "color:#53251b", "font-family:Inter,Arial,sans-serif",
      "font-size:12.5px", "font-weight:700", "cursor:pointer",
      "box-shadow:0 6px 18px rgba(43,26,17,0.16)"
    ].join(";");
    btn.addEventListener("click", () => {
      setToken("");
      window.location.reload();
    });
    document.body.appendChild(btn);
  }

  document.addEventListener("DOMContentLoaded", () => {
    if (!getToken()) {
      showLoginOverlay("");
    } else {
      addLogoutButton();
    }
  });
})();
