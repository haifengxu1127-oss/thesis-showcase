export async function post(path, data = {}, pdf = false) {
  const response = await fetch(path, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(data)
  });
  if (response.ok && pdf) return response.blob();
  const result = await response.json().catch(() => ({}));
  if (!response.ok) throw new Error(result.error ?? "The local demo could not complete this request.");
  return result;
}

export function initializeConnections(importFiles, onAiChange) {
  const byId = id => document.getElementById(id);
  const openAi = {
    key: byId("ai-key"), model: byId("ai-model"), connect: byId("ai-connect"),
    clear: byId("ai-clear"), status: byId("ai-status")
  };
  const share = {
    tenant: byId("sp-tenant"), client: byId("sp-client"), url: byId("sp-url"),
    consent: byId("sp-confirm"), connect: byId("sp-connect"), disconnect: byId("sp-disconnect"),
    settings: byId("sp-app-settings"), registration: byId("sp-registration-status"),
    verification: byId("sp-verification"), verifyLink: byId("sp-verify-link"), code: byId("sp-code"), status: byId("sp-status"),
    list: byId("sp-list"), files: byId("sp-files")
  };
  let ai = { ready: false, model: "" };
  let connected = false;
  let generation = 0;
  let pollTimer;
  if (location.origin !== "http://127.0.0.1:8765") {
    let demoAiReady = false;
    byId("sharepoint-title").textContent = "SharePoint link · concept demo";
    byId("cloud-title").textContent = "GitHub Copilot · concept demo";
    const shareCard = byId("sharepoint-title").closest("section");
    const aiCard = byId("cloud-title").closest("section");
    shareCard.querySelector("p").textContent = "Paste a synthetic example link to preview document discovery. No account is contacted.";
    aiCard.querySelector("p").textContent = "Preview a proposed GitHub Copilot connection. No key, login, or document content is sent.";
    aiCard.querySelectorAll("p").item(2).textContent = "AI suggestions shown elsewhere in this demo are sample output, not a live Copilot result.";
    share.settings.hidden = true;
    share.consent.closest("label").hidden = true;
    share.registration.textContent = "Browser-only simulation · no Microsoft sign-in";
    share.connect.disabled = false;
    share.connect.textContent = "Preview connection";
    share.url.placeholder = "https://demo.sharepoint.example/sites/sandbox/test-documents";
    share.url.value = "https://demo.sharepoint.example/sites/sandbox/test-documents";
    share.list.disabled = false;
    share.status.textContent = "Example link ready. Select Find sample files.";
    openAi.key.closest("label").hidden = true;
    openAi.model.closest("label").hidden = true;
    openAi.connect.textContent = "Preview AI connection";
    openAi.status.textContent = "Sample suggestions only · GitHub Copilot is not connected.";
    document.querySelector(".demo-warning span").textContent = "Synthetic examples only. This browser demo does not connect to SharePoint or GitHub Copilot.";
    byId("inventory-consent").closest("label").hidden = true;
    byId("inventory-ai").textContent = "Generate sample AI suggestions";
    share.connect.addEventListener("click", () => { share.status.textContent = "Demo connection shown. No Microsoft account was contacted."; });
    share.list.addEventListener("click", () => {
      const mode = !byId("version-checker").hidden ? "versions" : !byId("organizer").hidden ? "inventory" : "pdf";
      const sampleButton = byId(({ versions: "version-scan-sample", inventory: "inventory-example", pdf: "sample-pdf" })[mode]);
      sampleButton?.click();
      share.status.textContent = mode === "pdf" ? "Sample PDF added below for review." : "Synthetic sample files loaded below.";
    });
    openAi.connect.addEventListener("click", () => {
      demoAiReady = true;
      openAi.connect.textContent = "Preview ready";
      openAi.status.textContent = "Sample AI suggestions are shown beside the documents or work items below. No Copilot service is contacted.";
      document.dispatchEvent(new Event("inventory-ai-changed"));
      document.dispatchEvent(new Event("demo-ai-connected"));
    });
    return { ai: () => ({ ready: demoAiReady, model: "Concept demo" }) };
  }
  const sourceMode = () => !byId("version-checker").hidden ? "versions" : !byId("organizer").hidden ? "inventory" : "pdf";
  const saveReport = () => sourceMode() === "versions" && byId("version-write").checked;
  byId("version-write-option").hidden = false;
  function showSourceMode() {
    share.list.textContent = ({versions:"Scan SharePoint files", inventory:"List test documents", pdf:"Find test PDFs"})[sourceMode()];
    share.files.hidden = true;
    share.files.replaceChildren();
  }
  document.addEventListener("inventory-mode-changed", showSourceMode);
  showSourceMode();

  function showAi(state, message) {
    ai = state;
    openAi.clear.hidden = !ai.ready;
    if (ai.ready) openAi.model.value = ai.model;
    openAi.status.textContent = message ?? (ai.ready
      ? "OpenAI model access verified · " + ai.model
      : "No cloud connection configured.");
    onAiChange();
  }

  function showShare(state, message) {
    connected = state.connected;
    share.list.disabled = !connected;
    share.disconnect.hidden = !connected && !state.pending;
    share.status.textContent = message ?? (connected
      ? "Microsoft 365 connected · Ready to read the test source."
      : state.pending ? "Microsoft sign-in is pending. Reconnect to get a new code." : "Not connected.");
  }

  function showRegistration(registration) {
    if (!registration) {
      share.registration.textContent = "A test Entra app registration is required. Add its IDs in App registration settings.";
      return;
    }
    if (!share.tenant.value && !share.client.value) {
      share.tenant.value = registration.tenant;
      share.client.value = registration.client;
    }
    share.registration.textContent = registration.source === "environment"
      ? "Test app IDs loaded from the local server."
      : "Test app IDs are ready for this browser session.";
  }

  function resetDeviceUi() {
    generation++;
    clearTimeout(pollTimer);
    share.verification.hidden = true;
    share.code.textContent = "";
    share.files.hidden = true;
    share.files.replaceChildren();
  }

  openAi.connect.addEventListener("click", async () => {
    const key = openAi.key.value.trim();
    const model = openAi.model.value.trim();
    openAi.key.value = "";
    openAi.connect.disabled = true;
    openAi.clear.disabled = true;
    openAi.status.textContent = "Testing OpenAI model access…";
    try {
      const state = await post("/api/openai/configure", { key, model });
      showAi(state.ai);
    } catch (error) {
      showAi(ai, error.message);
    } finally {
      openAi.connect.disabled = false;
      openAi.clear.disabled = false;
    }
  });
  openAi.clear.addEventListener("click", async () => {
    openAi.key.value = "";
    openAi.clear.disabled = true;
    try {
      const state = await post("/api/openai/clear");
      showAi(state.ai, "API key cleared from this session.");
    } catch (error) {
      openAi.status.textContent = error.message;
    } finally {
      openAi.clear.disabled = false;
    }
  });

  function queuePoll(run, wait) {
    pollTimer = setTimeout(async () => {
      try {
        const state = await post("/api/sharepoint/poll");
        if (run !== generation) return;
        if (state.pending) queuePoll(run, state.wait);
        else {
          share.verification.hidden = true;
          share.code.textContent = "";
          showShare(state);
        }
      } catch (error) {
        if (run !== generation) return;
        share.verification.hidden = true;
        share.code.textContent = "";
        showShare({ connected: false, pending: false }, error.message);
      }
    }, wait + 100);
  }

  share.connect.addEventListener("click", async () => {
    const tenant = share.tenant.value.trim();
    const client = share.client.value.trim();
    if (!tenant || !client) {
      share.settings.open = true;
      share.status.textContent = "Add both test app IDs before starting Microsoft sign-in.";
      (tenant ? share.client : share.tenant).focus();
      return;
    }
    if (!share.consent.checked) {
      share.status.textContent = "Confirm the non-company test tenant before connecting.";
      share.consent.focus();
      return;
    }
    resetDeviceUi();
    const run = generation;
    share.connect.disabled = true;
    share.disconnect.disabled = true;
    share.list.disabled = true;
    share.status.textContent = "Requesting a Microsoft sign-in code…";
    try {
      const grant = await post("/api/sharepoint/start", { tenant, client, testTenant: true, writeVersions: saveReport() });
      showRegistration(grant.registration);
      share.code.textContent = grant.code;
      share.verifyLink.href = grant.verify;
      share.verification.hidden = false;
      showShare({ connected: false, pending: true }, "Waiting for authorization in the Microsoft sign-in window.");
      queuePoll(run, grant.wait);
    } catch (error) {
      share.settings.open = true;
      showShare({ connected, pending: false }, error.message);
    } finally {
      share.connect.disabled = false;
      share.disconnect.disabled = false;
    }
  });
  share.disconnect.addEventListener("click", async () => {
    resetDeviceUi();
    share.disconnect.disabled = true;
    share.list.disabled = true;
    try {
      const state = await post("/api/sharepoint/disconnect");
      showShare(state.sharePoint, "Microsoft session cleared.");
    } catch (error) {
      showShare({ connected, pending: false }, error.message);
    } finally {
      share.disconnect.disabled = false;
    }
  });

  share.list.addEventListener("click", async () => {
    if (!share.consent.checked) {
      share.status.textContent = "Confirm that the SharePoint URL belongs to a non-company test tenant.";
      return;
    }
    share.list.disabled = true;
    share.files.replaceChildren();
    share.files.hidden = true;
    const mode = sourceMode();
    share.status.textContent = mode !== "pdf" ? "Reading test folder metadata…" : "Looking for PDFs in the test source…";
    const run = generation;
    try {
      const result = await post(mode !== "pdf" ? "/api/sharepoint/documents" : "/api/sharepoint/list", {
        url: share.url.value.trim(), scanVersions: mode === "versions", saveReport: saveReport()
      });
      if (run !== generation || mode !== sourceMode()) return;
      if (mode !== "pdf") {
        if (mode === "versions") await globalThis.recordVersionScan(result, post);
        else document.dispatchEvent(new CustomEvent("inventory-files", { detail: result.files }));
        share.status.textContent = result.files.length + " test documents listed." + (result.truncated ? " Open a smaller folder for more results." : "");
        return;
      }
      share.status.textContent = result.files.length + " test PDFs available." +
        (result.truncated ? " The list was limited. Open a smaller folder to see more files." : "");
      for (const file of result.files) {
        const importButton = document.createElement("button");
        importButton.type = "button";
        importButton.className = "button";
        importButton.textContent = "Load " + file.name;
        importButton.addEventListener("click", async () => {
          if (!share.consent.checked) {
            share.status.textContent = "Confirm the non-company test source before loading the PDF.";
            return;
          }
          importButton.disabled = true;
          share.status.textContent = "Loading " + file.name + " from the test tenant…";
          try {
            const blob = await post("/api/sharepoint/pdf", { id: file.id }, true);
            if (run !== generation) return;
            await importFiles([new File([blob], file.name, { type: "application/pdf" })]);
            share.status.textContent = file.name + " loaded into local review.";
          } catch (error) {
            share.status.textContent = error.message;
          } finally {
            importButton.disabled = false;
          }
        });
        share.files.append(importButton);
      }
      share.files.hidden = result.files.length === 0;
    } catch (error) {
      if (run === generation && mode === sourceMode()) {
        share.status.textContent = error.message;
        if (mode === "versions") document.dispatchEvent(new Event("version-files-unavailable"));
      }
    } finally {
      if (run === generation) share.list.disabled = !connected;
    }
  });

  fetch("/api/status").then(response => {
    if (!response.ok) throw new Error();
    return response.json();
  }).then(state => {
    showAi(state.ai);
    showRegistration(state.sharePoint.registration);
    showShare(state.sharePoint);
  }).catch(() => {
    showRegistration(null);
    openAi.status.textContent = "Local demo connection settings are unavailable.";
    share.status.textContent = "Local demo connection settings are unavailable.";
  }).finally(() => {
    share.connect.disabled = false;
  });

  return { ai: () => ai };
}
