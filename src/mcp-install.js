const copy = {
  zh: {
    install: "安装 MCP",
    description: "安装 JSON → Excel MCP，可同时为选中的客户端注册。",
    installed: "JSON → Excel MCP 已安装，可为选中的客户端注册。",
    detecting: "正在检测客户端…",
    detectionError: "无法检测客户端。可以重试，或继续仅安装。",
    noClients: "未检测到支持的 MCP 客户端。可以先安装程序。",
    detectAgain: "重新检测",
    clients: "选择要注册的客户端",
    available: "已检测到",
    registered: "已注册",
    already_registered: "已注册",
    conflict: "注册冲突",
    inspectionClientError: "无法读取注册状态",
    error: "注册失败",
    replace: "确认替换此客户端中现有的 json2excel 注册",
    cancel: "取消",
    close: "关闭",
    installOnly: "仅安装",
    installAndRegister: "安装并注册",
    installing: "正在安装 MCP，请稍候…",
    installError: "安装操作失败",
    finished: "MCP 安装完成",
    installedOnly: "MCP 程序已安装。可以稍后为客户端注册。",
    complete: "MCP 程序已安装，所选客户端已完成注册。",
    partial: "MCP 程序已安装，仍有客户端需要处理。",
    path: "程序安装路径",
    copyPath: "复制路径",
    copied: "已复制路径",
    copyFailed: "无法自动复制，请手动复制路径。",
    results: "客户端注册结果",
    retry: "重试失败项",
    done: "完成"
  },
  en: {
    install: "Install MCP",
    description: "Install JSON → Excel MCP and register it with any clients you select.",
    installed: "JSON → Excel MCP is installed. Select any clients you want to register.",
    detecting: "Detecting clients…",
    detectionError: "Could not detect clients. Try again or install the program only.",
    noClients: "No supported MCP clients were detected. You can still install the program.",
    detectAgain: "Detect again",
    clients: "Select clients to register",
    available: "Detected",
    registered: "Registered",
    already_registered: "Already registered",
    conflict: "Registration conflict",
    inspectionClientError: "Could not read registration",
    error: "Registration failed",
    replace: "Replace the existing json2excel registration for this client",
    cancel: "Cancel",
    close: "Close",
    installOnly: "Install only",
    installAndRegister: "Install & register",
    installing: "Installing MCP…",
    installError: "Installation failed",
    finished: "MCP installation complete",
    installedOnly: "The MCP program is installed. You can register clients later.",
    complete: "The MCP program is installed and the selected clients are registered.",
    partial: "The MCP program is installed. Some client registrations still need attention.",
    path: "Program path",
    copyPath: "Copy path",
    copied: "Path copied",
    copyFailed: "Could not copy automatically. Copy the path manually.",
    results: "Client registration results",
    retry: "Retry failed clients",
    done: "Done"
  }
};

function feedbackText(message, detail) {
  return detail ? `${message} ${detail}` : message;
}

function errorDetail(error) {
  return error?.message ?? String(error);
}

function failedRegistration(status) {
  return status === "error" || status === "conflict";
}

export function createMcpInstaller({ invoke, getLanguage }) {
  const elements = Object.fromEntries([
    "button-label", "dialog", "title", "description", "close", "selection",
    "detection-message", "detect-again", "clients", "client-legend", "client-list",
    "result", "path-label", "path", "copy-path", "copy-feedback", "result-list",
    "install-feedback", "install-error", "cancel", "install-only", "install-register",
    "retry", "done"
  ].map(name => [name, document.querySelector(`#mcp-${name}`)]));
  const trigger = document.querySelector("#btn-install-mcp");
  const dialog = elements.dialog;
  const t = key => copy[getLanguage()][key];
  let inspection;
  let operationError;
  let copyingState;
  let installing = false;
  let session = 0;
  let copyRequest = 0;
  let path = "";
  let choices = [];
  let resultRows = [];
  const results = new Map();

  function showMessage(element, text = "") {
    element.hidden = !text;
    if (element.textContent !== text) element.textContent = text;
  }

  function makeRow(client, result) {
    const rowId = `mcp-${result ? "result" : "client"}-${client.id}`;
    const row = document.createElement(result ? "li" : "div");
    row.className = "mcp-client";
    const choice = result ? null : document.createElement("input");
    const summary = document.createElement(result ? "div" : "label");
    summary.className = "mcp-client-summary";
    if (choice) {
      choice.type = "checkbox";
      choice.value = client.id;
      choice.addEventListener("change", () => {
        if (!choice.checked && replace) replace.checked = false;
        render();
      });
      summary.appendChild(choice);
    }

    const name = document.createElement("span");
    name.id = `${rowId}-name`;
    name.textContent = client.name;
    summary.appendChild(name);
    const status = document.createElement("span");
    status.className = `mcp-client-status mcp-status-${client.status}`;
    status.id = `${rowId}-status`;
    summary.appendChild(status);
    row.appendChild(summary);

    const descriptions = [status.id];
    if (client.detail) {
      const detail = document.createElement("p");
      detail.id = `${rowId}-detail`;
      detail.className = "mcp-client-detail";
      detail.textContent = client.detail;
      row.appendChild(detail);
      descriptions.push(detail.id);
    }
    if (choice) {
      choice.setAttribute("aria-labelledby", name.id);
      choice.setAttribute("aria-describedby", descriptions.join(" "));
    }

    let confirmation;
    let replace;
    let confirmationText;
    if (client.status === "conflict") {
      confirmation = document.createElement("label");
      confirmation.className = "mcp-replace";
      replace = document.createElement("input");
      replace.type = "checkbox";
      replace.value = client.id;
      replace.setAttribute("aria-describedby", [name.id, ...descriptions].join(" "));
      replace.addEventListener("change", render);
      confirmationText = document.createElement("span");
      confirmation.appendChild(replace);
      confirmation.appendChild(confirmationText);
      row.appendChild(confirmation);
    }
    return { client, row, choice, status, confirmation, replace, confirmationText };
  }

  function selectedForRegistration() {
    return choices.filter(row => row.choice.checked);
  }

  function selectedForRetry() {
    return resultRows.filter(row => row.client.status === "error" || row.replace?.checked);
  }

  function canRegister(selected) {
    return selected.length > 0 && selected.every(row => !row.replace || row.replace.checked);
  }

  function render() {
    const showingResult = Boolean(path);
    const waiting = inspection?.status === "pending";
    const inspectionFailed = inspection?.status === "error";
    const hasFailures = resultRows.some(row => failedRegistration(row.client.status));

    for (const [id, key] of [
      ["button-label", "install"], ["detect-again", "detectAgain"], ["client-legend", "clients"],
      ["cancel", "cancel"], ["install-only", "installOnly"], ["install-register", "installAndRegister"],
      ["path-label", "path"], ["copy-path", "copyPath"], ["retry", "retry"], ["done", "done"]
    ]) {
      elements[id].textContent = t(key);
    }
    elements.close.setAttribute("aria-label", t("close"));
    elements["result-list"].setAttribute("aria-label", t("results"));

    elements.title.textContent = t(showingResult ? "finished" : "install");
    if (showingResult) {
      elements.description.textContent = t(hasFailures ? "partial" : (resultRows.length ? "complete" : "installedOnly"));
    } else {
      elements.description.textContent = t(inspection?.installed ? "installed" : "description");
    }
    elements.selection.hidden = showingResult;
    elements.clients.hidden = choices.length === 0;
    elements["detect-again"].hidden = !inspectionFailed;
    elements["detect-again"].disabled = installing;
    if (waiting) {
      showMessage(elements["detection-message"], t("detecting"));
    } else if (inspectionFailed) {
      showMessage(elements["detection-message"], feedbackText(t("detectionError"), inspection.detail));
    } else {
      showMessage(elements["detection-message"], choices.length === 0 ? t("noClients") : "");
    }

    elements.result.hidden = !showingResult;
    elements["result-list"].hidden = resultRows.length === 0;
    elements.path.textContent = path;
    elements["copy-path"].disabled = installing || copyingState === "pending";
    showMessage(elements["copy-feedback"], copyingState && copyingState !== "pending" ? t(copyingState) : "");
    showMessage(elements["install-feedback"], installing ? t("installing") : "");
    showMessage(elements["install-error"], operationError === undefined ? "" : feedbackText(t("installError"), operationError));

    elements.close.disabled = installing;
    elements.cancel.hidden = showingResult;
    elements.cancel.disabled = installing;
    elements["install-only"].hidden = showingResult;
    elements["install-only"].disabled = waiting || installing;
    elements["install-register"].hidden = showingResult;
    elements["install-register"].disabled = waiting || installing || !canRegister(selectedForRegistration());
    elements.retry.hidden = !showingResult || !hasFailures;
    elements.retry.disabled = installing || selectedForRetry().length === 0;
    elements.done.hidden = !showingResult;
    elements.done.disabled = installing;

    for (const { client, status, choice, confirmation, replace, confirmationText } of [...choices, ...resultRows]) {
      status.textContent = t(client.status === "error" && choice ? "inspectionClientError" : client.status);
      if (choice) choice.disabled = installing;
      if (confirmation) {
        confirmation.hidden = Boolean(choice && !choice.checked);
        replace.disabled = installing;
        confirmationText.textContent = t("replace");
      }
    }
  }

  async function inspect() {
    if (!dialog.open || installing || inspection?.status === "pending") return;
    const startedIn = session;
    inspection = { status: "pending" };
    render();
    try {
      const { installed, clients } = await invoke("inspect_mcp_installation");
      if (!dialog.open || startedIn !== session) return;
      inspection = { status: "ready", installed };
      choices = clients.map(client => makeRow(client, false));
      elements["client-list"].replaceChildren(...choices.map(({ row }) => row));
    } catch (error) {
      if (!dialog.open || startedIn !== session) return;
      inspection = { status: "error", detail: errorDetail(error) };
    }
    render();
  }

  function openInstaller() {
    if (dialog.open || installing) return;
    session += 1;
    inspection = undefined;
    operationError = undefined;
    copyingState = undefined;
    path = "";
    choices = [];
    resultRows = [];
    results.clear();
    elements["client-list"].replaceChildren();
    elements["result-list"].replaceChildren();
    render();
    dialog.showModal();
    const detection = inspect();
    elements.title.focus();
    return detection;
  }

  async function install(selected) {
    if (!dialog.open || installing || inspection?.status === "pending") return;
    const ids = selected.map(row => row.client.id);
    const replace = selected.filter(row => row.replace?.checked).map(row => row.client.id);
    installing = true;
    operationError = undefined;
    copyingState = undefined;
    render();
    try {
      const response = await invoke("install_mcp", { request: { clients: ids, replace } });
      const returned = new Map(response.results.map(result => [result.id, result]));
      for (const { client } of selected) {
        const result = returned.get(client.id);
        results.set(client.id, {
          id: client.id,
          name: client.name,
          status: result?.status ?? "error",
          detail: result?.detail
        });
      }
      resultRows = Array.from(results.values(), result => makeRow(result, true));
      elements["result-list"].replaceChildren(...resultRows.map(({ row }) => row));
      path = response.path;
    } catch (error) {
      operationError = errorDetail(error);
    } finally {
      installing = false;
      render();
      elements.title.focus();
    }
  }

  async function copyPath() {
    if (!dialog.open || !path || installing || copyingState === "pending") return;
    const startedIn = session;
    const request = ++copyRequest;
    copyingState = "pending";
    render();
    const isCurrentCopy = () => dialog.open && startedIn === session && request === copyRequest && copyingState === "pending";
    let outcome = "copied";
    try {
      await navigator.clipboard.writeText(path);
    } catch {
      if (!isCurrentCopy()) return;
      // Some embedded WebViews only expose the selection-based copy action.
      outcome = "copyFailed";
      try {
        const selection = document.getSelection();
        const range = document.createRange();
        range.selectNodeContents(elements.path);
        selection.removeAllRanges();
        selection.addRange(range);
        if (document.execCommand("copy")) {
          outcome = "copied";
          selection.removeAllRanges();
        }
      } catch {
        // The path remains visible and selectable for manual copying.
      }
    }
    if (isCurrentCopy()) {
      copyingState = outcome;
      render();
    }
  }

  function closeInstaller() {
    if (!installing) dialog.close();
  }

  trigger.addEventListener("click", openInstaller);
  for (const id of ["close", "cancel", "done"]) {
    elements[id].addEventListener("click", closeInstaller);
  }
  dialog.addEventListener("cancel", event => {
    if (installing) event.preventDefault();
  });
  dialog.addEventListener("close", () => {
    if (!dialog.open) trigger.focus({ preventScroll: true });
  });
  elements["detect-again"].addEventListener("click", inspect);
  elements["install-only"].addEventListener("click", () => install([]));
  elements["install-register"].addEventListener("click", () => {
    const selected = selectedForRegistration();
    if (canRegister(selected)) return install(selected);
  });
  elements.retry.addEventListener("click", () => {
    const selected = selectedForRetry();
    if (selected.length) return install(selected);
  });
  elements["copy-path"].addEventListener("click", copyPath);

  return { render };
}
