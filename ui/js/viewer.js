// Окно встроенного просмотра. HTML готовит Python (core/preview.py), здесь —
// вывод разметки, вкладки листов xlsx и сообщения об ошибках.
const $ = (id) => document.getElementById(id);

function api() {
  return window.pywebview.api;
}

// Вызывается из api/viewer.py через evaluate_js при повторном открытии файла.
async function loadContent() {
  try {
    render(await api().load());
  } catch (e) {
    showMessage(`Не удалось загрузить файл: ${e}`, true);
  }
}

function render(data) {
  const title = $("viewer-title");
  title.textContent = data.title || "";
  title.title = data.title || "";
  $("viewer-note").textContent = (data.notices || []).join(" ");
  $("viewer-tabs").replaceChildren();
  if (data.status !== "ok") {
    $("viewer-tabs").hidden = true;
    showMessage(data.message || "Не удалось открыть файл", true);
    return;
  }
  if (data.kind === "xlsx") {
    renderSheets(data.sheets || []);
    return;
  }
  $("viewer-tabs").hidden = true;
  if (!data.html) {
    showMessage("В документе нет текста для просмотра.", false);
    return;
  }
  // Разметку собирает и экранирует core/preview.py — чужой HTML сюда не попадает.
  $("viewer-body").innerHTML = data.html;
}

function renderSheets(sheets) {
  const tabs = $("viewer-tabs");
  tabs.replaceChildren();
  if (!sheets.length) {
    tabs.hidden = true;
    showMessage("В книге нет листов.", false);
    return;
  }
  sheets.forEach((sheet, index) => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "viewer-tab";
    button.textContent = sheet.name;
    button.title = sheet.name;
    button.addEventListener("click", () => selectSheet(sheets, index));
    tabs.appendChild(button);
  });
  tabs.hidden = false;
  selectSheet(sheets, 0);
}

function selectSheet(sheets, index) {
  const tabs = $("viewer-tabs");
  [...tabs.children].forEach((tab, i) => tab.classList.toggle("active", i === index));
  const sheet = sheets[index] || {};
  if (!sheet.html) {
    showMessage(`Лист «${sheet.name || ""}» пуст.`, false);
    return;
  }
  $("viewer-body").innerHTML = sheet.html;
}

function showMessage(text, isError) {
  const body = $("viewer-body");
  body.replaceChildren();
  const message = document.createElement("div");
  message.className = isError ? "viewer-message viewer-error" : "viewer-message";
  message.textContent = text;
  body.appendChild(message);
}

// Функция нужна и мосту Python (evaluate_js), и первому открытию окна.
window.loadContent = loadContent;
window.addEventListener("pywebviewready", loadContent);
