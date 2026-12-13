/* Biblioteca de respuestas Enel - complemento independiente para Word en la web.
   Los bloques se guardan en el almacenamiento local de este navegador. */
(function () {
  "use strict";

  const $ = (id) => document.getElementById(id);
  const STORAGE_KEY = "bibliotecaRespuestasEnel.blocks.v1";
  const MAX_VISIBLE = 250;

  const officeNotice = $("officeNotice");
  const loadDocumentButton = $("loadDocumentButton");
  const captureSelectionButton = $("captureSelectionButton");
  const newBlockButton = $("newBlockButton");
  const exportButton = $("exportButton");
  const importButton = $("importButton");
  const importFile = $("importFile");
  const searchInput = $("searchInput");
  const blocksList = $("blocksList");
  const libraryStatus = $("libraryStatus");
  const blockCount = $("blockCount");
  const documentCount = $("documentCount");
  const editor = $("editor");
  const editorHeading = $("editorHeading");
  const titleInput = $("titleInput");
  const contentInput = $("contentInput");
  const saveButton = $("saveButton");
  const cancelButton = $("cancelButton");

  let wordAvailable = false;
  let savedBlocks = loadSavedBlocks();
  let documentBlocks = [];
  let editingId = null;
  let pendingSourceSnippet = "";

  function makeId() {
    return "block_" + Date.now().toString(36) + "_" + Math.random().toString(36).slice(2, 9);
  }

  function normalizeText(value) {
    return String(value || "").replace(/\s+/g, " ").trim();
  }

  function locatorSnippet(value) {
    const firstParagraph = String(value || "").split(/[\r\n]+/).map((part) => part.trim()).find(Boolean) || String(value || "");
    return normalizeText(firstParagraph).slice(0, 110);
  }

  function loadSavedBlocks() {
    try {
      const raw = window.localStorage.getItem(STORAGE_KEY);
      const parsed = raw ? JSON.parse(raw) : [];
      if (!Array.isArray(parsed)) return [];
      return parsed
        .filter((item) => item && typeof item.content === "string" && item.content.trim())
        .map((item) => ({
          id: String(item.id || makeId()),
          title: String(item.title || "Plantilla sin título"),
          content: String(item.content),
          sourceSnippet: typeof item.sourceSnippet === "string" ? item.sourceSnippet : "",
          sourceIndex: Number.isInteger(item.sourceIndex) ? item.sourceIndex : null,
          origin: item.origin === "document" ? "document" : "manual",
          savedAt: typeof item.savedAt === "string" ? item.savedAt : ""
        }));
    } catch (_) {
      return [];
    }
  }

  function persistBlocks() {
    try {
      window.localStorage.setItem(STORAGE_KEY, JSON.stringify(savedBlocks));
      updateCounts();
      return true;
    } catch (_) {
      showStatus("No se pudo guardar la biblioteca en este navegador. Exporta una copia o elimina algunos bloques para liberar espacio.", "warning");
      return false;
    }
  }

  function showNotice(message, type) {
    officeNotice.textContent = message;
    officeNotice.className = "notice" + (type ? " " + type : "");
  }

  function showStatus(message, type) {
    libraryStatus.textContent = message;
    libraryStatus.style.background = type === "warning" ? "#fff7df" : type === "error" ? "#fff0f0" : "#f1f5f9";
    libraryStatus.style.color = type === "warning" ? "#70520b" : type === "error" ? "#922d2d" : "#536273";
  }

  function updateCounts() {
    blockCount.textContent = savedBlocks.length + (savedBlocks.length === 1 ? " bloque guardado" : " bloques guardados");
    documentCount.textContent = documentBlocks.length
      ? documentBlocks.length + (documentBlocks.length === 1 ? " párrafo cargado" : " párrafos cargados")
      : "Documento no cargado";
  }

  function defaultTitle(content, index) {
    const clean = normalizeText(content);
    if (!clean) return "Párrafo " + (index + 1);
    if (clean.length <= 72) return clean;
    const part = clean.slice(0, 72);
    const boundary = part.lastIndexOf(" ");
    return (boundary > 38 ? part.slice(0, boundary) : part).replace(/[.,;:–-]+$/, "") + "…";
  }

  function element(tag, className, text) {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (text !== undefined) node.textContent = text;
    return node;
  }

  function visibleBlocks() {
    const query = normalizeText(searchInput.value).toLocaleLowerCase("es-CO");
    const all = [
      ...savedBlocks.map((item) => ({ ...item, saved: true })),
      ...documentBlocks.map((item) => ({ ...item, saved: false }))
    ];
    if (!query) return all;
    return all.filter((item) =>
      String(item.title || "").toLocaleLowerCase("es-CO").includes(query) ||
      String(item.content || "").toLocaleLowerCase("es-CO").includes(query)
    );
  }

  function render() {
    blocksList.replaceChildren();
    updateCounts();
    const allCount = savedBlocks.length + documentBlocks.length;
    const found = visibleBlocks();

    if (!allCount) {
      blocksList.appendChild(element("p", "blocks-empty", "Todavía no hay bloques. Carga los párrafos de un documento de Word o crea tu primera plantilla.") );
      return;
    }
    if (!found.length) {
      blocksList.appendChild(element("p", "blocks-empty", "No hay bloques que coincidan con la búsqueda."));
      return;
    }

    found.slice(0, MAX_VISIBLE).forEach((block) => {
      const card = element("article", "block-card");
      const top = element("div", "block-card-top");
      top.append(
        element("span", "block-origin", block.saved ? "GUARDADO EN BIBLIOTECA" : "PÁRRAFO DEL DOCUMENTO"),
        element("span", "block-length", block.content.length + " caracteres")
      );

      const titleLabel = element("label", "block-title-label", "Título del bloque");
      const title = element("input", "block-title-input");
      title.type = "text";
      title.maxLength = 120;
      title.value = block.title || "";
      title.setAttribute("aria-label", "Título del bloque");
      title.addEventListener("change", () => {
        const value = title.value.trim() || defaultTitle(block.content, 0);
        if (block.saved) {
          const stored = savedBlocks.find((item) => item.id === block.id);
          if (stored) stored.title = value;
          persistBlocks();
        } else {
          const current = documentBlocks.find((item) => item.id === block.id);
          if (current) current.title = value;
        }
      });
      titleLabel.appendChild(title);

      const preview = element("p", "block-preview", block.content.length > 300 ? block.content.slice(0, 300) + "…" : block.content);
      const actions = element("div", "block-card-actions");

      const copy = element("button", "button button-copy", "Copiar bloque");
      copy.type = "button";
      copy.addEventListener("click", async () => {
        copy.disabled = true;
        try {
          await copyText(block.content);
          showStatus("Copiado: “" + (block.title || "bloque") + "”. Ya puedes pegarlo donde lo necesites.");
        } catch (error) {
          showStatus(error.message || "No se pudo copiar el contenido. Selecciónalo y utiliza Ctrl+C.", "error");
        } finally {
          copy.disabled = false;
        }
      });
      actions.appendChild(copy);

      if (block.sourceSnippet || Number.isInteger(block.sourceIndex)) {
        const go = element("button", "button button-secondary", "Ir al párrafo");
        go.type = "button";
        go.disabled = !wordAvailable;
        go.addEventListener("click", async () => {
          go.disabled = true;
          try {
            const located = await navigateToSource(block);
            showStatus(located
              ? "Word ha seleccionado el párrafo de “" + (block.title || "este bloque") + "”."
              : "No se encontró el párrafo de origen. Abre el documento donde se guardó o revisa si el texto cambió.", located ? "" : "warning");
          } catch (error) {
            showStatus(error.message || "No fue posible localizar el párrafo en Word.", "error");
          } finally {
            go.disabled = !wordAvailable;
          }
        });
        actions.appendChild(go);
      }

      if (!block.saved) {
        const save = element("button", "button button-secondary button-save", "Guardar en biblioteca");
        save.type = "button";
        save.addEventListener("click", () => {
          const saved = {
            id: makeId(),
            title: title.value.trim() || defaultTitle(block.content, block.sourceIndex || 0),
            content: block.content,
            sourceSnippet: block.sourceSnippet || normalizeText(block.content).slice(0, 140),
            sourceIndex: Number.isInteger(block.sourceIndex) ? block.sourceIndex : null,
            origin: "document",
            savedAt: new Date().toISOString()
          };
          savedBlocks.unshift(saved);
          persistBlocks();
          render();
          showStatus("Bloque guardado en la biblioteca: “" + saved.title + "”.");
        });
        actions.appendChild(save);
      } else {
        const edit = element("button", "button button-text", "Editar");
        edit.type = "button";
        edit.addEventListener("click", () => openEditor(block));
        const remove = element("button", "button button-text button-delete", "Eliminar");
        remove.type = "button";
        remove.addEventListener("click", () => {
          if (!window.confirm("¿Eliminar “" + (block.title || "este bloque") + "” de la biblioteca?")) return;
          savedBlocks = savedBlocks.filter((item) => item.id !== block.id);
          persistBlocks();
          render();
          showStatus("Bloque eliminado de la biblioteca.");
        });
        actions.append(edit, remove);
      }

      card.append(top, titleLabel, preview, actions);
      blocksList.appendChild(card);
    });

    if (found.length > MAX_VISIBLE) {
      blocksList.appendChild(element("p", "blocks-empty", "Hay " + found.length + " coincidencias. Escribe más palabras en el buscador para reducir los resultados."));
    }
  }

  async function copyText(value) {
    const textToCopy = String(value || "");
    if (!textToCopy.trim()) throw new Error("Este bloque no tiene contenido para copiar.");

    if (navigator.clipboard && window.isSecureContext) {
      try {
        await navigator.clipboard.writeText(textToCopy);
        return;
      } catch (_) {
        // Word en la web puede restringir el portapapeles según los permisos del navegador.
      }
    }

    const helper = document.createElement("textarea");
    helper.value = textToCopy;
    helper.setAttribute("readonly", "");
    helper.style.position = "fixed";
    helper.style.opacity = "0";
    helper.style.left = "-10000px";
    document.body.appendChild(helper);
    helper.select();
    helper.setSelectionRange(0, helper.value.length);
    let copied = false;
    try { copied = document.execCommand("copy"); } finally { helper.remove(); }
    if (!copied) throw new Error("El navegador bloqueó el copiado. Selecciona el contenido del bloque y utiliza Ctrl+C.");
  }

  async function readDocumentParagraphs() {
    if (!wordAvailable) throw new Error("Abre este complemento desde Word en la web para leer el documento.");
    return Word.run(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load("items/text");
      await context.sync();
      return paragraphs.items.map((paragraph, index) => {
        const content = String(paragraph.text || "").trim();
        return {
          id: "doc_paragraph_" + index,
          title: defaultTitle(content, index),
          content,
          sourceSnippet: normalizeText(content).slice(0, 140),
          sourceIndex: index,
          origin: "document"
        };
      }).filter((item) => item.content);
    });
  }

  async function navigateToSource(block) {
    if (!wordAvailable) throw new Error("Abre el documento en Word para localizar el párrafo.");
    return Word.run(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load("items/text");
      await context.sync();

      if (Number.isInteger(block.sourceIndex) && block.sourceIndex >= 0 && block.sourceIndex < paragraphs.items.length) {
        const exact = paragraphs.items[block.sourceIndex];
        if (normalizeText(exact.text) === normalizeText(block.content)) {
          exact.select();
          await context.sync();
          return true;
        }
      }

      const snippet = normalizeText(block.sourceSnippet || block.content).slice(0, 110);
      if (!snippet) return false;
      const candidate = paragraphs.items.find((paragraph) => normalizeText(paragraph.text).includes(snippet));
      if (!candidate) return false;
      candidate.select();
      await context.sync();
      return true;
    });
  }

  function openEditor(block) {
    editingId = block && block.id && savedBlocks.some((item) => item.id === block.id) ? block.id : null;
    pendingSourceSnippet = block && block.sourceSnippet ? block.sourceSnippet : "";
    editorHeading.textContent = editingId ? "Editar plantilla" : "Crear plantilla";
    titleInput.value = block ? block.title || "" : "";
    contentInput.value = block ? block.content || "" : "";
    saveButton.textContent = editingId ? "Guardar cambios" : "Guardar plantilla";
    editor.hidden = false;
    titleInput.focus();
    editor.scrollIntoView({ behavior: "smooth", block: "nearest" });
  }

  function closeEditor() {
    editor.hidden = true;
    editingId = null;
    pendingSourceSnippet = "";
    titleInput.value = "";
    contentInput.value = "";
  }

  loadDocumentButton.addEventListener("click", async () => {
    loadDocumentButton.disabled = true;
    showStatus("Leyendo los párrafos del documento abierto en Word…");
    try {
      documentBlocks = await readDocumentParagraphs();
      render();
      showStatus(documentBlocks.length
        ? "Se cargaron " + documentBlocks.length + " párrafos. Edita sus títulos y guarda únicamente los bloques que quieras conservar."
        : "No se encontraron párrafos con texto en el cuerpo del documento.", documentBlocks.length ? "" : "warning");
    } catch (error) {
      showStatus(error.message || "No fue posible cargar los párrafos del documento.", "error");
    } finally {
      loadDocumentButton.disabled = !wordAvailable;
    }
  });

  captureSelectionButton.addEventListener("click", async () => {
    if (!wordAvailable) return;
    captureSelectionButton.disabled = true;
    try {
      const selectedText = await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load("text");
        await context.sync();
        return String(selection.text || "").trim();
      });
      if (!selectedText) {
        showStatus("Primero selecciona en Word el párrafo o fragmento que quieres guardar.", "warning");
        return;
      }
      openEditor({
        title: defaultTitle(selectedText, 0),
        content: selectedText,
        sourceSnippet: locatorSnippet(selectedText),
        origin: "document"
      });
      showStatus("Selección capturada. Asigna un título y pulsa “Guardar plantilla”.");
    } catch (error) {
      showStatus(error.message || "No fue posible leer la selección de Word.", "error");
    } finally {
      captureSelectionButton.disabled = !wordAvailable;
    }
  });

  newBlockButton.addEventListener("click", () => openEditor(null));
  cancelButton.addEventListener("click", closeEditor);

  saveButton.addEventListener("click", () => {
    const title = titleInput.value.trim();
    const content = contentInput.value.trim();
    if (!content) {
      showStatus("Escribe o captura el contenido antes de guardar la plantilla.", "warning");
      contentInput.focus();
      return;
    }
    if (editingId) {
      const current = savedBlocks.find((item) => item.id === editingId);
      if (current) {
        current.title = title || defaultTitle(content, 0);
        current.content = content;
        current.sourceSnippet = pendingSourceSnippet || current.sourceSnippet || "";
      }
      persistBlocks();
      closeEditor();
      render();
      showStatus("Cambios guardados.");
      return;
    }
    const created = {
      id: makeId(),
      title: title || defaultTitle(content, 0),
      content,
      sourceSnippet: pendingSourceSnippet,
      sourceIndex: null,
      origin: pendingSourceSnippet ? "document" : "manual",
      savedAt: new Date().toISOString()
    };
    savedBlocks.unshift(created);
    persistBlocks();
    closeEditor();
    render();
    showStatus("Plantilla guardada: “" + created.title + "”. Ya puedes encontrarla desde el buscador.");
  });

  searchInput.addEventListener("input", render);

  exportButton.addEventListener("click", () => {
    const payload = { format: "biblioteca-respuestas-enel", version: 1, exportedAt: new Date().toISOString(), blocks: savedBlocks };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "biblioteca-respuestas-enel.json";
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
    showStatus("Biblioteca exportada. Conserva el archivo JSON como respaldo o impórtalo en otro navegador.");
  });

  importButton.addEventListener("click", () => importFile.click());
  importFile.addEventListener("change", async () => {
    const file = importFile.files && importFile.files[0];
    if (!file) return;
    try {
      const parsed = JSON.parse(await file.text());
      const incoming = Array.isArray(parsed) ? parsed : parsed.blocks;
      if (!Array.isArray(incoming)) throw new Error("El archivo no contiene una biblioteca válida.");
      let imported = 0;
      incoming.forEach((item) => {
        if (!item || typeof item.content !== "string" || !item.content.trim()) return;
        const duplicate = savedBlocks.some((saved) => saved.title === String(item.title || "") && saved.content === item.content);
        if (duplicate) return;
        savedBlocks.push({
          id: makeId(),
          title: String(item.title || defaultTitle(item.content, 0)),
          content: item.content,
          sourceSnippet: typeof item.sourceSnippet === "string" ? item.sourceSnippet : "",
          sourceIndex: null,
          origin: item.sourceSnippet ? "document" : "manual",
          savedAt: new Date().toISOString()
        });
        imported += 1;
      });
      persistBlocks();
      render();
      showStatus("Se importaron " + imported + " bloque(s). Los duplicados se omitieron.");
    } catch (error) {
      showStatus(error.message || "No se pudo importar el archivo JSON.", "error");
    } finally {
      importFile.value = "";
    }
  });

  function initialize() {
    render();
    if (typeof Office === "undefined" || typeof Office.onReady !== "function") {
      showNotice("No se pudo cargar Office.js. Abre este complemento dentro de Word en la web.", "warning");
      return;
    }
    Office.onReady((info) => {
      wordAvailable = !!(info && info.host === Office.HostType.Word && typeof Word !== "undefined");
      if (wordAvailable) {
        showNotice("Conectado a Word en la web. Puedes cargar párrafos o guardar una selección del documento.", "success");
        loadDocumentButton.disabled = false;
        captureSelectionButton.disabled = false;
      } else {
        showNotice("El panel está abierto, pero no detecta Word. Inícialo desde un documento de Word en Microsoft 365.", "warning");
      }
      render();
    });
  }

  loadDocumentButton.disabled = true;
  captureSelectionButton.disabled = true;
  initialize();
})();
