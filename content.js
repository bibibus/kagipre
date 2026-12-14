(() => {
  const EXT_PATTERN = /\.(pdf|jpe?g|png|gif|webp|txt|docx|xlsx|pptx|ppsx)(?=$|[?&#])/i;
  const KIND_BY_EXT = { pdf: "pdf", txt: "text", docx: "docx", xlsx: "xlsx", pptx: "pptx", ppsx: "pptx" };
  const LABELS = {
    image: "プレビュー（画像）",
    pdf: "プレビュー（PDF）",
    text: "プレビュー（テキスト）",
    docx: "プレビュー（Word）",
    xlsx: "プレビュー（Excel）",
    pptx: "プレビュー（PowerPoint）",
  };
  const FAILED = "読み込みに失敗しました。";
  const processed = new WeakSet();

  function el(tag, className, text) {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (text !== undefined) node.textContent = text;
    return node;
  }

  function fileKind(href) {
    const match = href.match(EXT_PATTERN);
    if (!match) return null;
    return KIND_BY_EXT[match[1].toLowerCase()] || "image";
  }

  async function fetchBuffer(href) {
    const res = await fetch(href, { credentials: "include" });
    return res.arrayBuffer();
  }

  async function pptxTextFallback(container, buf) {
    const zip = await JSZip.loadAsync(buf);
    const slideNumber = (name) => parseInt(name.match(/(\d+)/)[1], 10);
    const slideFiles = Object.keys(zip.files)
      .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
      .sort((a, b) => slideNumber(a) - slideNumber(b));

    container.textContent = "";
    if (slideFiles.length === 0) {
      container.textContent = "スライドが見つかりませんでした。";
      return;
    }
    container.appendChild(
      el("div", "pav-pptx-fallback-note", "完全な見た目の再現に失敗したため、テキストのみ抽出して表示しています。")
    );

    for (const [i, file] of slideFiles.entries()) {
      const xml = await zip.file(file).async("string");
      const doc = new DOMParser().parseFromString(xml, "application/xml");
      const texts = Array.from(doc.getElementsByTagName("a:t"), (n) => n.textContent);
      const slide = el("div", "pav-pptx-slide");
      slide.appendChild(el("div", "pav-pptx-slide-title", "スライド " + (i + 1)));
      slide.appendChild(el("div", "pav-pptx-slide-body", texts.length ? texts.join("\n") : "（テキストなし）"));
      container.appendChild(slide);
    }
  }

  async function renderPptx(container, buf) {
    container.textContent = "";
    const prevBtn = el("button", null, "◀ 前へ");
    const nextBtn = el("button", null, "次へ ▶");
    prevBtn.type = nextBtn.type = "button";
    const status = el("span", "pav-pptx-status");
    const nav = el("div", "pav-pptx-nav");
    nav.append(prevBtn, status, nextBtn);
    const canvas = el("canvas", "pav-pptx-canvas");
    container.append(nav, canvas);

    const viewer = new PptxViewJS.PPTXViewer({ canvas });
    await viewer.loadFile(new Blob([buf]));
    await viewer.render();

    const updateStatus = () => {
      status.textContent = viewer.getCurrentSlideIndex() + 1 + " / " + viewer.getSlideCount();
    };
    updateStatus();
    prevBtn.addEventListener("click", async () => {
      await viewer.previousSlide();
      updateStatus();
    });
    nextBtn.addEventListener("click", async () => {
      await viewer.nextSlide();
      updateStatus();
    });
  }

  // 中身を読み込んで container に描く処理。kind ごとの違いはここだけ。
  const RENDERERS = {
    async text(container, href) {
      const res = await fetch(href, { credentials: "include" });
      container.textContent = await res.text();
    },
    async docx(container, href) {
      const buf = await fetchBuffer(href);
      container.textContent = "";
      await docx.renderAsync(buf, container, container, { inWrapper: false });
    },
    async xlsx(container, href) {
      const book = XLSX.read(new Uint8Array(await fetchBuffer(href)), { type: "array" });
      container.innerHTML = XLSX.utils.sheet_to_html(book.Sheets[book.SheetNames[0]]);
    },
    async pptx(container, href) {
      const buf = await fetchBuffer(href);
      try {
        await renderPptx(container, buf);
      } catch (err) {
        await pptxTextFallback(container, buf);
      }
    },
  };

  async function buildViewer(kind, href) {
    const wrap = el("div", "pav-preview-wrap");
    wrap.appendChild(el("div", "pav-preview-label", LABELS[kind]));

    if (kind === "image" || kind === "pdf") {
      const media = el(kind === "image" ? "img" : "iframe", `pav-preview pav-preview-${kind}`);
      media.src = href;
      wrap.appendChild(media);
      return wrap;
    }

    const container = el(kind === "text" ? "pre" : "div", `pav-preview pav-preview-${kind}`, "読み込み中...");
    wrap.appendChild(container);
    try {
      await RENDERERS[kind](container, href);
    } catch (err) {
      container.textContent = FAILED;
    }
    return wrap;
  }

  function attachButton(link) {
    if (processed.has(link)) return;
    const kind = fileKind(link.href);
    if (!kind) return;
    processed.add(link);

    const btn = el("button", "pav-toggle-btn", "[表示]");
    btn.type = "button";

    let viewer = null;
    btn.addEventListener("click", async (e) => {
      e.preventDefault();
      e.stopPropagation();
      if (viewer) {
        viewer.remove();
        viewer = null;
        btn.textContent = "[表示]";
        return;
      }
      viewer = await buildViewer(kind, link.href);
      btn.insertAdjacentElement("afterend", viewer);
      btn.textContent = "[閉じる]";
    });

    link.insertAdjacentElement("afterend", btn);
  }

  function scan(root) {
    if (root.matches?.("a[href]")) attachButton(root);
    root.querySelectorAll("a[href]").forEach(attachButton);
  }

  scan(document.body);

  new MutationObserver((mutations) => {
    for (const mutation of mutations) {
      mutation.addedNodes.forEach((node) => {
        if (node.nodeType === Node.ELEMENT_NODE) scan(node);
      });
    }
  }).observe(document.body, { childList: true, subtree: true });
})();
