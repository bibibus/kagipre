(() => {
  const EXT_PATTERN = /\.(pdf|jpe?g|png|gif|webp|txt|docx|xlsx|pptx|ppsx)(?=$|[?&#])/i;
  const processed = new WeakSet();
  const LABELS = {
    image: "プレビュー（画像）",
    pdf: "プレビュー（PDF）",
    text: "プレビュー（テキスト）",
    docx: "プレビュー（Word）",
    xlsx: "プレビュー（Excel）",
    pptx: "プレビュー（PowerPoint）",
  };

  async function pptxTextFallback(container, buf) {
    container.textContent = "";
    const zip = await JSZip.loadAsync(buf);
    const slideFiles = Object.keys(zip.files)
      .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
      .sort((a, b) => {
        const na = parseInt(a.match(/(\d+)/)[1], 10);
        const nb = parseInt(b.match(/(\d+)/)[1], 10);
        return na - nb;
      });

    if (slideFiles.length === 0) {
      container.textContent = "スライドが見つかりませんでした。";
      return;
    }
    const note = document.createElement("div");
    note.className = "pav-pptx-fallback-note";
    note.textContent = "完全な見た目の再現に失敗したため、テキストのみ抽出して表示しています。";
    container.appendChild(note);

    for (let i = 0; i < slideFiles.length; i++) {
      const xml = await zip.file(slideFiles[i]).async("string");
      const doc = new DOMParser().parseFromString(xml, "application/xml");
      const texts = Array.from(doc.getElementsByTagName("a:t")).map((n) => n.textContent);
      const slideBox = document.createElement("div");
      slideBox.className = "pav-pptx-slide";
      const title = document.createElement("div");
      title.className = "pav-pptx-slide-title";
      title.textContent = "スライド " + (i + 1);
      slideBox.appendChild(title);
      const body = document.createElement("div");
      body.className = "pav-pptx-slide-body";
      body.textContent = texts.length ? texts.join("\n") : "（テキストなし）";
      slideBox.appendChild(body);
      container.appendChild(slideBox);
    }
  }

  function fileKind(href) {
    const match = href.match(EXT_PATTERN);
    if (!match) return null;
    const ext = match[1].toLowerCase();
    if (ext === "pdf") return "pdf";
    if (ext === "txt") return "text";
    if (ext === "docx") return "docx";
    if (ext === "xlsx") return "xlsx";
    if (ext === "pptx" || ext === "ppsx") return "pptx";
    return "image";
  }

  async function buildViewer(kind, href) {
    const wrap = document.createElement("div");
    wrap.className = "pav-preview-wrap";

    const label = document.createElement("div");
    label.className = "pav-preview-label";
    label.textContent = LABELS[kind];
    wrap.appendChild(label);

    if (kind === "image") {
      const img = document.createElement("img");
      img.src = href;
      img.className = "pav-preview pav-preview-image";
      wrap.appendChild(img);
    } else if (kind === "pdf") {
      const iframe = document.createElement("iframe");
      iframe.src = href;
      iframe.className = "pav-preview pav-preview-pdf";
      wrap.appendChild(iframe);
    } else if (kind === "text") {
      const pre = document.createElement("pre");
      pre.className = "pav-preview pav-preview-text";
      pre.textContent = "読み込み中...";
      wrap.appendChild(pre);
      try {
        const res = await fetch(href, { credentials: "include" });
        pre.textContent = await res.text();
      } catch (err) {
        pre.textContent = "読み込みに失敗しました。";
      }
    } else if (kind === "docx") {
      const container = document.createElement("div");
      container.className = "pav-preview pav-preview-docx";
      container.textContent = "読み込み中...";
      wrap.appendChild(container);
      try {
        const res = await fetch(href, { credentials: "include" });
        const buf = await res.arrayBuffer();
        container.textContent = "";
        await docx.renderAsync(buf, container, container, { inWrapper: false });
      } catch (err) {
        container.textContent = "読み込みに失敗しました。";
      }
    } else if (kind === "xlsx") {
      const container = document.createElement("div");
      container.className = "pav-preview pav-preview-xlsx";
      container.textContent = "読み込み中...";
      wrap.appendChild(container);
      try {
        const res = await fetch(href, { credentials: "include" });
        const buf = await res.arrayBuffer();
        const book = XLSX.read(new Uint8Array(buf), { type: "array" });
        const sheet = book.Sheets[book.SheetNames[0]];
        container.innerHTML = XLSX.utils.sheet_to_html(sheet);
      } catch (err) {
        container.textContent = "読み込みに失敗しました。";
      }
    } else if (kind === "pptx") {
      const container = document.createElement("div");
      container.className = "pav-preview pav-preview-pptx";
      container.textContent = "読み込み中...";
      wrap.appendChild(container);

      let buf;
      try {
        const res = await fetch(href, { credentials: "include" });
        buf = await res.arrayBuffer();
      } catch (err) {
        container.textContent = "読み込みに失敗しました。";
        return wrap;
      }

      try {
        container.textContent = "";
        const nav = document.createElement("div");
        nav.className = "pav-pptx-nav";
        const prevBtn = document.createElement("button");
        prevBtn.type = "button";
        prevBtn.textContent = "◀ 前へ";
        const status = document.createElement("span");
        status.className = "pav-pptx-status";
        const nextBtn = document.createElement("button");
        nextBtn.type = "button";
        nextBtn.textContent = "次へ ▶";
        nav.appendChild(prevBtn);
        nav.appendChild(status);
        nav.appendChild(nextBtn);
        container.appendChild(nav);

        const canvas = document.createElement("canvas");
        canvas.className = "pav-pptx-canvas";
        container.appendChild(canvas);

        const pptxViewer = new PptxViewJS.PPTXViewer({ canvas });
        await pptxViewer.loadFile(new Blob([buf]));
        await pptxViewer.render();

        const updateStatus = () => {
          status.textContent =
            (pptxViewer.getCurrentSlideIndex() + 1) + " / " + pptxViewer.getSlideCount();
        };
        updateStatus();

        prevBtn.addEventListener("click", async () => {
          await pptxViewer.previousSlide();
          updateStatus();
        });
        nextBtn.addEventListener("click", async () => {
          await pptxViewer.nextSlide();
          updateStatus();
        });
      } catch (err) {
        try {
          await pptxTextFallback(container, buf);
        } catch (err2) {
          container.textContent = "読み込みに失敗しました。";
        }
      }
    }
    return wrap;
  }

  function attachButton(link) {
    if (processed.has(link)) return;
    const kind = fileKind(link.href);
    if (!kind) return;
    processed.add(link);

    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "pav-toggle-btn";
    btn.textContent = "[表示]";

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
    root.querySelectorAll("a[href]").forEach(attachButton);
  }

  scan(document.body);

  const observer = new MutationObserver((mutations) => {
    for (const mutation of mutations) {
      mutation.addedNodes.forEach((node) => {
        if (node.nodeType !== Node.ELEMENT_NODE) return;
        if (node.matches?.("a[href]")) attachButton(node);
        scan(node);
      });
    }
  });
  observer.observe(document.body, { childList: true, subtree: true });
})();
