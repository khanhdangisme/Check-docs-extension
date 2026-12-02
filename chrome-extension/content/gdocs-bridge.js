/**
 * CheckDocs DATN — Content Script on https://docs.google.com/document/*
 * Handles selection capture & jumping to error snippets inside Google Docs.
 */

(() => {
  if (window.__CHECKDOCS_DATN_BRIDGE__) return;
  window.__CHECKDOCS_DATN_BRIDGE__ = true;

  function showToast(msg) {
    let el = document.getElementById("checkdocs-datn-toast");
    if (!el) {
      el = document.createElement("div");
      el.id = "checkdocs-datn-toast";
      Object.assign(el.style, {
        position: "fixed",
        bottom: "20px",
        right: "20px",
        zIndex: "2147483647",
        background: "#0f172a",
        color: "#f8fafc",
        padding: "10px 14px",
        borderRadius: "10px",
        fontSize: "12.5px",
        fontFamily:
          '-apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif',
        boxShadow: "0 10px 25px rgba(15, 23, 42, 0.25)",
        border: "1px solid #334155",
        maxWidth: "360px",
        transition: "opacity 0.2s ease",
      });
      document.body.appendChild(el);
    }
    el.textContent = msg;
    el.style.opacity = "1";
    clearTimeout(window.__checkdocsToastTimer);
    window.__checkdocsToastTimer = setTimeout(() => {
      if (el) el.style.opacity = "0";
    }, 3400);
  }

  function simulateClick(el) {
    if (!el) return false;
    ["mousedown", "mouseup", "click"].forEach((t) => {
      el.dispatchEvent(
        new MouseEvent(t, { bubbles: true, cancelable: true, view: window })
      );
    });
    return true;
  }

  async function captureSelectionText() {
    const domSel = window.getSelection()?.toString()?.trim();
    if (domSel) return domSel;

    try {
      const frame = document.querySelector(
        "iframe.docs-texteventtarget-iframe"
      );
      if (frame && frame.contentDocument) {
        frame.contentDocument.execCommand("copy");
      } else {
        document.execCommand("copy");
      }
      if (navigator.clipboard && navigator.clipboard.readText) {
        const clip = await navigator.clipboard.readText();
        if (clip && clip.trim()) return clip.trim();
      }
    } catch {
      // Clipboard may require explicit Ctrl+C from user
    }
    return "";
  }

  function findVisibleFindInput() {
    const selectors = [
      ".docs-findbar-input",
      ".docs-findandreplacedialog input[type='text']",
      ".docs-findandreplacedialog .docs-findinput-input",
      "input[aria-label*='Find' i]",
      "input[aria-label*='Tìm' i]",
    ];
    for (const sel of selectors) {
      const el = document.querySelector(sel);
      if (el && el.offsetParent !== null) return el;
    }
    return null;
  }

  async function locateSnippetInDocs(rawSnippet) {
    const clean = String(rawSnippet || "")
      .replace(/^\[(?:Hình ảnh|Ảnh|Khối hình ảnh)[^\]]*\]\s*/i, "")
      .replace(/\.\.\.$/, "")
      .replace(/\s+/g, " ")
      .trim()
      .slice(0, 52);

    if (!clean) {
      showToast("Đoạn này chỉ chứa hình ảnh không có chữ để tìm tự động.");
      return { jumped: false };
    }

    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(clean).catch(() => {});
    }

    let findInput = findVisibleFindInput();
    if (!findInput) {
      const editMenu = document.getElementById("docs-edit-menu");
      if (editMenu) {
        simulateClick(editMenu);
        await new Promise((r) => setTimeout(r, 120));
        const items = document.querySelectorAll(".goog-menuitem");
        for (const item of items) {
          const accel =
            item.querySelector(".goog-menuitem-accel")?.textContent || "";
          const label = item.textContent || "";
          if (
            /Ctrl\+[HF]/i.test(accel) ||
            /⌘[HF]/i.test(accel) ||
            /Find and replace|Tìm và thay thế/i.test(label)
          ) {
            simulateClick(item);
            break;
          }
        }
        await new Promise((r) => setTimeout(r, 180));
        findInput = findVisibleFindInput();
      }
    }

    if (findInput) {
      findInput.focus();
      const setter = Object.getOwnPropertyDescriptor(
        HTMLInputElement.prototype,
        "value"
      )?.set;
      if (setter) setter.call(findInput, clean);
      else findInput.value = clean;

      findInput.dispatchEvent(new Event("input", { bubbles: true }));
      findInput.dispatchEvent(new Event("change", { bubbles: true }));

      await new Promise((r) => setTimeout(r, 120));
      const nextBtn =
        document.querySelector(".docs-findandreplacedialog-button-next") ||
        document.querySelector(".docs-findbar-next") ||
        document.querySelector("[aria-label*='Next' i][role='button']") ||
        document.querySelector("[aria-label*='Tiếp' i][role='button']");

      if (nextBtn) {
        simulateClick(nextBtn);
      } else {
        findInput.dispatchEvent(
          new KeyboardEvent("keydown", {
            key: "Enter",
            code: "Enter",
            keyCode: 13,
            bubbles: true,
          })
        );
      }
      showToast(`CheckDocs: Đã nhảy tới "${clean.slice(0, 40)}"`);
      return { jumped: true };
    }

    showToast(
      `CheckDocs: Đã copy đoạn lỗi — nhấn Cmd/Ctrl+F rồi dán để nhảy tới "${clean.slice(0, 38)}"`
    );
    return { jumped: false };
  }

  chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
    (async () => {
      if (msg.type === "PING_BRIDGE") {
        sendResponse({ ok: true });
        return;
      }
      if (msg.type === "CAPTURE_SELECTION") {
        const text = await captureSelectionText();
        sendResponse({ ok: true, text });
        return;
      }
      if (msg.type === "LOCATE_SNIPPET") {
        const res = await locateSnippetInDocs(msg.snippet);
        sendResponse({ ok: true, ...res });
        return;
      }
    })().catch((err) => {
      sendResponse({
        ok: false,
        error: err && err.message ? err.message : String(err),
      });
    });
    return true;
  });
})();
