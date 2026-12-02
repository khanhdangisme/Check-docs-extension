/**
 * CheckDocs DATN — Chrome Extension MV3 Service Worker
 * Supports Chrome, Edge, Brave, Opera, Vivaldi, Coc Coc.
 */

const DOC_URL_REGEX =
  /https:\/\/docs\.google\.com\/document\/(?:u\/\d+\/)?d\/([a-zA-Z0-9_-]+)/;

if (chrome.sidePanel && chrome.sidePanel.setPanelBehavior) {
  chrome.sidePanel
    .setPanelBehavior({ openPanelOnActionClick: true })
    .catch(() => {});
}

chrome.action.onClicked.addListener(async (tab) => {
  if (chrome.sidePanel && chrome.sidePanel.open && tab && tab.id) {
    try {
      await chrome.sidePanel.open({ tabId: tab.id });
      return;
    } catch {
      // Fallback below
    }
  }
  await chrome.windows.create({
    url: chrome.runtime.getURL("sidepanel/sidepanel.html"),
    type: "popup",
    width: 390,
    height: 780,
  });
});

function parseDocUrl(url) {
  const m = String(url || "").match(DOC_URL_REGEX);
  if (!m) return { docId: null, accountSlot: null };
  const slotMatch = String(url || "").match(/\/document\/u\/(\d+)\//);
  return {
    docId: m[1],
    accountSlot: slotMatch ? slotMatch[1] : null,
  };
}

async function getActiveTabInfo() {
  const tabs = await chrome.tabs.query({ active: true, currentWindow: true });
  const tab = tabs[0];
  if (!tab) return null;
  const { docId, accountSlot } = parseDocUrl(tab.url);
  return {
    tabId: tab.id,
    url: tab.url || "",
    title:
      (tab.title || "Google Docs").replace(/\s*-\s*Google (?:Docs|Tài liệu)$/i, "") ||
      "Google Docs",
    docId,
    accountSlot,
    isGoogleDoc: Boolean(docId),
  };
}

function arrayBufferToBase64(buffer) {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  const parts = [];
  for (let i = 0; i < bytes.length; i += chunkSize) {
    parts.push(String.fromCharCode(...bytes.subarray(i, i + chunkSize)));
  }
  return btoa(parts.join(""));
}

function sendTabMessage(tabId, message) {
  return new Promise((resolve, reject) => {
    chrome.tabs.sendMessage(tabId, message, (resp) => {
      if (chrome.runtime.lastError) {
        reject(new Error(chrome.runtime.lastError.message));
        return;
      }
      resolve(resp);
    });
  });
}

async function ensureContentScript(tabId) {
  try {
    const ping = await sendTabMessage(tabId, { type: "PING_BRIDGE" });
    if (ping && ping.ok) return true;
  } catch {
    await chrome.scripting.executeScript({
      target: { tabId },
      files: ["content/gdocs-bridge.js"],
    });
  }
  return true;
}

async function fetchDocxFromGoogleDocs(docId, accountSlot) {
  const prefix =
    accountSlot !== null
      ? `https://docs.google.com/document/u/${accountSlot}/d/`
      : "https://docs.google.com/document/d/";
  const url = `${prefix}${encodeURIComponent(docId)}/export?format=docx`;

  const resp = await fetch(url, { credentials: "include" });
  if (!resp.ok) {
    throw new Error(
      `Không đọc được tài liệu Google Docs (HTTP ${resp.status}). Hãy đảm bảo bạn đã đăng nhập đúng tài khoản Google có quyền xem file này.`
    );
  }
  const ct = (resp.headers.get("content-type") || "").toLowerCase();
  if (ct.includes("text/html")) {
    throw new Error(
      "Google Docs yêu cầu đăng nhập lại hoặc tài khoản hiện tại chưa có quyền tải file này."
    );
  }
  const buf = await resp.arrayBuffer();
  return arrayBufferToBase64(buf);
}

chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
  (async () => {
    switch (message.type) {
      case "GET_ACTIVE_TAB": {
        const info = await getActiveTabInfo();
        sendResponse({ ok: true, data: info });
        break;
      }

      case "FETCH_ACTIVE_GDOCS_DOCX": {
        const info = await getActiveTabInfo();
        if (!info || !info.isGoogleDoc) {
          throw new Error(
            "Tab hiện tại không phải Google Docs. Hãy mở 1 tài liệu docs.google.com/document/d/... rồi bấm Quét."
          );
        }
        const base64 = await fetchDocxFromGoogleDocs(
          info.docId,
          info.accountSlot
        );
        sendResponse({
          ok: true,
          docId: info.docId,
          title: info.title,
          base64,
        });
        break;
      }

      case "CAPTURE_GDOCS_SELECTION": {
        const info = await getActiveTabInfo();
        if (!info || !info.isGoogleDoc) {
          throw new Error("Hãy mở tab Google Docs trước khi lấy vùng bôi đen.");
        }
        await ensureContentScript(info.tabId);
        const sel = await sendTabMessage(info.tabId, {
          type: "CAPTURE_SELECTION",
        });
        sendResponse({ ok: true, text: (sel && sel.text) || "" });
        break;
      }

      case "LOCATE_IN_GDOCS": {
        const info = await getActiveTabInfo();
        if (!info || !info.isGoogleDoc) {
          throw new Error("Không tìm thấy tab Google Docs đang mở.");
        }
        await ensureContentScript(info.tabId);
        const res = await sendTabMessage(info.tabId, {
          type: "LOCATE_SNIPPET",
          snippet: message.snippet || "",
        });
        sendResponse({ ok: true, jumped: Boolean(res && res.jumped) });
        break;
      }

      case "CALL_APPS_SCRIPT_BRIDGE": {
        const { bridgeUrl, payload } = message;
        if (!bridgeUrl) {
          throw new Error("Chưa cấu hình URL Apps Script Bridge.");
        }
        const resp = await fetch(bridgeUrl, {
          method: "POST",
          headers: { "Content-Type": "text/plain;charset=utf-8" },
          body: JSON.stringify(payload),
        });
        const text = await resp.text();
        let data;
        try {
          data = JSON.parse(text);
        } catch {
          throw new Error(
            "Apps Script Bridge không trả về JSON hợp lệ. Kiểm tra lại URL `/exec` và quyền truy cập (Anyone)."
          );
        }
        if (!data.ok) {
          throw new Error(
            data.error || "Apps Script Bridge báo lỗi khi sửa tài liệu."
          );
        }
        sendResponse({ ok: true, data });
        break;
      }

      default:
        sendResponse({ ok: false, error: `Unknown message: ${message.type}` });
    }
  })().catch((err) => {
    sendResponse({
      ok: false,
      error: err && err.message ? err.message : String(err),
    });
  });

  return true;
});
