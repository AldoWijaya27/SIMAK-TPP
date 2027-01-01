const LOCAL_ENDPOINT = "http://127.0.0.1:47831/token";

const tokenStateEl = document.getElementById("token-state");
const btnKadis = document.getElementById("btn-kadis");
const btnSekdis = document.getElementById("btn-sekdis");
const btnClear = document.getElementById("btn-clear");
const statusEl = document.getElementById("status-msg");

let currentToken = "";

function setStatus(text, type = "") {
  statusEl.textContent = text;
  statusEl.className = "status" + (type ? " " + type : "");
}

function renderTokenState(token, capturedAt) {
  currentToken = token || "";
  const hasToken = currentToken.startsWith("Bearer ");
  btnKadis.disabled = !hasToken;
  btnSekdis.disabled = !hasToken;

  if (hasToken) {
    let timeText = "";
    if (capturedAt) {
      const dt = new Date(capturedAt);
      if (!Number.isNaN(dt.getTime())) {
        timeText = ` (${dt.toLocaleTimeString("id-ID")})`;
      }
    }
    tokenStateEl.className = "state state-ready";
    tokenStateEl.innerHTML = `Header siap dikirim${timeText}.<br><small>Pilih tombol akun yang sesuai di bawah.</small>`;
  } else {
    tokenStateEl.className = "state state-empty";
    tokenStateEl.innerHTML = `Belum ada header tertangkap.<br><small>Login &amp; buka halaman di kinerja.bkn.go.id terlebih dahulu.</small>`;
  }
}

async function copyFallback(text) {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    return false;
  }
}

async function sendToken(role, label) {
  if (!currentToken) {
    setStatus("Header belum tersedia.", "err");
    return;
  }

  setStatus(`Mengirim ${label}...`, "");
  const copied = await copyFallback(currentToken);

  try {
    const resp = await fetch(LOCAL_ENDPOINT, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ role, token: currentToken })
    });

    if (resp.ok) {
      setStatus(`✓ ${label} terkirim ke SIMAK-TPP!`, "ok");
      return;
    }
    throw new Error(`HTTP ${resp.status}`);
  } catch {
    if (copied) {
      setStatus(`SIMAK-TPP belum menunggu; header ${label} disalin ke clipboard.`, "warn");
    } else {
      setStatus("Gagal mengirim ke SIMAK-TPP. Pastikan Step Download SKP sedang berjalan.", "err");
    }
  }
}

btnKadis.addEventListener("click", () => sendToken("kadis", "SKP Kadis"));
btnSekdis.addEventListener("click", () => sendToken("sekdis", "SKP Sekdis"));

btnClear.addEventListener("click", () => {
  chrome.storage.local.remove(["lastToken", "lastCapturedAt"], () => {
    renderTokenState("", null);
    setStatus("Header tersimpan dihapus.", "");
  });
});

chrome.storage.local.get(["lastToken", "lastCapturedAt"], (res) => {
  renderTokenState(res.lastToken || "", res.lastCapturedAt || null);
});
