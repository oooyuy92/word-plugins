Office.onReady(({ host }) => {
  if (host === Office.HostType.Word) {
    initTabs();
    initBracketColor();
  }
});

// 选项卡切换
function initTabs() {
  document.querySelector(".tabs").addEventListener("click", (e) => {
    const tab = e.target.closest(".tab");
    if (!tab) return;

    document.querySelectorAll(".tab").forEach((t) => t.classList.remove("active"));
    document.querySelectorAll(".tab-content").forEach((c) => c.classList.remove("active"));

    tab.classList.add("active");
    document.getElementById("tab-" + tab.dataset.tab).classList.add("active");
  });
}

// 【】颜色功能
function initBracketColor() {
  const hex = document.getElementById("colorHex");
  const swatches = document.getElementById("colorSwatches");

  swatches.addEventListener("click", (e) => {
    const swatch = e.target.closest(".swatch");
    if (!swatch) return;
    swatches.querySelectorAll(".swatch").forEach((s) => s.classList.remove("selected"));
    swatch.classList.add("selected");
    hex.value = swatch.dataset.color;
  });

  hex.addEventListener("input", () => {
    swatches.querySelectorAll(".swatch").forEach((s) => s.classList.remove("selected"));
  });

  document.getElementById("applyColorBtn").addEventListener("click", applyBracketColor);
}

async function applyBracketColor() {
  const color = document.getElementById("colorHex").value;
  const statusEl = document.getElementById("colorStatus");
  const btn = document.getElementById("applyColorBtn");

  if (!/^#[0-9A-Fa-f]{6}$/.test(color)) {
    statusEl.textContent = "颜色格式无效，请输入如 #FF0000";
    return;
  }

  btn.disabled = true;
  statusEl.textContent = "";

  try {
    await Word.run(async (context) => {
      const results = context.document.body.search("【*】", {
        matchWildcards: true,
      });

      results.load("text");
      await context.sync();

      if (results.items.length === 0) {
        statusEl.textContent = "未找到任何【...】文本。";
        return;
      }

      for (const item of results.items) {
        item.font.color = color;
      }

      await context.sync();
      statusEl.textContent = "";
    });
  } catch (error) {
    statusEl.textContent = "出错：" + error.message;
  } finally {
    btn.disabled = false;
  }
}
