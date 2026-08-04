const DEFAULT_CONTENT = {
  surveyUrl: "PASTE_MICROSOFT_FORMS_LINK_HERE",
  workshop: {
    date: "根据调查反馈确定",
    venue: "HKUST · 地点待定",
    language: "中文 + English",
    status: "正在收集问题，Workshop 内容会跟着大家的需求更新。"
  }
};

const STORAGE_KEY = "hkust-enrollment-workshop-checklist-v1";
const header = document.getElementById("siteHeader");
const menuButton = document.getElementById("menuButton");
const siteNav = document.getElementById("siteNav");
const toast = document.getElementById("toast");
let toastTimer;

function showToast(message) {
  window.clearTimeout(toastTimer);
  toast.textContent = message;
  toast.classList.add("is-visible");
  toastTimer = window.setTimeout(() => toast.classList.remove("is-visible"), 4200);
}

function isUsableUrl(value) {
  if (!value || value.includes("PASTE_")) return false;
  try {
    const url = new URL(value);
    return url.protocol === "https:" || url.protocol === "http:";
  } catch {
    return false;
  }
}

function applyContent(content) {
  const config = {
    ...DEFAULT_CONTENT,
    ...content,
    workshop: { ...DEFAULT_CONTENT.workshop, ...(content?.workshop || {}) }
  };

  document.getElementById("workshopDate").textContent = config.workshop.date;
  document.getElementById("workshopVenue").textContent = config.workshop.venue;
  document.getElementById("workshopLanguage").textContent = config.workshop.language;
  document.getElementById("workshopStatus").textContent = config.workshop.status;

  document.querySelectorAll("[data-survey-link]").forEach((link) => {
    if (isUsableUrl(config.surveyUrl)) {
      link.href = config.surveyUrl;
      link.target = "_blank";
      link.rel = "noopener noreferrer";
    } else {
      link.href = "#survey";
      link.addEventListener("click", (event) => {
        if (link.closest("#survey")) event.preventDefault();
        showToast("表单入口已经预留。把 Microsoft Forms 的“收集回复”链接发给我，就可以接上。");
      });
    }
  });
}

async function loadContent() {
  try {
    const response = await fetch("data/workshop-content.json", { cache: "no-store" });
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    applyContent(await response.json());
  } catch (error) {
    console.info("Using built-in workshop content.", error);
    applyContent(DEFAULT_CONTENT);
  }
}

function setMenu(open) {
  menuButton.setAttribute("aria-expanded", String(open));
  siteNav.classList.toggle("is-open", open);
  document.body.style.overflow = open ? "hidden" : "";
}

menuButton.addEventListener("click", () => setMenu(menuButton.getAttribute("aria-expanded") !== "true"));
siteNav.addEventListener("click", (event) => {
  if (event.target.closest("a")) setMenu(false);
});
document.addEventListener("keydown", (event) => {
  if (event.key === "Escape") setMenu(false);
});

function syncHeader() {
  header.classList.toggle("is-scrolled", window.scrollY > 24);
}
syncHeader();
window.addEventListener("scroll", syncHeader, { passive: true });

document.querySelectorAll(".topic-trigger").forEach((button) => {
  button.addEventListener("click", () => {
    const item = button.closest(".topic-item");
    const panel = item.querySelector(".topic-panel");
    const willOpen = !item.classList.contains("is-open");
    item.classList.toggle("is-open", willOpen);
    button.setAttribute("aria-expanded", String(willOpen));
    panel.hidden = !willOpen;
  });
});

document.querySelectorAll(".faq-item button").forEach((button) => {
  button.addEventListener("click", () => {
    const item = button.closest(".faq-item");
    const panel = item.querySelector("div");
    const willOpen = !item.classList.contains("is-open");
    item.classList.toggle("is-open", willOpen);
    button.setAttribute("aria-expanded", String(willOpen));
    panel.hidden = !willOpen;
  });
});

const checkboxes = [...document.querySelectorAll("[data-check-item]")];

function readChecklist() {
  try {
    return JSON.parse(localStorage.getItem(STORAGE_KEY) || "{}");
  } catch {
    return {};
  }
}

function updateProgress() {
  const complete = checkboxes.filter((box) => box.checked).length;
  const percent = Math.round((complete / checkboxes.length) * 100);
  const messages = [
    "从第一项开始吧。",
    "很好，路线开始清楚了。",
    "已经准备一半以上。",
    "差最后一点，稳稳的。",
    "准备完成，Workshop 见！"
  ];
  const messageIndex = complete === checkboxes.length ? 4 : Math.min(3, Math.floor(complete / 1.5));
  document.getElementById("progressRing").style.setProperty("--progress", `${percent}%`);
  document.getElementById("progressPercent").textContent = `${percent}%`;
  document.getElementById("progressMessage").textContent = messages[messageIndex];
}

function saveChecklist() {
  const state = Object.fromEntries(checkboxes.map((box) => [box.dataset.checkItem, box.checked]));
  try { localStorage.setItem(STORAGE_KEY, JSON.stringify(state)); } catch { /* storage may be unavailable */ }
  updateProgress();
}

const savedChecklist = readChecklist();
checkboxes.forEach((box) => {
  box.checked = Boolean(savedChecklist[box.dataset.checkItem]);
  box.addEventListener("change", saveChecklist);
});
document.getElementById("resetChecklist").addEventListener("click", () => {
  checkboxes.forEach((box) => { box.checked = false; });
  saveChecklist();
  showToast("准备清单已重新开始。");
});
updateProgress();

const revealObserver = new IntersectionObserver((entries, observer) => {
  entries.forEach((entry) => {
    if (!entry.isIntersecting) return;
    entry.target.classList.add("is-visible");
    observer.unobserve(entry.target);
  });
}, { threshold: .12 });
document.querySelectorAll(".reveal").forEach((element) => revealObserver.observe(element));

const navLinks = [...document.querySelectorAll('.site-nav a[href^="#"]:not(.nav-cta)')];
const sectionObserver = new IntersectionObserver((entries) => {
  entries.forEach((entry) => {
    if (!entry.isIntersecting) return;
    navLinks.forEach((link) => link.classList.toggle("is-active", link.getAttribute("href") === `#${entry.target.id}`));
  });
}, { rootMargin: "-35% 0px -58%", threshold: 0 });
document.querySelectorAll("main section[id]").forEach((section) => sectionObserver.observe(section));

loadContent();
