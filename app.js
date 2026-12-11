const SWEET_QUOTES = [
  "Siz bugun ajoyib natijalarga erishishga qodirsiz, iste’dod egasi!",
  "Har bir yangi sahifa — sizning porloq kelajagingiz sari yana bir qadam ✨",
  "Mehnat bilan qilingan har bir ish albatta qadr topadi — siz zo‘rsiz!",
  "Tabassumingiz va intilishingiz eng chiroyli kuchdir 🌸",
  "Bugun yozgan satrlaringiz ertaga katta yutuqlarga aylanadi 💫",
  "Sizga ishonamiz — eng yaxshi g‘oyalar doim sizdan chiqadi!"
];

const CATEGORIES = [
  {
    id: "referat",
    title: "📗 Referatlar",
    ext: ".docx",
    needAuthor: true,
    note: "Tartibli, ravon va mazmunli ilmiy matn.",
    sizes: [
      { value: "small", label: "5–8 bet (Yengil va aniq)" },
      { value: "medium", label: "10–14 bet (Batafsil)" },
      { value: "large", label: "15–20 bet (Keng qamrovli)" }
    ]
  },
  {
    id: "presentation",
    title: "📊 Taqdimotlar",
    ext: ".pptx",
    needAuthor: true,
    note: "Ko‘zni quvontiradigan slaydlar uslubi.",
    sizes: [
      { value: "6", label: "6 ta slayd" },
      { value: "10", label: "10 ta slayd" },
      { value: "15", label: "15 ta slayd" }
    ]
  },
  {
    id: "coursework",
    title: "📚 Kurs ishlari",
    ext: ".docx",
    needAuthor: true,
    note: "Chuqqur tahlil va mustahkam tuzilma.",
    sizes: [
      { value: "medium", label: "15–20 bet" },
      { value: "large", label: "25–30 bet" }
    ]
  },
  {
    id: "independent",
    title: "📘 Mustaqil ishlar",
    ext: ".docx",
    needAuthor: true,
    note: "Mustaqil fikr va tiniq xulosalar.",
    sizes: [
      { value: "small", label: "5–8 bet" },
      { value: "medium", label: "10–12 bet" }
    ]
  },
  {
    id: "thesis",
    title: "📙 Tezislar",
    ext: ".docx",
    needAuthor: true,
    note: "Eng muhim g‘oyalar jamlanmasi.",
    sizes: [
      { value: "small", label: "3–5 bet" },
      { value: "medium", label: "6–8 bet" }
    ]
  },
  {
    id: "article",
    title: "📰 Maqolalar",
    ext: ".docx",
    needAuthor: true,
    note: "O‘qishli, jonli va ta’sirchan uslub.",
    sizes: [
      { value: "small", label: "4–6 bet" },
      { value: "medium", label: "7–10 bet" }
    ]
  },
  {
    id: "glossary",
    title: "💡 Glossarylar",
    ext: ".docx",
    needAuthor: false,
    note: "Muhim atamalar va tushunarli izohlar.",
    sizes: [
      { value: "15", label: "15 ta atama" },
      { value: "30", label: "30 ta atama" }
    ]
  },
  {
    id: "test",
    title: "📕 Testlar",
    ext: ".docx",
    needAuthor: false,
    note: "Bilimni sinash uchun puxta savollar.",
    sizes: [
      { value: "10", label: "10 ta savol" },
      { value: "20", label: "20 ta savol" }
    ]
  },
  {
    id: "crossword",
    title: "🧩 Krossvordlar",
    ext: ".docx",
    needAuthor: false,
    note: "Aqlni charxlaydigan qiziqarli topishmoqlar.",
    sizes: [
      { value: "10", label: "10 ta so‘z" },
      { value: "15", label: "15 ta so‘z" }
    ]
  }
];

let currentCat = CATEGORIES[0];
let quoteIndex = 0;

const categoryListEl = document.getElementById("categoryList");
const activePillEl = document.getElementById("activeCategoryPill");
const sizeSelectEl = document.getElementById("sizeSelect");
const designBoxEl = document.getElementById("designBox");
const authorBoxEl = document.getElementById("authorBox");
const topicInputEl = document.getElementById("topicInput");
const topicHintEl = document.getElementById("topicHint");
const liveSweetEl = document.getElementById("liveSweetMessage");
const cheerBtnEl = document.getElementById("cheerBtn");
const studyFormEl = document.getElementById("studyForm");
const resultPanelEl = document.getElementById("resultPanel");

function showSweetMessage(customText = null) {
  if (customText) {
    liveSweetEl.textContent = customText;
  } else {
    quoteIndex = (quoteIndex + 1) % SWEET_QUOTES.length;
    liveSweetEl.textContent = SWEET_QUOTES[quoteIndex];
  }
  liveSweetEl.parentElement.classList.remove("animate-pop");
  void liveSweetEl.parentElement.offsetWidth;
  liveSweetEl.parentElement.classList.add("animate-pop");
}

function attachTilt(el) {
  el.addEventListener("mousemove", (e) => {
    const rect = el.getBoundingClientRect();
    const x = (e.clientX - rect.left) / rect.width - 0.5;
    const y = (e.clientY - rect.top) / rect.height - 0.5;
    el.style.transform = `perspective(700px) rotateX(${(-y * 7).toFixed(2)}deg) rotateY(${(x * 8).toFixed(2)}deg) translateY(-2px)`;
  });
  el.addEventListener("mouseleave", () => {
    el.style.transform = "perspective(700px) rotateX(0deg) rotateY(0deg) translateY(0)";
  });
}

function renderCategories() {
  categoryListEl.innerHTML = "";
  CATEGORIES.forEach((cat) => {
    const isSelected = cat.id === currentCat.id;
    const card = document.createElement("button");
    card.type = "button";
    card.className = `tilt-card w-full text-left px-4 py-3 rounded-2xl border flex items-center justify-between gap-2 ${
      isSelected
        ? "bg-gradient-to-r from-pink-500/20 via-violet-500/20 to-cyan-500/15 border-pink-400/50 text-white shadow-lg shadow-pink-500/10"
        : "bg-slate-950/60 border-white/10 text-slate-300 hover:border-white/25 hover:text-white"
    }`;
    card.innerHTML = `
      <span class="font-semibold text-sm">${cat.title}</span>
      <span class="text-xs px-2 py-0.5 rounded-lg bg-white/5 text-slate-300">${cat.ext}</span>
    `;
    card.addEventListener("click", () => {
      selectCategory(cat);
      showSweetMessage(`${cat.title} tanlandi — ${cat.note.toLowerCase()}`);
    });
    attachTilt(card);
    categoryListEl.appendChild(card);
  });
}

function selectCategory(cat) {
  currentCat = cat;
  activePillEl.textContent = `${cat.title} • ${cat.ext}`;
  sizeSelectEl.innerHTML = cat.sizes
    .map((s) => `<option value="${s.value}">${s.label}</option>`)
    .join("");
  designBoxEl.classList.toggle("hidden", cat.id !== "presentation");
  authorBoxEl.classList.toggle("hidden", !cat.needAuthor);
  renderCategories();
}

topicInputEl.addEventListener("input", () => {
  const len = topicInputEl.value.trim().length;
  if (len === 0) {
    topicHintEl.textContent = "Chiroyli mavzu — yarim muvaffaqiyat ✨";
  } else if (len < 12) {
    topicHintEl.textContent = "Zo‘r boshlanish, davom eting! 💕";
  } else {
    topicHintEl.textContent = "Juda tiniq va chiroyli mavzu bo‘ldi 🌟";
  }
});

cheerBtnEl.addEventListener("click", () => {
  showSweetMessage();
});

studyFormEl.addEventListener("submit", async (e) => {
  e.preventDefault();

  const submitBtn = studyFormEl.querySelector('button[type="submit"]');
  const originalBtnHtml = submitBtn.innerHTML;

  const payload = {
    category: currentCat.id,
    categoryTitle: currentCat.title,
    topic: topicInputEl.value.trim(),
    language: document.getElementById("langSelect").value,
    size: sizeSelectEl.value,
    design: currentCat.id === "presentation" ? document.getElementById("designSelect").value : null,
    author: currentCat.needAuthor ? document.getElementById("authorInput").value.trim() : "",
  };

  submitBtn.disabled = true;
  submitBtn.classList.add("opacity-75", "cursor-not-allowed");
  submitBtn.innerHTML = `<span>⏳</span><span>Mehr bilan tayyorlanmoqda, biroz kuting...</span>`;

  resultPanelEl.classList.remove("hidden");
  resultPanelEl.innerHTML = `
    <div class="flex items-center gap-3 text-pink-200">
      <span class="text-2xl animate-bounce">✨</span>
      <div>
        <p class="font-bold text-sm sm:text-base">Siz uchun eng chiroyli matn va dizayn yozilmoqda...</p>
        <p class="text-xs text-slate-400">Odatda 10–25 soniya vaqt oladi, sahifani yopmang 🌸</p>
      </div>
    </div>
  `;

  showSweetMessage("Sabringiz uchun rahmat — hozir ajoyib natija tayyor bo‘ladi! 💖");

  try {
    const response = await fetch("/api/generate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });

    if (!response.ok) {
      const errData = await response.json().catch(() => ({}));
      throw new Error(errData.error || "Serverdan xato javob keldi.");
    }

    const blob = await response.blob();
    const downloadUrl = URL.createObjectURL(blob);
    const safeName = `${payload.topic.replace(/[^a-zA-Z0-9\u0400-\u04FF_-]+/g, "_").slice(0, 45) || "hujjat"}${currentCat.ext}`;

    const link = document.createElement("a");
    link.href = downloadUrl;
    link.download = safeName;
    document.body.appendChild(link);
    link.click();
    link.remove();

    resultPanelEl.innerHTML = `
      <div class="flex flex-wrap items-center justify-between gap-3">
        <div>
          <p class="text-emerald-300 font-bold text-sm sm:text-base">
            🎉 Tabriklaymiz! ${currentCat.title} tayyor bo‘ldi va yuklab olindi!
          </p>
          <p class="text-xs text-slate-400 mt-0.5">
            Agar avtomatik yuklanmagan bo‘lsa, o‘ng tomondagi tugmani bosing.
          </p>
        </div>
        <a
          href="${downloadUrl}"
          download="${safeName}"
          class="px-4 py-2 rounded-xl bg-emerald-500/20 hover:bg-emerald-500/30 border border-emerald-400/40 text-emerald-200 text-xs sm:text-sm font-semibold transition"
        >
          ⬇️ Qayta yuklash (${currentCat.ext})
        </a>
      </div>
    `;

    showSweetMessage("Ishingiz tayyor! Siz bilan faxrlanamiz, omad yor bo‘lsin! 🌟");
  } catch (err) {
    resultPanelEl.innerHTML = `
      <div class="text-rose-300 text-sm">
        <p class="font-bold mb-1">⚠️ Kichik uzilish yuz berdi</p>
        <p class="error-message text-xs text-rose-200/80"></p>
      </div>
    `;
    resultPanelEl.querySelector(".error-message").textContent = err.message;
    showSweetMessage("Xavotir olmang, yana bir bor urinib ko‘rsak albatta o‘xshaydi! 💪");
  } finally {
    submitBtn.disabled = false;
    submitBtn.classList.remove("opacity-75", "cursor-not-allowed");
    submitBtn.innerHTML = originalBtnHtml;
  }
});

// Fon zarrachalari
const canvas = document.getElementById("particleCanvas");
const ctx = canvas.getContext("2d");
let particles = [];

function resizeCanvas() {
  canvas.width = window.innerWidth;
  canvas.height = window.innerHeight;
  const count = Math.min(55, Math.floor((canvas.width * canvas.height) / 28000));
  particles = Array.from({ length: count }, () => ({
    x: Math.random() * canvas.width,
    y: Math.random() * canvas.height,
    r: Math.random() * 2.2 + 0.8,
    vx: (Math.random() - 0.5) * 0.45,
    vy: (Math.random() - 0.5) * 0.45,
    alpha: Math.random() * 0.55 + 0.2
  }));
}

function drawParticles() {
  ctx.clearRect(0, 0, canvas.width, canvas.height);
  for (const p of particles) {
    p.x += p.vx;
    p.y += p.vy;
    if (p.x < 0) p.x = canvas.width;
    if (p.x > canvas.width) p.x = 0;
    if (p.y < 0) p.y = canvas.height;
    if (p.y > canvas.height) p.y = 0;

    ctx.beginPath();
    ctx.arc(p.x, p.y, p.r, 0, Math.PI * 2);
    ctx.fillStyle = `rgba(244, 114, 182, ${p.alpha})`;
    ctx.fill();
  }
  requestAnimationFrame(drawParticles);
}

window.addEventListener("resize", resizeCanvas);
resizeCanvas();
drawParticles();
selectCategory(CATEGORIES[0]);

setInterval(() => {
  showSweetMessage();
}, 8000);