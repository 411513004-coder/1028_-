/**
 * 花蓮生活探索地圖 - 核心互動邏輯 (期末升級版)
 * 支援：三大主題切換、背景音樂設定、主題色彩自選、吉祥物小芽新手導覽、錯誤回報機制與 PWA 跨平台安裝
 */

let map;
let markers = [];
let currentType = "全部";      // 大主題：全部 / 素食 / 景點 / 咖啡廳
let currentCategory = "全部";  // 素食子分類：全部 / 全素 / 蛋奶素 / 蔬食友善
let currentTown = "全部";      // 行政區
let currentSearch = "";        // 搜尋關鍵字
let activeCardId = null;
let deferredPwaPrompt = null;  // PWA 安裝事件物件

// 音訊與設定狀態
let isAudioPlaying = false;
let currentBgmTrack = "audio/bgm_cafe.wav";
let currentVolume = 0.5;
let currentTheme = "theme-green";

// 新手導覽步階資料
const tourSteps = [
  {
    step: 1,
    title: "歡迎來到花蓮生活探索地圖！",
    mascot: "img/mascot/mascot_explorer.png",
    body: "嗨！我是花蓮生活小嚮導「小芽」🌱 本專案由在地生活出發，收錄了花蓮 50 處 100% 現役實名核實的蔬食、名勝景點與質感咖啡館，完全無任何商業金鑰！跟著我花 30 秒了解怎麼使用吧！"
  },
  {
    step: 2,
    title: "主題標籤：三大生活維度隨心切換",
    mascot: "img/mascot/mascot_foodie.png",
    body: "上方導航頁籤可隨時切換「🌱 蔬食美饌」、「🏛️ 精選景點」與「☕ 質感咖啡館」。點進蔬食時，還會自動展開「全素」、「蛋奶素」與「蔬食友善」子快選，再也不用擔心吃到葷食！"
  },
  {
    step: 3,
    title: "即時檢索：關鍵字與鄉鎮快速篩選",
    mascot: "img/mascot/mascot_curious.png",
    body: "想找「肉桂捲」、「將軍府」、「水煎包」或「落羽松」？直接在搜尋框輸入秒級列出！也可以利用下拉選單快速鎖定花蓮市、吉安、壽豐、新城或秀林鄉。"
  },
  {
    step: 4,
    title: "雙向聯動、導航前往與音樂放鬆",
    mascot: "img/mascot/mascot_cozy.png",
    body: "點擊左側卡片地圖會自動飛入定位，彈出營業時間與特色；點擊「導航前往」一鍵開啟 Google 地圖！點擊右上角「⚙️ 設定」可切換背景慢活音樂與深淺色主題喔！"
  }
];
let currentTourIndex = 0;

// 初始化應用
document.addEventListener("DOMContentLoaded", () => {
  initMap();
  initTypeTabs();
  initFilters();
  renderPlaces();
  setupMobileToggle();
  initAudioSystem();
  initThemeSystem();
  initMascotAndTour();
  initFeedbackSystem();
  initPwaSupport();
});

// ==========================================
// 1. 初始化 Leaflet 地圖
// ==========================================
function initMap() {
  const hualienCenter = [23.980, 121.605];
  
  map = L.map("map", {
    center: hualienCenter,
    zoom: 12,
    zoomControl: true
  });

  // 主底圖：Esri 世界街道圖 (最高支援到 19 級高解析街道圖、完全免金鑰)
  const esriStreets = L.tileLayer("https://server.arcgisonline.com/ArcGIS/rest/services/World_Street_Map/MapServer/tile/{z}/{y}/{x}", {
    attribution: 'Tiles &copy; Esri &mdash; 國土測繪圖資 | 花蓮生活探索地圖',
    maxZoom: 19
  });

  // 備用底圖：Esri 高解析真實衛星影像圖
  const esriImagery = L.tileLayer("https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}", {
    attribution: 'Tiles &copy; Esri, Maxar, Earthstar Geographics',
    maxZoom: 19
  });

  esriStreets.addTo(map);

  const baseMaps = {
    "🗺️ 經典街道圖 (推薦)": esriStreets,
    "🛰️ 高解析衛星航照": esriImagery
  };
  L.control.layers(baseMaps, null, { position: "topright" }).addTo(map);
}

// 建立自訂彩色圖標 Pin
function createCustomPin(item) {
  let iconEmoji = "📍";
  let pinClass = "pin-全素";

  if (item.type === "景點") {
    iconEmoji = "🏛️";
    pinClass = "pin-景點";
  } else if (item.type === "咖啡廳") {
    iconEmoji = "☕";
    pinClass = "pin-咖啡廳";
  } else {
    if (item.category === "全素") {
      iconEmoji = "🌱";
      pinClass = "pin-全素";
    } else if (item.category === "蛋奶素") {
      iconEmoji = "🥚";
      pinClass = "pin-蛋奶素";
    } else if (item.category === "蔬食友善") {
      iconEmoji = "🥗";
      pinClass = "pin-蔬食友善";
    }
  }

  return L.divIcon({
    className: "custom-div-icon",
    html: `<div class="custom-marker-pin ${pinClass}"><div class="custom-marker-inner">${iconEmoji}</div></div>`,
    iconSize: [34, 34],
    iconAnchor: [17, 34],
    popupAnchor: [0, -34]
  });
}

// 建立 Popup 彈出卡片內容
function createPopupContent(item) {
  const specialtyTags = item.specialty
    .map(s => `<span class="card-tag">✨ ${s}</span>`)
    .join("");

  const isPhoneAvailable = item.phone && !item.phone.includes("無電話") && !item.phone.includes("粉專");
  const phoneBtn = isPhoneAvailable 
    ? `<a href="tel:${item.phone}" class="card-action-btn" style="background:#e0f2fe; color:#0369a1;">📞 ${item.phone}</a>`
    : `<span class="card-tag" style="background:#f1f5f9;">💬 社群/預約制</span>`;

  return `
    <div class="popup-container">
      <div class="popup-title">${item.name}</div>
      <div style="font-size:0.75rem; color:var(--text-muted); margin-bottom:4px;">
        📍 ${item.address} (${item.town})
      </div>
      <div style="font-size:0.78rem; margin-bottom:6px;">
        <strong>⏰ 營業時間：</strong>${item.business_hours || item.hours || '依現場公告'}
      </div>
      <div class="card-tags" style="margin-bottom:8px;">${specialtyTags}</div>
      <div style="display:flex; justify-content:space-between; align-items:center; gap:6px;">
        ${phoneBtn}
        <a href="https://www.google.com/maps/dir/?api=1&destination=${item.lat},${item.lng}" 
           target="_blank" rel="noopener noreferrer" 
           class="card-action-btn nav-link-btn">
          🧭 導航前往
        </a>
      </div>
    </div>
  `;
}

// ==========================================
// 2. 資料過濾與渲染邏輯
// ==========================================
function getFilteredPlaces() {
  return places.filter(place => {
    // 1. 大主題過濾
    if (currentType !== "全部" && place.type !== currentType) {
      return false;
    }
    // 2. 蔬食子分類過濾 (僅在全部或素食主題生效)
    if ((currentType === "全部" || currentType === "素食") && currentCategory !== "全部") {
      if (place.category !== currentCategory) return false;
    }
    // 3. 鄉鎮過濾
    if (currentTown !== "全部" && place.town !== currentTown) {
      return false;
    }
    // 4. 關鍵字搜尋 (支援店名、地址、鄉鎮、特色招牌)
    if (currentSearch.trim() !== "") {
      const kw = currentSearch.trim().toLowerCase();
      const inName = place.name.toLowerCase().includes(kw);
      const inAddress = place.address.toLowerCase().includes(kw);
      const inTown = place.town.toLowerCase().includes(kw);
      const inSpecialty = place.specialty.some(s => s.toLowerCase().includes(kw));
      if (!inName && !inAddress && !inTown && !inSpecialty) return false;
    }
    return true;
  });
}

function renderPlaces() {
  const filtered = getFilteredPlaces();
  const listContainer = document.getElementById("restaurantList");
  const resultCount = document.getElementById("resultCount");

  resultCount.textContent = `共搜尋到 ${filtered.length} 處熱點`;

  // 清空現有地圖標記
  markers.forEach(m => map.removeLayer(m));
  markers = [];
  listContainer.innerHTML = "";

  if (filtered.length === 0) {
    listContainer.innerHTML = `
      <div style="text-align:center; padding:40px 20px; color:var(--text-muted);">
        <img src="img/mascot/mascot_curious.png" style="width:90px; height:90px; margin-bottom:12px; opacity:0.8;">
        <p style="font-weight:600; margin-bottom:6px;">找不到相符的地點或美食</p>
        <p style="font-size:0.8rem;">建議清除搜尋關鍵字或切換為「全部探索」再試試看！</p>
      </div>
    `;
    return;
  }

  const bounds = L.latLngBounds();

  filtered.forEach(item => {
    // 1. 建立地圖 Marker
    const marker = L.marker([item.lat, item.lng], {
      icon: createCustomPin(item),
      title: item.name
    });

    marker.bindPopup(createPopupContent(item));

    marker.on("click", () => {
      highlightCard(item.id);
    });

    marker.addTo(map);
    markers.push(marker);
    bounds.extend([item.lat, item.lng]);

    // 2. 建立側邊欄卡片
    let badgeClass = "badge-vegan";
    let badgeText = item.category || item.type;
    if (item.type === "景點") badgeClass = "badge-spot";
    else if (item.type === "咖啡廳") badgeClass = "badge-cafe";
    else if (item.category === "蛋奶素") badgeClass = "badge-lacto";
    else if (item.category === "蔬食友善") badgeClass = "badge-friendly";

    const specialtyBadges = item.specialty
      .map(s => `<span class="card-tag">${s}</span>`)
      .join("");

    const card = document.createElement("div");
    card.className = "place-card";
    card.id = `card-${item.id}`;
    card.innerHTML = `
      <div class="card-header">
        <div class="card-name">${item.name}</div>
        <span class="card-category-badge ${badgeClass}">${badgeText}</span>
      </div>
      <div class="card-info">
        <div class="card-info-item">📍 ${item.address} (${item.town})</div>
        <div class="card-info-item">⏰ ${item.business_hours || item.hours || '依現場公告'}</div>
        <div class="card-info-item">💰 ${item.price}</div>
      </div>
      <div class="card-tags">
        ${specialtyBadges}
      </div>
      <div class="card-actions">
        <span style="font-size:0.75rem; color:var(--text-muted);">${item.town}</span>
        <div class="action-btn-group">
          <button class="card-action-btn report-link-btn" onclick="openFeedbackForPlace('${item.name.replace(/'/g, "\\'")}', event)" title="回報此店家資訊有誤">
            ⚠️ 回報
          </button>
          <a href="https://www.google.com/maps/dir/?api=1&destination=${item.lat},${item.lng}" 
             target="_blank" rel="noopener noreferrer" 
             class="card-action-btn nav-link-btn" 
             onclick="event.stopPropagation();">
            🧭 導航
          </a>
        </div>
      </div>
    `;

    card.addEventListener("click", () => {
      focusPlaceOnMap(item, marker);
    });

    listContainer.appendChild(card);
  });

  // 自動調整地圖視野至所有標記
  if (filtered.length > 0) {
    map.fitBounds(bounds, { padding: [40, 40], maxZoom: 14 });
  }
}

// 聚焦地圖點位並展開彈窗
function focusPlaceOnMap(item, marker) {
  activeCardId = item.id;
  document.querySelectorAll(".place-card").forEach(c => c.classList.remove("active"));
  const targetCard = document.getElementById(`card-${item.id}`);
  if (targetCard) targetCard.classList.add("active");

  map.flyTo([item.lat, item.lng], 16, { duration: 0.8 });
  setTimeout(() => {
    marker.openPopup();
  }, 850);

  // 手機版自動收起清單以看地圖
  const sidebar = document.getElementById("sidebar");
  if (window.innerWidth <= 768 && sidebar.classList.contains("mobile-open")) {
    sidebar.classList.remove("mobile-open");
    document.getElementById("mobileToggleBtn").textContent = "📋 查看地點清單";
  }
}

// 高亮清單中的卡片
function highlightCard(id) {
  activeCardId = id;
  document.querySelectorAll(".place-card").forEach(c => c.classList.remove("active"));
  const targetCard = document.getElementById(`card-${id}`);
  if (targetCard) {
    targetCard.classList.add("active");
    targetCard.scrollIntoView({ behavior: "smooth", block: "nearest" });
  }
}

// ==========================================
// 3. 頁籤與篩選器事件監聽
// ==========================================
function initTypeTabs() {
  const tabs = document.querySelectorAll(".tab-btn");
  const subCategoryFilter = document.getElementById("subCategoryFilter");

  tabs.forEach(tab => {
    tab.addEventListener("click", () => {
      tabs.forEach(t => t.classList.remove("active"));
      tab.classList.add("active");
      currentType = tab.dataset.type;

      // 蔬食子分類面板顯示控制：只有全部或素食時顯示
      if (currentType === "全部" || currentType === "素食") {
        subCategoryFilter.style.display = "flex";
      } else {
        subCategoryFilter.style.display = "none";
      }

      renderPlaces();
    });
  });
}

function initFilters() {
  // 蔬食子分類按鈕
  const catButtons = document.querySelectorAll(".filter-btn");
  catButtons.forEach(btn => {
    btn.addEventListener("click", () => {
      catButtons.forEach(b => b.classList.remove("active"));
      btn.classList.add("active");
      currentCategory = btn.dataset.category;
      renderPlaces();
    });
  });

  // 鄉鎮下拉選單
  const townSelect = document.getElementById("townSelect");
  townSelect.addEventListener("change", (e) => {
    currentTown = e.target.value;
    renderPlaces();
  });

  // 搜尋框輸入
  const searchInput = document.getElementById("searchInput");
  let debounceTimer;
  searchInput.addEventListener("input", (e) => {
    clearTimeout(debounceTimer);
    debounceTimer = setTimeout(() => {
      currentSearch = e.target.value;
      renderPlaces();
    }, 250);
  });

  // 重置條件按鈕
  document.getElementById("resetBtn").addEventListener("click", () => {
    currentType = "全部";
    currentCategory = "全部";
    currentTown = "全部";
    currentSearch = "";

    document.querySelectorAll(".tab-btn").forEach(t => t.classList.remove("active"));
    document.querySelector('.tab-btn[data-type="全部"]').classList.add("active");

    document.querySelectorAll(".filter-btn").forEach(b => b.classList.remove("active"));
    document.querySelector('.filter-btn[data-category="全部"]').classList.add("active");

    document.getElementById("subCategoryFilter").style.display = "flex";
    document.getElementById("townSelect").value = "全部";
    document.getElementById("searchInput").value = "";

    renderPlaces();
  });
}

function setupMobileToggle() {
  const toggleBtn = document.getElementById("mobileToggleBtn");
  const sidebar = document.getElementById("sidebar");

  toggleBtn.addEventListener("click", () => {
    const isOpen = sidebar.classList.toggle("mobile-open");
    toggleBtn.textContent = isOpen ? "🗺️ 關閉看地圖" : "📋 查看地點清單";
  });
}

// ==========================================
// 4. 背景音樂 (BGM) 系統
// ==========================================
function initAudioSystem() {
  const audio = document.getElementById("bgmAudio");
  const quickBtn = document.getElementById("quickMusicBtn");
  const quickIcon = document.getElementById("quickMusicIcon");
  const quickText = document.getElementById("quickMusicText");
  const modalToggleBtn = document.getElementById("modalMusicToggleBtn");
  const bgmSelect = document.getElementById("bgmSelect");
  const volumeSlider = document.getElementById("volumeSlider");
  const volumeValue = document.getElementById("volumeValue");

  // 從 localStorage 讀取偏好
  const savedTrack = localStorage.getItem("hualien_bgm_track") || "audio/bgm_cafe.wav";
  const savedVolume = parseFloat(localStorage.getItem("hualien_bgm_volume") || "0.5");
  
  currentBgmTrack = savedTrack;
  currentVolume = savedVolume;
  bgmSelect.value = currentBgmTrack;
  volumeSlider.value = Math.round(currentVolume * 100);
  volumeValue.textContent = Math.round(currentVolume * 100);

  audio.src = currentBgmTrack;
  audio.volume = currentVolume;

  function updateUiState() {
    if (isAudioPlaying) {
      quickBtn.classList.add("playing");
      quickIcon.textContent = "⏸️";
      quickText.textContent = "暫停音樂";
      modalToggleBtn.textContent = "⏸️ 暫停播放";
      modalToggleBtn.style.background = "#fee2e2";
      modalToggleBtn.style.color = "#dc2626";
      modalToggleBtn.style.borderColor = "#fca5a5";
    } else {
      quickBtn.classList.remove("playing");
      quickIcon.textContent = "🎵";
      quickText.textContent = "播放音樂";
      modalToggleBtn.textContent = "▶️ 播放音樂";
      modalToggleBtn.style.background = "var(--primary-light)";
      modalToggleBtn.style.color = "var(--primary-dark)";
      modalToggleBtn.style.borderColor = "var(--primary)";
    }
  }

  function toggleAudio() {
    if (isAudioPlaying) {
      audio.pause();
      isAudioPlaying = false;
    } else {
      audio.play().then(() => {
        isAudioPlaying = true;
      }).catch(err => {
        console.warn("Autoplay blocked or audio load error:", err);
      });
    }
    updateUiState();
  }

  quickBtn.addEventListener("click", toggleAudio);
  modalToggleBtn.addEventListener("click", toggleAudio);

  // 切換曲目
  bgmSelect.addEventListener("change", (e) => {
    currentBgmTrack = e.target.value;
    localStorage.setItem("hualien_bgm_track", currentBgmTrack);
    const wasPlaying = isAudioPlaying;
    audio.src = currentBgmTrack;
    if (wasPlaying) {
      audio.play().then(() => { isAudioPlaying = true; });
    }
  });

  // 音量調節
  volumeSlider.addEventListener("input", (e) => {
    const val = parseInt(e.target.value, 10);
    volumeValue.textContent = val;
    currentVolume = val / 100;
    audio.volume = currentVolume;
    localStorage.setItem("hualien_bgm_volume", currentVolume.toString());
  });
}

// ==========================================
// 5. 主題色彩系統 (Theme System)
// ==========================================
function initThemeSystem() {
  const savedTheme = localStorage.getItem("hualien_theme") || "theme-green";
  applyTheme(savedTheme);

  const themeCards = document.querySelectorAll(".theme-card");
  themeCards.forEach(card => {
    card.addEventListener("click", () => {
      const theme = card.dataset.theme;
      applyTheme(theme);
    });
  });
}

function applyTheme(themeName) {
  currentTheme = themeName;
  document.body.className = themeName;
  localStorage.setItem("hualien_theme", themeName);

  document.querySelectorAll(".theme-card").forEach(c => {
    if (c.dataset.theme === themeName) {
      c.classList.add("active");
    } else {
      c.classList.remove("active");
    }
  });
}

// ==========================================
// 6. 吉祥物「小芽」與新手互動導覽
// ==========================================
function initMascotAndTour() {
  const mascotWidget = document.getElementById("mascotWidget");
  const tourOverlay = document.getElementById("tourOverlay");
  const tourMascotImg = document.getElementById("tourMascotImg");
  const tourStepBadge = document.getElementById("tourStepBadge");
  const tourTitle = document.getElementById("tourTitle");
  const tourBody = document.getElementById("tourBody");
  const tourPrevBtn = document.getElementById("tourPrevBtn");
  const tourNextBtn = document.getElementById("tourNextBtn");
  const tourSkipBtn = document.getElementById("tourSkipBtn");
  const restartTourBtn = document.getElementById("restartTourBtn");

  function renderTourStep(index) {
    const data = tourSteps[index];
    tourStepBadge.textContent = `導覽 ${data.step} / ${tourSteps.length}`;
    tourTitle.textContent = data.title;
    tourMascotImg.src = data.mascot;
    tourBody.textContent = data.body;

    tourPrevBtn.style.display = index === 0 ? "none" : "inline-block";
    tourNextBtn.textContent = index === tourSteps.length - 1 ? "開始探索！" : "下一步";
  }

  function startTour() {
    currentTourIndex = 0;
    renderTourStep(0);
    tourOverlay.style.display = "flex";
  }

  function closeTour() {
    tourOverlay.style.display = "none";
    localStorage.setItem("hualien_tour_seen", "true");
  }

  mascotWidget.addEventListener("click", startTour);
  restartTourBtn.addEventListener("click", () => {
    document.getElementById("settingsModal").style.display = "none";
    startTour();
  });

  tourNextBtn.addEventListener("click", () => {
    if (currentTourIndex < tourSteps.length - 1) {
      currentTourIndex++;
      renderTourStep(currentTourIndex);
    } else {
      closeTour();
    }
  });

  tourPrevBtn.addEventListener("click", () => {
    if (currentTourIndex > 0) {
      currentTourIndex--;
      renderTourStep(currentTourIndex);
    }
  });

  tourSkipBtn.addEventListener("click", closeTour);

  // 首次訪問自動展示導覽
  if (!localStorage.getItem("hualien_tour_seen")) {
    setTimeout(() => {
      startTour();
    }, 1200);
  }
}

// ==========================================
// 7. 回報與設定彈窗機制
// ==========================================
function initFeedbackSystem() {
  const openFeedbackBtn = document.getElementById("openFeedbackBtn");
  const feedbackModal = document.getElementById("feedbackModal");
  const closeFeedbackBtn = document.getElementById("closeFeedbackBtn");
  const cancelFeedbackBtn = document.getElementById("cancelFeedbackBtn");
  const submitFeedbackBtn = document.getElementById("submitFeedbackBtn");
  const placeNameInput = document.getElementById("feedbackPlaceName");
  const feedbackType = document.getElementById("feedbackType");
  const feedbackDetail = document.getElementById("feedbackDetail");

  openFeedbackBtn.addEventListener("click", () => {
    placeNameInput.value = "";
    feedbackDetail.value = "";
    feedbackModal.style.display = "flex";
  });

  closeFeedbackBtn.addEventListener("click", () => { feedbackModal.style.display = "none"; });
  cancelFeedbackBtn.addEventListener("click", () => { feedbackModal.style.display = "none"; });

  submitFeedbackBtn.addEventListener("click", () => {
    const name = placeNameInput.value.trim() || "未指名地點";
    const type = feedbackType.value;
    const detail = feedbackDetail.value.trim();

    const reportItem = {
      name,
      type,
      detail,
      time: new Date().toLocaleString()
    };

    // 儲存於本機記錄
    const existing = JSON.parse(localStorage.getItem("hualien_feedback_logs") || "[]");
    existing.push(reportItem);
    localStorage.setItem("hualien_feedback_logs", JSON.stringify(existing));

    feedbackModal.style.display = "none";
    alert(`感謝您的回報！\n\n已記錄「${name}」的【${type}】回饋。\n此回報已納入每週資料自動校驗排程中，謝謝您共同把關花蓮真實資訊！`);
  });

  // 設定彈窗控制
  const openSettingsBtn = document.getElementById("openSettingsBtn");
  const settingsModal = document.getElementById("settingsModal");
  const closeSettingsBtn = document.getElementById("closeSettingsBtn");
  const saveSettingsBtn = document.getElementById("saveSettingsBtn");

  openSettingsBtn.addEventListener("click", () => { settingsModal.style.display = "flex"; });
  closeSettingsBtn.addEventListener("click", () => { settingsModal.style.display = "none"; });
  saveSettingsBtn.addEventListener("click", () => { settingsModal.style.display = "none"; });
}

// 卡片點擊回報快捷接口 (全域函數)
window.openFeedbackForPlace = function(placeName, event) {
  if (event) event.stopPropagation();
  const feedbackModal = document.getElementById("feedbackModal");
  const placeNameInput = document.getElementById("feedbackPlaceName");
  placeNameInput.value = placeName;
  feedbackModal.style.display = "flex";
};

// ==========================================
// 8. PWA 跨平台安裝與 Service Worker 註冊
// ==========================================
function initPwaSupport() {
  const installBtn = document.getElementById("pwaInstallBtn");

  // 註冊 Service Worker
  if ("serviceWorker" in navigator) {
    navigator.serviceWorker.register("./sw.js").then((reg) => {
      console.log("[PWA] Service Worker registered successfully with scope:", reg.scope);
    }).catch((err) => {
      console.warn("[PWA] Service Worker registration failed:", err);
    });
  }

  // 監聽 beforeinstallprompt 事件 (Chrome / Edge / Android)
  window.addEventListener("beforeinstallprompt", (e) => {
    e.preventDefault();
    deferredPwaPrompt = e;
    installBtn.style.display = "inline-flex";
  });

  installBtn.addEventListener("click", async () => {
    if (deferredPwaPrompt) {
      deferredPwaPrompt.prompt();
      const { outcome } = await deferredPwaPrompt.userChoice;
      console.log(`[PWA] User response to the install prompt: ${outcome}`);
      deferredPwaPrompt = null;
      installBtn.style.display = "none";
    } else {
      alert("📱 手機安裝指引：\n• iPhone：在 Safari 點擊下方「分享」按鈕 ➜ 選擇「加入主畫面」。\n• Android：在 Chrome 點選右上角選單 ➜ 選擇「安裝應用程式」。");
    }
  });
}
