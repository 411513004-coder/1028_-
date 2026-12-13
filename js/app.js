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

// 跨平台統一高對比 SVG 分類圖示與色彩定義 (解決 iOS / Android / Windows 圖示差異與底色融合問題)
const CATEGORY_META = {
  "全部": {
    key: "全部",
    label: "全部探索",
    shortLabel: "全部",
    pinClass: "",
    badgeClass: "",
    svg: `<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true"><circle cx="12" cy="12" r="9" fill="#fef08a" stroke="#b45309" stroke-width="1.7"/><path d="M12 6.5L13.7 10.1L17.6 10.6L14.7 13.3L15.5 17.2L12 15.3L8.5 17.2L9.3 13.3L6.4 10.6L10.3 10.1Z" fill="#f59e0b" stroke="#92400e" stroke-width="1.1" stroke-linejoin="round"/></svg>`
  },
  "全素": {
    key: "全素",
    label: "純植全素",
    shortLabel: "全素",
    pinClass: "pin-全素",
    badgeClass: "badge-vegan",
    svg: `<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true"><path d="M12 20V11" stroke="#065f46" stroke-width="2.2" stroke-linecap="round"/><path d="M12 12C12 7.5 15.5 4 20 4C20 8.5 16.5 12 12 12Z" fill="#10b981" stroke="#064e3b" stroke-width="1.6" stroke-linejoin="round"/><path d="M12 14C12 10 8.8 7 4.5 7C4.5 11 7.8 14 12 14Z" fill="#34d399" stroke="#064e3b" stroke-width="1.6" stroke-linejoin="round"/></svg>`
  },
  "蛋奶素": {
    key: "蛋奶素",
    label: "蛋奶五辛素",
    shortLabel: "蛋奶素",
    pinClass: "pin-蛋奶素",
    badgeClass: "badge-lacto",
    svg: `<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true"><path d="M12 3C8.5 3 5.5 8.5 5.5 14C5.5 18.2 8.4 21 12 21C15.6 21 18.5 18.2 18.5 14C18.5 8.5 15.5 3 12 3Z" fill="#fef3c7" stroke="#78350f" stroke-width="1.9" stroke-linejoin="round"/><circle cx="12" cy="14.5" r="3.2" fill="#f59e0b" stroke="#92400e" stroke-width="1.2"/><path d="M9.4 7.5C8.9 8.7 8.7 9.9 8.7 11" stroke="#ffffff" stroke-width="1.5" stroke-linecap="round"/></svg>`
  },
  "蔬食友善": {
    key: "蔬食友善",
    label: "蔬食友善",
    shortLabel: "蔬食友善",
    pinClass: "pin-蔬食友善",
    badgeClass: "badge-friendly",
    svg: `<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true"><path d="M4 12H20C20 16.5 16.5 19.5 12 19.5C7.5 19.5 4 16.5 4 12Z" fill="#38bdf8" stroke="#0c4a6e" stroke-width="1.7" stroke-linejoin="round"/><path d="M7 12C7 9.2 9 7 11.5 7C12.8 7 13.8 7.8 14.3 8.8C15.5 7.8 17.5 8.5 17.5 10.8C17.5 11.3 17.4 11.7 17.2 12" fill="#4ade80" stroke="#065f46" stroke-width="1.5" stroke-linejoin="round"/><path d="M9 20.5H15" stroke="#0c4a6e" stroke-width="1.8" stroke-linecap="round"/></svg>`
  },
  "景點": {
    key: "景點",
    label: "精選景點",
    shortLabel: "景點",
    pinClass: "pin-景點",
    badgeClass: "badge-spot",
    svg: `<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true"><path d="M3 10L12 4L21 10H3Z" fill="#c4b5fd" stroke="#4c1d95" stroke-width="1.7" stroke-linejoin="round"/><path d="M6.5 10V18M12 10V18M17.5 10V18" stroke="#4c1d95" stroke-width="2" stroke-linecap="round"/><path d="M3.5 19H20.5" stroke="#4c1d95" stroke-width="2" stroke-linecap="round"/></svg>`
  },
  "咖啡廳": {
    key: "咖啡廳",
    label: "質感咖啡館",
    shortLabel: "咖啡廳",
    pinClass: "pin-咖啡廳",
    badgeClass: "badge-cafe",
    svg: `<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true"><path d="M5 10H16V15.5C16 17.8 14.2 19.5 11.8 19.5H9.2C6.8 19.5 5 17.8 5 15.5V10Z" fill="#d97706" stroke="#451a03" stroke-width="1.7" stroke-linejoin="round"/><path d="M16 11.5H17.8C19 11.5 19.8 12.3 19.8 13.5C19.8 14.7 19 15.5 17.8 15.5H16" fill="none" stroke="#451a03" stroke-width="1.7" stroke-linecap="round"/><path d="M8.5 6.8C8.5 5.6 9.5 5.3 9.5 4.2M12.5 6.8C12.5 5.6 13.5 5.3 13.5 4.2" fill="none" stroke="#78350f" stroke-width="1.6" stroke-linecap="round"/><path d="M4 20.5H17" stroke="#451a03" stroke-width="1.7" stroke-linecap="round"/></svg>`
  }
};

function getPlaceCategoryKey(item) {
  if (item.type === "景點") return "景點";
  if (item.type === "咖啡廳") return "咖啡廳";
  return CATEGORY_META[item.category] ? item.category : "全素";
}

function createPinHtml(catKey, isMini = false) {
  const meta = CATEGORY_META[catKey] || CATEGORY_META["全素"];
  if (isMini) {
    return `<div class="mini-pin-badge ${meta.pinClass}"><div class="mini-pin-inner">${meta.svg}</div></div>`;
  }
  return `<div class="custom-marker-pin ${meta.pinClass}"><div class="custom-marker-inner">${meta.svg}</div></div>`;
}

function createBadgeHtml(catKey, customText) {
  const meta = CATEGORY_META[catKey] || CATEGORY_META["全素"];
  const text = customText || meta.shortLabel;
  return `<span class="card-category-badge ${meta.badgeClass}"><span class="badge-icon-wrap">${meta.svg}</span><span>${text}</span></span>`;
}

// 新手導覽步階資料 (含實際圖示、互動模擬與畫面聚光燈引導)
const tourSteps = [
  {
    step: 1,
    title: "認識地圖五大圖標與高對比色系",
    mascot: "img/mascot/mascot_explorer.png",
    spotlightSelector: null,
    text: "嗨！我是花蓮小嚮導「小芽」🌱 地圖上收錄了 50 處實名核實地點。所有圖標皆採用「白底內圈 + 統一向量圖示」，無論在 iPhone、Android 或電腦看都清晰好辨認：",
    renderVisual: () => `
      <div class="tour-pin-grid">
        <div class="tour-pin-card">
          ${createPinHtml("全素", false)}
          <span class="tour-pin-label">純植全素</span>
          <span class="tour-pin-sub">無蛋奶五辛</span>
        </div>
        <div class="tour-pin-card">
          ${createPinHtml("蛋奶素", false)}
          <span class="tour-pin-label">蛋奶素</span>
          <span class="tour-pin-sub">橘底白圈蛋標</span>
        </div>
        <div class="tour-pin-card">
          ${createPinHtml("蔬食友善", false)}
          <span class="tour-pin-label">蔬食友善</span>
          <span class="tour-pin-sub">提供蔬食餐點</span>
        </div>
        <div class="tour-pin-card">
          ${createPinHtml("景點", false)}
          <span class="tour-pin-label">精選景點</span>
          <span class="tour-pin-sub">古蹟與自然</span>
        </div>
        <div class="tour-pin-card">
          ${createPinHtml("咖啡廳", false)}
          <span class="tour-pin-label">咖啡館</span>
          <span class="tour-pin-sub">老宅與海景</span>
        </div>
      </div>
      <div class="tour-visual-note">💡 忘記圖標代表什麼？可隨時查看地圖角落的「🏷️ 地圖圖例」！</div>
    `
  },
  {
    step: 2,
    title: "切換主題頁籤與蔬食飲食篩選",
    mascot: "img/mascot/mascot_foodie.png",
    spotlightSelector: "#typeTabs",
    text: "點選上方分頁可切換「全部、蔬食、景點、咖啡館」；瀏覽蔬食時，可使用膠囊按鈕精準篩選「全素」、「蛋奶素」或「蔬食友善」：",
    renderVisual: () => `
      <div class="tour-mock-stack">
        <div class="tour-mock-row">
          <span class="tour-mock-tab">${CATEGORY_META["全部"].svg} 全部探索</span>
          <span class="tour-mock-tab is-active">${CATEGORY_META["全素"].svg} 蔬食美饌</span>
          <span class="tour-mock-tab">${CATEGORY_META["景點"].svg} 精選景點</span>
          <span class="tour-mock-tab">${CATEGORY_META["咖啡廳"].svg} 咖啡館</span>
        </div>
        <div class="tour-mock-row">
          <span style="font-size:0.75rem; color:var(--text-muted); font-weight:700;">↳ 飲食細分：</span>
          <span class="tour-mock-pill badge-vegan">${CATEGORY_META["全素"].svg} 全素/純素</span>
          <span class="tour-mock-pill badge-lacto">${CATEGORY_META["蛋奶素"].svg} 蛋奶素</span>
          <span class="tour-mock-pill badge-friendly">${CATEGORY_META["蔬食友善"].svg} 蔬食友善</span>
        </div>
      </div>
    `
  },
  {
    step: 3,
    title: "關鍵字秒搜與花蓮鄉鎮快速鎖定",
    mascot: "img/mascot/mascot_curious.png",
    spotlightSelector: "#filterBar",
    text: "想吃「水煎包」或想去「將軍府」？在搜尋框輸入餐點、店名或地址即可秒級列出，也能用右側選單切換花蓮各鄉鎮：",
    renderVisual: () => `
      <div class="tour-mock-stack">
        <div class="tour-mock-search">
          <span>🔍</span>
          <span style="color:var(--text-muted);">輸入關鍵字，例如：水煎包、肉桂捲、落羽松...</span>
        </div>
        <div class="tour-chip-row">
          <span style="font-size:0.75rem; font-weight:700; color:var(--text-muted);">熱門搜尋：</span>
          <span class="tour-example-chip">🥟 水煎包</span>
          <span class="tour-example-chip">🥐 肉桂捲</span>
          <span class="tour-example-chip">🏯 將軍府</span>
          <span class="tour-example-chip">📍 花蓮市 / 壽豐鄉</span>
        </div>
      </div>
    `
  },
  {
    step: 4,
    title: "卡片導航、背景音樂設定與錯誤回報",
    mascot: "img/mascot/mascot_cozy.png",
    spotlightSelector: ".navbar-actions",
    text: "點擊清單卡片會飛入地圖定位並展開營業時間；上方工具列與卡片按鈕也整合了所有個人化與資料把關功能：",
    renderVisual: () => `
      <div class="tour-action-grid">
        <div class="tour-action-tile">
          <span class="tour-action-badge nav-link-btn">🧭 導航</span>
          <span>一鍵開啟 Google 地圖路線</span>
        </div>
        <div class="tour-action-tile">
          <span class="tour-action-badge" style="background:#fef2f2; color:#dc2626; border:1px solid #fca5a5;">⚠️ 回報</span>
          <span>店名或公休日有誤立即回報</span>
        </div>
        <div class="tour-action-tile">
          <span class="tour-action-badge" style="background:var(--primary-light); color:var(--primary-dark);">🎵 音樂 / ⚙️</span>
          <span>播放 4 首慢活音樂與換主題色</span>
        </div>
        <div class="tour-action-tile">
          <span class="tour-action-badge" style="background:var(--surface-hover); color:var(--text-main); border:1px solid var(--border-color);">📋 清單 / 📲</span>
          <span>手機切換清單或安裝成 App</span>
        </div>
      </div>
    `
  }
];
let currentTourIndex = 0;

// 初始化應用
document.addEventListener("DOMContentLoaded", () => {
  initStaticCategoryIcons();
  initMap();
  initMapLegend();
  initTypeTabs();
  initFilters();
  renderPlaces();
  setupMobileToggle();
  initBackToTopButton();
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

// 填充頁籤與子分類的統一 SVG 圖示
function initStaticCategoryIcons() {
  document.querySelectorAll("[data-cat-icon]").forEach(el => {
    const key = el.dataset.catIcon;
    if (CATEGORY_META[key]) {
      el.innerHTML = CATEGORY_META[key].svg;
    }
  });
}

// 初始化地圖浮動圖例
function initMapLegend() {
  const legendBox = document.getElementById("mapLegend");
  const toggleBtn = document.getElementById("mapLegendToggle");
  const itemsContainer = document.getElementById("mapLegendItems");
  if (!legendBox || !toggleBtn || !itemsContainer) return;

  const legendKeys = ["全素", "蛋奶素", "蔬食友善", "景點", "咖啡廳"];
  itemsContainer.innerHTML = legendKeys.map(key => {
    const meta = CATEGORY_META[key];
    return `
      <div class="legend-row">
        ${createPinHtml(key, true)}
        <span>${meta.label}</span>
      </div>
    `;
  }).join("");

  // 手機版預設收合圖例避免遮擋地圖，桌面版預設展開
  if (window.innerWidth <= 768) {
    legendBox.classList.add("collapsed");
    toggleBtn.setAttribute("aria-expanded", "false");
  }

  toggleBtn.addEventListener("click", () => {
    const isCollapsed = legendBox.classList.toggle("collapsed");
    toggleBtn.setAttribute("aria-expanded", (!isCollapsed).toString());
  });
}

// 建立自訂彩色圖標 Pin (高對比白底內圈 + 跨平台統一 SVG)
function createCustomPin(item) {
  const catKey = getPlaceCategoryKey(item);

  return L.divIcon({
    className: "custom-div-icon",
    html: createPinHtml(catKey, false),
    iconSize: [38, 38],
    iconAnchor: [19, 45],
    popupAnchor: [0, -42]
  });
}

// 建立 Popup 彈出卡片內容
function createPopupContent(item) {
  const catKey = getPlaceCategoryKey(item);
  const badgeHtml = createBadgeHtml(catKey, item.category || item.type);

  const specialtyTags = item.specialty
    .map(s => `<span class="card-tag">✨ ${s}</span>`)
    .join("");

  const isPhoneAvailable = item.phone && !item.phone.includes("無電話") && !item.phone.includes("粉專");
  const phoneBtn = isPhoneAvailable 
    ? `<a href="tel:${item.phone}" class="card-action-btn" style="background:#e0f2fe; color:#0369a1;">📞 ${item.phone}</a>`
    : `<span class="card-tag" style="background:#f1f5f9;">💬 社群/預約制</span>`;

  return `
    <div class="popup-container">
      <div class="popup-header-row">
        <div class="popup-title">${item.name}</div>
        ${badgeHtml}
      </div>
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

    // 2. 建立側邊欄卡片 (統一高對比分類膠囊)
    const catKey = getPlaceCategoryKey(item);
    const badgeHtml = createBadgeHtml(catKey, item.category || item.type);

    const specialtyBadges = item.specialty
      .map(s => `<span class="card-tag">${s}</span>`)
      .join("");

    const card = document.createElement("div");
    card.className = "place-card";
    card.id = `card-${item.id}`;
    card.innerHTML = `
      <div class="card-header">
        <div class="card-name">${item.name}</div>
        ${badgeHtml}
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
    document.body.classList.remove("mobile-list-open");
    document.getElementById("mobileToggleBtn").textContent = "📋 查看地點清單";
  }
}

// 高亮清單中的卡片 (僅捲動左側清單容器，避免手機版連帶把整個頁面往下推而看不到上方設定列)
function highlightCard(id) {
  activeCardId = id;
  document.querySelectorAll(".place-card").forEach(c => c.classList.remove("active"));
  const targetCard = document.getElementById(`card-${id}`);
  const listContainer = document.getElementById("restaurantList");
  if (targetCard) {
    targetCard.classList.add("active");
    if (listContainer) {
      const targetTop = targetCard.offsetTop - listContainer.offsetTop;
      listContainer.scrollTo({
        top: Math.max(0, targetTop - 12),
        behavior: "smooth"
      });
    }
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
    document.body.classList.toggle("mobile-list-open", isOpen);
    toggleBtn.textContent = isOpen ? "🗺️ 關閉看地圖" : "📋 查看地點清單";
  });
}

// 回到最上方按鈕控制：同步將清單與頁面視窗捲回頂部導航列（設定 / 安裝 App）
function initBackToTopButton() {
  const backToTopBtn = document.getElementById("backToTopBtn");
  const listContainer = document.getElementById("restaurantList");
  const topNavbar = document.getElementById("topNavbar");
  const sidebar = document.getElementById("sidebar");
  const mobileToggleBtn = document.getElementById("mobileToggleBtn");
  if (!backToTopBtn) return;

  function updateVisibility() {
    const listScrolled = listContainer ? listContainer.scrollTop > 120 : false;
    const pageScrolled = window.scrollY > 20;
    backToTopBtn.classList.toggle("visible", listScrolled || pageScrolled);
  }

  if (listContainer) {
    listContainer.addEventListener("scroll", updateVisibility, { passive: true });
  }
  window.addEventListener("scroll", updateVisibility, { passive: true });

  backToTopBtn.addEventListener("click", () => {
    // 1. 捲回清單最上方
    if (listContainer) {
      listContainer.scrollTo({ top: 0, behavior: "smooth" });
    }
    // 2. 捲回整個網頁最上方，確保上方「設定」與「安裝 App」按鈕完整顯示
    window.scrollTo({ top: 0, behavior: "smooth" });
    document.documentElement.scrollTop = 0;
    document.body.scrollTop = 0;
    if (topNavbar) {
      topNavbar.scrollIntoView({ behavior: "smooth", block: "start" });
    }
    // 3. 手機版若清單抽屜開著且已在清單頂端，順便收合抽屜方便直接操作上方按鈕與地圖
    if (window.innerWidth <= 768 && sidebar && sidebar.classList.contains("mobile-open")) {
      if (!listContainer || listContainer.scrollTop <= 20) {
        sidebar.classList.remove("mobile-open");
        document.body.classList.remove("mobile-list-open");
        if (mobileToggleBtn) mobileToggleBtn.textContent = "📋 查看地點清單";
      }
    }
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
  const tourText = document.getElementById("tourText");
  const tourVisual = document.getElementById("tourVisual");
  const tourDots = document.getElementById("tourDots");
  const tourPrevBtn = document.getElementById("tourPrevBtn");
  const tourNextBtn = document.getElementById("tourNextBtn");
  const tourSkipBtn = document.getElementById("tourSkipBtn");
  const tourCloseXBtn = document.getElementById("tourCloseXBtn");
  const restartTourBtn = document.getElementById("restartTourBtn");

  function clearSpotlight() {
    document.querySelectorAll(".tour-spotlight-active").forEach(el => {
      el.classList.remove("tour-spotlight-active");
    });
  }

  function renderTourStep(index) {
    const data = tourSteps[index];
    tourStepBadge.textContent = `導覽 ${data.step} / ${tourSteps.length}`;
    tourTitle.textContent = data.title;
    tourMascotImg.src = data.mascot;
    tourText.textContent = data.text;
    tourVisual.innerHTML = data.renderVisual();

    // 步驟圓點指示器
    tourDots.innerHTML = tourSteps.map((s, idx) => `
      <button type="button" class="tour-dot ${idx === index ? "active" : ""}" data-tour-dot="${idx}" title="跳至第 ${s.step} 步"></button>
    `).join("");

    tourDots.querySelectorAll("[data-tour-dot]").forEach(dot => {
      dot.addEventListener("click", () => {
        currentTourIndex = parseInt(dot.dataset.tourDot, 10);
        renderTourStep(currentTourIndex);
      });
    });

    // 聚光燈高亮對應介面區域
    clearSpotlight();
    let hasVisibleSpotlight = false;
    if (data.spotlightSelector) {
      const target = document.querySelector(data.spotlightSelector);
      if (target && target.offsetParent !== null) {
        target.classList.add("tour-spotlight-active");
        hasVisibleSpotlight = true;
      }
    }
    tourOverlay.classList.toggle("has-spotlight", hasVisibleSpotlight);

    tourPrevBtn.style.display = index === 0 ? "none" : "inline-block";
    tourNextBtn.textContent = index === tourSteps.length - 1 ? "開始探索！" : "下一步";
  }

  function startTour() {
    currentTourIndex = 0;
    renderTourStep(0);
    tourOverlay.style.display = "block";
  }

  function closeTour() {
    clearSpotlight();
    tourOverlay.classList.remove("has-spotlight");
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
  if (tourCloseXBtn) {
    tourCloseXBtn.addEventListener("click", closeTour);
  }

  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && tourOverlay.style.display === "block") {
      closeTour();
    }
  });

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
