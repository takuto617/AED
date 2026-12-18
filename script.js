/* 日田市AEDナビ — script.js（大分県日田市専用）
 * AED.xlsx を読み込み、出発地から最も近い（徒歩経路が最短の）AEDへの経路を表示する。
 *
 * 最短経路の求め方:
 *   1. 全AEDの直線距離（ハバーサイン）を計算し、近い順に上位 N 件を候補にする
 *   2. 候補ごとに徒歩ルートを OSRM で取得し、実際の経路距離が最短のものを選ぶ
 *   3. 経路が取得できなかった候補は「直線距離×1.3」で概算する（地図上は点線）
 */
(function () {
  'use strict';

  /* ===== 設定 ===== */
  const CONFIG = {
    xlsxUrl: 'AED.xlsx',
    candidateCount: 5,          // 経路を計算する候補数
    walkMetersPerMin: 80,       // 徒歩速度（m/分）
    detourFactor: 1.3,          // 経路未取得時の概算係数
    routeEndpoint: 'https://routing.openstreetmap.de/routed-foot/route/v1/foot/',
    routeTimeoutMs: 9000,
    version: 'v2026.12.16-4',   // 画面下に表示。最新のスクリプトが読み込まれているかの確認用
    useCluster: false,         // true にすると、引いた地図でAEDを数字付きの丸にまとめる（既定は全件を個別に表示）
    emergencyTtlMin: 60,       // 消防から送る案内リンクの有効時間（分）
    geocodeEndpoint: 'https://msearch.gsi.go.jp/address-search/AddressSearch?q=',
    // Googleマップに近い配色の CARTO Voyager（標準）と、国土地理院の航空写真
    tiles: {
      standard: {
        url: 'https://{s}.basemaps.cartocdn.com/rastertiles/voyager/{z}/{x}/{y}{r}.png',
        options: {
          subdomains: 'abcd', maxZoom: 20,
          attribution: '© <a href="https://www.openstreetmap.org/copyright" target="_blank" rel="noopener">OpenStreetMap</a> contributors © <a href="https://carto.com/attributions" target="_blank" rel="noopener">CARTO</a>'
        }
      },
      photo: {
        url: 'https://cyberjapandata.gsi.go.jp/xyz/seamlessphoto/{z}/{x}/{y}.jpg',
        options: {
          maxNativeZoom: 18, maxZoom: 20,
          attribution: '<a href="https://maps.gsi.go.jp/development/ichiran.html" target="_blank" rel="noopener">国土地理院</a>'
        }
      }
    },
    // 建物を白く描けるベクタータイル（OpenFreeMap）。読み込めない場合は上の standard（画像タイル）にフォールバック
    vector: {
      styleUrl: 'https://tiles.openfreemap.org/styles/bright',
      attribution: '<a href="https://openfreemap.org" target="_blank" rel="noopener">OpenFreeMap</a> © <a href="https://openmaptiles.org/" target="_blank" rel="noopener">OpenMapTiles</a> Data from <a href="https://www.openstreetmap.org/copyright" target="_blank" rel="noopener">OpenStreetMap</a>',
      buildingFill: '#ffffff',      // 建物の塗り
      buildingOutline: '#b4aea6',   // 建物の輪郭（白い地面に溶けないように）
      landColor: '#e9ebe6',         // 地面の色（建物の白を目立たせる）
      timeoutMs: 7000
    },
    // 日田市（JR日田駅付近）を初期表示の中心にする
    defaultCenter: [33.3224, 130.9441],   // 大分県立日田高等学校付近
    defaultZoom: 14,
    minZoom: 9,
    // 日田市全域を余裕を持って含む範囲（南端〜北端, 西端〜東端）。市外判定に使う
    areaBounds: { south: 33.05, north: 33.60, west: 130.55, east: 131.35 },
    areaName: '日田市'
  };

  const inArea = (p) =>
    p.lat >= CONFIG.areaBounds.south && p.lat <= CONFIG.areaBounds.north &&
    p.lng >= CONFIG.areaBounds.west && p.lng <= CONFIG.areaBounds.east;

  /* Excel見出しの別名（正規化後の文字列で比較） */
  const HEADER_ALIASES = {
    name:    ['施設名', '名称', '名前', '設置施設', 'name'],
    address: ['住所', '所在地', 'address'],
    lat:     ['緯度', 'lat', 'latitude'],
    lng:     ['経度', 'lng', 'lon', 'long', 'longitude'],
    place:   ['設置場所', '設置位置', '設置箇所', '場所', 'place', 'location'],
    hours:   ['利用可能時間', '利用時間', '使用可能時間', '利用可能日時', 'hours'],
    tel:     ['電話番号', '電話', 'tel', 'phone'],
    note:    ['備考', 'メモ', 'note', 'notes'],
    accuracy:['位置精度', '座標精度', '精度']
  };

  /* ===== 状態 ===== */
  const state = {
    aeds: [],
    markers: new Map(),      // aed.id -> L.marker
    start: null,             // {lat, lng}
    cache: new Map(),        // aed.id -> {distance, approx, coords, straight}
    ranked: [],              // [{aed, info}] 近い順
    selected: null,
    picking: false,
    only24: false,
    outside: false,          // 出発地が日田市周辺の外か
    mode: 'normal',          // normal / emergency / dispatch
    emergency: null,         // 緊急モードのURL情報 {lat,lng,aedRow,t}
    runtimeGeocoded: 0,      // 起動時に住所から位置を取得した件数
    token: 0                 // 検索の競合防止
  };

  let map, startMarker, accuracyCircle, routeLayers = [];

  /* ===== DOM ===== */
  const $ = (id) => document.getElementById(id);
  const ui = {
    map: $('map'),
    btnLocate: $('btnLocate'),
    btnPick: $('btnPick'),
    chk24: $('chk24'),
    status: $('status'),
    result: $('result'),
    candidates: $('candidates'),
    candList: $('candList'),
    dataInfo: $('dataInfo'),
    btnShare: $('btnShare'),
    btnFitAll: $('btnFitAll'),
    diag: $('diag'),
    failBox: $('failBox'),
    failSummary: $('failSummary'),
    failList: $('failList'),
    allBox: $('allBox'),
    allSummary: $('allSummary'),
    allList: $('allList'),
    verInfo: $('verInfo')
  };

  function el(tag, className, text) {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (text !== undefined) node.textContent = text;   // textContent でXSSを防ぐ
    return node;
  }

  function setStatus(message, kind) {
    ui.status.textContent = message || '';
    ui.status.className = 'status' + (kind ? ' ' + kind : '');
  }

  /* ===== ユーティリティ ===== */
  const normalize = (s) => String(s).normalize('NFKC').replace(/\s+/g, '').toLowerCase();

  function parseNumber(v) {
    if (typeof v === 'number') return v;
    const n = parseFloat(String(v).normalize('NFKC').replace(/[^\d.\-]/g, ''));
    return Number.isFinite(n) ? n : NaN;
  }

  function haversine(a, b) {
    const R = 6371000;
    const rad = Math.PI / 180;
    const dLat = (b.lat - a.lat) * rad;
    const dLng = (b.lng - a.lng) * rad;
    const h = Math.sin(dLat / 2) ** 2 +
      Math.cos(a.lat * rad) * Math.cos(b.lat * rad) * Math.sin(dLng / 2) ** 2;
    return 2 * R * Math.asin(Math.sqrt(h));
  }

  function formatDistance(m) {
    if (m < 1000) return { value: String(Math.max(10, Math.round(m / 10) * 10)), unit: 'm' };
    return { value: (m / 1000).toFixed(1), unit: 'km' };
  }

  const walkMinutes = (m) => Math.max(1, Math.round(m / CONFIG.walkMetersPerMin));

  /* ===== Excel読み込み ===== */
  async function loadAEDs() {
    let res;
    try {
      res = await fetch(CONFIG.xlsxUrl + '?t=' + Date.now(), { cache: 'no-store' });
    } catch (e) {
      throw new Error('fetch');
    }
    if (!res.ok) throw new Error('http ' + res.status);

    const wb = XLSX.read(await res.arrayBuffer(), { type: 'array' });
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    if (!rows.length) throw new Error('empty');

    // 見出し名 -> 内部キー
    const colMap = {};
    Object.keys(rows[0]).forEach((header) => {
      const h = normalize(header);
      for (const key of Object.keys(HEADER_ALIASES)) {
        if (!colMap[key] && HEADER_ALIASES[key].some((alias) => normalize(alias) === h)) {
          colMap[key] = header;
        }
      }
    });
    if (!colMap.lat || !colMap.lng) throw new Error('columns');

    const aeds = [];
    const pending = [];     // 座標が空で、住所から位置を取得する行
    let skipped = 0;

    rows.forEach((row, i) => {
      const get = (k) => (colMap[k] ? String(row[colMap[k]]).trim() : '');
      const hours = get('hours');
      const base = {
        id: i,
        name: get('name') || 'AED（名称未登録）',
        address: get('address'),
        place: get('place'),
        hours,
        tel: get('tel'),
        note: get('note'),
        is24h: /24時間|24h|終日|常時/i.test(hours.normalize('NFKC')),
        geocoded: false,   // 住所から取得した位置（ずれの可能性あり）
        rough: false,      // 町名レベルの概算（数百m〜数kmずれる可能性）
        check: false,      // 番地表記の相違・隣接施設の座標など、現地確認が必要
        accuracyText: ''   // Excelの「位置精度」の文言（書き出し時に保持）
      };
      if (!base.name && !base.address) { skipped++; return; }

      let lat = parseNumber(row[colMap.lat]);
      let lng = parseNumber(row[colMap.lng]);
      if (!Number.isFinite(lat) || !Number.isFinite(lng)) {
        if (base.address) pending.push(base); else skipped++;
        return;
      }
      // 緯度経度が逆に入力されている場合の救済（日本付近など経度が90超の地域）
      if (lat > 90 && lng <= 90) { [lat, lng] = [lng, lat]; }
      if (Math.abs(lat) > 90 || Math.abs(lng) > 180) { skipped++; return; }

      const acc = get('accuracy');
      base.accuracyText = acc;
      base.check = /要確認/.test(acc);
      base.rough = /概算|町名/.test(acc);
      base.geocoded = base.rough || /住所/.test(acc);
      aeds.push(Object.assign(base, { lat, lng }));
    });

    if (!aeds.length && !pending.length) throw new Error('empty');
    return { aeds, pending, skipped };
  }


  /* ===== 住所 → 緯度経度（国土地理院 住所検索API） =====
   * AED.xlsx の緯度・経度が空欄の行だけ、住所から位置を取得する。
   * 結果は localStorage に保存し、2回目以降は通信しない。 */
  const GEO_CACHE_KEY = 'aed-geocode-v2';

  function readGeoCache() {
    try { return JSON.parse(localStorage.getItem(GEO_CACHE_KEY)) || {}; } catch (e) { return {}; }
  }
  function writeGeoCache(cache) {
    try { localStorage.setItem(GEO_CACHE_KEY, JSON.stringify(cache)); } catch (e) { /* 保存できなくても動作に影響なし */ }
  }

  async function geocodeAddress(address) {
    const query = address.normalize('NFKC').replace(/^大分県/, '').replace(/\s+/g, '');
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), 8000);
    try {
      const res = await fetch(CONFIG.geocodeEndpoint + encodeURIComponent(query), { signal: ctrl.signal });
      if (!res.ok) throw new Error('http ' + res.status);
      const list = await res.json();
      // 対象市内の結果のうち、住所表記が最も詳細（長い）ものを採用
      const hit = (Array.isArray(list) ? list : [])
        .filter((f) => f && f.geometry && f.geometry.coordinates && String(f.properties && f.properties.title).includes(CONFIG.areaName))
        .sort((a, b) => String(b.properties.title).length - String(a.properties.title).length)[0];
      if (!hit) return null;
      const [lng, lat] = hit.geometry.coordinates;
      // 住所表記が数字で終わらない（町名・丁目まで）なら、番地まで特定できていない概算とみなす
      const rough = !/\d$/.test(String(hit.properties.title).normalize('NFKC'));
      return Number.isFinite(lat) && Number.isFinite(lng) ? { lat, lng, rough } : null;
    } catch (e) {
      return null;
    } finally {
      clearTimeout(timer);
    }
  }

  async function geocodePending(pending, onProgress) {
    const cache = readGeoCache();
    const resolved = [];
    let failed = 0;
    let done = 0;
    let next = 0;

    // 国土地理院のAPIに負荷をかけないよう、同時6件までで順に処理する
    async function worker() {
      while (next < pending.length) {
        const aed = pending[next++];
        let pos = cache[aed.address];
        if (!pos) {
          pos = await geocodeAddress(aed.address);
          if (pos) cache[aed.address] = pos;
        }
        if (pos) {
          resolved.push(Object.assign(aed, { lat: pos.lat, lng: pos.lng, geocoded: true, rough: !!pos.rough }));
        } else {
          failed++;
        }
        done++;
        if (onProgress) onProgress(done, pending.length);
      }
    }
    await Promise.all(Array.from({ length: Math.min(6, pending.length) }, worker));

    writeGeoCache(cache);
    resolved.sort((a, b) => a.id - b.id);
    return { resolved, failed };
  }

  /* ===== 地図 ===== */
  function initMap() {
    map = L.map(ui.map, { zoomControl: false, minZoom: CONFIG.minZoom, maxZoom: 20 }).setView(CONFIG.defaultCenter, CONFIG.defaultZoom);

    const base = {
      standard: L.tileLayer(CONFIG.tiles.standard.url, CONFIG.tiles.standard.options),
      photo: L.tileLayer(CONFIG.tiles.photo.url, CONFIG.tiles.photo.options)
    };
    let currentBase = 'standard';
    base.standard.addTo(map);          // まず画像タイルで即表示し、ベクター（建物が白）が用意できたら差し替える
    upgradeToVectorBase();

    // Googleマップ風コントロール: 右上=航空写真切替 / 右下=現在地＋ズーム
    L.control.zoom({ position: 'bottomright', zoomInTitle: '拡大', zoomOutTitle: '縮小' }).addTo(map);
    addControl('bottomright', 'gm-btn gm-locate', ICON_LOCATE, '現在地を表示', locate);
    const layerBtn = addControl('topright', 'gm-btn gm-layer', '', '地図の種類を切り替え', () => {
      map.removeLayer(base[currentBase]);
      currentBase = currentBase === 'standard' ? 'photo' : 'standard';
      base[currentBase].addTo(map);
      updateLayerBtn();
    });
    function updateLayerBtn() {
      const next = currentBase === 'standard' ? '航空写真' : '地図';
      layerBtn.textContent = '';
      layerBtn.appendChild(el('span', 'gm-layer-thumb ' + (currentBase === 'standard' ? 'is-photo' : 'is-map')));
      layerBtn.appendChild(el('span', 'gm-layer-label', next));
    }
    updateLayerBtn();

    async function upgradeToVectorBase() {
      const layer = await createVectorLayer();
      if (!layer) return;              // 失敗時は画像タイルのまま
      const raster = base.standard;
      base.standard = layer;
      if (currentBase === 'standard') {
        layer.addTo(map);
        map.removeLayer(raster);
      }
    }

    map.on('zoomend', () => { if (state.aeds.length) refreshIcons(); });

    map.on('click', (e) => {
      if (state.mode === 'dispatch') { setDispatchPoint(e.latlng.lat, e.latlng.lng, false); return; }
      if (!state.picking) return;
      setPicking(false);
      setStart({ lat: e.latlng.lat, lng: e.latlng.lng }, 0);
      search();
    });
  }


  /* ===== ベクター地図（建物を白にする） ===== */
  function webglAvailable() {
    try {
      const c = document.createElement('canvas');
      return !!(c.getContext('webgl2') || c.getContext('webgl'));
    } catch (e) { return false; }
  }

  function customizeStyle(style) {
    const v = CONFIG.vector;
    style.layers.forEach((l) => {
      const id = String(l.id).toLowerCase();
      const src = String(l['source-layer'] || '');
      l.paint = l.paint || {};

      // 地面の色
      if (l.type === 'background') l.paint['background-color'] = v.landColor;

      // 建物は白（輪郭つき）
      if (src === 'building' || id.includes('building')) {
        if (l.type === 'fill') {
          l.paint['fill-color'] = v.buildingFill;
          l.paint['fill-outline-color'] = v.buildingOutline;
          l.paint['fill-opacity'] = 1;
        } else if (l.type === 'fill-extrusion') {
          l.paint['fill-extrusion-color'] = v.buildingFill;
          l.paint['fill-extrusion-opacity'] = 1;
        } else if (l.type === 'line') {
          l.paint['line-color'] = v.buildingOutline;
        }
      }

      // 地名はできるだけ日本語表記に
      if (l.type === 'symbol' && l.layout && l.layout['text-field'] &&
          JSON.stringify(l.layout['text-field']).includes('name')) {
        l.layout['text-field'] = ['coalesce', ['get', 'name:ja'], ['get', 'name']];
      }
    });
    return style;
  }

  async function createVectorLayer() {
    if (typeof L.maplibreGL !== 'function' || typeof maplibregl === 'undefined' || !webglAvailable()) return null;
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), CONFIG.vector.timeoutMs);
    try {
      const res = await fetch(CONFIG.vector.styleUrl, { signal: ctrl.signal });
      if (!res.ok) throw new Error('http ' + res.status);
      const style = customizeStyle(await res.json());
      return L.maplibreGL({ style, attribution: CONFIG.vector.attribution });
    } catch (e) {
      console.warn('ベクター地図を読み込めないため、画像タイルを使用します', e);
      return null;
    } finally {
      clearTimeout(timer);
    }
  }

  const ICON_LOCATE =
    '<svg viewBox="0 0 24 24" width="22" height="22" aria-hidden="true"><path fill="currentColor" d="M12 8a4 4 0 1 0 0 8 4 4 0 0 0 0-8zm8.94 3A8.994 8.994 0 0 0 13 3.06V1h-2v2.06A8.994 8.994 0 0 0 3.06 11H1v2h2.06A8.994 8.994 0 0 0 11 20.94V23h2v-2.06A8.994 8.994 0 0 0 20.94 13H23v-2h-2.06zM12 19c-3.87 0-7-3.13-7-7s3.13-7 7-7 7 3.13 7 7-3.13 7-7 7z"/></svg>';

  function addControl(position, className, html, title, onClick) {
    let button;
    const Ctl = L.Control.extend({
      options: { position },
      onAdd() {
        button = L.DomUtil.create('button', className);
        button.type = 'button';
        button.title = title;
        button.setAttribute('aria-label', title);
        button.innerHTML = html;       // 固定のSVG文字列のみ（外部入力は使わない）
        L.DomEvent.disableClickPropagation(button);
        L.DomEvent.on(button, 'click', onClick);
        return button;
      }
    });
    new Ctl().addTo(map);
    return button;
  }

  /* 画面幅に応じた fitBounds の余白（PCは左の情報カードを避ける） */
  function fitOptions(extra) {
    const wide = window.matchMedia('(min-width: 761px)').matches;
    const base = wide
      ? { paddingTopLeft: [440, 50], paddingBottomRight: [80, 50] }
      : { padding: [50, 50] };
    return Object.assign(base, extra || {});
  }

  function aedIcon(aed) {
    const isTarget = state.selected && state.selected.id === aed.id;
    const dim = state.only24 && !aed.is24h;
    const z = (map && typeof map.getZoom === 'function') ? map.getZoom() : 14;
    const base = z <= 11 ? 15 : z === 12 ? 18 : z === 13 ? 22 : z === 14 ? 26 : 30;
    const w = isTarget ? base + 12 : base;
    const h = Math.round(w * 1.5);
    const color = isTarget ? '#ea4335' : (dim ? '#9aa0a6' : '#188038');   // 選択=Googleの赤 / 通常=緑
    const svg =
      '<svg viewBox="0 0 24 36" width="' + w + '" height="' + h + '" aria-hidden="true">' +
      '<path d="M12 0C5.4 0 0 5.4 0 12c0 9 12 24 12 24s12-15 12-24C24 5.4 18.6 0 12 0z" fill="' + color + '"/>' +
      '<path d="M12 0C5.4 0 0 5.4 0 12c0 9 12 24 12 24s12-15 12-24C24 5.4 18.6 0 12 0z" fill="none" stroke="rgba(0,0,0,.25)" stroke-width="1"/>' +
      '<path fill="#fff" d="M10.4 6.5h3.2v3.9h3.9v3.2h-3.9v3.9h-3.2v-3.9H6.5v-3.2h3.9z"/>' +
      '</svg>';
    return L.divIcon({
      className: 'g-pin' + (isTarget ? ' is-target' : ''),
      html: svg,
      iconSize: [w, h],
      iconAnchor: [w / 2, h]
    });
  }

  let clusterGroup, targetLayer;

  function ensureLayers() {
    if (clusterGroup) return;
    // 既定は全件を個別に表示。CONFIG.useCluster = true のときだけ、引いた地図でまとめる
    clusterGroup = (CONFIG.useCluster && typeof L.markerClusterGroup === 'function')
      ? L.markerClusterGroup({
          maxClusterRadius: 45,
          disableClusteringAtZoom: 16,
          spiderfyOnMaxZoom: true,
          showCoverageOnHover: false,
          iconCreateFunction: (c) => L.divIcon({
            html: '<div class="aed-cluster"><span>' + c.getChildCount() + '</span></div>',
            className: '',
            iconSize: [38, 38]
          })
        })
      : L.layerGroup();
    clusterGroup.addTo(map);
    targetLayer = L.layerGroup().addTo(map);   // 選択中のAEDは常に表示
  }

  /* list に含まれるAEDのマーカーを追加する（追加済みのものは飛ばす） */
  function addMarkers(list) {
    ensureLayers();
    list.forEach((aed) => {
      if (state.markers.has(aed.id)) return;
      try {
        const marker = L.marker([aed.lat, aed.lng], {
          icon: aedIcon(aed),
          title: aed.name,
          keyboard: true,
          riseOnHover: true
        });
        marker.on('click', () => { if (state.mode !== 'dispatch') showAED(aed); });
        clusterGroup.addLayer(marker);
        state.markers.set(aed.id, marker);
      } catch (e) {
        console.error('マーカーを作成できませんでした:', aed, e);
      }
    });
  }

  /* 登録されている全AEDが画面に入るように地図を動かす */
  function fitAll() {
    const pts = state.aeds.map((a) => [a.lat, a.lng]);
    if (!pts.length) return;
    map.fitBounds(L.latLngBounds(pts).pad(0.08), fitOptions({ maxZoom: 16 }));
  }

  function refreshIcons() {
    state.aeds.forEach((aed) => {
      const m = state.markers.get(aed.id);
      if (!m) return;
      const isTarget = !!(state.selected && state.selected.id === aed.id);
      m.setIcon(aedIcon(aed));
      m.setZIndexOffset(isTarget ? 1000 : 0);
      if (isTarget && !targetLayer.hasLayer(m)) {
        clusterGroup.removeLayer(m);
        targetLayer.addLayer(m);
      } else if (!isTarget && targetLayer.hasLayer(m)) {
        targetLayer.removeLayer(m);
        clusterGroup.addLayer(m);
      }
    });
  }

  function clearRoute() {
    routeLayers.forEach((l) => map.removeLayer(l));
    routeLayers = [];
  }

  function drawRoute(info) {
    clearRoute();
    if (!state.start) return;

    let latlngs;
    if (info.coords) {
      latlngs = info.coords.map(([lng, lat]) => [lat, lng]);
      // Googleマップの徒歩ルートのように、白縁付きの青いドット線
      const dots = { dashArray: '0.1 13', lineCap: 'round', lineJoin: 'round' };
      routeLayers.push(L.polyline(latlngs, Object.assign({ color: '#fff', weight: 13, opacity: 1 }, dots)).addTo(map));
      routeLayers.push(L.polyline(latlngs, Object.assign({ color: '#4285f4', weight: 8, opacity: 1 }, dots)).addTo(map));
    } else {
      latlngs = [[state.start.lat, state.start.lng], [info.aed.lat, info.aed.lng]];
      routeLayers.push(L.polyline(latlngs, { color: '#4285f4', weight: 3, dashArray: '6 8', opacity: .8 }).addTo(map));
    }

    // 経路の中間に「徒歩 N分」のバッジ
    const mid = latlngs[Math.floor(latlngs.length / 2)];
    const d = formatDistance(info.distance);
    const badge = L.divIcon({
      className: 'route-badge-wrap',
      html: '<div class="route-badge"><strong>徒歩 ' + (info.approx ? '約' : '') + walkMinutes(info.distance) + '分</strong><span>' + d.value + ' ' + d.unit + '</span></div>',
      iconSize: [92, 38],
      iconAnchor: [46, 19]
    });
    routeLayers.push(L.marker(mid, { icon: badge, interactive: false, keyboard: false, zIndexOffset: 500 }).addTo(map));

    map.fitBounds(L.latLngBounds(latlngs).pad(0.15), fitOptions({ maxZoom: 18 }));
  }

  /* ===== 出発地 ===== */
  function setStart(pos, accuracy) {
    state.start = pos;
    state.cache = new Map();
    state.ranked = [];

    if (startMarker) map.removeLayer(startMarker);
    if (accuracyCircle) { map.removeLayer(accuracyCircle); accuracyCircle = null; }

    startMarker = L.marker([pos.lat, pos.lng], {
      icon: L.divIcon({ className: '', html: '<div class="me-halo"></div><div class="me-pin"></div>', iconSize: [24, 24], iconAnchor: [12, 12] }),
      title: '出発地',
      interactive: false,
      zIndexOffset: 2000
    }).addTo(map);

    if (accuracy && accuracy > 20) {
      accuracyCircle = L.circle([pos.lat, pos.lng], {
        radius: accuracy, color: '#4285f4', weight: 1, fillColor: '#4285f4', fillOpacity: .15, interactive: false
      }).addTo(map);
    }
  }

  function locate() {
    if (!state.aeds.length) { setStatus('AEDデータを読み込み中です。少し待ってからもう一度押してください。'); return; }
    if (ui.btnLocate.disabled) return;
    if (!navigator.geolocation) {
      setStatus('この端末では現在地を取得できません。「地図をタップして出発地を指定」を使ってください。', 'error');
      return;
    }
    setPicking(false);
    setStatus('現在地を取得中…', 'busy');
    ui.btnLocate.disabled = true;

    navigator.geolocation.getCurrentPosition(
      (p) => {
        ui.btnLocate.disabled = false;
        setStart({ lat: p.coords.latitude, lng: p.coords.longitude }, p.coords.accuracy);
        search();
      },
      (err) => {
        ui.btnLocate.disabled = false;
        const reason = err.code === 1
          ? '位置情報の利用が許可されていません。ブラウザの設定を確認してください。'
          : '現在地を取得できませんでした。';
        setStatus(reason + ' 地図をタップして出発地を指定することもできます。', 'error');
        setPicking(true);
      },
      { enableHighAccuracy: true, timeout: 15000, maximumAge: 10000 }
    );
  }

  function setPicking(on) {
    state.picking = on;
    ui.btnPick.setAttribute('aria-pressed', String(on));
    ui.map.classList.toggle('picking', on);
    if (on) setStatus('地図上の出発地点をタップしてください。');
  }

  /* ===== 経路計算 ===== */
  async function fetchWalkingRoute(from, to) {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), CONFIG.routeTimeoutMs);
    try {
      const url = CONFIG.routeEndpoint +
        from.lng + ',' + from.lat + ';' + to.lng + ',' + to.lat +
        '?overview=full&geometries=geojson';
      const res = await fetch(url, { signal: ctrl.signal });
      if (!res.ok) throw new Error('http ' + res.status);
      const data = await res.json();
      if (data.code !== 'Ok' || !data.routes || !data.routes.length) throw new Error('no route');
      return { distance: data.routes[0].distance, coords: data.routes[0].geometry.coordinates };
    } finally {
      clearTimeout(timer);
    }
  }

  async function computeInfo(aed) {
    const straight = haversine(state.start, aed);
    try {
      const r = await fetchWalkingRoute(state.start, aed);
      return { aed, straight, distance: r.distance, coords: r.coords, approx: false };
    } catch (e) {
      return { aed, straight, distance: straight * CONFIG.detourFactor, coords: null, approx: true };
    }
  }

  async function search() {
    if (!state.start) return;
    const token = ++state.token;

    state.outside = !inArea(state.start);
    setStatus('最短経路を計算中…', 'busy');
    ui.result.hidden = true;
    ui.candidates.hidden = true;
    clearRoute();

    const pool = state.only24 ? state.aeds.filter((a) => a.is24h) : state.aeds;
    if (!pool.length) {
      setStatus('条件に合うAEDがありません。「24時間使えるAEDのみ」を外してください。', 'error');
      return;
    }

    const nearest = pool
      .map((aed) => ({ aed, straight: haversine(state.start, aed) }))
      .sort((a, b) => a.straight - b.straight)
      .slice(0, CONFIG.candidateCount);

    const infos = await Promise.all(nearest.map((c) => computeInfo(c.aed)));
    if (token !== state.token) return;   // 後から別の検索が始まっていたら破棄

    infos.forEach((info) => state.cache.set(info.aed.id, info));
    state.ranked = infos.sort((a, b) => a.distance - b.distance);

    renderCandidates();
    const best = state.ranked[0];
    const offline = state.ranked.some((r) => r.approx);
    await showAED(best.aed);

    if (token !== state.token) return;
    if (state.outside) {
      setStatus('出発地が' + CONFIG.areaName + '周辺の外です。このアプリは' + CONFIG.areaName + '内のAEDのみ対象です。', 'error');
    } else if (offline) {
      setStatus('一部の経路を取得できなかったため、直線距離から概算しています。', 'error');
    } else {
      setStatus('最寄りのAEDまでの最短経路を表示しました。');
    }
  }

  /* ===== 表示 ===== */
  async function showAED(aed) {
    state.selected = aed;
    refreshIcons();

    if (!state.start) {
      renderResult(aed, null);
      map.setView([aed.lat, aed.lng], 17);
      return;
    }

    let info = state.cache.get(aed.id);
    if (!info) {
      setStatus('経路を計算中…', 'busy');
      info = await computeInfo(aed);
      if (!state.start) return;
      state.cache.set(aed.id, info);
      setStatus('');
    }
    if (state.selected !== aed) return;

    renderResult(aed, info);
    drawRoute(info);
    markActiveCandidate();
  }

  function row(dl, label, value, href) {
    if (!value) return;
    dl.appendChild(el('dt', null, label));
    const dd = el('dd');
    if (href) {
      const a = el('a', null, value);
      a.href = href;
      dd.appendChild(a);
    } else {
      dd.textContent = value;
    }
    dl.appendChild(dd);
  }

  function renderResult(aed, info) {
    const box = ui.result;
    box.textContent = '';

    const rankIndex = state.ranked.findIndex((r) => r.aed.id === aed.id);
    const designated = !!(state.emergency && state.emergency.aedRow != null &&
      state.emergency.aedRow - ROW_OFFSET === aed.id);
    box.appendChild(el('span', 'tag', designated ? '消防が指定したAED' : (rankIndex === 0 ? '最寄りのAED' : '選択中のAED')));
    box.appendChild(el('h2', null, aed.name));

    if (info) {
      const d = formatDistance(info.distance);
      const dist = el('p', 'dist');
      dist.appendChild(el('strong', null, d.value + ' ' + d.unit));
      dist.appendChild(el('span', null, '徒歩 約' + walkMinutes(info.distance) + '分'));
      box.appendChild(dist);
      if (info.approx) box.appendChild(el('p', 'approx', '※ 経路を取得できないため、直線距離からの概算です。'));
      if (aed.check) {
        box.appendChild(el('p', 'approx', '※ この位置は市の公式データを利用していますが、番地表記が異なる、または隣接する施設の座標を使っているため、現地で位置を確認してください。'));
      } else if (aed.rough) {
        box.appendChild(el('p', 'approx', '※ この位置は町名の中心付近の概算で、実際の場所と数百m〜数km離れている場合があります。住所で施設を確認してください。'));
      } else if (aed.geocoded) {
        box.appendChild(el('p', 'approx', '※ この位置は住所から自動取得したもので、数十m程度ずれる場合があります。現地で設置場所を確認してください。'));
      }
      if (info.distance > 2000) {
        box.appendChild(el('p', 'approx', '※ 距離があります。車や自転車で取りに行けるか、周囲の人に相談してください。'));
      }
    }

    if (!info && (aed.rough || aed.check)) {
      box.appendChild(el('p', 'approx', aed.check ? '※ この位置は要確認です。現地で位置を確認してください。' : '※ この位置は町名の中心付近の概算です。住所で施設を確認してください。'));
    }

    const dl = el('dl');
    row(dl, '住所', aed.address);
    row(dl, '設置場所', aed.place);
    row(dl, '利用時間', aed.hours);
    const telMatch = aed.tel.normalize('NFKC').match(/0\d{1,4}-\d{1,4}-\d{3,4}|0\d{9,10}/);
    row(dl, '電話', aed.tel, telMatch ? 'tel:' + telMatch[0].replace(/-/g, '') : '');
    row(dl, '備考', aed.note);
    if (dl.children.length) box.appendChild(dl);

    const dest = aed.lat + ',' + aed.lng;
    // 緊急モードでは、リンクを開いた人（AEDを取りに行く人）の現在地から案内する
    const origin = (state.start && state.mode !== 'emergency') ? '&origin=' + state.start.lat + ',' + state.start.lng : '';
    const link = el('a', 'nav-link', state.mode === 'emergency' ? '今いる場所からGoogleマップで道案内' : 'Googleマップで道案内を開く');
    link.href = 'https://www.google.com/maps/dir/?api=1' + origin + '&destination=' + dest + '&travelmode=walking';
    link.target = '_blank';
    link.rel = 'noopener';
    box.appendChild(link);

    box.hidden = false;
  }

  function renderCandidates() {
    ui.candList.textContent = '';
    state.ranked.forEach((r, i) => {
      const li = el('li');
      const btn = el('button', 'cand-item');
      btn.type = 'button';
      btn.dataset.id = r.aed.id;

      btn.appendChild(el('span', 'rank', String(i + 1)));

      const nm = el('span', 'nm', r.aed.name);
      if (r.aed.is24h) nm.appendChild(el('span', 'tag24', '24h'));
      btn.appendChild(nm);

      const d = formatDistance(r.info ? r.info.distance : r.distance);
      btn.appendChild(el('span', 'ds', (r.approx ? '約' : '') + d.value + d.unit));

      btn.addEventListener('click', () => showAED(r.aed));
      li.appendChild(btn);
      ui.candList.appendChild(li);
    });
    ui.candidates.hidden = false;
    markActiveCandidate();
  }

  function markActiveCandidate() {
    ui.candList.querySelectorAll('.cand-item').forEach((btn) => {
      const active = state.selected && Number(btn.dataset.id) === state.selected.id;
      if (active) btn.setAttribute('aria-current', 'true');
      else btn.removeAttribute('aria-current');
    });
  }


  /* ===== 位置を埋めた AED.xlsx を書き出す（URLの末尾に ?export を付けて開く） =====
   * 住所から取得した緯度経度を保存した AED.xlsx をダウンロードできる。
   * これで GitHub の AED.xlsx を差し替えれば、次回以降は位置取得の待ち時間がなくなる。 */
  function exportExcel(aeds) {
    const header = ['施設名', '住所', '緯度', '経度', '位置精度', '設置場所', '利用可能時間', '電話番号', '備考'];
    const rows = aeds.map((a) => [
      a.name, a.address, Number(a.lat.toFixed(6)), Number(a.lng.toFixed(6)),
      a.rough ? '概算（町名レベル）' : (a.geocoded ? '住所から取得' : (a.accuracyText || '確認済み')),
      a.place, a.hours, a.tel, a.note
    ]);
    const ws = XLSX.utils.aoa_to_sheet([header].concat(rows));
    ws['!cols'] = [38, 30, 11, 11, 18, 18, 16, 22, 50].map((w) => ({ wch: w }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'AED');
    XLSX.writeFile(wb, 'AED.xlsx');
  }


  /* ===== URLで開く緊急モード / 指令員用ページ =====
   * 緊急モード:  index.html#lat=33.3224&lng=130.9441&aed=25&t=1730000000
   *   lat,lng = 傷病者の位置 / aed = 指定AEDのExcel行番号（省略可） / t = 発行時刻(UNIX秒)
   * 指令員用:    index.html#dispatch
   * 位置情報は「#」以降に入れる（サーバーに送信されない）。電話番号や氏名は一切入れない。 */
  const ROW_OFFSET = 2;   // AED.xlsx の行番号 = aed.id + 2（1行目は見出し）
  const dp = { point: null };

  function parseHash() {
    const h = location.hash.replace(/^#/, '');
    if (h === 'dispatch') return { mode: 'dispatch' };
    const q = new URLSearchParams(h);
    const lat = parseFloat(q.get('lat'));
    const lng = parseFloat(q.get('lng'));
    if (!Number.isFinite(lat) || !Number.isFinite(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180) return null;
    const aed = parseInt(q.get('aed'), 10);
    const t = parseInt(q.get('t'), 10);
    return { mode: 'emergency', lat, lng, aedRow: Number.isFinite(aed) ? aed : null, t: Number.isFinite(t) ? t : null };
  }

  const minutesAgo = (t) => Math.max(0, Math.round((Date.now() / 1000 - t) / 60));

  function buildLink(lat, lng, aedRow, t) {
    const base = location.href.split('#')[0];
    let hash = 'lat=' + lat.toFixed(6) + '&lng=' + lng.toFixed(6);
    if (aedRow != null) hash += '&aed=' + aedRow;
    if (t != null) hash += '&t=' + t;
    return base + '#' + hash;
  }

  async function copyText(text) {
    try {
      await navigator.clipboard.writeText(text);
      return true;
    } catch (e) {
      try {
        const ta = document.createElement('textarea');
        ta.value = text;
        document.body.appendChild(ta);
        ta.select();
        const ok = document.execCommand('copy');
        document.body.removeChild(ta);
        return ok;
      } catch (e2) { return false; }
    }
  }

  async function applyUrlMode() {
    const parsed = parseHash();
    if (!parsed) return;
    const app = document.querySelector('.app');

    if (parsed.mode === 'dispatch') { startDispatch(app); return; }

    if (parsed.t && minutesAgo(parsed.t) > CONFIG.emergencyTtlMin) {
      setStatus('この案内リンクは有効期限（' + CONFIG.emergencyTtlMin + '分）を過ぎています。119番に連絡して、新しいリンクを受け取ってください。', 'error');
      return;
    }

    state.mode = 'emergency';
    state.emergency = parsed;
    app.classList.add('mode-emergency');
    $('emergencyBanner').hidden = false;
    $('emergencyInfo').textContent = parsed.t ? 'リンク発行: ' + minutesAgo(parsed.t) + '分前' : '';
    ui.btnLocate.textContent = '私のいる場所から探し直す';

    setStart({ lat: parsed.lat, lng: parsed.lng }, 0);
    await search();

    if (parsed.aedRow != null) {
      const aed = state.aeds.find((a) => a.id === parsed.aedRow - ROW_OFFSET);
      if (aed) await showAED(aed);
    }
  }

  async function shareLink() {
    const e = state.emergency;
    if (!e) return;
    const row = state.selected ? state.selected.id + ROW_OFFSET : e.aedRow;
    const url = buildLink(e.lat, e.lng, row, e.t);
    if (navigator.share) {
      try {
        await navigator.share({ title: 'AEDまでの案内', text: 'AEDを取りに行ってください。リンクを開くと経路が表示されます。', url });
        return;
      } catch (err) {
        if (err && err.name === 'AbortError') return;
      }
    }
    const ok = await copyText(url);
    setStatus(ok ? 'リンクをコピーしました。AEDを取りに行く人に送ってください。' : 'コピーできませんでした。', ok ? '' : 'error');
  }

  /* ----- 指令員用ページ ----- */
  function startDispatch(app) {
    state.mode = 'dispatch';
    app.classList.add('mode-dispatch');
    $('dispatchPanel').hidden = false;

    $('dpApply').addEventListener('click', () => {
      const m = $('dpLatLng').value.normalize('NFKC').match(/(-?\d+(?:\.\d+)?)\s*[,，\s]\s*(-?\d+(?:\.\d+)?)/);
      if (!m) { $('dpAddress').textContent = '「緯度, 経度」の形式で入力してください（例: 33.3224, 130.9441）'; return; }
      setDispatchPoint(parseFloat(m[1]), parseFloat(m[2]), true);
    });
    $('dpMake').addEventListener('click', makeDispatchUrl);
    $('dpCopy').addEventListener('click', async () => {
      const ok = await copyText($('dpSms').value);
      $('dpCopyMsg').textContent = ok ? 'コピーしました。SMSに貼り付けてください。' : 'コピーできませんでした。手動で選択してコピーしてください。';
    });

    if (state.runtimeGeocoded > 0) {
      $('dpWarn').textContent = '※ AED.xlsx に座標が未入力の行が' + state.runtimeGeocoded +
        '件あり、読み込みのたびに住所から位置を取得しています。実運用の前に「?export」で書き出した AED.xlsx に差し替えてください。';
    }
  }

  async function reverseAddress(lat, lng) {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), 6000);
    try {
      const res = await fetch('https://mreversegeocoder.gsi.go.jp/reverse-geocoder/LonLatToAddress?lat=' + lat + '&lon=' + lng, { signal: ctrl.signal });
      const json = await res.json();
      return (json && json.results && json.results.lv01Nm) || '';
    } catch (e) {
      return '';
    } finally {
      clearTimeout(timer);
    }
  }

  async function setDispatchPoint(lat, lng, pan) {
    dp.point = { lat, lng };
    setStart(dp.point, 0);
    if (pan) map.setView([lat, lng], 17);
    $('dpSms').value = '';
    $('dpQr').textContent = '';
    $('dpOpen').hidden = true;

    const sel = $('dpAed');
    sel.textContent = '';
    const auto = el('option', null, '自動（傷病者に最も近いAEDを案内）');
    auto.value = '';
    sel.appendChild(auto);
    state.aeds
      .map((a) => ({ a, d: haversine(dp.point, a) }))
      .sort((x, y) => x.d - y.d)
      .slice(0, 8)
      .forEach(({ a, d }) => {
        const f = formatDistance(d);
        const o = el('option', null, a.name + '（直線 ' + f.value + f.unit + (a.rough ? '・位置は概算' : '') + '）');
        o.value = String(a.id + ROW_OFFSET);
        sel.appendChild(o);
      });

    const coord = '緯度 ' + lat.toFixed(6) + ' / 経度 ' + lng.toFixed(6);
    $('dpAddress').textContent = '傷病者の位置: ' + coord;
    const town = await reverseAddress(lat, lng);
    if (town && dp.point && dp.point.lat === lat && dp.point.lng === lng) {
      $('dpAddress').textContent = '傷病者の位置: ' + town + ' 付近（' + coord + '）';
    }
  }

  async function makeDispatchUrl() {
    if (!dp.point) { $('dpAddress').textContent = '先に地図をクリックするか、緯度・経度を入力して傷病者の位置を指定してください。'; return; }
    const row = $('dpAed').value ? parseInt($('dpAed').value, 10) : null;
    const url = buildLink(dp.point.lat, dp.point.lng, row, Math.floor(Date.now() / 1000));

    $('dpSms').value = 'AEDまでの案内です。電話は切らずにスピーカーにして、次のリンクを開いてください。\n' + url;
    $('dpCopyMsg').textContent = '';
    $('dpOpen').href = url;
    $('dpOpen').hidden = false;

    const qr = $('dpQr');
    qr.textContent = '';
    if (typeof QRCode === 'function') {
      try { new QRCode(qr, { text: url, width: 168, height: 168 }); } catch (e) { /* QRが作れなくてもURLは使える */ }
    }
  }


  /* ===== 読み込み状況の表示（「何件読めて、何件出ているか」を確認するため） ===== */
  function showDiag(d) {
    const shown = state.markers.size;
    let t = 'Excelの行数 ' + d.sheetRows + '件 → 座標あり ' + d.withCoord + '件';
    if (d.pending) t += ' ＋ 座標なし（住所から取得）' + d.pending + '件';
    if (d.skipped) t += '（読み飛ばし ' + d.skipped + '件）';
    t += ' ／ 地図に表示中 ' + shown + '件';
    if (!d.done && d.pending) t += '（住所の取得を待っています）';
    const hasSample = state.aeds.some((a) => /サンプル|ダミー/.test(a.name));
    if (hasSample) t = '⚠ サンプル（ダミー）のAED.xlsxが読み込まれています。座標入りの新しいAED.xlsxをGitHubに上書きアップロードしてください。\n' + t;
    ui.diag.textContent = t;

    if (d.failedRows && d.failedRows.length) {
      ui.failSummary.textContent = '位置を取得できず表示されていないAED（' + d.failedRows.length + '件）';
      ui.failList.textContent = '';
      d.failedRows.forEach((a) => ui.failList.appendChild(el('li', null, a.name + '（' + a.address + '）')));
      ui.failBox.hidden = false;
      console.warn('位置を取得できなかったAED:', d.failedRows.map((a) => a.name + ' / ' + a.address));
    } else {
      ui.failBox.hidden = true;
    }
    console.info('[AEDナビ ' + CONFIG.version + ']', t);
  }

  /* 地図に出ているAEDの一覧（クリックでそのAEDへ移動） */
  function renderAllList() {
    ui.allList.textContent = '';
    state.aeds.slice().sort((a, b) => a.id - b.id).forEach((aed) => {
      const li = el('li');
      const btn = el('button', 'cand-item');
      btn.type = 'button';
      btn.appendChild(el('span', 'rank', ''));
      btn.appendChild(el('span', 'nm', aed.name));
      btn.appendChild(el('span', 'ds', ''));
      btn.addEventListener('click', () => {
        map.setView([aed.lat, aed.lng], 17);
        showAED(aed);
      });
      li.appendChild(btn);
      ui.allList.appendChild(li);
    });
    ui.allSummary.textContent = '地図に表示中のAED一覧（' + state.aeds.length + '件）';
    ui.allBox.hidden = !state.aeds.length;
  }

  /* ===== 初期化 ===== */
  function bindEvents() {
    ui.btnLocate.addEventListener('click', locate);
    ui.btnPick.addEventListener('click', () => {
      const next = !state.picking;
      setPicking(next);
      if (!next) setStatus('');
    });
    ui.btnShare.addEventListener('click', shareLink);
    ui.btnFitAll.addEventListener('click', fitAll);
    window.addEventListener('hashchange', () => location.reload());
    ui.chk24.addEventListener('change', () => {
      state.only24 = ui.chk24.checked;
      refreshIcons();
      if (state.start) search();
    });
  }

  async function init() {
    initMap();
    bindEvents();
    ui.verInfo.textContent = '版: ' + CONFIG.version;

    try {
      const loaded = await loadAEDs();
      const sheetRows = loaded.aeds.length + loaded.pending.length + loaded.skipped;
      let failed = 0;
      state.runtimeGeocoded = loaded.pending.length;

      // 1) 座標が入っている行は、住所の取得を待たずに先に地図へ表示する
      state.aeds = loaded.aeds.slice();
      addMarkers(state.aeds);
      if (state.aeds.length) { fitAll(); ui.btnLocate.disabled = false; ui.btnPick.disabled = false; ui.btnFitAll.disabled = false; }
      renderAllList();
      showDiag({ sheetRows, withCoord: loaded.aeds.length, pending: loaded.pending.length, resolved: 0, failed: 0, skipped: loaded.skipped, done: false });

      // 2) 座標が空欄の行は、住所から位置を取得して追加表示する
      let failedRows = [];
      if (loaded.pending.length) {
        setStatus('座標入りの' + loaded.aeds.length + '件を表示しました。残り' + loaded.pending.length + '件の位置を住所から取得中…', 'busy');
        const g = await geocodePending(loaded.pending, (d, n) => {
          setStatus('座標入りの' + loaded.aeds.length + '件を表示済み。残りの位置を住所から取得中… ' + d + ' / ' + n, 'busy');
        });
        state.aeds = state.aeds.concat(g.resolved);
        addMarkers(g.resolved);
        failed = g.failed;
        const okIds = new Set(g.resolved.map((a) => a.id));
        failedRows = loaded.pending.filter((a) => !okIds.has(a.id));
        fitAll();
        renderAllList();
        ui.btnLocate.disabled = false; ui.btnPick.disabled = false; ui.btnFitAll.disabled = false;
      }
      if (!state.aeds.length) throw new Error('empty');
      const aeds = state.aeds;
      showDiag({ sheetRows, withCoord: loaded.aeds.length, pending: loaded.pending.length, resolved: aeds.length - loaded.aeds.length, failed, skipped: loaded.skipped, done: true, failedRows });

      const outCount = aeds.filter((a) => !inArea(a)).length;
      const geoCount = aeds.filter((a) => a.geocoded && !a.rough).length;
      const roughCount = aeds.filter((a) => a.rough).length;
      const checkCount = aeds.filter((a) => a.check).length;
      ui.dataInfo.textContent = 'AEDデータ: ' + aeds.length + '件を登録' +
        (geoCount || roughCount
          ? '（住所から取得 ' + geoCount + '件／町名レベルの概算 ' + roughCount + '件）'
          : '') +
        (checkCount ? '／位置の要確認 ' + checkCount + '件' : '') +
        (loaded.skipped ? '／座標不備の' + loaded.skipped + '件を除く' : '') +
        (failed ? '／位置を取得できなかった' + failed + '件を除く' : '') +
        (outCount ? '／' + CONFIG.areaName + '外の座標が' + outCount + '件あります' : '');
      if (/[?&]export\b/.test(location.search)) exportExcel(aeds);
      if (failed) {
        setStatus('AEDを' + aeds.length + '件、地図に表示しました。位置を取得できなかった' + failed + '件は表示されていません（下の一覧を参照）。', 'error');
      } else {
        setStatus('AED ' + aeds.length + '件を地図に表示しました。ボタンを押すと、現在地から最も近い' + CONFIG.areaName + '内のAEDを探します。');
      }
      await applyUrlMode();
    } catch (e) {
      const messages = {
        fetch: 'AED.xlsx を読み込めません。GitHub Pages上、またはローカルサーバー（例: python -m http.server）で開いてください。',
        columns: 'AED.xlsx に「緯度」「経度」の列が見つかりません。1行目の見出しを確認してください。',
        empty: 'AED.xlsx に有効なデータ（施設名・緯度・経度）がありません。'
      };
      const known = e && messages[e.message];
      const isHttp = e && /^http/.test(String(e.message));
      setStatus(known || (isHttp ? messages.fetch : '予期しないエラーが発生しました: ' + (e && e.message ? e.message : e) + '（ブラウザのコンソールに詳細があります）'), 'error');
      console.error(e);
    }
  }

  init();
})();
