(function () {
  "use strict";

  /* ---------------------------------------------------------------
     Estado global
     --------------------------------------------------------------- */
  let PRODUCTS = [];        // lo que se VE en el catálogo
  let ALL_PRODUCTS = [];    // todos los productos (incluye agotados)
  let siteSettings = null;
  let currentModalProduct = null;
  let modalQtyValue = 1;
  let modalMinQty = 1;
  const WHOLESALE_MIN_BASE = 12;                       // mínimo normal de perfumes sueltos
  let WHOLESALE_MIN_TOTAL = WHOLESALE_MIN_BASE;       // mínimo vigente (baja en la promo de Black Friday, desde Ajustes)

  const state = {
    query: "",
    category: "Todas",
    brand: "",
    sort: "relevance",
  };

  function isEffectivelyAvailable(p) {
    if (!p.avail) return false;
    if (p.stock !== null && p.stock !== undefined && p.stock !== "" && Number(p.stock) <= 0) return false;
    return true;
  }

  function normalize(str) {
    return (str || "").toString().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
  }

  function money(n) {
    return "$" + Number(n || 0).toFixed(2);
  }

  /* ---------------------------------------------------------------
     Elementos del DOM
     --------------------------------------------------------------- */
  const el = {
    searchInput: document.getElementById("searchInput"),
    searchClear: document.getElementById("searchClear"),
    cartBtn: document.getElementById("cartBtn"),
    cartBadge: document.getElementById("cartBadge"),

    marqueeTrack: document.getElementById("marqueeTrack"),

    bannerCarousel: document.getElementById("bannerCarousel"),
    bannerTrack: document.getElementById("bannerTrack"),
    bannerPrev: document.getElementById("bannerPrev"),
    bannerNext: document.getElementById("bannerNext"),
    bannerDots: document.getElementById("bannerDots"),

    eyebrowText: document.getElementById("eyebrowText") || document.createElement("p"),
    heroTitle: document.getElementById("heroTitle") || document.createElement("h1"),
    heroSubtitle: document.getElementById("heroSubtitle") || document.createElement("p"),

    featuredSection: document.getElementById("featuredSection"),
    featuredScroll: document.getElementById("featuredScroll"),

    categoryChips: document.getElementById("categoryChips"),
    brandSelect: document.getElementById("brandSelect"),
    sortSelect: document.getElementById("sortSelect"),
    resultsCount: document.getElementById("resultsCount"),
    productGrid: document.getElementById("productGrid"),
    emptyState: document.getElementById("emptyState"),

    modalOverlay: document.getElementById("modalOverlay"),
    modalClose: document.getElementById("modalClose"),
    modalImage: document.getElementById("modalImage"),
    modalStamp: document.getElementById("modalStamp"),
    modalBrand: document.getElementById("modalBrand"),
    modalName: document.getElementById("modalName"),
    modalRef: document.getElementById("modalRef"),
    modalPrice: document.getElementById("modalPrice"),
    modalPriceOld: document.getElementById("modalPriceOld"),
    modalQty: document.getElementById("modalQty"),
    modalMinQtyNote: document.getElementById("modalMinQtyNote"),
    modalDescription: document.getElementById("modalDescription"),
    modalDescriptionText: document.getElementById("modalDescriptionText"),
    modalQtyMinus: document.getElementById("modalQtyMinus"),
    modalQtyPlus: document.getElementById("modalQtyPlus"),
    modalAddCart: document.getElementById("modalAddCart"),

    cartOverlay: document.getElementById("cartOverlay"),
    cartClose: document.getElementById("cartClose"),
    cartItems: document.getElementById("cartItems"),
    cartEmpty: document.getElementById("cartEmpty"),
    cartMinProgress: document.getElementById("cartMinProgress"),
    cartFooter: document.getElementById("cartFooter"),
    cartTotal: document.getElementById("cartTotal"),
    checkoutBtn: document.getElementById("checkoutBtn"),

    checkoutOverlay: document.getElementById("checkoutOverlay"),
    checkoutClose: document.getElementById("checkoutClose"),
    advisorStep: document.getElementById("advisorStep"),
    advisorPillWrap: document.getElementById("advisorPillWrap"),
    custCedulaNum: document.getElementById("custCedulaNum"),
    clientCedulaNum: document.getElementById("clientCedulaNum"),
    clientBtn: document.getElementById("clientBtn"),
    clientOverlay: document.getElementById("clientOverlay"),
    clientClose: document.getElementById("clientClose"),
    clientForm: document.getElementById("clientForm"),
    clientPhone: document.getElementById("clientPhone"),
    clientSubmit: document.getElementById("clientSubmit"),
    clientMsg: document.getElementById("clientMsg"),
    clientResults: document.getElementById("clientResults"),
    advisorConfirm: document.getElementById("advisorConfirm"),
    advisorConfirmName: document.getElementById("advisorConfirmName"),
    advisorConfirmYes: document.getElementById("advisorConfirmYes"),
    advisorConfirmOther: document.getElementById("advisorConfirmOther"),
    advisorAsk: document.getElementById("advisorAsk"),
    veOverlay: document.getElementById("veOverlay"),
    veAccept: document.getElementById("veAccept"),
    custHideName: document.getElementById("custHideName"),
    advisorYesBtn: document.getElementById("advisorYesBtn"),
    advisorNoBtn: document.getElementById("advisorNoBtn"),
    advisorList: document.getElementById("advisorList"),
    advisorChosenTag: document.getElementById("advisorChosenTag"),
    checkoutForm: document.getElementById("checkoutForm"),
    custName: document.getElementById("custName"),
    custPhone: document.getElementById("custPhone"),
    custCity: document.getElementById("custCity"),
    custEmail: document.getElementById("custEmail"),
    custPayment: document.getElementById("custPayment"),
    paymentDetailsBox: document.getElementById("paymentDetailsBox"),
    payRefWrap: document.getElementById("payRefWrap"),
    payProofWrap: document.getElementById("payProofWrap"),
    custPayProof: document.getElementById("custPayProof"),
    custPayRef: document.getElementById("custPayRef"),
    payLaterNote: document.getElementById("payLaterNote"),
    payLaterOverlay: document.getElementById("payLaterOverlay"),
    payLaterNow: document.getElementById("payLaterNow"),
    payLaterOk: document.getElementById("payLaterOk"),
    custDelivery: document.getElementById("custDelivery"),
    addressField: document.getElementById("addressField"),
    custAddress: document.getElementById("custAddress"),
    submitOrderBtn: document.getElementById("submitOrderBtn"),
    checkoutError: document.getElementById("checkoutError"),
    checkoutSuccess: document.getElementById("checkoutSuccess"),
    successLead: document.getElementById("successLead"),
    trustPay: document.getElementById("trustPay"),
    trustMin: document.getElementById("trustMin"),
    trustChat: document.getElementById("trustChat"),
    trustChatChip: document.getElementById("trustChatChip"),
    successHours: document.getElementById("successHours"),
    successSchedule: document.getElementById("successSchedule"),
    closeSuccessBtn: document.getElementById("closeSuccessBtn"),
  };

  /* ---------------------------------------------------------------
     Carrito (localStorage)
     --------------------------------------------------------------- */
  const CART_KEY = "mpv_cart_v1";

  function loadCart() {
    try { return JSON.parse(localStorage.getItem(CART_KEY)) || {}; } catch (e) { return {}; }
  }
  function saveCart(cart) {
    try { localStorage.setItem(CART_KEY, JSON.stringify(cart)); } catch (e) {}
  }
  function cartKey(id) { return String(id); }
  function parseCartKey(key) { return { id: key }; }

  function addToCart(id, qty) {
    const cart = loadCart();
    const key = cartKey(id);
    cart[key] = (cart[key] || 0) + qty;
    saveCart(cart);
    updateCartBadge();
  }

  function setCartQty(id, qty) {
    const cart = loadCart();
    const key = cartKey(id);
    if (qty <= 0) delete cart[key];
    else cart[key] = qty;
    saveCart(cart);
    updateCartBadge();
    renderCartPanel();
  }

  function updateCartBadge() {
    const cart = loadCart();
    const count = Object.values(cart).reduce((a, b) => a + b, 0) + packsQty();
    el.cartBadge.hidden = count === 0;
    el.cartBadge.textContent = count;
  }

  function cartTotal() {
    const cart = loadCart();
    return Object.entries(cart).reduce((sum, [key, qty]) => {
      const { id } = parseCartKey(key);
      const p = PRODUCTS.find(pp => String(pp.id) === String(id));
      if (!p) return sum;
      const price = p.offer || p.mayor || 0;
      return sum + qty * price;
    }, 0) + packsTotal();
  }

  /* ---------------------------------------------------------------
     PACKS DETAL DE 3: el cliente elige 3 perfumes (o toma un pack sugerido) y paga
     cada uno a su precio mayor + el % de Ajustes (20 por defecto). Sin mínimo.
     Se guardan aparte del carrito (mpv_packs_v1). La base de datos recalcula el precio.
     --------------------------------------------------------------- */
  const PACKS_KEY = "mpv_packs_v1";
  function loadPacks() { try { const a = JSON.parse(localStorage.getItem(PACKS_KEY)); return Array.isArray(a) ? a.filter(x => x && Array.isArray(x.ids) && x.ids.length === 3 && x.qty > 0) : []; } catch (e) { return []; } }
  function savePacks(a) { try { localStorage.setItem(PACKS_KEY, JSON.stringify(a || [])); } catch (e) {} }
  function packsOn() { return !!(siteSettings && siteSettings.pack3_enabled === true) && !!packProduct(); }
  function packProduct() { return ALL_PRODUCTS.find(p => p.special === "pack3") || null; }
  function packMarkup() { const n = Number(siteSettings && siteSettings.pack3_markup); return n >= 0 ? n : 20; }
  function pBase(p) { return Number(p && p.offer) > 0 ? Number(p.offer) : Number(p && p.mayor) || 0; }
  function packUnitPrice(p) { return Math.round(pBase(p) * (1 + packMarkup() / 100) * 100) / 100; }
  function packItems(pk) { return pk.ids.map(id => findAnyProduct(id)); }
  function packPrice(pk) { return Math.round(packItems(pk).reduce((s, p) => s + (p ? packUnitPrice(p) : 0), 0) * 100) / 100; }
  function packsTotal() { return loadPacks().reduce((s, pk) => s + packPrice(pk) * pk.qty, 0); }
  function packsQty() { return loadPacks().reduce((s, pk) => s + pk.qty, 0); }
  function packIsOut(pk) { return packItems(pk).some(p => !p || !isEffectivelyAvailable(p)); }
  function packsOutCount() { return loadPacks().filter(packIsOut).length; }
  function addPack(ids) {
    const key = ids.map(String).sort().join("-");
    const a = loadPacks(), ex = a.find(pk => pk.ids.map(String).sort().join("-") === key);
    if (ex) ex.qty += 1; else a.push({ ids: ids.map(String), qty: 1 });
    savePacks(a); updateCartBadge();
  }
  function packsCartHtml() {
    return loadPacks().map((pk, i) => {
      const ps = packItems(pk), out = packIsOut(pk);
      return `
        <div class="cart-line pack-line${out ? " is-out" : ""}">
          <div class="pack-thumbs">${ps.map(p => `<img src="${p ? (p.image || "") : ""}" alt="">`).join("")}</div>
          <div style="flex:1">
            <p class="cart-line-name">🎁 Pack detal de 3</p>
            <p class="pack-names">${ps.map(p => p ? esc(p.name) : "(ya no existe)").join(" · ")}</p>
            <p class="cart-line-price">${money(packPrice(pk))} × ${pk.qty}</p>
            ${out ? `<p class="cart-out-msg">⚠ Un perfume de este pack se agotó. Quita el pack y arma otro.</p>` : ""}
          </div>
          <div class="qty-stepper">
            <button type="button" data-pack-minus="${i}">−</button>
            <span>${pk.qty}</span>
            <button type="button" data-pack-plus="${i}"${out ? " disabled" : ""}>+</button>
          </div>
        </div>`;
    }).join("");
  }

  /* ---------------------------------------------------------------
     CÓDIGOS DE DESCUENTO (con vencimiento). La base de datos los vuelve a revisar al guardar el pedido.
     --------------------------------------------------------------- */
  let appliedCoupon = null;                     // { code, type: "percent"|"fixed", value }
  function couponDiscount(subtotal) {
    if (!appliedCoupon) return 0;
    const raw = appliedCoupon.type === "percent" ? subtotal * Math.min(appliedCoupon.value, 100) / 100 : appliedCoupon.value;
    return Math.round(Math.min(raw, subtotal) * 100) / 100;
  }
  function cartFinalTotal() { const s = cartTotal(); return Math.max(0, Math.round((s - couponDiscount(s)) * 100) / 100); }
  const COUPON_MSGS = {
    no_existe: "Ese código no existe. Revisa que esté bien escrito.",
    inactivo: "Ese código ya no está activo.",
    aun_no: "Ese código todavía no está vigente.",
    vencido: "Este código venció.",
    black_friday: "Los códigos no se pueden usar mientras está activa la promoción de mínimo reducido.",
    usado: "Ya usaste este código con esta cédula. Es de un solo uso por cliente.",
    sin_cedula: "Escribe primero tu cédula para usar el código."
  };
  let couponUI = null;
  function couponEnsureUI() {
    if (couponUI) return couponUI;
    const st = document.createElement("style");
    st.textContent = `
      .coupon-box{ border:1.5px dashed #C9A54A; background:#FFFBEF; border-radius:12px; padding:12px 14px; margin:6px 0 14px; }
      .coupon-box .coupon-label{ display:block; font-size:13px; font-weight:700; margin-bottom:8px; color:#3B3123; }
      .coupon-row{ display:flex; gap:8px; }
      .coupon-row input{ flex:1; min-width:0; text-transform:uppercase; letter-spacing:.04em; }
      .coupon-row button{ border:0; border-radius:10px; padding:0 16px; font-weight:800; cursor:pointer; background:#141008; color:#F2CF6B; white-space:nowrap; }
      .coupon-row button.quitar{ background:#fff; color:#7A1F1F; border:1.5px solid #E5B7B7; }
      .coupon-msg{ margin:8px 0 0; font-size:13px; line-height:1.4; }
      .coupon-msg.ok{ color:#1D6B3A; font-weight:700; } .coupon-msg.err{ color:#9B1C1C; }
    `;
    document.head.appendChild(st);
    const box = document.createElement("div");
    box.className = "coupon-box"; box.id = "couponBox";
    box.innerHTML = `<span class="coupon-label">🏷 ¿Tienes un código de descuento?</span>
      <div class="coupon-row"><input type="text" id="couponInput" placeholder="Ej: CYBER10" autocomplete="off" maxlength="30"><button type="button" id="couponApply">Aplicar</button></div>
      <p class="coupon-msg" id="couponMsg" hidden></p>`;
    const anchor = el.custCedulaNum.closest("label");
    anchor.parentNode.insertBefore(box, anchor.nextSibling);
    couponUI = { box, input: box.querySelector("#couponInput"), btn: box.querySelector("#couponApply"), msg: box.querySelector("#couponMsg") };
    couponUI.btn.addEventListener("click", () => { if (appliedCoupon) couponClear(); else couponApply(); });
    couponUI.input.addEventListener("keydown", e => { if (e.key === "Enter") { e.preventDefault(); if (!appliedCoupon) couponApply(); } });
    el.custCedulaNum.addEventListener("input", () => { if (appliedCoupon) { couponClear(); couponShow("La cédula cambió: vuelve a aplicar el código.", false); } });
    return couponUI;
  }
  function couponShow(text, ok) { const u = couponEnsureUI(); u.msg.textContent = text; u.msg.className = "coupon-msg " + (ok ? "ok" : "err"); u.msg.hidden = !text; }
  function couponPaint() {
    const u = couponEnsureUI();
    u.input.disabled = !!appliedCoupon;
    u.btn.textContent = appliedCoupon ? "Quitar" : "Aplicar";
    u.btn.classList.toggle("quitar", !!appliedCoupon);
    if (appliedCoupon) {
      const s = cartTotal(), d = couponDiscount(s);
      couponShow(`✓ Código ${appliedCoupon.code} aplicado${appliedCoupon.type === "percent" ? ` (${appliedCoupon.value}%)` : ""}: −${money(d)} · Total: ${money(Math.max(0, s - d))}`, true);
    }
    try { updatePaymentDetailsBox(); } catch (e) {}
  }
  function couponClear() { appliedCoupon = null; const u = couponEnsureUI(); u.msg.hidden = true; couponPaint(); }
  function couponReset() {
    const u = couponEnsureUI();
    appliedCoupon = null; u.input.value = ""; u.msg.hidden = true;
    u.box.hidden = typeof bfInfo === "function" && !!bfInfo(siteSettings);      // en Black Friday no se ofrecen códigos
    couponPaint();
  }
  async function couponApply() {
    const u = couponEnsureUI();
    const code = u.input.value.trim().toUpperCase();
    if (!code) { couponShow("Escribe el código.", false); return; }
    const ced = soloNumeros(el.custCedulaNum.value);
    if (!validarCedula(el.custCedulaNum.value).ok) { couponShow(COUPON_MSGS.sin_cedula, false); el.custCedulaNum.focus(); return; }
    if (!SUPABASE_READY) { couponShow("Los códigos no están disponibles en este momento.", false); return; }
    u.btn.disabled = true; u.btn.textContent = "…";
    try {
      const { data, error } = await supabaseClient.rpc("coupon_check", { p_code: code, p_cedula: ced });
      const r = Array.isArray(data) ? data[0] : data;
      if (error || !r) { couponShow("No se pudo revisar el código. Intenta de nuevo.", false); return; }
      if (!r.ok) { appliedCoupon = null; couponShow(COUPON_MSGS[r.reason] || COUPON_MSGS.no_existe, false); return; }
      appliedCoupon = { code: r.code, type: r.discount_type, value: Number(r.discount_value) || 0 };
    } finally { u.btn.disabled = false; couponPaint(); }
  }

  function pooledQty() {
    const cart = loadCart();
    return Object.entries(cart).reduce((sum, [key, qty]) => {
      const { id } = parseCartKey(key);
      const p = PRODUCTS.find(pp => String(pp.id) === String(id));
      if (!p) return sum;
      const counts = (p.min_qty || 12) > 1; // las cajas (min_qty=1) no cuentan para el mínimo
      return counts ? sum + qty : sum;
    }, 0);
  }

  /* ¿El pedido ya cumple el mínimo? Perfumes sueltos: 12 en total (de cualquier referencia). Las cajas van por unidad, sin mínimo.
     Solo cuando se cumple se puede continuar y se muestran los datos de pago. */
  function minimoFaltante() {
    const pooled = pooledQty();
    return pooled > 0 && pooled < WHOLESALE_MIN_TOTAL ? WHOLESALE_MIN_TOTAL - pooled : 0;
  }
  function cumpleMinimo() { return (Object.keys(loadCart()).length > 0 || loadPacks().length > 0) && minimoFaltante() === 0; }

  // Busca el producto aunque ya no se vea en el catálogo (porque se agotó)
  function findAnyProduct(id) {
    return PRODUCTS.find(pp => String(pp.id) === String(id)) || ALL_PRODUCTS.find(pp => String(pp.id) === String(id)) || null;
  }
  /* Cajas fijas (por unidad): si un perfume de su contenido se agotó, el cliente lo cambia por otro.
     El cambio se guarda aparte (mpv_boxsubs_v1) y viaja en la nota del pedido. */
  const SUBS_KEY = "mpv_boxsubs_v1";
  function loadSubs() { try { return JSON.parse(localStorage.getItem(SUBS_KEY)) || {}; } catch (e) { return {}; } }
  function saveSubs(x) { try { localStorage.setItem(SUBS_KEY, JSON.stringify(x)); } catch (e) {} }
  const isBoxProduct = p => !!p && p.category === "Cajas / Combos";
  function boxContents(box) {
    const out = [];
    String(box.note || "").split(/\r?\n/).forEach(line => {
      const m = line.match(/^\s*[•\-*]\s*(\d+)\s*[×xX]\s*(.+?)\s*$/); if (!m) return;
      const name = m[2].replace(/\s*\((?:sabores?\s+)?a\s+elecci[oó]n\)\s*$/i, "");
      const p = ALL_PRODUCTS.find(pp => pp.category !== "Cajas / Combos" && normalize(pp.name) === normalize(name));
      if (p) out.push({ qty: Number(m[1]) || 0, p });
    });
    return out;
  }
  // Perfumes agotados dentro de una caja, con su reemplazo si ya lo eligió
  function boxStatus(box) {
    const subs = loadSubs()[box.id] || {}, res = [];
    boxContents(box).forEach(c => {
      if (isEffectivelyAvailable(c.p)) return;
      const to = subs[c.p.id] ? findAnyProduct(subs[c.p.id]) : null;
      res.push({ from: c.p, to: to && isEffectivelyAvailable(to) ? to : null });
    });
    return res;
  }
  function boxSubsNote(cart) {
    const subs = loadSubs(), lines = [];
    Object.keys(cart).forEach(id => {
      const b = findAnyProduct(id); if (!isBoxProduct(b)) return;
      boxStatus(b).forEach(st => { if (st.to) lines.push(`🔁 CAJA «${b.name}»: «${st.from.name}» → «${st.to.name}» (${cart[id]} ${cart[id] === 1 ? "caja" : "cajas"})`); });
    });
    return lines.join("\n");
  }
  function cartOutIds() {
    return Object.keys(loadCart()).filter(id => {
      const p = findAnyProduct(id); if (!p) return false;
      if (!isEffectivelyAvailable(p)) return true;
      return isBoxProduct(p) && boxStatus(p).some(st => !st.to);
    });
  }
  function renderCartPanel() {
    { const c0 = loadCart(); let dirty = false; Object.keys(c0).forEach(id => { if (ALL_PRODUCTS.length && !findAnyProduct(id)) { delete c0[id]; dirty = true; } }); if (dirty) { saveCart(c0); updateCartBadge(); } }   // productos que ya no existen
    const cart = loadCart();
    const entries = Object.entries(cart);
    if (!entries.length && !loadPacks().length) {
      el.cartItems.innerHTML = "";
      el.cartEmpty.hidden = false;
      el.cartFooter.hidden = true;
      el.cartMinProgress.hidden = true;
      return;
    }
    el.cartEmpty.hidden = true;
    el.cartFooter.hidden = false;

    el.cartItems.innerHTML = packsCartHtml() + entries.map(([key, qty]) => {
      const { id } = parseCartKey(key);
      const p = findAnyProduct(id);
      if (!p) return "";
      const out = !isEffectivelyAvailable(p);
      const price = p.offer || p.mayor || 0;
      return `
        <div class="cart-line${out ? " is-out" : ""}">
          <img src="${p.image || ''}" alt="${esc(p.name)}">
          <div style="flex:1">
            <p class="cart-line-name">${esc(p.name)}</p>
            <p class="cart-line-price">${money(price)} × ${qty}</p>
            ${out ? (isBoxProduct(p) ? `<p class="cart-out-msg">⚠ Esta caja ya no está disponible. Quítala del carrito.</p>` : `<p class="cart-out-msg">⚠ Este perfume se agotó. <button type="button" class="cart-swap-btn" data-cart-swap="${esc(id)}">🔄 Cambiar por otro</button></p>`) : ""}
            ${!out && isBoxProduct(p) ? boxStatus(p).map(st => st.to ? `<p class="cart-sub-ok">✓ ${esc(st.from.name)} → <strong>${esc(st.to.name)}</strong> <button type="button" class="cart-swap-btn alt" data-cart-boxswap="${esc(id)}|${esc(st.from.id)}">cambiar</button></p>` : `<p class="cart-out-msg">⚠ En esta caja se agotó <strong>${esc(st.from.name)}</strong>. <button type="button" class="cart-swap-btn" data-cart-boxswap="${esc(id)}|${esc(st.from.id)}">🔄 Cambiar por otro</button></p>`).join("") : ""}
          </div>
          <div class="qty-stepper">
            <button type="button" data-cart-minus="${id}">−</button>
            <span>${qty}</span>
            <button type="button" data-cart-plus="${id}">+</button>
          </div>
        </div>
      `;
    }).join("");

    // Regla: las CAJAS se venden por unidad (sin mínimo). El mínimo de 12 aplica solo a los
    // perfumes sueltos: si hay al menos uno, deben sumar 12 (de cualquier referencia).
    const pooled = pooledQty();
    el.cartMinProgress.hidden = false;
    if (pooled === 0) {
      el.cartMinProgress.className = "cart-min-progress ok";
      el.cartMinProgress.textContent = loadPacks().length && !Object.keys(cart).length ? "✓ Los packs de 3 son al detal: no hay mínimo" : "✓ Las cajas y los packs se venden por unidad: no hay mínimo";
    } else if (pooled >= WHOLESALE_MIN_TOTAL) {
      el.cartMinProgress.className = "cart-min-progress ok";
      el.cartMinProgress.textContent = `✓ Mínimo completo (${pooled} perfumes)`;
    } else {
      el.cartMinProgress.className = "cart-min-progress";
      el.cartMinProgress.textContent = `Llevas ${pooled} de ${WHOLESALE_MIN_TOTAL} perfumes mínimos — agrega ${WHOLESALE_MIN_TOTAL - pooled} más (puedes combinar perfumes distintos; las cajas no cuentan). Los datos de pago se muestran cuando completes el mínimo.`;
    }

    el.cartTotal.textContent = money(cartTotal());
    const outN = cartOutIds().length + packsOutCount();
    const faltan = minimoFaltante();                                   // sin el mínimo no se puede continuar ni se ven los datos de pago
    el.checkoutBtn.disabled = faltan > 0 || outN > 0;
    if (outN > 0) el.checkoutBtn.textContent = "Cambia o quita los agotados para continuar";
    else el.checkoutBtn.textContent = faltan > 0 ? `Agrega ${faltan} ${faltan === 1 ? "perfume más" : "perfumes más"} para continuar` : "Continuar pedido";
  }

  el.cartItems.addEventListener("click", e => {
    const pm = e.target.closest("[data-pack-minus]"), pp = e.target.closest("[data-pack-plus]");
    if (pm || pp) {
      const a = loadPacks(), i = parseInt((pm || pp).dataset[pm ? "packMinus" : "packPlus"], 10);
      if (a[i]) { a[i].qty += pm ? -1 : 1; if (a[i].qty <= 0) a.splice(i, 1); savePacks(a); updateCartBadge(); renderCartPanel(); }
      return;
    }
    const minusId = e.target.closest("[data-cart-minus]")?.dataset.cartMinus;
    const plusId = e.target.closest("[data-cart-plus]")?.dataset.cartPlus;
    const cart = loadCart();
    if (minusId) setCartQty(minusId, (cart[cartKey(minusId)] || 0) - 1);
    if (plusId) setCartQty(plusId, (cart[cartKey(plusId)] || 0) + 1);
  });

  function openCart() {
    renderCartPanel();
    el.cartOverlay.hidden = false;
    document.body.style.overflow = "hidden";
  }
  function closeCart() {
    el.cartOverlay.hidden = true;
    document.body.style.overflow = "";
  }
  el.cartBtn.addEventListener("click", openCart);
  el.cartClose.addEventListener("click", closeCart);
  el.cartOverlay.addEventListener("click", e => { if (e.target === el.cartOverlay) closeCart(); });

  /* ---------------------------------------------------------------
     ARMA TU PROPIA CAJA: el cliente elige presupuesto y preferencia, y se le arma
     con los perfumes DISPONIBLES. Entra al carrito como perfumes sueltos (uno por uno),
     así el pedido y el Excel de PosGold los muestran todos con su código.
     --------------------------------------------------------------- */
  const BOX_BUDGETS = [
    { id: "50", label: "$50 – $55", min: 50, max: 55, hint: "Caja básica de 12 perfumes" },
    { id: "60", label: "$60 – $70", min: 60, max: 70, hint: "12 perfumes, con más variedad" },
    { id: "100", label: "Más de $100", min: 100, max: 130, hint: "Caja grande, más de 12 perfumes" },
  ];
  const BOX_PREFS = [
    { id: "hombre", label: "Más perfumes de hombre", w: { H: .65, M: .25, U: .10 } },
    { id: "mujer", label: "Más perfumes de mujer", w: { H: .25, M: .65, U: .10 } },
    { id: "unisex", label: "Unisex", w: { H: .20, M: .20, U: .60 } },
    { id: "mixto", label: "Mixto (de todo un poco)", w: { H: .40, M: .40, U: .20 } },
  ];
  const BOX_KEY = "mpv_custombox_v1";
  const boxPrice = p => Number(p.offer) > 0 ? Number(p.offer) : Number(p.mayor) || 0;
  const boxGroup = p => p.category === "Perfumes Masculinos" ? "H" : p.category === "Perfumes Femeninos" ? "M" : p.category === "Unisex" ? "U" : null;
  const round2 = n => Math.round(n * 100) / 100;

  // Devuelve [{p, qty}] o null. `rnd` permite pruebas con semilla.
  function buildCustomBox(pool, budget, pref, rnd) {
    rnd = rnd || Math.random;
    const items = pool.filter(p => boxGroup(p) && boxPrice(p) > 0 && isEffectivelyAvailable(p) && (p.min_qty || 12) > 1);
    if (items.length < 12) return null;
    const avg = items.reduce((s, p) => s + boxPrice(p), 0) / items.length;
    const minP = Math.min(...items.map(boxPrice));
    const mid = (budget.min + budget.max) / 2;
    const cap = p => { const s = Number(p.stock); return p.stock === null || p.stock === undefined || p.stock === "" || isNaN(s) ? 99 : Math.max(0, Math.floor(s)); };
    let best = null;
    for (let attempt = 0; attempt < 700; attempt++) {
      const N = Math.max(12, Math.round(mid / avg) + (attempt % 3 === 2 ? 1 : 0));
      const used = new Map(); let total = 0, count = 0, ok = true;
      const per = { H: 0, M: 0, U: 0 };
      while (count < N) {
        const left = N - count;
        const target = (mid - total) / left;
        // grupo con más "déficit" frente a la preferencia (con algo de azar)
        const groups = ["H", "M", "U"].map(g => ({ g, s: pref.w[g] - per[g] / Math.max(1, count + 1) + rnd() * 0.15 })).sort((a, b) => b.s - a.s);
        let pick = null;
        for (const { g } of groups) {
          const cands = items.filter(p => boxGroup(p) === g && (used.get(p.id) || 0) < Math.min(cap(p), (used.get(p.id) || 0) === 0 ? 1 : 2) && total + boxPrice(p) + (left - 1) * minP <= budget.max + 1e-9 && (used.get(p.id) || 0) === 0);
          if (!cands.length) continue;
          const w = cands.map(p => Math.exp(-Math.abs(boxPrice(p) - target) / 1.2) + 0.02);
          let r = rnd() * w.reduce((a, b) => a + b, 0), k = 0;
          while (k < w.length - 1 && (r -= w[k]) > 0) k++;
          pick = cands[k]; break;
        }
        if (!pick) { ok = false; break; }
        used.set(pick.id, 1); total += boxPrice(pick); count++; per[boxGroup(pick)]++;
      }
      if (!ok) continue;
      total = round2(total);
      if (total >= budget.min - 1e-9 && total <= budget.max + 1e-9 && count >= 12) {
        const chosen = items.filter(p => used.has(p.id)).map(p => ({ p, qty: 1 }));
        // preferencia: puntúa qué tan cerca quedó de los porcentajes pedidos
        const sc = ["H", "M", "U"].reduce((s, g) => s + Math.abs(pref.w[g] - per[g] / count), 0);
        if (!best || sc < best.sc) best = { sc, chosen, total };
        if (sc < 0.25) break;
      }
    }
    return best ? { lines: best.chosen, total: best.total } : null;
  }


  /* ---------------------------------------------------------------
     Lista para CAMBIAR un perfume por otro disponible (carrito y caja personalizada)
     --------------------------------------------------------------- */
  const pick = { ov: null, from: null, exclude: new Set(), onPick: null };
  function openPicker(fromProduct, exclude, onPick) {
    pick.from = fromProduct; pick.exclude = new Set((exclude || []).map(String)); pick.onPick = onPick;
    if (!pick.ov) {
      pick.ov = document.createElement("div");
      pick.ov.className = "cart-overlay box-overlay pick-overlay"; pick.ov.hidden = true;
      pick.ov.innerHTML = `<div class="box-modal" role="dialog" aria-modal="true"><button type="button" class="box-close" data-pick-close aria-label="Cerrar">×</button><h3>🔄 Elige otro perfume</h3><p class="box-note" id="pickFrom"></p><input type="search" id="pickSearch" class="pick-search" placeholder="Buscar por nombre o referencia…" autocomplete="off"><div class="box-list" id="pickList"></div></div>`;
      document.body.appendChild(pick.ov);
      pick.ov.addEventListener("click", e => {
        if (e.target === pick.ov || e.target.closest("[data-pick-close]")) { pick.ov.hidden = true; return; }
        const b = e.target.closest("[data-pick-id]");
        if (b) { const p = ALL_PRODUCTS.find(x => String(x.id) === b.dataset.pickId); pick.ov.hidden = true; if (p && pick.onPick) pick.onPick(p); }
      });
      pick.ov.addEventListener("input", e => { if (e.target.id === "pickSearch") paintPicker(); });
    }
    document.getElementById("pickFrom").innerHTML = `Vas a cambiar: <strong>${esc(fromProduct.name)}</strong>. Solo salen perfumes disponibles.`;
    document.getElementById("pickSearch").value = "";
    paintPicker();
    pick.ov.hidden = false;
  }
  function paintPicker() {
    const q = normalize(document.getElementById("pickSearch").value);
    const f = pick.from, fp = Number(f.offer) > 0 ? Number(f.offer) : Number(f.mayor) || 0;
    const pr = p => Number(p.offer) > 0 ? Number(p.offer) : Number(p.mayor) || 0;
    const list = PRODUCTS.filter(p => p.category !== "Cajas / Combos" && isEffectivelyAvailable(p) && String(p.id) !== String(f.id) && !pick.exclude.has(String(p.id)) && (p.min_qty || 12) > 1
      && (!q || normalize(p.name).includes(q) || normalize(p.ref).includes(q)))
      .sort((a, b) => ((b.category === f.category) - (a.category === f.category)) || Math.abs(pr(a) - fp) - Math.abs(pr(b) - fp) || a.name.localeCompare(b.name, "es"))
      .slice(0, 80);
    document.getElementById("pickList").innerHTML = list.length
      ? list.map(p => `<button type="button" class="pick-opt" data-pick-id="${esc(p.id)}"><img src="${esc(p.image || "")}" alt="" loading="lazy"><span class="nm">${esc(p.name)}</span><span class="pr">${money(pr(p))}</span></button>`).join("")
      : `<p class="box-note" style="padding:12px">No hay perfumes disponibles con esa búsqueda.</p>`;
  }
  // Carrito: cambiar un perfume agotado por otro (se conserva la cantidad)
  el.cartItems.addEventListener("click", e => {
    const id = e.target.closest("[data-cart-swap]")?.dataset.cartSwap;
    if (!id) return;
    const from = findAnyProduct(id); if (!from) return;
    openPicker(from, Object.keys(loadCart()), np => {
      const cart = loadCart(), qty = cart[cartKey(id)] || 1;
      delete cart[cartKey(id)];
      cart[cartKey(np.id)] = (cart[cartKey(np.id)] || 0) + qty;
      saveCart(cart);
      try { const m = JSON.parse(localStorage.getItem(BOX_KEY) || "null"); if (m && Array.isArray(m.ids)) { m.ids = m.ids.map(x => String(x) === String(id) ? String(np.id) : x); localStorage.setItem(BOX_KEY, JSON.stringify(m)); } } catch (e) {}
      updateCartBadge(); renderCartPanel();
    });
  });

  // Caja por unidad: cambiar un perfume agotado de su contenido
  el.cartItems.addEventListener("click", e => {
    const v = e.target.closest("[data-cart-boxswap]")?.dataset.cartBoxswap;
    if (!v) return;
    const [boxId, fromId] = v.split("|");
    const box = findAnyProduct(boxId), from = findAnyProduct(fromId); if (!box || !from) return;
    const subs = loadSubs(), mine = subs[box.id] || {};
    openPicker(from, [...boxContents(box).map(c => c.p.id), ...Object.values(mine)], np => {
      const all = loadSubs(); all[box.id] = Object.assign({}, all[box.id] || {}, { [from.id]: np.id }); saveSubs(all);
      renderCartPanel();
    });
  });

  const boxUI = { step: 1, budget: null, pref: null, result: null };
  const boxEl = { ov: document.getElementById("boxOverlay"), body: document.getElementById("boxBody"), steps: document.getElementById("boxSteps") };

  function boxOpen() { boxUI.step = 1; boxUI.budget = boxUI.pref = boxUI.result = null; boxRender(); boxEl.ov.hidden = false; document.body.style.overflow = "hidden"; }
  function boxClose() { boxEl.ov.hidden = true; document.body.style.overflow = ""; }

  function boxRender() {
    boxEl.steps.innerHTML = [1, 2, 3].map(n => `<i class="${n <= boxUI.step ? "on" : ""}"></i>`).join("");
    if (boxUI.step === 1) {
      boxEl.body.innerHTML = `<p class="box-q">1. ¿Cuál es tu presupuesto?</p><div class="box-opts">${BOX_BUDGETS.map(b => `<button type="button" class="box-opt" data-box-budget="${b.id}"><strong>${b.label}</strong><span>${b.hint}</span></button>`).join("")}</div>`;
    } else if (boxUI.step === 2) {
      boxEl.body.innerHTML = `<p class="box-q">2. ¿Qué tipo de perfumes prefieres?</p><div class="box-opts">${BOX_PREFS.map(b => `<button type="button" class="box-opt" data-box-pref="${b.id}"><strong>${b.label}</strong></button>`).join("")}</div><button type="button" class="box-back" data-box-back>← Cambiar presupuesto</button>`;
    } else {
      const r = boxUI.result;
      if (!r) {
        boxEl.body.innerHTML = `<p class="box-q">Por ahora no pudimos armar una caja con ese presupuesto y preferencia con lo que hay disponible.</p><p class="box-note">Prueba con otra preferencia (por ejemplo «Mixto») u otro presupuesto, o escríbenos por WhatsApp y una asesora te ayuda.</p><div class="box-actions"><button type="button" class="btn-primary" data-box-back>Probar otra opción</button></div>`;
      } else {
        const units = r.lines.reduce((s, l) => s + l.qty, 0);
        boxEl.body.innerHTML = `
          <div class="box-summary"><span>${units} perfumes · ${esc(boxUI.pref.label)}</span><b>${money(r.total)}</b></div>
          <ul class="box-list">${r.lines.map(l => `<li><img src="${esc(l.p.image || "")}" alt="" loading="lazy"><span class="nm">${esc(l.p.name)}${l.qty > 1 ? ` × ${l.qty}` : ""}</span><span class="pr">${money(boxPrice(l.p) * l.qty)}</span><button type="button" class="box-swap" data-box-swap="${r.lines.indexOf(l)}" title="Cambiar este perfume">🔄</button></li>`).join("")}</ul>
          <p class="box-note">Armada con lo disponible hoy, a precio al mayor. Se agregan al carrito como perfumes individuales; puedes cambiar cualquiera con el botón 🔄 antes de pedir. Si cambias perfumes, el total puede salirse un poco de tu presupuesto.</p>
          <div class="box-actions">
            <button type="button" class="btn-primary" data-box-add>Agregar esta caja al carrito</button>
            <button type="button" class="btn-secondary" data-box-again>🔄 Armar otra distinta</button>
          </div>
          <button type="button" class="box-back" data-box-back>← Cambiar presupuesto o preferencia</button>`;
      }
    }
  }

  function boxGenerate() { boxUI.result = buildCustomBox(PRODUCTS, boxUI.budget, boxUI.pref); boxUI.step = 3; boxRender(); }

  function boxAddToCart() {
    const r = boxUI.result; if (!r) return;
    r.lines.forEach(l => addToCart(l.p.id, l.qty));
    try {
      localStorage.setItem(BOX_KEY, JSON.stringify({ budget: boxUI.budget.label, pref: boxUI.pref.label, total: r.total, ids: r.lines.map(l => String(l.p.id)) }));
    } catch (e) {}
    boxClose();
    openCart();
  }

  // Texto para la nota del pedido (lo ven las asesoras en el admin)
  function boxOrderNote(cart) {
    try {
      const m = JSON.parse(localStorage.getItem(BOX_KEY) || "null");
      if (!m || !Array.isArray(m.ids)) return "";
      const inCart = m.ids.filter(id => cart[String(id)] > 0).length;
      if (!inCart) return "";
      return `🎁 CAJA PERSONALIZADA — presupuesto ${m.budget} · preferencia: ${m.pref} · ${inCart} de ${m.ids.length} perfumes de la caja siguen en el pedido (van desglosados uno por uno).`;
    } catch (e) { return ""; }
  }

  document.getElementById("boxCtaBtn")?.addEventListener("click", boxOpen);
  document.getElementById("boxClose")?.addEventListener("click", boxClose);
  boxEl.ov.addEventListener("click", e => {
    if (e.target === boxEl.ov) return boxClose();
    const b = e.target.closest("[data-box-budget]"), pf = e.target.closest("[data-box-pref]");
    if (b) { boxUI.budget = BOX_BUDGETS.find(x => x.id === b.dataset.boxBudget); boxUI.step = 2; boxRender(); }
    else if (pf) { boxUI.pref = BOX_PREFS.find(x => x.id === pf.dataset.boxPref); boxGenerate(); }
    else if (e.target.closest("[data-box-swap]")) {
      const i = parseInt(e.target.closest("[data-box-swap]").dataset.boxSwap, 10), r = boxUI.result;
      if (r && r.lines[i]) openPicker(r.lines[i].p, r.lines.map(l => l.p.id), np => { r.lines[i].p = np; r.total = round2(r.lines.reduce((s2, l) => s2 + boxPrice(l.p) * l.qty, 0)); boxRender(); });
    }
    else if (e.target.closest("[data-box-again]")) boxGenerate();
    else if (e.target.closest("[data-box-add]")) boxAddToCart();
    else if (e.target.closest("[data-box-back]")) { boxUI.step = boxUI.step === 3 ? 2 : 1; boxUI.result = null; boxRender(); }
  });
  document.addEventListener("keydown", e => { if (e.key === "Escape") { if (pick.ov && !pick.ov.hidden) pick.ov.hidden = true; else if (!boxEl.ov.hidden) boxClose(); } });
  // Link directo para redes/WhatsApp: tutienda.com/#armar-caja abre el armador
  window.addEventListener("load", () => { if (/armar-caja/i.test(location.hash)) setTimeout(boxOpen, 1200); });
  window.__mpvBox = { buildCustomBox, BOX_BUDGETS, BOX_PREFS, setProducts: p => { PRODUCTS = p; } };

  /* ---------------------------------------------------------------
     PACKS DETAL DE 3 — sección en la portada, packs sugeridos y armador
     --------------------------------------------------------------- */
  const packUI = { sec: null, ov: null, sel: [], q: "", cat: "Todas" };
  (function packStyles() {
    const st = document.createElement("style");
    st.textContent = `
      .pack-cta{ max-width:1280px; margin:18px auto 0; padding:22px 26px; border-radius:14px; background:linear-gradient(135deg,#FFF8EC,#F6E7CC); border:1px solid #E6CF9C; }
      .pack-cta-head{ display:flex; align-items:center; justify-content:space-between; gap:16px; flex-wrap:wrap; }
      .pack-cta-kicker{ display:inline-block; background:#141008; color:#F2CF6B; font-weight:800; font-size:11px; letter-spacing:.12em; padding:4px 10px; border-radius:999px; }
      .pack-cta h2{ margin:8px 0 4px; font-size:26px; }
      .pack-cta p.pack-sub{ margin:0; color:#5B4A30; font-size:14.5px; }
      .pack-sugs{ display:grid; grid-template-columns:repeat(auto-fit,minmax(240px,1fr)); gap:14px; margin-top:16px; }
      .pack-card{ background:#fff; border:1px solid #EADBB8; border-radius:12px; padding:12px; display:flex; flex-direction:column; gap:8px; }
      .pack-card h3{ margin:0; font-size:15px; }
      .pack-thumbs{ display:flex; gap:6px; } .pack-thumbs img{ width:33%; aspect-ratio:1/1; object-fit:cover; border-radius:8px; background:#f4efe6; }
      .pack-line .pack-thumbs{ width:84px; flex-shrink:0; gap:3px; } .pack-line .pack-thumbs img{ width:26px; height:40px; aspect-ratio:auto; border-radius:4px; }
      .pack-names{ font-size:12px; color:#6B5B42; margin:2px 0; line-height:1.35; }
      .pack-card .pack-price{ display:flex; align-items:baseline; justify-content:space-between; gap:8px; margin-top:auto; }
      .pack-card .pack-price b{ font-size:18px; }
      .pack-card button, .pack-cta .pack-open{ border:0; border-radius:10px; background:#141008; color:#F2CF6B; font-weight:800; padding:10px 14px; cursor:pointer; }
      .pack-ov{ position:fixed; inset:0; background:rgba(0,0,0,.55); z-index:400; display:flex; align-items:center; justify-content:center; padding:10px; }
      .pack-ov[hidden]{ display:none; }
      .pack-box{ background:#fff; width:100%; max-width:720px; max-height:94vh; display:flex; flex-direction:column; border-radius:14px; overflow:hidden; }
      .pack-box-head{ padding:16px 18px 10px; border-bottom:1px solid #eee; }
      .pack-box-head h3{ margin:0 0 4px; font-size:18px; } .pack-box-head p{ margin:0; font-size:13px; color:#666; }
      .pack-slots{ display:flex; gap:8px; margin:12px 0 8px; }
      .pack-slot{ flex:1; border:2px dashed #DCC48A; border-radius:10px; min-height:74px; display:flex; align-items:center; gap:8px; padding:6px; font-size:12px; background:#FFFBF2; cursor:pointer; text-align:left; }
      .pack-slot.full{ border-style:solid; background:#fff; } .pack-slot img{ width:40px; height:56px; object-fit:cover; border-radius:6px; }
      .pack-tools{ display:flex; gap:8px; flex-wrap:wrap; } .pack-tools input{ flex:1; min-width:160px; padding:9px 10px; border:1px solid #d6d3c8; border-radius:8px; font:inherit; }
      .pack-tools button{ border:1px solid #d6d3c8; background:#fff; border-radius:999px; padding:6px 12px; cursor:pointer; font-size:12.5px; } .pack-tools button.on{ background:#141008; color:#F2CF6B; border-color:#141008; }
      .pack-list{ overflow:auto; padding:10px 18px; display:grid; grid-template-columns:repeat(auto-fill,minmax(130px,1fr)); gap:10px; flex:1; }
      .pack-opt{ border:1px solid #eee; border-radius:10px; padding:6px; background:#fff; cursor:pointer; text-align:left; font:inherit; font-size:12px; display:flex; flex-direction:column; gap:4px; }
      .pack-opt img{ width:100%; aspect-ratio:1/1; object-fit:cover; border-radius:6px; background:#f4efe6; } .pack-opt:hover{ border-color:#C9A54A; }
      .pack-opt b{ color:#7A5A14; }
      .pack-box-foot{ padding:12px 18px; border-top:1px solid #eee; display:flex; gap:10px; align-items:center; justify-content:space-between; }
      .pack-box-foot .go{ border:0; border-radius:10px; background:#141008; color:#F2CF6B; font-weight:800; padding:12px 18px; cursor:pointer; } .pack-box-foot .go:disabled{ opacity:.4; cursor:not-allowed; }
      .pack-box-foot .cancel{ border:1px solid #d6d3c8; background:#fff; border-radius:10px; padding:11px 14px; cursor:pointer; }
      @media (max-width:640px){ .pack-cta{ margin:14px 10px 0; padding:16px; } .pack-cta h2{ font-size:21px; } .pack-slot{ font-size:11px; } .pack-slot img{ width:30px; height:44px; } }
    `;
    document.head.appendChild(st);
  })();
  const packPool = () => PRODUCTS.filter(p => p.category !== "Cajas / Combos" && !p.special && isEffectivelyAvailable(p) && pBase(p) > 0);
  function packSuggestions() {
    // Cambian solos cada día (hora de Venezuela) y salen de TODOS los perfumes disponibles.
    // Todos los clientes ven los mismos packs ese día; al día siguiente se arman otros.
    const pool = packPool();
    const day = new Date().toLocaleDateString("en-CA", { timeZone: "America/Caracas" });
    let seed = 0; for (const ch of day) seed = (seed * 31 + ch.charCodeAt(0)) >>> 0;
    const rnd = () => { seed = (seed + 0x6D2B79F5) >>> 0; let t = seed; t = Math.imul(t ^ (t >>> 15), t | 1); t ^= t + Math.imul(t ^ (t >>> 7), t | 61); return ((t ^ (t >>> 14)) >>> 0) / 4294967296; };
    const shuffle = list => { const a = list.slice().sort((x, y) => String(x.id).localeCompare(String(y.id))); for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(rnd() * (i + 1)); [a[i], a[j]] = [a[j], a[i]]; } return a; };
    const used = new Set();
    const take = (list, n) => { const out = []; for (const p of list) { if (out.length === n) break; if (!used.has(String(p.id))) { used.add(String(p.id)); out.push(p); } } return out; };
    const dama = shuffle(pool.filter(p => p.category === "Perfumes Femeninos"));
    const cab = shuffle(pool.filter(p => p.category === "Perfumes Masculinos"));
    const uni = shuffle(pool.filter(p => p.category === "Unisex"));
    const out = [];
    const d = take(dama, 3); if (d.length === 3) out.push({ title: "💖 Trío para ella", ps: d });
    const c = take(cab, 3); if (c.length === 3) out.push({ title: "🖤 Trío para él", ps: c });
    const m = [...take(dama, 1), ...take(cab, 1)];
    const u = uni.find(p => !used.has(String(p.id)));
    if (u) { used.add(String(u.id)); m.push(u); } else m.push(...take(shuffle(pool), 1));
    if (m.length === 3) out.push({ title: "✨ Trío mixto", ps: m });
    return out;
  }
  function paintPackCta() {
    if (!packsOn() || !packPool().length) { if (packUI.sec) packUI.sec.hidden = true; return; }
    if (!packUI.sec) {
      packUI.sec = document.createElement("section");
      packUI.sec.className = "pack-cta"; packUI.sec.id = "packCta"; packUI.sec.setAttribute("aria-label", "Packs de 3 al detal");
      const anchor = document.getElementById("boxCta") || document.getElementById("productGrid");
      if (anchor && anchor.parentNode) anchor.parentNode.insertBefore(packUI.sec, anchor.id === "boxCta" ? anchor.nextSibling : anchor); else return;
      packUI.sec.addEventListener("click", e => {
        if (e.target.closest(".pack-open")) return packOpen([]);
        const b = e.target.closest("[data-pack-sug]"); if (!b) return;
        const ids = b.dataset.packSug.split("-"); addPack(ids); showPackAdded();
      });
    }
    const pct = packMarkup(), sugs = packSuggestions();
    packUI.sec.hidden = false;
    packUI.sec.innerHTML = `
      <div class="pack-cta-head">
        <div><span class="pack-cta-kicker">AL DETAL · SIN MÍNIMO</span>
          <h2>🎁 Arma tu pack de 3 perfumes</h2>
          <p class="pack-sub">Elige 3 fragancias a tu gusto (o toma un pack listo). Ideal para regalar o para probar.</p></div>
        <button type="button" class="pack-open">Armar mi pack</button>
      </div>
      ${sugs.length ? `<div class="pack-sugs">${sugs.map(s => { const ids = s.ps.map(p => p.id).join("-"); const price = s.ps.reduce((t, p) => t + packUnitPrice(p), 0);
        return `<div class="pack-card"><h3>${s.title}</h3><div class="pack-thumbs">${s.ps.map(p => `<img src="${p.image || ""}" alt="" loading="lazy">`).join("")}</div>
          <p class="pack-names">${s.ps.map(p => esc(p.name)).join(" · ")}</p>
          <div class="pack-price"><b>${money(price)}</b><button type="button" data-pack-sug="${ids}">Agregar pack</button></div></div>`; }).join("")}</div>` : ""}`;
  }
  function showPackAdded() {
    if (typeof showToast === "function") { try { showToast("🎁 Pack agregado al carrito"); } catch (e) {} }
    openCart();
  }
  function packEnsureOv() {
    if (packUI.ov) return packUI.ov;
    const ov = document.createElement("div"); ov.className = "pack-ov"; ov.hidden = true;
    ov.innerHTML = `<div class="pack-box" role="dialog" aria-label="Arma tu pack de 3">
      <div class="pack-box-head"><h3>🎁 Arma tu pack de 3</h3><p>Toca 3 perfumes. Puedes repetir uno si quieres. Toca un espacio para quitarlo.</p>
        <div class="pack-slots" id="packSlots"></div>
        <div class="pack-tools"><input type="search" id="packSearch" placeholder="Buscar perfume…">
          <button type="button" data-pack-cat="Todas" class="on">Todos</button><button type="button" data-pack-cat="Perfumes Femeninos">Dama</button><button type="button" data-pack-cat="Perfumes Masculinos">Caballero</button><button type="button" data-pack-cat="Unisex">Unisex</button></div></div>
      <div class="pack-list" id="packList"></div>
      <div class="pack-box-foot"><button type="button" class="cancel" data-pack-close>Cancelar</button><button type="button" class="go" id="packGo" disabled>Agregar pack</button></div></div>`;
    document.body.appendChild(ov);
    ov.addEventListener("click", e => {
      if (e.target === ov || e.target.closest("[data-pack-close]")) { ov.hidden = true; document.body.style.overflow = ""; return; }
      const c = e.target.closest("[data-pack-cat]"); if (c) { packUI.cat = c.dataset.packCat; ov.querySelectorAll("[data-pack-cat]").forEach(b => b.classList.toggle("on", b === c)); return packRenderList(); }
      const o = e.target.closest("[data-pack-pick]"); if (o) { if (packUI.sel.length < 3) packUI.sel.push(o.dataset.packPick); return packRenderSlots(); }
      const s = e.target.closest("[data-pack-slot]"); if (s) { packUI.sel.splice(parseInt(s.dataset.packSlot, 10), 1); return packRenderSlots(); }
      if (e.target.closest("#packGo") && packUI.sel.length === 3) { addPack(packUI.sel.slice()); ov.hidden = true; document.body.style.overflow = ""; showPackAdded(); }
    });
    ov.querySelector("#packSearch").addEventListener("input", e => { packUI.q = e.target.value; packRenderList(); });
    packUI.ov = ov; return ov;
  }
  function packRenderSlots() {
    const ov = packEnsureOv();
    ov.querySelector("#packSlots").innerHTML = [0, 1, 2].map(i => { const p = packUI.sel[i] ? findAnyProduct(packUI.sel[i]) : null;
      return p ? `<button type="button" class="pack-slot full" data-pack-slot="${i}"><img src="${p.image || ""}" alt=""><span>${esc(p.name)}<br><b>${money(packUnitPrice(p))}</b> ✕</span></button>`
               : `<div class="pack-slot">Perfume ${i + 1}</div>`; }).join("");
    const total = packUI.sel.reduce((t, id) => { const p = findAnyProduct(id); return t + (p ? packUnitPrice(p) : 0); }, 0);
    const go = ov.querySelector("#packGo"); go.disabled = packUI.sel.length !== 3;
    go.textContent = packUI.sel.length === 3 ? `Agregar pack · ${money(total)}` : `Elige ${3 - packUI.sel.length} más`;
  }
  function packRenderList() {
    const ov = packEnsureOv(), q = normalize(packUI.q || "");
    const list = packPool().filter(p => (packUI.cat === "Todas" || p.category === packUI.cat) && (!q || normalize(`${p.name} ${p.brand || ""} ${p.ref || ""}`).includes(q)));
    ov.querySelector("#packList").innerHTML = list.length ? list.map(p => `<button type="button" class="pack-opt" data-pack-pick="${p.id}"><img src="${p.image || ""}" alt="" loading="lazy"><span>${esc(p.name)}</span><b>${money(packUnitPrice(p))}</b></button>`).join("")
      : `<p style="grid-column:1/-1;color:#666">No encontramos perfumes con esa búsqueda.</p>`;
  }
  function packOpen(pre) {
    if (!packsOn()) return;
    const ov = packEnsureOv(); packUI.sel = (pre || []).slice(0, 3); packUI.q = ""; ov.querySelector("#packSearch").value = "";
    packRenderSlots(); packRenderList(); ov.hidden = false; document.body.style.overflow = "hidden";
  }
  let packPaintTries = 0;
  function packPaintWhenReady() { if (PRODUCTS.length || packPaintTries > 40) { paintPackCta(); return; } packPaintTries++; setTimeout(packPaintWhenReady, 500); }
  // Link directo para redes/WhatsApp: tutienda.com/#arma-tu-pack abre el armador (espera a que cargue la tienda)
  function packOpenFromLink(tries) {
    if (packsOn() && packPool().length) { setTimeout(() => packOpen([]), 300); return; }
    if (tries < 60) setTimeout(() => packOpenFromLink(tries + 1), 500);
  }
  window.addEventListener("load", () => { if (/arma-tu-pack|armar-pack|#pack/i.test(location.hash)) packOpenFromLink(0); });
  window.addEventListener("hashchange", () => { if (/arma-tu-pack|armar-pack|#pack/i.test(location.hash)) packOpenFromLink(0); });

  /* ---------------------------------------------------------------
     Favoritos (localStorage)
     --------------------------------------------------------------- */
  const FAV_KEY = "mpv_favorites_v1";
  function loadFavorites() {
    try { return JSON.parse(localStorage.getItem(FAV_KEY)) || []; } catch (e) { return []; }
  }
  function isFavorite(id) { return loadFavorites().includes(String(id)); }
  function toggleFavorite(id) {
    let favs = loadFavorites();
    const key = String(id);
    if (favs.includes(key)) favs = favs.filter(f => f !== key);
    else favs.push(key);
    try { localStorage.setItem(FAV_KEY, JSON.stringify(favs)); } catch (e) {}
    return favs.includes(key);
  }

  /* ---------------------------------------------------------------
     Modo de precio (Detal / Mayor)
     --------------------------------------------------------------- */
  // (Ya no hay alternar Detal/Mayor — este negocio maneja un solo precio)

  /* ---------------------------------------------------------------
     Marquee de marcas
     --------------------------------------------------------------- */
  /* Categorías: orden fijo y nombres cortos (Dama · Caballero · Unisex · Cajas) */
  const CAT_ORDER = ["Perfumes Femeninos", "Perfumes Masculinos", "Unisex", "Cajas / Combos"];
  const CAT_LABEL = { "Perfumes Femeninos": "Dama", "Perfumes Masculinos": "Caballero", "Unisex": "Unisex", "Cajas / Combos": "Cajas" };
  const CAT_SUB = { "Perfumes Femeninos": "Perfumes femeninos", "Perfumes Masculinos": "Perfumes masculinos", "Unisex": "Para todos", "Cajas / Combos": "Combos y cajas" };
  function esc(s) {
    return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }
  function catLabel(c) { return CAT_LABEL[c] || c; }
  function orderedCategories() {
    const present = new Set(PRODUCTS.map(p => p.category).filter(Boolean));
    const known = CAT_ORDER.filter(c => present.has(c));
    const extra = Array.from(present).filter(c => !CAT_ORDER.includes(c)).sort((a, b) => a.localeCompare(b, "es"));
    return [...known, ...extra];
  }

  // Un solo lugar para "ir a una categoría": lo usan la barra, la cinta, las
  // casillas del espacio de banner y los banners con clic.
  function goCategory(cat) {
    state.category = cat || "Todas";
    state.brand = "";
    el.brandSelect.value = "";
    renderCategoryChips();
    render();
    el.productGrid.scrollIntoView({ behavior: "smooth", block: "start" });
  }
  function goHome() {
    state.query = "";
    el.searchInput.value = "";
    el.searchClear.hidden = true;
    state.category = "Todas";
    state.brand = "";
    el.brandSelect.value = "";
    renderCategoryChips();
    render();
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  /* Cinta superior en movimiento */
  function renderMarquee() {
    const cats = orderedCategories();
    if (!cats.length) { el.marqueeTrack.innerHTML = ""; return; }
    const half = Array.from({ length: 6 }, () => cats).flat();   // 6 vueltas por mitad: nunca quedan huecos
    el.marqueeTrack.innerHTML = [...half, ...half]
      .map(c => `<button type="button" data-marquee-category="${esc(c)}">${esc(catLabel(c))}</button>`).join("");
  }
  el.marqueeTrack.addEventListener("click", e => {
    const btn = e.target.closest("[data-marquee-category]");
    if (btn) goCategory(btn.dataset.marqueeCategory);
  });

  /* Barra de categorías (bajo el encabezado) */
  function renderCategoryNav() {
    const nav = document.getElementById("categoryNav");
    if (!nav) return;
    nav.innerHTML = `<button type="button" data-nav-cat="__home">Inicio</button>` +
      orderedCategories().map(c => `<button type="button" data-nav-cat="${esc(c)}">${esc(catLabel(c))}</button>`).join("");
    syncCategoryNav();
  }
  function syncCategoryNav() {
    const nav = document.getElementById("categoryNav");
    if (!nav) return;
    nav.querySelectorAll("[data-nav-cat]").forEach(b => {
      const c = b.dataset.navCat;
      b.classList.toggle("active", c === "__home" ? state.category === "Todas" && !state.brand && !state.query : c === state.category);
    });
  }
  document.getElementById("categoryNav")?.addEventListener("click", e => {
    const btn = e.target.closest("[data-nav-cat]");
    if (!btn) return;
    if (btn.dataset.navCat === "__home") goHome();
    else goCategory(btn.dataset.navCat);
  });

  /* Espacio de banner por defecto: casillas grandes con clic a cada categoría
     (se oculta solo cuando cargas banners propios en el admin) */
  function renderCategoryTiles() {
    const box = document.getElementById("categoryTiles");
    if (!box) return;
    const counts = {};
    PRODUCTS.forEach(p => { counts[p.category] = (counts[p.category] || 0) + 1; });
    box.innerHTML = orderedCategories().map(c =>
      `<button type="button" class="cat-tile" data-tile-cat="${esc(c)}"><span class="t-name">${esc(catLabel(c))}</span><span class="t-sub">${esc(CAT_SUB[c] || "Ver productos")} · ${counts[c]}</span></button>`
    ).join("");
    syncBannerArea();
  }
  function syncBannerArea() {
    const box = document.getElementById("categoryTiles");
    if (box) box.hidden = banners.length > 0 || !box.children.length;
  }
  document.getElementById("categoryTiles")?.addEventListener("click", e => {
    const t = e.target.closest("[data-tile-cat]");
    if (t) goCategory(t.dataset.tileCat);
  });

  // Si el link trae ?categoria=Perfumes%20Femeninos, abre directo en esa categoría
  function applyCategoryFromURL() {
    const wanted = (new URLSearchParams(window.location.search).get("categoria") || "").trim().toLowerCase();
    if (!wanted) return;
    const match = orderedCategories().find(c => c.toLowerCase() === wanted || catLabel(c).toLowerCase() === wanted);
    if (match) state.category = match;
  }

  /* Links para compartir: la barra de direcciones refleja lo que se está viendo
     ?categoria=Dama · ?producto=LV5009 (o el nombre, si no tiene referencia).
     Los demás parámetros (por ejemplo ?asesora=) se conservan. */
  function setURLParams(changes) {
    try {
      const params = new URLSearchParams(window.location.search);
      Object.entries(changes).forEach(([k, v]) => { if (v) params.set(k, v); else params.delete(k); });
      const q = params.toString();
      const url = window.location.pathname + (q ? "?" + q : "") + window.location.hash;
      if (url !== window.location.pathname + window.location.search + window.location.hash) history.replaceState(null, "", url);
    } catch (e) {}
  }
  const urlSlug = s => String(s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "");
  const productKey = p => (p && p.ref ? String(p.ref).trim() : urlSlug(p && p.name));
  function findProductFromKey(key) {
    const k = String(key || "").trim().toLowerCase();
    if (!k) return null;
    return ALL_PRODUCTS.find(p => p.ref && String(p.ref).trim().toLowerCase() === k)
        || ALL_PRODUCTS.find(p => urlSlug(p.name) === urlSlug(k))
        || ALL_PRODUCTS.find(p => String(p.id) === k) || null;
  }
  let urlTargetDone = false;
  let urlSync = false;                      // la barra se actualiza solo después de leer el link de entrada
  function openTargetFromURL() {           // una sola vez, al cargar la tienda desde un link compartido
    if (urlTargetDone) return;
    urlTargetDone = true; urlSync = true;
    const params = new URLSearchParams(window.location.search);
    const p = findProductFromKey(params.get("producto"));
    if (p) { openModal(p); return; }
    if (params.get("producto")) setURLParams({ producto: null });
    if (params.get("categoria") && state.category !== "Todas") setTimeout(() => el.productGrid.scrollIntoView({ behavior: "smooth", block: "start" }), 300);
  }
  function shareLink(url, title, btn) {
    const done = () => { if (btn) { const t = btn.textContent; btn.textContent = "✓ ¡Link copiado!"; setTimeout(() => { btn.textContent = t; }, 2200); } };
    if (navigator.share) { navigator.share({ title, url }).catch(() => {}); return; }
    if (navigator.clipboard) navigator.clipboard.writeText(url).then(done, () => window.prompt("Copia este link:", url));
    else window.prompt("Copia este link:", url);
  }

  // Flechas de "ver anteriores/siguientes" en carruseles horizontales
  document.addEventListener("click", e => {
    const btn = e.target.closest(".scroll-arrow");
    if (!btn) return;
    const wrap = btn.closest(".featured-scroll-wrap");
    const scrollEl = wrap && wrap.querySelector(".featured-scroll");
    if (!scrollEl) return;
    const amount = scrollEl.clientWidth * 0.85;
    scrollEl.scrollBy({ left: btn.classList.contains("next") ? amount : -amount, behavior: "smooth" });
  });

  /* ---------------------------------------------------------------
     Banners
     --------------------------------------------------------------- */
  let bannerIndex = 0;
  let banners = [];
  function renderBanners(data) {
    banners = data || [];
    if (!banners.length) { el.bannerCarousel.hidden = true; syncBannerArea(); return; }
    el.bannerCarousel.hidden = false;
    el.bannerTrack.innerHTML = banners.map((b, i) => {
      const hasText = !!((b.title || "").trim() || (b.subtitle || "").trim());
      const link = (b.link_url || "").trim();
      const linkAttrs = link ? ` data-link="${esc(link)}" role="link" tabindex="0"` : "";
      const label = esc((b.title || "").trim() || "Banner");
      const desktop = b.image || "", mobile = (b.image_mobile || "").trim();
      const hasMobile = !!mobile;

      // Banner con texto propio: foto de fondo + velo suave + título/botón
      if (hasText) {
        const showBtn = !!link;
        return `
        <div class="banner-slide has-text${link ? " is-link" : ""}${hasMobile ? " has-mobile" : ""}" style="--bg:url('${esc(desktop)}');${hasMobile ? `--bg-m:url('${esc(mobile)}');` : ""}"${linkAttrs}>
          <div class="banner-slide-content">
            ${b.title ? `<h3>${esc(b.title)}</h3>` : ""}
            ${b.subtitle ? `<p>${esc(b.subtitle)}</p>` : ""}
            ${showBtn ? `<span class="banner-btn">${esc(b.button_text || "Ver más")}</span>` : ""}
          </div>
        </div>`;
      }

      // Banner solo imagen (la imagen ya trae su texto): se ve completo, sin velo ni recortes.
      // Si subiste una imagen especial para celular, el celular usa esa.
      const load = i === 0 ? 'fetchpriority="high"' : 'loading="lazy"';
      const pic = (cls, alt, extra) => `<picture class="banner-pic ${cls}">${hasMobile ? `<source media="(max-width:640px)" srcset="${esc(mobile)}">` : ""}<img class="${cls === "bg" ? "banner-bg" : "banner-img"}" src="${esc(desktop)}" alt="${alt}" ${extra} ${load}></picture>`;
      return `
      <div class="banner-slide image-only${hasMobile ? " has-mobile" : ""}${link ? " is-link" : ""}"${linkAttrs} aria-label="${label}">
        ${pic("bg", "", 'aria-hidden="true"')}
        ${pic("fg", label, "")}
      </div>`;
    }).join("");
    el.bannerDots.innerHTML = banners.map((_, i) => `<button data-dot="${i}" class="${i === 0 ? 'active' : ''}"></button>`).join("");
    updateBannerPosition();
    syncBannerArea();
    startBannerAuto();
  }
  function openBannerLink(link) {
    if (link.startsWith("categoria:")) { goCategory(link.slice(10).trim()); return; }
    if (/armar-caja/i.test(link)) { boxOpen(); return; }          // banner → abre el armador de cajas
    if (/^https?:\/\//i.test(link) && !link.startsWith(window.location.origin)) window.open(link, "_blank", "noopener");
    else window.location.href = link;
  }
  el.bannerTrack.addEventListener("click", e => {
    const s = e.target.closest("[data-link]");
    if (s) openBannerLink(s.dataset.link);
  });
  el.bannerTrack.addEventListener("keydown", e => {
    if (e.key !== "Enter") return;
    const s = e.target.closest("[data-link]");
    if (s) openBannerLink(s.dataset.link);
  });
  function updateBannerPosition() {
    el.bannerTrack.style.transform = `translateX(-${bannerIndex * 100}%)`;
    el.bannerDots.querySelectorAll("button").forEach((d, i) => d.classList.toggle("active", i === bannerIndex));
  }
  // Avance automático cada 6 s (se pausa al pasar el mouse o tocar) + deslizar con el dedo
  let bannerTimer = null;
  function stopBannerAuto() { if (bannerTimer) { clearInterval(bannerTimer); bannerTimer = null; } }
  function startBannerAuto() {
    stopBannerAuto();
    if (banners.length < 2 || window.matchMedia("(prefers-reduced-motion: reduce)").matches) return;
    bannerTimer = setInterval(() => {
      bannerIndex = (bannerIndex + 1) % banners.length;
      updateBannerPosition();
    }, 6000);
  }
  el.bannerCarousel.addEventListener("mouseenter", stopBannerAuto);
  el.bannerCarousel.addEventListener("mouseleave", startBannerAuto);
  document.addEventListener("visibilitychange", () => (document.hidden ? stopBannerAuto() : startBannerAuto()));
  let bannerTouchX = null;
  el.bannerCarousel.addEventListener("touchstart", e => { bannerTouchX = e.touches[0].clientX; stopBannerAuto(); }, { passive: true });
  el.bannerCarousel.addEventListener("touchend", e => {
    if (bannerTouchX !== null) {
      const dx = e.changedTouches[0].clientX - bannerTouchX;
      if (Math.abs(dx) > 40 && banners.length > 1) {
        bannerIndex = (bannerIndex + (dx < 0 ? 1 : -1) + banners.length) % banners.length;
        updateBannerPosition();
      }
      bannerTouchX = null;
    }
    startBannerAuto();
  }, { passive: true });

  el.bannerPrev.addEventListener("click", () => {
    bannerIndex = (bannerIndex - 1 + banners.length) % banners.length;
    updateBannerPosition();
  });
  el.bannerNext.addEventListener("click", () => {
    bannerIndex = (bannerIndex + 1) % banners.length;
    updateBannerPosition();
  });
  el.bannerDots.addEventListener("click", e => {
    const btn = e.target.closest("[data-dot]");
    if (!btn) return;
    bannerIndex = Number(btn.dataset.dot);
    updateBannerPosition();
  });

  /* ---------------------------------------------------------------
     Tarjeta de producto (reutilizable)
     --------------------------------------------------------------- */
  function cardTemplate(p) {
    const avail = isEffectivelyAvailable(p);
    const price = p.offer || p.mayor || 0;
    const showOld = p.offer && p.offer < p.mayor;
    const minQty = p.min_qty || 12;
    const stamp = !avail ? `<span class="stamp-agotado">Agotado</span>` : "";
    const badge = p.featured ? `<span class="card-badge">Destacado</span>` : "";
    const minQtyNote = minQty > 1 ? `<p class="card-min-qty">Cuenta para tu surtido mínimo</p>` : "";
    const quickAdd = avail
      ? `<button class="card-quickadd" data-quickadd="${p.id}" data-quickadd-qty="1" aria-label="Agregar al carrito">+</button>`
      : "";
    return `
      <article class="card" data-id="${p.id}">
        <div class="card-media">
          <img src="${p.image || ''}" alt="${p.name}" loading="lazy">
          <button class="card-fav ${isFavorite(p.id) ? 'active' : ''}" data-fav-id="${p.id}" aria-label="Favorito">♥</button>
          ${badge}
          ${stamp}
          ${quickAdd}
        </div>
        <div class="card-body">
          <p class="card-brand">${p.brand || ""}</p>
          <p class="card-name">${p.name}</p>
          <p class="card-ref">${p.ref ? "Ref: " + p.ref : ""}</p>
          ${minQtyNote}
          <div class="card-price-row">
            <span class="card-price">${money(price)}</span>
            ${showOld ? `<span class="card-price-old">${money(p.mayor)}</span>` : ""}
          </div>
        </div>
      </article>
    `;
  }

  function attachCardListeners(container) {
    container.querySelectorAll("[data-id]").forEach(card => {
      card.addEventListener("click", e => {
        if (e.target.closest("[data-fav-id]") || e.target.closest("[data-quickadd]")) return;
        const p = PRODUCTS.find(pp => String(pp.id) === card.dataset.id);
        if (p) openModal(p);
      });
    });
    container.querySelectorAll("[data-fav-id]").forEach(btn => {
      btn.addEventListener("click", e => {
        e.stopPropagation();
        const nowFav = toggleFavorite(btn.dataset.favId);
        btn.classList.toggle("active", nowFav);
      });
    });
    container.querySelectorAll("[data-quickadd]").forEach(btn => {
      btn.addEventListener("click", e => {
        e.stopPropagation();
        const qty = parseInt(btn.dataset.quickaddQty, 10) || 1;
        addToCart(btn.dataset.quickadd, qty);
        btn.textContent = "✓";
        setTimeout(() => { btn.textContent = "+"; }, 900);
      });
    });
  }

  /* ---------------------------------------------------------------
     Destacados
     --------------------------------------------------------------- */
  function renderFeatured() {
    const featured = PRODUCTS.filter(p => isEffectivelyAvailable(p) && p.featured);
    if (!featured.length) { el.featuredSection.hidden = true; return; }
    el.featuredSection.hidden = false;
    el.featuredScroll.innerHTML = featured.map(p => cardTemplate(p)).join("");
    attachCardListeners(el.featuredScroll);
  }

  /* ---------------------------------------------------------------
     Filtros (categorías, marcas, orden)
     --------------------------------------------------------------- */
  function renderCategoryChips() {
    const all = ["Todas", ...orderedCategories()];
    el.categoryChips.innerHTML = all.map(c => `<button data-cat="${esc(c)}" class="${c === state.category ? 'active' : ''}">${c === 'Todas' ? 'Ver Todos' : esc(catLabel(c))}</button>`).join("");
  }
  el.categoryChips.addEventListener("click", e => {
    const btn = e.target.closest("[data-cat]");
    if (!btn) return;
    state.category = btn.dataset.cat;
    renderCategoryChips();
    render();
  });

  function renderBrandOptions() {
    const brands = Array.from(new Set(PRODUCTS.map(p => p.brand).filter(Boolean))).sort((a, b) => a.localeCompare(b, "es"));
    el.brandSelect.innerHTML = `<option value="">Todas las marcas</option>` + brands.map(b => `<option value="${b}">${b}</option>`).join("");
  }
  el.brandSelect.addEventListener("change", () => { state.brand = el.brandSelect.value; render(); });
  el.sortSelect.addEventListener("change", () => { state.sort = el.sortSelect.value; render(); });

  el.searchInput.addEventListener("input", () => {
    state.query = el.searchInput.value;
    el.searchClear.hidden = !state.query;
    render();
  });
  el.searchClear.addEventListener("click", () => {
    el.searchInput.value = "";
    state.query = "";
    el.searchClear.hidden = true;
    render();
  });

  /* ---------------------------------------------------------------
     Filtrado + orden + render principal
     --------------------------------------------------------------- */
  function getFilteredProducts() {
    const q = normalize(state.query);
    let list = PRODUCTS.filter(p => {
      if (state.category !== "Todas" && p.category !== state.category) return false;
      if (state.brand && p.brand !== state.brand) return false;
      if (q) {
        const haystack = normalize(`${p.name} ${p.brand} ${p.category} ${p.ref}`);
        if (!haystack.includes(q)) return false;
      }
      return true;
    });

    switch (state.sort) {
      case "price-asc": list = list.slice().sort((a, b) => (a.mayor || 0) - (b.mayor || 0)); break;
      case "price-desc": list = list.slice().sort((a, b) => (b.mayor || 0) - (a.mayor || 0)); break;
      case "name-asc": list = list.slice().sort((a, b) => a.name.localeCompare(b.name, "es")); break;
    }

    list = list.map((p, i) => ({ p, i })).sort((a, b) => {
      const diff = (isEffectivelyAvailable(b.p) ? 1 : 0) - (isEffectivelyAvailable(a.p) ? 1 : 0);
      return diff !== 0 ? diff : a.i - b.i;
    }).map(x => x.p);

    return list;
  }

  function render() {
    syncCategoryNav();
    if (urlSync) setURLParams({ categoria: state.category !== "Todas" ? catLabel(state.category) : null });
    const list = getFilteredProducts();
    el.resultsCount.textContent = `Mostrando ${list.length} de ${PRODUCTS.length} productos`;
    if (!list.length) {
      el.productGrid.innerHTML = "";
      el.emptyState.hidden = false;
      return;
    }
    el.emptyState.hidden = true;
    el.productGrid.innerHTML = list.map(p => cardTemplate(p)).join("");
    attachCardListeners(el.productGrid);
  }

  /* ---------------------------------------------------------------
     Modal de vista rápida
     --------------------------------------------------------------- */
  function openModal(p) {
    currentModalProduct = p;
    modalMinQty = p.min_qty || 12;
    modalQtyValue = 1;
    const avail = isEffectivelyAvailable(p);
    const price = p.offer || p.mayor || 0;
    const showOld = p.offer && p.offer < p.mayor;

    el.modalImage.src = p.image || "";
    el.modalImage.alt = p.name;
    el.modalStamp.hidden = avail;
    el.modalBrand.textContent = p.brand || "";
    el.modalName.textContent = p.name;
    el.modalRef.textContent = p.ref ? "Ref: " + p.ref : "";
    el.modalPrice.textContent = money(price);
    el.modalPriceOld.hidden = !showOld;
    el.modalPriceOld.textContent = showOld ? money(p.mayor) : "";
    el.modalQty.textContent = modalQtyValue;
    el.modalMinQtyNote.hidden = modalMinQty <= 1;
    el.modalMinQtyNote.textContent = modalMinQty > 1 ? `Perfumes sueltos: mínimo ${WHOLESALE_MIN_TOTAL} en total — puedes combinar cualquier referencia` : "";
    const detail = (p.note || "").trim();
    el.modalDescription.hidden = !detail;
    el.modalDescriptionText.textContent = detail;
    const modalBodyEl = el.modalDescription.closest(".modal-body");
    if (modalBodyEl) modalBodyEl.scrollTop = 0;
    el.modalAddCart.disabled = !avail;
    el.modalAddCart.textContent = avail ? "Agregar al carrito" : "Agotado";

    let shareBtn = document.getElementById("modalShare");
    if (!shareBtn && el.modalRef) {
      shareBtn = document.createElement("button");
      shareBtn.type = "button"; shareBtn.id = "modalShare"; shareBtn.className = "modal-share";
      shareBtn.textContent = "🔗 Compartir este producto";
      shareBtn.style.cssText = "display:inline-block;margin:-10px 0 16px;padding:7px 14px;border-radius:999px;border:1px solid currentColor;background:transparent;color:inherit;font:inherit;font-size:13px;cursor:pointer;opacity:.85";
      shareBtn.addEventListener("click", () => { if (currentModalProduct) shareLink(window.location.href, currentModalProduct.name, shareBtn); });
      el.modalRef.insertAdjacentElement("afterend", shareBtn);
    }
    setURLParams({ producto: productKey(p) });

    el.modalOverlay.hidden = false;
    document.body.style.overflow = "hidden";
  }
  function closeModal() {
    el.modalOverlay.hidden = true;
    document.body.style.overflow = "";
    setURLParams({ producto: null });
  }
  el.modalClose.addEventListener("click", closeModal);
  el.modalOverlay.addEventListener("click", e => { if (e.target === el.modalOverlay) closeModal(); });
  el.modalQtyMinus.addEventListener("click", () => { if (modalQtyValue > 1) { modalQtyValue--; el.modalQty.textContent = modalQtyValue; } });
  el.modalQtyPlus.addEventListener("click", () => { modalQtyValue++; el.modalQty.textContent = modalQtyValue; });
  el.modalAddCart.addEventListener("click", () => {
    if (!currentModalProduct) return;
    addToCart(currentModalProduct.id, modalQtyValue);
    closeModal();
    openCart();
  });

  /* ---------------------------------------------------------------
     Checkout
     --------------------------------------------------------------- */
  const ONLINE_PAYMENTS = ["Pago móvil", "Binance", "Zelle"];

  /* Comprobante de pago (foto opcional): se reduce y se sube a una carpeta PRIVADA; solo la asesora del pedido la ve */
  async function compressProof(file) {
    const bmp = await createImageBitmap(file);                 // si el formato no es compatible (ej. HEIC), falla aquí
    const s = Math.min(1, 1600 / Math.max(bmp.width, bmp.height));
    const w = Math.max(1, Math.round(bmp.width * s)), h = Math.max(1, Math.round(bmp.height * s));
    const canvas = document.createElement("canvas"); canvas.width = w; canvas.height = h;
    const ctx = canvas.getContext("2d"); ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, w, h); ctx.drawImage(bmp, 0, 0, w, h);
    if (bmp.close) bmp.close();
    let blob = await new Promise(res => canvas.toBlob(res, "image/webp", 0.8));
    if (!blob || blob.type !== "image/webp") blob = await new Promise(res => canvas.toBlob(res, "image/jpeg", 0.82));
    return blob;
  }
  async function uploadPaymentProof(file) {
    const blob = await compressProof(file);
    if (!blob || blob.size > 5 * 1024 * 1024) throw new Error("foto muy pesada");
    const ext = blob.type === "image/webp" ? "webp" : "jpg";
    const rnd = () => Math.floor(Math.random() * 1e9).toString(36);
    const path = `proofs/${Date.now()}-${rnd()}-${rnd()}.${ext}`;
    const { error } = await supabaseClient.storage.from("payment-proofs").upload(path, blob, { upsert: false, contentType: blob.type, cacheControl: "3600" });
    if (error) throw error;
    return path;
  }

  /* Conversión a bolívares: total en $ × la tasa que se guarda en Ajustes (misma lógica que Shopicol) */
  function exchangeRate() { return Number(siteSettings && siteSettings.exchange_rate) || 0; }
  function formatBs(amountUsd) {
    const rate = exchangeRate();
    if (!rate || !amountUsd) return null;
    return "Bs " + (amountUsd * rate).toLocaleString("es-VE", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }
  function updatePaymentDetailsBox() {
    const val = el.custPayment.value;
    const s = siteSettings || {};
    if (!cumpleMinimo()) {                                          // red de seguridad: nunca mostrar datos de pago con un pedido incompleto
      const faltan = minimoFaltante();
      el.paymentDetailsBox.innerHTML = `<span class="pay-locked">🔒 Los datos de pago se muestran cuando tu pedido cumple el mínimo${faltan ? `: te faltan ${faltan} ${faltan === 1 ? "perfume" : "perfumes"} (mínimo ${WHOLESALE_MIN_TOTAL})` : ""}. Vuelve al carrito para completarlo.</span>`;
      el.paymentDetailsBox.hidden = !ONLINE_PAYMENTS.includes(val);
      el.payRefWrap.hidden = true; el.custPayRef.required = false; el.payProofWrap.hidden = true;
      el.payLaterNote.hidden = !(val === "Pagar después" || val === "Efectivo");
      return;
    }
    const totalUsd = cartFinalTotal();
    let html = "";
    if (val === "Pago móvil") {
      const bs = formatBs(totalUsd);
      html = `<strong>Datos para Pago Móvil</strong>
        <span>Teléfono: <b>${s.pago_movil_phone || "—"}</b></span>
        <span>Cédula/RIF: <b>${s.pago_movil_cedula || "—"}</b></span>
        <span>Banco: <b>${s.pago_movil_bank || "—"}</b></span>
        <span class="payment-amount-due">A pagar: <b>${bs || "(te confirmamos el monto por WhatsApp)"}</b></span>
        ${bs ? `<span class="payment-amount-hint">${money(totalUsd)} × tasa ${exchangeRate().toLocaleString("es-VE")}</span>` : ""}`;
    } else if (val === "Binance") {
      html = `<strong>Datos para Binance</strong>
        <span>ID de Binance: <b>${s.binance_id || "—"}</b></span>
        <span class="payment-amount-due">A pagar: <b>${money(totalUsd)}</b></span>`;
    } else if (val === "Zelle") {
      html = `<strong>Datos para Zelle</strong>
        <span>Correo: <b>${s.zelle_email || "—"}</b></span>
        ${s.zelle_holder_name ? `<span>Titular: <b>${s.zelle_holder_name}</b></span>` : ""}
        <span class="payment-amount-due">A pagar: <b>${money(totalUsd)}</b></span>`;
    }
    if (html && ["Pago móvil", "Binance", "Zelle"].includes(val)) html += PAGO_PROTEGIDO_HTML;
    if (html) { el.paymentDetailsBox.innerHTML = html; el.paymentDetailsBox.hidden = false; }
    else el.paymentDetailsBox.hidden = true;

    // Pago por Pago móvil / Binance / Zelle: pide la referencia. Efectivo o "Pagar después": avisa que pagar antes agiliza el pedido.
    const online = ONLINE_PAYMENTS.includes(val);
    el.payRefWrap.hidden = !online;
    el.custPayRef.required = online;
    if (!online) el.custPayRef.value = "";
    el.payProofWrap.hidden = !online;                 // foto del comprobante: opcional, solo con pagos en línea
    if (!online) el.custPayProof.value = "";
    el.payLaterNote.hidden = !(val === "Pagar después" || val === "Efectivo");
  }
  el.custPayment.addEventListener("change", () => {
    updatePaymentDetailsBox();
    if (el.custPayment.value === "Pagar después") el.payLaterOverlay.hidden = false;
  });
  el.payLaterOk.addEventListener("click", () => { el.payLaterOverlay.hidden = true; });
  el.payLaterNow.addEventListener("click", () => {
    el.payLaterOverlay.hidden = true;
    el.custPayment.value = "";                       // vuelve a elegir un método de pago
    updatePaymentDetailsBox();
    el.custPayment.focus();
  });
  document.addEventListener("keydown", e => { if (e.key === "Escape" && !el.payLaterOverlay.hidden) el.payLaterOverlay.hidden = true; });

  el.custDelivery.addEventListener("change", () => {
    const val = el.custDelivery.value;
    el.addressField.hidden = val !== "Delivery";
    el.custAddress.required = val === "Delivery";
  });

  /* ---------------------------------------------------------------
     Asesora preferida: llega por el link personal (?asesora=dary) o es la última
     que el cliente eligió. Así el pedido le llega a ella sin que el cliente tenga que acordarse.
     --------------------------------------------------------------- */
  const ADVISOR_PREF_KEY = "mpv_advisor_pref";
  const slugify = s => String(s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/[^a-z0-9]+/g, "");
  const readAdvisorPref = () => { try { return localStorage.getItem(ADVISOR_PREF_KEY) || ""; } catch (e) { return ""; } };
  const saveAdvisorPref = slug => { try { if (slug) localStorage.setItem(ADVISOR_PREF_KEY, slug); } catch (e) {} };
  const clearAdvisorPref = () => { try { localStorage.removeItem(ADVISOR_PREF_KEY); } catch (e) {} };
  /* Link VIP de Gerencia (…/?vip=CÓDIGO): lleva a una asesora OCULTA que no sale en ninguna lista. El código se guarda aparte. */
  const VIP_TOKEN_KEY = "mpv_vip_token";
  const readVipToken = () => { try { return localStorage.getItem(VIP_TOKEN_KEY) || ""; } catch (e) { return ""; } };
  const saveVipToken = t => { try { if (t) localStorage.setItem(VIP_TOKEN_KEY, t); } catch (e) {} };
  const clearVipToken = () => { try { localStorage.removeItem(VIP_TOKEN_KEY); } catch (e) {} };
  let preferredAdvisor = null;
  let prefFromLink = false;       // true solo si el cliente entró AHORA por un link personal
  let advisorHow = "";            // cómo quedó asignada: link · recordada · elegida · turno

  function captureAdvisorFromURL() {
    try {
      const params = new URLSearchParams(window.location.search);
      const token = (params.get("vip") || "").trim();
      if (/^[A-Za-z0-9]{20,64}$/.test(token)) {                 // link VIP: manda sobre lo recordado
        saveVipToken(token); clearAdvisorPref(); prefFromLink = true;
        params.delete("vip"); const q = params.toString();      // el código no queda a la vista en la barra de direcciones
        history.replaceState(null, "", window.location.pathname + (q ? "?" + q : "") + window.location.hash);
        return;
      }
      const v = slugify(params.get("asesora"));
      if (v) { saveAdvisorPref(v); clearVipToken(); prefFromLink = true; }     // el link manda sobre lo recordado
    } catch (e) {}
  }
  function showAdvisorPill(a) {
    if (!a) { el.advisorPillWrap.hidden = true; el.advisorPillWrap.innerHTML = ""; return; }
    const photo = a.image ? `<img src="${a.image}" alt="" class="advisor-pill-photo">` : `<span class="advisor-pill-photo advisor-pill-ph">${(a.name || "?").charAt(0)}</span>`;
    el.advisorPillWrap.innerHTML = `<div class="advisor-pill">${photo}<span>Te atiende: <b>${a.name}</b></span><button type="button" class="advisor-pill-x" data-forget-advisor aria-label="Quitar asesora" title="Quitar">×</button></div>`;
    el.advisorPillWrap.hidden = false;
  }
  el.advisorPillWrap.addEventListener("click", e => {
    if (!e.target.closest("[data-forget-advisor]")) return;
    clearAdvisorPref(); clearVipToken(); preferredAdvisor = null; showAdvisorPill(null);
  });
  async function loadAdvisorPreference() {
    const vip = readVipToken();
    if (vip) {                                          // la asesora oculta solo se resuelve con su código exacto
      try {
        const { data, error } = await supabaseClient.rpc("vip_advisor", { p_token: vip });
        const a = !error && Array.isArray(data) ? data[0] : null;
        if (a) { preferredAdvisor = a; showAdvisorPill(a); return; }
        if (!error) { clearVipToken(); prefFromLink = false; }   // link renovado o asesora desactivada: se olvida
      } catch (e) { /* sin el SQL o sin red: la tienda sigue normal */ }
    }
    const slug = readAdvisorPref();
    if (!slug) return;
    const advisors = await fetchAdvisors();
    const a = advisors.find(x => slugify(x.name) === slug || String(x.id) === slug);
    if (!a) return;                                     // asesora inactiva o link viejo: se ignora
    preferredAdvisor = a;
    showAdvisorPill(a);
  }

  let chosenAdvisor = null; // { id, name, phone }

  function openCheckout() {
    if (!cumpleMinimo()) { renderCartPanel(); return; }          // sin el mínimo no se abre el pedido (ni se ven los datos de pago)
    closeCart();
    chosenAdvisor = null;
    el.advisorStep.hidden = false;
    el.advisorList.hidden = true;
    el.advisorList.innerHTML = "";
    el.advisorChosenTag.hidden = true;
    el.checkoutForm.hidden = true;
    el.checkoutSuccess.hidden = true;
    el.checkoutError.hidden = true;
    try { couponReset(); } catch (e) {}
    el.checkoutOverlay.hidden = false;
    document.body.style.overflow = "hidden";
    el.advisorConfirm.hidden = true; el.advisorAsk.hidden = false; setSubmitLabel();
    if (preferredAdvisor) {
      if (prefFromLink) selectAdvisor(preferredAdvisor, "link");      // entró por el link de ella: se respeta, sin preguntar
      else {                                                           // la tienda solo la RECUERDA: se pide confirmar
        el.advisorConfirmName.textContent = preferredAdvisor.name;
        el.advisorConfirmYes.textContent = `Sí, con ${preferredAdvisor.name}`;
        el.advisorConfirm.hidden = false; el.advisorAsk.hidden = true;
      }
    }
  }
  el.advisorConfirmYes.addEventListener("click", () => { if (preferredAdvisor) selectAdvisor(preferredAdvisor, "recordada"); });
  el.advisorConfirmOther.addEventListener("click", () => { el.advisorConfirm.hidden = true; el.advisorAsk.hidden = false; });
  function closeCheckout() {
    el.checkoutOverlay.hidden = true;
    document.body.style.overflow = "";
  }
  el.checkoutBtn.addEventListener("click", openCheckout);

  function setSubmitLabel() {          // el botón dice a QUIÉN va el pedido
    el.submitOrderBtn.textContent = chosenAdvisor ? `Enviar pedido a ${chosenAdvisor.name} por WhatsApp` : "Enviar pedido por WhatsApp";
  }
  function selectAdvisor(advisor, how) {
    chosenAdvisor = advisor; advisorHow = how || "elegida"; setSubmitLabel();
    saveAdvisorPref(slugify(advisor.name)); preferredAdvisor = advisor; showAdvisorPill(advisor);
    el.advisorStep.hidden = true;
    el.checkoutForm.hidden = false;
    el.advisorChosenTag.hidden = false;
    const photo = advisor.image
      ? `<img src="${advisor.image}" alt="" class="advisor-tag-photo">`
      : `<span class="advisor-tag-photo advisor-tag-photo-placeholder">${(advisor.name || "?").charAt(0)}</span>`;
    el.advisorChosenTag.innerHTML = `${photo}<span>Te atiende: ${advisor.name}</span><button type="button" class="advisor-change" data-change-advisor>Cambiar</button>`;
  }
  el.advisorChosenTag.addEventListener("click", e => {
    if (!e.target.closest("[data-change-advisor]")) return;
    chosenAdvisor = null; advisorHow = ""; setSubmitLabel();
    el.advisorChosenTag.hidden = true; el.checkoutForm.hidden = true;
    el.advisorStep.hidden = false; el.advisorList.hidden = true;
    el.advisorConfirm.hidden = true; el.advisorAsk.hidden = false;
  });

  el.advisorYesBtn.addEventListener("click", async () => {
    el.advisorYesBtn.disabled = true;
    el.advisorYesBtn.textContent = "Cargando…";
    const advisors = await fetchAdvisors();
    el.advisorYesBtn.disabled = false;
    el.advisorYesBtn.textContent = "Sí, ya tengo una";
    if (!advisors.length) return;
    el.advisorList.innerHTML = advisors.map(a => `
      <button type="button" data-advisor-id="${a.id}">
        ${a.image ? `<img src="${a.image}" alt="" class="advisor-btn-photo">` : `<span class="advisor-btn-photo advisor-btn-photo-placeholder">${(a.name || "?").charAt(0)}</span>`}
        <span>${a.name}</span>
      </button>
    `).join("");
    el.advisorList.hidden = false;
    el.advisorList.dataset.advisors = JSON.stringify(advisors);
  });

  el.advisorList.addEventListener("click", (e) => {
    const btn = e.target.closest("[data-advisor-id]");
    if (!btn) return;
    const advisors = JSON.parse(el.advisorList.dataset.advisors || "[]");
    const advisor = advisors.find(a => String(a.id) === btn.dataset.advisorId);
    if (advisor) selectAdvisor(advisor, "elegida");
  });

  el.advisorNoBtn.addEventListener("click", async () => {
    el.advisorNoBtn.disabled = true;
    el.advisorNoBtn.textContent = "Asignando…";
    const advisor = await getNextAdvisor();
    el.advisorNoBtn.disabled = false;
    el.advisorNoBtn.textContent = "No, asígname una";
    if (advisor) selectAdvisor(advisor, "turno");
    else el.checkoutError.textContent = "No se pudo asignar una asesora. Intenta de nuevo.", (el.checkoutError.hidden = false);
  });

  el.checkoutClose.addEventListener("click", closeCheckout);
  el.closeSuccessBtn.addEventListener("click", closeCheckout);

  el.checkoutForm.addEventListener("submit", async e => {
    e.preventDefault();
    el.checkoutError.hidden = true;
    await settingsReady;                              // la tasa del dólar siempre fresca antes de calcular el pedido
    {
      const v = validarCedula(el.custCedulaNum.value);
      if (!v.ok) { el.checkoutError.textContent = v.msg; el.checkoutError.hidden = false; el.custCedulaNum.focus(); return; }
    }

    if (!chosenAdvisor) {
      el.checkoutError.textContent = "Por favor selecciona o pide que te asignen una asesora primero.";
      el.checkoutError.hidden = false;
      return;
    }

    if (el.custDelivery.value === "Delivery" && !el.custAddress.value.trim()) {
      el.checkoutError.textContent = "Por favor escribe tu dirección de entrega.";
      el.checkoutError.hidden = false;
      return;
    }

    if (cartOutIds().length || packsOutCount()) {
      el.checkoutError.textContent = "Hay perfumes agotados en tu carrito. Ciérralo y cámbialos por otros (botón «Cambiar por otro») o quítalos.";
      el.checkoutError.hidden = false;
      return;
    }
    const cart = loadCart();
    const entries = Object.entries(cart);
    if (!entries.length && !loadPacks().length) {
      el.checkoutError.textContent = "Tu carrito está vacío.";
      el.checkoutError.hidden = false;
      return;
    }

    if (ONLINE_PAYMENTS.includes(el.custPayment.value) && !el.custPayRef.value.trim()) {
      el.checkoutError.textContent = "Escribe el número de referencia de tu pago (o elige «Pagar después»).";
      el.checkoutError.hidden = false;
      return;
    }

    const pooled = pooledQty();
    if (pooled > 0 && pooled < WHOLESALE_MIN_TOTAL) {      // solo aplica si hay perfumes sueltos; las cajas van por unidad
      el.checkoutError.textContent = `Te faltan ${WHOLESALE_MIN_TOTAL - pooled} perfumes para completar el mínimo de ${WHOLESALE_MIN_TOTAL} (puedes combinar varios perfumes distintos; las cajas no cuentan para el mínimo).`;
      el.checkoutError.hidden = false;
      return;
    }

    el.submitOrderBtn.disabled = true;
    el.submitOrderBtn.textContent = "Enviando…";

    const items = entries.map(([key, qty]) => {
      const { id } = parseCartKey(key);
      const p = PRODUCTS.find(pp => String(pp.id) === String(id));
      if (!p) return null;
      const price = p.offer || p.mayor || 0;
      return { id: p.id, name: p.name, qty, price };
    }).filter(Boolean);

    const itemsSum = items.reduce((sum, i) => sum + i.qty * i.price, 0);
    const packs = loadPacks();
    const ph = packProduct();
    if (packs.length && !ph) { el.checkoutError.textContent = "Los packs de 3 no están disponibles en este momento. Quítalos del carrito."; el.checkoutError.hidden = false; el.submitOrderBtn.disabled = false; setSubmitLabel(); return; }
    const phQty = packs.reduce((s, pk) => s + pk.qty, 0);
    const orderItems = phQty ? [...items, { id: ph.id, name: ph.name, qty: phQty, price: pBase(ph) }] : items;
    const subtotal = itemsSum + packsTotal();                       // lo que de verdad paga (antes del código)
    const total = itemsSum + (phQty ? phQty * pBase(ph) : 0);        // lo que revisa la validación; la base aplica packs y código
    if (appliedCoupon && typeof bfInfo === "function" && bfInfo(siteSettings)) appliedCoupon = null;   // no se combina con Black Friday
    const descuento = couponDiscount(subtotal);
    const totalFinal = Math.max(0, Math.round((subtotal - descuento) * 100) / 100);

    // Comprobante (opcional): si no se puede subir, el pedido sigue y el cliente lo manda por WhatsApp
    let proofPath = "", proofFailed = false;
    const proofFile = el.custPayProof.files && el.custPayProof.files[0];
    if (proofFile && ONLINE_PAYMENTS.includes(el.custPayment.value)) {
      el.submitOrderBtn.textContent = "Subiendo comprobante…";
      try { proofPath = await uploadPaymentProof(proofFile); }
      catch (e) { proofFailed = true; }
      el.submitOrderBtn.textContent = "Enviando…";
    }

    const order = {
      customer_name: el.custName.value.trim(),
      customer_cedula: soloNumeros(el.custCedulaNum.value),
      phone: el.custPhone.value.trim(),
      city: el.custCity.value.trim(),
      email: el.custEmail.value.trim(),
      delivery_method: el.custDelivery.value,
      address: el.custAddress.value.trim(),
      payment_method: el.custPayment.value,
      payment_reference: ONLINE_PAYMENTS.includes(el.custPayment.value) ? el.custPayRef.value.trim() : "",
      payment_status: ONLINE_PAYMENTS.includes(el.custPayment.value) ? "por_verificar" : "pendiente",
      payment_proof_path: proofPath,
      hide_from_feed: !!el.custHideName.checked,
      exchange_rate: exchangeRate(),
      total_bs: el.custPayment.value === "Pago móvil" ? Math.round(total * exchangeRate() * 100) / 100 : 0,
      items: orderItems,
      subtotal,
      discount: 0,
      total,
      status: "nuevo",
      advisor_name: chosenAdvisor ? chosenAdvisor.name : "",
      assigned_by: advisorHow,
      advisor_phone: chosenAdvisor ? chosenAdvisor.phone : "",
    };
    if (appliedCoupon) order.coupon_code = appliedCoupon.code;
    if (packs.length) order.packs = packs.map(pk => ({ ids: pk.ids.map(Number), qty: pk.qty }));
    { const notes = [boxOrderNote(cart), boxSubsNote(cart)].filter(Boolean).join("\n"); if (notes) order.note = notes; }

    try {
      await createOrder(order);

      const lines = [];
      lines.push(`🧾 *COMANDA — Mayoristas de Perfumes Venezuela*`);
      if (chosenAdvisor) lines.push(`Asesora: *${chosenAdvisor.name}*`);
      lines.push("");
      items.forEach(i => lines.push(`• ${i.qty}x ${i.name} — ${money(i.price)} c/u`));
      packs.forEach((pk, n) => lines.push(`🎁 Pack detal ${n + 1} (x${pk.qty}): ${packItems(pk).map(p => p ? p.name : "?").join(" + ")} — ${money(packPrice(pk))} c/u`));
      lines.push("");
      if (descuento > 0) {
        lines.push(`Subtotal: ${money(subtotal)}`);
        lines.push(`🏷 Código ${appliedCoupon.code}: −${money(descuento)}`);
      }
      lines.push(`Total: ${money(totalFinal)}`);
      if (order.payment_method === "Pago móvil") { const bsLine = formatBs(totalFinal); if (bsLine) lines.push(`Monto a pagar: ${bsLine} (tasa ${exchangeRate().toLocaleString("es-VE")})`); }
      lines.push("");
      lines.push(`Nombre: ${order.customer_name}`);
      if (order.customer_cedula) lines.push(`Cédula: ${order.customer_cedula}`);
      lines.push(`Teléfono: ${order.phone}`);
      lines.push(`Ciudad: ${order.city}`);
      lines.push(`Método de pago: ${order.payment_method}`);
      if (order.payment_status === "por_verificar") lines.push(`⚡ PEDIDO PAGADO — se despacha por orden de llegada`);
      if (order.payment_status === "por_verificar") lines.push(`💳 PAGO REPORTADO — Referencia: ${order.payment_reference}`);
      else lines.push(`⏳ PAGO PENDIENTE (pagará después)`);
      if (proofPath) lines.push(`📎 Comprobante: subido en la web (míralo en tu admin)`);
      else if (proofFailed) lines.push(`📎 Comprobante: no se pudo subir; lo enviaré por este chat`);
      lines.push(`Entrega: ${order.delivery_method}`);
      if (order.address) lines.push(`Dirección: ${order.address}`);

      const fallbackNumber = typeof WHATSAPP_NUMBER !== "undefined" ? WHATSAPP_NUMBER : "";
      const rawNumber = (chosenAdvisor && chosenAdvisor.phone) || fallbackNumber;
      if (rawNumber && !rawNumber.includes("PEGA_AQUI")) {
        const waDigits = rawNumber.replace(/\D/g, "");
        const message = encodeURIComponent(lines.join("\n"));
        window.open(`https://wa.me/${waDigits}?text=${message}`, "_blank");
      }

      saveCart({});
      savePacks([]);
      appliedCoupon = null;
      updateCartBadge();
      el.checkoutForm.hidden = true;
      pintarHorarioExito(order);
      el.checkoutSuccess.hidden = false;
    } catch (err) {
      // La base de datos valida cada pedido; si lo rechaza por ser inválido, se le explica al cliente con claridad (código PM001).
      let msg = "No se pudo enviar tu pedido. Intenta de nuevo.";
      if (err && err.code === "PM001") {
        const codigo = err.message, detalle = err.details, siPago = " Si ya hiciste el pago, escríbele a tu asesora por WhatsApp con tu comprobante.";
        if (codigo === "pedido_minimo") msg = `Tu pedido no llega al mínimo de ${WHOLESALE_MIN_TOTAL} perfumes${detalle ? ` (te faltan ${detalle})` : ""}. Cierra esta ventana, agrega los que faltan en el carrito y vuelve a intentarlo.`;
        else if (codigo === "pack_invalido") msg = detalle === "apagado" ? "Los packs de 3 ya no están disponibles. Quita los packs del carrito y vuelve a intentarlo." : "Hay un problema con uno de tus packs de 3. Quítalo del carrito, ármalo de nuevo y vuelve a intentarlo.";
        else if (codigo === "cupon_invalido") { msg = (COUPON_MSGS[detalle] || "El código de descuento no es válido.") + " Quita el código o usa otro, y vuelve a enviar el pedido."; appliedCoupon = null; try { couponPaint(); couponShow(COUPON_MSGS[detalle] || COUPON_MSGS.no_existe, false); } catch (e2) {} }
        else if (codigo === "producto_no_disponible") { msg = `Uno de los productos${detalle ? ` («${detalle}»)` : ""} se agotó mientras hacías tu pedido. Cierra esta ventana, revisa tu carrito y vuelve a intentarlo.` + siPago; refrescarCatalogo(); }
        else { msg = "Hay un problema con los productos de tu pedido. Cierra esta ventana, revisa tu carrito y vuelve a intentarlo." + siPago; refrescarCatalogo(); }
      }
      el.checkoutError.textContent = msg;
      el.checkoutError.hidden = false;
    } finally {
      el.submitOrderBtn.disabled = false;
      setSubmitLabel();
    }
  });

  /* ---------------------------------------------------------------
     Ajustes del sitio (hero, textos)
     --------------------------------------------------------------- */
  // Solo se ofrecen los métodos de pago que tienen datos cargados en Ajustes
  // (si no hay correo de Zelle, la opción Zelle no aparece). "Efectivo" y "Pagar después"
  // no necesitan datos. Si no hay NINGÚN método configurado, se dejan todos.
  function syncPaymentOptions() {
    const st = siteSettings || {};
    const has = v => !!String(v == null ? "" : v).trim();
    const configured = { "Pago móvil": has(st.pago_movil_phone), "Binance": has(st.binance_id), "Zelle": has(st.zelle_email) };
    if (!Object.values(configured).some(Boolean)) return;
    Array.from(el.custPayment.options).forEach(opt => {
      if (opt.value in configured && !configured[opt.value]) opt.remove();
    });
  }

  /* Black Friday: mínimo reducido entre dos fechas (hora de Venezuela). Se activa desde Ajustes del admin. */
  function bfPhase(s) {
    s = s || {};
    const n = parseInt(s.bf_min_qty, 10);
    if (s.bf_enabled !== true || !(n >= 1)) return null;
    const min = Math.min(n, WHOLESALE_MIN_BASE);
    const from = s.bf_from ? String(s.bf_from).slice(0, 10) : "", until = s.bf_until ? String(s.bf_until).slice(0, 10) : "";
    const start = from ? Date.parse(from + "T00:00:00-04:00") : 0;                       // 12:00 a. m. hora de Venezuela
    const end = until ? Date.parse(until + "T23:59:59.999-04:00") : Infinity;           // fin del último día
    const now = Date.now();
    if (now > end) return null;
    const label = String(s.bf_label || "BLACK FRIDAY").trim().toUpperCase() || "BLACK FRIDAY";
    const xmas = /NAVID|CHRISTMAS|DICIEMBRE|FIN DE A/.test(label);
    return { phase: now < start ? "upcoming" : "active", min, start, until, label, xmas, emoji: xmas ? "🎄" : "🖤" };
  }
  function bfInfo(s) { const f = bfPhase(s); return f && f.phase === "active" ? f : null; }   // solo cuando ya está activa

  (function bfStyles() {
    const st = document.createElement("style");
    st.textContent = `
    .bf-banner{ background:linear-gradient(90deg,#0B0B0B,#2A2110 55%,#0B0B0B); color:#fff; text-align:center; padding:11px 14px; font-size:14px; line-height:1.4; letter-spacing:.01em; border-bottom:2px solid #D4A833; }
    .bf-banner strong{ font-weight:800; letter-spacing:.05em; color:#F2CF6B; }
    .bf-banner.on strong:first-of-type{ color:#fff; background:#D4A833; color:#111; padding:2px 8px; border-radius:6px; }
    .bf-pill{ display:inline-block; margin-left:10px; background:rgba(212,168,51,.18); border:1px solid #D4A833; border-radius:999px; padding:2px 12px; font-weight:800; letter-spacing:.03em; white-space:nowrap; color:#F2CF6B; font-variant-numeric:tabular-nums; }
    @media (max-width:600px){ .bf-banner{ font-size:12.5px; padding:9px 10px; } .bf-pill{ margin:5px 0 0; font-size:12px; } }
    .bf-banner.xmas{ background:linear-gradient(90deg,#4A0B10,#8E1B22 50%,#4A0B10); border-bottom:2px solid #D4A833; }
    .bf-banner.xmas strong{ color:#FFE08A; }
    .bf-banner.xmas.on strong:first-of-type{ background:linear-gradient(180deg,#F1D27A,#C9A13B); color:#3A0A0D; }
    .bf-banner.xmas .bf-pill{ background:rgba(255,224,138,.14); border-color:#E7C76A; color:#FFE08A; }
    `;
    document.head.appendChild(st);
  })();

  function bfCountdownText(ms) {                               // "6 h 12 min 05 s" · "1 día 5 h 20 min"
    let s = Math.max(0, Math.floor(ms / 1000));
    const d = Math.floor(s / 86400); s -= d * 86400;
    const h = Math.floor(s / 3600); s -= h * 3600;
    const mi = Math.floor(s / 60), se = s - mi * 60, p = n => String(n).padStart(2, "0");
    if (d > 0) return `${d} ${d === 1 ? "día" : "días"} ${h} h ${p(mi)} min`;
    if (h > 0) return `${h} h ${p(mi)} min ${p(se)} s`;
    return `${mi} min ${p(se)} s`;
  }
  function bfDiaFin(until) {                                   // "2026-11-28" -> "sábado"
    if (!until) return "";
    try { return new Date(until + "T12:00:00-04:00").toLocaleDateString("es-VE", { weekday: "long", timeZone: "America/Caracas" }); } catch (e) { return ""; }
  }

  let bfTimer = null, bfShownPhase = null;
  function bfApplyMin() {                                      // mínimo vigente + carrito al día
    const f = bfInfo(siteSettings);
    WHOLESALE_MIN_TOTAL = f ? f.min : WHOLESALE_MIN_BASE;
    try { renderCartPanel(); } catch (e) {}
  }
  function paintBfBanner() {
    let b = document.getElementById("bfBanner");
    const f = bfPhase(siteSettings);
    if (!f) { if (b) b.remove(); return; }
    if (!b) {
      b = document.createElement("div"); b.id = "bfBanner";
      const h = document.querySelector("header.site-header");
      if (h && h.parentNode) h.parentNode.insertBefore(b, h.nextSibling); else document.body.insertBefore(b, document.body.firstChild);
    }
    const lbl = esc(f.label), th = f.xmas ? " xmas" : "";
    if (f.phase === "upcoming") {
      b.className = "bf-banner soon" + th;
      b.innerHTML = `${f.emoji} <strong>${lbl}</strong> empieza en <span class="bf-pill">⏳ <span id="bfCount">${bfCountdownText(f.start - Date.now())}</span></span> · compra desde <strong>${f.min} pzas</strong>`;
    } else {
      b.className = "bf-banner on" + th;
      const dia = bfDiaFin(f.until);
      b.innerHTML = `<strong>${lbl}</strong> ${f.emoji} DESDE <strong>${f.min} PZAS</strong>${dia ? ` <span class="bf-pill">⏰ Solo hasta el ${dia}</span>` : ""}`;
    }
  }
  function bfTick() {
    const f = bfPhase(siteSettings), ph = f ? f.phase : null;
    if (ph !== bfShownPhase) { bfShownPhase = ph; bfApplyMin(); paintBfBanner(); return; }   // cambió de etapa: empezó o terminó
    if (ph === "upcoming") { const c = document.getElementById("bfCount"); if (c) c.textContent = bfCountdownText(f.start - Date.now()); }
  }

  function applySettings(settings) {
    const bf = bfInfo(settings);
    const ph0 = bfPhase(settings);
    bfShownPhase = ph0 ? ph0.phase : null;
    bfApplyMin();
    paintBfBanner();
    packPaintTries = 0; packPaintWhenReady();
    if (!bfTimer) bfTimer = setInterval(bfTick, 1000);
    if (!bf && settings.eyebrow_text) el.eyebrowText.textContent = settings.eyebrow_text;
    if (settings.hero_title) el.heroTitle.innerHTML = settings.hero_title;
    if (settings.hero_subtitle) el.heroSubtitle.textContent = settings.hero_subtitle;
  }

  /* ---------------------------------------------------------------
     WhatsApp del footer — reparte por turnos entre las asesoras
     --------------------------------------------------------------- */
  const footerWhatsappBtn = document.getElementById("footerWhatsappBtn");
  if (footerWhatsappBtn) {
    footerWhatsappBtn.addEventListener("click", async () => {
      footerWhatsappBtn.disabled = true;
      const advisor = preferredAdvisor || await getNextAdvisor();      // si ya tiene asesora, va con ella; si no, por turnos
      footerWhatsappBtn.disabled = false;
      const rawNumber = (advisor && advisor.phone) || (typeof WHATSAPP_NUMBER !== "undefined" ? WHATSAPP_NUMBER : "");
      if (!rawNumber || rawNumber.includes("PEGA_AQUI")) return;
      const waDigits = rawNumber.replace(/\D/g, "");
      const message = encodeURIComponent("Hola, quiero más información sobre sus perfumes 😊");
      window.open(`https://wa.me/${waDigits}?text=${message}`, "_blank");
    });
  }

  /* ---------------------------------------------------------------
     Arranque
     --------------------------------------------------------------- */
  /* ---------------------------------------------------------------
     Catálogo guardado en el navegador: quien vuelve ve la tienda al instante con su copia,
     y por detrás se revisa si algo cambió. Precios, disponibilidad y la tasa del dólar
     SIEMPRE se vuelven a pedir frescos; si la red falla, se sigue mostrando la última copia buena.
     --------------------------------------------------------------- */
  const CATALOG_CACHE_KEY = "mpv_catalog_v2";
  function readCatalogCache() {
    try { const c = JSON.parse(localStorage.getItem(CATALOG_CACHE_KEY) || "null"); return c && Array.isArray(c.products) && c.products.length ? c : null; }
    catch (e) { return null; }
  }
  function saveCatalogCache(products, banners, hide) {
    try { localStorage.setItem(CATALOG_CACHE_KEY, JSON.stringify({ t: Date.now(), products, banners, hide })); } catch (e) {}
  }
  // ¿Se ocultan los agotados? (interruptor de Ajustes en el admin; por defecto, sí)
  const visibleCatalog = (all, hide) => (hide ? all.filter(isEffectivelyAvailable) : all).filter(p => !p.special);   // el producto técnico de los packs no se muestra
  const hideSoldOutNow = () => !(siteSettings && siteSettings.hide_soldout === false);
  // Solo se quitan del carrito los productos que YA NO EXISTEN. Los agotados se conservan marcados
  // en el carrito para que el cliente los cambie por otro (antes se borraban en silencio).
  function pruneCart() {
    if (!PRODUCTS.length) return;
    const cart = loadCart(); let changed = false;
    Object.keys(cart).forEach(k => { if (!ALL_PRODUCTS.some(p => String(p.id) === String(parseCartKey(k).id))) { delete cart[k]; changed = true; } });
    if (changed) saveCart(cart);
  }
  let settingsReady = Promise.resolve(null);

  // Si la base rechazó un producto (se agotó, cambió), se pide el catálogo fresco para que el carrito y la tienda se pongan al día.
  async function refrescarCatalogo() {
    try {
      const fresh = await fetchCatalog();
      if (!fresh.length) return;
      ALL_PRODUCTS = fresh; PRODUCTS = visibleCatalog(ALL_PRODUCTS, hideSoldOutNow());
      pruneCart(); render(); updateCartBadge(); renderCartPanel();
    } catch (e) { /* si no hay red, queda como estaba */ }
  }

  function paintStore(bannerData) {
    pruneCart();
    paintTrustStrip();
    renderMarquee();
    renderCategoryNav();
    renderCategoryTiles();
    renderBanners(bannerData);
    renderCategoryChips();
    renderBrandOptions();
    el.brandSelect.value = state.brand || "";         // al repintar no se pierde la marca elegida
    renderFeatured();
    render();
    updateCartBadge();
  }

  /* ---------------------------------------------------------------
     Aviso "SOLO VENDEMOS EN VENEZUELA": se muestra una vez por visita, antes de usar la tienda.
     --------------------------------------------------------------- */
  function veAlreadyAccepted() { try { return sessionStorage.getItem("mpv_ve_ok") === "1"; } catch (e) { return false; } }
  function initVenezuelaNotice() {
    if (veAlreadyAccepted()) { startSocialProof(); return; }
    document.body.style.overflow = "hidden";
    el.veAccept.focus();
    el.veAccept.addEventListener("click", () => {
      try { sessionStorage.setItem("mpv_ve_ok", "1"); } catch (e) {}
      document.documentElement.classList.add("ve-ok");
      document.body.style.overflow = "";
      startSocialProof();
    });
  }

  /* ---------------------------------------------------------------
     Avisos de "compras recientes": SOLO pedidos reales (nombre + inicial del apellido).
     Nunca se inventan ventas. Si no hay pedidos reales recientes, no se muestra nada.
     --------------------------------------------------------------- */
  const SP_FIRST_DELAY = 7000, SP_SHOW_MS = 7000, SP_GAP_MS = 14000;
  let spQueue = [], spIdx = 0, spEl = null, spStarted = false, spHideT = null, spNextT = null;

  function timeAgoEs(dateStr) {
    const mins = Math.floor((Date.now() - new Date(dateStr).getTime()) / 60000);
    if (mins < 1) return "justo ahora";
    if (mins < 60) return `hace ${mins} min`;
    const h = Math.floor(mins / 60);
    if (h < 24) return `hace ${h} ${h === 1 ? "hora" : "horas"}`;
    const d = Math.floor(h / 24);
    return `hace ${d} ${d === 1 ? "día" : "días"}`;
  }
  function describeOrder(r) {
    const boxes = Array.isArray(r.boxes) ? r.boxes.map(b => `${b.qty} ${b.name}`) : [];
    const perf = r.perfumes > 0 ? [`${r.perfumes} ${r.perfumes === 1 ? "perfume" : "perfumes"}`] : [];
    const parts = [...boxes, ...perf];
    const what = parts.length > 1 ? parts.slice(0, -1).join(", ") + " y " + parts[parts.length - 1] : parts[0] || "";
    return { who: r.display_name, verb: r.paid ? "compró" : "hizo un pedido de", what, when: timeAgoEs(r.created_at) };
  }
  function buildSocialProofDOM() {
    if (spEl) return spEl;
    spEl = document.createElement("div");
    spEl.className = "sp-toast";
    spEl.setAttribute("role", "status");
    spEl.innerHTML = `<button type="button" class="sp-close" aria-label="Cerrar">×</button><div class="sp-icon" aria-hidden="true">🛍️</div><div class="sp-body"><p class="sp-l1"></p><p class="sp-l2"></p><p class="sp-l3"></p></div>`;
    document.body.appendChild(spEl);
    spEl.querySelector(".sp-close").addEventListener("click", () => {
      spEl.classList.remove("visible"); clearTimeout(spNextT); clearTimeout(spHideT);
      try { sessionStorage.setItem("mpv_hide_feed", "1"); } catch (e) {}
    });
    return spEl;
  }
  const anyModalOpen = () => !!document.querySelector(".modal-overlay:not([hidden]), .cart-overlay:not([hidden])");
  /* Pedidos de EJEMPLO: siempre rotulados como ejemplo, sin nombre y sin decir que alguien "compró".
     Muestran cómo arman sus pedidos los clientes (perfumes en lotes de 12 y cajas del catálogo). */
  function exampleOrders() {
    const mk = (perfumes, boxIdx = null, boxQty = 1) => ({ kind: "example", perfumes, boxIdx, boxQty });
    return [mk(36), mk(48, 0), mk(24), mk(60, 1), mk(72), mk(0, 2, 2), mk(36, 3), mk(24, 4)];
  }
  function exampleBoxes(r) {                         // las cajas se toman del catálogo EN EL MOMENTO de mostrar el ejemplo
    const names = PRODUCTS.filter(p => p.category === "Cajas / Combos" && p.avail !== false).map(p => p.name);
    return r.boxIdx != null && names.length ? [{ name: names[r.boxIdx % names.length], qty: r.boxQty }] : null;
  }
  function mixQueue(real) {                         // 2 pedidos reales, 1 de ejemplo (si hay pocos reales, se alternan)
    const ex = exampleOrders(), out = [];
    let ei = 0;
    const every = real.length >= 4 ? 2 : 1;
    real.forEach((r, i) => { out.push(r); if ((i + 1) % every === 0) out.push(ex[ei++ % ex.length]); });
    if (!real.length) return ex;
    return out;
  }
  function showSocialProof() {
    const r = spQueue[spIdx % spQueue.length]; spIdx++;
    if (!anyModalOpen()) {
      const box = buildSocialProofDOM();
      const isEx = r.kind === "example";
      const bx = isEx ? exampleBoxes(r) : r.boxes;
      const parts = [...(Array.isArray(bx) ? bx.map(b => `${b.qty} ${b.name}`) : []), ...(r.perfumes > 0 ? [`${r.perfumes} ${r.perfumes === 1 ? "perfume" : "perfumes"}`] : [])];
      if (!parts.length) { spNextT = setTimeout(showSocialProof, 300); return; }      // ejemplo sin contenido (aún no hay cajas): se salta
      const what = parts.length > 1 ? parts.slice(0, -1).join(", ") + " y " + parts[parts.length - 1] : parts[0] || "";
      box.classList.toggle("sp-example", isEx);
      box.querySelector(".sp-icon").textContent = isEx ? "📦" : "🛍️";
      if (isEx) {
        box.querySelector(".sp-l1").innerHTML = `<span class="sp-tag">EJEMPLO</span> de pedido`;
        box.querySelector(".sp-l3").textContent = "Así arman su pedido nuestros clientes";
      } else {
        const d = describeOrder(r);
        box.querySelector(".sp-l1").innerHTML = `<b></b> ${d.verb}`;
        box.querySelector(".sp-l1 b").textContent = d.who;
        box.querySelector(".sp-l3").textContent = d.when;
      }
      box.querySelector(".sp-l2").textContent = what;
      box.classList.add("visible");
      clearTimeout(spHideT); spHideT = setTimeout(() => box.classList.remove("visible"), SP_SHOW_MS);
    }
    spNextT = setTimeout(showSocialProof, SP_SHOW_MS + SP_GAP_MS);
  }
  async function startSocialProof() {
    if (spStarted) return; spStarted = true;
    try { if (sessionStorage.getItem("mpv_hide_feed") === "1") return; } catch (e) {}
    let rows = [];
    if (SUPABASE_READY) {
      try { const { data } = await supabaseClient.rpc("public_recent_orders", { p_days: 90, p_limit: 15 }); rows = Array.isArray(data) ? data : []; } catch (e) {}
    }
    const real = rows.filter(r => r && r.display_name && (r.perfumes > 0 || (r.boxes && r.boxes.length))).map(r => Object.assign({ kind: "real" }, r));
    spQueue = mixQueue(real);
    if (!spQueue.length) return;
    spNextT = setTimeout(showSocialProof, SP_FIRST_DELAY);
  }

  /* ---------------------------------------------------------------
     CÉDULA y "SOY CLIENTE": el cliente ve SUS pedidos con cédula + teléfono.
     La consulta la hace la base de datos (my_orders): devuelve solo productos, totales y estado.
     --------------------------------------------------------------- */
  /* La cédula o el RIF se escriben SOLO con números (sin letras, puntos ni guiones).
     Cédula: de 6 a 8 números. RIF: 9 números (8 más el dígito verificador del final). */
  const soloNumeros = v => String(v || "").replace(/\D/g, "");
  function validarCedula(valor) {
    const dig = soloNumeros(valor);
    if (!dig) return { ok: false, msg: "Escribe tu cédula o RIF (solo números)." };
    if (dig.length < 6) return { ok: false, msg: "Tu cédula o RIF debe tener al menos 6 números. Escríbelo completo, solo números." };
    if (dig.length > 9) return { ok: false, msg: "Tienes demasiados números: la cédula tiene de 6 a 8 y el RIF 9. Revísalo." };
    return { ok: true, dig };
  }
  function cedulaInput(numEl) {                       // si pegan "V-12.345.678", se quitan la letra, los puntos y los guiones
    numEl.addEventListener("input", () => { numEl.value = soloNumeros(numEl.value).slice(0, 15); });
  }
  cedulaInput(el.custCedulaNum);
  cedulaInput(el.clientCedulaNum);
  const ESTADO_PEDIDO = { nuevo: "Nuevo", tomado: "Tomado", entregado: "Entregado", cancelado: "Cancelado" };
  const ESTADO_PAGO = { pendiente: "Pago pendiente", por_verificar: "Pago por verificar", pagado: "Pagado" };
  let clientOrders = [];

  function openClient() {
    el.clientMsg.hidden = true; el.clientResults.hidden = true; el.clientResults.innerHTML = ""; el.clientForm.hidden = false;
    el.clientOverlay.hidden = false; document.body.style.overflow = "hidden"; el.clientCedulaNum.focus();
  }
  function closeClient() { el.clientOverlay.hidden = true; if (el.checkoutOverlay.hidden) document.body.style.overflow = ""; }
  el.clientBtn.addEventListener("click", openClient);
  el.clientClose.addEventListener("click", closeClient);
  el.clientOverlay.addEventListener("click", e => { if (e.target === el.clientOverlay) closeClient(); });
  document.addEventListener("keydown", e => { if (e.key === "Escape" && !el.clientOverlay.hidden) closeClient(); });

  function renderClientOrders(rows, aviso) {
    const nombre = String((rows[0] && rows[0].customer_name) || "").trim().split(/\s+/)[0] || "";
    const vigentes = rows.filter(r => r.status !== "cancelado");
    const total = vigentes.reduce((s, r) => s + (Number(r.total) || 0), 0);
    const fecha = d => new Date(d).toLocaleDateString("es-VE", { day: "2-digit", month: "short", year: "numeric", timeZone: "America/Caracas" });
    el.clientResults.innerHTML = `
      <div class="client-head"><strong>Hola${nombre ? ", " + esc(nombre) : ""} 👋</strong><span>${vigentes.length} ${vigentes.length === 1 ? "pedido" : "pedidos"} · ${money(total)} en total</span></div>
      ${aviso ? `<div class="client-aviso">${aviso}</div>` : ""}
      ${rows.map((r, i) => `
        <div class="client-order">
          <div class="client-order-top"><b>Pedido #${esc(r.order_id)}</b><span>${fecha(r.created_at)}</span></div>
          <div class="client-chips"><span class="chip st-${esc(r.status)}">${esc(ESTADO_PEDIDO[r.status] || r.status)}</span><span class="chip pay-${esc(r.payment_status)}">${esc(ESTADO_PAGO[r.payment_status] || r.payment_status)}</span></div>
          <ul class="client-items">${(Array.isArray(r.items) ? r.items : []).map(it => `<li>${esc(it.qty)} × ${esc(it.name)}</li>`).join("")}</ul>
          <div class="client-order-bottom"><b>${money(r.total)}</b>${r.advisor_name ? `<span>Asesora: ${esc(r.advisor_name)}</span>` : ""}<button type="button" class="client-reorder" data-reorder="${i}">Volver a pedir</button></div>
        </div>`).join("")}`;
    el.clientResults.hidden = false;
  }
  el.clientForm.addEventListener("submit", async e => {
    e.preventDefault();
    el.clientMsg.hidden = true;
    {
      const v = validarCedula(el.clientCedulaNum.value);
      if (!v.ok) { el.clientMsg.textContent = v.msg; el.clientMsg.hidden = false; return; }
    }
    el.clientSubmit.disabled = true; el.clientSubmit.textContent = "Buscando…";
    try {
      const { data, error } = await supabaseClient.rpc("my_orders", { p_cedula: soloNumeros(el.clientCedulaNum.value), p_phone: el.clientPhone.value.trim() });
      if (error) throw error;
      if (!Array.isArray(data) || !data.length) {
        el.clientMsg.textContent = "No encontramos pedidos con esos datos. Revisa que la cédula y el teléfono sean los mismos que usaste al hacer tu pedido.";
        el.clientMsg.hidden = false; return;
      }
      clientOrders = data; el.clientForm.hidden = true; renderClientOrders(data);
    } catch (err) {
      el.clientMsg.textContent = "No pudimos consultar en este momento. Intenta de nuevo en un rato.";
      el.clientMsg.hidden = false;
    } finally { el.clientSubmit.disabled = false; el.clientSubmit.textContent = "Ver mis pedidos"; }
  });
  el.clientResults.addEventListener("click", e => {
    if (e.target.closest("[data-gocart]")) { closeClient(); openCart(); return; }
    const btn = e.target.closest("[data-reorder]");
    if (!btn) return;
    const order = clientOrders[Number(btn.dataset.reorder)]; if (!order) return;
    let ok = 0, falta = 0;
    (Array.isArray(order.items) ? order.items : []).forEach(it => {
      const p = PRODUCTS.find(x => String(x.id) === String(it.id));
      if (p && isEffectivelyAvailable(p)) { addToCart(p.id, Number(it.qty) || 1); ok++; } else falta++;
    });
    const aviso = ok
      ? `Agregamos <b>${ok}</b> ${ok === 1 ? "producto" : "productos"} a tu carrito.${falta ? ` ${falta} ya no ${falta === 1 ? "está disponible" : "están disponibles"}.` : ""} <button type="button" class="client-gocart" data-gocart>Ver carrito</button>`
      : "Esos productos ya no están disponibles en el catálogo.";
    renderClientOrders(clientOrders, aviso);
    el.clientResults.scrollIntoView({ block: "start" });
  });

  /* ---------------------------------------------------------------
     PAGO PROTEGIDO y HORARIO DE ATENCIÓN
     El horario se edita en Admin → Ajustes. Todo se calcula con la hora de Venezuela (UTC-4).
     --------------------------------------------------------------- */
  const PAGO_PROTEGIDO_HTML = `<span class="pay-safe">🔒 <b>Tu pago está protegido.</b> Transfiere solo a los datos que ves en esta página. Tu pago queda registrado con tu pedido y lo verifica tu asesora. <b>Nunca te pediremos claves, PIN ni códigos.</b></span>`;
  const DIAS_SEMANA = ["sun", "mon", "tue", "wed", "thu", "fri", "sat"];
  const DIA_LARGO = { mon: "lunes", tue: "martes", wed: "miércoles", thu: "jueves", fri: "viernes", sat: "sábado", sun: "domingo" };
  const DIA_CORTO = { mon: "Lun", tue: "Mar", wed: "Mié", thu: "Jue", fri: "Vie", sat: "Sáb", sun: "Dom" };
  const HORARIO_POR_DEFECTO = { mon: { mode: "hours", open: "08:00", close: "17:50" }, tue: { mode: "hours", open: "08:00", close: "17:50" }, wed: { mode: "hours", open: "08:00", close: "17:50" }, thu: { mode: "hours", open: "08:00", close: "17:50" }, fri: { mode: "hours", open: "08:00", close: "17:50" }, sat: { mode: "hours", open: "08:00", close: "14:00" }, sun: { mode: "virtual" } };
  const aMinutos = hhmm => { const [h, m] = String(hhmm || "0:0").split(":").map(Number); return h * 60 + (m || 0); };
  function hora12(hhmm) {
    const [h, m] = String(hhmm).split(":").map(Number);
    return `${h % 12 === 0 ? 12 : h % 12}:${String(m || 0).padStart(2, "0")} ${h >= 12 ? "p. m." : "a. m."}`;
  }
  function ahoraVenezuela(fecha = new Date()) {
    const partes = new Intl.DateTimeFormat("en-US", { timeZone: "America/Caracas", weekday: "short", hour: "2-digit", minute: "2-digit", hourCycle: "h23" }).formatToParts(fecha);
    const v = t => partes.find(p => p.type === t).value;
    return { dia: { Sun: "sun", Mon: "mon", Tue: "tue", Wed: "wed", Thu: "thu", Fri: "fri", Sat: "sat" }[v("weekday")], min: (Number(v("hour")) % 24) * 60 + Number(v("minute")) };
  }
  function horarioConfigurado() {
    const H = siteSettings && siteSettings.business_hours;
    return H && typeof H === "object" ? H : HORARIO_POR_DEFECTO;
  }
  // Devuelve { estado: "abierto" | "cerrado" | "virtual", proxima: "mañana a las 8:00 a. m." }
  function estadoHorario(fecha = new Date()) {
    const H = horarioConfigurado(), { dia, min } = ahoraVenezuela(fecha), idx = DIAS_SEMANA.indexOf(dia), hoy = H[dia] || { mode: "closed" };
    const proxima = () => {
      if (hoy.mode === "hours" && min < aMinutos(hoy.open)) return `hoy a las ${hora12(hoy.open)}`;
      for (let i = 1; i <= 7; i++) {
        const k = DIAS_SEMANA[(idx + i) % 7], c = H[k];
        if (c && c.mode === "hours") return `${i === 1 ? "mañana" : "el " + DIA_LARGO[k]} a las ${hora12(c.open)}`;
      }
      return "";
    };
    if (hoy.mode === "virtual") return { estado: "virtual", proxima: proxima() };
    if (hoy.mode === "hours" && min >= aMinutos(hoy.open) && min < aMinutos(hoy.close)) return { estado: "abierto" };
    return { estado: "cerrado", proxima: proxima() };
  }
  function resumenHorario() {   // "Lun a Vie 8:00 a. m. – 5:50 p. m. · Sáb 8:00 a. m. – 2:00 p. m. · Dom atención virtual"
    const H = horarioConfigurado(), orden = ["mon", "tue", "wed", "thu", "fri", "sat", "sun"];
    const txt = k => { const c = H[k] || { mode: "closed" }; return c.mode === "hours" ? `${hora12(c.open)} – ${hora12(c.close)}` : c.mode === "virtual" ? "atención virtual en horarios limitados" : "cerrado"; };
    const grupos = [];
    orden.forEach(k => { const t = txt(k), u = grupos[grupos.length - 1]; if (u && u.t === t) u.fin = k; else grupos.push({ ini: k, fin: k, t }); });
    return grupos.map(g => `${g.ini === g.fin ? DIA_CORTO[g.ini] : DIA_CORTO[g.ini] + " a " + DIA_CORTO[g.fin]}: ${g.t}`).join(" · ");
  }
  function pintarHorarioExito(pedido) {
    let pri = document.getElementById("successPriority");
    if (!pri) { pri = document.createElement("div"); pri.id = "successPriority"; pri.className = "success-priority"; el.successLead.parentNode.insertBefore(pri, el.successLead); }
    pri.textContent = pedido && pedido.payment_status === "por_verificar"
      ? "⚡ ¡Tu pedido va pago! Sale de primero: los pedidos pagados se despachan por orden de llegada."
      : "⚡ Recuerda: los pedidos pagados salen de primero. Cuando pagues, avísale a tu asesora por WhatsApp y tu pedido entra a despacho.";
    el.successHours.hidden = true; el.successSchedule.hidden = true;
    el.successLead.textContent = "Te vamos a escribir por WhatsApp para confirmar tu pedido.";
    if (siteSettings && siteSettings.hours_enabled === false) return;
    const e = estadoHorario(), pago = pedido && pedido.payment_status === "por_verificar";
    if (e.estado !== "abierto") el.successLead.textContent = "Tu pedido ya quedó registrado.";      // fuera de horario no se promete que escriban "en breve"
    const cuando = e.proxima ? e.proxima.replace(/\.$/, "") : "";          // "8:00 a. m." ya termina en punto: no se duplica
    let msg;
    if (e.estado === "abierto") msg = `✅ Estamos en horario de atención: tu asesora te escribe por WhatsApp en breve.${pago ? " Tu pago pasa a verificación." : ""}`;
    else if (e.estado === "virtual") msg = `🕗 Hoy atendemos de forma virtual en horarios limitados. Tu pedido${pago ? " y tu pago quedaron registrados" : " quedó registrado"} y te respondemos en cuanto haya una asesora disponible${cuando ? `; si no, te atendemos ${cuando}` : ""}${cuando.endsWith("m") ? ". " : "."}`.trim();
    else msg = `🕗 Ahora estamos fuera de horario. Tu pedido${pago ? " y tu pago quedaron registrados" : " quedó registrado"} y te atendemos ${cuando}${cuando.endsWith("m") ? ". " : ". "}${pago ? "Los pedidos pagados salen primero." : "Recuerda que los pedidos que van pagos salen primero."}`;
    el.successHours.textContent = msg; el.successHours.hidden = false;
    el.successSchedule.textContent = "Horario de atención (hora de Venezuela): " + resumenHorario(); el.successSchedule.hidden = false;
  }

  /* FRANJA DE CONFIANZA (debajo del banner). Nada está escrito a mano: sale de los Ajustes y del catálogo reales. */
  function paintTrustChat() {
    if (!el.trustChat) return;
    if (siteSettings && siteSettings.hours_enabled === false) { el.trustChatChip.hidden = true; el.trustChat.textContent = "Asesoras que te acompañan en tu pedido"; return; }
    const e = estadoHorario(), cfg = horarioConfigurado()[ahoraVenezuela().dia] || {};
    let chip, cls, txt;
    if (e.estado === "abierto") { chip = "Abierto ahora"; cls = "on"; txt = `Hoy hasta las ${hora12(cfg.close)}`; }
    else if (e.estado === "virtual") { chip = "Atención virtual"; cls = "virtual"; txt = "Hoy en horarios limitados"; }
    else { chip = "Fuera de horario"; cls = "off"; txt = e.proxima ? `Te atendemos ${e.proxima}` : "Escríbenos y te respondemos"; }
    el.trustChat.textContent = txt; el.trustChatChip.textContent = chip; el.trustChatChip.className = "trust-chip " + cls; el.trustChatChip.hidden = false;
  }
  function paintTrustStrip() {
    if (!el.trustPay) return;
    const s = siteSettings || {}, pagos = [];
    if (String(s.pago_movil_phone || "").trim()) pagos.push("Pago Móvil");
    if (String(s.binance_id || "").trim()) pagos.push("Binance");
    if (String(s.zelle_email || "").trim()) pagos.push("Zelle");
    pagos.push("efectivo");
    el.trustPay.textContent = pagos.length > 1 ? pagos.slice(0, -1).join(", ") + " o " + pagos[pagos.length - 1] : pagos[0];
    const cajas = PRODUCTS.filter(p => (p.min_qty || WHOLESALE_MIN_TOTAL) <= 1 && isEffectivelyAvailable(p)).map(p => Number(p.offer) > 0 ? Number(p.offer) : Number(p.mayor)).filter(x => x > 0);
    const desde = cajas.length ? Math.min(...cajas) : 0;
    const tsg = el.trustMin.parentElement && el.trustMin.parentElement.querySelector("strong"); if (tsg) tsg.textContent = `Desde ${WHOLESALE_MIN_TOTAL} perfumes`;
    el.trustMin.textContent = desde ? `Surtido a tu gusto · cajas desde $${Number.isInteger(desde) ? desde : desde.toFixed(2)}` : "Surtido a tu gusto, de cualquier referencia";
    paintTrustChat();
  }

  async function init() {
    captureAdvisorFromURL();
    initVenezuelaNotice();
    const cached = readCatalogCache();
    settingsReady = fetchSettings().then(s => { siteSettings = s; applySettings(s); syncPaymentOptions(); paintTrustStrip(); return s; });
    setInterval(paintTrustChat, 60000);            // «Abierto ahora / Fuera de horario» se actualiza solo

    let paintedSig = null;
    if (cached) {                                       // 1) al instante, con la copia guardada
      ALL_PRODUCTS = cached.products;
      PRODUCTS = visibleCatalog(ALL_PRODUCTS, cached.hide !== false);
      applyCategoryFromURL();
      paintStore(cached.banners || []);
      openTargetFromURL();
      paintedSig = JSON.stringify([PRODUCTS, cached.banners || []]);
    }
    const [products, bannerData] = await Promise.all([fetchCatalog(), fetchBanners()]);   // 2) lo fresco
    await settingsReady;
    const hide = hideSoldOutNow();
    if (products.length) {
      ALL_PRODUCTS = products;
      PRODUCTS = visibleCatalog(ALL_PRODUCTS, hide);
      saveCatalogCache(ALL_PRODUCTS, bannerData, hide);
      const sig = JSON.stringify([PRODUCTS, bannerData]);
      if (paintedSig === null) { applyCategoryFromURL(); paintStore(bannerData); }
      else if (sig !== paintedSig) paintStore(bannerData);
      openTargetFromURL();
    } else if (paintedSig === null) {                   // sin red y sin copia: como antes
      PRODUCTS = [];
      applyCategoryFromURL();
      paintStore(bannerData);
    }                                                    // con copia y sin red: se queda lo que ya se ve
    loadAdvisorPreference();
  }

  document.addEventListener("DOMContentLoaded", init);
})();
