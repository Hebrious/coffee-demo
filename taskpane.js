/*
 * Yettu Coffee for Excel - DEMO side panel
 * Setup (name, phone + demo OTP, address), order + Pay, live status, demo settings.
 */
/* global Office, YettuStore */
(function () {
  "use strict";

  var S = YettuStore;
  var app = document.getElementById("app");
  var counterEl = document.getElementById("counter");
  var overlay = document.getElementById("overlay");

  var ui = { otpSent: false, otpVerified: false, editing: false, inlineCheckout: false, error: "", paying: false };
  var draft = { name: "", phone: "", address: "", pincode: "", consent: false };

  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }
  function pad4(n) { return ("0000" + n).slice(-4); }
  function mmss(ms) {
    var s = Math.max(0, Math.ceil(ms / 1000));
    var m = Math.floor(s / 60), r = s % 60;
    return (m < 10 ? "0" : "") + m + ":" + (r < 10 ? "0" : "") + r;
  }

  // ---------- Views ----------

  function setupView() {
    var verified = ui.otpVerified;
    return '' +
      '<div class="card">' +
        '<h2>Set up once · 20 seconds</h2>' +
        '<div class="muted">Then order from any cell with <b>=COFFEE.ORDER.NOW(2)</b></div>' +
        '<label>Name</label><input type="text" id="f-name" value="' + esc(draft.name) + '" placeholder="Your name">' +
        '<label>Phone</label>' +
        '<div class="row"><input type="tel" id="f-phone" value="' + esc(draft.phone) + '" placeholder="10-digit mobile" ' + (verified ? "disabled" : "") + '>' +
          (verified ? '<span class="ok" style="flex:0 0 auto">✓ Verified</span>'
                    : '<button class="small" id="sendOtp">' + (ui.otpSent ? "Resend" : "Send OTP") + '</button>') +
        '</div>' +
        (ui.otpSent && !verified
          ? '<label>OTP <span class="muted">(demo code: 1234)</span></label>' +
            '<div class="row"><input type="text" id="f-otp" placeholder="4-digit code" maxlength="4"><button class="small" id="verifyOtp">Verify</button></div>'
          : '') +
        '<label>Delivery address</label><textarea id="f-address" placeholder="Flat, building, street, area">' + esc(draft.address) + '</textarea>' +
        '<label>Pincode</label><input type="text" id="f-pincode" value="' + esc(draft.pincode) + '" maxlength="6" placeholder="6 digits">' +
        '<div class="check"><input type="checkbox" id="f-consent" ' + (draft.consent ? "checked" : "") + '>' +
          '<span>Yettu may use these details only to deliver my orders. <a href="index.html#privacy" target="_blank">Privacy policy</a></span></div>' +
        (ui.error ? '<div class="err">' + esc(ui.error) + '</div>' : '') +
        '<div style="margin-top:14px"><button class="primary" id="saveProfile">Save &amp; continue</button></div>' +
        (S.get().profile ? '<div style="text-align:center"><button class="ghost" id="cancelEdit">Cancel</button></div>' : '') +
      '</div>';
  }

  function idleView() {
    var last = S.lastOrder();
    var lastHtml = '';
    if (last && last.status === "delivered") {
      lastHtml = '<div class="card"><div class="muted">Last order #' + pad4(last.id) + '</div>' +
        '<div style="margin-top:4px">✅ Delivered' + (last.type === "NOW" ? " in " + last.deliveredMins + " mins" : "") + '</div></div>';
    }
    return '' +
      '<div class="card">' +
        '<h2>Order from any cell</h2>' +
        '<div class="formula">=COFFEE.ORDER.NOW(2)</div><div class="muted">Within 30 minutes · NOW zones only</div>' +
        '<div class="formula" style="margin-top:12px">=COFFEE.ORDER(2)</div><div class="muted">Standard delivery · 2–4 days · anywhere we ship</div>' +
        '<div class="muted" style="margin-top:12px">Max 2 cups per order · one order at a time</div>' +
      '</div>' + lastHtml;
  }

  function orderLines(o) {
    var p = S.get().profile || {};
    var badge = o.type === "NOW"
      ? '<span class="badge">NOW · within 30 mins</span>'
      : '<span class="badge std">Standard · 2–4 days</span>';
    return '' +
      '<div class="row" style="justify-content:space-between"><h2 style="margin:0">Order #' + pad4(o.id) + '</h2><div style="flex:0 0 auto">' + badge + '</div></div>' +
      '<div style="margin-top:10px">' +
        '<div class="line"><span>Yettu Craft Coffee</span><span>' + o.qty + ' × ₹' + S.PRICE_PER_CUP + '</span></div>' +
        '<div class="line total"><span>Total</span><span>₹' + o.amount + '</span></div>' +
      '</div>' +
      '<div class="muted" style="margin-top:8px">Deliver to ' + esc(p.name) + ' · ' + esc(p.address) + ' – ' + esc(p.pincode) + '</div>';
  }

  function awaitingView(o) {
    var inline = ui.inlineCheckout
      ? '<div class="card" style="border-color:var(--clay)">' +
          '<h2>Demo checkout</h2>' +
          '<div class="muted">The payment window was blocked. In the real version this opens the payment page in a new browser tab. No real payment is taken in this demo.</div>' +
          '<div style="margin-top:12px"><button class="primary" id="inlinePay">Pay ₹' + o.amount + ' (demo)</button></div>' +
        '</div>'
      : '';
    return '' +
      '<div class="card">' + orderLines(o) +
        '<div style="margin-top:14px"><button class="primary" id="pay" ' + (ui.paying ? "disabled" : "") + '>Pay ₹' + o.amount + '</button></div>' +
        '<div class="muted" style="margin-top:8px;text-align:center">On Excel for the web, click <b>Allow</b> if Excel asks to open the payment window.</div>' +
        '<div style="text-align:center"><button class="ghost" id="cancelOrder">Cancel order</button></div>' +
      '</div>' + inline;
  }

  function paidView(o) {
    var status;
    if (o.type === "NOW") {
      var left = o.paidAt + 30 * 60000 - Date.now();
      status = left > 0
        ? '<div class="muted">🛵 Arriving in</div><div class="big" id="liveCountdown">' + mmss(left) + '</div>'
        : '<div class="big">🛵 Any moment</div>';
    } else {
      status = '<div class="big" style="font-size:20px">📦 Confirmed</div><div class="muted">Arrives in 2–4 days</div>';
    }
    return '' +
      '<div class="card">' + orderLines(o) + '</div>' +
      '<div class="card" style="text-align:center">' + status +
        '<div style="margin-top:12px"><button class="small" id="delivered">Mark delivered (demo: the courier does this)</button></div>' +
      '</div>';
  }

  function settingsView() {
    var st = S.get();
    return '' +
      '<details' + (ui.settingsOpen ? " open" : "") + ' id="settings">' +
        '<summary>Demo settings</summary>' +
        '<div class="card" style="padding:4px 14px">' +
          '<div class="toggle"><span>In a NOW delivery zone<small>Off = address is outside the 30-min zone</small></span>' +
            '<label class="switch"><input type="checkbox" id="t-zone" ' + (st.inZone ? "checked" : "") + '><span class="slider"></span></label></div>' +
          '<div class="toggle"><span>First-200 surprise (₹0)<small>Off = shows the normal payment flow</small></span>' +
            '<label class="switch"><input type="checkbox" id="t-free" ' + (st.surpriseFree ? "checked" : "") + '><span class="slider"></span></label></div>' +
          '<div class="toggle" style="border:0"><button class="ghost" id="editProfile">Edit delivery details</button>' +
            '<button class="ghost" id="resetDemo">Reset demo</button></div>' +
        '</div>' +
      '</details>' +
      '<div class="demo-tag">Demo build · no real payments or deliveries</div>';
  }

  function render() {
    var st = S.get();
    counterEl.textContent = st.counter;

    var html;
    if (!st.profile || ui.editing) {
      html = setupView();
    } else {
      var o = S.active();
      if (o && o.status === "awaiting") html = awaitingView(o);
      else if (o && o.status === "paid") html = paidView(o);
      else { ui.inlineCheckout = false; html = idleView(); }
      html += settingsView();
    }

    // Keep typed values if the setup form is re-rendered.
    captureDraft();
    app.innerHTML = html;
    bind();
  }

  function captureDraft() {
    var g = function (id) { var el = document.getElementById(id); return el ? el : null; };
    if (g("f-name")) draft.name = g("f-name").value;
    if (g("f-phone")) draft.phone = g("f-phone").value;
    if (g("f-address")) draft.address = g("f-address").value;
    if (g("f-pincode")) draft.pincode = g("f-pincode").value;
    if (g("f-consent")) draft.consent = g("f-consent").checked;
    var det = document.getElementById("settings");
    if (det) ui.settingsOpen = det.open;
  }

  // ---------- Actions ----------

  function on(id, ev, fn) { var el = document.getElementById(id); if (el) el.addEventListener(ev, fn); }

  function bind() {
    on("sendOtp", "click", function () {
      captureDraft();
      if (!/^[6-9]\d{9}$/.test(draft.phone.replace(/\s|\+91/g, ""))) { ui.error = "Enter a valid 10-digit Indian mobile number."; render(); return; }
      ui.error = ""; ui.otpSent = true; render();
    });
    on("verifyOtp", "click", function () {
      captureDraft();
      var code = document.getElementById("f-otp").value.trim();
      if (code === "1234") { ui.otpVerified = true; ui.error = ""; } else { ui.error = "Wrong code. In this demo the code is 1234."; }
      render();
    });
    on("saveProfile", "click", function () {
      captureDraft();
      if (!draft.name.trim()) return fail("Please enter your name.");
      if (!ui.otpVerified) return fail("Please verify your phone number.");
      if (draft.address.trim().length < 10) return fail("Please enter your full delivery address.");
      if (!/^\d{6}$/.test(draft.pincode.trim())) return fail("Pincode must be 6 digits.");
      if (!draft.consent) return fail("Please tick the consent box.");
      ui.error = ""; ui.editing = false;
      S.saveProfile({ name: draft.name.trim(), phone: draft.phone.trim(), address: draft.address.trim(), pincode: draft.pincode.trim() });
    });
    on("cancelEdit", "click", function () { ui.editing = false; ui.error = ""; render(); });
    on("editProfile", "click", function () {
      var p = S.get().profile || {};
      draft = { name: p.name || "", phone: p.phone || "", address: p.address || "", pincode: p.pincode || "", consent: true };
      ui.otpVerified = !!p.phone; ui.otpSent = false; ui.editing = true; render();
    });

    on("pay", "click", onPay);
    on("inlinePay", "click", function () { ui.inlineCheckout = false; S.markPaid(false); });
    on("cancelOrder", "click", function () { ui.inlineCheckout = false; S.cancelActive(); });
    on("delivered", "click", function () { S.markDelivered(); });

    on("t-zone", "change", function (e) { S.setInZone(e.target.checked); });
    on("t-free", "change", function (e) { S.setSurpriseFree(e.target.checked); });
    on("resetDemo", "click", function () { ui.inlineCheckout = false; S.resetDemo(); });
    on("settings", "toggle", function (e) { ui.settingsOpen = e.target.open; });
  }

  function fail(msg) { ui.error = msg; render(); }

  function onPay() {
    var o = S.active();
    if (!o || o.status !== "awaiting") return;

    // Surprise: the first 200 orders cost nothing. No announcement, just the reveal.
    if (S.surpriseApplies()) {
      S.markPaid(true);
      overlay.style.display = "flex";
      return;
    }
    openCheckout(o);
  }

  function openCheckout(o) {
    var url = new URL("checkout.html", window.location.href);
    url.searchParams.set("order", pad4(o.id));
    url.searchParams.set("amount", o.amount);
    url.searchParams.set("qty", o.qty);
    url.searchParams.set("type", o.type);

    if (typeof Office === "undefined" || !Office.context || !Office.context.ui) {
      ui.inlineCheckout = true; render(); return;
    }
    ui.paying = true; render();
    Office.context.ui.displayDialogAsync(url.toString(), { height: 70, width: 30 }, function (res) {
      ui.paying = false;
      if (res.status === Office.AsyncResultStatus.Failed) {
        // 12009 = user clicked "Ignore" on Excel's prompt. Fall back to an in-panel checkout.
        ui.inlineCheckout = true; render(); return;
      }
      var dialog = res.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, function (arg) {
        var msg = {};
        try { msg = JSON.parse(arg.message); } catch (e) { /* ignore */ }
        if (msg.paid) S.markPaid(false);
        dialog.close();
      });
      dialog.addEventHandler(Office.EventType.DialogEventReceived, function () { render(); });
      render();
    });
  }

  document.getElementById("closeReveal").addEventListener("click", function () { overlay.style.display = "none"; });

  // Live countdown in the panel without re-rendering the whole view.
  setInterval(function () {
    var el = document.getElementById("liveCountdown");
    var o = S.active();
    if (el && o && o.status === "paid" && o.type === "NOW") {
      el.textContent = mmss(o.paidAt + 30 * 60000 - Date.now());
    }
  }, 1000);

  S.subscribe(render);

  var diag = window.__yettuDiag || {};
  render();
  if (typeof Office !== "undefined" && Office.onReady) {
    Office.onReady(function (info) {
      diag.office = "ready ✓ (" + (info && info.host) + ", " + (info && info.platform) + ")";
      if (window.__yettuShowDiag) window.__yettuShowDiag();
      render();
    });
  } else {
    diag.office = "office.js not loaded";
  }
})();
