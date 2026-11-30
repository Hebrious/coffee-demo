/*
 * Yettu Coffee for Excel - DEMO custom functions
 *   =COFFEE.ORDER(qty)      standard delivery
 *   =COFFEE.ORDER.NOW(qty)  30-minute delivery, NOW zones only
 * Both are streaming functions, so the cell keeps updating (countdown, delivered, etc.).
 */
/* global CustomFunctions, Office */
(function (global) {
  "use strict";

  if (global.__yettuFunctionsLoaded) return;
  if (!global.YettuStore) {
    if (global.__yettuDiag) global.__yettuDiag.functions = "FAILED: store.js did not load";
    return;
  }
  global.__yettuFunctionsLoaded = true;

  var S = global.YettuStore;
  var listeners = [];

  function runAll() {
    for (var i = 0; i < listeners.length; i++) {
      try { listeners[i](); } catch (e) { /* keep going */ }
    }
  }
  setInterval(runAll, 1000);
  S.subscribe(runAll);

  function pad4(n) { return ("0000" + n).slice(-4); }
  function mmss(ms) {
    var s = Math.max(0, Math.ceil(ms / 1000));
    var m = Math.floor(s / 60), r = s % 60;
    return (m < 10 ? "0" : "") + m + ":" + (r < 10 ? "0" : "") + r;
  }
  function cups(q) { return q === 1 ? "1 cup" : q + " cups"; }

  function qtyError(qty) {
    if (typeof qty !== "number" || !isFinite(qty) || qty !== Math.floor(qty) || qty < 1) {
      return "⚠️ Order 1 or 2 cups, e.g. =COFFEE.ORDER.NOW(2)";
    }
    if (qty > 2) return "⚠️ Max 2 cups per order ☕";
    return null;
  }

  function zoneMsg(qty) {
    return "📍 NOW isn't in your area yet · use =COFFEE.ORDER(" + qty + ")";
  }

  function display(cell) {
    var o = S.order(cell.orderId);
    if (!o) return "↺ Demo was reset · type the formula in a new cell";
    var num = "#" + pad4(o.id);

    if (cell.role === "copy") {
      if (o.status === "awaiting") return "↳ Order " + num + " is waiting for payment · one order at a time";
      if (o.status === "paid") return "↳ Order " + num + " is on its way · one order at a time";
      if (o.status === "delivered") return "↳ Order " + num + " was delivered · type the formula in a new cell to order again";
      return "↳ Order " + num + " was cancelled · type the formula in a new cell";
    }

    if (o.status === "awaiting") {
      return "☕ " + cups(o.qty) + " · ₹" + o.amount + " · click Pay in the Yettu panel";
    }
    if (o.status === "paid") {
      if (o.type === "NOW") {
        var left = o.paidAt + 30 * 60000 - Date.now();
        return left > 0
          ? "🛵 Arriving in " + mmss(left) + " · Yettu " + num
          : "🛵 Arriving any moment · Yettu " + num;
      }
      return "📦 Confirmed · arrives in 2–4 days · Yettu " + num;
    }
    if (o.status === "delivered") {
      return o.type === "NOW"
        ? "✅ Delivered in " + o.deliveredMins + " mins · Yettu " + num
        : "✅ Delivered · Yettu " + num;
    }
    return "✖ Order " + num + " cancelled · type the formula in a new cell to order again";
  }

  function showPane() {
    try {
      if (typeof Office !== "undefined" && Office.addin && Office.addin.showAsTaskpane) {
        Office.addin.showAsTaskpane().catch(function () {});
      }
    } catch (e) { /* not available on this platform */ }
  }

  function make(type) {
    return function (qty, invocation) {
      var address = invocation.address || ("unknown-" + Math.random());
      var err = qtyError(qty);
      if (err) { invocation.setResult(err); return; }

      var mode, staticText = null, last = null;

      function tryClaim() {
        var r = S.claim(address, type, qty);
        if (r.blocked === "zone") { mode = "static"; staticText = zoneMsg(qty); return; }
        mode = "live";
        if (r.created) showPane();
      }

      var st = S.get();
      if (S.cell(address)) {
        tryClaim();
      } else if (!st.profile) {
        mode = "setup";
        showPane();
      } else if (type === "NOW" && !st.inZone) {
        mode = "static";
        staticText = zoneMsg(qty);
      } else {
        tryClaim();
      }

      function update() {
        var text;
        if (mode === "setup") {
          var now = S.get();
          if (now.profile) {
            if (type === "NOW" && !now.inZone) { mode = "static"; staticText = zoneMsg(qty); }
            else tryClaim();
          } else {
            text = "☕ Set up first · click Yettu Coffee on the Home tab";
          }
        }
        if (mode === "static") text = staticText;
        else if (mode === "live") {
          var c = S.cell(address);
          text = c ? display(c) : "↺ Demo was reset · type the formula in a new cell";
        }
        if (text !== last) { last = text; invocation.setResult(text); }
      }

      listeners.push(update);
      invocation.onCanceled = function () {
        var i = listeners.indexOf(update);
        if (i >= 0) listeners.splice(i, 1);
      };
      update();
    };
  }

  var diag = global.__yettuDiag || {};
  try {
    if (typeof CustomFunctions !== "undefined") {
      CustomFunctions.associate("ORDER", make("STD"));
      CustomFunctions.associate("ORDER.NOW", make("NOW"));
      diag.functions = "registered ✓";
    } else {
      diag.functions = "CustomFunctions not available here";
    }
  } catch (e) {
    diag.functions = "FAILED: " + (e && e.message ? e.message : e);
  }
  if (global.__yettuShowDiag) global.__yettuShowDiag();
})(typeof window !== "undefined" ? window : globalThis);
