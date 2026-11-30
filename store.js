/*
 * Yettu Coffee for Excel - DEMO shared state.
 * Stands in for the real server: profile, orders, the "one order at a time" rule,
 * and the unlabelled free-cups counter. Everything lives in this browser only.
 */
(function (global) {
  "use strict";

  var KEY = "yettuDemo.v1";
  var PRICE_PER_CUP = 149;      // demo price in INR
  var FREE_LIMIT = 200;         // first 200 orders are a surprise ₹0
  var COUNTER_START = 36;       // demo seed so the counter looks "live"

  function defaults() {
    return {
      profile: null,            // { name, phone, address, pincode }
      inZone: true,             // demo toggle: is the address inside a NOW zone?
      surpriseFree: true,       // demo toggle: is the ₹0 surprise still running?
      seq: 426,                 // next order becomes #0427
      counter: COUNTER_START,   // free cups delivered (no label shown to users)
      freeClaimed: 0,
      orders: {},               // id -> order
      activeId: null,           // the one order that is awaiting payment or on its way
      cells: {}                 // "Sheet1!B2" -> { role: "owner" | "copy", orderId }
    };
  }

  function load() {
    try {
      var raw = global.localStorage.getItem(KEY);
      if (!raw) return defaults();
      var parsed = JSON.parse(raw);
      var base = defaults();
      for (var k in parsed) base[k] = parsed[k];
      return base;
    } catch (e) {
      return defaults();
    }
  }

  var state = load();
  var subscribers = [];
  var emitScheduled = false;

  function save() {
    try { global.localStorage.setItem(KEY, JSON.stringify(state)); } catch (e) { /* storage may be unavailable */ }
  }

  function notify() {
    emitScheduled = false;
    for (var i = 0; i < subscribers.length; i++) {
      try { subscribers[i](); } catch (e) { /* keep going */ }
    }
  }

  // Save now, notify listeners asynchronously (avoids re-entrancy while Excel is calculating).
  function emit() {
    save();
    if (!emitScheduled) {
      emitScheduled = true;
      setTimeout(notify, 0);
    }
  }

  // Keep several Excel tabs in sync.
  try {
    global.addEventListener("storage", function (ev) {
      if (ev.key === KEY) { state = load(); notify(); }
    });
  } catch (e) { /* ignore */ }

  function activeOrder() {
    if (state.activeId == null) return null;
    var o = state.orders[state.activeId];
    if (o && (o.status === "awaiting" || o.status === "paid")) return o;
    return null;
  }

  var Store = {
    PRICE_PER_CUP: PRICE_PER_CUP,
    FREE_LIMIT: FREE_LIMIT,

    get: function () { return state; },
    subscribe: function (fn) { subscribers.push(fn); },
    order: function (id) { return state.orders[id] || null; },
    cell: function (address) { return state.cells[address] || null; },
    active: activeOrder,

    saveProfile: function (p) { state.profile = p; emit(); },
    clearProfile: function () { state.profile = null; emit(); },
    setInZone: function (v) { state.inZone = !!v; emit(); },
    setSurpriseFree: function (v) { state.surpriseFree = !!v; emit(); },

    surpriseApplies: function () {
      return state.surpriseFree && state.freeClaimed < FREE_LIMIT;
    },

    /*
     * Called by a formula cell. Each cell is single-use:
     *  - the first cell to run while no order is active becomes the "owner" and creates the order
     *  - any other cell (dragged copies, duplicates) becomes a "copy" and only shows status
     * Returns { cell, created } or { blocked: "zone" }.
     */
    claim: function (address, type, qty) {
      var c = state.cells[address];
      if (c) {
        var existing = state.orders[c.orderId];
        // Owner edited the formula before paying: update the pending order.
        if (c.role === "owner" && existing && existing.status === "awaiting" &&
            (existing.qty !== qty || existing.type !== type)) {
          if (type === "NOW" && !state.inZone) return { blocked: "zone" };
          existing.qty = qty;
          existing.type = type;
          existing.amount = qty * PRICE_PER_CUP;
          emit();
        }
        return { cell: c, created: false };
      }

      var act = activeOrder();
      if (act) {
        c = { role: "copy", orderId: act.id };
        state.cells[address] = c;
        emit();
        return { cell: c, created: false };
      }

      if (type === "NOW" && !state.inZone) return { blocked: "zone" };

      var id = ++state.seq;
      state.orders[id] = {
        id: id, type: type, qty: qty, amount: qty * PRICE_PER_CUP,
        status: "awaiting", createdAt: Date.now(), owner: address
      };
      state.activeId = id;
      c = { role: "owner", orderId: id };
      state.cells[address] = c;
      emit();
      return { cell: c, created: true };
    },

    markPaid: function (free) {
      var o = activeOrder();
      if (!o || o.status !== "awaiting") return;
      o.status = "paid";
      o.paidAt = Date.now();
      o.free = !!free;
      if (free) state.freeClaimed += 1;
      emit();
    },

    // Demo stand-in for the courier's "delivered" notification.
    markDelivered: function () {
      var o = activeOrder();
      if (!o || o.status !== "paid") return;
      o.status = "delivered";
      o.deliveredAt = Date.now();
      o.deliveredMins = o.type === "NOW" ? 14 + Math.floor(Math.random() * 9) : null;
      if (o.free) state.counter += o.qty;
      state.activeId = null;
      emit();
    },

    cancelActive: function () {
      var o = activeOrder();
      if (!o || o.status !== "awaiting") return;
      o.status = "cancelled";
      state.activeId = null;
      emit();
    },

    // Clears orders, cells and the counter; keeps delivery details and toggles.
    resetDemo: function () {
      var keep = { profile: state.profile, inZone: state.inZone, surpriseFree: state.surpriseFree };
      state = defaults();
      state.profile = keep.profile;
      state.inZone = keep.inZone;
      state.surpriseFree = keep.surpriseFree;
      emit();
    },

    lastOrder: function () {
      var ids = Object.keys(state.orders).map(Number);
      if (!ids.length) return null;
      return state.orders[Math.max.apply(null, ids)];
    }
  };

  global.YettuStore = Store;
})(typeof window !== "undefined" ? window : globalThis);
