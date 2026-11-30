(function () {
  "use strict";

  const byId = function (id) { return document.getElementById(id); };
  const elements = {
    orderView: byId("orderView"),
    kitchenView: byId("kitchenView"),
    orderModeLink: byId("orderModeLink"),
    kitchenModeLink: byId("kitchenModeLink"),
    connectionPill: byId("connectionPill"),
    settingsButton: byId("settingsButton"),
    menuGrid: byId("menuGrid"),
    menuCount: byId("menuCount"),
    cartItems: byId("cartItems"),
    cartEmpty: byId("cartEmpty"),
    cartCount: byId("cartCount"),
    cartTotal: byId("cartTotal"),
    submitAmount: byId("submitAmount"),
    submitOrderButton: byId("submitOrderButton"),
    orderSuccess: byId("orderSuccess"),
    successDetails: byId("successDetails"),
    dismissSuccess: byId("dismissSuccess"),
    orderBoard: byId("orderBoard"),
    waitingCount: byId("waitingCount"),
    todayLabel: byId("todayLabel"),
    completeDialog: byId("completeDialog"),
    dialogOrderSummary: byId("dialogOrderSummary"),
    cancelComplete: byId("cancelComplete"),
    confirmComplete: byId("confirmComplete"),
    settingsDialog: byId("settingsDialog"),
    closeSettings: byId("closeSettings"),
    completedList: byId("completedList"),
    completedCount: byId("completedCount"),
    toast: byId("toast")
  };

  const view = new URLSearchParams(window.location.search).get("view") === "kitchen" ? "kitchen" : "order";
  const cart = [];
  const selectedTemperature = {};
  let snapshot = { orders: [], menu: [], serverDate: "", nextNumber: 1 };
  let pendingOrderId = null;
  let toastTimer = null;
  let successTimer = null;

  if (view === "kitchen") {
    elements.orderView.hidden = true;
    elements.kitchenView.hidden = false;
    elements.kitchenModeLink.classList.add("active");
    elements.kitchenModeLink.setAttribute("aria-current", "page");
  } else {
    elements.orderView.hidden = false;
    elements.kitchenView.hidden = true;
    elements.orderModeLink.classList.add("active");
    elements.orderModeLink.setAttribute("aria-current", "page");
  }

  function money(value) {
    return "₩" + Number(value).toLocaleString("ko-KR");
  }

  function formattedOrderNumber(number) {
    return String(number).padStart(3, "0");
  }

  function itemSummary(order) {
    return order.items.map(function (item) {
      return item.name + " " + item.temperature + " ×" + item.quantity;
    }).join(" · ");
  }

  function itemCount(order) {
    return order.items.reduce(function (sum, item) { return sum + item.quantity; }, 0);
  }

  function timeLabel(value) {
    if (!value) return "";
    return new Date(value).toLocaleTimeString("ko-KR", { hour: "2-digit", minute: "2-digit", hour12: true });
  }

  function setConnection(connected) {
    elements.connectionPill.classList.toggle("connected", connected);
    elements.connectionPill.classList.toggle("disconnected", !connected);
    elements.connectionPill.querySelector("span").textContent = connected ? "실시간 연결됨" : "서버 연결 끊김";
    elements.connectionPill.setAttribute("aria-label", connected ? "서버 실시간 연결됨" : "서버 연결이 끊겼습니다");
  }

  async function api(path, options) {
    const response = await fetch(path, Object.assign({
      cache: "no-store",
      headers: { "Content-Type": "application/json" }
    }, options || {}));
    let result;
    try {
      result = await response.json();
    } catch {
      throw new Error("서버 응답을 읽지 못했습니다.");
    }
    if (!response.ok) throw new Error(result.error || "요청을 처리하지 못했습니다.");
    return result;
  }

  function acceptSnapshot(nextSnapshot) {
    snapshot = nextSnapshot;
    renderKitchen();
    renderCompletedOrders();
    if (snapshot.menu && snapshot.menu.length) {
      renderMenu();
      renderCart();
    }
  }

  function startLiveSync() {
    const eventSource = new EventSource("/api/events");
    eventSource.onopen = function () { setConnection(true); };
    eventSource.addEventListener("state", function (event) {
      try {
        acceptSnapshot(JSON.parse(event.data));
      } catch {
        showToast("새 주문 정보를 읽지 못했어요. 화면을 새로고침해 주세요.");
      }
    });
    eventSource.onerror = function () { setConnection(false); };

    window.setInterval(async function () {
      if (!navigator.onLine) {
        setConnection(false);
        return;
      }
      try {
        const current = await api("/api/state");
        acceptSnapshot(current);
        if (eventSource.readyState === EventSource.OPEN) setConnection(true);
      } catch {
        setConnection(false);
      }
    }, 20000);
  }

  async function loadInitialState() {
    try {
      acceptSnapshot(await api("/api/state"));
      setConnection(true);
      startLiveSync();
    } catch (error) {
      setConnection(false);
      elements.menuGrid.innerHTML = '<div class="menu-load-error">서버에 연결할 수 없어요.<br>주소와 네트워크 연결을 확인해 주세요.</div>';
      elements.orderBoard.innerHTML = '<div class="empty-board"><span class="empty-board-icon">⌁</span><strong>서버에 연결할 수 없어요</strong><p>서버가 실행 중인지, 두 기기가 같은 Wi-Fi인지 확인해 주세요.</p></div>';
      elements.menuCount.textContent = "연결을 확인해 주세요";
      showToast(error.message);
      window.setTimeout(loadInitialState, 5000);
    }
  }

  function cartKey(menuId, temperature) {
    return menuId + ":" + temperature;
  }

  function renderMenu() {
    if (!snapshot.menu || !snapshot.menu.length) return;
    elements.menuCount.textContent = snapshot.menu.length + "가지 메뉴";
    const icons = {
      "americano": ["☕", "coffee"],
      "cafe-latte": ["🥛", "milk"],
      "vanilla-latte": ["🍦", "sweet"],
      "choco-latte": ["🍫", "sweet"],
      "lemon-ade": ["🍋", "fruit"],
      "peach-tea": ["🍑", "fruit"]
    };
    elements.menuGrid.innerHTML = snapshot.menu.map(function (item) {
      const available = item.temperatures;
      const selected = selectedTemperature[item.id] || (available.includes("ICE") ? "ICE" : "HOT");
      const icon = icons[item.id] || ["☕", "coffee"];
      const added = cart.filter(function (line) { return line.menuId === item.id; }).reduce(function (sum, line) { return sum + line.quantity; }, 0);
      const picker = available.length === 1
        ? '<span class="only-ice-label">ICE ONLY</span>'
        : '<div class="temperature-picker" role="group" aria-label="' + item.name + ' 온도 선택">' +
          '<button class="temperature-button hot ' + (selected === "HOT" ? "active" : "") + '" data-action="temperature" data-menu-id="' + item.id + '" data-temperature="HOT" type="button" aria-pressed="' + (selected === "HOT") + '">HOT</button>' +
          '<button class="temperature-button ice ' + (selected === "ICE" ? "active" : "") + '" data-action="temperature" data-menu-id="' + item.id + '" data-temperature="ICE" type="button" aria-pressed="' + (selected === "ICE") + '">ICE</button></div>';
      return '<article class="menu-card">' +
        (added ? '<span class="added-badge">' + added + ' 담김</span>' : "") +
        '<div class="menu-card-top"><span class="drink-art ' + icon[1] + '" aria-hidden="true">' + icon[0] + '</span><span class="menu-price">' + money(item.price) + ' <small>원</small></span></div>' +
        '<div class="menu-info"><h3>' + item.name + '</h3><p>' + item.note + '</p></div>' +
        '<div class="menu-card-bottom">' + picker +
        '<button class="add-button" data-action="add" data-menu-id="' + item.id + '" type="button" aria-label="' + item.name + ' 담기">+</button></div>' +
        '</article>';
    }).join("");
  }

  function renderCart() {
    const totalQuantity = cart.reduce(function (sum, item) { return sum + item.quantity; }, 0);
    let totalPrice = 0;
    const menuById = new Map(snapshot.menu.map(function (item) { return [item.id, item]; }));
    cart.forEach(function (line) {
      const menuItem = menuById.get(line.menuId);
      if (menuItem) totalPrice += menuItem.price * line.quantity;
    });

    elements.cartCount.textContent = String(totalQuantity);
    elements.cartTotal.textContent = money(totalPrice);
    elements.submitAmount.textContent = money(totalPrice);
    elements.submitOrderButton.disabled = totalQuantity === 0;
    elements.cartEmpty.hidden = cart.length > 0;
    elements.cartItems.hidden = cart.length === 0;
    elements.cartItems.innerHTML = cart.map(function (line) {
      const menuItem = menuById.get(line.menuId);
      if (!menuItem) return "";
      const tempClass = line.temperature === "HOT" ? "hot" : "ice";
      return '<div class="cart-line">' +
        '<div class="cart-line-main"><div class="cart-line-title"><strong>' + menuItem.name + '</strong><span class="temp-tag ' + tempClass + '">' + line.temperature + '</span></div>' +
        '<span class="cart-line-price">' + money(menuItem.price * line.quantity) + '</span></div>' +
        '<div class="quantity-control"><button type="button" data-action="decrease" data-key="' + cartKey(line.menuId, line.temperature) + '" aria-label="수량 줄이기">−</button><span>' + line.quantity + '</span><button type="button" data-action="increase" data-key="' + cartKey(line.menuId, line.temperature) + '" aria-label="수량 늘리기">+</button></div>' +
        '</div>';
    }).join("");
    renderMenu();
  }

  function addToCart(menuId, temperature) {
    const menuItem = snapshot.menu.find(function (item) { return item.id === menuId; });
    if (!menuItem || !menuItem.temperatures.includes(temperature)) return;
    const line = cart.find(function (entry) { return entry.menuId === menuId && entry.temperature === temperature; });
    if (line) line.quantity += 1;
    else cart.push({ menuId, temperature, quantity: 1 });
    elements.orderSuccess.hidden = true;
    renderCart();
  }

  function changeQuantity(key, amount) {
    const line = cart.find(function (entry) { return cartKey(entry.menuId, entry.temperature) === key; });
    if (!line) return;
    line.quantity += amount;
    if (line.quantity <= 0) cart.splice(cart.indexOf(line), 1);
    renderCart();
  }

  function renderKitchen() {
    const waiting = snapshot.orders.filter(function (order) { return order.status === "waiting"; })
      .sort(function (a, b) { return a.number - b.number; });
    elements.waitingCount.textContent = String(waiting.length);
    if (snapshot.serverDate) {
      const parts = snapshot.serverDate.split("-");
      const date = new Date(parts[0] + "-" + parts[1] + "-" + parts[2] + "T00:00:00+09:00");
      const weekday = new Intl.DateTimeFormat("ko-KR", { timeZone: "Asia/Seoul", weekday: "short" }).format(date);
      elements.todayLabel.textContent = parts[0] + "년 " + Number(parts[1]) + "월 " + Number(parts[2]) + "일 (" + weekday + ")";
    }
    if (!waiting.length) {
      elements.orderBoard.innerHTML = '<div class="empty-board"><span class="empty-board-icon">☕</span><strong>지금은 대기 중인 주문이 없어요</strong><p>새 주문은 이 화면에 자동으로 표시됩니다.</p></div>';
      return;
    }
    elements.orderBoard.innerHTML = waiting.map(function (order) {
      const lines = order.items.map(function (item) {
        const tempClass = item.temperature === "HOT" ? "hot" : "ice";
        return '<div class="order-line"><div class="order-line-name"><span class="temp-tag ' + tempClass + '">' + item.temperature + '</span><strong>' + item.name + '</strong></div><span class="order-line-qty">× ' + item.quantity + '</span></div>';
      }).join("");
      return '<article class="order-card">' +
        '<header class="order-card-header"><div class="order-number-wrap"><span class="order-number-mark">#' + formattedOrderNumber(order.number) + '</span><div class="order-number-copy"><span>ORDER NUMBER</span><strong>주문 #' + formattedOrderNumber(order.number) + '</strong></div></div><time class="order-time">' + timeLabel(order.createdAt) + '</time></header>' +
        '<div class="order-lines">' + lines + '</div>' +
        '<button class="complete-button" data-action="complete" data-order-id="' + order.id + '" type="button"><span>✓</span> 조리 완료</button>' +
        '</article>';
    }).join("");
  }

  function renderCompletedOrders() {
    const completed = snapshot.orders.filter(function (order) { return order.status === "completed"; })
      .sort(function (a, b) { return new Date(b.completedAt || b.createdAt) - new Date(a.completedAt || a.createdAt); });
    elements.completedCount.textContent = completed.length + "건";
    if (!completed.length) {
      elements.completedList.innerHTML = '<div class="settings-empty"><span>✓</span><strong>완료된 주문이 아직 없어요</strong><small>완료 처리된 주문이 이곳에 보관됩니다.</small></div>';
      return;
    }
    elements.completedList.innerHTML = completed.map(function (order) {
      return '<div class="completed-card"><span class="completed-number">#' + formattedOrderNumber(order.number) + '</span>' +
        '<div class="completed-detail"><strong>' + itemSummary(order) + '</strong><span>주문 #' + formattedOrderNumber(order.number) + ' · ' + timeLabel(order.completedAt) + ' 완료</span></div>' +
        '<button class="restore-button" data-action="restore" data-order-id="' + order.id + '" type="button">↶ 복구</button></div>';
    }).join("");
  }

  function showToast(message) {
    elements.toast.textContent = message;
    elements.toast.classList.add("visible");
    window.clearTimeout(toastTimer);
    toastTimer = window.setTimeout(function () { elements.toast.classList.remove("visible"); }, 3000);
  }

  function showSuccess(order) {
    const count = itemCount(order);
    elements.successDetails.textContent = "주문 #" + formattedOrderNumber(order.number) + " · " + count + "잔을 준비하고 있어요.";
    elements.orderSuccess.hidden = false;
    window.clearTimeout(successTimer);
    successTimer = window.setTimeout(function () { elements.orderSuccess.hidden = true; }, 6500);
  }

  async function submitOrder() {
    if (!cart.length || elements.submitOrderButton.disabled) return;
    elements.submitOrderButton.disabled = true;
    elements.submitOrderButton.querySelector("span").textContent = "접수 중...";
    try {
      const result = await api("/api/orders", {
        method: "POST",
        body: JSON.stringify({ items: cart.map(function (item) {
          return { menuId: item.menuId, temperature: item.temperature, quantity: item.quantity };
        }) })
      });
      cart.splice(0, cart.length);
      acceptSnapshot(result.state);
      renderCart();
      showSuccess(result.order);
    } catch (error) {
      showToast(error.message);
    } finally {
      elements.submitOrderButton.querySelector("span").textContent = "주문하기";
      renderCart();
    }
  }

  function openCompleteDialog(orderId) {
    const order = snapshot.orders.find(function (entry) { return entry.id === orderId && entry.status === "waiting"; });
    if (!order) return;
    pendingOrderId = orderId;
    elements.dialogOrderSummary.innerHTML = '<strong>주문 #' + formattedOrderNumber(order.number) + '</strong><span>' + itemSummary(order) + '</span>';
    elements.confirmComplete.disabled = false;
    elements.confirmComplete.textContent = "네, 완료했어요";
    elements.completeDialog.showModal();
  }

  async function completeOrder() {
    if (!pendingOrderId) return;
    const orderId = pendingOrderId;
    elements.confirmComplete.disabled = true;
    elements.confirmComplete.textContent = "처리 중...";
    try {
      await api("/api/orders/" + encodeURIComponent(orderId) + "/complete", { method: "POST", body: "{}" });
      elements.completeDialog.close();
      pendingOrderId = null;
      showToast("주문을 완료 처리했어요. 설정에서 다시 복구할 수 있어요.");
    } catch (error) {
      showToast(error.message);
      elements.confirmComplete.disabled = false;
      elements.confirmComplete.textContent = "네, 완료했어요";
    }
  }

  async function restoreOrder(orderId) {
    try {
      await api("/api/orders/" + encodeURIComponent(orderId) + "/restore", { method: "POST", body: "{}" });
      showToast("주문을 대기 목록으로 복구했어요.");
    } catch (error) {
      showToast(error.message);
    }
  }

  elements.menuGrid.addEventListener("click", function (event) {
    const button = event.target.closest("button[data-action]");
    if (!button) return;
    const menuId = button.dataset.menuId;
    if (button.dataset.action === "temperature") {
      selectedTemperature[menuId] = button.dataset.temperature;
      renderMenu();
    } else if (button.dataset.action === "add") {
      const menuItem = snapshot.menu.find(function (item) { return item.id === menuId; });
      const temperature = selectedTemperature[menuId] || (menuItem && menuItem.temperatures.includes("ICE") ? "ICE" : "HOT");
      addToCart(menuId, temperature);
    }
  });

  elements.cartItems.addEventListener("click", function (event) {
    const button = event.target.closest("button[data-action]");
    if (!button) return;
    changeQuantity(button.dataset.key, button.dataset.action === "increase" ? 1 : -1);
  });

  elements.orderBoard.addEventListener("click", function (event) {
    const button = event.target.closest("button[data-action='complete']");
    if (button) openCompleteDialog(button.dataset.orderId);
  });

  elements.completedList.addEventListener("click", function (event) {
    const button = event.target.closest("button[data-action='restore']");
    if (button) restoreOrder(button.dataset.orderId);
  });

  elements.submitOrderButton.addEventListener("click", submitOrder);
  elements.settingsButton.addEventListener("click", function () {
    renderCompletedOrders();
    elements.settingsDialog.showModal();
  });
  elements.closeSettings.addEventListener("click", function () { elements.settingsDialog.close(); });
  elements.cancelComplete.addEventListener("click", function () {
    elements.completeDialog.close();
    pendingOrderId = null;
  });
  elements.confirmComplete.addEventListener("click", completeOrder);
  elements.dismissSuccess.addEventListener("click", function () { elements.orderSuccess.hidden = true; });
  elements.settingsDialog.addEventListener("click", function (event) {
    if (event.target === elements.settingsDialog) elements.settingsDialog.close();
  });

  window.addEventListener("online", function () { setConnection(true); });
  window.addEventListener("offline", function () { setConnection(false); });
  loadInitialState();
})();
