const http = require("node:http");
const fs = require("node:fs");
const path = require("node:path");
const os = require("node:os");

const PORT = Number(process.env.PORT || process.argv[2] || 3000);
const HOST = "0.0.0.0";
const DATA_DIR = process.env.DATA_DIR || __dirname;
fs.mkdirSync(DATA_DIR, { recursive: true });
const DATA_FILE = path.join(DATA_DIR, "orders.json");
const MENU = [
  { id: "americano", name: "아메리카노", price: 2000, temperatures: ["HOT", "ICE"], note: "고소하고 깔끔한 커피" },
  { id: "cafe-latte", name: "카페라떼", price: 3000, temperatures: ["HOT", "ICE"], note: "에스프레소와 부드러운 우유" },
  { id: "vanilla-latte", name: "바닐라라떼", price: 3500, temperatures: ["HOT", "ICE"], note: "달콤한 바닐라 향" },
  { id: "choco-latte", name: "초코라떼", price: 3000, temperatures: ["HOT", "ICE"], note: "진한 초콜릿과 우유" },
  { id: "lemon-ade", name: "레몬에이드", price: 3000, temperatures: ["ICE"], note: "상큼한 레몬 탄산 음료" },
  { id: "peach-tea", name: "복숭아 아이스티", price: 2500, temperatures: ["ICE"], note: "달콤하고 시원한 복숭아" }
];

function koreanDateKey(date) {
  const parts = new Intl.DateTimeFormat("en-CA", {
    timeZone: "Asia/Seoul",
    year: "numeric",
    month: "2-digit",
    day: "2-digit"
  }).formatToParts(date);
  const values = {};
  for (const part of parts) values[part.type] = part.value;
  return values.year + "-" + values.month + "-" + values.day;
}

function readInitialState() {
  try {
    const parsed = JSON.parse(fs.readFileSync(DATA_FILE, "utf8"));
    return { orders: Array.isArray(parsed.orders) ? parsed.orders : [] };
  } catch (error) {
    if (error.code === "ENOENT") return { orders: [] };
    throw error;
  }
}

let orders = readInitialState().orders;
let saveQueue = Promise.resolve();
const clients = new Set();

function makeSnapshot() {
  const today = koreanDateKey(new Date());
  let highestNumber = 0;
  for (const order of orders) {
    if (order.dateKey === today) highestNumber = Math.max(highestNumber, Number(order.number) || 0);
  }
  return { orders, menu: MENU, serverDate: today, nextNumber: highestNumber + 1 };
}

function persist() {
  const content = JSON.stringify({ orders }, null, 2);
  saveQueue = saveQueue.catch(function () {}).then(async function () {
    const tempFile = DATA_FILE + ".tmp";
    await fs.promises.writeFile(tempFile, content, "utf8");
    await fs.promises.rename(tempFile, DATA_FILE);
  });
  return saveQueue;
}

function sendJson(response, status, data) {
  response.writeHead(status, {
    "Content-Type": "application/json; charset=utf-8",
    "Cache-Control": "no-store",
    "Access-Control-Allow-Origin": "*"
  });
  response.end(JSON.stringify(data));
}

function sendEvent(response, snapshot) {
  response.write("event: state\n");
  response.write("data: " + JSON.stringify(snapshot) + "\n\n");
}

function broadcast() {
  const snapshot = makeSnapshot();
  for (const response of clients) sendEvent(response, snapshot);
}

function readJson(request) {
  return new Promise(function (resolve, reject) {
    let body = "";
    request.on("data", function (chunk) {
      body += chunk;
      if (body.length > 1000000) {
        reject(new Error("요청이 너무 큽니다."));
        request.destroy();
      }
    });
    request.on("end", function () {
      try {
        resolve(JSON.parse(body || "{}"));
      } catch {
        reject(new Error("요청 내용을 읽을 수 없습니다."));
      }
    });
    request.on("error", reject);
  });
}

function clientError(response, message, status) {
  sendJson(response, status || 400, { error: message });
}

async function handleApi(request, response, pathname) {
  if (request.method === "GET" && pathname === "/api/state") {
    return sendJson(response, 200, makeSnapshot());
  }

  if (request.method === "GET" && pathname === "/api/events") {
    response.writeHead(200, {
      "Content-Type": "text/event-stream; charset=utf-8",
      "Cache-Control": "no-cache, no-transform",
      "Connection": "keep-alive",
      "Access-Control-Allow-Origin": "*"
    });
    response.write("retry: 3000\n\n");
    clients.add(response);
    sendEvent(response, makeSnapshot());
    response.on("close", function () {
      clients.delete(response);
    });
    return;
  }

  if (request.method === "POST" && pathname === "/api/orders") {
    let body;
    try {
      body = await readJson(request);
    } catch (error) {
      return clientError(response, error.message, 400);
    }

    if (!Array.isArray(body.items) || body.items.length < 1 || body.items.length > 12) {
      return clientError(response, "주문 메뉴를 확인해 주세요.", 400);
    }

    const items = [];
    for (const item of body.items) {
      const menuItem = MENU.find(function (entry) { return entry.id === item.menuId; });
      const temperature = item.temperature;
      const quantity = Number(item.quantity);
      if (!menuItem || !menuItem.temperatures.includes(temperature) || !Number.isInteger(quantity) || quantity < 1 || quantity > 20) {
        return clientError(response, "메뉴, 온도, 수량을 다시 확인해 주세요.", 400);
      }
      items.push({
        menuId: menuItem.id,
        name: menuItem.name,
        price: menuItem.price,
        temperature,
        quantity
      });
    }

    const today = koreanDateKey(new Date());
    let highestNumber = 0;
    for (const order of orders) {
      if (order.dateKey === today) highestNumber = Math.max(highestNumber, Number(order.number) || 0);
    }
    const order = {
      id: Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 9),
      number: highestNumber + 1,
      dateKey: today,
      items,
      status: "waiting",
      createdAt: new Date().toISOString(),
      completedAt: null
    };
    orders.push(order);
    try {
      await persist();
    } catch (error) {
      orders = orders.filter(function (entry) { return entry.id !== order.id; });
      return clientError(response, "주문을 저장하지 못했습니다. 서버 저장 공간을 확인해 주세요.", 500);
    }
    broadcast();
    return sendJson(response, 201, { order, state: makeSnapshot() });
  }

  const actionMatch = pathname.match(/^\/api\/orders\/([^/]+)\/(complete|restore)$/);
  if (request.method === "POST" && actionMatch) {
    const order = orders.find(function (entry) { return entry.id === decodeURIComponent(actionMatch[1]); });
    if (!order) return clientError(response, "주문을 찾을 수 없습니다. 새로고침해 주세요.", 404);

    const previousStatus = order.status;
    const previousCompletedAt = order.completedAt;
    if (actionMatch[2] === "complete") {
      if (order.status !== "waiting") return clientError(response, "이미 완료된 주문입니다.", 409);
      order.status = "completed";
      order.completedAt = new Date().toISOString();
    } else {
      if (order.status !== "completed") return clientError(response, "복구할 완료 주문이 아닙니다.", 409);
      order.status = "waiting";
      order.completedAt = null;
    }

    try {
      await persist();
    } catch (error) {
      order.status = previousStatus;
      order.completedAt = previousCompletedAt;
      return clientError(response, "변경 사항을 저장하지 못했습니다.", 500);
    }
    broadcast();
    return sendJson(response, 200, { state: makeSnapshot() });
  }

  return sendJson(response, 404, { error: "요청한 주소를 찾을 수 없습니다." });
}

function contentType(filePath) {
  if (filePath.endsWith(".html")) return "text/html; charset=utf-8";
  if (filePath.endsWith(".css")) return "text/css; charset=utf-8";
  if (filePath.endsWith(".js")) return "text/javascript; charset=utf-8";
  if (filePath.endsWith(".webmanifest")) return "application/manifest+json; charset=utf-8";
  if (filePath.endsWith(".svg")) return "image/svg+xml";
  return "application/octet-stream";
}

const server = http.createServer(async function (request, response) {
  const parsedUrl = new URL(request.url, "http://localhost");
  if (parsedUrl.pathname.startsWith("/api/")) {
    try {
      await handleApi(request, response, parsedUrl.pathname);
    } catch (error) {
      if (!response.headersSent) clientError(response, "서버에서 요청을 처리하지 못했습니다.", 500);
      else response.end();
      console.error(error);
    }
    return;
  }

  const requestedPath = parsedUrl.pathname === "/" ? "index.html" : parsedUrl.pathname.slice(1);
  const safePath = path.resolve(__dirname, requestedPath);
  if (!safePath.startsWith(path.resolve(__dirname) + path.sep)) {
    return sendJson(response, 403, { error: "접근할 수 없는 경로입니다." });
  }
  fs.readFile(safePath, function (error, data) {
    if (error) return sendJson(response, 404, { error: "파일을 찾을 수 없습니다." });
    response.writeHead(200, {
      "Content-Type": contentType(safePath),
      "Cache-Control": safePath.endsWith("index.html") ? "no-cache" : "public, max-age=3600"
    });
    response.end(data);
  });
});

server.listen(PORT, HOST, function () {
  console.log("");
  console.log("교육용 카페 실습 키오스크 서버가 실행 중입니다.");
  console.log("이 컴퓨터에서: http://localhost:" + PORT);
  const addresses = [];
  const interfaces = os.networkInterfaces();
  for (const name of Object.keys(interfaces)) {
    for (const address of interfaces[name] || []) {
      if (address.family === "IPv4" && !address.internal) addresses.push("http://" + address.address + ":" + PORT);
    }
  }
  if (addresses.length) {
    console.log("같은 Wi-Fi의 태블릿에서 아래 주소를 사용하세요:");
    for (const address of addresses) console.log("  " + address + "/?view=order  (주문 태블릿)");
    for (const address of addresses) console.log("  " + address + "/?view=kitchen  (조리 현황 태블릿)");
  }
  console.log("");
});
