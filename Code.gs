/**
 * Warp Backend — Google Apps Script + Google Sheets
 * วิธีใช้:
 * 1. ก๊อปโค้ดทั้งหมดนี้ไปวางทับในไฟล์ รหัส.gs
 * 2. กด Save (Ctrl+S)
 * 3. เลือกฟังก์ชัน setupProject ด้านบน แล้วกด "เรียกใช้ (Run)" 1 ครั้ง (กดอนุญาตสิทธิ์ให้เรียบร้อย)
 * 4. กด "การทำให้ใช้งานได้ (Deploy)" -> "การทำให้ใช้งานได้ใหม่ (New deployment)"
 *    - ประเภท: เว็บแอป (Web app)
 *    - เรียกใช้ในฐานะ: ฉัน (Me)
 *    - ผู้ที่มีสิทธิ์เข้าถึง: ทุกคน (Anyone)
 * 5. คัดลอก URL เว็บแอป (ลงท้ายด้วย /exec) ไปวางในไฟล์ config.js
 */

const SHEET_PRODUCTS = 'Products';
const SHEET_USERS = 'Users';
const SHEET_SESSIONS = 'Sessions';
const SHEET_ORDERS = 'Orders';

const PRODUCT_HEADERS = [
  'id', 'category', 'brand', 'badge', 'name', 'price',
  'img', 'images', 'imgFit', 'imgBlend', 'imgScale',
  'desc', 'links', 'sizeChart'
];

const USER_HEADERS = ['email', 'name', 'passwordHash', 'salt', 'role', 'createdAt'];
const SESSION_HEADERS = ['token', 'email', 'role', 'name', 'expiresAt'];
const ORDER_HEADERS = ['orderId', 'createdAt', 'customerName', 'phone', 'address', 'items', 'total', 'status'];

// ==========================================
// Setup & Seed (รันครั้งแรก 1 ครั้ง)
// ==========================================
function setupProject() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet(ss, SHEET_PRODUCTS, PRODUCT_HEADERS);
  ensureSheet(ss, SHEET_USERS, USER_HEADERS);
  ensureSheet(ss, SHEET_SESSIONS, SESSION_HEADERS);
  ensureSheet(ss, SHEET_ORDERS, ORDER_HEADERS);

  const pSheet = ss.getSheetByName(SHEET_PRODUCTS);
  if (pSheet.getLastRow() === 1) {
    seedInitialProducts(pSheet);
  }
}

function ensureSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function seedInitialProducts(sheet) {
  const initial = [
    {
      id: 2,
      category: 'Polo',
      brand: 'HERACLE',
      badge: 'Glitter',
      name: 'เสื้อโปโล Glitter XAUUSD ORIGINAL HERACLE',
      price: 739,
      img: 'เสื้อโปโล Glitter XAUUSD ORIGINAL HERACLE.webp',
      images: [
        'เสื้อโปโล Glitter XAUUSD ORIGINAL HERACLE.webp',
        'เสื้อโปโล Glitter XAUUSD ORIGINAL HERACLE2.webp'
      ],
      imgFit: 'cover',
      imgBlend: 'normal',
      imgScale: 1.0,
      desc: '<b>HERACLE ดั้งเดิม เสื้อโปโล XAUUSD</b><br>เสื้อโปโลแฟชั่นผู้ชาย สไตล์สตรีท งานนำเข้าจากอินโดนีเซีย<br><br>• <b>วัสดุ:</b> ผ้า PIQUE (ฝ้าย) คุณภาพดี ใส่สบาย<br>• <b>งานสกรีน:</b> เทคนิค Glitter แวววาว สวยงาม<br>• <b>หมายเหตุ:</b> สินค้าพร้อมส่ง ราคารวมค่าจัดส่งแล้ว (ขนาดวัดเป็น cm และแปลงรอบอกเป็นนิ้วให้โดยประมาณ)',
      links: [{ label: 'สั่งซื้อที่ Shopee', url: 'https://s.shopee.co.th/4qB5xcKz7w' }],
      sizeChart: {
        headers: ['ไซส์', 'กว้าง/อก (cm)', 'รอบอก (~นิ้ว)', 'ยาว (cm)'],
        rows: [
          ['S', '46 / 92', '36"', '65'],
          ['M', '48 / 96', '38"', '67'],
          ['L', '50 / 100', '39.5"', '69'],
          ['XL', '53 / 106', '41.5"', '71'],
          ['XXL', '56 / 112', '44"', '73']
        ]
      }
    },
    {
      id: 3,
      category: 'T-Shirt',
      brand: 'Fearless',
      badge: 'ของแท้',
      name: 'Fearless เสื้อยืดแขนสั้น Bone T-Shirt',
      price: 890,
      img: 'Fearless เสื้อยืดแขนสั้น Bone T-Shirt.webp',
      images: [
        'Fearless เสื้อยืดแขนสั้น Bone T-Shirt.webp',
        'Fearless เสื้อยืดแขนสั้น Bone T-Shirt2.webp'
      ],
      imgFit: 'contain',
      imgBlend: 'multiply',
      imgScale: 1.0,
      desc: '<b>Bone T-Shirt (สินค้าแท้จากแบรนด์)</b><br>เสื้อยืดแฟชั่นผู้ชาย สกรีนลายตัวหนังสือ "Bone"<br><br>• <b>วัสดุ:</b> Cotton 100%<br>• <b>สภาพ:</b> สินค้าใหม่ พร้อมส่งจาก กทม.',
      links: [{ label: 'สั่งซื้อที่ Shopee', url: 'https://s.shopee.co.th/5AnwMPmL5d' }],
      sizeChart: {
        headers: ['ไซส์', 'รอบอก', 'ความยาว'],
        rows: [
          ['M', '40"', '29"'],
          ['L', '44"', '30"'],
          ['XL', '48"', '31"'],
          ['2XL', '52"', '—']
        ]
      }
    }
  ];

  initial.forEach(p => {
    sheet.appendRow(productToRow(p));
  });
}

// ==========================================
// HTTP Entry Points
// ==========================================
function doGet(e) {
  setupProject();
  const action = (e && e.parameter && e.parameter.action) || 'products';

  try {
    if (action === 'products') {
      return jsonResponse({ ok: true, products: getAllProducts() });
    }
    if (action === 'me') {
      const token = (e.parameter && e.parameter.token) || '';
      const session = validateSession(token);
      if (!session) return jsonResponse({ ok: false, error: 'กรุณาเข้าสู่ระบบใหม่' });
      return jsonResponse({ ok: true, user: session });
    }
    return jsonResponse({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  setupProject();
  try {
    const body = JSON.parse((e.postData && e.postData.contents) || '{}');
    const action = body.action || '';

    if (action === 'signup') return jsonResponse(handleSignup(body));
    if (action === 'login') return jsonResponse(handleLogin(body));
    if (action === 'logout') return jsonResponse(handleLogout(body));
    if (action === 'createOrder') return jsonResponse(handleCreateOrder(body));

    // Admin-only routes
    const session = validateSession(body.token);
    if (!session) return jsonResponse({ ok: false, error: 'เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่' });
    if (session.role !== 'admin') return jsonResponse({ ok: false, error: 'บัญชีนี้ไม่มีสิทธิ์ Admin' });

    if (action === 'addProduct') return jsonResponse(handleAddProduct(body.product));
    if (action === 'updateProduct') return jsonResponse(handleUpdateProduct(body.product));
    if (action === 'deleteProduct') return jsonResponse(handleDeleteProduct(body.id));

    return jsonResponse({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err.message || err) });
  }
}

// ==========================================
// Auth Handlers
// ==========================================
function handleSignup({ name, email, password }) {
  const cleanEmail = String(email || '').trim().toLowerCase();
  const cleanName = String(name || '').trim();
  const cleanPass = String(password || '');

  if (!cleanName || !cleanEmail || cleanPass.length < 6) {
    return { ok: false, error: 'กรอกชื่อ อีเมล และรหัสผ่านอย่างน้อย 6 ตัวอักษร' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const uSheet = ss.getSheetByName(SHEET_USERS);
  const rows = uSheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() === cleanEmail) {
      return { ok: false, error: 'อีเมลนี้ถูกสมัครไปแล้ว' };
    }
  }

  // บัญชีแรกที่สมัครจะได้สิทธิ์ admin อัตโนมัติ ส่วนคนต่อไปเป็น user
  const role = rows.length === 1 ? 'admin' : 'user';
  const salt = Utilities.getUuid();
  const hash = hashPassword(cleanPass, salt);

  uSheet.appendRow([cleanEmail, cleanName, hash, salt, role, new Date().toISOString()]);

  const token = createSession(cleanEmail, role, cleanName);
  return { ok: true, token, user: { email: cleanEmail, name: cleanName, role } };
}

function handleLogin({ email, password }) {
  const cleanEmail = String(email || '').trim().toLowerCase();
  const cleanPass = String(password || '');

  if (!cleanEmail || !cleanPass) {
    return { ok: false, error: 'กรุณากรอกอีเมลและรหัสผ่าน' };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const uSheet = ss.getSheetByName(SHEET_USERS);
  const rows = uSheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    const [rowEmail, rowName, rowHash, rowSalt, rowRole] = rows[i];
    if (String(rowEmail).trim().toLowerCase() === cleanEmail) {
      const checkHash = hashPassword(cleanPass, String(rowSalt));
      if (checkHash !== String(rowHash)) {
        return { ok: false, error: 'รหัสผ่านไม่ถูกต้อง' };
      }
      const role = String(rowRole || 'user');
      const name = String(rowName || cleanEmail);
      const token = createSession(cleanEmail, role, name);
      return { ok: true, token, user: { email: cleanEmail, name, role } };
    }
  }

  return { ok: false, error: 'ไม่พบบัญชีนี้ กรุณาสมัครสมาชิกก่อน' };
}

function handleLogout({ token }) {
  if (!token) return { ok: true };
  const sSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SESSIONS);
  const rows = sSheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]) === String(token)) {
      sSheet.deleteRow(i + 1);
    }
  }
  return { ok: true };
}

function createSession(email, role, name) {
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const expiresAt = Date.now() + 7 * 24 * 60 * 60 * 1000; // 7 วัน
  const sSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SESSIONS);
  sSheet.appendRow([token, email, role, name, expiresAt]);
  return token;
}

function validateSession(token) {
  if (!token) return null;
  const sSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SESSIONS);
  const rows = sSheet.getDataRange().getValues();
  const now = Date.now();

  for (let i = rows.length - 1; i >= 1; i--) {
    const [rowToken, email, role, name, expiresAt] = rows[i];
    if (String(rowToken) === String(token)) {
      if (Number(expiresAt) < now) {
        sSheet.deleteRow(i + 1);
        return null;
      }
      return { email: String(email), role: String(role), name: String(name) };
    }
  }
  return null;
}

function hashPassword(password, salt) {
  const raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    `${salt}:${password}`,
    Utilities.Charset.UTF_8
  );
  return raw.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

// ==========================================
// Product CRUD Handlers
// ==========================================
function getAllProducts() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];

  const list = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0] && !r[4]) continue;
    list.push({
      id: Number(r[0]),
      category: String(r[1] || 'T-Shirt'),
      brand: String(r[2] || ''),
      badge: String(r[3] || ''),
      name: String(r[4] || ''),
      price: Number(r[5] || 0),
      img: String(r[6] || ''),
      images: safeJsonParse(r[7], r[6] ? [String(r[6])] : []),
      imgFit: String(r[8] || 'contain'),
      imgBlend: String(r[9] || 'normal'),
      imgScale: Number(r[10] || 1),
      desc: String(r[11] || ''),
      links: safeJsonParse(r[12], []),
      sizeChart: safeJsonParse(r[13], null)
    });
  }
  return list;
}

function handleAddProduct(p) {
  if (!p || !p.name) return { ok: false, error: 'กรุณากรอกชื่อสินค้า' };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
  const existing = getAllProducts();
  const nextId = existing.length ? Math.max(...existing.map(x => Number(x.id) || 0)) + 1 : 1;

  const images = Array.isArray(p.images) && p.images.length ? p.images : (p.img ? [p.img] : []);
  const product = {
    id: nextId,
    category: p.category || 'T-Shirt',
    brand: p.brand || '',
    badge: p.badge || '',
    name: p.name,
    price: Number(p.price || 0),
    img: images[0] || '',
    images,
    imgFit: p.imgFit || 'contain',
    imgBlend: p.imgBlend || 'normal',
    imgScale: Number(p.imgScale || 1),
    desc: p.desc || '',
    links: Array.isArray(p.links) ? p.links : [],
    sizeChart: p.sizeChart || null
  };

  sheet.appendRow(productToRow(product));
  return { ok: true, product };
}

function handleUpdateProduct(p) {
  if (!p || !p.id) return { ok: false, error: 'ไม่พบ ID สินค้า' };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
  const rows = sheet.getDataRange().getValues();
  const targetId = Number(p.id);

  for (let i = 1; i < rows.length; i++) {
    if (Number(rows[i][0]) === targetId) {
      const images = Array.isArray(p.images) && p.images.length ? p.images : (p.img ? [p.img] : []);
      const product = {
        id: targetId,
        category: p.category || 'T-Shirt',
        brand: p.brand || '',
        badge: p.badge || '',
        name: p.name || '',
        price: Number(p.price || 0),
        img: images[0] || '',
        images,
        imgFit: p.imgFit || 'contain',
        imgBlend: p.imgBlend || 'normal',
        imgScale: Number(p.imgScale || 1),
        desc: p.desc || '',
        links: Array.isArray(p.links) ? p.links : [],
        sizeChart: p.sizeChart || null
      };
      sheet.getRange(i + 1, 1, 1, PRODUCT_HEADERS.length).setValues([productToRow(product)]);
      return { ok: true, product };
    }
  }
  return { ok: false, error: 'ไม่พบสินค้าที่ต้องการแก้ไข' };
}

function handleDeleteProduct(id) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
  const rows = sheet.getDataRange().getValues();
  const targetId = Number(id);

  for (let i = rows.length - 1; i >= 1; i--) {
    if (Number(rows[i][0]) === targetId) {
      sheet.deleteRow(i + 1);
      return { ok: true };
    }
  }
  return { ok: false, error: 'ไม่พบสินค้าที่ต้องการลบ' };
}

function productToRow(p) {
  return [
    Number(p.id),
    p.category || 'T-Shirt',
    p.brand || '',
    p.badge || '',
    p.name || '',
    Number(p.price || 0),
    p.img || '',
    JSON.stringify(p.images || []),
    p.imgFit || 'contain',
    p.imgBlend || 'normal',
    Number(p.imgScale || 1),
    p.desc || '',
    JSON.stringify(p.links || []),
    p.sizeChart ? JSON.stringify(p.sizeChart) : ''
  ];
}

function safeJsonParse(str, fallback) {
  if (!str) return fallback;
  try {
    return JSON.parse(str);
  } catch {
    return fallback;
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ==========================================
// Seed 15 Products (3 หมวด x 5 รายการ)
// เลือกฟังก์ชัน seed15Products ด้านบนแล้วกด "เรียกใช้ (Run)" 1 ครั้ง
// ==========================================
function seed15Products() {
  setupProject();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
  if (sheet.getLastRow() > 1) {
    sheet.deleteRows(2, sheet.getLastRow() - 1);
  }
  const items = [{"id": 2, "category": "Polo", "brand": "HERACLE", "badge": "Glitter", "name": "เสื้อโปโล Glitter XAUUSD ORIGINAL HERACLE", "price": 739, "img": "เสื้อโปโล Glitter XAUUSD ORIGINAL HERACLE.webp", "images": ["เสื้อโปโล Glitter XAUUSD ORIGINAL HERACLE.webp", "เสื้อโปโล Glitter XAUUSD ORIGINAL HERACLE2.webp"], "imgFit": "cover", "imgBlend": "normal", "imgScale": 1.0, "desc": "<b>HERACLE ดั้งเดิม เสื้อโปโล XAUUSD</b><br>เสื้อโปโลแฟชั่นผู้ชาย สไตล์สตรีท งานนำเข้าจากอินโดนีเซีย<br><br>• <b>วัสดุ:</b> ผ้า PIQUE (ฝ้าย) คุณภาพดี ใส่สบาย<br>• <b>งานสกรีน:</b> เทคนิค Glitter แวววาว สวยงาม<br>• <b>หมายเหตุ:</b> สินค้าพร้อมส่ง ราคารวมค่าจัดส่งแล้ว (ขนาดวัดเป็น cm และแปลงรอบอกเป็นนิ้วให้โดยประมาณ)", "links": [{"label": "สั่งซื้อที่ Shopee", "url": "https://s.shopee.co.th/4qB5xcKz7w"}], "sizeChart": {"headers": ["ไซส์", "กว้าง/อก (cm)", "รอบอก (~นิ้ว)", "ยาว (cm)"], "rows": [["S", "46 / 92", "36\"", "65"], ["M", "48 / 96", "38\"", "67"], ["L", "50 / 100", "39.5\"", "69"], ["XL", "53 / 106", "41.5\"", "71"], ["XXL", "56 / 112", "44\"", "73"]]}}, {"id": 5, "category": "Polo", "brand": "WARP LAB", "badge": "Zip Polo", "name": "WARP LAB Heavy Pique Zip Polo Black", "price": 890, "img": "data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20110%20L215%2095%20L256%20125%20L297%2095%20L347%20110%20L405%20170%20L368%20205%20L335%20175%20L335%20405%20L177%20405%20L177%20175%20L144%20205%20L107%20170%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M215%2095%20L256%20136%20L297%2095%20L280%2088%20L256%20112%20L232%2088%20Z%27%20fill%3D%27%2327272a%27/%3E%3Crect%20x%3D%27251%27%20y%3D%27132%27%20width%3D%2710%27%20height%3D%2762%27%20rx%3D%274%27%20fill%3D%27%2327272a%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27150%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27172%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EWARP%20LAB%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EZIP%20POLO%2001%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E", "images": ["data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20110%20L215%2095%20L256%20125%20L297%2095%20L347%20110%20L405%20170%20L368%20205%20L335%20175%20L335%20405%20L177%20405%20L177%20175%20L144%20205%20L107%20170%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M215%2095%20L256%20136%20L297%2095%20L280%2088%20L256%20112%20L232%2088%20Z%27%20fill%3D%27%2327272a%27/%3E%3Crect%20x%3D%27251%27%20y%3D%27132%27%20width%3D%2710%27%20height%3D%2762%27%20rx%3D%274%27%20fill%3D%27%2327272a%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27150%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27172%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EWARP%20LAB%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EZIP%20POLO%2001%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E"], "imgFit": "cover", "imgBlend": "normal", "imgScale": 1.0, "desc": "<b>เสื้อโปโลซิปหน้า ทรงสวยเข้ารูปกำลังดี</b><br>ผ้า Pique หนานุ่ม อยู่ทรง ไม่ย้วยง่าย แต่งซิปเงินเพิ่มมิติ", "links": [{"label": "สั่งซื้อที่ Shopee", "url": "https://shopee.co.th"}], "sizeChart": {"headers": ["ไซส์", "รอบอก", "ความยาว"], "rows": [["M", "40\"", "27\""], ["L", "42\"", "28\""], ["XL", "44\"", "29\""], ["2XL", "46\"", "30\""]]}}, {"id": 6, "category": "Polo", "brand": "NOIR", "badge": "Glitter", "name": "NOIR Silver Crest Polo Shirt", "price": 790, "img": "data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20110%20L215%2095%20L256%20125%20L297%2095%20L347%20110%20L405%20170%20L368%20205%20L335%20175%20L335%20405%20L177%20405%20L177%20175%20L144%20205%20L107%20170%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M215%2095%20L256%20136%20L297%2095%20L280%2088%20L256%20112%20L232%2088%20Z%27%20fill%3D%27%2327272a%27/%3E%3Crect%20x%3D%27251%27%20y%3D%27132%27%20width%3D%2710%27%20height%3D%2762%27%20rx%3D%274%27%20fill%3D%27%2327272a%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27150%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27172%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3ENOIR%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3ESILVER%20CREST%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E", "images": ["data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20110%20L215%2095%20L256%20125%20L297%2095%20L347%20110%20L405%20170%20L368%20205%20L335%20175%20L335%20405%20L177%20405%20L177%20175%20L144%20205%20L107%20170%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M215%2095%20L256%20136%20L297%2095%20L280%2088%20L256%20112%20L232%2088%20Z%27%20fill%3D%27%2327272a%27/%3E%3Crect%20x%3D%27251%27%20y%3D%27132%27%20width%3D%2710%27%20height%3D%2762%27%20rx%3D%274%27%20fill%3D%27%2327272a%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27150%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27172%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3ENOIR%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3ESILVER%20CREST%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E"], "imgFit": "cover", "imgBlend": "normal", "imgScale": 1.0, "desc": "<b>เสื้อโปโลคอปกปักลายโลโก้สีเงิน</b><br>แมตช์กับกางเกงยีนส์ทรงกระบอกหรือสแล็คก็ลงตัว", "links": [{"label": "สั่งซื้อที่ Shopee", "url": "https://shopee.co.th"}], "sizeChart": {"headers": ["ไซส์", "รอบอก", "ความยาว"], "rows": [["M", "40\"", "27\""], ["L", "42\"", "28\""], ["XL", "44\"", "29\""], ["2XL", "46\"", "30\""]]}}, {"id": 7, "category": "Polo", "brand": "ZackssCoot", "badge": "Oversize", "name": "ZackssCoot Pique Boxy Polo Graphite", "price": 950, "img": "data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20110%20L215%2095%20L256%20125%20L297%2095%20L347%20110%20L405%20170%20L368%20205%20L335%20175%20L335%20405%20L177%20405%20L177%20175%20L144%20205%20L107%20170%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M215%2095%20L256%20136%20L297%2095%20L280%2088%20L256%20112%20L232%2088%20Z%27%20fill%3D%27%2327272a%27/%3E%3Crect%20x%3D%27251%27%20y%3D%27132%27%20width%3D%2710%27%20height%3D%2762%27%20rx%3D%274%27%20fill%3D%27%2327272a%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27150%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27172%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EZACKSSCOOT%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EBOXY%20POLO%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E", "images": ["data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20110%20L215%2095%20L256%20125%20L297%2095%20L347%20110%20L405%20170%20L368%20205%20L335%20175%20L335%20405%20L177%20405%20L177%20175%20L144%20205%20L107%20170%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M215%2095%20L256%20136%20L297%2095%20L280%2088%20L256%20112%20L232%2088%20Z%27%20fill%3D%27%2327272a%27/%3E%3Crect%20x%3D%27251%27%20y%3D%27132%27%20width%3D%2710%27%20height%3D%2762%27%20rx%3D%274%27%20fill%3D%27%2327272a%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27150%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27172%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EZACKSSCOOT%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EBOXY%20POLO%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E"], "imgFit": "cover", "imgBlend": "normal", "imgScale": 1.0, "desc": "<b>เสื้อโปโลทรง Boxy สีเทาเข้ม</b><br>ผ้า CVC Hexagon ระบายอากาศดี เหมาะกับอากาศไทย", "links": [{"label": "สั่งซื้อที่ Shopee", "url": "https://shopee.co.th"}], "sizeChart": {"headers": ["ไซส์", "รอบอก", "ความยาว"], "rows": [["M", "40\"", "27\""], ["L", "42\"", "28\""], ["XL", "44\"", "29\""], ["2XL", "46\"", "30\""]]}}, {"id": 8, "category": "Polo", "brand": "KRONOS", "badge": "Limited", "name": "KRONOS Racing Knit Polo Monochrome", "price": 820, "img": "data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20110%20L215%2095%20L256%20125%20L297%2095%20L347%20110%20L405%20170%20L368%20205%20L335%20175%20L335%20405%20L177%20405%20L177%20175%20L144%20205%20L107%20170%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M215%2095%20L256%20136%20L297%2095%20L280%2088%20L256%20112%20L232%2088%20Z%27%20fill%3D%27%2327272a%27/%3E%3Crect%20x%3D%27251%27%20y%3D%27132%27%20width%3D%2710%27%20height%3D%2762%27%20rx%3D%274%27%20fill%3D%27%2327272a%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27150%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27172%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EKRONOS%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3ERACING%20KNIT%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E", "images": ["data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20110%20L215%2095%20L256%20125%20L297%2095%20L347%20110%20L405%20170%20L368%20205%20L335%20175%20L335%20405%20L177%20405%20L177%20175%20L144%20205%20L107%20170%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M215%2095%20L256%20136%20L297%2095%20L280%2088%20L256%20112%20L232%2088%20Z%27%20fill%3D%27%2327272a%27/%3E%3Crect%20x%3D%27251%27%20y%3D%27132%27%20width%3D%2710%27%20height%3D%2762%27%20rx%3D%274%27%20fill%3D%27%2327272a%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27150%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ccircle%20cx%3D%27256%27%20cy%3D%27172%27%20r%3D%273%27%20fill%3D%27%23d4d4d8%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EKRONOS%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3ERACING%20KNIT%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E"], "imgFit": "cover", "imgBlend": "normal", "imgScale": 1.0, "desc": "<b>เสื้อโปโลผ้าทอลายเรซซิ่งมินิมอล</b><br>โทนดำ–เงิน เรียบหรู ใส่ได้ทั้งลุคทำงานและสตรีท", "links": [{"label": "สั่งซื้อที่ Shopee", "url": "https://shopee.co.th"}], "sizeChart": {"headers": ["ไซส์", "รอบอก", "ความยาว"], "rows": [["M", "40\"", "27\""], ["L", "42\"", "28\""], ["XL", "44\"", "29\""], ["2XL", "46\"", "30\""]]}}, {"id": 3, "category": "T-Shirt", "brand": "Fearless", "badge": "ของแท้", "name": "Fearless เสื้อยืดแขนสั้น Bone T-Shirt", "price": 890, "img": "Fearless เสื้อยืดแขนสั้น Bone T-Shirt.webp", "images": ["Fearless เสื้อยืดแขนสั้น Bone T-Shirt.webp", "Fearless เสื้อยืดแขนสั้น Bone T-Shirt2.webp"], "imgFit": "contain", "imgBlend": "multiply", "imgScale": 1.0, "desc": "<b>Bone T-Shirt (สินค้าแท้จากแบรนด์)</b><br>เสื้อยืดแฟชั่นผู้ชาย สกรีนลายตัวหนังสือ \"Bone\"<br><br>• <b>วัสดุ:</b> Cotton 100%<br>• <b>สภาพ:</b> สินค้าใหม่ พร้อมส่งจาก กทม.", "links": [{"label": "สั่งซื้อที่ Shopee", "url": "https://s.shopee.co.th/5AnwMPmL5d"}], "sizeChart": {"headers": ["ไซส์", "รอบอก", "ความยาว"], "rows": [["M", "40\"", "29\""], ["L", "44\"", "30\""], ["XL", "48\"", "31\""], ["2XL", "52\"", "—"]]}}, {"id": 9, "category": "T-Shirt", "brand": "Fearless", "badge": "ทรง BOXY", "name": "Fearless Cyber Angel Boxy Tee", "price": 890, "img": "data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20108%20L218%2092%20C230%20112%20282%20112%20294%2092%20L347%20108%20L416%20178%20L374%20218%20L340%20182%20L340%20406%20L172%20406%20L172%20182%20L138%20218%20L96%20178%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M218%2092%20C230%20114%20282%20114%20294%2092%27%20fill%3D%27none%27%20stroke%3D%27%232e2e34%27%20stroke-width%3D%276%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EFEARLESS%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3ECYBER%20ANGEL%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E", "images": ["data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20108%20L218%2092%20C230%20112%20282%20112%20294%2092%20L347%20108%20L416%20178%20L374%20218%20L340%20182%20L340%20406%20L172%20406%20L172%20182%20L138%20218%20L96%20178%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M218%2092%20C230%20114%20282%20114%20294%2092%27%20fill%3D%27none%27%20stroke%3D%27%232e2e34%27%20stroke-width%3D%276%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EFEARLESS%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3ECYBER%20ANGEL%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E"], "imgFit": "cover", "imgBlend": "normal", "imgScale": 1.0, "desc": "<b>เสื้อยืดทรง Boxy ลายกราฟิกหน้า–หลัง</b><br>ผ้า Heavy Cotton 240g อยู่ทรงสวย คอไม่ย้วย", "links": [{"label": "สั่งซื้อที่ Shopee", "url": "https://shopee.co.th"}], "sizeChart": {"headers": ["ไซส์", "รอบอก", "ความยาว"], "rows": [["M", "42\"", "27.5\""], ["L", "44\"", "28.5\""], ["XL", "48\"", "29.5\""], ["2XL", "52\"", "30.5\""]]}}, {"id": 10, "category": "T-Shirt", "brand": "VOID", "badge": "Heavyweight", "name": "VOID Washed Charcoal Graphic Tee", "price": 690, "img": "data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20108%20L218%2092%20C230%20112%20282%20112%20294%2092%20L347%20108%20L416%20178%20L374%20218%20L340%20182%20L340%20406%20L172%20406%20L172%20182%20L138%20218%20L96%20178%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M218%2092%20C230%20114%20282%20114%20294%2092%27%20fill%3D%27none%27%20stroke%3D%27%232e2e34%27%20stroke-width%3D%276%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EVOID%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EWASHED%20CHARCOAL%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E", "images": ["data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20108%20L218%2092%20C230%20112%20282%20112%20294%2092%20L347%20108%20L416%20178%20L374%20218%20L340%20182%20L340%20406%20L172%20406%20L172%20182%20L138%20218%20L96%20178%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M218%2092%20C230%20114%20282%20114%20294%2092%27%20fill%3D%27none%27%20stroke%3D%27%232e2e34%27%20stroke-width%3D%276%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EVOID%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EWASHED%20CHARCOAL%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E"], "imgFit": "cover", "imgBlend": "normal", "imgScale": 1.0, "desc": "<b>เสื้อยืดฟอกเฟดสีชาร์โคล</b><br>เนื้อผ้านุ่มสไตล์วินเทจ ใส่สบายได้ทุกวัน", "links": [{"label": "สั่งซื้อที่ Shopee", "url": "https://shopee.co.th"}], "sizeChart": {"headers": ["ไซส์", "รอบอก", "ความยาว"], "rows": [["M", "42\"", "27.5\""], ["L", "44\"", "28.5\""], ["XL", "48\"", "29.5\""], ["2XL", "52\"", "30.5\""]]}}, {"id": 11, "category": "T-Shirt", "brand": "CHROME", "badge": "Street", "name": "CHROME Sigil Oversize T-Shirt", "price": 750, "img": "data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20108%20L218%2092%20C230%20112%20282%20112%20294%2092%20L347%20108%20L416%20178%20L374%20218%20L340%20182%20L340%20406%20L172%20406%20L172%20182%20L138%20218%20L96%20178%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M218%2092%20C230%20114%20282%20114%20294%2092%27%20fill%3D%27none%27%20stroke%3D%27%232e2e34%27%20stroke-width%3D%276%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3ECHROME%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3ESIGIL%20SERIES%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E", "images": ["data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20108%20L218%2092%20C230%20112%20282%20112%20294%2092%20L347%20108%20L416%20178%20L374%20218%20L340%20182%20L340%20406%20L172%20406%20L172%20182%20L138%20218%20L96%20178%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M218%2092%20C230%20114%20282%20114%20294%2092%27%20fill%3D%27none%27%20stroke%3D%27%232e2e34%27%20stroke-width%3D%276%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3ECHROME%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3ESIGIL%20SERIES%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E"], "imgFit": "cover", "imgBlend": "normal", "imgScale": 1.0, "desc": "<b>เสื้อยืดทรง Oversize ลายซิกิลสีเงิน</b><br>งานสกรีน DTF คมชัด ลายไม่แตกง่าย", "links": [{"label": "สั่งซื้อที่ Shopee", "url": "https://shopee.co.th"}], "sizeChart": {"headers": ["ไซส์", "รอบอก", "ความยาว"], "rows": [["M", "42\"", "27.5\""], ["L", "44\"", "28.5\""], ["XL", "48\"", "29.5\""], ["2XL", "52\"", "30.5\""]]}}, {"id": 12, "category": "T-Shirt", "brand": "OBSIDIAN", "badge": "Basic", "name": "OBSIDIAN 260g Essential Boxy Tee", "price": 590, "img": "data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20108%20L218%2092%20C230%20112%20282%20112%20294%2092%20L347%20108%20L416%20178%20L374%20218%20L340%20182%20L340%20406%20L172%20406%20L172%20182%20L138%20218%20L96%20178%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M218%2092%20C230%20114%20282%20114%20294%2092%27%20fill%3D%27none%27%20stroke%3D%27%232e2e34%27%20stroke-width%3D%276%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EOBSIDIAN%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EESSENTIAL%20260G%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E", "images": ["data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M165%20108%20L218%2092%20C230%20112%20282%20112%20294%2092%20L347%20108%20L416%20178%20L374%20218%20L340%20182%20L340%20406%20L172%20406%20L172%20182%20L138%20218%20L96%20178%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M218%2092%20C230%20114%20282%20114%20294%2092%27%20fill%3D%27none%27%20stroke%3D%27%232e2e34%27%20stroke-width%3D%276%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EOBSIDIAN%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EESSENTIAL%20260G%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E"], "imgFit": "cover", "imgBlend": "normal", "imgScale": 1.0, "desc": "<b>เสื้อยืดสีดำพื้นผ้าหนา 260 แกรม</b><br>ทรง Boxy ไหล่ตกพอดี ใส่เดี่ยวหรือใส่คลุมก็รอด", "links": [{"label": "สั่งซื้อที่ Shopee", "url": "https://shopee.co.th"}], "sizeChart": {"headers": ["ไซส์", "รอบอก", "ความยาว"], "rows": [["M", "42\"", "27.5\""], ["L", "44\"", "28.5\""], ["XL", "48\"", "29.5\""], ["2XL", "52\"", "30.5\""]]}}, {"id": 13, "category": "Hoodie", "brand": "WARP LAB", "badge": "New Drop", "name": "WARP LAB Heavy Fleece Hoodie Black", "price": 1490, "img": "data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M202%20105%20C215%2062%20297%2062%20310%20105%20L355%20120%20L422%20210%20L378%20240%20L345%20190%20L345%20412%20L167%20412%20L167%20190%20L134%20240%20L90%20210%20L157%20120%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M212%20105%20C224%2076%20288%2076%20300%20105%20C284%20128%20228%20128%20212%20105%20Z%27%20fill%3D%27%2327272a%27/%3E%3Cpath%20d%3D%27M196%20308%20L316%20308%20L328%20368%20L184%20368%20Z%27%20fill%3D%27%231d1d22%27/%3E%3Cline%20x1%3D%27240%27%20y1%3D%27124%27%20x2%3D%27240%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Cline%20x1%3D%27272%27%20y1%3D%27124%27%20x2%3D%27272%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EWARP%20LAB%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EHEAVY%20FLEECE%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E", "images": ["data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M202%20105%20C215%2062%20297%2062%20310%20105%20L355%20120%20L422%20210%20L378%20240%20L345%20190%20L345%20412%20L167%20412%20L167%20190%20L134%20240%20L90%20210%20L157%20120%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M212%20105%20C224%2076%20288%2076%20300%20105%20C284%20128%20228%20128%20212%20105%20Z%27%20fill%3D%27%2327272a%27/%3E%3Cpath%20d%3D%27M196%20308%20L316%20308%20L328%20368%20L184%20368%20Z%27%20fill%3D%27%231d1d22%27/%3E%3Cline%20x1%3D%27240%27%20y1%3D%27124%27%20x2%3D%27240%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Cline%20x1%3D%27272%27%20y1%3D%27124%27%20x2%3D%27272%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EWARP%20LAB%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EHEAVY%20FLEECE%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E"], "imgFit": "cover", "imgBlend": "normal", "imgScale": 1.0, "desc": "<b>ฮู้ดดี้ผ้า Fleece หนา 420g ทรงหลวม</b><br>ฮู้ด 2 ชั้นอยู่ทรงสวย ด้านในนุ่มใส่สบาย", "links": [{"label": "สั่งซื้อที่ Shopee", "url": "https://shopee.co.th"}], "sizeChart": {"headers": ["ไซส์", "รอบอก", "ความยาว"], "rows": [["M", "46\"", "27\""], ["L", "48\"", "28\""], ["XL", "52\"", "29\""]]}}, {"id": 14, "category": "Hoodie", "brand": "NOIR", "badge": "Zip-Up", "name": "NOIR Double-Zip Boxy Hoodie Slate", "price": 1590, "img": "data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M202%20105%20C215%2062%20297%2062%20310%20105%20L355%20120%20L422%20210%20L378%20240%20L345%20190%20L345%20412%20L167%20412%20L167%20190%20L134%20240%20L90%20210%20L157%20120%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M212%20105%20C224%2076%20288%2076%20300%20105%20C284%20128%20228%20128%20212%20105%20Z%27%20fill%3D%27%2327272a%27/%3E%3Cpath%20d%3D%27M196%20308%20L316%20308%20L328%20368%20L184%20368%20Z%27%20fill%3D%27%231d1d22%27/%3E%3Cline%20x1%3D%27240%27%20y1%3D%27124%27%20x2%3D%27240%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Cline%20x1%3D%27272%27%20y1%3D%27124%27%20x2%3D%27272%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3ENOIR%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EDOUBLE%20ZIP%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E", "images": ["data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M202%20105%20C215%2062%20297%2062%20310%20105%20L355%20120%20L422%20210%20L378%20240%20L345%20190%20L345%20412%20L167%20412%20L167%20190%20L134%20240%20L90%20210%20L157%20120%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M212%20105%20C224%2076%20288%2076%20300%20105%20C284%20128%20228%20128%20212%20105%20Z%27%20fill%3D%27%2327272a%27/%3E%3Cpath%20d%3D%27M196%20308%20L316%20308%20L328%20368%20L184%20368%20Z%27%20fill%3D%27%231d1d22%27/%3E%3Cline%20x1%3D%27240%27%20y1%3D%27124%27%20x2%3D%27240%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Cline%20x1%3D%27272%27%20y1%3D%27124%27%20x2%3D%27272%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3ENOIR%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EDOUBLE%20ZIP%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E"], "imgFit": "cover", "imgBlend": "normal", "imgScale": 1.0, "desc": "<b>ฮู้ดดี้ซิปคู่ทรงครอป–บ็อกซี่</b><br>รูดเปิดได้ทั้งบนและล่าง จัดทรงกับกางเกงง่าย", "links": [{"label": "สั่งซื้อที่ Shopee", "url": "https://shopee.co.th"}], "sizeChart": {"headers": ["ไซส์", "รอบอก", "ความยาว"], "rows": [["M", "46\"", "27\""], ["L", "48\"", "28\""], ["XL", "52\"", "29\""]]}}, {"id": 15, "category": "Hoodie", "brand": "Fearless", "badge": "Glitter", "name": "Fearless Fallen Cross Hoodie Charcoal", "price": 1690, "img": "data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M202%20105%20C215%2062%20297%2062%20310%20105%20L355%20120%20L422%20210%20L378%20240%20L345%20190%20L345%20412%20L167%20412%20L167%20190%20L134%20240%20L90%20210%20L157%20120%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M212%20105%20C224%2076%20288%2076%20300%20105%20C284%20128%20228%20128%20212%20105%20Z%27%20fill%3D%27%2327272a%27/%3E%3Cpath%20d%3D%27M196%20308%20L316%20308%20L328%20368%20L184%20368%20Z%27%20fill%3D%27%231d1d22%27/%3E%3Cline%20x1%3D%27240%27%20y1%3D%27124%27%20x2%3D%27240%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Cline%20x1%3D%27272%27%20y1%3D%27124%27%20x2%3D%27272%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EFEARLESS%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EFALLEN%20CROSS%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E", "images": ["data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M202%20105%20C215%2062%20297%2062%20310%20105%20L355%20120%20L422%20210%20L378%20240%20L345%20190%20L345%20412%20L167%20412%20L167%20190%20L134%20240%20L90%20210%20L157%20120%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M212%20105%20C224%2076%20288%2076%20300%20105%20C284%20128%20228%20128%20212%20105%20Z%27%20fill%3D%27%2327272a%27/%3E%3Cpath%20d%3D%27M196%20308%20L316%20308%20L328%20368%20L184%20368%20Z%27%20fill%3D%27%231d1d22%27/%3E%3Cline%20x1%3D%27240%27%20y1%3D%27124%27%20x2%3D%27240%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Cline%20x1%3D%27272%27%20y1%3D%27124%27%20x2%3D%27272%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EFEARLESS%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EFALLEN%20CROSS%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E"], "imgFit": "cover", "imgBlend": "normal", "imgScale": 1.0, "desc": "<b>ฮู้ดดี้สกรีนลายหลังสไตล์ Y2K</b><br>ผ้า Cotton ผสมโพลีฯ ระบายอากาศดี ไม่เป็นขุย", "links": [{"label": "สั่งซื้อที่ Shopee", "url": "https://shopee.co.th"}], "sizeChart": {"headers": ["ไซส์", "รอบอก", "ความยาว"], "rows": [["M", "46\"", "27\""], ["L", "48\"", "28\""], ["XL", "52\"", "29\""]]}}, {"id": 16, "category": "Hoodie", "brand": "VOID", "badge": "Washed", "name": "VOID Acid Wash Pullover Hoodie", "price": 1390, "img": "data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M202%20105%20C215%2062%20297%2062%20310%20105%20L355%20120%20L422%20210%20L378%20240%20L345%20190%20L345%20412%20L167%20412%20L167%20190%20L134%20240%20L90%20210%20L157%20120%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M212%20105%20C224%2076%20288%2076%20300%20105%20C284%20128%20228%20128%20212%20105%20Z%27%20fill%3D%27%2327272a%27/%3E%3Cpath%20d%3D%27M196%20308%20L316%20308%20L328%20368%20L184%20368%20Z%27%20fill%3D%27%231d1d22%27/%3E%3Cline%20x1%3D%27240%27%20y1%3D%27124%27%20x2%3D%27240%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Cline%20x1%3D%27272%27%20y1%3D%27124%27%20x2%3D%27272%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EVOID%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EACID%20WASH%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E", "images": ["data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M202%20105%20C215%2062%20297%2062%20310%20105%20L355%20120%20L422%20210%20L378%20240%20L345%20190%20L345%20412%20L167%20412%20L167%20190%20L134%20240%20L90%20210%20L157%20120%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M212%20105%20C224%2076%20288%2076%20300%20105%20C284%20128%20228%20128%20212%20105%20Z%27%20fill%3D%27%2327272a%27/%3E%3Cpath%20d%3D%27M196%20308%20L316%20308%20L328%20368%20L184%20368%20Z%27%20fill%3D%27%231d1d22%27/%3E%3Cline%20x1%3D%27240%27%20y1%3D%27124%27%20x2%3D%27240%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Cline%20x1%3D%27272%27%20y1%3D%27124%27%20x2%3D%27272%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EVOID%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EACID%20WASH%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E"], "imgFit": "cover", "imgBlend": "normal", "imgScale": 1.0, "desc": "<b>ฮู้ดดี้ฟอกลายเฟดเทา–ดำ</b><br>ทรงหลวมใส่สบาย แต่งกระเป๋าหน้าแบบจิงโจ้", "links": [{"label": "สั่งซื้อที่ Shopee", "url": "https://shopee.co.th"}], "sizeChart": {"headers": ["ไซส์", "รอบอก", "ความยาว"], "rows": [["M", "46\"", "27\""], ["L", "48\"", "28\""], ["XL", "52\"", "29\""]]}}, {"id": 17, "category": "Hoodie", "brand": "OBSIDIAN", "badge": "Minimal", "name": "OBSIDIAN Minimal Logo Hoodie Ash", "price": 1290, "img": "data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M202%20105%20C215%2062%20297%2062%20310%20105%20L355%20120%20L422%20210%20L378%20240%20L345%20190%20L345%20412%20L167%20412%20L167%20190%20L134%20240%20L90%20210%20L157%20120%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M212%20105%20C224%2076%20288%2076%20300%20105%20C284%20128%20228%20128%20212%20105%20Z%27%20fill%3D%27%2327272a%27/%3E%3Cpath%20d%3D%27M196%20308%20L316%20308%20L328%20368%20L184%20368%20Z%27%20fill%3D%27%231d1d22%27/%3E%3Cline%20x1%3D%27240%27%20y1%3D%27124%27%20x2%3D%27240%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Cline%20x1%3D%27272%27%20y1%3D%27124%27%20x2%3D%27272%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EOBSIDIAN%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EMINIMAL%20LOGO%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E", "images": ["data:image/svg+xml;charset=utf-8,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%20512%20512%27%3E%3Crect%20width%3D%27512%27%20height%3D%27512%27%20fill%3D%27%23f1f1f3%27/%3E%3Cpath%20d%3D%27M202%20105%20C215%2062%20297%2062%20310%20105%20L355%20120%20L422%20210%20L378%20240%20L345%20190%20L345%20412%20L167%20412%20L167%20190%20L134%20240%20L90%20210%20L157%20120%20Z%27%20fill%3D%27%23141417%27/%3E%3Cpath%20d%3D%27M212%20105%20C224%2076%20288%2076%20300%20105%20C284%20128%20228%20128%20212%20105%20Z%27%20fill%3D%27%2327272a%27/%3E%3Cpath%20d%3D%27M196%20308%20L316%20308%20L328%20368%20L184%20368%20Z%27%20fill%3D%27%231d1d22%27/%3E%3Cline%20x1%3D%27240%27%20y1%3D%27124%27%20x2%3D%27240%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Cline%20x1%3D%27272%27%20y1%3D%27124%27%20x2%3D%27272%27%20y2%3D%27184%27%20stroke%3D%27%23d4d4d8%27%20stroke-width%3D%273%27%20stroke-linecap%3D%27round%27/%3E%3Ctext%20x%3D%27256%27%20y%3D%27262%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2722%27%20font-weight%3D%27700%27%20letter-spacing%3D%273%27%20fill%3D%27%23f4f4f5%27%3EOBSIDIAN%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27290%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2713%27%20font-weight%3D%27500%27%20letter-spacing%3D%271.5%27%20fill%3D%27%23a1a1aa%27%3EMINIMAL%20LOGO%3C/text%3E%3Ctext%20x%3D%27256%27%20y%3D%27462%27%20text-anchor%3D%27middle%27%20font-family%3D%27Arial%2Csans-serif%27%20font-size%3D%2712%27%20font-weight%3D%27600%27%20letter-spacing%3D%272%27%20fill%3D%27%2371717a%27%3EWARP%20ARCHIVE%3C/text%3E%3C/svg%3E"], "imgFit": "cover", "imgBlend": "normal", "imgScale": 1.0, "desc": "<b>ฮู้ดดี้สีเทาอ่อนลายปักอกเล็ก</b><br>เรียบเท่ ใส่เรียนหรือเที่ยวกลางคืนก็เข้าทุกชุด", "links": [{"label": "สั่งซื้อที่ Shopee", "url": "https://shopee.co.th"}], "sizeChart": {"headers": ["ไซส์", "รอบอก", "ความยาว"], "rows": [["M", "46\"", "27\""], ["L", "48\"", "28\""], ["XL", "52\"", "29\""]]}}];
  items.forEach(p => sheet.appendRow(productToRow(p)));
}

// ==========================================
// Order Handler (บันทึกคำสั่งซื้อลงแท็บ Orders)
// ==========================================
function handleCreateOrder(body) {
  const customerName = String(body.customerName || '').trim();
  const phone = String(body.phone || '').trim();
  const address = String(body.address || '').trim();
  const items = Array.isArray(body.items) ? body.items : [];
  const total = Number(body.total || 0);

  if (!customerName || !phone || !address || items.length === 0) {
    return { ok: false, error: 'กรุณากรอกข้อมูลผู้รับและมีสินค้าในตะกร้าอย่างน้อย 1 ชิ้น' };
  }

  const orderId = 'WP-' + Math.floor(100000 + Math.random() * 900000);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDERS);
  sheet.appendRow([
    orderId,
    new Date().toISOString(),
    customerName,
    phone,
    address,
    JSON.stringify(items),
    total,
    'รอดำเนินการ'
  ]);
  return { ok: true, orderId };
}
