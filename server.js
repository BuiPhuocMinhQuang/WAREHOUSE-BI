require('dotenv').config();
const express = require('express');
const session = require('express-session');
const SQLiteStore = require('connect-sqlite3')(session);
const Database = require('better-sqlite3');
const bcrypt = require('bcryptjs');
const multer = require('multer');
const XLSX = require('xlsx');
const helmet = require('helmet');
const rateLimit = require('express-rate-limit');
const path = require('path');
const fs = require('fs');

const app = express();
const PORT = Number(process.env.PORT || 3000);
const ROOT = __dirname;
for (const d of ['db','uploads']) fs.mkdirSync(path.join(ROOT,d), {recursive:true});
const db = new Database(path.join(ROOT,'db','warehouse.sqlite'));
db.pragma('journal_mode = WAL');
db.pragma('foreign_keys = ON');
db.exec(`
CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT UNIQUE NOT NULL, password_hash TEXT NOT NULL, full_name TEXT NOT NULL, role TEXT NOT NULL DEFAULT 'staff', active INTEGER NOT NULL DEFAULT 1, created_at TEXT DEFAULT CURRENT_TIMESTAMP);
CREATE TABLE IF NOT EXISTS products(code TEXT PRIMARY KEY, name TEXT NOT NULL, category TEXT DEFAULT '', unit TEXT DEFAULT '', opening_stock REAL DEFAULT 0, min_stock REAL DEFAULT 0, current_stock REAL DEFAULT 0, updated_at TEXT DEFAULT CURRENT_TIMESTAMP);
CREATE TABLE IF NOT EXISTS suppliers(code TEXT PRIMARY KEY, name TEXT NOT NULL, phone TEXT DEFAULT '', address TEXT DEFAULT '');
CREATE TABLE IF NOT EXISTS movements(id INTEGER PRIMARY KEY AUTOINCREMENT, doc_code TEXT NOT NULL, date TEXT NOT NULL, type TEXT NOT NULL CHECK(type IN ('in','out')), product_code TEXT NOT NULL REFERENCES products(code), quantity REAL NOT NULL CHECK(quantity > 0), partner TEXT DEFAULT '', note TEXT DEFAULT '', created_by INTEGER REFERENCES users(id), created_at TEXT DEFAULT CURRENT_TIMESTAMP);
`);
const adminName = process.env.ADMIN_USERNAME || 'admin';
const adminPass = process.env.ADMIN_PASSWORD || 'Admin@12345';
if (!db.prepare('SELECT id FROM users WHERE username=?').get(adminName)) {
  db.prepare('INSERT INTO users(username,password_hash,full_name,role) VALUES(?,?,?,?)').run(adminName,bcrypt.hashSync(adminPass,12),'Quản trị viên','admin');
}
// Tài khoản nhân viên demo; đổi mật khẩu ngay sau lần đăng nhập đầu tiên.
if (!db.prepare("SELECT id FROM users WHERE username='nhanvien'").get()) {
  db.prepare('INSERT INTO users(username,password_hash,full_name,role) VALUES(?,?,?,?)').run('nhanvien',bcrypt.hashSync('Kho@12345',12),'Nhân viên kho','staff');
}

function norm(v){return String(v??'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/đ/g,'d').replace(/Đ/g,'D').toLowerCase().trim().replace(/[^a-z0-9]/g,'');}
function findSheet(wb, key){return wb.SheetNames.find(n=>norm(n).includes(key));}
function rowsFor(wb,key){const n=findSheet(wb,key); if(!n) return []; const ws=wb.Sheets[n]; return XLSX.utils.sheet_to_json(ws,{range:1,defval:'',raw:false}).filter(r=>Object.values(r).some(v=>String(v).trim()!==''));}
function val(row, aliases){const keys=Object.keys(row); for(const a of aliases){const k=keys.find(x=>norm(x)===norm(a)); if(k!==undefined) return row[k];} return '';}
function num(v){const n=Number(String(v??'').replace(/,/g,'')); return Number.isFinite(n)?n:0;}
function dateISO(v){if(v instanceof Date) return v.toISOString().slice(0,10); if(typeof v==='number'&&v>20000&&v<80000){const d=new Date(Date.UTC(1899,11,30)+v*86400000);return d.toISOString().slice(0,10);} const s=String(v??'').trim(); if(/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0,10); const m=s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/); if(m)return `${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`; const d=new Date(s); return Number.isNaN(d.getTime())?'':d.toISOString().slice(0,10);}
function importWorkbook(buffer, userId){
 const wb=XLSX.read(buffer,{type:'buffer',cellDates:true});
 const pRows=rowsFor(wb,'danhmuchang'), sRows=rowsFor(wb,'nhacungcap'), iRows=rowsFor(wb,'nhapkho'), oRows=rowsFor(wb,'xuatkho'), stockRows=rowsFor(wb,'tonkho');
 if(!pRows.length) throw new Error('Không tìm thấy sheet Danh mục hàng hóa hoặc cấu trúc tiêu đề không đúng.');
 const tx=db.transaction(()=>{
  const cleanStockRows = stockRows.filter(r => {
    const code = String(val(r, ['Mã hàng']) || '').trim();
    const name = String(val(r, ['Tên hàng']) || '').trim();
    return code !== '' && 
           !code.toUpperCase().startsWith('LƯU Ý:') && 
           !name.toUpperCase().startsWith('LƯU Ý:');
});

const stockByCode = new Map(cleanStockRows.map(r => [String(val(r, ['Mã hàng'])).trim(), r]));
  for(const r of pRows){const code=String(val(r,['Mã hàng','Ma hang'])).trim(); if(!code) continue;
   const name=String(val(r,['Tên hàng hóa','Tên hàng','Ten hang'])).trim(); const st=stockByCode.get(code)||{};
   const opening=num(val(st,['Tồn đầu kỳ'])||val(r,['Tồn đầu kỳ'])); const minimum=num(val(st,['Mức tồn tối thiểu'])||val(r,['Mức tồn tối thiểu']));
   db.prepare(`INSERT INTO products(code,name,category,unit,opening_stock,min_stock,current_stock) VALUES(?,?,?,?,?,?,?) ON CONFLICT(code) DO UPDATE SET name=excluded.name,category=excluded.category,unit=excluded.unit,opening_stock=excluded.opening_stock,min_stock=excluded.min_stock`).run(code,name,String(val(r,['Danh mục'])),String(val(r,['Đơn vị tính'])||val(st,['Đơn vị tính'])),opening,minimum,opening);
  }
  for(const r of sRows){const code=String(val(r,['Mã NCC'])).trim(); if(!code) continue; db.prepare(`INSERT INTO suppliers(code,name,phone,address) VALUES(?,?,?,?) ON CONFLICT(code) DO UPDATE SET name=excluded.name,phone=excluded.phone,address=excluded.address`).run(code,String(val(r,['Tên nhà cung cấp'])),String(val(r,['Số điện thoại','Điện thoại'])),String(val(r,['Địa chỉ'])));}
  // Xóa giao dịch cũ để lần import phản ánh đúng bộ Excel vừa chọn, giữ lại danh mục đã có.
  db.prepare('DELETE FROM movements').run();
  for(const [list,type] of [[iRows,'in'],[oRows,'out']]) for(const r of list){
   const doc=String(val(r,type==='in'?['Mã phiếu','Mã phiếu nhập']:['Mã phiếu','Mã phiếu xuất'])).trim();
   const code=String(val(r,['Mã hàng'])).trim(); const qty=num(val(r,type==='in'?['Số lượng nhập']:['Số lượng xuất']));
   const date=dateISO(val(r,type==='in'?['Ngày nhập']:['Ngày xuất']));
   if(!doc||!code||qty<=0||!date||!db.prepare('SELECT code FROM products WHERE code=?').get(code)) continue;
   const partner=String(val(r,type==='in'?['Tên nhà cung cấp','Mã NCC']:['Công trình sử dụng','Bộ phận/Đối tượng nhận']));
   db.prepare('INSERT INTO movements(doc_code,date,type,product_code,quantity,partner,note,created_by) VALUES(?,?,?,?,?,?,?,?)').run(doc,date,type,code,qty,partner,String(val(r,['Ghi chú'])),userId);
  }
  db.prepare(`UPDATE products SET current_stock=opening_stock+(SELECT COALESCE(SUM(quantity),0) FROM movements m WHERE m.product_code=products.code AND m.type='in')-(SELECT COALESCE(SUM(quantity),0) FROM movements m WHERE m.product_code=products.code AND m.type='out'), updated_at=CURRENT_TIMESTAMP`).run();
 });
 tx(); return {products:pRows.length,suppliers:sRows.length,imports:iRows.length,exports:oRows.length,sheets:wb.SheetNames};
}
// Nạp bộ dữ liệu mẫu vật liệu xây dựng ở lần chạy đầu tiên.
if (db.prepare('SELECT COUNT(*) n FROM products').get().n===0 && fs.existsSync(path.join(ROOT,'data.xlsx'))) {
 try { importWorkbook(fs.readFileSync(path.join(ROOT,'data.xlsx')), db.prepare("SELECT id FROM users WHERE username=?").get(adminName).id); console.log('Đã nạp dữ liệu Excel mẫu.'); } catch(e){ console.error('Không nạp được Excel mẫu:',e.message); }
}

app.use(helmet({contentSecurityPolicy:{directives:{defaultSrc:["'self'"],styleSrc:["'self'","'unsafe-inline'"],scriptSrc:["'self'"],imgSrc:["'self'","data:"],connectSrc:["'self'"]}}}));
app.use(express.json({limit:'1mb'}));
app.use(session({store:new SQLiteStore({db:'sessions.sqlite',dir:path.join(ROOT,'db')}),secret:process.env.SESSION_SECRET||'dev-only-change-this-session-secret',resave:false,saveUninitialized:false,cookie:{httpOnly:true,sameSite:'lax',secure:process.env.COOKIE_SECURE==='true',maxAge:8*60*60*1000}}));
app.use(express.static(path.join(ROOT,'public')));
const loginLimiter=rateLimit({windowMs:15*60*1000,limit:10,standardHeaders:true,legacyHeaders:false});
function auth(req,res,next){if(!req.session.user) return res.status(401).json({error:'Vui lòng đăng nhập.'}); next();}
function admin(req,res,next){if(req.session.user?.role!=='admin') return res.status(403).json({error:'Chỉ quản trị viên mới được thực hiện thao tác này.'}); next();}
app.post('/api/login',loginLimiter,(req,res)=>{const {username,password}=req.body||{}; const u=db.prepare('SELECT * FROM users WHERE username=? AND active=1').get(String(username||'')); if(!u||!bcrypt.compareSync(String(password||''),u.password_hash)) return res.status(401).json({error:'Tên đăng nhập hoặc mật khẩu không đúng.'}); req.session.regenerate(err=>{if(err)return res.status(500).json({error:'Không tạo được phiên đăng nhập.'}); req.session.user={id:u.id,username:u.username,name:u.full_name,role:u.role}; res.json({user:req.session.user});});});
app.post('/api/logout',auth,(req,res)=>req.session.destroy(()=>res.json({ok:true})));
app.get('/api/me',(req,res)=>res.json({user:req.session.user||null}));
app.get('/api/dashboard',auth,(req,res)=>{
 const products=db.prepare('SELECT * FROM products ORDER BY name').all(); const moves=db.prepare('SELECT m.*,p.name,p.unit FROM movements m JOIN products p ON p.code=m.product_code ORDER BY date DESC,id DESC').all();
 const monthly=db.prepare(`SELECT substr(date,1,7) month, SUM(CASE WHEN type='in' THEN 1 ELSE 0 END) in_docs,SUM(CASE WHEN type='in' THEN quantity ELSE 0 END) in_qty,SUM(CASE WHEN type='out' THEN 1 ELSE 0 END) out_docs,SUM(CASE WHEN type='out' THEN quantity ELSE 0 END) out_qty FROM movements GROUP BY substr(date,1,7) ORDER BY month`).all();
 res.json({products,moves: moves.slice(0,12),monthly,stats:{items:products.length,low:products.filter(p=>p.current_stock<=p.min_stock).length,inDocs:moves.filter(m=>m.type==='in').length,outDocs:moves.filter(m=>m.type==='out').length,suppliers:db.prepare('SELECT COUNT(*) n FROM suppliers').get().n}});
});
app.get('/api/products',auth,(req,res)=>res.json(db.prepare('SELECT * FROM products ORDER BY name').all()));
app.post('/api/products',auth,(req,res)=>{const {code,name,category,unit,opening_stock,min_stock}=req.body||{}; if(!code||!name) return res.status(400).json({error:'Cần nhập mã và tên hàng.'}); try{db.prepare('INSERT INTO products(code,name,category,unit,opening_stock,min_stock,current_stock) VALUES(?,?,?,?,?,?,?)').run(code.trim(),name.trim(),category||'',unit||'',num(opening_stock),num(min_stock),num(opening_stock));res.json({ok:true});}catch(e){res.status(400).json({error:'Mã hàng đã tồn tại hoặc dữ liệu không hợp lệ.'});}});
app.put('/api/products/:code',auth,(req,res)=>{const {name,category,unit,min_stock}=req.body||{}; const r=db.prepare('UPDATE products SET name=?,category=?,unit=?,min_stock=?,updated_at=CURRENT_TIMESTAMP WHERE code=?').run(String(name||'').trim(),category||'',unit||'',num(min_stock),req.params.code); if(!r.changes)return res.status(404).json({error:'Không tìm thấy mặt hàng.'});res.json({ok:true});});
app.delete('/api/products/:code',auth,(req,res)=>{try{const r=db.prepare('DELETE FROM products WHERE code=?').run(req.params.code);if(!r.changes)return res.status(404).json({error:'Không tìm thấy mặt hàng.'});res.json({ok:true});}catch(e){res.status(400).json({error:'Không thể xóa mặt hàng đã có giao dịch nhập/xuất.'});}});
app.get('/api/suppliers', auth, (req, res) => {
    const suppliers = db.prepare(`
        SELECT *
        FROM suppliers
        WHERE TRIM(COALESCE(code, '')) <> ''
          AND TRIM(COALESCE(name, '')) <> ''
          AND UPPER(TRIM(code)) NOT LIKE 'LƯU Ý:%'
          AND UPPER(TRIM(name)) NOT LIKE 'LƯU Ý:%'
        ORDER BY name
    `).all();

    res.json(suppliers);
});
app.post('/api/suppliers',auth,(req,res)=>{const {code,name,phone,address}=req.body||{};if(!code||!name)return res.status(400).json({error:'Cần nhập mã và tên nhà cung cấp.'});try{db.prepare('INSERT INTO suppliers(code,name,phone,address) VALUES(?,?,?,?)').run(code,name,phone||'',address||'');res.json({ok:true});}catch(e){res.status(400).json({error:'Mã nhà cung cấp đã tồn tại.'});}});
app.put('/api/suppliers/:code',auth,(req,res)=>{const {name,phone,address}=req.body||{};const r=db.prepare('UPDATE suppliers SET name=?,phone=?,address=? WHERE code=?').run(name,phone||'',address||'',req.params.code);if(!r.changes)return res.status(404).json({error:'Không tìm thấy nhà cung cấp.'});res.json({ok:true});});
app.get('/api/movements',auth,(req,res)=>res.json(db.prepare('SELECT m.*,p.name,p.unit FROM movements m JOIN products p ON p.code=m.product_code ORDER BY date DESC,id DESC').all()));
app.post('/api/movements',auth,(req,res)=>{const {doc_code,date,type,product_code,quantity,partner,note}=req.body||{};const q=num(quantity);if(!doc_code||!date||!['in','out'].includes(type)||!product_code||q<=0)return res.status(400).json({error:'Vui lòng kiểm tra thông tin phiếu.'});const p=db.prepare('SELECT * FROM products WHERE code=?').get(product_code);if(!p)return res.status(400).json({error:'Mặt hàng không tồn tại.'});if(type==='out'&&p.current_stock<q)return res.status(400).json({error:'Số lượng xuất vượt tồn kho hiện tại.'});const tx=db.transaction(()=>{db.prepare('INSERT INTO movements(doc_code,date,type,product_code,quantity,partner,note,created_by) VALUES(?,?,?,?,?,?,?,?)').run(doc_code,date,type,product_code,q,partner||'',note||'',req.session.user.id);db.prepare('UPDATE products SET current_stock=current_stock+?,updated_at=CURRENT_TIMESTAMP WHERE code=?').run(type==='in'?q:-q,product_code);});try{tx();res.json({ok:true});}catch(e){res.status(400).json({error:'Không thể lưu phiếu: '+e.message});}});
const upload=multer({storage:multer.memoryStorage(),limits:{fileSize:10*1024*1024},fileFilter:(req,file,cb)=>{const ok=/\.(xlsx|xls)$/i.test(file.originalname);cb(ok?null:new Error('Chỉ chấp nhận file Excel .xlsx hoặc .xls.'),ok);}});
app.post('/api/import',auth,upload.single('excel'),(req,res)=>{if(!req.file)return res.status(400).json({error:'Chưa chọn file Excel.'});try{const result=importWorkbook(req.file.buffer,req.session.user.id);res.json({ok:true,result,message:'Đã nhập Excel và cập nhật dữ liệu kho.'});}catch(e){res.status(400).json({error:e.message});}});
app.get('/api/users',auth,admin,(req,res)=>res.json(db.prepare('SELECT id,username,full_name,role,active,created_at FROM users ORDER BY id').all()));
app.post('/api/users',auth,admin,(req,res)=>{const {username,password,full_name,role}=req.body||{};if(!username||!password||!full_name||!['admin','staff'].includes(role))return res.status(400).json({error:'Vui lòng nhập đủ thông tin tài khoản.'});if(String(password).length<8)return res.status(400).json({error:'Mật khẩu tối thiểu 8 ký tự.'});try{db.prepare('INSERT INTO users(username,password_hash,full_name,role) VALUES(?,?,?,?)').run(username,bcrypt.hashSync(password,12),full_name,role);res.json({ok:true});}catch(e){res.status(400).json({error:'Tên đăng nhập đã tồn tại.'});}});
app.patch('/api/users/:id',auth,admin,(req,res)=>{if(Number(req.params.id)===req.session.user.id && req.body.active===false)return res.status(400).json({error:'Không thể tự khóa tài khoản đang đăng nhập.'});const r=db.prepare('UPDATE users SET active=? WHERE id=?').run(req.body.active?1:0,Number(req.params.id));if(!r.changes)return res.status(404).json({error:'Không tìm thấy tài khoản.'});res.json({ok:true});});
app.get('/api/export',auth,(req,res)=>{const rows=db.prepare('SELECT code AS "Mã hàng",name AS "Tên hàng",category AS "Danh mục",unit AS "Đơn vị tính",opening_stock AS "Tồn đầu kỳ",(SELECT COALESCE(SUM(quantity),0) FROM movements m WHERE m.product_code=p.code AND type=\'in\') AS "Tổng nhập",(SELECT COALESCE(SUM(quantity),0) FROM movements m WHERE m.product_code=p.code AND type=\'out\') AS "Tổng xuất",current_stock AS "Tồn cuối kỳ",min_stock AS "Mức tồn tối thiểu" FROM products p ORDER BY name').all();const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows),'Ton_kho');const out=XLSX.write(wb,{type:'buffer',bookType:'xlsx'});res.setHeader('Content-Disposition','attachment; filename="bao-cao-ton-kho.xlsx"');res.type('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet').send(out);});
app.use((err,req,res,next)=>{res.status(400).json({error:err.message||'Có lỗi xảy ra.'});});
// Tự động dọn dẹp dòng LƯU Ý bị lưu nhầm trong DB
db.prepare("DELETE FROM products WHERE UPPER(TRIM(code)) LIKE 'LƯU Ý%' OR UPPER(TRIM(name)) LIKE 'LƯU Ý%'").run();
db.prepare("DELETE FROM suppliers WHERE UPPER(TRIM(code)) LIKE 'LƯU Ý%' OR UPPER(TRIM(name)) LIKE 'LƯU Ý%'").run();
app.listen(PORT,'0.0.0.0',()=>console.log(`WAREHOUSE BI đang chạy tại http://localhost:${PORT}`));