import { useState, useEffect, useCallback, useMemo } from "react";
import { BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, PieChart, Pie, Cell, ResponsiveContainer } from "recharts";
import * as XLSX from "xlsx";

/* ============ CONSTANTS ============ */
const ADMIN_EMAILS = ["admin@admin.com"];
const DEFAULT_USERS = [{ email:"admin@admin.com", password:"admin", name:"ADMINISTRATOR", role:"admin", createdAt:new Date().toISOString(), active:true }];
const TAHUN_OPTIONS = ["2024","2025","2026"];
const JENIS_TEMUAN = ["Administrasi Keuangan","Pengelolaan Aset Desa","Ketahanan Pangan","Fisik","Perjalanan Dinas","Lainnya"];

const SURAT_BUPATI = {
  "Kecamatan Lawang Wetan":"https://drive.google.com/drive/folders/1TBniIu7jSRgK_gvh55IPlSbvTpBrFvZ5",
  "Kecamatan Babat Supat":"https://drive.google.com/drive/folders/1RwbbpUUfadhvGBzrGnrGP_o1EuW-appu",
  "Kecamatan Babat Toman":"https://drive.google.com/drive/folders/1TSjeOCudb0Z8wWmDU5fZs4n6UrBQBJyb",
  "Kecamatan Batanghari Leko":"https://drive.google.com/drive/folders/1BwFSrzQtiawHnpQ3ICGc-mWy6DOy8Nx2",
  "Kecamatan Bayung Lencir":"https://drive.google.com/drive/folders/1yMduODzOc6doMXhH0ZF-_5TOeR02eLaD",
  "Kecamatan Jirak Jaya":"https://drive.google.com/drive/folders/1_5TZ8wwkrcDRB4KV4EuqzrMIUm3V0twk",
  "Kecamatan Keluang":"https://drive.google.com/drive/folders/10gyYTiTUXtcgg4r31FbeANPGYWcsJH9s",
  "Kecamatan Lais":"https://drive.google.com/drive/folders/1BR2r22E1v_vLFUEQ1y-NTteuk3BcF4NV",
  "Kecamatan Lalan":"https://drive.google.com/drive/folders/1_wKB58dELsdVlGqZVs54BZpzafvNYEo7",
  "Kecamatan Plakat Tinggi":"https://drive.google.com/drive/folders/1pQzmv_gyCxn5QtnfRgAVLVp0FGBIoPI2",
  "Kecamatan Sanga Desa":"https://drive.google.com/drive/folders/1N3sqQJiJplwpF9xPtBxoFXmLzHc0lp1b",
  "Kecamatan Sekayu":"https://drive.google.com/drive/folders/1QoxMLI8DCKreQEZmDzrp0POaHUcP4FZS",
  "Kecamatan Sungai Keruh":"https://drive.google.com/drive/folders/14SqEXV1x_TpbCphtghUP6nXmVUoQCf1l",
  "Kecamatan Sungai Lilin":"https://drive.google.com/drive/folders/1p-E9oYDFTaP-k7hfzQcXWtVQlxaHEu5k",
  "Kecamatan Tungkal Jaya":"https://drive.google.com/drive/folders/1uIpG2bGhBVagBHCoPx14HtTDr3K5Kway",
};

const KEC_DESA = {
  "Kecamatan Tungkal Jaya":["DESA PENINGGALAN","DESA SUKA DAMAI","DESA BERLIAN JAYA","DESA SIMPANG TUNGKAL","DESA PANGKALAN TUNGKAL","DESA SUMBER HARUM","DESA SUMBER SARI","DESA SINAR HARAPAN","DESA BANJAR JAYA","DESA BEJI MULYO","DESA BERO JAYA TIMUR","DESA PANDAN SARI","DESA MARGO MULYO","DESA SRI MULYO","DESA SIDO MULYO","DESA SINAR TUNGKAL"],
  "Kecamatan Lalan":["DESA KARANG AGUNG","DESA KARANG REJO","DESA KARANG MAKMUR","DESA PERUMPUNG RAYA","DESA GALI SARI","DESA KARANG TIRTA","DESA PURWA AGUNG","DESA KARYA MUKTI","DESA SRI KARANG REJO","DESA MEKAR SARI","DESA AGUNG JAYA","DESA BUMI AGUNG","DESA JAYA AGUNG","DESA SUKA MAKMUR","DESA MANDALA SARI","DESA BANDAR AGUNG","DESA KARANG SARI","DESA SRI GADING","DESA MULYA AGUNG","DESA KARANG MUKTI","DESA MADYA MULYA","DESA MULYA JAYA","DESA SARI AGUNG","DESA SUKA JADI","DESA RINGIN AGUNG","DESA TRI MULYA AGUNG","DESA MEKAR JAYA"],
  "Kecamatan Sekayu":["DESA SUKARAMI","DESA LUMPATAN","DESA BAILANGU","DESA MUARA TELADAN","DESA BANDAR JAYA","DESA SUNGAI MEDAK","DESA SUNGAI BATANG","DESA RIMBA UKUR","DESA LUMPATAN II","DESA BAILANGU TIMUR"],
  "Kecamatan Lawang Wetan":["DESA ULAK PACEH","DESA ULAK PACEH JAYA","DESA TANJUNG DURIAN","DESA NAPAL","DESA RANTAU KASIH","DESA KARANG RINGIN I","DESA KARANG RINGIN II","DESA ULAK TEBERAU","DESA BUMIAYU","DESA KARANG WARU","DESA KARANG ANYAR","DESA RANTAU PANJANG","DESA SIMPANG SARI","DESA TALANG PIASE","DESA PANDAN DULANG"],
  "Kecamatan Babat Supat":["DESA SUKA MAJU","DESA LETANG","DESA SUPAT","DESA BABAT BANYUASIN","DESA TANJUNG KERANG","DESA LANGKAP","DESA GAJAH MATI","DESA TENGGULANG JAYA","DESA BANDAR TENGGULANG","DESA SUMBER JAYA","DESA TENGGULANG BARU","DESA SUPAT BARAT","DESA SUPAT TIMUR","DESA SERATUS LAPAN","DESA BABAT RAMBA JAYA","DESA GAJAH MUDA"],
  "Kecamatan Keluang":["DESA TENGGARO","DESA TANJUNG DALAM","DESA DAWAS","DESA MEKAR JAYA","DESA SUMBER AGUNG","DESA KARYA MAJU","DESA TEGAL MULYO","DESA CIPTA PRAJA","DESA LOKA JAYA","DESA MEKAR SARI","DESA SIDO REJO","DESA MULYO ASIH","DESA SRI DAMAI"],
  "Kecamatan Lais":["DESA DANAU CALA","DESA RANTAU KEROYA","DESA TANJUNG AGUNG TIMUR","DESA PETALING","DESA LAIS","DESA TELUK","DESA EPIL","DESA PURWOSARI","DESA TELUK KIJING I","DESA TELUK KIJING II","DESA TELUK KIJING III","DESA TANJUNG AGUNG UTARA","DESA TANJUNG AGUNG BARAT","DESA TANJUNG AGUNG SELATAN","DESA LAIS UTARA","DESA EPIL BARAT"],
  "Kecamatan Plakat Tinggi":["DESA SIDOMUKTI","DESA SUKA DAMAI","DESA SUKA JAYA","DESA SUKA MAKMUR","DESA SUKA MAJU","DESA BANGUN HARJA","DESA SIDO RAHAYU","DESA BUKIT INDAH","DESA WARGA MULYA","DESA TANJUNG KEPUTRAN","DESA AIR PUTIH ULU","DESA SIALANG AGUNG","DESA CINTA KARYA","DESA AIR PUTIH ILIR","DESA SUMBER REZEKI"],
  "Kecamatan Sanga Desa":["DESA AIR BALUI","DESA NGANTI","DESA JUD I","DESA JUD II","DESA PENGGAGE","DESA NGUNANG","DESA NGULAK II","DESA NGULAK III","DESA ULAK EMBACANG","DESA TERUSAN","DESA KEMANG","DESA TANJUNG RAYA","DESA AIR ITAM","DESA KEBAN I","DESA KEBAN II","DESA PANAI","DESA MACANG SAKTI"],
  "Kecamatan Sungai Lilin":["DESA SRI GUNUNG","DESA SUMBER REJEKI","DESA LINGGOSARI","DESA MULYO REJO","DESA SUKA DAMAI BARU","DESA CINTA DAMAI","DESA BERLIAN MAKMUR","DESA BUMI KENCANA","DESA MEKAR JADI","DESA NUSA SERASAN","DESA PINANG BANJAR","DESA PANCA TUNGGAL","DESA BUKIT JAYA"],
  "Kecamatan Jirak Jaya":["DESA JIRAK","DESA RUKUN RAHAYU","DESA TALANG SIMPANG","DESA JEMBATAN GANTUNG","DESA TALANG MANDUNG","DESA REJOSARI","DESA BANGKIT JAYA","DESA BARU JAYA","DESA SINAR JAYA","DESA SETIA JAYA","DESA MEKAR JAYA","DESA LAYAN"],
  "Kecamatan Sungai Keruh":["DESA PAGAR KAYA","DESA SUKALALI","DESA KERTAYU","DESA SUNGAI DUA","DESA SINDANG MARGA","DESA TEBING BULANG","DESA GAJA MATI","DESA RANTAU SIALANG","DESA KERTAJAYA","DESA KERAMAT JAYA"],
  "Kecamatan Bayung Lencir":["DESA MUARA MERANG","DESA MANGSANG","DESA TAMPANG BARU","DESA KALIBERAU","DESA SINDANG MARGA","DESA TELANG","DESA PAGAR DESA","DESA MENDIS","DESA PULAI GADING","DESA MUARA MEDAK","DESA SUKA JAYA","DESA SENAWAR JAYA","DESA SIMPANG BAYAT","DESA BAYAT ILIR","DESA PANGKALAN BAYAT","DESA MUARA BAHAR","DESA MEKAR JAYA","DESA MENDIS JAYA","DESA KEPAYANG","DESA WONOREJO","DESA LUBUK HARJO"],
  "Kecamatan Babat Toman":["DESA SEREKA","DESA SUGIRAYA","DESA SUGI WARAS","DESA BERUGE","DESA MUARA PUNJUNG","DESA BANGUN SARI","DESA TOMAN","DESA KASMARAN","DESA SUNGAI ANGIT","DESA SRIMULYO","DESA PANGKALAN JAYA"],
  "Kecamatan Batanghari Leko":["DESA BUKIT SEJAHTERA","DESA BUKIT PANGKUASAN","DESA TANAH ABANG","DESA TALANG LEBAN","DESA TALANG BULUH","DESA LUBUK BUAH","DESA SUNGAI NAPAL","DESA LUBUK BINTIALO","DESA SAKO SUBAN","DESA BUKIT SELABU","DESA SAUD","DESA TANJUNG BALI","DESA PINGGAP","DESA PENGATURAN","DESA ULAK KEMBANG","DESA PANGKALAN BULIAN"],
};

const DEFAULT_DEPOSITS = [
  {id:"demo1",tahun:"2024",kecamatan:"Kecamatan Sekayu",desa:"DESA SUKARAMI",kepalaDesa:"AHMAD FAUZI",operator:"BUDI SANTOSO",noHP:"081234567890",jenisTemuan:"Administrasi Keuangan",buktiSetor:null,buktiSetorName:"",tanggalSetor:"2025-12-18",noRekening:"149 09 28081",nilaiTemuan:15950000,submittedBy:"admin@admin.com",submittedByName:"ADMINISTRATOR",submittedAt:"2025-12-18T09:53:00Z",updatedAt:"2025-12-18T09:53:00Z",agreed:true},
  {id:"demo2",tahun:"2024",kecamatan:"Kecamatan Lalan",desa:"DESA KARANG AGUNG",kepalaDesa:"MUHAMMAD RIZKI",operator:"SITI AMINAH",noHP:"082198765432",jenisTemuan:"Pengelolaan Aset Desa",buktiSetor:null,buktiSetorName:"",tanggalSetor:"2025-11-20",noRekening:"149 08 31002",nilaiTemuan:8500000,submittedBy:"admin@admin.com",submittedByName:"ADMINISTRATOR",submittedAt:"2025-11-20T10:00:00Z",updatedAt:"2025-11-20T10:00:00Z",agreed:true},
  {id:"demo3",tahun:"2024",kecamatan:"Kecamatan Bayung Lencir",desa:"DESA MUARA MERANG",kepalaDesa:"HENDRA WIJAYA",operator:"DESI RATNA",noHP:"085312345678",jenisTemuan:"Fisik",buktiSetor:null,buktiSetorName:"",tanggalSetor:"2025-10-15",noRekening:"149 07 44210",nilaiTemuan:22300000,submittedBy:"admin@admin.com",submittedByName:"ADMINISTRATOR",submittedAt:"2025-10-15T14:30:00Z",updatedAt:"2025-10-15T14:30:00Z",agreed:true},
  {id:"demo4",tahun:"2025",kecamatan:"Kecamatan Babat Supat",desa:"DESA SUKA MAJU",kepalaDesa:"RUDI HARTONO",operator:"ANI SURYANI",noHP:"081367891234",jenisTemuan:"Perjalanan Dinas",buktiSetor:null,buktiSetorName:"",tanggalSetor:"2026-01-10",noRekening:"149 06 55890",nilaiTemuan:5200000,submittedBy:"admin@admin.com",submittedByName:"ADMINISTRATOR",submittedAt:"2026-01-10T08:15:00Z",updatedAt:"2026-01-10T08:15:00Z",agreed:true},
  {id:"demo5",tahun:"2025",kecamatan:"Kecamatan Sanga Desa",desa:"DESA AIR BALUI",kepalaDesa:"SURYA DARMA",operator:"RINA MARLINA",noHP:"087845671234",jenisTemuan:"Ketahanan Pangan",buktiSetor:null,buktiSetorName:"",tanggalSetor:"2026-02-05",noRekening:"149 05 66321",nilaiTemuan:12750000,submittedBy:"admin@admin.com",submittedByName:"ADMINISTRATOR",submittedAt:"2026-02-05T11:20:00Z",updatedAt:"2026-02-05T11:20:00Z",agreed:true},
  {id:"demo6",tahun:"2024",kecamatan:"Kecamatan Tungkal Jaya",desa:"DESA PENINGGALAN",kepalaDesa:"JOKO PRABOWO",operator:"YUNI ASTUTI",noHP:"089956781234",jenisTemuan:"Administrasi Keuangan",buktiSetor:null,buktiSetorName:"",tanggalSetor:"2025-09-28",noRekening:"149 04 77450",nilaiTemuan:18400000,submittedBy:"admin@admin.com",submittedByName:"ADMINISTRATOR",submittedAt:"2025-09-28T13:45:00Z",updatedAt:"2025-09-28T13:45:00Z",agreed:true},
  {id:"demo7",tahun:"2025",kecamatan:"Kecamatan Plakat Tinggi",desa:"DESA SIDOMUKTI",kepalaDesa:"AGUS SETIAWAN",operator:"DEWI SARTIKA",noHP:"081287654321",jenisTemuan:"Fisik",buktiSetor:null,buktiSetorName:"",tanggalSetor:"2026-03-12",noRekening:"149 03 88560",nilaiTemuan:31000000,submittedBy:"admin@admin.com",submittedByName:"ADMINISTRATOR",submittedAt:"2026-03-12T09:30:00Z",updatedAt:"2026-03-12T09:30:00Z",agreed:true},
  {id:"demo8",tahun:"2024",kecamatan:"Kecamatan Lais",desa:"DESA DANAU CALA",kepalaDesa:"BAMBANG SURYADI",operator:"LESTARI WULAN",noHP:"082134567891",jenisTemuan:"Pengelolaan Aset Desa",buktiSetor:null,buktiSetorName:"",tanggalSetor:"2025-08-22",noRekening:"149 02 99670",nilaiTemuan:9800000,submittedBy:"admin@admin.com",submittedByName:"ADMINISTRATOR",submittedAt:"2025-08-22T16:00:00Z",updatedAt:"2025-08-22T16:00:00Z",agreed:true},
];

const KECAMATAN_LIST = Object.keys(KEC_DESA).sort();
const PIE_COLORS = ["#1B4F72","#C5A55A","#27AE60","#E74C3C","#8E44AD","#F39C12","#16A085","#2C3E50"];
const SK = { users:"inspektorat_users", deposits:"inspektorat_deposits", logs:"inspektorat_logs" };

/* ============ HELPERS ============ */
const fmt = (n) => new Intl.NumberFormat("id-ID").format(n);
const fmtRp = (n) => `Rp ${fmt(n)}`;
const now = () => new Date().toISOString();
const dateStr = (iso) => { if(!iso) return "-"; try { return new Date(iso).toLocaleDateString("id-ID",{day:"2-digit",month:"short",year:"numeric"}); } catch { return iso; } };
const timeStr = (iso) => { if(!iso) return "-"; try { return new Date(iso).toLocaleString("id-ID",{day:"2-digit",month:"short",year:"numeric",hour:"2-digit",minute:"2-digit"}); } catch { return iso; } };

function loadData(key, fallback) {
  try { const d = localStorage.getItem(key); return d ? JSON.parse(d) : fallback; } catch { return fallback; }
}
function saveData(key, val) {
  try { localStorage.setItem(key, JSON.stringify(val)); } catch(e) { console.error("Save error", e); }
}

/* ============ LOGO ============ */
function LogoSVG({ size=48 }) {
  return (
    <svg width={size} height={size} viewBox="0 0 100 100" fill="none">
      <rect width="100" height="100" rx="16" fill="#1B4F72"/>
      <path d="M50 15 L30 85 H38 L50 40 L62 85 H70 Z" fill="#C5A55A"/>
      <circle cx="50" cy="25" r="6" fill="#27AE60"/>
      <path d="M25 70 Q50 55 75 70" stroke="#C5A55A" strokeWidth="3" fill="none"/>
      <text x="50" y="95" textAnchor="middle" fill="white" fontSize="8" fontWeight="bold">MUBA</text>
    </svg>
  );
}

/* ============ GLOBAL STYLES ============ */
const globalCSS = `
  * { box-sizing: border-box; }
  body { margin:0; font-family:'Segoe UI',system-ui,-apple-system,sans-serif; }
  @keyframes spin { to { transform:rotate(360deg); } }
  @keyframes fadeIn { from{opacity:0;transform:translateY(8px)} to{opacity:1;transform:translateY(0)} }
  .sidebar-btn{display:flex;align-items:center;gap:10px;width:100%;padding:12px 18px;border:none;background:none;color:#B0C4DE;cursor:pointer;font-size:14px;text-align:left;border-radius:8px;transition:all .15s;font-family:inherit}
  .sidebar-btn:hover{background:rgba(255,255,255,.08);color:#fff}
  .sidebar-btn.active{background:rgba(197,165,90,.2);color:#C5A55A;font-weight:600}
  .card{background:#fff;border-radius:12px;padding:24px;box-shadow:0 1px 3px rgba(0,0,0,.06)}
  .input{padding:10px 14px;border:1.5px solid #D5DBDB;border-radius:8px;font-size:14px;width:100%;box-sizing:border-box;outline:none;transition:border .15s;font-family:inherit}
  .input:focus{border-color:#1B4F72}
  select.input{appearance:auto}
  .btn-primary{padding:10px 24px;background:#1B4F72;color:#fff;border:none;border-radius:8px;cursor:pointer;font-size:14px;font-weight:600;transition:all .15s;font-family:inherit}
  .btn-primary:hover{background:#154360}
  .btn-gold{padding:10px 24px;background:#C5A55A;color:#fff;border:none;border-radius:8px;cursor:pointer;font-size:14px;font-weight:600;font-family:inherit}
  .btn-gold:hover{background:#B8960F}
  .btn-outline{padding:8px 16px;background:#fff;color:#1B4F72;border:1.5px solid #1B4F72;border-radius:8px;cursor:pointer;font-size:13px;font-weight:500;font-family:inherit}
  .btn-outline:hover{background:#1B4F72;color:#fff}
  .btn-danger{padding:8px 16px;background:#E74C3C;color:#fff;border:none;border-radius:8px;cursor:pointer;font-size:13px;font-family:inherit}
  .table{width:100%;border-collapse:separate;border-spacing:0}
  .table th{background:#1B4F72;color:#fff;padding:12px 14px;text-align:left;font-size:13px;font-weight:600}
  .table th:first-child{border-radius:8px 0 0 0} .table th:last-child{border-radius:0 8px 0 0}
  .table td{padding:10px 14px;border-bottom:1px solid #EBF0F3;font-size:13px}
  .table tr:hover td{background:#F7FAFC}
  .badge{display:inline-block;padding:3px 10px;border-radius:12px;font-size:11px;font-weight:600}
  .modal-overlay{position:fixed;inset:0;background:rgba(0,0,0,.5);display:flex;align-items:center;justify-content:center;z-index:100}
  .modal{background:#fff;border-radius:16px;padding:32px;max-width:700px;width:95%;max-height:90vh;overflow-y:auto}
  .stat-card{background:#fff;border-radius:12px;padding:20px;box-shadow:0 1px 3px rgba(0,0,0,.06);flex:1;min-width:200px}
  .file-upload{border:2px dashed #B0C4DE;border-radius:10px;padding:32px;text-align:center;cursor:pointer;transition:border-color .15s}
  .file-upload:hover{border-color:#1B4F72}
  @media(max-width:768px){.sidebar{display:none !important}.main-wrap{margin-left:0 !important}}
`;

/* ==================== MAIN APP ==================== */
export default function App() {
  const [currentUser, setCurrentUser] = useState(null);
  const [users, setUsers] = useState(()=>loadData(SK.users, DEFAULT_USERS));
  const [deposits, setDeposits] = useState(()=>loadData(SK.deposits, DEFAULT_DEPOSITS));
  const [logs, setLogs] = useState(()=>loadData(SK.logs, []));
  const [page, setPage] = useState("dashboard");
  const [showForm, setShowForm] = useState(false);
  const [loginForm, setLoginForm] = useState({email:"",password:"",name:""});
  const [isRegister, setIsRegister] = useState(false);
  const [loginError, setLoginError] = useState("");
  const [editingDeposit, setEditingDeposit] = useState(null);
  const [filterTahun, setFilterTahun] = useState("");
  const [filterKec, setFilterKec] = useState("");
  const [searchQuery, setSearchQuery] = useState("");
  const [detailDeposit, setDetailDeposit] = useState(null);
  const [sidebarOpen, setSidebarOpen] = useState(true);

  const isAdmin = currentUser && (ADMIN_EMAILS.includes(currentUser.email) || currentUser.role==="admin");

  // Persist on change
  useEffect(()=>{ saveData(SK.users, users); },[users]);
  useEffect(()=>{ saveData(SK.deposits, deposits); },[deposits]);
  useEffect(()=>{ saveData(SK.logs, logs); },[logs]);

  const addLog = useCallback((action)=>{
    if(!currentUser) return;
    const entry = {id:Date.now().toString(),email:currentUser.email,name:currentUser.name,action,time:now()};
    setLogs(prev=>[entry,...prev].slice(0,500));
  },[currentUser]);

  const handleLogin = ()=>{
    setLoginError("");
    const {email,password}=loginForm;
    if(!email||!password){setLoginError("Email dan password harus diisi");return;}
    const user=users.find(u=>u.email===email);
    if(!user){setLoginError("Akun tidak ditemukan. Silakan daftar.");return;}
    if(user.password!==password){setLoginError("Password salah");return;}
    if(user.active===false){setLoginError("Akun Anda dinonaktifkan. Hubungi admin.");return;}
    setCurrentUser(user);
    setLogs(prev=>[{id:Date.now().toString(),email,name:user.name,action:"Login",time:now()},...prev].slice(0,500));
  };

  const handleRegister = ()=>{
    setLoginError("");
    const {email,password,name}=loginForm;
    if(!email||!password||!name){setLoginError("Semua field harus diisi");return;}
    if(users.find(u=>u.email===email)){setLoginError("Email sudah terdaftar");return;}
    const role=ADMIN_EMAILS.includes(email)?"admin":"user";
    const newUser={email,password,name,role,createdAt:now(),active:true};
    setUsers(prev=>[...prev,newUser]);
    setCurrentUser(newUser);
    setLogs(prev=>[{id:Date.now().toString(),email,name,action:"Register & Login",time:now()},...prev].slice(0,500));
  };

  const handleLogout = ()=>{
    addLog("Logout");
    setCurrentUser(null);
    setPage("dashboard");
    setShowForm(false);
    setLoginForm({email:"",password:"",name:""});
  };

  if(!currentUser) return <><style>{globalCSS}</style><LoginPage form={loginForm} setForm={setLoginForm} onLogin={handleLogin} onRegister={handleRegister} isRegister={isRegister} setIsRegister={setIsRegister} error={loginError}/></>;

  return (
    <div style={{display:"flex",height:"100vh",background:"#F0F4F8",overflow:"hidden"}}>
      <style>{globalCSS}</style>

      {/* Mobile toggle */}
      <button onClick={()=>setSidebarOpen(!sidebarOpen)} style={{position:"fixed",top:12,left:12,zIndex:200,background:"#1B4F72",color:"#fff",border:"none",borderRadius:8,width:40,height:40,cursor:"pointer",display:"none",fontSize:20,alignItems:"center",justifyContent:"center"}}>☰</button>

      {/* Sidebar */}
      <div style={{width:260,background:"linear-gradient(180deg,#0D2137,#1B4F72)",display:"flex",flexDirection:"column",flexShrink:0}}>
        <div style={{padding:"24px 20px",borderBottom:"1px solid rgba(255,255,255,.1)"}}>
          <div style={{display:"flex",alignItems:"center",gap:12}}>
            <LogoSVG size={42}/>
            <div>
              <div style={{color:"#C5A55A",fontWeight:700,fontSize:13,letterSpacing:.5}}>INSPEKTORAT</div>
              <div style={{color:"#B0C4DE",fontSize:11}}>Kab. Musi Banyuasin</div>
            </div>
          </div>
        </div>
        <div style={{padding:"16px 12px",flex:1}}>
          <div style={{color:"#5D7B99",fontSize:11,fontWeight:600,padding:"8px 18px",letterSpacing:1}}>MENU</div>
          {[
            {id:"dashboard",icon:"📊",label:"Dashboard Overview"},
            {id:"monitoring",icon:"📋",label:"Data Monitoring"},
            ...(isAdmin?[{id:"accounts",icon:"👤",label:"Kelola Akun"},{id:"logs",icon:"📝",label:"Log Aktivitas"}]:[]),
          ].map(m=>(
            <button key={m.id} className={`sidebar-btn ${page===m.id?"active":""}`} onClick={()=>{setPage(m.id);setShowForm(false);}}>
              <span style={{fontSize:18}}>{m.icon}</span>{m.label}
            </button>
          ))}
        </div>
        <div style={{padding:"16px 12px",borderTop:"1px solid rgba(255,255,255,.1)"}}>
          <div style={{padding:"8px 18px",color:"#B0C4DE",fontSize:12,marginBottom:4}}>
            {currentUser.name}
            <span className="badge" style={{marginLeft:8,background:isAdmin?"rgba(197,165,90,.2)":"rgba(46,134,193,.2)",color:isAdmin?"#C5A55A":"#5DADE2"}}>{isAdmin?"Admin":"User"}</span>
          </div>
          <button className="sidebar-btn" onClick={handleLogout} style={{color:"#E74C3C"}}>
            <span style={{fontSize:18}}>🚪</span>Keluar
          </button>
        </div>
      </div>

      {/* Main Content */}
      <div style={{flex:1,overflow:"auto",padding:28}}>
        {showForm ? (
          <DepositForm deposits={deposits} setDeposits={setDeposits} currentUser={currentUser} addLog={addLog} onClose={()=>{setShowForm(false);setEditingDeposit(null);}} editing={editingDeposit}/>
        ) : page==="dashboard" ? (
          <DashboardPage deposits={deposits} onAdd={()=>setShowForm(true)}/>
        ) : page==="monitoring" ? (
          <MonitoringPage deposits={deposits} setDeposits={setDeposits} currentUser={currentUser} isAdmin={isAdmin} addLog={addLog}
            onEdit={d=>{setEditingDeposit(d);setShowForm(true);}} filterTahun={filterTahun} setFilterTahun={setFilterTahun}
            filterKec={filterKec} setFilterKec={setFilterKec} searchQuery={searchQuery} setSearchQuery={setSearchQuery}
            detailDeposit={detailDeposit} setDetailDeposit={setDetailDeposit}/>
        ) : page==="accounts" ? (
          <AccountsPage users={users} setUsers={setUsers}/>
        ) : page==="logs" ? (
          <LogsPage logs={logs}/>
        ) : null}
      </div>
    </div>
  );
}

/* ==================== LOGIN PAGE ==================== */
function LoginPage({form,setForm,onLogin,onRegister,isRegister,setIsRegister,error}) {
  return (
    <div style={{minHeight:"100vh",display:"flex",alignItems:"center",justifyContent:"center",background:"linear-gradient(135deg,#0D2137 0%,#1B4F72 50%,#2E86C1 100%)"}}>
      <div style={{background:"#fff",borderRadius:20,padding:"48px 40px",width:420,maxWidth:"95%",boxShadow:"0 20px 60px rgba(0,0,0,.3)",animation:"fadeIn .4s ease"}}>
        <div style={{textAlign:"center",marginBottom:32}}>
          <LogoSVG size={64}/>
          <h1 style={{margin:"16px 0 4px",fontSize:20,color:"#1B4F72",fontWeight:700}}>INSPEKTORAT</h1>
          <div style={{color:"#5D7B99",fontSize:13}}>Kabupaten Musi Banyuasin</div>
          <div style={{marginTop:8,background:"#C5A55A",color:"#fff",fontSize:11,padding:"6px 16px",borderRadius:20,display:"inline-block",fontWeight:600,letterSpacing:.5}}>
            MONITORING TINDAK LANJUT DANA DESA
          </div>
        </div>
        {error&&<div style={{background:"#FDEDEC",color:"#E74C3C",padding:"10px 14px",borderRadius:8,fontSize:13,marginBottom:16}}>{error}</div>}
        {isRegister&&(
          <div style={{marginBottom:14}}>
            <label style={{fontSize:12,fontWeight:600,color:"#5D7B99",marginBottom:4,display:"block"}}>Nama Lengkap</label>
            <input className="input" placeholder="Nama lengkap" value={form.name} onChange={e=>setForm({...form,name:e.target.value})}/>
          </div>
        )}
        <div style={{marginBottom:14}}>
          <label style={{fontSize:12,fontWeight:600,color:"#5D7B99",marginBottom:4,display:"block"}}>Email</label>
          <input className="input" type="email" placeholder="email@contoh.com" value={form.email} onChange={e=>setForm({...form,email:e.target.value})}/>
        </div>
        <div style={{marginBottom:20}}>
          <label style={{fontSize:12,fontWeight:600,color:"#5D7B99",marginBottom:4,display:"block"}}>Password</label>
          <input className="input" type="password" placeholder="••••••••" value={form.password} onChange={e=>setForm({...form,password:e.target.value})} onKeyDown={e=>e.key==="Enter"&&(isRegister?onRegister():onLogin())}/>
        </div>
        <button className="btn-primary" style={{width:"100%",padding:14,fontSize:15}} onClick={isRegister?onRegister:onLogin}>
          {isRegister?"Daftar Akun":"Masuk"}
        </button>
        <div style={{textAlign:"center",marginTop:18}}>
          <span style={{color:"#85929E",fontSize:13}}>
            {isRegister?"Sudah punya akun?":"Belum punya akun?"}{" "}
            <button onClick={()=>setIsRegister(!isRegister)} style={{background:"none",border:"none",color:"#1B4F72",fontWeight:600,cursor:"pointer",fontSize:13}}>
              {isRegister?"Masuk":"Daftar"}
            </button>
          </span>
        </div>
      </div>
    </div>
  );
}

/* ==================== DASHBOARD ==================== */
function DashboardPage({deposits,onAdd}) {
  const totalNilai = deposits.reduce((s,d)=>s+(Number(d.nilaiTemuan)||0),0);
  const byKec = useMemo(()=>{
    const m={}; deposits.forEach(d=>{ const k=(d.kecamatan||"").replace("Kecamatan ",""); m[k]=(m[k]||0)+(Number(d.nilaiTemuan)||0); });
    return Object.entries(m).map(([name,value])=>({name,value})).sort((a,b)=>b.value-a.value);
  },[deposits]);
  const byJenis = useMemo(()=>{
    const m={}; deposits.forEach(d=>{ m[d.jenisTemuan]=(m[d.jenisTemuan]||0)+1; });
    return Object.entries(m).map(([name,value])=>({name,value}));
  },[deposits]);
  const byTahun = useMemo(()=>{
    const m={}; deposits.forEach(d=>{ m[d.tahun]=(m[d.tahun]||0)+(Number(d.nilaiTemuan)||0); });
    return Object.entries(m).sort().map(([name,value])=>({name,value}));
  },[deposits]);

  return (
    <div style={{animation:"fadeIn .3s ease"}}>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:24,flexWrap:"wrap",gap:12}}>
        <div>
          <h2 style={{margin:0,color:"#1B4F72",fontSize:22}}>Dashboard Overview</h2>
          <p style={{margin:"4px 0 0",color:"#85929E",fontSize:14}}>Monitoring Tindak Lanjut Hasil Pengawasan Dana Desa</p>
        </div>
        <button className="btn-gold" onClick={onAdd} style={{display:"flex",alignItems:"center",gap:8,fontSize:15,padding:"12px 28px"}}>＋ Formulir Setoran</button>
      </div>

      <div style={{display:"flex",gap:16,marginBottom:24,flexWrap:"wrap"}}>
        {[
          {label:"Total Setoran",value:fmtRp(totalNilai),color:"#1B4F72",icon:"💰"},
          {label:"Jumlah Entri",value:deposits.length,color:"#27AE60",icon:"📄"},
          {label:"Kecamatan Aktif",value:new Set(deposits.map(d=>d.kecamatan)).size,color:"#2E86C1",icon:"🏘️"},
          {label:"Desa Aktif",value:new Set(deposits.map(d=>d.desa)).size,color:"#C5A55A",icon:"🏡"},
        ].map((s,i)=>(
          <div key={i} className="stat-card" style={{borderLeft:`4px solid ${s.color}`}}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center"}}>
              <div>
                <div style={{fontSize:12,color:"#85929E",fontWeight:600,marginBottom:4}}>{s.label}</div>
                <div style={{fontSize:22,fontWeight:700,color:s.color}}>{s.value}</div>
              </div>
              <span style={{fontSize:28}}>{s.icon}</span>
            </div>
          </div>
        ))}
      </div>

      {deposits.length===0 ? (
        <div className="card" style={{textAlign:"center",padding:60}}>
          <div style={{fontSize:48,marginBottom:16}}>📭</div>
          <h3 style={{color:"#1B4F72",margin:"0 0 8px"}}>Belum Ada Data</h3>
          <p style={{color:"#85929E",fontSize:14}}>Klik tombol "+ Formulir Setoran" untuk mulai menginput data.</p>
        </div>
      ) : (
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:20}}>
          <div className="card">
            <h4 style={{margin:"0 0 16px",color:"#1B4F72",fontSize:15}}>Nilai Temuan per Kecamatan</h4>
            <ResponsiveContainer width="100%" height={300}>
              <BarChart data={byKec.slice(0,10)} layout="vertical" margin={{left:10,right:20}}>
                <CartesianGrid strokeDasharray="3 3" stroke="#EBF0F3"/>
                <XAxis type="number" tickFormatter={v=>v>=1e6?(v/1e6).toFixed(1)+"jt":fmt(v)} fontSize={11}/>
                <YAxis type="category" dataKey="name" width={110} fontSize={11}/>
                <Tooltip formatter={v=>fmtRp(v)}/>
                <Bar dataKey="value" fill="#1B4F72" radius={[0,4,4,0]} name="Nilai"/>
              </BarChart>
            </ResponsiveContainer>
          </div>
          <div className="card">
            <h4 style={{margin:"0 0 16px",color:"#1B4F72",fontSize:15}}>Distribusi Jenis Temuan</h4>
            <ResponsiveContainer width="100%" height={300}>
              <PieChart>
                <Pie data={byJenis} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={100} label={({name,percent})=>`${name} (${(percent*100).toFixed(0)}%)`} fontSize={11}>
                  {byJenis.map((_,i)=><Cell key={i} fill={PIE_COLORS[i%PIE_COLORS.length]}/>)}
                </Pie>
                <Tooltip/>
              </PieChart>
            </ResponsiveContainer>
          </div>
          <div className="card" style={{gridColumn:"1/-1"}}>
            <h4 style={{margin:"0 0 16px",color:"#1B4F72",fontSize:15}}>Nilai Temuan per Tahun Pemeriksaan</h4>
            <ResponsiveContainer width="100%" height={250}>
              <BarChart data={byTahun} margin={{left:10,right:20}}>
                <CartesianGrid strokeDasharray="3 3" stroke="#EBF0F3"/>
                <XAxis dataKey="name" fontSize={12}/>
                <YAxis tickFormatter={v=>v>=1e6?(v/1e6).toFixed(1)+"jt":fmt(v)} fontSize={11}/>
                <Tooltip formatter={v=>fmtRp(v)}/>
                <Bar dataKey="value" fill="#C5A55A" radius={[4,4,0,0]} name="Nilai"/>
              </BarChart>
            </ResponsiveContainer>
          </div>
          <div className="card" style={{gridColumn:"1/-1"}}>
            <h4 style={{margin:"0 0 16px",color:"#1B4F72",fontSize:15}}>5 Entri Terbaru</h4>
            <div style={{overflowX:"auto"}}>
              <table className="table">
                <thead><tr><th>Tanggal</th><th>Kecamatan</th><th>Desa</th><th>Jenis Temuan</th><th>Nilai Temuan</th><th>Oleh</th></tr></thead>
                <tbody>
                  {deposits.slice(-5).reverse().map((d,i)=>(
                    <tr key={i}>
                      <td>{dateStr(d.tanggalSetor)}</td>
                      <td>{(d.kecamatan||"").replace("Kecamatan ","")}</td>
                      <td>{d.desa}</td>
                      <td><span className="badge" style={{background:"#EBF5FB",color:"#1B4F72"}}>{d.jenisTemuan}</span></td>
                      <td style={{fontWeight:600}}>{fmtRp(d.nilaiTemuan||0)}</td>
                      <td>{d.submittedByName||d.submittedBy}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

/* ==================== DEPOSIT FORM ==================== */
function DepositForm({deposits,setDeposits,currentUser,addLog,onClose,editing}) {
  const blank = {tahun:"",kecamatan:"",desa:"",kepalaDesa:"",operator:"",noHP:"",jenisTemuan:"",jenisTemuanLain:"",buktiSetor:null,buktiSetorName:"",tanggalSetor:"",noRekening:"",nilaiTemuan:"",agreed:false};
  const [form, setForm] = useState(editing?{...editing,nilaiTemuan:String(editing.nilaiTemuan||""),agreed:true}:blank);
  const [errors, setErrors] = useState({});
  const [preview, setPreview] = useState(editing?.buktiSetor||null);

  const desaList = form.kecamatan?(KEC_DESA[form.kecamatan]||[]):[];
  const suratLink = form.kecamatan?SURAT_BUPATI[form.kecamatan]:null;

  const handleFile = (e)=>{
    const file=e.target.files?.[0]; if(!file) return;
    const reader=new FileReader();
    reader.onload=(ev)=>{ setForm(f=>({...f,buktiSetor:ev.target.result,buktiSetorName:file.name})); setPreview(ev.target.result); };
    reader.readAsDataURL(file);
  };

  const validate = ()=>{
    const e={};
    if(!form.tahun) e.tahun="Wajib dipilih";
    if(!form.kecamatan) e.kecamatan="Wajib dipilih";
    if(!form.desa) e.desa="Wajib dipilih";
    if(!form.kepalaDesa) e.kepalaDesa="Wajib diisi";
    if(!form.operator) e.operator="Wajib diisi";
    if(!form.noHP||!/^\d+$/.test(form.noHP)) e.noHP="Harus angka";
    if(!form.jenisTemuan) e.jenisTemuan="Wajib dipilih";
    if(form.jenisTemuan==="Lainnya"&&!form.jenisTemuanLain) e.jenisTemuanLain="Wajib diisi";
    if(!form.buktiSetor) e.buktiSetor="Wajib upload";
    if(!form.tanggalSetor) e.tanggalSetor="Wajib diisi";
    if(!form.noRekening) e.noRekening="Wajib diisi";
    if(!form.nilaiTemuan||isNaN(Number(form.nilaiTemuan))) e.nilaiTemuan="Harus angka";
    if(!form.agreed) e.agreed="Harus dicentang";
    setErrors(e); return Object.keys(e).length===0;
  };

  const handleSubmit = ()=>{
    if(!validate()) return;
    const entry={...form,id:editing?.id||Date.now().toString(),jenisTemuan:form.jenisTemuan==="Lainnya"?form.jenisTemuanLain:form.jenisTemuan,nilaiTemuan:Number(form.nilaiTemuan),submittedBy:currentUser.email,submittedByName:currentUser.name,submittedAt:editing?.submittedAt||now(),updatedAt:now()};
    if(editing){ setDeposits(prev=>prev.map(d=>d.id===editing.id?entry:d)); addLog(`Edit data setoran: ${entry.desa}`); }
    else{ setDeposits(prev=>[...prev,entry]); addLog(`Submit formulir setoran: ${entry.desa}`); }
    onClose();
  };

  const Field = ({label,error,required,children})=>(
    <div style={{marginBottom:16}}>
      <label style={{fontSize:13,fontWeight:600,color:"#1B4F72",marginBottom:6,display:"block"}}>{label}{required&&<span style={{color:"#E74C3C"}}> *</span>}</label>
      {children}
      {error&&<div style={{color:"#E74C3C",fontSize:12,marginTop:4}}>{error}</div>}
    </div>
  );

  return (
    <div style={{animation:"fadeIn .3s ease",maxWidth:760,margin:"0 auto"}}>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:24}}>
        <div><h2 style={{margin:0,color:"#1B4F72"}}>{editing?"Edit":"Tambah"} Formulir Setoran</h2><p style={{margin:"4px 0 0",color:"#85929E",fontSize:14}}>Lengkapi data berikut dengan benar</p></div>
        <button className="btn-outline" onClick={onClose}>← Kembali</button>
      </div>
      <div className="card">
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"0 20px"}}>
          <Field label="Tahun Pemeriksaan" error={errors.tahun} required>
            <select className="input" value={form.tahun} onChange={e=>setForm({...form,tahun:e.target.value})}><option value="">-- Pilih Tahun --</option>{TAHUN_OPTIONS.map(t=><option key={t} value={t}>{t}</option>)}</select>
          </Field>
          <Field label="Nama Kecamatan" error={errors.kecamatan} required>
            <select className="input" value={form.kecamatan} onChange={e=>setForm({...form,kecamatan:e.target.value,desa:""})}><option value="">-- Pilih Kecamatan --</option>{KECAMATAN_LIST.map(k=><option key={k} value={k}>{k}</option>)}</select>
          </Field>
          <Field label="Nama Desa" error={errors.desa} required>
            <select className="input" value={form.desa} onChange={e=>setForm({...form,desa:e.target.value})} disabled={!form.kecamatan}><option value="">-- Pilih Desa --</option>{desaList.map(d=><option key={d} value={d}>{d}</option>)}</select>
          </Field>
          <Field label="Nama Kepala Desa" error={errors.kepalaDesa} required>
            <input className="input" placeholder="NAMA KEPALA DESA" value={form.kepalaDesa} onChange={e=>setForm({...form,kepalaDesa:e.target.value.toUpperCase().replace(/[^A-Z ]/g,"")})}/>
          </Field>
          <Field label="Nama Operator / Penanggung Jawab" error={errors.operator} required>
            <input className="input" placeholder="NAMA OPERATOR" value={form.operator} onChange={e=>setForm({...form,operator:e.target.value.toUpperCase().replace(/[^A-Z ]/g,"")})}/>
          </Field>
          <Field label="Nomor HP Aktif" error={errors.noHP} required>
            <input className="input" placeholder="08xxxxxxxxxx" value={form.noHP} onChange={e=>setForm({...form,noHP:e.target.value.replace(/\D/g,"")})}/>
          </Field>
        </div>
        <Field label="Surat Bupati / Stressing">
          {suratLink?<a href={suratLink} target="_blank" rel="noopener noreferrer" style={{color:"#2E86C1",fontSize:13,wordBreak:"break-all"}}>📎 Lihat Surat Bupati untuk {form.kecamatan}</a>:<span style={{color:"#85929E",fontSize:13}}>Pilih kecamatan terlebih dahulu</span>}
        </Field>
        <Field label="Jenis Temuan" error={errors.jenisTemuan} required>
          <select className="input" value={form.jenisTemuan} onChange={e=>setForm({...form,jenisTemuan:e.target.value})}><option value="">-- Pilih Jenis Temuan --</option>{JENIS_TEMUAN.map(j=><option key={j} value={j}>{j}</option>)}</select>
        </Field>
        {form.jenisTemuan==="Lainnya"&&(
          <Field label="Jenis Temuan Lainnya" error={errors.jenisTemuanLain} required>
            <input className="input" placeholder="Sebutkan jenis temuan" value={form.jenisTemuanLain} onChange={e=>setForm({...form,jenisTemuanLain:e.target.value})}/>
          </Field>
        )}
        <Field label="Bukti Setor (Foto/PDF)" error={errors.buktiSetor} required>
          <div className="file-upload" onClick={()=>document.getElementById("file-input").click()}>
            <input id="file-input" type="file" accept="image/*,.pdf" style={{display:"none"}} onChange={handleFile}/>
            {preview?(
              <div>
                {preview.startsWith("data:image")?<img src={preview} alt="preview" style={{maxWidth:"100%",maxHeight:200,borderRadius:8}}/>:<div style={{fontSize:14,color:"#1B4F72"}}>📄 {form.buktiSetorName}</div>}
                <div style={{color:"#85929E",fontSize:12,marginTop:8}}>Klik untuk ganti file</div>
              </div>
            ):(
              <div>
                <div style={{fontSize:36,marginBottom:8}}>📤</div>
                <div style={{color:"#1B4F72",fontWeight:600}}>Klik untuk upload foto/PDF bukti setor</div>
                <div style={{color:"#85929E",fontSize:12,marginTop:4}}>Format: JPG, PNG, PDF</div>
              </div>
            )}
          </div>
        </Field>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:"0 20px"}}>
          <Field label="Tanggal Penyetoran" error={errors.tanggalSetor} required>
            <input className="input" type="date" value={form.tanggalSetor} onChange={e=>setForm({...form,tanggalSetor:e.target.value})}/>
          </Field>
          <Field label="Nomor Rekening" error={errors.noRekening} required>
            <input className="input" placeholder="No. Rekening" value={form.noRekening} onChange={e=>setForm({...form,noRekening:e.target.value})}/>
          </Field>
          <Field label="Nilai Temuan (Rp)" error={errors.nilaiTemuan} required>
            <input className="input" placeholder="15950000" value={form.nilaiTemuan} onChange={e=>setForm({...form,nilaiTemuan:e.target.value.replace(/\D/g,"")})}/>
            {form.nilaiTemuan&&!isNaN(Number(form.nilaiTemuan))&&<div style={{color:"#27AE60",fontSize:12,marginTop:4}}>{fmtRp(Number(form.nilaiTemuan))}</div>}
          </Field>
        </div>
        <div style={{background:"#FEF9E7",borderRadius:10,padding:16,marginTop:8,marginBottom:20,border:"1px solid #F9E79F"}}>
          <label style={{display:"flex",gap:10,cursor:"pointer",fontSize:13,color:"#7D6608",lineHeight:1.6}}>
            <input type="checkbox" checked={form.agreed} onChange={e=>setForm({...form,agreed:e.target.checked})} style={{marginTop:3,flexShrink:0}}/>
            <span>Saya menyatakan bahwa bukti setor yang diunggah merupakan dokumen resmi, benar, lengkap dan dapat dipertanggungjawabkan. Apabila terdapat ketidaksesuaian, saya bersedia melakukan perbaikan sesuai hasil pemeriksaan.</span>
          </label>
          {errors.agreed&&<div style={{color:"#E74C3C",fontSize:12,marginTop:6}}>{errors.agreed}</div>}
        </div>
        <div style={{display:"flex",gap:12,justifyContent:"flex-end"}}>
          <button className="btn-outline" onClick={onClose}>Batal</button>
          <button className="btn-primary" onClick={handleSubmit} style={{padding:"12px 36px"}}>{editing?"Simpan Perubahan":"Submit Formulir"} ✓</button>
        </div>
      </div>
    </div>
  );
}

/* ==================== MONITORING ==================== */
function MonitoringPage({deposits,setDeposits,currentUser,isAdmin,addLog,onEdit,filterTahun,setFilterTahun,filterKec,setFilterKec,searchQuery,setSearchQuery,detailDeposit,setDetailDeposit}) {
  const filtered = useMemo(()=>{
    return deposits.filter(d=>{
      if(filterTahun&&d.tahun!==filterTahun) return false;
      if(filterKec&&d.kecamatan!==filterKec) return false;
      if(searchQuery){ const q=searchQuery.toLowerCase(); return (d.desa||"").toLowerCase().includes(q)||(d.kepalaDesa||"").toLowerCase().includes(q)||(d.operator||"").toLowerCase().includes(q)||(d.kecamatan||"").toLowerCase().includes(q); }
      return true;
    });
  },[deposits,filterTahun,filterKec,searchQuery]);

  const handleExport = ()=>{
    const rows=filtered.map((d,i)=>({"No":i+1,"Tahun Pemeriksaan":d.tahun,"Kecamatan":d.kecamatan,"Desa":d.desa,"Kepala Desa":d.kepalaDesa,"Operator":d.operator,"No HP":d.noHP,"Jenis Temuan":d.jenisTemuan,"Tanggal Setor":d.tanggalSetor,"No Rekening":d.noRekening,"Nilai Temuan":d.nilaiTemuan,"Diinput Oleh":d.submittedByName||d.submittedBy,"Tanggal Input":dateStr(d.submittedAt)}));
    const ws=XLSX.utils.json_to_sheet(rows);
    ws["!cols"]=Object.keys(rows[0]||{}).map(k=>({wch:Math.max(k.length+2,...rows.map(r=>(String(r[k]||"")).length+2))}));
    const wb=XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb,ws,"Data Monitoring");
    XLSX.writeFile(wb,`Monitoring_TLHP_DanaDesa_${new Date().toISOString().slice(0,10)}.xlsx`);
    addLog("Export data monitoring ke Excel");
  };

  const handleDelete = (dep)=>{
    if(!window.confirm(`Hapus data setoran ${dep.desa}?`)) return;
    setDeposits(prev=>prev.filter(d=>d.id!==dep.id));
    addLog(`Hapus data setoran: ${dep.desa}`);
  };

  return (
    <div style={{animation:"fadeIn .3s ease"}}>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:20}}>
        <h2 style={{margin:0,color:"#1B4F72"}}>Data Monitoring</h2>
        <button className="btn-gold" onClick={handleExport} style={{display:"flex",alignItems:"center",gap:6}}>📥 Export Excel</button>
      </div>
      <div className="card" style={{marginBottom:20,padding:16}}>
        <div style={{display:"flex",gap:12,flexWrap:"wrap",alignItems:"center"}}>
          <select className="input" style={{width:160}} value={filterTahun} onChange={e=>setFilterTahun(e.target.value)}><option value="">Semua Tahun</option>{TAHUN_OPTIONS.map(t=><option key={t} value={t}>{t}</option>)}</select>
          <select className="input" style={{width:220}} value={filterKec} onChange={e=>setFilterKec(e.target.value)}><option value="">Semua Kecamatan</option>{KECAMATAN_LIST.map(k=><option key={k} value={k}>{k}</option>)}</select>
          <input className="input" style={{width:220}} placeholder="🔍 Cari desa, kepala desa..." value={searchQuery} onChange={e=>setSearchQuery(e.target.value)}/>
          <span style={{color:"#85929E",fontSize:13}}>{filtered.length} dari {deposits.length} data</span>
        </div>
      </div>
      <div className="card" style={{padding:0,overflow:"hidden"}}>
        <div style={{overflowX:"auto"}}>
          <table className="table">
            <thead><tr><th>No</th><th>Tahun</th><th>Kecamatan</th><th>Desa</th><th>Kepala Desa</th><th>Jenis Temuan</th><th>Nilai Temuan</th><th>Tgl Setor</th><th>Aksi</th></tr></thead>
            <tbody>
              {filtered.length===0?(
                <tr><td colSpan={9} style={{textAlign:"center",padding:40,color:"#85929E"}}>Tidak ada data ditemukan</td></tr>
              ):filtered.map((d,i)=>(
                <tr key={d.id}>
                  <td>{i+1}</td><td>{d.tahun}</td><td style={{fontSize:12}}>{(d.kecamatan||"").replace("Kecamatan ","")}</td><td>{d.desa}</td><td>{d.kepalaDesa}</td>
                  <td><span className="badge" style={{background:"#EBF5FB",color:"#1B4F72"}}>{d.jenisTemuan}</span></td>
                  <td style={{fontWeight:600,whiteSpace:"nowrap"}}>{fmtRp(d.nilaiTemuan||0)}</td>
                  <td style={{whiteSpace:"nowrap"}}>{dateStr(d.tanggalSetor)}</td>
                  <td>
                    <div style={{display:"flex",gap:6}}>
                      <button className="btn-outline" style={{padding:"4px 10px",fontSize:12}} onClick={()=>setDetailDeposit(d)}>👁</button>
                      {(isAdmin||d.submittedBy===currentUser.email)&&(
                        <>
                          <button className="btn-outline" style={{padding:"4px 10px",fontSize:12}} onClick={()=>onEdit(d)}>✏️</button>
                          <button className="btn-danger" style={{padding:"4px 10px",fontSize:12}} onClick={()=>handleDelete(d)}>🗑</button>
                        </>
                      )}
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {detailDeposit&&(
        <div className="modal-overlay" onClick={()=>setDetailDeposit(null)}>
          <div className="modal" onClick={e=>e.stopPropagation()}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:20}}>
              <h3 style={{margin:0,color:"#1B4F72"}}>Detail Formulir Setoran</h3>
              <button onClick={()=>setDetailDeposit(null)} style={{background:"none",border:"none",fontSize:22,cursor:"pointer",color:"#85929E"}}>✕</button>
            </div>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"12px 24px"}}>
              {[["Tahun Pemeriksaan",detailDeposit.tahun],["Kecamatan",detailDeposit.kecamatan],["Desa",detailDeposit.desa],["Kepala Desa",detailDeposit.kepalaDesa],["Operator",detailDeposit.operator],["No HP",detailDeposit.noHP],["Jenis Temuan",detailDeposit.jenisTemuan],["Tanggal Setor",dateStr(detailDeposit.tanggalSetor)],["No Rekening",detailDeposit.noRekening],["Nilai Temuan",fmtRp(detailDeposit.nilaiTemuan||0)],["Diinput Oleh",detailDeposit.submittedByName||detailDeposit.submittedBy],["Tanggal Input",timeStr(detailDeposit.submittedAt)]].map(([k,v],i)=>(
                <div key={i}><div style={{fontSize:11,color:"#85929E",fontWeight:600,marginBottom:2}}>{k}</div><div style={{fontSize:14,color:"#1B4F72",fontWeight:500}}>{v||"-"}</div></div>
              ))}
            </div>
            {detailDeposit.buktiSetor&&detailDeposit.buktiSetor.startsWith("data:image")&&(
              <div style={{marginTop:20}}><div style={{fontSize:11,color:"#85929E",fontWeight:600,marginBottom:6}}>Bukti Setor</div><img src={detailDeposit.buktiSetor} alt="Bukti" style={{maxWidth:"100%",maxHeight:300,borderRadius:8,border:"1px solid #EBF0F3"}}/></div>
            )}
          </div>
        </div>
      )}
    </div>
  );
}

/* ==================== ACCOUNTS ==================== */
function AccountsPage({users,setUsers}) {
  const [newUser,setNewUser]=useState({name:"",email:"",password:"",role:"user"});
  const [msg,setMsg]=useState("");

  const handleAdd = ()=>{
    if(!newUser.name||!newUser.email||!newUser.password){setMsg("Semua field wajib diisi");return;}
    if(users.find(u=>u.email===newUser.email)){setMsg("Email sudah terdaftar");return;}
    setUsers(prev=>[...prev,{...newUser,createdAt:now(),active:true}]);
    setNewUser({name:"",email:"",password:"",role:"user"});
    setMsg("Akun berhasil ditambahkan!"); setTimeout(()=>setMsg(""),3000);
  };

  return (
    <div style={{animation:"fadeIn .3s ease"}}>
      <h2 style={{margin:"0 0 20px",color:"#1B4F72"}}>Kelola Akun</h2>
      <div className="card" style={{marginBottom:20}}>
        <h4 style={{margin:"0 0 16px",color:"#1B4F72"}}>Tambah Akun Baru</h4>
        {msg&&<div style={{padding:"8px 14px",borderRadius:8,marginBottom:12,fontSize:13,background:msg.includes("berhasil")?"#D5F5E3":"#FDEDEC",color:msg.includes("berhasil")?"#27AE60":"#E74C3C"}}>{msg}</div>}
        <div style={{display:"flex",gap:12,flexWrap:"wrap",alignItems:"flex-end"}}>
          <div><label style={{fontSize:12,color:"#85929E",display:"block",marginBottom:4}}>Nama</label><input className="input" style={{width:180}} value={newUser.name} onChange={e=>setNewUser({...newUser,name:e.target.value})}/></div>
          <div><label style={{fontSize:12,color:"#85929E",display:"block",marginBottom:4}}>Email</label><input className="input" style={{width:220}} type="email" value={newUser.email} onChange={e=>setNewUser({...newUser,email:e.target.value})}/></div>
          <div><label style={{fontSize:12,color:"#85929E",display:"block",marginBottom:4}}>Password</label><input className="input" style={{width:160}} type="password" value={newUser.password} onChange={e=>setNewUser({...newUser,password:e.target.value})}/></div>
          <div><label style={{fontSize:12,color:"#85929E",display:"block",marginBottom:4}}>Role</label><select className="input" style={{width:120}} value={newUser.role} onChange={e=>setNewUser({...newUser,role:e.target.value})}><option value="user">User</option><option value="admin">Admin</option></select></div>
          <button className="btn-primary" onClick={handleAdd}>Tambah</button>
        </div>
      </div>
      <div className="card" style={{padding:0,overflow:"hidden"}}>
        <table className="table">
          <thead><tr><th>Nama</th><th>Email</th><th>Role</th><th>Terdaftar</th><th>Status</th><th>Aksi</th></tr></thead>
          <tbody>
            {users.map((u,i)=>(
              <tr key={i}>
                <td style={{fontWeight:500}}>{u.name}</td><td>{u.email}</td>
                <td><span className="badge" style={{background:u.role==="admin"?"rgba(197,165,90,.15)":"rgba(46,134,193,.15)",color:u.role==="admin"?"#C5A55A":"#2E86C1"}}>{u.role==="admin"?"Admin":"User"}</span></td>
                <td style={{fontSize:12}}>{dateStr(u.createdAt)}</td>
                <td><span className="badge" style={{background:u.active!==false?"#D5F5E3":"#FDEDEC",color:u.active!==false?"#27AE60":"#E74C3C"}}>{u.active!==false?"Aktif":"Nonaktif"}</span></td>
                <td>
                  <div style={{display:"flex",gap:6}}>
                    <button className="btn-outline" style={{padding:"4px 10px",fontSize:12}} onClick={()=>setUsers(prev=>prev.map(x=>x.email===u.email?{...x,active:!x.active}:x))}>{u.active!==false?"Nonaktifkan":"Aktifkan"}</button>
                    <button className="btn-outline" style={{padding:"4px 10px",fontSize:12}} onClick={()=>setUsers(prev=>prev.map(x=>x.email===u.email?{...x,role:x.role==="admin"?"user":"admin"}:x))}>{u.role==="admin"?"→ User":"→ Admin"}</button>
                  </div>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

/* ==================== LOG AKTIVITAS ==================== */
function LogsPage({logs}) {
  const [f,setF]=useState("");
  const shown=f?logs.filter(l=>l.action.toLowerCase().includes(f.toLowerCase())||l.email.toLowerCase().includes(f.toLowerCase())||(l.name||"").toLowerCase().includes(f.toLowerCase())):logs;
  return (
    <div style={{animation:"fadeIn .3s ease"}}>
      <h2 style={{margin:"0 0 20px",color:"#1B4F72"}}>Log Aktivitas</h2>
      <div className="card" style={{marginBottom:16,padding:16}}>
        <input className="input" style={{maxWidth:360}} placeholder="🔍 Cari aktivitas, email, nama..." value={f} onChange={e=>setF(e.target.value)}/>
      </div>
      <div className="card" style={{padding:0,overflow:"hidden"}}>
        <table className="table">
          <thead><tr><th>Waktu</th><th>Nama</th><th>Email</th><th>Aktivitas</th></tr></thead>
          <tbody>
            {shown.length===0?(
              <tr><td colSpan={4} style={{textAlign:"center",padding:40,color:"#85929E"}}>Belum ada log aktivitas</td></tr>
            ):shown.slice(0,100).map((l,i)=>(
              <tr key={i}>
                <td style={{whiteSpace:"nowrap",fontSize:12}}>{timeStr(l.time)}</td>
                <td style={{fontWeight:500}}>{l.name||"-"}</td>
                <td style={{fontSize:12}}>{l.email}</td>
                <td><span className="badge" style={{background:l.action.includes("Login")?"#D5F5E3":l.action.includes("Logout")?"#FDEDEC":l.action.includes("Hapus")?"#FADBD8":"#EBF5FB",color:l.action.includes("Login")?"#27AE60":l.action.includes("Logout")?"#E74C3C":l.action.includes("Hapus")?"#C0392B":"#1B4F72"}}>{l.action}</span></td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}
