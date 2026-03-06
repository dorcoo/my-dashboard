import React, { useState, useMemo, useRef, useEffect } from 'react';
import { 
  XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, 
  AreaChart, Area, Legend, ReferenceLine
} from 'recharts';
import { 
  LayoutDashboard, TrendingUp, Package, Search, 
  History, Database, Menu, X, ChevronRight, AlertCircle, 
  Zap, ArrowUpRight, ArrowDownRight, Target, Calendar, Upload, FileText, Plus,
  BarChart2, List, DollarSign, Award, Info, ArrowUpDown, Filter, Loader2, Trash2, ChevronUp, ChevronDown
} from 'lucide-react';

// --- Firebase 클라우드 DB 연동 필수 모듈 ---
import { initializeApp } from 'firebase/app';
import { getAuth, signInWithCustomToken, signInAnonymously, onAuthStateChanged } from 'firebase/auth';
import { getFirestore, collection, onSnapshot, doc, writeBatch, query, getDocs } from 'firebase/firestore';

// 환경 변수 기반 Firebase 초기화 설정
const firebaseConfig = typeof __firebase_config !== 'undefined' ? JSON.parse(__firebase_config) : {};
const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);
const appId = typeof __app_id !== 'undefined' ? __app_id : 'default-app-id';

// 차트 및 UI용 색상 팔레트 정의
const COLORS = ['#3b82f6', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#06b6d4', '#ec4899', '#14b8a6', '#f97316'];

const App = () => {
  const [user, setUser] = useState(null);
  const [isUploading, setIsUploading] = useState(false);
  const [isDeleting, setIsDeleting] = useState(false);
  const [uploadProgress, setUploadProgress] = useState(0);

  const [activeTab, setActiveTab] = useState('data-upload');
  const [selectedPid, setSelectedPid] = useState('');
  const [isSidebarOpen, setSidebarOpen] = useState(true);
  const [timeSeriesData, setTimeSeriesData] = useState([]);
  const [products, setProducts] = useState([]);
  const [isLibLoaded, setIsLibLoaded] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [isModalOpen, setIsModalOpen] = useState(false);
  
  const [sortBy, setSortBy] = useState('payments');
  const [sortOrder, setSortOrder] = useState('desc');
  const [showOnlySeo, setShowOnlySeo] = useState(false); 
  
  const fileInputRef = useRef(null);

  // 1. Firebase 인증 처리
  useEffect(() => {
    const initAuth = async () => {
      try {
        if (typeof __initial_auth_token !== 'undefined' && __initial_auth_token) {
          await signInWithCustomToken(auth, __initial_auth_token);
        } else {
          await signInAnonymously(auth);
        }
      } catch (error) {
        console.error('Auth Error:', error);
      }
    };
    initAuth();
    const unsubscribe = onAuthStateChanged(auth, (currentUser) => {
      setUser(currentUser);
    });
    return () => unsubscribe();
  }, []);

  // 2. Cloud DB 실시간 동기화
  useEffect(() => {
    if (!user) return;
    const collRef = collection(db, 'artifacts', appId, 'users', user.uid, 'store_data');
    const unsubscribe = onSnapshot(collRef, (snapshot) => {
      const dbData = snapshot.docs.map(doc => doc.data());
      setTimeSeriesData(dbData);
      
      const productMap = new Map();
      const sortedData = [...dbData].sort((a, b) => a.date.localeCompare(b.date));
      sortedData.forEach(e => {
        if (e.productId) productMap.set(e.productId, { id: e.productId, name: e.name });
      });
      setProducts(Array.from(productMap.values()));
    }, (error) => {
      console.error("Firestore Sync Error:", error);
    });
    return () => unsubscribe();
  }, [user]);

  // 라이브러리 로드
  useEffect(() => {
    const script = document.createElement('script');
    script.src = "https://cdn.sheetjs.com/xlsx-0.20.1/package/dist/xlsx.full.min.js";
    script.onload = () => setIsLibLoaded(true);
    document.head.appendChild(script);
  }, []);

  // 3. 엑셀 파일 처리 및 배치 업로드 (오류 방지 및 호환성 강화 로직 추가)
  const handleFileUpload = async (event) => {
    const files = Array.from(event.target.files);
    if (!files.length || !isLibLoaded || !user) return;
    setIsUploading(true);
    setUploadProgress(0);

    const parseFile = (file) => {
      return new Promise((resolve) => {
        const dateMatch = file.name.match(/(\d{4}-\d{2}-\d{2})/);
        const fileDate = dateMatch ? dateMatch[0].split('-').slice(1).join('.') : 'New';
        const reader = new FileReader();
        
        reader.onload = (e) => {
          try {
            let workbook;
            const data = new Uint8Array(e.target.result);
            
            try {
              // 시도 1: 일반적인 엑셀(XLSX, 암호화된 ZIP) 포맷으로 읽기 시도
              workbook = window.XLSX.read(data, { type: 'array' });
              if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
                throw new Error("No sheets found");
              }
            } catch (err1) {
              // 시도 2: 가짜 엑셀 (HTML 테이블이나 CSV)일 경우 텍스트로 읽기 시도
              try {
                const text = new TextDecoder("utf-8").decode(e.target.result);
                workbook = window.XLSX.read(text, { type: 'string' });
              } catch (err2) {
                // 시도 3: 네이버 스마트스토어에서 자주 쓰는 EUC-KR 인코딩으로 우회
                const textEuc = new TextDecoder("euc-kr").decode(e.target.result);
                workbook = window.XLSX.read(textEuc, { type: 'string' });
              }
            }

            const jsonData = window.XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]]);
            const entries = jsonData.map(row => {
              const rowValues = Object.values(row);
              if (rowValues.length < 10) return null;
              return {
                date: fileDate,
                productId: String(row['상품ID'] || rowValues[5] || '').trim(),
                name: String(row['상품명'] || rowValues[4] || '').trim(),
                keyword: String(row['키워드'] || rowValues[8] || '(기타)').trim(),
                payments: parseFloat(row['결제수(과거 14일간 기여도추정)'] || rowValues[9]) || 0,
                amount: parseFloat(row['결제금액(과거 14일간 기여도추정)'] || rowValues[10]) || 0,
              };
            }).filter(e => e && e.productId);
            resolve(entries);
          } catch (err) { 
            console.error("파일 파싱 완전 실패:", err);
            resolve([]); 
          }
        };
        reader.onerror = () => resolve([]);
        reader.readAsArrayBuffer(file);
      });
    };

    const allData = (await Promise.all(files.map(parseFile))).flat();
    if (allData.length > 0) {
      const CHUNK_SIZE = 400;
      for (let i = 0; i < allData.length; i += CHUNK_SIZE) {
        const chunk = allData.slice(i, i + CHUNK_SIZE);
        const batch = writeBatch(db);
        chunk.forEach(entry => {
          const safeKey = entry.keyword.replace(/[^a-zA-Z0-9가-힣]/g, '_');
          const docId = btoa(encodeURIComponent(`${entry.date}_${entry.productId}_${safeKey}`)).substring(0, 100);
          const docRef = doc(db, 'artifacts', appId, 'users', user.uid, 'store_data', docId);
          batch.set(docRef, entry, { merge: true });
        });
        await batch.commit();
        setUploadProgress(Math.round(((i + chunk.length) / allData.length) * 100));
      }
    } else {
      alert("데이터를 추출할 수 없습니다. 올바른 스마트스토어 채널 데이터를 업로드해 주세요.");
    }
    
    setIsUploading(false);
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  // DB 전체 삭제
  const clearDatabase = async () => {
    if (!user || products.length === 0) return;
    if (!window.confirm("클라우드 DB의 모든 데이터가 삭제됩니다. 계속하시겠습니까?")) return;
    setIsDeleting(true);
    try {
      const collRef = collection(db, 'artifacts', appId, 'users', user.uid, 'store_data');
      const snapshot = await getDocs(query(collRef));
      const chunks = [];
      for (let i = 0; i < snapshot.docs.length; i += 400) chunks.push(snapshot.docs.slice(i, i + 400));
      for (const chunk of chunks) {
        const batch = writeBatch(db);
        chunk.forEach(d => batch.delete(d.ref));
        await batch.commit();
      }
    } catch (e) { console.error(e); }
    setIsDeleting(false);
  };

  // SEO 상품명 변경 감지
  const seoEvents = useMemo(() => {
    const events = [];
    const tracker = {};
    const sorted = [...timeSeriesData].sort((a, b) => a.date.localeCompare(b.date));
    sorted.forEach(d => {
      if (!tracker[d.productId]) tracker[d.productId] = d.name;
      else if (tracker[d.productId] !== d.name) {
        if (!events.find(e => e.productId === d.productId && e.date === d.date)) {
          events.push({ date: d.date, productId: d.productId, label: 'SEO', before: tracker[d.productId], after: d.name });
          tracker[d.productId] = d.name;
        }
      }
    });
    return events;
  }, [timeSeriesData]);

  // 테이블 정렬 핸들러
  const handleSort = (key) => {
    if (sortBy === key) {
      setSortOrder(sortOrder === 'desc' ? 'asc' : 'desc');
    } else {
      setSortBy(key);
      setSortOrder('desc');
    }
  };

  // 상품 리스트 필터링 및 정렬
  const sortedList = useMemo(() => {
    let list = products.map(p => {
      const pData = timeSeriesData.filter(d => d.productId === p.id);
      const pay = pData.reduce((s, d) => s + d.payments, 0);
      const amt = pData.reduce((s, d) => s + d.amount, 0);
      return { ...p, hasSeo: seoEvents.some(e => e.productId === p.id), pay, amt, avg: pay > 0 ? Math.round(amt / pay) : 0 };
    }).filter(p => p.name.toLowerCase().includes(searchQuery.toLowerCase()) || p.id.includes(searchQuery));
    
    if (showOnlySeo) list = list.filter(p => p.hasSeo);
    
    const keyMap = { payments: 'pay', amount: 'amt', avg: 'avg' };
    const sortKey = keyMap[sortBy] || 'pay';
    
    return list.sort((a, b) => {
      if (sortOrder === 'desc') return b[sortKey] - a[sortKey];
      return a[sortKey] - b[sortKey];
    });
  }, [products, timeSeriesData, searchQuery, sortBy, sortOrder, seoEvents, showOnlySeo]);

  // 팝업 상세 데이터 (SEO 버전별)
  const seoHistoryStats = useMemo(() => {
    if (!selectedPid) return [];
    const pData = timeSeriesData.filter(d => d.productId === selectedPid).sort((a, b) => a.date.localeCompare(b.date));
    const periods = [];
    let cur = null;
    pData.forEach(d => {
      if (!cur || cur.name !== d.name) {
        if (cur) periods.push(cur);
        cur = { name: d.name, start: d.date, end: d.date, data: [d] };
      } else { cur.end = d.date; cur.data.push(d); }
    });
    if (cur) periods.push(cur);
    return periods.map((p, idx) => {
      const days = new Set(p.data.map(d => d.date)).size || 1;
      const kwMap = {};
      p.data.forEach(d => {
        if (!kwMap[d.keyword]) kwMap[d.keyword] = { k: d.keyword, p: 0, a: 0 };
        kwMap[d.keyword].p += d.payments; kwMap[d.keyword].a += d.amount;
      });
      return { ...p, idx: idx + 1, days, top: Object.values(kwMap).sort((a, b) => b.p - a.p).map(k => ({ ...k, dp: k.p / days, da: k.a / days })) };
    });
  }, [selectedPid, timeSeriesData]);

  const globalRanking = useMemo(() => {
    if (!selectedPid) return [];
    const stats = {};
    const pData = timeSeriesData.filter(d => d.productId === selectedPid);
    const days = new Set(pData.map(d => d.date)).size || 1;
    pData.forEach(d => {
      if (!stats[d.keyword]) stats[d.keyword] = { k: d.keyword, p: 0, a: 0 };
      stats[d.keyword].p += d.payments; stats[d.keyword].a += d.amount;
    });
    return Object.values(stats).sort((a, b) => b.p - a.p).map(k => ({ ...k, dp: k.p / days, da: k.a / days, avg: k.p > 0 ? Math.round(k.a / k.p) : 0 }));
  }, [selectedPid, timeSeriesData]);

  const chartData = useMemo(() => {
    if (!selectedPid) return [];
    const dates = [...new Set(timeSeriesData.map(d => d.date))].sort();
    const pData = timeSeriesData.filter(d => d.productId === selectedPid);
    const top5 = globalRanking.slice(0, 5).map(r => r.k);
    return dates.map(d => {
      const row = { date: d };
      top5.forEach(k => { row[k] = pData.find(x => x.date === d && x.keyword === k)?.payments || 0; });
      return row;
    });
  }, [selectedPid, timeSeriesData, globalRanking]);

  // 정렬 아이콘 렌더러
  const renderSortIcon = (key) => {
    if (sortBy !== key) return <ArrowUpDown size={14} className="text-slate-300" />;
    return sortOrder === 'desc' ? <ChevronDown size={14} className="text-blue-600" /> : <ChevronUp size={14} className="text-blue-600" />;
  };

  return (
    <div className="flex min-h-screen bg-[#f8fafc] text-slate-900 font-sans">
      <aside className={`${isSidebarOpen ? 'w-64' : 'w-20'} bg-white border-r border-slate-200 transition-all duration-300 flex flex-col fixed h-full z-20 shadow-sm`}>
        <div className="p-6 flex items-center gap-3">
          <div className="bg-blue-600 p-2 rounded-lg text-white shadow-lg shadow-blue-100"><Target size={20} /></div>
          {isSidebarOpen && <span className="font-black text-xl italic text-blue-600">SEO MASTER</span>}
        </div>
        <nav className="flex-1 px-4 py-4 space-y-2">
          <button onClick={() => setActiveTab('data-upload')} className={`w-full flex items-center gap-3 p-3 rounded-xl transition-all ${activeTab === 'data-upload' ? 'bg-blue-600 text-white shadow-lg shadow-blue-200' : 'text-slate-400 hover:bg-slate-50'}`}>
            <Database size={20} /> {isSidebarOpen && <span className="font-bold text-sm">데이터베이스 관리</span>}
          </button>
          <button onClick={() => setActiveTab('impact')} className={`w-full flex items-center gap-3 p-3 rounded-xl transition-all ${activeTab === 'impact' ? 'bg-blue-600 text-white shadow-lg shadow-blue-200' : 'text-slate-400 hover:bg-slate-50'}`}>
            <Zap size={20} /> {isSidebarOpen && <span className="font-bold text-sm">상품별 성과 분석</span>}
          </button>
        </nav>
        <button onClick={() => setSidebarOpen(!isSidebarOpen)} className="p-6 text-slate-400 flex justify-center hover:bg-slate-50 border-t border-slate-50 transition-colors">
          {isSidebarOpen ? <X size={20} /> : <Menu size={20} />}
        </button>
      </aside>

      <main className={`flex-1 transition-all duration-300 ${isSidebarOpen ? 'ml-64' : 'ml-20'} p-8 md:p-12`}>
        <header className="mb-10 flex justify-between items-end">
          <div>
            <div className="flex items-center gap-2 text-blue-600 font-black text-[10px] uppercase tracking-widest mb-1">
              {user ? '● 클라우드 실시간 연동' : '○ 서버 연결 중'}
            </div>
            <h2 className="text-3xl font-black text-slate-800 tracking-tight uppercase italic">
              {activeTab === 'impact' ? 'Performance Matrix' : 'Storage Manager'}
            </h2>
          </div>
          {timeSeriesData.length > 0 && (
            <div className="bg-white px-4 py-2 rounded-xl border border-slate-200 shadow-sm flex items-center gap-3">
              <Calendar size={16} className="text-slate-400" />
              <span className="text-sm font-black text-slate-700 uppercase">
                {timeSeriesData.length > 0 ? (
                  `${[...new Set(timeSeriesData.map(d => d.date))].sort()[0]} ~ ${[...new Set(timeSeriesData.map(d => d.date))].sort().reverse()[0]}`
                ) : "Ready"}
              </span>
            </div>
          )}
        </header>

        {activeTab === 'impact' ? (
          products.length === 0 ? (
            <div className="h-[400px] flex flex-col items-center justify-center bg-white rounded-3xl border-2 border-dashed border-slate-200">
               <Database className="text-slate-200 mb-4" size={48} />
               <p className="text-slate-400 font-bold">저장된 데이터가 없습니다. 먼저 업로드해 주세요.</p>
               <button onClick={() => setActiveTab('data-upload')} className="mt-6 px-8 py-3 bg-blue-600 text-white font-black rounded-xl shadow-lg">DB 관리로 이동</button>
            </div>
          ) : (
            <div className="space-y-6 animate-in fade-in">
              <div className="flex flex-col md:flex-row gap-4">
                <div className="relative flex-1 shadow-sm">
                  <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400" size={20} />
                  <input type="text" placeholder="상품명 또는 ID 검색..." value={searchQuery} onChange={(e) => setSearchQuery(e.target.value)} className="w-full pl-12 pr-4 py-4 bg-white border-none rounded-2xl text-lg font-medium focus:ring-4 focus:ring-blue-100 outline-none transition-all shadow-sm" />
                </div>
                <button onClick={() => setShowOnlySeo(!showOnlySeo)} className={`flex items-center gap-2 px-6 py-4 rounded-2xl font-black transition-all ${showOnlySeo ? 'bg-purple-600 text-white shadow-lg' : 'bg-white text-slate-500 border border-slate-200 hover:border-purple-300 hover:text-purple-600'}`}>
                  <Filter size={20} /> SEO 변경 항목만
                </button>
              </div>

              <div className="bg-white rounded-[32px] border border-slate-200 shadow-sm overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-slate-50/50 border-b border-slate-100 text-[11px] font-black text-slate-400 uppercase tracking-widest">
                        <th className="px-6 py-5 w-16 text-center">순위</th>
                        <th className="px-6 py-5 min-w-[300px]">상품 정보</th>
                        <th className="px-6 py-5 cursor-pointer hover:text-blue-600 transition-colors group text-right" onClick={() => handleSort('payments')}>
                          <div className="flex items-center justify-end gap-2">결제수 {renderSortIcon('payments')}</div>
                        </th>
                        <th className="px-6 py-5 cursor-pointer hover:text-blue-600 transition-colors group text-right" onClick={() => handleSort('amount')}>
                          <div className="flex items-center justify-end gap-2">누적 매출액 {renderSortIcon('amount')}</div>
                        </th>
                        <th className="px-6 py-5 cursor-pointer hover:text-blue-600 transition-colors group text-right" onClick={() => handleSort('avg')}>
                          <div className="flex items-center justify-end gap-2">평균 결제금액 {renderSortIcon('avg')}</div>
                        </th>
                        <th className="px-6 py-5 w-10"></th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-50">
                      {sortedList.map((p, i) => (
                        <tr key={p.id} onClick={() => { setSelectedPid(p.id); setIsModalOpen(true); }} className="group hover:bg-blue-50/30 cursor-pointer transition-all">
                          <td className="px-6 py-5 text-center">
                            <span className={`text-sm font-black ${i < 3 ? 'text-blue-600' : 'text-slate-300'}`}>
                              {sortOrder === 'desc' ? i + 1 : sortedList.length - i}
                            </span>
                          </td>
                          <td className="px-6 py-5">
                            <div className="flex flex-col gap-1 min-w-0">
                              <div className="flex items-center gap-2">
                                <span className="text-[10px] font-mono font-bold text-slate-400 bg-slate-100 px-1.5 py-0.5 rounded">ID: {p.id}</span>
                                {p.hasSeo && <span className="bg-purple-600 text-white text-[9px] font-black px-1.5 py-0.5 rounded shadow-sm">SEO</span>}
                              </div>
                              <h4 className="text-sm font-bold text-slate-700 truncate group-hover:text-blue-700 transition-colors">{p.name}</h4>
                            </div>
                          </td>
                          <td className="px-6 py-5 text-right font-black text-slate-800 text-base">
                            {p.pay.toFixed(1)}<span className="text-[11px] font-bold text-slate-400 ml-0.5">건</span>
                          </td>
                          <td className="px-6 py-5 text-right font-black text-slate-800 text-base">
                            {(p.amt / 10000).toFixed(1)}<span className="text-[11px] font-bold text-slate-400 ml-0.5">만원</span>
                          </td>
                          <td className="px-6 py-5 text-right">
                            <span className="inline-block px-3 py-1.5 bg-slate-100 text-slate-700 rounded-xl text-sm font-black border border-slate-200 group-hover:bg-white group-hover:border-blue-100 group-hover:text-blue-600 transition-all">
                              {p.avg.toLocaleString()}원
                            </span>
                          </td>
                          <td className="px-6 py-5 text-center">
                            <ChevronRight size={18} className="text-slate-200 group-hover:text-blue-400 transition-all" />
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )
        ) : (
          <div className="space-y-6">
            <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
              <div className="bg-white p-10 rounded-3xl border-2 border-dashed border-blue-200 text-center shadow-sm">
                 <div className="w-16 h-16 bg-blue-600 text-white rounded-2xl flex items-center justify-center mx-auto mb-4 shadow-xl shadow-blue-100"><Upload size={32} /></div>
                 <h3 className="text-xl font-black text-slate-800 tracking-tight">데이터 누적 업로드</h3>
                 <p className="text-slate-500 text-sm mt-2">새로운 엑셀 파일을 올리면 기존 DB에 지능적으로 누적됩니다.</p>
                 {user ? (
                   <>
                    <input type="file" ref={fileInputRef} onChange={handleFileUpload} accept=".xlsx, .xls, .csv" multiple className="hidden" />
                    <button onClick={() => fileInputRef.current.click()} disabled={isUploading} className={`mt-6 px-10 py-4 font-black rounded-2xl shadow-lg transition-all flex items-center gap-3 mx-auto ${isUploading ? 'bg-slate-400 shadow-none cursor-not-allowed' : 'bg-blue-600 text-white hover:bg-blue-700 active:scale-95'}`}>
                      {isUploading ? <Loader2 size={20} className="animate-spin" /> : <Plus size={20} />}
                      {isUploading ? `클라우드 저장 중... ${uploadProgress}%` : '데이터베이스 추가하기'}
                    </button>
                   </>
                 ) : <div className="mt-6 flex items-center justify-center gap-2 text-amber-500 font-bold"><Loader2 size={16} className="animate-spin"/> 서버 연결 대기 중...</div>}
              </div>
              <div className="bg-white p-10 rounded-3xl border border-slate-200 text-center shadow-sm">
                 <div className="w-16 h-16 bg-slate-800 text-white rounded-2xl flex items-center justify-center mx-auto mb-4 shadow-xl shadow-slate-100"><Trash2 size={32} /></div>
                 <h3 className="text-xl font-black text-slate-800 tracking-tight">데이터베이스 초기화</h3>
                 <p className="text-slate-500 text-sm mt-2">저장된 모든 데이터를 영구 삭제하고 다시 시작합니다.</p>
                 <button onClick={clearDatabase} disabled={isDeleting || products.length === 0} className={`mt-6 px-10 py-4 font-black rounded-2xl border transition-all flex items-center gap-3 mx-auto ${isDeleting || products.length === 0 ? 'bg-slate-50 text-slate-300 border-slate-100 shadow-none cursor-not-allowed' : 'bg-rose-50 text-rose-600 border-rose-100 hover:bg-rose-600 hover:text-white'}`}>
                    {isDeleting ? <Loader2 size={20} className="animate-spin" /> : <Trash2 size={20} />}
                    {isDeleting ? '초기화 작업 중...' : '전체 데이터 삭제'}
                 </button>
              </div>
            </div>
            <div className="bg-white p-8 rounded-3xl border border-slate-100 shadow-sm flex flex-col md:flex-row justify-between items-center gap-6">
               <div className="text-center md:text-left">
                 <p className="text-[10px] text-slate-400 font-black uppercase tracking-[0.2em] mb-1">Cloud Cluster Usage</p>
                 <p className="text-2xl font-black text-slate-800">{timeSeriesData.length.toLocaleString()} Rows / {products.length} Products</p>
               </div>
               <div className="flex items-center gap-3 px-6 py-3 bg-emerald-50 text-emerald-600 rounded-2xl font-black border border-emerald-100 shadow-sm">
                 <div className="w-2 h-2 bg-emerald-500 rounded-full animate-pulse"></div>
                 Real-time DB Active
               </div>
            </div>
          </div>
        )}
      </main>

      {isModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 sm:p-8">
          <div className="absolute inset-0 bg-slate-900/70 backdrop-blur-sm" onClick={() => setIsModalOpen(false)}></div>
          <div className="relative w-full max-w-[1400px] h-[95vh] bg-slate-50 rounded-[40px] shadow-2xl flex flex-col animate-in zoom-in-95 duration-300 overflow-hidden">
             <div className="p-8 bg-white border-b border-slate-100 flex justify-between items-center flex-shrink-0 z-10 shadow-sm">
                <div>
                   <div className="flex items-center gap-3 mb-2">
                      <span className="bg-blue-100 text-blue-700 font-mono text-[10px] px-2.5 py-1 rounded font-black border border-blue-200">ID: {selectedPid}</span>
                      {seoEvents.find(e => e.productId === selectedPid) && <span className="bg-purple-100 text-purple-700 text-[10px] px-2.5 py-1 rounded font-black border border-purple-200 uppercase">SEO Change Logged</span>}
                   </div>
                   <h2 className="text-2xl font-black text-slate-800 tracking-tight leading-tight">{products.find(p => p.id === selectedPid)?.name}</h2>
                </div>
                <button onClick={() => setIsModalOpen(false)} className="w-12 h-12 bg-slate-50 hover:bg-rose-100 hover:text-rose-600 text-slate-500 rounded-full flex items-center justify-center transition-all shadow-sm border border-slate-200"><X size={24} /></button>
             </div>

             <div className="flex-1 overflow-y-auto p-8 space-y-8 pb-20">
                <div className="bg-white p-8 rounded-3xl border border-slate-200 shadow-sm">
                   <div className="flex justify-between items-center mb-10 px-2">
                      <h3 className="text-lg font-black text-slate-800 flex items-center gap-2 italic"><BarChart2 className="text-blue-500" /> Top 5 Keyword Trend Tracking</h3>
                      <span className="text-xs font-bold text-slate-400 bg-slate-50 px-3 py-1.5 rounded-lg border border-slate-100">결제수 비중 상위 5개 기준</span>
                   </div>
                   <div className="h-[400px]">
                      <ResponsiveContainer width="100%" height="100%">
                         <AreaChart data={chartData}>
                            <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                            <XAxis dataKey="date" axisLine={false} tickLine={false} tick={{fontSize: 11, fill: '#cbd5e1'}} dy={10} />
                            <YAxis axisLine={false} tickLine={false} tick={{fontSize: 11, fill: '#cbd5e1'}} />
                            <Tooltip contentStyle={{borderRadius: '20px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)'}} />
                            <Legend verticalAlign="top" height={36} iconType="circle" />
                            {Object.keys(chartData[0] || {}).filter(k => k !== 'date').map((kw, i) => (
                              <Area key={kw} type="monotone" dataKey={kw} stackId="1" stroke={COLORS[i % COLORS.length]} fill={COLORS[i % COLORS.length]} fillOpacity={0.5} strokeWidth={2} activeDot={{ r: 6, strokeWidth: 0 }} />
                            ))}
                            {seoEvents.filter(e => e.productId === selectedPid).map((ev, i) => (
                              <ReferenceLine key={i} x={ev.date} stroke="#8b5cf6" strokeWidth={2} strokeDasharray="4 4" label={{ position: 'top', value: ev.label, fill: '#8b5cf6', fontSize: 10, fontWeight: 'black' }} />
                            ))}
                         </AreaChart>
                      </ResponsiveContainer>
                   </div>
                </div>

                <div className="bg-white rounded-3xl border border-slate-200 shadow-sm overflow-hidden flex flex-col">
                   <div className="p-6 border-b border-slate-100 bg-slate-50/80 flex items-center justify-between">
                      <div className="flex items-center gap-2 font-black text-slate-800 uppercase text-xs tracking-widest">
                         <History className="text-purple-600" size={18} /> SEO 버전별 전체 키워드 성과 타임라인
                      </div>
                      <span className="text-[10px] font-bold text-slate-400 bg-white px-3 py-1 rounded-full border border-slate-200 shadow-sm">
                         가로로 스크롤하여 버전을 비교하세요 👉
                      </span>
                   </div>
                   
                   <div className="p-6 flex gap-6 overflow-x-auto snap-x pb-8" style={{ scrollbarWidth: 'thin' }}>
                      {seoHistoryStats.map((period, i) => (
                        <div key={i} className="min-w-[400px] w-[400px] h-[500px] flex-shrink-0 snap-center bg-white border border-slate-200 rounded-3xl overflow-hidden shadow-sm hover:shadow-lg transition-all hover:border-purple-300 flex flex-col">
                           <div className="bg-gradient-to-br from-purple-50 to-white p-5 border-b border-slate-100 shrink-0">
                              <div className="flex items-center justify-between mb-3">
                                 <span className="bg-purple-600 text-white text-[11px] font-black px-3 py-1 rounded-lg shadow-sm">V.{period.idx}</span>
                                 <span className="text-[10px] font-black text-purple-700 bg-purple-100 px-2.5 py-1 rounded-md flex items-center gap-1">
                                    <Calendar size={12}/> {period.days}일간 유지
                                 </span>
                              </div>
                              <p className="text-sm font-black text-slate-800 leading-snug line-clamp-2 h-10" title={period.name}>{period.name}</p>
                              <p className="text-[10px] font-bold text-slate-400 mt-2 flex items-center gap-1">
                                 <Info size={10}/> {period.start} ~ {period.end}
                              </p>
                           </div>
                           
                           <div className="flex-1 overflow-y-auto bg-slate-50/30">
                              <table className="w-full text-left text-xs">
                                 <thead className="sticky top-0 bg-slate-100/90 backdrop-blur-sm shadow-sm z-10">
                                    <tr className="text-slate-500">
                                       <th className="py-2.5 px-4 font-black uppercase tracking-wider w-12 text-center">순위</th>
                                       <th className="py-2.5 px-4 font-black uppercase tracking-wider">키워드</th>
                                       <th className="py-2.5 px-4 font-black uppercase tracking-wider text-right">일평균</th>
                                       <th className="py-2.5 px-4 font-black uppercase tracking-wider text-right">평균단가</th>
                                    </tr>
                                 </thead>
                                 <tbody className="divide-y divide-slate-100">
                                    {period.top.length === 0 ? (
                                       <tr>
                                          <td colSpan="4" className="text-center py-10 text-slate-400 font-bold">데이터 없음</td>
                                       </tr>
                                    ) : period.top.map((k, j) => (
                                       <tr key={j} className="hover:bg-purple-50/50 transition-colors group">
                                          <td className="py-3 px-4 text-center text-slate-400 font-bold">{j + 1}</td>
                                          <td className="py-3 px-4 font-bold text-slate-700 truncate max-w-[120px] group-hover:text-purple-600 transition-colors" title={k.k}>{k.k}</td>
                                          <td className="py-3 px-4 text-right font-black text-purple-600">{k.dp.toFixed(1)}<span className="text-[9px] text-slate-400 font-medium ml-0.5">건</span></td>
                                          <td className="py-3 px-4 text-right font-bold text-slate-500">{Math.round(k.a / k.p).toLocaleString()}<span className="text-[9px] text-slate-400 font-medium ml-0.5">원</span></td>
                                       </tr>
                                    ))}
                                 </tbody>
                              </table>
                           </div>
                        </div>
                      ))}
                   </div>
                </div>

                <div className="bg-white rounded-3xl border border-slate-200 shadow-sm overflow-hidden">
                   <div className="p-8 border-b border-slate-100 bg-white flex justify-between items-center">
                      <h3 className="text-lg font-black text-slate-800 flex items-center gap-3 italic"><List className="text-emerald-500" /> 통합 키워드 랭킹 (전 기간 평균)</h3>
                      <div className="flex items-center gap-1.5 text-[11px] text-slate-400 font-bold bg-slate-50 px-3 py-1.5 rounded-lg border border-slate-100 shadow-inner">
                         <Info size={14} className="text-blue-500" /> <span>기여도 비중에 따른 가중치 결과 반영</span>
                      </div>
                   </div>
                   <div className="overflow-x-auto max-h-[600px] overflow-y-auto">
                      <table className="w-full text-left">
                         <thead className="sticky top-0 bg-slate-50 z-10 border-b border-slate-200 shadow-sm">
                            <tr className="text-slate-500 font-black text-[10px] uppercase tracking-widest">
                               <th className="px-10 py-5">Rank / Keyword</th>
                               <th className="px-10 py-5 text-right">일평균 결제수</th>
                               <th className="px-10 py-5 text-right">일평균 매출액</th>
                               <th className="px-10 py-5 text-right">평균 결제금액</th>
                            </tr>
                         </thead>
                         <tbody className="divide-y divide-slate-100">
                            {globalRanking.map((k, idx) => (
                               <tr key={idx} className="hover:bg-blue-50/30 transition-all group">
                                  <td className="px-10 py-6 font-bold text-slate-700 flex items-center gap-4">
                                     {idx < 3 ? <span className="w-7 h-7 rounded-full bg-blue-100 text-blue-700 flex items-center justify-center text-[11px] font-black border border-blue-200 shadow-sm">{idx + 1}</span> : <span className="w-7 text-center text-slate-300 font-black">{idx + 1}</span>}
                                     <span className="text-base group-hover:text-blue-700 transition-colors">{k.k}</span>
                                  </td>
                                  <td className="px-10 py-6 text-right"><div className="font-black text-blue-600 text-lg">{k.dp.toFixed(2)}건</div><div className="text-[10px] text-slate-300 font-bold">누적 {k.p.toFixed(2)}</div></td>
                                  <td className="px-10 py-6 text-right"><div className="font-bold text-slate-700 text-base">{Math.round(k.da).toLocaleString()}원</div><div className="text-[10px] text-slate-300 font-bold">누적 {(k.a/10000).toFixed(1)}만</div></td>
                                  <td className="px-10 py-6 text-right"><span className="bg-emerald-50 text-emerald-700 px-5 py-2.5 rounded-2xl font-black text-sm border border-emerald-100 shadow-sm group-hover:bg-white group-hover:shadow-md transition-all">{k.avg.toLocaleString()}원</span></td>
                               </tr>
                            ))}
                         </tbody>
                      </table>
                   </div>
                </div>
             </div>
          </div>
        </div>
      )}
    </div>
  );
};

export default App;