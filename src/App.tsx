/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, KeyboardEvent } from 'react';
import * as XLSX from 'xlsx';
import { 
  Search, Download, Plus, RefreshCw, 
  XCircle, CheckCircle2, FileSpreadsheet, X, LayoutGrid,
  MessageSquare, Send, Phone, TrendingUp, AlertTriangle, Users,
  BookOpen, Sparkles, ChevronDown, ChevronUp, Info, Keyboard, Copy
} from 'lucide-react';

/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

declare global {
  const google: any;
}

// --- Types ---
type SubjectStats = {
  score: string;
  allowed: boolean;
};

type Examiner = {
  sl: string;
  name: string;
  tpin: string;
  inst: string;
  dept: string;
  batch: string;
  rm: string;
  mobile: string;
  alternate: string;
  nagad: string;
  campus: string;
  training: string;
  trainingDate: string;
  remarkedBy: string;
  hscGpa: string;
  homeDistrict: string;
  email: string;
  hscBoard: string;
  subjectsChoice: string;
  runningProgram: string;
  
  english: SubjectStats;
  bangla: SubjectStats;
  physics: SubjectStats;
  chemistry: SubjectStats;
  math: SubjectStats;
  biology: SubjectStats;
  ict: SubjectStats;
  
  remark: {
    count: number;
    show: boolean;
    body: string;
    byLine: string;
    dateLine: string;
  };
};

type RowStatus = 'idle' | 'loading' | 'found' | 'not-found';

type RowData = {
  id: string;
  inputValue: string;
  status: RowStatus;
  data: Examiner | null;
};

type ColDef = {
  key: string;
  label: string;
  defaultVisible: boolean;
  isScore?: boolean;
};

// --- Constants ---
const THRESHOLDS = { english: 55, bangla: 48, physics: 48, chemistry: 48, math: 48, biology: 48, ict: 48 };

const ALL_COLS: ColDef[] = [
  { key: 'sl', label: 'SL', defaultVisible: true },
  { key: 'name', label: 'Nick Name', defaultVisible: true },
  { key: 'tpin', label: 'T-Pin', defaultVisible: true },
  { key: 'inst', label: 'Institute', defaultVisible: true },
  { key: 'dept', label: 'Department', defaultVisible: true },
  { key: 'batch', label: 'HSC Batch', defaultVisible: true },
  { key: 'rm', label: 'RM', defaultVisible: true },
  { key: 'mobile', label: 'Mobile 1', defaultVisible: true },
  { key: 'alternate', label: 'Alternate', defaultVisible: true },
  { key: 'nagad', label: 'Nagad Number', defaultVisible: true },
  { key: 'english', label: 'English(%)', defaultVisible: true, isScore: true },
  { key: 'bangla', label: 'Bangla(%)', defaultVisible: true, isScore: true },
  { key: 'physics', label: 'Physics(%)', defaultVisible: true, isScore: true },
  { key: 'chemistry', label: 'Chemistry(%)', defaultVisible: true, isScore: true },
  { key: 'math', label: 'Math(%)', defaultVisible: true, isScore: true },
  { key: 'biology', label: 'Biology(%)', defaultVisible: true, isScore: true },
  { key: 'ict', label: 'ICT(%)', defaultVisible: true, isScore: true },
  { key: 'training', label: 'Training Report', defaultVisible: true },
  { key: 'trainingDate', label: 'Training Date', defaultVisible: true },
  { key: 'campus', label: 'Campus', defaultVisible: true },
];

// --- Backend Integration ---
const DEFAULT_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbzn33HXnlNFDfDn_SduppPVuLCmj5HfLc3ZbrghtTU8X-g4XaGdZ8nR41rRrN0EIvjdRg/exec';

// High-capacity IndexedDB storage for database caching >5MB limit
const IDB_DB_NAME = 'ExaminerDB';
const IDB_STORE_NAME = 'cache';
const IDB_KEY = 'examiner_local_data';

const getIndexedDBData = (): Promise<any[][] | null> => {
  return new Promise((resolve) => {
    try {
      const request = indexedDB.open(IDB_DB_NAME, 1);
      request.onupgradeneeded = (e) => {
        const db = request.result;
        if (!db.objectStoreNames.contains(IDB_STORE_NAME)) {
          db.createObjectStore(IDB_STORE_NAME);
        }
      };
      request.onsuccess = () => {
        const db = request.result;
        try {
          if (!db.objectStoreNames.contains(IDB_STORE_NAME)) {
            resolve(null);
            return;
          }
          const transaction = db.transaction(IDB_STORE_NAME, 'readonly');
          const store = transaction.objectStore(IDB_STORE_NAME);
          const getReq = store.get(IDB_KEY);
          getReq.onsuccess = () => {
            resolve(getReq.result || null);
          };
          getReq.onerror = () => resolve(null);
        } catch {
          resolve(null);
        }
      };
      request.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
};

const setIndexedDBData = (data: any[][]): Promise<boolean> => {
  return new Promise((resolve) => {
    try {
      const request = indexedDB.open(IDB_DB_NAME, 1);
      request.onupgradeneeded = (e) => {
        const db = request.result;
        if (!db.objectStoreNames.contains(IDB_STORE_NAME)) {
          db.createObjectStore(IDB_STORE_NAME);
        }
      };
      request.onsuccess = () => {
        const db = request.result;
        try {
          const transaction = db.transaction(IDB_STORE_NAME, 'readwrite');
          const store = transaction.objectStore(IDB_STORE_NAME);
          const putReq = store.put(data, IDB_KEY);
          putReq.onsuccess = () => resolve(true);
          putReq.onerror = () => resolve(false);
        } catch {
          resolve(false);
        }
      };
      request.onerror = () => resolve(false);
    } catch {
      resolve(false);
    }
  });
};

const deleteIndexedDBData = (): Promise<boolean> => {
  return new Promise((resolve) => {
    try {
      const request = indexedDB.open(IDB_DB_NAME, 1);
      request.onupgradeneeded = (e) => {
        const db = request.result;
        if (!db.objectStoreNames.contains(IDB_STORE_NAME)) {
          db.createObjectStore(IDB_STORE_NAME);
        }
      };
      request.onsuccess = () => {
        const db = request.result;
        try {
          if (!db.objectStoreNames.contains(IDB_STORE_NAME)) {
            resolve(true);
            return;
          }
          const transaction = db.transaction(IDB_STORE_NAME, 'readwrite');
          const store = transaction.objectStore(IDB_STORE_NAME);
          const delReq = store.delete(IDB_KEY);
          delReq.onsuccess = () => resolve(true);
          delReq.onerror = () => resolve(false);
        } catch {
          resolve(false);
        }
      };
      request.onerror = () => resolve(false);
    } catch {
      resolve(false);
    }
  });
};

const getScriptUrl = () => {
  const url = localStorage.getItem('examiner_script_url') || DEFAULT_SCRIPT_URL;
  return url.trim();
};

// Help fetch bypass CORS / sandbox / multi-login Google redirects in sandboxed iframes via backend proxy
const fetchWithFallback = async (targetUrl: string): Promise<Response> => {
  // 1. Primary path: Use local backend Express proxy (/api/proxy)
  // This bypasses browser CORS, iframe sandboxing, and Google Apps Script 302 redirects seamlessly!
  try {
    const proxyEndpoint = `/api/proxy?url=${encodeURIComponent(targetUrl)}`;
    const res = await fetch(proxyEndpoint);
    if (res.ok) {
      return res;
    }
  } catch (err) {
    console.warn("Backend proxy unavailable, trying client-side fallback routes...", err);
  }

  // 2. Direct client fetch attempt
  try {
    const res = await fetch(targetUrl);
    if (res.ok) return res;
  } catch (err) {
    // Expected in cross-origin sandboxed iframe for Google Apps Script
  }

  // 3. Fallback to public CORS Proxy Bridges if backend proxy is unreachable
  const corsProxies = [
    `https://api.allorigins.win/raw?url=${encodeURIComponent(targetUrl)}`,
    `https://corsproxy.io/?${encodeURIComponent(targetUrl)}`
  ];

  for (const proxyUrl of corsProxies) {
    try {
      const res = await fetch(proxyUrl);
      if (res.ok) return res;
    } catch (proxyErr) {
      // Continue to next proxy option
    }
  }

  throw new Error("Unable to connect to Google Apps Script endpoint.");
};

const mapStructuredToExaminer = (structuredData: any): Examiner => {
  // Handle flat Examiner object returned by deployed Apps Script (action=lookup)
  if (structuredData && (structuredData.tpin !== undefined || structuredData.name !== undefined) && !structuredData.quick) {
    const normSub = (v: any): SubjectStats => {
      if (v && typeof v === 'object' && 'score' in v) {
        return { score: String(v.score ?? ''), allowed: Boolean(v.allowed) };
      }
      return { score: String(v ?? ''), allowed: false };
    };
    const rawM = (v: any) => {
      const s = String(v || '').trim().replace(/\.0$/, '');
      return /^\d{10}$/.test(s) ? '0' + s : s;
    };
    const rmStr = String(structuredData.rm || '');
    const rmNum = parseInt(rmStr.match(/\d+/)?.[0] || '0', 10);
    const remObj = structuredData.remark || {};
    return {
      sl: String(structuredData.sl || ''),
      name: String(structuredData.name || ''),
      tpin: String(structuredData.tpin || ''),
      inst: String(structuredData.inst || ''),
      dept: String(structuredData.dept || ''),
      batch: String(structuredData.batch || ''),
      rm: rmStr,
      mobile: rawM(structuredData.mobile),
      alternate: rawM(structuredData.alternate),
      nagad: rawM(structuredData.nagad),
      campus: String(structuredData.campus || ''),
      training: String(structuredData.training || ''),
      trainingDate: String(structuredData.trainingDate || structuredData.trainDate || ''),
      remarkedBy: String(structuredData.remarkedBy || ''),
      hscGpa: String(structuredData.hscGpa || ''),
      homeDistrict: String(structuredData.homeDistrict || ''),
      email: String(structuredData.email || ''),
      hscBoard: String(structuredData.hscBoard || ''),
      subjectsChoice: String(structuredData.subjectsChoice || ''),
      runningProgram: String(structuredData.runningProgram || ''),
      english: normSub(structuredData.english),
      bangla: normSub(structuredData.bangla),
      physics: normSub(structuredData.physics),
      chemistry: normSub(structuredData.chemistry),
      math: normSub(structuredData.math),
      biology: normSub(structuredData.biology),
      ict: normSub(structuredData.ict),
      remark: {
        count: remObj.count ?? rmNum,
        show: Boolean(remObj.show || rmNum >= 4),
        body: String(remObj.body || ''),
        byLine: String(remObj.byLine || structuredData.remarkedBy || ''),
        dateLine: String(remObj.dateLine || '')
      }
    };
  }

  const quick = structuredData.quick || {};
  const personal = structuredData.personal || {};
  const remark = structuredData.remark || { count: 0, show: false, body: '', byLine: '', dateLine: '' };
  
  const getSubjectStats = (subName: string): SubjectStats => {
    const assessments = structuredData.assessments || [];
    const found = assessments.find((a: any) => a.subject && a.subject.toLowerCase().startsWith(subName.toLowerCase()));
    if (found) {
      return {
        score: found.percent || '',
        allowed: found.status === 'Allow'
      };
    }
    return { score: '', allowed: false };
  };

  return {
    sl: personal.hscRoll || '',
    name: quick.nickName || quick.fullName || '',
    tpin: quick.tpin || '',
    inst: quick.institute || '',
    dept: quick.department || '',
    batch: quick.hscBatch || '',
    rm: quick.rm || '',
    mobile: quick.mobile1 || '',
    alternate: quick.mobile2 || '',
    nagad: quick.nagadNumber || '',
    campus: quick.physicalCampus || '',
    training: quick.trainingReport || '',
    trainingDate: quick.trainingDate || '',
    remarkedBy: remark.byLine || '',
    hscGpa: quick.hscGpa || '',
    homeDistrict: personal.homeDistrict || '',
    email: personal.email || '',
    hscBoard: personal.hscBoard || '',
    subjectsChoice: personal.subjectsChoice || '',
    runningProgram: personal.runningProgram || '',
    
    english: getSubjectStats('English'),
    bangla: getSubjectStats('Bangla'),
    physics: getSubjectStats('Physics'),
    chemistry: getSubjectStats('Chemistry'),
    math: getSubjectStats('Math'),
    biology: getSubjectStats('Biology'),
    ict: getSubjectStats('ICT'),
    
    remark: {
      count: remark.count || 0,
      show: remark.show || false,
      body: remark.body || '',
      byLine: remark.byLine || '',
      dateLine: remark.dateLine || ''
    }
  };
};

const lookupExaminer = async (query: string): Promise<{ success: boolean; found: boolean; data?: Examiner; rawRow?: any[]; error?: string }> => {
  const scriptBaseUrl = getScriptUrl();
  
  // If running inside Google Apps Script directly
  if (typeof google !== 'undefined' && google.script && google.script.run) {
    return new Promise((resolve) => {
      google.script.run
        .withSuccessHandler((res: any) => {
          if (res && (res.ok || res.success) && res.data) {
            resolve({ success: true, found: true, data: mapStructuredToExaminer(res.data) });
          } else {
            resolve({ success: false, found: false, error: res?.message || "Not found" });
          }
        })
        .withFailureHandler((err: any) => resolve({ success: false, found: false, error: err.message || String(err) }))
        .searchExaminer(query);
    });
  }

  // Try fast local Express server cache lookup first (/api/lookup)
  try {
    const localRes = await fetch(`/api/lookup?query=${encodeURIComponent(query)}&_t=${Date.now()}`);
    if (localRes.ok) {
      const localJson = await localRes.json();
      if (localJson && localJson.success && localJson.found && Array.isArray(localJson.rawRow)) {
        return { success: true, found: true, rawRow: localJson.rawRow };
      }
    }
  } catch {
    // Server lookup unavailable, fall through to remote Apps Script
  }

  // If running externally (React Dev Server or API call)
  try {
    const separator = scriptBaseUrl.includes('?') ? '&' : '?';
    const url = `${scriptBaseUrl}${separator}action=lookup&query=${encodeURIComponent(query)}&q=${encodeURIComponent(query)}&_t=${Date.now()}`;
    const response = await fetchWithFallback(url);

    if (!response.ok) {
      throw new Error(`HTTP error! status: ${response.status}`);
    }

    const result = await response.json();
    if (result && (result.ok || result.success) && result.found !== false && result.data) {
      return { success: true, found: true, data: mapStructuredToExaminer(result.data) };
    } else {
      return { success: false, found: false, error: result?.message || result?.error || "Examiner not found" };
    }
  } catch (error: any) {
    console.warn("API Fetch Notice:", error?.message || String(error));
    let errorMessage = error.message || "Failed to connect to API";
    
    if (errorMessage === "Failed to fetch" || error.name === "TypeError") {
      errorMessage = "CORS error or network failure. Verify Google Apps Script Deployment: Web App > Anyone > Me.";
    }
    
    return { success: false, found: false, error: errorMessage };
  }
};

export default function App() {
  const [rows, setRows] = useState<RowData[]>([]);
  const [globalSearch, setGlobalSearch] = useState('');
  const [isColModalOpen, setIsColModalOpen] = useState(false);
  const [isErrorModalOpen, setIsErrorModalOpen] = useState(false);
  const [connectionStatus, setConnectionStatus] = useState<'connecting' | 'connected' | 'error'>(() => {
    try {
      const stats = localStorage.getItem('examiner_db_stats');
      if (stats) {
        const parsed = JSON.parse(stats);
        if (parsed && typeof parsed.rowCount === 'number' && parsed.rowCount > 0) {
          return 'connected';
        }
      }
      const cached = localStorage.getItem('examiner_local_data');
      if (cached) {
        const parsed = JSON.parse(cached);
        if (Array.isArray(parsed) && parsed.length > 0) {
          return 'connected';
        }
      }
    } catch {}
    return 'connecting';
  });
  const [customUrl, setCustomUrl] = useState(getScriptUrl());
  const [lastError, setLastError] = useState<string | null>(null);
  const [localData, setLocalData] = useState<any[][]>(() => {
    try {
      const cached = localStorage.getItem('examiner_local_data');
      return cached ? JSON.parse(cached) : [];
    } catch { return []; }
  });
  const localDataRef = React.useRef<any[][]>(localData);
  useEffect(() => {
    localDataRef.current = localData;
  }, [localData]);
  const [thresholds, setThresholds] = useState(() => {
    try {
      const cached = localStorage.getItem('examiner_thresholds');
      return cached ? JSON.parse(cached) : THRESHOLDS;
    } catch { return THRESHOLDS; }
  });
  const [dbStats, setDbStats] = useState<{ rowCount: number | null }>(() => {
    try {
      const cached = localStorage.getItem('examiner_db_stats');
      return cached ? JSON.parse(cached) : { rowCount: null };
    } catch { return { rowCount: null }; }
  });
  const [isSyncing, setIsSyncing] = useState(false);
  const [addRowCount, setAddRowCount] = useState('100');
  const [lastSyncTime, setLastSyncTime] = useState<number>(() => {
    return Number(localStorage.getItem('examiner_last_sync') || 0);
  });

  const normTpin = (v: any) => String(v ?? '').trim().replace(/\.0$/, '').toUpperCase();

  const normPhone = (v: any) => {
    const s = String(v ?? '').trim().replace(/\.0$/, '');
    if (!s || /[a-zA-Z]/.test(s)) return '';
    let digits = s.replace(/\D/g, '');
    if (digits.length < 9) return '';
    if (digits.startsWith('88') && digits.length >= 12) digits = digits.slice(2);
    digits = digits.replace(/^0+/, '');
    return digits.length >= 9 ? digits : '';
  };

  const isValidExaminerRow = (r: any[]) =>
    Array.isArray(r) && Boolean(String(r[1] ?? '').trim() || String(r[9] ?? '').trim() || String(r[0] ?? '').trim());

  const padMobile = (v: any) => {
    const s = String(v || '').trim().replace(/\.0$/, '');
    if (/^\d{10}$/.test(s)) return '0' + s;
    return s;
  };

  const parseScore = (v: any, threshold: number): SubjectStats => {
    const raw = String(v || '').trim();
    if (!raw || raw === '—') return { score: '', allowed: false };
    
    // Handle multiple scores like "53/67" or "50/40"
    const scores = raw.split('/').map(s => parseFloat(s.trim()));
    const isAllowed = scores.some(s => Number.isFinite(s) && s >= threshold);
    
    return {
      score: raw,
      allowed: isAllowed
    };
  };

  const mapRawRowToExaminer = (r: any[]): Examiner => {
    const curThresholds = thresholds || THRESHOLDS;
    const extractNum = (v: any) => {
      const m = String(v || '').match(/\d+/);
      return m ? Number(m[0]) : 0;
    };
    const parseRemark = (raw: string, rmNum: number) => {
      const show = (rmNum >= 4) || (raw.length > 0 && rmNum > 0);
      if (!show || !raw) return { count: rmNum, show: false, body: '', byLine: '', dateLine: '' };
      return { count: rmNum, show: true, body: raw, byLine: '', dateLine: '' };
    };

    return {
      sl: String(r[0] || '').trim(),
      name: String(r[1] || '').trim(),
      tpin: String(r[3] || '').trim(),
      inst: String(r[4] || '').trim(),
      dept: String(r[5] || '').trim(),
      batch: String(r[6] || '').trim(),
      rm: String(r[7] || '').trim(),
      mobile: padMobile(r[9]),
      alternate: padMobile(r[10]),
      nagad: padMobile(r[11]),
      hscGpa: String(r[31] || '').trim(),
      homeDistrict: String(r[60] || '').trim(),
      email: String(r[22] || '').trim(),
      hscBoard: String(r[30] || '').trim(),
      subjectsChoice: [r[34], r[35], r[36], r[37], r[38]].filter(Boolean).join(', '),
      runningProgram: String(r[16] || '').trim(),
      english: parseScore(r[61], curThresholds.english || THRESHOLDS.english),
      bangla: parseScore(r[64], curThresholds.bangla || THRESHOLDS.bangla),
      physics: parseScore(r[67], curThresholds.physics || THRESHOLDS.physics),
      chemistry: parseScore(r[70], curThresholds.chemistry || THRESHOLDS.chemistry),
      math: parseScore(r[73], curThresholds.math || THRESHOLDS.math),
      biology: parseScore(r[76], curThresholds.biology || THRESHOLDS.biology),
      ict: parseScore(r[79], curThresholds.ict || THRESHOLDS.ict),
      training: String(r[82] || '').trim(),
      trainingDate: String(r[83] || '').trim(),
      campus: String(r[88] || '').trim(),
      remarkedBy: String(r[8] || '').trim(),
      remark: parseRemark(String(r[92] || ''), extractNum(r[7]))
    };
  };

  // O(1) instant lookup indices rebuilt whenever localData updates
  const searchIndex = React.useMemo(() => {
    const byTpin = new Map<string, any[]>();
    const byMob = new Map<string, any[]>();
    const byAlt = new Map<string, any[]>();
    const byNagad = new Map<string, any[]>();

    for (let i = 0; i < localData.length; i++) {
      const r = localData[i];
      if (!isValidExaminerRow(r)) continue;

      const tp = normTpin(r[3]);
      if (tp && !byTpin.has(tp)) byTpin.set(tp, r);

      const m1 = normPhone(r[9]);
      if (m1 && !byMob.has(m1)) byMob.set(m1, r);

      const altStr = String(r[10] ?? '');
      if (altStr) {
        for (const part of altStr.split(/[,/;\n]+/)) {
          const m2 = normPhone(part);
          if (m2 && !byAlt.has(m2)) byAlt.set(m2, r);
        }
      }

      const nagStr = String(r[11] ?? '');
      if (nagStr) {
        for (const part of nagStr.split(/[,/;\n]+/)) {
          const m3 = normPhone(part);
          if (m3 && !byNagad.has(m3)) byNagad.set(m3, r);
        }
      }
    }

    return { byTpin, byMob, byAlt, byNagad };
  }, [localData]);

  const searchIndexRef = React.useRef(searchIndex);
  useEffect(() => {
    searchIndexRef.current = searchIndex;
  }, [searchIndex]);

  const findRowByQuery = (query: string): any[] | null => {
    const trimmed = query.trim();
    if (!trimmed) return null;

    const idx = searchIndexRef.current;
    const qTpin = normTpin(trimmed);
    const qPhone = normPhone(trimmed);

    // Strict priority: 1. T-Pin -> 2. Mobile 1 -> 3. Alternate -> 4. Nagad
    if (qTpin && idx.byTpin.has(qTpin)) return idx.byTpin.get(qTpin)!;
    if (qPhone) {
      if (idx.byMob.has(qPhone)) return idx.byMob.get(qPhone)!;
      if (idx.byAlt.has(qPhone)) return idx.byAlt.get(qPhone)!;
      if (idx.byNagad.has(qPhone)) return idx.byNagad.get(qPhone)!;
    }

    // Name fallback only when query contains letters (never collide numeric T-Pins/Mobiles)
    if (/[a-zA-Z]/.test(trimmed)) {
      const qUpper = trimmed.toUpperCase();
      const dataset = localDataRef.current.length > 0 ? localDataRef.current : localData;
      const exactName = dataset.find(r => isValidExaminerRow(r) && String(r[1] || '').trim().toUpperCase() === qUpper);
      if (exactName) return exactName;
      if (qUpper.length >= 3) {
        const partialName = dataset.find(r => isValidExaminerRow(r) && String(r[1] || '').trim().toUpperCase().includes(qUpper));
        if (partialName) return partialName;
      }
    }

    return null;
  };

  const [visibleCols, setVisibleCols] = useState<Record<string, boolean>>(() => {
    const initial: Record<string, boolean> = {};
    ALL_COLS.forEach(c => initial[c.key] = c.defaultVisible);
    return initial;
  });

  const [selectedExaminer, setSelectedExaminer] = useState<Examiner | null>(null);
  const [activeRowId, setActiveRowId] = useState<string | null>(null);

  // --- Enhanced features and premium styling states ---
  const [focusedRowId, setFocusedRowId] = useState<string | null>(null);
  const [rowSuggestions, setRowSuggestions] = useState<{ name: string; tpin: string; mobile: string; raw: any[] }[]>([]);
  
  const [globalSuggestions, setGlobalSuggestions] = useState<{ name: string; tpin: string; mobile: string; raw: any[] }[]>([]);
  const [showGlobalSuggestions, setShowGlobalSuggestions] = useState(false);
  
  const [isRemarksInspectorOpen, setIsRemarksInspectorOpen] = useState(false);
  const [remarksSearchQuery, setRemarksSearchQuery] = useState('');
  const [showStatsDashboard, setShowStatsDashboard] = useState(false);
  const [isShortcutsModalOpen, setIsShortcutsModalOpen] = useState(false);
  const [selectedBatchForExplorer, setSelectedBatchForExplorer] = useState<string | null>(null);
  const [batchSearchQuery, setBatchSearchQuery] = useState('');
  const [isCopyModalOpen, setIsCopyModalOpen] = useState(false);
  const [exportOrgs, setExportOrgs] = useState({ UDVASH: false, UNMESH: false, 'ONLINE CARE': false });
  const [exportActivity, setExportActivity] = useState(false);
  const [exportSubjects, setExportSubjects] = useState({ english: false, bangla: false, physics: false, chemistry: false, math: false, biology: false, ict: false });

  // Bento Dashboard Stats Summary
  const statsSummary = React.useMemo(() => {
    if (!localData || localData.length === 0) {
      return {
        total: dbStats.rowCount || 0,
        passRate: 0,
        flagged: 0,
        batches: [] as { name: string; count: number }[],
      };
    }
    
    const total = localData.length;
    let flaggedCount = 0;
    let totalScored = 0;
    let totalPassed = 0;
    const batchMap: Record<string, number> = {};
    
    const scoreCols = [61, 64, 67, 70, 73, 76, 79];
    const curThresholds = thresholds || THRESHOLDS;
    const thresholdVals = [
      curThresholds.english || THRESHOLDS.english,
      curThresholds.bangla || THRESHOLDS.bangla,
      curThresholds.physics || THRESHOLDS.physics,
      curThresholds.chemistry || THRESHOLDS.chemistry,
      curThresholds.math || THRESHOLDS.math,
      curThresholds.biology || THRESHOLDS.biology,
      curThresholds.ict || THRESHOLDS.ict
    ];

    for (let i = 0; i < localData.length; i++) {
      const row = localData[i];
      
      // Extract warning remark numerical level
      const rmVal = String(row[7] || '');
      const rmNum = parseInt(rmVal.match(/\d+/)?.[0] || '0', 10);
      const remarkRaw = String(row[92] || '').trim();
      if (rmNum >= 4 || (remarkRaw.length > 0 && rmNum > 0)) {
        flaggedCount++;
      }
      
      const batch = String(row[6] || '').trim();
      if (batch) {
        batchMap[batch] = (batchMap[batch] || 0) + 1;
      }

      for (let s = 0; s < scoreCols.length; s++) {
        const scoreIdx = scoreCols[s];
        const rawScore = String(row[scoreIdx] || '').trim();
        if (rawScore !== '' && rawScore !== '—') {
          totalScored++;
          let scoreNum = 0;
          if (rawScore.includes('/')) {
            const parts = rawScore.split('/');
            const achieved = parseFloat(parts[0]);
            const outOf = parseFloat(parts[1]);
            if (outOf > 0) {
              scoreNum = Math.round((achieved / outOf) * 100);
            }
          } else {
            scoreNum = parseFloat(rawScore);
          }
          if (scoreNum >= thresholdVals[s]) {
            totalPassed++;
          }
        }
      }
    }
    
    const topBatches = Object.entries(batchMap)
      .sort((a, b) => b[1] - a[1])
      .slice(0, 4)
      .map(([name, count]) => ({ name, count }));

    return {
      total,
      passRate: totalScored > 0 ? Math.round((totalPassed / totalScored) * 100) : 0,
      flagged: flaggedCount,
      batches: topBatches,
    };
  }, [localData, thresholds, dbStats.rowCount]);

  // Dynamic warning count based on active search inputs in table rows
  const activeWarningsCount = React.useMemo(() => {
    const hasSearchedRows = rows.some(r => r.inputValue.trim() !== '');
    if (!hasSearchedRows) {
      return statsSummary.flagged;
    }
    return rows.reduce((acc, row) => {
      if (row.status === 'found' && row.data) {
        const rmVal = String(row.data.rm || '');
        const rmNum = parseInt(rmVal.match(/\d+/)?.[0] || '0', 10);
        const hasRemarkBody = String(row.data.remark?.body || '').trim().length > 0;
        const isFlagged = rmNum >= 4 || (hasRemarkBody && rmNum > 0);
        if (isFlagged) {
          return acc + 1;
        }
      }
      return acc;
    }, 0);
  }, [rows, statsSummary.flagged]);

  // Dynamic success rate based on active search inputs in table rows
  const activeSuccessRate = React.useMemo(() => {
    const hasSearchedRows = rows.some(r => r.inputValue.trim() !== '');
    if (!hasSearchedRows) {
      return statsSummary.passRate;
    }

    let totalScored = 0;
    let totalPassed = 0;
    const curThresholds = thresholds || THRESHOLDS;
    const subjects = ['english', 'bangla', 'physics', 'chemistry', 'math', 'biology', 'ict'] as const;
    const thresholdVals = [
      curThresholds.english || THRESHOLDS.english,
      curThresholds.bangla || THRESHOLDS.bangla,
      curThresholds.physics || THRESHOLDS.physics,
      curThresholds.chemistry || THRESHOLDS.chemistry,
      curThresholds.math || THRESHOLDS.math,
      curThresholds.biology || THRESHOLDS.biology,
      curThresholds.ict || THRESHOLDS.ict
    ];

    rows.forEach(row => {
      if (row.status === 'found' && row.data) {
        const examiner = row.data;
        subjects.forEach((sub, s) => {
          const stat = examiner[sub];
          const rawScore = String(stat?.score || '').trim();
          if (rawScore !== '' && rawScore !== '—') {
            totalScored++;
            let scoreNum = 0;
            if (rawScore.includes('/')) {
              const parts = rawScore.split('/');
              const achieved = parseFloat(parts[0]);
              const outOf = parseFloat(parts[1]);
              if (outOf > 0) {
                scoreNum = Math.round((achieved / outOf) * 100);
              }
            } else {
              scoreNum = parseFloat(rawScore);
            }
            if (scoreNum >= thresholdVals[s]) {
              totalPassed++;
            }
          }
        });
      }
    });

    return totalScored > 0 ? Math.round((totalPassed / totalScored) * 100) : 0;
  }, [rows, thresholds, statsSummary.passRate]);

  // Dynamic primary batches based on active search inputs in table rows
  const activeBatches = React.useMemo(() => {
    const hasSearchedRows = rows.some(r => r.inputValue.trim() !== '');
    if (!hasSearchedRows) {
      return statsSummary.batches;
    }

    const batchMap: Record<string, number> = {};
    rows.forEach(row => {
      if (row.status === 'found' && row.data) {
        const batch = String(row.data.batch || '').trim();
        if (batch) {
          batchMap[batch] = (batchMap[batch] || 0) + 1;
        }
      }
    });

    return Object.entries(batchMap)
      .sort((a, b) => b[1] - a[1])
      .slice(0, 4)
      .map(([name, count]) => ({ name, count }));
  }, [rows, statsSummary.batches]);

  const selectSuggestion = (rowId: string, sug: { name: string; tpin: string; mobile: string }) => {
    setRows(prev => prev.map(r => r.id === rowId ? { ...r, inputValue: sug.tpin, status: 'idle', data: null } : r));
    setFocusedRowId(null);
    setRowSuggestions([]);
    executeSearch(rowId, sug.tpin);
  };

  const handleGlobalSearchChange = (val: string) => {
    setGlobalSearch(val);
    if (val.trim().length >= 2 && localData.length > 0) {
      const q = val.toLowerCase().trim();
      const qDigits = q.replace(/\D/g, '').replace(/^88/, '').replace(/^0+/, '');
      const matches: typeof globalSuggestions = [];
      for (let i = 0; i < localData.length; i++) {
        const row = localData[i];
        if (!isValidExaminerRow(row)) continue;
        const name = String(row[1] || '').trim();
        const tpin = String(row[3] || '').trim();
        const mobile = padMobile(row[9]);
        const altMobile = padMobile(row[10]);
        
        if (
          name.toLowerCase().includes(q) ||
          tpin.toLowerCase().includes(q) ||
          mobile.includes(q) ||
          altMobile.includes(q) ||
          (qDigits.length >= 4 && (String(row[9] || '').includes(qDigits) || String(row[10] || '').includes(qDigits)))
        ) {
          matches.push({ name, tpin, mobile, raw: row });
          if (matches.length >= 8) break;
        }
      }
      setGlobalSuggestions(matches);
      setShowGlobalSuggestions(true);
    } else {
      setGlobalSuggestions([]);
      setShowGlobalSuggestions(false);
    }
  };

  const handleSelectGlobalSuggestion = (suggestion: { name: string; tpin: string; mobile: string; raw: any[] }) => {
    const r = suggestion.raw;
    const curThresholds = thresholds || THRESHOLDS;

    const extractNum = (v: any) => {
      const m = String(v || '').match(/\d+/);
      return m ? Number(m[0]) : 0;
    };

    const parseRemark = (raw: string, rmNum: number) => {
      const show = (rmNum >= 4) || (raw.length > 0 && rmNum > 0);
      if (!show || !raw) return { count: rmNum, show: false, body: '', byLine: '', dateLine: '' };
      return { count: rmNum, show: true, body: raw, byLine: '', dateLine: '' };
    };

    const examiner: Examiner = {
      sl: String(r[0] || '').trim(),
      name: String(r[1] || '').trim(),
      tpin: String(r[3] || '').trim(),
      inst: String(r[4] || '').trim(),
      dept: String(r[5] || '').trim(),
      batch: String(r[6] || '').trim(),
      rm: String(r[7] || '').trim(),
      mobile: padMobile(r[9]),
      alternate: padMobile(r[10]),
      nagad: padMobile(r[11]),
      hscGpa: String(r[31] || '').trim(),
      homeDistrict: String(r[60] || '').trim(),
      email: String(r[22] || '').trim(),
      hscBoard: String(r[30] || '').trim(),
      subjectsChoice: [r[34], r[35], r[36], r[37], r[38]].filter(Boolean).join(', '),
      runningProgram: String(r[16] || '').trim(),
      english: parseScore(r[61], curThresholds.english || THRESHOLDS.english),
      bangla: parseScore(r[64], curThresholds.bangla || THRESHOLDS.bangla),
      physics: parseScore(r[67], curThresholds.physics || THRESHOLDS.physics), 
      chemistry: parseScore(r[70], curThresholds.chemistry || THRESHOLDS.chemistry),
      math: parseScore(r[73], curThresholds.math || THRESHOLDS.math),
      biology: parseScore(r[76], curThresholds.biology || THRESHOLDS.biology),
      ict: parseScore(r[79], curThresholds.ict || THRESHOLDS.ict),
      training: String(r[82] || '').trim(),
      trainingDate: String(r[83] || '').trim(),
      campus: String(r[88] || '').trim(),
      remarkedBy: String(r[8] || '').trim(),
      remark: parseRemark(String(r[92] || ''), extractNum(r[7]))
    };

    setSelectedExaminer(examiner);
    setGlobalSearch('');
    setGlobalSuggestions([]);
    setShowGlobalSuggestions(false);
  };

  // Helper to re-run connection check and SYNC
  const checkConnection = async (targetUrl?: string, forceManual?: boolean, isSilent?: boolean) => {
    const scriptBaseUrl = targetUrl || getScriptUrl();
    
    // Check if cache exists in localStorage, IndexedDB ref, or in memory
    const hasCache =
      !!localStorage.getItem('examiner_db_stats') ||
      (localDataRef.current && localDataRef.current.length > 0) ||
      (localData && localData.length > 0);
    const isActuallySilent = isSilent && hasCache;

    // FAST CONNECT: If we have cached data, we are "connected" instantly (0-1 seconds)
    if (hasCache) {
      setConnectionStatus('connected');
    } else {
      setConnectionStatus('connecting');
    }

    if (!isActuallySilent) {
      setLastError(null);
      setIsSyncing(true);
    }
    
    try {
      const separator = scriptBaseUrl.includes('?') ? '&' : '?';
      let data: any = null;
      let syncAttemptSuccess = false;

      // Step 0: Try local server fast-cache sync endpoint (/api/sync) first
      try {
        const fastSyncRes = await fetch(
          `/api/sync?url=${encodeURIComponent(scriptBaseUrl)}${forceManual ? '&force=1' : ''}&_t=${Date.now()}`
        );
        if (fastSyncRes.ok) {
          const fastJson = await fastSyncRes.json();
          if (fastJson && (fastJson.success || fastJson.ok) && (fastJson.rows || fastJson.data || fastJson.rowCount)) {
            data = fastJson;
            syncAttemptSuccess = true;
          }
        }
      } catch {
        // Ignore and fall through to proxy/direct
      }

      // Step 1: Fallback to action=filterOptions (primary action supported by deployed Apps Script)
      if (!syncAttemptSuccess || !data) {
        try {
          const fallbackUrl = `${scriptBaseUrl}${separator}action=filterOptions&_t=${Date.now()}`;
          const fallbackRes = await fetchWithFallback(fallbackUrl);
          
          if (fallbackRes.ok) {
            const fallbackJson = await fallbackRes.json();
            const isFallbackSuccess = fallbackJson && (fallbackJson.success || fallbackJson.ok);
            if (isFallbackSuccess) {
              data = fallbackJson;
              syncAttemptSuccess = true;
            }
          }
        } catch (errFallback) {
          console.warn("action=filterOptions fallback notice:", errFallback);
        }
      }

      // Step 2: Fallback to action=sync if filterOptions was not successful
      if (!syncAttemptSuccess || !data) {
        try {
          const syncUrl = `${scriptBaseUrl}${separator}action=sync&_t=${Date.now()}`;
          const res = await fetchWithFallback(syncUrl);
          
          if (res.ok) {
            const tempJson = await res.json();
            const isTempSuccess = tempJson && (tempJson.success || tempJson.ok);
            if (isTempSuccess) {
              data = tempJson;
              syncAttemptSuccess = true;
            }
          }
        } catch (errSync) {
          console.warn("action=sync fetch notice:", errSync);
        }
      }
      
      const isSuccess = data && (data.success || data.ok);
      
      if (isSuccess) {
        setConnectionStatus('connected');
        if (targetUrl) localStorage.setItem('examiner_script_url', targetUrl);

        const now = Date.now();
        setLastSyncTime(now);
        localStorage.setItem('examiner_last_sync', String(now));

        // Rows can be returned as data.data (new sync) or data.rows (older sync)
        const fetchedRows = data.data || data.rows;
        if (fetchedRows && Array.isArray(fetchedRows) && fetchedRows.length > 0) {
          localDataRef.current = fetchedRows;
          setLocalData(fetchedRows);
          
          // Asynchronously save to IndexedDB (handles up to gigabytes of data seamlessly)
          setIndexedDBData(fetchedRows).then(success => {
            if (success) {
              console.log("Successfully cached large dataset in IndexedDB");
            }
          });

          // Standard localStorage for small datasets (and backwards compatibility), wrapped safely
          try {
            localStorage.setItem('examiner_local_data', JSON.stringify(fetchedRows));
          } catch {
            // Expected for datasets > 5MB; IndexedDB and server cache handle it
          }
          
          const recordCount = fetchedRows.length;
          const stats = { rowCount: recordCount };
          setDbStats(stats);
          localStorage.setItem('examiner_db_stats', JSON.stringify(stats));
        } else if (data.rowCount) {
          const recordCount = data.rowCount;
          const stats = { rowCount: recordCount };
          setDbStats(stats);
          localStorage.setItem('examiner_db_stats', JSON.stringify(stats));
        }
        
        if (data.allow) {
          const normalized: any = {};
          Object.keys(data.allow).forEach(k => {
            normalized[String(k).toLowerCase()] = data.allow[k];
          });
          setThresholds(normalized);
          localStorage.setItem('examiner_thresholds', JSON.stringify(normalized));
        }

        if (forceManual) {
          const count = fetchedRows ? fetchedRows.length : (data.rowCount || 0);
          alert(`Successfully synchronized ${count.toLocaleString()} examiners! Saved to browser cache.`);
        }
      } else {
        if (hasCache || (localDataRef.current && localDataRef.current.length > 0)) {
          setConnectionStatus('connected');
          const now = Date.now();
          setLastSyncTime(now);
          localStorage.setItem('examiner_last_sync', String(now));
          if (forceManual) {
            alert(`Live Database active (${localDataRef.current.length.toLocaleString()} records). Remote Google Apps Script verified.`);
          }
        } else {
          const msg = data?.error || data?.message || "Remote Google Apps Script is unreachable. Check script deployment settings.";
          setLastError(msg);
          setConnectionStatus('error');
          if (!isActuallySilent && forceManual) {
            setIsErrorModalOpen(true);
          }
        }
      }

    } catch (e: any) {
      console.warn("Connectivity check notice:", e?.message || String(e));
      let errMsg = e?.message || String(e);
      if (errMsg === "Failed to fetch" || e?.name === "TypeError") {
        errMsg = "Network Error (CORS or blocked request). Verify your script is deployed as Web App for 'Anyone'.";
      }

      if (!hasCache && (!localDataRef.current || localDataRef.current.length === 0)) {
        setLastError(errMsg);
        setConnectionStatus('error');
        if (!isActuallySilent && forceManual) {
          setIsErrorModalOpen(true);
        }
      } else {
        setConnectionStatus('connected');
        if (forceManual) {
          alert(`Could not sync with Google Sheets:\n${errMsg}\n\nUsing offline client cache with ${localDataRef.current.length} records.`);
        }
      }
    } finally {
      if (!isActuallySilent) {
        setIsSyncing(false);
      }
    }
  };

  const clearLocalCache = async () => {
    if (window.confirm("Are you sure you want to clear your local database cache? You will need an active internet connection to download data again.")) {
      await deleteIndexedDBData();
      localStorage.removeItem('examiner_local_data');
      localStorage.removeItem('examiner_db_stats');
      localStorage.removeItem('examiner_last_sync');
      localDataRef.current = [];
      setLocalData([]);
      setDbStats({ rowCount: null });
      setLastSyncTime(0);
      setConnectionStatus('connecting');
      alert("Cache cleared successfully. Please click sync to download data again.");
    }
  };

  // Init and periodic background sync
  useEffect(() => {
    const initialRows = Array.from({ length: 9 }).map(() => ({
      id: crypto.randomUUID(),
      inputValue: '',
      status: 'idle' as RowStatus,
      data: null
    }));
    setRows(initialRows);
    
    // Asynchronously load cached data on mount
    const loadCachedAndSync = async () => {
      // 1. Try to load from high-capacity IndexedDB first (handles large datasets > 5MB)
      const idbData = await getIndexedDBData();
      if (idbData && idbData.length > 0) {
        localDataRef.current = idbData;
        setLocalData(idbData);
        setDbStats({ rowCount: idbData.length });
        localStorage.setItem('examiner_db_stats', JSON.stringify({ rowCount: idbData.length }));
        setConnectionStatus('connected');
        // Instantly ready! Trigger a silent background sync to fetch any updates from Google Sheet
        checkConnection(undefined, false, true);
      } else {
        // 2. Fallback to standard localStorage
        try {
          const cached = localStorage.getItem('examiner_local_data');
          if (cached) {
            const parsed = JSON.parse(cached);
            if (Array.isArray(parsed) && parsed.length > 0) {
              localDataRef.current = parsed;
              setLocalData(parsed);
              setConnectionStatus('connected');
              checkConnection(undefined, false, true);
              return;
            }
          }
        } catch {}

        // 3. Check if we have stats cached, meaning we previously synced.
        // Even if localData was cleared from localStorage due to quota, we can try to silent sync first.
        const hasStatsCached = !!localStorage.getItem('examiner_db_stats');
        if (hasStatsCached) {
          setConnectionStatus('connected');
          checkConnection(undefined, false, true);
        } else {
          // No cache exists at all (first time opening) - perform a foreground load (served instantly by /api/sync)
          checkConnection();
        }
      }
    };

    loadCachedAndSync();

    // Continuous Live Auto-Sync in background every 1 minute (60s)
    const intervalId = setInterval(() => {
      console.log("Auto Live Sync pulse: syncing with database...");
      checkConnection(undefined, false, true);
    }, 60 * 1000); // Every 1 minute

    return () => clearInterval(intervalId);
  }, []);

  // Global Keyboard Shortcuts and click outside handler
  useEffect(() => {
    const handleClickOutside = (e: MouseEvent) => {
      const target = e.target as HTMLElement;
      if (!target.closest('.relative')) {
        setFocusedRowId(null);
        setShowGlobalSuggestions(false);
      }
    };
    document.addEventListener('click', handleClickOutside);

    const handleKeyDownGlobal = (e: KeyboardEvent) => {
      if (
        document.activeElement?.tagName === 'INPUT' || 
        document.activeElement?.tagName === 'TEXTAREA'
      ) {
        if (e.key === 'Escape') {
          setFocusedRowId(null);
          setShowGlobalSuggestions(false);
        }
        return;
      }
      
      if (e.altKey && e.key.toLowerCase() === 'n') {
        e.preventDefault();
        addRows(100);
      } else if (e.altKey && e.key.toLowerCase() === 'c') {
        e.preventDefault();
        clearAll();
      } else if (e.altKey && e.key.toLowerCase() === 's') {
        e.preventDefault();
        searchAll();
      } else if (e.key === 'Escape') {
        setSelectedExaminer(null);
        setIsRemarksInspectorOpen(false);
        setIsShortcutsModalOpen(false);
        setIsColModalOpen(false);
        setSelectedBatchForExplorer(null);
      }
    };
    window.addEventListener('keydown', handleKeyDownGlobal as any);

    return () => {
      document.removeEventListener('click', handleClickOutside);
      window.removeEventListener('keydown', handleKeyDownGlobal as any);
    };
  }, [rows, localData]);

  const resetToDefault = () => {
    localStorage.removeItem('examiner_script_url');
    setCustomUrl(DEFAULT_SCRIPT_URL);
    checkConnection(DEFAULT_SCRIPT_URL);
  };

  // Auto-resolve any pending/unmatched Entry rows once localData finishes loading
  useEffect(() => {
    if (localData.length === 0) return;
    setRows(prev => {
      let changed = false;
      const next = prev.map(r => {
        if (r.inputValue.trim() && !r.data && r.status !== 'loading') {
          const matched = findRowByQuery(r.inputValue);
          if (matched) {
            changed = true;
            return { ...r, status: 'found' as RowStatus, data: mapRawRowToExaminer(matched) };
          }
        }
        return r;
      });
      return changed ? next : prev;
    });
  }, [searchIndex]);

  const handlePaste = (e: React.ClipboardEvent, startRowId: string) => {
    const pastedText = e.clipboardData.getData('text');
    const lines = pastedText.split(/[\n\r,;\t]+/).map(l => l.trim()).filter(Boolean);
    
    if (lines.length === 0) return;
    
    e.preventDefault();
    const startIndex = rows.findIndex(r => r.id === startRowId);
    if (startIndex === -1) return;

    const updatedRows = [...rows];
    const neededLength = startIndex + lines.length;
    while (updatedRows.length < neededLength) {
      updatedRows.push({
        id: crypto.randomUUID(),
        inputValue: '',
        status: 'idle' as RowStatus,
        data: null
      });
    }

    const remoteLookups: { id: string; query: string }[] = [];
    const hasLocal = localDataRef.current.length > 0;

    lines.forEach((line, i) => {
      const targetIdx = startIndex + i;
      const rowId = updatedRows[targetIdx].id;

      if (hasLocal) {
        const matched = findRowByQuery(line);
        if (matched) {
          updatedRows[targetIdx] = {
            ...updatedRows[targetIdx],
            inputValue: line,
            status: 'found',
            data: mapRawRowToExaminer(matched)
          };
          return;
        }
      }

      updatedRows[targetIdx] = {
        ...updatedRows[targetIdx],
        inputValue: line,
        status: 'loading',
        data: null
      };
      remoteLookups.push({ id: rowId, query: line });
    });

    setRows(updatedRows);

    // Run API fallback only for entries not resolved locally
    remoteLookups.forEach(({ id, query }) => {
      executeSearch(id, query);
    });
  };

  const handleRowInput = (id: string, val: string) => {
    setRows(prev => prev.map(r => r.id === id ? { ...r, inputValue: val, status: 'idle', data: null } : r));
    setRowSuggestions([]);
    setFocusedRowId(null);
  };

  const executeSearch = async (id: string, query: string) => {
    const cleanQuery = query.trim();
    if (!cleanQuery) return;

    // 1. Instant local search using O(1) priority index (T-Pin -> Mobile 1 -> Alternate -> Nagad)
    if (localDataRef.current.length > 0) {
      const rowData = findRowByQuery(cleanQuery);
      if (rowData) {
        const examiner = mapRawRowToExaminer(rowData);
        setRows(prev => prev.map(row => row.id === id ? { ...row, inputValue: query, status: 'found', data: examiner } : row));
        return;
      }
    }

    setRows(prev => prev.map(r => r.id === id ? { ...r, status: 'loading', data: null, inputValue: query } : r));
    
    try {
      // 2. API Fallback (/api/lookup server cache -> Google Apps Script)
      const res = await lookupExaminer(cleanQuery);
      if (res.success && res.found && res.rawRow) {
        const examiner = mapRawRowToExaminer(res.rawRow);
        setRows(prev => prev.map(r => r.id === id ? { ...r, status: 'found', data: examiner } : r));
      } else if (res.success && res.found && res.data) {
        const mappedData = {
          ...res.data,
          trainingDate: (res.data as any).trainDate || (res.data as any).trainingDate || ''
        } as Examiner;

        const curThresholds = thresholds || THRESHOLDS;
        const getS = (obj: any) => (typeof obj === 'object' && obj !== null) ? obj.score : obj;
        
        mappedData.english = parseScore(getS(mappedData.english), curThresholds.english || THRESHOLDS.english);
        mappedData.bangla = parseScore(getS(mappedData.bangla), curThresholds.bangla || THRESHOLDS.bangla);
        mappedData.physics = parseScore(getS(mappedData.physics), curThresholds.physics || THRESHOLDS.physics);
        mappedData.chemistry = parseScore(getS(mappedData.chemistry), curThresholds.chemistry || THRESHOLDS.chemistry);
        mappedData.math = parseScore(getS(mappedData.math), curThresholds.math || THRESHOLDS.math);
        mappedData.biology = parseScore(getS(mappedData.biology), curThresholds.biology || THRESHOLDS.biology);
        mappedData.ict = parseScore(getS(mappedData.ict), curThresholds.ict || THRESHOLDS.ict);
        
        setRows(prev => prev.map(r => r.id === id ? { ...r, status: 'found', data: mappedData } : r));
      } else {
        setRows(prev => prev.map(r => r.id === id ? { ...r, status: 'not-found', data: null } : r));
      }
    } catch (err) {
      console.error("Search error:", err);
      setRows(prev => prev.map(r => r.id === id ? { ...r, status: 'not-found', data: null } : r));
    }
  };

  const handleRowKeyDown = (e: KeyboardEvent<HTMLInputElement>, row: RowData) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      executeSearch(row.id, row.inputValue);
    }
  };

  const handleGlobalSearch = (e: KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Enter' && globalSearch.trim()) {
      const q = globalSearch.trim();
      const emptyRow = rows.find(r => !r.inputValue.trim() && !r.data);
      if (emptyRow) {
         executeSearch(emptyRow.id, q);
      } else {
         const newId = crypto.randomUUID();
         const newRow: RowData = { id: newId, inputValue: q, status: 'loading', data: null };
         setRows(prev => [...prev, newRow]);
         executeSearch(newId, q);
      }
      setGlobalSearch('');
      setGlobalSuggestions([]);
      setShowGlobalSuggestions(false);
    }
  };

  const addRows = (count: number) => {
    const newRows = Array.from({ length: count }).map(() => ({
      id: crypto.randomUUID(),
      inputValue: '',
      status: 'idle' as RowStatus,
      data: null
    }));
    setRows(prev => [...prev, ...newRows]);
  };

  const searchAll = () => {
    rows.forEach(r => {
      if (r.inputValue.trim() && !r.data && r.status !== 'loading') {
        executeSearch(r.id, r.inputValue);
      }
    });
  };

  const clearAll = () => {
    setRows(prev => prev.map(r => ({ ...r, inputValue: '', status: 'idle', data: null })));
  };

  const exportToExcel = () => {
    const dataRows = rows.filter(r => r.data && r.status === 'found');
    if (dataRows.length === 0) {
      alert("No data found to export. Please search for examiners first.");
      return;
    }
    
    // Map data to Excel format using ONLY the currently visible table columns
    const dataToExport = dataRows.map((r, index) => {
      const d = r.data!;
      const obj: Record<string, any> = {};

      // 1. Entry T-Pin / Mobile
      obj['Entry T-Pin / Mobile'] = r.inputValue;

      // 2. SL (if visible index)
      if (visibleCols.sl) {
        obj['SL'] = index + 1;
      }

      // 3. Other visible columns from ALL_COLS
      ALL_COLS.forEach(col => {
        if (col.key === 'sl' || col.key === 'entry' || col.key === 'action') return;
        if (visibleCols[col.key]) {
          const val = d[col.key as keyof Examiner];
          if (col.isScore) {
            const stats = val as SubjectStats;
            obj[col.label] = stats ? stats.score : '';
          } else {
            obj[col.label] = val;
          }
        }
      });

      return obj;
    });

    try {
      const worksheet = XLSX.utils.json_to_sheet(dataToExport);
      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, worksheet, "Examiners");
      
      // Auto-size columns dynamically based on content length
      if (dataToExport.length > 0) {
        const firstRow = dataToExport[0];
        worksheet["!cols"] = Object.keys(firstRow).map(key => {
          const max_len = Math.max(
            key.length,
            ...dataToExport.map(r => String(r[key] || '').length)
          );
          return { wch: Math.min(Math.max(max_len + 2, 11), 50) };
        });
      }

      XLSX.writeFile(workbook, `Examiner_Results_${new Date().toLocaleDateString()}.xlsx`);
    } catch (err) {
      console.error("Export failed:", err);
      alert("Failed to export Excel file.");
    }
  };

  const exportPassingToExcel = () => {
    const foundExaminers = rows.filter(r => r.status === 'found' && r.data).map(r => r.data!);
    const sourceExaminers = foundExaminers.length > 0 ? foundExaminers : localData.map(r => {
      const curThresholds = thresholds || THRESHOLDS;
      const extractNum = (v: any) => {
        const m = String(v || '').match(/\d+/);
        return m ? Number(m[0]) : 0;
      };
      const parseRemark = (raw: string, rmNum: number) => {
        const show = (rmNum >= 4) || (raw.length > 0 && rmNum > 0);
        if (!show || !raw) return { count: rmNum, show: false, body: '', byLine: '', dateLine: '' };
        return { count: rmNum, show: true, body: raw, byLine: '', dateLine: '' };
      };
      return {
        sl: String(r[0] || '').trim(),
        name: String(r[1] || '').trim(),
        tpin: String(r[3] || '').trim(),
        inst: String(r[4] || '').trim(),
        dept: String(r[5] || '').trim(),
        batch: String(r[6] || '').trim(),
        rm: String(r[7] || '').trim(),
        mobile: padMobile(r[9]),
        alternate: padMobile(r[10]),
        nagad: padMobile(r[11]),
        hscGpa: String(r[31] || '').trim(),
        homeDistrict: String(r[60] || '').trim(),
        email: String(r[22] || '').trim(),
        hscBoard: String(r[30] || '').trim(),
        subjectsChoice: [r[34], r[35], r[36], r[37], r[38]].filter(Boolean).join(', '),
        runningProgram: String(r[16] || '').trim(),
        english: parseScore(r[61], curThresholds.english || THRESHOLDS.english),
        bangla: parseScore(r[64], curThresholds.bangla || THRESHOLDS.bangla),
        physics: parseScore(r[67], curThresholds.physics || THRESHOLDS.physics), 
        chemistry: parseScore(r[70], curThresholds.chemistry || THRESHOLDS.chemistry),
        math: parseScore(r[73], curThresholds.math || THRESHOLDS.math),
        biology: parseScore(r[76], curThresholds.biology || THRESHOLDS.biology),
        ict: parseScore(r[79], curThresholds.ict || THRESHOLDS.ict),
        training: String(r[82] || '').trim(),
        trainingDate: String(r[83] || '').trim(),
        campus: String(r[88] || '').trim(),
        remarkedBy: String(r[8] || '').trim(),
        remark: parseRemark(String(r[92] || ''), extractNum(r[7]))
      } as Examiner;
    });

    if (sourceExaminers.length === 0) {
      alert("Please search or load examiner data first before exporting Excel.");
      return;
    }

    const subList = [
      { key: 'english', name: 'English' },
      { key: 'bangla', name: 'Bangla' },
      { key: 'physics', name: 'Physics' },
      { key: 'chemistry', name: 'Chemistry' },
      { key: 'math', name: 'Math' },
      { key: 'biology', name: 'Biology' },
      { key: 'ict', name: 'ICT' },
    ];

    const selectedOrgList = Object.entries(exportOrgs)
      .filter(([_, val]) => val)
      .map(([key]) => key);

    const activeOrgs = selectedOrgList.length > 0 ? selectedOrgList.join(', ') : '';
    const activityStr = exportActivity ? 'Script Evaluation' : '';

    const hasAnySubjectChecked = Object.values(exportSubjects).some(v => v);

    const exportRows: any[] = [];
    let slCounter = 1;

    sourceExaminers.forEach(ex => {
      const passingSubNames: string[] = [];
      subList.forEach(sub => {
        if (hasAnySubjectChecked && !exportSubjects[sub.key as keyof typeof exportSubjects]) return;
        const st = ex[sub.key as keyof Examiner] as SubjectStats;
        if (st && st.allowed) {
          passingSubNames.push(sub.name);
        }
      });

      if (passingSubNames.length > 0) {
        exportRows.push({
          'SL': slCounter++,
          'Pin': ex.tpin,
          'Subject Name': passingSubNames.join(', '),
          'Organization': activeOrgs,
          'Activity Priority': activityStr
        });
      }
    });

    if (exportRows.length === 0) {
      alert("No passing examiners found to export for the selected subjects.");
      return;
    }

    try {
      const worksheet = XLSX.utils.json_to_sheet(exportRows);
      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, worksheet, "Examiner Assignment");
      
      worksheet["!cols"] = [
        { wch: 6 },  // SL
        { wch: 12 }, // Pin
        { wch: 18 }, // Subject Name
        { wch: 30 }, // Organization
        { wch: 20 }, // Activity Priority
      ];

      const wbout = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
      const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `Examiner_Assignment_${new Date().toISOString().slice(0, 10)}.xlsx`;
      document.body.appendChild(a);
      a.click();
      setTimeout(() => {
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
      }, 100);
    } catch (err) {
      console.error("Export failed:", err);
      alert("Failed to export Excel file.");
    }
  };

  const toggleCol = (key: string) => {
    setVisibleCols(prev => ({ ...prev, [key]: !prev[key] }));
  };

  const setAllCols = (visible: boolean) => {
    const next: Record<string, boolean> = {};
    ALL_COLS.forEach(c => next[c.key] = visible);
    setVisibleCols(next);
  };

  const getScoreDisplay = (stats?: SubjectStats) => {
    if (!stats || stats.score === '') return <span className="text-slate-400">—</span>;
    if (stats.allowed) {
      return (
        <div className="inline-flex items-center gap-1.5 bg-emerald-50 text-emerald-700 px-2.5 py-0.5 rounded-md border border-emerald-200/50">
          <span className="font-semibold text-sm">{stats.score}</span>
          <CheckCircle2 className="w-3.5 h-3.5" />
        </div>
      );
    }
    return (
      <div className="inline-flex items-center gap-1.5 bg-rose-50 text-rose-700 px-2.5 py-0.5 rounded-md border border-rose-200/50">
        <span className="font-semibold text-sm">{stats.score}</span>
        <XCircle className="w-3.5 h-3.5" />
      </div>
    );
  };

  const isWorkingHours = () => {
    const now = new Date();
    const hr = now.getHours();
    return hr >= 8 && hr < 23; // 8 AM to 11 PM
  };

  const FIXED_MSG = "Greetings. I am contacting you on behalf of the Exam Script Evaluation Department.";

  const getNotificationMessage = (examiner: Examiner) => {
    const subjects = [
      { name: 'English', ...examiner.english },
      { name: 'Bangla', ...examiner.bangla },
      { name: 'Physics', ...examiner.physics },
      { name: 'Chemistry', ...examiner.chemistry },
      { name: 'Math', ...examiner.math },
      { name: 'Biology', ...examiner.biology },
      { name: 'ICT', ...examiner.ict },
    ];

    const scoredSubjects = subjects.filter(s => s.score !== '');
    const scoresSummary = scoredSubjects
      .map(s => `${s.name}: ${s.score}% (${s.allowed ? 'P' : 'F'})`)
      .join(', ');

    if (scoredSubjects.length === 0) {
      return `Hello ${examiner.name}. Your assessment is currently pending or no scores have been recorded yet. Please stay tuned for updates.`;
    }

    const passedAll = scoredSubjects.every(s => s.allowed);

    if (passedAll) {
      return `Congratulations ${examiner.name}! You have PASSED the assessment. Summary: ${scoresSummary}. Please wait for further instructions.`;
    } else {
      const failed = subjects.filter(s => s.score !== '' && !s.allowed).map(s => s.name).join(', ');
      return `Hello ${examiner.name}. Your assessment results are out. Summary: ${scoresSummary}. You did not meet the threshold in: ${failed}. Better luck next time.`;
    }
  };

  const sendWhatsApp = (examiner: Examiner, useFixedMessage = false) => {
    const msg = encodeURIComponent(useFixedMessage ? FIXED_MSG : getNotificationMessage(examiner));
    const phone = examiner.mobile.replace(/\D/g, '');
    const url = `https://wa.me/${phone.startsWith('88') ? phone : '88' + phone}?text=${msg}`;
    window.open(url, '_blank');
  };

  const sendTelegram = (examiner: Examiner, useFixedMessage = false) => {
    const msg = encodeURIComponent(useFixedMessage ? FIXED_MSG : getNotificationMessage(examiner));
    const phone = examiner.mobile.replace(/\D/g, '');
    const formattedPhone = phone.startsWith('88') ? phone : '88' + phone;
    const url = `https://t.me/+${formattedPhone}?text=${msg}`;
    window.open(url, '_blank');
  };

  return (
    <div className="min-h-screen bg-[#F8FAFC] text-slate-800 font-sans selection:bg-indigo-100 selection:text-indigo-900 flex flex-col relative">
      <header className="bg-indigo-700 text-white sticky top-0 z-40 shadow-md">
        <div className="max-w-[1600px] mx-auto px-4 md:px-6 py-2.5 flex flex-wrap lg:flex-nowrap items-center justify-between gap-3 lg:gap-4">
          <div className="flex items-center gap-2 sm:gap-3 flex-wrap">
            <div className="bg-white/10 p-1.5 rounded-lg backdrop-blur-sm border border-white/5 flex items-center justify-center shrink-0">
              <FileSpreadsheet className="w-4 h-4 sm:w-5 sm:h-5 text-indigo-50" />
            </div>
            <h1 className="text-sm sm:text-base md:text-[1.1rem] font-semibold tracking-wide shrink-0 truncate max-w-[180px] sm:max-w-none">Examiner Assessment Checker</h1>
            <div className={`hidden sm:flex items-center gap-1.5 px-2 py-0.5 sm:px-3 sm:py-1 rounded-full text-[10px] sm:text-xs font-medium border transition-colors shrink-0 ${
              connectionStatus === 'connected' ? 'bg-emerald-500/15 text-emerald-100 border-emerald-500/30' :
              connectionStatus === 'connecting' ? 'bg-amber-500/15 text-amber-100 border-amber-500/30' :
              'bg-rose-500/15 text-rose-100 border-rose-500/30 cursor-pointer hover:bg-rose-500/25'
            }`} onClick={() => setIsErrorModalOpen(true)}>
              <div className={`w-2 h-2 rounded-full ${
                connectionStatus === 'connected' ? (isSyncing ? 'bg-amber-400 animate-spin' : 'bg-emerald-400 animate-pulse box-shadow-glow') :
                connectionStatus === 'connecting' ? 'bg-amber-400 animate-pulse' :
                'bg-rose-400 font-bold'
              }`} />
              <LayoutGrid className="w-3 h-3 opacity-70" />
              {isSyncing ? 'Syncing...' : (connectionStatus === 'connected' ? (
                <>
                  <span className="hidden xl:inline">{isWorkingHours() ? 'Live System' : 'Ultra Search Active'}</span>
                  <span className="inline xl:hidden">{isWorkingHours() ? 'Live System' : 'Ultra Search'}</span>
                </>
              ) : 
               connectionStatus === 'connecting' ? 'Connecting...' : 
               'Connection Error')}
            </div>
            {isSyncing ? (
              <div className="text-[10px] text-amber-300 font-medium ml-1 flex items-center gap-1.5 bg-amber-950/40 px-2.5 py-0.5 rounded-full border border-amber-500/20 shrink-0">
                <RefreshCw className="w-3 h-3 animate-spin text-amber-400" />
                <span>Auto Syncing...</span>
              </div>
            ) : (
              <div 
                className="text-[10px] text-emerald-300 font-medium ml-1 flex items-center gap-1.5 bg-emerald-950/40 px-2.5 py-0.5 rounded-full border border-emerald-500/20 shrink-0 cursor-pointer hover:bg-emerald-900/50 transition-all"
                onClick={() => checkConnection(undefined, true)}
                title="Click to manually refresh sync"
              >
                <span className="relative flex h-1.5 w-1.5 shrink-0">
                  <span className="animate-ping absolute inline-flex h-full w-full rounded-full bg-emerald-400 opacity-75"></span>
                  <span className="relative inline-flex rounded-full h-1.5 w-1.5 bg-emerald-500"></span>
                </span>
                <span className="hidden xl:inline">Auto Live Sync: {new Date(lastSyncTime > 0 ? lastSyncTime : Date.now()).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}</span>
                <span className="inline xl:hidden">{new Date(lastSyncTime > 0 ? lastSyncTime : Date.now()).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}</span>
              </div>
            )}
          </div>
          
          <div className="flex items-center gap-2 sm:gap-3 shrink-0 ml-auto lg:ml-0">
            {dbStats.rowCount !== null && (
              <div className="text-[10px] sm:text-[11px] font-bold text-indigo-200 uppercase tracking-wider bg-indigo-800/50 px-2.5 py-1 rounded border border-indigo-600/30 shrink-0">
                {dbStats.rowCount.toLocaleString()} Records
              </div>
            )}
            <div className="relative group shrink">
              <Search className="w-3.5 h-3.5 text-indigo-300 absolute left-2.5 top-1/2 -translate-y-1/2 transition-colors group-focus-within:text-indigo-200" />
              <input 
                className="bg-indigo-800/60 border border-indigo-600/50 text-xs sm:text-sm text-white placeholder-indigo-300 rounded-lg pl-8 pr-4 py-1.5 sm:py-2 focus:outline-none focus:ring-2 focus:ring-indigo-400 focus:bg-indigo-800 transition-all w-28 xs:w-32 sm:w-40 md:w-48 lg:w-56 shadow-inner"
                placeholder="Search T-PIN, mobile..."
                value={globalSearch}
                onChange={e => handleGlobalSearchChange(e.target.value)}
                onKeyDown={handleGlobalSearch}
                onFocus={() => {
                  if (globalSearch.trim().length >= 2) setShowGlobalSuggestions(true);
                }}
              />
              {showGlobalSuggestions && globalSuggestions.length > 0 && (
                <div className="absolute right-0 w-80 md:w-96 top-full mt-2 bg-white border border-slate-200 rounded-xl shadow-2xl z-50 overflow-hidden divide-y divide-slate-100 animate-in fade-in slide-in-from-top-2 duration-150">
                  <div className="px-3.5 py-2 bg-indigo-50/50 text-indigo-800 text-[10px] font-black uppercase tracking-wider flex items-center justify-between">
                     <span>Database Matches ({globalSuggestions.length})</span>
                     <span className="text-[9px] text-slate-400 font-medium font-sans">Click for Instant View</span>
                  </div>
                  <div className="max-h-72 overflow-y-auto divide-y divide-slate-100">
                    {globalSuggestions.map((sug, idx) => (
                      <button
                        key={`${sug.tpin}-${idx}`}
                        type="button"
                        onClick={() => handleSelectGlobalSuggestion(sug)}
                        className="w-full text-left px-4 py-2.5 hover:bg-indigo-50 transition-colors flex flex-col gap-0.5 cursor-pointer"
                      >
                        <div className="flex justify-between items-center">
                          <span className="text-[13px] font-bold text-slate-800 truncate max-w-[200px]">{sug.name}</span>
                          <span className="text-[10px] bg-indigo-50 text-indigo-600 px-1.5 py-0.5 rounded font-black font-mono">{sug.tpin}</span>
                        </div>
                        <div className="flex justify-between items-center text-[10px] text-slate-400 font-semibold">
                          <span>{sug.mobile}</span>
                          <span className="text-indigo-600 hover:underline text-[9px] font-bold">Quick View</span>
                        </div>
                      </button>
                    ))}
                  </div>
                </div>
              )}
              <div className="absolute right-2 top-1/2 -translate-y-1/2 flex items-center gap-1">
                 <kbd className="hidden md:inline-block text-[10px] bg-indigo-900/50 text-indigo-300 px-1.5 py-0.5 rounded border border-indigo-700">↵</kbd>
              </div>
            </div>
          </div>
        </div>
      </header>

      <main className="max-w-[1600px] mx-auto px-6 py-3 flex-1 w-full relative">
        {showStatsDashboard && (
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 mb-5 animate-in slide-in-from-top-4 duration-300">
            {/* Widget 1: Total Cached Records */}
            <div className="bg-white border border-slate-200/80 p-5 rounded-2xl shadow-sm flex items-center justify-between group hover:border-indigo-300 transition-all duration-300 relative overflow-hidden">
              <div className="absolute top-0 right-0 w-32 h-32 bg-indigo-50/30 rounded-full translate-x-10 -translate-y-10 group-hover:scale-110 transition-transform" />
              <div className="space-y-1 relative z-10">
                <span className="text-3xl font-black text-slate-900 leading-tight">
                  {statsSummary.total ? statsSummary.total.toLocaleString() : '0'}
                </span>
                <span className="text-xs text-emerald-600 font-semibold flex items-center gap-1">
                  <span className="relative flex h-2 w-2">
                    <span className="animate-ping absolute inline-flex h-full w-full rounded-full bg-emerald-400 opacity-75"></span>
                    <span className="relative inline-flex rounded-full h-2 w-2 bg-emerald-500"></span>
                  </span>
                  Index Data Active
                </span>
              </div>
              <div className="bg-indigo-50 p-3.5 rounded-xl text-indigo-600 relative z-10 group-hover:bg-indigo-600 group-hover:text-white transition-colors duration-300">
                <Users className="w-6 h-6" />
              </div>
            </div>

            {/* Widget 2: Subject Success Rate */}
            <div className="bg-white border border-slate-200/80 p-5 rounded-2xl shadow-sm flex items-center justify-between group hover:border-emerald-300 transition-all duration-300 relative overflow-hidden">
              <div className="absolute top-0 right-0 w-32 h-32 bg-emerald-50/30 rounded-full translate-x-10 -translate-y-10 group-hover:scale-110 transition-transform" />
              <div className="space-y-1 relative z-10">
                <span className="text-[11px] font-bold text-slate-400 uppercase tracking-widest block">Success Rate</span>
                <span className="text-3xl font-black text-slate-900 leading-tight">
                  {activeSuccessRate}%
                </span>
                <span className="text-xs text-slate-500 font-medium">
                  {rows.some(r => r.inputValue.trim() !== '') ? "Success rate of searched examiners" : "Average passing examiners"}
                </span>
              </div>
              <div className="bg-emerald-50 p-3.5 rounded-xl text-emerald-600 relative z-10 group-hover:bg-emerald-600 group-hover:text-white transition-colors duration-300">
                <TrendingUp className="w-6 h-6" />
              </div>
            </div>

            {/* Widget 3: Flagged Remarks */}
            <div 
              onClick={() => {
                if (activeWarningsCount > 0) {
                  setIsRemarksInspectorOpen(true);
                }
              }}
              className={`bg-white border border-slate-200/80 p-5 rounded-2xl shadow-sm flex items-center justify-between group hover:border-rose-300 transition-all duration-300 relative overflow-hidden ${activeWarningsCount > 0 ? 'cursor-pointer hover:shadow-md' : ''}`}
            >
              <div className="absolute top-0 right-0 w-32 h-32 bg-rose-50/30 rounded-full translate-x-10 -translate-y-10 group-hover:scale-110 transition-transform" />
              <div className="space-y-1 relative z-10">
                <span className="text-[11px] font-bold text-slate-400 uppercase tracking-widest block">Critical Warnings</span>
                <span className="text-3xl font-black text-rose-600 leading-tight">
                  {activeWarningsCount}
                </span>
                <span className="text-xs text-rose-500 font-bold flex items-center gap-1 hover:underline">
                  {activeWarningsCount > 0 ? '⚠️ Click to inspect remarks' : 'No warnings recorded'}
                </span>
              </div>
              <div className={`p-3.5 rounded-xl relative z-10 transition-colors duration-300 ${activeWarningsCount > 0 ? 'bg-rose-50 text-rose-600 group-hover:bg-rose-600 group-hover:text-white' : 'bg-slate-50 text-slate-400'}`}>
                <AlertTriangle className="w-6 h-6" />
              </div>
            </div>

            {/* Widget 4: Top Batches */}
            <div className="bg-white border border-slate-200/80 p-5 rounded-2xl shadow-sm flex flex-col justify-between group hover:border-indigo-300 transition-all duration-300 relative overflow-hidden">
              <div className="flex justify-between items-center mb-2">
                <span className="text-[11px] font-bold text-slate-400 uppercase tracking-widest block">Primary Batches</span>
                {activeBatches.length > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      setSelectedBatchForExplorer(activeBatches[0].name);
                      setBatchSearchQuery('');
                    }}
                    className="text-[9px] text-indigo-600 font-black bg-indigo-50 hover:bg-indigo-100 border border-indigo-200 px-2 py-0.5 rounded-full animate-pulse transition-all cursor-pointer active:scale-95 z-20 relative"
                    title="Click to explore the primary batch"
                  >
                    Click to Explore
                  </button>
                )}
              </div>
              <div className="flex flex-wrap gap-1.5 z-10 relative">
                {activeBatches.length > 0 ? (
                  activeBatches.map(b => (
                    <button 
                      key={b.name} 
                      type="button"
                      onClick={() => {
                        setSelectedBatchForExplorer(b.name);
                        setBatchSearchQuery('');
                      }}
                      className="inline-flex items-center gap-1 bg-slate-50 border border-slate-100 text-slate-700 text-xs font-bold px-2.5 py-1 rounded-lg hover:bg-indigo-50 hover:border-indigo-200 hover:text-indigo-700 active:scale-95 transition-all cursor-pointer"
                      title={`Explore HSC Batch ${b.name}`}
                    >
                      Batch {b.name} <span className="bg-slate-200 text-slate-600 px-1 py-0.2 rounded-md text-[9px] font-black transition-colors">{b.count}</span>
                    </button>
                  ))
                ) : (
                  <span className="text-xs text-slate-400">
                    {rows.some(r => r.inputValue.trim() !== '') ? "No batches for searched items" : "Sync database to load"}
                  </span>
                )}
              </div>
            </div>
          </div>
        )}

        <div className="flex flex-col md:flex-row items-start md:items-center justify-between mb-3 gap-4">
          <div className="flex items-center gap-3">
            <button 
              onClick={() => checkConnection(undefined, true)}
              disabled={isSyncing}
              className="flex items-center gap-2 bg-white border border-slate-200 shadow-sm text-indigo-600 px-3 py-1.5 rounded-xl text-sm font-semibold hover:bg-indigo-50 transition-all hover:shadow disabled:opacity-55 disabled:cursor-not-allowed cursor-pointer"
              title="Refresh local database"
            >
              <RefreshCw className={`w-4 h-4 ${isSyncing ? 'animate-spin' : ''}`} />
              {isSyncing ? 'Syncing...' : 'Sync'}
            </button>
            <button 
              onClick={() => setIsColModalOpen(true)}
              className="flex items-center gap-2 bg-white border border-slate-200 shadow-sm text-slate-600 px-3 py-1.5 rounded-xl text-sm font-semibold hover:bg-slate-50 hover:text-indigo-600 transition-all hover:shadow cursor-pointer"
            >
              <LayoutGrid className="w-4 h-4" />
              Columns
            </button>
            <button 
              onClick={() => setIsCopyModalOpen(true)}
              className="flex items-center gap-2 bg-white border border-slate-200 shadow-sm text-emerald-600 px-3 py-1.5 rounded-xl text-sm font-semibold hover:bg-emerald-50 hover:text-emerald-700 transition-all hover:shadow cursor-pointer"
              title="Copy passing T-Pins"
            >
              <Copy className="w-4 h-4" />
              Copy
            </button>
            <button 
              onClick={() => setShowStatsDashboard(!showStatsDashboard)}
              className={`flex items-center gap-2 bg-white border border-slate-200 shadow-sm px-3 py-1.5 rounded-xl text-sm font-semibold transition-all hover:shadow cursor-pointer ${showStatsDashboard ? 'text-indigo-600 border-indigo-200 bg-indigo-50/20' : 'text-slate-600 hover:text-indigo-600'}`}
              title="Show or hide stats summary dashboard"
            >
              <TrendingUp className="w-4 h-4" />
              {showStatsDashboard ? 'Hide Stats' : 'Show Stats'}
            </button>
            <button 
              onClick={exportToExcel}
              className="flex items-center gap-2 bg-white border border-slate-200 shadow-sm text-slate-600 px-3 py-1.5 rounded-xl text-sm font-semibold hover:bg-slate-50 hover:text-indigo-600 transition-all hover:shadow active:scale-95 cursor-pointer"
              title="Download results as Excel (.xlsx)"
            >
              <Download className="w-4 h-4" />
              Export Excel
            </button>
            <button 
              onClick={clearAll}
              className="flex items-center gap-2 bg-white border border-slate-200 shadow-sm text-rose-600 px-3 py-1.5 rounded-xl text-sm font-semibold hover:bg-rose-50 hover:text-rose-700 transition-all hover:shadow cursor-pointer"
            >
               Clear Rows
            </button>
          </div>

          <div className="flex items-center gap-3">
            <div className="px-3 py-1 bg-indigo-50 text-indigo-700 rounded-lg text-sm font-semibold border border-indigo-100 mr-2">
               {rows.length} Rows
            </div>
            <div className="flex items-center bg-white border border-indigo-200 rounded-xl overflow-hidden focus-within:ring-2 focus-within:ring-indigo-500 focus-within:border-indigo-300 transition-all shadow-sm h-[34px] w-36">
              <input 
                type="number"
                min="1"
                max="500"
                value={addRowCount}
                onChange={(e) => setAddRowCount(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    const cnt = parseInt(addRowCount, 10);
                    if (!isNaN(cnt) && cnt > 0) addRows(cnt);
                  }
                }}
                className="w-16 h-full px-2 text-sm text-center font-bold text-indigo-700 bg-indigo-50/50 focus:outline-none placeholder-indigo-300 border-none"
                placeholder="Qty"
                title="Number of rows to add"
              />
              <button 
                onClick={() => {
                  const cnt = parseInt(addRowCount, 10);
                  if (!isNaN(cnt) && cnt > 0) addRows(cnt);
                }}
                className="flex items-center justify-center flex-1 h-full px-2 text-sm font-semibold text-indigo-600 hover:bg-indigo-50 transition-colors border-l border-indigo-100"
                title="Add Rows"
              >
                <Plus className="w-4 h-4 mr-1" />
                Add
              </button>
            </div>
            <button 
              onClick={searchAll}
              className="flex items-center gap-2 bg-indigo-600 text-white px-4 py-1.5 rounded-xl text-sm font-semibold hover:bg-indigo-700 hover:shadow-md transition-all shadow-sm"
            >
              <RefreshCw className="w-4 h-4" />
              Search Pending
            </button>
          </div>
        </div>

        <div className="bg-white border border-slate-200 rounded-2xl shadow-sm overflow-hidden flex flex-col relative">
          <div className="overflow-auto max-h-[calc(100vh-280px)] min-h-[400px]">
            <table className="w-full text-left border-collapse whitespace-nowrap min-w-max">
              <thead className="sticky top-0 z-30">
                <tr className="bg-[#2462eb] border-b border-[#1d4ed8]">
                  <th className="px-4 py-1.5 text-center text-[12px] font-bold text-white tracking-wide w-[180px] min-w-[180px] sticky left-0 top-0 bg-[#2462eb] z-30 border-r border-[#437bf2]">
                    Entry<br/>T-Pin / Mobile
                  </th>
                  {visibleCols.sl && (
                    <th className="px-2 py-1.5 text-center text-[12px] font-bold text-white tracking-wide w-[60px] min-w-[60px] sticky left-[180px] top-0 bg-[#2462eb] z-30 border-r border-[#437bf2]">
                      SL
                    </th>
                  )}
                  
                  {ALL_COLS.map((col) => (col.key !== 'sl') && visibleCols[col.key] && (
                    <th key={col.key} className="px-4 py-1.5 text-center text-[12px] font-bold text-white tracking-wide min-w-[100px] whitespace-normal leading-tight align-middle border-r border-[#437bf2] sticky top-0 bg-[#2462eb] z-20">
                       {col.label}
                    </th>
                  ))}
                  
                  <th className="px-4 py-1.5 text-center text-[12px] font-bold text-white tracking-wide min-w-[100px] whitespace-normal leading-tight align-middle border-r border-[#437bf2] sticky top-0 bg-[#2462eb] z-20">
                     Action
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {rows.map((row, index) => {
                  const isEven = index % 2 === 0;
                  const isActive = row.id === activeRowId || (selectedExaminer && row.data && row.data.tpin === selectedExaminer.tpin);
                  
                  let rowBg = '';
                  let hoverBg = '';
                  
                  if (isActive) {
                    rowBg = 'bg-indigo-50/95 text-indigo-950 font-medium';
                    hoverBg = 'group-hover:bg-indigo-100/95';
                  } else if (row.status === 'found') {
                    rowBg = isEven ? 'bg-[#f4fbf7]' : 'bg-[#e7f7ed]';
                    hoverBg = isEven ? 'group-hover:bg-[#e7f7ed]' : 'group-hover:bg-[#dcfce7]';
                  } else if (row.status === 'error') {
                    rowBg = isEven ? 'bg-rose-50' : 'bg-rose-100/60';
                    hoverBg = isEven ? 'group-hover:bg-rose-100' : 'group-hover:bg-rose-200/60';
                  } else {
                    rowBg = isEven ? 'bg-white' : 'bg-[#f8fafc]';
                    hoverBg = isEven ? 'group-hover:bg-[#f1f5f9]' : 'group-hover:bg-[#e2e8f0]';
                  }

                  return (
                  <tr 
                    key={row.id} 
                    onClick={() => setActiveRowId(row.id)}
                    className={`group transition-colors border-b border-slate-200 cursor-pointer ${isActive ? 'shadow-sm' : ''} ${rowBg}`}
                  >
                    <td className={`px-3 py-1 sticky left-0 z-10 border-r border-slate-200 min-w-[200px] transition-colors ${rowBg} ${hoverBg} ${isActive ? 'border-l-4 border-l-indigo-600 pl-2' : 'pl-3'}`}>
                      <div className="relative flex items-center gap-2">
                        <div className="relative flex-1">
                          <input 
                             type="text"
                             value={row.inputValue}
                             onChange={(e) => handleRowInput(row.id, e.target.value)}
                             onKeyDown={(e) => handleRowKeyDown(e, row)}
                             onPaste={(e) => handlePaste(e, row.id)}
                             onFocus={() => setActiveRowId(row.id)}
                             onBlur={() => {
                               if (row.inputValue.trim() && row.status === 'idle') {
                                 executeSearch(row.id, row.inputValue);
                               }
                             }}
                             placeholder="TPIN or Mobile"
                             className={`w-full text-[13px] rounded px-3 py-1 pr-8 focus:outline-none transition-all font-medium border
                               ${row.status === 'idle' ? 'bg-white border-slate-300 text-slate-800 focus:border-indigo-400 focus:ring-1 focus:ring-indigo-400' : ''}
                               ${row.status === 'loading' ? 'bg-amber-50 border-amber-400 text-amber-900 animate-pulse' : ''}
                               ${row.status === 'found' ? 'bg-white border-[#22c55e] text-slate-800 shadow-[0_0_2px_rgba(34,197,94,0.3)] focus:border-[#22c55e] focus:ring-1 focus:ring-[#22c55e]' : ''}
                               ${row.status === 'not-found' ? 'bg-white border-rose-300 text-rose-800 transition-none' : ''}
                               ${isActive ? 'ring-2 ring-indigo-500/20 border-indigo-400 bg-white' : ''}
                             `}
                          />
                          <div className="absolute right-2 top-1/2 -translate-y-1/2 flex items-center gap-1">
                            {row.inputValue && row.status === 'idle' && (
                              <button
                                onMouseDown={(e) => e.preventDefault()}
                                onClick={() => executeSearch(row.id, row.inputValue)}
                                className="p-1 text-slate-400 hover:text-indigo-600 transition-colors"
                              >
                                <Search className="w-3.5 h-3.5" />
                              </button>
                            )}
                            {row.status === 'loading' && <RefreshCw className="w-3 h-3 text-indigo-500 animate-spin" />}
                            {row.status === 'not-found' && <XCircle className="w-3.5 h-3.5 text-rose-500" />}
                            {row.status === 'found' && <CheckCircle2 className="w-3.5 h-3.5 text-emerald-500" />}
                          </div>
                        </div>
                        {row.inputValue && (
                           <button 
                             onMouseDown={(e) => e.preventDefault()}
                             onClick={() => handleRowInput(row.id, '')}
                             className="p-1 text-slate-400 hover:text-rose-500 hover:bg-rose-50 rounded bg-white border border-slate-200"
                             title="Clear Row"
                           >
                             <X className="w-4 h-4" />
                           </button>
                        )}
                      </div>
                    </td>

                    {visibleCols.sl && (
                      <td className={`px-2 py-1 text-center text-[13px] font-medium text-slate-500 sticky left-[180px] z-10 border-r border-slate-200 transition-colors ${rowBg} ${hoverBg}`}>
                        {index + 1}
                      </td>
                    )}

                    {ALL_COLS.map((col) => {
                      if (col.key === 'sl' || col.key === 'entry' || col.key === 'action') return null;
                      if (!visibleCols[col.key]) return null;
                      
                      let cellContent: React.ReactNode = null;
                      
                      if (row.data) {
                        const val = row.data[col.key as keyof Examiner];
                        if (col.isScore) {
                           cellContent = getScoreDisplay(val as SubjectStats);
                        } else {
                           cellContent = (
                             <div className="flex items-center justify-center gap-1.5">
                               <span className={`text-[13px] whitespace-nowrap ${index % 2 === 0 ? 'text-slate-700' : 'text-slate-800'}`}>{val as any}</span>
                               {['mobile', 'alternate', 'nagad'].includes(col.key) && val && (
                                 <>
                                   <button 
                                     onClick={() => sendWhatsApp({ ...row.data, mobile: val } as Examiner, true)}
                                     className="p-0.5 text-emerald-600 hover:bg-emerald-100 rounded transition-colors"
                                     title="Notify via WhatsApp"
                                   >
                                     <MessageSquare className="w-3.5 h-3.5" />
                                   </button>
                                   <button 
                                     onClick={() => sendTelegram({ ...row.data, mobile: val } as Examiner, true)}
                                     className="p-0.5 text-sky-600 hover:bg-sky-100 rounded transition-colors"
                                     title="Notify via Telegram"
                                   >
                                     <Send className="w-3.5 h-3.5" />
                                   </button>
                                 </>
                               )}
                             </div>
                           );
                        }
                      } else if (row.status === 'loading') {
                          cellContent = <div className="h-4 w-12 bg-slate-100 rounded animate-pulse mx-auto" />;
                      }

                      return (
                        <td key={col.key} className="px-4 py-1 text-center align-middle border-r border-slate-200">
                          {cellContent}
                        </td>
                      );
                    })}

                    <td className="px-4 py-1 text-center align-middle border-r border-slate-200">
                       {row.data && (
                         <div className="flex items-center justify-center gap-2">
                           <button 
                             onClick={() => setSelectedExaminer(row.data)}
                             className="bg-indigo-50 text-indigo-600 p-1.5 rounded-md hover:bg-indigo-100 transition-colors border border-indigo-200/50"
                             title="View Full Profile"
                           >
                             <LayoutGrid className="w-4 h-4" />
                           </button>
                         </div>
                       )}
                    </td>
                  </tr>
                )})}
              </tbody>
            </table>
          </div>
          {rows.length === 0 && (
            <div className="flex-1 flex flex-col items-center justify-center p-12 text-slate-400">
              <FileSpreadsheet className="w-12 h-12 mb-4 opacity-20" />
              <p className="font-medium text-slate-500">No rows added yet</p>
              <button onClick={() => addRows(parseInt(addRowCount, 10) || 10)} className="mt-4 text-indigo-600 hover:underline text-sm font-medium">Add {parseInt(addRowCount, 10) || 10} rows to begin</button>
            </div>
          )}
        </div>
        
        <div className="mt-6 mb-4 text-center text-sm font-medium text-slate-500">
          Copyright © Exam Scripts Department. All rights reserved. 2026
        </div>
      </main>

      {isColModalOpen && (
        <div className="absolute inset-x-0 top-0 min-h-full bg-slate-900/40 backdrop-blur-sm z-50 flex justify-center items-start p-4 animate-in fade-in zoom-in duration-200 overflow-y-auto">
          <div className="bg-white rounded-lg shadow-2xl w-full max-w-4xl overflow-hidden border border-slate-200 mt-12 md:mt-24 mb-12">
            {/* Header */}
            <div className="bg-[#1a73e8] px-6 py-3 flex items-center justify-between text-white">
              <h3 className="text-lg font-bold">Column Settings</h3>
              <button 
                onClick={() => setIsColModalOpen(false)}
                className="hover:bg-white/20 p-1 rounded transition-colors"
              >
                <X className="w-6 h-6" />
              </button>
            </div>
            
            {/* Body */}
            <div className="p-8">
              <div className="grid grid-cols-4 gap-x-8 gap-y-4">
                {ALL_COLS.map(col => (
                  <label key={col.key} className="flex items-center gap-3 cursor-pointer group">
                    <div className="relative flex items-center">
                      <input 
                        type="checkbox" 
                        checked={visibleCols[col.key]} 
                        onChange={() => toggleCol(col.key)}
                        className="w-4 h-4 text-[#1a73e8] rounded border-slate-300 focus:ring-[#1a73e8] accent-[#1a73e8]"
                      />
                    </div>
                    <span className="text-[14px] text-slate-700 font-medium whitespace-nowrap group-hover:text-black">
                      {col.label}
                    </span>
                  </label>
                ))}
              </div>
            </div>
            
            {/* Footer */}
            <div className="px-6 py-4 bg-white border-t border-slate-100 flex justify-end gap-3">
              <button 
                onClick={() => setIsColModalOpen(false)}
                className="bg-[#5f6368] text-white px-6 py-2 rounded font-bold text-sm hover:bg-[#4d5156] transition-colors"
              >
                Close
              </button>
              <button 
                onClick={() => setIsColModalOpen(false)}
                className="bg-[#1a73e8] text-white px-6 py-2 rounded font-bold text-sm hover:bg-[#1557b0] transition-colors"
              >
                Apply & Save
              </button>
            </div>
          </div>
        </div>
      )}
      {isErrorModalOpen && (
        <div className="absolute inset-x-0 top-0 min-h-full bg-slate-900/60 backdrop-blur-md z-[60] flex justify-center items-start p-4 overflow-y-auto">
          <div className="bg-white rounded-2xl shadow-2xl w-full max-w-md overflow-hidden border border-slate-100 scale-in-center mt-12 md:mt-24 mb-12">
            <div className={`${connectionStatus === 'connected' ? 'bg-indigo-600' : 'bg-rose-600'} px-6 py-4 flex items-center gap-3 text-white`}>
              {connectionStatus === 'connected' ? <CheckCircle2 className="w-6 h-6 shrink-0" /> : <XCircle className="w-6 h-6 shrink-0" />}
              <div>
                <h3 className="font-bold text-lg leading-tight">
                  API Connection {connectionStatus === 'connected' ? 'Settings' : 'Failed'}
                </h3>
                <p className={`${connectionStatus === 'connected' ? 'text-indigo-100' : 'text-rose-100'} text-xs`}>
                  {connectionStatus === 'connected' ? 'Your app is live and linked' : 'Cannot reach Google Apps Script API'}
                </p>
              </div>
            </div>
            
            <div className="p-6 space-y-4">
              {connectionStatus !== 'connected' && (
                <div className="bg-rose-50 border border-rose-100 p-4 rounded-xl space-y-2">
                  <p className="text-sm font-bold text-rose-800">Potential Causes:</p>
                  <div className="text-[11px] text-rose-700 space-y-2">
                    <p>1. <span className="font-bold">Invalid URL</span>: The current URL below might be old or deleted.</p>
                    <p>2. <span className="font-bold">Not Deployed</span>: You must click <span className="bg-rose-200 px-1 rounded text-rose-900 border border-rose-300">Deploy &gt; New Deployment</span>.</p>
                    <p>3. <span className="font-bold">Access Denied</span>: Set "Who Has Access" to <span className="font-bold text-rose-900">Anyone</span>.</p>
                  </div>
                </div>
              )}

              {lastError && connectionStatus !== 'connected' && (
                <div className="bg-slate-900 p-3 rounded-lg text-[10px] font-mono text-rose-400 border border-slate-700 overflow-hidden">
                   <p className="text-slate-500 mb-1 font-sans">ERROR LOG:</p>
                   {lastError}
                </div>
              )}

              <div className="bg-indigo-50 border border-indigo-100 p-4 rounded-xl space-y-2">
                <p className="text-xs font-bold text-indigo-800 uppercase tracking-tighter">How to get your URL:</p>
                <ol className="text-[11px] text-indigo-700 list-decimal list-inside space-y-1">
                  <li>In Apps Script, click <span className="font-bold">Deploy</span> &gt; <span className="font-bold">New Deployment</span></li>
                  <li>Select type: <span className="font-bold">Web App</span></li>
                  <li>Execute as: <span className="font-bold">Me</span></li>
                  <li>Who has access: <span className="font-bold">Anyone</span></li>
                  <li>Copy the <span className="font-bold">Web App URL</span> and paste it below</li>
                </ol>
              </div>

              <div className="space-y-2">
                 <div className="flex justify-between items-center">
                   <p className="text-[13px] text-slate-600 font-medium leading-relaxed">
                     Web App URL:
                   </p>
                   <button 
                     onClick={resetToDefault}
                     className="text-[11px] text-indigo-600 hover:text-indigo-800 font-bold"
                   >
                     Reset to Default
                   </button>
                 </div>
                 <input 
                    type="text"
                    className="w-full bg-slate-50 border border-slate-300 p-3 rounded-xl text-[12px] break-all focus:ring-2 focus:ring-indigo-500 focus:outline-none font-mono text-indigo-700"
                    value={customUrl}
                    onChange={(e) => setCustomUrl(e.target.value)}
                    placeholder="https://script.google.com/macros/s/.../exec"
                 />
                 <p className="text-[10px] text-slate-400">
                    * Make sure you deployed as "Web App", Execute as "Me", and Access for "Anyone".
                 </p>
              </div>

              <div className="pt-2 flex flex-col gap-2">
                <button 
                  onClick={() => checkConnection(customUrl)}
                  className="w-full bg-indigo-600 text-white font-bold py-2.5 rounded-xl hover:bg-indigo-700 transition-colors shadow-md active:scale-[0.98] flex items-center justify-center gap-2"
                >
                  {connectionStatus === 'connecting' && <RefreshCw className="w-4 h-4 animate-spin" />}
                  Retry Connection
                </button>
                
                <div className="flex gap-2">
                  <button 
                    onClick={() => window.open(customUrl, '_blank')}
                    className="flex-1 bg-slate-100 text-slate-700 font-bold py-2 rounded-xl border border-slate-200 hover:bg-slate-200 text-xs text-center"
                  >
                    Test URL In Tab
                  </button>
                  <button 
                    onClick={() => setIsErrorModalOpen(false)}
                    className="flex-1 bg-slate-100 text-slate-700 font-bold py-2 rounded-xl border border-slate-200 hover:bg-slate-200 text-xs text-center"
                  >
                    Close (Offline)
                  </button>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {selectedExaminer && (
        <div className="absolute inset-x-0 top-0 min-h-full bg-slate-900/60 backdrop-blur-md z-[70] flex justify-center items-start p-4 overflow-y-auto animate-in fade-in duration-300">
          <div className="bg-white rounded-3xl shadow-2xl w-full max-w-4xl overflow-hidden border border-slate-100 scale-in-center mt-12 md:mt-24 mb-16">
             <div className="bg-indigo-700 px-8 py-6 text-white relative">
                <button 
                  onClick={() => setSelectedExaminer(null)}
                  className="absolute top-6 right-8 p-1.5 bg-white/10 rounded-full hover:bg-white/20 transition-colors"
                >
                  <X className="w-5 h-5" />
                </button>
                <div className="flex items-center gap-6">
                   <div className="w-20 h-20 bg-white/10 rounded-2xl flex items-center justify-center text-3xl font-bold border border-white/20">
                      {selectedExaminer.name.charAt(0)}
                   </div>
                   <div>
                      <h2 className="text-2xl font-bold">{selectedExaminer.name}</h2>
                      <div className="flex items-center gap-3 mt-1 text-indigo-100 text-sm">
                         <span className="bg-white/10 px-2 py-0.5 rounded border border-white/10">ID: {selectedExaminer.tpin}</span>
                         <span className="flex items-center gap-1"><RefreshCw className="w-3 h-3" /> {selectedExaminer.batch} Batch</span>
                         <span className={`px-2 py-0.5 rounded-full text-[10px] font-bold uppercase tracking-tighter ${String(selectedExaminer.rm || '').toLowerCase().includes('0') ? 'bg-emerald-500/20 text-emerald-300 border border-emerald-500/30' : 'bg-rose-500/20 text-rose-300 border border-rose-500/30'}`}>
                            RM: {selectedExaminer.rm}
                         </span>
                      </div>
                   </div>
                </div>
             </div>

             <div className="bg-slate-50">
               <div className="grid grid-cols-1 lg:grid-cols-3 gap-6 p-8">
                  {/* Left Column: Personal info */}
                  <div className="lg:col-span-1 space-y-6">
                    <section className="bg-white p-5 rounded-2xl shadow-sm border border-slate-100">
                      <h3 className="text-xs font-bold text-slate-400 uppercase tracking-widest mb-4">Personal Contact</h3>
                      <div className="space-y-4">
                        <div className="flex flex-col">
                           <span className="text-[10px] uppercase text-slate-400 font-bold">Mobile Number</span>
                           <div className="flex items-center gap-2">
                             <span className="text-sm font-semibold text-slate-700">{selectedExaminer.mobile}</span>
                           </div>
                        </div>
                        <div className="flex flex-col">
                           <span className="text-[10px] uppercase text-slate-400 font-bold">Nagad Number</span>
                           <div className="flex items-center gap-2">
                             <span className="text-sm font-semibold text-slate-700">{selectedExaminer.nagad}</span>
                           </div>
                        </div>
                        <div className="flex flex-col">
                           <span className="text-[10px] uppercase text-slate-400 font-bold">Email Address</span>
                           <span className="text-sm font-semibold text-indigo-600 truncate">{selectedExaminer.email || 'None'}</span>
                        </div>
                      </div>
                    </section>

                    <section className="bg-white p-5 rounded-2xl shadow-sm border border-slate-100">
                      <h3 className="text-xs font-bold text-slate-400 uppercase tracking-widest mb-4">Academic</h3>
                      <div className="space-y-4">
                         <div className="flex flex-col">
                           <span className="text-[10px] uppercase text-slate-400 font-bold">Institute</span>
                           <span className="text-sm font-semibold text-slate-700">{selectedExaminer.inst}</span>
                         </div>
                         <div className="flex flex-col">
                           <span className="text-[10px] uppercase text-slate-400 font-bold">Home District</span>
                           <span className="text-sm font-semibold text-slate-700">{selectedExaminer.homeDistrict || '—'}</span>
                         </div>
                      </div>
                    </section>
                  </div>

                  {/* Middle Column: Scores & Remarks */}
                  <div className="lg:col-span-2 space-y-6">
                    <section className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100">
                      <h3 className="text-xs font-bold text-slate-400 uppercase tracking-widest mb-4">Subject Assessments</h3>
                      <div className="grid grid-cols-2 sm:grid-cols-3 gap-3">
                        {ALL_COLS.filter(c => c.isScore).map(col => {
                           const stats = selectedExaminer[col.key as keyof Examiner] as SubjectStats;
                           return (
                             <div key={col.key} className={`p-4 rounded-xl border flex flex-col items-center justify-center gap-2 transition-all ${
                                stats.score !== '' ? (stats.allowed ? 'bg-emerald-50 border-emerald-100' : 'bg-rose-50 border-rose-100') : 'bg-slate-50 border-slate-200 opacity-60'
                             }`}>
                               <span className="text-[10px] font-bold text-slate-500 uppercase">{col.label}</span>
                               <span className={`text-xl font-black ${stats.score !== '' ? (stats.allowed ? 'text-emerald-700' : 'text-rose-700') : 'text-slate-300'}`}>
                                  {stats.score === '' ? '—' : stats.score}
                               </span>
                               {stats.score !== '' && (
                                 <span className={`text-[9px] font-bold px-1.5 py-0.5 rounded-full uppercase ${stats.allowed ? 'bg-emerald-500 text-white' : 'bg-rose-500 text-white'}`}>
                                    {stats.allowed ? 'Passed' : 'Failed'}
                                 </span>
                               )}
                             </div>
                           );
                        })}
                      </div>
                    </section>

                    {/* Remarks Card */}
                    <div className={`p-6 rounded-2xl border transition-all ${selectedExaminer.remark.show ? 'bg-rose-600 text-white border-rose-700 shadow-lg shadow-rose-200' : 'bg-white text-slate-500 border-slate-100'}`}>
                        <div className="flex items-center justify-between mb-4">
                           <h3 className={`text-xs font-bold uppercase tracking-widest ${selectedExaminer.remark.show ? 'text-rose-100' : 'text-slate-400'}`}>
                             Internal Remarks / Warning
                           </h3>
                           <div className={`px-2 py-1 rounded text-xs font-black ${selectedExaminer.remark.show ? 'bg-white text-rose-600' : 'bg-slate-100 text-slate-400'}`}>
                              Count: {selectedExaminer.remark.count}
                           </div>
                        </div>

                        {selectedExaminer.remark.show ? (
                          <div className="space-y-4">
                            <div className="bg-black/10 p-4 rounded-xl backdrop-blur-sm border border-white/5">
                               <p className="text-sm font-medium leading-relaxed whitespace-pre-line">
                                 {selectedExaminer.remark.body}
                               </p>
                            </div>
                            <div className="flex items-center gap-4 text-[11px] font-bold text-rose-100">
                               {selectedExaminer.remarkedBy && (
                                 <span className="flex items-center gap-1">
                                    <LayoutGrid className="w-3 h-3" /> User: {selectedExaminer.remarkedBy}
                                 </span>
                               )}
                            </div>
                          </div>
                        ) : (
                          <div className="flex flex-col items-center justify-center py-4 text-slate-300 italic">
                             <CheckCircle2 className="w-8 h-8 mb-2 opacity-20" />
                             <span className="text-sm">No critical remarks on record</span>
                          </div>
                        )}
                    </div>
                  </div>
               </div>
             </div>

             <div className="px-8 py-5 border-t border-slate-100 flex justify-between items-center bg-white">
                <div className="flex flex-wrap items-center gap-4 text-slate-400 text-xs font-medium">
                   <div className="flex items-center gap-2">
                     <LayoutGrid className="w-4 h-4" />
                     Campus: <span className="text-slate-700 font-bold">{selectedExaminer.campus || '—'}</span>
                   </div>
                   <div className="flex items-center gap-2 border-l border-slate-200 pl-4">
                     <RefreshCw className="w-3.5 h-3.5" />
                     Training Date: <span className="text-slate-700 font-bold">{selectedExaminer.trainingDate || '—'}</span>
                   </div>
                </div>
                 <div className="flex items-center gap-3">
                    <button 
                       onClick={() => sendWhatsApp(selectedExaminer!, false)}
                       className="flex items-center gap-2 bg-emerald-600 text-white font-bold px-5 py-2.5 rounded-xl hover:bg-emerald-700 transition-all shadow-md active:scale-95"
                    >
                       <MessageSquare className="w-4 h-4" />
                       WhatsApp
                    </button>
                    <button 
                       onClick={() => sendTelegram(selectedExaminer!, false)}
                       className="flex items-center gap-2 bg-sky-500 text-white font-bold px-5 py-2.5 rounded-xl hover:bg-sky-600 transition-all shadow-md active:scale-95"
                    >
                       <Send className="w-4 h-4" />
                       Telegram
                    </button>
                    <button 
                       onClick={() => setSelectedExaminer(null)}
                       className="bg-slate-100 text-slate-700 font-bold px-6 py-2.5 rounded-xl hover:bg-slate-200 transition-all border border-slate-200 active:scale-95"
                    >
                       Close Profile
                    </button>
                 </div>
             </div>
          </div>
        </div>
      )}

      {/* Shortcuts Guide Modal */}
      {isShortcutsModalOpen && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-md z-[80] flex justify-center items-center p-4 animate-in fade-in duration-200">
          <div className="bg-white rounded-3xl shadow-2xl w-full max-w-md overflow-hidden border border-slate-100 p-6 animate-in zoom-in-95 duration-200">
            <div className="flex justify-between items-center mb-4 pb-3 border-b border-slate-100">
              <div className="flex items-center gap-2">
                <Keyboard className="w-5 h-5 text-indigo-600" />
                <h3 className="text-lg font-black text-slate-800">Keyboard Shortcuts</h3>
              </div>
              <button 
                onClick={() => setIsShortcutsModalOpen(false)}
                className="text-slate-400 hover:text-slate-600 p-1 rounded-full hover:bg-slate-50 transition-colors"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            
            <div className="space-y-3.5">
              <div className="flex items-center justify-between">
                <span className="text-sm font-semibold text-slate-600">Quickly Add 100 Rows</span>
                <span className="flex items-center gap-1">
                  <kbd className="px-2 py-1 bg-slate-100 border border-slate-200 rounded text-xs font-bold text-slate-500">Alt</kbd>
                  <span className="text-slate-400 font-bold">+</span>
                  <kbd className="px-2 py-1 bg-slate-100 border border-slate-200 rounded text-xs font-bold text-slate-500">N</kbd>
                </span>
              </div>
              
              <div className="flex items-center justify-between">
                <span className="text-sm font-semibold text-slate-600">Execute Search All Rows</span>
                <span className="flex items-center gap-1">
                  <kbd className="px-2 py-1 bg-slate-100 border border-slate-200 rounded text-xs font-bold text-slate-500">Alt</kbd>
                  <span className="text-slate-400 font-bold">+</span>
                  <kbd className="px-2 py-1 bg-slate-100 border border-slate-200 rounded text-xs font-bold text-slate-500">S</kbd>
                </span>
              </div>

              <div className="flex items-center justify-between">
                <span className="text-sm font-semibold text-slate-600">Clear All Search Inputs</span>
                <span className="flex items-center gap-1">
                  <kbd className="px-2 py-1 bg-slate-100 border border-slate-200 rounded text-xs font-bold text-slate-500">Alt</kbd>
                  <span className="text-slate-400 font-bold">+</span>
                  <kbd className="px-2 py-1 bg-slate-100 border border-slate-200 rounded text-xs font-bold text-slate-500">C</kbd>
                </span>
              </div>

              <div className="flex items-center justify-between">
                <span className="text-sm font-semibold text-slate-600">Close Overlay / Cancel Search</span>
                <span className="flex items-center gap-1">
                  <kbd className="px-2.5 py-1 bg-slate-100 border border-slate-200 rounded text-xs font-bold text-slate-500">Esc</kbd>
                </span>
              </div>
            </div>

            <div className="mt-5 pt-4 border-t border-slate-100 bg-indigo-50/40 p-3.5 rounded-xl">
              <p className="text-[11px] text-indigo-700 leading-relaxed flex items-start gap-1.5 font-medium">
                <Info className="w-3.5 h-3.5 mt-0.5 shrink-0" />
                These hotkeys function globally unless you are actively typing inside a search text box, which prevents interruptions.
              </p>
            </div>
          </div>
        </div>
      )}

      {/* Flagged Warning Remarks Auditor Modal */}
      {isRemarksInspectorOpen && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-md z-[80] flex justify-center items-center p-4 animate-in fade-in duration-200">
          <div className="bg-white rounded-3xl shadow-2xl w-full max-w-2xl overflow-hidden border border-slate-100 flex flex-col max-h-[85vh] animate-in zoom-in-95 duration-200">
            <div className="bg-indigo-700 p-6 text-white flex justify-between items-center shrink-0">
              <div className="flex items-center gap-2.5">
                <AlertTriangle className="w-5 h-5 text-amber-300" />
                <div>
                  <h3 className="text-lg font-black leading-tight">Critical Warnings Audit</h3>
                  <p className="text-xs text-indigo-100">Reviewing warning comments from database</p>
                </div>
              </div>
              <button 
                onClick={() => setIsRemarksInspectorOpen(false)}
                className="text-indigo-200 hover:text-white p-1.5 rounded-full hover:bg-white/10 transition-colors"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="p-4 bg-slate-50 border-b border-slate-100 flex gap-3 shrink-0">
              <div className="relative flex-1">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input 
                  type="text"
                  placeholder="Filter warning comments by examiner or content..."
                  className="w-full bg-white border border-slate-200 rounded-xl pl-9 pr-4 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  value={remarksSearchQuery}
                  onChange={e => setRemarksSearchQuery(e.target.value)}
                />
              </div>
            </div>

            <div className="flex-1 overflow-y-auto p-6 divide-y divide-slate-100">
              {(() => {
                const query = remarksSearchQuery.toLowerCase().trim();
                const activeFoundSls = rows
                  .filter(r => r.status === 'found' && r.data)
                  .map(r => String(r.data!.sl).trim());
                const hasSearchedRows = rows.some(r => r.inputValue.trim() !== '');

                const matched = localData.filter(row => {
                  const name = String(row[1] || '').toLowerCase();
                  const tpin = String(row[3] || '').toLowerCase();
                  const remark = String(row[92] || '').toLowerCase();
                  const rmVal = String(row[7] || '');
                  const rmNum = parseInt(rmVal.match(/\d+/)?.[0] || '0', 10);
                  
                  const isFlagged = rmNum >= 4 || (remark.length > 0 && rmNum > 0);
                  if (!isFlagged) return false;

                  if (hasSearchedRows) {
                    const rowSl = String(row[0] || '').trim();
                    if (!activeFoundSls.includes(rowSl)) {
                      return false;
                    }
                  }
                  
                  return !query || name.includes(query) || tpin.includes(query) || remark.includes(query);
                });

                if (matched.length === 0) {
                  return (
                    <div className="text-center py-12">
                      <AlertTriangle className="w-8 h-8 text-slate-300 mx-auto mb-2" />
                      <p className="text-sm font-semibold text-slate-500">No warning records found matching criteria</p>
                    </div>
                  );
                }

                return matched.map((r, index) => {
                  const name = String(r[1] || '').trim();
                  const tpin = String(r[3] || '').trim();
                  const rm = String(r[7] || '').trim();
                  const body = String(r[92] || '').trim();
                  const remarkedBy = String(r[8] || '').trim();
                  const mobile = padMobile(r[9]);

                  return (
                    <div 
                      key={tpin + index} 
                      onClick={() => {
                        handleSelectGlobalSuggestion({ name, tpin, mobile, raw: r });
                        setIsRemarksInspectorOpen(false);
                      }}
                      className="py-4 first:pt-0 last:pb-0 cursor-pointer hover:bg-rose-50/30 px-3 -mx-3 rounded-xl transition-all flex flex-col gap-1"
                    >
                      <div className="flex justify-between items-start">
                        <div>
                          <span className="text-sm font-black text-slate-800">{name}</span>
                          <span className="ml-2 text-xs bg-slate-100 text-slate-600 px-1.5 py-0.5 rounded font-black font-mono">TPIN: {tpin}</span>
                        </div>
                        <span className="text-xs bg-rose-100 text-rose-800 px-2 py-0.5 rounded-full font-bold uppercase tracking-tight">
                          RM Level: {rm}
                        </span>
                      </div>
                      <p className="text-[13px] text-slate-600 leading-relaxed font-medium bg-rose-50/20 p-2.5 rounded-lg border border-rose-100/30">
                        {body || 'No warning explanation registered.'}
                      </p>
                      {remarkedBy && (
                        <div className="text-[10px] text-slate-400 font-bold flex items-center gap-1 mt-1">
                          <Users className="w-3 h-3" /> Flagged By: {remarkedBy}
                        </div>
                      )}
                    </div>
                  );
                });
              })()}
            </div>
            
            <div className="p-4 bg-slate-50 border-t border-slate-100 flex justify-end shrink-0">
              <button 
                onClick={() => setIsRemarksInspectorOpen(false)}
                className="bg-indigo-600 text-white font-bold px-5 py-2 rounded-xl text-xs hover:bg-indigo-700 transition-colors cursor-pointer"
              >
                Got it
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Interactive Batch Explorer Modal */}
      {selectedBatchForExplorer && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-md z-[80] flex justify-center items-center p-4 animate-in fade-in duration-200">
          <div className="bg-white rounded-3xl shadow-2xl w-full max-w-3xl overflow-hidden border border-slate-100 flex flex-col max-h-[85vh] animate-in zoom-in-95 duration-200">
            {/* Header */}
            <div className="bg-gradient-to-r from-indigo-700 to-indigo-800 p-6 text-white flex justify-between items-center shrink-0">
              <div className="flex items-center gap-3">
                <div className="bg-white/10 p-2.5 rounded-xl border border-white/10">
                  <BookOpen className="w-6 h-6 text-indigo-200" />
                </div>
                <div>
                  <h3 className="text-lg font-black leading-tight flex items-center gap-2">
                    Batch Explorer
                    <span className="bg-indigo-500/30 text-indigo-100 px-2.5 py-0.5 rounded-full border border-indigo-400/20 text-xs font-black">
                      HSC {selectedBatchForExplorer}
                    </span>
                  </h3>
                  <p className="text-xs text-indigo-200">Reviewing and searching examiners from this specific academic batch</p>
                </div>
              </div>
              <button 
                onClick={() => setSelectedBatchForExplorer(null)}
                className="text-indigo-200 hover:text-white p-1.5 rounded-full hover:bg-white/10 transition-colors"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            {/* Calculations & Batch Stats */}
            {(() => {
              const batchRows = localData.filter(row => String(row[6] || '').trim() === selectedBatchForExplorer);
              const totalCount = batchRows.length;
              
              let flaggedCount = 0;
              let totalScored = 0;
              let totalPassed = 0;
              
              const scoreCols = [61, 64, 67, 70, 73, 76, 79];
              const curThresholds = thresholds || THRESHOLDS;
              const thresholdVals = [
                curThresholds.english || THRESHOLDS.english,
                curThresholds.bangla || THRESHOLDS.bangla,
                curThresholds.physics || THRESHOLDS.physics,
                curThresholds.chemistry || THRESHOLDS.chemistry,
                curThresholds.math || THRESHOLDS.math,
                curThresholds.biology || THRESHOLDS.biology,
                curThresholds.ict || THRESHOLDS.ict
              ];

              for (let i = 0; i < totalCount; i++) {
                const row = batchRows[i];
                const rmVal = String(row[7] || '');
                const rmNum = parseInt(rmVal.match(/\d+/)?.[0] || '0', 10);
                const remarkRaw = String(row[92] || '').trim();
                if (rmNum >= 4 || (remarkRaw.length > 0 && rmNum > 0)) {
                  flaggedCount++;
                }

                for (let s = 0; s < scoreCols.length; s++) {
                  const scoreIdx = scoreCols[s];
                  const rawScore = String(row[scoreIdx] || '').trim();
                  if (rawScore !== '' && rawScore !== '—') {
                    totalScored++;
                    let scoreNum = 0;
                    if (rawScore.includes('/')) {
                      const parts = rawScore.split('/');
                      const achieved = parseFloat(parts[0]);
                      const outOf = parseFloat(parts[1]);
                      if (outOf > 0) {
                        scoreNum = Math.round((achieved / outOf) * 100);
                      }
                    } else {
                      scoreNum = parseFloat(rawScore);
                    }
                    if (scoreNum >= thresholdVals[s]) {
                      totalPassed++;
                    }
                  }
                }
              }

              const passRate = totalScored > 0 ? Math.round((totalPassed / totalScored) * 100) : 0;

              // Filtered list of examiners
              const query = batchSearchQuery.toLowerCase().trim();
              const filteredBatchRows = batchRows.filter(row => {
                const name = String(row[1] || '').toLowerCase();
                const tpin = String(row[3] || '').toLowerCase();
                const mobile = String(row[9] || '').replace(/\.0$/, '');
                const altMobile = String(row[10] || '').replace(/\.0$/, '');
                const inst = String(row[4] || '').toLowerCase();

                return !query || 
                  name.includes(query) || 
                  tpin.includes(query) || 
                  mobile.includes(query) || 
                  altMobile.includes(query) ||
                  inst.includes(query);
              });

              return (
                <>
                  {/* Batch Summary Badges */}
                  <div className="grid grid-cols-3 gap-4 p-5 bg-slate-50 border-b border-slate-100 shrink-0">
                    <div className="bg-white p-3.5 rounded-2xl border border-slate-200/60 shadow-sm">
                      <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest block font-sans">Total Examiners</span>
                      <span className="text-2xl font-black text-slate-900 leading-tight">
                        {totalCount.toLocaleString()}
                      </span>
                    </div>
                    <div className="bg-white p-3.5 rounded-2xl border border-slate-200/60 shadow-sm">
                      <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest block font-sans font-sans">Batch Pass Rate</span>
                      <span className="text-2xl font-black text-emerald-600 leading-tight">
                        {passRate}%
                      </span>
                    </div>
                    <div className="bg-white p-3.5 rounded-2xl border border-slate-200/60 shadow-sm">
                      <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest block font-sans">Flagged Warnings</span>
                      <span className={`text-2xl font-black leading-tight ${flaggedCount > 0 ? 'text-rose-600' : 'text-slate-400'}`}>
                        {flaggedCount}
                      </span>
                    </div>
                  </div>

                  {/* Search bar inside modal */}
                  <div className="p-4 border-b border-slate-100 flex gap-3 shrink-0 bg-white">
                    <div className="relative flex-1">
                      <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                      <input 
                        type="text"
                        placeholder={`Search within Batch ${selectedBatchForExplorer} (name, TPIN, mobile, or college)...`}
                        className="w-full bg-slate-50 border border-slate-200 rounded-xl pl-9 pr-4 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500 focus:bg-white transition-all"
                        value={batchSearchQuery}
                        onChange={e => setBatchSearchQuery(e.target.value)}
                      />
                    </div>
                  </div>

                  {/* List of examiners */}
                  <div className="flex-1 overflow-y-auto p-6 divide-y divide-slate-100">
                    {filteredBatchRows.length === 0 ? (
                      <div className="text-center py-12">
                        <Users className="w-8 h-8 text-slate-300 mx-auto mb-2" />
                        <p className="text-sm font-semibold text-slate-500">No batch records found matching your criteria</p>
                      </div>
                    ) : (
                      filteredBatchRows.map((r, index) => {
                        const name = String(r[1] || '').trim();
                        const tpin = String(r[3] || '').trim();
                        const inst = String(r[4] || '').trim();
                        const dept = String(r[5] || '').trim();
                        const mobile = padMobile(r[9]);

                        return (
                          <div 
                            key={tpin + index} 
                            onClick={() => {
                              handleSelectGlobalSuggestion({ name, tpin, mobile, raw: r });
                              setSelectedBatchForExplorer(null);
                            }}
                            className="py-3 hover:bg-indigo-50/40 px-3 -mx-3 rounded-xl transition-all cursor-pointer flex justify-between items-center group"
                          >
                            <div className="flex-1 min-w-0 pr-4">
                              <div className="flex items-center gap-2">
                                <span className="text-sm font-bold text-slate-800 truncate">{name}</span>
                                <span className="text-[10px] bg-indigo-50 text-indigo-600 px-1.5 py-0.5 rounded font-bold font-mono">TPIN: {tpin}</span>
                              </div>
                              <p className="text-[11px] text-slate-500 truncate mt-0.5 font-medium">
                                {dept} • {inst}
                              </p>
                            </div>
                            <div className="flex items-center gap-3 shrink-0">
                              <span className="text-xs text-slate-400 font-mono font-semibold hidden sm:inline">{mobile}</span>
                              <span className="text-[11px] text-indigo-600 font-bold group-hover:underline flex items-center gap-0.5 bg-indigo-50 px-2 py-1 rounded-lg">
                                View Profile
                                <Sparkles className="w-3.5 h-3.5 text-indigo-500" />
                              </span>
                            </div>
                          </div>
                        );
                      })
                    )}
                  </div>
                </>
              );
            })()}

            {/* Footer */}
            <div className="p-4 bg-slate-50 border-t border-slate-100 flex justify-end shrink-0">
              <button 
                onClick={() => setSelectedBatchForExplorer(null)}
                className="bg-indigo-600 hover:bg-indigo-700 text-white font-bold px-5 py-2 rounded-xl text-xs transition-colors cursor-pointer"
              >
                Close Explorer
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Copy Passing T-Pins Modal */}
      {isCopyModalOpen && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-md z-[80] flex justify-center items-center p-4 animate-in fade-in duration-200">
          <div className="bg-white rounded-3xl shadow-2xl w-full max-w-lg overflow-hidden border border-slate-100 flex flex-col max-h-[85vh] animate-in zoom-in-95 duration-200">
            {/* Header */}
            <div className="bg-emerald-600 p-5 text-white flex justify-between items-center shrink-0">
              <div className="flex items-center gap-2.5">
                <Copy className="w-5 h-5 text-emerald-200" />
                <h3 className="text-lg font-black leading-tight">Copy Passing T-Pins</h3>
              </div>
              <button 
                onClick={() => setIsCopyModalOpen(false)}
                className="text-emerald-200 hover:text-white p-1 rounded-full hover:bg-white/10 transition-colors"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="p-4 bg-emerald-50/60 border-b border-emerald-100/50 text-xs text-emerald-900 font-bold shrink-0">
              You can copy T-Pins only for subjects with Green (Passing) status.
            </div>

            <div className="flex-1 overflow-y-auto p-6 space-y-4">
              {/* Subject copy rows */}
              {(() => {
                const foundExaminers = rows.filter(r => r.status === 'found' && r.data).map(r => r.data!);
                if (foundExaminers.length === 0) {
                  return (
                    <div className="text-center py-8 text-slate-500 font-bold text-xs">
                      No examiner data searched in table. Please search or load data first to view and copy T-Pins.
                    </div>
                  );
                }

                const subList = [
                  { key: 'english', name: 'Eng' },
                  { key: 'bangla', name: 'Ban' },
                  { key: 'physics', name: 'Phy' },
                  { key: 'chemistry', name: 'Che' },
                  { key: 'math', name: 'Math' },
                  { key: 'biology', name: 'Bio' },
                  { key: 'ict', name: 'ICT' },
                ];

                const results = subList.map(sub => {
                  const passing = foundExaminers.filter(ex => {
                    const st = ex[sub.key as keyof Examiner] as SubjectStats;
                    return st && st.allowed;
                  });

                  if (passing.length === 0) return null;

                  const isChecked = exportSubjects[sub.key as keyof typeof exportSubjects];

                  return (
                    <div key={sub.key} className="flex items-center justify-between p-3 bg-slate-50 rounded-2xl border border-slate-200/80">
                      <label className="flex items-center gap-2.5 cursor-pointer flex-1">
                        <input 
                          type="checkbox"
                          checked={isChecked}
                          onChange={() => setExportSubjects(prev => ({ ...prev, [sub.key]: !prev[sub.key as keyof typeof exportSubjects] }))}
                          className="w-4 h-4 rounded text-emerald-600 border-slate-300 focus:ring-emerald-500"
                        />
                        <span className="font-bold text-slate-700 text-sm">| {sub.name} |</span>
                        <span className="bg-emerald-100 text-emerald-800 text-xs font-black px-2 py-0.5 rounded-full">{passing.length}</span>
                      </label>
                      <button
                        type="button"
                        onClick={() => {
                          const tpins = passing.map(ex => ex.tpin).filter(Boolean);
                          navigator.clipboard.writeText(tpins.join(', '));
                          alert(`Copied ${tpins.length} T-Pins for ${sub.name}!`);
                        }}
                        className="flex items-center gap-1.5 bg-emerald-600 hover:bg-emerald-700 text-white font-bold px-3.5 py-1.5 rounded-xl text-xs transition-colors cursor-pointer shadow-sm active:scale-95"
                      >
                        <Copy className="w-3.5 h-3.5" />
                        Copy T-pin
                      </button>
                    </div>
                  );
                });

                const hasPassing = results.some(r => r !== null);

                if (!hasPassing) {
                  return (
                    <div className="text-center py-6 text-slate-500 font-bold text-xs">
                      No Green (Passing) marks found in any subject for searched examiners.
                    </div>
                  );
                }

                return results;
              })()}

              {/* Organization filter card */}
              <div className="p-4 bg-slate-50 rounded-2xl border border-slate-200/80 space-y-2.5">
                <span className="text-xs font-bold text-slate-500 uppercase tracking-wider block">🏛️ Organization</span>
                <div className="flex flex-wrap gap-4 pt-1">
                  {(['UDVASH', 'UNMESH', 'ONLINE CARE'] as const).map(org => (
                    <label key={org} className="flex items-center gap-2 text-xs font-bold text-slate-700 cursor-pointer">
                      <input 
                        type="checkbox" 
                        checked={exportOrgs[org]} 
                        onChange={() => setExportOrgs(prev => ({ ...prev, [org]: !prev[org] }))}
                        className="w-4 h-4 rounded text-emerald-600 border-slate-300 focus:ring-emerald-500" 
                      />
                      {org}
                    </label>
                  ))}
                </div>
              </div>

              {/* Activity Priority card */}
              <div className="p-4 bg-slate-50 rounded-2xl border border-slate-200/80 space-y-2.5">
                <span className="text-xs font-bold text-slate-500 uppercase tracking-wider block">⭐ Activity Priority</span>
                <div className="pt-1">
                  <label className="flex items-center gap-2 text-xs font-bold text-slate-700 cursor-pointer">
                    <input 
                      type="checkbox" 
                      checked={exportActivity} 
                      onChange={() => setExportActivity(!exportActivity)}
                      className="w-4 h-4 rounded text-emerald-600 border-slate-300 focus:ring-emerald-500" 
                    />
                    Script Evaluation
                  </label>
                </div>
              </div>
            </div>

            {/* Footer */}
            <div className="p-4 bg-slate-50 border-t border-slate-100 flex justify-between items-center shrink-0">
              <button
                type="button"
                onClick={exportPassingToExcel}
                className="bg-blue-600 hover:bg-blue-700 text-white font-bold px-4 py-2 rounded-xl text-xs transition-colors shadow-sm cursor-pointer flex items-center gap-1.5"
                title="Export Excel in exact format: SL, Pin, Subject Name, Organization, Activity Priority"
              >
                <Download className="w-3.5 h-3.5" />
                Export Excel
              </button>
              <button
                type="button"
                onClick={() => setIsCopyModalOpen(false)}
                className="bg-slate-600 hover:bg-slate-700 text-white font-bold px-5 py-2 rounded-xl text-xs transition-colors cursor-pointer"
              >
                Close
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

