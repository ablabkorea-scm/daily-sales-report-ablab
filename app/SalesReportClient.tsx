"use client";

import { Fragment, useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import JSZip from "jszip";
import { DAILY_PROFIT_ORIGINAL_TEMPLATE_B64 } from "./dailyProfitOriginalTemplate";
import { createPortal } from "react-dom";

type Channel = string;
type Manager = string;
type ManagerConfig = {
  name: Manager;
  active: boolean;
  order: number;
  canTarget: boolean;
};
type StoreType = string;
type PeriodType = "current" | "prevMonth" | "prevYear";
type SalesView = "거래처별" | "브랜드별" | "담당자별" | "채널별";
type MonthStartTab = "챌린지 관리" | "신규 거래처 EST" | "거래처 리스트" | "기준정보" | "업로드 관리" | "영업일 설정" | "데이터 검증";
type DrillPeriod = "prevYear" | "prevMonth" | "current" | "currentFullMonth";
type SalesStatusSortKey =
  | "label"
  | "prevYearSales"
  | "prevYearRate"
  | "prevYearTimeGoneGap"
  | "prevMonthSales"
  | "prevMonthRate"
  | "prevMonthTimeGoneGap"
  | "currentSales"
  | "fullMonthSales"
  | "timeGone"
  | "timeGoneGap"
  | "est"
  | "estRate"
  | "brandProgressRate"
  | "profitAmount"
  | "profitRate"
  | "lastOrderDate";
type MainMenuLabel = "EST 입력" | "대시보드" | "매출현황" | "거래처별 상세" | "품목분석" | "월초관리";
type SortDirection = "asc" | "desc";
type InactiveOrderTab = "거래처별" | "품목별";

type BeforeInstallPromptEvent = Event & {
  prompt: () => Promise<void>;
  userChoice: Promise<{ outcome: "accepted" | "dismissed"; platform: string }>;
};

// ============================================================
// ECOUNT 자동 동기화 상태
// ============================================================

type EcountSyncState = {
  requestId?: string | null;
  reason?: "manual" | "scheduled" | string;
  requestedBy?: string | null;
  requestedAt?: string | null;
  status?: "IDLE" | "PENDING" | "CLAIMED" | "RUNNING" | "SUCCESS" | "FAILED" | string;
  claimedBy?: string | null;
  claimToken?: string | null;
  claimedAt?: string | null;
  leaseUntil?: string | null;
  startedAt?: string | null;
  completedAt?: string | null;
  heartbeatAt?: string | null;
  lastSuccessAt?: string | null;
  lastSuccessPc?: string | null;
  lastError?: string | null;
  message?: string | null;
};

const ECOUNT_SYNC_STATE_KEY = "ecount_sync_state_v1";
const PUSH_OPT_OUT_KEY = "ablab_push_opt_out_v1";

// 2026 Sales Challenge: 8~12월 신규 매장 50개 목표
const SALES_CHALLENGE_START = "2026-08-01";
const SALES_CHALLENGE_END = "2026-12-31";
const SALES_CHALLENGE_HISTORY_BASE_MONTH = "2026-12";
const SALES_CHALLENGE_TARGET = 50;
const SALES_CHALLENGE_EXCLUSIONS_KEY = "ablab_sales_challenge_exclusions_v1";
const SALES_CHALLENGE_MANUAL_KEY = "ablab_sales_challenge_manual_v1";

type SalesChallengeManualStore = {
  key: string;
  storeCode: string;
  storeName: string;
  addedAt: string;
};

type SalesChallengeExclusion = {
  key: string;
  storeCode: string;
  storeName: string;
  excludedAt: string;
};

type SalesChallengeDetailRow = {
  key: string;
  storeCode: string;
  storeName: string;
  manager: string;
  firstSaleDate: string;
  salesAmount: number;
  initialSalesAmount?: number;
  manual?: boolean;
};

function urlBase64ToUint8Array(value: string) {
  const padding = "=".repeat((4 - (value.length % 4)) % 4);
  const base64 = (value + padding).replace(/-/g, "+").replace(/_/g, "/");
  const raw = window.atob(base64);
  return Uint8Array.from(Array.from(raw).map((character) => character.charCodeAt(0)));
}

type StoreHistoryEntry = {
  id: string;
  createdAt: string;
  category: "일시중단" | "휴업" | "폐업확인중" | "재거래예정" | "담당자변경" | "기타";
  content: string;
  author?: string;
};

type Store = {
  code: string;
  name: string;
  channel: Channel;
  manager: Manager;
  storeType: StoreType;
  brand: string;
  status: "거래중" | "거래종료" | "기타";
  history?: StoreHistoryEntry[];
  memo?: string;
  comparisonResultOverride?: "기타";
  comparisonNote?: string;
  /** 최초 발주월이 확인되어 기준정보에서 저장된 월. 매출 데이터와 별도로 보존. */
  firstSaleMonth?: string;
};

type StoreCodeMapping = {
  id: string;
  oldCode: string;
  oldName: string;
  currentCode: string;
  currentName: string;
  memo?: string;
};

type SalesRecord = {
  id: string;
  period: PeriodType;
  refMonth: string;
  saleDate: string;
  storeCode: string;
  storeName: string;
  channel: Channel;
  manager: Manager;
  storeType: StoreType;
  brand: string;
  itemCode: string;
  itemName: string;
  quantity: number;
  saleUnitPrice: number;
  costUnitPrice: number;
  salesAmount: number;
  costAmount: number;
  profitAmount: number;
  profitRate: number;
  remark?: string;
};

type SalesUploadRequest = {
  period: PeriodType;
  refMonth: string;
  fileName: string;
  uploadedDates: string[];
  rows: SalesRecord[];
};

type SalesStorageActions = {
  replaceUpload: (request: SalesUploadRequest) => Promise<{ mode: "v3" | "legacy"; warnings?: string[] }>;
  deleteCurrentDate: (refMonth: string, saleDate: string) => Promise<{ mode: "v3" | "legacy" }>;
  refresh: () => Promise<void>;
  storageMode: "checking" | "v3" | "legacy";
};

type TargetRecord = {
  month: string;
  amount: number;
  storeType?: StoreType;
  storeCode?: string;
  storeName?: string;
};

type EstHeaderSummary = {
  manager: string;
  storeEst: number;
  nonStoreEst: number;
  targetTotal: number;
};

type EstRecord = {
  storeCode: string;
  storeName: string;
  month: string;
  amount: number;
};

type PendingNewStoreEst = {
  id: string;
  month: string;
  manager: string;
  storeType: StoreType;
  storeName: string;
  amount: number;
  createdAt: string;
};

type ItemCostHistory = {
  id: string;
  changedAt: string;
  effectiveDate: string;
  previousCost: number;
  newCost: number;
  memo?: string;
};

type ItemMasterRecord = {
  itemCode: string;
  itemName: string;
  category: string;
  supplier?: string;
  specification?: string;
  packQuantity?: string;
  stockUnit?: string;
  storageMethod?: string;
  source?: "initial" | "sales";
  firstSeenMonth?: string;
  active?: boolean;
  hiddenFromManagement?: boolean; // 화면상 삭제: 원본 매출/발주 데이터 보존
  memo?: string;
  memoHistory?: { memo: string; changedAt: string }[];
};

type ItemCostRecord = {
  itemCode: string;
  itemName: string;
  currentCost: number;
  nextCost?: number;
  effectiveDate?: string;
  memo?: string;
  history: ItemCostHistory[];
};

type TimeConfig = {
  month: string;
  holidays: string[];
  dayWeights?: Record<string, 0 | 0.5 | 1>;
};

type EstManagerUnlock = {
  month: string;
  until: string | null;
  manual: boolean;
};

type EstAccessConfig = {
  startDay: number;
  endDay: number;
  lockDay: number;
  lockHour: number;
  lockMinute: number;
  temporaryUnlockMonth: string | null;
  temporaryUnlockUntil: string | null;
  manualUnlock: boolean;
  managerUnlocks?: Record<string, EstManagerUnlock>;
  updatedAt?: string;
};

type ManagerAlias = {
  koreanName: string;
  initial: string;
  hiddenFromEstSettings?: boolean;
};

type ProfitAlertLocation = "dashboard" | "salesStatus" | "storeDetail" | "itemAnalysis";
type ProfitAlertOperator = "lt" | "lte" | "gt" | "gte" | "between";
type ProfitAlertTone = "red" | "amber" | "green";
type ProfitAlertRule = {
  id: string;
  name: string;
  enabled: boolean;
  operator: ProfitAlertOperator;
  threshold: number;
  thresholdMax?: number;
  locations: ProfitAlertLocation[];
  // 비어 있거나 없는 경우 전체 채널에 적용됩니다.
  channels?: string[];
  tone: ProfitAlertTone;
};

const PROFIT_ALERT_RULES_KEY = "ablab_profit_alert_rules_v1";
const PROFIT_ALERT_LOCATION_LABELS: Record<ProfitAlertLocation, string> = {
  dashboard: "대시보드",
  salesStatus: "매출현황",
  storeDetail: "거래처별 상세",
  itemAnalysis: "품목분석",
};
const DEFAULT_PROFIT_ALERT_RULES: ProfitAlertRule[] = [];
let runtimeProfitAlertRules: ProfitAlertRule[] = [];

function profitAlertMatches(rule: ProfitAlertRule, value: number) {
  if (!rule.enabled || !Number.isFinite(value)) return false;
  switch (rule.operator) {
    case "lt": return value < Number(rule.threshold || 0);
    case "lte": return value <= Number(rule.threshold || 0);
    case "gt": return value > Number(rule.threshold || 0);
    case "gte": return value >= Number(rule.threshold || 0);
    case "between": {
      const a = Number(rule.threshold || 0);
      const b = Number(rule.thresholdMax ?? rule.threshold ?? 0);
      return value >= Math.min(a, b) && value <= Math.max(a, b);
    }
    default: return false;
  }
}

function profitAlertChannelMatches(rule: ProfitAlertRule, channel?: string) {
  const channels = (rule.channels || []).map((value) => norm(value)).filter(Boolean);
  if (!channels.length) return true;
  const normalizedChannel = norm(channel);
  if (!normalizedChannel) return false;
  return channels.includes(normalizedChannel);
}

function matchedProfitAlert(location: ProfitAlertLocation, value: number, channel?: string) {
  return runtimeProfitAlertRules.find((rule) =>
    rule.locations.includes(location) &&
    profitAlertChannelMatches(rule, channel) &&
    profitAlertMatches(rule, value),
  );
}

function profitAlertClass(location: ProfitAlertLocation, value: number, channel?: string) {
  const rule = matchedProfitAlert(location, value, channel);
  if (!rule) return "";
  if (rule.tone === "amber") return "!bg-amber-50 !text-amber-800 ring-1 ring-inset ring-amber-300 font-black";
  if (rule.tone === "green") return "!bg-emerald-50 !text-emerald-800 ring-1 ring-inset ring-emerald-300 font-black";
  return "!bg-red-50 !text-red-700 ring-1 ring-inset ring-red-300 font-black";
}

function profitAlertPrefix(location: ProfitAlertLocation, value: number, channel?: string) {
  return matchedProfitAlert(location, value, channel) ? "⚠ " : "";
}

const EST_ACCESS_CONFIG_KEY = "ablab_est_access_config_v1";
const MANAGER_ALIAS_KEY = "ablab_manager_aliases_v1";
const DEFAULT_MANAGER_ALIASES: ManagerAlias[] = [
  { koreanName: "김세연", initial: "SY" },
  { koreanName: "김광태", initial: "KT" },
  { koreanName: "은수형", initial: "SH" },
  { koreanName: "최낙현", initial: "NH" },
];
const DEFAULT_EST_ACCESS_CONFIG: EstAccessConfig = {
  startDay: 1,
  endDay: 10,
  lockDay: 11,
  lockHour: 0,
  lockMinute: 0,
  temporaryUnlockMonth: null,
  temporaryUnlockUntil: null,
  manualUnlock: false,
  managerUnlocks: {},
};

const CHANNELS: Channel[] = ["매장", "비매장"];
const MANAGERS: Manager[] = ["SY", "KT", "SW", "NH", "Bomi", "BM", "bomi"];
const INITIAL_MANAGER_CONFIGS: ManagerConfig[] = [
  { name: "SY", active: true, order: 1, canTarget: true },
  { name: "KT", active: true, order: 2, canTarget: false },
  { name: "SH", active: true, order: 3, canTarget: false },
  { name: "NH", active: true, order: 4, canTarget: false },
  { name: "SCM", active: true, order: 5, canTarget: false },
];
const SALES_VIEWS: SalesView[] = ["거래처별", "브랜드별", "담당자별"];
const MONTH_TABS: MonthStartTab[] = [
  "신규 거래처 EST",
  "기준정보",
  "업로드 관리",
  "영업일 설정",
  "데이터 검증",
  "챌린지 관리",
];

const initialStores: Store[] = [
  {
    code: "385-81-04167",
    name: "주식회사 메이트레이더스",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "이마트 (수출)",
    status: "거래중",
  },
  {
    code: "1298688941-1",
    name: "(주)에스피씨 지에프에스_왓더버거",
    channel: "체인",
    manager: "KT",
    storeType: "비매장",
    brand: "SPC(왓더버거)",
    status: "거래중",
  },
  {
    code: "6018700459",
    name: "명랑시대외식청년창업협동조합",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "명랑시대",
    status: "거래중",
  },
  {
    code: "4678601074-3",
    name: "세이웰_왁버거(제때)",
    channel: "체인물류",
    manager: "SY",
    storeType: "비매장",
    brand: "세이웰",
    status: "거래중",
  },
  {
    code: "417-81-24010",
    name: "주식회사 해창수산",
    channel: "도매",
    manager: "KT",
    storeType: "비매장",
    brand: "주식회사 해창수산",
    status: "거래중",
  },
  {
    code: "237-88-02985",
    name: "주식회사 하라에프에스",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "주식회사 하라에프에스",
    status: "거래중",
  },
  {
    code: "1368702986",
    name: "주식회사 쓰담",
    channel: "제조",
    manager: "SY",
    storeType: "비매장",
    brand: "주식회사 쓰담",
    status: "거래중",
  },
  {
    code: "119-86-48020",
    name: "더한솔씨앤에스(주)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "더한솔씨앤에스(주)",
    status: "거래중",
  },
  {
    code: "999-1",
    name: "[온라인] 스마트스토어 고객",
    channel: "온라인",
    manager: "Bomi",
    storeType: "비매장",
    brand: "온라인",
    status: "거래중",
  },
  {
    code: "447-81-01963",
    name: "주식회사 메이코더스",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "이마트 (수출)",
    status: "거래중",
  },
  {
    code: "4678601074-2",
    name: "세이웰_번패티번(CJFW)",
    channel: "체인물류",
    manager: "SY",
    storeType: "비매장",
    brand: "세이웰",
    status: "거래중",
  },
  {
    code: "2598501011",
    name: "(주)푸드엔 물류센터",
    channel: "식자재마트",
    manager: "KT",
    storeType: "비매장",
    brand: "(주)푸드엔 물류센터",
    status: "거래중",
  },
  {
    code: "5038701038",
    name: "주식회사 조인앤조인",
    channel: "제조",
    manager: "SY",
    storeType: "비매장",
    brand: "주식회사 조인앤조인",
    status: "거래중",
  },
  {
    code: "268-88-02001",
    name: "세븐패티버거 을지로본점",
    channel: "체인",
    manager: "SW",
    storeType: "매장",
    brand: "세븐패티버거",
    status: "거래중",
  },
  {
    code: "8078802372",
    name: "주식회사 링커",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "주식회사 링커",
    status: "거래중",
  },
  {
    code: "4638501852",
    name: "온더보더여의도 IFC점 (SRW)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "온더보더",
    status: "거래중",
  },
  {
    code: "2028535854",
    name: "온더보더 광화문 D타워점 (SRW)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "온더보더",
    status: "거래중",
  },
  {
    code: "6765800749",
    name: "더블 식스 버거",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "더블 식스 버거",
    status: "거래중",
  },
  {
    code: "8262002067",
    name: "스니커스(snickers)홍대",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "스니커스(snickers)홍대",
    status: "거래중",
  },
  {
    code: "268-88-02002",
    name: "세븐패티버거 압구정로데오점",
    channel: "체인",
    manager: "SW",
    storeType: "매장",
    brand: "세븐패티버거",
    status: "거래중",
  },
  {
    code: "4678601074",
    name: "주식회사 세이웰",
    channel: "체인물류",
    manager: "SY",
    storeType: "비매장",
    brand: "세이웰",
    status: "거래중",
  },
  {
    code: "1208548703",
    name: "온더보더 코엑스 도심공항점 (JRW)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "온더보더",
    status: "거래중",
  },
  {
    code: "4206400773",
    name: "세븐패티버거 송리단길점",
    channel: "체인",
    manager: "SW",
    storeType: "매장",
    brand: "세븐패티버거",
    status: "거래중",
  },
  {
    code: "7518500503",
    name: "온더보더 스타필드하남점 (JRW)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "온더보더",
    status: "거래중",
  },
  {
    code: "2131641419",
    name: "세븐패티버거 청량리점",
    channel: "체인",
    manager: "SW",
    storeType: "매장",
    brand: "세븐패티버거",
    status: "거래중",
  },
  {
    code: "5392801821",
    name: "필앤필버거 김포점",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "필앤필버거 김포점",
    status: "거래중",
  },
  {
    code: "6038111772",
    name: "CJFW(주)부산센터",
    channel: "기업",
    manager: "KT",
    storeType: "비매장",
    brand: "CJFW",
    status: "거래중",
  },
  {
    code: "189-81-00700",
    name: "주식회사 굿프랜즈",
    channel: "제조",
    manager: "SY",
    storeType: "비매장",
    brand: "주식회사 굿프랜즈",
    status: "거래중",
  },
  {
    code: "1078540256",
    name: "온더보더 타임스퀘어점 (JRW)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "온더보더",
    status: "거래중",
  },
  {
    code: "2968500520",
    name: "온더보더 롯데몰김포공항점 (JRW)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "온더보더",
    status: "거래중",
  },
  {
    code: "6848502439",
    name: "후라이드참잘하는집",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "후라이드참잘하는집",
    status: "거래중",
  },
  {
    code: "2102974658",
    name: "벅벅버거",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "벅벅버거",
    status: "거래중",
  },
  {
    code: "2896500617",
    name: "매드버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "매드버거",
    status: "거래중",
  },
  {
    code: "3103801103",
    name: "필앤필버거(PHIL&FILL BURGER)",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "필앤필버거(PHIL&FILL BURGER)",
    status: "거래중",
  },
  {
    code: "1877200148",
    name: "버기즈 탄방점",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "버기즈 탄방점",
    status: "거래중",
  },
  {
    code: "3621002813",
    name: "크레이지버거(가람점)",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "크레이지버거",
    status: "거래중",
  },
  {
    code: "5332301911",
    name: "크레이지버거 밤리단길 일산 밤가시점",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "크레이지버거",
    status: "거래중",
  },
  {
    code: "6646700544",
    name: "버기즈 어은점",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "버기즈 어은점",
    status: "거래중",
  },
  {
    code: "3878102559",
    name: "(주)인맥에프엔씨",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "(주)인맥에프엔씨",
    status: "거래중",
  },
  {
    code: "3363101654",
    name: "디어버거 진주경상대점",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "디어버거",
    status: "거래중",
  },
  {
    code: "6838503624",
    name: "온더보더 하버마스타 (JRW)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "온더보더",
    status: "거래중",
  },
  {
    code: "3268501475",
    name: "온더보더 대전테크노중앙로점 (JRW)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "온더보더",
    status: "거래중",
  },
  {
    code: "4686400794",
    name: "버거바",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거바",
    status: "거래중",
  },
  {
    code: "3210404046",
    name: "크레이지버거 수원 인계점",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "크레이지버거",
    status: "거래중",
  },
  {
    code: "5244901144",
    name: "세븐패티버거 영등포점",
    channel: "체인",
    manager: "SW",
    storeType: "매장",
    brand: "세븐패티버거",
    status: "거래중",
  },
  {
    code: "6498802761",
    name: "주식회사 로이플렉스",
    channel: "체인",
    manager: "NH",
    storeType: "비매장",
    brand: "주식회사 로이플렉스",
    status: "거래중",
  },
  {
    code: "120-85-52717",
    name: "제스티살룬 네이버점",
    channel: "체인",
    manager: "SW",
    storeType: "매장",
    brand: "제스티살룬",
    status: "거래중",
  },
  {
    code: "2414100337",
    name: "킴스키친",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "킴스키친",
    status: "거래중",
  },
  {
    code: "1562901851",
    name: "디어버거_사천점",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "디어버거",
    status: "거래중",
  },
  {
    code: "7200601274",
    name: "오일리버거 교동본점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "오일리버거 교동본점",
    status: "거래중",
  },
  {
    code: "1835300669",
    name: "파이어벨 코엑스점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "파이어벨 코엑스점",
    status: "거래중",
  },
  {
    code: "3360103190",
    name: "디어버거 광양점",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "디어버거",
    status: "거래중",
  },
  {
    code: "999",
    name: "[온라인] (주)마켓보로",
    channel: "온라인",
    manager: "Bomi",
    storeType: "비매장",
    brand: "온라인",
    status: "거래중",
  },
  {
    code: "8654600647",
    name: "요리지존(파스타왕)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "요리지존(파스타왕)",
    status: "거래중",
  },
  {
    code: "5605100805",
    name: "디얼버거(DEAR BURGER) (디어버거 진주)",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "디어버거",
    status: "거래중",
  },
  {
    code: "6294001446",
    name: "트레인 버거(TRAIN BURGER)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "트레인 버거(TRAIN BURGER)",
    status: "거래중",
  },
  {
    code: "6713401621",
    name: "매드버거 (궁동점)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "매드버거 (궁동점)",
    status: "거래중",
  },
  {
    code: "5618101202",
    name: "주식회사 쉬즈베이글",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "주식회사 쉬즈베이글",
    status: "거래중",
  },
  {
    code: "1288639317",
    name: "㈜ 엔젤푸드",
    channel: "도매",
    manager: "NH",
    storeType: "비매장",
    brand: "㈜ 엔젤푸드",
    status: "거래중",
  },
  {
    code: "2201006816",
    name: "제레미버거_양재본점",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "제레미버거_양재본점",
    status: "거래중",
  },
  {
    code: "5523901096",
    name: "뉴욕버거 김해공항점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "뉴욕버거 김해공항점",
    status: "거래중",
  },
  {
    code: "1020288010",
    name: "행루즈버거",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "행루즈버거",
    status: "거래중",
  },
  {
    code: "6246100786",
    name: "1986 시부야버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "1986 시부야버거",
    status: "거래중",
  },
  {
    code: "4392901722",
    name: "버기즈 관평점",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "버기즈 관평점",
    status: "거래중",
  },
  {
    code: "4570603409",
    name: "버거고",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거고",
    status: "거래중",
  },
  {
    code: "4841502234",
    name: "버거비앤비(광교점)",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "버거비앤비(광교점)",
    status: "거래중",
  },
  {
    code: "2081721529",
    name: "버거타임",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거타임",
    status: "거래중",
  },
  {
    code: "6031594669",
    name: "홀리버거(HOLY BURGER)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "홀리버거(HOLY BURGER)",
    status: "거래중",
  },
  {
    code: "5500203302",
    name: "로우로우 버거샵(RAW RAW Burgershop)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "로우로우 버거샵(RAW RAW Burgershop)",
    status: "거래중",
  },
  {
    code: "6342801091",
    name: "피자팬팬",
    channel: "체인",
    manager: "NH",
    storeType: "매장",
    brand: "피자팬팬",
    status: "거래중",
  },
  {
    code: "1787200426",
    name: "버거비앤비(BURGER BNB)",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "버거비앤비(BURGER BNB)",
    status: "거래중",
  },
  {
    code: "6568102756",
    name: "(주)현대그린푸드",
    channel: "제조",
    manager: "SY",
    storeType: "비매장",
    brand: "(주)현대그린푸드",
    status: "거래중",
  },
  {
    code: "3558503317",
    name: "온더보더 마곡 코엑스점 (JRW)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "온더보더",
    status: "거래중",
  },
  {
    code: "2068694885",
    name: "버거비",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거비",
    status: "거래중",
  },
  {
    code: "2738502132",
    name: "온더보더 에버랜드점 (JRW)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "온더보더",
    status: "거래중",
  },
  {
    code: "6182492568",
    name: "벅벅버거(이태원점)",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "벅벅버거",
    status: "거래중",
  },
  {
    code: "7958801686",
    name: "(주)테이스테이 (Teistay)_홍대점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "(주)테이스테이 (Teistay)_홍대점",
    status: "거래중",
  },
  {
    code: "2880703192",
    name: "디어버거 도계점",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "디어버거",
    status: "거래중",
  },
  {
    code: "4938503263",
    name: "온더보더 롯데프리미엄아울렛 동부산점 (SRW)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "온더보더",
    status: "거래중",
  },
  {
    code: "8436400277",
    name: "제레미버거_군자점",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "제레미버거_군자점",
    status: "거래중",
  },
  {
    code: "5366600349",
    name: "제레미버거_선유도점",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "제레미버거_선유도점",
    status: "거래중",
  },
  {
    code: "2036403175",
    name: "백소정 서창점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래중",
  },
  {
    code: "5101766564",
    name: "버거쑈",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거쑈",
    status: "거래중",
  },
  {
    code: "6331202228",
    name: "백소정 인하대후문점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래중",
  },
  {
    code: "7283701350",
    name: "백소정 주안역점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래중",
  },
  {
    code: "8641702604",
    name: "신촌버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "신촌버거",
    status: "거래중",
  },
  {
    code: "3142783173",
    name: "폼프리츠 카이스트점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "폼프리츠 카이스트점",
    status: "거래중",
  },
  {
    code: "1858100902",
    name: "주식회사 스모크하우스512",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "주식회사 스모크하우스512",
    status: "거래중",
  },
  {
    code: "2363800785",
    name: "써니사이드 다이닝",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "써니사이드 다이닝",
    status: "거래중",
  },
  {
    code: "7488602763",
    name: "주식회사 제스티살룬",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "주식회사 제스티살룬",
    status: "거래중",
  },
  {
    code: "3951202156",
    name: "백소정 서울대입구역점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래중",
  },
  {
    code: "7958801002",
    name: "(주)테이스테이_마곡점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "(주)테이스테이_마곡점",
    status: "거래중",
  },
  {
    code: "5410200975",
    name: "소울버킷(SOUL BUCKET)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "소울버킷(SOUL BUCKET)",
    status: "거래중",
  },
  {
    code: "3601502660",
    name: "세븐패티버거 낙성대점",
    channel: "체인",
    manager: "SW",
    storeType: "매장",
    brand: "세븐패티버거",
    status: "거래중",
  },
  {
    code: "7333701314",
    name: "버거치즈스마일 원곡점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거치즈스마일 원곡점",
    status: "거래중",
  },
  {
    code: "6384700741",
    name: "보스턴 김포 장기점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "보스턴 김포 장기점",
    status: "거래중",
  },
  {
    code: "5182601650",
    name: "백소정 옥수점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래중",
  },
  {
    code: "2346900196",
    name: "버거401",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "버거401",
    status: "거래중",
  },
  {
    code: "999-2",
    name: "[온라인] 쿠팡 고객",
    channel: "온라인",
    manager: "bomi",
    storeType: "비매장",
    brand: "온라인",
    status: "거래중",
  },
  {
    code: "6990103779",
    name: "떰즈업 (THUMBS UP)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "떰즈업 (THUMBS UP)",
    status: "거래중",
  },
  {
    code: "6848500002",
    name: "후참잘 (케이닥)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "후라이드참잘하는집",
    status: "거래중",
  },
  {
    code: "2252901370",
    name: "백소정 과천점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래중",
  },
  {
    code: "8330202630",
    name: "백소정 구월로데오점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래중",
  },
  {
    code: "2050815666",
    name: "도그즈인번즈(Dogs Buns)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "도그즈인번즈(Dogs Buns)",
    status: "거래중",
  },
  {
    code: "4383401494",
    name: "벅벅버거 (신당점)",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "벅벅버거",
    status: "거래중",
  },
  {
    code: "1238573915",
    name: "온더보더 광명에이케이점 (JRW)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "온더보더",
    status: "거래중",
  },
  {
    code: "8061202753",
    name: "버거넛",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거넛",
    status: "거래중",
  },
  {
    code: "8344800609",
    name: "힘난다버거 성복점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "힘난다(매장)",
    status: "거래중",
  },
  {
    code: "1201210765",
    name: "버거스하이",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거스하이",
    status: "거래중",
  },
  {
    code: "2093743295",
    name: "힘난다버거_광교점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "힘난다(매장)",
    status: "거래중",
  },
  {
    code: "3523301567",
    name: "치코스",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "치코스",
    status: "거래중",
  },
  {
    code: "3520403342",
    name: "백소정 주안아인병원점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래중",
  },
  {
    code: "5571602276",
    name: "링키지 버거(LINKAGE BURGER)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "링키지 버거(LINKAGE BURGER)",
    status: "거래중",
  },
  {
    code: "6950503135",
    name: "니즈버거 여의도점",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "니즈버거 여의도점",
    status: "거래중",
  },
  {
    code: "7056100751",
    name: "바이트클럽(BITE CLUB)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "바이트클럽(BITE CLUB)",
    status: "거래중",
  },
  {
    code: "3266600698",
    name: "백소정 역삼GS점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래중",
  },
  {
    code: "2368701424",
    name: "엘더버거",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "엘더버거",
    status: "거래중",
  },
  {
    code: "8020203407",
    name: "몽키필리",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "몽키필리",
    status: "거래중",
  },
  {
    code: "8276100217",
    name: "버거그랩(Burger grab)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거그랩(Burger grab)",
    status: "거래중",
  },
  {
    code: "5024638621",
    name: "백소정 도곡점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래중",
  },
  {
    code: "1514200690",
    name: "포티데이즈",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "포티데이즈",
    status: "거래중",
  },
  {
    code: "5111066869",
    name: "스테이플버거 가산점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "스테이플버거 가산점",
    status: "거래중",
  },
  {
    code: "4350803456",
    name: "라카이(LAKAI)",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "라카이(LAKAI)",
    status: "거래중",
  },
  {
    code: "6475100586",
    name: "프레디버거 화곡역점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "프레디버거 화곡역점",
    status: "거래중",
  },
  {
    code: "1590502703",
    name: "백소정 방배역점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래중",
  },
  {
    code: "2114601043",
    name: "경성버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "경성버거",
    status: "거래중",
  },
  {
    code: "8297700325",
    name: "19버거테이블",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "19버거테이블",
    status: "거래중",
  },
  {
    code: "7401902132",
    name: "디어버거 창원대점",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "디어버거",
    status: "거래중",
  },
  {
    code: "1420673959",
    name: "온더고(ONTHEGO)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "온더고(ONTHEGO)",
    status: "거래중",
  },
  {
    code: "7861402598",
    name: "노컷서울 금호",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "노컷서울 금호",
    status: "거래중",
  },
  {
    code: "5766500734",
    name: "버거 다이브",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "버거 다이브",
    status: "거래중",
  },
  {
    code: "6294200529",
    name: "꿈버거 상점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "꿈버거 상점",
    status: "거래중",
  },
  {
    code: "6780102735",
    name: "다원푸드",
    channel: "도매",
    manager: "NH",
    storeType: "매장",
    brand: "다원푸드",
    status: "거래중",
  },
  {
    code: "6407800490",
    name: "니즈버거 을지로점",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "니즈버거 을지로점",
    status: "거래중",
  },
  {
    code: "7942200640",
    name: "든해버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "든해버거",
    status: "거래중",
  },
  {
    code: "5994400969",
    name: "백소정 동양미래대점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래중",
  },
  {
    code: "2445100878",
    name: "버문스버거 주안시민공원역점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버문스버거 주안시민공원역점",
    status: "거래중",
  },
  {
    code: "1980802072",
    name: "보스턴수제버거 부평점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "보스턴수제버거 부평점",
    status: "거래중",
  },
  {
    code: "7061902199",
    name: "엉클캐빈",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "엉클캐빈",
    status: "거래중",
  },
  {
    code: "1461802390",
    name: "마시안 300",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "마시안 300",
    status: "거래중",
  },
  {
    code: "6490202807",
    name: "힘난다버거_양평역점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "힘난다(매장)",
    status: "거래중",
  },
  {
    code: "4403601486",
    name: "세포버거",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "세포버거",
    status: "거래중",
  },
  {
    code: "2301402381",
    name: "레이지오프(Lazy off)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "레이지오프(Lazy off)",
    status: "거래중",
  },
  {
    code: "2631802171",
    name: "케일럽버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "케일럽버거",
    status: "거래중",
  },
  {
    code: "5405200337",
    name: "티제이 버거앤 파스타",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "티제이 버거앤 파스타",
    status: "거래중",
  },
  {
    code: "2260672904",
    name: "버거웍스",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거웍스",
    status: "거래중",
  },
  {
    code: "2161072511",
    name: "힘난다버거_상암점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "힘난다(매장)",
    status: "거래중",
  },
  {
    code: "5293200875",
    name: "타운앤컨트리스햄버거스",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "타운앤컨트리스햄버거스",
    status: "거래중",
  },
  {
    code: "8195900585",
    name: "솜다리(솜다리 버거)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "솜다리(솜다리 버거)",
    status: "거래중",
  },
  {
    code: "2437700477",
    name: "조지아미고(georgiamigo)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "조지아미고(georgiamigo)",
    status: "거래중",
  },
  {
    code: "2171726339",
    name: "노컷서울 마곡",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "노컷서울 마곡",
    status: "거래중",
  },
  {
    code: "7380203519",
    name: "조선버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "조선버거",
    status: "거래중",
  },
  {
    code: "6566400805",
    name: "오버드라이브",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "오버드라이브",
    status: "거래중",
  },
  {
    code: "3598502552",
    name: "레츠잇치킨",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "레츠잇치킨",
    status: "거래중",
  },
  {
    code: "7382901726",
    name: "브라더s",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "브라더s",
    status: "거래중",
  },
  {
    code: "8378101910",
    name: "주식회사 호맥",
    channel: "제조",
    manager: "KT",
    storeType: "비매장",
    brand: "주식회사 호맥",
    status: "거래중",
  },
  {
    code: "8106600761",
    name: "버거리 인천 루원시티점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거리 인천 루원시티점",
    status: "거래중",
  },
  {
    code: "4012471719",
    name: "미분당 영종도점",
    channel: "체인",
    manager: "NH",
    storeType: "매장",
    brand: "미분당 영종도점",
    status: "거래중",
  },
  {
    code: "1164401327",
    name: "노스트레스버거 한남점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "노스트레스버거 한남점",
    status: "거래중",
  },
  {
    code: "5492401932",
    name: "노스트레스버거 신흥",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "노스트레스버거 신흥",
    status: "거래중",
  },
  {
    code: "2890403971",
    name: "번앤샷 BURN&SHOT",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "번앤샷 BURN&SHOT",
    status: "거래중",
  },
  {
    code: "5058528664",
    name: "프라이도화",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "프라이도화",
    status: "거래중",
  },
  {
    code: "6221802287",
    name: "슬로우키친",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "슬로우키친",
    status: "거래중",
  },
  {
    code: "2780702750",
    name: "비스티버거 반포직영",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "비스티버거 반포직영",
    status: "거래중",
  },
  {
    code: "6975300402",
    name: "브로버거(방이점)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "브로버거(방이점)",
    status: "거래중",
  },
  {
    code: "8030101083",
    name: "더브라이언스",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "더브라이언스",
    status: "거래중",
  },
  {
    code: "4291301990",
    name: "진주 수제버거 LAKAI",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "진주 수제버거 LAKAI",
    status: "거래중",
  },
  {
    code: "3021192722",
    name: "성수망치버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "성수망치버거",
    status: "거래중",
  },
  {
    code: "3393801123",
    name: "곰버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "곰버거",
    status: "거래중",
  },
  {
    code: "1981901860",
    name: "미분당 송내점",
    channel: "체인",
    manager: "NH",
    storeType: "매장",
    brand: "미분당 송내점",
    status: "거래중",
  },
  {
    code: "5054800899",
    name: "푸라닭 옥수점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "푸라닭 옥수점",
    status: "거래중",
  },
  {
    code: "6154700689",
    name: "푸라닭 정릉1호점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "푸라닭 정릉1호점",
    status: "거래중",
  },
  {
    code: "4548502255",
    name: "콩킨누스",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "콩킨누스",
    status: "거래중",
  },
  {
    code: "6481302528",
    name: "우프스낵바",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "우프스낵바",
    status: "거래중",
  },
  {
    code: "3490203037",
    name: "오엑스 그릴 OXG 도곡점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "오엑스 그릴 OXG 도곡점",
    status: "거래중",
  },
  {
    code: "8973001225",
    name: "그랜드버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "그랜드버거",
    status: "거래중",
  },
  {
    code: "1772901519",
    name: "글래디버거(이천중리지구점)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "글래디버거(이천중리지구점)",
    status: "거래중",
  },
  {
    code: "5440403091",
    name: "버거스타디움(BURGERSTADIUM)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거스타디움(BURGERSTADIUM)",
    status: "거래중",
  },
  {
    code: "2742302025",
    name: "썬이스트 버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "썬이스트 버거",
    status: "거래중",
  },
  {
    code: "4691202331",
    name: "베어스타코 용인성복점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "베어스타코 용인성복점",
    status: "거래중",
  },
  {
    code: "3223601835",
    name: "패티스버거 사당점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "패티스버거 사당점",
    status: "거래중",
  },
  {
    code: "3015900861",
    name: "버거플리즈",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거플리즈",
    status: "거래중",
  },
  {
    code: "1435700112",
    name: "싼타클로스(산타버거)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "싼타클로스(산타버거)",
    status: "거래중",
  },
  {
    code: "361-85-02609",
    name: "제스티살룬 목동현대점",
    channel: "체인",
    manager: "SW",
    storeType: "매장",
    brand: "제스티살룬",
    status: "거래중",
  },
  {
    code: "5178802237",
    name: "(주)제이에스에프엔비",
    channel: "도매",
    manager: "NH",
    storeType: "비매장",
    brand: "미인계",
    status: "거래중",
  },
  {
    code: "7792801604",
    name: "푸라닭 묵동점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "푸라닭 묵동점",
    status: "거래중",
  },
  {
    code: "3325800908",
    name: "비기버디",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "비기버디",
    status: "거래중",
  },
  {
    code: "4505800507",
    name: "풀리너마이트_홍대본점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "풀리너마이트_홍대본점",
    status: "거래중",
  },
  {
    code: "2526700375",
    name: "니즈(NEEDS)",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "니즈버거 신촌점",
    status: "거래중",
  },
  {
    code: "4012354557",
    name: "레서",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "레서",
    status: "거래중",
  },
  {
    code: "7265000941",
    name: "백소정 약수역점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래중",
  },
  {
    code: "5080476676",
    name: "힘난다버거_안동옥동점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "힘난다(매장)",
    status: "거래중",
  },
  {
    code: "1213634427",
    name: "미국버거_봉덕점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "미국버거_봉덕점",
    status: "거래중",
  },
  {
    code: "4492002123",
    name: "프랭크버거 의정부금오신곡점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "프랭크버거 의정부금오신곡점",
    status: "거래중",
  },
  {
    code: "1487600307",
    name: "메이플 버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "메이플 버거",
    status: "거래중",
  },
  {
    code: "3698702738",
    name: "주식회사 유안아이앤씨",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "주식회사 유안아이앤씨",
    status: "거래중",
  },
  {
    code: "6848500000",
    name: "후참잘 (하이닥)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "후라이드참잘하는집",
    status: "거래중",
  },
  {
    code: "1390282890",
    name: "은진유통",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "은진유통",
    status: "거래중",
  },
  {
    code: "6845800003",
    name: "후참잘 (SFN)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "후라이드참잘하는집",
    status: "거래중",
  },
  {
    code: "6848500001",
    name: "후참잘 (도한센터)",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "후라이드참잘하는집",
    status: "거래중",
  },
  {
    code: "4442501667",
    name: "보스턴수제버거",
    channel: "체인",
    manager: "NH",
    storeType: "매장",
    brand: "보스턴수제버거",
    status: "거래중",
  },
  {
    code: "1138106497",
    name: "(주) 조흥",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "(주) 조흥",
    status: "거래중",
  },
  {
    code: "6921700277",
    name: "예스한샘유통",
    channel: "체인물류",
    manager: "SY",
    storeType: "비매장",
    brand: "예스한샘유통",
    status: "거래중",
  },
  {
    code: "7438100222",
    name: "(주)힘난다",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "힘난다(본사)",
    status: "거래중",
  },
  {
    code: "4678601074-1",
    name: "세이웰_375브런치(아워홈)",
    channel: "체인물류",
    manager: "SY",
    storeType: "비매장",
    brand: "세이웰",
    status: "거래중",
  },
  {
    code: "2103951708",
    name: "잭스패티",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "잭스패티",
    status: "거래중",
  },
  {
    code: "5210303451",
    name: "치벅",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "치벅",
    status: "거래중",
  },
  {
    code: "6595400751",
    name: "힘난다버거_인천마전점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "힘난다(매장)",
    status: "거래중",
  },
  {
    code: "2031312217",
    name: "미분당 배곧신도시점",
    channel: "체인",
    manager: "NH",
    storeType: "매장",
    brand: "미분당 배곧신도시점",
    status: "거래중",
  },
  {
    code: "522-11-02673",
    name: "메이상사",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "이마트 (수출)",
    status: "거래중",
  },
  {
    code: "5698603586",
    name: "주식회사 아란치니브라더스",
    channel: "제조",
    manager: "SY",
    storeType: "비매장",
    brand: "주식회사 아란치니브라더스",
    status: "거래중",
  },
  {
    code: "7398800843",
    name: "(주)한승인터내쇼날",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "(주)한승인터내쇼날",
    status: "거래중",
  },
  {
    code: "6038111645",
    name: "CJFW(주)안양센터",
    channel: "기업",
    manager: "SY",
    storeType: "비매장",
    brand: "CJFW",
    status: "거래중",
  },
  {
    code: "121-81-40026",
    name: "주식회사 한국도매물류",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "주식회사 한국도매물류",
    status: "거래중",
  },
  {
    code: "8031601675",
    name: "한소쿠리",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "한소쿠리",
    status: "거래중",
  },
  {
    code: "3878102500",
    name: "(주)인맥-올잇마켓",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "(주)인맥에프엔씨",
    status: "거래중",
  },
  {
    code: "7520203868",
    name: "이븐버거(EVEN BURGER)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "이븐버거",
    status: "거래중",
  },
  {
    code: "5621202038",
    name: "초가삼간 보스턴수제버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "초가삼간 보스턴수제버거",
    status: "거래중",
  },
  {
    code: "6138700700",
    name: "농업회사법인 우리쌀푸드(주)",
    channel: "제조",
    manager: "NH",
    storeType: "비매장",
    brand: "농업회사법인 우리쌀푸드(주)",
    status: "거래중",
  },
  {
    code: "4611602655",
    name: "치벅(CHEEBUCK) 강남구청점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "치벅(CHEEBUCK) 강남구청점",
    status: "거래중",
  },
  {
    code: "765-07-01968",
    name: "플레이벅",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "플레이벅",
    status: "거래중",
  },
  {
    code: "4108700697",
    name: "주식회사 월광식자재",
    channel: "식자재마트",
    manager: "KT",
    storeType: "비매장",
    brand: "주식회사 월광식자재",
    status: "거래중",
  },
  {
    code: "3082901715",
    name: "버거플리",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거플리",
    status: "거래중",
  },
  {
    code: "891881802091",
    name: "주식회사 에이비랩코리아",
    channel: "본사",
    manager: "Bomi",
    storeType: "비매장",
    brand: "주식회사 에이비랩코리아",
    status: "거래중",
  },
  {
    code: "124-86-61480",
    name: "가나식품주식회사",
    channel: "매입",
    manager: "Bomi",
    storeType: "비매장",
    brand: "가나식품주식회사",
    status: "거래중",
  },
  {
    code: "에이비랩",
    name: "직원구매",
    channel: "본사",
    manager: "Bomi",
    storeType: "비매장",
    brand: "직원구매",
    status: "거래중",
  },
  {
    code: "샘플",
    name: "에이비랩_샘플",
    channel: "본사",
    manager: "Bomi",
    storeType: "비매장",
    brand: "에이비랩_샘플",
    status: "거래중",
  },
  {
    code: "1078112091",
    name: "제니코식품 (주)",
    channel: "매입",
    manager: "Bomi",
    storeType: "비매장",
    brand: "제니코식품 (주)",
    status: "거래중",
  },
  {
    code: "7862702017",
    name: "비케이펍앤버거(BKPUP& Burger)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "비케이펍앤버거(BKPUP& Burger)",
    status: "거래종료",
  },
  {
    code: "3396400711",
    name: "세븐패티버거 가산점",
    channel: "체인",
    manager: "SW",
    storeType: "매장",
    brand: "세븐패티버거",
    status: "거래종료",
  },
  {
    code: "5500103678",
    name: "세븐패티버거 죽전점",
    channel: "체인",
    manager: "SW",
    storeType: "매장",
    brand: "세븐패티버거",
    status: "거래종료",
  },
  {
    code: "748-86-02700",
    name: "제스티살룬 파주운정점",
    channel: "체인",
    manager: "SW",
    storeType: "매장",
    brand: "제스티살룬",
    status: "거래종료",
  },
  {
    code: "3198701393",
    name: "주식회사 더백에프앤비",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "주식회사 더백에프앤비",
    status: "거래종료",
  },
  {
    code: "3198701302",
    name: "더백푸드트럭본점(해방촌점)",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "더백푸드트럭본점(해방촌점)",
    status: "거래종료",
  },
  {
    code: "6822401113",
    name: "제레미버거_도산점",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "제레미버거_도산점",
    status: "거래종료",
  },
  {
    code: "2688802994",
    name: "주식회사 오오티오",
    channel: "체인",
    manager: "SW",
    storeType: "매장",
    brand: "세븐패티버거",
    status: "거래종료",
  },
  {
    code: "2580403069",
    name: "버거타임",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거타임",
    status: "거래종료",
  },
  {
    code: "6840501122",
    name: "노컷서울 금호",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "노컷서울 금호",
    status: "거래종료",
  },
  {
    code: "8585900862",
    name: "도그즈인번즈(Dogs Buns)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "도그즈인번즈(Dogs Buns)",
    status: "거래종료",
  },
  {
    code: "2073161771",
    name: "패티패티",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "패티패티",
    status: "거래종료",
  },
  {
    code: "4368601065",
    name: "웰빙푸드시스템 주식회사",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "666버거",
    status: "거래종료",
  },
  {
    code: "5641902066",
    name: "에이스버거 동대문 본점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "에이스버거 동대문 본점",
    status: "거래종료",
  },
  {
    code: "6305200912",
    name: "브릿지헤드코리아",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "브릿지헤드코리아",
    status: "거래종료",
  },
  {
    code: "1238574777",
    name: "프레시원주식회사 남서울사업부",
    channel: "기업",
    manager: "SY",
    storeType: "비매장",
    brand: "CJFW",
    status: "거래종료",
  },
  {
    code: "3198722222",
    name: "주식회사 더백에프앤비(더현대서울점)",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "주식회사 더백에프앤비(더현대서울점)",
    status: "거래종료",
  },
  {
    code: "4308503068",
    name: "테이스티버거 대전둔산점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "테이스티버거 대전둔산점",
    status: "거래종료",
  },
  {
    code: "1298688941",
    name: "(주)에스피씨 지에프에스_피자와썹",
    channel: "체인",
    manager: "KT",
    storeType: "비매장",
    brand: "SPC(피자와썹)",
    status: "거래종료",
  },
  {
    code: "8700902429",
    name: "바운스무드 오창점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "바운스무드 오창점",
    status: "거래종료",
  },
  {
    code: "8631202611",
    name: "바운스무드 복대점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "바운스무드 복대점",
    status: "거래종료",
  },
  {
    code: "2178124157",
    name: "다인에프씨 주식회사",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "다인에프씨 주식회사",
    status: "거래종료",
  },
  {
    code: "5044114799",
    name: "유피버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "유피버거",
    status: "거래종료",
  },
  {
    code: "2378802985-1",
    name: "주식회사 하라에프에스 (버거옥)",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "주식회사 하라에프에스 (버거옥)",
    status: "거래종료",
  },
  {
    code: "1268639984",
    name: "농업회사법인 태성그린푸드 주식회사",
    channel: "체인물류",
    manager: "SY",
    storeType: "비매장",
    brand: "닭장수후라이드",
    status: "거래종료",
  },
  {
    code: "1508700999",
    name: "(주)비스티보이즈(비스티버거)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "(주)비스티보이즈(비스티버거)",
    status: "거래종료",
  },
  {
    code: "1750702484",
    name: "백소정 검단사거리역점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래종료",
  },
  {
    code: "6524301127",
    name: "홀리몰리버거_창원",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "홀리몰리버거_창원",
    status: "거래종료",
  },
  {
    code: "2178124157-1",
    name: "다인에프씨 주식회사 (다인식품)",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "다인에프씨 주식회사 (다인식품)",
    status: "거래종료",
  },
  {
    code: "7158502918",
    name: "주식회사 지원글로벌 백소정 계양구청점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래종료",
  },
  {
    code: "2011014519",
    name: "더백푸드트럭본점(해방촌점)",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "더백푸드트럭본점(해방촌점)",
    status: "거래종료",
  },
  {
    code: "1332002548",
    name: "포테이토헤드 버거샵",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "포테이토헤드 버거샵",
    status: "거래종료",
  },
  {
    code: "2211562422",
    name: "테이스티버거2018",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "테이스티버거2018",
    status: "거래종료",
  },
  {
    code: "7528802086",
    name: "에이에프컴퍼니",
    channel: "도매",
    manager: "NH",
    storeType: "비매장",
    brand: "에이에프컴퍼니",
    status: "거래종료",
  },
  {
    code: "2964601030",
    name: "프레클버거(Freckle Burger)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "프레클버거(Freckle Burger)",
    status: "거래종료",
  },
  {
    code: "2655501076",
    name: "파파로카",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "파파로카",
    status: "거래종료",
  },
  {
    code: "6473101215",
    name: "보스턴 영월",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "보스턴 영월",
    status: "거래종료",
  },
  {
    code: "7263401009",
    name: "니즈버거 청라점",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "니즈버거 청라점",
    status: "거래종료",
  },
  {
    code: "3437500356",
    name: "푸라닭 신내점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "푸라닭 신내점",
    status: "거래종료",
  },
  {
    code: "8484700668",
    name: "알지비버거(rgbburger)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "알지비버거(rgbburger)",
    status: "거래종료",
  },
  {
    code: "2703201593",
    name: "홀리몰리버거(HOLYMOLYBURGER)_진해점",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "홀리몰리버거(HOLYMOLYBURGER)_진해점",
    status: "거래종료",
  },
  {
    code: "3266200685",
    name: "19버거테이블(부산시청점)",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "19버거테이블_부산시청점",
    status: "거래종료",
  },
  {
    code: "2791900914",
    name: "분더버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "분더버거",
    status: "거래종료",
  },
  {
    code: "1853501369",
    name: "힘난다버거(코엑스점)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "힘난다버거(코엑스점)",
    status: "거래종료",
  },
  {
    code: "8681602633",
    name: "브로버거(광명점)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "브로버거(광명점)",
    status: "거래종료",
  },
  {
    code: "6644700696",
    name: "버거106(BURGER106)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거106",
    status: "거래종료",
  },
  {
    code: "7528601875",
    name: "(주)지인프라임",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "(주)지인프라임",
    status: "거래종료",
  },
  {
    code: "4268702967",
    name: "백소정 부천역점(㈜다원글로벌)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래종료",
  },
  {
    code: "1634701208",
    name: "버거치즈스마일",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거치즈스마일",
    status: "거래종료",
  },
  {
    code: "6121893990",
    name: "백소정 철산점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래종료",
  },
  {
    code: "8938502969",
    name: "힘난다버거 부천상동점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "힘난다(매장)",
    status: "거래종료",
  },
  {
    code: "1028508789",
    name: "백소정 주안역점(㈜다원글로벌)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래종료",
  },
  {
    code: "4581801538",
    name: "미분당 계양구청점",
    channel: "체인",
    manager: "NH",
    storeType: "매장",
    brand: "미분당 계양구청점",
    status: "거래종료",
  },
  {
    code: "7262501026",
    name: "미분당",
    channel: "체인",
    manager: "NH",
    storeType: "매장",
    brand: "미분당 청라점",
    status: "거래종료",
  },
  {
    code: "4728502796",
    name: "(주)지원글로벌 백소정역곡역점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래종료",
  },
  {
    code: "8068603205",
    name: "(주)양지바른",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "(주)양지바른",
    status: "거래종료",
  },
  {
    code: "8795500764",
    name: "디어버거 창원가로수길점 (본점)",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "디어버거",
    status: "거래종료",
  },
  {
    code: "3793001014",
    name: "에프터드링크버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "에프터드링크버거",
    status: "거래종료",
  },
  {
    code: "2118149636",
    name: "(주) 제때_서가앤쿡",
    channel: "도매",
    manager: "KT",
    storeType: "비매장",
    brand: "(주) 제때_서가앤쿡",
    status: "거래종료",
  },
  {
    code: "5061711435",
    name: "오대양푸드",
    channel: "도매",
    manager: "KT",
    storeType: "비매장",
    brand: "오대양푸드",
    status: "거래종료",
  },
  {
    code: "6623401501",
    name: "디어버거 갤러리아점",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "디어버거",
    status: "거래종료",
  },
  {
    code: "1160819585",
    name: "끄트머리피자 (디어버거 사천2호점)",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "디어버거",
    status: "거래종료",
  },
  {
    code: "1888100196",
    name: "주식회사 중앙에프엔에스",
    channel: "식자재마트",
    manager: "KT",
    storeType: "비매장",
    brand: "주식회사 중앙에프엔에스",
    status: "거래종료",
  },
  {
    code: "1088176929",
    name: "주식회사 제이알더블유",
    channel: "체인",
    manager: "SY",
    storeType: "비매장",
    brand: "온더보더",
    status: "거래종료",
  },
  {
    code: "2158679307",
    name: "유한회사 현아농산",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "유한회사 현아농산",
    status: "거래종료",
  },
  {
    code: "397-86-03531",
    name: "주식회사 성신",
    channel: "제조",
    manager: "SY",
    storeType: "비매장",
    brand: "주식회사 성신",
    status: "거래종료",
  },
  {
    code: "2757700606",
    name: "태광유통",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "태광유통",
    status: "거래종료",
  },
  {
    code: "1408170064",
    name: "주식회사 건우유통",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "주식회사 건우유통",
    status: "거래종료",
  },
  {
    code: "1068514847",
    name: "해태제과식품 (주) 서울지점",
    channel: "도매",
    manager: "SY",
    storeType: "비매장",
    brand: "해태제과식품 (주) 서울지점",
    status: "거래종료",
  },
  {
    code: "2030431454",
    name: "코코푸드",
    channel: "체인물류",
    manager: "SY",
    storeType: "비매장",
    brand: "코코푸드",
    status: "거래종료",
  },
  {
    code: "1598603109",
    name: "주식회사 사우스코어",
    channel: "제조",
    manager: "SY",
    storeType: "비매장",
    brand: "주식회사 사우스코어",
    status: "거래종료",
  },
  {
    code: "3198733333",
    name: "주식회사 더백에프앤비(작업장)",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "주식회사 더백에프앤비(작업장)",
    status: "거래종료",
  },
  {
    code: "3512602100",
    name: "코코벅",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "코코벅",
    status: "거래종료",
  },
  {
    code: "4263900390",
    name: "에이플렛(A_plat)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "에이플랫(A_PLAT) 버거",
    status: "거래종료",
  },
  {
    code: "5383201387",
    name: "캐비넷베이글",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "캐비넷 베이글",
    status: "거래종료",
  },
  {
    code: "7578802325",
    name: "주식회사 두잇(Doeat)",
    channel: "제조",
    manager: "NH",
    storeType: "비매장",
    brand: "주식회사 두잇(Doeat)",
    status: "거래종료",
  },
  {
    code: "8348502602",
    name: "주식회사 누땡",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "주식회사 누땡",
    status: "거래종료",
  },
  {
    code: "5053510081",
    name: "백소정 판교점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래종료",
  },
  {
    code: "2824101088",
    name: "만나푸드",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "만나푸드",
    status: "거래종료",
  },
  {
    code: "2136700797",
    name: "바운스무드 동남지구점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "바운스무드 동남지구점",
    status: "거래종료",
  },
  {
    code: "1683701669",
    name: "바운스무드 청주 본점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "바운스무드 청주 본점",
    status: "거래종료",
  },
  {
    code: "7886400795",
    name: "아지트카페앤펍(CAFE&PUB)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "아지트카페앤펍(CAFE&PUB)",
    status: "거래종료",
  },
  {
    code: "2653300814",
    name: "스매쉬드 매스",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "스매쉬드 매스",
    status: "거래종료",
  },
  {
    code: "1318802877",
    name: "주식회사 포코너스",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "주식회사 포코너스",
    status: "거래종료",
  },
  {
    code: "8150402427",
    name: "원더샐러드(힘난다버거 코엑스점)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "원더샐러드(힘난다버거 코엑스점)",
    status: "거래종료",
  },
  {
    code: "4652201891",
    name: "아미르 케밥(AMLR KEBAB)",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "아미르 케밥(AMLR KEBAB)",
    status: "거래종료",
  },
  {
    code: "0014",
    name: "브루클린버거더조인트 청계천점",
    channel: "체인",
    manager: "NH",
    storeType: "비매장",
    brand: "브루클린",
    status: "거래종료",
  },
  {
    code: "0018",
    name: "브루클린더버거조인트 판교점",
    channel: "체인",
    manager: "NH",
    storeType: "비매장",
    brand: "브루클린",
    status: "거래종료",
  },
  {
    code: "0022",
    name: "브루클린더버거조인트 올림픽공원점",
    channel: "체인",
    manager: "NH",
    storeType: "비매장",
    brand: "브루클린",
    status: "거래종료",
  },
  {
    code: "0010",
    name: "브루클린더버거조인트 여의도점",
    channel: "체인",
    manager: "NH",
    storeType: "비매장",
    brand: "브루클린",
    status: "거래종료",
  },
  {
    code: "0013",
    name: "브루클린더버거조인트 분당정자점",
    channel: "체인",
    manager: "NH",
    storeType: "비매장",
    brand: "브루클린",
    status: "거래종료",
  },
  {
    code: "0016",
    name: "브루클린더버거조인트 목동점",
    channel: "체인",
    manager: "NH",
    storeType: "비매장",
    brand: "브루클린",
    status: "거래종료",
  },
  {
    code: "0011",
    name: "브루클린더버거조인트 롯데월드몰점",
    channel: "체인",
    manager: "NH",
    storeType: "비매장",
    brand: "브루클린",
    status: "거래종료",
  },
  {
    code: "0009",
    name: "브루클린더버거조인트 동부이촌점",
    channel: "체인",
    manager: "NH",
    storeType: "비매장",
    brand: "브루클린",
    status: "거래종료",
  },
  {
    code: "0023",
    name: "브루클린 더 버거 조인트 역삼점",
    channel: "체인",
    manager: "NH",
    storeType: "비매장",
    brand: "브루클린",
    status: "거래종료",
  },
  {
    code: "5868503003",
    name: "(주)임어전씨 수제버거 전곡역지점",
    channel: "체인",
    manager: "NH",
    storeType: "매장",
    brand: "(주)임어전씨 수제버거 전곡역지점",
    status: "거래종료",
  },
  {
    code: "0003",
    name: "(주)에스씨비에이치 서래마을점",
    channel: "체인",
    manager: "NH",
    storeType: "비매장",
    brand: "브루클린",
    status: "거래종료",
  },
  {
    code: "0004",
    name: "(주)에스씨비에이치 삼성점",
    channel: "체인",
    manager: "NH",
    storeType: "비매장",
    brand: "브루클린",
    status: "거래종료",
  },
  {
    code: "0008",
    name: "(주)에스씨비에이치 광화문 디타워점",
    channel: "체인",
    manager: "NH",
    storeType: "비매장",
    brand: "브루클린",
    status: "거래종료",
  },
  {
    code: "0002",
    name: "(주)에스씨비에이치 가로수길점",
    channel: "체인",
    manager: "NH",
    storeType: "비매장",
    brand: "브루클린",
    status: "거래종료",
  },
  {
    code: "3134500718",
    name: "페어쉬림프세라믹",
    channel: "도매",
    manager: "NH",
    storeType: "비매장",
    brand: "페어쉬림프세라믹",
    status: "거래종료",
  },
  {
    code: "5900503179",
    name: "힘난다버거 송도점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "힘난다(매장)",
    status: "거래종료",
  },
  {
    code: "3061451272",
    name: "피자탑 포항남구점(블럭키친 포항남구점)",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "블럭키친",
    status: "거래종료",
  },
  {
    code: "1691901106",
    name: "미스터키친 (블럭키친 경남고성점)",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "블럭키친",
    status: "거래종료",
  },
  {
    code: "6108702830",
    name: "주식회사 이음에프엔아이",
    channel: "도매",
    manager: "KT",
    storeType: "비매장",
    brand: "주식회사 이음에프엔아이",
    status: "거래종료",
  },
  {
    code: "1063301362",
    name: "제일유통",
    channel: "도매",
    manager: "KT",
    storeType: "비매장",
    brand: "제일유통",
    status: "거래종료",
  },
  {
    code: "3948702433",
    name: "이음푸드",
    channel: "도매",
    manager: "KT",
    storeType: "비매장",
    brand: "이음푸드",
    status: "거래종료",
  },
  {
    code: "3128125280",
    name: "(주)동원홈푸드",
    channel: "도매",
    manager: "KT",
    storeType: "비매장",
    brand: "(주)동원홈푸드",
    status: "거래종료",
  },
  {
    code: "4555101045",
    name: "선산맛닭",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "선산맛닭",
    status: "거래종료",
  },
  {
    code: "3918502857",
    name: "프레시원주식회사 부산사업부",
    channel: "기업",
    manager: "KT",
    storeType: "비매장",
    brand: "CJFW",
    status: "거래종료",
  },
  {
    code: "7291502248",
    name: "조선버거",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "조선버거",
    status: "거래종료",
  },
  {
    code: "4821501961",
    name: "행루즈버거",
    channel: "권역배송",
    manager: "SW",
    storeType: "매장",
    brand: "행루즈버거",
    status: "거래종료",
  },
  {
    code: "7320402743",
    name: "테이스티버거 대전둔산점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "테이스티버거 대전둔산점",
    status: "거래종료",
  },
  {
    code: "5935700879",
    name: "버거플리",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거플리",
    status: "거래종료",
  },
  {
    code: "5221202516",
    name: "백소정 서창점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래종료",
  },
  {
    code: "1051996953",
    name: "버거넛",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거넛",
    status: "거래종료",
  },
  {
    code: "4663501287",
    name: "백소정 도곡점",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "백소정",
    status: "거래종료",
  },
  {
    code: "6371902253",
    name: "오버드라이브",
    channel: "권역배송",
    manager: "KT",
    storeType: "매장",
    brand: "오버드라이브",
    status: "거래종료",
  },
  {
    code: "1772601916",
    name: "버거바",
    channel: "권역배송",
    manager: "NH",
    storeType: "매장",
    brand: "버거바",
    status: "거래종료",
  },
];

// 공유 저장소를 불러오기 전에는 빈 값으로 시작합니다.
// 예시 데이터가 D1의 실제 데이터를 덮어쓰는 사고를 막기 위해
// 운영 데이터의 초기값에는 샘플 거래처/금액을 절대 넣지 않습니다.
const initialTargets: TargetRecord[] = [];

const initialEsts: EstRecord[] = [];

const initialItemCosts: ItemCostRecord[] = [];

const initialSales: SalesRecord[] = [];

const initialTimeConfigs: TimeConfig[] = [{ month: thisMonth(), holidays: [] }];

function today() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

function todayInSeoul() {
  const parts = new Intl.DateTimeFormat("en-US", {
    timeZone: "Asia/Seoul",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).formatToParts(new Date());
  const value = (type: "year" | "month" | "day") => parts.find((part) => part.type === type)?.value || "";
  return `${value("year")}-${value("month")}-${value("day")}`;
}

function thisMonth() {
  return today().slice(0, 7);
}

function monthStart(month: string) {
  return `${month}-01`;
}

function monthEnd(month: string) {
  const [y, m] = month.split("-").map(Number);
  return `${month}-${String(new Date(y, m, 0).getDate()).padStart(2, "0")}`;
}

function parseYmd(date: string) {
  const [y, m, d] = date.split("-").map(Number);
  return { y, m, d };
}

function addDays(date: string, days: number) {
  const { y, m, d } = parseYmd(date);
  const next = new Date(y, m - 1, d + days);
  return `${next.getFullYear()}-${String(next.getMonth() + 1).padStart(2, "0")}-${String(next.getDate()).padStart(2, "0")}`;
}

function previousMonth(month: string) {
  const [y, m] = month.split("-").map(Number);
  const d = new Date(y, m - 2, 1);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
}

function addMonths(month: string, diff: number) {
  const [y, m] = month.split("-").map(Number);
  const d = new Date(y, m - 1 + diff, 1);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
}

function threeMonthStart(month: string) {
  return monthStart(addMonths(month, -2));
}

function sortArrow(active: boolean, direction: SortDirection) {
  if (!active) return "↕";
  return direction === "asc" ? "↑" : "↓";
}

function previousYearMonth(month: string) {
  const [y, m] = month.split("-").map(Number);
  return `${y - 1}-${String(m).padStart(2, "0")}`;
}

function sameDayPrevMonth(date: string) {
  const [y, m, day] = date.split("-").map(Number);
  const d = new Date(y, m - 2, 1);
  const last = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(Math.min(day, last)).padStart(2, "0")}`;
}

function sameDayPrevYear(date: string) {
  const [y, m, day] = date.split("-").map(Number);
  const last = new Date(y - 1, m, 0).getDate();
  return `${y - 1}-${String(m).padStart(2, "0")}-${String(Math.min(day, last)).padStart(2, "0")}`;
}

function inRange(date: string, start: string, end: string) {
  return date >= start && date <= end;
}

function daysBetween(fromDate: string, toDate: string) {
  if (!fromDate || fromDate === "-") return 9999;
  const from = new Date(`${fromDate}T00:00:00`);
  const to = new Date(`${toDate}T00:00:00`);
  const diff = Math.floor(
    (to.getTime() - from.getTime()) / (1000 * 60 * 60 * 24),
  );
  return Number.isFinite(diff) ? diff : 9999;
}

function won(n: number) {
  return Math.round(n || 0).toLocaleString("ko-KR");
}

function pct(n: number) {
  return Number.isFinite(n) ? `${n.toFixed(1)}%` : "-";
}

function num(v: unknown) {
  if (typeof v === "number") return Number.isFinite(v) ? v : 0;

  const text = String(v ?? "").trim();
  if (!text) return 0;

  const isParenthesesNegative = /^\(.*\)$/.test(text);
  const cleaned = text
    .replace(/\u2212/g, "-")
    .replace(/,/g, "")
    .replace(/%/g, "")
    .replace(/원/g, "")
    .replace(/\s/g, "")
    .replace(/[()]/g, "");

  const parsed = Number(cleaned);
  if (!Number.isFinite(parsed)) return 0;
  return isParenthesesNegative ? -Math.abs(parsed) : parsed;
}

function norm(v: unknown) {
  return String(v ?? "").trim();
}

const SCM_MANAGER_CODES = new Set(["BM", "YJ", "SJ"]);

function normalizeManagerCode(value: unknown) {
  const manager = norm(value).replace(/\s+/g, "").toUpperCase();
  if (!manager) return "";
  return SCM_MANAGER_CODES.has(manager) ? "SCM" : manager;
}

// 모든 화면은 월초관리 거래처 마스터에서 지정한 *현재 사용 중인* 담당자만 표시합니다.
// 업로드 원본 담당자/삭제된 담당자/지점코드 추정값으로 관리자 설정을 대신하지 않습니다.
function currentMasterManager(
  master: Store | undefined,
  configs: ManagerConfig[],
): string {
  const manager = normalizeManagerCode(master?.manager);
  if (!manager || manager === "미지정") return "미지정";
  const active = new Set(
    configs.filter((config) => config.active !== false)
      .map((config) => normalizeManagerCode(config.name))
      .filter(Boolean),
  );
  return active.has(manager) ? manager : "미지정";
}

function displayBrand(v: unknown) {
  const brand = norm(v);
  return !brand || brand === "미지정" ? "당월 신규 거래처" : brand;
}

function normalizeStatus(v: unknown): Store["status"] {
  const t = norm(v);
  const lower = t.toLowerCase();
  if (
    t === "종료" ||
    t === "거래종료" ||
    t === "비활성" ||
    t === "비활성화" ||
    lower === "inactive" ||
    lower === "closed"
  ) return "거래종료";
  if (
    t === "기타" ||
    t === "중단" ||
    t === "거래중단" ||
    t === "거래중지" ||
    t === "일시중단" ||
    lower === "paused" ||
    lower === "suspended"
  ) return "기타";
  return "거래중";
}

function normalizeChannel(v: unknown) {
  return norm(v) || "미지정";
}

function normalizeStoreType(v: unknown, fallbackChannel?: unknown) {
  const t = norm(v);
  if (t) return t;
  const ch = norm(fallbackChannel);
  return ch === "매장" ? "매장" : "비매장";
}

function dateText(v: unknown) {
  if (v instanceof Date) {
    return `${v.getFullYear()}-${String(v.getMonth() + 1).padStart(2, "0")}-${String(v.getDate()).padStart(2, "0")}`;
  }
  if (typeof v === "number") {
    const d = XLSX.SSF.parse_date_code(v);
    if (d)
      return `${d.y}-${String(d.m).padStart(2, "0")}-${String(d.d).padStart(2, "0")}`;
  }
  const t = norm(v).replaceAll(".", "-").replaceAll("/", "-");
  if (/^\d{8}$/.test(t))
    return `${t.slice(0, 4)}-${t.slice(4, 6)}-${t.slice(6, 8)}`;
  if (/^\d{4}-\d{1,2}-\d{1,2}$/.test(t)) {
    const [y, m, d] = t.split("-");
    return `${y}-${m.padStart(2, "0")}-${d.padStart(2, "0")}`;
  }
  return t;
}

function monthText(v: unknown) {
  const t = norm(v).replaceAll(".", "-").replaceAll("/", "-");
  if (/^\d{6}$/.test(t)) return `${t.slice(0, 4)}-${t.slice(4, 6)}`;
  if (/^\d{4}-\d{1,2}/.test(t)) {
    const [y, m] = t.split("-");
    return `${y}-${m.padStart(2, "0")}`;
  }
  return t;
}

function dayWeight(date: string, _holidays: string[], dayWeights?: Record<string, 0 | 0.5 | 1>) {
  // 배송 운영일: 일요일 기본 0일, 월~토 및 공휴일 배송일 기본 1일.
  // 과거 저장된 0.5일 설정은 새 규칙에 따라 1일로 해석하며,
  // 직접 지정한 0일은 그대로 보존합니다. 일요일 특별배송은 1일로 지정할 수 있습니다.
  const override = dayWeights?.[date];
  if (override === 0) return 0;
  if (override === 0.5 || override === 1) return 1;
  const { y, m, d } = parseYmd(date);
  return new Date(y, m - 1, d).getDay() === 0 ? 0 : 1;
}

function getTimeGone(month: string, date: string, timeConfigs: TimeConfig[]) {
  const config = timeConfigs.find((c) => c.month === month);
  const holidays = config?.holidays || [];
  const dayWeights = config?.dayWeights || {};
  const start = monthStart(month);
  const end = monthEnd(month);
  let totalDays = 0;
  let progressedDays = 0;

  for (
    let d = start, guard = 0;
    d <= end && guard < 40;
    d = addDays(d, 1), guard += 1
  ) {
    const w = dayWeight(d, holidays, dayWeights);
    totalDays += w;
    if (d <= date) progressedDays += w;
  }

  const remainingDays = Math.max(totalDays - progressedDays, 0);
  const timeGoneRate = totalDays ? (progressedDays / totalDays) * 100 : 0;
  return { totalDays, progressedDays, remainingDays, timeGoneRate };
}

const storeMapCache = new WeakMap<Store[], Map<string, Store>>();

function storeMap(stores: Store[]) {
  // 동일한 stores 배열로 화면만 전환/필터 변경할 때 Map을 매번 새로 만들지 않습니다.
  // stores가 실제로 변경되면 새 배열 참조가 들어오므로 자동으로 새 Map을 생성합니다.
  const cached = storeMapCache.get(stores);
  if (cached) return cached;
  const map = new Map(stores.map((s) => [s.code, s]));
  storeMapCache.set(stores, map);
  return map;
}

function normalizeStoreNameKey(value: unknown) {
  return norm(value)
    .toLowerCase()
    .replace(/\s/g, "")
    .replace(/주식회사/g, "")
    .replace(/\(주\)/g, "")
    .replace(/㈜/g, "")
    .replace(/[._-]/g, "");
}

function resolveStoreInfo(
  storeCode: string,
  fallbackName: string,
  fallback: Partial<Store>,
  stores: Store[],
) {
  // 화면에 보여 줄 코드는 월초관리 마스터의 원형(하이픈 포함)을 사용합니다.
  // 비교키로만 일치시킨 뒤, 후보가 1개일 때만 연결해 다른 지점을 합치지 않습니다.
  const original = storeMap(stores).get(storeCode) || findStoreByMasterCode(stores, storeCode, fallbackName);
  const uploadedName = norm(fallbackName);
  const uploadedChannel = norm(fallback.channel);
  const uploadedManager = normalizeManagerCode(fallback.manager);
  const uploadedStoreType = norm(fallback.storeType);

  return {
    code: original?.code || storeCode || uploadedName || "미지정",
    // 일별이익현황에 값이 있으면 거래처명/담당자/채널(매장구분)을 항상 최우선으로 사용합니다.
    // 브랜드와 거래상태만 관리자 기준정보를 유지합니다.
    name: uploadedName || original?.name || storeCode || "미지정",
    channel: uploadedChannel || uploadedStoreType || original?.channel || "미지정",
    manager: normalizeManagerCode(original?.manager) || uploadedManager || "미지정",
    storeType: uploadedStoreType || uploadedChannel || original?.storeType || "비매장",
    brand: displayBrand(original?.brand || fallback.brand),
    status: original?.status || "거래중",
    originalCode: storeCode,
    originalName: uploadedName || original?.name || storeCode,
  };
}

function makeSale(
  period: PeriodType,
  refMonth: string,
  saleDate: string,
  storeCode: string,
  storeName: string,
  itemCode: string,
  itemName: string,
  quantity: number,
  saleUnitPrice: number,
  salesAmount: number,
  costUnitPrice: number,
  costAmount: number,
  profitAmount: number,
  stores: Store[],
  uploadedProfitRate?: number,
  sourceRowNumber?: number,
  remark?: string,
  uploadedManager?: Manager,
  uploadedStoreType?: StoreType,
): SalesRecord {
  const s = storeMap(stores).get(storeCode);
  const profitRate = Number.isFinite(uploadedProfitRate)
    ? Number(uploadedProfitRate)
    : salesAmount
      ? (profitAmount / salesAmount) * 100
      : 0;
  return {
    // 같은 날짜·거래처·품목이 여러 행이어도 원본 엑셀 행별로 각각 보존합니다.
    // 업로드 날짜는 replaceUpload에서 기존 자료를 먼저 교체하므로 재업로드 시 중복 누적되지 않습니다.
    id: `${period}|${refMonth}|${saleDate}|${storeCode}|${itemCode}|${itemName}|source-row:${sourceRowNumber ?? "unknown"}`,
    period,
    refMonth,
    saleDate,
    storeCode,
    // 일별이익현황 업로드값을 거래처명/담당자/채널의 최신 원본으로 사용합니다.
    // 브랜드/거래상태는 관리자 기준정보를 유지합니다.
    storeName: storeName || s?.name || storeCode,
    channel: uploadedStoreType || "미지정",
    manager: normalizeManagerCode(uploadedManager || s?.manager),
    storeType: uploadedStoreType || "미지정",
    brand: displayBrand(s?.brand),
    itemCode,
    itemName,
    quantity,
    saleUnitPrice,
    costUnitPrice,
    salesAmount,
    costAmount,
    profitAmount,
    profitRate,
    remark: norm(remark),
  };
}

type AppStateRow<T> = {
  id: string;
  data: T;
  updated_at?: string;
};


const STATIC_SYNC_INTERVAL_MS = 30 * 60 * 1000;
const FOCUS_REFRESH_MIN_GAP_MS = 5 * 60 * 1000;
const MAX_SUPABASE_BACKOFF_MS = 30 * 60 * 1000;

let supabaseBackoffUntil = 0;
let supabaseFailureCount = 0;

function canCallSupabase() {
  return Date.now() >= supabaseBackoffUntil;
}

function registerSupabaseSuccess() {
  supabaseFailureCount = 0;
  supabaseBackoffUntil = 0;
}

function registerSupabaseFailure(status: number) {
  if (status !== 429 && status !== 500 && status !== 502 && status !== 503 && status !== 504) return;
  supabaseFailureCount += 1;
  const delay = Math.min(30_000 * 2 ** Math.min(supabaseFailureCount - 1, 6), MAX_SUPABASE_BACKOFF_MS);
  supabaseBackoffUntil = Date.now() + delay;
}

function sharedApiConfig() {
  return {
    endpoint: "/api/d1/settings",
    headers: { "Content-Type": "application/json" },
  };
}

async function loadSharedStateRow<T>(
  key: string,
): Promise<AppStateRow<T> | null> {
  const config = sharedApiConfig();
  const response = await fetch(
    `${config.endpoint}/${encodeURIComponent(key)}`,
    { method: "GET", headers: config.headers, cache: "no-store" },
  );

  if (response.status === 404) return null;
  if (!response.ok) throw new Error(`Load failed: ${response.status}`);
  return (await response.json()) as AppStateRow<T>;
}

async function loadSharedState<T>(key: string): Promise<T | null> {
  const row = await loadSharedStateRow<T>(key);
  return row?.data ?? null;
}

function localMetaKey(key: string) {
  return `${key}__local_meta`;
}


function safeSetLocalStorage(key: string, value: string) {
  if (typeof window === "undefined") return false;
  try {
    window.localStorage.setItem(key, value);
    return true;
  } catch (error) {
    console.warn(
      "브라우저 저장소 용량이 부족해 localStorage 저장을 건너뜁니다. Cloudflare D1 저장은 계속 시도합니다.",
      error,
    );
    return false;
  }
}

function safeGetLocalStorage(key: string) {
  if (typeof window === "undefined") return null;
  try {
    return window.localStorage.getItem(key);
  } catch (error) {
    console.warn("브라우저 저장소 읽기 실패", error);
    return null;
  }
}

function getLocalMeta(key: string) {
  if (typeof window === "undefined") return { editedAt: 0, pending: false };
  try {
    const parsed = JSON.parse(
      safeGetLocalStorage(localMetaKey(key)) || "{}",
    );
    return {
      editedAt: Number(parsed.editedAt || 0),
      pending: Boolean(parsed.pending),
    };
  } catch {
    return { editedAt: 0, pending: false };
  }
}

function setLocalMeta(
  key: string,
  meta: { editedAt: number; pending: boolean },
) {
  if (typeof window === "undefined") return;
  safeSetLocalStorage(localMetaKey(key), JSON.stringify(meta));
}

async function saveSharedState<T>(key: string, value: T) {
  const config = sharedApiConfig();
  const response = await fetch(`${config.endpoint}/${encodeURIComponent(key)}`, {
    method: "PUT",
    headers: config.headers,
    body: JSON.stringify({ data: value }),
  });

  if (!response.ok) throw new Error(`Save failed: ${response.status}`);
  const row = (await response.json()) as AppStateRow<T>;
  return row.updated_at || new Date().toISOString();
}

// ============================================================
// ECOUNT 동기화 요청 / 상태 API
// 기존 Cloudflare D1 settings 저장소를 그대로 사용합니다.
// ============================================================

async function loadEcountSyncState(): Promise<EcountSyncState | null> {
  return loadSharedState<EcountSyncState>(ECOUNT_SYNC_STATE_KEY);
}

async function saveEcountSyncState(value: EcountSyncState) {
  await saveSharedState(ECOUNT_SYNC_STATE_KEY, value);
}

function ecountSyncBusy(state: EcountSyncState | null) {
  const status = String(state?.status || "");
  if (status === "PENDING") return true;
  if (status !== "CLAIMED" && status !== "RUNNING") return false;

  const leaseTime = state?.leaseUntil ? new Date(state.leaseUntil).getTime() : NaN;
  if (Number.isFinite(leaseTime) && leaseTime <= Date.now()) return false;
  return true;
}

function ecountSyncStatusLabel(state: EcountSyncState | null) {
  if (!ecountSyncBusy(state)) return "동기화 대기";

  switch (state?.status) {
    case "PENDING":
      return "동기화 요청 대기중";
    case "CLAIMED":
      return "동기화 준비 중";
    case "RUNNING":
      return "ECOUNT 동기화 중";
    default:
      return "동기화 대기";
  }
}

function formatSyncTime(value?: string | null) {
  if (!value) return "-";
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return "-";

  return new Intl.DateTimeFormat("ko-KR", {
    timeZone: "Asia/Seoul",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
  }).format(date);
}

function reportSharedSaveError(error: unknown) {
  // 수정·자동저장 과정에서 팝업이 반복되지 않도록 콘솔 기록만 남깁니다.
  console.warn("공유 저장소(Cloudflare D1) 저장 실패", error);
}

function useLocal<T>(key: string, initial: T, manualSave = false) {
  const [value, rawSetValue] = useState<T>(initial);
  const [loaded, setLoaded] = useState(false);
  const valueRef = useRef<T>(initial);
  const saveTimerRef = useRef<number | null>(null);
  const isSavingRef = useRef(false);
  const keyRef = useRef(key);
  const lastRemoteUpdatedAtRef = useRef<string | null>(null);
  const isReloadingRemoteRef = useRef(false);
  const alertOpenRef = useRef(false);
  const lastRemoteCheckAtRef = useRef(0);
  const loadedRef = useRef(false);

  useEffect(() => {
    keyRef.current = key;
  }, [key]);

  const applyValue = (nextValue: T, cacheLocal = true) => {
    valueRef.current = nextValue;
    rawSetValue(nextValue);
    if (cacheLocal && typeof window !== "undefined") {
      safeSetLocalStorage(keyRef.current, JSON.stringify(nextValue));
    }
  };

  const refreshFromSupabase = async (options?: { allowDuringPending?: boolean }) => {
    if (typeof window === "undefined") return;

    const meta = getLocalMeta(keyRef.current);
    if (meta.pending && !options?.allowDuringPending) return;
    if (isSavingRef.current && !options?.allowDuringPending) return;

    isReloadingRemoteRef.current = true;
    try {
      const remoteRow = await loadSharedStateRow<T>(keyRef.current);
      if (!remoteRow || remoteRow.data === null || remoteRow.data === undefined) return;
      lastRemoteUpdatedAtRef.current = remoteRow.updated_at || null;
      applyValue(remoteRow.data);
      setLocalMeta(keyRef.current, {
        editedAt: Date.now(),
        pending: false,
      });
    } finally {
      isReloadingRemoteRef.current = false;
    }
  };

  const persistNow = (nextValue: T) => {
    if (typeof window === "undefined") return;
    // D1 조회가 끝나기 전 발생한 화면 초기화/자동 보정은 저장하지 않습니다.
    // 이 시점의 값은 샘플 또는 빈 초기값일 수 있으므로 원격값을 덮어쓰면 안 됩니다.
    if (!loadedRef.current) return;

    const editedAt = Date.now();
    valueRef.current = nextValue;
    safeSetLocalStorage(keyRef.current, JSON.stringify(nextValue));
    setLocalMeta(keyRef.current, { editedAt, pending: true });

    if (saveTimerRef.current) window.clearTimeout(saveTimerRef.current);
    saveTimerRef.current = window.setTimeout(async () => {
      try {
        isSavingRef.current = true;
        const savedUpdatedAt = await saveSharedState(keyRef.current, nextValue);
        if (savedUpdatedAt) lastRemoteUpdatedAtRef.current = savedUpdatedAt;
        const meta = getLocalMeta(keyRef.current);
        if (meta.editedAt === editedAt)
          setLocalMeta(keyRef.current, { editedAt, pending: false });
      } catch (error) {
        const meta = getLocalMeta(keyRef.current);
        if (meta.editedAt === editedAt)
          setLocalMeta(keyRef.current, { editedAt, pending: true });
        reportSharedSaveError(error);
      } finally {
        isSavingRef.current = false;
      }
    }, 180);
  };

  const setValue: React.Dispatch<React.SetStateAction<T>> = (next) => {
    rawSetValue((prev) => {
      // 각 화면의 초기 useEffect가 원격 hydrate보다 먼저 실행될 수 있습니다.
      // 로딩 중 상태 변경 자체를 무시해 원격 데이터가 항상 먼저 기준이 되게 합니다.
      if (!loadedRef.current) return prev;
      const resolved =
        typeof next === "function" ? (next as (prev: T) => T)(prev) : next;
      valueRef.current = resolved;
      if (manualSave) {
        safeSetLocalStorage(keyRef.current, JSON.stringify(resolved));
      } else {
        persistNow(resolved);
      }
      return resolved;
    });
  };

  const checkRemoteUpdate = async () => {
    if (typeof window === "undefined") return;
    if (alertOpenRef.current || isSavingRef.current || isReloadingRemoteRef.current) return;

    const meta = getLocalMeta(keyRef.current);
    if (meta.pending) return;

    lastRemoteCheckAtRef.current = Date.now();
    const remoteRow = await loadSharedStateRow<T>(keyRef.current);
    if (!remoteRow?.updated_at) return;

    if (!lastRemoteUpdatedAtRef.current) {
      lastRemoteUpdatedAtRef.current = remoteRow.updated_at;
      return;
    }

    if (remoteRow.updated_at === lastRemoteUpdatedAtRef.current) return;

    alertOpenRef.current = true;
    try {
      // 로컬에 저장 대기 중인 수정이 없을 때만 최신 원격값을 조용히 반영합니다.
      lastRemoteUpdatedAtRef.current = remoteRow.updated_at;
      applyValue(remoteRow.data);
      setLocalMeta(keyRef.current, { editedAt: Date.now(), pending: false });
    } finally {
      alertOpenRef.current = false;
    }
  };

  useEffect(() => {
    let cancelled = false;

    async function hydrate() {
      try {
        // Cloudflare D1을 원본으로 사용합니다. 로컬 캐시가 있어도 원격 최신값을 먼저 불러옵니다.
        const remoteRow = await loadSharedStateRow<T>(key);
        if (!cancelled && remoteRow?.data !== null && remoteRow?.data !== undefined) {
          keyRef.current = key;
          lastRemoteUpdatedAtRef.current = remoteRow.updated_at || null;
          applyValue(remoteRow.data);
          setLocalMeta(key, { editedAt: Date.now(), pending: false });
          return;
        }

        // Cloudflare D1에 아직 데이터가 없을 때만 로컬 캐시를 임시로 사용합니다.
        const localSaved = safeGetLocalStorage(key);
        if (localSaved && !cancelled) {
          const parsed = JSON.parse(localSaved) as T;
          keyRef.current = key;
          applyValue(parsed, false);
          return;
        }
      } catch (error) {
        console.warn(
          "공유 데이터 불러오기 실패, 브라우저 저장소를 임시로 사용합니다.",
          error,
        );
        const localSaved = safeGetLocalStorage(key);
        if (localSaved && !cancelled) {
          try {
            const parsed = JSON.parse(localSaved) as T;
            keyRef.current = key;
            applyValue(parsed, false);
          } catch {
            // 로컬 캐시도 손상된 경우 초기값을 유지합니다.
          }
        }
      } finally {
        if (!cancelled) {
          // 이전 버전이 남긴 pending 표시는 자동 재저장하지 않습니다.
          // 이후 사용자가 실제로 수정할 때만 새로운 pending 저장이 만들어집니다.
          const currentMeta = getLocalMeta(key);
          setLocalMeta(key, { editedAt: currentMeta.editedAt, pending: false });
          loadedRef.current = true;
          setLoaded(true);
        }
      }
    }

    hydrate();

    return () => {
      cancelled = true;
      if (saveTimerRef.current) window.clearTimeout(saveTimerRef.current);
    };
  }, [key]);

  useEffect(() => {
    if (!loaded || typeof window === "undefined") return;

    const safeCheckRemoteUpdate = () => {
      checkRemoteUpdate().catch((error) =>
        console.warn("공유 데이터 변경 확인 실패", error),
      );
    };

    const refreshIfStale = () => {
      if (Date.now() - lastRemoteCheckAtRef.current < FOCUS_REFRESH_MIN_GAP_MS) return;
      safeCheckRemoteUpdate();
    };

    const onVisibilityChange = () => {
      if (document.visibilityState === "visible") refreshIfStale();
    };

    const interval = window.setInterval(() => {
      safeCheckRemoteUpdate();
    }, STATIC_SYNC_INTERVAL_MS);
    window.addEventListener("focus", refreshIfStale);
    document.addEventListener("visibilitychange", onVisibilityChange);

    return () => {
      window.clearInterval(interval);
      window.removeEventListener("focus", refreshIfStale);
      document.removeEventListener("visibilitychange", onVisibilityChange);
    };
  }, [key, loaded]);

  return [value, setValue] as const;
}



function salesChunkKey(baseKey: string, period: PeriodType, month: string) {
  return `${baseKey}_${period}_${month}`;
}

function chunkMonthForSale(row: SalesRecord) {
  if (row.period === "current") return row.refMonth || row.saleDate.slice(0, 7);
  return row.refMonth || row.saleDate.slice(0, 7);
}

function salesStorageKey(baseKey: string, row: SalesRecord) {
  return salesChunkKey(baseKey, row.period, chunkMonthForSale(row));
}

function dedupeSales(records: SalesRecord[]) {
  const map = new Map<string, SalesRecord>();
  records.forEach((row) => map.set(row.id, row));
  return Array.from(map.values());
}

function salesKeysForMonth(baseKey: string, month: string) {
  return [
    salesChunkKey(baseKey, "current", month),
    salesChunkKey(baseKey, "current", addMonths(month, 1)),
    salesChunkKey(baseKey, "current", previousMonth(month)),
    salesChunkKey(baseKey, "current", addMonths(month, -12)),
    salesChunkKey(baseKey, "prevMonth", month),
    salesChunkKey(baseKey, "prevYear", month),
  ];
}

function groupSalesByStorageKey(baseKey: string, records: SalesRecord[]) {
  const map = new Map<string, SalesRecord[]>();
  records.forEach((row) => {
    const key = salesStorageKey(baseKey, row);
    map.set(key, [...(map.get(key) || []), row]);
  });
  return map;
}

function shouldShowSalesForMonth(row: SalesRecord, month: string) {
  if (row.period === "current") {
    const rowMonth = row.refMonth || row.saleDate.slice(0, 7);
    return rowMonth === month || rowMonth === addMonths(month, 1);
  }
  return row.refMonth === month;
}

type V3SalesRecordRow = {
  row_key: string;
  period: PeriodType;
  ref_month: string;
  sale_date: string;
  store_code: string;
  store_name: string;
  channel: string;
  manager: string;
  store_type: string;
  brand: string;
  item_code: string;
  item_name: string;
  quantity: number | string;
  sale_unit_price: number | string;
  sales_amount: number | string;
  cost_unit_price: number | string;
  cost_amount: number | string;
  profit_amount: number | string;
  profit_rate: number | string;
  remark?: string;
};

type PriorYearStoreHistoryRow = {
  store_code: string;
  store_name: string;
  first_sale_date: string;
};

function d1SalesEndpoint(path: string) {
  return {
    url: `/api/d1/${path.replace(/^\/+/, "")}`,
    headers: { "Content-Type": "application/json" },
  };
}

function toV3Payload(row: SalesRecord) {
  return {
    id: row.id,
    period: row.period,
    ref_month: row.refMonth,
    sale_date: row.saleDate,
    store_code: row.storeCode,
    store_name: row.storeName,
    channel: row.channel,
    manager: normalizeManagerCode(row.manager),
    store_type: row.storeType,
    brand: row.brand,
    item_code: row.itemCode,
    item_name: row.itemName,
    quantity: Number(row.quantity || 0),
    sale_unit_price: Number(row.saleUnitPrice || 0),
    sales_amount: Number(row.salesAmount || 0),
    cost_unit_price: Number(row.costUnitPrice || 0),
    cost_amount: Number(row.costAmount || 0),
    profit_amount: Number(row.profitAmount || 0),
    profit_rate: Number(row.profitRate || 0),
    remark: norm(row.remark),
  };
}

function fromV3Row(row: V3SalesRecordRow): SalesRecord {
  return {
    id: row.row_key,
    period: row.period,
    refMonth: row.ref_month,
    saleDate: row.sale_date,
    storeCode: row.store_code,
    storeName: row.store_name,
    channel: row.channel,
    manager: row.manager,
    storeType: row.store_type,
    brand: row.brand,
    itemCode: row.item_code,
    itemName: row.item_name,
    quantity: Number(row.quantity || 0),
    saleUnitPrice: Number(row.sale_unit_price || 0),
    salesAmount: Number(row.sales_amount || 0),
    costUnitPrice: Number(row.cost_unit_price || 0),
    costAmount: Number(row.cost_amount || 0),
    profitAmount: Number(row.profit_amount || 0),
    profitRate: Number(row.profit_rate || 0),
    remark: norm(row.remark),
  };
}

type V3SalesLoadResult = {
  available: boolean;
  periodsWithBatch: Set<PeriodType>;
  records: SalesRecord[];
};

async function loadV3SalesPeriod(month: string, period: PeriodType): Promise<V3SalesLoadResult> {
  const api = d1SalesEndpoint("sales");
  const response = await fetch(
    `${api.url}?baseMonth=${encodeURIComponent(month)}&period=${encodeURIComponent(period)}`,
    { method: "GET", headers: api.headers, cache: "no-store" },
  );
  if (response.status === 404) {
    return { available: false, periodsWithBatch: new Set(), records: [] };
  }
  if (!response.ok) throw new Error(`D1 sales load failed: ${response.status}`);
  const payload = (await response.json()) as {
    available?: boolean;
    records?: V3SalesRecordRow[];
    batches?: { period: PeriodType }[];
  };
  return {
    available: payload.available !== false,
    periodsWithBatch: new Set((payload.batches || []).map((row) => row.period)),
    records: (payload.records || []).map(fromV3Row),
  };
}

async function loadV3SalesForMonth(
  month: string,
  periods: PeriodType[] = ["current", "prevMonth", "prevYear"],
): Promise<V3SalesLoadResult> {
  const results = await Promise.all(periods.map((period) => loadV3SalesPeriod(month, period)));
  return {
    available: results.some((result) => result.available),
    periodsWithBatch: new Set(results.flatMap((result) => Array.from(result.periodsWithBatch))),
    records: dedupeSales(results.flatMap((result) => result.records)),
  };
}

async function loadPriorYearStoreHistory(month: string): Promise<PriorYearStoreHistoryRow[]> {
  const cached = priorYearStoreHistoryCache.get(month);
  if (cached) return cached;

  const request = loadPriorYearStoreHistoryUncached(month).catch((error) => {
    priorYearStoreHistoryCache.delete(month);
    throw error;
  });
  priorYearStoreHistoryCache.set(month, request);
  return request;
}

const priorYearStoreHistoryCache = new Map<string, Promise<PriorYearStoreHistoryRow[]>>();

function invalidatePriorYearStoreHistory(month: string) {
  priorYearStoreHistoryCache.delete(month);
}

async function loadPriorYearStoreHistoryUncached(month: string): Promise<PriorYearStoreHistoryRow[]> {
  const api = d1SalesEndpoint("sales/prior-year-store-history");
  const response = await fetch(
    `${api.url}?baseMonth=${encodeURIComponent(month)}`,
    { method: "GET", headers: api.headers, cache: "no-store" },
  );
  if (!response.ok) throw new Error(`D1 prior-year history load failed: ${response.status}`);
  const payload = (await response.json()) as { stores?: PriorYearStoreHistoryRow[] };
  return payload.stores || [];
}

function asPreviousMonthSales(rows: SalesRecord[], targetMonth: string) {
  const sourceMonth = previousMonth(targetMonth);
  return rows
    .filter((row) => {
      if (row.period !== "current") return false;
      const rowMonth = row.refMonth || row.saleDate.slice(0, 7);
      return rowMonth === sourceMonth;
    })
    .map((row) => ({
      ...row,
      id: `prev-month-fallback:${targetMonth}:${row.id}`,
      period: "prevMonth" as PeriodType,
      refMonth: targetMonth,
    }));
}

function asPreviousYearSales(rows: SalesRecord[], targetMonth: string) {
  const sourceMonth = addMonths(targetMonth, -12);
  return rows
    .filter((row) => {
      if (row.period !== "current") return false;
      const rowMonth = row.refMonth || row.saleDate.slice(0, 7);
      return rowMonth === sourceMonth;
    })
    .map((row) => ({
      ...row,
      id: `prev-year-fallback:${targetMonth}:${row.id}`,
      period: "prevYear" as PeriodType,
      refMonth: targetMonth,
    }));
}

async function replaceV3SalesBatch(request: SalesUploadRequest) {
  const api = d1SalesEndpoint("sales/replace");
  const response = await fetch(api.url, {
    method: "POST",
    headers: api.headers,
    body: JSON.stringify({
      period: request.period,
      refMonth: request.refMonth,
      fileName: request.fileName,
      uploadedDates: request.uploadedDates,
      rows: request.rows,
    }),
  });
  if (!response.ok) {
    const body = await response.text();
    throw new Error(`D1 sales upload failed: ${response.status} ${body.slice(0, 300)}`);
  }
  const result = (await response.json()) as {
    ok?: boolean; verified?: boolean; rowCount?: number;
    verification?: {rowCount?: number; salesAmount?: number; costAmount?: number; profitAmount?: number};
    warnings?: string[];
  };
  const expectedSales = request.rows.reduce((sum, row) => sum + Number(row.salesAmount || 0), 0);
  const expectedCost = request.rows.reduce((sum, row) => sum + Number(row.costAmount || 0), 0);
  const expectedProfit = request.rows.reduce((sum, row) => sum + Number(row.profitAmount || 0), 0);
  const equal = (a: number | undefined, b: number) => typeof a === "number" &&
    Math.abs(a - b) <= Math.max(0.02, Math.abs(b) * 1e-10);
  if (result.ok !== true || result.verified !== true ||
      result.verification?.rowCount !== request.rows.length ||
      !equal(result.verification?.salesAmount, expectedSales) ||
      !equal(result.verification?.costAmount, expectedCost) ||
      !equal(result.verification?.profitAmount, expectedProfit)) {
    throw new Error("저장 결과 검증 실패: 저장 여부를 확인한 뒤 재업로드해 주세요.");
  }
  return { warnings: Array.isArray(result.warnings) ? result.warnings : [] };
}

async function deleteV3CurrentDate(refMonth: string, saleDate: string) {
  const api = d1SalesEndpoint("sales/delete-date");
  const response = await fetch(api.url, {
    method: "POST",
    headers: api.headers,
    body: JSON.stringify({ refMonth, saleDate }),
  });
  if (!response.ok) {
    const body = await response.text();
    throw new Error(`D1 sales delete failed: ${response.status} ${body.slice(0, 300)}`);
  }
  return true;
}

function useChunkedSales(
  baseKey: string,
  initial: SalesRecord[],
  month: string,
) {
  const [value, rawSetValue] = useState<SalesRecord[]>(initial);
  const [storageMode, setStorageMode] = useState<"checking" | "v3" | "legacy">("checking");
  const valueRef = useRef<SalesRecord[]>(initial);
  const saveTimerRef = useRef<number | null>(null);
  const isSavingRef = useRef(false);
  const monthRef = useRef(month);
  const lastSalesRefreshAtRef = useRef(0);

  useEffect(() => {
    monthRef.current = month;
  }, [month]);

  const loadLegacyMonthChunks = async (targetMonth: string) => {
    const keys = salesKeysForMonth(baseKey, targetMonth);
    const rows = await Promise.all(keys.map((key) => loadSharedStateRow<SalesRecord[]>(key)));
    const chunkedSales = rows.filter(Boolean).flatMap((row) => row?.data || []);
    if (chunkedSales.length) return dedupeSales(chunkedSales);
    const legacy = await loadSharedState<SalesRecord[]>(baseKey);
    if (legacy?.length)
      return dedupeSales(legacy.filter((row) => shouldShowSalesForMonth(row, targetMonth)));
    return initial.filter((row) => shouldShowSalesForMonth(row, targetMonth));
  };

  const loadMonthData = async (targetMonth: string) => {
    const v3 = await loadV3SalesForMonth(targetMonth);
    if (!v3.available) {
      setStorageMode("legacy");
      return loadLegacyMonthChunks(targetMonth);
    }

    setStorageMode("v3");
    const legacy = await loadLegacyMonthChunks(targetMonth);
    const v3Periods = v3.periodsWithBatch;
    const legacyForUnmigratedPeriods = legacy.filter((row) => !v3Periods.has(row.period));
    let previousMonthFallback: SalesRecord[] = [];
    let previousYearFallback: SalesRecord[] = [];

    // 선택 월에 전월 업로드가 따로 없으면, D1에 보존된 직전 월의 당월 매출을
    // 전월 매출로 연결합니다. 별도 전월 업로드가 존재할 때는 그 값을 우선합니다.
    const alreadyHasPreviousMonth =
      v3Periods.has("prevMonth") ||
      legacyForUnmigratedPeriods.some(
        (row) => row.period === "prevMonth" && row.refMonth === targetMonth,
      );
    if (!alreadyHasPreviousMonth) {
      try {
        const previousV3 = await loadV3SalesForMonth(previousMonth(targetMonth), ["current"]);
        if (previousV3.available) {
          previousMonthFallback = asPreviousMonthSales(previousV3.records, targetMonth);
        }
      } catch (error) {
        console.warn("직전 월 매출 자동 연결 실패", error);
      }
    }


    const alreadyHasPreviousYear =
      v3Periods.has("prevYear") ||
      legacyForUnmigratedPeriods.some(
        (row) => row.period === "prevYear" && row.refMonth === targetMonth,
      );
    if (!alreadyHasPreviousYear) {
      try {
        const previousYearV3 = await loadV3SalesForMonth(addMonths(targetMonth, -12), ["current"]);
        if (previousYearV3.available) {
          previousYearFallback = asPreviousYearSales(previousYearV3.records, targetMonth);
        }
      } catch (error) {
        console.warn("전년동월 매출 자동 연결 실패", error);
      }
    }

    return dedupeSales([
      ...legacyForUnmigratedPeriods,
      ...v3.records,
      ...previousMonthFallback,
      ...previousYearFallback,
    ]);
  };

  const persistLegacyNow = (nextValue: SalesRecord[]) => {
    if (typeof window === "undefined") return;
    const editedAt = Date.now();
    valueRef.current = nextValue;
    setLocalMeta(`${baseKey}_chunked`, { editedAt, pending: true });
    if (saveTimerRef.current) window.clearTimeout(saveTimerRef.current);
    saveTimerRef.current = window.setTimeout(async () => {
      try {
        isSavingRef.current = true;
        const grouped = groupSalesByStorageKey(baseKey, nextValue);
        const targetKeys = salesKeysForMonth(baseKey, monthRef.current);
        await Promise.all(
          targetKeys.map((key) => saveSharedState(key, grouped.get(key) || [])),
        );
        const meta = getLocalMeta(`${baseKey}_chunked`);
        if (meta.editedAt === editedAt)
          setLocalMeta(`${baseKey}_chunked`, { editedAt, pending: false });
      } catch (error) {
        setLocalMeta(`${baseKey}_chunked`, { editedAt, pending: true });
        reportSharedSaveError(error);
      } finally {
        isSavingRef.current = false;
      }
    }, 180);
  };

  const setValue: React.Dispatch<React.SetStateAction<SalesRecord[]>> = (next) => {
    rawSetValue((prev) => {
      const resolved = typeof next === "function"
        ? (next as (prev: SalesRecord[]) => SalesRecord[])(prev)
        : next;
      const deduped = dedupeSales(resolved);
      valueRef.current = deduped;
      // 일반 화면 편집은 기존 방식과 호환합니다. 매출 업로드/삭제는 actions의 원자적 RPC를 사용합니다.
      persistLegacyNow(deduped);
      return deduped;
    });
  };

  const refreshFromSupabase = async (targetMonth = monthRef.current) => {
    if (isSavingRef.current) return;
    lastSalesRefreshAtRef.current = Date.now();
    try {
      const latest = await loadMonthData(targetMonth);
      valueRef.current = latest;
      rawSetValue(latest);
      setLocalMeta(`${baseKey}_chunked`, { editedAt: Date.now(), pending: false });
    } catch (error) {
      console.warn("매출 데이터 동기화 실패", error);
    }
  };

  const replaceUpload: SalesStorageActions["replaceUpload"] = async (request) => {
    isSavingRef.current = true;
    try {
      const currentValue = valueRef.current;
      const effectiveRequest = request;

      const next = effectiveRequest.period === "current"
        ? currentValue.filter((row) => !(row.period === "current" && effectiveRequest.uploadedDates.includes(row.saleDate)))
        : currentValue.filter((row) => !(row.period === effectiveRequest.period && row.refMonth === effectiveRequest.refMonth));
      const merged = dedupeSales([...next, ...effectiveRequest.rows]);
      const savedToV3 = await replaceV3SalesBatch(effectiveRequest);
      if (savedToV3) {
        setStorageMode("v3");
        valueRef.current = merged;
        rawSetValue(merged);
        return { mode: "v3", warnings: savedToV3.warnings };
      }
      setStorageMode("legacy");
      valueRef.current = merged;
      rawSetValue(merged);
      persistLegacyNow(merged);
      return { mode: "legacy" };
    } finally {
      isSavingRef.current = false;
    }
  };

  const deleteCurrentDate: SalesStorageActions["deleteCurrentDate"] = async (refMonth, saleDate) => {
    isSavingRef.current = true;
    try {
      const next = valueRef.current.filter(
        (row) => !(row.period === "current" && row.refMonth === refMonth && row.saleDate === saleDate),
      );
      const deletedInV3 = await deleteV3CurrentDate(refMonth, saleDate);
      if (deletedInV3) {
        setStorageMode("v3");
        valueRef.current = next;
        rawSetValue(next);
        return { mode: "v3" };
      }
      setStorageMode("legacy");
      valueRef.current = next;
      rawSetValue(next);
      persistLegacyNow(next);
      return { mode: "legacy" };
    } finally {
      isSavingRef.current = false;
    }
  };

  useEffect(() => {
    let cancelled = false;
    async function hydrateSales() {
      try {
        const latest = await loadMonthData(month);
        if (cancelled) return;
        valueRef.current = latest;
        rawSetValue(latest);
        lastSalesRefreshAtRef.current = Date.now();
      } catch (error) {
        console.warn("매출 데이터 불러오기 실패", error);
        setStorageMode("legacy");
      }
    }
    hydrateSales();
    return () => {
      cancelled = true;
      if (saveTimerRef.current) window.clearTimeout(saveTimerRef.current);
    };
  }, [baseKey, month]);

  const actions: SalesStorageActions = {
    replaceUpload,
    deleteCurrentDate,
    refresh: () => refreshFromSupabase(),
    storageMode,
  };

  return [value, setValue, actions] as const;
}

function readFileRows(file: File): Promise<Record<string, unknown>[]> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const wb = XLSX.read(data, { type: "array", cellDates: true });
        // 시트가 여러 개인 엑셀에서는 실제 업로드용 헤더가 있는 시트를 선택합니다.
        // ECOUNT 파일의 맨 앞 Summary 시트 때문에 업로드가 누락되는 문제를 방지합니다.
        const headerNames = new Set([
          "거래처코드", "거래처 코드", "거래처명", "주문일", "판매일", "매출일",
          "Target", "EST", "품목코드", "품목 코드", "품목명", "일자 No.", "품목명[규격]",
        ]);
        let sheet = wb.Sheets[wb.SheetNames[0]];
        let matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: "" });
        let headerIndex = -1;
        let bestHeaderScore = 0;
        for (const name of wb.SheetNames) {
          const candidateSheet = wb.Sheets[name];
          const candidateMatrix = XLSX.utils.sheet_to_json<unknown[]>(candidateSheet, { header: 1, defval: "" });
          let index = -1;
          let score = 0;
          candidateMatrix.slice(0, 50).forEach((row, rowIndex) => {
            const hits = row.reduce((total, cell) => total + (headerNames.has(norm(cell)) ? 1 : 0), 0);
            if (hits > score) { score = hits; index = rowIndex; }
          });
          if (score > bestHeaderScore) {
            sheet = candidateSheet;
            matrix = candidateMatrix;
            headerIndex = index;
            bestHeaderScore = score;
          }
        }
        if (headerIndex < 0 || bestHeaderScore < 1) {
          reject(new Error("업로드 양식의 제목행을 찾지 못했습니다. 거래처코드·거래처명 등 필수 열이 있는 엑셀인지 확인해주세요."));
          return;
        }

        const headers = matrix[headerIndex].map((h) => norm(h));
        const rows = matrix
          .slice(headerIndex + 1)
          .filter((row) => row.some((cell) => norm(cell)))
          .map((row) => {
            const item: Record<string, unknown> = {};
            headers.forEach((header, index) => {
              if (header) item[header] = row[index] ?? "";
            });
            return item;
          });

        resolve(rows);
      } catch (error) {
        reject(error);
      }
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

function groupByKey(records: SalesRecord[], keyFn: (r: SalesRecord) => string) {
  const map = new Map<string, SalesRecord[]>();
  records.forEach((r) => {
    const key = keyFn(r) || "미지정";
    map.set(key, [...(map.get(key) || []), r]);
  });
  return map;
}

function sum(
  records: SalesRecord[],
  key: keyof Pick<
    SalesRecord,
    "salesAmount" | "costAmount" | "profitAmount" | "quantity"
  >,
) {
  return records.reduce((a, b) => a + Number(b[key] || 0), 0);
}

function profitRateValue(value: unknown) {
  if (value === undefined || value === null || norm(value) === "")
    return undefined;

  if (typeof value === "number") {
    return Math.abs(value) > 0 && Math.abs(value) <= 1 ? value * 100 : value;
  }

  const text = norm(value);
  const parsed = num(text);
  return text.includes("%")
    ? parsed
    : Math.abs(parsed) > 0 && Math.abs(parsed) <= 1
      ? parsed * 100
      : parsed;
}

function weightedProfitRate(records: SalesRecord[]) {
  const salesTotal = sum(records, "salesAmount");
  if (!salesTotal) return 0;

  const weighted = records.reduce(
    (total, row) =>
      total + Number(row.salesAmount || 0) * Number(row.profitRate || 0),
    0,
  );
  return weighted / salesTotal;
}

function exportExcel(
  rows: Record<string, string | number>[],
  fileName: string,
) {
  if (!rows.length) {
    alert("다운로드할 데이터가 없습니다.");
    return;
  }

  const ws = XLSX.utils.json_to_sheet(rows);
  ws["!cols"] = Object.keys(rows[0]).map((key) => ({
    wch: Math.max(
      12,
      key.length + 4,
      ...rows.map((row) => String(row[key] ?? "").length + 2),
    ),
  }));

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
  XLSX.writeFile(wb, `${fileName}.xlsx`);
}

function drillPeriodLabel(period: DrillPeriod) {
  if (period === "prevYear") return "전년동월 매출";
  if (period === "prevMonth") return "전월 매출";
  if (period === "current") return "당일까지의 매출";
  return "당월 발주 총 금액";
}

function orderRowsForExcel(rows: SalesRecord[]) {
  return rows.map((r) => ({
    주문일: r.saleDate,
    기준월: r.refMonth,
    기간구분:
      r.period === "current"
        ? "당월"
        : r.period === "prevMonth"
          ? "전월"
          : "전년동월",
    거래처코드: r.storeCode,
    거래처명: r.storeName,
    브랜드: r.brand,
    담당자: r.manager || "미지정",
    채널: r.channel,
    상품코드: r.itemCode,
    상품명: r.itemName,
    수량: r.quantity,
    판매단가: r.saleUnitPrice,
    매출금액: r.salesAmount,
    매입단가: r.costUnitPrice,
    원가금액: r.costAmount,
    이익금액: r.profitAmount,
    이익률: pct(r.profitRate),
  }));
}

const DEFAULT_ADMIN_PASSWORD_HASH = "766d98069ffd0f229ef8ab8b135d35bb7a7d1eae6cafc4bf909315ea5f7bb625";

async function hashAdminPassword(value: string) {
  const bytes = new TextEncoder().encode(value);
  const digest = await crypto.subtle.digest("SHA-256", bytes);
  return Array.from(new Uint8Array(digest))
    .map((byte) => byte.toString(16).padStart(2, "0"))
    .join("");
}

function autoManagerInitial(koreanName: string) {
  const clean = norm(koreanName).replace(/\s+/g, "");
  const given = clean.length >= 2 ? clean.slice(1) : clean;
  const choseong = ["G", "G", "N", "D", "D", "R", "M", "B", "B", "S", "S", "", "J", "J", "C", "K", "T", "P", "H"];
  const jung = ["A", "A", "Y", "Y", "E", "E", "Y", "Y", "O", "W", "W", "O", "Y", "U", "W", "W", "W", "Y", "E", "E", "I"];
  const letters = Array.from(given).map((char) => {
    const code = char.charCodeAt(0);
    if (code >= 0xac00 && code <= 0xd7a3) {
      const syllable = code - 0xac00;
      const initialIndex = Math.floor(syllable / 588);
      const vowelIndex = Math.floor((syllable % 588) / 28);
      return choseong[initialIndex] || jung[vowelIndex] || "X";
    }
    const ascii = char.normalize("NFD").replace(/[^A-Za-z]/g, "");
    return ascii ? ascii[0].toUpperCase() : "X";
  });
  return letters.join("").replace(/[^A-Z]/g, "") || "NEW";
}

function uniqueManagerInitial(base: string, aliases: ManagerAlias[]) {
  const normalized = (base || "NEW").toUpperCase();
  const used = new Set(aliases.map((item) => normalizeManagerCode(item.initial)).filter(Boolean));
  if (!used.has(normalized)) return normalized;
  let suffix = 2;
  while (used.has(`${normalized}${suffix}`)) suffix += 1;
  return `${normalized}${suffix}`;
}

function clampEstDay(month: string, day: number) {
  const [year, monthNumber] = month.split("-").map(Number);
  const maxDay = new Date(year, monthNumber, 0).getDate();
  return Math.max(1, Math.min(maxDay, Math.trunc(Number(day) || 1)));
}

function estLockAtMs(month: string, config: EstAccessConfig) {
  const day = clampEstDay(month, config.lockDay);
  const hour = Math.max(0, Math.min(23, Math.trunc(Number(config.lockHour) || 0)));
  const minute = Math.max(0, Math.min(59, Math.trunc(Number(config.lockMinute) || 0)));
  const dateText = `${month}-${String(day).padStart(2, "0")}T${String(hour).padStart(2, "0")}:${String(minute).padStart(2, "0")}:00+09:00`;
  return new Date(dateText).getTime();
}

function isEstTemporaryUnlockOpen(month: string, config: EstAccessConfig, nowMs = Date.now(), manager?: string) {
  if (config.temporaryUnlockMonth === month) {
    if (config.manualUnlock) return true;
    if (config.temporaryUnlockUntil) {
      const untilMs = new Date(config.temporaryUnlockUntil).getTime();
      if (Number.isFinite(untilMs) && nowMs < untilMs) return true;
    }
  }

  const managerKey = norm(manager).trim().toUpperCase();
  if (!managerKey) return false;
  const unlock = config.managerUnlocks?.[managerKey];
  if (!unlock || unlock.month !== month) return false;
  if (unlock.manual) return true;
  if (!unlock.until) return false;
  const untilMs = new Date(unlock.until).getTime();
  return Number.isFinite(untilMs) && nowMs < untilMs;
}

function isEstEntryPeriodOpen(month: string, config: EstAccessConfig, nowMs = Date.now(), manager?: string) {
  if (isEstTemporaryUnlockOpen(month, config, nowMs, manager)) return true;

  const seoulToday = todayInSeoul();
  if (seoulToday.slice(0, 7) !== month) return false;

  const currentDay = Number(seoulToday.slice(8, 10));
  const startDay = clampEstDay(month, config.startDay);
  const endDay = clampEstDay(month, config.endDay);
  if (currentDay < Math.min(startDay, endDay) || currentDay > Math.max(startDay, endDay)) return false;

  const lockAt = estLockAtMs(month, config);
  return !Number.isFinite(lockAt) || nowMs < lockAt;
}

function estAccessStatusText(month: string, config: EstAccessConfig, nowMs = Date.now()) {
  if (isEstTemporaryUnlockOpen(month, config, nowMs)) {
    if (config.manualUnlock) return "관리자 임시 해제 중 · 수동 잠금 전까지 입력 가능";
    if (config.temporaryUnlockUntil) {
      const until = new Date(config.temporaryUnlockUntil);
      const label = new Intl.DateTimeFormat("ko-KR", {
        timeZone: "Asia/Seoul",
        month: "2-digit",
        day: "2-digit",
        hour: "2-digit",
        minute: "2-digit",
        hour12: false,
      }).format(until);
      return `관리자 임시 해제 중 · ${label}까지`;
    }
  }
  return isEstEntryPeriodOpen(month, config, nowMs) ? "EST 입력 가능" : "EST 입력 잠금";
}

export default function SalesReportClient() {
  const [active, setActive] = useState("EST 입력");
  const [isMobile, setIsMobile] = useState(false);
  const [uiSettingsOpen, setUiSettingsOpen] = useState(false);
  const [uiFontPt, setUiFontPt] = useState<number>(9);
  const [uiTableDensity, setUiTableDensity] = useState<"compact" | "normal" | "roomy">("normal");
  const [uiTableBorder, setUiTableBorder] = useState<"thin" | "normal" | "thick">("normal");
  const [installPrompt, setInstallPrompt] = useState<BeforeInstallPromptEvent | null>(null);
  const [showIosInstallGuide, setShowIosInstallGuide] = useState(false);
  const [isAppInstalled, setIsAppInstalled] = useState(false);
  const [notificationSupported, setNotificationSupported] = useState(false);
  const [notificationSubscribed, setNotificationSubscribed] = useState(false);
  const [notificationBusy, setNotificationBusy] = useState(false);
  const [ecountSyncState, setEcountSyncState] = useState<EcountSyncState | null>(null);
  const [ecountSyncLoading] = useState(false);
  const [ecountSyncRequesting, setEcountSyncRequesting] = useState(false);
  const [ecountSyncError, setEcountSyncError] = useState("");
  const salesRefreshRef = useRef<() => Promise<void>>(async () => undefined);
  const [estHeaderSummary, setEstHeaderSummary] = useState<EstHeaderSummary | null>(null);
  const [isAdmin, setIsAdmin] = useState(false);
  // Microsoft 365 / Cloudflare Access: server-verified admin role; do not trust client-supplied email.
  const [accessAdminEmail, setAccessAdminEmail] = useState("");
  useEffect(() => {
    const controller = new AbortController();
    void (async () => {
      try {
        const response = await fetch("/api/access-role", {
          credentials: "same-origin", cache: "no-store", signal: controller.signal,
        });
        if (!response.ok || controller.signal.aborted) return;
        const result: { isAdmin?: boolean; email?: string } = await response.json();
        if (result.isAdmin === true && !controller.signal.aborted) {
          setAccessAdminEmail(String(result.email || ""));
          setIsAdmin(true);
        }
      } catch {
        // Fail closed for automatic admin. Existing manual login remains available.
      }
    })();
    return () => controller.abort();
  }, []);
  const [menuSettingsOpen, setMenuSettingsOpen] = useState(false);
  const [adminUsersOpen, setAdminUsersOpen] = useState(false);
  const [adminUsersLoading, setAdminUsersLoading] = useState(false);
  const [adminUsersBusy, setAdminUsersBusy] = useState(false);
  const [adminUsersError, setAdminUsersError] = useState("");
  const [adminUsersInput, setAdminUsersInput] = useState("");
  const [adminUsersRows, setAdminUsersRows] = useState<Array<{ email: string; created_at: string; created_by: string }>>([]);
  const [adminUsersAudit, setAdminUsersAudit] = useState<Array<{ email: string; action: string; actor: string; created_at: string }>>([]);
  const loadAdminUsers = async () => {
    setAdminUsersLoading(true);
    setAdminUsersError("");
    try {
      const response = await fetch("/api/admin-users", {credentials:"same-origin",cache:"no-store"});
      const data = await response.json();
      if (!response.ok) throw new Error(data.error || "관리자 계정 조회 실패");
      setAdminUsersRows(Array.isArray(data.users) ? data.users : []);
      setAdminUsersAudit(Array.isArray(data.audit) ? data.audit : []);
    } catch(error) {
      setAdminUsersError(error instanceof Error ? error.message : "목록을 불러오지 못했습니다.");
    } finally { setAdminUsersLoading(false); }
  };
  const changeAdminUser = async (action: "add" | "remove", email: string) => {
    if (adminUsersBusy) return;
    const normalized = email.trim().toLowerCase();
    if (!normalized.endsWith("@ablabkorea.com")) {setAdminUsersError("회사 Microsoft 이메일을 입력해 주세요."); return;}
    if (action === "remove" && !window.confirm(`${normalized} 계정의 자동 관리자 권한을 해제할까요?`)) return;
    setAdminUsersBusy(true);
    setAdminUsersError("");
    try {
      const response = await fetch("/api/admin-users", {
        method:"POST",credentials:"same-origin",headers:{"Content-Type":"application/json"},
        body:JSON.stringify({action,email:normalized}),
      });
      const data = await response.json();
      if (!response.ok) throw new Error(data.error || "저장 실패");
      setAdminUsersInput("");
      await loadAdminUsers();
    } catch(error) {
      setAdminUsersError(error instanceof Error ? error.message : "저장하지 못했습니다.");
    } finally { setAdminUsersBusy(false); }
  };

  const [estSettingsOpen, setEstSettingsOpen] = useState(false);
  const [profitAlertSettingsOpen, setProfitAlertSettingsOpen] = useState(false);
  const [estNowMs, setEstNowMs] = useState(() => Date.now());
  const [estUnlockTargets, setEstUnlockTargets] = useState<string[]>(["ALL"]);
  const [menuVisibility, setMenuVisibility] = useLocal<Record<MainMenuLabel, boolean>>(
    "ablab_main_menu_visibility_v1",
    { "EST 입력": true, "대시보드": true, "매출현황": true, "거래처별 상세": true, "품목분석": true, "월초관리": true },
  );
  const [adminPasswordHash, setAdminPasswordHash] = useLocal<string>(
    "ablab_admin_password_hash_v1",
    DEFAULT_ADMIN_PASSWORD_HASH,
  );
  const [estAccessConfig, setEstAccessConfig] = useLocal<EstAccessConfig>(
    EST_ACCESS_CONFIG_KEY,
    DEFAULT_EST_ACCESS_CONFIG,
  );
  const [managerAliases, setManagerAliases] = useLocal<ManagerAlias[]>(
    MANAGER_ALIAS_KEY,
    DEFAULT_MANAGER_ALIASES,
  );
  const [showHiddenEstAliases, setShowHiddenEstAliases] = useState(false);
  const [profitAlertRules, setProfitAlertRules] = useLocal<ProfitAlertRule[]>(
    PROFIT_ALERT_RULES_KEY,
    DEFAULT_PROFIT_ALERT_RULES,
  );
  runtimeProfitAlertRules = profitAlertRules || [];
  const [dashMonth, setDashMonth] = useState(thisMonth());
  const [dashDate, setDashDate] = useState(today());
  const [stores, setStores] = useLocal<Store[]>(
    "ablab_stores_v15",
    initialStores,
  );
  const [sales, setSales, salesActions] = useChunkedSales(
    "ablab_sales_v14",
    initialSales,
    dashMonth,
  );

  // 조회용 거래처코드/명칭은 월초관리의 마스터 원본을 사용합니다.
  // 실제 D1 매출 레코드와 품목·이익·기간 값은 절대 수정하거나 재저장하지 않습니다.
  const displaySales = useMemo(() => {
    let changed = false;
    const rows = sales.map((record) => {
      const master = findStoreByMasterCode(stores, record.storeCode, record.storeName);
      if (!master) return record;
      const nextCode = master.code;
      const nextName = norm(master.name) || record.storeName;
      if (nextCode === record.storeCode && nextName === record.storeName) return record;
      changed = true;
      return { ...record, storeCode: nextCode, storeName: nextName };
    });
    return changed ? rows : sales;
  }, [sales, stores]);

  useEffect(() => {
    salesRefreshRef.current = salesActions.refresh;
  }, [salesActions.refresh]);

  // 일별이익현황은 채널/매장 구분에만 사용합니다. 월초관리 담당자 권한은 변경하지 않습니다.
  // 과거(전월/전년동월) 매출 행 자체를 다시 저장하지 않고, 화면에서 거래처 코드를 기준으로
  // 이 최신 마스터를 우선 참조하게 하므로 과거 파일을 재업로드할 필요가 없습니다.
  useEffect(() => {
    const latestByCode = new Map<string, {
      name: string;
      manager: string;
      channel: string;
      storeType: string;
      brand: string;
    }>();

    sales
      .filter((row) => row.period === "current" && row.saleDate.slice(0, 7) === thisMonth() && Boolean(norm(row.storeCode)))
      .slice()
      .sort((a, b) => String(a.saleDate || "").localeCompare(String(b.saleDate || "")))
      .forEach((row) => {
        const code = norm(row.storeCode);
        const previous = latestByCode.get(code) || {
          name: "",
          manager: "",
          channel: "",
          storeType: "",
          brand: "",
        };
        const manager = normalizeManagerCode(row.manager);
        const rowChannel = norm(row.channel).trim();
        const rowStoreType = norm(row.storeType).trim();
        const resolvedChannel =
          rowStoreType === "매장" || rowStoreType === "비매장"
            ? rowStoreType
            : rowChannel === "매장" || rowChannel === "비매장"
              ? rowChannel
              : "";

        latestByCode.set(code, {
          name: norm(row.storeName) || previous.name,
          manager: manager && manager !== "미지정" ? manager : previous.manager,
          channel: resolvedChannel || previous.channel,
          storeType: resolvedChannel || previous.storeType,
          brand: norm(row.brand) || previous.brand,
        });
      });

    if (!latestByCode.size) return;

    const existingByCode = new Map(stores.map((store) => [norm(store.code), store]));
    let changed = false;
    const nextStores = stores.map((store) => {
      const latest = latestByCode.get(norm(store.code));
      if (!latest) return store;

      // 일별이익현황의 최신 담당자/매장구분은 월초관리와 EST가 공유하는
      // 거래처 마스터에 동기화합니다. 과거 파일이 최신값을 되돌리지 않도록
      // 당월(current) 기록만 사용하고, 빈 값은 기존 정보를 덮어쓰지 않습니다.
      // 거래상태/브랜드/히스토리/EST는 관리값이므로 변경하지 않습니다.
      const nextManager = store.manager; // 월초관리 담당자 변경사항 보존
      const nextChannel = latest.channel || store.channel;
      const nextStoreType = latest.storeType || store.storeType;
      if (
        nextManager === store.manager &&
        nextChannel === store.channel &&
        nextStoreType === store.storeType
      ) return store;

      changed = true;
      return {
        ...store,
        manager: nextManager,
        channel: nextChannel,
        storeType: nextStoreType,
      };
    });

    latestByCode.forEach((latest, code) => {
      if (existingByCode.has(code)) return;
      if (!latest.manager && !latest.channel) return;
      changed = true;
      nextStores.push({
        code,
        name: latest.name || code,
        manager: "", // 신규 거래처는 월초관리에서 담당자를 지정할 때까지 미지정
        channel: latest.channel || "비매장",
        storeType: latest.storeType || latest.channel || "비매장",
        brand: latest.name || code,
        status: "거래중",
      });
    });

    if (changed) setStores(nextStores);
  }, [sales, stores]);

  async function requestLatestEcountSync() {
    if (ecountSyncRequesting || ecountSyncBusy(ecountSyncState)) return;

    setEcountSyncRequesting(true);
    setEcountSyncError("");

    try {
      // 클릭 직전 서버 상태를 다시 확인하여 다른 PC가 처리 중인 요청을 덮어쓰지 않습니다.
      const latest = await loadEcountSyncState();
      const baselineSuccessAt = latest?.lastSuccessAt || null;
      let requestedState = latest;

      if (!ecountSyncBusy(latest)) {
        const now = new Date().toISOString();
        requestedState = {
          ...(latest || {}),
          requestId: `manual-${Date.now()}-${Math.random().toString(36).slice(2, 9)}`,
          reason: "manual",
          requestedBy: "Sales Report 웹",
          requestedAt: now,
          status: "PENDING",
          claimedBy: null,
          claimToken: null,
          claimedAt: null,
          leaseUntil: null,
          startedAt: null,
          completedAt: null,
          heartbeatAt: null,
          lastError: null,
          message: "웹사이트에서 최신 데이터 동기화를 요청했습니다.",
        };
        await saveEcountSyncState(requestedState);
      }

      setEcountSyncState(requestedState);

      // 평상시에는 D1을 조회하지 않습니다. 동기화 버튼을 누른 뒤에만 완료될 때까지 확인합니다.
      const targetRequestId = requestedState?.requestId || null;
      for (let attempt = 0; attempt < 180; attempt += 1) {
        await new Promise<void>((resolve) => window.setTimeout(resolve, 10_000));
        const current = await loadEcountSyncState();
        setEcountSyncState(current);

        const isTargetRequest = !targetRequestId || current?.requestId === targetRequestId;
        const hasNewSuccess = Boolean(
          current?.lastSuccessAt && current.lastSuccessAt !== baselineSuccessAt,
        );

        if ((isTargetRequest && current?.status === "SUCCESS") || hasNewSuccess) {
          invalidatePriorYearStoreHistory(dashMonth);
          await salesRefreshRef.current();
          return;
        }

        if (isTargetRequest && current?.status === "FAILED") {
          throw new Error(current.lastError || current.message || "동기화에 실패했습니다.");
        }
      }

      throw new Error("동기화 완료 확인 시간이 초과되었습니다. 잠시 후 다시 시도해 주세요.");
    } catch (error) {
      setEcountSyncError(
        error instanceof Error ? error.message : "동기화 요청에 실패했습니다.",
      );
    } finally {
      setEcountSyncRequesting(false);
    }
  }

  const [targets, setTargets] = useLocal<TargetRecord[]>(
    "ablab_targets_v14",
    initialTargets,
  );
  const [ests, setEsts] = useLocal<EstRecord[]>("ablab_ests_v14", initialEsts, true);
  const [pendingNewStoreEsts, setPendingNewStoreEsts] = useLocal<PendingNewStoreEst[]>(
    "ablab_pending_new_store_ests_v1",
    [],
  );
  // 영업일은 편집 중 자동 저장하지 않습니다. D1 저장 성공 후에만 화면에 반영합니다.
  const [timeConfigs, setTimeConfigs] = useLocal<TimeConfig[]>(
    "ablab_time_configs_v14",
    initialTimeConfigs,
    true,
  );
  const [codeMappings, setCodeMappings] = useLocal<StoreCodeMapping[]>(
    "ablab_code_mappings_v1",
    [],
  );
  const [totalStoreMasterCodes, setTotalStoreMasterCodes] = useLocal<string[]>(
    "ablab_total_store_master_codes_v1",
    [],
  );
  // 원본 EST는 보존한 채 코드 이관 완료 거래처를 현재 코드로 투영합니다.
  // EST를 실제로 수정·저장할 때만 정규화된 목록을 D1에 기록합니다.
  const linkedEsts = useMemo(() => reconcileMigratedEsts(ests, codeMappings, stores),
    [ests, codeMappings, stores]);
  // One centralized write path for ALL EST editors. Never PUT a stale full list.
  const estSaveChain = useRef<Promise<unknown>>(Promise.resolve());
  const linkedEstsRef = useRef(linkedEsts);
  linkedEstsRef.current = linkedEsts;
  const saveEstsSafely = async (base: EstRecord[], desired: EstRecord[]): Promise<EstRecord[]> => {
    const keyOf = (row: EstRecord) => `${row.month}\u0000${estCodeKey(row.storeCode)}`;
    const baseMap = new Map(base.map((row) => [keyOf(row), row]));
    const desiredMap = new Map(desired.map((row) => [keyOf(row), row]));
    const changes: {baseAmount: number; row: EstRecord; aliases: string[]}[] = [];
    for (const [key, row] of desiredMap) {
      const original = baseMap.get(key);
      if (Number(original?.amount || 0) === Number(row.amount || 0)) continue;
      const aliases = codeMappings
        .filter((m) => isConfirmedStoreCodeMigration(m) && estCodeKey(m.currentCode) === estCodeKey(row.storeCode))
        .map((m) => m.oldCode);
      changes.push({baseAmount: Number(original?.amount || 0), row, aliases});
    }
    for (const [key, original] of baseMap) {
      if (!desiredMap.has(key) && Number(original.amount || 0) !== 0) {
        changes.push({baseAmount: Number(original.amount || 0), row: {...original, amount: 0}, aliases: []});
      }
    }
    if (!changes.length) return linkedEstsRef.current;
    const result = await fetch("/api/d1/ests/patch", {
      method: "POST", headers: {"Content-Type": "application/json"},
      body: JSON.stringify({changes}),
    });
    const payload = await result.json() as {
      ok?: boolean; error?: string; records?: EstRecord[];
      conflicts?: {storeCode: string; month: string; serverAmount: number; myAmount: number}[];
    };
    if (!result.ok || !payload.ok || !Array.isArray(payload.records)) {
      const conflicts = (payload.conflicts || []).slice(0, 5)
        .map((row) => `${row.month} / ${row.storeCode}: 서버 ${won(row.serverAmount)}원, 내 입력 ${won(row.myAmount)}원`)
        .join("\n");
      const err = new Error(conflicts
        ? `다른 사용자가 먼저 수정한 거래처가 있어 저장을 보류했습니다.\n${conflicts}\n내 입력값은 유지됩니다.`
        : `EST 저장에 실패했습니다 (${payload.error || result.status}). 입력값은 유지됩니다.`) as Error & {serverRecords?: EstRecord[]; conflict?: boolean};
      if (payload.error === "EST_CONFLICT" && Array.isArray(payload.records)) {
        err.serverRecords = payload.records;
        err.conflict = true;
        // Refresh only the server-confirmed snapshot. EstQuickEntry separately
        // protects unsaved draft edits and will merge them onto this snapshot.
        setEsts(payload.records);
      }
      throw err;
    }
    setEsts(payload.records);
    return reconcileMigratedEsts(payload.records, codeMappings, stores);
  };
  const setLinkedEsts: React.Dispatch<React.SetStateAction<EstRecord[]>> = (next) => {
    // Other EST entry points (month-start Excel imports/new-store registration)
    // also use the safe patch API; never persist the whole stale EST array.
    const base = linkedEstsRef.current;
    const desired = typeof next === "function" ? (next as (prev: EstRecord[]) => EstRecord[])(base) : next;
    const pending = estSaveChain.current.catch(() => undefined).then(() => saveEstsSafely(base, desired));
    estSaveChain.current = pending;
    void pending.catch((error) => {
      window.alert(error instanceof Error ? error.message : "EST 저장이 실패했습니다.");
    });
  };

  const [itemCosts, setItemCosts] = useLocal<ItemCostRecord[]>(
    "ablab_item_costs_v1",
    initialItemCosts,
  );
  const [itemMasters, setItemMasters] = useLocal<ItemMasterRecord[]>(
    "ablab_item_masters_v1",
    [],
  );
  const [managerConfigs, setManagerConfigs] = useLocal<ManagerConfig[]>(
    "month-start-manager-configs-v2",
    INITIAL_MANAGER_CONFIGS,
  );

  const [salesChallengeExclusions, setSalesChallengeExclusions] = useLocal<SalesChallengeExclusion[]>(
    SALES_CHALLENGE_EXCLUSIONS_KEY,
    [],
  );
  const [salesChallengeManual, setSalesChallengeManual] = useLocal<SalesChallengeManualStore[]>(
    SALES_CHALLENGE_MANUAL_KEY,
    [],
  );
  const [salesChallengeSearch, setSalesChallengeSearch] = useState("");
  const [salesChallengeSearchRows, setSalesChallengeSearchRows] = useState<SalesChallengeDetailRow[]>([]);
  const [salesChallengeCandidateKeys, setSalesChallengeCandidateKeys] = useState<string[] | null>(null);
  const [salesChallengeLoading, setSalesChallengeLoading] = useState(true);
  const [salesChallengeModalOpen, setSalesChallengeModalOpen] = useState(false);
  const [challengeManage, setChallengeManage] = useState(false);
  const [nextChallengeOpen, setNextChallengeOpen] = useState(false);
  const [nextChallenge, setNextChallenge] = useLocal<ChallengeRegistration|null>("ablab_next_challenge_v1", null, true);
  const [registerChallengeOpen,setRegisterChallengeOpen] = useState(false);

  const [challengeRequested, setChallengeRequested] = useState(false);
  const [challengeArchive, setChallengeArchive] = useLocal<{ rows: SalesChallengeDetailRow[]; count: number; savedAt: string; completedAt?: string } | null>("ablab_challenge_archive_2026_v1", null, true);
  const [challengeSaving, setChallengeSaving] = useState(false);

  const [salesChallengeDetailLoading, setSalesChallengeDetailLoading] = useState(false);
  const [salesChallengeDetailRows, setSalesChallengeDetailRows] = useState<SalesChallengeDetailRow[]>([]);
  const [salesChallengeDetailError, setSalesChallengeDetailError] = useState("");

  const salesChallengeExcludedKeys = useMemo(
    () => new Set(salesChallengeExclusions.map((row) => row.key)),
    [salesChallengeExclusions],
  );
  const salesChallengeManualKeys = useMemo(
    () => new Set(salesChallengeManual.map((row) => row.key)),
    [salesChallengeManual],
  );
  const salesChallengeAllKeys = useMemo(
    () => Array.from(new Set([...(salesChallengeCandidateKeys || []), ...salesChallengeManual.map((row) => row.key)])),
    [salesChallengeCandidateKeys, salesChallengeManual],
  );
  const visibleSalesChallengeDetailRows = useMemo(
    () => isAdmin
      ? salesChallengeDetailRows
      : salesChallengeDetailRows.filter((row) => !salesChallengeExcludedKeys.has(row.key)),
    [isAdmin, salesChallengeDetailRows, salesChallengeExcludedKeys],
  );

  useEffect(() => {
    if (isMobile || !challengeRequested || !isAdmin || !challengeManage || challengeArchive?.completedAt || active !== "월초관리") return;
    let cancelled = false;

    async function loadSalesChallenge() {
      setSalesChallengeLoading(true);
      try {
        // 상단 배너 숫자는 기존처럼 2번의 조회만 사용합니다.
        // 상세 거래처/금액은 사용자가 배너를 클릭했을 때만 별도로 조회합니다.
        const [historyRows, decemberSales] = await Promise.all([
          loadPriorYearStoreHistory(SALES_CHALLENGE_HISTORY_BASE_MONTH),
          loadV3SalesForMonth(SALES_CHALLENGE_HISTORY_BASE_MONTH, ["current"]),
        ]);

        const storeByCode = new Map<string, Store>(stores.map((store) => [norm(store.code), store]));
        const storeByName = new Map<string, Store>(
          stores.map((store) => [normalizeStoreNameKey(store.name), store]),
        );

        const resolveChallengeStore = (codeValue: unknown, nameValue: unknown) => {
          const code = norm(codeValue);
          const name = norm(nameValue);
          const normalizedName = normalizeStoreNameKey(name);
          const manual = codeMappings.find((mapping) =>
            (norm(mapping.oldCode) && norm(mapping.oldCode) === code) ||
            (normalizeStoreNameKey(mapping.oldName) && normalizeStoreNameKey(mapping.oldName) === normalizedName),
          );
          const mappedCode = norm(manual?.currentCode || code);
          const mappedName = normalizeStoreNameKey(manual?.currentName || name);
          return storeByCode.get(mappedCode) || storeByName.get(mappedName);
        };

        const challengeKeys = new Set<string>();
        const priorKeys = new Set<string>();

        historyRows.forEach((row) => {
          const originalCode = norm(row.store_code);
          const originalName = normalizeStoreNameKey(row.store_name);
          const manual = codeMappings.find((mapping) =>
            (norm(mapping.oldCode) && norm(mapping.oldCode) === originalCode) ||
            (normalizeStoreNameKey(mapping.oldName) && normalizeStoreNameKey(mapping.oldName) === originalName),
          );
          const sameNameStore = storeByName.get(originalName);
          // 총 거래처 리스트에 동일 이름의 정상 코드가 이미 있는데 현재 코드가 없다면
          // 이카운트 거래처코드 오입력 후 수정된 과거 코드로 보고 Challenge에서 완전히 제외합니다.
          if (!manual && originalCode && !storeByCode.has(originalCode) && sameNameStore && norm(sameNameStore.code) !== originalCode) return;
          const code = norm(manual?.currentCode || originalCode);
          const name = normalizeStoreNameKey(manual?.currentName || row.store_name);
          if (code) priorKeys.add(`code:${code}`);
          if (name) priorKeys.add(`name:${name}`);

          const firstSaleDate = dateText(row.first_sale_date);
          if (!firstSaleDate || firstSaleDate < SALES_CHALLENGE_START || firstSaleDate > SALES_CHALLENGE_END) return;

          const store = resolveChallengeStore(row.store_code, row.store_name);
          if (normalizeStoreType(store?.storeType, store?.channel) !== "매장") return;
          challengeKeys.add(code ? `code:${code}` : `name:${name}`);
        });

        decemberSales.records
          .filter((row) =>
            row.period === "current" &&
            row.saleDate >= SALES_CHALLENGE_START &&
            row.saleDate <= SALES_CHALLENGE_END
          )
          .forEach((row) => {
            const originalCode = norm(row.storeCode);
            const originalName = normalizeStoreNameKey(row.storeName);
            const manual = codeMappings.find((mapping) =>
              (norm(mapping.oldCode) && norm(mapping.oldCode) === originalCode) ||
              (normalizeStoreNameKey(mapping.oldName) && normalizeStoreNameKey(mapping.oldName) === originalName),
            );
            const sameNameStore = storeByName.get(originalName);
            if (!manual && originalCode && !storeByCode.has(originalCode) && sameNameStore && norm(sameNameStore.code) !== originalCode) return;
            const code = norm(manual?.currentCode || originalCode);
            const name = normalizeStoreNameKey(manual?.currentName || row.storeName);
            const existedBefore =
              (code && priorKeys.has(`code:${code}`)) ||
              (name && priorKeys.has(`name:${name}`));
            if (existedBefore) return;

            const uploadedType = normalizeStoreType(row.storeType, row.channel);
            if (uploadedType !== "매장") return;
            challengeKeys.add(code ? `code:${code}` : `name:${name}`);
          });

        if (!cancelled) setSalesChallengeCandidateKeys(Array.from(challengeKeys));
      } catch (error) {
        console.warn("Sales Challenge 신규 매장 집계 실패", error);
        if (!cancelled) setSalesChallengeCandidateKeys(null);
      } finally {
        if (!cancelled) setSalesChallengeLoading(false);
      }
    }

    loadSalesChallenge();
    return () => { cancelled = true; };
  }, [isMobile, stores, codeMappings, challengeRequested, challengeManage, isAdmin]);

  const salesChallengeCount = salesChallengeCandidateKeys
    ? salesChallengeAllKeys.filter((key) => !salesChallengeExcludedKeys.has(key)).length
    : null;
  const salesChallengeAchieved = salesChallengeCount || 0;
  const salesChallengeRemaining = Math.max(SALES_CHALLENGE_TARGET - (salesChallengeCount || 0), 0);
  const salesChallengeProgress = ((salesChallengeCount || 0) / SALES_CHALLENGE_TARGET) * 100;

  async function openSalesChallengeDetail() {
    if (challengeArchive?.completedAt) return;
    setChallengeRequested(true);
    if (!isAdmin) return;
    if (salesChallengeCandidateKeys === null) return;

    setSalesChallengeDetailLoading(true);
    setSalesChallengeDetailError("");
    try {
      const months = ["2026-08", "2026-09", "2026-10", "2026-11", "2026-12"];
      const [historyRows, ...monthResults] = await Promise.all([
        loadPriorYearStoreHistory(SALES_CHALLENGE_HISTORY_BASE_MONTH),
        ...months.map((month) => loadV3SalesForMonth(month, ["current"])),
      ]);
      const allSales = dedupeSales(monthResults.flatMap((result) => result.records))
        .filter((row) =>
          row.period === "current" &&
          row.saleDate >= SALES_CHALLENGE_START &&
          row.saleDate <= SALES_CHALLENGE_END
        );

      const storeByCode = new Map<string, Store>(stores.map((store) => [norm(store.code), store]));
      const storeByName = new Map<string, Store>(stores.map((store) => [normalizeStoreNameKey(store.name), store]));
      const identity = (codeValue: unknown, nameValue: unknown) => {
        const originalCode = norm(codeValue);
        const originalNameText = norm(nameValue);
        const originalName = normalizeStoreNameKey(originalNameText);
        const manual = codeMappings.find((mapping) =>
          (norm(mapping.oldCode) && norm(mapping.oldCode) === originalCode) ||
          (normalizeStoreNameKey(mapping.oldName) && normalizeStoreNameKey(mapping.oldName) === originalName),
        );
        const sameNameStore = storeByName.get(originalName);
        const obsoleteWrongCode = Boolean(
          !manual &&
          originalCode &&
          !storeByCode.has(originalCode) &&
          sameNameStore &&
          norm(sameNameStore.code) !== originalCode
        );
        const code = norm(manual?.currentCode || originalCode);
        const displayName = norm(manual?.currentName || originalNameText);
        const nameKey = normalizeStoreNameKey(displayName);
        const store = storeByCode.get(code) || storeByName.get(nameKey);
        const key = code ? `code:${code}` : `name:${nameKey}`;
        return { code, displayName: store?.name || displayName || originalCode, nameKey, store, key, obsoleteWrongCode };
      };

      // 수동 추가 후보도 실제 업로드된 판매기록으로만 생성합니다.
      // 검색 후 선택하기 전에는 Challenge 신규 매장 수에 반영되지 않습니다.
      const saleCandidates = new Map<string, SalesChallengeDetailRow>();
      allSales.forEach((row) => {
        const resolved = identity(row.storeCode, row.storeName);
        if (resolved.obsoleteWrongCode) return;
        const previous = saleCandidates.get(resolved.key);
        if (!previous) {
          saleCandidates.set(resolved.key, {
            key: resolved.key,
            storeCode: resolved.code || row.storeCode,
            storeName: resolved.displayName || row.storeName,
            manager: normalizeManagerCode(resolved.store?.manager || row.manager),
            firstSaleDate: row.saleDate,
            salesAmount: Number(row.salesAmount || 0),
            initialSalesAmount: Number(row.salesAmount || 0),
          });
        } else {
          previous.salesAmount += Number(row.salesAmount || 0);
          if (row.saleDate < previous.firstSaleDate) {
            previous.firstSaleDate = row.saleDate;
            previous.initialSalesAmount = Number(row.salesAmount || 0);
          } else if (row.saleDate === previous.firstSaleDate) {
            previous.initialSalesAmount = Number(previous.initialSalesAmount || 0) + Number(row.salesAmount || 0);
          }
        }
      });
      setSalesChallengeSearchRows(Array.from(saleCandidates.values()).sort((a,b) => a.storeName.localeCompare(b.storeName,"ko-KR")));

      const firstSaleByKey = new Map<string, string>();
      historyRows.forEach((row) => {
        const resolved = identity(row.store_code, row.store_name);
        if (resolved.obsoleteWrongCode) return;
        const firstSaleDate = dateText(row.first_sale_date);
        if (!firstSaleDate || firstSaleDate < SALES_CHALLENGE_START || firstSaleDate > SALES_CHALLENGE_END) return;
        if (normalizeStoreType(resolved.store?.storeType, resolved.store?.channel) !== "매장") return;
        firstSaleByKey.set(resolved.key, firstSaleDate);
      });

      // 12월 신규처럼 history API에 아직 포함되지 않은 매장은 실제 8~12월 매출의 최초일로 보완합니다.
      const salesFirstByKey = new Map<string, string>();
      allSales.forEach((row) => {
        const resolved = identity(row.storeCode, row.storeName);
        if (resolved.obsoleteWrongCode) return;
        if (normalizeStoreType(row.storeType, row.channel) !== "매장") return;
        const previous = salesFirstByKey.get(resolved.key);
        if (!previous || row.saleDate < previous) salesFirstByKey.set(resolved.key, row.saleDate);
      });
      (salesChallengeCandidateKeys || []).forEach((key) => {
        if (!firstSaleByKey.has(key) && salesFirstByKey.has(key)) firstSaleByKey.set(key, salesFirstByKey.get(key)!);
      });

      const detailMap = new Map<string, SalesChallengeDetailRow>();
      salesChallengeAllKeys.forEach((key) => {
        const sample = allSales.find((row) => identity(row.storeCode, row.storeName).key === key);
        if (!sample) return;
        const resolved = identity(sample.storeCode, sample.storeName);
        detailMap.set(key, {
          key,
          storeCode: resolved.code || sample.storeCode,
          storeName: resolved.displayName || sample.storeName,
          manager: normalizeManagerCode(resolved.store?.manager || sample.manager),
          firstSaleDate: firstSaleByKey.get(key) || salesFirstByKey.get(key) || "-",
          salesAmount: 0,
          initialSalesAmount: saleCandidates.get(key)?.initialSalesAmount || 0,
          manual: salesChallengeManualKeys.has(key),
        });
      });
      allSales.forEach((row) => {
        const resolved = identity(row.storeCode, row.storeName);
        if (resolved.obsoleteWrongCode) return;
        const detail = detailMap.get(resolved.key);
        if (!detail) return;
        detail.salesAmount += Number(row.salesAmount || 0);
        if (row.saleDate && (detail.firstSaleDate === "-" || row.saleDate < detail.firstSaleDate)) detail.firstSaleDate = row.saleDate;
        if (!detail.manager) detail.manager = normalizeManagerCode(row.manager);
      });

      setSalesChallengeDetailRows(
        Array.from(detailMap.values()).sort((a, b) =>
          a.firstSaleDate.localeCompare(b.firstSaleDate) || a.storeName.localeCompare(b.storeName, "ko-KR"),
        ),
      );
    } catch (error) {
      console.error("Sales Challenge 상세 조회 실패", error);
      setSalesChallengeDetailRows([]);
      setSalesChallengeDetailError("Sales Challenge 상세 데이터를 불러오지 못했습니다.");
    } finally {
      setSalesChallengeDetailLoading(false);
    }
  }

  useEffect(() => {
    if (active === "월초관리" && challengeManage && challengeRequested && isAdmin && salesChallengeCandidateKeys !== null) void openSalesChallengeDetail();
  }, [salesChallengeModalOpen, salesChallengeCandidateKeys, challengeManage, challengeRequested, isAdmin]);

  function addSalesChallengeManual(row: SalesChallengeDetailRow) {
    if (!isAdmin || salesChallengeManualKeys.has(row.key)) return;
    if (!row.firstSaleDate || row.firstSaleDate === "-" || row.firstSaleDate < SALES_CHALLENGE_START || row.firstSaleDate > SALES_CHALLENGE_END) {
      window.alert("챌린지 기간(2026년 8~12월)의 실제 매출이 있는 거래처만 추가할 수 있습니다.");
      return;
    }
    setSalesChallengeManual((prev) => prev.some((entry) => entry.key === row.key) ? prev : [
      ...prev,
      { key: row.key, storeCode: row.storeCode, storeName: row.storeName, addedAt: new Date().toISOString() },
    ]);
    setSalesChallengeExclusions((prev) => prev.filter((entry) => entry.key !== row.key));
    setSalesChallengeSearch("");
    setSalesChallengeDetailRows((prev) => prev.some((item) => item.key === row.key) ? prev.map((item) => item.key === row.key ? {...item,manual:true} : item) : [...prev,{...row,manual:true}].sort((a,b) => a.firstSaleDate.localeCompare(b.firstSaleDate) || a.storeName.localeCompare(b.storeName,"ko-KR")));
  }

  function removeSalesChallengeManual(key: string) {
    if (!isAdmin) return;
    setSalesChallengeManual((prev) => prev.filter((row) => row.key !== key));
  }

  function excludeSalesChallengeStore(row: SalesChallengeDetailRow) {
    if (!isAdmin) return;
    if (salesChallengeExcludedKeys.has(row.key)) return;
    if (!window.confirm(`${row.storeName} 거래처를 Sales Challenge 집계에서 제외할까요?\n실제 매출 데이터에는 영향을 주지 않습니다.`)) return;
    setSalesChallengeExclusions((prev) => [
      ...prev,
      { key: row.key, storeCode: row.storeCode, storeName: row.storeName, excludedAt: new Date().toISOString() },
    ]);
  }

  function restoreSalesChallengeStore(key: string) {
    if (!isAdmin) return;
    setSalesChallengeExclusions((prev) => prev.filter((row) => row.key !== key));
  }

  useEffect(() => {
    const standalone =
      window.matchMedia("(display-mode: standalone)").matches ||
      Boolean((navigator as Navigator & { standalone?: boolean }).standalone);
    setIsAppInstalled(standalone || window.localStorage.getItem("ablab_pwa_installed") === "1");

    if (!dashDate.startsWith(dashMonth)) setDashDate(monthEnd(dashMonth));
  }, [dashMonth, dashDate]);

  useEffect(() => {
    const media = window.matchMedia("(max-width: 767px)");
    const syncViewport = () => setIsMobile(media.matches);
    syncViewport();
    media.addEventListener("change", syncViewport);
    return () => media.removeEventListener("change", syncViewport);
  }, []);


  useEffect(() => {
    try {
      const saved = JSON.parse(window.localStorage.getItem("ablab_ui_preferences_v1") || "{}");
      if (Number.isFinite(Number(saved.fontPt))) setUiFontPt(Math.max(8, Math.min(14, Number(saved.fontPt))));
      else if (["small", "normal", "large"].includes(saved.fontSize)) setUiFontPt(saved.fontSize === "small" ? 8 : saved.fontSize === "large" ? 10 : 9);
      if (["compact", "normal", "roomy"].includes(saved.tableDensity)) setUiTableDensity(saved.tableDensity);
      if (["thin", "normal", "thick"].includes(saved.tableBorder)) setUiTableBorder(saved.tableBorder);
    } catch {
      // 저장값이 손상되었으면 기본값을 사용합니다.
    }
  }, []);

  useEffect(() => {
    try {
      window.localStorage.setItem(
        "ablab_ui_preferences_v1",
        JSON.stringify({ fontPt: uiFontPt, tableDensity: uiTableDensity, tableBorder: uiTableBorder }),
      );
    } catch {
      // 브라우저 저장소를 사용할 수 없는 환경에서는 현재 세션에만 적용합니다.
    }
  }, [uiFontPt, uiTableDensity, uiTableBorder]);

  useEffect(() => {
    if (isMobile) return;
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Enter") return;
      const target = event.target as HTMLInputElement | null;
      if (!target?.matches('input[data-est-amount="true"]')) return;
      const root = document.querySelector('.sales-report-root');
      if (!root) return;
      const inputs = Array.from(root.querySelectorAll<HTMLInputElement>('input[data-est-amount="true"]'))
        .filter((input) => !input.disabled && input.offsetParent !== null);
      const index = inputs.indexOf(target);
      if (index < 0) return;
      const nextIndex = event.shiftKey ? index - 1 : index + 1;
      if (nextIndex < 0 || nextIndex >= inputs.length) return;
      event.preventDefault();
      inputs[nextIndex].focus();
      inputs[nextIndex].select();
    };
    document.addEventListener("keydown", onKeyDown);
    return () => document.removeEventListener("keydown", onKeyDown);
  }, [isMobile, active]);

  useEffect(() => {
    if (isMobile) return;
    const root = document.querySelector<HTMLElement>('.sales-report-root');
    if (!root) return;
    const storageKey = 'ablab_column_widths_v1';
    const loadWidths = () => {
      try { return JSON.parse(window.localStorage.getItem(storageKey) || '{}') as Record<string, number>; }
      catch { return {}; }
    };
    const saveWidths = (value: Record<string, number>) => {
      try { window.localStorage.setItem(storageKey, JSON.stringify(value)); } catch {}
    };
    const itemProfitKey = (index: number) => `${active}::item-profit::${index}`;
    const syncItemProfitTableWidth = (table: HTMLTableElement) => {
      const cols = Array.from(table.querySelectorAll<HTMLTableColElement>('colgroup col[data-col-index]'));
      if (!cols.length) return;
      const total = cols.reduce((sum, col) => sum + (parseFloat(col.style.width || '0') || 0), 0);
      const viewport = table.parentElement?.clientWidth || 0;
      table.style.width = `${Math.max(total, viewport)}px`;
      table.style.minWidth = '100%';
    };
    const applyItemProfitWidth = (table: HTMLTableElement, index: number, width: number) => {
      const col = table.querySelector<HTMLTableColElement>(`col[data-col-index="${index}"]`);
      if (!col) return;
      const safe = Math.max(55, Math.min(520, width));
      col.style.width = `${safe}px`;
      syncItemProfitTableWidth(table);
    };
    const autoFitItemProfit = (table: HTMLTableElement, index: number) => {
      let maxWidth = 55;
      Array.from(table.tBodies).forEach((tbody) => {
        Array.from(tbody.rows).forEach((row) => {
          const cell = row.cells.item(index) as HTMLElement | null;
          if (!cell) return;
          maxWidth = Math.max(maxWidth, Math.ceil(cell.scrollWidth + 20));
        });
      });
      const width = Math.max(55, Math.min(520, maxWidth));
      applyItemProfitWidth(table, index, width);
      const widths = loadWidths(); widths[itemProfitKey(index)] = width; saveWidths(widths);
    };
    const headerForCell = (cell: HTMLTableCellElement) => {
      const table = cell.closest('table');
      if (!table) return null;
      const headerRow = table.tHead?.rows.item(table.tHead.rows.length - 1) || table.rows.item(0);
      return headerRow?.cells.item(cell.cellIndex) as HTMLTableCellElement | null;
    };
    const cellKey = (th: HTMLTableCellElement) => {
      const table = th.closest('table');
      if (!table) return '';
      const tables = Array.from(root.querySelectorAll('table'));
      const tableIndex = tables.indexOf(table);
      const label = (th.textContent || '').trim().replace(/\s+/g, ' ').slice(0, 60);
      return `${active}::${tableIndex}::${th.cellIndex}::${label}`;
    };
    const applyWidth = (th: HTMLTableCellElement, width: number) => {
      const table = th.closest('table');
      if (!table) return;
      const safe = Math.max(55, Math.min(520, width));
      Array.from(table.rows).forEach((row) => {
        const cell = row.cells.item(th.cellIndex) as HTMLElement | null;
        if (!cell) return;
        cell.style.width = `${safe}px`;
        cell.style.minWidth = `${safe}px`;
        cell.style.maxWidth = `${safe}px`;
      });
    };
    const autoFit = (th: HTMLTableCellElement) => {
      const table = th.closest('table');
      if (!table) return;
      let maxWidth = 55;
      Array.from(table.rows).forEach((row) => {
        const cell = row.cells.item(th.cellIndex) as HTMLElement | null;
        if (!cell) return;
        const previousWidth = cell.style.width;
        const previousMin = cell.style.minWidth;
        const previousMax = cell.style.maxWidth;
        cell.style.width = 'auto'; cell.style.minWidth = '0'; cell.style.maxWidth = 'none';
        maxWidth = Math.max(maxWidth, Math.ceil(cell.scrollWidth + 18));
        cell.style.width = previousWidth; cell.style.minWidth = previousMin; cell.style.maxWidth = previousMax;
      });
      const width = Math.max(55, Math.min(520, maxWidth));
      applyWidth(th, width);
      const widths = loadWidths(); widths[cellKey(th)] = width; saveWidths(widths);
    };
    const reapplySaved = () => {
      const widths = loadWidths();
      root.querySelectorAll<HTMLTableCellElement>('table thead th').forEach((th) => {
        if (th.closest('table.item-profit-table, table.item-master-settings-table')) return;
        const width = widths[cellKey(th)];
        if (width) applyWidth(th, width);
      });
      root.querySelectorAll<HTMLTableElement>('table.item-profit-table').forEach((table) => {
        table.querySelectorAll<HTMLTableColElement>('colgroup col[data-col-index]').forEach((col) => {
          const index = Number(col.dataset.colIndex);
          const width = widths[itemProfitKey(index)];
          if (width) col.style.width = `${Math.max(55, Math.min(520, width))}px`;
        });
        syncItemProfitTableWidth(table);
      });
    };
    reapplySaved();
    const observer = new MutationObserver(() => window.requestAnimationFrame(reapplySaved));
    observer.observe(root, { childList: true, subtree: true });

    let resizing: { th: HTMLTableCellElement; startX: number; startWidth: number; key: string } | null = null;
    let itemResizing: { table: HTMLTableElement; index: number; startX: number; startWidth: number; key: string } | null = null;
    const targetCell = (event: PointerEvent | MouseEvent) => (event.target as HTMLElement | null)?.closest('th,td') as HTMLTableCellElement | null;
    const nearRightEdge = (cell: HTMLTableCellElement, clientX: number) => { const rect = cell.getBoundingClientRect(); return rect.right - clientX <= 8 && clientX >= rect.right - 12; };
    const pointerMove = (event: PointerEvent) => {
      if (itemResizing) { applyItemProfitWidth(itemResizing.table, itemResizing.index, itemResizing.startWidth + event.clientX - itemResizing.startX); return; }
      if (resizing) { applyWidth(resizing.th, resizing.startWidth + event.clientX - resizing.startX); return; }
      const cell = targetCell(event);
      root.querySelectorAll<HTMLElement>('[data-resize-hover="1"]').forEach((node) => { if (node !== cell) { node.style.cursor=''; delete node.dataset.resizeHover; } });
      if (!cell || !root.contains(cell)) return;
      if (nearRightEdge(cell, event.clientX)) { cell.style.cursor='col-resize'; cell.dataset.resizeHover='1'; }
      else { cell.style.cursor=''; delete cell.dataset.resizeHover; }
    };
    const pointerDown = (event: PointerEvent) => {
      const cell = targetCell(event);
      if (!cell || !root.contains(cell) || !nearRightEdge(cell, event.clientX)) return;
      const itemTable = cell.closest('table.item-profit-table') as HTMLTableElement | null;
      if (itemTable && (cell.tagName === 'TD' || cell.dataset.colIndex !== undefined)) {
        const index = cell.dataset.colIndex !== undefined ? Number(cell.dataset.colIndex) : cell.cellIndex;
        event.preventDefault(); event.stopPropagation();
        itemResizing = { table: itemTable, index, startX: event.clientX, startWidth: cell.getBoundingClientRect().width, key: itemProfitKey(index) };
        document.body.style.userSelect='none'; document.body.style.cursor='col-resize';
        return;
      }
      const th = headerForCell(cell); if (!th || th.closest('table.item-profit-table')) return;
      event.preventDefault(); event.stopPropagation();
      resizing = { th, startX: event.clientX, startWidth: th.getBoundingClientRect().width, key: cellKey(th) };
      document.body.style.userSelect='none'; document.body.style.cursor='col-resize';
    };
    const pointerUp = () => {
      if (itemResizing) {
        const col = itemResizing.table.querySelector<HTMLTableColElement>(`col[data-col-index="${itemResizing.index}"]`);
        const widths = loadWidths(); widths[itemResizing.key] = Math.round(parseFloat(col?.style.width || String(itemResizing.startWidth))); saveWidths(widths);
        itemResizing = null; document.body.style.userSelect=''; document.body.style.cursor='';
        return;
      }
      if (!resizing) return;
      const widths = loadWidths(); widths[resizing.key] = Math.round(resizing.th.getBoundingClientRect().width); saveWidths(widths);
      resizing=null; document.body.style.userSelect=''; document.body.style.cursor='';
    };
    const doubleClick = (event: MouseEvent) => {
      const cell = targetCell(event);
      if (!cell || !root.contains(cell) || !nearRightEdge(cell, event.clientX)) return;
      const itemTable = cell.closest('table.item-profit-table') as HTMLTableElement | null;
      if (itemTable && (cell.tagName === 'TD' || cell.dataset.colIndex !== undefined)) {
        const index = cell.dataset.colIndex !== undefined ? Number(cell.dataset.colIndex) : cell.cellIndex;
        event.preventDefault(); event.stopPropagation(); autoFitItemProfit(itemTable, index);
        return;
      }
      const th = headerForCell(cell); if (!th || th.closest('table.item-profit-table')) return;
      event.preventDefault(); event.stopPropagation(); autoFit(th);
    };
    root.addEventListener('pointermove', pointerMove);
    root.addEventListener('pointerdown', pointerDown, true);
    root.addEventListener('dblclick', doubleClick, true);
    window.addEventListener('pointerup', pointerUp);
    return () => {
      observer.disconnect(); root.removeEventListener('pointermove', pointerMove); root.removeEventListener('pointerdown', pointerDown, true); root.removeEventListener('dblclick', doubleClick, true); window.removeEventListener('pointerup', pointerUp);
      document.body.style.userSelect=''; document.body.style.cursor='';
    };
  }, [isMobile, active]);

  useEffect(() => {
    const supported =
      "serviceWorker" in navigator &&
      "PushManager" in window &&
      "Notification" in window;
    setNotificationSupported(supported);
    if (!supported) return;

    navigator.serviceWorker.ready
      .then((registration) => registration.pushManager.getSubscription())
      .then((subscription) => setNotificationSubscribed(Boolean(subscription)))
      .catch(() => setNotificationSubscribed(false));
  }, []);

  async function ensurePushSubscription(options?: { requestPermission?: boolean }) {
    if (!notificationSupported) return false;

    const optedOut = window.localStorage.getItem(PUSH_OPT_OUT_KEY) === "1";
    if (optedOut && !options?.requestPermission) return false;

    let permission = Notification.permission;
    if (permission === "default" && options?.requestPermission) {
      permission = await Notification.requestPermission();
    }

    if (permission !== "granted") return false;

    const keyResponse = await fetch("/api/d1/push/public-key", { cache: "no-store" });
    if (!keyResponse.ok) throw new Error("푸시 공개키를 불러오지 못했습니다.");
    const { publicKey } = await keyResponse.json() as { publicKey: string };

    const registration = await navigator.serviceWorker.ready;
    const existing = await registration.pushManager.getSubscription();
    const subscription = existing || await registration.pushManager.subscribe({
      userVisibleOnly: true,
      applicationServerKey: urlBase64ToUint8Array(publicKey),
    });

    const response = await fetch("/api/d1/push/subscribe", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ subscription: subscription.toJSON() }),
    });
    if (!response.ok) throw new Error("알림 구독을 저장하지 못했습니다.");

    window.localStorage.removeItem(PUSH_OPT_OUT_KEY);
    setNotificationSubscribed(true);
    return true;
  }

  // 이미 알림 권한을 허용한 기기는 별도의 '알림 받기' 설정 없이 자동 등록합니다.
  // 사용자가 명시적으로 '알림 끄기'를 누른 기기는 다시 자동 등록하지 않습니다.
  useEffect(() => {
    if (!notificationSupported || Notification.permission !== "granted") return;
    if (window.localStorage.getItem(PUSH_OPT_OUT_KEY) === "1") return;

    ensurePushSubscription().catch((error) =>
      console.warn("푸시 자동 구독 확인 실패", error),
    );
  }, [notificationSupported]);

  // 권한이 아직 결정되지 않은 사용자는 사이트에서 첫 상호작용을 할 때
  // 브라우저의 알림 허용 창을 한 번 띄웁니다. 별도 설정 메뉴를 찾을 필요가 없습니다.
  useEffect(() => {
    if (!notificationSupported) return;
    if (Notification.permission !== "default") return;
    if (window.localStorage.getItem(PUSH_OPT_OUT_KEY) === "1") return;

    let handled = false;
    const requestOnFirstInteraction = () => {
      if (handled) return;
      handled = true;
      cleanup();

      ensurePushSubscription({ requestPermission: true }).catch((error) =>
        console.warn("푸시 자동 권한 요청 실패", error),
      );
    };

    const cleanup = () => {
      window.removeEventListener("pointerdown", requestOnFirstInteraction);
      window.removeEventListener("keydown", requestOnFirstInteraction);
    };

    window.addEventListener("pointerdown", requestOnFirstInteraction, { once: true });
    window.addEventListener("keydown", requestOnFirstInteraction, { once: true });

    return cleanup;
  }, [notificationSupported]);

  async function enableNotifications() {
    if (!notificationSupported || notificationBusy) return;
    setNotificationBusy(true);
    try {
      const enabled = await ensurePushSubscription({ requestPermission: true });
      if (!enabled) {
        alert("알림 권한이 허용되지 않았습니다. 브라우저 또는 앱 설정에서 알림을 허용해주세요.");
        return;
      }
      alert("업데이트 알림을 받도록 설정되었습니다.");
    } catch (error) {
      alert(error instanceof Error ? error.message : "알림 설정 중 오류가 발생했습니다.");
    } finally {
      setNotificationBusy(false);
    }
  }

  async function disableNotifications() {
    if (notificationBusy) return;
    setNotificationBusy(true);
    try {
      const registration = await navigator.serviceWorker.ready;
      const subscription = await registration.pushManager.getSubscription();
      if (subscription) {
        await fetch("/api/d1/push/subscribe", {
          method: "DELETE",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ endpoint: subscription.endpoint }),
        });
        await subscription.unsubscribe();
      }
      window.localStorage.setItem(PUSH_OPT_OUT_KEY, "1");
      setNotificationSubscribed(false);
      alert("업데이트 알림을 해제했습니다.");
    } catch {
      alert("알림 해제 중 오류가 발생했습니다.");
    } finally {
      setNotificationBusy(false);
    }
  }

  async function sendUpdateNotification() {
    if (!window.confirm(`${dashDate} 매출 업데이트 완료 알림을 발송할까요?`)) return;
    setNotificationBusy(true);
    try {
      const response = await fetch("/api/d1/push/notify", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ baseMonth: dashMonth, reportDate: dashDate, syncSlot: "manual" }),
      });
      const payload = await response.json() as { sent?: number; duplicate?: boolean; error?: string };
      if (!response.ok) throw new Error(payload.error || "알림 발송에 실패했습니다.");
      if (payload.duplicate) {
        alert("해당 기준일의 업데이트 완료 알림은 이미 발송되었습니다.");
      } else {
        alert(`업데이트 완료 알림을 ${Number(payload.sent || 0).toLocaleString("ko-KR")}개 기기에 발송했습니다.`);
      }
    } catch (error) {
      alert(error instanceof Error ? error.message : "알림 발송 중 오류가 발생했습니다.");
    } finally {
      setNotificationBusy(false);
    }
  }

  useEffect(() => {
    if (isMobile && active !== "대시보드" && active !== "매출현황" && active !== "품목현황") {
      setActive("대시보드");
    }
  }, [isMobile, active]);

  useEffect(() => {
    const headEntries: Array<[string, Record<string, string>]> = [
      ["link", { rel: "manifest", href: "/manifest.webmanifest" }],
      ["link", { rel: "apple-touch-icon", href: "/icons/icon-192.png" }],
      ["meta", { name: "theme-color", content: "#f97316" }],
      ["meta", { name: "mobile-web-app-capable", content: "yes" }],
      ["meta", { name: "apple-mobile-web-app-capable", content: "yes" }],
      ["meta", { name: "apple-mobile-web-app-status-bar-style", content: "default" }],
      ["meta", { name: "apple-mobile-web-app-title", content: "Sales Report" }],
    ];
    headEntries.forEach(([tag, attributes]) => {
      const selector = tag === "link"
        ? `link[rel="${attributes.rel}"]`
        : `meta[name="${attributes.name}"]`;
      let element = document.head.querySelector(selector) as HTMLElement | null;
      if (!element) {
        element = document.createElement(tag);
        document.head.appendChild(element);
      }
      Object.entries(attributes).forEach(([key, value]) => element?.setAttribute(key, value));
    });

    if ("serviceWorker" in navigator) {
      navigator.serviceWorker.register("/sw.js").catch(() => undefined);
    }

    const onBeforeInstallPrompt = (event: Event) => {
      event.preventDefault();
      setInstallPrompt(event as BeforeInstallPromptEvent);
    };
    const onAppInstalled = () => {
      setInstallPrompt(null);
      setIsAppInstalled(true);
      window.localStorage.setItem("ablab_pwa_installed", "1");
    };

    window.addEventListener("beforeinstallprompt", onBeforeInstallPrompt);
    window.addEventListener("appinstalled", onAppInstalled);
    return () => {
      window.removeEventListener("beforeinstallprompt", onBeforeInstallPrompt);
      window.removeEventListener("appinstalled", onAppInstalled);
    };
  }, []);

  async function installApp() {
    if (installPrompt) {
      await installPrompt.prompt();
      await installPrompt.userChoice;
      setInstallPrompt(null);
      return;
    }

    const standalone =
      window.matchMedia("(display-mode: standalone)").matches ||
      Boolean((navigator as Navigator & { standalone?: boolean }).standalone);
    if (standalone) {
      alert("이미 앱으로 설치되어 있습니다.");
      return;
    }

    const isIos = /iphone|ipad|ipod/i.test(navigator.userAgent);
    if (isIos) {
      setShowIosInstallGuide(true);
      return;
    }
    alert("브라우저 메뉴에서 ‘앱 설치’ 또는 ‘홈 화면에 추가’를 선택해주세요.");
  }

  useEffect(() => {
    const timer = window.setInterval(() => setEstNowMs(Date.now()), 30_000);
    return () => window.clearInterval(timer);
  }, []);

  const estEntryOpen = isEstEntryPeriodOpen(dashMonth, estAccessConfig, estNowMs);
  const estTemporaryUnlockOpen = isEstTemporaryUnlockOpen(dashMonth, estAccessConfig, estNowMs);

  function updateEstAccessConfig(patch: Partial<EstAccessConfig>) {
    setEstAccessConfig((prev) => ({
      ...prev,
      ...patch,
      updatedAt: new Date().toISOString(),
    }));
    setEstNowMs(Date.now());
  }

  function openEstTemporarily(mode: "30m" | "1h" | "3h" | "today" | "manual") {
    if (!isAdmin) return;
    if (estUnlockTargets.length === 0) return alert("잠금을 해제할 담당자를 선택해주세요.");
    const now = new Date();
    let until: string | null = null;
    let manualUnlock = false;
    if (mode === "manual") {
      manualUnlock = true;
    } else if (mode === "today") {
      const seoulToday = todayInSeoul();
      until = new Date(`${seoulToday}T23:59:59+09:00`).toISOString();
    } else {
      const minutes = mode === "30m" ? 30 : mode === "1h" ? 60 : 180;
      until = new Date(now.getTime() + minutes * 60_000).toISOString();
    }

    setEstAccessConfig((prev) => {
      const next: EstAccessConfig = { ...prev, managerUnlocks: { ...(prev.managerUnlocks || {}) }, updatedAt: new Date().toISOString() };
      if (estUnlockTargets.includes("ALL")) {
        next.temporaryUnlockMonth = dashMonth;
        next.temporaryUnlockUntil = until;
        next.manualUnlock = manualUnlock;
      } else {
        estUnlockTargets.forEach((manager) => {
          next.managerUnlocks![manager] = { month: dashMonth, until, manual: manualUnlock };
        });
      }
      return next;
    });
    setEstNowMs(Date.now());
  }

  function lockEstNow(manager?: string) {
    if (!isAdmin) return;
    if (manager) {
      setEstAccessConfig((prev) => {
        const managerUnlocks = { ...(prev.managerUnlocks || {}) };
        delete managerUnlocks[manager];
        return { ...prev, managerUnlocks, updatedAt: new Date().toISOString() };
      });
    } else {
      updateEstAccessConfig({
        temporaryUnlockMonth: null,
        temporaryUnlockUntil: null,
        manualUnlock: false,
      });
    }
    setEstNowMs(Date.now());
  }

  const canAccessEstEntry = true;

  const tg = useMemo(
    () => getTimeGone(dashMonth, dashDate, timeConfigs),
    [dashMonth, dashDate, timeConfigs],
  );
  const allMenus: { label: MainMenuLabel; order: string }[] = [
    { label: "EST 입력", order: "0" },
    { label: "대시보드", order: "1" },
    { label: "매출현황", order: "2" },
    { label: "거래처별 상세", order: "3" },
    { label: "품목분석", order: "4" },
    { label: "월초관리", order: "5" },
  ];
  const openMenus = allMenus.filter((menu) => menuVisibility[menu.label] !== false);
  const menus = isAdmin ? allMenus : openMenus;
  const displayedMenus = isMobile
    ? allMenus.filter((menu) => menu.label === "대시보드" || menu.label === "매출현황")
    : menus;

  useEffect(() => {
    if (isAdmin || isMobile) return;
    if (!openMenus.some((menu) => menu.label === active))
      setActive(openMenus[0]?.label || "EST 입력");
  }, [isAdmin, isMobile, active, menuVisibility]);

  const toggleMenuVisibility = (label: MainMenuLabel) => {
    const currentlyOpen = menuVisibility[label] !== false;
    if (currentlyOpen && openMenus.length === 1) {
      alert("최소 한 개의 카테고리는 열어두어야 합니다.");
      return;
    }
    setMenuVisibility((prev) => ({ ...prev, [label]: !currentlyOpen }));
  };

  async function adminLogin() {
    const password = window.prompt("관리자 비밀번호를 입력하세요.");
    if (password !== null && await hashAdminPassword(password) === adminPasswordHash) {
      setIsAdmin(true);
      alert("관리자 모드로 전환되었습니다.");
    } else if (password !== null) {
      alert("비밀번호가 올바르지 않습니다.");
    }
  }

  async function changeAdminPassword() {
    const currentPassword = window.prompt("현재 관리자 비밀번호를 입력하세요.");
    if (currentPassword === null) return;
    if (await hashAdminPassword(currentPassword) !== adminPasswordHash) {
      alert("현재 비밀번호가 올바르지 않습니다.");
      return;
    }
    const nextPassword = window.prompt("새 관리자 비밀번호를 입력하세요. (6자 이상)");
    if (nextPassword === null) return;
    if (nextPassword.length < 6) {
      alert("새 비밀번호는 6자 이상으로 입력해주세요.");
      return;
    }
    const confirmedPassword = window.prompt("새 관리자 비밀번호를 한 번 더 입력하세요.");
    if (confirmedPassword === null) return;
    if (nextPassword !== confirmedPassword) {
      alert("새 비밀번호가 서로 일치하지 않습니다.");
      return;
    }
    setAdminPasswordHash(await hashAdminPassword(nextPassword));
    alert("관리자 비밀번호가 변경되었습니다.");
  }

  return (
    <main
      className="sales-report-root h-screen overflow-hidden bg-white text-black"
      data-active={active}
            data-table-density={uiTableDensity}
      data-table-border={uiTableBorder}
      style={{ fontFamily: '"Malgun Gothic", "맑은 고딕", sans-serif', ["--body-font-pt" as string]: `${uiFontPt}pt` }}
    >
      {isMobile && (
        <header className="mobile-app-header sticky top-0 z-[90] border-b border-slate-100 bg-white">
          <div className="flex h-[58px] items-center justify-between gap-3 px-4">
            <div className="flex min-w-0 items-center gap-2">
              <span className="flex items-end gap-[2px]" aria-hidden="true">
                <i className="block h-2 w-1.5 rounded-sm bg-blue-500" />
                <i className="block h-3.5 w-1.5 rounded-sm bg-blue-500" />
                <i className="block h-5 w-1.5 rounded-sm bg-blue-600" />
              </span>
              <span className="truncate text-[16px] font-black tracking-tight text-slate-900">Sales Report</span>
            </div>
            <button
              type="button"
              aria-label="알림"
              onClick={() => {
                if (!notificationSupported || notificationBusy) return;
                if (notificationSubscribed) disableNotifications();
                else enableNotifications();
              }}
              className="relative flex h-10 w-10 items-center justify-end text-slate-700"
            >
              <span className="text-[20px]">♧</span>
              {notificationSubscribed && <span className="absolute right-0 top-0.5 flex h-4 min-w-4 items-center justify-center rounded-full bg-red-500 px-1 text-[9px] font-black text-white">2</span>}
            </button>
          </div>
        </header>
      )}

      {!isMobile && (
        <header className="desktop-info-header sticky top-0 z-40 border-b border-slate-200 bg-white">
          <div className="flex h-[62px] items-center gap-5 px-5 pl-[78px]">
            <div className="flex shrink-0 items-center gap-2 border-r border-slate-200 pr-5">
              <span className="flex items-end gap-[2px]" aria-hidden="true">
                <i className="block h-2 w-1.5 rounded-sm bg-blue-500" />
                <i className="block h-3.5 w-1.5 rounded-sm bg-blue-500" />
                <i className="block h-5 w-1.5 rounded-sm bg-blue-600" />
              </span>
              <span className="text-[16px] font-black tracking-tight text-slate-900">Sales Report</span>
            </div>

            <div className="flex min-w-0 flex-1 items-center gap-0">
              <label className="relative min-w-[128px] border-r border-slate-200 px-4">
                <span className="block text-[9px] font-bold text-slate-500">기준년월</span>
                <input
                  type="month"
                  value={dashMonth}
                  onChange={(e) => setDashMonth(e.target.value)}
                  className="mt-0.5 w-[108px] border-0 bg-transparent p-0 text-[12px] font-black text-slate-900 outline-none"
                />
              </label>
              <label className="relative min-w-[130px] border-r border-slate-200 px-4">
                <span className="block text-[9px] font-bold text-slate-500">기준일</span>
                <input
                  type="date"
                  value={dashDate}
                  min={monthStart(dashMonth)}
                  max={monthEnd(dashMonth)}
                  onChange={(e) => setDashDate(e.target.value)}
                  className="mt-0.5 w-[112px] border-0 bg-transparent p-0 text-[12px] font-black text-slate-900 outline-none"
                />
              </label>
              <div className="min-w-[96px] border-r border-slate-200 px-4">
                <div className="text-[9px] font-bold uppercase text-slate-500">TIME GONE</div>
                <div className="mt-0.5 text-[13px] font-black text-blue-600">{pct(tg.timeGoneRate)}</div>
              </div>
              <div className="min-w-[76px] border-r border-slate-200 px-4">
                <div className="text-[9px] font-bold text-slate-500">총일수</div>
                <div className="mt-0.5 text-[13px] font-black text-slate-900">{tg.totalDays}일</div>
              </div>
              <div className="min-w-[82px] border-r border-slate-200 px-4">
                <div className="text-[9px] font-bold text-slate-500">진행일수</div>
                <div className="mt-0.5 text-[13px] font-black text-slate-900">{tg.progressedDays}일</div>
              </div>
              <div className="min-w-[76px] border-r border-slate-200 px-4">
                <div className="text-[9px] font-bold text-slate-500">잔여일수</div>
                <div className="mt-0.5 text-[13px] font-black text-slate-900">{tg.remainingDays}일</div>
              </div>
              <div className="relative ml-2 shrink-0">
                <button type="button" onClick={() => setUiSettingsOpen((value) => !value)} className="h-9 rounded-xl border border-slate-300 bg-white px-3 text-[11px] font-black text-slate-700 hover:bg-slate-50">⚙ 화면 설정</button>
                {uiSettingsOpen && (
                  <div className="absolute left-0 top-[42px] z-[160] w-[310px] rounded-2xl border border-slate-200 bg-white p-4 text-left shadow-2xl">
                    <div className="flex items-center justify-between"><h3 className="font-black text-slate-900">화면 보기 설정</h3><button type="button" onClick={() => setUiSettingsOpen(false)} className="rounded-lg px-2 py-1 font-black text-slate-500 hover:bg-slate-100">×</button></div>
                    <div className="mt-4 space-y-4">
                      <div>
                        <div className="mb-1.5 font-extrabold text-slate-500">표/본문 글씨 크기</div>
                        <div className="flex items-center gap-2">
                          <button type="button" onClick={() => setUiFontPt((value) => Math.max(8, value - 1))} className="h-9 w-9 rounded-lg border border-slate-300 bg-white font-black">−</button>
                          <select value={uiFontPt} onChange={(event) => setUiFontPt(Number(event.target.value))} className="h-9 flex-1 rounded-lg border border-slate-300 bg-white px-3 font-black">
                            {[8,9,10,11,12,13,14].map((pt) => <option key={pt} value={pt}>{pt}pt</option>)}
                          </select>
                          <button type="button" onClick={() => setUiFontPt((value) => Math.min(14, value + 1))} className="h-9 w-9 rounded-lg border border-slate-300 bg-white font-black">+</button>
                        </div>
                        <div className="mt-1 text-slate-400">※ 상단 정보바는 11pt로 고정됩니다.</div>
                      </div>
                      <div><div className="mb-1.5 font-extrabold text-slate-500">표 간격</div><div className="grid grid-cols-3 gap-1">{([['compact','좁게'],['normal','기본'],['roomy','넓게']] as const).map(([value,label]) => <button key={value} type="button" onClick={() => setUiTableDensity(value)} className={`h-8 rounded-lg border font-bold ${uiTableDensity === value ? 'border-blue-500 bg-blue-50 text-blue-700' : 'border-slate-300 bg-white text-slate-600'}`}>{label}</button>)}</div></div>
                      <div><div className="mb-1.5 font-extrabold text-slate-500">표 테두리</div><div className="grid grid-cols-3 gap-1">{([['thin','얇게'],['normal','기본'],['thick','굵게']] as const).map(([value,label]) => <button key={value} type="button" onClick={() => setUiTableBorder(value)} className={`h-8 rounded-lg border font-bold ${uiTableBorder === value ? 'border-blue-500 bg-blue-50 text-blue-700' : 'border-slate-300 bg-white text-slate-600'}`}>{label}</button>)}</div></div>
                      <div className="rounded-xl bg-slate-50 p-3 font-semibold leading-5 text-slate-500">표 안쪽 세로선을 드래그하면 컬럼 너비를 조절할 수 있고, 더블클릭하면 내용에 맞춰 자동 조절됩니다.</div>
                      <button type="button" onClick={() => { try { window.localStorage.removeItem('ablab_column_widths_v1'); } catch {} document.querySelectorAll<HTMLElement>('.sales-report-root table th, .sales-report-root table td').forEach((cell) => { cell.style.width=''; cell.style.minWidth=''; cell.style.maxWidth=''; }); }} className="h-9 w-full rounded-lg border border-slate-300 bg-white font-black text-slate-700 hover:bg-slate-50">컬럼 너비 초기화</button>
                    </div>
                  </div>
                )}
              </div>
            </div>

            <div className="flex shrink-0 items-center gap-3">


              <div className="flex shrink-0 items-center gap-1"><button type="button" onClick={() => { setChallengeManage(false); setChallengeRequested(false); setSalesChallengeModalOpen(true); }} className="rounded-md border border-slate-300 bg-white px-2 py-1.5 text-[11px] font-bold text-slate-600 hover:bg-slate-50">🏆 이전 챌린지</button>
                <button type="button" onClick={() => setNextChallengeOpen(true)} className="rounded-md bg-slate-800 px-2 py-1.5 text-[11px] font-bold text-white">{nextChallenge?.name ? `🚀 ${nextChallenge.name}` : "🚀 NEW CHALLENGE"}</button>
              </div>
              <button
                type="button"
                onClick={requestLatestEcountSync}
                disabled={ecountSyncRequesting || ecountSyncBusy(ecountSyncState)}
                className="flex min-w-[116px] items-center justify-center gap-2 rounded-xl border border-slate-200 bg-slate-50 px-4 py-2 text-[12px] font-black text-slate-800 transition hover:bg-slate-100 disabled:cursor-not-allowed disabled:opacity-60"
                title={
                  ecountSyncState?.status === "RUNNING" && ecountSyncState.claimedBy
                    ? `${ecountSyncState.claimedBy} PC에서 동기화 중`
                    : "ECOUNT 최신 데이터를 즉시 Sales Report에 반영합니다."
                }
              >
                <span className="text-[17px] leading-none">↻</span>
                <span>{ecountSyncBusy(ecountSyncState) || ecountSyncRequesting ? "동기화 중" : "동기화"}</span>
              </button>
              <div className="min-w-[108px] leading-tight">
                <div className={`text-[9px] font-extrabold ${ecountSyncState?.status === "FAILED" ? "text-red-600" : ecountSyncBusy(ecountSyncState) ? "text-amber-600" : "text-slate-500"}`}>
                  {ecountSyncLoading ? "상태 확인 중" : ecountSyncStatusLabel(ecountSyncState)}
                </div>
                <div className="mt-0.5 whitespace-nowrap text-[9px] font-semibold text-slate-400">
                  {formatSyncTime(ecountSyncState?.lastSuccessAt)}
                </div>
              </div>
            </div>
          </div>
        </header>
      )}


      {!isMobile && nextChallengeOpen && <div className="fixed inset-0 z-[210] flex items-center justify-center bg-black/45 p-5" onMouseDown={() => setNextChallengeOpen(false)}><div role="dialog" aria-modal="true" onMouseDown={event => event.stopPropagation()} className="w-full max-w-lg rounded-2xl bg-slate-900 p-8 text-center text-white"><button type="button" onClick={() => setNextChallengeOpen(false)} className="float-right text-sm">닫기 ×</button><div className="mt-8 text-xs tracking-widest text-slate-400">ABLAB · NEXT MISSION</div>{nextChallenge ? <><h2 className="my-6 text-2xl font-black">{nextChallenge.name}</h2><p>{nextChallenge.start} ~ {nextChallenge.end}</p><p className="mt-4">{nextChallenge.goal} · {nextChallenge.actual.toLocaleString()} / {nextChallenge.target.toLocaleString()} ({Math.round(nextChallenge.actual/nextChallenge.target*100)}%)</p><p className="mt-2">{nextChallenge.reward}</p></> : <><div className="my-6 text-5xl font-black">?</div><h2 className="text-2xl font-black">TO BE CONTINUED...</h2><p className="mt-3 text-sm text-slate-300">우리의 다음 도전을 기대해 주세요.</p></>}</div></div>}
      {!isMobile && salesChallengeModalOpen && !challengeManage && <div className="fixed inset-0 z-[210] flex items-center justify-center bg-black/45 p-5" onMouseDown={() => setSalesChallengeModalOpen(false)}><div role="dialog" aria-modal="true" onMouseDown={e=>e.stopPropagation()} className="max-h-[82vh] w-full max-w-lg overflow-auto rounded-2xl bg-white p-5 shadow-xl"><button className="float-right text-xs" onClick={()=>setSalesChallengeModalOpen(false)}>닫기 ×</button><h2 className="text-lg font-black">🏆 이전 챌린지</h2><details className="mt-4 rounded-xl border p-3"><summary className="cursor-pointer font-bold">2026.08 ~ 2026.12 · <span className="whitespace-nowrap">{challengeArchive?.count ?? 0} / 50개 <span style={{color:(challengeArchive?.count??0)>=50?"#15803d":(challengeArchive?.count??0)>=35?"#ca8a04":(challengeArchive?.count??0)>=20?"#ea580c":"#dc2626"}}>({Math.round((challengeArchive?.count??0)/50*100)}%)</span></span></summary><h3 className="my-4 text-center font-black text-emerald-700">{challengeArchive?.count ?? 0} / 50개 ({Math.round((challengeArchive?.count??0)/50*100)}%)</h3><p className="mb-3 text-center text-xs">신규 매장 확보 · {challengeArchive?.count ?? 0}개 등록</p>{!challengeArchive && <p className="text-center text-xs text-slate-500">관리에서 저장한 기록이 없습니다.</p>}{[...(challengeArchive?.rows ?? [])].sort((a,b)=>a.storeName.localeCompare(b.storeName,"ko-KR")).map((row,i)=><div key={row.key} className={`flex gap-4 px-3 py-2 text-sm ${i%2 ? "bg-slate-50" : "bg-white"}`}><span>{i+1}</span><span>{row.storeName}</span></div>)}</details></div></div>}

      {!isMobile && (
        <aside className="group fixed bottom-0 left-0 top-[62px] z-[80] w-[58px] overflow-hidden border-r border-slate-200 bg-white transition-all duration-200 hover:w-[210px]">
          <div className="flex h-full flex-col py-3">
            <div className="mb-2 flex h-9 items-center px-4 text-xl font-black text-slate-500">☰<span className="ml-4 whitespace-nowrap text-xs font-black text-slate-800 opacity-0 transition-opacity group-hover:opacity-100">메뉴</span></div>
            <nav className="space-y-1 px-2">
              {displayedMenus.map((m) => (
                <button key={m.label} type="button" onClick={() => setActive(m.label)} className={`flex h-10 w-full items-center rounded-xl px-2 transition ${active === m.label ? "bg-blue-50 text-blue-700" : "text-slate-600 hover:bg-slate-50"}`}>
                  <span className={`flex h-7 w-7 shrink-0 items-center justify-center rounded-lg text-[12px] font-black ${active === m.label ? "bg-blue-600 text-white" : "border border-slate-300 bg-white text-slate-600"}`}>{m.order}</span>
                  <span className="ml-3 whitespace-nowrap text-xs font-black opacity-0 transition-opacity group-hover:opacity-100">{m.label === "월초관리" ? "관리" : m.label}</span>
                </button>
              ))}
            </nav>

            <div className="mt-auto border-t border-slate-100 px-2 pt-3">
              {isAdmin ? (
                <div className="space-y-1">

                  <button type="button" onClick={() => setEstSettingsOpen(true)} className="flex h-9 w-full items-center rounded-xl px-2 text-slate-600 hover:bg-slate-50">
                    <span className="flex h-7 w-7 shrink-0 items-center justify-center text-[15px]">🔐</span>
                    <span className="ml-3 whitespace-nowrap text-[11px] font-black opacity-0 transition-opacity group-hover:opacity-100">EST 권한 설정</span>
                  </button>
                  <button type="button" onClick={() => setProfitAlertSettingsOpen(true)} className="flex h-9 w-full items-center rounded-xl px-2 text-slate-600 hover:bg-slate-50">
                    <span className="flex h-7 w-7 shrink-0 items-center justify-center text-[15px]">⚠</span>
                    <span className="ml-3 whitespace-nowrap text-[11px] font-black opacity-0 transition-opacity group-hover:opacity-100">이익률 알림 설정</span>
                  </button>
                  {accessAdminEmail && (
                    <button type="button" onClick={() => { setAdminUsersOpen(true); void loadAdminUsers(); }} className="flex h-9 w-full items-center rounded-xl px-2 text-slate-600 hover:bg-slate-50">
                      <span className="flex h-7 w-7 shrink-0 items-center justify-center text-[15px]">👥</span>
                      <span className="ml-3 whitespace-nowrap text-[11px] font-black opacity-0 transition-opacity group-hover:opacity-100">관리자 계정 설정</span>
                    </button>
                  )}
                  <button type="button" onClick={() => setMenuSettingsOpen(true)} className="flex h-9 w-full items-center rounded-xl px-2 text-slate-600 hover:bg-slate-50">
                    <span className="flex h-7 w-7 shrink-0 items-center justify-center text-[15px]">⚙</span>
                    <span className="ml-3 whitespace-nowrap text-[11px] font-black opacity-0 transition-opacity group-hover:opacity-100">공개 설정</span>
                  </button>
                  {accessAdminEmail && (
                    <div className="px-2 py-1 text-center text-[9px] font-semibold text-emerald-700" title={accessAdminEmail}>
                      Microsoft 관리자 인증 완료
                    </div>
                  )}
                  <button type="button" onClick={changeAdminPassword} className="flex h-9 w-full items-center rounded-xl px-2 text-slate-600 hover:bg-slate-50">
                    <span className="flex h-7 w-7 shrink-0 items-center justify-center text-[14px]">⌘</span>
                    <span className="ml-3 whitespace-nowrap text-[11px] font-black opacity-0 transition-opacity group-hover:opacity-100">비밀번호 변경</span>
                  </button>
                  <button type="button" onClick={() => { setIsAdmin(false); setActive(openMenus[0]?.label || "EST 입력"); }} className="flex h-9 w-full items-center rounded-xl px-2 text-slate-600 hover:bg-slate-50">
                    <span className="flex h-7 w-7 shrink-0 items-center justify-center text-[15px]">⇥</span>
                    <span className="ml-3 whitespace-nowrap text-[11px] font-black opacity-0 transition-opacity group-hover:opacity-100">관리자 모드 해제</span>
                  </button>
                </div>
              ) : (
                <button type="button" onClick={adminLogin} className="flex h-10 w-full items-center rounded-xl px-2 text-slate-600 transition hover:bg-slate-50">
                  <span className="flex h-7 w-7 shrink-0 items-center justify-center text-[16px]">⇥</span>
                  <span className="ml-3 whitespace-nowrap text-[11px] font-black opacity-0 transition-opacity group-hover:opacity-100">관리자 로그인</span>
                </button>
              )}
            </div>
          </div>
        </aside>
      )}

      {showIosInstallGuide && (
        <div className="fixed inset-0 z-[220] flex items-end justify-center bg-black/45 p-3 sm:items-center" onMouseDown={() => setShowIosInstallGuide(false)}>
          <div className="w-full max-w-sm rounded-2xl bg-white p-5 shadow-2xl" onMouseDown={(event) => event.stopPropagation()}>
            <div className="flex items-start justify-between gap-3">
              <div>
                <h2 className="text-base font-extrabold text-slate-900">iPhone 홈 화면에 설치</h2>
                <p className="mt-2 text-sm leading-6 text-slate-600">Safari 하단의 공유 버튼을 누른 다음 <b>홈 화면에 추가</b>를 선택해주세요.</p>
              </div>
              <button type="button" onClick={() => setShowIosInstallGuide(false)} className="min-h-11 min-w-11 rounded-xl text-xl font-bold text-slate-500 hover:bg-slate-100">×</button>
            </div>
            <button type="button" onClick={() => setShowIosInstallGuide(false)} className="mt-4 min-h-12 w-full rounded-xl bg-orange-500 px-4 py-3 text-sm font-extrabold text-white">확인</button>
          </div>
        </div>
      )}

      {estSettingsOpen && isAdmin && (
        <div className="fixed inset-0 z-[210] flex items-center justify-center bg-black/40 p-4" onMouseDown={() => setEstSettingsOpen(false)}>
          <div className="w-full max-w-xl rounded-2xl border border-slate-200 bg-white p-5 shadow-2xl" onMouseDown={(event) => event.stopPropagation()}>
            <div className="flex items-start justify-between gap-3">
              <div>
                <h2 className="text-lg font-extrabold text-slate-900">EST 입력 권한 설정</h2>
                <p className="mt-1 text-xs font-semibold text-slate-500">이 설정은 공유되어 모든 PC에 동일하게 적용됩니다.</p>
              </div>
              <button type="button" onClick={() => setEstSettingsOpen(false)} className="rounded-lg px-2 py-1 text-lg font-bold text-slate-500 hover:bg-slate-100">×</button>
            </div>

            <div className="mt-4 rounded-xl border border-slate-200 bg-slate-50 p-4">
              <div className="flex items-center justify-between gap-3">
                <div>
                  <div className="text-xs font-bold text-slate-500">{dashMonth} 현재 상태</div>
                  <div className={`mt-1 text-sm font-extrabold ${estEntryOpen ? "text-emerald-700" : "text-red-600"}`}>
                    {estEntryOpen ? "🔓" : "🔒"} {estAccessStatusText(dashMonth, estAccessConfig, estNowMs)}
                  </div>
                </div>
                {estTemporaryUnlockOpen && (
                  <button type="button" onClick={lockEstNow} className="rounded-xl bg-slate-800 px-3 py-2 text-xs font-extrabold text-white hover:bg-slate-900">지금 다시 잠그기</button>
                )}
              </div>
            </div>

            <div className="mt-4 grid grid-cols-2 gap-3">
              <label className="text-xs font-bold text-slate-600">입력 시작일
                <select value={estAccessConfig.startDay} onChange={(e) => updateEstAccessConfig({ startDay: Number(e.target.value) })} className="mt-1 w-full rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm font-bold">
                  {Array.from({ length: 31 }, (_, i) => i + 1).map((day) => <option key={day} value={day}>{day}일</option>)}
                </select>
              </label>
              <label className="text-xs font-bold text-slate-600">입력 종료일
                <select value={estAccessConfig.endDay} onChange={(e) => updateEstAccessConfig({ endDay: Number(e.target.value) })} className="mt-1 w-full rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm font-bold">
                  {Array.from({ length: 31 }, (_, i) => i + 1).map((day) => <option key={day} value={day}>{day}일</option>)}
                </select>
              </label>
            </div>

            <div className="mt-4 rounded-xl border border-amber-200 bg-amber-50 p-4">
              <div className="text-sm font-extrabold text-slate-900">자동 잠금 시점</div>
              <div className="mt-3 grid grid-cols-3 gap-2">
                <label className="text-xs font-bold text-slate-600">일
                  <select value={estAccessConfig.lockDay} onChange={(e) => updateEstAccessConfig({ lockDay: Number(e.target.value) })} className="mt-1 w-full rounded-xl border border-amber-300 bg-white px-2 py-2 text-sm font-bold">
                    {Array.from({ length: 31 }, (_, i) => i + 1).map((day) => <option key={day} value={day}>{day}일</option>)}
                  </select>
                </label>
                <label className="text-xs font-bold text-slate-600">시
                  <select value={estAccessConfig.lockHour} onChange={(e) => updateEstAccessConfig({ lockHour: Number(e.target.value) })} className="mt-1 w-full rounded-xl border border-amber-300 bg-white px-2 py-2 text-sm font-bold">
                    {Array.from({ length: 24 }, (_, i) => i).map((hour) => <option key={hour} value={hour}>{String(hour).padStart(2, "0")}시</option>)}
                  </select>
                </label>
                <label className="text-xs font-bold text-slate-600">분
                  <select value={estAccessConfig.lockMinute} onChange={(e) => updateEstAccessConfig({ lockMinute: Number(e.target.value) })} className="mt-1 w-full rounded-xl border border-amber-300 bg-white px-2 py-2 text-sm font-bold">
                    {Array.from({ length: 60 }, (_, i) => i).map((minute) => <option key={minute} value={minute}>{String(minute).padStart(2, "0")}분</option>)}
                  </select>
                </label>
              </div>
              <p className="mt-2 text-[11px] font-semibold leading-5 text-amber-800">입력 가능 기간 안이더라도 자동 잠금 시점이 먼저 도래하면 EST 입력이 잠깁니다.</p>
            </div>

            <div className="mt-4">
              <div className="text-sm font-extrabold text-slate-900">관리자 임시 잠금 해제</div>
              <p className="mt-1 text-[11px] font-semibold text-slate-500">선택한 기준월({dashMonth})에만 적용됩니다. 시간이 끝나면 자동으로 다시 잠깁니다.</p>
              <div className="mt-3 flex flex-wrap gap-2">
                {["ALL", ...managerConfigs.filter((item) => item.active).sort((a,b) => a.order-b.order).map((item) => item.name.trim().toUpperCase())].filter((value, index, list) => list.indexOf(value) === index).map((manager) => {
                  const checked = estUnlockTargets.includes(manager);
                  return (
                    <label key={manager} className={`flex cursor-pointer items-center gap-1.5 rounded-lg border px-2.5 py-1.5 text-xs font-extrabold ${checked ? "border-blue-300 bg-blue-50 text-blue-700" : "border-slate-200 bg-white text-slate-600"}`}>
                      <input type="checkbox" checked={checked} onChange={(event) => {
                        if (manager === "ALL") {
                          setEstUnlockTargets(event.target.checked ? ["ALL"] : []);
                          return;
                        }
                        setEstUnlockTargets((prev) => {
                          const withoutAll = prev.filter((item) => item !== "ALL");
                          return event.target.checked ? [...withoutAll, manager] : withoutAll.filter((item) => item !== manager);
                        });
                      }} className="h-3.5 w-3.5" />
                      {manager === "ALL" ? "전체" : manager}
                    </label>
                  );
                })}
              </div>
              <div className="mt-3 grid grid-cols-2 gap-2 sm:grid-cols-5">
                <button type="button" onClick={() => openEstTemporarily("30m")} className="rounded-xl border border-emerald-200 bg-emerald-50 px-2 py-2 text-xs font-extrabold text-emerald-800 hover:bg-emerald-100">30분</button>
                <button type="button" onClick={() => openEstTemporarily("1h")} className="rounded-xl border border-emerald-200 bg-emerald-50 px-2 py-2 text-xs font-extrabold text-emerald-800 hover:bg-emerald-100">1시간</button>
                <button type="button" onClick={() => openEstTemporarily("3h")} className="rounded-xl border border-emerald-200 bg-emerald-50 px-2 py-2 text-xs font-extrabold text-emerald-800 hover:bg-emerald-100">3시간</button>
                <button type="button" onClick={() => openEstTemporarily("today")} className="rounded-xl border border-emerald-200 bg-emerald-50 px-2 py-2 text-xs font-extrabold text-emerald-800 hover:bg-emerald-100">오늘까지</button>
                <button type="button" onClick={() => openEstTemporarily("manual")} className="rounded-xl border border-blue-200 bg-blue-50 px-2 py-2 text-xs font-extrabold text-blue-800 hover:bg-blue-100">수동 해제</button>
              </div>
              {((Object.entries(estAccessConfig.managerUnlocks || {}) as [string, EstManagerUnlock][]).some(([, value]) => value.month === dashMonth)) && (
                <div className="mt-3 space-y-1">
                  {(Object.entries(estAccessConfig.managerUnlocks || {}) as [string, EstManagerUnlock][]).filter(([, value]) => value.month === dashMonth).map(([manager, unlock]) => (
                    <div key={manager} className="flex items-center justify-between rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs">
                      <span className="font-extrabold text-slate-700">{manager} · {unlock.manual ? "수동 잠금 전까지" : unlock.until ? `${new Intl.DateTimeFormat("ko-KR", { timeZone: "Asia/Seoul", hour: "2-digit", minute: "2-digit", hour12: false }).format(new Date(unlock.until))}까지` : "잠금"}</span>
                      <button type="button" onClick={() => lockEstNow(manager)} className="rounded-md border border-slate-300 px-2 py-1 font-bold text-slate-600 hover:bg-slate-50">다시 잠그기</button>
                    </div>
                  ))}
                </div>
              )}
            </div>

            <div className="mt-4 rounded-xl border border-violet-200 bg-violet-50/50 p-4">
              <div className="flex items-center justify-between gap-2"><div className="text-sm font-extrabold text-slate-900">담당자 이니셜 관리</div><button type="button" onClick={()=>setShowHiddenEstAliases(v=>!v)} className="rounded border border-violet-200 bg-white px-2 py-1 text-[11px] font-bold text-violet-700">{showHiddenEstAliases?'일반 목록 보기':'숨긴 담당자 보기'}</button></div>
              <p className="mt-1 text-[11px] font-semibold text-slate-500">표시하지 않을 이름은 숨길 수 있습니다. 이카운트에서 가져온 이전 담당자 매핑은 보존되며, 필요한 경우 복원할 수 있습니다.</p>
              <div className="mt-3 max-h-44 space-y-2 overflow-auto pr-1">
                {managerAliases.filter(alias=>showHiddenEstAliases ? alias.hiddenFromEstSettings : !alias.hiddenFromEstSettings).map((alias) => (
                  <div key={alias.koreanName} className="grid grid-cols-[1fr_110px_54px] items-center gap-2">
                    <div className="rounded-lg bg-white px-3 py-2 text-xs font-bold text-slate-700">{alias.koreanName}</div>
                    <input
                      value={alias.initial}
                      onChange={(event) => {
                        const nextInitial = event.target.value.toUpperCase().replace(/[^A-Z0-9_-]/g, "").slice(0, 8);
                        setManagerAliases((prev) => prev.map((item) => item.koreanName === alias.koreanName ? { ...item, initial: nextInitial } : item));
                      }}
                      className="h-9 rounded-lg border border-violet-200 bg-white px-2 text-center text-xs font-extrabold uppercase text-violet-700 outline-none focus:border-violet-500"
                      aria-label={`${alias.koreanName} 담당자 이니셜`}
                    />
                    <button type="button" onClick={()=>{
                      if (!alias.hiddenFromEstSettings && !window.confirm(`${alias.koreanName} 이름을 EST 이니셜 관리 목록에서 숨길까요?\n매출 원본이나 기존 거래처 담당자 정보는 삭제되지 않습니다.`)) return;
                      setManagerAliases(previous=>previous.map(item=>item.koreanName===alias.koreanName?{...item,hiddenFromEstSettings:!item.hiddenFromEstSettings}:item));
                    }} className={`h-9 rounded-lg border px-1 text-[11px] font-bold ${alias.hiddenFromEstSettings?'border-blue-200 bg-blue-50 text-blue-700':'border-red-200 bg-white text-red-600'}`}>{alias.hiddenFromEstSettings?'복원':'숨김'}</button>
                  </div>
                ))}
              </div>
            </div>

            <div className="mt-5 flex gap-2">
              <button type="button" onClick={() => { setEstAccessConfig(DEFAULT_EST_ACCESS_CONFIG); setEstNowMs(Date.now()); }} className="flex-1 rounded-xl border border-slate-300 bg-white px-4 py-2.5 text-sm font-extrabold text-slate-700 hover:bg-slate-50">기본값 복원</button>
              <button type="button" onClick={() => setEstSettingsOpen(false)} className="flex-1 rounded-xl bg-orange-500 px-4 py-2.5 text-sm font-extrabold text-white hover:bg-orange-600">설정 완료</button>
            </div>
          </div>
        </div>
      )}

      {profitAlertSettingsOpen && isAdmin && (
        <div className="fixed inset-0 z-[215] flex items-center justify-center bg-black/40 p-4" onMouseDown={() => setProfitAlertSettingsOpen(false)}>
          <div className="max-h-[88vh] w-full max-w-3xl overflow-y-auto rounded-2xl border border-slate-200 bg-white p-5 shadow-2xl" onMouseDown={(event) => event.stopPropagation()}>
            <div className="flex items-start justify-between gap-3">
              <div>
                <h2 className="text-lg font-extrabold text-slate-900">이익률 알림 설정</h2>
                <p className="mt-1 text-xs font-semibold text-slate-500">규칙별로 기준 이익률, 적용 채널, 표시할 화면을 선택할 수 있습니다. 채널을 선택하지 않으면 전체 채널에 적용됩니다. 매장/비매장에 서로 다른 기준을 적용하려면 규칙을 각각 만들어 채널을 선택하세요. 설정은 공유되어 모든 PC에 동일하게 적용됩니다.</p>
              </div>
              <button type="button" onClick={() => setProfitAlertSettingsOpen(false)} className="rounded-lg px-2 py-1 text-lg font-bold text-slate-500 hover:bg-slate-100">×</button>
            </div>

            <div className="mt-4 flex items-center justify-between gap-3">
              <div className="text-xs font-bold text-slate-500">등록된 규칙 {profitAlertRules.length}개</div>
              <button
                type="button"
                onClick={() => setProfitAlertRules((prev) => [...prev, {
                  id: `profit-alert-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
                  name: `이익률 알림 ${prev.length + 1}`,
                  enabled: true,
                  operator: "lt",
                  threshold: 10,
                  locations: ["salesStatus"],
                  channels: [],
                  tone: "red",
                }])}
                className="rounded-xl bg-blue-600 px-3 py-2 text-xs font-extrabold text-white hover:bg-blue-700"
              >
                + 알림 규칙 추가
              </button>
            </div>

            <div className="mt-3 space-y-3">
              {profitAlertRules.length === 0 && (
                <div className="rounded-xl border border-dashed border-slate-300 bg-slate-50 px-4 py-8 text-center text-sm font-semibold text-slate-500">
                  아직 이익률 알림 규칙이 없습니다. 필요한 규칙만 추가해서 사용하세요.
                </div>
              )}
              {profitAlertRules.map((rule, index) => (
                <div key={rule.id} className="rounded-xl border border-slate-200 bg-slate-50/70 p-4">
                  <div className="flex flex-wrap items-center gap-2">
                    <input
                      value={rule.name}
                      onChange={(event) => setProfitAlertRules((prev) => prev.map((item) => item.id === rule.id ? { ...item, name: event.target.value } : item))}
                      className="min-w-[180px] flex-1 rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm font-extrabold text-slate-800"
                      aria-label={`이익률 알림 ${index + 1} 규칙명`}
                    />
                    <label className="flex items-center gap-2 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-bold text-slate-700">
                      <input type="checkbox" checked={rule.enabled} onChange={(event) => setProfitAlertRules((prev) => prev.map((item) => item.id === rule.id ? { ...item, enabled: event.target.checked } : item))} />
                      사용
                    </label>
                    <button type="button" onClick={() => setProfitAlertRules((prev) => prev.filter((item) => item.id !== rule.id))} className="rounded-lg border border-red-200 bg-white px-3 py-2 text-xs font-extrabold text-red-600 hover:bg-red-50">삭제</button>
                  </div>

                  <div className="mt-3 grid gap-2 sm:grid-cols-[150px_1fr_120px]">
                    <select value={rule.operator} onChange={(event) => setProfitAlertRules((prev) => prev.map((item) => item.id === rule.id ? { ...item, operator: event.target.value as ProfitAlertOperator } : item))} className="rounded-lg border border-slate-300 bg-white px-2 py-2 text-xs font-bold">
                      <option value="lt">미만</option>
                      <option value="lte">이하</option>
                      <option value="gt">초과</option>
                      <option value="gte">이상</option>
                      <option value="between">구간</option>
                    </select>
                    <div className="flex items-center gap-2">
                      <input type="number" step="0.1" value={rule.threshold} onChange={(event) => setProfitAlertRules((prev) => prev.map((item) => item.id === rule.id ? { ...item, threshold: Number(event.target.value) } : item))} className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-right text-xs font-bold" />
                      <span className="text-xs font-bold text-slate-500">%</span>
                      {rule.operator === "between" && (
                        <>
                          <span className="text-xs font-bold text-slate-400">~</span>
                          <input type="number" step="0.1" value={rule.thresholdMax ?? rule.threshold} onChange={(event) => setProfitAlertRules((prev) => prev.map((item) => item.id === rule.id ? { ...item, thresholdMax: Number(event.target.value) } : item))} className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-right text-xs font-bold" />
                          <span className="text-xs font-bold text-slate-500">%</span>
                        </>
                      )}
                    </div>
                    <select value={rule.tone} onChange={(event) => setProfitAlertRules((prev) => prev.map((item) => item.id === rule.id ? { ...item, tone: event.target.value as ProfitAlertTone } : item))} className="rounded-lg border border-slate-300 bg-white px-2 py-2 text-xs font-bold">
                      <option value="red">빨강 경고</option>
                      <option value="amber">주황 주의</option>
                      <option value="green">초록 강조</option>
                    </select>
                  </div>

                  <div className="mt-3">
                    <div className="mb-2 flex items-center gap-2 text-[11px] font-extrabold text-slate-500">
                      <span>적용 채널</span>
                      <span className="font-semibold text-slate-400">선택 없음 = 전체</span>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      {["매장", "비매장"].map((channel) => {
                        const checked = (rule.channels || []).includes(channel);
                        return (
                          <label key={channel} className={`flex cursor-pointer items-center gap-1.5 rounded-lg border px-2.5 py-1.5 text-xs font-extrabold ${checked ? "border-violet-300 bg-violet-50 text-violet-700" : "border-slate-200 bg-white text-slate-600"}`}>
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={(event) => setProfitAlertRules((prev) => prev.map((item) => {
                                if (item.id !== rule.id) return item;
                                const currentChannels = item.channels || [];
                                const nextChannels = event.target.checked
                                  ? Array.from(new Set([...currentChannels, channel]))
                                  : currentChannels.filter((value) => value !== channel);
                                return { ...item, channels: nextChannels };
                              }))}
                            />
                            {channel}
                          </label>
                        );
                      })}
                      <button
                        type="button"
                        onClick={() => setProfitAlertRules((prev) => prev.map((item) => item.id === rule.id ? { ...item, channels: [] } : item))}
                        className={`rounded-lg border px-2.5 py-1.5 text-xs font-extrabold ${(rule.channels || []).length === 0 ? "border-slate-500 bg-slate-800 text-white" : "border-slate-200 bg-white text-slate-600 hover:bg-slate-50"}`}
                      >
                        전체 채널
                      </button>
                    </div>
                  </div>

                  <div className="mt-3">
                    <div className="mb-2 text-[11px] font-extrabold text-slate-500">표시 위치</div>
                    <div className="flex flex-wrap gap-2">
                      {(Object.keys(PROFIT_ALERT_LOCATION_LABELS) as ProfitAlertLocation[]).map((location) => {
                        const checked = rule.locations.includes(location);
                        return (
                          <label key={location} className={`flex cursor-pointer items-center gap-1.5 rounded-lg border px-2.5 py-1.5 text-xs font-extrabold ${checked ? "border-blue-300 bg-blue-50 text-blue-700" : "border-slate-200 bg-white text-slate-600"}`}>
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={(event) => setProfitAlertRules((prev) => prev.map((item) => {
                                if (item.id !== rule.id) return item;
                                const nextLocations = event.target.checked
                                  ? Array.from(new Set([...item.locations, location]))
                                  : item.locations.filter((value) => value !== location);
                                return { ...item, locations: nextLocations };
                              }))}
                            />
                            {PROFIT_ALERT_LOCATION_LABELS[location]}
                          </label>
                        );
                      })}
                    </div>
                  </div>
                </div>
              ))}
            </div>

            <div className="mt-5 flex gap-2">
              <button type="button" onClick={() => setProfitAlertRules([])} className="flex-1 rounded-xl border border-slate-300 bg-white px-4 py-2.5 text-sm font-extrabold text-slate-700 hover:bg-slate-50">전체 규칙 초기화</button>
              <button type="button" onClick={() => setProfitAlertSettingsOpen(false)} className="flex-1 rounded-xl bg-orange-500 px-4 py-2.5 text-sm font-extrabold text-white hover:bg-orange-600">설정 완료</button>
            </div>
          </div>
        </div>
      )}

      {adminUsersOpen && Boolean(accessAdminEmail) && isAdmin && (
        <div className="fixed inset-0 z-[220] flex items-center justify-center bg-black/40 p-4" onMouseDown={() => setAdminUsersOpen(false)}>
          <div className="w-full max-w-xl max-h-[85vh] overflow-y-auto rounded-2xl border border-slate-200 bg-white p-5 shadow-2xl" onMouseDown={(event) => event.stopPropagation()}>
            <div className="flex items-center justify-between gap-3">
              <div>
                <h2 className="text-lg font-extrabold text-slate-900">관리자 계정 설정</h2>
                <p className="mt-1 text-xs text-slate-500">Microsoft 365 계정별 자동 관리자 로그인 권한 관리</p>
              </div>
              <button type="button" onClick={() => setAdminUsersOpen(false)} className="rounded-lg px-2 py-1 text-xl text-slate-500 hover:bg-slate-100">×</button>
            </div>
            {adminUsersError && <div role="alert" className="mt-3 rounded-lg border border-red-200 bg-red-50 p-3 text-xs font-semibold text-red-700">{adminUsersError}</div>}
            <div className="mt-4 space-y-2">
              {adminUsersLoading ? <p className="text-xs text-slate-500">관리자 목록 불러오는 중...</p> : adminUsersRows.map((row) => (
                <div key={row.email} className="flex items-center justify-between gap-2 rounded-xl border border-slate-200 px-3 py-2">
                  <div className="min-w-0">
                    <p className="break-all text-xs font-bold text-slate-800">{row.email}</p>
                    <p className="text-[10px] text-slate-400">등록: {row.created_at ? new Date(row.created_at).toLocaleString("ko-KR") : "-"}</p>
                  </div>
                  <button type="button" disabled={adminUsersBusy || adminUsersRows.length <= 1} onClick={() => void changeAdminUser("remove",row.email)} className="shrink-0 rounded-lg border border-red-200 px-3 py-1.5 text-xs font-bold text-red-700 hover:bg-red-50 disabled:opacity-40">제외</button>
                </div>
              ))}
            </div>
            <div className="mt-4 flex gap-2">
              <input type="email" value={adminUsersInput} onChange={(event) => setAdminUsersInput(event.target.value)} placeholder="직원 이메일@ablabkorea.com" className="min-w-0 flex-1 rounded-lg border border-slate-300 px-3 py-2 text-xs outline-none focus:border-orange-400" />
              <button type="button" disabled={adminUsersBusy || !adminUsersInput.trim()} onClick={() => void changeAdminUser("add",adminUsersInput)} className="shrink-0 rounded-lg bg-orange-500 px-4 py-2 text-xs font-extrabold text-white hover:bg-orange-600 disabled:opacity-40">관리자 추가</button>
            </div>
            <p className="mt-2 text-[11px] text-slate-500">Cloudflare Access에서 사이트 접속이 허용된 회사 계정만 로그인할 수 있습니다. 마지막 관리자 1명은 제외할 수 없습니다.</p>
            <details className="mt-4 rounded-lg border border-slate-200 p-3">
              <summary className="cursor-pointer text-xs font-bold text-slate-700">최근 권한 변경 이력</summary>
              <div className="mt-2 max-h-32 space-y-1 overflow-y-auto">
                {adminUsersAudit.length ? adminUsersAudit.map((item,index) => (
                  <p key={`${item.email}-${item.created_at}-${index}`} className="break-all text-[11px] text-slate-600">{new Date(item.created_at).toLocaleString("ko-KR")} · {item.actor} · {item.email} {item.action === "add" ? "추가" : "제외"}</p>
                )) : <p className="text-xs text-slate-400">아직 변경 이력이 없습니다.</p>}
              </div>
            </details>
          </div>
        </div>
      )}

      {menuSettingsOpen && isAdmin && (
        <div className="fixed inset-0 z-[200] flex items-center justify-center bg-black/40 p-4" onMouseDown={() => setMenuSettingsOpen(false)}>
          <div className="w-full max-w-md rounded-2xl border border-slate-200 bg-white p-5 shadow-2xl" onMouseDown={(event) => event.stopPropagation()}>
            <div className="flex items-start justify-between gap-3">
              <div>
                <h2 className="text-lg font-extrabold text-slate-900">카테고리 공개 설정</h2>
              </div>
              <button type="button" onClick={() => setMenuSettingsOpen(false)} className="rounded-lg px-2 py-1 text-lg font-bold text-slate-500 hover:bg-slate-100">×</button>
            </div>
            <div className="mt-4 space-y-2">
              {allMenus.map((menu) => {
                const opened = menuVisibility[menu.label] !== false;
                return (
                  <label key={menu.label} className="flex cursor-pointer items-center justify-between rounded-xl border border-slate-200 px-4 py-3 hover:bg-slate-50">
                    <span className="text-sm font-bold text-slate-800">{menu.order}. {menu.label}</span>
                    <span className="flex items-center gap-2 text-xs font-extrabold">
                      <span className={opened ? "text-emerald-700" : "text-slate-500"}>{opened ? "열림" : "닫힘"}</span>
                      <input type="checkbox" checked={opened} onChange={() => toggleMenuVisibility(menu.label)} className="h-5 w-5 rounded border-slate-300 text-orange-500" />
                    </span>
                  </label>
                );
              })}
            </div>
            <button type="button" onClick={() => setMenuSettingsOpen(false)} className="mt-4 w-full rounded-xl bg-orange-500 px-4 py-2.5 text-sm font-extrabold text-white hover:bg-orange-600">설정 완료</button>
          </div>
        </div>
      )}

      <section className={`flex h-[calc(100vh-62px)] min-w-0 flex-col overflow-hidden p-4 pb-10 lg:p-5 lg:pb-10 ${!isMobile ? "ml-[58px]" : ""}`}>
        <style jsx global>{`
          .sales-report-root table th,
          .sales-report-root table td,
          .sales-report-root table input,
          .sales-report-root table select,
          .sales-report-root .metric-black { color: #000 !important; }
          .sales-report-root table th,
          .sales-report-root table td { border-color: #e5e7eb !important; }

          /* 거래처별 상세: 홀수는 기존 흰색, 짝수는 옅은 회색. 강조 색상 행은 보존. */
          .sales-report-root[data-active="거래처별 상세"] table tbody > tr:nth-child(even):not(.bg-amber-50):not(.bg-red-50):not(.bg-yellow-50):not(.bg-orange-50):not(.bg-emerald-50) {
            background-color: #f8fafc;
          }

          /* 임원·전사 공유용 표 헤더: 색은 분류만 돕고 숫자보다 먼저 보이지 않도록 절제합니다. */
          .sales-report-root[data-active="매출현황"] table thead th,
          .sales-report-root[data-active="거래처별 상세"] table thead th,
          .sales-report-root[data-active="품목분석"] table thead th {
            border-width: 1px !important;
            border-style: solid !important;
            border-color: #e5e7eb !important;
            border-radius: 0 !important;
            color: #111827 !important;
            font-weight: 700;
            background-clip: border-box !important;
            box-shadow: inset 0 -1px 0 rgba(148, 163, 184, 0.18) !important;
          }

          .sales-report-root[data-active="대시보드"] table.dashboard-comparison-table > thead > tr > th {
            position: relative !important;
            color: #ffffff !important;
            background-color: #1e293b !important;
            border-color: #475569 !important;
            -webkit-text-fill-color: #ffffff !important;
            opacity: 1 !important;
            visibility: visible !important;
          }
          .sales-report-root[data-active="대시보드"] table.dashboard-comparison-table > thead > tr > th::before,
          .sales-report-root[data-active="대시보드"] table.dashboard-comparison-table > thead > tr > th::after {
            content: none !important;
            display: none !important;
          }
          .sales-report-root[data-active="대시보드"] table.dashboard-comparison-table .dashboard-comparison-header-label {
            position: relative !important;
            z-index: 10 !important;
            display: block !important;
            color: #ffffff !important;
            -webkit-text-fill-color: #ffffff !important;
            opacity: 1 !important;
            visibility: visible !important;
          }

          /* 표 섹션 제목은 색 대신 간격과 타이포그래피로 위계를 만듭니다. */
          .sales-report-root[data-active="대시보드"] h2,
          .sales-report-root[data-active="대시보드"] h3,
          .sales-report-root[data-active="매출현황"] h2,
          .sales-report-root[data-active="매출현황"] h3,
          .sales-report-root[data-active="거래처별 상세"] h2,
          .sales-report-root[data-active="거래처별 상세"] h3,
          .sales-report-root[data-active="품목분석"] h2,
          .sales-report-root[data-active="품목분석"] h3 {
            color: #111827;
            letter-spacing: -0.01em;
          }

          /* 모든 카테고리 공통: 표 내부 스크롤 시 고정 헤더 뒤로 본문이 비치지 않도록 처리 */
          .sales-report-root .overflow-auto:has(table) {
            position: relative;
            isolation: isolate;
            background: #fff;
            overscroll-behavior: contain;
            scrollbar-gutter: stable;
          }
          .sales-report-root table {
            position: relative;
            background: #fff;
          }
          .sales-report-root table thead {
            position: relative;
            z-index: 70;
          }
          .sales-report-root table thead tr {
            position: relative;
            z-index: 70;
          }
          .sales-report-root table thead th {
            opacity: 1 !important;
            background-clip: border-box !important;
            isolation: isolate;
            box-shadow: inset 0 -1px 0 #e5e7eb, 0 1px 2px rgba(15, 23, 42, 0.04);
          }
          .sales-report-root table thead th::before {
            content: "";
            position: absolute;
            inset: 0;
            z-index: -1;
            background: inherit;
            pointer-events: none;
          }
          .sales-report-root table thead th::after {
            content: "";
            position: absolute;
            left: -1px;
            right: -1px;
            bottom: -1px;
            height: 2px;
            z-index: 2;
            background: #e5e7eb;
            pointer-events: none;
          }
          .sales-report-root table tbody {
            position: relative;
            z-index: 1;
          }
          .sales-report-root table tr.sticky > th,
          .sales-report-root table tr.sticky > td {
            opacity: 1 !important;
            background-clip: border-box !important;
            box-shadow: inset 0 -1px 0 #e5e7eb, 0 1px 2px rgba(15, 23, 42, 0.04);
          }
          .sales-report-root table tr.sticky > th::before,
          .sales-report-root table tr.sticky > td::before {
            content: "";
            position: absolute;
            inset: 0;
            z-index: -1;
            background: inherit;
            pointer-events: none;
          }
          .sales-report-root[data-active="매출현황"] .sales-status-table > tbody > tr.sales-status-even > td.bg-white,
          .sales-report-root[data-active="매출현황"] .sales-status-table > tbody > tr.sales-status-even > td:not([class*="bg-"]) { background-color: #f8fafc !important; }
          /* 매출현황 2단 헤더: 품목분석과 동일하게 상단 그룹과 하단 세부 헤더 사이 구분선 표시 */
          .sales-report-root .sales-status-table thead tr:first-child th {
            height: 31px;
            min-height: 31px;
            padding-top: 0 !important;
            padding-bottom: 0 !important;
            box-shadow: none !important;
          }
          .sales-report-root .sales-status-table thead tr:first-child th:not([rowspan]) {
            border-bottom: 1px solid #d7dee7 !important;
            box-shadow: inset 0 -1px 0 #d7dee7 !important;
          }
          .sales-report-root .sales-status-table thead tr:first-child th::after {
            display: none !important;
          }
          .sales-report-root .sales-status-table thead tr:nth-child(2) th {
            top: 31px !important;
            border-top: 1px solid #cbd5e1 !important;
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.06) !important;
          }
          .sales-report-root .sales-status-table thead tr:nth-child(2) th::before {
            top: 0;
          }
          .sales-report-root .sales-status-table thead tr:nth-child(2) th::after {
            bottom: -1px;
          }

          /* 거래처별 상세 2단 헤더: 품목분석과 동일하게 상단 그룹과 하단 세부 헤더 사이 구분선 표시 */
          .sales-report-root .connected-two-tier thead tr:first-child th {
            height: 37px;
            min-height: 37px;
            box-shadow: none !important;
            text-align: center !important;
          }
          .sales-report-root .connected-two-tier thead tr:first-child th:not([rowspan]) {
            border-bottom: 1px solid #d7dee7 !important;
            box-shadow: inset 0 -1px 0 #d7dee7 !important;
          }
          .sales-report-root .connected-two-tier thead tr:first-child th::after {
            display: none !important;
          }
          .sales-report-root .connected-two-tier thead tr:nth-child(2) th {
            top: 37px !important;
            border-top: 1px solid #cbd5e1 !important;
            text-align: center !important;
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.06) !important;
          }
          .sales-report-root .connected-two-tier thead tr:nth-child(2) th::before {
            top: 0;
          }
          .sales-report-root .connected-two-tier thead th,
          .sales-report-root .connected-two-tier thead button {
            text-align: center !important;
            justify-content: center !important;
          }
          /* 2단 헤더 기간 그룹 구분선: sticky 위치는 유지하고 그룹 경계만 또렷하게 표시 */
          .sales-report-root .period-group-start {
            border-left: 2px solid #cbd5e1 !important;
          }
          .sales-report-root .period-subgroup-start {
            border-left: 2px solid #d7dee8 !important;
          }
          /* 매출현황: 헤더만 고정하고 본문만 스크롤 */
          .sales-report-root .sales-status-scroll {
            position: relative;
            height: clamp(300px, calc(100vh - 430px), 600px);
            overflow-y: auto;
            overflow-x: hidden;
            scrollbar-gutter: stable;
            overscroll-behavior: contain;
            background: #fff;
            isolation: isolate;
          }
          .sales-report-root .sales-status-table {
            border-collapse: separate !important;
            border-spacing: 0 !important;
            background: #fff;
          }
          .sales-report-root .sales-status-table thead th {
            opacity: 1 !important;
            background-clip: border-box !important;
            transform: translateZ(0);
          }
          .sales-report-root .sales-status-table tbody > tr > td {
            position: relative;
            z-index: 1;
          }
          /* 품목분석 손익요약: 헤더·SUBTOTAL·본문을 하나의 table/colgroup으로 렌더링 */
          .sales-report-root .item-profit-scroll {
            position: relative;
            height: clamp(420px, calc(100vh - 315px), 720px);
            overflow-y: auto;
            overflow-x: auto;
            scrollbar-gutter: stable;
            background: #fff;
            isolation: isolate;
          }
          .sales-report-root .item-profit-table {
            width: 1650px;
            min-width: 100%;
            table-layout: fixed;
            border-collapse: separate;
            border-spacing: 0;
            font-size: 12px;
            background: #fff;
          }
          .sales-report-root .item-profit-table th,
          .sales-report-root .item-profit-table td {
            box-sizing: border-box;
            border-right: 1px solid #e5e7eb !important;
            border-bottom: 1px solid #e5e7eb !important;
            border-top: 0 !important;
            border-left: 0 !important;
            vertical-align: middle;
          }
          .sales-report-root .item-profit-table tr > :first-child {
            border-left: 1px solid #e5e7eb !important;
          }
          .sales-report-root .item-profit-table thead tr:first-child > th {
            border-top: 1px solid #e5e7eb !important;
          }
          /* 품목분석 헤더 + SUBTOTAL 전체를 하나의 고정 헤더 그룹으로 묶습니다.
             매출현황 상단 헤더처럼 세로 스크롤 시 통째로 움직이지 않습니다. */
          .sales-report-root .item-profit-table thead {
            position: sticky !important;
            top: 0 !important;
            z-index: 80 !important;
            background: #fff !important;
            box-shadow: 0 2px 0 0 #cbd5e1;
            transform: translateZ(0);
          }
          .sales-report-root .item-profit-table thead th {
            position: relative !important;
            top: auto !important;
            z-index: 1 !important;
            background-clip: border-box !important;
            opacity: 1 !important;
            overflow: hidden;
          }
          .sales-report-root .item-profit-table thead tr:nth-child(1) th {
            height: 34px;
          }
          .sales-report-root .item-profit-table thead tr:nth-child(2) th {
            height: 44px;
          }
          .sales-report-root .item-profit-table thead tr:nth-child(3) th {
            height: 34px;
            background: #fff8dc !important;
            border-radius: 0 !important;
            box-shadow: inset 0 1px 0 #e5e7eb, 0 2px 0 #cbd5e1 !important;
          }
          .sales-report-root .item-profit-table thead th[rowspan="2"] {
            height: 78px;
          }
          .sales-report-root .item-profit-table thead th::before,
          .sales-report-root .item-profit-table thead th::after {
            display: none !important;
            content: none !important;
          }
          .sales-report-root .item-profit-table .subtotal-label {
            padding-left: 16px !important;
            text-align: left !important;
            letter-spacing: 0.01em;
          }
          .sales-report-root .item-profit-table .subtotal-number,
          .sales-report-root .item-profit-table .item-profit-number-cell {
            padding-right: 12px !important;
            text-align: right !important;
          }
          .sales-report-root .item-profit-table tbody {
            position: relative;
            z-index: 1;
          }
          .sales-report-root .item-profit-table tbody td {
            position: relative;
            z-index: 1;
            height: 40px;
            padding: 8px;
            font-size: 12px;
          }
          .sales-report-root .item-profit-table .item-profit-category-cell {
            padding-left: 4px !important;
            padding-right: 4px !important;
            font-size: 11px !important;
            letter-spacing: -0.02em;
          }
          .sales-report-root .item-profit-table .item-name-cell {
            overflow: hidden;
            white-space: normal;
            word-break: keep-all;
            overflow-wrap: anywhere;
            line-height: 1.35;
          }
          .sales-report-root .item-profit-table .item-name-two-line {
            display: -webkit-box;
            -webkit-box-orient: vertical;
            -webkit-line-clamp: 2;
            overflow: hidden;
            white-space: normal;
            line-height: 1.35;
            max-height: 2.7em;
          }

          /* 대시보드 EST 카드: 담당자별 매출요약의 EST 계열과 동일한 색상 */
          .sales-report-root .est-summary-card {
            border-color: #f2d675 !important;
            background: #fffdf2 !important;
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.06) !important;
          }

          .sales-report-root[data-table-density="compact"] table th,
          .sales-report-root[data-table-density="compact"] table td { padding-top: 4px !important; padding-bottom: 4px !important; }
          .sales-report-root[data-table-density="roomy"] table th,
          .sales-report-root[data-table-density="roomy"] table td { padding-top: 11px !important; padding-bottom: 11px !important; }
          .sales-report-root[data-table-border="thin"] table th,
          .sales-report-root[data-table-border="thin"] table td { border-width: 1px !important; }
          .sales-report-root[data-table-border="thick"] table th,
          .sales-report-root[data-table-border="thick"] table td { border-width: 2px !important; }
          /* 상단 정보바는 사용자의 본문 글씨 설정과 분리해 11pt로 고정합니다. */
          .sales-report-root .desktop-info-header,
          .sales-report-root .desktop-info-header * { font-size: 11pt !important; }
          /* 사용자가 선택한 pt는 PC 본문/표/입력 컨트롤에만 적용합니다. */
          @media (min-width: 768px) {
            .sales-report-root > section table th,
            .sales-report-root > section table td,
            .sales-report-root > section input,
            .sales-report-root > section select,
            .sales-report-root > section textarea,
            .sales-report-root > section button:not(.text-lg):not(.text-xl),
            .sales-report-root > section label { font-size: var(--body-font-pt, 9pt) !important; }
          }

          @media (min-width: 768px) {
            .sales-report-root[data-active="대시보드"] > section {
              background: #f8fafc !important;
              padding-top: 1rem !important;
            }
            .sales-report-root[data-active="대시보드"] .dashboard-comparison-table tbody td {
              color: #0f172a !important;
            }
            .sales-report-root[data-active="대시보드"] .dashboard-comparison-table tbody td.text-blue-600 {
              color: #2563eb !important;
            }
            .sales-report-root[data-active="대시보드"] .dashboard-comparison-table tbody td.text-emerald-600 {
              color: #16a34a !important;
            }
            .sales-report-root .mobile-header-actions {
              flex-wrap: wrap !important;
              justify-content: flex-end;
              overflow: visible !important;
            }
            .sales-report-root .sync-control,
            .sales-report-root .install-app-button,
            .sales-report-root .notification-button {
              flex: 0 0 auto;
            }
            .sales-report-root {
              display: flex;
              min-width: 1180px;
              flex-direction: column;
            }
            .sales-report-root > header {
              flex: 0 0 auto;
            }
            .sales-report-root > section {
              height: 0 !important;
              min-height: 0;
              flex: 1 1 auto;
              padding-bottom: 0.5rem !important;
            }
            .sales-report-root[data-active="EST 입력"] > section,
            .sales-report-root[data-active="대시보드"] > section,
            .sales-report-root[data-active="매출현황"] > section,
            .sales-report-root[data-active="거래처별 상세"] > section,
            .sales-report-root[data-active="품목분석"] > section {
              overflow-y: auto !important;
              scrollbar-gutter: stable;
            }
            .sales-report-root .sales-status-scroll,
            .sales-report-root .item-profit-scroll,
            .sales-report-root [class*="h-[clamp(300px"] {
              height: max(420px, calc(100dvh - 385px)) !important;
              max-height: none !important;
            }
            .sales-report-root[data-active="품목분석"] .item-profit-scroll {
              height: max(500px, calc(100dvh - 305px)) !important;
              max-height: none !important;
              overflow-x: auto !important;
            }
            .sales-report-root[data-active="EST 입력"] .overflow-y-auto,
            .sales-report-root[data-active="대시보드"] .overflow-auto,
            .sales-report-root[data-active="거래처별 상세"] .overflow-auto,
            .sales-report-root[data-active="품목분석"] .overflow-auto {
              scrollbar-gutter: stable;
            }
            .sales-report-root table {
              max-width: 100%;
            }
            .sales-report-root table th,
            .sales-report-root table td {
              box-sizing: border-box;
              overflow: hidden;
              text-overflow: ellipsis;
            }
            .sales-report-root table th[title],
            .sales-report-root table td[title] {
              cursor: help;
            }
            .sales-report-root .desktop-end-marker {
              min-height: 42px;
            }
          }

          @media (max-width: 767px) {
            html, body {
              min-width: 0 !important;
              overflow-x: hidden;
              overscroll-behavior-y: none;
            }
            .sales-report-root {
              display: flex;
              flex-direction: column;
              height: 100dvh !important;
              min-height: 100dvh;
              padding-bottom: env(safe-area-inset-bottom);
            }
            .sales-report-root > header {
              flex: 0 0 auto;
              padding-top: env(safe-area-inset-top);
            }
            .sales-report-root > header > div {
              gap: 0.65rem !important;
              padding: 0.65rem 0.75rem !important;
            }
            .sales-report-root > header > div > div {
              min-width: 0;
              width: 100%;
            }
            .sales-report-root .mobile-main-nav {
              width: 100%;
              flex-wrap: nowrap !important;
              gap: 0.4rem !important;
              overflow-x: auto;
              padding: 0.2rem 0 0.35rem;
              scrollbar-width: none;
              scroll-snap-type: x proximity;
              -webkit-overflow-scrolling: touch;
            }
            .sales-report-root .mobile-main-nav::-webkit-scrollbar {
              display: none;
            }
            .sales-report-root .mobile-main-nav button {
              flex: 0 0 auto;
              min-height: 42px;
              padding-left: 0.85rem !important;
              padding-right: 0.85rem !important;
              scroll-snap-align: start;
            }
            .sales-report-root .install-app-button {
              margin-left: auto;
              min-height: 42px;
            }
            .sales-report-root > section {
              height: 0 !important;
              min-height: 0;
              flex: 1 1 auto;
              overflow-x: hidden !important;
              overflow-y: auto !important;
              padding: 0.75rem 0.75rem calc(1.25rem + env(safe-area-inset-bottom)) !important;
              -webkit-overflow-scrolling: touch;
            }
            .sales-report-root .mobile-period-bar {
              box-sizing: border-box;
              min-height: 54px;
              scrollbar-width: none;
              -webkit-overflow-scrolling: touch;
            }
            .sales-report-root .mobile-period-sticky {
              top: -12px !important;
              isolation: isolate;
              background: #fff !important;
              padding-top: 12px !important;
              padding-bottom: 6px !important;
              margin-bottom: 8px !important;
              box-shadow:
                0 -24px 0 24px #fff,
                0 8px 10px -12px rgba(15, 23, 42, 0.35);
            }
            .sales-report-root .mobile-period-bar-inner {
              height: 36px;
              min-height: 36px;
            }
            .sales-report-root .mobile-period-bar input {
              min-height: 0 !important;
              font-size: 16px;
            }
            .sales-report-root .mobile-period-bar::-webkit-scrollbar {
              display: none;
            }
            .sales-report-root input,
            .sales-report-root select,
            .sales-report-root textarea {
              min-height: 40px;
              font-size: 16px;
            }
            .sales-report-root button {
              min-height: 38px;
            }
            .sales-report-root input[type="checkbox"],
            .sales-report-root input[type="radio"] {
              min-height: 1.25rem;
            }
            .sales-report-root .overflow-auto:has(table),
            .sales-report-root .overflow-x-auto:has(table),
            .sales-report-root .sales-status-scroll,
            .sales-report-root .item-profit-scroll {
              max-width: 100%;
              height: min(58dvh, 560px) !important;
              overflow-x: auto !important;
              overflow-y: auto !important;
              scrollbar-gutter: auto;
              touch-action: pan-x pan-y;
              -webkit-overflow-scrolling: touch;
            }
            .sales-report-root table {
              max-width: none;
            }
            .sales-report-root table th,
            .sales-report-root table td {
              white-space: nowrap;
            }
            .sales-report-root [class*="max-w-"] {
              max-width: calc(100vw - 1.5rem);
            }
            .sales-report-root .fixed.inset-0 {
              padding-bottom: calc(0.75rem + env(safe-area-inset-bottom));
            }
            .sales-report-root .mobile-header-inner {
              padding: 0.55rem 0.75rem 0.65rem !important;
            }
            .sales-report-root .mobile-header-main {
              display: block !important;
            }
            .sales-report-root .mobile-report-title {
              margin-bottom: 0.45rem;
              font-size: 1rem !important;
              line-height: 1.25rem;
            }
            .sales-report-root .mobile-main-nav button {
              min-height: 36px !important;
              border-radius: 0.7rem !important;
              padding: 0.45rem 0.7rem !important;
              font-size: 0.72rem !important;
              line-height: 1rem;
            }
            .sales-report-root .mobile-header-actions {
              width: 100%;
              flex-wrap: wrap !important;
              justify-content: flex-end;
              gap: 0.4rem !important;
            }
            .sales-report-root .mobile-header-actions button {
              min-height: 34px !important;
              padding: 0.4rem 0.7rem !important;
              font-size: 0.7rem !important;
            }
            .sales-report-root .mobile-header-actions button:not(.install-app-button):not(.notification-button):not(.sync-button) {
              display: none !important;
            }
            .sales-report-root .mobile-header-actions .sync-control {
              max-width: 100%;
              padding: 0.3rem 0.4rem !important;
            }
            .sales-report-root .mobile-header-actions .sync-status {
              display: none;
            }
            .sales-report-root .mobile-header-actions .sync-button {
              min-height: 34px !important;
              white-space: nowrap;
              padding: 0.4rem 0.65rem !important;
              font-size: 0.68rem !important;
            }
            .sales-report-root .mobile-main-nav {
              display: grid !important;
              grid-template-columns: repeat(2, minmax(0, 1fr));
              overflow: visible !important;
              padding-bottom: 0 !important;
            }
            .sales-report-root .mobile-main-nav button {
              width: 100%;
              text-align: center;
            }
            .sales-report-root .report-controls {
              display: grid !important;
              grid-template-columns: minmax(0, 1fr) minmax(0, 1fr);
              align-items: stretch !important;
              gap: 0.5rem !important;
            }
            .sales-report-root .report-controls > label {
              width: auto !important;
              min-width: 0;
              font-size: 0.68rem !important;
            }
            .sales-report-root .report-controls > label input {
              min-width: 0;
              padding: 0.45rem 0.55rem !important;
              font-size: 0.8rem !important;
            }
            .sales-report-root .report-controls > div:not(.est-header-summary):not(.target-header-kpi) {
              min-width: 0 !important;
              padding: 0.4rem 0.25rem !important;
            }
            .sales-report-root .report-controls > div:not(.est-header-summary):not(.target-header-kpi) p:first-child {
              font-size: 0.62rem !important;
              line-height: 0.85rem;
            }
            .sales-report-root .report-controls > div:not(.est-header-summary):not(.target-header-kpi) p:last-child {
              font-size: 0.85rem !important;
              line-height: 1.05rem;
            }
            .sales-report-root .report-controls > div:nth-of-type(1),
            .sales-report-root .report-controls > div:nth-of-type(2),
            .sales-report-root .report-controls > div:nth-of-type(3),
            .sales-report-root .report-controls > div:nth-of-type(4) {
              grid-column: span 1;
            }
            .sales-report-root .est-header-summary,
            .sales-report-root .target-header-kpi {
              grid-column: 1 / -1;
              width: 100%;
              min-width: 0 !important;
              margin-left: 0 !important;
            }
            .sales-report-root .est-header-summary {
              padding: 0.6rem 0.75rem !important;
              text-align: left !important;
              font-size: 0.68rem !important;
              line-height: 1.15rem;
            }
            .sales-report-root .target-header-kpi {
              overflow: hidden;
              padding: 0.5rem !important;
            }
            .sales-report-root .target-header-kpi > div {
              grid-template-columns: repeat(2, minmax(0, 1fr)) !important;
              gap: 0.35rem !important;
            }
            .sales-report-root .target-header-kpi > div > div {
              min-width: 0;
              border-radius: 0.55rem;
              padding: 0.45rem !important;
            }
            .sales-report-root .target-header-kpi > div > div:first-child {
              grid-row: span 2;
              display: flex;
              flex-direction: column;
              justify-content: center;
            }
            .sales-report-root .target-header-kpi > div > div:first-child div:last-child {
              font-size: 1.4rem !important;
            }
            .sales-report-root .target-header-kpi > div > div:not(:first-child) div:first-child {
              font-size: 0.62rem !important;
            }
            .sales-report-root .target-header-kpi > div > div:not(:first-child) div:last-child {
              overflow: hidden;
              text-overflow: ellipsis;
              font-size: 0.78rem !important;
            }
            .sales-report-root[data-active="매출현황"] > section > div:first-of-type,
            .sales-report-root[data-active="거래처별 상세"] > section > div:first-of-type,
            .sales-report-root[data-active="품목분석"] > section > div:first-of-type {
              margin-bottom: 0.6rem !important;
            }
            .sales-report-root[data-active="매출현황"] section > div.rounded-2xl {
              padding: 0.75rem !important;
            }
            .sales-report-root[data-active="매출현황"] section h2 {
              font-size: 1rem !important;
            }
            .sales-report-root[data-active="매출현황"] section select,
            .sales-report-root[data-active="매출현황"] section input:not([type="checkbox"]) {
              width: 100% !important;
              min-width: 0;
            }
            .sales-report-root[data-active="매출현황"] section label:has(input[type="checkbox"]) {
              min-height: 38px;
              padding: 0.45rem 0.65rem !important;
              font-size: 0.7rem !important;
            }
            .sales-report-root[data-active="매출현황"] section button {
              font-size: 0.72rem !important;
            }
            .sales-report-root > section {
              padding-bottom: calc(5.25rem + env(safe-area-inset-bottom)) !important;
            }
            @keyframes ablabMobileSplash {
              0% { opacity: 0; transform: scale(0.965); }
              16% { opacity: 1; transform: scale(1); }
              76% { opacity: 1; transform: scale(1); }
              100% { opacity: 0; transform: scale(1.02); }
            }
            .sales-report-root .mobile-brand-splash-logo {
              animation: ablabMobileSplash 1.4s ease-in-out forwards;
            }
            .sales-report-root .mobile-app-header {
              padding-top: env(safe-area-inset-top);
            }
            .sales-report-root .mobile-period-sticky {
              top: -12px !important;
            }
            .sales-report-root .mobile-dashboard-view,
            .sales-report-root .mobile-sales-view {
              max-width: 520px;
              margin-left: auto;
              margin-right: auto;
            }
            .sales-report-root .mobile-sales-grid {
              min-width: 0;
            }
            /* 모바일 대시보드: 기준정보 카드 아래 핵심 카드만 좌우 폭을 넓힙니다. */
            .sales-report-root .mobile-dashboard-card {
              width: calc(100% + 1rem);
              margin-left: -0.5rem;
              margin-right: -0.5rem;
            }
            /* 모바일 매출현황 필터는 작은 글씨를 유지하도록 공통 16px 폼 규칙보다 우선합니다. */
            .sales-report-root .mobile-order-age-filter {
              min-height: 36px !important;
              height: 36px !important;
              width: auto !important;
              font-size: 9.5px !important;
              line-height: 1.15 !important;
            }
            .sales-report-root .mobile-all-filter {
              min-height: 32px !important;
              height: 32px !important;
              font-size: 9px !important;
              line-height: 1 !important;
              white-space: nowrap;
            }
            .sales-report-root label.mobile-new-filter {
              min-height: 32px !important;
              height: 32px !important;
              padding-top: 0 !important;
              padding-bottom: 0 !important;
              font-size: 9px !important;
              line-height: 1 !important;
              white-space: nowrap;
            }
            .sales-report-root .mobile-manager-filter {
              min-height: 32px !important;
              height: 32px !important;
              width: auto !important;
              font-size: 9px !important;
              line-height: 1.1 !important;
            }
          }

        `}</style>
        {isMobile && (
          <MobilePeriodBar
            month={dashMonth}
            date={dashDate}
            setMonth={setDashMonth}
            setDate={setDashDate}
            timeGone={tg}
          />
        )}
        {!isMobile && active !== "EST 입력" && active !== "월초관리" && (
        <div
          className={
            active === "대시보드"
              ? "mb-4 space-y-4"
              : ["매출현황", "거래처별 상세", "품목분석"].includes(active)
                ? "mb-2 space-y-1"
                : "mb-4 space-y-3 rounded-2xl border border-gray-200 bg-white p-4 shadow-sm"
          }
        >
          {!isMobile && active === "대시보드" && (
            <DashboardTopKpis
              stores={stores}
              sales={displaySales}
              targets={targets}
              ests={linkedEsts}
              setEsts={setLinkedEsts}
              isAdmin={isAdmin}
              itemCosts={itemCosts}
              month={dashMonth}
              date={dashDate}
              timeGone={tg}
              managerConfigs={managerConfigs}
            />
          )}
        </div>
        )}

        {!isMobile && active === "EST 입력" && (
          <EstQuickEntry
            stores={stores}
            codeMappings={codeMappings}
            totalStoreMasterCodes={totalStoreMasterCodes}
            setStores={setStores}
            sales={displaySales}
            ests={linkedEsts}
            setEsts={setLinkedEsts}
            saveEstsSafely={saveEstsSafely}
            targets={targets}
            setTargets={setTargets}
            month={dashMonth}
            date={dashDate}
            timeGone={tg}
            canEditManager={(manager) => isEstEntryPeriodOpen(dashMonth, estAccessConfig, estNowMs, manager)}
            isAdmin={isAdmin}
            managerConfigs={managerConfigs}
            pendingNewStoreEsts={pendingNewStoreEsts}
            setPendingNewStoreEsts={setPendingNewStoreEsts}
            onSummaryChange={setEstHeaderSummary}
          />
        )}
        {!isMobile && active === "대시보드" && (
          <Dashboard
            stores={stores}
            sales={displaySales}
            targets={targets}
            ests={linkedEsts}
            month={dashMonth}
            date={dashDate}
            timeGone={tg}
            codeMappings={codeMappings}
            setCodeMappings={setCodeMappings}
            totalStoreMasterCodes={totalStoreMasterCodes}
            managerConfigs={managerConfigs}
            isAdmin={isAdmin}
            setTargets={setTargets}
          />
        )}
        {!isMobile && active === "매출현황" && (
          <SalesStatus
            stores={stores}
            sales={displaySales}
            targets={targets}
            ests={linkedEsts}
            month={dashMonth}
            date={dashDate}
            timeGone={tg}
            codeMappings={codeMappings}
            setCodeMappings={setCodeMappings}
            managerConfigs={managerConfigs}
          />
        )}
        {!isMobile && active === "거래처별 상세" && (
          <ItemAnalysis
            stores={stores}
            sales={displaySales}
            month={dashMonth}
            date={dashDate}
            managerConfigs={managerConfigs}
            pageTitle="거래처별 상세"
          />
        )}
        {!isMobile && active === "품목분석" && (
          <ItemShipmentAnalysis
            stores={stores}
            sales={displaySales}
            itemMasters={itemMasters}
            month={dashMonth}
            date={dashDate}
          />
        )}
        {!isMobile && isAdmin && active === "월초관리" && (
          <MonthStartManagement
            onChallengeManage={(selected) => { setRegisterChallengeOpen(false); setChallengeManage(selected); setChallengeRequested(false); setSalesChallengeModalOpen(false); }}
            challengePanel={registerChallengeOpen ? <ChallengeRegistrationForm
              initial={nextChallenge}
              channels={CHANNELS}
              managers={managerConfigs}
              items={itemMasters}
              onCancel={() => setRegisterChallengeOpen(false)}
              onSave={async (value) => {
                await saveSharedState("ablab_next_challenge_v1", value);
                const saved = await loadSharedState<typeof value>("ablab_next_challenge_v1");
                if (!saved || JSON.stringify(saved) !== JSON.stringify(value)) throw new Error("save");
                setNextChallenge(saved);
                setRegisterChallengeOpen(false);
                alert("저장되었습니다.");
              }}
            /> : challengeManage ? <div className="flex flex-col rounded-xl border bg-white">            <div className="flex items-center justify-between gap-4 border-b border-orange-200 bg-gradient-to-r from-orange-50 via-rose-50 to-amber-50 px-5 py-4">
              <div>
                <div className="flex items-center gap-3">
                  <h2 className="text-lg font-black text-slate-900">{challengeManage ? "챌린지 관리" : "🏆 이전 챌린지 · Sales CHALLENGE"}</h2>
                  <span className="rounded-full bg-white px-3 py-1 text-xs font-black text-orange-700 ring-1 ring-orange-200">
                    {salesChallengeCount ?? "—"} / {SALES_CHALLENGE_TARGET}
                  </span>
                </div>
                <p className="mt-1 text-xs font-bold text-slate-500">2026.08 ~ 2026.12 · 신규 매장 기준 · 초도 매출은 첫 매출일 공급가액 합계</p>
              </div>
              <button type="button" onClick={() => { setChallengeManage(false); setChallengeRequested(false); }} className="h-9 rounded-lg border border-slate-300 bg-white px-4 text-xs font-black text-slate-700 hover:bg-slate-50">목록</button>
            </div>

            <div className={`grid ${(isAdmin && challengeManage) ? "grid-cols-3" : "grid-cols-2"} gap-3 border-b border-slate-200 px-5 py-3`}>
              <div className="rounded-xl bg-orange-50 px-4 py-3 text-center"><div className="text-[10px] font-black text-orange-700">현재 달성</div><div className="mt-1 text-xl font-black text-orange-600">{salesChallengeCount ?? "—"}개</div></div>
              <div className="rounded-xl bg-rose-50 px-4 py-3 text-center"><div className="text-[10px] font-black text-rose-700">목표까지</div><div className="mt-1 text-xl font-black text-rose-600">{salesChallengeRemaining}개</div></div>
              {(isAdmin && challengeManage) && <div className="rounded-xl bg-slate-50 px-4 py-3 text-center"><div className="text-[10px] font-black text-slate-600">관리자 수동 추가 / 제외</div><div className="mt-1 text-xl font-black text-slate-800">{salesChallengeManual.length} / {salesChallengeExclusions.length}개</div></div>}
            </div>

            <div className="min-h-0 flex-1 overflow-auto px-5 py-4">
              <div className="mb-3 rounded-lg bg-emerald-50 p-3 text-xs font-bold text-emerald-800">MISSION COMPLETE · 신규 매장 확보 프로젝트 {challengeArchive ? `· 기록 확정 ${challengeArchive.savedAt.slice(0,10)}` : "· 기록 확정 전"}</div>
              <button type="button" disabled={!!challengeArchive?.completedAt} onClick={() => { setChallengeRequested(true); void openSalesChallengeDetail(); }} className="mb-3 mr-2 rounded-lg bg-blue-600 px-4 py-2 text-xs font-bold text-white">신규 매장 조회</button>
              <button type="button" disabled={!!challengeArchive?.completedAt || challengeSaving || salesChallengeLoading || salesChallengeDetailLoading || !!salesChallengeDetailError || salesChallengeCount === null || salesChallengeDetailRows.filter(row => !salesChallengeExcludedKeys.has(row.key)).length !== salesChallengeCount} onClick={async () => { if (!isAdmin || challengeSaving) return; setChallengeSaving(true); try { const key = "ablab_challenge_archive_2026_v1"; const rows = salesChallengeDetailRows.filter(row => !salesChallengeExcludedKeys.has(row.key)); const value = { rows, count: rows.length, savedAt: new Date().toISOString() }; await saveSharedState(key, value); const saved = await loadSharedState<typeof value>(key); if (!saved || JSON.stringify(saved) !== JSON.stringify(value)) throw new Error("저장 결과 확인 실패"); setChallengeArchive(saved); alert("저장되었습니다."); } catch { alert("저장하지 못했습니다. 다시 확인해 주세요."); } finally { setChallengeSaving(false); } }} className="mb-3 rounded-lg bg-emerald-700 px-4 py-2 text-xs font-bold text-white disabled:opacity-40">저장</button>
              <button type="button" disabled={!!challengeArchive?.completedAt || challengeSaving || !challengeArchive || !challengeRequested || salesChallengeLoading || salesChallengeDetailLoading || new Date().toLocaleDateString("sv-SE", {timeZone:"Asia/Seoul"}) <= SALES_CHALLENGE_END} onClick={async () => { if (!challengeArchive || !window.confirm("저장된 기록으로 챌린지를 완료할까요?")) return; setChallengeSaving(true); try { const value = {...challengeArchive, completedAt:new Date().toISOString()}; await saveSharedState("ablab_challenge_archive_2026_v1",value); const saved=await loadSharedState<typeof value>("ablab_challenge_archive_2026_v1"); if (!saved || JSON.stringify(saved)!==JSON.stringify(value)) throw new Error(); setChallengeArchive(saved); setChallengeRequested(false); alert("저장되었습니다."); } catch { alert("완료 저장 실패"); } finally { setChallengeSaving(false); } }} className="ml-2 rounded-lg bg-slate-800 px-4 py-2 text-xs font-bold text-white disabled:opacity-40">{challengeArchive?.completedAt ? "완료" : "챌린지 완료"}</button>

              {(isAdmin && challengeManage && !challengeArchive?.completedAt) && (
                <div className="mb-4 rounded-xl border border-orange-200 bg-orange-50/50 p-3">
                  <div className="mb-2 text-xs font-black text-slate-800">+ 신규 매장 수동 추가 (관리자)</div>
                  <input value={salesChallengeSearch} onChange={(event) => setSalesChallengeSearch(event.target.value)} placeholder="거래처명 또는 거래처코드 검색" className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs outline-none focus:border-orange-400" />
                  {salesChallengeSearch.trim() && (
                    <div className="mt-2 max-h-44 overflow-auto rounded-lg border border-slate-200 bg-white">
                      {salesChallengeSearchRows.filter((row) =>
                        (row.storeName + " " + row.storeCode).toLowerCase().includes(salesChallengeSearch.trim().toLowerCase())
                      ).slice(0, 20).map((row) => {
                        const included = salesChallengeAllKeys.includes(row.key) && !(salesChallengeExcludedKeys.has(row.key));
                        return (
                          <div key={row.key} className="flex items-center justify-between gap-3 border-b border-slate-100 px-3 py-2 text-[11px] last:border-b-0">
                            <div className="min-w-0"><div className="font-black text-slate-800">{row.storeName} <span className="font-normal text-slate-500">({row.storeCode})</span></div><div className="text-slate-500">초도 {row.firstSaleDate} · {won(row.initialSalesAmount || 0)}원 · 누적 {won(row.salesAmount)}원</div></div>
                            <button type="button" disabled={included} onClick={() => addSalesChallengeManual(row)} className="shrink-0 rounded-lg bg-orange-500 px-3 py-1.5 font-black text-white disabled:bg-slate-200 disabled:text-slate-500">{included ? "반영됨" : "추가"}</button>
                          </div>
                        );
                      })}
                      {!salesChallengeSearchRows.some((row) => (row.storeName + " " + row.storeCode).toLowerCase().includes(salesChallengeSearch.trim().toLowerCase())) && <div className="px-3 py-4 text-xs text-slate-500">8~12월 매출자료에서 일치하는 거래처를 찾지 못했어.</div>}
                    </div>
                  )}
                </div>
              )}
              {(!challengeRequested && !challengeArchive?.completedAt) ? (<div className="p-8 text-center text-slate-500">신규 매장 조회 버튼을 눌러 주세요.</div>) : ((salesChallengeLoading || salesChallengeDetailLoading) && !challengeArchive?.completedAt) ? (
                <div className="flex min-h-[260px] items-center justify-center text-sm font-bold text-slate-500">상세 거래처와 매출금액을 불러오는 중...</div>
              ) : salesChallengeDetailError ? (
                <div className="rounded-xl border border-red-200 bg-red-50 p-5 text-center text-sm font-bold text-red-700">{salesChallengeDetailError}</div>
              ) : (
                <>
                  <div className="overflow-hidden rounded-xl border border-slate-200">
                    <table className="w-full border-separate border-spacing-0 text-[11px]">
                      <thead className="sticky top-0 z-10 bg-slate-100 text-slate-700">
                        <tr>
                          <th className="border-b border-slate-200 px-3 py-2 text-left">거래처명</th>
                          <th className="border-b border-slate-200 px-3 py-2 text-center">담당자</th>
                          <th className="border-b border-slate-200 px-3 py-2 text-center">최초 매출일</th>
                          <th className="border-b border-slate-200 px-3 py-2 text-right">초도 매출</th>
                          <th className="border-b border-slate-200 px-3 py-2 text-right">누적 공급가액</th>
                          <th className="border-b border-slate-200 px-3 py-2 text-center">상태</th>
                          {(isAdmin && challengeManage) && <th className="border-b border-slate-200 px-3 py-2 text-center">관리</th>}
                        </tr>
                      </thead>
                      <tbody>
                        {(visibleSalesChallengeDetailRows).map((row) => {
                          const excluded = (salesChallengeExcludedKeys.has(row.key));
                          return (
                            <tr key={row.key} className={excluded ? "bg-slate-50 text-slate-400" : "hover:bg-orange-50/40"}>
                              <td className="border-b border-slate-100 px-3 py-2 font-extrabold">{row.storeName}</td>
                              <td className="border-b border-slate-100 px-3 py-2 text-center font-bold">{row.manager || "-"}</td>
                              <td className="border-b border-slate-100 px-3 py-2 text-center font-semibold">{row.firstSaleDate}</td>
                              <td className="border-b border-slate-100 px-3 py-2 text-right font-black">{won(row.initialSalesAmount || 0)}원</td>
                              <td className="border-b border-slate-100 px-3 py-2 text-right font-black">{won(row.salesAmount)}원</td>
                              <td className="border-b border-slate-100 px-3 py-2 text-center">
                                {excluded
                                  ? <span className="rounded-full bg-slate-200 px-2 py-1 font-black text-slate-600">제외됨</span>
                                  : <span className="rounded-full bg-emerald-50 px-2 py-1 font-black text-emerald-700 ring-1 ring-emerald-200">{row.manual ? "관리자 추가" : "달성"}</span>}
                              </td>
                              {(isAdmin && challengeManage && !challengeArchive?.completedAt) && (
                                <td className="border-b border-slate-100 px-3 py-2 text-center">
                                  <div className="flex justify-center gap-1">
                                    {excluded ? (
                                      <button type="button" onClick={() => restoreSalesChallengeStore(row.key)} className="rounded-lg border border-blue-300 bg-white px-2 py-1.5 font-black text-blue-700 hover:bg-blue-50">제외 해제</button>
                                    ) : (
                                      <button type="button" onClick={() => excludeSalesChallengeStore(row)} className="rounded-lg border border-red-300 bg-white px-2 py-1.5 font-black text-red-700 hover:bg-red-50">제외</button>
                                    )}
                                    {row.manual && <button type="button" onClick={() => removeSalesChallengeManual(row.key)} className="rounded-lg border border-slate-300 bg-white px-2 py-1.5 font-black text-slate-600">수동 해제</button>}
                                  </div>
                                </td>
                              )}
                            </tr>
                          );
                        })}
                        {!(visibleSalesChallengeDetailRows).length && (
                          <tr><td colSpan={(isAdmin && challengeManage) ? 7 : 6} className="px-3 py-12 text-center font-bold text-slate-400">해당 기간의 신규 매장이 없습니다.</td></tr>
                        )}
                      </tbody>
                      {!!(visibleSalesChallengeDetailRows).length && (
                        <tfoot className="bg-slate-50">
                          <tr>
                            <td colSpan={4} className="border-t border-slate-200 px-3 py-2.5 font-black text-slate-700">집계 대상 누적 합계</td>
                            <td className="border-t border-slate-200 px-3 py-2.5 text-right font-black text-orange-700">
                              {won((visibleSalesChallengeDetailRows).filter((row) => !(salesChallengeExcludedKeys.has(row.key))).reduce((sum, row) => sum + row.salesAmount, 0))}원
                            </td>
                            <td colSpan={(isAdmin && challengeManage) ? 2 : 1} className="border-t border-slate-200 px-3 py-2.5" />
                          </tr>
                        </tfoot>
                      )}
                    </table>
                  </div>
                  {(isAdmin && challengeManage && !challengeArchive?.completedAt) && (
                    <p className="mt-3 rounded-lg bg-amber-50 px-3 py-2 text-[11px] font-bold text-amber-800">관리자의 ‘제외’는 Sales Challenge 집계에서만 제외합니다. 비관리자 화면에는 제외 거래처가 표시되지 않습니다. 또한 총 거래처 리스트에 동일 이름의 정상 코드가 존재하는데 과거 코드가 더 이상 존재하지 않으면, 이카운트 코드 오입력 후 수정된 자료로 보고 Challenge에서 자동 제거합니다. 실제 매출 원본은 변경하지 않습니다.</p>
                  )}
                </>
              )}
            </div>
</div> : <div className="rounded-xl border bg-white p-5"><div className="mb-4 flex items-center justify-between"><h2 className="text-lg font-bold">챌린지 관리</h2><button type="button" className="rounded bg-blue-700 px-4 py-2 text-white" onClick={()=>{setChallengeManage(false);setRegisterChallengeOpen(true);}}>+ 신규 챌린지 등록</button></div><button className="w-full rounded-lg border p-4 text-left" onClick={() => setChallengeManage(true)}>✈️ Sales CHALLENGE · 2026.08 ~ 2026.12 · <span className="whitespace-nowrap">{challengeArchive?.count??0} / 50개 ({Math.round((challengeArchive?.count??0)/50*100)}%)</span> · 상세 관리</button>{nextChallenge && <button className="mt-2 w-full rounded-lg border p-4 text-left" onClick={()=>setRegisterChallengeOpen(true)}>{nextChallenge.name} · {nextChallenge.start} ~ {nextChallenge.end} · {nextChallenge.actual} / {nextChallenge.target} ({Math.round(nextChallenge.actual/nextChallenge.target*100)}%) · 수정</button>}</div>}
            stores={stores}
            setStores={setStores}
            sales={sales}
            setSales={setSales}
            salesActions={salesActions}
            targets={targets}
            setTargets={setTargets}
            ests={linkedEsts}
            setEsts={setLinkedEsts}
            saveEstsSafely={saveEstsSafely}
            month={dashMonth}
            date={dashDate}
            timeConfigs={timeConfigs}
            setTimeConfigs={setTimeConfigs}
            codeMappings={codeMappings}
            setCodeMappings={setCodeMappings}
            totalStoreMasterCodes={totalStoreMasterCodes}
            setTotalStoreMasterCodes={setTotalStoreMasterCodes}
            itemMasters={itemMasters}
            setItemMasters={setItemMasters}
            managerConfigs={managerConfigs}
            setManagerConfigs={setManagerConfigs}
            managerAliases={managerAliases}
            setManagerAliases={setManagerAliases}
            pendingNewStoreEsts={pendingNewStoreEsts}
            setPendingNewStoreEsts={setPendingNewStoreEsts}
            notificationBusy={notificationBusy}
            onSendUpdateNotification={sendUpdateNotification}
          />
        )}
        {!isMobile && ["EST 입력", "대시보드", "매출현황", "거래처별 상세", "품목분석"].includes(active) && (
          <DesktopEndMarker
            label={
              active === "EST 입력"
                ? "마지막 거래처입니다"
                : active === "대시보드"
                  ? "대시보드의 마지막 항목입니다"
                  : active === "매출현황"
                    ? "매출현황의 마지막 거래처입니다"
                    : active === "거래처별 상세"
                      ? "거래처별 상세의 마지막 항목입니다"
                      : "품목분석의 마지막 품목입니다"
            }
          />
        )}
        {isMobile && active === "대시보드" && (
          <MobileDashboard
            stores={stores}
            sales={displaySales}
            targets={targets}
            ests={linkedEsts}
            month={dashMonth}
            date={dashDate}
          />
        )}
        {isMobile && active === "매출현황" && (
          <MobileSalesStatus
            stores={stores}
            sales={displaySales}
            ests={linkedEsts}
            month={dashMonth}
            date={dashDate}
            managerConfigs={managerConfigs}
          />
        )}
        {isMobile && active === "품목현황" && (
          <MobileItemStatus
            sales={displaySales}
            month={dashMonth}
            date={dashDate}
          />
        )}
      </section>
      {isMobile && (
        <nav className="mobile-bottom-nav fixed inset-x-0 bottom-0 z-[100] grid grid-cols-3 border-t border-slate-200 bg-white/95 pb-[env(safe-area-inset-bottom)] backdrop-blur">
          <button type="button" onClick={() => setActive("대시보드")} className={`flex h-[58px] flex-col items-center justify-center gap-0.5 text-[9px] font-black ${active === "대시보드" ? "text-blue-600" : "text-slate-500"}`}>
            <span className="text-[18px]">◔</span><span>대시보드 test</span>
          </button>
          <button type="button" onClick={() => setActive("매출현황")} className={`flex h-[58px] flex-col items-center justify-center gap-0.5 text-[9px] font-black ${active === "매출현황" ? "text-blue-600" : "text-slate-500"}`}>
            <span className="text-[18px]">▤</span><span>매출현황</span>
          </button>
          <button type="button" onClick={() => setActive("품목현황")} className={`flex h-[58px] flex-col items-center justify-center gap-0.5 text-[9px] font-black ${active === "품목현황" ? "text-blue-600" : "text-slate-500"}`}>
            <span className="text-[18px]">◇</span><span>품목현황</span>
          </button>
        </nav>
      )}
    </main>
  );
}

function DesktopEndMarker({ label }: { label: string }) {
  return (
    <div className="desktop-end-marker hidden shrink-0 items-center justify-center py-2 text-[11px] font-bold text-slate-400 md:flex">
      <span className="rounded-full border border-slate-200 bg-slate-50 px-4 py-1.5">{label}</span>
    </div>
  );
}

function MobilePeriodBar({
  month,
  date,
  setMonth,
  setDate,
  timeGone,
}: {
  month: string;
  date: string;
  setMonth: (value: string) => void;
  setDate: (value: string) => void;
  timeGone: ReturnType<typeof getTimeGone>;
}) {
  const [open, setOpen] = useState(true);
  const monthLabel = month ? `${month.slice(0, 4)}년 ${month.slice(5, 7)}월` : "-";
  const dateLabel = date ? `${date.slice(5, 7)}/${date.slice(8, 10)}` : "-";
  const dayName = date ? ["일", "월", "화", "수", "목", "금", "토"][new Date(`${date}T00:00:00`).getDay()] : "";
  const dayValue = (value: number) => `${Number.isInteger(value) ? value : value.toFixed(1)}일`;

  return (
    <div className="mobile-period-sticky sticky top-0 z-[70] -mx-3 mb-3 bg-white px-3 pb-2">
      <div className="mobile-period-card rounded-2xl border border-slate-200 bg-white px-3 py-2.5 shadow-sm">
        <div className="grid grid-cols-[1fr_auto_1fr_auto_1.15fr] items-center gap-1 text-center">
          <label className="relative cursor-pointer">
            <div className="text-[8px] font-bold text-slate-500">기준년월</div>
            <div className="mt-1 whitespace-nowrap text-[11px] font-black text-slate-900">▣ {monthLabel}</div>
            <input type="month" value={month} onChange={(event) => setMonth(event.target.value)} className="absolute inset-0 h-full w-full cursor-pointer opacity-0" aria-label="기준년월 변경" />
          </label>
          <span className="text-slate-300">·</span>
          <label className="relative cursor-pointer">
            <div className="text-[8px] font-bold text-slate-500">기준일</div>
            <div className="mt-1 whitespace-nowrap text-[11px] font-black text-slate-900">▣ {dateLabel} ({dayName})</div>
            <input type="date" value={date} min={monthStart(month)} max={monthEnd(month)} onChange={(event) => setDate(event.target.value)} className="absolute inset-0 h-full w-full cursor-pointer opacity-0" aria-label="기준일 변경" />
          </label>
          <span className="text-slate-300">|</span>
          <div>
            <div className="text-[8px] font-bold uppercase text-slate-500">TIME GONE</div>
            <div className="mt-1 text-[12px] font-black text-blue-600">{pct(timeGone.timeGoneRate)}</div>
          </div>
        </div>
        {open && (
          <div className="mt-2 grid grid-cols-3 border-t border-slate-100 pt-2 text-center">
            <MobileDayMetric label="총일수" value={dayValue(timeGone.totalDays)} />
            <MobileDayMetric label="진행일수" value={dayValue(timeGone.progressedDays)} bordered />
            <MobileDayMetric label="잔여일수" value={dayValue(timeGone.remainingDays)} bordered />
          </div>
        )}
        <button type="button" onClick={() => setOpen((prev) => !prev)} className="absolute right-5 mt-[-24px] flex h-7 w-7 items-center justify-center text-[15px] text-slate-500" aria-label="기간 정보 접기/펼치기">{open ? "⌄" : "⌃"}</button>
      </div>
    </div>
  );
}

function MobileDayMetric({ label, value, bordered = false }: { label: string; value: string; bordered?: boolean }) {
  return (
    <div className={bordered ? "border-l border-slate-200" : ""}>
      <div className="text-[8px] font-semibold text-slate-500">{label}</div>
      <div className="mt-1 text-[12px] font-black text-slate-900">{value}</div>
    </div>
  );
}

function MobileDashboard({
  stores,
  sales,
  targets,
  ests,
  month,
  date,
}: {
  stores: Store[];
  sales: SalesRecord[];
  targets: TargetRecord[];
  ests: EstRecord[];
  month: string;
  date: string;
}) {
  const data = useMemo(() => {
    const storesByCode = storeMap(stores);
    const allMonthRows = sales.filter(
      (row) => row.period === "current" && inRange(row.saleDate, monthStart(month), monthEnd(month)),
    );
    const currentRows = allMonthRows.filter((row) => row.saleDate <= date);
    const { storeTarget, nonStoreTarget, totalEst } = metricsByStoreType(stores, targets, ests, month);
    const target = storeTarget + nonStoreTarget;
    const est = totalEst;
    const fullMonthSales = sum(allMonthRows, "salesAmount");
    const currentSales = sum(currentRows, "salesAmount");
    const profit = sum(currentRows, "profitAmount");
    const profitRate = currentSales ? (profit / currentSales) * 100 : 0;
    const managerMap = new Map<string, { sales: number; est: number }>();

    currentRows.forEach((row) => {
      const store = storesByCode.get(row.storeCode);
      const manager = store?.manager || row.manager || "미지정";
      const item = managerMap.get(manager) || { sales: 0, est: 0 };
      item.sales += Number(row.salesAmount || 0);
      managerMap.set(manager, item);
    });
    ests.filter((row) => row.month === month).forEach((row) => {
      const store = storesByCode.get(row.storeCode);
      const manager = store?.manager || "미지정";
      const item = managerMap.get(manager) || { sales: 0, est: 0 };
      item.est += Number(row.amount || 0);
      managerMap.set(manager, item);
    });

    return {
      target,
      est,
      fullMonthSales,
      currentSales,
      currentToFullRate: fullMonthSales ? (currentSales / fullMonthSales) * 100 : 0,
      estRate: est ? (currentSales / est) * 100 : 0,
      targetRate: target ? (currentSales / target) * 100 : 0,
      profit,
      profitRate,
      managers: Array.from(managerMap.entries())
        .map(([manager, value]) => ({ manager, ...value, rate: value.est ? (value.sales / value.est) * 100 : 0 }))
        .filter((row) => row.sales || row.est)
        .sort((a, b) => b.sales - a.sales),
    };
  }, [stores, sales, targets, ests, month, date]);

  return (
    <div className="mobile-dashboard-view space-y-2.5 pb-24">
      <section className="mobile-dashboard-card rounded-2xl border border-slate-200 bg-white p-3 shadow-sm">
        <h2 className="text-[13px] font-black text-slate-900">매출 현황</h2>
        <div className="mt-2 divide-y divide-dashed divide-slate-200">
          <MobileHeroMetric icon="▥" label="당월 전체 매출" value={`${won(data.fullMonthSales)}원`} />
          <MobileHeroMetric icon="⌁" label="당일까지 매출" value={`${won(data.currentSales)}원`} side={pct(data.currentToFullRate)} />
        </div>
      </section>

      <section className="mobile-dashboard-card grid grid-cols-2 overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-sm">
        <MobileProgressMetric title="EST 달성률" value={data.estRate} amount={data.est} tone="purple" />
        <MobileProgressMetric title="Target 달성률" value={data.targetRate} amount={data.target} tone="orange" bordered />
      </section>

      <section className="mobile-dashboard-card grid grid-cols-2 rounded-2xl border border-slate-200 bg-white p-3 shadow-sm">
        <div className="flex items-center gap-2 border-r border-slate-200 pr-3">
          <div className="flex h-9 w-9 items-center justify-center rounded-full bg-emerald-50 text-lg">◉</div>
          <div>
            <div className="text-[9px] font-bold text-emerald-700">이익금</div>
            <div className="mt-0.5 text-[15px] font-black text-emerald-600">{won(data.profit)}원</div>
          </div>
        </div>
        <div className="flex flex-col justify-center pl-3">
          <div className="text-[9px] font-bold text-slate-500">이익률</div>
          <div className={`mt-0.5 text-[16px] font-black text-emerald-600 ${profitAlertClass("dashboard", data.profitRate)}`}>{profitAlertPrefix("dashboard", data.profitRate)}{pct(data.profitRate)}</div>
        </div>
      </section>

      <section className="mobile-dashboard-card rounded-2xl border border-slate-200 bg-white p-3 shadow-sm">
        <div className="flex items-center justify-between">
          <h2 className="text-[12px] font-black text-slate-900">담당자별 현황 <span className="text-[8px] font-semibold text-slate-400">(당월 전체 매출 기준)</span></h2>
          <span className="text-[9px] font-bold text-blue-600">전체보기 ›</span>
        </div>
        <div className="mt-2 space-y-1.5">
          {data.managers.slice(0, 6).map((row, index) => {
            const managerTones = ["bg-blue-50 text-blue-600", "bg-emerald-50 text-emerald-600", "bg-purple-50 text-purple-600", "bg-orange-50 text-orange-600", "bg-slate-100 text-slate-600"];
            const barTones = ["bg-blue-500", "bg-emerald-500", "bg-purple-500", "bg-orange-500", "bg-slate-400"];
            return (
              <div key={row.manager} className="grid grid-cols-[32px_1fr_auto_76px_12px] items-center gap-2 py-1">
                <span className={`flex h-7 w-7 items-center justify-center rounded-full text-[9px] font-black ${managerTones[index % managerTones.length]}`}>{row.manager}</span>
                <span className="text-right text-[10px] font-black text-slate-800">{won(row.sales)}원</span>
                <span className="text-[9px] font-bold text-slate-500">EST&nbsp; {row.est ? pct(row.rate) : "-"}</span>
                <span className="h-1.5 overflow-hidden rounded-full bg-slate-200"><i className={`block h-full rounded-full ${barTones[index % barTones.length]}`} style={{ width: `${Math.min(100, Math.max(0, row.rate))}%` }} /></span>
                <span className="text-slate-400">›</span>
              </div>
            );
          })}
          {!data.managers.length && <p className="py-5 text-center text-xs text-slate-400">표시할 실적이 없습니다.</p>}
        </div>
      </section>

      <p className="px-1 text-[9px] font-semibold text-slate-400">ⓘ 매출 금액은 공급가액 기준입니다.</p>
    </div>
  );
}

function MobileHeroMetric({ icon, label, value, side }: { icon: string; label: string; value: string; side?: string }) {
  return (
    <div className="flex items-center gap-3 py-2.5 first:pt-1">
      <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-full bg-blue-50 text-lg font-black text-blue-600">{icon}</div>
      <div className="min-w-0 flex-1">
        <div className="text-[17px] font-black leading-none tracking-tight text-slate-900">{value}</div>
        <div className="mt-1 text-[9px] font-semibold text-slate-500">{label}</div>
      </div>
      {side && <div className="text-[12px] font-black text-blue-600">{side}</div>}
    </div>
  );
}

function MobileProgressMetric({ title, value, amount, tone, bordered = false }: { title: string; value: number; amount: number; tone: "purple" | "orange"; bordered?: boolean }) {
  const text = tone === "purple" ? "text-purple-600" : "text-orange-500";
  const bar = tone === "purple" ? "bg-purple-600" : "bg-orange-500";
  return (
    <div className={`p-3 ${bordered ? "border-l border-slate-200" : ""}`}>
      <div className={`text-[9px] font-black ${text}`}>{title}</div>
      <div className={`mt-1 text-[20px] font-black ${text}`}>{pct(value)}</div>
      <div className="mt-2 h-1.5 overflow-hidden rounded-full bg-slate-200"><div className={`h-full rounded-full ${bar}`} style={{ width: `${Math.min(100, Math.max(0, value))}%` }} /></div>
      <div className="mt-2 text-[8px] font-semibold text-slate-500">금액&nbsp; {won(amount)}원</div>
    </div>
  );
}

const KOREAN_INITIALS = ["ㄱ", "ㄲ", "ㄴ", "ㄷ", "ㄸ", "ㄹ", "ㅁ", "ㅂ", "ㅃ", "ㅅ", "ㅆ", "ㅇ", "ㅈ", "ㅉ", "ㅊ", "ㅋ", "ㅌ", "ㅍ", "ㅎ"];

function koreanInitials(value: string) {
  return Array.from(value).map((char) => {
    const code = char.charCodeAt(0);
    if (code < 0xac00 || code > 0xd7a3) return char;
    return KOREAN_INITIALS[Math.floor((code - 0xac00) / 588)] || char;
  }).join("");
}

function mobileStoreSearchMatches(name: string, keyword: string) {
  const q = keyword.trim().toLowerCase().replace(/\s+/g, "");
  if (!q) return true;

  const normalizedName = name.toLowerCase().replace(/\s+/g, "");
  if (normalizedName.includes(q)) return true;

  // 거래처명의 한글 음절을 초성 문자열로 바꿔서 ㄱㄴㄷ 형태 검색을 지원합니다.
  return koreanInitials(normalizedName).includes(q);
}

function MobileSalesStatus({
  stores,
  sales,
  ests,
  month,
  date,
  managerConfigs,
}: {
  stores: Store[];
  sales: SalesRecord[];
  ests: EstRecord[];
  month: string;
  date: string;
  managerConfigs: ManagerConfig[];
}) {
  const [search, setSearch] = useState("");
  const [manager, setManager] = useState("전체");
  const [newOnly, setNewOnly] = useState(false);
  const [orderAge, setOrderAge] = useState("전체");
  const [selected, setSelected] = useState<string | null>(null);
  const [history, setHistory] = useState<PriorYearStoreHistoryRow[] | null>(null);

  useEffect(() => {
    let cancelled = false;
    setHistory(null);
    loadPriorYearStoreHistory(month)
      .then((rows) => { if (!cancelled) setHistory(rows); })
      .catch(() => { if (!cancelled) setHistory([]); });
    return () => { cancelled = true; };
  }, [month]);

  const allRows = useMemo(() => {
    const storesByCode = storeMap(stores);
    const estByCode = new Map<string, number>();
    ests.filter((row) => row.month === month).forEach((row) => {
      estByCode.set(row.storeCode, (estByCode.get(row.storeCode) || 0) + Number(row.amount || 0));
    });
    const priorCodes = new Set((history || []).map((row) => norm(row.store_code)));
    const priorNames = new Set((history || []).map((row) => normalizeStoreNameKey(row.store_name)));
    const map = new Map<string, {
      code: string; name: string; manager: string; channel: string; fullMonthSales: number;
      currentSales: number; profitAmount: number; est: number; lastOrder: string; isNew: boolean;
    }>();

    sales.filter((row) => row.period === "current" && inRange(row.saleDate, monthStart(month), monthEnd(month)) && Boolean(row.storeName.trim())).forEach((row) => {
      const store = storesByCode.get(row.storeCode);
      const key = row.storeCode || row.storeName;
      const item = map.get(key) || {
        code: row.storeCode,
        name: row.storeName,
        manager: normalizeManagerCode(store?.manager || row.manager) || "미지정",
        channel: row.storeType || (row.channel === "매장" || row.channel === "비매장" ? row.channel : "") || store?.storeType || "-",
        fullMonthSales: 0,
        currentSales: 0,
        profitAmount: 0,
        est: estByCode.get(row.storeCode) || 0,
        lastOrder: "",
        isNew: history !== null && !priorCodes.has(norm(row.storeCode)) && !priorNames.has(normalizeStoreNameKey(row.storeName)),
      };
      item.fullMonthSales += Number(row.salesAmount || 0);
      if (row.saleDate <= date) {
        item.currentSales += Number(row.salesAmount || 0);
        item.profitAmount += Number(row.profitAmount || 0);
        if (!item.lastOrder || row.saleDate > item.lastOrder) item.lastOrder = row.saleDate;
      }
      map.set(key, item);
    });
    return Array.from(map.values());
  }, [stores, sales, ests, month, date, history]);

  const rows = useMemo(() => {
    const keyword = search.trim();
    return allRows
      .filter((row) => mobileStoreSearchMatches(row.name, keyword))
      .filter((row) => manager === "전체" || row.manager === manager)
      .filter((row) => !newOnly || row.isNew)
      .filter((row) => {
        if (orderAge === "전체") return true;
        const elapsed = daysBetween(row.lastOrder, date);
        if (orderAge === "7일 미만") return elapsed < 7;
        if (orderAge === "7~13일") return elapsed >= 7 && elapsed < 14;
        return elapsed >= 14;
      })
      .sort((a, b) => b.currentSales - a.currentSales);
  }, [allRows, search, manager, newOnly, orderAge, date]);

  const managers = useMemo(() => {
    const configured = (managerConfigs || [])
      .filter((config) => config.active !== false)
      .slice()
      .sort((a, b) => a.order - b.order)
      .map((config) => normalizeManagerCode(config.name))
      .filter(Boolean);
    return ["미지정", ...Array.from(new Set(configured))];
  }, [managerConfigs]);
  const selectedRow = allRows.find((row) => (row.code || row.name) === selected) || null;
  const selectedDetails = useMemo(() => {
    if (!selectedRow) return [];
    return sales
      .filter((row) => {
        if (row.period !== "current") return false;
        if (!inRange(row.saleDate, monthStart(month), date)) return false;
        if (selectedRow.code) return norm(row.storeCode) === norm(selectedRow.code);
        return normalizeStoreNameKey(row.storeName) === normalizeStoreNameKey(selectedRow.name);
      })
      .slice()
      .sort((a, b) =>
        a.saleDate.localeCompare(b.saleDate) ||
        a.itemName.localeCompare(b.itemName, "ko-KR"),
      );
  }, [sales, selectedRow, month, date]);

  const orderStatus = (lastOrder: string) => {
    if (!lastOrder) return { label: "발주 없음", cls: "bg-slate-100 text-slate-500" };
    const elapsed = daysBetween(lastOrder, date);
    if (elapsed < 7) return { label: "7일 미만", cls: "bg-emerald-50 text-emerald-600" };
    if (elapsed < 14) return { label: "7일 경과", cls: "bg-orange-50 text-orange-500" };
    return { label: "14일 경과", cls: "bg-red-50 text-red-500" };
  };

  return (
    <div className="mobile-sales-view pb-24">
      <div className="mb-2 flex items-center justify-between gap-2">
        <h2 className="text-[14px] font-black text-slate-900">매출현황</h2>
        <div className="flex items-center gap-1.5">
          <select value={orderAge} onChange={(event) => setOrderAge(event.target.value)} className="mobile-order-age-filter h-9 rounded-xl border border-slate-200 bg-white px-2 font-bold text-slate-600 shadow-sm">
            <option value="전체">발주일 경과 필터</option>
            <option value="7일 미만">7일 미만</option>
            <option value="7~13일">7~13일</option>
            <option value="14일 이상">14일 이상</option>
          </select>
        </div>
      </div>

      <div className="mb-2 flex items-center gap-0">
        <button type="button" onClick={() => setNewOnly(false)} className={`mobile-all-filter h-8 rounded-l-lg border px-4 font-black ${!newOnly ? "border-blue-600 bg-blue-600 text-white" : "border-slate-200 bg-white text-slate-600"}`}>전체 {allRows.length}</button>
        <label className="mobile-new-filter flex h-8 items-center gap-2 rounded-r-lg border border-l-0 border-slate-200 bg-white px-3 font-black text-slate-700">
          신규
          <input type="checkbox" checked={newOnly} onChange={(event) => setNewOnly(event.target.checked)} className="peer sr-only" />
          <span className="relative h-4 w-7 rounded-full bg-slate-200 transition peer-checked:bg-blue-500 after:absolute after:left-0.5 after:top-0.5 after:h-3 after:w-3 after:rounded-full after:bg-white after:transition peer-checked:after:translate-x-3" />
        </label>
        <select value={manager} onChange={(event) => setManager(event.target.value)} className="mobile-manager-filter ml-auto h-8 rounded-lg border border-slate-200 bg-white px-2 font-bold text-slate-600">
          <option>전체</option>
          {managers.map((item) => <option key={item}>{item}</option>)}
        </select>
      </div>

      <div className="relative mb-2">
        <span className="pointer-events-none absolute left-3 top-1/2 -translate-y-1/2 text-[13px] text-slate-400">⌕</span>
        <input
          value={search}
          onChange={(event) => setSearch(event.target.value)}
          placeholder="거래처명 검색 · 초성 가능 (예: ㅁㅅㅌㅊ)"
          className="h-9 w-full rounded-xl border border-slate-200 bg-white pl-8 pr-9 text-[10.5px] font-bold text-slate-800 outline-none transition placeholder:font-semibold placeholder:text-slate-400 focus:border-blue-400 focus:ring-2 focus:ring-blue-100"
          aria-label="거래처명 검색"
          autoComplete="off"
        />
        {search && (
          <button
            type="button"
            onClick={() => setSearch("")}
            className="absolute right-1.5 top-1/2 flex h-6 w-6 -translate-y-1/2 items-center justify-center rounded-full text-[12px] font-black text-slate-400 hover:bg-slate-100 hover:text-slate-700"
            aria-label="검색어 지우기"
          >
            ×
          </button>
        )}
      </div>

      <div className="overflow-hidden rounded-xl border border-slate-100 bg-white shadow-sm">
        <div className="mobile-sales-grid grid grid-cols-[1.45fr_.65fr_.75fr_1.5fr_1.05fr_12px] items-center gap-1 bg-slate-50 px-2 py-2 text-[7.5px] font-black text-slate-600">
          <span>거래처명</span><span className="text-center">담당자</span><span className="text-center">채널</span><span className="text-center">마지막 발주일</span><span className="text-right text-blue-600">당일까지 매출</span><span />
        </div>
        <div className="divide-y divide-slate-100">
          {rows.map((row) => {
            const key = row.code || row.name;
            const status = orderStatus(row.lastOrder);
            return (
              <button key={key} type="button" onClick={() => setSelected(key)} className="mobile-sales-grid grid w-full grid-cols-[1.45fr_.65fr_.75fr_1.5fr_1.05fr_12px] items-center gap-1 px-2 py-2.5 text-left hover:bg-slate-50">
                <span className="truncate text-[10px] font-black text-slate-900">{row.name}</span>
                <span className="mx-auto rounded-full bg-slate-100 px-1.5 py-0.5 text-[7px] font-black text-slate-600">{row.manager}</span>
                <span className={`mx-auto rounded-full px-1.5 py-0.5 text-[7px] font-black ${row.channel === "매장" ? "bg-blue-50 text-blue-600" : "bg-orange-50 text-orange-500"}`}>{row.channel}</span>
                <span className="flex min-w-0 items-center justify-center gap-1 whitespace-nowrap text-[7.5px] font-bold text-slate-700"><span>▣</span><span>{row.lastOrder || "-"}</span><span className={`rounded-full px-1.5 py-0.5 text-[6.5px] font-black ${status.cls}`}>{status.label}</span></span>
                <span className="text-right text-[9px] font-black text-slate-900">{won(row.currentSales)}원</span>
                <span className="text-[13px] text-slate-400">›</span>
              </button>
            );
          })}
          {!rows.length && <div className="py-12 text-center text-xs text-slate-400">조건에 맞는 거래처가 없습니다.</div>}
        </div>
      </div>

      {selectedRow && (() => {
        const estRate = selectedRow.est ? (selectedRow.currentSales / selectedRow.est) * 100 : 0;
        const profitRate = selectedRow.currentSales ? (selectedRow.profitAmount / selectedRow.currentSales) * 100 : 0;
        return (
          <div className="fixed inset-0 z-[120] bg-slate-900/20" onMouseDown={() => setSelected(null)}>
            <div
              className="absolute inset-x-0 bottom-[calc(58px+env(safe-area-inset-bottom))] flex h-[68vh] max-h-[68vh] flex-col overflow-hidden rounded-t-[24px] border border-slate-200 bg-white shadow-2xl"
              onMouseDown={(event) => event.stopPropagation()}
            >
              <div className="shrink-0 px-3 pt-2">
                <div className="mx-auto mb-2 h-1 w-10 rounded-full bg-slate-300" />
                <div className="flex items-center gap-2">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-blue-50 text-[16px]">▥</div>
                  <h3 className="min-w-0 flex-1 truncate text-[15px] font-black text-slate-900">{selectedRow.name}</h3>
                  <span className="rounded-full bg-slate-100 px-2 py-0.5 text-[7px] font-black text-slate-600">{selectedRow.manager}</span>
                  <span className={`rounded-full px-2 py-0.5 text-[7px] font-black ${selectedRow.channel === "매장" ? "bg-blue-50 text-blue-600" : "bg-orange-50 text-orange-500"}`}>{selectedRow.channel}</span>
                  <button type="button" onClick={() => setSelected(null)} className="ml-auto text-[22px] leading-none text-slate-500">×</button>
                </div>
                <div className="mt-3 grid grid-cols-4 gap-1.5">
                  <MobileDetailMetric title="당월 전체 매출" value={`${won(selectedRow.fullMonthSales)}원`} sub="" />
                  <MobileDetailMetric title="당일까지 매출" value={`${won(selectedRow.currentSales)}원`} sub={selectedRow.fullMonthSales ? `달성률 ${pct((selectedRow.currentSales / selectedRow.fullMonthSales) * 100)}` : "달성률 -"} tone="blue" progress={selectedRow.fullMonthSales ? (selectedRow.currentSales / selectedRow.fullMonthSales) * 100 : 0} />
                  <MobileDetailMetric title="Time Gone 대비 EST 진척률" value={selectedRow.est ? pct(estRate) : "-"} sub="" tone="purple" progress={estRate} />
                  <MobileDetailMetric
                    title="이익금액 / 이익률"
                    value={`${won(selectedRow.profitAmount)}원`}
                    sub={`${profitAlertPrefix("salesStatus", profitRate, selectedRow.channel)}${pct(profitRate)}`}
                    tone="orange"
                    progress={profitRate}
                    alertClass={profitAlertClass("salesStatus", profitRate, selectedRow.channel)}
                  />
                </div>
              </div>

              <div className="mt-3 flex min-h-0 flex-1 flex-col border-t border-slate-100 px-3 pt-2">
                <div className="mb-2 flex shrink-0 items-center justify-between">
                  <div className="text-[9px] font-black text-slate-700">출고내역</div>
                  <div className="text-[7px] font-bold text-slate-400">{month.slice(5, 7)}/01 ~ {date.slice(5)}</div>
                </div>
                <div className="min-h-0 flex-1 overflow-y-auto overscroll-contain rounded-xl border border-slate-100 pb-[calc(24px+env(safe-area-inset-bottom))] [-webkit-overflow-scrolling:touch]">
                  <div className="sticky top-0 z-10 grid grid-cols-[.72fr_1.65fr_.5fr_.72fr_.9fr] gap-1 bg-slate-50 px-2 py-2 text-[7px] font-black text-slate-500">
                    <span>일자</span><span>품목명</span><span className="text-right">수량</span><span className="text-right">단가</span><span className="text-right">매출</span>
                  </div>
                  <div className="divide-y divide-slate-100">
                    {selectedDetails.map((row) => (
                      <div key={row.id} className="grid grid-cols-[.72fr_1.65fr_.5fr_.72fr_.9fr] items-center gap-1 px-2 py-2 text-[7.5px] text-slate-700">
                        <span className="whitespace-nowrap font-bold">{row.saleDate.slice(5)}</span>
                        <span className="truncate font-bold text-slate-900">{row.itemName || row.itemCode || "-"}</span>
                        <span className="text-right">{won(row.quantity)}</span>
                        <span className="text-right">{won(row.saleUnitPrice)}</span>
                        <span className="text-right font-black">{won(row.salesAmount)}</span>
                      </div>
                    ))}
                    {!selectedDetails.length && <div className="py-8 text-center text-[9px] text-slate-400">기준일까지 출고 내역이 없습니다.</div>}
                    <div className="h-6" aria-hidden="true" />
                  </div>
                </div>
              </div>
            </div>
          </div>
        );
      })()}
    </div>
  );
}


function MobileItemStatus({
  sales,
  month,
  date,
}: {
  sales: SalesRecord[];
  month: string;
  date: string;
}) {
  const [search, setSearch] = useState("");
  const [selectedItem, setSelectedItem] = useState<string | null>(null);

  const monthRows = useMemo(
    () => sales.filter((row) => row.period === "current" && inRange(row.saleDate, monthStart(month), monthEnd(month))),
    [sales, month],
  );

  const itemRows = useMemo(() => {
    const map = new Map<string, {
      key: string;
      itemCode: string;
      itemName: string;
      currentSales: number;
      fullMonthSales: number;
      profitAmount: number;
      quantity: number;
      orderCount: number;
    }>();

    monthRows.forEach((row) => {
      const key = norm(row.itemCode) || norm(row.itemName);
      if (!key) return;
      const item = map.get(key) || {
        key,
        itemCode: norm(row.itemCode),
        itemName: norm(row.itemName) || norm(row.itemCode) || "미지정 품목",
        currentSales: 0,
        fullMonthSales: 0,
        profitAmount: 0,
        quantity: 0,
        orderCount: 0,
      };
      item.fullMonthSales += Number(row.salesAmount || 0);
      if (row.saleDate <= date) {
        item.currentSales += Number(row.salesAmount || 0);
        item.profitAmount += Number(row.profitAmount || 0);
        item.quantity += Number(row.quantity || 0);
        item.orderCount += 1;
      }
      map.set(key, item);
    });

    return Array.from(map.values())
      .filter((row) => mobileStoreSearchMatches(`${row.itemName} ${row.itemCode}`, search))
      .sort((a, b) => b.currentSales - a.currentSales || a.itemName.localeCompare(b.itemName, "ko-KR"));
  }, [monthRows, date, search]);

  const selected = itemRows.find((row) => row.key === selectedItem) || null;
  const selectedDetails = useMemo(() => {
    if (!selectedItem) return [];
    return monthRows
      .filter((row) => (norm(row.itemCode) || norm(row.itemName)) === selectedItem && row.saleDate <= date)
      .slice()
      .sort((a, b) => b.saleDate.localeCompare(a.saleDate) || a.storeName.localeCompare(b.storeName, "ko-KR"));
  }, [monthRows, selectedItem, date]);

  return (
    <div className="mobile-item-view pb-24">
      <div className="mb-2 flex items-center justify-between gap-2">
        <div>
          <h2 className="text-[14px] font-black text-slate-900">품목현황</h2>
          <p className="mt-0.5 text-[8px] font-semibold text-slate-400">당월 품목별 출고 및 매출 현황</p>
        </div>
        <span className="rounded-full bg-blue-50 px-2 py-1 text-[8px] font-black text-blue-600">{itemRows.length}개 품목</span>
      </div>

      <div className="relative mb-2">
        <span className="pointer-events-none absolute left-3 top-1/2 -translate-y-1/2 text-[13px] text-slate-400">⌕</span>
        <input
          value={search}
          onChange={(event) => setSearch(event.target.value)}
          placeholder="품목명/품목코드 검색 · 초성 가능"
          className="h-9 w-full rounded-xl border border-slate-200 bg-white pl-8 pr-9 text-[10.5px] font-bold text-slate-800 outline-none transition placeholder:font-semibold placeholder:text-slate-400 focus:border-blue-400 focus:ring-2 focus:ring-blue-100"
          aria-label="품목 검색"
          autoComplete="off"
        />
        {search && (
          <button type="button" onClick={() => setSearch("")} className="absolute right-1.5 top-1/2 flex h-6 w-6 -translate-y-1/2 items-center justify-center rounded-full text-[12px] font-black text-slate-400 hover:bg-slate-100" aria-label="검색어 지우기">×</button>
        )}
      </div>

      <div className="overflow-hidden rounded-xl border border-slate-100 bg-white shadow-sm">
        <div className="grid grid-cols-[1.6fr_.8fr_.9fr_12px] items-center gap-1 bg-slate-50 px-2 py-2 text-[7.5px] font-black text-slate-600">
          <span>품목명</span><span className="text-right">수량</span><span className="text-right text-blue-600">당일까지 매출</span><span />
        </div>
        <div className="divide-y divide-slate-100">
          {itemRows.map((row) => (
            <button key={row.key} type="button" onClick={() => setSelectedItem(row.key)} className="grid w-full grid-cols-[1.6fr_.8fr_.9fr_12px] items-center gap-1 px-2 py-2.5 text-left hover:bg-slate-50">
              <span className="min-w-0">
                <span className="block truncate text-[10px] font-black text-slate-900">{row.itemName}</span>
                <span className="mt-0.5 block truncate text-[7px] font-semibold text-slate-400">{row.itemCode || "-"}</span>
              </span>
              <span className="text-right text-[9px] font-bold text-slate-700">{won(row.quantity)}</span>
              <span className="text-right text-[9px] font-black text-slate-900">{won(row.currentSales)}원</span>
              <span className="text-[13px] text-slate-400">›</span>
            </button>
          ))}
          {!itemRows.length && <div className="py-12 text-center text-xs text-slate-400">조건에 맞는 품목이 없습니다.</div>}
        </div>
      </div>

      {selected && (
        <div className="fixed inset-0 z-[120] bg-slate-900/20" onMouseDown={() => setSelectedItem(null)}>
          <div className="absolute inset-x-0 bottom-[calc(58px+env(safe-area-inset-bottom))] flex h-[76vh] max-h-[76vh] flex-col overflow-hidden rounded-t-[24px] border border-slate-200 bg-white shadow-2xl" onMouseDown={(event) => event.stopPropagation()}>
            <div className="shrink-0 px-3 pt-2">
              <div className="mx-auto mb-2 h-1 w-10 rounded-full bg-slate-300" />
              <div className="flex items-center gap-2">
                <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-blue-50 text-[16px]">◇</div>
                <div className="min-w-0 flex-1">
                  <h3 className="truncate text-[14px] font-black text-slate-900">{selected.itemName}</h3>
                  <div className="mt-0.5 text-[8px] font-semibold text-slate-400">{selected.itemCode || "-"}</div>
                </div>
                <button type="button" onClick={() => setSelectedItem(null)} className="text-[22px] leading-none text-slate-500">×</button>
              </div>

              <div className="mt-3 grid grid-cols-3 gap-1.5">
                <MobileDetailMetric title="당일까지 매출" value={`${won(selected.currentSales)}원`} sub="" tone="blue" />
                <MobileDetailMetric title="당월 전체 매출" value={`${won(selected.fullMonthSales)}원`} sub="" />
                <MobileDetailMetric title="이익금액" value={`${won(selected.profitAmount)}원`} sub={selected.currentSales ? `이익률 ${pct((selected.profitAmount / selected.currentSales) * 100)}` : "이익률 -"} tone="orange" />
              </div>
            </div>

            <div className="mt-3 flex min-h-0 flex-1 flex-col border-t border-slate-100 px-3 pt-2">
              <div className="mb-2 shrink-0 text-[9px] font-black text-slate-700">출고 상세</div>
              <div className="min-h-0 flex-1 overflow-y-auto overscroll-contain rounded-xl border border-slate-100 pb-[calc(24px+env(safe-area-inset-bottom))] [-webkit-overflow-scrolling:touch]">
                <div className="sticky top-0 z-10 grid grid-cols-[.85fr_1.5fr_.55fr_.8fr_.9fr] gap-1 bg-slate-50 px-2 py-2 text-[7px] font-black text-slate-500">
                  <span>출고일자</span><span>거래처</span><span className="text-right">수량</span><span className="text-right">단가</span><span className="text-right">매출</span>
                </div>
                <div className="divide-y divide-slate-100">
                  {selectedDetails.map((row) => (
                    <div key={row.id} className="grid grid-cols-[.85fr_1.5fr_.55fr_.8fr_.9fr] items-center gap-1 px-2 py-2 text-[7.5px] text-slate-700">
                      <span className="whitespace-nowrap font-bold">{row.saleDate.slice(5)}</span>
                      <span className="truncate font-bold text-slate-900">{row.storeName}</span>
                      <span className="text-right">{won(row.quantity)}</span>
                      <span className="text-right">{won(row.saleUnitPrice)}</span>
                      <span className="text-right font-black">{won(row.salesAmount)}</span>
                    </div>
                  ))}
                  {!selectedDetails.length && <div className="py-8 text-center text-[9px] text-slate-400">기준일까지 출고 내역이 없습니다.</div>}
                  <div className="h-6" aria-hidden="true" />
                </div>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function MobileDetailMetric({ title, value, sub, tone, progress, alertClass = "" }: { title: string; value: string; sub: string; tone?: "blue" | "purple" | "orange"; progress?: number; alertClass?: string }) {
  const bar = tone === "purple" ? "bg-purple-600" : tone === "orange" ? "bg-orange-500" : "bg-blue-600";
  return (
    <div className={`min-w-0 rounded-xl border border-slate-200 bg-white p-2 ${alertClass}`}>
      <div className="min-h-[24px] text-[7px] font-bold leading-tight text-slate-500">{title}</div>
      <div className="mt-1 break-all text-[11px] font-black leading-tight text-slate-900">{value}</div>
      {sub && <div className="mt-1 text-[7px] font-black text-slate-600">{sub}</div>}
      {typeof progress === "number" && <div className="mt-2 h-1 overflow-hidden rounded-full bg-slate-200"><div className={`h-full rounded-full ${bar}`} style={{ width: `${Math.min(100, Math.max(0, progress))}%` }} /></div>}
    </div>
  );
}

function BrandEstProgress({
  stores,
  sales,
  ests,
  month,
  date,
  compact = false,
}: {
  stores: Store[];
  sales: SalesRecord[];
  ests: EstRecord[];
  month: string;
  date?: string;
  compact?: boolean;
}) {
  const rows = useMemo(() => {
    const storesByCode = storeMap(stores);
    const byBrand = new Map<string, { est: number; sales: number; stores: Set<string> }>();
    const ensure = (brand: string) => {
      const key = displayBrand(brand) || "미지정";
      if (!byBrand.has(key)) byBrand.set(key, { est: 0, sales: 0, stores: new Set<string>() });
      return byBrand.get(key)!;
    };

    ests.filter((row) => row.month === month).forEach((row) => {
      const store = storesByCode.get(row.storeCode);
      if (!store || store.status !== "거래중") return;
      const item = ensure(store.brand);
      item.est += Number(row.amount || 0);
      item.stores.add(row.storeCode);
    });
    sales.filter((row) =>
      row.period === "current" &&
      inRange(row.saleDate, monthStart(month), date && date.startsWith(month) ? date : monthEnd(month))
    ).forEach((row) => {
      const store = storesByCode.get(row.storeCode);
      const item = ensure(store?.brand || row.brand);
      item.sales += Number(row.salesAmount || 0);
      item.stores.add(row.storeCode);
    });

    return Array.from(byBrand.entries())
      .map(([brand, value]) => ({
        brand,
        ...value,
        rate: value.est ? (value.sales / value.est) * 100 : 0,
      }))
      .filter((row) => row.est || row.sales)
      .sort((a, b) => b.rate - a.rate || b.sales - a.sales);
  }, [stores, sales, ests, month, date]);

  const totalEst = rows.reduce((total, row) => total + row.est, 0);
  const totalSales = rows.reduce((total, row) => total + row.sales, 0);
  const totalRate = totalEst ? (totalSales / totalEst) * 100 : 0;

  return (
    <div className="overflow-hidden rounded-2xl border border-amber-200 bg-white shadow-sm">
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-amber-200 bg-[#FFFDF2] px-4 py-3">
        <div>
          <div className="text-sm font-extrabold text-slate-900">브랜드별 EST 진척률</div>
          <div className="mt-0.5 text-[11px] font-semibold text-slate-500">당일까지 매출 ÷ 당월 EST</div>
        </div>
        <div className="rounded-lg border border-amber-200 bg-white px-3 py-1.5 text-xs font-extrabold text-orange-700">
          전체 {pct(totalRate)}
        </div>
      </div>
      <div className={`overflow-auto ${compact ? "max-h-[270px]" : "max-h-[340px]"}`}>
        <table className="w-full min-w-[700px] border-separate border-spacing-0 text-center text-xs whitespace-nowrap">
          <thead>
            <tr>
              <th className="sticky top-0 z-10 border border-slate-300 bg-amber-50 px-3 py-2">브랜드</th>
              <th className="sticky top-0 z-10 border border-slate-300 bg-amber-50 px-3 py-2">거래처 수</th>
              <th className="sticky top-0 z-10 border border-slate-300 bg-[#FFFDF2] px-3 py-2">당월 EST</th>
              <th className="sticky top-0 z-10 border border-slate-300 bg-[#FFF7FA] px-3 py-2">당일까지 매출</th>
              <th className="sticky top-0 z-10 border border-slate-300 bg-amber-50 px-3 py-2">EST 진척률</th>
            </tr>
          </thead>
          <tbody>
            {rows.map((row) => (
              <tr key={row.brand} className="hover:bg-amber-50/40">
                <td className="border border-slate-300 px-3 py-2 text-left font-extrabold">{row.brand}</td>
                <td className="border border-slate-300 px-3 py-2">{won(row.stores.size)}</td>
                <td className="border border-slate-300 px-3 py-2 text-right font-semibold">{won(row.est)}</td>
                <td className="border border-slate-300 px-3 py-2 text-right font-extrabold text-blue-700">{won(row.sales)}</td>
                <td className="border border-slate-300 px-3 py-2">
                  <div className="flex items-center gap-2">
                    <div className="h-2 flex-1 overflow-hidden rounded-full bg-slate-100">
                      <div className={`h-full rounded-full ${row.rate >= 100 ? "bg-emerald-500" : row.rate >= 70 ? "bg-amber-400" : "bg-orange-400"}`} style={{ width: `${Math.min(100, Math.max(0, row.rate))}%` }} />
                    </div>
                    <span className={`w-16 text-right font-extrabold ${row.rate >= 100 ? "text-emerald-700" : "text-orange-700"}`}>{pct(row.rate)}</span>
                  </div>
                </td>
              </tr>
            ))}
            {!rows.length && <tr><td colSpan={5} className="border border-slate-300 p-8 text-slate-500">표시할 브랜드 EST가 없습니다.</td></tr>}
          </tbody>
          <tfoot>
            <tr className="bg-slate-100 font-extrabold">
              <td className="border border-slate-300 px-3 py-2 text-left">합계</td>
              <td className="border border-slate-300 px-3 py-2">-</td>
              <td className="border border-slate-300 px-3 py-2 text-right">{won(totalEst)}</td>
              <td className="border border-slate-300 px-3 py-2 text-right text-blue-700">{won(totalSales)}</td>
              <td className="border border-slate-300 px-3 py-2 text-right text-orange-700">{pct(totalRate)}</td>
            </tr>
          </tfoot>
        </table>
      </div>
    </div>
  );
}

// 사업자번호/거래처코드의 하이픈, 공백 등 표기 차이를 동일한 코드로 비교합니다.
// 거래처명만 동일하다는 이유로 서로 다른 번호를 병합하지는 않습니다.
function estCodeKey(value: unknown): string {
  const code = norm(value).trim();
  const compact = code.replace(/[\s-]/g, "");
  return /^\d+$/.test(compact) ? compact : code;
}

// EST 저장 형식은 유지하고, 화면에서 조회할 때 실제 거래처코드로 연결합니다.
// 표준 사업자번호 구분자와 지점 구분자를 구별하고, 이전에 하이픈 없이 저장된
// EST도 지원합니다. 별칭 후보가 여러 개이면 같은 코드 후보 안에서 이름까지
// 일치하는 경우에만 연결하며, 이름만 같은 다른 사업자번호로 이동하지 않습니다.
function createEstStoreResolver(stores: Store[]) {
  const byCode = new Map<string, Store[]>();
  const byLegacyCode = new Map<string, Store[]>();
  const byName = new Map<string, Store[]>();
  const codeKey = (value: unknown) => norm(value)
    .replace(/\s/g, "")
    .replace(/^(\d{3})-(\d{2})-(\d{5})(?=-|$)/, "$1$2$3");
  const add = (map: Map<string, Store[]>, key: string, store: Store) => {
    if (!key) return;
    const candidates = map.get(key);
    if (candidates) candidates.push(store);
    else map.set(key, [store]);
  };
  stores.forEach((store) => {
    add(byCode, codeKey(store.code), store);
    add(byLegacyCode, estCodeKey(store.code), store);
    add(byName, normalizeStoreNameKey(store.name), store);
  });
  const choose = (candidates: Store[], name: string): Store | undefined => {
    if (candidates.length === 1) return candidates[0];
    const matches = name
      ? candidates.filter((store) => normalizeStoreNameKey(store.name) === name)
      : [];
    return matches.length === 1 ? matches[0] : undefined;
  };
  return (record: Pick<EstRecord, "storeCode" | "storeName">): Store | undefined => {
    const code = codeKey(record.storeCode);
    const name = normalizeStoreNameKey(record.storeName);
    if (!code) return choose(byName.get(name) || [], name);
    const direct = byCode.get(code);
    if (direct?.length) return choose(direct, name);
    return choose(byLegacyCode.get(estCodeKey(record.storeCode)) || [], name);
  };
}

// 월초관리의 사업자번호/거래처코드를 모든 화면의 표시 기준으로 사용합니다.
// 원본 입력 코드, EST 저장 비교키, 지점 구분 코드는 변경하지 않습니다.
const masterDisplayCodeLookupCache = new WeakMap<Store[], Map<string, Store | null>>();
function findStoreByMasterCode(stores: Store[], inputCode: unknown, inputName?: unknown): Store | undefined {
  const rawCode = norm(inputCode);
  if (!rawCode) return undefined;
  const exact = storeMap(stores).get(rawCode);
  if (exact) return exact;
  let map = masterDisplayCodeLookupCache.get(stores);
  if (!map) {
    map = new Map<string, Store | null>();
    for (const store of stores) {
      const key = estCodeKey(store.code);
      if (!key) continue;
      if (map.has(key) && map.get(key)?.code !== store.code) map.set(key, null);
      else if (!map.has(key)) map.set(key, store);
    }
    masterDisplayCodeLookupCache.set(stores, map);
  }
  const key = estCodeKey(rawCode);
  const match = map.get(key);
  if (match) return match;
  // 표기 충돌이 있으면 다른 사업자의 코드로 임의 치환하지 않습니다.
  const nameKey = normalizeStoreNameKey(inputName);
  if (!nameKey) return undefined;
  const candidates = stores.filter((store) => estCodeKey(store.code) === key && normalizeStoreNameKey(store.name) === nameKey);
  return candidates.length === 1 ? candidates[0] : undefined;
}

function estStoreByCode(stores: Store[]): Map<string, Store> {
  const byCode = new Map<string, Store>();
  stores.forEach((store) => {
    const key = estCodeKey(store.code);
    if (key) byCode.set(key, store);
  });
  return byCode;
}

// 월초관리에서 실제 이관을 확정한 코드만 매출/EST 공통 연결에 사용합니다.
// 전년동월 비교용으로 단순 등록한 기록은 확정된 코드 변경이 아닙니다.
function isConfirmedStoreCodeMigration(mapping: StoreCodeMapping) {
  const memo = norm(mapping.memo);
  return memo.includes("매출 이관 완료") || memo.includes("코드 연결 확정");
}

// EST 입력 화면과 대시보드가 반드시 같은 거래처 명단/분류를 사용합니다.
// 월초관리 기준정보를 대시보드에서 별도로 재집계하지 않습니다.
// 매출 이관 완료로 기록된 코드에 한해서 이전 EST를 현재 거래처코드로 연결합니다.
// 조회 시에는 합계만 통합하고, 실제 D1 EST 원본은 임의로 삭제하지 않습니다.
function reconcileMigratedEsts(ests: EstRecord[], mappings: StoreCodeMapping[], stores: Store[]): EstRecord[] {
  const currentByCode = estStoreByCode(stores);
  const completed = new Map<string, string>();
  mappings.forEach((mapping) => {
    const oldCode = estCodeKey(mapping.oldCode);
    const currentCode = estCodeKey(mapping.currentCode);
    if (isConfirmedStoreCodeMigration(mapping) && oldCode && currentCode && oldCode !== currentCode) {
      completed.set(oldCode, currentCode);
    }
  });
  const resolve = (input: string) => {
    let code = estCodeKey(input);
    const visited = new Set<string>();
    while (completed.has(code) && !visited.has(code)) {
      visited.add(code);
      code = completed.get(code)!;
    }
    return code;
  };
  const totals = new Map<string, EstRecord>();
  ests.forEach((row) => {
    const code = resolve(row.storeCode);
    const key = `${row.month}\u0000${code}`;
    const master = findStoreByMasterCode(stores, code, row.storeName);
    const currentName = master?.name || currentByCode.get(code)?.name;
    const displayCode = master?.code || row.storeCode;
    const prev = totals.get(key);
    if (prev) {
      prev.amount += Number(row.amount || 0);
      if (currentName) prev.storeName = currentName;
    } else {
      // EST의 내부 중복 비교는 정규화 코드로 유지하지만, 표시는 마스터 코드 원형을 유지합니다.
      totals.set(key, { ...row, storeCode: displayCode, storeName: currentName || row.storeName,
        amount: Number(row.amount || 0) });
    }
  });
  return Array.from(totals.values());
}

function getEstEntryStores(stores: Store[], sales: SalesRecord[], month: string,
  codeMappings: StoreCodeMapping[], totalStoreMasterCodes: string[], ests: EstRecord[]): Store[] {
    const byCode = estStoreByCode(stores);
    const retiredCodes = new Set(
      codeMappings
        // 매출 이관을 실제로 완료한 코드만 EST 목록에서 제외합니다.
        // 단순 코드 변경 매핑만 등록한 상태라면 이전 코드의 미이관 매출을 숨기지 않습니다.
        .filter((mapping) =>
          isConfirmedStoreCodeMigration(mapping) &&
          norm(mapping.oldCode) &&
          norm(mapping.currentCode) &&
          norm(mapping.oldCode) !== norm(mapping.currentCode),
        )
        .map((mapping) => estCodeKey(mapping.oldCode)),
    );
    const allowedCodes = new Set(totalStoreMasterCodes.map((code) => estCodeKey(code)).filter(Boolean));
    const candidateRows = sales
      .filter((row) => {
        if (row.period === "current") {
          return row.refMonth === month || row.refMonth === previousMonth(month);
        }
        return (row.period === "prevMonth" || row.period === "prevYear") && row.refMonth === month;
      })
      .sort((left, right) => {
        const priority = (row: SalesRecord) => row.period === "current" && row.refMonth === month ? 3 : row.period === "prevMonth" || (row.period === "current" && row.refMonth === previousMonth(month)) ? 2 : 1;
        return priority(right) - priority(left) || right.saleDate.localeCompare(left.saleDate);
      });
    for (const row of candidateRows) {
      const code = estCodeKey(row.storeCode);
      if (!code || byCode.has(code) || retiredCodes.has(code)) continue;
      // 총 거래처 리스트의 코드 목록이 있으면 구 코드나 이미 삭제된 거래처를 되살리지 않습니다.
      if (allowedCodes.size > 0 && !allowedCodes.has(code)) continue;
      const manager = normalizeManagerCode(row.manager);
      // 담당자나 거래처명을 확인할 수 없는 원본 행은 임의로 EST 담당자를 지정하지 않습니다.
      if (!manager || !norm(row.storeName)) continue;
      const activePeriod = row.period !== "prevYear";
      const storeType = norm(row.storeType) || (row.channel === "매장" || row.channel === "비매장" ? row.channel : "비매장");
      byCode.set(code, {
        code: findStoreByMasterCode(stores, row.storeCode, row.storeName)?.code ||
          totalStoreMasterCodes.find((masterCode) => estCodeKey(masterCode) === code) || row.storeCode,
        name: byCode.get(code)?.name || row.storeName,
        manager,
        storeType,
        channel: norm(row.channel) || storeType,
        brand: displayBrand(row.brand || row.storeName),
        status: activePeriod ? "거래중" : "거래종료",
      });
    }
    // 재벌치킨: 월초관리에는 SY/비매장으로 등록됐지만 EST 조회용 stores에
    // 누락된 운영 사례를 보완합니다. EST 원본의 월별 금액이나 매출을 변경하지 않습니다.
    // 코드와 거래처명이 모두 일치하는 실제 EST 레코드에 한해서만 적용합니다.
    const jaebeolCode = "6465001377";
    const hasJaebeolEst = ests.some((row) =>
      row.month === month && estCodeKey(row.storeCode) === jaebeolCode && norm(row.storeName) === "재벌치킨");
    if (hasJaebeolEst && !byCode.has(jaebeolCode) && !retiredCodes.has(jaebeolCode)) {
      byCode.set(jaebeolCode, {
        code: jaebeolCode, name: "재벌치킨", manager: "SY", storeType: "비매장",
        channel: "비매장", brand: "재벌치킨", status: "거래중",
      });
    }
    return Array.from(byCode.values()).filter((store) => !retiredCodes.has(estCodeKey(store.code)));
}


// Independent D1-backed monthly notes: never share the EST amount save path.
type EstMonthlyNote = {
  month: string; store_code: string; content: string; revision: number;
  updated_by: string; updated_at: string;
};
function useMonthlyEstNotes(month: string) {
  const [notes,setNotes] = useState<EstMonthlyNote[]>([]);
  const [loading,setLoading] = useState(false);
  const [error,setError] = useState('');
  const reload = async () => {
    setLoading(true);
    try {
      const result=await fetch(`/api/est-notes?month=${encodeURIComponent(month)}`,{cache:'no-store'});
      const data=await result.json() as {notes?:EstMonthlyNote[];error?:string};
      if(!result.ok) throw new Error(data.error || `HTTP ${result.status}`);
      setNotes(Array.isArray(data.notes)?data.notes:[]);
      setError('');
    } catch(e) {setError(e instanceof Error?e.message:'메모 조회 실패');}
    finally {setLoading(false);}
  };
  useEffect(()=>{let cancelled=false;
    setNotes([]);setError('');setLoading(true);
    fetch(`/api/est-notes?month=${encodeURIComponent(month)}`,{cache:'no-store'})
      .then(async r=>{const data=await r.json() as {notes?:EstMonthlyNote[];error?:string};if(!r.ok)throw new Error(data.error || `HTTP ${r.status}`);return data;})
      .then(data=>{if(!cancelled){setNotes(Array.isArray(data.notes)?data.notes:[]);setError('');}})
      .catch(e=>{if(!cancelled)setError(e instanceof Error?e.message:'메모 조회 실패');})
      .finally(()=>{if(!cancelled)setLoading(false);});
    return ()=>{cancelled=true;};
  },[month]);
  const getNote=(code:string)=>notes.find(n=>n.store_code===code);
  const saveNote=async (code:string, content:string, revision:number)=>{
    const response=await fetch('/api/est-notes',{method:'PUT',headers:{'Content-Type':'application/json'},
      body:JSON.stringify({month,storeCode:code,content,revision})});
    const data=await response.json() as {note?:EstMonthlyNote;error?:string};
    if(!response.ok || !data.note){
      if(response.status===409) await reload();
      throw new Error(response.status===409?'다른 직원이 먼저 수정했습니다. 최신 내용을 불러왔으니 다시 확인해주세요.':data.error||`메모 저장 실패 (${response.status})`);
    }
    setNotes(old=>[...old.filter(n=>n.store_code!==code),data.note!]);
    return data.note;
  };
  return {getNote,saveNote,loading,error,reload};
}

function EstQuickEntry({
  stores,
  codeMappings,
  totalStoreMasterCodes,
  setStores,
  sales,
  ests,
  setEsts,
  saveEstsSafely,
  targets,
  setTargets,
  month,
  date,
  timeGone,
  canEditManager,
  isAdmin,
  managerConfigs,
  pendingNewStoreEsts,
  setPendingNewStoreEsts,
  onSummaryChange,
}: {
  stores: Store[];
  codeMappings: StoreCodeMapping[];
  totalStoreMasterCodes: string[];
  setStores: (v: Store[]) => void;
  sales: SalesRecord[];
  ests: EstRecord[];
  setEsts: React.Dispatch<React.SetStateAction<EstRecord[]>>;
  saveEstsSafely: (base: EstRecord[], desired: EstRecord[]) => Promise<EstRecord[]>;
  targets: TargetRecord[];
  setTargets: React.Dispatch<React.SetStateAction<TargetRecord[]>>;
  month: string;
  date: string;
  timeGone: ReturnType<typeof getTimeGone>;
  canEditManager: (manager: string) => boolean;
  isAdmin: boolean;
  managerConfigs: ManagerConfig[];
  pendingNewStoreEsts: PendingNewStoreEst[];
  setPendingNewStoreEsts: React.Dispatch<React.SetStateAction<PendingNewStoreEst[]>>;
  onSummaryChange: (summary: EstHeaderSummary | null) => void;
}) {
  const activeManagers = useMemo(
    () => managerConfigs
      .filter((config) => config.active)
      .map((config) => ({ ...config, name: config.name.trim().toUpperCase() }))
      .filter((config, index, list) => list.findIndex((item) => item.name === config.name) === index)
      .sort((a, b) => a.order - b.order || a.name.localeCompare(b.name, "ko-KR")),
    [managerConfigs],
  );
  // EST 화면의 거래처 명단만 보완합니다. 매출/EST 원본과 저장 마스터는 변경하지 않습니다.
  // 월초관리의 총 거래처 리스트가 매출 자료에서 발견하는 업체도 EST에서 보이게 합니다.
  const estListingStores = useMemo(() =>
    getEstEntryStores(stores, sales, month, codeMappings, totalStoreMasterCodes, ests),
    [stores, sales, month, codeMappings, totalStoreMasterCodes, ests]);
  const estNotes=useMonthlyEstNotes(month);
  const [noteStore,setNoteStore]=useState<{code:string;name:string}|null>(null);
  const [noteDraft,setNoteDraft]=useState('');
  const [noteSaving,setNoteSaving]=useState(false);
  const showNoteEditor=(store:{code:string;name:string})=>{
    setNoteStore({code:store.code,name:store.name});
    setNoteDraft(estNotes.getNote(store.code)?.content || '');
  };
  const saveNoteEditor=async()=>{
    if(!noteStore || noteSaving)return;
    setNoteSaving(true);
    try {
      await estNotes.saveNote(noteStore.code,noteDraft,estNotes.getNote(noteStore.code)?.revision||0);
      setNoteStore(null);
    } catch(error){alert(error instanceof Error?error.message:'메모 저장 실패');}
    finally{setNoteSaving(false);}
  };
  const [selectedManager, setSelectedManager] = useState<Manager>("");
  const [newStoreType, setNewStoreType] = useState<StoreType>("매장");
  const [newStoreName, setNewStoreName] = useState("");
  const [newStoreEstAmount, setNewStoreEstAmount] = useState(0);
  const [newStoreModalOpen, setNewStoreModalOpen] = useState(false);
  const [searchTerm, setSearchTerm] = useState("");
  const [entryStatusView, setEntryStatusView] = useState<"all" | "entered" | "missing">("all");
  const [estTimeGoneView, setEstTimeGoneView] = useState<"all" | "green" | "yellow" | "orange" | "red" | "unavailable">("all");
  const canEdit = Boolean(selectedManager) && canEditManager(selectedManager);
  const [draftEsts, setDraftEsts] = useState<EstRecord[]>(ests);
  const [hasUnsavedEstChanges, setHasUnsavedEstChanges] = useState(false);
  const [savingEst, setSavingEst] = useState(false);
  const [conflictRequiresConfirmation, setConflictRequiresConfirmation] = useState(false);
  const draftBaselineRef = useRef<EstRecord[]>(ests);
  const draftRevisionRef = useRef(0);

  useEffect(() => {
    if (!hasUnsavedEstChanges) {
      draftBaselineRef.current = ests;
      setDraftEsts(ests);
    }
  }, [ests, hasUnsavedEstChanges]);

  useEffect(() => {
    const warn = (event: BeforeUnloadEvent) => {
      if (!hasUnsavedEstChanges) return;
      event.preventDefault();
      event.returnValue = "";
    };
    window.addEventListener("beforeunload", warn);
    return () => window.removeEventListener("beforeunload", warn);
  }, [hasUnsavedEstChanges]);

  const saveEstChanges = async () => {
    if (!hasUnsavedEstChanges || savingEst) return;
    if (conflictRequiresConfirmation) {
      if (!window.confirm("다른 사용자가 변경한 거래처의 최신 EST를 확인했습니다.\n내가 입력한 금액으로 해당 거래처를 다시 저장하시겠습니까?")) return;
      setConflictRequiresConfirmation(false);
    }
    const revision = draftRevisionRef.current;
    setSavingEst(true);
    try {
      const saved = await saveEstsSafely(draftBaselineRef.current, draftEsts);
      if (revision === draftRevisionRef.current) {
        draftBaselineRef.current = saved;
        setDraftEsts(saved);
        setHasUnsavedEstChanges(false);
        setConflictRequiresConfirmation(false);
        alert(`${month} EST 변경사항이 저장되었습니다.`);
      } else {
        // Preserve edits typed while the network request was in progress.
        draftBaselineRef.current = saved;
        alert("이전 입력은 저장됐습니다. 저장 중 추가한 변경사항은 다시 저장해주세요.");
      }
    } catch (error) {
      // On a conflict, keep only MY edited rows atop the latest server copy.
      // This avoids re-submitting stale, unrelated coworkers' amounts on retry.
      const problem = error as Error & {serverRecords?: EstRecord[]; conflict?: boolean};
      if (problem.conflict && Array.isArray(problem.serverRecords)) {
        const keyOf = (row: EstRecord) => `${row.month}\u0000${estCodeKey(row.storeCode)}`;
        const previousBase = new Map(draftBaselineRef.current.map((row) => [keyOf(row), row]));
        const edited = new Map(draftEsts.map((row) => [keyOf(row), row]));
        const server = reconcileMigratedEsts(problem.serverRecords, codeMappings, stores);
        const merged = new Map(server.map((row) => [keyOf(row), row]));
        for (const [key, row] of edited) {
          if (Number(previousBase.get(key)?.amount || 0) !== Number(row.amount || 0)) merged.set(key, row);
        }
        for (const [key, row] of previousBase) {
          if (!edited.has(key) && Number(row.amount || 0) !== 0) merged.set(key, {...row, amount: 0});
        }
        draftBaselineRef.current = server;
        setDraftEsts(Array.from(merged.values()));
        setConflictRequiresConfirmation(true);
      }
      alert(error instanceof Error ? error.message : "EST 저장 실패: 입력값은 유지됩니다.");
    } finally {
      setSavingEst(false);
    }
  };

  const addPendingNewStoreEst = () => {
    const name = newStoreName.trim();
    if (!selectedManager) return alert("담당자를 먼저 선택해주세요.");
    if (!name) return alert("신규 거래처명을 입력해주세요.");
    if (newStoreEstAmount <= 0) return alert("EST 금액을 0원보다 크게 입력해주세요.");
    const normalizedSelectedManager = norm(selectedManager).trim().toUpperCase();
    const duplicate = pendingNewStoreEsts.some(
      (row) =>
        row.month === month &&
        norm(row.manager).trim().toUpperCase() === normalizedSelectedManager &&
        normalizeStoreNameKey(row.storeName) === normalizeStoreNameKey(name),
    );
    if (duplicate) return alert("같은 월·담당자·거래처명으로 등록된 신규 EST가 이미 있습니다.");
    setPendingNewStoreEsts((prev) => [
      ...prev,
      {
        id: `pending-est-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
        month,
        manager: selectedManager,
        storeType: newStoreType,
        storeName: name,
        amount: newStoreEstAmount,
        createdAt: new Date().toISOString(),
      },
    ]);
    setNewStoreName("");
    setNewStoreEstAmount(0);
    setNewStoreModalOpen(false);
    alert(`${name} 신규 거래처 EST를 월초관리에 등록했습니다.`);
  };

  useEffect(() => {
    if (!activeManagers.length) {
      setSelectedManager("");
      return;
    }
    if (!activeManagers.some((config) => config.name === selectedManager)) {
      setSelectedManager(activeManagers[0].name);
    }
  }, [activeManagers, selectedManager]);
  const [statusView, setStatusView] = useState<"active" | "paused" | "ended">("active");
  const [estHistoryStoreCode, setEstHistoryStoreCode] = useState("");
  const [estHistoryCategory, setEstHistoryCategory] = useState<StoreHistoryEntry["category"]>("일시중단");
  const [estHistoryContent, setEstHistoryContent] = useState("");
  const [channelView, setChannelView] = useState<"all" | "store" | "nonStore">("all");
  const [entryView, setEntryView] = useState<"store" | "brand">("store");
  const [openBrand, setOpenBrand] = useState("");
  const [editingStoreCode, setEditingStoreCode] = useState("");
  const [frozenRowOrder, setFrozenRowOrder] = useState<string[]>([]);
  const [sortKey, setSortKey] = useState<
    | "brand"
    | "name"
    | "manager"
    | "channel"
    | "status"
    | "prevYearSales"
    | "prevSales"
    | "currentSales"
    | "estTimeGoneRate"
    | "est"
  >("name");
  const [sortDirection, setSortDirection] = useState<SortDirection>("asc");
  const prevMonth = previousMonth(month);
  const prevYearMonthValue = previousYearMonth(month);

  const estMap = useMemo(() => {
    const map = new Map<string, number>();
    draftEsts
      .filter((e) => e.month === month)
      .forEach((e) => {
        const codeKey = estCodeKey(e.storeCode);
        if (!codeKey) return;
        map.set(codeKey, (map.get(codeKey) || 0) + Number(e.amount || 0));
      });
    return map;
  }, [draftEsts, month]);

  const targetByType = useMemo(() => {
    const totals = { store: 0, nonStore: 0 };

    targets
      .filter((t) => t.month === month && !t.storeCode)
      .forEach((t) => {
        if (t.storeType === "매장") totals.store += Number(t.amount || 0);
        else if (t.storeType === "비매장")
          totals.nonStore += Number(t.amount || 0);
      });

    return totals;
  }, [targets, month]);

  const prevEstMap = useMemo(() => {
    const map = new Map<string, number>();
    draftEsts
      .filter((e) => e.month === prevMonth)
      .forEach((e) => {
        const codeKey = estCodeKey(e.storeCode);
        if (!codeKey) return;
        map.set(codeKey, (map.get(codeKey) || 0) + Number(e.amount || 0));
      });
    return map;
  }, [draftEsts, prevMonth]);

  const prevSalesMap = useMemo(() => {
    const map = new Map<string, number>();
    sales
      .filter((row) => row.period === "prevMonth" && row.refMonth === month)
      .forEach((row) => {
        const codeKey = estCodeKey(row.storeCode);
        if (!codeKey) return;
        map.set(codeKey, (map.get(codeKey) || 0) + Number(row.salesAmount || 0));
      });

    // 전월 비교용 업로드가 없고 실제 전월 데이터가 current로 저장되어 있는 경우를 대비한 보조 계산입니다.
    if (map.size === 0) {
      sales
        .filter((row) => row.period === "current" && inRange(row.saleDate, monthStart(prevMonth), monthEnd(prevMonth)))
        .forEach((row) => {
        const codeKey = estCodeKey(row.storeCode);
        if (!codeKey) return;
        map.set(codeKey, (map.get(codeKey) || 0) + Number(row.salesAmount || 0));
      });
    }

    return map;
  }, [sales, month, prevMonth]);

  const currentSalesMap = useMemo(() => {
    const map = new Map<string, number>();
    const effectiveDate = date.startsWith(month) ? date : monthEnd(month);
    sales
      .filter(
        (row) =>
          row.period === "current" &&
          inRange(row.saleDate, monthStart(month), effectiveDate),
      )
      .forEach((row) =>
        map.set(
          estCodeKey(row.storeCode),
          (map.get(estCodeKey(row.storeCode)) || 0) + Number(row.salesAmount || 0),
        ),
      );
    return map;
  }, [sales, month, date]);

  const prevYearSalesMap = useMemo(() => {
    const map = new Map<string, number>();
    sales
      .filter((row) => row.period === "prevYear" && row.refMonth === month)
      .forEach((row) =>
        map.set(
          estCodeKey(row.storeCode),
          (map.get(estCodeKey(row.storeCode)) || 0) + Number(row.salesAmount || 0),
        ),
      );

    // 전년동월 비교용 업로드가 없고 실제 전년동월 데이터가 current로 저장되어 있는 경우를 대비한 보조 계산입니다.
    if (map.size === 0) {
      sales
        .filter(
          (row) =>
            row.period === "current" &&
            inRange(
              row.saleDate,
              monthStart(prevYearMonthValue),
              monthEnd(prevYearMonthValue),
            ),
        )
        .forEach((row) => {
          const codeKey = estCodeKey(row.storeCode);
          if (!codeKey) return;
          map.set(codeKey, (map.get(codeKey) || 0) + Number(row.salesAmount || 0));
        });
    }

    return map;
  }, [sales, month, prevYearMonthValue]);

  const rows = useMemo(() => {
    const statusOrder: Record<Store["status"], number> = {
      거래중: 0,
      기타: 1,
      거래종료: 2,
    };

    const getSortValue = (store: Store): string | number => {
      const prevYearSales = prevYearSalesMap.get(estCodeKey(store.code)) || 0;
      const prevSales = prevSalesMap.get(estCodeKey(store.code)) || 0;
      const est = estMap.get(estCodeKey(store.code)) || 0;

      switch (sortKey) {
        case "brand":
          return displayBrand(store.brand);
        case "manager":
          return store.manager || "";
        case "channel":
          return store.storeType === "매장" ? "매장" : "비매장";
        case "status":
          return statusOrder[store.status];
        case "prevYearSales":
          return prevYearSales;
        case "prevSales":
          return prevSales;
        case "currentSales":
          return currentSalesMap.get(estCodeKey(store.code)) || 0;
        case "estTimeGoneRate": {
          const currentSales = currentSalesMap.get(estCodeKey(store.code)) || 0;
          const timeGoneEst = est * (timeGone.timeGoneRate / 100);
          return timeGoneEst ? (currentSales / timeGoneEst) * 100 : -1;
        }
        case "est":
          return est;
        case "name":
        default:
          return store.name || "";
      }
    };

    const filtered = estListingStores
      .filter((store) => {
        if (statusView === "active") return store.status === "거래중";
        if (statusView === "paused") return store.status === "기타";
        return store.status === "거래종료";
      })
      .filter((store) => store.manager.trim().toUpperCase() === selectedManager)
      .filter((store) => {
        if (channelView === "store") return estStoreClassification(store) === "매장";
        if (channelView === "nonStore") return estStoreClassification(store) === "비매장";
        return true;
      })
      .filter((store) => {
        const query = searchTerm.trim().toLowerCase();
        if (!query) return true;
        return [displayBrand(store.brand), store.name, store.code, store.manager]
          .some((value) => String(value || "").toLowerCase().includes(query));
      })
      .filter((store) => {
        const entered = Number(estMap.get(estCodeKey(store.code)) || 0) !== 0;
        if (entryStatusView === "entered") return entered;
        if (entryStatusView === "missing") return !entered;
        return true;
      })
      .filter((store) => {
        if (estTimeGoneView === "all") return true;
        const est = Number(estMap.get(estCodeKey(store.code)) || 0);
        const currentSales = Number(currentSalesMap.get(estCodeKey(store.code)) || 0);
        const timeGoneEst = est * (timeGone.timeGoneRate / 100);
        if (!timeGoneEst) return estTimeGoneView === "unavailable";
        const rate = (currentSales / timeGoneEst) * 100;
        if (estTimeGoneView === "green") return rate >= 100;
        if (estTimeGoneView === "yellow") return rate >= 70 && rate < 100;
        if (estTimeGoneView === "red") return rate < 40;
        if (estTimeGoneView === "orange") return rate >= 40 && rate < 70;
        return false;
      });

    const sorted = [...filtered].sort((a, b) => {
      const av = getSortValue(a);
      const bv = getSortValue(b);
      const direction = sortDirection === "asc" ? 1 : -1;

      if (typeof av === "number" && typeof bv === "number") {
        return (av - bv) * direction;
      }

      return String(av).localeCompare(String(bv), "ko-KR", { numeric: true }) * direction;
    });

    if (!editingStoreCode || frozenRowOrder.length === 0) return sorted;
    const orderMap = new Map<string, number>(frozenRowOrder.map((code, index) => [code, index]));
    return [...sorted].sort((a, b) =>
      (orderMap.get(a.code) ?? Number.MAX_SAFE_INTEGER) -
      (orderMap.get(b.code) ?? Number.MAX_SAFE_INTEGER),
    );
  }, [
    estListingStores,
    selectedManager,
    statusView,
    channelView,
    sortKey,
    sortDirection,
    prevYearSalesMap,
    prevSalesMap,
    estMap,
    currentSalesMap,
    timeGone.timeGoneRate,
    editingStoreCode,
    frozenRowOrder,
    searchTerm,
    entryStatusView,
    estTimeGoneView,
  ]);

  const openBrandStores = useMemo(() => {
    if (!openBrand) return [];
    return estListingStores
      .filter((store) => displayBrand(store.brand) === openBrand)
      .filter((store) => store.manager.trim().toUpperCase() === selectedManager)
      .sort((a, b) => a.name.localeCompare(b.name, "ko-KR", { numeric: true }));
  }, [estListingStores, openBrand, selectedManager]);

  const brandEntryRows = useMemo(() => {
    const grouped = new Map<string, Store[]>();
    rows.forEach((store) => {
      const brand = displayBrand(store.brand) || "미지정";
      grouped.set(brand, [...(grouped.get(brand) || []), store]);
    });
    return Array.from(grouped.entries())
      .map(([brand, groupedStores]) => ({
        brand,
        stores: groupedStores,
        est: groupedStores.reduce((sum, store) => sum + Number(estMap.get(estCodeKey(store.code)) || 0), 0),
        prevEst: groupedStores.reduce((sum, store) => sum + Number(prevEstMap.get(estCodeKey(store.code)) || 0), 0),
        prevSales: groupedStores.reduce((sum, store) => sum + Number(prevSalesMap.get(estCodeKey(store.code)) || 0), 0),
        prevYearSales: groupedStores.reduce((sum, store) => sum + Number(prevYearSalesMap.get(estCodeKey(store.code)) || 0), 0),
      }))
      .sort((a, b) => a.brand.localeCompare(b.brand, "ko-KR", { numeric: true }));
  }, [rows, estMap, prevEstMap, prevSalesMap, prevYearSalesMap]);

  const managerInfo = useMemo(() => {
    const managerStores = estListingStores.filter(
      (store) =>
        store.manager.trim().toUpperCase() === selectedManager,
    );

    return {
      total: managerStores.length,
      store: managerStores.filter((store) => store.storeType === "매장").length,
      nonStore: managerStores.filter((store) => store.storeType !== "매장").length,
      active: managerStores.filter((store) => store.status === "거래중").length,
      paused: managerStores.filter((store) => store.status === "기타").length,
      ended: managerStores.filter((store) => store.status === "거래종료").length,
    };
  }, [estListingStores, selectedManager]);

  const filteredEstTotal = rows.reduce(
    (total, store) => total + Number(estMap.get(estCodeKey(store.code)) || 0),
    0,
  );
  const filteredStoreCount = rows.filter((store) => store.storeType === "매장").length;
  const filteredNonStoreCount = rows.filter((store) => store.storeType !== "매장").length;
  const storeEstTotal = rows
    .filter((store) => store.storeType === "매장")
    .reduce((total, store) => total + Number(estMap.get(estCodeKey(store.code)) || 0), 0);
  const nonStoreEstTotal = rows
    .filter((store) => store.storeType !== "매장")
    .reduce((total, store) => total + Number(estMap.get(estCodeKey(store.code)) || 0), 0);
  const selectedManagerEstSummary = useMemo(() => {
    const selectedStores = estListingStores.filter(
      (store) => store.manager.trim().toUpperCase() === selectedManager,
    );
    const selectedCodes = new Set(selectedStores.map((store) => estCodeKey(store.code)));
    const totals = { storeEst: 0, nonStoreEst: 0, totalEst: 0 };
    const selectedStoreMap = new Map(selectedStores.map((store) => [estCodeKey(store.code), store]));
    draftEsts
      .filter((row) => row.month === month && selectedCodes.has(estCodeKey(row.storeCode)))
      .forEach((row) => {
        const amount = Number(row.amount || 0);
        totals.totalEst += amount;
        const classification = estStoreClassification(selectedStoreMap.get(estCodeKey(row.storeCode)));
        if (classification === "매장") totals.storeEst += amount;
        else if (classification === "비매장") totals.nonStoreEst += amount;
      });
    return totals;
  }, [estListingStores, draftEsts, month, selectedManager]);

  const selectedChannelLabel =
    channelView === "store" ? "매장" : channelView === "nonStore" ? "비매장" : "전체 채널";
  const selectedStatusLabel =
    statusView === "active" ? "거래중" : statusView === "paused" ? "기타" : "거래종료";
  const selectedManagerConfig = activeManagers.find((config) => config.name === selectedManager);
  const canEditTarget = canEdit && Boolean(selectedManagerConfig?.canTarget);
  const targetTotal = targetByType.store + targetByType.nonStore;

  useEffect(() => {
    if (!selectedManager) {
      onSummaryChange(null);
      return;
    }
    onSummaryChange({
      manager: selectedManager,
      storeEst: selectedManagerEstSummary.storeEst,
      nonStoreEst: selectedManagerEstSummary.nonStoreEst,
      targetTotal,
    });
    return () => onSummaryChange(null);
  }, [selectedManager, selectedManagerEstSummary.storeEst, selectedManagerEstSummary.nonStoreEst, targetTotal, onSummaryChange]);

  const selectedManagerStoreCodes = useMemo(
    () =>
      new Set(
        estListingStores
          .filter(
            (store) =>
              store.manager.trim().toUpperCase() === selectedManager,
          )
          .map((store) => estCodeKey(store.code)),
      ),
    [estListingStores, selectedManager],
  );

  const selectedManagerEstInputCount = useMemo(
    () =>
      draftEsts.filter(
        (row) =>
          row.month === month &&
          selectedManagerStoreCodes.has(estCodeKey(row.storeCode)) &&
          Number(row.amount || 0) !== 0,
      ).length,
    [draftEsts, month, selectedManagerStoreCodes],
  );

  const openBrandEstTotal = useMemo(
    () =>
      openBrandStores.reduce(
        (total, store) => total + Number(estMap.get(estCodeKey(store.code)) || 0),
        0,
      ),
    [openBrandStores, estMap],
  );

  const openBrandEnteredCount = useMemo(
    () =>
      openBrandStores.filter(
        (store) => Number(estMap.get(estCodeKey(store.code)) || 0) !== 0,
      ).length,
    [openBrandStores, estMap],
  );

  const resetSelectedManagerEst = () => {
    if (!canEdit || !selectedManager) return;

    if (selectedManagerEstInputCount === 0) {
      alert(`${selectedManager} 담당자의 ${month} 당월 EST 입력값이 없습니다.`);
      return;
    }

    const confirmed = window.confirm(
      `${selectedManager} 담당자의 ${month} 당월 EST ${selectedManagerEstInputCount}건을 모두 0으로 초기화하시겠습니까?\n\n전월 EST, Target, 거래처 정보는 유지됩니다.`,
    );

    if (!confirmed) return;

    setDraftEsts((prev) =>
      prev.map((row) =>
        row.month === month && selectedManagerStoreCodes.has(estCodeKey(row.storeCode))
          ? { ...row, amount: 0 }
          : row,
      ),
    );

    draftRevisionRef.current += 1;
    setHasUnsavedEstChanges(true);
    alert(
      `${selectedManager} 담당자의 ${month} 당월 EST ${selectedManagerEstInputCount}건을 초기화했습니다. 저장 버튼을 눌러야 최종 반영됩니다.`,
    );
  };

  const handleSort = (key: typeof sortKey) => {
    if (sortKey === key) {
      setSortDirection((prev) => (prev === "asc" ? "desc" : "asc"));
      return;
    }
    setSortKey(key);
    setSortDirection("asc");
  };

  const sortMark = (key: typeof sortKey) => {
    if (sortKey !== key) return "↕";
    return sortDirection === "asc" ? "↑" : "↓";
  };

  const updateEst = (store: Store, amount: number) => {
    if (!canEdit || store.status !== "거래중") return;
    setDraftEsts((prev) => {
      const storeCodeKey = estCodeKey(store.code);
      const exists = prev.some((row) => row.month === month && estCodeKey(row.storeCode) === storeCodeKey);
      if (exists) {
        return prev.map((row) =>
          row.month === month && estCodeKey(row.storeCode) === storeCodeKey
            ? { ...row, storeName: store.name, amount }
            : row,
        );
      }
      return [...prev, { storeCode: store.code, storeName: store.name, month, amount }];
    });
    draftRevisionRef.current += 1;
    setHasUnsavedEstChanges(true);
  };

  const updateBrandEst = (groupedStores: Store[], amount: number) => {
    if (!canEdit) return;
    const activeStores = groupedStores.filter((store) => store.status === "거래중");
    if (!activeStores.length) return;
    const representative = activeStores[0];
    const groupedCodes = new Set(groupedStores.map((store) => estCodeKey(store.code)));
    const representativeCodeKey = estCodeKey(representative.code);
    setDraftEsts((prev) => {
      const next = prev.map((row) =>
        row.month === month && groupedCodes.has(estCodeKey(row.storeCode))
          ? { ...row, amount: estCodeKey(row.storeCode) === representativeCodeKey ? amount : 0 }
          : row,
      );
      const representativeExists = next.some(
        (row) => row.month === month && estCodeKey(row.storeCode) === representativeCodeKey,
      );
      return representativeExists
        ? next
        : [...next, { storeCode: representative.code, storeName: representative.name, month, amount }];
    });
    draftRevisionRef.current += 1;
    setHasUnsavedEstChanges(true);
  };

  const updateStoreStatus = (store: Store, status: Store["status"]) => {
    // EST와 월초관리 거래처 리스트는 동일한 ablab_stores_v15 마스터를 사용합니다.
    // EST에서 상태를 변경하면 즉시 공통 마스터에 저장하고, 월초관리에도 반영합니다.
    // 담당자들은 입력기간이 잠긴 뒤에도 상태와 히스토리를 관리할 수 있습니다.
    if (!selectedManager) return;
    setStores(stores.some((row) => norm(row.code) === norm(store.code))
      ? stores.map((row) => norm(row.code) === norm(store.code) ? { ...row, status } : row)
      : [...stores, { ...store, status }]);
    if (status === "기타") setEstHistoryStoreCode(store.code);
    else if (estHistoryStoreCode === store.code) {
      setEstHistoryStoreCode("");
      setEstHistoryContent("");
    }
  };

  const saveEstStoreHistory = () => {
    const content = estHistoryContent.trim();
    const target = estListingStores.find((row) => row.code === estHistoryStoreCode);
    if (!target || target.status !== "기타") return alert("거래상태가 기타인 거래처만 히스토리를 작성할 수 있습니다.");
    if (!content) return alert("히스토리 내용을 입력해주세요.");
    const entry: StoreHistoryEntry = {
      id: `store-history-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      createdAt: new Date().toISOString(),
      category: estHistoryCategory,
      content,
      author: selectedManager || target.manager || "",
    };
    setStores(stores.some((row) => row.code === target.code)
      ? stores.map((row) => row.code === target.code ? { ...row, history: [entry, ...(row.history || [])] } : row)
      : [...stores, { ...target, history: [entry, ...(target.history || [])] }]);
    setEstHistoryContent("");
  };

  const updateTargetByType = (storeType: StoreType, amount: number) => {
    if (!canEditTarget) return;
    setTargets((prev) => {
      const withoutCurrentMonthTarget = prev.filter(
        (row) =>
          row.month !== month ||
          (row.storeType !== storeType && !row.storeCode),
      );

      return [
        ...withoutCurrentMonthTarget,
        {
          storeType,
          month,
          amount,
        },
      ];
    });
  };

  return (
    <div className="space-y-2">
      {noteStore && (
        <div className="fixed inset-0 z-[230] flex items-center justify-center bg-black/40 p-4" onMouseDown={()=>setNoteStore(null)}>
          <div className="w-full max-w-xl rounded-2xl bg-white p-5 shadow-2xl" onMouseDown={event=>event.stopPropagation()}>
            <div className="mb-3 flex items-center justify-between"><div><h3 className="text-base font-black">{noteStore.name} · EST 메모</h3><p className="text-xs text-slate-500">{month} · EST 금액과 별도로 저장 · 언제든 수정 가능</p></div><button type="button" onClick={()=>setNoteStore(null)} className="rounded border px-3 py-1">닫기</button></div>
            <textarea value={noteDraft} onChange={event=>setNoteDraft(event.target.value)} maxLength={3000} rows={5} className="w-full rounded-xl border border-slate-300 p-3 text-sm outline-none focus:border-orange-500" placeholder="해당 월 예상 매출 관련 내용을 입력하세요." />
            <div className="mt-2 text-xs text-slate-500">{estNotes.getNote(noteStore.code)?.updated_by ? `마지막 수정: ${estNotes.getNote(noteStore.code)?.updated_by} · ${estNotes.getNote(noteStore.code)?.updated_at}` : '아직 작성된 메모 없음'}</div>
            <div className="mt-4 flex justify-end"><button type="button" disabled={noteSaving} onClick={saveNoteEditor} className="rounded-lg bg-blue-600 px-4 py-2 text-sm font-bold text-white disabled:opacity-50">{noteSaving?'저장 중...':'메모만 저장'}</button></div>
          </div>
        </div>
      )}
      <div className="flex flex-wrap items-end justify-between gap-2 px-1 pb-1">
        <div className="flex min-w-0 flex-wrap items-baseline gap-x-5 gap-y-1">
          <h2 className="text-lg font-black tracking-tight text-slate-900">0. EST 입력</h2>
          {estNotes.error && <p className="text-xs font-bold text-red-600">EST 메모 조회 오류: {estNotes.error} (기존 EST 금액에는 영향 없음)</p>}
          <p className="text-[11px] font-semibold text-slate-500">
            브랜드 또는 거래처별로 EST 목표를 입력하고 관리합니다.
          </p>
        </div>
        <div className="text-[11px] font-bold text-slate-500">
          {selectedManager} 담당 · 매장 {won(managerInfo.store)}개 · 비매장 {won(managerInfo.nonStore)}개 · 전체 {won(managerInfo.total)}개
        </div>
      </div>

      <div className="overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-sm">
        <div className="flex flex-wrap items-end gap-3 border-b border-slate-200 bg-white px-4 py-3">
          <label className="w-[150px] shrink-0">
            <span className="mb-1 block text-[10px] font-extrabold text-slate-500">담당자</span>
            <select value={selectedManager} onChange={(event) => setSelectedManager(event.target.value)} className="h-10 w-full rounded-lg border border-slate-300 bg-white px-3 text-sm font-extrabold text-slate-800 outline-none focus:border-violet-500 focus:ring-2 focus:ring-violet-100" aria-label="EST 담당자 선택">
              {activeManagers.map((config) => { const managerStoreCount = estListingStores.filter((store) => store.manager.trim().toUpperCase() === config.name).length; return <option key={config.name} value={config.name}>{config.name} ({managerStoreCount})</option>; })}
            </select>
          </label>
          <div className={`flex h-9 items-center rounded-lg border px-3 text-[11px] font-extrabold ${canEdit ? "border-emerald-200 bg-emerald-50 text-emerald-700" : "border-red-200 bg-red-50 text-red-600"}`}>{canEdit ? `🔓 ${selectedManager} 입력 가능` : `🔒 ${selectedManager} 입력 잠금`}</div>
          <div className="flex min-h-10 items-center gap-4 pb-0.5 text-[12px] font-bold text-slate-600"><span>거래처 <strong className="text-slate-900">{won(managerInfo.total)}개</strong></span><span className="h-4 w-px bg-slate-200" /><span>매장 <strong className="text-slate-900">{won(managerInfo.store)}개</strong></span><span className="h-4 w-px bg-slate-200" /><span>비매장 <strong className="text-slate-900">{won(managerInfo.nonStore)}개</strong></span></div>
          <div className="ml-auto flex items-center gap-2">
            <button type="button" onClick={resetSelectedManagerEst} disabled={!canEdit || selectedManagerEstInputCount === 0} className="h-9 rounded-lg border border-slate-200 bg-slate-50 px-3 text-[11px] font-extrabold text-slate-600 transition hover:border-rose-200 hover:bg-rose-50 hover:text-rose-700 disabled:cursor-not-allowed disabled:opacity-40" title={`${selectedManager} 담당자의 ${month} 당월 EST만 초기화합니다.`}>↻ 당월 EST 초기화 ({selectedManagerEstInputCount}건)</button>
            <button type="button" onClick={saveEstChanges} disabled={!hasUnsavedEstChanges || savingEst} className="h-9 rounded-lg bg-blue-600 px-4 text-[11px] font-extrabold text-white shadow-sm transition hover:bg-blue-700 disabled:cursor-not-allowed disabled:bg-slate-200 disabled:text-slate-500" title="입력한 EST 변경사항을 저장합니다.">{savingEst ? "저장 확인 중..." : hasUnsavedEstChanges ? "EST 저장 · 변경사항 있음" : "변경사항 없음"}</button>
          </div>
        </div>

        <div className="flex flex-wrap items-stretch gap-3 bg-slate-50/40 px-4 py-3">
          <div className="grid min-w-[560px] flex-1 grid-cols-3 gap-3">
            <div className="rounded-xl border border-emerald-100 bg-emerald-50/50 px-4 py-3 shadow-sm"><div className="text-[11px] font-extrabold text-slate-500">매장 EST 합계</div><div className="mt-1 text-xl font-black tracking-tight text-slate-900">{won(selectedManagerEstSummary.storeEst)}원</div><div className="mt-1 text-[10px] font-bold text-slate-400">{selectedManager} · 매장 {won(managerInfo.store)}개</div></div>
            <div className="rounded-xl border border-blue-100 bg-blue-50/50 px-4 py-3 shadow-sm"><div className="text-[11px] font-extrabold text-slate-500">비매장 EST 합계</div><div className="mt-1 text-xl font-black tracking-tight text-slate-900">{won(selectedManagerEstSummary.nonStoreEst)}원</div><div className="mt-1 text-[10px] font-bold text-slate-400">{selectedManager} · 비매장 {won(managerInfo.nonStore)}개</div></div>
            <div className="rounded-xl border border-violet-100 bg-violet-50/50 px-4 py-3 shadow-sm"><div className="text-[11px] font-extrabold text-slate-500">전체 EST 합계</div><div className="mt-1 text-xl font-black tracking-tight text-slate-900">{won(selectedManagerEstSummary.totalEst)}원</div><div className="mt-1 text-[10px] font-bold text-slate-400">전체 거래처 {won(managerInfo.total)}개</div></div>
          </div>
          {selectedManagerConfig?.canTarget && <div className="w-[360px] max-w-full shrink-0 overflow-hidden rounded-xl border border-orange-200 bg-orange-50/50 shadow-sm"><div className="border-b border-orange-200 bg-orange-100/70 px-4 py-2 text-left text-[13px] font-extrabold text-slate-900">Target 입력</div><div className="grid grid-cols-2 divide-x divide-orange-200"><label className="px-3 py-2.5 text-center text-[12px] font-bold text-slate-700">비매장 Target<input type="text" inputMode="numeric" disabled={!canEditTarget} value={targetByType.nonStore ? won(targetByType.nonStore) : ""} onChange={(e) => updateTargetByType("비매장", num(e.target.value))} placeholder={canEditTarget ? "0" : "입력 기간 종료"} className="mt-1 h-8 w-full min-w-0 rounded-lg border border-orange-200 bg-white px-2 text-right text-[13px] font-extrabold text-slate-900 outline-none focus:border-orange-500 disabled:bg-slate-100 disabled:text-slate-500" /></label><label className="px-3 py-2.5 text-center text-[12px] font-bold text-slate-700">매장 Target<input type="text" inputMode="numeric" disabled={!canEditTarget} value={targetByType.store ? won(targetByType.store) : ""} onChange={(e) => updateTargetByType("매장", num(e.target.value))} placeholder={canEditTarget ? "0" : "입력 기간 종료"} className="mt-1 h-8 w-full min-w-0 rounded-lg border border-orange-200 bg-white px-2 text-right text-[13px] font-extrabold text-slate-900 outline-none focus:border-orange-500 disabled:bg-slate-100 disabled:text-slate-500" /></label></div></div>}
        </div>

        <div className="flex flex-wrap items-end gap-3 border-t border-slate-200 bg-white px-4 py-3">
          <div><div className="mb-1 text-[10px] font-extrabold text-slate-500">입력 방식</div><div className="flex items-center gap-2"><button type="button" onClick={() => setEntryView("store")} className={`h-9 rounded-lg px-4 text-xs font-extrabold transition ${entryView === "store" ? "bg-blue-600 text-white shadow-sm" : "border border-slate-300 bg-white text-slate-600"}`}>▦ 거래처별 입력</button><button type="button" onClick={() => setEntryView("brand")} className={`h-9 rounded-lg px-4 text-xs font-extrabold transition ${entryView === "brand" ? "bg-blue-600 text-white shadow-sm" : "border border-slate-300 bg-white text-slate-600"}`}>◇ 브랜드별 입력</button></div></div>
          <div className="mx-1 h-10 w-px bg-slate-200" />
          <label className="relative block w-[360px] max-w-full"><span className="mb-1 block text-[10px] font-extrabold text-slate-500">거래처 검색</span><span className="pointer-events-none absolute bottom-[9px] left-3 text-slate-400">⌕</span><input value={searchTerm} onChange={(event) => setSearchTerm(event.target.value)} placeholder="거래처명 · 코드 · 브랜드 검색" className="h-9 w-full rounded-lg border border-slate-300 bg-white pl-8 pr-3 text-xs font-semibold outline-none focus:border-blue-500 focus:ring-2 focus:ring-blue-100" /></label>
          <label className="flex flex-col gap-1"><span className="text-[10px] font-extrabold text-slate-500">채널</span><select value={channelView} onChange={(e) => setChannelView(e.target.value as "all" | "store" | "nonStore")} className="h-9 rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold text-slate-700"><option value="all">전체 채널</option><option value="store">매장</option><option value="nonStore">비매장</option></select></label>
          <label className="flex flex-col gap-1"><span className="text-[10px] font-extrabold text-slate-500">입력상태</span><select value={entryStatusView} onChange={(event) => setEntryStatusView(event.target.value as "all" | "entered" | "missing")} className="h-9 rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold text-slate-700"><option value="all">전체</option><option value="entered">입력 완료</option><option value="missing">미입력</option></select></label>
          {entryView === "store" && <label className="flex flex-col gap-1"><span className="text-[10px] font-extrabold text-slate-500">당월 EST Time Gone 대비 진척률</span><select value={estTimeGoneView} onChange={(event) => setEstTimeGoneView(event.target.value as "all" | "green" | "yellow" | "orange" | "red" | "unavailable")} className="h-9 rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold text-slate-700"><option value="all">전체</option><option value="green">100% 이상 · 초록</option><option value="yellow">70% 이상 ~ 100% 미만 · 노랑</option><option value="orange">40% 이상 ~ 70% 미만 · 주황</option><option value="red">40% 미만 · 빨강</option><option value="unavailable">계산 불가</option></select></label>}
          <label className="flex flex-col gap-1"><span className="text-[10px] font-extrabold text-slate-500">거래상태</span><select value={statusView} onChange={(event) => setStatusView(event.target.value as "active" | "paused" | "ended")} className="h-9 rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold text-slate-700"><option value="active">거래중</option><option value="paused">기타</option><option value="ended">거래종료</option></select></label>
          <button type="button" onClick={() => setNewStoreModalOpen(true)} disabled={!selectedManager} className="ml-auto h-9 rounded-lg border border-emerald-600 bg-emerald-600 px-5 text-xs font-extrabold text-white shadow-sm transition hover:bg-emerald-700 disabled:cursor-not-allowed disabled:border-slate-300 disabled:bg-slate-300">+ 신규 거래처 생성</button>
        </div>
      </div>

        <div
          className="flex min-h-[420px] flex-col overflow-hidden rounded-2xl border border-slate-300 bg-white shadow-sm"
          style={{ height: "clamp(470px, calc(100vh - 300px), 760px)" }}
        >
          <div className="isolate min-h-0 flex-1 overflow-y-auto overflow-x-hidden pb-3 pr-2">
            {entryView === "brand" ? (
              <table className="w-full min-w-[980px] border-separate border-spacing-0 text-center text-[12px] whitespace-nowrap">
                <thead>
                  <tr>
                    <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">브랜드</th>
                    <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">포함 거래처 / 센터</th>
                    <th className="sticky top-0 z-20 border border-slate-300 bg-[#F7FCEB] px-3 py-2">전년동월 매출</th>
                    <th className="sticky top-0 z-20 border border-slate-300 bg-[#F3FAFD] px-3 py-2">전월 매출</th>
                    <th className="sticky top-0 z-20 border border-slate-300 bg-[#F3FAFD] px-3 py-2">전월 EST</th>
                    <th className="sticky top-0 z-20 border border-slate-300 bg-yellow-100 px-3 py-2">{month} 브랜드 EST 입력</th>
                  </tr>
                </thead>
                <tbody>
                  {brandEntryRows.map((row) => (
                    <tr key={row.brand} className="hover:bg-orange-50/60">
                      <td className="border border-slate-300 px-3 py-2 font-extrabold text-orange-800">{row.brand}</td>
                      <td className="max-w-[420px] border border-slate-300 px-3 py-2 text-left">
                        <div className="truncate font-semibold text-slate-800" title={row.stores.map((store) => store.name).join("\n")}>
                          {row.stores.map((store) => store.name).join(" · ")}
                        </div>
                      </td>
                      <td className="border border-slate-300 px-3 py-2 text-right font-semibold">{won(row.prevYearSales)}</td>
                      <td className="border border-slate-300 px-3 py-2 text-right font-semibold">{won(row.prevSales)}</td>
                      <td className="border border-slate-300 px-3 py-2 text-right font-semibold">{won(row.prevEst)}</td>
                      <td className="border border-slate-300 px-3 py-2">
                        <input
                          type="text"
                          inputMode="numeric"
                          disabled={!canEdit || !row.stores.some((store) => store.status === "거래중")}
                          value={row.est ? won(row.est) : ""}
                          data-est-amount="true"
                          onChange={(event) => updateBrandEst(row.stores, num(event.target.value))}
                          placeholder="0"
                          title="같은 브랜드의 여러 센터를 한 거래처로 묶어 입력합니다."
                          className="h-9 w-full min-w-[170px] rounded-lg border border-slate-300 bg-white px-3 text-right text-sm font-bold text-slate-900 outline-none focus:border-orange-500 disabled:bg-slate-100 disabled:text-slate-500"
                        />
                      </td>
                    </tr>
                  ))}
                  {!brandEntryRows.length && (
                    <tr><td colSpan={6} className="border border-slate-300 p-8 text-slate-500">선택한 조건에 해당하는 브랜드가 없습니다.</td></tr>
                  )}
                </tbody>
              </table>
            ) : (
            <table className="w-full min-w-[1740px] border-separate border-spacing-0 text-center text-[12px] whitespace-nowrap">
              <thead>
                <tr className="bg-slate-100">
                  {[
                    ["brand", "브랜드", "bg-slate-100"],
                    ["name", "거래처명", "bg-slate-100"],
                    ["manager", "담당자", "bg-slate-100"],
                    ["channel", "채널", "bg-slate-100"],
                    ["status", "거래상태", "bg-slate-100"],
                    ["prevYearSales", "전년동월 매출", "bg-[#F7FCEB]"],
                    ["prevSales", "전월 매출", "bg-[#F3FAFD]"],
                    ["currentSales", "당일까지 매출", "bg-[#FFF4E6]"],
                    ["est", `${month} EST 입력`, "bg-yellow-100"],
                    ["estTimeGoneRate", "당월 EST Time Gone 대비 진척률", "bg-yellow-100"],
                    ["memo", "EST 메모", "bg-yellow-50"],
                  ].map(([key, label, background]) => (
                    <th
                      key={key}
                      className={`sticky top-0 z-20 border border-slate-300 px-3 py-2 font-bold text-black ${background}`}
                    >
                      <button
                        type="button"
                        disabled={key === "memo"}
                        onClick={() => { if (key !== "memo") handleSort(key as typeof sortKey); }}
                        className="inline-flex w-full items-center justify-center gap-1.5 whitespace-nowrap hover:text-orange-700"
                        title={`${label} 정렬`}
                      >
                        <span className={key === "est" || key === "estTimeGoneRate" ? "text-[14px]" : ""}>
                          {label}
                        </span>
                        <span className={`text-[11px] ${sortKey === key ? "text-orange-600" : "text-slate-400"}`}>
                          {sortMark(key as typeof sortKey)}
                        </span>
                      </button>
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {rows.map((store) => {
                  const value = estMap.get(estCodeKey(store.code)) || 0;
                  const prevYearSales = prevYearSalesMap.get(estCodeKey(store.code)) || 0;
                  const prevSales = prevSalesMap.get(estCodeKey(store.code)) || 0;
                  const currentSales = currentSalesMap.get(estCodeKey(store.code)) || 0;
                  const timeGoneEst = Number(value || 0) * (timeGone.timeGoneRate / 100);
                  const estTimeGoneRate = timeGoneEst ? (currentSales / timeGoneEst) * 100 : 0;
                  const rateTone = !timeGoneEst
                    ? "bg-slate-100 text-slate-500 ring-slate-200"
                    : estTimeGoneRate >= 100
                      ? "bg-emerald-100 text-emerald-800 ring-emerald-300"
                      : estTimeGoneRate >= 70
                        ? "bg-yellow-100 text-yellow-900 ring-yellow-300"
                        : estTimeGoneRate < 40
                          ? "bg-red-100 text-red-800 ring-red-300"
                          : "bg-orange-100 text-orange-800 ring-orange-300";
                  return (
                    <tr key={store.code} className="hover:bg-orange-50/60">
                      <td className="border border-slate-300 px-3 py-2 text-center">
                        <button
                          type="button"
                          onClick={() => setOpenBrand(displayBrand(store.brand))}
                          className="max-w-[190px] truncate rounded-lg bg-orange-50 px-2 py-1 font-extrabold text-orange-800 hover:bg-orange-100 hover:underline"
                          title={`${displayBrand(store.brand)} 거래처별 매출 및 EST 입력`}
                        >
                          {displayBrand(store.brand)}
                        </button>
                      </td>
                      <td className="border border-slate-300 px-3 py-2 text-center font-semibold text-slate-900"><StoreNameHistoryLink name={store.name} store={stores.find((entry) => norm(entry.code) === norm(store.code))} /></td>
                      <td className="border border-slate-300 px-3 py-2 font-bold text-slate-900">{store.manager}</td>
                      <td className="border border-slate-300 px-3 py-2 text-slate-700">{store.storeType === "매장" ? "매장" : "비매장"}</td>
                      <td className="border border-slate-300 px-3 py-2">
                        <select
                          value={store.status}
                          disabled={!selectedManager}
                          onChange={(e) => updateStoreStatus(store, e.target.value as Store["status"])}
                          className={`h-8 min-w-[106px] rounded-lg border border-slate-300 bg-white px-2 text-xs font-extrabold outline-none disabled:opacity-70 ${
                            store.status === "거래중"
                              ? "text-black"
                              : store.status === "기타"
                                ? "text-blue-600"
                                : "text-red-600"
                          }`}
                        >
                          <option value="거래중">거래중</option>
                          <option value="기타">기타</option>
                          <option value="거래종료">거래종료</option>
                        </select>
                        {store.status === "기타" && (
                          <button type="button" onClick={() => setEstHistoryStoreCode(store.code)} className="ml-1 h-8 rounded-lg border border-amber-300 bg-amber-50 px-2 text-[10px] font-black text-amber-800 hover:bg-amber-100">히스토리</button>
                        )}
                      </td>
                      <td className="border border-slate-300 px-3 py-2 text-right font-semibold text-slate-900">{won(prevYearSales)}</td>
                      <td className="border border-slate-300 px-3 py-2 text-right font-semibold text-slate-900">{won(prevSales)}</td>
                      <td className="border border-slate-300 bg-orange-50/40 px-3 py-2 text-right font-extrabold text-slate-900">{won(currentSales)}</td>
                      <td className="border border-slate-300 px-3 py-2">
                        <input
                          type="text"
                          inputMode="numeric"
                          disabled={!canEdit || store.status !== "거래중"}
                          value={value ? won(value) : ""}
                          onFocus={() => {
                            setEditingStoreCode(store.code);
                            setFrozenRowOrder(rows.map((row) => row.code));
                          }}
                          data-est-amount="true"
                          onChange={(e) => updateEst(store, num(e.target.value))}
                          onBlur={() => {
                            setEditingStoreCode("");
                            setFrozenRowOrder([]);
                          }}
                          placeholder={store.status === "거래중" ? "0" : "입력 제외"}
                          title={
                            store.status === "거래중"
                              ? `${month} EST 입력`
                              : "기타·거래종료 거래처는 당월 EST를 입력할 수 없습니다."
                          }
                          className="h-9 w-full min-w-[150px] rounded-lg border border-slate-300 bg-white px-3 text-right text-sm font-bold text-slate-900 outline-none focus:border-orange-500 disabled:cursor-not-allowed disabled:bg-slate-100 disabled:text-slate-500"
                        />
                      </td>
                      <td className="border border-slate-300 px-3 py-2">
                        <span
                          className={`inline-flex min-w-[96px] justify-center rounded-full px-3 py-1.5 text-xs font-extrabold ring-2 shadow-sm ${rateTone}`}
                          title={`당일까지 매출 ${won(currentSales)}원 ÷ (당월 EST ${won(value)}원 × Time Gone ${pct(timeGone.timeGoneRate)})`}
                        >
                          {timeGoneEst ? pct(estTimeGoneRate) : "-"}
                        </span>
                      </td>
                      <td className="border border-slate-300 px-2 py-2 text-center">
                        <button type="button" onClick={()=>showNoteEditor(store)}
                          className="rounded-lg border border-amber-200 bg-white px-2 py-1.5 text-base leading-none text-amber-800 hover:bg-amber-50">
                          <span role="img" aria-label={estNotes.getNote(store.code)?.content?.trim()?'메모 보기·수정':'메모 작성'} title={estNotes.getNote(store.code)?.content?.trim()?'메모 보기·수정':'메모 작성'}>📝</span>
                        </button>
                      </td>
                    </tr>
                  );
                })}
                {!rows.length && (
                  <tr>
                    <td colSpan={10} className="border border-slate-300 p-8 text-center text-slate-500">
                      선택한 담당자·채널·거래상태에 해당하는 거래처가 없습니다.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
            )}
            <div aria-hidden="true" className="h-3" />
          </div>

          <div className="flex min-h-[48px] shrink-0 flex-wrap items-center justify-between gap-x-5 gap-y-2 border-t border-slate-300 bg-slate-50 px-4 py-2.5 text-[12px] font-bold text-slate-700">
            <div className="flex flex-wrap items-center gap-x-4 gap-y-1">
              <span className="font-extrabold text-slate-900">
                현재 필터 거래처 <strong className="text-orange-600">{won(rows.length)}개</strong>
              </span>
              <span>매장 {won(filteredStoreCount)}개</span>
              <span>비매장 {won(filteredNonStoreCount)}개</span>
              <span className="text-slate-500">
                {selectedManager} · {selectedChannelLabel} · {selectedStatusLabel}
              </span>
            </div>
            <div className="flex flex-wrap items-center gap-x-4 gap-y-1">
              <span>매장 EST <strong className="text-slate-900">{won(storeEstTotal)}</strong></span>
              <span>비매장 EST <strong className="text-slate-900">{won(nonStoreEstTotal)}</strong></span>
              <span className="rounded-lg border border-amber-200 bg-amber-50 px-3 py-1 text-slate-900">
                필터 EST 합계 <strong className="text-orange-700">{won(filteredEstTotal)}</strong>
              </span>
            </div>
          </div>
        </div>

      {openBrand && (
        <div className="fixed inset-0 z-[120] flex items-center justify-center bg-black/35 p-4" onMouseDown={() => setOpenBrand("")}>
          <div className="flex max-h-[82vh] w-full max-w-5xl flex-col overflow-hidden rounded-2xl border border-slate-300 bg-white shadow-2xl" onMouseDown={(event) => event.stopPropagation()}>
            <div className="flex items-center justify-between border-b border-slate-200 bg-orange-50 px-5 py-3">
              <div>
                <h3 className="text-base font-black text-slate-900">{openBrand}</h3>
              </div>
              <button type="button" onClick={() => setOpenBrand("")} className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-extrabold text-slate-700 hover:bg-slate-50">닫기</button>
            </div>
            <div className="border-b border-amber-200 bg-[#FFFDF2] px-4 py-3">
              <div className="grid gap-2 sm:grid-cols-3">
                <div className="rounded-xl border border-amber-200 bg-white px-4 py-2.5 text-center shadow-sm">
                  <div className="text-[11px] font-bold text-slate-500">브랜드 거래처</div>
                  <div className="mt-1 text-base font-black text-slate-900">{won(openBrandStores.length)}개</div>
                </div>
                <div className="rounded-xl border border-amber-200 bg-white px-4 py-2.5 text-center shadow-sm">
                  <div className="text-[11px] font-bold text-slate-500">EST 입력 거래처</div>
                  <div className="mt-1 text-base font-black text-slate-900">{won(openBrandEnteredCount)}개</div>
                </div>
                <div className="rounded-xl border border-orange-300 bg-orange-50 px-4 py-2.5 text-center shadow-sm">
                  <div className="text-[11px] font-extrabold text-orange-800">{month} 입력 EST 총합계</div>
                  <div className="mt-1 text-xl font-black text-orange-700">{won(openBrandEstTotal)}원</div>
                </div>
              </div>
            </div>
            <div className="min-h-0 flex-1 overflow-auto p-4">
              <table className="w-full min-w-[760px] border-separate border-spacing-0 text-center text-[12px]">
                <thead>
                  <tr>
                    <th className="sticky top-0 z-10 border border-slate-300 bg-slate-100 px-3 py-2">거래처명</th>
                    <th className="sticky top-0 z-10 border border-slate-300 bg-[#F7FCEB] px-3 py-2">전년동월 매출</th>
                    <th className="sticky top-0 z-10 border border-slate-300 bg-[#F3FAFD] px-3 py-2">전월 매출</th>
                    <th className="sticky top-0 z-10 border border-slate-300 bg-yellow-100 px-3 py-2">{month} EST 입력</th>
                  </tr>
                </thead>
                <tbody>
                  {openBrandStores.map((store) => {
                    const value = estMap.get(estCodeKey(store.code)) || 0;
                    return (
                      <tr key={store.code} className="hover:bg-orange-50/50">
                        <td className="border border-slate-300 px-3 py-2 text-left font-bold text-slate-900"><StoreNameHistoryLink name={store.name} store={stores.find((entry) => norm(entry.code) === norm(store.code))} /><button type="button" onClick={()=>showNoteEditor(store)} className="ml-2 rounded border border-amber-200 bg-amber-50 px-2 py-1 text-xs font-semibold text-amber-800">메모</button></td>
                        <td className="border border-slate-300 px-3 py-2 text-right font-semibold">{won(prevYearSalesMap.get(estCodeKey(store.code)) || 0)}</td>
                        <td className="border border-slate-300 px-3 py-2 text-right font-semibold">{won(prevSalesMap.get(estCodeKey(store.code)) || 0)}</td>
                        <td className="border border-slate-300 px-3 py-2">
                          <input
                            type="text"
                            inputMode="numeric"
                            disabled={!canEdit || store.status !== "거래중"}
                            value={value ? won(value) : ""}
                            data-est-amount="true"
                          onChange={(event) => updateEst(store, num(event.target.value))}
                            placeholder={store.status === "거래중" ? "0" : "입력 제외"}
                            className="h-9 w-full rounded-lg border border-slate-300 bg-white px-3 text-right text-sm font-bold outline-none focus:border-orange-500 disabled:bg-slate-100 disabled:text-slate-500"
                          />
                        </td>
                      </tr>
                    );
                  })}
                  {!openBrandStores.length && (
                    <tr><td colSpan={4} className="border border-slate-300 p-8 text-slate-500">선택한 담당자에게 연결된 브랜드 거래처가 없습니다.</td></tr>
                  )}
                </tbody>
              </table>
            </div>
            <div className="flex shrink-0 flex-wrap items-center justify-between gap-2 border-t border-amber-200 bg-[#FFF9E3] px-5 py-3">
              <span className="text-xs font-bold text-slate-600">
                입력 {won(openBrandEnteredCount)}개 / 전체 {won(openBrandStores.length)}개
              </span>
              <span className="rounded-xl border border-orange-300 bg-white px-4 py-2 text-sm font-black text-orange-700 shadow-sm">
                브랜드 EST 총합계&nbsp; {won(openBrandEstTotal)}원
              </span>
            </div>
          </div>
        </div>
      )}
      {estHistoryStoreCode && (() => {
        const historyStore = estListingStores.find((row) => row.code === estHistoryStoreCode);
        if (!historyStore || historyStore.status !== "기타") return null;
        return (
          <div className="fixed inset-0 z-[145] flex items-center justify-center bg-black/40 p-4" onMouseDown={() => setEstHistoryStoreCode("")}>
            <div className="w-full max-w-2xl overflow-hidden rounded-2xl border-2 border-amber-300 bg-white shadow-2xl" onMouseDown={(event) => event.stopPropagation()}>
              <div className="flex items-center justify-between border-b border-amber-200 bg-amber-50 px-5 py-4">
                <div><h3 className="text-base font-black text-amber-950">기타 거래처 히스토리</h3><p className="mt-1 text-xs font-semibold text-amber-800">{historyStore.name} · {historyStore.manager || "담당자 미지정"}</p></div>
                <button type="button" onClick={() => setEstHistoryStoreCode("")} className="rounded-lg border border-amber-200 bg-white px-3 py-1.5 text-xs font-black text-amber-800">닫기</button>
              </div>
              <div className="p-5">
                <div className="grid gap-2 md:grid-cols-[160px_minmax(0,1fr)_110px]">
                  <select value={estHistoryCategory} onChange={(event) => setEstHistoryCategory(event.target.value as StoreHistoryEntry["category"])} className="h-10 rounded-xl border border-amber-300 bg-amber-50 px-3 text-xs font-bold">
                    <option value="일시중단">일시중단</option><option value="휴업">휴업</option><option value="폐업확인중">폐업확인중</option><option value="재거래예정">재거래예정</option><option value="담당자변경">담당자변경</option><option value="기타">기타</option>
                  </select>
                  <input value={estHistoryContent} onChange={(event) => setEstHistoryContent(event.target.value)} onKeyDown={(event) => { if (event.key === "Enter") saveEstStoreHistory(); }} placeholder="히스토리 내용을 입력하세요" className="h-10 rounded-xl border-2 border-amber-300 bg-amber-50 px-3 text-sm font-semibold outline-none focus:border-amber-500" autoFocus />
                  <button type="button" onClick={saveEstStoreHistory} className="h-10 rounded-xl bg-amber-600 px-3 text-xs font-black text-white hover:bg-amber-700">저장</button>
                </div>
                <div className="mt-4 max-h-72 overflow-auto rounded-xl border border-slate-200">
                  {(historyStore.history || []).length ? (historyStore.history || []).map((entry) => <div key={entry.id} className="grid gap-2 border-b border-slate-100 px-3 py-2.5 text-[11px] last:border-b-0 md:grid-cols-[140px_100px_minmax(0,1fr)_70px]"><span className="font-bold text-slate-500">{new Date(entry.createdAt).toLocaleString("ko-KR")}</span><span className="font-black text-amber-800">{entry.category}</span><span className="font-semibold text-slate-800">{entry.content}</span><span className="text-right font-bold text-slate-500">{entry.author || "-"}</span></div>) : <div className="p-6 text-center text-xs font-semibold text-slate-400">아직 저장된 히스토리가 없습니다.</div>}
                </div>
              </div>
            </div>
          </div>
        );
      })()}
      {newStoreModalOpen && (
        <div className="fixed inset-0 z-[140] flex items-center justify-center bg-black/35 p-4" onMouseDown={() => setNewStoreModalOpen(false)}>
          <div className="w-full max-w-lg overflow-hidden rounded-2xl border border-slate-300 bg-white shadow-2xl" onMouseDown={(event) => event.stopPropagation()} role="dialog" aria-modal="true" aria-label="신규 거래처 생성">
            <div className="flex items-center justify-between border-b border-emerald-200 bg-emerald-50 px-5 py-4">
              <div>
                <h3 className="text-base font-black text-slate-900">신규 거래처 생성</h3>
                <p className="mt-1 text-xs font-semibold text-slate-500">담당자 {selectedManager || "미선택"} · {month} EST</p>
              </div>
              <button type="button" onClick={() => setNewStoreModalOpen(false)} className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-extrabold text-slate-700 hover:bg-slate-50">닫기</button>
            </div>
            <div className="space-y-4 p-5">
              <label className="block text-xs font-extrabold text-slate-700">담당자
                <input value={selectedManager} disabled className="mt-1.5 h-10 w-full rounded-lg border border-slate-200 bg-slate-50 px-3 text-sm font-extrabold text-slate-700" />
              </label>
              <label className="block text-xs font-extrabold text-slate-700">구분
                <select value={newStoreType} onChange={(e) => setNewStoreType(e.target.value as StoreType)} className="mt-1.5 h-10 w-full rounded-lg border border-slate-300 bg-white px-3 text-sm font-bold outline-none focus:border-emerald-500">
                  <option value="매장">매장</option>
                  <option value="비매장">비매장</option>
                </select>
              </label>
              <label className="block text-xs font-extrabold text-slate-700">거래처명
                <input value={newStoreName} onChange={(e) => setNewStoreName(e.target.value)} placeholder="신규 거래처명" className="mt-1.5 h-10 w-full rounded-lg border border-slate-300 bg-white px-3 text-sm font-semibold outline-none focus:border-emerald-500" autoFocus />
              </label>
              <label className="block text-xs font-extrabold text-slate-700">거래상태
                <input value="거래중" disabled className="mt-1.5 h-10 w-full rounded-lg border border-slate-200 bg-slate-50 px-3 text-sm font-extrabold text-emerald-700" />
              </label>
              <label className="block text-xs font-extrabold text-slate-700">EST 금액
                <input type="text" inputMode="numeric" value={newStoreEstAmount ? won(newStoreEstAmount) : ""} onChange={(e) => setNewStoreEstAmount(num(e.target.value))} placeholder="0" className="mt-1.5 h-10 w-full rounded-lg border border-slate-300 bg-white px-3 text-right text-sm font-bold outline-none focus:border-emerald-500" />
              </label>
              <p className="rounded-lg bg-slate-50 px-3 py-2 text-[11px] font-semibold text-slate-500">월초부터 월말까지 언제든 등록할 수 있으며, 관리자가 월초관리에서 거래처 코드를 연결합니다.</p>
            </div>
            <div className="flex justify-end gap-2 border-t border-slate-200 bg-slate-50 px-5 py-3">
              <button type="button" onClick={() => setNewStoreModalOpen(false)} className="h-9 rounded-lg border border-slate-300 bg-white px-4 text-xs font-extrabold text-slate-700">취소</button>
              <button type="button" onClick={addPendingNewStoreEst} disabled={!selectedManager} className="h-9 rounded-lg bg-emerald-600 px-5 text-xs font-extrabold text-white hover:bg-emerald-700 disabled:bg-slate-300">등록</button>
            </div>
          </div>
        </div>
      )}
    </div>

  );

}

function ItemCostStatus({
  sales,
  itemCosts,
  setItemCosts,
  itemMasters,
  setItemMasters,
  month,
  isAdmin,
}: {
  sales: SalesRecord[];
  itemCosts: ItemCostRecord[];
  setItemCosts: React.Dispatch<React.SetStateAction<ItemCostRecord[]>>;
  itemMasters: ItemMasterRecord[];
  setItemMasters: React.Dispatch<React.SetStateAction<ItemMasterRecord[]>>;
  month: string;
  isAdmin: boolean;
}) {
  const [search, setSearch] = useState("");
  const [showChangedOnly, setShowChangedOnly] = useState(false);
  const [showNewOnly, setShowNewOnly] = useState(false);
  const [openItemCode, setOpenItemCode] = useState("");
  const normalizedSearch = search.trim().toLowerCase();

  useEffect(() => {
    const todayText = today();
    setItemCosts((prev) => {
      let changed = false;
      const next = prev.map((item) => {
        const scheduledCost = Number(item.nextCost || 0);
        const shouldApply =
          item.effectiveDate &&
          item.effectiveDate <= todayText &&
          scheduledCost > 0 &&
          scheduledCost !== Number(item.currentCost || 0);
        if (!shouldApply) return item;

        const historyId = `${item.itemCode}|${item.effectiveDate}|${scheduledCost}`;
        const alreadyRecorded = (item.history || []).some(
          (h) => h.id === historyId,
        );
        changed = true;
        return {
          ...item,
          currentCost: scheduledCost,
          nextCost: undefined,
          effectiveDate: undefined,
          history: alreadyRecorded
            ? item.history || []
            : [
                {
                  id: historyId,
                  changedAt: todayText,
                  effectiveDate: item.effectiveDate || todayText,
                  previousCost: Number(item.currentCost || 0),
                  newCost: scheduledCost,
                  memo: item.memo || "예정 매입가 자동 적용",
                },
                ...(item.history || []),
              ],
        };
      });
      return changed ? next : prev;
    });
  }, [setItemCosts]);

  const itemMasterByCode = useMemo(
    () => new Map(itemMasters.map((item) => [item.itemCode, item])),
    [itemMasters],
  );

  const firstSaleMonthByItem = useMemo(() => {
    const map = new Map<string, string>();
    sales.forEach((row) => {
      const key = row.itemCode || row.itemName || "미지정";
      const saleMonth = row.saleDate?.slice(0, 7) || row.refMonth;
      if (!saleMonth) return;
      const current = map.get(key);
      if (!current || saleMonth < current) map.set(key, saleMonth);
    });
    return map;
  }, [sales]);

  const itemBaseRows = useMemo(() => {
    const map = new Map<
      string,
      { itemCode: string; itemName: string; category: string; supplier: string; estimatedCost: number; isNewItem: boolean }
    >();
    sales.forEach((row) => {
      const key = row.itemCode || row.itemName || "미지정";
      if (!map.has(key)) {
        const quantity = Number(row.quantity || 0);
        const master = itemMasterByCode.get(row.itemCode);
        map.set(key, {
          itemCode: row.itemCode || "-",
          itemName: master?.itemName || row.itemName || "미지정",
          category: master?.category || "미지정",
          supplier: master?.supplier || "미지정",
          estimatedCost: quantity ? Number(row.costAmount || 0) / quantity : 0,
          isNewItem: master?.source === "sales"
            ? master.firstSeenMonth === month
            : !master && firstSaleMonthByItem.get(key) === month,
        });
      }
    });
    itemCosts.forEach((item) => {
      const key = item.itemCode || item.itemName || "미지정";
      if (!map.has(key)) {
        map.set(key, {
          itemCode: item.itemCode || "-",
          itemName: itemMasterByCode.get(item.itemCode)?.itemName || item.itemName || "미지정",
          category: itemMasterByCode.get(item.itemCode)?.category || "미지정",
          supplier: itemMasterByCode.get(item.itemCode)?.supplier || "미지정",
          estimatedCost: Number(item.currentCost || 0),
          isNewItem: itemMasterByCode.get(item.itemCode)?.source === "sales"
            ? itemMasterByCode.get(item.itemCode)?.firstSeenMonth === month
            : !itemMasterByCode.has(item.itemCode) && firstSaleMonthByItem.get(key) === month,
        });
      }
    });
    return Array.from(map.values()).sort((a, b) =>
      a.itemName.localeCompare(b.itemName, "ko-KR", { numeric: true }),
    );
  }, [sales, itemCosts, itemMasterByCode, firstSaleMonthByItem, month]);

  const costMap = useMemo(
    () => new Map(itemCosts.map((item) => [item.itemCode, item])),
    [itemCosts],
  );

  const newItemCount = useMemo(
    () => itemBaseRows.filter((row) => row.isNewItem).length,
    [itemBaseRows],
  );

  const rows = useMemo(() => {
    return itemBaseRows
      .map((base) => {
        const saved = costMap.get(base.itemCode);
        const currentCost = Number(
          saved?.currentCost || base.estimatedCost || 0,
        );
        const nextCost = Number(saved?.nextCost || 0);
        const diff = nextCost ? nextCost - currentCost : 0;
        const rate = currentCost ? (diff / currentCost) * 100 : 0;
        const dday = saved?.effectiveDate
          ? daysBetween(today(), saved.effectiveDate)
          : null;
        const status = !saved?.effectiveDate
          ? "-"
          : dday !== null && dday > 0
            ? "예정"
            : "적용완료";
        return {
          ...base,
          saved,
          currentCost,
          nextCost,
          effectiveDate: saved?.effectiveDate || "",
          memo: saved?.memo || "",
          history: saved?.history || [],
          diff,
          rate,
          dday,
          status,
        };
      })
      .filter((row) => {
        if (showChangedOnly && !row.nextCost && !row.history.length) return false;
        if (showNewOnly && !row.isNewItem) return false;
        if (!normalizedSearch) return true;
        return [row.itemCode, row.itemName, row.category, row.supplier, row.memo]
          .some((value) => String(value || "").toLowerCase().includes(normalizedSearch));
      });
  }, [itemBaseRows, costMap, normalizedSearch, showChangedOnly, showNewOnly]);

  const upsertItemCost = (
    base: { itemCode: string; itemName: string; category: string; supplier: string; estimatedCost: number; isNewItem: boolean },
    patch: Partial<ItemCostRecord>,
  ) => {
    if (!isAdmin) return;
    setItemCosts((prev) => {
      const exists = prev.some((item) => item.itemCode === base.itemCode);
      if (exists) {
        return prev.map((item) =>
          item.itemCode === base.itemCode
            ? {
                ...item,
                itemName: base.itemName,
                history: item.history || [],
                ...patch,
              }
            : item,
        );
      }
      return [
        ...prev,
        {
          itemCode: base.itemCode,
          itemName: base.itemName,
          currentCost: Number(base.estimatedCost || 0),
          history: [],
          ...patch,
        },
      ];
    });
  };

  const updateItemMaster = (
    row: (typeof rows)[number],
    patch: Partial<Pick<ItemMasterRecord, "category" | "supplier">>,
  ) => {
    if (!isAdmin) return;
    setItemMasters((prev) => {
      const exists = prev.some((item) => item.itemCode === row.itemCode);
      if (exists) {
        return prev.map((item) =>
          item.itemCode === row.itemCode
            ? { ...item, itemName: row.itemName, ...patch }
            : item,
        );
      }
      return [
        ...prev,
        {
          itemCode: row.itemCode,
          itemName: row.itemName,
          category: patch.category || row.category || "미지정",
          supplier: patch.supplier || row.supplier || "미지정",
          source: "sales",
          firstSeenMonth: month,
          active: true,
          memo: "매출 로우 파일에서 자동 추가",
        },
      ];
    });
  };

  const applyNow = (row: (typeof rows)[number]) => {
    if (!isAdmin || !row.nextCost) return;
    const todayText = today();
    const historyId = `${row.itemCode}|${row.effectiveDate || todayText}|${row.nextCost}`;
    upsertItemCost(row, {
      currentCost: row.nextCost,
      nextCost: undefined,
      effectiveDate: undefined,
      history: [
        {
          id: historyId,
          changedAt: todayText,
          effectiveDate: row.effectiveDate || todayText,
          previousCost: row.currentCost,
          newCost: row.nextCost,
          memo: row.memo || "매입가 변경",
        },
        ...row.history.filter((h) => h.id !== historyId),
      ],
    });
  };

  const deleteHistory = (row: (typeof rows)[number], historyId: string) => {
    if (!isAdmin) return;
    if (!window.confirm("선택한 매입가 변경 이력을 삭제할까요?")) return;
    upsertItemCost(row, {
      history: row.history.filter((h) => h.id !== historyId),
    });
  };

  return (
    <div className="flex min-h-0 flex-1 flex-col space-y-3">
      <div className="bg-white py-1">
        <div className="flex flex-wrap items-end justify-end gap-3">
          <div className="flex items-center gap-2">
            <div className="text-base font-extrabold text-slate-900">매입가 정보</div>
            <span className={`rounded-full px-2.5 py-1 text-[11px] font-extrabold ring-1 ${newItemCount > 0 ? "bg-amber-100 text-amber-800 ring-amber-300" : "bg-slate-100 text-slate-500 ring-slate-200"}`}>
              신규품목 {newItemCount.toLocaleString("ko-KR")}건
            </span>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <input
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="품목코드/품목명/카테고리/매입처/메모 검색"
              className="h-9 w-[260px] rounded-lg border border-slate-300 bg-white px-3 text-xs outline-none focus:border-blue-500"
            />
            <label className="flex h-9 items-center gap-2 rounded-lg border border-slate-300 bg-slate-50 px-3 text-xs font-bold text-slate-700">
              <input
                type="checkbox"
                checked={showChangedOnly}
                onChange={(e) => setShowChangedOnly(e.target.checked)}
              />
              변동 품목만
            </label>
            <label className="flex h-9 items-center gap-2 rounded-lg border border-amber-300 bg-amber-50 px-3 text-xs font-bold text-amber-800">
              <input
                type="checkbox"
                checked={showNewOnly}
                onChange={(e) => setShowNewOnly(e.target.checked)}
              />
              당월 신규 품목만
            </label>
          </div>
        </div>
      </div>

      <div className="overflow-hidden rounded-2xl border border-slate-300 bg-white shadow-sm">
        <div className="max-h-[78vh] overflow-y-auto overflow-x-hidden isolate">
          <table className="w-full table-fixed border-separate border-spacing-0 text-center text-[11px] whitespace-nowrap">
            <thead>
              <tr className="bg-slate-100 text-[13px]">
                <th className="sticky top-0 z-20 w-[5%] border border-slate-300 bg-slate-100 px-2 py-2 font-bold text-slate-700">품목코드</th>
                <th className="sticky top-0 z-20 w-[25%] border border-slate-300 bg-slate-100 px-3 py-2 font-bold text-slate-700">품목명</th>
                <th className="sticky top-0 z-20 w-[8%] border border-slate-300 bg-slate-100 px-3 py-2 font-bold text-slate-700">품목 카테고리</th>
                <th className="sticky top-0 z-20 w-[8%] border border-slate-300 bg-slate-100 px-3 py-2 font-bold text-slate-700">매입처</th>
                <th className="sticky top-0 z-20 w-[6%] border border-slate-300 bg-[#F3FAFD] px-2 py-2 font-bold text-black">현재 매입가</th>
                <th className="sticky top-0 z-20 w-[6%] border border-slate-300 bg-orange-50 px-2 py-2 font-bold text-orange-800">다음 매입가</th>
                <th className="sticky top-0 z-20 w-[8%] border border-slate-300 bg-orange-50 px-1 py-2 font-bold text-orange-800">적용 예정일</th>
                <th className="sticky top-0 z-20 w-[5%] border border-slate-300 bg-slate-100 px-1 py-2 font-bold text-slate-700">상태</th>
                <th className="sticky top-0 z-20 w-[4%] border border-slate-300 bg-slate-100 px-1 py-2 font-bold text-slate-700">D-Day</th>
                <th className="sticky top-0 z-20 w-[6%] border border-slate-300 bg-slate-100 px-1 py-2 font-bold text-slate-700">변동금액</th>
                <th className="sticky top-0 z-20 w-[5%] border border-slate-300 bg-slate-100 px-1 py-2 font-bold text-slate-700">변동률</th>
                <th className="sticky top-0 z-20 w-[7%] border border-slate-300 bg-slate-100 px-1 py-2 font-bold text-slate-700">메모</th>
                <th className="sticky top-0 z-20 w-[5%] border border-slate-300 bg-slate-100 px-1 py-2 font-bold text-slate-700">History</th>
              </tr>
            </thead>
            <tbody>
              {rows.map((row) => {
                const isDueSoon = row.dday !== null && row.dday <= 7 && row.dday >= 0;
                const isUpcoming = row.dday !== null && row.dday > 7 && row.dday <= 30;
                const diffTone = row.diff > 0 ? "text-red-600" : row.diff < 0 ? "text-blue-600" : "text-slate-500";
                return (
                  <Fragment key={row.itemCode}>
                    <tr className={row.isNewItem ? "bg-amber-50 hover:bg-amber-100" : isDueSoon ? "bg-red-50 hover:bg-red-100" : isUpcoming ? "bg-yellow-50 hover:bg-yellow-100" : "hover:bg-slate-50"}>
                      <td className="w-[5%] border border-slate-300 px-2 py-2 text-[13px] font-bold text-slate-800">{row.itemCode}</td>
                      <td className="w-[25%] border border-slate-300 px-1.5 py-2 text-left font-semibold text-slate-900">
                        <div className="flex min-w-0 items-center gap-1 whitespace-nowrap">
                          <span className="whitespace-nowrap text-[13px] font-bold tracking-[-0.02em] text-slate-900" title={row.itemName}>{row.itemName}</span>
                          {row.isNewItem && (
                            <span className="shrink-0 rounded-full bg-amber-100 px-2 py-0.5 text-[10px] font-extrabold text-amber-800 ring-1 ring-amber-300">당월 신규</span>
                          )}
                        </div>
                      </td>
                      <td className="w-[8%] border border-slate-300 px-2 py-2">
                        <input
                          type="text"
                          disabled={!isAdmin}
                          value={row.category}
                          onChange={(e) => updateItemMaster(row, { category: e.target.value || "미지정" })}
                          className="h-9 w-full rounded-lg border border-slate-300 bg-white px-2 text-center text-xs font-semibold outline-none focus:border-blue-500 disabled:bg-slate-50 disabled:text-slate-700"
                        />
                      </td>
                      <td className="w-[8%] border border-slate-300 px-2 py-2">
                        <input
                          type="text"
                          disabled={!isAdmin}
                          value={row.supplier}
                          onChange={(e) => updateItemMaster(row, { supplier: e.target.value || "미지정" })}
                          className="h-9 w-full rounded-lg border border-slate-300 bg-white px-2 text-center text-xs font-semibold outline-none focus:border-blue-500 disabled:bg-slate-50 disabled:text-slate-700"
                        />
                      </td>
                      <td className="w-[6%] border border-slate-300 px-2 py-2">
                        <input
                          type="text"
                          inputMode="numeric"
                          disabled={!isAdmin}
                          value={row.currentCost ? won(row.currentCost) : ""}
                          onChange={(e) => upsertItemCost(row, { currentCost: num(e.target.value) })}
                          placeholder="0"
                          className="h-9 w-full rounded-lg border border-slate-300 bg-white px-3 text-right text-sm font-bold outline-none focus:border-blue-500 disabled:bg-slate-100 disabled:text-slate-500"
                        />
                      </td>
                      <td className="w-[6%] border border-slate-300 px-2 py-2">
                        <input
                          type="text"
                          inputMode="numeric"
                          disabled={!isAdmin}
                          value={row.nextCost ? won(row.nextCost) : ""}
                          onChange={(e) => upsertItemCost(row, { nextCost: num(e.target.value) || undefined })}
                          placeholder="변경 예정가"
                          className="h-9 w-full rounded-lg border border-orange-300 bg-orange-50 px-3 text-right text-sm font-bold outline-none focus:border-orange-500 disabled:bg-slate-100 disabled:text-slate-500"
                        />
                      </td>
                      <td className="border border-slate-300 px-3 py-2">
                        <input
                          type="date"
                          disabled={!isAdmin}
                          value={row.effectiveDate}
                          onChange={(e) => upsertItemCost(row, { effectiveDate: e.target.value || undefined })}
                          className="h-8 w-full rounded-lg border border-slate-300 bg-white px-1 text-[10px] font-bold outline-none focus:border-orange-500 disabled:bg-slate-100 disabled:text-slate-500"
                        />
                      </td>
                      <td className="border border-slate-300 px-3 py-2">
                        <span className={`rounded-full px-3 py-1 text-xs font-extrabold ${row.status === "예정" ? "bg-yellow-100 text-yellow-800" : row.status === "적용완료" ? "bg-emerald-100 text-emerald-800" : "bg-slate-100 text-slate-500"}`}>
                          {row.status}
                        </span>
                      </td>
                      <td className="border border-slate-300 px-3 py-2 font-bold">
                        {row.dday === null ? "-" : row.dday > 0 ? `D-${row.dday}` : row.dday === 0 ? "D-Day" : "적용완료"}
                      </td>
                      <td className={`border border-slate-300 px-3 py-2 text-right font-extrabold ${diffTone}`}>
                        {row.diff > 0 ? "▲ " : row.diff < 0 ? "▼ " : ""}{row.diff ? won(Math.abs(row.diff)) : "-"}
                      </td>
                      <td className={`border border-slate-300 px-3 py-2 text-right font-bold ${diffTone}`}>
                        {row.nextCost ? pct(row.rate) : "-"}
                      </td>
                      <td className="border border-slate-300 px-3 py-2">
                        <input
                          type="text"
                          disabled={!isAdmin}
                          value={row.memo}
                          onChange={(e) => upsertItemCost(row, { memo: e.target.value })}
                          placeholder="예: 공급가 인상, 환율 반영"
                          className="h-8 w-full rounded-lg border border-slate-300 bg-white px-1.5 text-[10px] outline-none focus:border-blue-500 disabled:bg-slate-100 disabled:text-slate-500"
                        />
                      </td>
                      <td className="border border-slate-300 px-3 py-2">
                        <div className="flex items-center justify-center gap-2">
                          {isAdmin && row.nextCost > 0 && (
                            <button
                              type="button"
                              onClick={() => applyNow(row)}
                              className="rounded-lg bg-orange-600 px-2 py-1 text-[11px] font-bold text-white hover:bg-orange-700"
                            >
                              적용
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={() => setOpenItemCode(openItemCode === row.itemCode ? "" : row.itemCode)}
                            className="rounded-lg bg-slate-800 px-2 py-1 text-[11px] font-bold text-white hover:bg-slate-700"
                          >
                            {openItemCode === row.itemCode ? "닫기" : `보기 ${row.history.length}`}
                          </button>
                        </div>
                      </td>
                    </tr>
                    {openItemCode === row.itemCode && (
                      <tr>
                        <td colSpan={13} className="border border-slate-300 bg-slate-50 p-3">
                          <div className="text-left text-xs font-bold text-slate-700">{row.itemName} 매입가 History</div>
                          <div className="mt-2 overflow-auto rounded-xl border border-slate-300 bg-white">
                            <table className="w-full min-w-[760px] text-center text-[11px]">
                              <thead className="bg-slate-100">
                                <tr>
                                  <th className="border border-slate-300 px-2 py-1">변경입력일</th>
                                  <th className="border border-slate-300 px-2 py-1">적용일</th>
                                  <th className="border border-slate-300 px-2 py-1">이전가</th>
                                  <th className="border border-slate-300 px-2 py-1">변경가</th>
                                  <th className="border border-slate-300 px-2 py-1">증감</th>
                                  <th className="border border-slate-300 px-2 py-1">메모</th>
                                  {isAdmin && <th className="border border-slate-300 px-2 py-1">관리</th>}
                                </tr>
                              </thead>
                              <tbody>
                                {row.history.map((h) => (
                                  <tr key={h.id}>
                                    <td className="border border-slate-300 px-2 py-1">{h.changedAt}</td>
                                    <td className="border border-slate-300 px-2 py-1">{h.effectiveDate}</td>
                                    <td className="border border-slate-300 px-2 py-1 text-right">{won(h.previousCost)}</td>
                                    <td className="border border-slate-300 px-2 py-1 text-right font-bold">{won(h.newCost)}</td>
                                    <td className={`border border-slate-300 px-2 py-1 text-right font-bold ${h.newCost - h.previousCost >= 0 ? "text-red-600" : "text-blue-600"}`}>
                                      {h.newCost - h.previousCost >= 0 ? "+" : ""}{won(h.newCost - h.previousCost)}
                                    </td>
                                    <td className="border border-slate-300 px-2 py-1 text-left">{h.memo || "-"}</td>
                                    {isAdmin && (
                                      <td className="border border-slate-300 px-2 py-1">
                                        <button
                                          type="button"
                                          onClick={() => deleteHistory(row, h.id)}
                                          className="rounded-md bg-red-50 px-2 py-1 text-[11px] font-bold text-red-600 hover:bg-red-100"
                                        >
                                          삭제
                                        </button>
                                      </td>
                                    )}
                                  </tr>
                                ))}
                                {!row.history.length && (
                                  <tr>
                                    <td colSpan={isAdmin ? 7 : 6} className="border border-slate-300 p-5 text-center text-slate-500">
                                      아직 저장된 변경 이력이 없습니다.
                                    </td>
                                  </tr>
                                )}
                              </tbody>
                            </table>
                          </div>
                        </td>
                      </tr>
                    )}
                  </Fragment>
                );
              })}
              {!rows.length && (
                <tr>
                  <td colSpan={13} className="border border-slate-300 p-8 text-center text-slate-500">
                    표시할 품목이 없습니다.
                  </td>
                </tr>
              )}
            </tbody>
          </table>
          <div className="flex h-36 items-start justify-center pt-5">
            <span className="rounded-full border border-slate-200 bg-slate-50 px-4 py-2 text-xs font-bold text-slate-400">
              마지막 품목입니다.
            </span>
          </div>
        </div>
      </div>
    </div>
  );
}

function HeaderTimeInfo({ title, value }: { title: string; value: number }) {
  return (
    <div className="min-w-[76px] rounded-lg border border-gray-300/70 bg-white/70 px-3 py-1.5 text-center shadow-sm">
      <p className="text-[11px] font-semibold text-slate-500">{title}</p>
      <p className="mt-0.5 text-[16px] font-bold text-slate-900">
        {Number.isInteger(value) ? value : value.toFixed(1)}일
      </p>
    </div>
  );
}

function HeaderMetricInfo({
  title,
  value,
}: {
  title: string;
  value: string | number;
}) {
  return (
    <div className="min-w-[76px] rounded-lg border border-gray-300/70 bg-white/70 px-3 py-1.5 text-center shadow-sm">
      <p className="text-[11px] font-semibold text-slate-500">{title}</p>
      <p className="mt-0.5 text-[16px] font-bold text-slate-900">{value}</p>
    </div>
  );
}

function KpiGroup({
  items,
  className = "bg-slate-50/75",
}: {
  items: {
    title: string;
    value: string | number;
    color?: string;
    format?: "won" | "percent" | "number";
    highlightClass?: string;
    separatorBefore?: boolean;
    onClick?: () => void;
  }[];
  className?: string;
}) {
  return (
    <div className={`h-full rounded-xl border border-gray-300/70 p-2.5 shadow-sm backdrop-blur ${className}`}>
      <div className="divide-y divide-slate-200/70">
        {items.map((item) => {
          const value =
            typeof item.value === "string"
              ? item.value
              : item.format === "won"
                ? won(item.value)
                : item.format === "percent"
                  ? pct(item.value)
                  : Number.isInteger(item.value)
                    ? String(item.value)
                    : item.value.toFixed(1);
          return (
            <div
              key={item.title}
              role={item.onClick ? "button" : undefined}
              tabIndex={item.onClick ? 0 : undefined}
              onClick={item.onClick}
              onKeyDown={(event) => {
                if (!item.onClick || (event.key !== "Enter" && event.key !== " ")) return;
                event.preventDefault();
                item.onClick();
              }}
              className={`flex min-h-[31px] flex-wrap items-center justify-between gap-x-1.5 gap-y-0.5 rounded-lg px-1.5 py-0.5 first:pt-0 last:pb-0 ${item.separatorBefore ? "mt-1 border-t border-slate-400 pt-1.5" : ""} ${item.highlightClass || ""}`}
            >
              <p className="shrink-0 break-keep text-[12px] font-semibold text-black">
                {item.title}
              </p>
              <p
                className={`min-w-0 max-w-full flex-1 whitespace-normal break-all text-right text-[15px] font-bold leading-tight tracking-tight md:text-[15px] xl:text-[16px] 2xl:text-[17px] ${item.color || "text-black"}`}
              >
                {value}
              </p>
            </div>
          );
        })}
      </div>
    </div>
  );
}

// EST 분류의 단일 기준: 일별이익현황에서 동기화한 월초관리 거래처 마스터.
// 정보가 없거나 값이 유효하지 않으면 임의로 비매장에 넣지 않고 미분류로 남깁니다.
function estStoreClassification(store?: Store): "매장" | "비매장" | "" {
  const type = norm(store?.storeType);
  if (type === "매장" || type === "비매장") return type;
  const channel = norm(store?.channel);
  return channel === "매장" || channel === "비매장" ? channel : "";
}

function metricsByStoreType(
  stores: Store[],
  targets: TargetRecord[],
  ests: EstRecord[],
  month: string,
  estClassificationStores: Store[] = stores,
) {
  const storesByCode = estStoreByCode(estClassificationStores);
  const storeCodes = new Set(stores.filter((s) => estStoreClassification(s) === "매장").map((s) => s.code));

  const targetTypeOf = (t: TargetRecord) => {
    if (t.storeType === "매장" || t.storeType === "비매장") return t.storeType;
    if (t.storeCode && storeCodes.has(t.storeCode)) return "매장";
    return "비매장";
  };

  const storeTarget = targets
    .filter((t) => t.month === month && targetTypeOf(t) === "매장")
    .reduce((a, b) => a + b.amount, 0);
  const nonStoreTarget = targets
    .filter((t) => t.month === month && targetTypeOf(t) !== "매장")
    .reduce((a, b) => a + b.amount, 0);
  const storeEst = ests
    .filter((e) => e.month === month && estStoreClassification(storesByCode.get(estCodeKey(e.storeCode))) === "매장")
    .reduce((a, b) => a + b.amount, 0);
  const nonStoreEst = ests
    .filter((e) => e.month === month && estStoreClassification(storesByCode.get(estCodeKey(e.storeCode))) === "비매장")
    .reduce((a, b) => a + b.amount, 0);
  // 전체 EST는 분류 상태와 무관하게 해당 월에 실제 저장된 EST 금액 전부의 합입니다.
  const totalEst = ests
    .filter((e) => e.month === month)
    .reduce((total, row) => total + Number(row.amount || 0), 0);
  const unregisteredEst = totalEst - storeEst - nonStoreEst;
  return { storeTarget, nonStoreTarget, storeEst, nonStoreEst, unregisteredEst, totalEst };
}

function SalesTargetHeaderKpi({
  stores,
  sales,
  targets,
  ests,
  month,
  date,
}: {
  stores: Store[];
  sales: SalesRecord[];
  targets: TargetRecord[];
  ests: EstRecord[];
  month: string;
  date: string;
}) {
  const { storeTarget, nonStoreTarget } = metricsByStoreType(
    stores,
    targets,
    ests,
    month,
  );
  const targetTotal = storeTarget + nonStoreTarget;
  const currentSales = sales
    .filter(
      (row) =>
        row.period === "current" &&
        inRange(row.saleDate, monthStart(month), date),
    )
    .reduce((total, row) => total + Number(row.salesAmount || 0), 0);
  const rate = targetTotal ? (currentSales / targetTotal) * 100 : 0;

  return (
    <div className="target-header-kpi ml-auto min-w-[430px] rounded-xl border border-yellow-300 bg-yellow-100 px-4 py-2 shadow-sm">
      <div className="grid grid-cols-[1.25fr_1fr_1fr_1fr] items-center gap-2 text-black">
        <div className="rounded-lg bg-yellow-200 px-3 py-2 text-center">
          <div className="text-[12px] font-extrabold">TARGET 달성률</div>
          <div className="mt-0.5 text-[30px] font-black leading-none">{targetTotal ? pct(rate) : "-"}</div>
        </div>
        <div className="text-center">
          <div className="text-[11px] font-bold">매장 Target</div>
          <div className="mt-1 text-[16px] font-black">{won(storeTarget)}</div>
        </div>
        <div className="text-center">
          <div className="text-[11px] font-bold">비매장 Target</div>
          <div className="mt-1 text-[16px] font-black">{won(nonStoreTarget)}</div>
        </div>
        <div className="text-center">
          <div className="text-[11px] font-bold">총 Target</div>
          <div className="mt-1 text-[16px] font-black">{won(targetTotal)}</div>
        </div>
      </div>
    </div>
  );
}
function DashboardTopKpis({
  stores,
  sales,
  targets,
  ests,
  setEsts,
  isAdmin,
  itemCosts,
  month,
  date,
  timeGone,
  managerConfigs,
}: {
  stores: Store[];
  sales: SalesRecord[];
  targets: TargetRecord[];
  ests: EstRecord[];
  setEsts: React.Dispatch<React.SetStateAction<EstRecord[]>>;
  isAdmin: boolean;
  itemCosts: ItemCostRecord[];
  month: string;
  date: string;
  timeGone: ReturnType<typeof getTimeGone>;
  managerConfigs: ManagerConfig[];
}) {
  void setEsts;
  void isAdmin;
  void itemCosts;

  const currentRows = sales.filter(
    (row) => row.period === "current" && inRange(row.saleDate, monthStart(month), date),
  );
  const fullMonthRows = sales.filter(
    (row) => row.period === "current" && inRange(row.saleDate, monthStart(month), monthEnd(month)),
  );
  const currentSales = sum(currentRows, "salesAmount");
  const fullMonthSales = sum(fullMonthRows, "salesAmount");
  const profitAmount = sum(currentRows, "profitAmount");
  const profitRate = weightedProfitRate(currentRows);
  const { storeTarget, nonStoreTarget, totalEst: estTotal } =
    metricsByStoreType(stores, targets, ests, month);
  const targetTotal = storeTarget + nonStoreTarget;
  const previousMonthSales = sum(sales.filter((row) => row.period === "prevMonth" && row.refMonth === month), "salesAmount");
  const expectedSalesByTimeGone = previousMonthSales * (timeGone.timeGoneRate / 100);
  const timeGoneCompare = expectedSalesByTimeGone
    ? (currentSales / expectedSalesByTimeGone) * 100
    : 0;

  const cards = [
    {
      title: "당일까지 매출",
      value: `${won(currentSales)}원`,
      subLabel: "전월 Time Gone 대비",
      subValue: pct(timeGoneCompare),
      icon: "▣",
    },
    {
      title: "당월 전체 매출",
      value: `${won(fullMonthSales)}원`,
      icon: "▣",
    },
    {
      title: "EST (당월)",
      value: `${won(estTotal)}원`,
      subLabel: "EST 진행률",
      subValue: pct(estTotal ? (currentSales / estTotal) * 100 : 0),
      icon: "◎",
    },
    {
      title: "Target (당월)",
      value: `${won(targetTotal)}원`,
      subLabel: "Target 진행률",
      subValue: pct(targetTotal ? (currentSales / targetTotal) * 100 : 0),
      icon: "⚑",
    },
  ];

  return (
    <div className="grid grid-cols-[repeat(4,minmax(0,1fr))_minmax(220px,0.9fr)] gap-3">
      {cards.map((card) => (
        <div key={card.title} className="min-h-[124px] rounded-2xl border border-slate-200 bg-white px-5 py-4 shadow-sm">
          <div className="flex items-center gap-2 text-[12px] font-extrabold text-slate-700">
            <span className="text-lg text-slate-600" aria-hidden="true">{card.icon}</span>
            <span>{card.title}</span>
          </div>
          <div className="mt-5 whitespace-nowrap text-[24px] font-black tracking-tight text-slate-950">{card.value}</div>
          {card.subLabel && (
            <div className="mt-5 flex items-center justify-between gap-3 text-[11px] font-bold text-slate-500">
              <span>{card.subLabel}</span>
              <span className="text-[14px] font-black text-blue-600">{card.subValue}</span>
            </div>
          )}
        </div>
      ))}

      <div className="min-h-[124px] rounded-2xl border border-slate-200 bg-white px-4 py-4 shadow-sm">
        <div className="flex items-center gap-2 text-[12px] font-extrabold text-slate-700">
          <span className="text-lg text-emerald-600" aria-hidden="true">ⓦ</span>
          <span>이익금액 / 이익률</span>
        </div>
        <div className="mt-4 grid gap-2">
          <div className="grid grid-cols-[72px_1fr] items-center gap-2 rounded-lg bg-slate-50 px-3 py-2">
            <span className="text-[11px] font-bold text-slate-600">이익금액</span>
            <span className="text-right text-[14px] font-black text-emerald-600">{won(profitAmount)}원</span>
          </div>
          <div className="grid grid-cols-[72px_1fr] items-center gap-2 rounded-lg bg-slate-50 px-3 py-2">
            <span className="text-[11px] font-bold text-slate-600">이익률</span>
            <span className={`text-right text-[14px] font-black text-emerald-600 ${profitAlertClass("dashboard", profitRate)}`}>{profitAlertPrefix("dashboard", profitRate)}{pct(profitRate)}</span>
          </div>
        </div>
      </div>
    </div>
  );
}

function Dashboard({
  stores,
  sales,
  targets,
  ests,
  month,
  date,
  timeGone,
  codeMappings,
  setCodeMappings,
  managerConfigs,
  totalStoreMasterCodes,
  isAdmin,
  setTargets,
}: {
  stores: Store[];
  sales: SalesRecord[];
  targets: TargetRecord[];
  ests: EstRecord[];
  month: string;
  date: string;
  timeGone: ReturnType<typeof getTimeGone>;
  codeMappings: StoreCodeMapping[];
  setCodeMappings: (v: StoreCodeMapping[]) => void;
  managerConfigs: ManagerConfig[];
  totalStoreMasterCodes: string[];
  isAdmin: boolean;
  setTargets: React.Dispatch<React.SetStateAction<TargetRecord[]>>;
}) {
  const [dashboardPriorHistory, setDashboardPriorHistory] = useState<PriorYearStoreHistoryRow[] | null>(null);
  const [showUnassignedEst, setShowUnassignedEst] = useState(false);
  const [targetEditOpen, setTargetEditOpen] = useState(false);
  const [draftStoreTarget, setDraftStoreTarget] = useState("");
  const [draftNonStoreTarget, setDraftNonStoreTarget] = useState("");

  useEffect(() => {
    let cancelled = false;
    setDashboardPriorHistory(null);
    loadPriorYearStoreHistory(month)
      .then((rows) => { if (!cancelled) setDashboardPriorHistory(rows); })
      .catch((error) => {
        console.error("대시보드 신규 거래처 이력 조회 실패", error);
        if (!cancelled) setDashboardPriorHistory([]);
      });
    return () => { cancelled = true; };
  }, [month]);

  // EST 입력에서 보이는 동일 거래처 목록으로 모든 EST 집계와 담당자를 결정합니다.
  const estEntryStores = useMemo(() => getEstEntryStores(stores, sales, month, codeMappings, totalStoreMasterCodes, ests),
    [stores, sales, month, codeMappings, totalStoreMasterCodes, ests]);
  const estEntryStoresByCode = useMemo(() => estStoreByCode(estEntryStores), [estEntryStores]);
  const storesByCode = useMemo(() => estStoreByCode(stores), [stores]);
  const currentRows = sales.filter(
    (row) => row.period === "current" && inRange(row.saleDate, monthStart(month), date),
  );
  const fullMonthRows = sales.filter(
    (row) => row.period === "current" && inRange(row.saleDate, monthStart(month), monthEnd(month)),
  );
  const prevMonthRows = sales.filter(
    (row) => row.period === "prevMonth" && row.refMonth === month,
  );
  const prevYearRows = sales.filter(
    (row) => row.period === "prevYear" && row.refMonth === month,
  );

  // 대시보드의 매장/비매장 구분은 일별이익현황에 저장된 값만 사용합니다.
  // 거래처 기준정보(stores)의 채널/매장구분으로 보정하지 않습니다.
  const storeTypeOf = (row: SalesRecord): "매장" | "비매장" | "" => {
    const uploadedStoreType = norm(row.storeType).trim();
    const uploadedChannel = norm(row.channel).trim();
    if (uploadedStoreType === "매장" || uploadedStoreType === "비매장") return uploadedStoreType;
    if (uploadedChannel === "매장" || uploadedChannel === "비매장") return uploadedChannel;
    return "";
  };
  const managerOf = (row: SalesRecord) => {
    const master = storesByCode.get(row.storeCode);
    // 담당자는 월초관리 기준정보 최우선. 과거 코드와 지점 구분은 엄격히 유지합니다.
    const canonical = master || findStoreByMasterCode(stores, row.storeCode, row.storeName);
    return currentMasterManager(canonical, managerConfigs);
  };
  const brandOf = (row: SalesRecord) => {
    const master = storesByCode.get(row.storeCode);
    return displayBrand(master?.brand || row.brand);
  };

  const { storeTarget, nonStoreTarget, storeEst, nonStoreEst, totalEst } =
    metricsByStoreType(stores, targets, ests, month, estEntryStores);
  const totalTarget = storeTarget + nonStoreTarget;
  const openTargetEditor = () => {
    if (!isAdmin) return;
    setDraftStoreTarget(String(storeTarget));
    setDraftNonStoreTarget(String(nonStoreTarget));
    setTargetEditOpen(true);
  };
  const saveTargetEditor = () => {
    if (!isAdmin) return;
    const storeAmount = num(draftStoreTarget);
    const nonStoreAmount = num(draftNonStoreTarget);
    if (![storeAmount, nonStoreAmount].every((amount) => Number.isFinite(amount) && amount >= 0)) {
      window.alert("Target은 0원 이상의 금액으로 입력해주세요.");
      return;
    }
    if (!window.confirm(`${month} Target을 매장 ${won(storeAmount)}원 / 비매장 ${won(nonStoreAmount)}원으로 변경할까요?`)) return;
    // 현재 월 목표만 교체합니다. 다른 월의 Target / EST / 매출 원본은 보존합니다.
    setTargets((previous) => [
      ...previous.filter((record) => record.month !== month),
      { month, storeType: "매장", amount: storeAmount },
      { month, storeType: "비매장", amount: nonStoreAmount },
    ]);
    setTargetEditOpen(false);
  };

  const comparisonRows = ["매장", "비매장"].map((type) => {
    const isStore = type === "매장";
    const currentTypeRows = currentRows.filter((row) => storeTypeOf(row) === type);
    const fullTypeRows = fullMonthRows.filter((row) => storeTypeOf(row) === type);
    const prevMonthTypeRows = prevMonthRows.filter((row) => storeTypeOf(row) === type);
    const prevYearTypeRows = prevYearRows.filter((row) => storeTypeOf(row) === type);
    const currentSales = sum(currentTypeRows, "salesAmount");
    const fullSales = sum(fullTypeRows, "salesAmount");
    const est = isStore ? storeEst : nonStoreEst;
    const target = isStore ? storeTarget : nonStoreTarget;
    const profit = sum(currentTypeRows, "profitAmount");
    const previousMonthSales = sum(prevMonthTypeRows, "salesAmount");
    const timeGoneAmount = previousMonthSales * (timeGone.timeGoneRate / 100);
    return {
      type,
      prevYearSales: sum(prevYearTypeRows, "salesAmount"),
      prevMonthSales: previousMonthSales,
      currentSales,
      // 전월 Time Gone 대비: 당일까지 매출 ÷ (전월 매출 × 현재 Time Gone 비율) × 100
      timeGoneRate: timeGoneAmount ? (currentSales / timeGoneAmount) * 100 : 0,
      fullSales,
      est,
      estRate: est ? (currentSales / est) * 100 : 0,
      target,
      targetRate: target ? (currentSales / target) * 100 : 0,
      profit,
      // 일별이익현황 이익금액 ÷ 일별이익현황 당일까지 매출 × 100
      profitRate: currentSales ? (profit / currentSales) * 100 : 0,
    };
  });

  // 합계도 매장/비매장으로 분류된 일별이익현황 값만 합산합니다.
  // 따라서 기준정보의 매장구분이나 기타 채널값이 합계에 섞이지 않습니다.
  const comparisonTotalCurrentSales = comparisonRows.reduce((total, row) => total + row.currentSales, 0);
  const comparisonTotalFullSales = comparisonRows.reduce((total, row) => total + row.fullSales, 0);
  const comparisonTotalProfit = comparisonRows.reduce((total, row) => total + row.profit, 0);
  const comparisonTotalPrevMonthSales = comparisonRows.reduce((total, row) => total + row.prevMonthSales, 0);
  const comparisonTotalTimeGoneAmount = comparisonTotalPrevMonthSales * (timeGone.timeGoneRate / 100);
  const comparisonTotal = {
    prevYearSales: comparisonRows.reduce((total, row) => total + row.prevYearSales, 0),
    prevMonthSales: comparisonRows.reduce((total, row) => total + row.prevMonthSales, 0),
    currentSales: comparisonTotalCurrentSales,
    fullSales: comparisonTotalFullSales,
    est: totalEst,
    target: totalTarget,
    profit: comparisonTotalProfit,
    profitRate: comparisonTotalCurrentSales
      ? (comparisonTotalProfit / comparisonTotalCurrentSales) * 100
      : 0,
    timeGoneRate: comparisonTotalTimeGoneAmount
      ? (comparisonTotalCurrentSales / comparisonTotalTimeGoneAmount) * 100
      : 0,
  };

  const managerRows = useMemo(() => {
    const activeManagers = managerConfigs
      .filter((config) => config.active)
      .map((config) => ({ ...config, name: norm(config.name).trim().toUpperCase() }))
      .filter((config, index, list) =>
        Boolean(config.name) && list.findIndex((item) => item.name === config.name) === index
      )
      .sort((a, b) => a.order - b.order || a.name.localeCompare(b.name, "ko-KR"));

    const assignedRows = activeManagers.map((config) => {
      const manager = config.name;
      const managerSales = currentRows.filter((row) => managerOf(row) === manager);
      // 담당자별 매장/비매장 매출은 일별이익현황의 매장/비매장 값을 그대로 사용합니다.
      const storeSales = sum(managerSales.filter((row) => storeTypeOf(row) === "매장"), "salesAmount");
      const nonStoreSales = sum(managerSales.filter((row) => storeTypeOf(row) === "비매장"), "salesAmount");
      const est = ests
        .filter((row) => {
          if (row.month !== month) return false;
          const store = estEntryStoresByCode.get(estCodeKey(row.storeCode)) || storesByCode.get(estCodeKey(row.storeCode));
          const rowManager = norm(store?.manager).trim().toUpperCase();
          return rowManager === manager;
        })
        .reduce((total, row) => total + Number(row.amount || 0), 0);
      const totalSales = storeSales + nonStoreSales;
      return {
        manager,
        storeSales,
        nonStoreSales,
        totalSales,
        est,
        rate: est ? (totalSales / est) * 100 : 0,
      };
    });
    // 매출 비교 요약과 담당자별 현황은 동일한 월별 EST 저장 레코드를 사용합니다.
    // 활성 담당자로 연결되지 않은 거래처의 EST는 임의로 배분하지 않고 별도 행으로 드러냅니다.
    const savedMonthEst = ests
      .filter((row) => row.month === month)
      .reduce((total, row) => total + Number(row.amount || 0), 0);
    const assignedEst = assignedRows.reduce((total, row) => total + row.est, 0);
    const unresolvedEst = savedMonthEst - assignedEst;
    if (Math.abs(unresolvedEst) < 0.000001) return assignedRows;
    return [...assignedRows, {
      manager: "담당자 확인 필요",
      storeSales: 0,
      nonStoreSales: 0,
      totalSales: 0,
      est: unresolvedEst,
      rate: 0,
    }];
  }, [managerConfigs, currentRows, ests, month, estEntryStoresByCode, storesByCode]);

  // 담당자별 집계에서 빠진 EST 원본 레코드를 그대로 보여줍니다.
  // 읽기 전용 진단이며 EST/거래처 정보는 자동 변경하지 않습니다.
  const unresolvedEstDetails = useMemo(() => {
    const active = new Set(managerConfigs.filter((item) => item.active)
      .map((item) => normalizeManagerCode(item.name)));
    const latestSale = new Map<string, SalesRecord>();
    sales.filter((row) => row.period === "current" && norm(row.storeCode))
      .forEach((row) => {
        const old = latestSale.get(estCodeKey(row.storeCode));
        if (!old || (row.saleDate || "") >= (old.saleDate || "")) latestSale.set(estCodeKey(row.storeCode), row);
      });
    return ests.filter((row) => row.month === month).flatMap((row) => {
      const store = estEntryStoresByCode.get(estCodeKey(row.storeCode)) || storesByCode.get(estCodeKey(row.storeCode));
      const assigned = normalizeManagerCode(store?.manager);
      if (active.has(assigned)) return [];
      const master = storesByCode.get(estCodeKey(row.storeCode));
      const recent = latestSale.get(estCodeKey(row.storeCode));
      const lastManager = normalizeManagerCode(recent?.manager);
      const reason = !store ? "EST 목록에 거래처코드 없음" : !assigned ? "EST 기준 담당자 공란" : "활성 담당자 목록과 불일치";
      return [{
        code: norm(row.storeCode), name: store?.name || master?.name || row.storeName || "(이름 없음)",
        amount: Number(row.amount || 0), manager: assigned || "미지정",
        masterManager: normalizeManagerCode(master?.manager) || "미지정",
        salesManager: lastManager || "해당 월 자료에서 확인 불가", reason,
      }];
    }).sort((a, b) => b.amount - a.amount || a.name.localeCompare(b.name, "ko-KR"));
  }, [ests, month, estEntryStoresByCode, storesByCode, managerConfigs, sales]);

  const managerTotals = managerRows.reduce(
    (acc, row) => ({
      storeSales: acc.storeSales + row.storeSales,
      nonStoreSales: acc.nonStoreSales + row.nonStoreSales,
      totalSales: acc.totalSales + row.totalSales,
      est: acc.est + row.est,
    }),
    { storeSales: 0, nonStoreSales: 0, totalSales: 0, est: 0 },
  );

  const brandTopRows = useMemo(() => {
    const map = new Map<string, number>();
    fullMonthRows.forEach((row) => {
      const brand = brandOf(row);
      map.set(brand, (map.get(brand) || 0) + Number(row.salesAmount || 0));
    });
    const total = sum(fullMonthRows, "salesAmount");
    return Array.from(map.entries())
      .map(([brand, amount]) => ({
        brand,
        amount,
        share: total ? (amount / total) * 100 : 0,
      }))
      .sort((a, b) => b.amount - a.amount)
      .slice(0, 5);
  }, [fullMonthRows, stores]);

  const dashboardPriorKeys = useMemo(() => {
    if (dashboardPriorHistory === null) return null;
    const keys = new Set<string>();
    dashboardPriorHistory.forEach((row) => {
      const historyCode = norm(row.store_code);
      const historyName = normalizeStoreNameKey(row.store_name);

      // 신규 여부는 기준정보(stores)가 아니라 실제 과거 매출 이력으로만 판단합니다.
      // 거래처 코드 변경을 위해 사용자가 확정한 수동 매핑만 현재 코드/명으로 함께 연결합니다.
      if (historyCode) keys.add(`code:${historyCode}`);
      if (historyName) keys.add(`name:${historyName}`);

      const manual = codeMappings.find((mapping) =>
        (norm(mapping.oldCode) && norm(mapping.oldCode) === historyCode) ||
        (normalizeStoreNameKey(mapping.oldName) && normalizeStoreNameKey(mapping.oldName) === historyName)
      );
      const mappedCode = norm(manual?.currentCode);
      const mappedName = normalizeStoreNameKey(manual?.currentName);
      if (mappedCode) keys.add(`code:${mappedCode}`);
      if (mappedName) keys.add(`name:${mappedName}`);
    });
    return keys;
  }, [dashboardPriorHistory, codeMappings]);

  const newStoreRows = useMemo(() => {
    if (!dashboardPriorKeys) return [];
    const newCodes = new Set<string>();
    currentRows.forEach((row) => {
      // 당월 거래처 역시 일별이익현황에 들어온 코드/거래처명을 그대로 기준으로 비교합니다.
      // stores에 등록되어 있다는 이유만으로 기존 거래처로 판정하지 않습니다.
      const codeKey = norm(row.storeCode);
      const nameKey = normalizeStoreNameKey(row.storeName);
      const existedBefore =
        (codeKey && dashboardPriorKeys.has(`code:${codeKey}`)) ||
        (nameKey && dashboardPriorKeys.has(`name:${nameKey}`));
      if (!existedBefore) newCodes.add(row.storeCode);
    });

    const grouped = new Map<string, { storeCode: string; storeName: string; manager: string; storeType: string; sales: number }>();
    fullMonthRows
      .slice()
      .sort((a, b) => a.saleDate.localeCompare(b.saleDate))
      .forEach((row) => {
        if (!newCodes.has(row.storeCode)) return;
        const master = storesByCode.get(row.storeCode);
        const rowManager = norm(row.manager).trim().toUpperCase();
        const rowStoreType = normalizeStoreType(row.storeType, row.channel);
        const existing = grouped.get(row.storeCode) || {
          storeCode: row.storeCode,
          storeName: row.storeName || master?.name || row.storeCode,
          manager: "미지정",
          storeType: normalizeStoreType(master?.storeType, master?.channel) === "매장" ? "매장" : "비매장",
          sales: 0,
        };

        // 일별이익현황 값이 있으면 항상 최우선으로 최신값을 덮어씁니다.
        if (norm(row.storeName)) existing.storeName = norm(row.storeName);
        if (rowManager) existing.manager = rowManager;
        if (row.storeType || row.channel) {
          existing.storeType = rowStoreType === "매장" ? "매장" : "비매장";
        }
        existing.sales += Number(row.salesAmount || 0);
        grouped.set(row.storeCode, existing);
      });
    return Array.from(grouped.values()).sort((a, b) => b.sales - a.sales || a.storeName.localeCompare(b.storeName, "ko-KR"));
  }, [dashboardPriorKeys, currentRows, fullMonthRows, stores]);

  const newStoreTotalSales = newStoreRows.reduce((total, row) => total + row.sales, 0);
  const newStoreStoreCount = newStoreRows.filter((row) => row.storeType === "매장").length;
  const newStoreNonStoreCount = newStoreRows.length - newStoreStoreCount;
  const topFiveTotal = brandTopRows.reduce((total, row) => total + row.amount, 0);
  const totalFullMonthSales = sum(fullMonthRows, "salesAmount");

  return (
    <div className="space-y-4 pb-8">
      {showUnassignedEst && typeof document !== "undefined" && createPortal(
        <div className="fixed inset-0 z-[2147483647] flex items-center justify-center bg-black/50 p-4"
          onMouseDown={(event) => { if (event.target === event.currentTarget) setShowUnassignedEst(false); }}>
          <section role="dialog" aria-modal="true" aria-label="담당자 확인 필요 EST 상세"
            className="flex max-h-[85vh] w-full max-w-[1100px] flex-col overflow-hidden rounded-xl bg-white text-slate-900 shadow-2xl">
            <div className="flex items-center justify-between border-b border-slate-200 px-5 py-4">
              <div><h3 className="text-base font-black">담당자 확인 필요 · EST 거래처 상세</h3>
                <p className="mt-1 text-xs text-slate-500">{month} · {unresolvedEstDetails.length}건 · {won(unresolvedEstDetails.reduce((sum, row) => sum + row.amount, 0))}원 · 조회 전용</p></div>
              <button type="button" onClick={() => setShowUnassignedEst(false)}
                className="rounded-lg border border-slate-200 px-3 py-1.5 text-sm font-semibold">닫기 ✕</button>
            </div>
            <div className="overflow-auto p-4">
              <table className="w-full min-w-[900px] border-collapse text-xs">
                <thead className="sticky top-0 bg-slate-100"><tr>
                  {['거래처코드','거래처명','EST 금액','EST 기준 담당자','월초관리 담당자','최근 일별이익현황 담당자','확인 사유'].map((head) =>
                    <th key={head} className="border border-slate-200 px-2 py-2 text-left">{head}</th>)}</tr></thead>
                <tbody>{unresolvedEstDetails.map((row, index) =>
                  <tr key={`${row.code}-${index}`}>
                    <td className="border border-slate-200 px-2 py-2">{row.code}</td>
                    <td className="border border-slate-200 px-2 py-2">{row.name}</td>
                    <td className="border border-slate-200 px-2 py-2 text-right font-bold">{won(row.amount)}원</td>
                    <td className="border border-slate-200 px-2 py-2">{row.manager}</td>
                    <td className="border border-slate-200 px-2 py-2">{row.masterManager}</td>
                    <td className="border border-slate-200 px-2 py-2">{row.salesManager}</td>
                    <td className="border border-slate-200 px-2 py-2 text-amber-700">{row.reason}</td>
                  </tr>)}</tbody>
              </table>
              <p className="mt-3 text-xs text-slate-500">최근 일별이익현황 담당자는 현재 로드된 당월 매출 자료를 기준으로 표시합니다. 현재 월 자료가 없거나 코드가 다르면 확인되지 않을 수 있습니다. 자동 매핑·데이터 수정은 수행하지 않습니다.</p>
            </div>
          </section>
        </div>, document.body)}
      <style jsx global>{`
        /* 대시보드 매출 비교 요약 전용 헤더: 공통 table th/가상요소 스타일과 완전히 분리 */
        .sales-report-root[data-active="대시보드"] table.dashboard-comparison-table > thead > tr > th {
          position: relative !important;
          color: #ffffff !important;
          -webkit-text-fill-color: #ffffff !important;
          background: #1e293b !important;
          background-color: #1e293b !important;
          border-color: #475569 !important;
          opacity: 1 !important;
          visibility: visible !important;
          overflow: visible !important;
        }
        .sales-report-root[data-active="대시보드"] table.dashboard-comparison-table > thead > tr > th::before,
        .sales-report-root[data-active="대시보드"] table.dashboard-comparison-table > thead > tr > th::after {
          content: none !important;
          display: none !important;
        }
        .sales-report-root[data-active="대시보드"] table.dashboard-comparison-table .dashboard-comparison-header-label {
          position: relative !important;
          z-index: 10 !important;
          display: block !important;
          color: #ffffff !important;
          -webkit-text-fill-color: #ffffff !important;
          opacity: 1 !important;
          visibility: visible !important;
          text-shadow: none !important;
        }
      `}</style>
      <section className="rounded-2xl border border-slate-200 bg-white p-4 shadow-sm">
        <div className="mb-3 flex items-end gap-2">
          <h2 className="text-[15px] font-black text-slate-900">매출 비교 요약</h2>
          <span className="text-[10px] font-bold text-slate-400">(단위: 원)</span>
          {isAdmin && <button type="button" onClick={openTargetEditor} className="ml-auto rounded-lg border border-blue-200 bg-blue-50 px-3 py-1.5 text-[11px] font-extrabold text-blue-700 hover:bg-blue-100">⚙ Target 수정</button>}
        </div>
        <div className="overflow-auto rounded-xl border border-slate-200">
          <table className="dashboard-comparison-table w-full min-w-[1180px] border-separate border-spacing-0 text-center text-[11px]">
            <thead>
              <tr className="bg-slate-800 text-white">
                <th className="border-r border-slate-600 px-3 py-2.5"><span className="dashboard-comparison-header-label">구분</span></th>
                <th className="border-r border-slate-600 px-3 py-2.5"><span className="dashboard-comparison-header-label">전년동월 매출</span></th>
                <th className="border-r border-slate-600 px-3 py-2.5"><span className="dashboard-comparison-header-label">전월매출</span></th>
                <th className="border-r border-slate-600 px-3 py-2.5"><span className="dashboard-comparison-header-label">당일까지 매출</span></th>
                <th className="border-r border-slate-600 px-3 py-2.5"><span className="dashboard-comparison-header-label">전월 Time Gone 대비</span></th>
                <th className="border-r border-slate-600 px-3 py-2.5"><span className="dashboard-comparison-header-label">당월 전체 매출</span></th>
                <th className="border-r border-slate-600 px-3 py-2.5"><span className="dashboard-comparison-header-label">EST (당월)</span></th>
                <th className="border-r border-slate-600 px-3 py-2.5"><span className="dashboard-comparison-header-label">EST 대비</span></th>
                <th className="border-r border-slate-600 px-3 py-2.5"><span className="dashboard-comparison-header-label">Target (당월)</span></th>
                <th className="border-r border-slate-600 px-3 py-2.5"><span className="dashboard-comparison-header-label">Target 대비 진척률</span></th>
                <th className="border-r border-slate-600 px-3 py-2.5"><span className="dashboard-comparison-header-label">이익금액</span></th>
                <th className="px-3 py-2.5"><span className="dashboard-comparison-header-label">이익률</span></th>
              </tr>
            </thead>
            <tbody>
              {comparisonRows.map((row) => (
                <tr key={row.type} className="bg-white">
                  <td className="border-b border-r border-slate-200 px-3 py-3 font-black text-slate-800">{row.type}</td>
                  <td className="border-b border-r border-slate-200 px-3 py-3 font-bold">{won(row.prevYearSales)}</td>
                  <td className="border-b border-r border-slate-200 px-3 py-3 font-bold">{won(row.prevMonthSales)}</td>
                  <td className="border-b border-r border-slate-200 px-3 py-3 font-black text-blue-600">{won(row.currentSales)}</td>
                  <td className="border-b border-r border-slate-200 px-3 py-3 font-bold">{pct(row.timeGoneRate)}</td>
                  <td className="border-b border-r border-slate-200 px-3 py-3 font-black text-blue-600">{won(row.fullSales)}</td>
                  <td className="border-b border-r border-slate-200 px-3 py-3 font-bold">{won(row.est)}</td>
                  <td className="border-b border-r border-slate-200 px-3 py-3 font-bold">{pct(row.estRate)}</td>
                  <td className="border-b border-r border-slate-200 px-3 py-3 font-bold">{won(row.target)}</td>
                  <td className="border-b border-r border-slate-200 px-3 py-3 font-black text-blue-600">{pct(row.targetRate)}</td>
                  <td className="border-b border-r border-slate-200 px-3 py-3 font-bold">{won(row.profit)}</td>
                  <td className={`border-b border-slate-200 px-3 py-3 font-bold ${profitAlertClass("dashboard", row.profitRate, row.type)}`}>{profitAlertPrefix("dashboard", row.profitRate, row.type)}{pct(row.profitRate)}</td>
                </tr>
              ))}
              <tr className="bg-slate-50">
                <td className="border-r border-slate-200 px-3 py-3 font-black">합계</td>
                <td className="border-r border-slate-200 px-3 py-3 font-black">{won(comparisonTotal.prevYearSales)}</td>
                <td className="border-r border-slate-200 px-3 py-3 font-black">{won(comparisonTotal.prevMonthSales)}</td>
                <td className="border-r border-slate-200 px-3 py-3 font-black text-blue-600">{won(comparisonTotal.currentSales)}</td>
                <td className="border-r border-slate-200 px-3 py-3 font-black">{pct(comparisonTotal.timeGoneRate)}</td>
                <td className="border-r border-slate-200 px-3 py-3 font-black text-blue-600">{won(comparisonTotal.fullSales)}</td>
                <td className="border-r border-slate-200 px-3 py-3 font-black">{won(comparisonTotal.est)}</td>
                <td className="border-r border-slate-200 px-3 py-3 font-black">{pct(comparisonTotal.est ? (comparisonTotal.currentSales / comparisonTotal.est) * 100 : 0)}</td>
                <td className="border-r border-slate-200 px-3 py-3 font-black">{won(comparisonTotal.target)}</td>
                <td className="border-r border-slate-200 px-3 py-3 font-black text-blue-600">{pct(comparisonTotal.target ? (comparisonTotal.currentSales / comparisonTotal.target) * 100 : 0)}</td>
                <td className="border-r border-slate-200 px-3 py-3 font-black">{won(comparisonTotal.profit)}</td>
                <td className={`px-3 py-3 font-black text-emerald-600 ${profitAlertClass("dashboard", comparisonTotal.profitRate)}`}>{profitAlertPrefix("dashboard", comparisonTotal.profitRate)}{pct(comparisonTotal.profitRate)}</td>
              </tr>
            </tbody>
          </table>
        </div>
      </section>

      {isAdmin && targetEditOpen && (
        <div className="fixed inset-0 z-[10000] flex items-center justify-center bg-black/40 p-4" onMouseDown={(event) => { if (event.target === event.currentTarget) setTargetEditOpen(false); }}>
          <div role="dialog" aria-modal="true" aria-label="Target 수정" className="w-full max-w-md space-y-4 rounded-2xl bg-white p-6 shadow-2xl">
            <div className="flex items-center justify-between"><h3 className="text-lg font-black">{month} Target 수정</h3><button type="button" onClick={() => setTargetEditOpen(false)} className="text-sm font-bold text-slate-500">닫기 ✕</button></div>
            <p className="text-xs text-slate-500">매장·비매장 월별 Target을 수정합니다. 기존 매출과 EST는 변경되지 않습니다.</p>
            <label className="block text-sm font-bold">매장 Target (원)<input type="text" inputMode="numeric" value={draftStoreTarget} onChange={(e) => setDraftStoreTarget(e.target.value.replace(/[^0-9,]/g, ""))} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-right" /></label>
            <label className="block text-sm font-bold">비매장 Target (원)<input type="text" inputMode="numeric" value={draftNonStoreTarget} onChange={(e) => setDraftNonStoreTarget(e.target.value.replace(/[^0-9,]/g, ""))} className="mt-1 w-full rounded-lg border border-slate-300 px-3 py-2 text-right" /></label>
            <div className="flex justify-end gap-2"><button type="button" onClick={() => setTargetEditOpen(false)} className="rounded-lg border border-slate-200 px-4 py-2 text-sm font-bold">취소</button><button type="button" onClick={saveTargetEditor} className="rounded-lg bg-blue-600 px-4 py-2 text-sm font-bold text-white">저장</button></div>
          </div>
        </div>
      )}

      <div className="grid grid-cols-[1.32fr_0.86fr_0.86fr] items-start gap-4">
        <section className="overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-sm">
          <div className="px-4 pb-2 pt-4">
            <h2 className="text-[15px] font-black text-slate-900">담당자별 매출 현황 <span className="text-[10px] font-bold text-slate-400">(당일까지 매출 기준)</span></h2>
          </div>
          <div className="px-3 pb-3">
            <table className="w-full border-separate border-spacing-0 text-[11px]">
              <thead><tr className="bg-slate-50 text-slate-600">
                <th className="px-3 py-2 text-left">담당자</th><th className="px-3 py-2 text-right">매장 매출</th><th className="px-3 py-2 text-right">비매장 매출</th><th className="px-3 py-2 text-right">합계 매출</th><th className="px-3 py-2 text-right">EST</th><th className="px-3 py-2 text-right">진행률</th>
              </tr></thead>
              <tbody>
                {managerRows.map((row) => (
                  <tr key={row.manager} className="border-t border-slate-100">
                    <td className="border-t border-slate-100 px-3 py-2.5 font-black text-slate-800">{row.manager === "담당자 확인 필요" ? (
                      <button type="button" onClick={() => setShowUnassignedEst(true)}
                        className="cursor-pointer text-blue-700 underline underline-offset-2 hover:text-blue-900"
                        title="EST 미배정 거래처 상세 보기">{row.manager} ↗</button>
                    ) : row.manager}</td>
                    <td className="border-t border-slate-100 px-3 py-2.5 text-right font-bold">{won(row.storeSales)}원</td>
                    <td className="border-t border-slate-100 px-3 py-2.5 text-right font-bold">{won(row.nonStoreSales)}원</td>
                    <td className="border-t border-slate-100 px-3 py-2.5 text-right font-black">{won(row.totalSales)}원</td>
                    <td className="border-t border-slate-100 px-3 py-2.5 text-right font-bold">{won(row.est)}원</td>
                    <td className="border-t border-slate-100 px-3 py-2.5 text-right font-black text-blue-600">{pct(row.rate)}</td>
                  </tr>
                ))}
                <tr className="bg-slate-50">
                  <td className="border-t border-slate-200 px-3 py-2.5 font-black">합계</td>
                  <td className="border-t border-slate-200 px-3 py-2.5 text-right font-black">{won(managerTotals.storeSales)}원</td>
                  <td className="border-t border-slate-200 px-3 py-2.5 text-right font-black">{won(managerTotals.nonStoreSales)}원</td>
                  <td className="border-t border-slate-200 px-3 py-2.5 text-right font-black">{won(managerTotals.totalSales)}원</td>
                  <td className="border-t border-slate-200 px-3 py-2.5 text-right font-black">{won(managerTotals.est)}원</td>
                  <td className="border-t border-slate-200 px-3 py-2.5 text-right font-black">{pct(managerTotals.est ? (managerTotals.totalSales / managerTotals.est) * 100 : 0)}</td>
                </tr>
              </tbody>
            </table>
          </div>
        </section>

        <section className="overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-sm">
          <div className="flex items-center justify-between px-4 pb-2 pt-4">
            <h2 className="text-[15px] font-black text-slate-900">브랜드별 매출 TOP 5 <span className="text-[10px] font-bold text-slate-400">(당월 전체 매출 기준)</span></h2>
          </div>
          <div className="px-3 pb-3">
            <table className="w-full border-separate border-spacing-0 text-[11px]">
              <thead><tr className="bg-slate-50 text-slate-600"><th className="px-2 py-2 text-center">순위</th><th className="px-2 py-2 text-left">브랜드</th><th className="px-2 py-2 text-right">매출액</th><th className="px-2 py-2 text-right">비중 (전체 매출 대비)</th></tr></thead>
              <tbody>
                {brandTopRows.map((row, index) => (
                  <tr key={row.brand}>
                    <td className="border-t border-slate-100 px-2 py-2.5 text-center font-black">{index + 1}</td>
                    <td className="border-t border-slate-100 px-2 py-2.5 font-bold">{row.brand}</td>
                    <td className="border-t border-slate-100 px-2 py-2.5 text-right font-black">{won(row.amount)}원</td>
                    <td className="border-t border-slate-100 px-2 py-2.5 text-right font-black">{pct(row.share)}</td>
                  </tr>
                ))}
                <tr className="bg-slate-50"><td colSpan={2} className="border-t border-slate-200 px-2 py-2.5 font-black">합계</td><td className="border-t border-slate-200 px-2 py-2.5 text-right font-black">{won(topFiveTotal)}원</td><td className="border-t border-slate-200 px-2 py-2.5 text-right font-black">{pct(totalFullMonthSales ? (topFiveTotal / totalFullMonthSales) * 100 : 0)}</td></tr>
              </tbody>
            </table>
          </div>
        </section>

        <section className="overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-sm">
          <div className="px-4 pb-2 pt-4">
            <h2 className="text-[15px] font-black text-slate-900">이달의 신규 거래처 <span className="text-[10px] font-bold text-slate-400">(당월 전체 매출 기준)</span></h2>
          </div>
          <div className="mx-3 grid grid-cols-2 divide-x divide-emerald-200 rounded-xl bg-emerald-50/70 px-3 py-3">
            <div className="text-center">
              <div className="text-[10px] font-black text-emerald-700">신규 거래처 수</div>
              <div className="mt-1 text-[22px] font-black text-emerald-600">{newStoreRows.length}개</div>
              <div className="mt-1 text-[10px] font-bold text-emerald-700">(매장 {newStoreStoreCount}개 / 비매장 {newStoreNonStoreCount}개)</div>
            </div>
            <div className="text-center">
              <div className="text-[10px] font-black text-emerald-700">신규 거래처 매출</div>
              <div className="mt-1 text-[20px] font-black text-emerald-600">{won(newStoreTotalSales)}원</div>
              <div className="mt-1 text-[10px] font-bold text-emerald-700">(전체 매출의 {pct(totalFullMonthSales ? (newStoreTotalSales / totalFullMonthSales) * 100 : 0)})</div>
            </div>
          </div>
          <div className="px-3 pb-3 pt-3">
            <table className="w-full border-separate border-spacing-0 text-[11px]">
              <thead><tr className="bg-slate-50 text-slate-600"><th className="px-2 py-2 text-center">순위</th><th className="px-2 py-2 text-left">거래처명</th><th className="px-2 py-2 text-center">담당자</th><th className="px-2 py-2 text-center">채널</th><th className="px-2 py-2 text-right">매출액</th></tr></thead>
              <tbody>
                {newStoreRows.map((row, index) => (
                  <tr key={row.storeCode}>
                    <td className="border-t border-slate-100 px-2 py-2 text-center font-black">{index + 1}</td>
                    <td className="border-t border-slate-100 px-2 py-2 font-bold">{row.storeName}</td>
                    <td className="border-t border-slate-100 px-2 py-2 text-center font-bold">{row.manager}</td>
                    <td className="border-t border-slate-100 px-2 py-2 text-center font-bold">{row.storeType}</td>
                    <td className="border-t border-slate-100 px-2 py-2 text-right font-black">{won(row.sales)}원</td>
                  </tr>
                ))}
                {!newStoreRows.length && <tr><td colSpan={5} className="border-t border-slate-100 px-3 py-8 text-center font-bold text-slate-400">이달의 신규 거래처가 없습니다.</td></tr>}
                <tr className="bg-slate-50"><td colSpan={4} className="border-t border-slate-200 px-2 py-2.5 font-black">합계</td><td className="border-t border-slate-200 px-2 py-2.5 text-right font-black text-emerald-600">{won(newStoreTotalSales)}원</td></tr>
              </tbody>
            </table>
          </div>
        </section>
      </div>
    </div>
  );
}

type ItemMetric = {
  qty: number;
  sales: number;
  cost: number;
  profit: number;
  // 업로드한 로우파일의 이익률을 매출 가중치로 집계합니다.
  profitRateWeighted: number;
  profitRateSales: number;
};

type ItemDetailSortKey =
  | "saleDate"
  | "storeName"
  | "itemCode"
  | "itemName"
  | "quantity"
  | "saleUnitPrice"
  | "salesAmount"
  | "costUnitPrice"
  | "costAmount"
  | "profitAmount"
  | "profitRate";

type ItemBrandSortKey =
  | "brand"
  | "current"
  | "prevMonth"
  | "prevMonthRate"
  | "prevYear"
  | "prevYearRate"
  | "storeCount";
type ItemStoreSortKey =
  | "brand"
  | "code"
  | "name"
  | "manager"
  | "current"
  | "prevMonthRate"
  | "prevYearRate";
type ItemRowSortKey =
  | "itemCode"
  | "itemName"
  | "currentQty"
  | "prevMonthQty"
  | "prevMonthDiff"
  | "prevMonthQtyRate"
  | "prevYearQty"
  | "prevYearDiff"
  | "prevYearQtyRate"
  | "currentSales"
  | "prevMonthSales"
  | "prevMonthSalesDiff"
  | "prevMonthSalesRate"
  | "prevYearSales"
  | "prevYearSalesDiff"
  | "prevYearSalesRate";

type ItemAnalysisRow = {
  itemCode: string;
  itemName: string;
  current: ItemMetric;
  prevMonth: ItemMetric;
  prevYear: ItemMetric;
};

function emptyItemMetric(): ItemMetric {
  return {
    qty: 0,
    sales: 0,
    cost: 0,
    profit: 0,
    profitRateWeighted: 0,
    profitRateSales: 0,
  };
}

function addItemMetric(metric: ItemMetric, row: SalesRecord) {
  const salesAmount = Number(row.salesAmount || 0);
  const uploadedProfitRate = Number(row.profitRate || 0);
  metric.qty += Number(row.quantity || 0);
  metric.sales += salesAmount;
  metric.cost += Number(row.costAmount || 0);
  metric.profit += Number(row.profitAmount || 0);
  if (Number.isFinite(uploadedProfitRate) && salesAmount !== 0) {
    metric.profitRateWeighted += uploadedProfitRate * salesAmount;
    metric.profitRateSales += salesAmount;
  }
}

function itemMetricDiff(now: number, base: number) {
  return now - base;
}

function itemMetricRate(now: number, base: number) {
  return base ? ((now - base) / base) * 100 : 0;
}

function itemSignedNumber(n: number, isMoney = false) {
  const rounded = Math.round(n || 0);
  const sign = rounded > 0 ? "+" : "";
  return `${sign}${isMoney ? won(rounded) : rounded.toLocaleString("ko-KR")}`;
}

function itemSignedPct(n: number) {
  const sign = n > 0 ? "+" : "";
  return Number.isFinite(n) ? `${sign}${n.toFixed(1)}%` : "-";
}

function itemMarginRate(metric: ItemMetric) {
  // 행과 Subtotal 모두 업로드 로우파일의 이익률을 기본값으로 사용합니다.
  if (metric.profitRateSales) {
    return metric.profitRateWeighted / metric.profitRateSales;
  }
  return 0;
}

type ItemSalePricePoint = {
  saleDate: string;
  saleUnitPrice: number;
};

function itemSalePriceTimeline(points: ItemSalePricePoint[]) {
  const byDate = new Map<string, number[]>();

  points
    .filter(
      (point) =>
        Boolean(point.saleDate) &&
        Number.isFinite(Number(point.saleUnitPrice)) &&
        Number(point.saleUnitPrice) > 0,
    )
    .forEach((point) => {
      const date = String(point.saleDate);
      const price = Number(point.saleUnitPrice);
      const current = byDate.get(date) || [];
      if (!current.includes(price)) current.push(price);
      byDate.set(date, current);
    });

  const daily = Array.from(byDate.entries())
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([date, prices]) => ({
      date,
      prices: prices.slice().sort((a, b) => a - b),
    }));

  if (!daily.length) {
    return {
      label: "-",
      title: "판매단가 데이터 없음",
      sortValue: 0,
    };
  }

  // 같은 가격 구성이 이어지는 날짜는 한 구간으로 묶습니다.
  // 거래처별로 같은 날 서로 다른 가격이 있으면 "7,250 / 7,500"처럼 모두 보존합니다.
  const groups: {
    start: string;
    end: string;
    prices: number[];
  }[] = [];

  for (const day of daily) {
    const last = groups[groups.length - 1];
    const key = day.prices.join("|");
    const lastKey = last?.prices.join("|");

    if (last && key === lastKey) {
      last.end = day.date;
    } else {
      groups.push({
        start: day.date,
        end: day.date,
        prices: day.prices,
      });
    }
  }

  const priceLabel = (prices: number[]) =>
    prices.map((price) => won(price)).join(" / ");

  return {
    label: groups.map((group) => priceLabel(group.prices)).join(" → "),
    title: groups
      .map((group) => {
        const start = group.start.slice(5).replace("-", "/");
        const end = group.end.slice(5).replace("-", "/");
        const period = start === end ? start : `${start}~${end}`;
        return `${period}  ${priceLabel(group.prices)}원`;
      })
      .join("\n"),
    sortValue: groups[groups.length - 1]?.prices[0] || 0,
  };
}

type ItemCostPricePoint = {
  saleDate: string;
  costUnitPrice: number;
};

function itemCostPriceTimeline(points: ItemCostPricePoint[]) {
  const byDate = new Map<string, number[]>();

  points
    .filter(
      (point) =>
        Boolean(point.saleDate) &&
        Number.isFinite(Number(point.costUnitPrice)) &&
        Number(point.costUnitPrice) > 0,
    )
    .forEach((point) => {
      const date = String(point.saleDate);
      const price = Number(point.costUnitPrice);
      const current = byDate.get(date) || [];
      if (!current.includes(price)) current.push(price);
      byDate.set(date, current);
    });

  const daily = Array.from(byDate.entries())
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([date, prices]) => ({
      date,
      prices: prices.slice().sort((a, b) => a - b),
    }));

  if (!daily.length) {
    return {
      label: "-",
      title: "매입가 데이터 없음",
      sortValue: 0,
    };
  }

  // 일별이익현황의 원가 단가를 날짜 순서로 보고, 같은 단가 구성이 이어지면 한 구간으로 묶습니다.
  const groups: {
    start: string;
    end: string;
    prices: number[];
  }[] = [];

  for (const day of daily) {
    const last = groups[groups.length - 1];
    const key = day.prices.join("|");
    const lastKey = last?.prices.join("|");

    if (last && key === lastKey) {
      last.end = day.date;
    } else {
      groups.push({
        start: day.date,
        end: day.date,
        prices: day.prices,
      });
    }
  }

  const priceLabel = (prices: number[]) =>
    prices.map((price) => won(price)).join(" / ");

  return {
    label: groups.map((group) => priceLabel(group.prices)).join(" → "),
    title: groups
      .map((group) => {
        const start = group.start.slice(5).replace("-", "/");
        const end = group.end.slice(5).replace("-", "/");
        const period = start === end ? start : `${start}~${end}`;
        return `${period}  ${priceLabel(group.prices)}원`;
      })
      .join("\n"),
    sortValue: groups[groups.length - 1]?.prices[0] || 0,
  };
}

function itemStoreMatches(store: Store, search: string) {
  const q = search.trim().toLowerCase();
  if (!q) return true;

  // 현재 사용 중인 담당자 이니셜을 정확히 입력한 경우에는
  // 거래처명/브랜드 등에 같은 영문 조합이 있어도 담당자만 정확 일치시킵니다.
  const managerQuery = normalizeManagerCode(search);
  const managerCodes = new Set(
    INITIAL_MANAGER_CONFIGS.map((manager) => normalizeManagerCode(manager.name)),
  );
  if (managerCodes.has(managerQuery)) {
    return normalizeManagerCode(store.manager) === managerQuery;
  }

  return [
    store.brand,
    store.code,
    store.name,
    store.channel,
    store.storeType,
    store.manager,
  ].some((v) =>
    String(v || "")
      .toLowerCase()
      .includes(q),
  );
}

function salesInRangeByStore(
  sales: SalesRecord[],
  storeCode: string,
  start: string,
  end: string,
) {
  return sales.filter(
    (r) => r.storeCode === storeCode && inRange(r.saleDate, start, end),
  );
}

function sumSalesInRangeByStore(
  sales: SalesRecord[],
  storeCode: string,
  start: string,
  end: string,
) {
  return salesInRangeByStore(sales, storeCode, start, end).reduce(
    (total, r) => total + Number(r.salesAmount || 0),
    0,
  );
}

function buildItemAnalysisRows(
  sales: SalesRecord[],
  storeCode: string,
  currentStart: string,
  currentEnd: string,
  prevStart: string,
  prevEnd: string,
  prevYearStart: string,
  prevYearEnd: string,
): ItemAnalysisRow[] {
  const itemMap = new Map<string, ItemAnalysisRow>();
  const ensure = (code: string, name: string) => {
    const key = code || name || "미지정";
    if (!itemMap.has(key)) {
      itemMap.set(key, {
        itemCode: code || "-",
        itemName: name || "미지정",
        current: emptyItemMetric(),
        prevMonth: emptyItemMetric(),
        prevYear: emptyItemMetric(),
      });
    }
    return itemMap.get(key)!;
  };

  sales.forEach((r) => {
    if (r.storeCode !== storeCode) return;
    const row = ensure(r.itemCode, r.itemName);
    if (inRange(r.saleDate, currentStart, currentEnd))
      addItemMetric(row.current, r);
    if (inRange(r.saleDate, prevStart, prevEnd))
      addItemMetric(row.prevMonth, r);
    if (inRange(r.saleDate, prevYearStart, prevYearEnd))
      addItemMetric(row.prevYear, r);
  });

  return Array.from(itemMap.values())
    .filter(
      (r) =>
        r.current.qty ||
        r.prevMonth.qty ||
        r.prevYear.qty ||
        r.current.sales ||
        r.prevMonth.sales ||
        r.prevYear.sales,
    )
    .sort((a, b) => b.current.sales - a.current.sales);
}

function PopupTh({
  children,
  right = false,
  rowSpan,
  colSpan,
  top = "top-0",
  className = "bg-white",
}: {
  children: React.ReactNode;
  right?: boolean;
  rowSpan?: number;
  colSpan?: number;
  top?: string;
  className?: string;
}) {
  return (
    <th
      rowSpan={rowSpan}
      colSpan={colSpan}
      className={`sticky ${top} z-50 border border-gray-300 px-3 py-2 font-bold shadow-[0_2px_0_0_#e2e8f0] ${className} text-center`}
    >
      {children}
    </th>
  );
}

function ItemAnalysisSortableTh<K extends string>({
  children,
  sortKey,
  sortConfig,
  onSort,
  right = false,
  rowSpan,
  top = "top-0",
  className = "bg-white",
}: {
  children: React.ReactNode;
  sortKey: K;
  sortConfig: { key: K; direction: SortDirection };
  onSort: (key: K) => void;
  right?: boolean;
  rowSpan?: number;
  top?: string;
  className?: string;
}) {
  return (
    <PopupTh right={right} rowSpan={rowSpan} top={top} className={className}>
      <button
        type="button"
        onClick={() => onSort(sortKey)}
        className="flex w-full items-center justify-center gap-1 text-center"
        title="정렬"
      >
        <span>{children}</span>
        <span className="text-[11px] text-black">
          {sortArrow(sortConfig.key === sortKey, sortConfig.direction)}
        </span>
      </button>
    </PopupTh>
  );
}

function ItemAnalysis({
  stores,
  sales,
  month,
  date,
  managerConfigs,
  pageTitle = "품목분석",
}: {
  stores: Store[];
  sales: SalesRecord[];
  month: string;
  date: string;
  managerConfigs: ManagerConfig[];
  pageTitle?: string;
}) {
  const [mode, setMode] = useState<"브랜드별" | "매장별">("브랜드별");
  const [searchDraft, setSearchDraft] = useState("");
  const [search, setSearch] = useState("");
  const [selectedBrand, setSelectedBrand] = useState("");
  const [selectedStoreCode, setSelectedStoreCode] = useState("");
  const [selectedItemCode, setSelectedItemCode] = useState("");
  const [brandSortConfig, setBrandSortConfig] = useState<{
    key: ItemBrandSortKey;
    direction: SortDirection;
  }>({ key: "current", direction: "desc" });
  const [storeSortConfig, setStoreSortConfig] = useState<{
    key: ItemStoreSortKey;
    direction: SortDirection;
  }>({ key: "current", direction: "desc" });
  const [itemSortConfig, setItemSortConfig] = useState<{
    key: ItemRowSortKey;
    direction: SortDirection;
  }>({ key: "currentSales", direction: "desc" });
  const [detailSortConfig, setDetailSortConfig] = useState<{
    key: ItemDetailSortKey;
    direction: SortDirection;
  }>({ key: "saleDate", direction: "asc" });
  const defaultCurrentEnd = date.startsWith(month) ? date : monthEnd(month);
  const [analysisStart, setAnalysisStart] = useState(monthStart(month));
  const [analysisEnd, setAnalysisEnd] = useState(defaultCurrentEnd);
  const [prevAnalysisStart, setPrevAnalysisStart] = useState(sameDayPrevMonth(monthStart(month)));
  const [prevAnalysisEnd, setPrevAnalysisEnd] = useState(sameDayPrevMonth(defaultCurrentEnd));
  const [prevYearAnalysisStart, setPrevYearAnalysisStart] = useState(sameDayPrevYear(monthStart(month)));
  const [prevYearAnalysisEnd, setPrevYearAnalysisEnd] = useState(sameDayPrevYear(defaultCurrentEnd));
  const [appliedPeriods, setAppliedPeriods] = useState(() => ({
    currentStart: monthStart(month),
    currentEnd: defaultCurrentEnd,
    prevStart: sameDayPrevMonth(monthStart(month)),
    prevEnd: sameDayPrevMonth(defaultCurrentEnd),
    prevYearStart: sameDayPrevYear(monthStart(month)),
    prevYearEnd: sameDayPrevYear(defaultCurrentEnd),
  }));

  useEffect(() => {
    const nextCurrentStart = monthStart(month);
    const nextCurrentEnd = date.startsWith(month) ? date : monthEnd(month);
    const nextPrevStart = sameDayPrevMonth(nextCurrentStart);
    const nextPrevEnd = sameDayPrevMonth(nextCurrentEnd);
    const nextPrevYearStart = sameDayPrevYear(nextCurrentStart);
    const nextPrevYearEnd = sameDayPrevYear(nextCurrentEnd);
    setAnalysisStart(nextCurrentStart);
    setAnalysisEnd(nextCurrentEnd);
    setPrevAnalysisStart(nextPrevStart);
    setPrevAnalysisEnd(nextPrevEnd);
    setPrevYearAnalysisStart(nextPrevYearStart);
    setPrevYearAnalysisEnd(nextPrevYearEnd);
    setAppliedPeriods({
      currentStart: nextCurrentStart, currentEnd: nextCurrentEnd,
      prevStart: nextPrevStart, prevEnd: nextPrevEnd,
      prevYearStart: nextPrevYearStart, prevYearEnd: nextPrevYearEnd,
    });
    setSelectedBrand("");
    setSelectedStoreCode("");
    setSelectedItemCode("");
  }, [month, date]);

  const normalizePeriod = (start: string, end: string) =>
    start <= end ? [start, end] as const : [end, start] as const;
  const [currentStart, currentEnd] = normalizePeriod(appliedPeriods.currentStart, appliedPeriods.currentEnd);
  const [prevStart, prevEnd] = normalizePeriod(appliedPeriods.prevStart, appliedPeriods.prevEnd);
  const [prevYearStart, prevYearEnd] = normalizePeriod(appliedPeriods.prevYearStart, appliedPeriods.prevYearEnd);

  function applyPeriodSearch() {
    const [nextCurrentStart, nextCurrentEnd] = normalizePeriod(analysisStart, analysisEnd);
    const [nextPrevStart, nextPrevEnd] = normalizePeriod(prevAnalysisStart, prevAnalysisEnd);
    const [nextPrevYearStart, nextPrevYearEnd] = normalizePeriod(prevYearAnalysisStart, prevYearAnalysisEnd);
    setAppliedPeriods({
      currentStart: nextCurrentStart, currentEnd: nextCurrentEnd,
      prevStart: nextPrevStart, prevEnd: nextPrevEnd,
      prevYearStart: nextPrevYearStart, prevYearEnd: nextPrevYearEnd,
    });
    setSelectedBrand("");
    setSelectedStoreCode("");
    setSelectedItemCode("");
  }
  const normalizedSearch = search.trim().toLowerCase();

  // 월초관리에서 담당자를 삭제/비활성화한 경우, 과거 거래처에 남은 코드가
  // 거래처별 상세/품목분석의 검색·정렬·표시에 다시 나타나지 않도록 합니다.
  // 복사본만 만들며 D1의 마스터·매출 원본을 수정하지 않습니다.
  const detailStores = useMemo(
    () => stores.map((store) => ({
      ...store,
      manager: currentMasterManager(store, managerConfigs),
    })),
    [stores, managerConfigs],
  );

  const storeByCode = useMemo(
    () => new Map(detailStores.map((s) => [s.code, s])),
    [detailStores],
  );
  const activeStores = useMemo(
    () =>
      detailStores.filter(
        (s) => s.status !== "거래종료" && itemStoreMatches(s, normalizedSearch),
      ),
    [detailStores, normalizedSearch],
  );
  const selectedStore = storeByCode.get(selectedStoreCode);

  const brandRows = useMemo(() => {
    const map = new Map<
      string,
      {
        brand: string;
        stores: Store[];
        current: number;
        prevMonth: number;
        prevYear: number;
      }
    >();
    activeStores.forEach((s) => {
      const brand = displayBrand(s.brand);
      if (!map.has(brand))
        map.set(brand, {
          brand,
          stores: [],
          current: 0,
          prevMonth: 0,
          prevYear: 0,
        });
      const row = map.get(brand)!;
      row.stores.push(s);
      row.current += sumSalesInRangeByStore(
        sales,
        s.code,
        currentStart,
        currentEnd,
      );
      row.prevMonth += sumSalesInRangeByStore(
        sales,
        s.code,
        prevStart,
        prevEnd,
      );
      row.prevYear += sumSalesInRangeByStore(
        sales,
        s.code,
        prevYearStart,
        prevYearEnd,
      );
    });
    return Array.from(map.values()).sort((a, b) => b.current - a.current);
  }, [
    activeStores,
    sales,
    currentStart,
    currentEnd,
    prevStart,
    prevEnd,
    prevYearStart,
    prevYearEnd,
  ]);

  const storeRows = useMemo(() => {
    const base =
      mode === "브랜드별" && selectedBrand
        ? activeStores.filter((s) => displayBrand(s.brand) === selectedBrand)
        : activeStores;
    return base
      .map((s) => ({
        store: s,
        current: sumSalesInRangeByStore(
          sales,
          s.code,
          currentStart,
          currentEnd,
        ),
        prevMonth: sumSalesInRangeByStore(sales, s.code, prevStart, prevEnd),
        prevYear: sumSalesInRangeByStore(
          sales,
          s.code,
          prevYearStart,
          prevYearEnd,
        ),
      }))
      .sort((a, b) => b.current - a.current);
  }, [
    activeStores,
    selectedBrand,
    mode,
    sales,
    currentStart,
    currentEnd,
    prevStart,
    prevEnd,
    prevYearStart,
    prevYearEnd,
  ]);

  const itemRows = useMemo(
    () =>
      selectedStoreCode
        ? buildItemAnalysisRows(
            sales,
            selectedStoreCode,
            currentStart,
            currentEnd,
            prevStart,
            prevEnd,
            prevYearStart,
            prevYearEnd,
          )
        : [],
    [
      sales,
      selectedStoreCode,
      currentStart,
      currentEnd,
      prevStart,
      prevEnd,
      prevYearStart,
      prevYearEnd,
    ],
  );

  const itemSalesSubtotal = useMemo(
    () => ({
      currentSales: itemRows.reduce(
        (total, row) => total + Number(row.current.sales || 0),
        0,
      ),
      prevMonthSales: itemRows.reduce(
        (total, row) => total + Number(row.prevMonth.sales || 0),
        0,
      ),
      prevYearSales: itemRows.reduce(
        (total, row) => total + Number(row.prevYear.sales || 0),
        0,
      ),
    }),
    [itemRows],
  );

  const sortedBrandRows = useMemo(() => {
    const valueOf = (r: (typeof brandRows)[number]) => {
      if (brandSortConfig.key === "brand") return r.brand;
      if (brandSortConfig.key === "current") return r.current;
      if (brandSortConfig.key === "prevMonth") return r.prevMonth;
      if (brandSortConfig.key === "prevMonthRate")
        return itemMetricRate(r.current, r.prevMonth);
      if (brandSortConfig.key === "prevYear") return r.prevYear;
      if (brandSortConfig.key === "prevYearRate")
        return itemMetricRate(r.current, r.prevYear);
      return r.stores.length;
    };
    return [...brandRows].sort((a, b) => {
      const aValue = valueOf(a);
      const bValue = valueOf(b);
      const result =
        typeof aValue === "string" || typeof bValue === "string"
          ? String(aValue ?? "").localeCompare(String(bValue ?? ""), "ko-KR", {
              numeric: true,
            })
          : Number(aValue || 0) - Number(bValue || 0);
      return brandSortConfig.direction === "asc" ? result : -result;
    });
  }, [brandRows, brandSortConfig]);

  const sortedStoreRows = useMemo(() => {
    const valueOf = (r: (typeof storeRows)[number]) => {
      if (storeSortConfig.key === "brand") return r.store.brand;
      if (storeSortConfig.key === "code") return r.store.code;
      if (storeSortConfig.key === "name") return r.store.name;
      if (storeSortConfig.key === "manager") return r.store.manager || "미지정";
      if (storeSortConfig.key === "current") return r.current;
      if (storeSortConfig.key === "prevMonthRate")
        return itemMetricRate(r.current, r.prevMonth);
      return itemMetricRate(r.current, r.prevYear);
    };
    return [...storeRows].sort((a, b) => {
      const aValue = valueOf(a);
      const bValue = valueOf(b);
      const result =
        typeof aValue === "string" || typeof bValue === "string"
          ? String(aValue ?? "").localeCompare(String(bValue ?? ""), "ko-KR", {
              numeric: true,
            })
          : Number(aValue || 0) - Number(bValue || 0);
      return storeSortConfig.direction === "asc" ? result : -result;
    });
  }, [storeRows, storeSortConfig]);

  const sortedItemRows = useMemo(() => {
    const valueOf = (r: ItemAnalysisRow) => {
      if (itemSortConfig.key === "itemCode") return r.itemCode;
      if (itemSortConfig.key === "itemName") return r.itemName;
      if (itemSortConfig.key === "currentQty") return r.current.qty;
      if (itemSortConfig.key === "prevMonthQty") return r.prevMonth.qty;
      if (itemSortConfig.key === "prevMonthDiff")
        return itemMetricDiff(r.current.qty, r.prevMonth.qty);
      if (itemSortConfig.key === "prevMonthQtyRate")
        return itemMetricRate(r.current.qty, r.prevMonth.qty);
      if (itemSortConfig.key === "prevYearQty") return r.prevYear.qty;
      if (itemSortConfig.key === "prevYearDiff")
        return itemMetricDiff(r.current.qty, r.prevYear.qty);
      if (itemSortConfig.key === "prevYearQtyRate")
        return itemMetricRate(r.current.qty, r.prevYear.qty);
      if (itemSortConfig.key === "currentSales") return r.current.sales;
      if (itemSortConfig.key === "prevMonthSales") return r.prevMonth.sales;
      if (itemSortConfig.key === "prevMonthSalesDiff")
        return itemMetricDiff(r.current.sales, r.prevMonth.sales);
      if (itemSortConfig.key === "prevMonthSalesRate")
        return itemMetricRate(r.current.sales, r.prevMonth.sales);
      if (itemSortConfig.key === "prevYearSales") return r.prevYear.sales;
      if (itemSortConfig.key === "prevYearSalesDiff")
        return itemMetricDiff(r.current.sales, r.prevYear.sales);
      return itemMetricRate(r.current.sales, r.prevYear.sales);
    };
    return [...itemRows].sort((a, b) => {
      const aValue = valueOf(a);
      const bValue = valueOf(b);
      const result =
        typeof aValue === "string" || typeof bValue === "string"
          ? String(aValue ?? "").localeCompare(String(bValue ?? ""), "ko-KR", {
              numeric: true,
            })
          : Number(aValue || 0) - Number(bValue || 0);
      return itemSortConfig.direction === "asc" ? result : -result;
    });
  }, [itemRows, itemSortConfig]);
  const selectedItem = itemRows.find((r) => r.itemCode === selectedItemCode);
  const detailRows = useMemo(() => {
    if (!selectedStoreCode || !selectedItemCode) return [];
    return sales.filter(
      (r) =>
        r.storeCode === selectedStoreCode &&
        r.itemCode === selectedItemCode &&
        inRange(r.saleDate, currentStart, currentEnd),
    );
  }, [sales, selectedStoreCode, selectedItemCode, currentStart, currentEnd]);

  const sortedDetailRows = useMemo(() => {
    return [...detailRows].sort((a, b) => {
      const aValue = a[detailSortConfig.key];
      const bValue = b[detailSortConfig.key];
      let result = 0;
      if (typeof aValue === "string" || typeof bValue === "string") {
        result = String(aValue ?? "").localeCompare(
          String(bValue ?? ""),
          "ko-KR",
          { numeric: true },
        );
      } else {
        result = Number(aValue || 0) - Number(bValue || 0);
      }
      return detailSortConfig.direction === "asc" ? result : -result;
    });
  }, [detailRows, detailSortConfig]);

  const requestBrandSort = (key: ItemBrandSortKey) => {
    setBrandSortConfig((prev) => ({
      key,
      direction: prev.key === key && prev.direction === "desc" ? "asc" : "desc",
    }));
  };

  const requestStoreSort = (key: ItemStoreSortKey) => {
    setStoreSortConfig((prev) => ({
      key,
      direction: prev.key === key && prev.direction === "desc" ? "asc" : "desc",
    }));
  };

  const requestItemSort = (key: ItemRowSortKey) => {
    setItemSortConfig((prev) => ({
      key,
      direction: prev.key === key && prev.direction === "desc" ? "asc" : "desc",
    }));
  };

  const requestDetailSort = (key: ItemDetailSortKey) => {
    setDetailSortConfig((prev) => ({
      key,
      direction: prev.key === key && prev.direction === "desc" ? "asc" : "desc",
    }));
  };

  function applySearch() {
    setSearch(searchDraft.trim());
    setSelectedBrand("");
    setSelectedStoreCode("");
    setSelectedItemCode("");
  }

  function backToTop() {
    setSelectedBrand("");
    setSelectedStoreCode("");
    setSelectedItemCode("");
  }

  function backToStores() {
    setSelectedStoreCode("");
    setSelectedItemCode("");
  }

  function backToItems() {
    setSelectedItemCode("");
  }

  return (
    <div className="space-y-4">
      <div className="rounded-2xl border border-slate-300 bg-white p-4 shadow-sm">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <div className="text-base font-bold text-slate-900">{pageTitle}</div>
            <div className="mt-1 text-sm text-slate-500">
              현재 {currentStart} ~ {currentEnd} / 전월 {prevStart} ~ {prevEnd}{" "}
              / 전년 {prevYearStart} ~ {prevYearEnd}
            </div>
          </div>
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <input
              value={searchDraft}
              onChange={(e) => {
                const next = e.target.value;
                setSearchDraft(next);
                if (!next.trim()) setSearch("");
              }}
              onKeyDown={(e) => {
                if (e.key === "Enter") applySearch();
              }}
              placeholder="브랜드/거래처/품목/담당자 검색 후 Enter"
              className="h-8 w-[260px] rounded-lg border border-slate-300 bg-white px-3 text-xs outline-none focus:border-blue-500"
            />
            <button
              type="button"
              onClick={applySearch}
              className="h-8 rounded-lg bg-slate-800 px-3 text-sm font-semibold text-white hover:bg-slate-700"
            >
              검색
            </button>
            <div className="flex flex-wrap items-center gap-2 rounded-xl border border-slate-200 bg-slate-50 px-3 py-2">
              <span className="font-bold text-slate-700">당월</span>
              <input type="date" value={analysisStart} onChange={(e) => setAnalysisStart(e.target.value)} className="h-8 rounded-lg border border-slate-300 px-2 text-xs" />
              <span>~</span>
              <input type="date" value={analysisEnd} onChange={(e) => setAnalysisEnd(e.target.value)} className="h-8 rounded-lg border border-slate-300 px-2 text-xs" />
              <span className="ml-1 font-bold text-slate-700">전월</span>
              <input type="date" value={prevAnalysisStart} onChange={(e) => setPrevAnalysisStart(e.target.value)} className="h-8 rounded-lg border border-slate-300 px-2 text-xs" />
              <span>~</span>
              <input type="date" value={prevAnalysisEnd} onChange={(e) => setPrevAnalysisEnd(e.target.value)} className="h-8 rounded-lg border border-slate-300 px-2 text-xs" />
              <span className="ml-1 font-bold text-slate-700">전년동월</span>
              <input type="date" value={prevYearAnalysisStart} onChange={(e) => setPrevYearAnalysisStart(e.target.value)} className="h-8 rounded-lg border border-slate-300 px-2 text-xs" />
              <span>~</span>
              <input type="date" value={prevYearAnalysisEnd} onChange={(e) => setPrevYearAnalysisEnd(e.target.value)} className="h-8 rounded-lg border border-slate-300 px-2 text-xs" />
              <button type="button" onClick={applyPeriodSearch} className="h-8 rounded-lg bg-blue-600 px-4 text-xs font-bold text-white hover:bg-blue-700">조회</button>
            </div>
          </div>
          <div className="flex rounded-xl bg-slate-100 p-1 text-sm font-semibold">
            {(["브랜드별", "매장별"] as const).map((m) => (
              <button
                key={m}
                onClick={() => {
                  setMode(m);
                  backToTop();
                }}
                className={`rounded-lg px-4 py-2 ${mode === m ? "bg-white text-blue-700 shadow-sm" : "text-slate-600 hover:text-blue-700"}`}
              >
                {m}
              </button>
            ))}
          </div>
        </div>
      </div>

      {!selectedStoreCode && mode === "브랜드별" && !selectedBrand && (
        <div className="overflow-hidden rounded-2xl border border-slate-300 bg-white shadow-sm">
          <div className="border-b border-slate-300 px-4 py-3 text-sm font-bold text-slate-800">
            브랜드별 요약
          </div>
          <div className="h-[clamp(300px,calc(100vh-430px),600px)] overflow-y-scroll overflow-x-hidden isolate" style={{ scrollbarGutter: "stable" }}>
            <table className="w-full min-w-[1320px] connected-two-tier border-separate border-spacing-0 text-center text-[15px] leading-none whitespace-nowrap">
              <thead>
                <tr>
                  <ItemAnalysisSortableTh rowSpan={2} sortKey="brand" sortConfig={brandSortConfig} onSort={requestBrandSort}>브랜드</ItemAnalysisSortableTh>
                  <PopupTh colSpan={2} className="period-group-start bg-[#F7FCEB] text-center text-black">전년동월</PopupTh>
                  <PopupTh colSpan={2} className="period-group-start bg-[#F3FAFD] text-center text-black">전월</PopupTh>
                  <PopupTh colSpan={1} className="period-group-start bg-[#FFF7FA] text-center text-black">당월</PopupTh>
                  <ItemAnalysisSortableTh rowSpan={2} sortKey="storeCount" sortConfig={brandSortConfig} onSort={requestBrandSort} right>거래처수</ItemAnalysisSortableTh>
                  <PopupTh rowSpan={2}>상세</PopupTh>
                </tr>
                <tr>
                  <ItemAnalysisSortableTh top="top-[37px]" className="period-group-start bg-[#F7FCEB] text-black" sortKey="prevYear" sortConfig={brandSortConfig} onSort={requestBrandSort} right>매출</ItemAnalysisSortableTh>
                  <ItemAnalysisSortableTh top="top-[37px]" className="bg-[#F7FCEB] text-black" sortKey="prevYearRate" sortConfig={brandSortConfig} onSort={requestBrandSort} right>당월 대비</ItemAnalysisSortableTh>
                  <ItemAnalysisSortableTh top="top-[37px]" className="period-group-start bg-[#F3FAFD] text-black" sortKey="prevMonth" sortConfig={brandSortConfig} onSort={requestBrandSort} right>매출</ItemAnalysisSortableTh>
                  <ItemAnalysisSortableTh top="top-[37px]" className="bg-[#F3FAFD] text-black" sortKey="prevMonthRate" sortConfig={brandSortConfig} onSort={requestBrandSort} right>당월 대비</ItemAnalysisSortableTh>
                  <ItemAnalysisSortableTh top="top-[37px]" className="period-group-start bg-[#FFF7FA] text-black" sortKey="current" sortConfig={brandSortConfig} onSort={requestBrandSort} right>매출</ItemAnalysisSortableTh>
                </tr>
              </thead>
              <tbody>
                {sortedBrandRows.map((r) => (
                  <tr key={r.brand} className="hover:bg-blue-50">
                    <td className="border border-slate-300 p-2 font-semibold">
                      {r.brand}
                    </td>
                    <td className="border border-slate-300 p-2 text-right">{won(r.prevYear)}</td>
                    <td className={`border border-slate-300 p-2 text-right ${itemMetricDiff(r.current, r.prevYear) >= 0 ? "text-emerald-600" : "text-red-600"}`}>{itemSignedPct(itemMetricRate(r.current, r.prevYear))}</td>
                    <td className="border border-slate-300 p-2 text-right">{won(r.prevMonth)}</td>
                    <td className={`border border-slate-300 p-2 text-right ${itemMetricDiff(r.current, r.prevMonth) >= 0 ? "text-emerald-600" : "text-red-600"}`}>{itemSignedPct(itemMetricRate(r.current, r.prevMonth))}</td>
                    <td className="border border-slate-300 p-2 text-right font-bold text-blue-700">{won(r.current)}</td>
                    <td className="border border-slate-300 p-2 text-right">
                      {r.stores.length}
                    </td>
                    <td className="border border-slate-300 p-2">
                      <button
                        onClick={() => setSelectedBrand(r.brand)}
                        className="rounded-lg border border-slate-300 bg-white px-3 py-1 text-sm font-semibold text-black hover:border-blue-300 hover:bg-blue-50"
                      >
                        거래처 보기
                      </button>
                    </td>
                  </tr>
                ))}
                {!brandRows.length && (
                  <tr>
                    <td
                      colSpan={8}
                      className="border border-slate-300 p-8 text-center text-slate-500"
                    >
                      표시할 데이터가 없습니다.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {!selectedStoreCode && (mode === "매장별" || selectedBrand) && (
        <div className="overflow-hidden rounded-2xl border border-slate-300 bg-white shadow-sm">
          <div className="flex items-center justify-between border-b border-slate-300 px-4 py-3">
            <div className="text-sm font-bold text-slate-800">
              {selectedBrand ? `${selectedBrand} 거래처 목록` : "거래처별 요약"}
            </div>
            {selectedBrand && (
              <button
                onClick={backToTop}
                className="rounded-lg bg-slate-100 px-3 py-1 text-sm font-semibold text-slate-700 hover:bg-slate-200"
              >
                ← 브랜드 목록
              </button>
            )}
          </div>
          <div className="h-[clamp(300px,calc(100vh-430px),600px)] overflow-y-scroll overflow-x-hidden isolate" style={{ scrollbarGutter: "stable" }}>
            <table className="w-full min-w-[900px] connected-two-tier border-separate border-spacing-0 text-center text-[12px] text-slate-900 whitespace-nowrap">
              {mode === "매장별" && !selectedBrand ? (
                <>
                  <thead>
                    <tr>
                      <ItemAnalysisSortableTh rowSpan={2} sortKey="name" sortConfig={storeSortConfig} onSort={requestStoreSort}>거래처명</ItemAnalysisSortableTh>
                      <ItemAnalysisSortableTh rowSpan={2} sortKey="manager" sortConfig={storeSortConfig} onSort={requestStoreSort}>담당자</ItemAnalysisSortableTh>
                      <PopupTh rowSpan={2} className="bg-slate-100 text-center font-bold text-slate-900">구분</PopupTh>
                      <PopupTh colSpan={3} className="period-group-start bg-white text-center text-[13px] font-extrabold text-black">Time Gone 대비</PopupTh>
                      <PopupTh rowSpan={2} className="bg-slate-100 text-center font-bold text-slate-900">상세</PopupTh>
                    </tr>
                    <tr>
                      <PopupTh top="top-[37px]" className="period-group-start bg-[#F7FCEB] text-center font-bold text-black">전년동월</PopupTh>
                      <PopupTh top="top-[37px]" className="period-subgroup-start bg-[#F3FAFD] text-center font-bold text-black">전월</PopupTh>
                      <ItemAnalysisSortableTh top="top-[37px]" className="period-group-start bg-[#FFF7FA] text-black" sortKey="current" sortConfig={storeSortConfig} onSort={requestStoreSort} right>당일까지 매출</ItemAnalysisSortableTh>
                    </tr>
                  </thead>
                  <tbody>
                    {sortedStoreRows.map((r) => (
                      <tr key={r.store.code} className="hover:bg-slate-50">
                        <td className="border border-slate-300 px-3 py-2 text-center text-[12px] font-semibold text-slate-900 whitespace-nowrap">
                          {r.store.name}
                        </td>
                        <td className="border border-slate-300 px-3 py-2 text-center text-[12px] font-semibold text-slate-900 whitespace-nowrap">
                          {r.store.manager || "미지정"}
                        </td>
                        <td className="border border-slate-300 px-3 py-2 text-center text-[12px] font-semibold text-slate-900 whitespace-nowrap">
                          {r.store.storeType === "매장" ? "매장" : "비매장"}
                        </td>
                        <td className="border border-slate-300 px-3 py-2 text-right text-[13px] font-bold text-slate-900 tabular-nums whitespace-nowrap">{won(r.prevYear)}</td>
                        <td className="border border-slate-300 px-3 py-2 text-right text-[13px] font-bold text-slate-900 tabular-nums whitespace-nowrap">{won(r.prevMonth)}</td>
                        <td className="border border-slate-300 px-3 py-2 text-right text-[13px] font-extrabold text-slate-900 tabular-nums whitespace-nowrap">{won(r.current)}</td>
                        <td className="border border-slate-300 px-3 py-2 text-center whitespace-nowrap">
                          <button
                            onClick={() => setSelectedStoreCode(r.store.code)}
                            className="rounded-lg border border-slate-300 bg-white px-3 py-1 text-sm font-semibold text-black hover:border-blue-300 hover:bg-blue-50"
                          >
                            품목 보기
                          </button>
                        </td>
                      </tr>
                    ))}
                    {!storeRows.length && (
                      <tr>
                        <td colSpan={7} className="border border-slate-300 p-8 text-center text-slate-500">
                          표시할 데이터가 없습니다.
                        </td>
                      </tr>
                    )}
                  </tbody>
                </>
              ) : (
                <>
                  <thead>
                    <tr>
                      <ItemAnalysisSortableTh rowSpan={2} sortKey="brand" sortConfig={storeSortConfig} onSort={requestStoreSort}>브랜드</ItemAnalysisSortableTh>
                      <ItemAnalysisSortableTh rowSpan={2} sortKey="code" sortConfig={storeSortConfig} onSort={requestStoreSort}>거래처코드</ItemAnalysisSortableTh>
                      <ItemAnalysisSortableTh rowSpan={2} sortKey="name" sortConfig={storeSortConfig} onSort={requestStoreSort}>거래처명</ItemAnalysisSortableTh>
                      <ItemAnalysisSortableTh rowSpan={2} sortKey="manager" sortConfig={storeSortConfig} onSort={requestStoreSort}>담당자</ItemAnalysisSortableTh>
                      <PopupTh colSpan={2} className="period-group-start bg-[#F7FCEB] text-center text-black">전년동월</PopupTh>
                      <PopupTh colSpan={2} className="period-group-start bg-[#F3FAFD] text-center text-black">전월</PopupTh>
                      <PopupTh colSpan={1} className="period-group-start bg-[#FFF7FA] text-center text-black">당월</PopupTh>
                      <PopupTh rowSpan={2}>상세</PopupTh>
                    </tr>
                    <tr>
                      <PopupTh top="top-[37px]" className="period-group-start bg-[#F7FCEB] text-right text-black">매출</PopupTh>
                      <ItemAnalysisSortableTh top="top-[37px]" className="bg-[#F7FCEB] text-black" sortKey="prevYearRate" sortConfig={storeSortConfig} onSort={requestStoreSort} right>당월 대비</ItemAnalysisSortableTh>
                      <PopupTh top="top-[37px]" className="period-group-start bg-[#F3FAFD] text-right text-black">매출</PopupTh>
                      <ItemAnalysisSortableTh top="top-[37px]" className="bg-[#F3FAFD] text-black" sortKey="prevMonthRate" sortConfig={storeSortConfig} onSort={requestStoreSort} right>당월 대비</ItemAnalysisSortableTh>
                      <ItemAnalysisSortableTh top="top-[37px]" className="period-group-start bg-[#FFF7FA] text-black" sortKey="current" sortConfig={storeSortConfig} onSort={requestStoreSort} right>매출</ItemAnalysisSortableTh>
                    </tr>
                  </thead>
                  <tbody>
                    {sortedStoreRows.map((r) => (
                      <tr key={r.store.code} className="hover:bg-blue-50">
                        <td className="border border-slate-300 p-2 text-slate-900">{r.store.brand}</td>
                        <td className="border border-slate-300 p-2 text-slate-900">{r.store.code}</td>
                        <td className="border border-slate-300 p-2 font-semibold text-slate-900">{r.store.name}</td>
                        <td className="border border-slate-300 p-2 text-slate-900">{r.store.manager || "미지정"}</td>
                        <td className="border border-slate-300 p-2 text-right font-semibold text-slate-900">{won(r.prevYear)}</td>
                        <td className={`border border-slate-300 p-2 text-right ${itemMetricDiff(r.current, r.prevYear) >= 0 ? "text-emerald-600" : "text-red-600"}`}>{itemSignedPct(itemMetricRate(r.current, r.prevYear))}</td>
                        <td className="border border-slate-300 p-2 text-right font-semibold text-slate-900">{won(r.prevMonth)}</td>
                        <td className={`border border-slate-300 p-2 text-right ${itemMetricDiff(r.current, r.prevMonth) >= 0 ? "text-emerald-600" : "text-red-600"}`}>{itemSignedPct(itemMetricRate(r.current, r.prevMonth))}</td>
                        <td className="border border-slate-300 p-2 text-right font-bold text-slate-900">{won(r.current)}</td>
                        <td className="border border-slate-300 p-2">
                          <button onClick={() => setSelectedStoreCode(r.store.code)} className="rounded-lg border border-slate-300 bg-white px-3 py-1 text-sm font-semibold text-black hover:border-blue-300 hover:bg-blue-50">품목 보기</button>
                        </td>
                      </tr>
                    ))}
                    {!storeRows.length && (
                      <tr>
                        <td colSpan={10} className="border border-slate-300 p-8 text-center text-slate-500">표시할 데이터가 없습니다.</td>
                      </tr>
                    )}
                  </tbody>
                </>
              )}
            </table>
          </div>
        </div>
      )}

      {selectedStoreCode && !selectedItemCode && selectedStore && (
        <div className="overflow-hidden rounded-2xl border border-slate-300 bg-white shadow-sm">
          <div className="flex items-center justify-between border-b border-slate-300 px-4 py-3">
            <div>
              <div className="text-sm font-bold text-slate-800">
                {selectedStore.name} 품목별 비교
              </div>
              <div className="mt-1 text-sm text-slate-500">
                선택한 기간의 당일까지 매출과 전월·전년동월 동일기간 매출을 비교합니다.
              </div>
            </div>
            <div className="flex items-center gap-2">
              <button
                onClick={backToStores}
                className="rounded-lg bg-slate-100 px-3 py-1 text-sm font-semibold text-slate-700 hover:bg-slate-200"
              >
                ← 거래처 목록
              </button>
            </div>
          </div>
          <div className="h-[clamp(300px,calc(100vh-430px),600px)] overflow-y-scroll overflow-x-hidden isolate" style={{ scrollbarGutter: "stable" }}>
            <table className="w-full min-w-[820px] connected-two-tier border-separate border-spacing-0 text-center text-[13px] whitespace-nowrap">
              <thead>
                <tr>
                  <ItemAnalysisSortableTh
                    rowSpan={2}
                    sortKey="itemCode"
                    sortConfig={itemSortConfig}
                    onSort={requestItemSort}
                  >
                    품목코드
                  </ItemAnalysisSortableTh>
                  <ItemAnalysisSortableTh
                    rowSpan={2}
                    sortKey="itemName"
                    sortConfig={itemSortConfig}
                    onSort={requestItemSort}
                  >
                    품목명
                  </ItemAnalysisSortableTh>
                  <PopupTh
                    colSpan={3}
                    className="period-group-start bg-white text-center font-extrabold text-black"
                  >
                    Time Gone 대비
                  </PopupTh>
                  <PopupTh rowSpan={2}>상세</PopupTh>
                </tr>
                <tr>
                  <ItemAnalysisSortableTh
                    top="top-[37px]"
                    className="period-group-start bg-[#F7FCEB] text-black"
                    sortKey="prevYearSales"
                    sortConfig={itemSortConfig}
                    onSort={requestItemSort}
                    right
                  >
                    전년동월 매출
                  </ItemAnalysisSortableTh>
                  <ItemAnalysisSortableTh
                    top="top-[37px]"
                    className="period-subgroup-start bg-[#F3FAFD] text-black"
                    sortKey="prevMonthSales"
                    sortConfig={itemSortConfig}
                    onSort={requestItemSort}
                    right
                  >
                    전월 매출
                  </ItemAnalysisSortableTh>
                  <ItemAnalysisSortableTh
                    top="top-[37px]"
                    className="period-subgroup-start bg-[#FFF7FA] text-black"
                    sortKey="currentSales"
                    sortConfig={itemSortConfig}
                    onSort={requestItemSort}
                    right
                  >
                    당일까지 매출
                  </ItemAnalysisSortableTh>
                </tr>
              </thead>
              <tbody>
                <tr className="sticky top-[74px] z-10 bg-amber-50 font-extrabold text-slate-900 shadow-sm">
                  <td
                    colSpan={2}
                    className="border border-slate-300 px-3 py-2 text-center"
                  >
                    SUBTOTAL
                  </td>
                  <td className="border border-slate-300 px-3 py-2 text-right">
                    {won(itemSalesSubtotal.prevYearSales)}
                  </td>
                  <td className="border border-slate-300 px-3 py-2 text-right">
                    {won(itemSalesSubtotal.prevMonthSales)}
                  </td>
                  <td className="border border-slate-300 px-3 py-2 text-right text-blue-700">
                    {won(itemSalesSubtotal.currentSales)}
                  </td>
                  <td className="border border-slate-300 px-3 py-2">-</td>
                </tr>
                {sortedItemRows.map((r) => (
                  <tr
                    key={`${r.itemCode}-${r.itemName}`}
                    className="hover:bg-blue-50"
                  >
                    <td className="border border-slate-300 p-2">
                      {r.itemCode}
                    </td>
                    <td className="border border-slate-300 p-2 font-semibold">
                      {r.itemName}
                    </td>
                    <td className="border border-slate-300 p-2 text-right">
                      {won(r.prevYear.sales)}
                    </td>
                    <td className="border border-slate-300 p-2 text-right">
                      {won(r.prevMonth.sales)}
                    </td>
                    <td className="border border-slate-300 p-2 text-right font-bold text-blue-700">
                      {won(r.current.sales)}
                    </td>
                    <td className="border border-slate-300 p-2">
                      <button
                        onClick={() => setSelectedItemCode(r.itemCode)}
                        className="rounded-lg border border-slate-300 bg-white px-3 py-1 text-sm font-semibold text-black transition hover:border-blue-300 hover:bg-blue-50"
                      >
                        상세
                      </button>
                    </td>
                  </tr>
                ))}
                {!sortedItemRows.length && (
                  <tr>
                    <td
                      colSpan={6}
                      className="border border-slate-300 p-8 text-center text-slate-500"
                    >
                      표시할 품목이 없습니다.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {selectedStoreCode &&
        selectedItemCode &&
        selectedItem &&
        selectedStore && (
          <div className="space-y-4">
            <div className="rounded-2xl border border-slate-300 bg-white p-4 shadow-sm">
              <div className="flex items-center justify-between gap-3">
                <div>
                  <div className="text-sm font-bold text-slate-800">
                    {selectedStore.name} / {selectedItem.itemName}
                  </div>
                  <div className="mt-1 text-sm text-slate-500">
                    품목코드 {selectedItem.itemCode} / 현재기간 상세 발주 원본
                  </div>
                </div>
                <button
                  onClick={backToItems}
                  className="rounded-lg bg-slate-100 px-3 py-1 text-sm font-semibold text-slate-700 hover:bg-slate-200"
                >
                  ← 품목 목록
                </button>
              </div>
            </div>
            <div className="grid gap-4 lg:grid-cols-3">
              <ItemCompareCard
                title="수량"
                current={selectedItem.current.qty}
                prev={selectedItem.prevMonth.qty}
                prevYear={selectedItem.prevYear.qty}
              />
              <ItemCompareCard
                title="매출"
                current={selectedItem.current.sales}
                prev={selectedItem.prevMonth.sales}
                prevYear={selectedItem.prevYear.sales}
                money
              />
              <div className="rounded-2xl border border-slate-300 bg-white p-4 text-sm shadow-sm">
                <div className="font-bold text-slate-800">이익</div>
                <div className="mt-3 space-y-2 text-xs">
                  <div className="flex justify-between">
                    <span>현재 이익금액</span>
                    <b>{won(selectedItem.current.profit)}</b>
                  </div>
                  <div className="flex justify-between">
                    <span>현재 이익률</span>
                    <b>{pct(itemMarginRate(selectedItem.current))}</b>
                  </div>
                  <div className="flex justify-between">
                    <span>전월 이익금액</span>
                    <b>{won(selectedItem.prevMonth.profit)}</b>
                  </div>
                  <div className="flex justify-between">
                    <span>전월 이익률</span>
                    <b>{pct(itemMarginRate(selectedItem.prevMonth))}</b>
                  </div>
                  <div className="flex justify-between">
                    <span>전년 이익금액</span>
                    <b>{won(selectedItem.prevYear.profit)}</b>
                  </div>
                  <div className="flex justify-between">
                    <span>전년 이익률</span>
                    <b>{pct(itemMarginRate(selectedItem.prevYear))}</b>
                  </div>
                </div>
              </div>
            </div>
            <div className="overflow-hidden rounded-2xl border border-slate-300 bg-white shadow-sm">
              <div className="border-b border-slate-300 px-4 py-3 text-sm font-bold text-slate-800">
                상세 발주 원본
              </div>
              <div className="h-[clamp(300px,calc(100vh-360px),620px)] overflow-auto pb-20 isolate" style={{ scrollbarGutter: "stable" }}>
                <table className="w-full min-w-[1100px] connected-two-tier border-separate border-spacing-0 text-center text-[13px] whitespace-nowrap">
                  <thead>
                    <tr>
                      {(
                        [
                          ["saleDate", "주문일", false],
                          ["storeName", "거래처", false],
                          ["itemCode", "상품코드", false],
                          ["itemName", "상품명", false],
                          ["quantity", "수량", true],
                          ["saleUnitPrice", "판매단가", true],
                          ["salesAmount", "매출금액", true],
                          ["costUnitPrice", "매입단가", true],
                          ["costAmount", "원가금액", true],
                          ["profitAmount", "이익금액", true],
                          ["profitRate", "이익률", true],
                        ] as [ItemDetailSortKey, string, boolean][]
                      ).map(([key, label, right]) => (
                        <PopupTh key={key} right={right}>
                          <button
                            type="button"
                            onClick={() => requestDetailSort(key)}
                            className="flex w-full items-center justify-center gap-1 text-center"
                            title="정렬"
                          >
                            <span>{label}</span>
                            <span className="text-[11px] text-black">
                              {sortArrow(
                                detailSortConfig.key === key,
                                detailSortConfig.direction,
                              )}
                            </span>
                          </button>
                        </PopupTh>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {sortedDetailRows.map((r) => (
                      <tr key={r.id} className="hover:bg-blue-50">
                        <td className="border border-gray-300 p-2">
                          {r.saleDate}
                        </td>
                        <td className="border border-gray-300 p-2 font-semibold">
                          {r.storeName}
                        </td>
                        <td className="border border-gray-300 p-2">
                          {r.itemCode}
                        </td>
                        <td className="border border-gray-300 p-2">
                          {r.itemName}
                        </td>
                        <td className="border border-gray-300 p-2 text-right">
                          {won(r.quantity)}
                        </td>
                        <td className="border border-gray-300 p-2 text-right font-semibold text-blue-700">
                          {r.saleUnitPrice ? won(r.saleUnitPrice) : "-"}
                        </td>
                        <td className="border border-gray-300 p-2 text-right font-bold text-slate-900">
                          {won(r.salesAmount)}
                        </td>
                        <td className="border border-gray-300 p-2 text-right font-semibold text-amber-700">
                          {r.costUnitPrice ? won(r.costUnitPrice) : "-"}
                        </td>
                        <td className="border border-gray-300 p-2 text-right">
                          {won(r.costAmount)}
                        </td>
                        <td className="border border-gray-300 p-2 text-right">
                          {won(r.profitAmount)}
                        </td>
                        <td className={`border border-gray-300 p-2 text-right ${profitAlertClass("storeDetail", r.profitRate, r.channel)}`}>
                          {profitAlertPrefix("storeDetail", r.profitRate, r.channel)}{pct(r.profitRate)}
                        </td>
                      </tr>
                    ))}
                    {!sortedDetailRows.length && (
                      <tr>
                        <td
                          colSpan={11}
                          className="border border-gray-300 p-8 text-center text-slate-500"
                        >
                          상세 데이터가 없습니다.
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}
    </div>
  );
}

function itemCategoryFromName(itemName: string) {
  const name = String(itemName || "").toLowerCase();
  if (/감자|프라이|후렌치|포테이토|웨지|슈스트링|크링클|펍칩/.test(name)) return "감자/프라이";
  if (/번|브리오슈|햄버거빵|빵/.test(name)) return "번/베이커리";
  if (/패티|비프|소고기|치킨패티|새우패티|모짜패티/.test(name)) return "패티";
  if (/치즈|체다|모짜렐라|스위스/.test(name)) return "치즈";
  if (/소스|마요|케첩|머스타드|드레싱/.test(name)) return "소스";
  if (/어니언링|치즈스틱|해쉬브라운|너겟|윙|사이드/.test(name)) return "사이드";
  return "기타";
}

function itemSpecificationFromName(itemName: string) {
  const name = String(itemName || "").trim();
  // 신규 품목은 품목명 끝의 [규격] 값을 자동으로 사용합니다.
  // 예: "슈레이버 치즈 [2.27kg*4ea]" -> "2.27kg*4ea"
  const match = name.match(/\[([^\[\]]+)\]\s*$/);
  return match?.[1]?.trim() || "";
}


// 품목분석의 기존 집계·표는 그대로 두고, 카테고리별 미발주 조회만 추가합니다.
// '한 번도 미구매'는 제한된 업로드 기간만으로 확정할 수 없어 구분하여 안내합니다.
function CategoryOrderCoverage({ stores, sales, itemMasters, month }: {
  stores: Store[];
  sales: SalesRecord[];
  itemMasters: ItemMasterRecord[];
  month: string;
}) {
  const [categorySearch, setCategorySearch] = useState("");
  const [category, setCategory] = useState("");
  const [itemSearch, setItemSearch] = useState("");
  const [itemCode, setItemCode] = useState("");
  const [stateFilter, setStateFilter] = useState("전체");
  type ColumnKey = "code" | "name" | "manager" | "state" | "last";
  const [openColumn, setOpenColumn] = useState<ColumnKey | null>(null);
  const [filterAnchor, setFilterAnchor] = useState({top: 80, left: 24});
  const [filterSearch, setFilterSearch] = useState("");
  const [sortColumn, setSortColumn] = useState<ColumnKey | null>(null);
  const [sortDirection, setSortDirection] = useState<"asc" | "desc">("asc");
  // An empty selection means show all values, matching Excel's default filter state.
  const [columnSelections, setColumnSelections] = useState<Record<ColumnKey, string[]>>({ code: [], name: [], manager: [], state: [], last: [] });
  const clearColumnSelections = () => setColumnSelections({ code: [], name: [], manager: [], state: [], last: [] });
  const columnLabels: { key: ColumnKey; label: string }[] = [
    { key: "code", label: "거래처코드" }, { key: "name", label: "거래처명" },
    { key: "manager", label: "담당자" }, { key: "state", label: "발주상태" },
    { key: "last", label: "마지막 발주일" },
  ];
  const masterItems = useMemo(() => {
    const map = new Map<string, { code: string; name: string; category: string }>();
    itemMasters.forEach(i => {
      if (!norm(i.itemCode) || i.active === false) return;
      map.set(norm(i.itemCode), { code: norm(i.itemCode), name: i.itemName || i.itemCode, category: norm(i.category) || "미지정" });
    });
    const stoppedCodes = new Set(itemMasters.filter(i => i.active === false).map(i => norm(i.itemCode)));
    sales.forEach(r => {
      const code = norm(r.itemCode);
      if (code && !stoppedCodes.has(code) && !map.has(code)) map.set(code, { code, name: r.itemName || code, category: "미지정" });
    });
    return Array.from(map.values());
  }, [itemMasters, sales]);
  const categories = useMemo(() => Array.from(new Set(masterItems.map(i => i.category)))
    .filter(c => c.toLowerCase().includes(categorySearch.trim().toLowerCase()))
    .sort((a,b) => a.localeCompare(b, "ko-KR")), [masterItems, categorySearch]);
  const effectiveCategory = category || (categories.length === 1 ? categories[0] : "");
  const filteredItems = useMemo(() => masterItems
    .filter(i => i.category === effectiveCategory)
    .filter(i => `${i.code} ${i.name}`.toLowerCase().includes(itemSearch.trim().toLowerCase()))
    .sort((a,b) => a.code.localeCompare(b.code, "ko-KR", { numeric: true })),
    [masterItems, effectiveCategory, itemSearch]);
  const targetCodes = useMemo(() => new Set(masterItems
    .filter(i => i.category === effectiveCategory && (!itemCode || i.code === itemCode))
    .map(i => i.code)), [masterItems, effectiveCategory, itemCode]);
  const lastOrders = useMemo(() => {
    const map = new Map<string, string>();
    sales.forEach(r => {
      if (!targetCodes.has(norm(r.itemCode)) || !r.saleDate || r.saleDate > `${month}-31`) return;
      const key = norm(r.storeCode);
      if (key && (!map.get(key) || map.get(key)! < r.saleDate)) map.set(key, r.saleDate);
    });
    return map;
  }, [sales, targetCodes, month]);
  const thirdMonthStart = useMemo(() => {
    const [y,m] = month.split("-").map(Number);
    const date = new Date(Date.UTC(y, m-1-2, 1));
    return `${date.getUTCFullYear()}-${String(date.getUTCMonth()+1).padStart(2,"0")}-01`;
  }, [month]);
  const baseRows = useMemo(() => stores
    .filter(s => s.status === "거래중" && norm(s.code) && (s.storeType === "매장" || (!norm(s.storeType) && s.channel === "매장")))
    .map(s => {
      const last = lastOrders.get(norm(s.code)) || "";
      const state = last.startsWith(month) ? "발주 중" : !last ? "이력 확인 필요" :
        last < thirdMonthStart ? "장기 미발주·미구매" : "당월 미발주";
      return { store: s, last, state };
    })
    .sort((a,b) => a.store.name.localeCompare(b.store.name,"ko-KR")),
    [stores, lastOrders, month, thirdMonthStart]);
  const getColumnValue = (row: (typeof baseRows)[number], key: ColumnKey) => {
    switch (key) {
      case "code": return norm(row.store.code);
      case "name": return norm(row.store.name);
      case "manager": return norm(row.store.manager) || "미지정";
      case "state": return row.state;
      case "last": return row.last || "확인된 이력 없음";
    }
  };
  const columnOptions = useMemo(() => {
    const result: Record<ColumnKey, string[]> = { code: [], name: [], manager: [], state: [], last: [] };
    for (const key of ["code", "name", "manager", "state", "last"] as ColumnKey[]) {
      result[key] = Array.from(new Set(baseRows.map(row => getColumnValue(row,key))))
        .sort((a,b) => a.localeCompare(b,"ko-KR",{numeric:true}));
    }
    return result;
  }, [baseRows]);
  const rows = useMemo(() => baseRows
    .filter(r => stateFilter === "전체" || r.state === stateFilter)
    .filter(r => (["code", "name", "manager", "state", "last"] as ColumnKey[]).every(key =>
      !columnSelections[key].length || columnSelections[key].includes(getColumnValue(r, key))
    ))
    .sort((a,b) => sortColumn ? getColumnValue(a,sortColumn).localeCompare(getColumnValue(b,sortColumn),"ko-KR",{numeric:true}) * (sortDirection === "asc" ? 1 : -1) : a.store.name.localeCompare(b.store.name,"ko-KR")), [baseRows, stateFilter, columnSelections, sortColumn, sortDirection]);
  const toggleFilterValue = (key: ColumnKey, value: string) => setColumnSelections(prev => {
    const current=prev[key];
    const next=current.includes(value) ? current.filter(v=>v!==value) : [...current.filter(v=>v!=="__NONE__"),value];
    return {...prev, [key]: next.length ? next : ["__NONE__"]};
  });
  const counts = useMemo(() => {
    const values = { "발주 중": 0, "당월 미발주": 0, "장기 미발주·미구매": 0, "이력 확인 필요": 0 };
    // Count is independent of selected card and column filters.
    baseRows.forEach(r => { values[r.state as keyof typeof values]++; });
    return values;
  }, [baseRows]);
  return (
    <div className="rounded-xl border border-slate-300 bg-white p-3 shadow-sm">
      <div className="mb-3">
        <h3 className="text-sm font-extrabold text-slate-900">카테고리·품목별 발주 매장 분석</h3>
        <p className="mt-1 text-[11px] text-slate-500">거래 중인 매장만 집계합니다. 품목 상태가 중단인 제품은 선택 목록에서 제외됩니다. 열 제목의 ▼에서 엑셀처럼 필터링하세요.</p>
      </div>
      <div className="grid gap-2 md:grid-cols-2">
        <label className="text-[11px] font-bold text-slate-700">카테고리 검색
          <input value={categorySearch} onChange={e=>{setCategorySearch(e.target.value);setCategory("");setItemCode("");setStateFilter("전체");}} placeholder="카테고리 이름 검색" className="mt-1 h-8 w-full rounded-lg border border-slate-300 px-2" />
          <select value={effectiveCategory} onChange={e=>{setCategory(e.target.value);setItemCode("");setItemSearch("");setStateFilter("전체");}} className="mt-1 h-8 w-full rounded-lg border border-slate-300 px-2">
            <option value="">카테고리를 선택하세요</option>
            {categories.map(c=><option key={c} value={c}>{c}</option>)}
          </select>
        </label>
        <label className="text-[11px] font-bold text-slate-700">분석 품목 · 품목코드/품목명 검색
          <input value={itemSearch} onChange={e=>setItemSearch(e.target.value)} placeholder="품목코드 또는 품목명" className="mt-1 h-8 w-full rounded-lg border border-slate-300 px-2" />
          <select value={itemCode} onChange={e=>{setItemCode(e.target.value);setStateFilter("전체");}} className="mt-1 h-8 w-full rounded-lg border border-slate-300 px-2">
            <option value="">카테고리 전체 품목</option>
            {filteredItems.map(i=><option key={i.code} value={i.code}>{i.code} · {i.name}</option>)}
          </select>
        </label>
      </div>
      {!effectiveCategory ? <div className="py-8 text-center text-xs text-slate-500">카테고리를 선택하면 해당 카테고리의 전체 품목을 기준으로 매장 현황이 표시됩니다.</div> : <>
        <div className="mt-3 grid grid-cols-2 gap-2 md:grid-cols-4">
          {(["발주 중", "당월 미발주", "장기 미발주·미구매", "이력 확인 필요"] as const).map(key => <button key={key} type="button" onClick={()=>setStateFilter(prev=>prev===key?"전체":key)} className={`rounded-lg border p-3 text-center transition ${stateFilter===key?"border-blue-400 bg-blue-50":"border-slate-200 bg-slate-50 hover:bg-blue-50"}`}><div className="text-[11px] font-bold text-slate-600">{key}</div><div className="mt-1 text-xl font-black text-slate-900">{counts[key].toLocaleString("ko-KR")}개</div></button>)}
        </div>
        <div className="mt-3 flex items-center justify-between gap-2 text-xs font-bold text-slate-700"><span>조회 매장 {rows.length.toLocaleString("ko-KR")}개 · 기준월 {month}</span><button type="button" className="rounded-lg border border-slate-300 px-3 py-1.5 text-[11px]" onClick={()=>{setStateFilter("전체");clearColumnSelections();setSortColumn(null);setOpenColumn(null);}}>필터 초기화</button></div>
        <div className="mt-2 max-h-[460px] overflow-auto rounded-lg border border-slate-300">
          <table className="w-full min-w-[850px] border-collapse text-center text-xs">
            <thead className="sticky top-0 z-10 bg-slate-100">
              <tr>{columnLabels.map(({key,label}) => <th key={key} className="relative border border-slate-300 bg-slate-100 p-2 text-center">
                <div className="flex items-center justify-center gap-1.5">
                  <span>{label}</span>
                  <button type="button" aria-label={`${label} 엑셀 필터`} title={`${label} 필터`} onClick={(event)=>{const rect=event.currentTarget.getBoundingClientRect();setFilterAnchor({top: Math.max(8, Math.min(rect.bottom+6, window.innerHeight-350)),left: Math.max(8, Math.min(rect.left-115, window.innerWidth-280))});setOpenColumn(prev=>prev===key?null:key);setFilterSearch("");}} className={`rounded border px-1 py-0.5 text-[10px] ${columnSelections[key].length?"border-blue-500 bg-blue-100 text-blue-700":"border-slate-300 bg-white text-slate-600"}`}>▼</button>
                </div>
                {openColumn===key && typeof document!=="undefined" && createPortal(<div className="fixed z-[9999] w-64 rounded-lg border border-slate-300 bg-white p-2 text-left shadow-2xl" style={{top:filterAnchor.top,left:filterAnchor.left}} onClick={e=>e.stopPropagation()}>
                  <div className="mb-2 flex items-center justify-between"><span className="font-bold text-slate-700">{label} 필터</span><button type="button" onClick={()=>setOpenColumn(null)} className="rounded px-1.5 text-slate-500">✕</button></div>
                  <div className="mb-2 flex gap-1"><button type="button" className="flex-1 rounded bg-slate-100 px-1 py-1 text-[11px]" onClick={()=>{setSortColumn(key);setSortDirection("asc");setOpenColumn(null);}}>↑ 오름차순</button><button type="button" className="flex-1 rounded bg-slate-100 px-1 py-1 text-[11px]" onClick={()=>{setSortColumn(key);setSortDirection("desc");setOpenColumn(null);}}>↓ 내림차순</button></div>
                  <input value={filterSearch} onChange={e=>setFilterSearch(e.target.value)} placeholder="값 검색" className="mb-2 h-8 w-full rounded border border-slate-300 px-2 text-xs" />
                  <div className="mb-1 flex justify-between gap-1 text-[11px]">
                    <button type="button" className="rounded bg-slate-100 px-2 py-1" onClick={()=>setColumnSelections(prev=>({...prev,[key]:["__NONE__"]}))}>전체 선택 취소</button>
                    <button type="button" className="rounded bg-slate-100 px-2 py-1" onClick={()=>setColumnSelections(prev=>({...prev,[key]:[]}))}>초기화</button>
                    <button type="button" className="rounded bg-slate-100 px-2 py-1" onClick={()=>setColumnSelections(prev=>({...prev,[key]:columnOptions[key].filter(v=>v.toLowerCase().includes(filterSearch.trim().toLowerCase()))}))}>검색 결과 선택</button>
                  </div>
                  <div className="max-h-44 space-y-1 overflow-y-auto border-t border-slate-100 pt-1">
                    {columnOptions[key].filter(v=>v.toLowerCase().includes(filterSearch.trim().toLowerCase())).map(value=><label key={value} className="flex cursor-pointer items-center gap-2 rounded px-1 py-1 hover:bg-slate-50"><input type="checkbox" checked={!columnSelections[key].length||columnSelections[key].includes(value)} onChange={()=>{
                      if (!columnSelections[key].length) setColumnSelections(prev=>({...prev,[key]:columnOptions[key].filter(v=>v!==value).length ? columnOptions[key].filter(v=>v!==value) : ["__NONE__"]}));
                      else toggleFilterValue(key,value);
                    }}/><span className="truncate text-[11px]" title={value}>{value}</span></label>)}
                  </div>
                  <button type="button" onClick={()=>setOpenColumn(null)} className="mt-2 h-8 w-full rounded bg-blue-600 text-xs font-bold text-white">적용 / 닫기</button>
                </div>, document.body)}
              </th>)}</tr>
            </thead>
            <tbody>{rows.map((r,index)=><tr key={r.store.code} className={`${index%2===1?"bg-slate-50":"bg-white"} hover:bg-blue-50`}><td className="border border-slate-300 p-2 text-center">{r.store.code}</td><td className="border border-slate-300 p-2 text-center font-semibold">{r.store.name}</td><td className="border border-slate-300 p-2 text-center">{r.store.manager || "미지정"}</td><td className="border border-slate-300 p-2 text-center">{r.state}</td><td className="border border-slate-300 p-2 text-center">{r.last || "확인된 이력 없음"}</td></tr>)}
              {!rows.length&&<tr><td colSpan={5} className="border border-slate-300 p-6 text-center text-slate-500">조건에 맞는 매장이 없습니다.</td></tr>}
            </tbody>
          </table>
        </div>
        <p className="mt-2 text-[11px] font-semibold text-amber-700">주의: 현재 로딩된 매출 자료만으로 마지막 발주일을 확인합니다. 과거 자료가 부족한 거래처는 '이력 확인 필요'로 남깁니다. 영업 메모는 아직 연결되지 않았습니다.</p>
      </>}
    </div>
  );
}

function ItemShipmentAnalysis({
  stores,
  sales,
  itemMasters,
  month,
  date,
}: {
  stores: Store[];
  sales: SalesRecord[];
  itemMasters: ItemMasterRecord[];
  month: string;
  date: string;
}) {
  const [analysisTab, setAnalysisTab] = useState<"품목 손익 분석" | "카테고리별 발주 분석">("품목 손익 분석");
  const [searchDraft, setSearchDraft] = useState("");
  const [search, setSearch] = useState("");
  const [selectedItemCode, setSelectedItemCode] = useState("");
  const [analysisStart, setAnalysisStart] = useState(monthStart(month));
  const [analysisEnd, setAnalysisEnd] = useState(
    date.startsWith(month) ? date : monthEnd(month),
  );
  const [categoryFilter, setCategoryFilter] = useState("전체");
  const [profitRateFilter, setProfitRateFilter] = useState("전체");
  const [newItemFilter, setNewItemFilter] = useState<"전체" | "당월 신규">("전체");
  const [detailManagerFilter, setDetailManagerFilter] = useState("전체");
  const [detailChannelFilter, setDetailChannelFilter] = useState("전체");

  useEffect(() => {
    setAnalysisStart(monthStart(month));
    setAnalysisEnd(date.startsWith(month) ? date : monthEnd(month));
    setSelectedItemCode("");
    setCategoryFilter("전체");
    setProfitRateFilter("전체");
    setNewItemFilter("전체");
    setDetailManagerFilter("전체");
    setDetailChannelFilter("전체");
  }, [month, date]);

  const currentStart =
    analysisStart <= analysisEnd ? analysisStart : analysisEnd;
  const currentEnd = analysisStart <= analysisEnd ? analysisEnd : analysisStart;
  const prevStart = sameDayPrevMonth(currentStart);
  const prevEnd = sameDayPrevMonth(currentEnd);
  const normalizedSearch = search.trim().toLowerCase();
  const storeByCode = useMemo(
    () => new Map(stores.map((s) => [s.code, s])),
    [stores],
  );
  const itemMasterByCode = useMemo(
    () => new Map(itemMasters.map((item) => [item.itemCode, item])),
    [itemMasters],
  );
  const firstSaleMonthByItem = useMemo(() => {
    const map = new Map<string, string>();
    sales.forEach((row) => {
      const key = row.itemCode || row.itemName || "미지정";
      const saleMonth = row.saleDate?.slice(0, 7) || row.refMonth;
      if (!saleMonth) return;
      const current = map.get(key);
      if (!current || saleMonth < current) map.set(key, saleMonth);
    });
    return map;
  }, [sales]);

  const itemRows = useMemo(() => {
    const map = new Map<
      string,
      {
        itemCode: string;
        itemName: string;
        specification: string;
        category: string;
        current: ItemMetric;
        prevMonth: ItemMetric;
        currentSalePricePoints: ItemSalePricePoint[];
        prevMonthSalePricePoints: ItemSalePricePoint[];
        storeCodes: Set<string>;
        isNewItem: boolean;
      }
    >();

    const ensure = (row: SalesRecord) => {
      const key = row.itemCode || row.itemName || "미지정";
      if (!map.has(key)) {
        const itemMaster = itemMasterByCode.get(row.itemCode);
        const resolvedItemName = itemMaster?.itemName || row.itemName || "미지정";
        const resolvedSpecification =
          itemMaster?.specification?.trim() ||
          itemSpecificationFromName(row.itemName || resolvedItemName) ||
          "-";
        map.set(key, {
          itemCode: row.itemCode || "-",
          itemName: resolvedItemName,
          specification: resolvedSpecification,
          category: itemMaster?.category || "미지정",
          current: emptyItemMetric(),
          prevMonth: emptyItemMetric(),
          currentSalePricePoints: [],
          prevMonthSalePricePoints: [],
          storeCodes: new Set<string>(),
          isNewItem:
            itemMasterByCode.get(row.itemCode)?.source === "sales" &&
            itemMasterByCode.get(row.itemCode)?.firstSeenMonth === month,
        });
      }
      return map.get(key)!;
    };

    sales.forEach((row) => {
      const store = storeByCode.get(row.storeCode);
      const haystack = [
        row.itemCode,
        row.itemName,
        itemMasterByCode.get(row.itemCode)?.specification,
        itemSpecificationFromName(row.itemName),
        row.storeCode,
        row.storeName,
        store?.name,
        store?.manager,
        store?.channel,
      ]
        .join(" ")
        .toLowerCase();
      if (normalizedSearch && !haystack.includes(normalizedSearch)) return;

      const item = ensure(row);
      if (inRange(row.saleDate, currentStart, currentEnd)) {
        addItemMetric(item.current, row);
        if (Number(row.saleUnitPrice || 0) > 0) {
          item.currentSalePricePoints.push({
            saleDate: row.saleDate,
            saleUnitPrice: Number(row.saleUnitPrice || 0),
          });
        }
        item.storeCodes.add(row.storeCode);
      }
      if (inRange(row.saleDate, prevStart, prevEnd)) {
        addItemMetric(item.prevMonth, row);
        if (Number(row.saleUnitPrice || 0) > 0) {
          item.prevMonthSalePricePoints.push({
            saleDate: row.saleDate,
            saleUnitPrice: Number(row.saleUnitPrice || 0),
          });
        }
        item.storeCodes.add(row.storeCode);
      }
    });

    return Array.from(map.values())
      .filter(
        (r) =>
          r.current.sales ||
          r.current.cost ||
          r.current.profit ||
          r.prevMonth.sales ||
          r.prevMonth.cost ||
          r.prevMonth.profit,
      )
      .map((r) => {
        const prevMonthUnitCost = r.prevMonth.qty
          ? r.prevMonth.cost / r.prevMonth.qty
          : 0;
        const currentUnitCost = r.current.qty
          ? r.current.cost / r.current.qty
          : 0;
        const prevMonthProfitRate = itemMarginRate(r.prevMonth);
        const currentProfitRate = itemMarginRate(r.current);
        const prevMonthSaleUnitPrice = itemSalePriceTimeline(
          r.prevMonthSalePricePoints,
        );
        const currentSaleUnitPrice = itemSalePriceTimeline(
          r.currentSalePricePoints,
        );
        return {
          ...r,
          prevMonthUnitCost,
          currentUnitCost,
          prevMonthProfitRate,
          currentProfitRate,
          prevMonthSaleUnitPrice,
          currentSaleUnitPrice,
          salesChange: itemMetricRate(r.current.sales, r.prevMonth.sales),
          profitRateChange: currentProfitRate - prevMonthProfitRate,
        };
      })
      .filter((r) => categoryFilter === "전체" || r.category === categoryFilter)
      .filter((r) => newItemFilter === "전체" || r.isNewItem)
      .filter((r) => {
        if (profitRateFilter === "전체") return true;
        if (profitRateFilter === "30% 미만") return r.currentProfitRate < 30;
        if (profitRateFilter === "30~40%")
          return r.currentProfitRate >= 30 && r.currentProfitRate < 40;
        if (profitRateFilter === "40% 이상") return r.currentProfitRate >= 40;
        if (profitRateFilter === "하락") return r.profitRateChange < 0;
        if (profitRateFilter === "상승") return r.profitRateChange > 0;
        return true;
      })
      .sort((a, b) => b.current.sales - a.current.sales);
  }, [
    sales,
    storeByCode,
    normalizedSearch,
    currentStart,
    currentEnd,
    prevStart,
    prevEnd,
    categoryFilter,
    profitRateFilter,
    newItemFilter,
    itemMasterByCode,
    firstSaleMonthByItem,
    month,
  ]);

  const categoryOptions = useMemo(() => {
    const categories = new Set<string>();
    itemMasters.forEach((item) => {
      if (item.category) categories.add(item.category);
    });
    sales.forEach((row) =>
      categories.add(
        itemMasterByCode.get(row.itemCode)?.category || "미지정",
      ),
    );
    return [
      "전체",
      ...Array.from(categories).sort((a, b) =>
        a.localeCompare(b, "ko-KR"),
      ),
    ];
  }, [sales, itemMasters, itemMasterByCode]);

  const subtotal = useMemo(() => {
    const prevMonth = itemRows.reduce(
      (acc, row) => ({
        qty: acc.qty + row.prevMonth.qty,
        sales: acc.sales + row.prevMonth.sales,
        cost: acc.cost + row.prevMonth.cost,
        profit: acc.profit + row.prevMonth.profit,
        profitRateWeighted:
          acc.profitRateWeighted + row.prevMonth.profitRateWeighted,
        profitRateSales: acc.profitRateSales + row.prevMonth.profitRateSales,
      }),
      emptyItemMetric(),
    );
    const current = itemRows.reduce(
      (acc, row) => ({
        qty: acc.qty + row.current.qty,
        sales: acc.sales + row.current.sales,
        cost: acc.cost + row.current.cost,
        profit: acc.profit + row.current.profit,
        profitRateWeighted:
          acc.profitRateWeighted + row.current.profitRateWeighted,
        profitRateSales: acc.profitRateSales + row.current.profitRateSales,
      }),
      emptyItemMetric(),
    );
    const prevRate = itemMarginRate(prevMonth);
    const currentRate = itemMarginRate(current);
    return {
      prevMonth,
      current,
      prevMonthUnitCost: prevMonth.qty ? prevMonth.cost / prevMonth.qty : 0,
      currentUnitCost: current.qty ? current.cost / current.qty : 0,
      prevRate,
      currentRate,
      salesChange: itemMetricRate(current.sales, prevMonth.sales),
      rateChange: currentRate - prevRate,
      storeCount: new Set(itemRows.flatMap((row) => Array.from(row.storeCodes))).size,
    };
  }, [itemRows]);

  const newItemSummary = useMemo(() => {
    const newRows = itemRows.filter((row) => row.isNewItem);
    const salesAmount = newRows.reduce((total, row) => total + row.current.sales, 0);
    const profitAmount = newRows.reduce((total, row) => total + row.current.profit, 0);
    return {
      count: newRows.length,
      salesAmount,
      profitAmount,
      profitRate: salesAmount ? (profitAmount / salesAmount) * 100 : 0,
    };
  }, [itemRows]);

  const selectedItem = itemRows.find((r) => r.itemCode === selectedItemCode);

  const storeRows = useMemo(() => {
    if (!selectedItemCode) return [];
    const map = new Map<
      string,
      {
        storeCode: string;
        storeName: string;
        manager: string;
        channel: string;
        currentSalePricePoints: ItemSalePricePoint[];
        prevMonthSalePricePoints: ItemSalePricePoint[];
        currentCostPricePoints: ItemCostPricePoint[];
        current: ItemMetric;
        prevMonth: ItemMetric;
      }
    >();
    const ensure = (row: SalesRecord) => {
      const store = storeByCode.get(row.storeCode);
      const key = row.storeCode || row.storeName || "미지정";
      if (!map.has(key)) {
        map.set(key, {
          storeCode: row.storeCode || "-",
          storeName: row.storeName || store?.name || "미지정",
          manager: store?.manager || row.manager || "미지정",
          channel: store?.channel || row.channel || "미지정",
          currentSalePricePoints: [],
          prevMonthSalePricePoints: [],
          currentCostPricePoints: [],
          current: emptyItemMetric(),
          prevMonth: emptyItemMetric(),
        });
      }
      return map.get(key)!;
    };

    sales
      .filter((row) => (row.itemCode || row.itemName || "미지정") === selectedItemCode)
      .forEach((row) => {
        const storeRow = ensure(row);
        if (inRange(row.saleDate, currentStart, currentEnd)) {
          addItemMetric(storeRow.current, row);
          if (Number(row.saleUnitPrice || 0) > 0) {
            storeRow.currentSalePricePoints.push({
              saleDate: row.saleDate,
              saleUnitPrice: Number(row.saleUnitPrice || 0),
            });
          }
          if (Number(row.costUnitPrice || 0) > 0) {
            storeRow.currentCostPricePoints.push({
              saleDate: row.saleDate,
              costUnitPrice: Number(row.costUnitPrice || 0),
            });
          }
        }
        if (inRange(row.saleDate, prevStart, prevEnd)) {
          addItemMetric(storeRow.prevMonth, row);
          if (Number(row.saleUnitPrice || 0) > 0) {
            storeRow.prevMonthSalePricePoints.push({
              saleDate: row.saleDate,
              saleUnitPrice: Number(row.saleUnitPrice || 0),
            });
          }
        }
      });

    return Array.from(map.values())
      .filter(
        (r) =>
          r.current.sales ||
          r.current.cost ||
          r.current.profit ||
          r.prevMonth.sales ||
          r.prevMonth.cost ||
          r.prevMonth.profit,
      )
      .map((r) => ({
        ...r,
        prevMonthSaleUnitPrice: itemSalePriceTimeline(
          r.prevMonthSalePricePoints,
        ),
        currentSaleUnitPrice: itemSalePriceTimeline(
          r.currentSalePricePoints,
        ),
        currentCostUnitPrice: itemCostPriceTimeline(
          r.currentCostPricePoints,
        ),
      }))
      .sort((a, b) => b.current.sales - a.current.sales);
  }, [sales, selectedItemCode, storeByCode, currentStart, currentEnd, prevStart, prevEnd]);

  useEffect(() => {
    setDetailManagerFilter("전체");
    setDetailChannelFilter("전체");
  }, [selectedItemCode]);

  const detailManagerOptions = useMemo(
    () => Array.from(new Set(storeRows.map((row) => row.manager || "미지정"))).sort((a, b) => a.localeCompare(b, "ko-KR")),
    [storeRows],
  );
  const detailChannelOptions = useMemo(
    () => Array.from(new Set(storeRows.map((row) => row.channel || "미지정"))).sort((a, b) => a.localeCompare(b, "ko-KR")),
    [storeRows],
  );
  const visibleStoreRows = useMemo(
    () => storeRows.filter((row) =>
      (detailManagerFilter === "전체" || (row.manager || "미지정") === detailManagerFilter) &&
      (detailChannelFilter === "전체" || (row.channel || "미지정") === detailChannelFilter),
    ),
    [storeRows, detailManagerFilter, detailChannelFilter],
  );

  function applySearch() {
    setSearch(searchDraft.trim());
    setSelectedItemCode("");
  }

  return (
    <div className="flex min-h-0 flex-1 flex-col space-y-3">
      <div className="flex gap-2 border-b border-slate-200 pb-2">
        {(["품목 손익 분석", "카테고리별 발주 분석"] as const).map(tab=><button type="button" key={tab} onClick={()=>setAnalysisTab(tab)} className={`rounded-lg px-4 py-2 text-xs font-extrabold ${analysisTab===tab?"bg-blue-600 text-white":"border border-slate-300 bg-white text-slate-600"}`}>{tab}</button>)}
      </div>
      <div className={analysisTab === "카테고리별 발주 분석" ? "block" : "hidden"}><CategoryOrderCoverage stores={stores} sales={sales} itemMasters={itemMasters} month={month} /></div>
      <div className={analysisTab === "품목 손익 분석" ? "contents" : "hidden"}>
      <div className="bg-white py-1">
        <div className="flex flex-wrap items-end justify-end gap-3">
          <div>
            <div className="text-base font-bold text-black">품목분석</div>
            <div className="mt-1 text-xs text-black">
              당월 {currentStart} ~ {currentEnd} / 전월 {prevStart} ~ {prevEnd}
            </div>
          </div>
          <div className="flex flex-wrap items-center gap-2 text-xs text-black">
            <input
              value={searchDraft}
              onChange={(e) => {
                const next = e.target.value;
                setSearchDraft(next);
                if (!next.trim()) setSearch("");
              }}
              onKeyDown={(e) => {
                if (e.key === "Enter") applySearch();
              }}
              placeholder="품목/거래처/담당자 검색 후 Enter"
              className="h-8 w-[260px] rounded-lg border border-slate-300 bg-white px-3 text-xs text-black outline-none focus:border-blue-500"
            />
            <button
              type="button"
              onClick={applySearch}
              className="h-8 rounded-lg bg-slate-800 px-3 text-xs font-semibold text-white hover:bg-slate-700"
            >
              검색
            </button>
            <label className="flex items-center gap-1 text-black">
              시작일
              <input
                type="date"
                value={analysisStart}
                onChange={(e) => setAnalysisStart(e.target.value)}
                className="h-8 rounded-lg border border-slate-300 px-2 text-xs text-black outline-none focus:border-blue-500"
              />
            </label>
            <label className="flex items-center gap-1 text-black">
              종료일
              <input
                type="date"
                value={analysisEnd}
                onChange={(e) => setAnalysisEnd(e.target.value)}
                className="h-8 rounded-lg border border-slate-300 px-2 text-xs text-black outline-none focus:border-blue-500"
              />
            </label>
          </div>
        </div>
      </div>

      {!selectedItemCode && (
        <div className="overflow-hidden rounded-2xl border border-slate-300 bg-white shadow-sm">
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-300 px-4 py-3">
            <div className="text-sm font-bold text-black">품목별 손익 요약</div>
            <div className="flex flex-wrap items-center gap-3 text-xs font-semibold text-black">
              <span>필터 결과 {itemRows.length.toLocaleString("ko-KR")}개 품목</span>
              <span className="rounded-lg border border-amber-300 bg-amber-50 px-2.5 py-1 text-amber-900">
                당월 신규 {newItemSummary.count.toLocaleString("ko-KR")}개 · 매출 {won(newItemSummary.salesAmount)} · 이익 {won(newItemSummary.profitAmount)} · 이익률 {pct(newItemSummary.profitRate)}
              </span>
            </div>
          </div>
          <div className="overflow-x-hidden isolate">
            <div className="item-profit-scroll">
              <table className="item-profit-table text-center text-black whitespace-nowrap">
                <colgroup>
                  <col data-col-index="0" style={{ width: "82px" }} />
                  <col data-col-index="1" style={{ width: "272px" }} />
                  <col data-col-index="2" style={{ width: "99px" }} />
                  <col data-col-index="3" style={{ width: "66px" }} />
                  <col data-col-index="4" style={{ width: "107px" }} />
                  <col data-col-index="5" style={{ width: "99px" }} />
                  <col data-col-index="6" style={{ width: "107px" }} />
                  <col data-col-index="7" style={{ width: "74px" }} />
                  <col data-col-index="8" style={{ width: "115px" }} />
                  <col data-col-index="9" style={{ width: "107px" }} />
                  <col data-col-index="10" style={{ width: "99px" }} />
                  <col data-col-index="11" style={{ width: "107px" }} />
                  <col data-col-index="12" style={{ width: "82px" }} />
                  <col data-col-index="13" style={{ width: "82px" }} />
                  <col data-col-index="14" style={{ width: "74px" }} />
                  <col data-col-index="15" style={{ width: "82px" }} />
                  <col data-col-index="16" style={{ width: "124px" }} />
                </colgroup>
                <thead>
                  <tr className="bg-slate-100">
                    <th rowSpan={2} data-col-index="0" className="bg-white px-2 py-2 font-bold text-black">품목코드</th>
                    <th rowSpan={2} data-col-index="1" className="bg-white px-3 py-2 font-bold text-black">품목명</th>
                    <th rowSpan={2} data-col-index="2" className="bg-white px-2 py-2 font-bold text-black">규격</th>
                    <th rowSpan={2} data-col-index="3" className="bg-white px-1 py-2 text-[11px] font-bold text-black">
                      <div className="flex w-full flex-col items-center gap-1">
                        <span>카테고리</span>
                        <select
                          value={categoryFilter}
                          onChange={(e) => {
                            setCategoryFilter(e.target.value);
                            setSelectedItemCode("");
                          }}
                          className="w-full rounded border border-slate-300 bg-white px-1 text-[11px] font-semibold text-black"
                        >
                          {categoryOptions.map((category) => (
                            <option key={category} value={category}>{category}</option>
                          ))}
                        </select>
                      </div>
                    </th>
                    <th rowSpan={2} data-col-index="4" className="bg-amber-50 px-1 py-2 font-bold text-amber-900">
                      <div className="flex w-full flex-col items-center gap-1">
                        <span>신규여부</span>
                        <select
                          value={newItemFilter}
                          onChange={(e) => {
                            setNewItemFilter(e.target.value as "전체" | "당월 신규");
                            setSelectedItemCode("");
                          }}
                          className="w-full rounded border border-amber-300 bg-white px-1 font-semibold text-black"
                        >
                          <option value="전체">전체</option>
                          <option value="당월 신규">당월 신규</option>
                        </select>
                      </div>
                    </th>
                    <th colSpan={4} className="bg-[#F3FAFD] px-3 py-1 text-[15px] font-extrabold text-black">전월</th>
                    <th colSpan={4} className="bg-[#FFF7FA] px-3 py-1 text-[15px] font-extrabold text-black">당월</th>
                    <th rowSpan={2} data-col-index="13" className="bg-[#F6FBFF] px-1 py-2 font-bold text-black">매출변동</th>
                    <th rowSpan={2} data-col-index="14" className="bg-[#FFF9F3] px-1 py-2 font-bold text-black">이익률변동</th>
                    <th rowSpan={2} data-col-index="15" className="bg-white px-1 py-2 font-bold text-black">사용 거래처 수</th>
                    <th rowSpan={2} data-col-index="16" className="bg-white px-2 py-2 font-bold text-black">상세</th>
                  </tr>
                  <tr>
                    <th data-col-index="5" className="bg-[#F3FAFD] px-2 py-2 font-bold text-black">매출</th>
                    <th data-col-index="6" className="bg-[#F3FAFD] px-2 py-2 font-bold text-black">매입단가</th>
                    <th data-col-index="7" className="bg-[#F3FAFD] px-2 py-2 text-[14px] font-bold text-black">이익금액</th>
                    <th data-col-index="8" className="bg-[#F3FAFD] px-1 py-2 font-bold text-black">이익률</th>
                    <th data-col-index="9" className="bg-[#FFF7FA] px-2 py-2 font-bold text-black">매출</th>
                    <th data-col-index="10" className="bg-[#FFF7FA] px-2 py-2 font-bold text-black">매입단가</th>
                    <th data-col-index="11" className="bg-[#FFF7FA] px-2 py-2 text-[14px] font-bold text-black">이익금액</th>
                    <th data-col-index="12" className="bg-[#FFF7FA] px-1 py-1 font-bold text-black">
                      <div className="flex w-full flex-col items-center gap-1">
                        <span>이익률</span>
                        <select
                          value={profitRateFilter}
                          onChange={(e) => {
                            setProfitRateFilter(e.target.value);
                            setSelectedItemCode("");
                          }}
                          className="w-full rounded border border-slate-300 bg-white px-1 font-semibold text-black"
                        >
                          {["전체", "30% 미만", "30~40%", "40% 이상", "상승", "하락"].map((value) => (
                            <option key={value} value={value}>{value}</option>
                          ))}
                        </select>
                      </div>
                    </th>
                  </tr>
                  <tr className="item-profit-subtotal font-extrabold text-black">
                    <th colSpan={5} className="subtotal-label font-extrabold">SUBTOTAL</th>
                    <th className="subtotal-number sales-value-cell font-extrabold">{won(subtotal.prevMonth.sales)}</th>
                    <th className="subtotal-number">{won(subtotal.prevMonthUnitCost)}</th>
                    <th className="subtotal-number">{won(subtotal.prevMonth.profit)}</th>
                    <th className="subtotal-number">{pct(subtotal.prevRate)}</th>
                    <th className="subtotal-number sales-value-cell font-extrabold">{won(subtotal.current.sales)}</th>
                    <th className="subtotal-number">{won(subtotal.currentUnitCost)}</th>
                    <th className="subtotal-number">{won(subtotal.current.profit)}</th>
                    <th className="subtotal-number">{pct(subtotal.currentRate)}</th>
                    <th className={`subtotal-number ${subtotal.salesChange > 0 ? "text-emerald-700" : subtotal.salesChange < 0 ? "text-red-600" : "text-black"}`}>
                      {itemSignedPct(subtotal.salesChange)}
                    </th>
                    <th className={`subtotal-number ${subtotal.rateChange > 0 ? "text-emerald-700" : subtotal.rateChange < 0 ? "text-red-600" : "text-black"}`}>
                      {itemSignedPct(subtotal.rateChange)}
                    </th>
                    <th className="text-center">{subtotal.storeCount.toLocaleString("ko-KR")}</th>
                    <th />
                  </tr>
                </thead>
                <tbody>
                  {itemRows.map((r,index) => (
                    <tr key={`${r.itemCode}-${r.itemName}`} className={r.isNewItem ? "bg-amber-50 hover:bg-amber-100" : (index%2===1?"bg-slate-50 hover:bg-blue-50":"bg-white hover:bg-blue-50")}>
                      <td className="p-2">{r.itemCode}</td>
                      <td
                        className="item-name-cell px-1.5 py-2 text-left text-[10px] font-semibold leading-tight tracking-[-0.03em]"
                        title={r.itemName}
                      >
                        <div className="item-name-two-line">{r.itemName}</div>
                      </td>
                      <td
                        className="px-1.5 py-2 text-center text-[10px] font-semibold"
                        title={r.specification}
                      >
                        {r.specification}
                      </td>
                      <td className="item-profit-category-cell font-semibold">{r.category}</td>
                      <td className="p-2 text-center">
                        {r.isNewItem ? (
                          <span className="inline-flex h-5 min-w-5 items-center justify-center rounded bg-amber-100 px-1 text-[10px] font-extrabold text-amber-800 ring-1 ring-amber-300">Y</span>
                        ) : "-"}
                      </td>
                      <td className="item-profit-number-cell sales-value-cell p-2 font-bold">{won(r.prevMonth.sales)}</td>
                      <td className="item-profit-number-cell p-2">{won(r.prevMonthUnitCost)}</td>
                      <td className="item-profit-number-cell p-2">{won(r.prevMonth.profit)}</td>
                      <td className="item-profit-number-cell p-2 font-bold">{pct(r.prevMonthProfitRate)}</td>
                      <td className="item-profit-number-cell sales-value-cell p-2 font-extrabold">{won(r.current.sales)}</td>
                      <td className="item-profit-number-cell p-2">{won(r.currentUnitCost)}</td>
                      <td className="item-profit-number-cell p-2 font-bold">{won(r.current.profit)}</td>
                      <td className={`item-profit-number-cell p-2 font-extrabold ${profitAlertClass("itemAnalysis", r.currentProfitRate)}`}>{profitAlertPrefix("itemAnalysis", r.currentProfitRate)}{pct(r.currentProfitRate)}</td>
                      <td className={`item-profit-number-cell p-2 font-extrabold ${r.salesChange > 0 ? "text-emerald-700" : r.salesChange < 0 ? "text-red-600" : "text-black"}`}>
                        {itemSignedPct(r.salesChange)}
                      </td>
                      <td className={`item-profit-number-cell p-2 font-extrabold ${r.profitRateChange > 0 ? "text-emerald-700" : r.profitRateChange < 0 ? "text-red-600" : "text-black"}`}>
                        {itemSignedPct(r.profitRateChange)}
                      </td>
                      <td className="p-2 text-center font-extrabold">{r.storeCodes.size.toLocaleString("ko-KR")}</td>
                      <td className="p-2">
                        <button
                          onClick={() => setSelectedItemCode(r.itemCode)}
                          className="rounded-lg border border-slate-300 bg-white px-3 py-1 text-xs font-semibold text-black hover:border-blue-300 hover:bg-blue-50"
                        >
                          거래처 보기
                        </button>
                      </td>
                    </tr>
                  ))}
                  {!itemRows.length && (
                    <tr>
                      <td colSpan={17} className="p-8 text-center text-black">
                        표시할 품목이 없습니다.
                      </td>
                    </tr>
                  )}
                  {!!itemRows.length && (
                    <tr aria-hidden="true">
                      <td colSpan={17} className="h-20 border-0 bg-white p-0" />
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {selectedItemCode && selectedItem && (
        <div className="overflow-hidden rounded-2xl border border-slate-300 bg-white shadow-sm">
          <div className="flex items-center justify-between border-b border-slate-300 px-4 py-3">
            <div>
              <div className="text-sm font-bold text-black">
                {selectedItem.itemName} 거래처별 손익 현황
              </div>
              <div className="mt-1 text-xs text-black">
                품목코드 {selectedItem.itemCode} / 선택 기간 기준 거래처별 매출·이익입니다.
                <span className="ml-2 font-semibold text-blue-700">필터 결과 {visibleStoreRows.length.toLocaleString("ko-KR")}개 거래처</span>
              </div>
            </div>
            <button
              onClick={() => setSelectedItemCode("")}
              className="rounded-lg bg-slate-100 px-3 py-1 text-xs font-semibold text-black hover:bg-slate-200"
            >
              ← 품목 목록
            </button>
          </div>
          <div className="max-h-[68vh] overflow-auto isolate">
            <table className="w-full min-w-[1780px] border-separate border-spacing-0 text-center text-[12px] text-black whitespace-nowrap">
              <thead>
                <tr>
                  <PopupTh>거래처코드</PopupTh>
                  <PopupTh>거래처명</PopupTh>
                  <PopupTh>
                    <div className="flex min-w-[110px] flex-col items-center gap-1">
                      <span>담당자</span>
                      <select
                        value={detailManagerFilter}
                        onChange={(e) => setDetailManagerFilter(e.target.value)}
                        className="w-full rounded border border-slate-300 bg-white px-1 py-0.5 text-[11px] font-semibold text-black"
                      >
                        <option value="전체">전체</option>
                        {detailManagerOptions.map((manager) => (
                          <option key={manager} value={manager}>{manager}</option>
                        ))}
                      </select>
                    </div>
                  </PopupTh>
                  <PopupTh>
                    <div className="flex min-w-[110px] flex-col items-center gap-1">
                      <span>채널</span>
                      <select
                        value={detailChannelFilter}
                        onChange={(e) => setDetailChannelFilter(e.target.value)}
                        className="w-full rounded border border-slate-300 bg-white px-1 py-0.5 text-[11px] font-semibold text-black"
                      >
                        <option value="전체">전체</option>
                        {detailChannelOptions.map((channel) => (
                          <option key={channel} value={channel}>{channel}</option>
                        ))}
                      </select>
                    </div>
                  </PopupTh>
                  <PopupTh right>전월 판매단가</PopupTh>
                  <PopupTh right>전월매출</PopupTh>
                  <PopupTh right>전월이익금액</PopupTh>
                  <PopupTh right>전월이익률</PopupTh>
                  <PopupTh right>당월 판매단가</PopupTh>
                  <PopupTh right>당월매출</PopupTh>
                  <PopupTh right>당월 매입가</PopupTh>
                  <PopupTh right>당월이익금액</PopupTh>
                  <PopupTh right>당월이익률</PopupTh>
                  <PopupTh right>매출변동</PopupTh>
                  <PopupTh right>이익률변동</PopupTh>
                </tr>
              </thead>
              <tbody>
                {visibleStoreRows.map((r,index) => {
                  const prevRate = itemMarginRate(r.prevMonth);
                  const currentRate = itemMarginRate(r.current);
                  const salesChange = itemMetricRate(r.current.sales, r.prevMonth.sales);
                  const change = currentRate - prevRate;
                  return (
                    <tr key={r.storeCode} className={`${index%2===1?"bg-slate-50":"bg-white"} hover:bg-blue-50`}>
                      <td className="border border-slate-300 p-2">{r.storeCode}</td>
                      <td className="border border-slate-300 p-2 text-left font-semibold">{r.storeName}</td>
                      <td className="border border-slate-300 p-2">{r.manager}</td>
                      <td className="border border-slate-300 p-2">{r.channel}</td>
                      <td
                        className="border border-slate-300 p-2 text-right font-semibold text-blue-700"
                        title={r.prevMonthSaleUnitPrice.title}
                      >
                        {r.prevMonthSaleUnitPrice.label}
                      </td>
                      <td className="border border-slate-300 p-2 text-right text-[14px] font-bold">{won(r.prevMonth.sales)}</td>
                      <td className="border border-slate-300 p-2 text-right">{won(r.prevMonth.profit)}</td>
                      <td className="border border-slate-300 p-2 text-right">{pct(prevRate)}</td>
                      <td
                        className="border border-slate-300 p-2 text-right font-semibold text-blue-700"
                        title={r.currentSaleUnitPrice.title}
                      >
                        {r.currentSaleUnitPrice.label}
                      </td>
                      <td className="border border-slate-300 p-2 text-right text-[14px] font-extrabold">{won(r.current.sales)}</td>
                      <td
                        className="border border-slate-300 p-2 text-right font-semibold text-amber-700"
                        title={r.currentCostUnitPrice.title}
                      >
                        {r.currentCostUnitPrice.label}
                      </td>
                      <td className="border border-slate-300 p-2 text-right font-bold">{won(r.current.profit)}</td>
                      <td className="border border-slate-300 p-2 text-right font-extrabold">{pct(currentRate)}</td>
                      <td className={`border border-slate-300 p-2 text-right font-extrabold ${salesChange > 0 ? "text-emerald-700" : salesChange < 0 ? "text-red-600" : "text-black"}`}>
                        {itemSignedPct(salesChange)}
                      </td>
                      <td className={`border border-slate-300 p-2 text-right font-extrabold ${change > 0 ? "text-emerald-700" : change < 0 ? "text-red-600" : "text-black"}`}>
                        {itemSignedPct(change)}
                      </td>
                    </tr>
                  );
                })}
                {!visibleStoreRows.length && (
                  <tr>
                    <td colSpan={15} className="border border-slate-300 p-8 text-center text-black">
                      표시할 거래처가 없습니다.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>
      )}
      </div>
    </div>
  );
}

function ItemCompareCard({
  title,
  current,
  prev,
  prevYear,
  money,
}: {
  title: string;
  current: number;
  prev: number;
  prevYear: number;
  money?: boolean;
}) {
  return (
    <div className="rounded-2xl border border-slate-300 bg-white p-4 text-sm shadow-sm">
      <div className="font-bold text-slate-800">{title}</div>
      <div className="mt-3 space-y-2 text-xs">
        <div className="flex justify-between">
          <span>현재</span>
          <b className="text-blue-700">{money ? won(current) : won(current)}</b>
        </div>
        <div className="flex justify-between">
          <span>전월</span>
          <b>{money ? won(prev) : won(prev)}</b>
        </div>
        <div className="flex justify-between">
          <span>전월 차이</span>
          <b
            className={
              itemMetricDiff(current, prev) >= 0
                ? "text-emerald-600"
                : "text-red-600"
            }
          >
            {itemSignedNumber(itemMetricDiff(current, prev), money)}
          </b>
        </div>
        <div className="flex justify-between">
          <span>전월 증감</span>
          <b
            className={
              itemMetricDiff(current, prev) >= 0
                ? "text-emerald-600"
                : "text-red-600"
            }
          >
            {itemSignedPct(itemMetricRate(current, prev))}
          </b>
        </div>
        <div className="flex justify-between">
          <span>전년</span>
          <b>{money ? won(prevYear) : won(prevYear)}</b>
        </div>
        <div className="flex justify-between">
          <span>전년 차이</span>
          <b
            className={
              itemMetricDiff(current, prevYear) >= 0
                ? "text-emerald-600"
                : "text-red-600"
            }
          >
            {itemSignedNumber(itemMetricDiff(current, prevYear), money)}
          </b>
        </div>
        <div className="flex justify-between">
          <span>전년 증감</span>
          <b
            className={
              itemMetricDiff(current, prevYear) >= 0
                ? "text-emerald-600"
                : "text-red-600"
            }
          >
            {itemSignedPct(itemMetricRate(current, prevYear))}
          </b>
        </div>
      </div>
    </div>
  );
}


// Compact clickable name, with history stored on the existing store master.
function StoreNameHistoryLink({ name, store }: { name: string; store?: Store }) {
  const [open, setOpen] = useState(false);
  if (!store) return <>{name}</>;
  const entries = (store.history || []).filter((entry) => entry.content.startsWith("거래처명 변경:"));
  return <>
    <button type="button" className="font-inherit text-inherit hover:underline" title="거래처명 변경 이력" onClick={() => setOpen(true)}>{name}</button>
    {open && typeof document !== "undefined" && createPortal(
      <div
        className="fixed inset-0 z-[9999] flex items-center justify-center bg-black/40 p-4"
        style={{ position: "fixed", inset: 0, zIndex: 2147483647, display: "flex", alignItems: "center", justifyContent: "center", padding: 16, backgroundColor: "rgba(0, 0, 0, 0.40)" }}
        onClick={() => setOpen(false)}
      >
        <div
          role="dialog"
          aria-modal="true"
          aria-label="거래처명 변경 이력"
          className="max-h-[85vh] w-full max-w-lg overflow-y-auto rounded-xl bg-white p-5 text-left shadow-2xl"
          style={{ position: "relative", display: "block", flex: "0 1 512px", width: "100%", maxWidth: 512, maxHeight: "85vh", overflowY: "auto", boxSizing: "border-box", padding: 20, borderRadius: 12, backgroundColor: "#ffffff", color: "#0f172a", textAlign: "left", boxShadow: "0 24px 60px rgba(0,0,0,0.28)", opacity: 1, visibility: "visible" }}
          onClick={(event) => event.stopPropagation()}
        >
          <div className="flex items-center justify-between"><strong className="text-base text-slate-900">거래처명 변경 이력</strong><button type="button" onClick={() => setOpen(false)} className="text-slate-500">닫기 ×</button></div>
          <p className="mt-2 text-xs text-slate-500">거래처코드: {store.code} · 현재명: {store.name}</p>
          {entries.length ? <div className="mt-3 space-y-2">{entries.map((entry) => <div key={entry.id} className="rounded-lg border border-slate-200 p-3 text-xs text-slate-700"><div className="text-slate-400">{entry.createdAt.slice(0, 10)}</div>{entry.content}</div>)}</div>
            : <p className="mt-4 text-xs text-slate-500">아직 기록된 이름 변경 이력이 없습니다. 이전에 발생한 변경은 자동 복원되지 않습니다.</p>}
        </div>
      </div>,
      document.body,
    )}
  </>;
}

function SalesStatus({
  stores,
  sales,
  targets,
  ests,
  month,
  date,
  timeGone,
  codeMappings,
  totalStoreMasterCodes,
  managerConfigs,
  compact = false,
  defaultView = "거래처별",
}: {
  stores: Store[];
  sales: SalesRecord[];
  targets: TargetRecord[];
  ests: EstRecord[];
  month: string;
  date: string;
  timeGone: ReturnType<typeof getTimeGone>;
  codeMappings: StoreCodeMapping[];
  totalStoreMasterCodes: string[];
  managerConfigs: ManagerConfig[];
  compact?: boolean;
  defaultView?: SalesView;
}) {
  const estNotes=useMonthlyEstNotes(month);
  const [viewNote,setViewNote]=useState<EstMonthlyNote|null>(null);
  const [view, setView] = useState<SalesView>(defaultView);
  const [search, setSearch] = useState("");
  const [searchDraft, setSearchDraft] = useState("");
  const [drill, setDrill] = useState<{
    title: string;
    rows: SalesRecord[];
  } | null>(null);
  const [brandProgressPopup, setBrandProgressPopup] = useState<{
    title: string;
    brand: string;
    rate: number;
    sales: number;
    est: number;
    stores: { name: string; sales: number; est: number }[];
  } | null>(null);
  const [sortConfig, setSortConfig] = useState<{
    key: SalesStatusSortKey;
    direction: SortDirection;
  }>({ key: "currentSales", direction: "desc" });
  const [orderDateFilter, setOrderDateFilter] = useState<
    "all" | "check7" | "check14"
  >("all");
  const [hideEndedStores, setHideEndedStores] = useState(false);
  const [showPastOnlyEndedStores, setShowPastOnlyEndedStores] = useState(false);
  const [channelTypeFilter, setChannelTypeFilter] = useState<"all" | "store" | "nonStore">("all");
  const [newStoreFilter, setNewStoreFilter] = useState<"all" | "new">("all");
  const [managerColumnFilter, setManagerColumnFilter] = useState("all");
  const [priorYearStoreHistory, setPriorYearStoreHistory] = useState<PriorYearStoreHistoryRow[] | null>(null);
  const [priorYearHistoryError, setPriorYearHistoryError] = useState(false);
  const [selectedManagers, setSelectedManagers] = useState<string[]>([]);

  useEffect(() => {
    let cancelled = false;
    setPriorYearStoreHistory(null);
    setPriorYearHistoryError(false);
    loadPriorYearStoreHistory(month)
      .then((rows) => {
        if (!cancelled) setPriorYearStoreHistory(rows);
      })
      .catch((error) => {
        console.warn("금년 과거 매출 이력 조회 실패", error);
        if (!cancelled) setPriorYearHistoryError(true);
      });
    return () => {
      cancelled = true;
    };
  }, [month]);

  const normalizedSearch = search.trim().toLowerCase();
  const stMap = storeMap(stores);
  // 사업자번호의 표준 하이픈(000-00-00000)만 제거합니다.
  // 지점별 구분 코드(예: 4678601074-1)는 다른 거래처이므로 병합하지 않습니다.
  const canonicalBusinessCode = (value: unknown) => {
    const code = norm(value);
    return /^\d{3}-\d{2}-\d{5}$/.test(code) ? code.replace(/-/g, "") : code;
  };
  const masterByBusinessCode = useMemo(() => {
    const byCode = new Map<string, Store>();
    const ambiguous = new Set<string>();
    stores.forEach((store) => {
      const key = canonicalBusinessCode(store.code);
      if (!key) return;
      const existing = byCode.get(key);
      if (existing && existing.code !== store.code) ambiguous.add(key);
      else if (!existing) byCode.set(key, store);
    });
    ambiguous.forEach((key) => byCode.delete(key));
    return byCode;
  }, [stores]);
  const findMasterStore = (code: unknown): Store | undefined => {
    const exact = stMap.get(norm(code));
    if (exact) return exact;
    return masterByBusinessCode.get(canonicalBusinessCode(code));
  };
  // 상위 linkedEsts에서 확정 이관을 반영한 EST를 실제 마스터 코드로 조회합니다.
  // 거래처별 금액과 브랜드 진척률이 동일한 연결 결과를 사용하도록 한 번만 해석합니다.
  const resolvedMonthEsts = useMemo(() => {
    const findEstStore = createEstStoreResolver(stores);
    return ests.filter((record) => record.month === month).map((record) => {
      const master = findEstStore(record);
      const resolved = resolveStoreInfo(
        master?.code || norm(record.storeCode),
        master?.name || record.storeName,
        master || {},
        stores,
      );
      return { record, resolved };
    });
  }, [ests, month, stores]);
  // 월초관리 > 총 거래처 리스트에서 실제로 보이는 사업자번호 목록을
  // 매출현황의 최종 표시 기준으로 사용합니다.
  const totalStoreMasterCodeSet = useMemo(
    () => new Set((totalStoreMasterCodes || []).map((code) => canonicalBusinessCode(code)).filter(Boolean)),
    [totalStoreMasterCodes],
  );
  // 거래처 리스트에서 "매출 이관"을 완료한 기존 코드는 매출현황에서 완전히 숨깁니다.
  // 이관 이력은 codeMappings에 "매출 이관 완료" 메모로 저장됩니다.
  const migratedOldCodes = useMemo(
    () => new Set(
      codeMappings
        .filter((mapping) => isConfirmedStoreCodeMigration(mapping))
        .map((mapping) => norm(mapping.oldCode))
        .filter(Boolean),
    ),
    [codeMappings],
  );

  // 이전 거래처코드 -> 현재 거래처코드 매핑이 존재하면 기존 코드는
  // 월초관리 총 거래처 리스트와 동일하게 "과거 코드"로 취급합니다.
  // 매출 이관 완료 메모가 없는 전년동월 비교용 매핑도 마스터 행으로 다시 나타나지 않게 합니다.
  const supersededStoreCodes = useMemo(
    () => new Set(
      codeMappings
        .filter((mapping) => {
          const oldCode = norm(mapping.oldCode);
          const currentCode = norm(mapping.currentCode);
          return Boolean(oldCode && currentCode && oldCode !== currentCode);
        })
        .map((mapping) => norm(mapping.oldCode)),
    ),
    [codeMappings],
  );

  const toggleSelectedManager = (manager: string) => {
    setSelectedManagers((prev) =>
      prev.includes(manager)
        ? prev.filter((item) => item !== manager)
        : [...prev, manager],
    );
  };

  const currentCanonicalStores = useMemo(() => {
    const map = new Map<string, ReturnType<typeof resolveStoreInfo>>();
    sales
      .filter(
        (r) =>
          r.period === "current" &&
          inRange(r.saleDate, monthStart(month), monthEnd(month)),
      )
      .forEach((r) => {
        if (!map.has(r.storeCode)) {
          map.set(
            r.storeCode,
            resolveStoreInfo(
              r.storeCode,
              r.storeName,
              {
                channel: r.channel,
                manager: r.manager,
                storeType: r.storeType,
                brand: r.brand,
              },
              stores,
            ),
          );
        }
      });
    return Array.from(map.values());
  }, [sales, month, stores]);

  const currentByCode = useMemo(
    () => new Map(currentCanonicalStores.map((s) => [norm(s.code), s])),
    [currentCanonicalStores],
  );
  const currentByName = useMemo(() => {
    const map = new Map<string, ReturnType<typeof resolveStoreInfo>>();
    currentCanonicalStores.forEach((s) => {
      const key = normalizeStoreNameKey(s.name);
      if (key && !map.has(key)) map.set(key, s);
    });
    return map;
  }, [currentCanonicalStores]);

  const manualMappingByOldCode = useMemo(() => {
    const map = new Map<string, StoreCodeMapping[]>();
    codeMappings.forEach((mapping) => {
      const key = norm(mapping.oldCode);
      if (!key) return;
      const list = map.get(key);
      if (list) list.push(mapping);
      else map.set(key, [mapping]);
    });
    return map;
  }, [codeMappings]);

  const findManualMapping = (code: string, name: string) => {
    const codeKey = norm(code);
    const nameKey = normalizeStoreNameKey(name);
    const candidates = manualMappingByOldCode.get(codeKey) || [];
    return candidates.find((m) => {
      const mappedOldNameKey = normalizeStoreNameKey(m.oldName);
      return !mappedOldNameKey || mappedOldNameKey === nameKey;
    });
  };

  const uploadedStoreInfo = (r: SalesRecord) => {
    const mappedStore = stMap.get(r.storeCode);
    const uploadedChannel = norm(r.channel);
    const uploadedStoreType = norm(r.storeType);
    const uploadedManager = normalizeManagerCode(r.manager);
    return {
      code: r.storeCode || mappedStore?.code || "미지정",
      // 매출현황도 일별이익현황의 거래처명/담당자/채널(매장구분)을 최우선으로 사용합니다.
      name: norm(r.storeName) || mappedStore?.name || r.storeCode || "미지정",
      channel: uploadedChannel || uploadedStoreType || mappedStore?.channel || "미지정",
      manager: normalizeManagerCode(mappedStore?.manager) || uploadedManager || "미지정",
      storeType: uploadedStoreType || uploadedChannel || mappedStore?.storeType || "비매장",
      brand: displayBrand(mappedStore?.brand || r.brand),
      status: mappedStore?.status || ("거래중" as const),
      originalCode: r.storeCode,
      originalName: r.storeName,
    };
  };

  const resolveRecordUncached = (r: SalesRecord) => {
    if (r.period === "prevYear" || r.period === "prevMonth") {
      const manual = findManualMapping(r.storeCode, r.storeName);
      if (manual?.currentCode) {
        const mapped = resolveStoreInfo(
          manual.currentCode,
          manual.currentName || r.storeName,
          {
            channel: r.channel,
            manager: r.manager,
            storeType: r.storeType,
            brand: r.brand,
          },
          stores,
        );
        return {
          ...mapped,
          originalCode: r.storeCode,
          originalName: r.storeName,
        };
      }

      const canonicalMaster = findMasterStore(r.storeCode);
      if (canonicalMaster) {
        return {
          ...resolveStoreInfo(canonicalMaster.code, canonicalMaster.name, canonicalMaster, stores),
          name: canonicalMaster.name,
          manager: canonicalMaster.manager,
          storeType: canonicalMaster.storeType,
          channel: canonicalMaster.channel,
          brand: displayBrand(canonicalMaster.brand),
          status: canonicalMaster.status,
          originalCode: r.storeCode,
          originalName: r.storeName,
        };
      }
      const byCode = currentByCode.get(norm(r.storeCode));
      const byName = currentByName.get(normalizeStoreNameKey(r.storeName));
      const autoTarget = byCode || byName;
      if (autoTarget) {
        return {
          ...autoTarget,
          originalCode: r.storeCode,
          originalName: r.storeName,
        };
      }

      return uploadedStoreInfo(r);
    }

    // 현재 매출 원본에 남은 과거 코드도 금액을 버리지 않고 확정 이관 코드로 표시합니다.
    const manual = findManualMapping(r.storeCode, r.storeName);
    if (manual?.currentCode && stMap.has(norm(manual.currentCode))) {
      const currentMaster = stMap.get(norm(manual.currentCode))!;
      return {
        ...resolveStoreInfo(currentMaster.code, currentMaster.name, currentMaster, stores),
        originalCode: r.storeCode,
        originalName: r.storeName,
      };
    }
    const master = findMasterStore(r.storeCode);
    if (master) {
      return {
        ...resolveStoreInfo(master.code, master.name, master, stores),
        name: master.name,
        manager: master.manager,
        storeType: master.storeType,
        channel: master.channel,
        brand: displayBrand(master.brand),
        status: master.status,
        originalCode: r.storeCode,
        originalName: r.storeName,
      };
    }
    const resolved = resolveStoreInfo(
      r.storeCode,
      r.storeName,
      {
        channel: r.channel,
        manager: r.manager,
        storeType: r.storeType,
        brand: r.brand,
      },
      stores,
    );
    return { ...resolved, name: norm(r.storeName) };
  };


  const resolvedRecordCache = useMemo(() => {
    const cache = new Map<SalesRecord, ReturnType<typeof resolveRecordUncached>>();
    sales.forEach((record) => {
      const resolved = resolveRecordUncached(record);
      const master = findMasterStore(resolved.code);
      cache.set(record, {
        ...resolved,
        manager: currentMasterManager(master, managerConfigs),
      });
    });
    return cache;
  }, [sales, stores, codeMappings, currentByCode, currentByName, manualMappingByOldCode, managerConfigs]);

  const resolveRecord = (r: SalesRecord) => {
    const cached = resolvedRecordCache.get(r);
    if (cached) return cached;
    const resolved = resolveRecordUncached(r);
    return {
      ...resolved,
      manager: currentMasterManager(findMasterStore(resolved.code), managerConfigs),
    };
  };

  const filterByStoreSearch = (s: SalesRecord) => {
    if (!normalizedSearch) return true;

    const resolved = resolveRecord(s);

    // 거래처별 화면에서는 검색어가 거래처코드/거래처명에 걸린 행만 보여줍니다.
    // 브랜드, 담당자, 채널까지 검색에 포함하면 검색어와 직접 관련 없는 거래처 행까지 살아남을 수 있습니다.
    if (view === "거래처별") {
      return (
        s.storeName.toLowerCase().includes(normalizedSearch) ||
        s.storeCode.toLowerCase().includes(normalizedSearch) ||
        resolved.name.toLowerCase().includes(normalizedSearch) ||
        resolved.code.toLowerCase().includes(normalizedSearch)
      );
    }

    return (
      s.storeName.toLowerCase().includes(normalizedSearch) ||
      s.storeCode.toLowerCase().includes(normalizedSearch) ||
      s.brand.toLowerCase().includes(normalizedSearch) ||
      String(s.manager || "")
        .toLowerCase()
        .includes(normalizedSearch) ||
      s.channel.toLowerCase().includes(normalizedSearch) ||
      resolved.name.toLowerCase().includes(normalizedSearch) ||
      resolved.code.toLowerCase().includes(normalizedSearch) ||
      resolved.brand.toLowerCase().includes(normalizedSearch) ||
      String(resolved.manager || "")
        .toLowerCase()
        .includes(normalizedSearch) ||
      resolved.channel.toLowerCase().includes(normalizedSearch)
    );
  };

  const shouldIncludeRecord = (s: SalesRecord) => {
    // 매출현황 합계는 대시보드와 동일하게 업로드된 매출 원본 전체를 기준으로 합니다.
    // 마스터에 없거나 과거 코드라는 이유로 매출행을 삭제하면 대시보드 합계와 달라집니다.
    // 원본 행은 그대로 포함하고, 거래처 표시만 아래 resolveRecord로 마스터에 연결합니다.
    return !hideEndedStores || resolveRecord(s).status !== "거래종료";
  };

  const current = sales.filter(
    (s) =>
      s.period === "current" &&
      inRange(s.saleDate, monthStart(month), date) &&
      filterByStoreSearch(s) &&
      shouldIncludeRecord(s),
  );
  const currentFullMonthRows = sales.filter(
    (s) =>
      s.period === "current" &&
      inRange(s.saleDate, monthStart(month), monthEnd(month)) &&
      filterByStoreSearch(s) &&
      shouldIncludeRecord(s),
  );
  const prevMonthRows = sales.filter(
    (s) =>
      s.period === "prevMonth" &&
      s.refMonth === month &&
      filterByStoreSearch(s) &&
      shouldIncludeRecord(s),
  );
  const prevYearRows = sales.filter(
    (s) =>
      s.period === "prevYear" &&
      s.refMonth === month &&
      filterByStoreSearch(s) &&
      shouldIncludeRecord(s),
  );

  const isStoreListView = view === "거래처별" || view === "담당자별";
  const showChannelColumn = view === "거래처별" || view === "브랜드별";

  const rowKey = (r: SalesRecord) => {
    const resolved = resolveRecord(r);
    if (isStoreListView) return resolved.code || resolved.name;
    if (view === "브랜드별") return displayBrand(resolved.brand);
    return resolved.channel || "미지정";
  };

  const estStoreInfoByKey = new Map<string, ReturnType<typeof resolveStoreInfo>>();

  const rowLabel = (key: string, records: SalesRecord[]) => {
    if (!isStoreListView) return key || "미지정";
    const canonicalStore = stMap.get(key);
    if (canonicalStore) return canonicalStore.name;
    const uploadedName = records.find((record) => norm(record.storeName))?.storeName;
    if (uploadedName) return norm(uploadedName);
    const first = records[0];
    if (first) return resolveRecord(first).name;
    // 선택 월에 매출이 없어도 거래처 마스터에 남아 있는 거래처는 거래처별 현황에 표시합니다.
    const mapped = stMap.get(key) || estStoreInfoByKey.get(key);
    return mapped?.name || key || "미지정";
  };

  const storeKey = (store: Store) => {
    const resolved = resolveStoreInfo(store.code, store.name, store, stores);
    if (isStoreListView) return resolved.code || resolved.name;
    if (view === "브랜드별") return displayBrand(resolved.brand);
    return resolved.channel || "미지정";
  };

  const currentMap = groupByKey(current, rowKey);
  const currentFullMonthMap = groupByKey(currentFullMonthRows, rowKey);
  const prevMonthMap = groupByKey(prevMonthRows, rowKey);
  const prevYearMap = groupByKey(prevYearRows, rowKey);

  const estRowKey = (resolved: ReturnType<typeof resolveStoreInfo>) =>
    isStoreListView
      ? resolved.code || resolved.name || "미지정"
      : view === "브랜드별"
        ? displayBrand(resolved.brand)
        : resolved.channel || "미지정";
  const visibleEsts = resolvedMonthEsts.filter(({ record, resolved }) => {
    if (hideEndedStores && resolved.status === "거래종료") return false;
    if (!normalizedSearch) return true;
    const searchValues = [record.storeName, record.storeCode, resolved.name, resolved.code];
    if (view !== "거래처별") {
      searchValues.push(resolved.brand, resolved.manager, resolved.channel);
    }
    return searchValues.some((value) => norm(value).toLowerCase().includes(normalizedSearch));
  });
  const estMap = new Map<string, number>();
  visibleEsts.forEach(({ record, resolved }) => {
    const key = estRowKey(resolved);
    estMap.set(key, (estMap.get(key) || 0) + Number(record.amount || 0));
    if (isStoreListView) estStoreInfoByKey.set(key, resolved);
  });

  const baseKeySet = new Set([
    ...currentMap.keys(),
    ...currentFullMonthMap.keys(),
    ...prevMonthMap.keys(),
    ...prevYearMap.keys(),
    // 매출이 아직 없거나 비교용 코드 매핑이 있어도 입력된 EST는 표시합니다.
    ...estMap.keys(),
  ]);
  if (isStoreListView) {
    stores
      .filter((store) => !migratedOldCodes.has(norm(store.code)) && !supersededStoreCodes.has(norm(store.code)))
      .filter((store) => totalStoreMasterCodeSet.size === 0 || totalStoreMasterCodeSet.has(canonicalBusinessCode(store.code)))
      .filter((store) => !hideEndedStores || store.status === "거래중")
      .filter((store) => {
        if (!normalizedSearch) return true;
        return (
          norm(store.code).toLowerCase().includes(normalizedSearch) ||
          norm(store.name).toLowerCase().includes(normalizedSearch)
        );
      })
      // 담당자 선택은 아래 displayRows/summaryRows 단계에서 적용합니다.
      // 여기서 미리 master rows를 줄이면 담당자 필터를 바꿀 때 core 집계까지 다시 만들어야 합니다.
      .forEach((store) => baseKeySet.add(storeKey(store)));
  }
  const keys = Array.from(baseKeySet).sort();

  const lastOrderDateByKey = useMemo(() => {
    const map = new Map<string, string>();
    sales
      .filter(
        (r) =>
          r.period === "current" &&
          r.saleDate <= date &&
          shouldIncludeRecord(r),
      )
      .forEach((r) => {
        const key = rowKey(r);
        const prev = map.get(key);
        if (!prev || r.saleDate > prev) map.set(key, r.saleDate);
      });
    return map;
  }, [sales, date, view, stores, codeMappings]);

  const priorYearStoreKeys = useMemo(() => {
    if (!priorYearStoreHistory) return null;
    const keys = new Set<string>();
    priorYearStoreHistory.forEach((row) => {
      const manual = findManualMapping(row.store_code, row.store_name);
      const mappedCode = manual?.currentCode || row.store_code;
      const mappedName = manual?.currentName || row.store_name;
      const resolved = resolveStoreInfo(mappedCode, mappedName, {}, stores);
      const codeKey = norm(resolved.code || mappedCode);
      const nameKey = normalizeStoreNameKey(resolved.name || mappedName);
      if (codeKey) keys.add(`code:${codeKey}`);
      if (nameKey) keys.add(`name:${nameKey}`);
    });
    return keys;
  }, [priorYearStoreHistory, stores, codeMappings]);

  const isFirstSaleInSelectedMonth = (record: SalesRecord) => {
    if (!priorYearStoreKeys) return false;
    if (
      record.period !== "current" ||
      !record.saleDate ||
      record.saleDate > date ||
      record.saleDate.slice(0, 7) !== month
    ) return false;
    const resolved = resolveRecord(record);
    const codeKey = norm(resolved.code || record.storeCode);
    const nameKey = normalizeStoreNameKey(resolved.name || record.storeName);
    return !(
      (codeKey && priorYearStoreKeys.has(`code:${codeKey}`)) ||
      (nameKey && priorYearStoreKeys.has(`name:${nameKey}`))
    );
  };

  const getDrillRows = (key: string, period: DrillPeriod) => {
    if (period === "prevYear") return prevYearMap.get(key) || [];
    if (period === "prevMonth") return prevMonthMap.get(key) || [];
    if (period === "current") return currentMap.get(key) || [];
    return currentFullMonthMap.get(key) || [];
  };

  const getTotalDrillRows = (period: DrillPeriod) => {
    if (period === "prevYear") return prevYearRows;
    if (period === "prevMonth") return prevMonthRows;
    if (period === "current") return current;
    return currentFullMonthRows;
  };

  const fullBrandProgressMap = new Map<string, {
    sales: number;
    est: number;
    stores: Map<string, { name: string; sales: number; est: number }>;
  }>();
  const ensureFullBrand = (brand: string) => {
    const existing = fullBrandProgressMap.get(brand);
    if (existing) return existing;
    const created = { sales: 0, est: 0, stores: new Map<string, { name: string; sales: number; est: number }>() };
    fullBrandProgressMap.set(brand, created);
    return created;
  };
  sales
    .filter((record) => record.period === "current" && inRange(record.saleDate, monthStart(month), date))
    .forEach((record) => {
      const resolved = resolveRecord(record);
      const brand = displayBrand(resolved.brand) || "미지정";
      const group = ensureFullBrand(brand);
      const storeId = resolved.code || record.storeCode || resolved.name || record.storeName || "미지정";
      const store = group.stores.get(storeId) || { name: resolved.name || record.storeName || storeId, sales: 0, est: 0 };
      const amount = Number(record.salesAmount || 0);
      group.sales += amount;
      store.sales += amount;
      group.stores.set(storeId, store);
    });
  resolvedMonthEsts.forEach(({ record, resolved }) => {
      const brand = displayBrand(resolved.brand) || "미지정";
      const group = ensureFullBrand(brand);
      const storeId = resolved.code || record.storeCode || resolved.name || record.storeName || "미지정";
      const store = group.stores.get(storeId) || { name: resolved.name || record.storeName || storeId, sales: 0, est: 0 };
      const amount = Number(record.amount || 0);
      group.est += amount;
      store.est += amount;
      group.stores.set(storeId, store);
    });

  const rows = keys
    .map((key) => {
      const currentRecords = currentMap.get(key) || [];
      const fullMonthRecords = currentFullMonthMap.get(key) || [];
      const prevMonthRecords = prevMonthMap.get(key) || [];
      const prevYearRecords = prevYearMap.get(key) || [];
      const allRecords = [
        ...currentRecords,
        ...fullMonthRecords,
        ...prevMonthRecords,
        ...prevYearRecords,
      ];
      const currentSales = sum(currentRecords, "salesAmount");
      const fullMonthSales = sum(fullMonthRecords, "salesAmount");
      const prevMonthSales = sum(prevMonthRecords, "salesAmount");
      const prevYearSales = sum(prevYearRecords, "salesAmount");
      const profitAmount = sum(currentRecords, "profitAmount");
      // 매출현황 이익률은 당일까지 이익금액 / 당일까지 매출 기준으로 통일합니다.
      const rawProfitRate = currentSales ? (profitAmount / currentSales) * 100 : 0;
      const profitRate = currentSales < 0 && profitAmount < 0 ? -Math.abs(rawProfitRate) : rawProfitRate;
      const prevMonthRate = prevMonthSales
        ? ((currentSales - prevMonthSales) / prevMonthSales) * 100
        : 0;
      const prevYearRate = prevYearSales
        ? ((currentSales - prevYearSales) / prevYearSales) * 100
        : 0;
      // 엑셀 원본 기준: 당일까지 매출 / (비교기간 매출 × Time Gone) × 100
      const timeGoneRatio = timeGone.timeGoneRate / 100;
      const prevYearTimeGoneGap =
        prevYearSales && timeGoneRatio
          ? (currentSales / (prevYearSales * timeGoneRatio)) * 100
          : 0;
      const prevMonthTimeGoneGap =
        prevMonthSales && timeGoneRatio
          ? (currentSales / (prevMonthSales * timeGoneRatio)) * 100
          : 0;
      const est = estMap.get(key) || 0;
      const estRate = est ? (currentSales / est) * 100 : 0;
      const brandProgressMap = new Map<string, {
        sales: number;
        est: number;
        stores: Map<string, { name: string; sales: number; est: number }>;
      }>();
      const ensureBrandProgress = (brand: string) => {
        const existing = brandProgressMap.get(brand);
        if (existing) return existing;
        const created = { sales: 0, est: 0, stores: new Map<string, { name: string; sales: number; est: number }>() };
        brandProgressMap.set(brand, created);
        return created;
      };
      const addBrandStore = (
        brand: string,
        storeCode: string,
        storeName: string,
        salesAmount: number,
        estAmount: number,
      ) => {
        const progress = ensureBrandProgress(brand);
        const storeKey = storeCode || storeName || "미지정";
        const existing = progress.stores.get(storeKey) || {
          name: storeName || storeCode || "미지정",
          sales: 0,
          est: 0,
        };
        existing.sales += salesAmount;
        existing.est += estAmount;
        progress.stores.set(storeKey, existing);
      };
      currentRecords.forEach((record) => {
        const resolved = resolveRecord(record);
        const brand = displayBrand(resolved.brand) || "미지정";
        const value = ensureBrandProgress(brand);
        value.sales += Number(record.salesAmount || 0);
        addBrandStore(
          brand,
          resolved.code || record.storeCode,
          resolved.name || record.storeName,
          Number(record.salesAmount || 0),
          0,
        );
      });
      visibleEsts.forEach(({ record, resolved }) => {
          const recordKey = estRowKey(resolved);
          if (recordKey !== key) return;
          const brand = displayBrand(resolved.brand) || "미지정";
          const value = ensureBrandProgress(brand);
          value.est += Number(record.amount || 0);
          addBrandStore(
            brand,
            resolved.code || record.storeCode,
            resolved.name || record.storeName,
            0,
            Number(record.amount || 0),
          );
        });
      let brandProgress = Array.from(brandProgressMap.entries())
        .map(([brand, value]) => ({
          brand,
          sales: value.sales,
          est: value.est,
          stores: Array.from(value.stores.values())
            .filter((store) => store.sales || store.est)
            .sort((a, b) => b.est - a.est || b.sales - a.sales || a.name.localeCompare(b.name, "ko-KR")),
          rate: value.est ? (value.sales / value.est) * 100 : 0,
        }))
        .filter((item) => item.sales || item.est)
        .sort((a, b) => b.est - a.est || b.sales - a.sales || a.brand.localeCompare(b.brand, "ko-KR"));
      if (isStoreListView) {
        const rowStore = stMap.get(key) || estStoreInfoByKey.get(key) || allRecords.map(resolveRecord).find((store) => (store.code || store.name) === key);
        const rowBrand = displayBrand(rowStore?.brand) || "미지정";
        const fullBrand = fullBrandProgressMap.get(rowBrand);
        brandProgress = fullBrand && (fullBrand.sales || fullBrand.est)
          ? [{
              brand: rowBrand,
              sales: fullBrand.sales,
              est: fullBrand.est,
              stores: Array.from(fullBrand.stores.values())
                .filter((store) => store.sales || store.est)
                .sort((a, b) => b.est - a.est || b.sales - a.sales || a.name.localeCompare(b.name, "ko-KR")),
              rate: fullBrand.est ? (fullBrand.sales / fullBrand.est) * 100 : 0,
            }]
          : [];
      }
      const brandProgressSales = brandProgress.reduce((total, item) => total + item.sales, 0);
      const brandProgressEst = brandProgress.reduce((total, item) => total + item.est, 0);
      const brandProgressRate = brandProgressEst ? (brandProgressSales / brandProgressEst) * 100 : 0;
      const firstRecord = allRecords[0];
      const rowMaster = stMap.get(key) || estStoreInfoByKey.get(key);
      const storeStatus = firstRecord
        ? resolveRecord(firstRecord).status
        : rowMaster?.status;
      const isEndedStore = isStoreListView && storeStatus === "거래종료";
      const resolvedStores = allRecords.map(resolveRecord);
      const uniqueStoreCount = new Set(resolvedStores.map((store) => store.code || store.name).filter(Boolean)).size;
      const channelValues = Array.from(new Set(resolvedStores.map((store) => store.storeType === "매장" ? "매장" : "비매장")));
      const mappedStoreType = rowMaster?.storeType;
      const channel = channelValues.length === 1
        ? channelValues[0]
        : channelValues.length > 1
          ? "혼합"
          : firstRecord
            ? (resolveRecord(firstRecord).storeType === "매장" ? "매장" : "비매장")
            : mappedStoreType === "매장"
              ? "매장"
              : mappedStoreType
                ? "비매장"
                : "-";
      const baseLabel = rowLabel(key, allRecords);
      const isNewStore = allRecords.some(isFirstSaleInSelectedMonth);
      return {
        key,
        label: view === "브랜드별" ? `${baseLabel} (${uniqueStoreCount})` : baseLabel,
        channel,
        isNewStore,
        prevYearSales,
        prevMonthSales,
        currentSales,
        fullMonthSales,
        prevMonthRate,
        prevYearRate,
        prevYearTimeGoneGap,
        prevMonthTimeGoneGap,
        timeGone: timeGone.timeGoneRate,
        timeGoneGap: estRate - timeGone.timeGoneRate,
        est,
        estRate,
        brandProgress,
        brandProgressRate,
        profitAmount,
        profitRate,
        isEndedStore,
        manager: isStoreListView
          ? currentMasterManager(findMasterStore(key), managerConfigs)
          : normalizeManagerCode(firstRecord ? resolveRecord(firstRecord).manager : rowMaster?.manager) || "미지정",
        lastOrderDate: isStoreListView
          ? lastOrderDateByKey.get(key) || "-"
          : "-",
        daysSinceLastOrder: isStoreListView
          ? daysBetween(lastOrderDateByKey.get(key) || "-", date)
          : 0,
      };
    })
    .filter((row) => view !== "거래처별" || Boolean(norm(row.label)))
    .filter((row) => {
      if (!isStoreListView) return true;
      if (orderDateFilter === "check7") return row.daysSinceLastOrder >= 7;
      if (orderDateFilter === "check14") return row.daysSinceLastOrder >= 14;
      return true;
    });

  // 월초관리 stores에 남아 있는 과거 담당자/코드의 마스터 행은
  // 실제 매출 행과 거래처명이 같아도 key가 달라 0원 중복 행으로 나타날 수 있습니다.
  // 매출/이익/EST/비교기간 자료가 전혀 없는 행에 한해서만,
  // 동일한 거래처명이 실거래 행으로 이미 존재하면 목록에서 제외합니다.
  // 매출 원본, 코드 매핑, 실제 금액이 있는 행은 절대 병합/삭제하지 않습니다.
  const rowsWithoutEmptyDuplicates = useMemo(() => {
    const hasAnyActivity = (row: (typeof rows)[number]) =>
      row.currentSales !== 0 || row.fullMonthSales !== 0 ||
      row.prevMonthSales !== 0 || row.prevYearSales !== 0 ||
      row.est !== 0 || row.profitAmount !== 0 ||
      (row.lastOrderDate !== "-" && Boolean(row.lastOrderDate));
    const activeNames = new Set(
      rows.filter(hasAnyActivity).map((row) => normalizeStoreNameKey(row.label)).filter(Boolean),
    );
    return rows.filter((row) => {
      if (!isStoreListView || hasAnyActivity(row)) return true;
      const nameKey = normalizeStoreNameKey(row.label);
      return !nameKey || !activeNames.has(nameKey);
    });
  }, [rows, isStoreListView]);

  const selectedManagerSet = useMemo(() => new Set(selectedManagers), [selectedManagers]);

  const commonFilteredRows = useMemo(() => {
    return rowsWithoutEmptyDuplicates.filter((row) => {
      if (hideEndedStores && isStoreListView && row.isEndedStore) return false;
      if (channelTypeFilter === "store" && row.channel !== "매장") return false;
      if (channelTypeFilter === "nonStore" && row.channel !== "비매장") return false;
      if (newStoreFilter === "new" && !row.isNewStore) return false;
      if (view === "거래처별" && managerColumnFilter !== "all" &&
          (normalizeManagerCode(row.manager) || "미지정") !== managerColumnFilter) return false;
      if (view === "담당자별" && selectedManagerSet.size > 0 &&
          !selectedManagerSet.has(normalizeManagerCode(row.manager) || "미지정")) return false;
      return true;
    });
  }, [rowsWithoutEmptyDuplicates, hideEndedStores, isStoreListView, channelTypeFilter, newStoreFilter, managerColumnFilter, view, selectedManagerSet]);

  const displayRows = useMemo(() => {
    if (showPastOnlyEndedStores || !isStoreListView) return commonFilteredRows;
    return commonFilteredRows.filter((row) => !(
      row.isEndedStore &&
      row.prevYearSales !== 0 &&
      row.prevMonthSales === 0 &&
      row.est === 0 &&
      row.currentSales === 0 &&
      row.fullMonthSales === 0
    ));
  }, [commonFilteredRows, showPastOnlyEndedStores, isStoreListView]);

  // 자동 숨김은 표 행 표시만 제어합니다. 상단 금액 블록은 자동 숨김 전 데이터를 사용합니다.
  const summaryRows = commonFilteredRows;

  const configuredManagerOptions = useMemo(() => {
    const ordered = (managerConfigs || [])
      .filter((config) => config.active !== false)
      .slice()
      .sort((a, b) => a.order - b.order)
      .map((config) => normalizeManagerCode(config.name))
      .filter(Boolean);
    return Array.from(new Set(ordered));
  }, [managerConfigs]);

  const managerColumnOptions = useMemo(
    () => ["미지정", ...configuredManagerOptions],
    [configuredManagerOptions],
  );

  const managerFilterOptions = useMemo(() => {
    if (view !== "담당자별") return [];
    return ["미지정", ...configuredManagerOptions];
  }, [view, configuredManagerOptions]);

  const managerStoreRowsByKey = useMemo(() => {
    const managerMap = new Map<
      string,
      Map<
        string,
        {
          code: string;
          name: string;
          brand: string;
          channel: string;
          storeType: string;
          prevYearSales: number;
          prevMonthSales: number;
          currentSales: number;
          fullMonthSales: number;
          profitAmount: number;
        }
      >
    >();

    if (view !== "담당자별")
      return new Map<
        string,
        {
          code: string;
          name: string;
          brand: string;
          channel: string;
          storeType: string;
          prevYearSales: number;
          prevMonthSales: number;
          currentSales: number;
          fullMonthSales: number;
          profitAmount: number;
        }[]
      >();

    const ensure = (
      record: SalesRecord,
      amountKey:
        | "prevYearSales"
        | "prevMonthSales"
        | "currentSales"
        | "fullMonthSales",
      includeProfit = false,
    ) => {
      const resolved = resolveRecord(record);
      const managerKey = resolved.manager || "미지정";
      const storeKeyValue = resolved.code || resolved.name || "미지정";
      if (!managerMap.has(managerKey)) managerMap.set(managerKey, new Map());
      const storeMapForManager = managerMap.get(managerKey)!;
      const prev = storeMapForManager.get(storeKeyValue) || {
        code: resolved.code || record.storeCode || "미지정",
        name: resolved.name || record.storeName || "미지정",
        brand: displayBrand(resolved.brand),
        channel: resolved.channel || "미지정",
        storeType: resolved.storeType || "미지정",
        prevYearSales: 0,
        prevMonthSales: 0,
        currentSales: 0,
        fullMonthSales: 0,
        profitAmount: 0,
      };
      prev[amountKey] += Number(record.salesAmount || 0);
      if (includeProfit) prev.profitAmount += Number(record.profitAmount || 0);
      storeMapForManager.set(storeKeyValue, prev);
    };

    prevYearRows.forEach((record) => ensure(record, "prevYearSales"));
    prevMonthRows.forEach((record) => ensure(record, "prevMonthSales"));
    current.forEach((record) => ensure(record, "currentSales", true));
    currentFullMonthRows.forEach((record) => ensure(record, "fullMonthSales"));

    const result = new Map<
      string,
      {
        code: string;
        name: string;
        brand: string;
        channel: string;
        storeType: string;
        prevYearSales: number;
        prevMonthSales: number;
        currentSales: number;
        fullMonthSales: number;
        profitAmount: number;
      }[]
    >();

    managerMap.forEach((value, key) => {
      result.set(
        key,
        Array.from(value.values()).sort(
          (a, b) =>
            b.currentSales - a.currentSales ||
            a.name.localeCompare(b.name, "ko-KR"),
        ),
      );
    });

    return result;
  }, [
    view,
    prevYearRows,
    prevMonthRows,
    current,
    currentFullMonthRows,
    stores,
    codeMappings,
  ]);

  const sortedRows = useMemo(() => {
    return [...displayRows].sort((a, b) => {
      const aValue = a[sortConfig.key];
      const bValue = b[sortConfig.key];
      let result = 0;
      if (sortConfig.key === "lastOrderDate") {
        const aDate = String(aValue || "-");
        const bDate = String(bValue || "-");
        if (aDate === "-" && bDate === "-") result = 0;
        else if (aDate === "-") return 1;
        else if (bDate === "-") return -1;
        else result = aDate.localeCompare(bDate);
      } else if (typeof aValue === "string" || typeof bValue === "string") {
        result = String(aValue).localeCompare(String(bValue), "ko-KR");
      } else {
        result = Number(aValue || 0) - Number(bValue || 0);
      }
      return sortConfig.direction === "asc" ? result : -result;
    });
  }, [displayRows, sortConfig]);

  const requestSort = (key: SalesStatusSortKey) => {
    setSortConfig((prev) => ({
      key,
      direction: prev.key === key && prev.direction === "desc" ? "asc" : "desc",
    }));
  };

  const openDrill = (
    row: { key: string; label: string },
    period: DrillPeriod,
  ) => {
    const rows = getDrillRows(row.key, period);
    setDrill({ title: `${row.label} · ${drillPeriodLabel(period)}`, rows });
  };

  const openTotalDrill = (period: DrillPeriod) => {
    const rows = getTotalDrillRows(period);
    setDrill({ title: `${view} 전체 · ${drillPeriodLabel(period)}`, rows });
  };

  const filteredCurrentSales = summaryRows.reduce(
    (a, b) => a + b.currentSales,
    0,
  );
  const filteredFullMonthSales = summaryRows.reduce(
    (a, b) => a + b.fullMonthSales,
    0,
  );
  const filteredPrevMonthSales = summaryRows.reduce(
    (a, b) => a + b.prevMonthSales,
    0,
  );
  const filteredPrevYearSales = summaryRows.reduce(
    (a, b) => a + b.prevYearSales,
    0,
  );
  const filteredProfitAmount = summaryRows.reduce(
    (a, b) => a + b.profitAmount,
    0,
  );
  const filteredEst = summaryRows.reduce((a, b) => a + b.est, 0);
  const filteredPrevYearRate = filteredPrevYearSales
    ? ((filteredCurrentSales - filteredPrevYearSales) / filteredPrevYearSales) * 100
    : 0;
  const filteredPrevMonthRate = filteredPrevMonthSales
    ? ((filteredCurrentSales - filteredPrevMonthSales) / filteredPrevMonthSales) * 100
    : 0;
  const filteredPrevYearTimeGoneGap = filteredPrevYearRate - timeGone.timeGoneRate;
  const filteredPrevMonthTimeGoneGap = filteredPrevMonthRate - timeGone.timeGoneRate;
  const filteredEstRate = filteredEst ? (filteredCurrentSales / filteredEst) * 100 : 0;
  const filteredRawProfitRate = filteredCurrentSales
    ? (filteredProfitAmount / filteredCurrentSales) * 100
    : 0;
  const filteredProfitRate = filteredCurrentSales < 0 && filteredProfitAmount < 0
    ? -Math.abs(filteredRawProfitRate)
    : filteredRawProfitRate;

  const buildManagerLastOrderRows = (managers: string[]) => {
    const selected = new Set(managers);
    const currentMonthRows = sales.filter(
      (row) =>
        row.period === "current" &&
        inRange(row.saleDate, monthStart(month), date),
    );
    const currentFullRows = sales.filter(
      (row) =>
        row.period === "current" &&
        inRange(row.saleDate, monthStart(month), monthEnd(month)),
    );
    const currentByStore = groupByKey(
      currentMonthRows,
      (row) => resolveRecord(row).code || resolveRecord(row).name || "미지정",
    );
    const fullByStore = groupByKey(
      currentFullRows,
      (row) => resolveRecord(row).code || resolveRecord(row).name || "미지정",
    );
    const latestByStore = new Map<string, string>();

    sales
      .filter((row) => row.period === "current" && row.saleDate <= date)
      .forEach((row) => {
        const resolved = resolveRecord(row);
        const key = resolved.code || resolved.name || "미지정";
        const prev = latestByStore.get(key);
        if (!prev || row.saleDate > prev) latestByStore.set(key, row.saleDate);
      });

    const storeCandidates = new Map<
      string,
      ReturnType<typeof resolveStoreInfo>
    >();
    stores.forEach((store) => {
      const resolved = resolveStoreInfo(store.code, store.name, store, stores);
      if (selected.has(resolved.manager || "미지정"))
        storeCandidates.set(
          resolved.code || resolved.name || "미지정",
          resolved,
        );
    });
    sales.forEach((row) => {
      const resolved = resolveRecord(row);
      if (selected.has(resolved.manager || "미지정"))
        storeCandidates.set(
          resolved.code || resolved.name || "미지정",
          resolved,
        );
    });

    return Array.from(storeCandidates.values())
      .filter((store) => !hideEndedStores || store.status !== "거래종료")
      .map((store) => {
        const key = store.code || store.name || "미지정";
        const lastOrderDate = latestByStore.get(key) || "-";
        const currentRowsForStore = currentByStore.get(key) || [];
        const fullRowsForStore = fullByStore.get(key) || [];
        return {
          담당자: store.manager || "미지정",
          거래처코드: store.code,
          거래처명: store.name,
          마지막발주일: lastOrderDate,
          경과일:
            lastOrderDate === "-" ? "-" : daysBetween(lastOrderDate, date),
          당월매출: sum(currentRowsForStore, "salesAmount"),
          당월전체매출: sum(fullRowsForStore, "salesAmount"),
        };
      })
      .sort(
        (a, b) =>
          String(a.담당자).localeCompare(String(b.담당자), "ko-KR") ||
          String(a.마지막발주일).localeCompare(String(b.마지막발주일)) ||
          String(a.거래처명).localeCompare(String(b.거래처명), "ko-KR"),
      );
  };

  const downloadManagerLastOrders = (managers: string[]) => {
    if (!managers.length) {
      alert("담당자를 선택해주세요.");
      return;
    }
    const rows = buildManagerLastOrderRows(managers);
    exportExcel(rows, `담당자별_마지막발주일_${managers.join("_")}_${month}`);
  };

  const salesStatusExcelRows = sortedRows.map((r) => ({
    구분: r.label,
    담당자: r.manager || "미지정",
    채널: r.channel,
    신규: r.isNewStore ? "Y" : "",
    마지막발주일: r.lastOrderDate || "-",
    전년동월: r.prevYearSales,
    "전년 Time gone": r.prevYearSales ? pct(r.prevYearTimeGoneGap) : "-",
    전년대비: pct(r.prevYearRate),
    전월: r.prevMonthSales,
    "전월 Time gone": r.prevMonthSales ? pct(r.prevMonthTimeGoneGap) : "-",
    전월대비: pct(r.prevMonthRate),
    "당일까지 매출": r.currentSales,
    "당월 전체 매출": r.fullMonthSales,
    "TIME GONE 대비": pct(r.timeGoneGap),
    EST: r.est,
    "EST 달성률": pct(r.estRate),
    브랜드: r.brandProgress
      .map((item) => item.brand)
      .join(" / "),
    진척률: r.brandProgress
      .map((item) => item.est ? pct(item.rate) : "-")
      .join(" / "),
    이익금액: r.profitAmount,
    이익률: r.currentSales ? pct(r.profitRate) : "-",
  }));

  const salesStatusColSpan = 1 + (view === "거래처별" ? 1 : 0) + (showChannelColumn ? 2 : 0) + (!compact && isStoreListView ? 1 : 0) + 11;
  return (
    <>
      <div className="rounded-2xl border border-gray-300/70 bg-white/80 p-4 shadow-sm backdrop-blur">
        <div className="mb-3 flex flex-col gap-4 lg:flex-row lg:items-stretch lg:justify-between">
          <div className="flex min-w-0 flex-1 flex-col justify-center">
            <h2 className="text-[26px] font-black tracking-tight text-slate-900">매출현황</h2>
            <p className="mt-1 text-xs font-medium text-slate-500">거래처별 매출 현황을 확인할 수 있습니다.</p>
            {priorYearStoreHistory === null && !priorYearHistoryError && (
              <div className="mt-1 text-[11px] font-medium text-slate-500">금년 과거 매출 이력 확인 중...</div>
            )}
            {priorYearHistoryError && (
              <div className="mt-1 text-[11px] font-bold text-red-600">금년 과거 매출 이력을 불러오지 못해 신규 표시를 중지했습니다.</div>
            )}
          </div>
          {!compact && (
            <SalesTargetHeaderKpi
              stores={stores}
              sales={sales}
              targets={targets}
              ests={ests}
              month={month}
              date={date}
            />
          )}
          {compact && (
            <div className="flex flex-wrap items-center gap-2">
              <label className="flex items-center gap-2 rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-semibold text-slate-700 shadow-sm">
                <input
                  type="checkbox"
                  checked={hideEndedStores}
                  onChange={(e) => setHideEndedStores(e.target.checked)}
                  className="h-4 w-4 rounded border-slate-300"
                />
                거래종료 거래처 제외
              </label>
              <label className="flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-2 text-[11px] font-bold text-slate-600 shadow-sm">
                <input type="checkbox" checked={showPastOnlyEndedStores} onChange={(event) => setShowPastOnlyEndedStores(event.target.checked)} className="h-4 w-4 accent-blue-600" />
                과거만 있는 거래종료 포함
              </label>
            </div>
          )}
        </div>

        {!compact && (
          <div className="mb-3 rounded-xl border border-slate-200 bg-slate-50/70 p-3">
            <div className="flex flex-wrap items-center gap-2">
              <select
                value={view}
                onChange={(e) => setView(e.target.value as SalesView)}
                className="h-9 w-[160px] rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold text-slate-700 shadow-sm outline-none focus:border-blue-500 focus:ring-2 focus:ring-blue-100"
              >
                {SALES_VIEWS.map((v) => (
                  <option key={v} value={v}>
                    {v}
                  </option>
                ))}
              </select>

              <input
                value={searchDraft}
                onChange={(e) => {
                  const value = e.target.value;
                  setSearchDraft(value);
                  if (!value.trim()) setSearch("");
                }}
                onKeyDown={(e) => {
                  if (e.key === "Enter") setSearch(searchDraft.trim());
                }}
                placeholder="거래처 검색"
                className="h-9 w-[240px] rounded-lg border border-slate-300 bg-white px-3 text-xs outline-none shadow-sm focus:border-blue-500 focus:ring-2 focus:ring-blue-100"
              />

              {view === "거래처별" && (
                <select
                  value={orderDateFilter}
                  onChange={(e) =>
                    setOrderDateFilter(
                      e.target.value as "all" | "check7" | "check14",
                    )
                  }
                  className="h-9 w-[180px] rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold text-slate-700 shadow-sm outline-none focus:border-blue-500 focus:ring-2 focus:ring-blue-100"
                >
                  <option value="all">마지막 발주일 전체</option>
                  <option value="check7">7일 경과 거래처</option>
                  <option value="check14">14일 경과 거래처</option>
                </select>
              )}

              {view === "담당자별" && (
                <div className="flex max-w-full flex-wrap items-center gap-1 rounded-lg border border-slate-200 bg-white px-2 py-1">
                  <span className="mr-1 text-[12px] font-bold text-slate-600">담당자 선택</span>
                  {managerFilterOptions.map((manager) => (
                    <label
                      key={manager}
                      className="flex items-center gap-1 rounded-md bg-white px-2 py-1 text-[12px] font-semibold text-slate-700 ring-1 ring-slate-200"
                    >
                      <input
                        type="checkbox"
                        checked={selectedManagers.includes(manager)}
                        onChange={() => toggleSelectedManager(manager)}
                        className="h-3.5 w-3.5 rounded border-slate-300"
                      />
                      {manager}
                    </label>
                  ))}
                  {selectedManagers.length > 0 && (
                    <button
                      type="button"
                      onClick={() => setSelectedManagers([])}
                      className="rounded-md border border-slate-300 bg-white px-2 py-1 text-[12px] font-semibold text-slate-600 hover:bg-slate-50"
                    >
                      전체보기
                    </button>
                  )}
                </div>
              )}

              <div className="ml-auto flex flex-wrap items-center justify-end gap-2">
                <label className="flex h-9 items-center gap-2 rounded-lg border border-slate-300 bg-white px-3 text-xs font-semibold text-slate-700 shadow-sm">
                  <input
                    type="checkbox"
                    checked={hideEndedStores}
                    onChange={(e) => setHideEndedStores(e.target.checked)}
                    className="h-4 w-4 rounded border-slate-300"
                  />
                  거래종료 거래처 제외
                </label>
                <label className="flex h-9 items-center gap-2 rounded-lg border border-slate-300 bg-white px-3 text-xs font-semibold text-slate-700 shadow-sm">
                  <input type="checkbox" checked={showPastOnlyEndedStores} onChange={(event) => setShowPastOnlyEndedStores(event.target.checked)} className="h-4 w-4 rounded border-slate-300 accent-blue-600" />
                  과거만 있는 거래종료 포함
                </label>
                {view === "담당자별" && (
                  <button
                    type="button"
                    onClick={() =>
                      downloadManagerLastOrders(
                        selectedManagers.length
                          ? selectedManagers
                          : managerFilterOptions,
                      )
                    }
                    className="h-9 rounded-lg bg-blue-600 px-3 text-xs font-semibold text-white shadow-sm hover:bg-blue-700"
                  >
                    선택 담당자 마지막 발주일 다운로드
                  </button>
                )}
                <button
                  onClick={() =>
                    exportExcel(
                      salesStatusExcelRows,
                      `매출현황_${month}_${search || "전체"}_${view}`,
                    )
                  }
                  className="h-9 rounded-lg bg-emerald-600 px-3 text-xs font-semibold text-white shadow-sm hover:bg-emerald-700"
                >
                  매출현황 엑셀 다운로드
                </button>
              </div>
            </div>
          </div>
        )}

        {!compact && (
          <div className="mb-3 grid grid-cols-2 gap-3 lg:grid-cols-5">
              <FilterAmountCard
                title="전년동월 매출"
                value={filteredPrevYearSales}
                tone="mint"
                onClick={() => openTotalDrill("prevYear")}
              />
              <FilterAmountCard
                title="전월 매출"
                value={filteredPrevMonthSales}
                tone="blue"
                onClick={() => openTotalDrill("prevMonth")}
              />
              <FilterAmountCard
                title="당일까지의 매출"
                value={filteredCurrentSales}
                tone="pink"
                onClick={() => openTotalDrill("current")}
              />
              <FilterAmountCard
                title="당월 발주 총 금액"
                value={filteredFullMonthSales}
                tone="pink"
                onClick={() => openTotalDrill("currentFullMonth")}
              />
              <FilterAmountCard
                title="이익 금액"
                value={filteredProfitAmount}
                tone="orange"
              />
          </div>
        )}

        <div className="sales-status-scroll">
          <table
            className={`sales-status-table w-full ${compact ? "min-w-[1580px]" : "min-w-[1400px]"} table-fixed border-separate border-spacing-0 border border-gray-300 text-[12px] leading-tight`}
          >
            <thead>
              <tr className="bg-white">
                <ThCompactSortable
                  rowSpan={2}
                  w={isStoreListView ? (compact ? "w-[23%]" : "w-[15%]") : "w-[11%]"}
                  sortKey="label"
                  sortConfig={sortConfig}
                  onSort={requestSort}
                >
                  {isStoreListView ? "거래처" : view.replace("별", "")}
                </ThCompactSortable>
                {view === "거래처별" && (
                  <ThCompact rowSpan={2} tone="gray" w="w-[7%]">
                    <div className="flex flex-col items-center gap-1">
                      <span>담당자</span>
                      <select value={managerColumnFilter} onChange={(event) => setManagerColumnFilter(event.target.value)} onClick={(event) => event.stopPropagation()} className="h-7 w-full min-w-[68px] rounded-md border border-slate-300 bg-white px-1 text-[11px] font-bold text-slate-700 outline-none" aria-label="매출현황 담당자 필터">
                        <option value="all">전체</option>
                        {managerColumnOptions.map((manager) => <option key={manager} value={manager}>{manager}</option>)}
                      </select>
                    </div>
                  </ThCompact>
                )}
                {showChannelColumn && (
                  <ThCompact rowSpan={2} tone="gray" w="w-[5%]">
                    <div className="flex flex-col items-center gap-1">
                      <span>채널</span>
                      <select
                        value={channelTypeFilter}
                        onChange={(event) => setChannelTypeFilter(event.target.value as "all" | "store" | "nonStore")}
                        onClick={(event) => event.stopPropagation()}
                        className="h-7 w-full min-w-[62px] rounded-md border border-slate-300 bg-white px-1 text-[11px] font-bold text-slate-700 outline-none"
                        aria-label="매출현황 매장 비매장 필터"
                      >
                        <option value="all">전체</option>
                        <option value="store">매장</option>
                        <option value="nonStore">비매장</option>
                      </select>
                    </div>
                  </ThCompact>
                )}
                {showChannelColumn && (
                  <ThCompact rowSpan={2} tone="gray" w="w-[5%]">
                    <div className="flex flex-col items-center gap-1">
                      <span>신규</span>
                      <select
                        value={newStoreFilter}
                        onChange={(event) => setNewStoreFilter(event.target.value as "all" | "new")}
                        onClick={(event) => event.stopPropagation()}
                        disabled={priorYearStoreHistory === null}
                        className="h-7 w-full min-w-[62px] rounded-md border border-slate-300 bg-white px-1 text-[11px] font-bold text-slate-700 outline-none"
                        aria-label="매출현황 신규 거래처 필터"
                      >
                        <option value="all">전체</option>
                        <option value="new">신규(Y)</option>
                      </select>
                    </div>
                  </ThCompact>
                )}
                {!compact && isStoreListView && (
                  <ThCompactSortable
                    rowSpan={2}
                    tone="gray"
                    w="w-[7%]"
                    sortKey="lastOrderDate"
                    sortConfig={sortConfig}
                    onSort={requestSort}
                  >
                    <span className="inline-block text-center leading-tight">마지막<br />발주일</span>
                  </ThCompactSortable>
                )}
                <ThCompact colSpan={2} tone="mint" className="period-group-start">전년동월</ThCompact>
                <ThCompact colSpan={2} tone="blue" className="period-group-start">전월</ThCompact>
                <ThCompact colSpan={2} tone="pink" className="period-group-start">당월</ThCompact>
                <ThCompact colSpan={3} tone="yellow" className="period-group-start">EST</ThCompact>
                <ThCompact colSpan={2} tone="orange" className="period-group-start">이익</ThCompact>
              </tr>
              <tr>
                <ThCompactSortable right tone="mint" top="top-[31px]" className="period-group-start" w={compact ? "w-[6%]" : ""} sortKey="prevYearSales" sortConfig={sortConfig} onSort={requestSort}>매출</ThCompactSortable>
                <ThCompactSortable right tone="mint" top="top-[31px]" sortKey="prevYearTimeGoneGap" sortConfig={sortConfig} onSort={requestSort}>Time gone</ThCompactSortable>
                <ThCompactSortable right tone="blue" top="top-[31px]" className="period-group-start" w={compact ? "w-[6%]" : ""} sortKey="prevMonthSales" sortConfig={sortConfig} onSort={requestSort}>매출</ThCompactSortable>
                <ThCompactSortable right tone="blue" top="top-[31px]" sortKey="prevMonthTimeGoneGap" sortConfig={sortConfig} onSort={requestSort}>Time gone</ThCompactSortable>
                <ThCompactSortable right tone="pink" top="top-[31px]" className="period-group-start" sortKey="currentSales" sortConfig={sortConfig} onSort={requestSort}>당일까지 매출</ThCompactSortable>
                <ThCompactSortable right tone="pink" top="top-[31px]" sortKey="fullMonthSales" sortConfig={sortConfig} onSort={requestSort}>전체 매출</ThCompactSortable>
                <ThCompactSortable right tone="yellow" top="top-[31px]" className="period-group-start" w={compact ? "w-[5%]" : ""} sortKey="est" sortConfig={sortConfig} onSort={requestSort}>EST</ThCompactSortable>
                <ThCompactSortable right tone="yellow" top="top-[31px]" w={compact ? "w-[6%]" : ""} sortKey="estRate" sortConfig={sortConfig} onSort={requestSort}>EST 달성률</ThCompactSortable>
                <ThCompactSortable right tone="yellow" top="top-[31px]" w="w-[16%]" sortKey="brandProgressRate" sortConfig={sortConfig} onSort={requestSort}>브랜드별 진척률</ThCompactSortable>
                <ThCompactSortable right tone="orange" top="top-[31px]" className="period-group-start" sortKey="profitAmount" sortConfig={sortConfig} onSort={requestSort}>이익금액</ThCompactSortable>
                <ThCompactSortable right tone="orange" top="top-[31px]" w="w-[5%]" sortKey="profitRate" sortConfig={sortConfig} onSort={requestSort}>이익률</ThCompactSortable>
              </tr>
            </thead>
            <tbody>
              {sortedRows.length === 0 ? (
                <tr>
                  <td
                    colSpan={salesStatusColSpan}
                    className="border p-8 text-center text-slate-500"
                  >
                    표시할 데이터가 없습니다.
                  </td>
                </tr>
              ) : (
                sortedRows.map((r, rowIndex) => {
                  const managerStoreRows =
                    view === "담당자별"
                      ? managerStoreRowsByKey.get(r.key) || []
                      : [];
                  return (
                    <Fragment key={r.key}>
                      <tr className={rowIndex % 2 === 1 ? "sales-status-even" : ""}>
                        <TdCompact bold>{view === "거래처별" ? <StoreNameHistoryLink name={r.label} store={stores.find((store) => norm(store.code) === norm(r.key)) || stores.find((store) => norm(store.name) === norm(r.label))} /> : r.label}</TdCompact>
                        {view === "거래처별" && <TdCompact bold>{r.manager || "미지정"}</TdCompact>}
                        {showChannelColumn && <TdCompact bold>{r.channel}</TdCompact>}
                        {showChannelColumn && <TdCompact bold>{r.isNewStore ? "Y" : ""}</TdCompact>}
                        {!compact && isStoreListView && (
                          <TdCompact>
                            <div className="text-center font-semibold text-slate-900 whitespace-nowrap">
                              {r.lastOrderDate}
                            </div>
                            <div
                              className={`mt-0.5 text-center text-[10px] font-semibold whitespace-nowrap ${r.daysSinceLastOrder >= 30 ? "text-red-600" : r.daysSinceLastOrder >= 7 ? "text-amber-600" : "text-slate-400"}`}
                            >
                              {r.lastOrderDate === "-"
                                ? "발주 없음"
                                : `${r.daysSinceLastOrder}일 경과`}
                            </div>
                          </TdCompact>
                        )}
                        <ClickableAmountCell
                          value={r.prevYearSales}
                          onClick={() => openDrill(r, "prevYear")}
                        />
                        <TdCompact right amount>
                          {r.prevYearSales ? pct(r.prevYearTimeGoneGap) : "-"}
                        </TdCompact>
                        <ClickableAmountCell
                          value={r.prevMonthSales}
                          onClick={() => openDrill(r, "prevMonth")}
                        />
                        <TdCompact right amount>
                          {r.prevMonthSales ? pct(r.prevMonthTimeGoneGap) : "-"}
                        </TdCompact>
                        <ClickableAmountCell
                          value={r.currentSales}
                          onClick={() => openDrill(r, "current")}
                        />
                        <ClickableAmountCell
                          value={r.fullMonthSales}
                          onClick={() => openDrill(r, "currentFullMonth")}
                        />
                        <TdCompact right amount>
                          {view === "거래처별" && estNotes.getNote(r.key)?.content?.trim() ? (
                            <button type="button" className="text-blue-700 underline decoration-dotted hover:text-blue-900" onClick={()=>setViewNote(estNotes.getNote(r.key)||null)} title="EST 메모 보기">{won(r.est)}</button>
                          ) : won(r.est)}
                        </TdCompact>
                        <TdCompact right amount>
                          {pct(r.estRate)}
                        </TdCompact>
                        <td className="border border-gray-300 bg-amber-50/40 px-2 py-1.5 text-left align-middle">
                          <div className="max-h-20 min-w-[80px] space-y-0.5 overflow-y-auto pr-1">
                            {r.brandProgress.map((item) => (
                              <div
                                key={`${r.key}-${item.brand}`}
                                className="text-center"
                                title="클릭하여 거래처 상세 보기"
                              >
                                <button
                                  type="button"
                                  onClick={() => setBrandProgressPopup({
                                    title: view === "거래처별" ? `${r.label}의 소속 브랜드` : `${item.brand} 소속 거래처`,
                                    brand: item.brand,
                                    rate: item.rate,
                                    sales: item.sales,
                                    est: item.est,
                                    stores: item.stores,
                                  })}
                                  className="rounded px-1 text-[11px] font-extrabold text-slate-800 underline decoration-dotted underline-offset-2 hover:bg-amber-100 focus:outline-none focus:ring-2 focus:ring-amber-400"
                                >
                                  {item.est ? pct(item.rate) : "-"}
                                </button>
                              </div>
                            ))}
                            {!r.brandProgress.length && <div className="text-center text-slate-400">-</div>}
                          </div>
                        </td>
                        <TdCompact right amount>
                          {won(r.profitAmount)}
                        </TdCompact>
                        <TdCompact right amount color={profitAlertClass("salesStatus", r.profitRate, r.channel)}>
                          {r.currentSales
                            ? `${profitAlertPrefix("salesStatus", r.profitRate, r.channel)}${pct(r.profitRate)}`
                            : "-"}
                        </TdCompact>
                      </tr>
                      {false &&
                        view === "담당자별" &&
                        managerStoreRows.length > 0 && (
                          <tr>
                            <td
                              colSpan={salesStatusColSpan}
                              className="border border-gray-300 bg-slate-50 px-3 py-2"
                            >
                              <div className="overflow-auto rounded-lg border border-gray-200 bg-white">
                                <table className="w-full min-w-[700px] border-separate border-spacing-0 text-[12px]">
                                  <thead>
                                    <tr className="bg-slate-100">
                                      <th className="border border-gray-200 px-2 py-1.5 text-center font-bold whitespace-nowrap">
                                        거래처코드
                                      </th>
                                      <th className="border border-gray-200 px-2 py-1.5 text-center font-bold whitespace-nowrap">
                                        거래처명
                                      </th>
                                      <th className="border border-gray-200 px-2 py-1.5 text-center font-bold whitespace-nowrap">
                                        전년동월
                                      </th>
                                      <th className="border border-gray-200 px-2 py-1.5 text-center font-bold whitespace-nowrap">
                                        전월
                                      </th>
                                      <th className="border border-gray-200 px-2 py-1.5 text-center font-bold whitespace-nowrap">
                                        당일까지 매출
                                      </th>
                                      <th className="border border-gray-200 px-2 py-1.5 text-center font-bold whitespace-nowrap">
                                        당월 전체 매출
                                      </th>
                                      <th className="border border-gray-200 px-2 py-1.5 text-center font-bold whitespace-nowrap">
                                        이익금액
                                      </th>
                                    </tr>
                                  </thead>
                                  <tbody>
                                    {managerStoreRows.map((storeRow) => (
                                      <tr
                                        key={`${r.key}-${storeRow.code}`}
                                        className="hover:bg-slate-50"
                                      >
                                        <td className="border border-gray-200 px-2 py-1.5 whitespace-nowrap">
                                          {storeRow.code}
                                        </td>
                                        <td className="border border-gray-200 px-2 py-1.5 font-semibold whitespace-nowrap">
                                          {storeRow.name}
                                        </td>
                                        <td className="border border-gray-200 px-2 py-1.5 text-right font-semibold whitespace-nowrap">
                                          {won(storeRow.prevYearSales)}
                                        </td>
                                        <td className="border border-gray-200 px-2 py-1.5 text-right font-semibold whitespace-nowrap">
                                          {won(storeRow.prevMonthSales)}
                                        </td>
                                        <td className="border border-gray-200 px-2 py-1.5 text-right font-semibold whitespace-nowrap">
                                          {won(storeRow.currentSales)}
                                        </td>
                                        <td className="border border-gray-200 px-2 py-1.5 text-right font-semibold whitespace-nowrap">
                                          {won(storeRow.fullMonthSales)}
                                        </td>
                                        <td className="border border-gray-200 px-2 py-1.5 text-right font-semibold whitespace-nowrap">
                                          {won(storeRow.profitAmount)}
                                        </td>
                                      </tr>
                                    ))}
                                  </tbody>
                                </table>
                              </div>
                            </td>
                          </tr>
                        )}
                    </Fragment>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
        {brandProgressPopup && (
          <div className="fixed inset-0 z-[100] flex items-center justify-center bg-slate-950/25 p-4" onClick={() => setBrandProgressPopup(null)}>
            <div className="w-full max-w-md overflow-hidden rounded-xl border border-slate-300 bg-white shadow-2xl" onClick={(event) => event.stopPropagation()} role="dialog" aria-modal="true" aria-label="브랜드별 진척률 상세">
              <div className="flex items-start justify-between border-b border-slate-200 bg-amber-50 px-4 py-3">
                <div>
                  <div className="text-xs font-bold text-slate-500">{brandProgressPopup.title}</div>
                  <div className="mt-0.5 text-base font-extrabold text-slate-900">{brandProgressPopup.brand} · {brandProgressPopup.est ? pct(brandProgressPopup.rate) : "-"}</div>
                </div>
                <button type="button" onClick={() => setBrandProgressPopup(null)} className="rounded-md px-2 py-1 text-lg font-bold text-slate-500 hover:bg-white hover:text-slate-900" aria-label="닫기">×</button>
              </div>
              <div className="grid grid-cols-2 gap-2 border-b border-slate-200 p-3 text-xs">
                <div className="rounded-lg bg-slate-50 p-2"><span className="text-slate-500">당월 매출</span><div className="mt-0.5 font-extrabold text-slate-900">{won(brandProgressPopup.sales)}</div></div>
                <div className="rounded-lg bg-slate-50 p-2"><span className="text-slate-500">EST</span><div className="mt-0.5 font-extrabold text-slate-900">{won(brandProgressPopup.est)}</div></div>
              </div>
              <div className="max-h-64 overflow-y-auto p-3">
                {brandProgressPopup.stores.length ? brandProgressPopup.stores.map((store) => (
                  <div key={`${brandProgressPopup.brand}-${store.name}`} className="flex items-center justify-between gap-3 border-b border-slate-100 px-1 py-2 text-xs last:border-b-0">
                    <span className="min-w-0 flex-1 truncate font-bold text-slate-800">{store.name}</span>
                    <span className="shrink-0 text-right text-[11px] text-slate-600">매출 {won(store.sales)}<br />EST {won(store.est)}</span>
                  </div>
                )) : <div className="py-6 text-center text-xs text-slate-500">해당 거래처가 없습니다.</div>}
              </div>
            </div>
          </div>
        )}
      </div>

      {viewNote && (
        <div className="fixed inset-0 z-[225] flex items-center justify-center bg-black/40 p-4" onMouseDown={()=>setViewNote(null)}>
          <div className="w-full max-w-lg rounded-2xl border bg-white p-5 shadow-2xl" onMouseDown={event=>event.stopPropagation()}>
            <div className="mb-3 flex items-center justify-between"><h3 className="font-black text-slate-900">{month} EST 메모</h3><button type="button" onClick={()=>setViewNote(null)} className="rounded border px-3 py-1 text-xs">닫기</button></div>
            <p className="whitespace-pre-wrap break-words text-sm text-slate-800">{viewNote.content}</p>
            <p className="mt-4 border-t pt-2 text-xs text-slate-500">마지막 수정자: {viewNote.updated_by} · {viewNote.updated_at}</p>
          </div>
        </div>
      )}
      {drill && (
        <OrderDrillModal
          title={drill.title}
          rows={drill.rows}
          allSales={sales}
          onClose={() => setDrill(null)}
        />
      )}
    </>
  );
}

function ThCompactSortable({
  children,
  sortKey,
  sortConfig,
  onSort,
  right = false,
  w = "",
  tone = "default",
  rowSpan,
  top = "top-0",
  className = "",
}: {
  children: React.ReactNode;
  sortKey: SalesStatusSortKey;
  sortConfig: { key: SalesStatusSortKey; direction: SortDirection };
  onSort: (key: SalesStatusSortKey) => void;
  right?: boolean;
  w?: string;
  tone?: "default" | "mint" | "blue" | "pink" | "yellow" | "gray" | "purple" | "green" | "orange";
  rowSpan?: number;
  top?: string;
  className?: string;
}) {
  return (
    <ThCompact right={right} w={w} tone={tone} rowSpan={rowSpan} top={top} className={className}>
      <button
        type="button"
        onClick={() => onSort(sortKey)}
        className="flex w-full items-center justify-center gap-1 text-center"
      >
        <span>{children}</span>
        <span className="text-[11px] text-black">
          {sortArrow(sortConfig.key === sortKey, sortConfig.direction)}
        </span>
      </button>
    </ThCompact>
  );
}

function InactiveOrdersModal({
  sales,
  month,
  onClose,
}: {
  stores: Store[];
  sales: SalesRecord[];
  month: string;
  onClose: () => void;
}) {
  const startDate = threeMonthStart(month);
  const endDate = monthEnd(month);

  const itemMap = new Map<
    string,
    {
      itemCode: string;
      itemName: string;
      latest?: SalesRecord;
      recent: boolean;
    }
  >();
  sales.forEach((r) => {
    const key = `${r.itemCode}|${r.itemName}`;
    const current = itemMap.get(key) || {
      itemCode: r.itemCode || "-",
      itemName: r.itemName || "미지정",
      latest: undefined,
      recent: false,
    };
    if (inRange(r.saleDate, startDate, endDate)) current.recent = true;
    if (!current.latest || r.saleDate > current.latest.saleDate)
      current.latest = r;
    itemMap.set(key, current);
  });

  const inactiveItems = Array.from(itemMap.values())
    .filter((item) => !item.recent)
    .map((item) => ({
      itemCode: item.itemCode,
      itemName: item.itemName,
      lastDate: item.latest?.saleDate || "-",
      lastStore: item.latest?.storeName || "-",
      lastAmount: item.latest?.salesAmount || 0,
    }))
    .sort(
      (a, b) =>
        String(a.lastDate).localeCompare(String(b.lastDate)) ||
        a.itemName.localeCompare(b.itemName, "ko-KR"),
    );

  const itemExcelRows = inactiveItems.map((r) => ({
    상품코드: r.itemCode,
    상품명: r.itemName,
    마지막주문일: r.lastDate,
    마지막거래처: r.lastStore,
    마지막매출금액: r.lastAmount,
  }));

  function sendInactiveMail() {
    const to = window.prompt(
      "메일을 받을 주소를 입력하세요. 여러 명이면 쉼표로 구분해주세요.",
    );
    if (!to) return;

    const fileName = `3개월_미주문_품목별_${month}`;
    const subject = `[에이비랩] 3개월 미주문 품목별 현황_${month}`;
    const bodyLines = [
      "안녕하세요.",
      "",
      `${startDate} ~ ${endDate} 기준 3개월 미주문 품목별 현황 공유드립니다.`,
      `총 ${inactiveItems.length.toLocaleString("ko-KR")}건입니다.`,
      "",
      `방금 자동 다운로드된 ${fileName}.xlsx 파일을 첨부해서 전달드립니다.`,
      "",
      "확인 부탁드립니다.",
    ];

    exportExcel(itemExcelRows, fileName);
    window.setTimeout(() => {
      window.location.href = `mailto:${encodeURIComponent(to)}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(bodyLines.join("\n"))}`;
    }, 300);
  }

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/55 p-4">
      <div className="flex max-h-[88vh] w-full max-w-5xl flex-col rounded-2xl bg-white shadow-2xl">
        <div className="flex flex-col gap-3 border-b border-gray-300 p-4 lg:flex-row lg:items-center lg:justify-between">
          <div>
            <h3 className="text-lg font-bold text-slate-900">
              3개월 미주문 품목 현황
            </h3>
            <p className="mt-1 text-xs text-slate-500">
              기준 기간: {startDate} ~ {endDate} · 총{" "}
              {inactiveItems.length.toLocaleString("ko-KR")}건
            </p>
          </div>
          <div className="flex flex-wrap gap-2">
            <button
              type="button"
              onClick={sendInactiveMail}
              className="rounded-lg bg-blue-600 px-3 py-2 text-xs font-semibold text-white shadow-sm hover:bg-blue-700"
            >
              메일 전송(파일 다운로드)
            </button>
            <button
              type="button"
              onClick={() =>
                exportExcel(itemExcelRows, `3개월_미주문_품목별_${month}`)
              }
              className="rounded-lg bg-emerald-600 px-3 py-2 text-xs font-semibold text-white shadow-sm hover:bg-emerald-700"
            >
              엑셀 다운로드
            </button>
            <button
              type="button"
              onClick={onClose}
              className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              닫기
            </button>
          </div>
        </div>

        <div className="min-h-0 flex-1 overflow-auto bg-white px-4 pb-4 pt-0">
          <table className="w-full min-w-[860px] border-separate border-spacing-0 border border-gray-300 bg-white text-xs">
            <thead>
              <tr className="bg-slate-100">
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  상품코드
                </th>
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  상품명
                </th>
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  마지막 주문일
                </th>
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  마지막 거래처
                </th>
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-right font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  마지막 매출금액
                </th>
              </tr>
            </thead>
            <tbody>
              {inactiveItems.length === 0 ? (
                <tr>
                  <td
                    colSpan={5}
                    className="border p-8 text-center text-slate-500"
                  >
                    3개월 미주문 품목이 없습니다.
                  </td>
                </tr>
              ) : (
                inactiveItems.map((r) => (
                  <tr
                    key={`${r.itemCode}|${r.itemName}`}
                    className="hover:bg-slate-50"
                  >
                    <td className="border px-2 py-2">{r.itemCode}</td>
                    <td className="border px-2 py-2 font-semibold">
                      {r.itemName}
                    </td>
                    <td className="border px-2 py-2">{r.lastDate}</td>
                    <td className="border px-2 py-2">{r.lastStore}</td>
                    <td className="border px-2 py-2 text-right font-semibold text-slate-900">
                      {won(r.lastAmount)}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

function DormantAccountPage({
  stores,
  sales,
  month,
}: {
  stores: Store[];
  sales: SalesRecord[];
  month: string;
}) {
  const [tab, setTab] = useState<InactiveOrderTab>("거래처별");
  const startDate = threeMonthStart(month);
  const endDate = monthEnd(month);
  const activeStores = stores.filter((s) => s.status === "거래중");
  const recentSales = sales.filter((s) =>
    inRange(s.saleDate, startDate, endDate),
  );
  const recentStoreCodes = new Set(recentSales.map((s) => s.storeCode));
  const latestSaleByStore = new Map<string, SalesRecord>();

  sales.forEach((r) => {
    const prev = latestSaleByStore.get(r.storeCode);
    if (!prev || r.saleDate > prev.saleDate)
      latestSaleByStore.set(r.storeCode, r);
  });

  const inactiveStores = activeStores
    .filter((s) => !recentStoreCodes.has(s.code))
    .map((s) => {
      const latest = latestSaleByStore.get(s.code);
      return {
        code: s.code,
        name: s.name,
        brand: s.brand,
        manager: s.manager || "미지정",
        channel: s.channel,
        lastDate: latest?.saleDate || "-",
        lastAmount: latest?.salesAmount || 0,
      };
    })
    .sort(
      (a, b) =>
        String(a.lastDate).localeCompare(String(b.lastDate)) ||
        a.name.localeCompare(b.name, "ko-KR"),
    );

  const itemMap = new Map<
    string,
    {
      itemCode: string;
      itemName: string;
      latest?: SalesRecord;
      recent: boolean;
    }
  >();
  sales.forEach((r) => {
    const key = `${r.itemCode}|${r.itemName}`;
    const current = itemMap.get(key) || {
      itemCode: r.itemCode || "-",
      itemName: r.itemName || "미지정",
      latest: undefined,
      recent: false,
    };
    if (inRange(r.saleDate, startDate, endDate)) current.recent = true;
    if (!current.latest || r.saleDate > current.latest.saleDate)
      current.latest = r;
    itemMap.set(key, current);
  });
  const inactiveItems = Array.from(itemMap.values())
    .filter((item) => !item.recent)
    .map((item) => ({
      itemCode: item.itemCode,
      itemName: item.itemName,
      lastDate: item.latest?.saleDate || "-",
      lastStore: item.latest?.storeName || "-",
      lastAmount: item.latest?.salesAmount || 0,
    }))
    .sort(
      (a, b) =>
        String(a.lastDate).localeCompare(String(b.lastDate)) ||
        a.itemName.localeCompare(b.itemName, "ko-KR"),
    );

  const storeExcelRows = inactiveStores.map((r) => ({
    거래처코드: r.code,
    거래처명: r.name,
    브랜드: r.brand,
    담당자: r.manager,
    채널: r.channel,
    마지막주문일: r.lastDate,
    마지막매출금액: r.lastAmount,
  }));
  const itemExcelRows = inactiveItems.map((r) => ({
    상품코드: r.itemCode,
    상품명: r.itemName,
    마지막주문일: r.lastDate,
    마지막거래처: r.lastStore,
    마지막매출금액: r.lastAmount,
  }));

  function sendInactiveMail() {
    const to = window.prompt(
      "메일을 받을 주소를 입력하세요. 여러 명이면 쉼표로 구분해주세요.",
    );
    if (!to) return;

    const targetRows = tab === "거래처별" ? inactiveStores : inactiveItems;
    const excelRows = tab === "거래처별" ? storeExcelRows : itemExcelRows;
    const fileName = `3개월_미주문_${tab}_${month}`;
    const subject = `[에이비랩] 3개월 미주문 ${tab} 현황_${month}`;
    const bodyLines = [
      "안녕하세요.",
      "",
      `${startDate} ~ ${endDate} 기준 3개월 미주문 ${tab} 현황 공유드립니다.`,
      `총 ${targetRows.length.toLocaleString("ko-KR")}건입니다.`,
      "",
      `방금 자동 다운로드된 ${fileName}.xlsx 파일을 첨부해서 전달드립니다.`,
      "",
      "확인 부탁드립니다.",
    ];

    exportExcel(excelRows, fileName);
    window.setTimeout(() => {
      window.location.href = `mailto:${encodeURIComponent(to)}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(bodyLines.join("\n"))}`;
    }, 300);
  }

  return (
    <div className="rounded-xl border border-gray-300/70 bg-white/80 p-4 shadow-sm backdrop-blur">
      <div className="mb-3 flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between">
        <div>
          <h2 className="text-base font-bold text-slate-900">휴면거래처관리</h2>
        </div>
        <div className="flex flex-wrap gap-2">
          <button
            type="button"
            onClick={sendInactiveMail}
            className="rounded-lg bg-blue-600 px-3 py-2 text-xs font-semibold text-white shadow-sm hover:bg-blue-700"
          >
            메일 전송용 파일 다운로드
          </button>
          <button
            type="button"
            onClick={() =>
              exportExcel(
                tab === "거래처별" ? storeExcelRows : itemExcelRows,
                `3개월_미주문_${tab}_${month}`,
              )
            }
            className="rounded-lg bg-emerald-600 px-3 py-2 text-xs font-semibold text-white shadow-sm hover:bg-emerald-700"
          >
            엑셀 다운로드
          </button>
        </div>
      </div>

      <div className="mb-3 flex gap-2 border-b border-gray-300 pt-1">
        {(["거래처별", "품목별"] as InactiveOrderTab[]).map((item) => (
          <button
            key={item}
            type="button"
            onClick={() => setTab(item)}
            className={`rounded-t-lg px-4 py-2 text-sm font-semibold ${tab === item ? "bg-blue-600 text-white" : "bg-slate-100 text-slate-700 hover:bg-slate-200"}`}
          >
            {item}{" "}
            {item === "거래처별" ? inactiveStores.length : inactiveItems.length}
            건
          </button>
        ))}
      </div>

      <div className="max-h-[62vh] overflow-auto">
        {tab === "거래처별" ? (
          <table className="w-full min-w-[920px] border border-gray-300 text-xs">
            <thead>
              <tr className="bg-slate-100">
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  거래처코드
                </th>
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  거래처명
                </th>
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  브랜드
                </th>
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  담당자
                </th>
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  채널
                </th>
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  마지막 주문일
                </th>
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-right font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  마지막 매출금액
                </th>
              </tr>
            </thead>
            <tbody>
              {inactiveStores.length === 0 ? (
                <tr>
                  <td
                    colSpan={7}
                    className="border p-8 text-center text-slate-500"
                  >
                    3개월 미주문 거래처가 없습니다.
                  </td>
                </tr>
              ) : (
                inactiveStores.map((r) => (
                  <tr key={r.code} className="hover:bg-slate-50">
                    <td className="border px-2 py-2">{r.code}</td>
                    <td className="border px-2 py-2 font-semibold">{r.name}</td>
                    <td className="border px-2 py-2">{r.brand}</td>
                    <td className="border px-2 py-2">{r.manager}</td>
                    <td className="border px-2 py-2">{r.channel}</td>
                    <td className="border px-2 py-2">{r.lastDate}</td>
                    <td className="border px-2 py-2 text-right font-semibold text-slate-900">
                      {won(r.lastAmount)}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        ) : (
          <table className="w-full min-w-[860px] border-separate border-spacing-0 border border-gray-300 bg-white text-xs">
            <thead>
              <tr className="bg-slate-100">
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  상품코드
                </th>
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  상품명
                </th>
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  마지막 주문일
                </th>
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  마지막 거래처
                </th>
                <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-2 text-right font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  마지막 매출금액
                </th>
              </tr>
            </thead>
            <tbody>
              {inactiveItems.length === 0 ? (
                <tr>
                  <td
                    colSpan={5}
                    className="border p-8 text-center text-slate-500"
                  >
                    3개월 미주문 품목이 없습니다.
                  </td>
                </tr>
              ) : (
                inactiveItems.map((r) => (
                  <tr
                    key={`${r.itemCode}|${r.itemName}`}
                    className="hover:bg-slate-50"
                  >
                    <td className="border px-2 py-2">{r.itemCode}</td>
                    <td className="border px-2 py-2 font-semibold">
                      {r.itemName}
                    </td>
                    <td className="border px-2 py-2">{r.lastDate}</td>
                    <td className="border px-2 py-2">{r.lastStore}</td>
                    <td className="border px-2 py-2 text-right font-semibold text-slate-900">
                      {won(r.lastAmount)}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        )}
      </div>
    </div>
  );
}

function ClickableAmountCell({
  value,
  onClick,
}: {
  value: number;
  onClick: () => void;
}) {
  const disabled = !value;
  return (
    <td className="border border-gray-300 bg-white px-1.5 py-2 text-right align-middle whitespace-nowrap break-keep">
      <button
        type="button"
        onClick={onClick}
        disabled={disabled}
        className={`w-full whitespace-nowrap text-right text-[12px] font-bold leading-snug underline-offset-2 ${disabled ? "cursor-default text-slate-400" : "text-slate-900 hover:underline"}`}
        title={disabled ? "주문내역이 없습니다." : "주문내역 보기"}
      >
        {won(value)}
      </button>
    </td>
  );
}

function compactList(values: string[]) {
  const unique = Array.from(
    new Set(values.map((v) => norm(v) || "미지정")),
  ).filter(Boolean);
  if (!unique.length) return "-";
  if (unique.length <= 3) return unique.join(", ");
  return `${unique.slice(0, 3).join(", ")} 외 ${unique.length - 3}개`;
}

function hangulInitials(value: unknown) {
  const initials = [
    "ㄱ", "ㄲ", "ㄴ", "ㄷ", "ㄸ", "ㄹ", "ㅁ", "ㅂ", "ㅃ", "ㅅ",
    "ㅆ", "ㅇ", "ㅈ", "ㅉ", "ㅊ", "ㅋ", "ㅌ", "ㅍ", "ㅎ",
  ];
  return Array.from(norm(value).toLowerCase())
    .map((char) => {
      const code = char.charCodeAt(0);
      if (code < 0xac00 || code > 0xd7a3) return char;
      return initials[Math.floor((code - 0xac00) / 588)] || char;
    })
    .join("");
}

function drillTextMatches(value: unknown, query: string) {
  const q = norm(query).toLowerCase().replace(/\s+/g, "");
  if (!q) return true;
  const text = norm(value).toLowerCase();
  const compact = text.replace(/\s+/g, "");
  return compact.includes(q) || hangulInitials(text).replace(/\s+/g, "").includes(q);
}

type OrderDrillColumnKey =
  | "saleDate"
  | "storeCode"
  | "manager"
  | "channel"
  | "storeName"
  | "itemCode"
  | "itemName"
  | "quantity"
  | "saleUnitPrice"
  | "salesAmount"
  | "costUnitPrice"
  | "costAmount"
  | "profitAmount"
  | "profitRate"
  | "remark";

const RAW_DRILL_KEYS: OrderDrillColumnKey[] = [
  "saleDate", "storeCode", "manager", "channel", "storeName", "itemCode", "itemName",
  "quantity", "saleUnitPrice", "salesAmount", "costUnitPrice", "costAmount", "profitAmount", "profitRate", "remark",
];
const emptyRawDrillFilters = (): Record<OrderDrillColumnKey, string> =>
  Object.fromEntries(RAW_DRILL_KEYS.map((key) => [key, ""])) as Record<OrderDrillColumnKey, string>;
const rawDrillValue = (row: SalesRecord, key: OrderDrillColumnKey): string => {
  if (key === "channel") return String(row.storeType || row.channel || "");
  if (key === "profitRate") return String(row.profitRate ?? 0);
  return String(row[key] ?? "");
};

const DAILY_PROFIT_TEMPLATE_HEADERS = [
  "일자 No.", "거래처 코드", "담당자", "채널", "거래처명", "품목 코드",
  "품목명[규격]", "판매 수량", "판매 단가", "판매 금액", "원가 단가",
  "원가 금액", "이익 금액", "이익율", "적요",
] as const;

// ECOUNT 일별이익현황 양식: 1행 공백, 2행 15열 헤더, 3행부터 로우 데이터.
// 원본의 매출 수량/금액을 그대로 내려받되 관리자 최신 담당자 표시는 별도 적용 가능합니다.
// 요청자가 제공한 원본 xlsx를 직접 열어 sheet1.xml의 데이터행만 추가합니다.
// 원본 styles.xml, 서식, 열 너비, 1~2행, 공유 문자열 등을 그대로 보존합니다.
// 저장된 매출행의 담당자는 업로드 원본이며 월초관리 화면 담당자와 구별됩니다.
const escapeExcelXml = (value: unknown) => String(value ?? "")
  .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
  .replace(/"/g, "&quot;").replace(/'/g, "&apos;");

async function downloadDailyProfitTemplate(rows: SalesRecord[], fileName: string) {
  if (!rows.length) {
    alert("다운로드할 로우 데이터가 없습니다.");
    return;
  }
  try {
    const binary = Uint8Array.from(atob(DAILY_PROFIT_ORIGINAL_TEMPLATE_B64), (char) => char.charCodeAt(0));
    const zip = await JSZip.loadAsync(binary);
    const xmlEntry = zip.file("xl/worksheets/sheet1.xml");
    if (!xmlEntry) throw new Error("원본 엑셀 시트를 찾을 수 없습니다.");
    let xml = await xmlEntry.async("string");
    if (!xml.includes('</sheetData>')) throw new Error("원본 시트 데이터 구조가 올바르지 않습니다.");
    const body = rows.map((r, i) => {
      const values: (string | number)[] = [
        r.saleDate, r.storeCode, r.manager || "", r.storeType || r.channel || "",
        r.storeName, r.itemCode, r.itemName,
        Number(r.quantity || 0), Number(r.saleUnitPrice || 0), Number(r.salesAmount || 0),
        Number(r.costUnitPrice || 0), Number(r.costAmount || 0), Number(r.profitAmount || 0),
        Number(r.profitRate || 0) / 100, norm(r.remark),
      ];
      const rowIndex = i + 3;
      const cells = values.map((value, column) => {
        const address = `${String.fromCharCode(65 + column)}${rowIndex}`;
        // 원본 1~2행 서식은 유지하고, 데이터 행의 숫자/이익율 표시 서식만 추가합니다.
        if (typeof value === "number" && Number.isFinite(value)) {
          return `<c r="${address}" s="${column === 13 ? 4 : 3}"><v>${value}</v></c>`;
        }
        // 사용자 입력이 수식으로 실행되지 않도록 inlineStr로 직렬화합니다.
        return `<c r="${address}" s="0" t="inlineStr"><is><t xml:space="preserve">${escapeExcelXml(value)}</t></is></c>`;
      }).join("");
      return `<row r="${rowIndex}" spans="1:15">${cells}</row>`;
    }).join("");
    xml = xml.replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="A1:O${rows.length + 2}"/>`);
    xml = xml.replace('</sheetData>', body + '</sheetData>');
    zip.file('xl/worksheets/sheet1.xml', xml);
    const styleEntry = zip.file('xl/styles.xml');
    if (!styleEntry) throw new Error('원본 엑셀 서식 파일을 찾을 수 없습니다.');
    let styles = await styleEntry.async('string');
    // 원본 템플릿의 3개 스타일은 그대로 두고 데이터 셀의 숫자/이익율 스타일만 추가합니다.
    const originalStyleCount = styles.match(/<cellXfs count="(\d+)"/);
    if (!originalStyleCount || Number(originalStyleCount[1]) !== 3) throw new Error('예상과 다른 원본 엑셀 스타일 구조입니다.');
    styles = styles.replace('<cellXfs count="3">', '<cellXfs count="5">');
    styles = styles.replace('</cellXfs>', '<xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>');
    zip.file('xl/styles.xml', styles);
    const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url;
    const today = new Date();
    const downloadDate = `${today.getFullYear()}${String(today.getMonth() + 1).padStart(2, "0")}${String(today.getDate()).padStart(2, "0")}`;
    anchor.download = `${fileName}_${downloadDate}.xlsx`;
    document.body.appendChild(anchor);
    anchor.click();
    anchor.remove();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  } catch (error) {
    console.error('원본 엑셀 양식 다운로드 실패', error);
    alert(`원본 엑셀 양식 다운로드에 실패했습니다: ${error instanceof Error ? error.message : String(error)}`);
  }
}

function OrderDrillModal({
  title,
  rows,
  allSales,
  onClose,
}: {
  title: string;
  rows: SalesRecord[];
  allSales: SalesRecord[];
  onClose: () => void;
}) {
  const [itemDrill, setItemDrill] = useState<{
    itemCode: string;
    itemName: string;
    rows: SalesRecord[];
  } | null>(null);
  const [globalSearch, setGlobalSearch] = useState("");
  const [columnFilters, setColumnFilters] = useState<Record<OrderDrillColumnKey, string>>(emptyRawDrillFilters);
  const [selectedValues, setSelectedValues] = useState<Partial<Record<OrderDrillColumnKey, string[]>>>({});
  const [filterPosition, setFilterPosition] = useState<{ top: number; left: number } | null>(null);
  const [openColumnFilter, setOpenColumnFilter] = useState<OrderDrillColumnKey | null>(null);
  const [columnSearch, setColumnSearch] = useState("");
  const [sortState, setSortState] = useState<{
    key: OrderDrillColumnKey;
    direction: SortDirection;
  }>({ key: "saleDate", direction: "asc" });

  const filteredRows = useMemo(() => {
    const globallyFiltered = rows.filter((r) => {
      if (!globalSearch.trim()) return true;
      return [r.storeName, r.storeCode, r.itemName, r.itemCode, r.remark]
        .some((value) => drillTextMatches(value, globalSearch));
    });

    const columnFiltered = globallyFiltered.filter((r) => {
      return RAW_DRILL_KEYS.every((key) => {
        const raw = rawDrillValue(r, key);
        const searchTerm = columnFilters[key].trim();
        const exactValues = selectedValues[key];
        if (exactValues?.length && !exactValues.includes(raw)) return false;
        if (!searchTerm) return true;
        return drillTextMatches(raw, searchTerm) || raw.replace(/,/g, "").includes(searchTerm.replace(/,/g, ""));
      });
    });

    return [...columnFiltered].sort((a, b) => {
      const av = sortState.key === "remark" ? (a.remark || "") : a[sortState.key as keyof SalesRecord];
      const bv = sortState.key === "remark" ? (b.remark || "") : b[sortState.key as keyof SalesRecord];
      let result = 0;
      if (typeof av === "number" || typeof bv === "number") {
        result = Number(av || 0) - Number(bv || 0);
      } else {
        result = String(av ?? "").localeCompare(String(bv ?? ""), "ko-KR");
      }
      return sortState.direction === "asc" ? result : -result;
    });
  }, [rows, globalSearch, columnFilters, selectedValues, sortState]);

  const totalSales = sum(filteredRows, "salesAmount");
  const totalQuantity = sum(filteredRows, "quantity");
  const totalProfit = sum(filteredRows, "profitAmount");
  const totalProfitRate = weightedProfitRate(filteredRows);

  const clearFilters = () => {
    setGlobalSearch("");
    setColumnFilters(emptyRawDrillFilters());
    setSelectedValues({});
    setOpenColumnFilter(null);
    setFilterPosition(null);
    setColumnSearch("");
  };

  // Excel과 같이 해당 열을 제외한 다른 열의 필터는 유지한 상태에서 후보값을 표시합니다.
  const filterOptions = useMemo(() => {
    if (!openColumnFilter) return [];
    const keyToChoose = openColumnFilter;
    const relevantRows = rows.filter((r) => {
      if (globalSearch.trim() && ![r.storeName, r.storeCode, r.itemName, r.itemCode, r.remark]
        .some((value) => drillTextMatches(value, globalSearch))) return false;
      return RAW_DRILL_KEYS.every((key) => {
        if (key === keyToChoose) return true;
        const raw = rawDrillValue(r, key);
        const choices = selectedValues[key];
        if (choices?.length && !choices.includes(raw)) return false;
        const q = columnFilters[key]?.trim();
        return !q || drillTextMatches(raw, q) || raw.replace(/,/g, "").includes(q.replace(/,/g, ""));
      });
    });
    return [...new Set(relevantRows.map((r) => rawDrillValue(r, keyToChoose)))].sort((a, b) =>
      a.localeCompare(b, "ko-KR", { numeric: true }),
    );
  }, [rows, openColumnFilter, globalSearch, selectedValues, columnFilters]);

  const showColumnFilter = (key: OrderDrillColumnKey, event: React.MouseEvent<HTMLButtonElement>) => {
    if (openColumnFilter === key) {
      setOpenColumnFilter(null);
      setFilterPosition(null);
      return;
    }
    const rect = event.currentTarget.getBoundingClientRect();
    const popupWidth = 320;
    const popupHeight = 425;
    setFilterPosition({
      left: Math.max(8, Math.min(rect.left, window.innerWidth - popupWidth - 8)),
      top: rect.bottom + popupHeight < window.innerHeight
        ? rect.bottom + 5
        : Math.max(8, rect.top - popupHeight - 5),
    });
    setOpenColumnFilter(key);
    setColumnSearch("");
  };

  const toggleColumnValue = (key: OrderDrillColumnKey, value: string) => {
    setSelectedValues((old) => {
      const next = { ...old };
      const previous = old[key] || [];
      // 첫 체크는 해당 값만, 이후 체크는 다중 선택. 마지막 체크 해제 시 전체로 복귀.
      const values = previous.includes(value)
        ? previous.filter((item) => item !== value)
        : [...previous, value];
      if (values.length) next[key] = values;
      else delete next[key];
      return next;
    });
  };

  const requestColumnSort = (key: OrderDrillColumnKey) => {
    setSortState((prev) => ({
      key,
      direction: prev.key === key && prev.direction === "asc" ? "desc" : "asc",
    }));
  };

  const openItemDrill = (itemCode: string, itemName: string) => {
    const filtered = allSales
      .filter((r) => r.itemCode === itemCode)
      .sort(
        (a, b) =>
          b.saleDate.localeCompare(a.saleDate) ||
          a.storeName.localeCompare(b.storeName, "ko-KR"),
      );
    setItemDrill({ itemCode, itemName, rows: filtered });
  };

  const columns: Array<{
    key: OrderDrillColumnKey;
    label: string;
    align?: "left" | "right";
    width: string;
  }> = [
    { key: "saleDate", label: "일자 No.", width: "w-[112px]" },
    { key: "storeCode", label: "거래처 코드", width: "w-[140px]" },
    { key: "manager", label: "담당자", width: "w-[95px]" },
    { key: "channel", label: "채널", width: "w-[95px]" },
    { key: "storeName", label: "거래처명", width: "w-[200px]" },
    { key: "itemCode", label: "품목 코드", width: "w-[110px]" },
    { key: "itemName", label: "품목명[규격]", width: "w-[285px]" },
    { key: "quantity", label: "판매 수량", align: "right", width: "w-[95px]" },
    { key: "saleUnitPrice", label: "판매 단가", align: "right", width: "w-[115px]" },
    { key: "salesAmount", label: "판매 금액", align: "right", width: "w-[125px]" },
    { key: "costUnitPrice", label: "원가 단가", align: "right", width: "w-[115px]" },
    { key: "costAmount", label: "원가 금액", align: "right", width: "w-[125px]" },
    { key: "profitAmount", label: "이익 금액", align: "right", width: "w-[125px]" },
    { key: "profitRate", label: "이익율", align: "right", width: "w-[95px]" },
    { key: "remark", label: "적요", width: "w-[180px]" },
  ];

  return (
    <div className="fixed inset-0 z-[200] flex items-center justify-center bg-slate-950/55 p-2">
      <style jsx global>{`
        .daily-profit-modal-table,
        .daily-profit-modal-table th,
        .daily-profit-modal-table td {
          border-color: #d1d5db !important;
        }
        .daily-profit-modal-table thead th::before,
        .daily-profit-modal-table thead th::after {
          display: none !important;
          content: none !important;
        }
        /* 일별이익현황 상세창: 컬럼 헤더 + 합계 행을 항상 함께 고정 */
        .daily-profit-modal-table thead {
          position: static !important;
        }
        .daily-profit-modal-table thead tr:first-child > th {
          position: sticky !important;
          top: 0 !important;
          z-index: 94 !important;
          height: 44px;
          min-height: 44px;
          background: #f8fafc !important;
          box-shadow: inset 0 -1px 0 #d1d5db !important;
        }
        .daily-profit-modal-table thead tr:nth-child(2) > th {
          position: sticky !important;
          top: 44px !important;
          z-index: 93 !important;
          height: 34px;
          min-height: 34px;
          background: #fffbeb !important;
          box-shadow: inset 0 -1px 0 #fcd34d, 0 2px 0 rgba(245, 158, 11, 0.28) !important;
        }
      `}</style>
      <div className="flex h-[96vh] max-h-[96vh] w-full max-w-[98vw] flex-col overflow-hidden rounded-2xl bg-white shadow-2xl ring-1 ring-slate-200">
        <div className="shrink-0 border-b border-gray-300 bg-white px-5 py-4 shadow-sm">
          <div className="flex flex-col gap-3 xl:flex-row xl:items-start xl:justify-between">
            <div className="min-w-0 flex-1">
              <h3 className="text-xl font-extrabold text-slate-900">
                일별이익현황 · {title}
              </h3>
              <p className="mt-1 text-sm text-slate-500">
                전체 {rows.length.toLocaleString("ko-KR")}건 · 현재 표시 {filteredRows.length.toLocaleString("ko-KR")}건 · 수량 {won(totalQuantity)} · 판매금액 {won(totalSales)}원 · 이익금액 {won(totalProfit)}원 · 이익률 {pct(totalProfitRate)}
              </p>
            </div>

            <div className="flex min-w-0 flex-wrap items-center justify-end gap-2">
              <div className="relative w-[380px] max-w-[38vw] min-w-[260px]">
                <span className="pointer-events-none absolute left-3 top-1/2 -translate-y-1/2 text-sm text-slate-400">⌕</span>
                <input
                  value={globalSearch}
                  onChange={(event) => setGlobalSearch(event.target.value)}
                  placeholder="거래처명 / 품목명 / 품목코드 검색 (초성 가능)"
                  className="h-10 w-full rounded-lg border border-slate-300 bg-white pl-9 pr-3 text-sm outline-none focus:border-orange-400 focus:ring-2 focus:ring-orange-100"
                />
              </div>
              <button
                type="button"
                onClick={clearFilters}
                className="h-10 rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold text-slate-700 hover:bg-slate-50"
              >
                검색 초기화
              </button>
              <button
                type="button"
                onClick={() => downloadDailyProfitTemplate(filteredRows, `${title.replaceAll(" ", "_").replaceAll("·", "_")}_일별이익현황`)}
                className="h-10 rounded-lg bg-emerald-600 px-4 text-sm font-semibold text-white shadow-sm hover:bg-emerald-700"
              >
                엑셀 다운로드
              </button>
              <button
                type="button"
                onClick={onClose}
                className="h-10 rounded-lg border border-gray-300 bg-white px-4 text-sm font-semibold text-slate-700 hover:bg-slate-50"
              >
                닫기
              </button>
            </div>
          </div>
        </div>

        <div className="relative min-h-0 flex-1 overflow-auto bg-white">
          <table className="daily-profit-modal-table w-full min-w-[2250px] table-fixed border-separate border-spacing-0 bg-white text-xs">
            <thead className="bg-white">
              <tr className="bg-slate-50">
                {columns.map((column) => (
                  <th
                    key={column.key}
                    className={`${column.width} border border-gray-300 bg-slate-50 px-2 py-2 ${column.align === "right" ? "text-right" : "text-left"}`}
                  >
                    <div className={`flex w-full items-center gap-1 ${column.align === "right" ? "justify-end" : "justify-between"}`}>
                      <button
                        type="button"
                        onClick={() => requestColumnSort(column.key)}
                        className="min-w-0 truncate text-[11px] font-extrabold text-slate-800 hover:text-blue-700"
                        title={`${column.label} 정렬`}
                      >
                        {column.label} {sortState.key === column.key ? (sortState.direction === "asc" ? "↑" : "↓") : ""}
                      </button>
                      <button
                        type="button"
                        onClick={(event) => showColumnFilter(column.key, event)}
                        title={`${column.label} 필터 열기`}
                        aria-label={`${column.label} 필터 열기`}
                        aria-expanded={openColumnFilter === column.key}
                        className={`shrink-0 rounded border px-1.5 py-1 text-xs font-bold ${selectedValues[column.key]?.length || columnFilters[column.key] ? "border-blue-600 bg-blue-100 text-blue-800" : "border-slate-300 bg-white text-slate-600 hover:bg-blue-50"}`}
                      >▼</button>
                    </div>
                  </th>
                ))}
              </tr>
              {filteredRows.length > 0 && (
                <tr className="bg-amber-50 font-extrabold text-slate-900 shadow-[0_2px_0_0_#fde68a]">
                  <th colSpan={7} className="border border-amber-300 bg-amber-50 px-3 py-2 text-left">
                    합계 (검색 결과 {filteredRows.length.toLocaleString("ko-KR")}건)
                  </th>
                  <th className="border border-amber-300 bg-amber-50 px-2 py-2 text-right">{won(totalQuantity)}</th>
                  <th className="border border-amber-300 bg-amber-50 px-2 py-2 text-right">-</th>
                  <th className="border border-amber-300 bg-amber-50 px-2 py-2 text-right">{won(totalSales)}</th>
                  <th className="border border-amber-300 bg-amber-50 px-2 py-2 text-right">-</th>
                  <th className="border border-amber-300 bg-amber-50 px-2 py-2 text-right">{won(sum(filteredRows, "costAmount"))}</th>
                  <th className="border border-amber-300 bg-amber-50 px-2 py-2 text-right">{won(totalProfit)}</th>
                  <th className="border border-amber-300 bg-amber-50 px-2 py-2 text-right">{pct(totalProfitRate)}</th>
                  <th className="border border-amber-300 bg-amber-50 px-2 py-2" />
                </tr>
              )}
            </thead>
            <tbody>
              {filteredRows.length === 0 ? (
                <tr>
                  <td colSpan={15} className="border border-gray-300 p-12 text-center text-sm text-slate-500">
                    검색/필터 조건에 맞는 일별이익현황 데이터가 없습니다.
                  </td>
                </tr>
              ) : (
                filteredRows.map((r) => (
                  <tr key={r.id} className="hover:bg-orange-50/40">
                    <td className="border border-gray-300 px-2 py-2 whitespace-nowrap">{r.saleDate}</td>
                    <td className="border border-gray-300 px-2 py-2 whitespace-nowrap">{r.storeCode}</td>
                    <td className="border border-gray-300 px-2 py-2 whitespace-nowrap">{r.manager || ""}</td>
                    <td className="border border-gray-300 px-2 py-2 whitespace-nowrap">{r.storeType || r.channel || ""}</td>
                    <td className="border border-gray-300 px-2 py-2 font-semibold" title={r.storeName}>{r.storeName}</td>
                    <td className="border border-gray-300 px-2 py-2 whitespace-nowrap">
                      <button
                        type="button"
                        onClick={() => openItemDrill(r.itemCode, r.itemName)}
                        className="font-bold text-slate-900 underline-offset-2 hover:underline"
                        title="품목별 주문내역 보기"
                      >
                        {r.itemCode}
                      </button>
                    </td>
                    <td className="border border-gray-300 px-2 py-2" title={r.itemName}>{r.itemName}</td>
                    <td className="border border-gray-300 px-2 py-2 text-right">{won(r.quantity)}</td>
                    <td className="border border-gray-300 px-2 py-2 text-right">{won(r.saleUnitPrice)}</td>
                    <td className="border border-gray-300 px-2 py-2 text-right font-bold">{won(r.salesAmount)}</td>
                    <td className="border border-gray-300 px-2 py-2 text-right">{won(r.costUnitPrice)}</td>
                    <td className="border border-gray-300 px-2 py-2 text-right">{won(r.costAmount)}</td>
                    <td className="border border-gray-300 px-2 py-2 text-right font-semibold">{won(r.profitAmount)}</td>
                    <td className={`border border-gray-300 px-2 py-2 text-right ${profitAlertClass("itemAnalysis", r.profitRate, r.channel)}`}>{profitAlertPrefix("itemAnalysis", r.profitRate, r.channel)}{pct(r.profitRate)}</td>
                    <td className="border border-gray-300 px-2 py-2" title={r.remark || ""}>{r.remark || ""}</td>
                  </tr>
                ))
              )}
            </tbody>

          </table>
        </div>
      </div>

      {openColumnFilter && filterPosition && createPortal(
        <>
          <div className="fixed inset-0 z-[9998]" onClick={() => { setOpenColumnFilter(null); setFilterPosition(null); }} />
          <div
            className="fixed z-[9999] w-[320px] max-w-[calc(100vw-16px)] rounded-xl border border-slate-300 bg-white p-3 text-slate-800 shadow-2xl"
            style={{ left: filterPosition.left, top: filterPosition.top }}
            role="dialog"
            aria-label={`${columns.find((column) => column.key === openColumnFilter)?.label} 필터`}
          >
            <div className="mb-2 flex items-center justify-between gap-2">
              <strong className="text-sm">{columns.find((column) => column.key === openColumnFilter)?.label} 필터</strong>
              <button type="button" onClick={() => { setOpenColumnFilter(null); setFilterPosition(null); }} className="rounded px-2 py-1 text-xs hover:bg-slate-100">✕</button>
            </div>
            <div className="mb-2 flex gap-2">
              <button type="button" onClick={() => requestColumnSort(openColumnFilter)} className="rounded border border-slate-300 px-2 py-1.5 text-xs hover:bg-slate-50">오름차순 / 내림차순</button>
              <button type="button" onClick={() => {
                const key = openColumnFilter;
                setSelectedValues((old) => { const next = { ...old }; delete next[key]; return next; });
                setColumnFilters((old) => ({ ...old, [key]: "" }));
              }} className="rounded border border-slate-300 px-2 py-1.5 text-xs hover:bg-slate-50">이 열 초기화</button>
            </div>
            <input
              value={columnFilters[openColumnFilter]}
              onChange={(event) => setColumnFilters((old) => ({ ...old, [openColumnFilter]: event.target.value }))}
              placeholder="이 열에서 포함할 텍스트 검색"
              aria-label="열 포함 검색"
              className="mb-2 w-full rounded border border-slate-300 px-2 py-2 text-xs outline-none focus:border-blue-500"
            />
            <input
              value={columnSearch}
              onChange={(event) => setColumnSearch(event.target.value)}
              placeholder="아래 값 목록에서 찾기"
              aria-label="값 목록 검색"
              className="mb-2 w-full rounded border border-slate-300 px-2 py-2 text-xs outline-none focus:border-blue-500"
            />
            <div className="mb-2 flex items-center justify-between text-xs text-slate-600">
              <span>복수 선택 가능 · {filterOptions.length.toLocaleString("ko-KR")}개 값</span>
              <button type="button" onClick={() => { const key = openColumnFilter; setSelectedValues((old) => { const next = { ...old }; delete next[key]; return next; }); }} className="font-bold text-blue-700 hover:underline">모두 표시</button>
            </div>
            <div className="max-h-[210px] overflow-y-auto rounded border border-slate-200">
              {filterOptions.filter((value) => drillTextMatches(value, columnSearch)).slice(0, 500).map((value) => (
                <label key={value} className="flex cursor-pointer items-center gap-2 border-b border-slate-100 px-2 py-1.5 text-xs hover:bg-blue-50">
                  <input
                    type="checkbox"
                    checked={selectedValues[openColumnFilter]?.length ? selectedValues[openColumnFilter]!.includes(value) : false}
                    onChange={() => toggleColumnValue(openColumnFilter, value)}
                    className="h-4 w-4 rounded border-slate-300 accent-blue-600"
                  />
                  <span className="break-all">{value || "(빈 값)"}</span>
                </label>
              ))}
              {!filterOptions.some((value) => drillTextMatches(value, columnSearch)) && <p className="p-3 text-xs text-slate-500">일치하는 값이 없습니다.</p>}
            </div>
            {filterOptions.length > 500 && <p className="mt-1 text-[11px] text-slate-500">값 목록은 최대 500개 표시됩니다. 검색으로 다른 값도 찾을 수 있어요.</p>}
            <div className="mt-3 flex justify-end">
              <button type="button" onClick={() => { setOpenColumnFilter(null); setFilterPosition(null); }} className="rounded bg-blue-600 px-4 py-2 text-xs font-bold text-white hover:bg-blue-700">적용 / 닫기</button>
            </div>
          </div>
        </>, document.body,
      )}

      {itemDrill && (
        <ItemDrillModal
          itemCode={itemDrill.itemCode}
          itemName={itemDrill.itemName}
          rows={itemDrill.rows}
          onClose={() => setItemDrill(null)}
        />
      )}
    </div>
  );
}

function ItemDrillModal({
  itemCode,
  itemName,
  rows,
  onClose,
}: {
  itemCode: string;
  itemName: string;
  rows: SalesRecord[];
  onClose: () => void;
}) {
  const totalSales = sum(rows, "salesAmount");
  const totalQuantity = sum(rows, "quantity");
  const totalCost = sum(rows, "costAmount");
  const totalProfit = sum(rows, "profitAmount");
  const totalProfitRate = weightedProfitRate(rows);
  const excelRows = orderRowsForExcel(rows);

  return (
    <div className="absolute inset-0 z-[60] flex items-center justify-center bg-slate-950/45 p-4">
      <style jsx global>{`
        .order-popup-table,
        .order-popup-table th,
        .order-popup-table td {
          border-color: #d1d5db !important;
        }
      `}</style>
      <div className="flex max-h-[88vh] w-full max-w-[90vw] flex-col rounded-2xl bg-white shadow-2xl ring-1 ring-slate-200">
        <div className="sticky top-0 z-20 flex flex-col gap-3 border-b border-gray-300 bg-white p-5 shadow-sm xl:flex-row xl:items-start xl:justify-between">
          <div className="min-w-0 flex-1">
            <h3 className="text-xl font-bold text-slate-900">
              품목별 전체 거래처 주문내역
            </h3>
            <p className="mt-1 text-sm font-semibold text-slate-700">
              {itemCode} · {itemName}
            </p>
            <p className="mt-2 text-sm text-slate-500">
              총 {rows.length.toLocaleString("ko-KR")}건 · 수량{" "}
              {won(totalQuantity)} · 매출 {won(totalSales)}원 · 원가{" "}
              {won(totalCost)}원 · 이익 {won(totalProfit)}원 · 이익률{" "}
              {pct(totalProfitRate)}
            </p>
          </div>
          <div className="flex shrink-0 gap-2">
            <button
              type="button"
              onClick={() =>
                exportExcel(
                  excelRows,
                  `${itemCode}_${itemName}_품목별_전체거래처_주문내역`,
                )
              }
              className="rounded-lg bg-emerald-600 px-4 py-2 text-sm font-semibold text-white shadow-sm hover:bg-emerald-700"
            >
              품목별 전체거래처 엑셀 다운로드
            </button>
            <button
              type="button"
              onClick={onClose}
              className="rounded-lg border border-gray-300 bg-white px-4 py-2 text-sm font-semibold text-slate-700 hover:bg-slate-50"
            >
              닫기
            </button>
          </div>
        </div>

        <div className="relative isolate min-h-0 flex-1 overflow-auto bg-white px-5 pb-5 pt-0">
          <table className="order-popup-table w-full min-w-[920px] border-separate border-spacing-0 border border-gray-300 bg-white text-sm">
            <thead className="sticky top-0 z-[80] bg-white shadow-[0_2px_0_0_#e2e8f0]">
              <tr className="bg-white">
                <th className="sticky top-0 z-[80] border border-gray-300 bg-white px-3 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  주문일
                </th>
                <th className="sticky top-0 z-[80] border border-gray-300 bg-white px-3 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  거래처
                </th>
                <th className="sticky top-0 z-[80] border border-gray-300 bg-white px-3 py-2 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  담당자
                </th>
                <th className="sticky top-0 z-[80] border border-gray-300 bg-white px-3 py-2 text-right font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  수량
                </th>
                <th className="sticky top-0 z-[80] border border-gray-300 bg-white px-3 py-2 text-right font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  매출금액
                </th>
                <th className="sticky top-0 z-[80] border border-gray-300 bg-white px-3 py-2 text-right font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  원가금액
                </th>
                <th className="sticky top-0 z-[80] border border-gray-300 bg-white px-3 py-2 text-right font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  이익금액
                </th>
                <th className="sticky top-0 z-[80] border border-gray-300 bg-white px-3 py-2 text-right font-bold shadow-[0_2px_0_0_#e2e8f0]">
                  이익률
                </th>
              </tr>
            </thead>
            <tbody>
              {rows.length === 0 ? (
                <tr>
                  <td
                    colSpan={8}
                    className="border border-gray-300 p-10 text-center text-slate-500"
                  >
                    표시할 품목별 주문내역이 없습니다.
                  </td>
                </tr>
              ) : (
                rows.map((r) => (
                  <tr key={r.id} className="hover:bg-slate-50">
                    <td className="border border-gray-300 px-3 py-2">
                      {r.saleDate}
                    </td>
                    <td className="border border-gray-300 px-3 py-2 font-semibold">
                      {r.storeName}
                    </td>
                    <td className="border border-gray-300 px-3 py-2">
                      {r.manager || "미지정"}
                    </td>
                    <td className="border border-gray-300 px-3 py-2 text-right">
                      {won(r.quantity)}
                    </td>
                    <td className="border border-gray-300 px-3 py-2 text-right text-base font-bold text-slate-900">
                      {won(r.salesAmount)}
                    </td>
                    <td className="border border-gray-300 px-3 py-2 text-right font-semibold text-slate-900">
                      {won(r.costAmount)}
                    </td>
                    <td className="border border-gray-300 px-3 py-2 text-right font-semibold text-slate-900">
                      {won(r.profitAmount)}
                    </td>
                    <td className="border border-gray-300 px-3 py-2 text-right text-slate-900">
                      {pct(r.profitRate)}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

function FilterAmountCard({
  title,
  value,
  tone,
  onClick,
}: {
  title: string;
  value: number | string;
  tone: "mint" | "blue" | "pink" | "yellow" | "green" | "orange";
  onClick?: () => void;
}) {
  const toneClass =
    tone === "mint"
      ? "border-lime-300 bg-lime-100"
      : tone === "blue"
        ? "border-sky-300 bg-sky-100"
        : tone === "pink"
          ? "border-pink-300 bg-pink-100"
          : tone === "yellow"
            ? "border-yellow-300 bg-yellow-100"
            : tone === "orange"
              ? "border-orange-300 bg-orange-100"
              : "border-white bg-white";

  return (
    <button
      type="button"
      onClick={onClick}
      disabled={!onClick}
      className={`rounded-xl border px-3 py-2 text-left shadow-sm ${toneClass} ${onClick ? "cursor-pointer hover:shadow-md" : "cursor-default"}`}
    >
      <p className="text-[13px] font-bold text-black">{title}</p>
      <p className="mt-1 break-all text-right text-[18px] font-bold text-black">
        {typeof value === "number" ? won(value) : value}
      </p>
    </button>
  );
}

function ThCompact({
  children,
  right = false,
  w = "",
  tone = "default",
  rowSpan,
  colSpan,
  top = "top-0",
  className = "",
}: {
  children: React.ReactNode;
  right?: boolean;
  w?: string;
  tone?: "default" | "mint" | "blue" | "pink" | "yellow" | "gray" | "purple" | "green" | "orange";
  rowSpan?: number;
  colSpan?: number;
  top?: string;
  className?: string;
}) {
  const toneClass =
    tone === "mint"
      ? "border-[#E5E7EB] bg-[#F7FCEB] text-black"
      : tone === "blue"
        ? "border-[#E5E7EB] bg-[#F3FAFD] text-black"
        : tone === "pink"
          ? "border-[#E5E7EB] bg-[#FFF7FA] text-black"
          : tone === "yellow"
            ? "border-[#E5E7EB] bg-[#FFFDF2] text-black"
            : tone === "orange"
              ? "border-[#E5E7EB] bg-[#FFF9F3] text-black"
              : "border-[#E5E7EB] bg-white text-black";

  return (
    <th
      rowSpan={rowSpan}
      colSpan={colSpan}
      className={`sticky ${top} z-50 border px-0.5 py-1.5 align-middle text-center text-[14px] font-bold leading-tight whitespace-nowrap break-keep bg-clip-padding ${toneClass} ${w} ${className}`}
    >
      {children}
    </th>
  );
}

function TdCompact({
  children,
  right = false,
  bold = false,
  color = "",
  amount = false,
}: {
  children: React.ReactNode;
  right?: boolean;
  bold?: boolean;
  color?: string;
  amount?: boolean;
}) {
  return (
    <td
      className={`border border-gray-300 bg-white px-0.5 py-1.5 align-middle text-center whitespace-nowrap break-keep ${bold ? "font-semibold" : ""} ${amount ? "text-[11px] font-bold leading-snug text-slate-900" : ""} ${color}`}
    >
      {children}
    </td>
  );
}

function SalesCompare({
  stores,
  sales,
  month,
  date,
}: {
  stores: Store[];
  sales: SalesRecord[];
  month: string;
  date: string;
}) {
  const [search, setSearch] = useState("");
  const [searchDraft, setSearchDraft] = useState("");
  const stMap = storeMap(stores);
  const storeCodes = Array.from(
    new Set([...stores.map((s) => s.code), ...sales.map((s) => s.storeCode)]),
  );
  const rows = storeCodes
    .map((code) => {
      const store = stMap.get(code);
      const current = sales.filter(
        (s) =>
          s.period === "current" &&
          s.storeCode === code &&
          inRange(s.saleDate, monthStart(month), date),
      );
      const prevMonth = sales.filter(
        (s) =>
          s.period === "prevMonth" &&
          s.refMonth === month &&
          s.storeCode === code,
      );
      const prevYear = sales.filter(
        (s) =>
          s.period === "prevYear" &&
          s.refMonth === month &&
          s.storeCode === code,
      );
      const currentSales = sum(current, "salesAmount");
      const prevMonthSales = sum(prevMonth, "salesAmount");
      const prevYearSales = sum(prevYear, "salesAmount");
      return {
        code,
        name:
          store?.name ||
          current[0]?.storeName ||
          prevMonth[0]?.storeName ||
          prevYear[0]?.storeName ||
          "",
        currentSales,
        prevMonthSales,
        prevYearSales,
        prevMonthRate: prevMonthSales
          ? ((currentSales - prevMonthSales) / prevMonthSales) * 100
          : 0,
        prevYearRate: prevYearSales
          ? ((currentSales - prevYearSales) / prevYearSales) * 100
          : 0,
      };
    })
    .filter((r) =>
      `${r.code} ${r.name}`.toLowerCase().includes(search.toLowerCase()),
    );

  const salesCompareExcelRows = rows.map((r) => ({
    거래처코드: r.code,
    거래처명: r.name,
    전년동월: r.prevYearSales,
    전월: r.prevMonthSales,
    당월: r.currentSales,
    "전년동월 대비": pct(r.prevYearRate),
    "전월 대비": pct(r.prevMonthRate),
  }));

  return (
    <div className="rounded-xl border border-gray-300/70 bg-white/80 p-4 shadow-sm backdrop-blur">
      <div className="mb-3 flex flex-col gap-2 lg:flex-row lg:items-center lg:justify-between">
        <div>
          <h2 className="text-lg font-bold text-slate-900">매출비교</h2>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <input
            value={searchDraft}
            onChange={(e) => {
              const value = e.target.value;
              setSearchDraft(value);
              if (!value.trim()) setSearch("");
            }}
            onKeyDown={(e) => {
              if (e.key === "Enter") setSearch(searchDraft.trim());
            }}
            placeholder="거래처코드 / 거래처명 검색"
            className="w-[300px] rounded-xl border border-slate-300 bg-white/80 px-3 py-2 text-sm outline-none focus:border-blue-500 focus:ring-2 focus:ring-blue-100"
          />
          <button
            onClick={() =>
              exportExcel(salesCompareExcelRows, `매출비교_${month}`)
            }
            className="rounded-xl bg-emerald-600 px-4 py-2 text-sm font-semibold text-white shadow-sm hover:bg-emerald-700"
          >
            매출비교 엑셀 다운로드
          </button>
        </div>
      </div>

      <div className="max-h-[68vh] overflow-visible">
        <table className="w-full table-fixed border border-gray-300 text-xs">
          <thead>
            <tr className="bg-slate-100">
              <Th>거래처코드</Th>
              <Th>거래처명</Th>
              <Th right>전년동월</Th>
              <Th right>전월</Th>
              <Th right>당월</Th>
              <Th right>전년동월 대비</Th>
              <Th right>전월 대비</Th>
            </tr>
          </thead>
          <tbody>
            {rows.map((r) => (
              <tr key={r.code}>
                <Td>{r.code}</Td>
                <Td bold>{r.name}</Td>
                <Td right>{won(r.prevYearSales)}</Td>
                <Td right>{won(r.prevMonthSales)}</Td>
                <Td right>{won(r.currentSales)}</Td>
                <Td right>{pct(r.prevYearRate)}</Td>
                <Td right>{pct(r.prevMonthRate)}</Td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function PendingNewStoreEstManagement({
  month,
  stores,
  setStores,
  ests,
  setEsts,
  saveEstsSafely,
  rows,
  setRows,
}: {
  month: string;
  stores: Store[];
  setStores: (v: Store[]) => void;
  ests: EstRecord[];
  setEsts: (v: EstRecord[]) => void;
  saveEstsSafely: (base: EstRecord[], desired: EstRecord[]) => Promise<EstRecord[]>;
  rows: PendingNewStoreEst[];
  setRows: React.Dispatch<React.SetStateAction<PendingNewStoreEst[]>>;
}) {
  const [codeDrafts, setCodeDrafts] = useState<Record<string, string>>({});
  const visibleRows = rows
    .filter((row) => row.month === month)
    .sort((a, b) => a.createdAt.localeCompare(b.createdAt));

  const confirmRow = async (row: PendingNewStoreEst) => {
    const code = norm(codeDrafts[row.id]);
    if (!code) return alert("거래처 코드를 입력해주세요.");
    if (stores.some((store) => norm(store.code) === norm(code))) return alert("이미 등록된 거래처 코드입니다. 기존 거래처와 연결하려면 중복 여부를 먼저 확인해주세요.");
    if (stores.some((store) => normalizeStoreNameKey(store.name) === normalizeStoreNameKey(row.storeName))) return alert("같은 거래처명의 기존 거래처가 있습니다. 중복 여부를 확인해주세요.");
    if (!window.confirm(`${row.storeName}을(를) 거래처 코드 ${code}로 확정할까요?\nEST ${won(row.amount)}도 ${row.month}에 연결됩니다.`)) return;
    const store: Store = {
      code,
      name: row.storeName,
      channel: row.storeType,
      manager: row.manager,
      storeType: row.storeType,
      brand: "",
      status: "거래중",
    };
    const withoutDuplicate = ests.filter((item) => !(item.month === row.month && estCodeKey(item.storeCode) === estCodeKey(code)));
    const desired = [...withoutDuplicate, { storeCode: code, storeName: row.storeName, month: row.month, amount: row.amount }];
    try {
      await saveEstsSafely(ests, desired);
    } catch (error) {
      alert(error instanceof Error ? error.message : "EST 저장에 실패했습니다. 신규 거래처 확정은 보류됩니다.");
      return;
    }
    setStores([...stores, store]);
    setRows((previous) => previous.filter((item) => item.id !== row.id));
    setCodeDrafts((previous) => {
      const next = { ...previous };
      delete next[row.id];
      return next;
    });
    alert("EST 저장이 확인됐습니다. 거래처 기준정보 저장도 확인해주세요.");
  };

  const deleteRow = (row: PendingNewStoreEst) => {
    if (!window.confirm(`${row.storeName} 신규 EST 신청을 삭제할까요?`)) return;
    setRows((previous) => previous.filter((item) => item.id !== row.id));
  };

  return (
    <div className="rounded-2xl border border-emerald-200 bg-white shadow-sm">
      <div className="border-b border-emerald-200 bg-emerald-50 px-5 py-4">
        <h2 className="text-base font-black text-slate-900">신규 거래처 EST 관리</h2>
        <p className="mt-1 text-xs font-semibold text-slate-500">담당자가 입력한 내용을 확인하고 실제 거래처 코드를 넣어 확정하세요. · {month}</p>
      </div>
      <div className="overflow-auto">
        <table className="w-full min-w-[980px] border-separate border-spacing-0 text-center text-xs">
          <thead><tr>
            <th className="sticky top-0 border border-slate-300 bg-slate-100 px-3 py-2">담당자</th>
            <th className="sticky top-0 border border-slate-300 bg-slate-100 px-3 py-2">매장/비매장</th>
            <th className="sticky top-0 border border-slate-300 bg-slate-100 px-3 py-2">거래처명</th>
            <th className="sticky top-0 border border-slate-300 bg-slate-100 px-3 py-2">EST 금액</th>
            <th className="sticky top-0 border border-slate-300 bg-slate-100 px-3 py-2">입력일시</th>
            <th className="sticky top-0 border border-emerald-300 bg-emerald-50 px-3 py-2">거래처 코드</th>
            <th className="sticky top-0 border border-slate-300 bg-slate-100 px-3 py-2">처리</th>
          </tr></thead>
          <tbody>
            {visibleRows.map((row) => (
              <tr key={row.id} className="hover:bg-emerald-50/40">
                <td className="border border-slate-300 px-3 py-2 font-black">{row.manager}</td>
                <td className="border border-slate-300 px-3 py-2 font-bold">{row.storeType}</td>
                <td className="border border-slate-300 px-3 py-2 text-left font-bold">{row.storeName}</td>
                <td className="border border-slate-300 px-3 py-2 text-right font-black">{won(row.amount)}</td>
                <td className="border border-slate-300 px-3 py-2">{row.createdAt ? new Date(row.createdAt).toLocaleString("ko-KR") : "-"}</td>
                <td className="border border-emerald-300 bg-emerald-50/40 px-3 py-2"><input value={codeDrafts[row.id] || ""} onChange={(e) => setCodeDrafts((previous) => ({ ...previous, [row.id]: e.target.value }))} placeholder="거래처 코드 입력" className="h-9 w-full rounded-lg border border-slate-300 bg-white px-3 font-bold outline-none focus:border-emerald-500" /></td>
                <td className="border border-slate-300 px-3 py-2"><div className="flex justify-center gap-2"><button type="button" onClick={() => confirmRow(row)} className="rounded-lg bg-emerald-600 px-3 py-2 font-extrabold text-white hover:bg-emerald-700">확정</button><button type="button" onClick={() => deleteRow(row)} className="rounded-lg border border-rose-300 bg-white px-3 py-2 font-extrabold text-rose-700 hover:bg-rose-50">삭제</button></div></td>
              </tr>
            ))}
            {!visibleRows.length && <tr><td colSpan={7} className="border border-slate-300 p-10 text-slate-500">{month}에 등록된 신규 거래처 EST가 없습니다.</td></tr>}
          </tbody>
          {visibleRows.length > 0 && <tfoot><tr className="bg-slate-100 font-black"><td colSpan={3} className="border border-slate-300 px-3 py-2 text-left">미확정 {visibleRows.length.toLocaleString("ko-KR")}건</td><td className="border border-slate-300 px-3 py-2 text-right text-emerald-700">{won(visibleRows.reduce((total, row) => total + row.amount, 0))}</td><td colSpan={3} className="border border-slate-300 px-3 py-2" /></tr></tfoot>}
        </table>
      </div>
    </div>
  );
}

function MonthStartManagement({
  onChallengeManage,
  challengePanel,
  stores,
  setStores,
  sales,
  setSales,
  salesActions,
  targets,
  setTargets,
  ests,
  setEsts,
  saveEstsSafely,
  month,
  date,
  timeConfigs,
  setTimeConfigs,
  codeMappings,
  setCodeMappings,
  totalStoreMasterCodes,
  setTotalStoreMasterCodes,
  itemMasters,
  setItemMasters,
  managerConfigs,
  setManagerConfigs,
  managerAliases,
  setManagerAliases,
  pendingNewStoreEsts,
  setPendingNewStoreEsts,
  notificationBusy,
  onSendUpdateNotification,
}: {
  onChallengeManage: (selected: boolean) => void;
  challengePanel: React.ReactNode;
  stores: Store[];
  setStores: (v: Store[]) => void;
  sales: SalesRecord[];
  setSales: React.Dispatch<React.SetStateAction<SalesRecord[]>>;
  salesActions: SalesStorageActions;
  targets: TargetRecord[];
  setTargets: (v: TargetRecord[]) => void;
  ests: EstRecord[];
  setEsts: (v: EstRecord[]) => void;
  saveEstsSafely: (base: EstRecord[], desired: EstRecord[]) => Promise<EstRecord[]>;
  month: string;
  date: string;
  timeConfigs: TimeConfig[];
  setTimeConfigs: (v: TimeConfig[]) => void;
  codeMappings: StoreCodeMapping[];
  setCodeMappings: React.Dispatch<React.SetStateAction<StoreCodeMapping[]>>;
  totalStoreMasterCodes: string[];
  setTotalStoreMasterCodes: React.Dispatch<React.SetStateAction<string[]>>;
  itemMasters: ItemMasterRecord[];
  setItemMasters: React.Dispatch<React.SetStateAction<ItemMasterRecord[]>>;
  managerConfigs: ManagerConfig[];
  setManagerConfigs: React.Dispatch<React.SetStateAction<ManagerConfig[]>>;
  managerAliases: ManagerAlias[];
  setManagerAliases: React.Dispatch<React.SetStateAction<ManagerAlias[]>>;
  pendingNewStoreEsts: PendingNewStoreEst[];
  setPendingNewStoreEsts: React.Dispatch<React.SetStateAction<PendingNewStoreEst[]>>;
  notificationBusy: boolean;
  onSendUpdateNotification: () => Promise<void>;
}) {
  const [tab, setTab] = useState<MonthStartTab>("기준정보");
  const [validationTab, setValidationTab] = useState<"매출 정합성 검사" | "이익금액 검증표">("매출 정합성 검사");
  const [businessDayDirty, setBusinessDayDirty] = useState(false);
  const changeMonthTab = (next: MonthStartTab) => {
    if (next === tab) return;
    if (tab === "영업일 설정" && businessDayDirty &&
      !window.confirm("영업일 설정을 저장하지 않았습니다. 변경사항을 버리고 이동할까요?")) return;
    setBusinessDayDirty(false);
    setTab(next);
    onChallengeManage(false);
  };

  // 읽기 전용: 공유 저장소에서 불러온 저장 완료 EST만 엑셀로 내보냅니다.
  const downloadAllEsts = () => {
    const monthEsts = ests.filter((row) => row.month === month);
    const monthPending = pendingNewStoreEsts.filter((row) => row.month === month);
    if (!monthEsts.length && !monthPending.length) {
      alert(`${month}에 저장된 EST가 없습니다.`);
      return;
    }

    const masterByCode = new Map(stores.map((store) => [norm(store.code), store]));
    const details = monthEsts.map((est) => {
      const store = masterByCode.get(norm(est.storeCode));
      return {
        "기준월": month,
        "담당자": normalizeManagerCode(store?.manager) || "미지정",
        "매장구분": estStoreClassification(store) || "미지정",
        "거래처코드": norm(est.storeCode),
        "거래처명": norm(store?.name) || norm(est.storeName),
        "브랜드": norm(store?.brand),
        "거래상태": norm(store?.status) || "미등록",
        "EST 금액": Number(est.amount || 0),
      };
    }).sort((a, b) => a["담당자"].localeCompare(b["담당자"], "ko-KR") || a["거래처명"].localeCompare(b["거래처명"], "ko-KR"));

    const pendingDetails = monthPending.map((row) => ({
      "기준월": month,
      "담당자": normalizeManagerCode(row.manager) || "미지정",
      "매장구분": norm(row.storeType) || "미지정",
      "거래처명": norm(row.storeName),
      "EST 금액": Number(row.amount || 0),
      "등록일시": norm(row.createdAt),
    })).sort((a, b) => a["담당자"].localeCompare(b["담당자"], "ko-KR") || a["거래처명"].localeCompare(b["거래처명"], "ko-KR"));

    const grouped = new Map<string, { manager: string; storeType: string; count: number; amount: number }>();
    const addSummary = (manager: string, storeType: string, amount: number) => {
      const key = `${manager}::${storeType}`;
      const current = grouped.get(key) || { manager, storeType, count: 0, amount: 0 };
      current.count += 1;
      current.amount += amount;
      grouped.set(key, current);
    };
    details.forEach((row) => addSummary(row["담당자"], row["매장구분"], row["EST 금액"]));
    pendingDetails.forEach((row) => addSummary(row["담당자"], row["매장구분"], row["EST 금액"]));
    const summary = [...grouped.values()]
      .sort((a, b) => a.manager.localeCompare(b.manager, "ko-KR") || a.storeType.localeCompare(b.storeType, "ko-KR"))
      .map((row) => ({ "기준월": month, "담당자": row.manager, "매장구분": row.storeType, "건수": row.count, "EST 합계": row.amount }));
    summary.push({
      "기준월": month,
      "담당자": "전체 합계",
      "매장구분": "매장+비매장+미분류",
      "건수": details.length + pendingDetails.length,
      "EST 합계": details.reduce((sum, row) => sum + row["EST 금액"], 0) + pendingDetails.reduce((sum, row) => sum + row["EST 금액"], 0),
    });

    const workbook = XLSX.utils.book_new();
    const append = (rows: Record<string, string | number>[], name: string, headers: string[]) => {
      const sheet = XLSX.utils.json_to_sheet(rows, { header: headers });
      sheet["!cols"] = headers.map((header) => ({ wch: header.includes("거래처명") ? 34 : header.includes("브랜드") ? 26 : header.includes("일시") ? 24 : 17 }));
      XLSX.utils.book_append_sheet(workbook, sheet, name);
    };
    append(summary, "담당자별 합계", ["기준월", "담당자", "매장구분", "건수", "EST 합계"]);
    append(details, "거래처별 EST", ["기준월", "담당자", "매장구분", "거래처코드", "거래처명", "브랜드", "거래상태", "EST 금액"]);
    append(pendingDetails, "신규 미확정 EST", ["기준월", "담당자", "매장구분", "거래처명", "EST 금액", "등록일시"]);
    XLSX.writeFile(workbook, `SalesReport_EST_전체_${month}.xlsx`);
  };

  return (
    <div className="flex min-h-0 flex-1 flex-col space-y-3 overflow-hidden pb-12">
      <div className="shrink-0 bg-white px-1 pb-1">
        <div className="flex min-w-max items-center gap-2 overflow-x-auto rounded-xl border border-slate-200 bg-slate-50 p-1.5">
          {MONTH_TABS.map((t) => (
            <button
              key={t}
              onClick={() => changeMonthTab(t)}
              className={`rounded-lg px-4 py-2 text-sm font-bold transition ${
                tab === t
                  ? "bg-blue-600 text-white shadow-sm"
                  : "bg-white text-slate-600 hover:bg-blue-50 hover:text-blue-700"
              }`}
            >
              {t}
            </button>
          ))}

          <button
            type="button"
            onClick={downloadAllEsts}
            className="ml-auto shrink-0 rounded-lg border border-emerald-300 bg-emerald-50 px-4 py-2 text-sm font-extrabold text-emerald-800 hover:bg-emerald-100"
            title="현재 기준월에 저장된 모든 담당자의 EST를 엑셀로 다운로드합니다. 저장 전 수정값은 포함되지 않습니다."
          >
            EST 일괄 다운로드 ↓
          </button>
        </div>
      </div>

      {tab === "챌린지 관리" && <div className="min-h-0 flex-1 overflow-auto">{challengePanel}</div>}
      {tab === "신규 거래처 EST" && (
        <div className="min-h-0 flex-1 overflow-auto pb-24 pr-2">
          <PendingNewStoreEstManagement
            month={month}
            stores={stores}
            setStores={setStores}
            ests={ests}
            setEsts={setEsts}
            saveEstsSafely={saveEstsSafely}
            rows={pendingNewStoreEsts}
            setRows={setPendingNewStoreEsts}
          />
        </div>
      )}

      {tab === "거래처 리스트" && (
        <div className="min-h-0 flex-1 overflow-auto pb-24 pr-2">
          <StoreListManagement
            section="list"
            stores={stores}
            setStores={setStores}
            sales={sales}
            month={month}
            codeMappings={codeMappings}
            setCodeMappings={setCodeMappings}
            totalStoreMasterCodes={totalStoreMasterCodes}
            setTotalStoreMasterCodes={setTotalStoreMasterCodes}
            managerConfigs={managerConfigs}
            setManagerConfigs={setManagerConfigs}
          />
        </div>
      )}
      {tab === "기준정보" && (
        <div className="min-h-0 flex-1 overflow-auto pb-24 pr-2">
          <StoreListManagement
            section="reference"
            stores={stores}
            setStores={setStores}
            sales={sales}
            month={month}
            codeMappings={codeMappings}
            setCodeMappings={setCodeMappings}
            totalStoreMasterCodes={totalStoreMasterCodes}
            setTotalStoreMasterCodes={setTotalStoreMasterCodes}
            managerConfigs={managerConfigs}
            setManagerConfigs={setManagerConfigs}
            itemMasters={itemMasters}
            setItemMasters={setItemMasters}
          />
        </div>
      )}
      {tab === "업로드 관리" && (
        <div className="min-h-0 flex-1 overflow-auto pb-24 pr-2">
          <div className="mb-3 grid gap-2 md:grid-cols-3">
            {[
              { label: "당월 데이터", rows: sales.filter((row) => row.period === "current" && row.saleDate.slice(0, 7) === month) },
              { label: "전월 데이터", rows: sales.filter((row) => row.period === "prevMonth" && row.refMonth === month) },
              { label: "전년동월 데이터", rows: sales.filter((row) => row.period === "prevYear" && row.refMonth === month) },
            ].map((card) => {
              const dates = card.rows.map((row) => row.saleDate).filter(Boolean).sort();
              return <div key={card.label} className="rounded-xl border border-slate-200 bg-white p-3 shadow-sm"><div className="text-xs font-black text-slate-800">{card.label}</div><div className="mt-2 text-xl font-black text-blue-600">{card.rows.length.toLocaleString("ko-KR")}건</div><div className="mt-1 text-[10px] font-semibold text-slate-500">{dates.length ? `${dates[0]} ~ ${dates[dates.length - 1]}` : "업로드 데이터 없음"}</div></div>;
            })}
          </div>
          <div className="mb-3 flex items-center justify-between gap-4 rounded-xl border border-orange-200 bg-orange-50 px-4 py-3">
            <div>
              <div className="text-sm font-extrabold text-slate-900">오늘 매출 업데이트 완료</div>
              <div className="mt-1 text-xs font-semibold text-slate-500">모든 업로드가 끝난 뒤 한 번만 눌러 PC·모바일 구독자에게 알림을 보냅니다.</div>
            </div>
            <button
              type="button"
              disabled={notificationBusy}
              onClick={onSendUpdateNotification}
              className="shrink-0 rounded-xl bg-orange-500 px-4 py-2.5 text-sm font-extrabold text-white shadow-sm hover:bg-orange-600 disabled:opacity-50"
            >
              업데이트 완료 알림 보내기
            </button>
          </div>
          <UploadPage
            stores={stores}
            setStores={setStores}
            sales={sales}
            setSales={setSales}
            salesActions={salesActions}
            month={month}
            date={date}
            timeConfigs={timeConfigs}
            setTimeConfigs={setTimeConfigs}
            itemMasters={itemMasters}
            setItemMasters={setItemMasters}
            ests={ests}
            setEsts={setEsts}
            saveEstsSafely={saveEstsSafely}
            codeMappings={codeMappings}
            managerAliases={managerAliases}
            setManagerAliases={setManagerAliases}
            managerConfigs={managerConfigs}
            setManagerConfigs={setManagerConfigs}
          />
        </div>
      )}
      {tab === "영업일 설정" && (
        <div className="min-h-0 flex-1 overflow-auto pb-24 pr-2">
          <BusinessDaySettings month={month} timeConfigs={timeConfigs} setTimeConfigs={setTimeConfigs} onDirtyChange={setBusinessDayDirty} />
        </div>
      )}

      {tab === "데이터 검증" && (
        <>
          <div className="flex shrink-0 gap-2 rounded-xl border border-slate-200 bg-slate-50 p-1.5">
            {(["매출 정합성 검사", "이익금액 검증표"] as const).map(t => <button key={t} type="button" onClick={() => setValidationTab(t)} className={`rounded-lg px-4 py-2 text-xs font-bold ${validationTab === t ? "bg-blue-600 text-white" : "bg-white text-slate-700"}`}>{t}</button>)}
          </div>
          <div className="min-h-0 flex-1 overflow-auto pb-24 pr-2">
            {validationTab === "이익금액 검증표" ? <ProfitValidationPanel sales={sales} month={month} date={date} /> : <SalesReconciliationPanel sales={sales} stores={stores} month={month} date={date} />}
          </div>
        </>
      )}
    </div>
  );
}


// 읽기 전용: 대시보드 상단(전체 행)과 매출 비교 요약(매장/비매장 행)의 집계 차이를 조사합니다.
// 월초관리 자체가 관리자 로그인 시에만 렌더링되므로 일반 사용자 화면에는 표시되지 않습니다.
function SalesReconciliationPanel({ sales, stores, month, date }: { sales: SalesRecord[]; stores: Store[]; month: string; date: string }) {
  const [filter, setFilter] = useState("");
  const [retry, setRetry] = useState(0);
  const [lookup, setLookup] = useState<{ month: string; rows: SalesRecord[]; state: "loading" | "done" | "error"; error?: string }>({ month, rows: [], state: "loading" });
  const hasSelectedMonthSales = sales.some((row) => row.period === "current" && inRange(row.saleDate, monthStart(month), monthEnd(month)));
  useEffect(() => {
    if (hasSelectedMonthSales) return;
    let cancelled = false;
    setLookup({ month, rows: [], state: "loading" });
    // 기존 매출 조회 API를 GET으로만 호출하며, 저장/업로드/삭제 요청은 전혀 하지 않습니다.
    loadV3SalesPeriod(month, "current")
      .then((result) => {
        if (!cancelled) setLookup({ month, rows: result.records, state: "done" });
      })
      .catch((error) => {
        if (!cancelled) setLookup({ month, rows: [], state: "error", error: error instanceof Error ? error.message : String(error) });
      });
    return () => { cancelled = true; };
  }, [month, hasSelectedMonthSales, retry]);
  const selectedSales = hasSelectedMonthSales ? sales : lookup.month === month && lookup.state === "done" ? lookup.rows : [];
  const hasLoadedRows = selectedSales.some((row) => row.period === "current" && inRange(row.saleDate, monthStart(month), monthEnd(month)));
  const start = monthStart(month);
  const end = monthEnd(month);
  const classify = (row: SalesRecord): "매장" | "비매장" | "미분류" => {
    const storeType = norm(row.storeType).trim();
    const channel = norm(row.channel).trim();
    if (storeType === "매장" || storeType === "비매장") return storeType;
    if (channel === "매장" || channel === "비매장") return channel;
    return "미분류";
  };
  const currentRows = selectedSales.filter((row) => row.period === "current" && inRange(row.saleDate, start, date));
  const fullRows = selectedSales.filter((row) => row.period === "current" && inRange(row.saleDate, start, end));
  const missingCurrent = currentRows.filter((row) => classify(row) === "미분류");
  const missingFull = fullRows.filter((row) => classify(row) === "미분류");
  const totalCurrent = sum(currentRows, "salesAmount");
  const totalFull = sum(fullRows, "salesAmount");
  const classifiedCurrent = totalCurrent - sum(missingCurrent, "salesAmount");
  const classifiedFull = totalFull - sum(missingFull, "salesAmount");
  const registeredStores = storeMap(stores);
  const groups = new Map<string, { code: string; name: string; manager: string; registeredManager: string; registeredStoreType: string; storeType: string; channel: string; current: number; full: number; count: number }>();
  for (const row of missingFull) {
    const key = row.storeCode || `name:${row.storeName}`;
    const registered = registeredStores.get(row.storeCode);
    const prev = groups.get(key) || { code: row.storeCode || "-", name: row.storeName || "미지정", manager: row.manager || "미지정", registeredManager: registered?.manager || "미등록", registeredStoreType: registered?.storeType || "미등록", storeType: row.storeType || "(빈 값)", channel: row.channel || "(빈 값)", current: 0, full: 0, count: 0 };
    prev.full += Number(row.salesAmount || 0);
    if (inRange(row.saleDate, start, date)) prev.current += Number(row.salesAmount || 0);
    prev.count += 1;
    groups.set(key, prev);
  }
  const details = Array.from(groups.values()).sort((a, b) => Math.abs(b.full) - Math.abs(a.full));
  const query = norm(filter).toLowerCase();
  const visible = query ? details.filter((row) => [row.code, row.name, row.manager, row.registeredManager, row.registeredStoreType, row.storeType, row.channel].some((value) => value.toLowerCase().includes(query))) : details;
  const metrics = [
    { label: "당일까지 전체 매출", value: totalCurrent },
    { label: "당일까지 비교 요약", value: classifiedCurrent },
    { label: "당일까지 차이", value: totalCurrent - classifiedCurrent },
    { label: "당월 전체 매출", value: totalFull },
    { label: "당월 비교 요약", value: classifiedFull },
    { label: "당월 차이", value: totalFull - classifiedFull },
  ];
  return (
    <section className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
      <div className="mb-2 text-base font-black text-slate-900">매출 정합성 검사 · {month}</div>
      <p className="mb-4 text-xs text-slate-500">관리자 조회 전용 · 대시보드와 동일하게 매출 원본의 매장/비매장 구분으로 차이를 계산합니다. 거래처 등록값은 비교 참고용이며 매출 데이터나 집계 기준을 자동 수정하지 않습니다.</p>
      {!hasLoadedRows && (
        <div className="mb-4 rounded-lg border border-amber-200 bg-amber-50 px-4 py-3 text-sm text-amber-900">
          <div className="font-extrabold">{lookup.month !== month || lookup.state === "loading" ? "선택한 월의 매출 데이터를 조회하고 있습니다." : lookup.state === "error" ? "매출 API 조회 실패" : "선택한 월의 매출 데이터를 확인할 수 없습니다."}</div>
          <div className="mt-1 text-xs">{lookup.state === "error" && lookup.month === month ? `오류: ${lookup.error || "알 수 없는 오류"}` : "데이터가 없는 상태의 0원은 정상 집계 결과가 아닙니다. 먼저 대시보드에서도 해당 월 매출이 표시되는지 확인해 주세요."}</div>
          <button type="button" onClick={() => setRetry((value) => value + 1)} className="mt-2 rounded-lg border border-amber-300 bg-white px-3 py-1.5 text-xs font-bold">매출 다시 조회</button>
        </div>
      )}
      <div className="mb-4 grid grid-cols-2 gap-2 lg:grid-cols-3">
        {metrics.map((metric) => (
          <div key={metric.label} className="rounded-lg border border-slate-200 bg-slate-50 p-3">
            <div className="text-xs font-bold text-slate-500">{metric.label}</div>
            <div className={`mt-1 text-lg font-black ${metric.label.includes("차이") && metric.value !== 0 ? "text-amber-700" : "text-slate-900"}`}>{hasLoadedRows ? `${won(metric.value)}원` : "조회 대기"}</div>
          </div>
        ))}
      </div>
      <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
        <div className="text-sm font-extrabold text-slate-800">미분류 거래처 {details.length.toLocaleString("ko-KR")}곳 · {missingFull.length.toLocaleString("ko-KR")}행</div>
        <input aria-label="미분류 거래처 검색" value={filter} onChange={(event) => setFilter(event.target.value)} placeholder="거래처명 · 코드 · 담당자 검색" className="w-64 max-w-full rounded-lg border border-slate-300 px-3 py-2 text-xs" />
      </div>
      <div className="overflow-x-auto rounded-lg border border-slate-200">
        <table className="w-full min-w-[1150px] text-xs">
          <thead className="bg-slate-100 text-slate-700"><tr>{["거래처코드", "거래처명", "원본 담당자", "등록 담당자", "매장구분 원본", "등록 매장구분", "채널 원본", "당일까지 차이", "당월 차이", "행 수"].map((label) => <th key={label} className="border-b border-slate-200 px-3 py-2 text-center">{label}</th>)}</tr></thead>
          <tbody>
            {visible.map((row) => <tr key={row.code + row.name} className="border-b border-slate-100"><td className="px-3 py-2 text-center">{row.code}</td><td className="px-3 py-2">{row.name}</td><td className="px-3 py-2 text-center">{row.manager}</td><td className="px-3 py-2 text-center font-bold text-blue-700">{row.registeredManager}</td><td className="px-3 py-2 text-center">{row.storeType}</td><td className="px-3 py-2 text-center font-bold text-blue-700">{row.registeredStoreType}</td><td className="px-3 py-2 text-center">{row.channel}</td><td className="px-3 py-2 text-right font-bold">{won(row.current)}원</td><td className="px-3 py-2 text-right font-bold">{won(row.full)}원</td><td className="px-3 py-2 text-center">{row.count}</td></tr>)}
            {!visible.length && <tr><td colSpan={10} className="px-3 py-8 text-center text-slate-500">{!hasLoadedRows ? "매출 데이터를 확인한 후 거래처 목록을 표시합니다." : filter ? "검색 결과가 없습니다." : "매장/비매장 미분류 행이 없습니다."}</td></tr>}
          </tbody>
        </table>
      </div>
      <p className="mt-3 text-xs text-slate-500">차이가 0원이어도 분류 누락 행이 상계되었을 수 있으므로 거래처 목록을 함께 확인하세요. 차이가 남는데 미분류 내역이 없다면 다른 집계 원인도 추가 확인해야 합니다.</p>
    </section>
  );
}

function BusinessDaySettings({ month, timeConfigs, setTimeConfigs, onDirtyChange }: {
  month: string;
  timeConfigs: TimeConfig[];
  setTimeConfigs: (v: TimeConfig[]) => void;
  onDirtyChange: (dirty: boolean) => void;
}) {
  const currentConfig = timeConfigs.find((item) => item.month === month);
  const currentWeights = currentConfig?.dayWeights || {};
  const [draftWeights, setDraftWeights] = useState<Record<string, 0 | 0.5 | 1>>(currentWeights);
  const [baseWeights, setBaseWeights] = useState<Record<string, 0 | 0.5 | 1>>(currentWeights);
  const [selectedDate, setSelectedDate] = useState(`${month}-01`);
  const [saving, setSaving] = useState(false);
  const [saveError, setSaveError] = useState("");
  const dirty = JSON.stringify(draftWeights) !== JSON.stringify(baseWeights);

  useEffect(() => { onDirtyChange(dirty); }, [dirty, onDirtyChange]);
  useEffect(() => () => { onDirtyChange(false); }, [onDirtyChange]);

  // 월을 변경할 때만 편집 초안을 초기화합니다. 서버에서 새 데이터가 도착해도
  // 사용자가 아직 저장하지 않은 날짜 변경은 자동으로 없애지 않습니다.
  useEffect(() => {
    const next = timeConfigs.find((item) => item.month === month)?.dayWeights || {};
    setDraftWeights({ ...next });
    setBaseWeights({ ...next });
    setSelectedDate(`${month}-01`);
    setSaveError("");
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [month]);

  useEffect(() => {
    if (dirty || saving) return;
    const remoteWeights = timeConfigs.find((item) => item.month === month)?.dayWeights || {};
    if (JSON.stringify(remoteWeights) !== JSON.stringify(baseWeights)) {
      setDraftWeights({ ...remoteWeights });
      setBaseWeights({ ...remoteWeights });
    }
  }, [timeConfigs, month, dirty, saving, baseWeights]);

  useEffect(() => {
    if (!dirty || saving) return;
    const notifyUnsaved = (event: BeforeUnloadEvent) => {
      event.preventDefault();
      event.returnValue = "";
    };
    window.addEventListener("beforeunload", notifyUnsaved);
    return () => window.removeEventListener("beforeunload", notifyUnsaved);
  }, [dirty, saving]);

  const { y, m } = parseYmd(`${month}-01`);
  const lastDay = new Date(y, m, 0).getDate();
  const firstDay = new Date(y, m - 1, 1).getDay();
  const cells: Array<{ date?: string; day?: number; dow?: number }> = [];
  for (let i = 0; i < firstDay; i += 1) cells.push({});
  for (let day = 1; day <= lastDay; day += 1) {
    const date = `${month}-${String(day).padStart(2, "0")}`;
    cells.push({ date, day, dow: new Date(y, m - 1, day).getDay() });
  }
  while (cells.length % 7 !== 0) cells.push({});

  const effectiveWeight = (date: string) => dayWeight(date, [], draftWeights);
  const selectedIsOverride = Object.prototype.hasOwnProperty.call(draftWeights, selectedDate);
  const selectedWeight = effectiveWeight(selectedDate);

  const updateSelected = (value: 0 | 1 | "default") => {
    setDraftWeights((previous) => {
      const next = { ...previous };
      if (value === "default") delete next[selectedDate];
      else next[selectedDate] = value;
      return next;
    });
    setSaveError("");
  };

  const save = async () => {
    if (saving || !dirty) return;
    setSaving(true);
    setSaveError("");
    try {
      // 다른 사용자가 변경한 월을 옛 초안으로 덮어쓰지 않도록 서버 최신값을 먼저 확인합니다.
      const remote = await loadSharedStateRow<TimeConfig[]>("ablab_time_configs_v14");
      if (!remote || !Array.isArray(remote.data)) {
        throw new Error("기존 영업일 데이터를 확인할 수 없습니다. 저장을 중단했습니다.");
      }
      const remoteMonth = remote.data.find((item) => item.month === month);
      const actualWeights = remoteMonth?.dayWeights || {};
      if (JSON.stringify(actualWeights) !== JSON.stringify(baseWeights)) {
        throw new Error("다른 사용자가 이 달의 영업일을 변경했습니다. 저장하지 않았으니 새로고침 후 다시 확인해 주세요.");
      }
      // 다른 월에 발생한 저장은 유지하고 현재 월만 교체합니다.
      const next: TimeConfig[] = [
        ...remote.data.filter((item) => item.month !== month),
        { month, holidays: remoteMonth?.holidays || [], dayWeights: { ...draftWeights } },
      ];
      await saveSharedState("ablab_time_configs_v14", next);
      const verified = await loadSharedStateRow<TimeConfig[]>("ablab_time_configs_v14");
      const savedMonth = verified?.data?.find((item) => item.month === month);
      if (JSON.stringify(savedMonth?.dayWeights || {}) !== JSON.stringify(draftWeights)) {
        throw new Error("저장 직후 확인한 값이 일치하지 않습니다. 다시 확인해 주세요.");
      }
      setTimeConfigs(verified!.data);
      setBaseWeights({ ...draftWeights });
      alert(`${month} 영업일 설정이 저장되었습니다.`);
    } catch (error) {
      setSaveError(error instanceof Error ? error.message : "영업일 저장에 실패했습니다.");
    } finally {
      setSaving(false);
    }
  };

  const reset = () => {
    if (!window.confirm(`${month}에 직접 설정한 배송 휴무일과 특별 배송일을 모두 초기화할까요? (저장 전까지 반영되지 않습니다.)`)) return;
    setDraftWeights({});
    setSaveError("");
  };

  return (
    <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
      <div className="mb-5 flex flex-wrap items-start justify-between gap-3">
        <div>
          <h2 className="text-xl font-black text-slate-900">영업일 설정</h2>
          <p className="mt-1 text-xs font-semibold text-slate-500">월~토는 기본 1일, 일요일은 기본 0일입니다. 날짜를 선택해 0일/1일로 바꾼 뒤 저장 버튼을 눌러야 반영됩니다.</p>
          {dirty && <p className="mt-2 text-xs font-extrabold text-amber-700">● 저장되지 않은 변경사항이 있습니다.</p>}
          {saveError && <p role="alert" className="mt-2 text-xs font-extrabold text-red-700">{saveError}</p>}
        </div>
        <div className="flex gap-2">
          <button type="button" disabled={saving} onClick={reset} className="rounded-xl border border-slate-300 bg-white px-4 py-2 text-xs font-extrabold text-slate-700 hover:bg-slate-50 disabled:opacity-50">이번 달 초기화</button>
          <button type="button" disabled={saving || !dirty} onClick={save} className="rounded-xl bg-blue-600 px-4 py-2 text-xs font-extrabold text-white shadow-sm hover:bg-blue-700 disabled:opacity-50">{saving ? "저장 확인 중..." : "변경사항 저장"}</button>
        </div>
      </div>
      <div className="grid gap-4 xl:grid-cols-[minmax(0,1fr)_320px]">
        <div className="overflow-hidden rounded-2xl border border-slate-200">
          <div className="flex items-center justify-between border-b border-slate-200 bg-slate-50 px-5 py-3">
            <div className="text-base font-black text-slate-900">{y}년 {String(m).padStart(2, "0")}월</div>
            <div className="flex items-center gap-3 text-[11px] font-bold text-slate-500">
              <span className="inline-flex items-center gap-1"><span className="h-3 w-3 rounded-sm bg-amber-200" />특별 배송 1일</span>
              <span className="inline-flex items-center gap-1"><span className="h-3 w-3 rounded-sm bg-rose-200" />배송 휴무 0일</span>
              <span>무색 = 기본값</span>
            </div>
          </div>
          <div className="grid grid-cols-7 border-b border-slate-200 bg-white text-center text-xs font-black text-slate-600">
            {['일','월','화','수','목','금','토'].map((label, index) => (
              <div key={label} className={`border-r border-slate-200 py-2 last:border-r-0 ${index === 0 ? 'text-rose-600' : index === 6 ? 'text-blue-600' : ''}`}>{label}</div>
            ))}
          </div>
          <div className="grid grid-cols-7">
            {cells.map((cell, index) => {
              if (!cell.date || !cell.day) return <div key={`blank-${index}`} className="h-24 border-b border-r border-slate-100 bg-slate-50/50" />;
              const override = Object.prototype.hasOwnProperty.call(draftWeights, cell.date);
              const weight = effectiveWeight(cell.date);
              const selected = selectedDate === cell.date;
              const background = override ? (weight === 0 ? 'bg-rose-100' : 'bg-amber-100') : 'bg-white';
              return (
                <button key={cell.date} type="button" onClick={() => setSelectedDate(cell.date!)} className={`relative h-24 border-b border-r border-slate-200 p-2 text-left transition hover:bg-blue-50 ${background} ${selected ? 'z-10 ring-2 ring-inset ring-blue-500' : ''}`}>
                  <div className={`text-sm font-black ${cell.dow === 0 ? 'text-rose-600' : cell.dow === 6 ? 'text-blue-600' : 'text-slate-900'}`}>{cell.day}</div>
                  <div className={`mt-3 text-center text-sm font-black ${override && weight === 0 ? 'text-rose-700' : override && weight === 1 ? 'text-amber-700' : 'text-slate-400'}`}>{weight}</div>
                  {override && <div className="mt-1 text-center text-[10px] font-bold text-slate-500">직접 설정</div>}
                </button>
              );
            })}
          </div>
        </div>
        <div className="space-y-3">
          <div className="rounded-2xl border border-slate-200 bg-slate-50 p-4">
            <div className="text-xs font-bold text-slate-500">선택 날짜</div>
            <div className="mt-1 text-lg font-black text-slate-900">{selectedDate}</div>
            <div className="mt-4 grid grid-cols-2 gap-2">
              <button type="button" disabled={saving} onClick={() => updateSelected(0)} className={`rounded-xl border px-3 py-4 text-sm font-black ${selectedIsOverride && selectedWeight === 0 ? 'border-rose-400 bg-rose-100 text-rose-700' : 'border-slate-300 bg-white text-slate-700 hover:bg-rose-50'}`}>0일<br/><span className="text-[11px] font-semibold">휴무</span></button>
              <button type="button" disabled={saving} onClick={() => updateSelected(1)} className={`rounded-xl border px-3 py-4 text-sm font-black ${selectedIsOverride && selectedWeight === 1 ? 'border-amber-400 bg-amber-100 text-amber-800' : 'border-slate-300 bg-white text-slate-700 hover:bg-amber-50'}`}>1일<br/><span className="text-[11px] font-semibold">배송</span></button>
            </div>
            <button type="button" disabled={saving} onClick={() => updateSelected("default")} className="mt-2 w-full rounded-xl border border-slate-300 bg-white px-3 py-2.5 text-xs font-extrabold text-slate-600 hover:bg-slate-100 disabled:opacity-50">설정 해제 · 기본값으로</button>
          </div>
          <div className="rounded-2xl border border-blue-200 bg-blue-50 p-4 text-xs font-semibold leading-6 text-slate-600">
            <div className="mb-1 font-black text-blue-700">계산 기준</div>
            <div>• 월~토 기본값: 1일</div>
            <div>• 일요일 기본값: 0일</div>
            <div>• 공휴일도 배송하는 날은 1일</div>
            <div>• 0일/1일 직접 지정 후 저장 버튼을 눌러야 반영</div>
            <div>• 기존 0.5일 설정은 1일로 계산</div>
            <div>• 저장이 확인된 뒤 총일수·진행일수·잔여일수·TIME GONE에 반영</div>
          </div>
        </div>
      </div>
    </div>
  );
}

function ItemMasterManagement({
  sales,
  itemMasters,
  setItemMasters,
  month,
}: {
  sales: SalesRecord[];
  itemMasters: ItemMasterRecord[];
  setItemMasters?: React.Dispatch<React.SetStateAction<ItemMasterRecord[]>>;
  month: string;
}) {
  const [search, setSearch] = useState("");
  const [selectedCodes, setSelectedCodes] = useState<Set<string>>(new Set());
  const [bulkCategory, setBulkCategory] = useState("");
  const [bulkSupplier, setBulkSupplier] = useState("");
  const [bulkActive, setBulkActive] = useState("");
  const [historyCode, setHistoryCode] = useState<string | null>(null);
  const [includeStopped, setIncludeStopped] = useState(false);
  const [showRemovedItems, setShowRemovedItems] = useState(false);
  const [drafts, setDrafts] = useState<Record<string, { category: string; supplier: string; active: boolean; memo: string }>>({});
  const normalizedSearch = search.trim().toLowerCase();

  const rows = useMemo(() => {
    const byCode = new Map<string, ItemMasterRecord>();
    itemMasters.forEach((item) => {
      const code = norm(item.itemCode);
      if (!code) return;
      byCode.set(code, { ...item, itemCode: code });
    });
    sales.forEach((row) => {
      const code = norm(row.itemCode) || norm(row.itemName);
      if (!code) return;
      const existing = byCode.get(code);
      if (existing) {
        if ((!existing.itemName || existing.itemName === "미지정") && row.itemName) {
          byCode.set(code, { ...existing, itemName: row.itemName });
        }
        return;
      }
      byCode.set(code, {
        itemCode: code,
        itemName: row.itemName || code,
        category: "",
        supplier: "",
        source: "sales",
        firstSeenMonth: row.saleDate?.slice(0, 7) || row.refMonth || month,
        active: true,
      });
    });
    return Array.from(byCode.values())
      .filter((item) => showRemovedItems ? item.hiddenFromManagement === true : !item.hiddenFromManagement)
      .filter((item) => includeStopped || item.active !== false || showRemovedItems)
      .filter((item) => {
        if (!normalizedSearch) return true;
        return [item.itemCode, item.itemName, item.category, item.supplier, item.memo]
          .some((value) => String(value || "").toLowerCase().includes(normalizedSearch));
      })
      // 저장이 필요한 사용 품목 -> 사용 중 -> 중단. 각 그룹 품목코드 순.
      // 중단 품목에 당월 새 출고가 있으면 확인 필요로 올라옵니다.
      .sort((a, b) => {
        const missing = (item: ItemMasterRecord) =>
          !norm(item.category) || norm(item.category) === "미지정" ||
          !norm(item.supplier) || norm(item.supplier) === "미지정";
        const orderedThisMonth = (item: ItemMasterRecord) => sales.some(row =>
          norm(row.itemCode) === norm(item.itemCode) &&
          (row.saleDate || row.refMonth || "").startsWith(month)
        );
        const rank = (item: ItemMasterRecord) =>
          item.active === false ? (orderedThisMonth(item) ? 0 : 2) : missing(item) ? 0 : 1;
        return (includeStopped || showRemovedItems ? 0 : rank(a) - rank(b)) || a.itemCode.localeCompare(b.itemCode, "ko-KR", {numeric: true});
      });
  }, [sales, itemMasters, normalizedSearch, month, includeStopped, showRemovedItems]);
  const orderedThisMonthCodes = useMemo(() => new Set(sales
    .filter(row => (row.saleDate || row.refMonth || "").startsWith(month))
    .map(row => norm(row.itemCode)).filter(Boolean)), [sales, month]);
  const needsReview = (item: ItemMasterRecord) =>
    (item.active === false && orderedThisMonthCodes.has(norm(item.itemCode))) ||
    (item.active !== false && (!norm(item.category) || norm(item.category) === "미지정" ||
      !norm(item.supplier) || norm(item.supplier) === "미지정"));

  const allVisibleSelected = rows.length > 0 && rows.every((row) => selectedCodes.has(row.itemCode));

  function toggleSelected(itemCode: string) {
    setSelectedCodes((previous) => {
      const next = new Set(previous);
      if (next.has(itemCode)) next.delete(itemCode);
      else next.add(itemCode);
      return next;
    });
  }

  function toggleVisibleSelection() {
    setSelectedCodes((previous) => {
      const next = new Set(previous);
      if (allVisibleSelected) rows.forEach((row) => next.delete(row.itemCode));
      else rows.forEach((row) => next.add(row.itemCode));
      return next;
    });
  }

  function baseDraft(row: ItemMasterRecord) {
    return { category: row.category || "", supplier: row.supplier || "", active: row.active !== false, memo: row.memo || "" };
  }
  function updateDraft(itemCode: string, field: "category" | "supplier" | "memo" | "active", value: string | boolean) {
    const row = rows.find(r => r.itemCode === itemCode);
    if (!row) return;
    const base = baseDraft(row);
    const next = { ...(drafts[itemCode] || base), [field]: value };
    const dirty = JSON.stringify(next) !== JSON.stringify(base);
    setDrafts(previous => { const result = {...previous}; if (dirty) result[itemCode] = next; else delete result[itemCode]; return result; });
    setSelectedCodes(previous => { const result = new Set(previous); if (dirty) result.add(itemCode); else result.delete(itemCode); return result; });
  }

  function applyBulkInput() {
    if (!selectedCodes.size) return alert("일괄 입력할 품목을 먼저 선택해주세요.");
    if (!bulkCategory.trim() && !bulkSupplier.trim() && !bulkActive) return alert("카테고리, 매입처 또는 사용 상태를 입력해주세요.");
    setDrafts((previous) => {
      const next = { ...previous };
      selectedCodes.forEach((code) => {
        const row = rows.find(r => r.itemCode === code) || itemMasters.find(r => norm(r.itemCode) === code);
        if (!row) return;
        const current = next[code] || baseDraft(row);
        next[code] = {
          category: bulkCategory.trim() || current.category,
          supplier: bulkSupplier.trim() || current.supplier,
          active: bulkActive ? bulkActive === "사용 중" : current.active,
          memo: current.memo,
        };
      });
      return next;
    });
  }

  function saveSelected() {
    if (!setItemMasters) return alert("품목 저장 기능을 사용할 수 없습니다.");
    if (!selectedCodes.size) return alert("저장할 품목을 먼저 선택해주세요.");
    const visibleMap = new Map(rows.map((row) => [row.itemCode, row]));
    setItemMasters((previous) => {
      const map = new Map(previous.map((item) => [item.itemCode, item]));
      selectedCodes.forEach((code) => {
        const sale = sales.find(r => (norm(r.itemCode) || norm(r.itemName)) === code);
        const row = visibleMap.get(code) || map.get(code) || (sale ? { itemCode: code, itemName: sale.itemName || code, category: "", supplier: "", active: true, source: "sales" as const, firstSeenMonth: sale.saleDate?.slice(0, 7) || sale.refMonth || month } : undefined);
        if (!row) return;
        const draft = drafts[code] || { category: row.category || "", supplier: row.supplier || "", active: row.active !== false, memo: row.memo || "" };
        map.set(code, {
          ...row,
          itemCode: code,
          itemName: row.itemName || code,
          category: draft.category.trim(),
          supplier: draft.supplier.trim(),
          active: draft.active,
          memo: draft.memo,
          memoHistory: draft.memo !== (row.memo || "")
            ? [...(row.memoHistory || []), {memo: draft.memo, changedAt: new Date().toISOString()}]
            : (row.memoHistory || []),
        });
      });
      return Array.from(map.values());
    });
    setDrafts(previous => { const next = {...previous}; selectedCodes.forEach(code => delete next[code]); return next; });
    setSelectedCodes(new Set());
    alert(`선택한 ${selectedCodes.size.toLocaleString("ko-KR")}개 품목을 저장했습니다.`);
  }

  function downloadItemManagementExcel() {
    const date = new Intl.DateTimeFormat("sv-SE", { timeZone: "Asia/Seoul", year: "numeric", month: "2-digit", day: "2-digit" }).format(new Date());
    exportExcel(rows.map(row => ({
      "품목코드": String(row.itemCode),
      "품목명": row.itemName,
      "품목 카테고리": row.category || "",
      "매입처": row.supplier || "",
      "사용 상태": row.active === false ? "중단" : "사용 중",
      "메모": row.memo || "",
    })), `품목관리_${date}`);
  }

  function removeItemFromManagement(code: string) {
    if (!setItemMasters) return;
    const target = rows.find(row => row.itemCode === code);
    if (!target) return;
    if (!window.confirm(`'${target.itemName}' (${code})을 품목 관리 목록에서 삭제할까요?\n\n원본 매출·발주 내역은 삭제되지 않으며 '삭제 항목 보기'에서 복원할 수 있습니다.`)) return;
    setItemMasters(previous => {
      const map = new Map(previous.map(item => [norm(item.itemCode), item]));
      map.set(code, {...(map.get(code) || target), hiddenFromManagement:true});
      return Array.from(map.values());
    });
    setSelectedCodes(previous => {const next=new Set(previous);next.delete(code);return next;});
  }
  function restoreItemToManagement(code:string) {
    if (!setItemMasters) return;
    setItemMasters(previous => previous.map(item => norm(item.itemCode) === code ? {...item,hiddenFromManagement:false} : item));
  }

  return (
    <main className="flex min-h-0 min-w-0 flex-col gap-3 overflow-hidden">
      <div className="rounded-xl border border-slate-300 bg-white p-3 shadow-sm">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="text-sm font-extrabold text-slate-900">품목 기준정보</h2>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button type="button" onClick={downloadItemManagementExcel} className="inline-flex h-8 items-center gap-1.5 rounded-lg border border-emerald-300 bg-emerald-50 px-3 text-xs font-bold text-emerald-700 hover:bg-emerald-100" title="현재 검색 결과의 저장된 품목 정보 다운로드">엑셀 다운로드</button>
            <label className="flex cursor-pointer items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-2 py-1.5 text-[11px] font-bold text-slate-700"><input type="checkbox" checked={includeStopped} onChange={(e)=>{setIncludeStopped(e.target.checked);setShowRemovedItems(false);}}/>사용 중단 포함</label>
            <button type="button" onClick={()=>{setShowRemovedItems(v=>!v);}} className={`rounded-lg border px-2 py-1.5 text-[11px] font-bold ${showRemovedItems?'border-orange-300 bg-orange-50 text-orange-700':'border-slate-300 bg-white text-slate-600'}`}>{showRemovedItems?'일반 목록 보기':'삭제 항목 보기'}</button>
          <input
            value={search}
            onChange={(event) => setSearch(event.target.value)}
            placeholder="품목코드/품목명/카테고리/매입처 검색"
            className="h-8 w-[310px] rounded-lg border border-slate-300 px-3 text-xs outline-none focus:border-blue-500"
          />
          </div>
        </div>
        <div className="mt-3 flex flex-wrap items-end gap-2 rounded-lg bg-slate-50 p-2">
          <span className="mr-1 text-[11px] font-semibold text-slate-600">선택 {selectedCodes.size.toLocaleString("ko-KR")}건 / 검색결과 {rows.length.toLocaleString("ko-KR")}건</span>
          <button type="button" onClick={toggleVisibleSelection} className="h-8 rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold text-slate-700 hover:bg-slate-100">{allVisibleSelected ? "검색결과 선택 해제" : "검색결과 전체 선택"}</button>
          <button type="button" onClick={() => setSelectedCodes(new Set())} className="h-8 rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold text-slate-700 hover:bg-slate-100">선택 초기화</button>
          <span className="mx-1 h-5 w-px bg-slate-300" />
          <label className="text-[11px] font-bold text-slate-600">카테고리<input value={bulkCategory} onChange={(event) => setBulkCategory(event.target.value)} placeholder="일괄 입력" className="ml-2 h-8 w-[150px] rounded-lg border border-slate-300 bg-white px-2 text-xs font-semibold" /></label>
          <label className="text-[11px] font-bold text-slate-600">매입처<input value={bulkSupplier} onChange={(event) => setBulkSupplier(event.target.value)} placeholder="일괄 입력" className="ml-2 h-8 w-[170px] rounded-lg border border-slate-300 bg-white px-2 text-xs font-semibold" /></label>
          <label className="text-[11px] font-bold text-slate-600">사용 상태<select value={bulkActive} onChange={event => setBulkActive(event.target.value)} className="ml-2 h-8 rounded-lg border border-slate-300 bg-white px-2 text-xs font-semibold"><option value="">변경 안 함</option><option value="사용 중">사용 중</option><option value="중단">중단</option></select></label>
          <button type="button" onClick={applyBulkInput} className="h-8 rounded-lg border border-blue-300 bg-blue-50 px-3 text-xs font-bold text-blue-700 hover:bg-blue-100">선택 항목에 적용</button>
          <button type="button" onClick={saveSelected} className="h-8 rounded-lg bg-blue-600 px-4 text-xs font-bold text-white hover:bg-blue-700">선택 항목 일괄 저장</button>
        </div>
      </div>

      <div className="h-[min(70vh,760px)] min-h-[360px] overscroll-contain overflow-auto rounded-xl border border-slate-300 bg-white shadow-sm" tabIndex={0} aria-label="품목 기준정보 스크롤">
        <table className="item-master-settings-table w-full min-w-[1500px] table-fixed border-collapse text-center text-xs">
          <colgroup>
            <col style={{width: "54px"}} />
            <col style={{width: "85px"}} />
            <col style={{width: "420px"}} />
            <col style={{width: "90px"}} />
            <col style={{width: "140px"}} />
            <col style={{width: "112px"}} />
            <col />
            <col style={{width: "76px"}} />
          </colgroup>
          <thead>
            <tr className="bg-slate-100 text-slate-700">
              <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-2 py-2"><input type="checkbox" checked={allVisibleSelected} onChange={toggleVisibleSelection} aria-label="검색 결과 전체 선택" className={`h-4 w-4 cursor-pointer accent-blue-600 ${selectedCodes.size > 0 && !allVisibleSelected ? "appearance-none rounded-sm border border-blue-600 bg-blue-600" : ""}`} /></th>
              <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-1 py-2">품목코드</th>
              <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">품목명</th>
              <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-2 py-2">품목 카테고리</th>
              <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-0.5 py-2 text-[10px]">매입처</th>
              <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-2 py-2">사용 상태</th>
              <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-2 py-2">메모</th>
              <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-1 py-2">관리</th>
            </tr>
          </thead>
          <tbody>
            {rows.map((row) => {
              const draft = drafts[row.itemCode] || { category: row.category || "", supplier: row.supplier || "", active: row.active !== false, memo: row.memo || "" };
              return (
                <tr key={row.itemCode} className="hover:bg-blue-50/40">
                  <td className="border border-slate-300 px-2 py-2"><input type="checkbox" checked={selectedCodes.has(row.itemCode)} onChange={() => toggleSelected(row.itemCode)} aria-label={`${row.itemName} 선택`} /></td>
                  <td className="border border-slate-300 px-3 py-2 text-center font-bold text-slate-900"><div>{row.itemCode}</div>{needsReview(row) ? <span className="text-[10px] font-bold text-amber-700">확인 필요</span> : row.active===false ? <span className="text-[10px] text-slate-500">중단</span> : null}</td>
                  <td className="border border-slate-300 px-3 py-2 text-center font-semibold text-slate-900">{row.itemName}</td>
                  <td className="border border-slate-300 px-2 py-1.5"><input value={draft.category} onChange={(event) => updateDraft(row.itemCode, "category", event.target.value)} placeholder="미지정" className="h-8 w-full min-w-[78px] rounded-lg text-center border border-slate-300 bg-white px-2 text-xs font-semibold outline-none focus:border-blue-500" /></td>
                  <td className="border border-slate-300 px-2 py-1.5"><input value={draft.supplier} onChange={(event) => updateDraft(row.itemCode, "supplier", event.target.value)} placeholder="미지정" className="h-8 w-full min-w-0 rounded-lg text-center border border-slate-300 bg-white px-1 text-xs font-semibold outline-none focus:border-blue-500" /></td>
                  <td className="border border-slate-300 px-2 py-1.5 text-center"><select value={draft.active ? "사용 중" : "중단"} onChange={event=>updateDraft(row.itemCode,"active",event.target.value==="사용 중")} className="h-8 w-full rounded-lg border border-slate-300 bg-white px-2 text-center text-xs font-bold"><option value="사용 중">사용 중</option><option value="중단">중단</option></select></td>
                  <td className="border border-slate-300 px-2 py-1.5 text-center">
                    <div className="flex items-center gap-1">
                      <input value={draft.memo} onChange={event=>updateDraft(row.itemCode,"memo",event.target.value)} placeholder="품목 메모 입력" aria-label={`${row.itemName} 품목 메모`} className="h-8 min-w-0 flex-1 rounded-lg border border-slate-300 bg-white px-2 text-center text-xs outline-none focus:border-blue-500" />
                      <button type="button" aria-label={`${row.itemName} 메모 이력 ${historyCode===row.itemCode?"접기":"펼치기"}`} aria-expanded={historyCode===row.itemCode} title={`메모 이력 (${(row.memoHistory||[]).length}건)`} onClick={()=>setHistoryCode(historyCode===row.itemCode?null:row.itemCode)} className="flex h-8 w-6 shrink-0 items-center justify-center rounded border border-slate-300 bg-slate-50 text-[11px] font-bold text-slate-600 hover:bg-blue-50">{historyCode===row.itemCode?"▲":"▼"}</button>
                    </div>
                    {historyCode === row.itemCode && <div className="mt-1 max-h-28 overflow-y-auto rounded border border-slate-200 bg-slate-50 p-1 text-left text-[10px]"><div className="mb-1 font-bold">메모 이력 ({(row.memoHistory||[]).length}건)</div>{(row.memoHistory||[]).length ? (row.memoHistory||[]).slice().reverse().map((entry,i)=><div key={i} className="border-b border-slate-200 py-1"><span className="font-bold">{entry.changedAt.slice(0,19).replace('T',' ')}</span> · {entry.memo||'(빈 메모)'}</div>) : '이전 메모가 없습니다.'}</div>}
                  </td>
                  <td className="border border-slate-300 px-1 py-1.5 text-center"><button type="button" onClick={()=>showRemovedItems?restoreItemToManagement(row.itemCode):removeItemFromManagement(row.itemCode)} className={`rounded-md border px-2 py-1 text-[11px] font-bold ${showRemovedItems?'border-blue-200 bg-blue-50 text-blue-700':'border-red-200 bg-red-50 text-red-600'}`}>{showRemovedItems?'복원':'삭제'}</button></td>
                </tr>
              );
            })}
            {!rows.length && (
              <tr><td colSpan={8} className="border border-slate-300 p-10 text-center text-slate-500">검색 조건에 해당하는 품목이 없습니다.</td></tr>
            )}
          </tbody>
        </table>
        <div className="flex h-28 items-start justify-center pt-5 text-xs font-semibold text-slate-400">마지막 품목입니다.</div>
      </div>
    </main>
  );
}

function StoreListManagement({
  section,
  stores,
  setStores,
  sales,
  month,
  codeMappings,
  setCodeMappings,
  totalStoreMasterCodes,
  setTotalStoreMasterCodes,
  managerConfigs,
  setManagerConfigs,
  itemMasters,
  setItemMasters,
}: {
  section: "list" | "reference";
  stores: Store[];
  setStores: (v: Store[]) => void;
  sales: SalesRecord[];
  month: string;
  codeMappings: StoreCodeMapping[];
  setCodeMappings: React.Dispatch<React.SetStateAction<StoreCodeMapping[]>>;
  totalStoreMasterCodes: string[];
  setTotalStoreMasterCodes: React.Dispatch<React.SetStateAction<string[]>>;
  managerConfigs: ManagerConfig[];
  setManagerConfigs: React.Dispatch<React.SetStateAction<ManagerConfig[]>>;
  itemMasters?: ItemMasterRecord[];
  setItemMasters?: React.Dispatch<React.SetStateAction<ItemMasterRecord[]>>;
}) {
  type ListTab = "기존거래처 리스트" | "전년동월 리스트" | "총 거래처 리스트" | "기타 관리";
  const [listTab, setListTab] = useState<ListTab>("기존거래처 리스트");
  const [search, setSearch] = useState("");
  const [searchDraft, setSearchDraft] = useState("");
  const [otherTab, setOtherTab] = useState<"담당자 관리" | "브랜드 관리" | "채널 관리" | "거래상태 관리" | "품목 관리">("담당자 관리");
  const [managerSubTab, setManagerSubTab] = useState<"EST 담당자 관리" | "거래처 담당자 관리">("EST 담당자 관리");
  const [selectedCodes, setSelectedCodes] = useState<Set<string>>(new Set());
  const [bulkManager, setBulkManager] = useState("");
  const [bulkBrand, setBulkBrand] = useState("");
  const [bulkChannel1, setBulkChannel1] = useState("");
  const [bulkStatus, setBulkStatus] = useState<"" | Store["status"]>("");
  const [newManager, setNewManager] = useState("");
  const [newChannel1, setNewChannel1] = useState("");
  const [brandDrafts, setBrandDrafts] = useState<Record<string, string>>({});
  type BrandUploadPreviewRow = {
    rowNumber: number;
    inputCode: string;
    inputName: string;
    inputBrand: string;
    storeCode: string;
    storeName: string;
    beforeBrand: string;
    afterBrand: string;
    status: "정상" | "미매칭" | "충돌" | "중복" | "건너뜀";
    reason: string;
  };
  const [brandUploadFileName, setBrandUploadFileName] = useState("");
  const [brandUploadPreview, setBrandUploadPreview] = useState<BrandUploadPreviewRow[]>([]);
  const brandUploadInputRef = useRef<HTMLInputElement>(null);
  const [showNewOnly, setShowNewOnly] = useState(false);
  const [historyStoreCode, setHistoryStoreCode] = useState("");
  const [historyCategory, setHistoryCategory] = useState<StoreHistoryEntry["category"]>("일시중단");
  const [historyContent, setHistoryContent] = useState("");
  const [listManagerFilter, setListManagerFilter] = useState("");
  const [listChannelFilter, setListChannelFilter] = useState("");
  const [listStatusFilter, setListStatusFilter] = useState("");
  const [listComparisonFilter, setListComparisonFilter] = useState("");
  const [listEditCode, setListEditCode] = useState("");
  const [listEditDraft, setListEditDraft] = useState<Store | null>(null);
  const [previousCodeDraft, setPreviousCodeDraft] = useState("");
  const [previousNameDraft, setPreviousNameDraft] = useState("");
  const [previousMemoDraft, setPreviousMemoDraft] = useState("");
  const [storeCodeMigrationBusy, setStoreCodeMigrationBusy] = useState("");
  const [manualStoreMigrationOpen, setManualStoreMigrationOpen] = useState(false);
  const [manualMigrationOldCode, setManualMigrationOldCode] = useState("");
  const [manualMigrationCurrentCode, setManualMigrationCurrentCode] = useState("");
  const [referenceMode, setReferenceMode] = useState<"거래처 기준정보" | "EST 담당자 관리" | "품목 관리" | "거래처 코드 관리">("거래처 기준정보");
  const [referenceSelectedCode, setReferenceSelectedCode] = useState("");
  const [referenceDraft, setReferenceDraft] = useState<Store | null>(null);
  const [savedChannel1Options, setSavedChannel1Options] = useLocal<string[]>(
    "month-start-channel1-options-v1",
    ["매장", "비매장"],
  );
  const normalizedSearch = search.trim().toLowerCase();
  const normalizeManager = (value: string) => normalizeManagerCode(value);

  useEffect(() => {
    setListTab(section === "list" ? "기존거래처 리스트" : "기타 관리");
    setSearch("");
    setSearchDraft("");
    setSelectedCodes(new Set());
    setShowNewOnly(false);
    setManagerSubTab("EST 담당자 관리");
    setReferenceMode("거래처 기준정보");
    setReferenceSelectedCode("");
    setReferenceDraft(null);
    setListComparisonFilter("");
    setListEditCode("");
    setListEditDraft(null);
    setPreviousCodeDraft("");
    setPreviousNameDraft("");
    setPreviousMemoDraft("");
    setManualStoreMigrationOpen(false);
    setManualMigrationOldCode("");
    setManualMigrationCurrentCode("");
    setBrandDrafts({});
    setBrandUploadFileName("");
    setBrandUploadPreview([]);
  }, [section]);

  useEffect(() => {
    const hasLegacyStatus = stores.some((store) => String(store.status) === "거래중단" || String(store.status) === "거래중지");
    if (!hasLegacyStatus) return;
    setStores(stores.map((store) => ({
      ...store,
      status: (String(store.status) === "거래중단" || String(store.status) === "거래중지") ? "기타" : normalizeStatus(store.status),
    })));
  }, [stores, setStores]);

  useEffect(() => {
    const hasLegacyChannel = stores.some(
      (store) => store.channel !== "매장" && store.channel !== "비매장",
    );
    if (!hasLegacyChannel) return;
    setStores(
      stores.map((store) => ({
        ...store,
        channel: store.storeType === "매장" ? "매장" : "비매장",
      })),
    );
  }, [stores, setStores]);

  type SalesStoreSummary = {
    code: string;
    name: string;
    channel: string;
    manager: string;
    storeType: string;
    brand: string;
    amount: number;
  };

  const summarize = (rows: SalesRecord[]) => {
    const map = new Map<string, SalesStoreSummary>();
    rows.forEach((row) => {
      const key = `${norm(row.storeCode)}|${normalizeStoreNameKey(row.storeName)}`;
      const saved = stores.find((store) => store.code === row.storeCode);
      const previous = map.get(key) || {
        code: row.storeCode || "-",
        name: row.storeName || row.storeCode || "미지정",
        channel: saved?.channel || row.channel || "미지정",
        manager: saved?.manager || row.manager || "",
        storeType: saved?.storeType || row.storeType || "비매장",
        brand: displayBrand(saved?.brand || row.brand),
        amount: 0,
      };
      previous.amount += Number(row.salesAmount || 0);
      map.set(key, previous);
    });
    return Array.from(map.values());
  };

  const currentRows = useMemo(
    () =>
      summarize(
        sales.filter(
          (row) =>
            row.period === "current" &&
            inRange(row.saleDate, monthStart(month), monthEnd(month)),
        ),
      ),
    [sales, stores, month],
  );

  const prevMonthRows = useMemo(
    () =>
      summarize(
        sales.filter(
          (row) => row.period === "prevMonth" && row.refMonth === month,
        ),
      ),
    [sales, stores, month],
  );

  const prevYearRows = useMemo(
    () =>
      summarize(
        sales.filter(
          (row) => row.period === "prevYear" && row.refMonth === month,
        ),
      ),
    [sales, stores, month],
  );

  // 이전 거래처코드가 현재 코드로 매핑되어 있으면, 그 코드는 더 이상 현재 거래처 마스터가 아닙니다.
  // 매출 이관 완료 여부와 관계없이 oldCode -> currentCode가 다른 모든 매핑을 구 코드로 취급합니다.
  const retiredStoreCodes = useMemo(
    () => new Set(
      codeMappings
        .filter((mapping) => {
          const oldCode = norm(mapping.oldCode);
          const currentCode = norm(mapping.currentCode);
          return Boolean(oldCode && currentCode && oldCode !== currentCode);
        })
        .map((mapping) => norm(mapping.oldCode))
        .filter(Boolean),
    ),
    [codeMappings],
  );

  const existingRows = useMemo(() => {
    const currentByCode = new Map(currentRows.map((row) => [norm(row.code), row]));
    const currentByName = new Map(
      currentRows.map((row) => [normalizeStoreNameKey(row.name), row]),
    );
    const prevByCode = new Map(prevMonthRows.map((row) => [norm(row.code), row]));
    const prevByName = new Map(
      prevMonthRows.map((row) => [normalizeStoreNameKey(row.name), row]),
    );
    const keys = new Set<string>();
    currentRows.forEach((row) => keys.add(`C|${row.code}|${row.name}`));
    prevMonthRows.forEach((row) => keys.add(`P|${row.code}|${row.name}`));

    const result = new Map<string, SalesStoreSummary & {
      currentAmount: number;
      prevAmount: number;
      statusLabel: string;
      note: string;
    }>();

    [...currentRows, ...prevMonthRows].forEach((source) => {
      const currentBySameCode = currentByCode.get(norm(source.code));
      const currentBySameName = currentByName.get(normalizeStoreNameKey(source.name));
      const prevBySameCode = prevByCode.get(norm(source.code));
      const prevBySameName = prevByName.get(normalizeStoreNameKey(source.name));
      const current = currentBySameCode || currentBySameName;
      const prev = prevBySameCode || prevBySameName;
      const canonical = current || prev || source;
      const key = current?.code || prev?.code || source.code || source.name;

      let statusLabel = "동일";
      let note = "당월과 전월의 사업자번호와 거래처명이 같습니다.";
      if (current && !prev) {
        statusLabel = "당월 신규";
        note = "당월에만 존재하는 거래처입니다.";
      } else if (!current && prev) {
        statusLabel = "당월 미거래";
        note = "전월에는 있었지만 당월 매출에는 없습니다.";
      } else if (current && prev) {
        if (norm(current.code) !== norm(prev.code)) {
          statusLabel = "사업자번호 변경";
          note = `전월 ${prev.code} → 당월 ${current.code}`;
        } else if (
          normalizeStoreNameKey(current.name) !== normalizeStoreNameKey(prev.name)
        ) {
          statusLabel = "거래처명 변경";
          note = `전월 ${prev.name} → 당월 ${current.name}`;
        }
      }

      const saved = stores.find((store) =>
        norm(store.code) === norm(canonical.code) ||
        normalizeStoreNameKey(store.name) === normalizeStoreNameKey(canonical.name),
      );
      if (saved?.comparisonResultOverride === "기타") {
        statusLabel = "기타";
        note = saved.comparisonNote?.trim() || saved.memo?.trim() || "사용자가 기타로 분류한 거래처입니다.";
      }

      result.set(key, {
        ...canonical,
        currentAmount: current?.amount || 0,
        prevAmount: prev?.amount || 0,
        statusLabel,
        note,
      });
    });

    // 당월/전월에 매출이 모두 없어도 거래처 마스터에 존재하면 기존거래처 리스트에 유지합니다.
    // 예: 7월 매출 O, 8월/9월 매출 X인 거래처도 "당월·전월 미거래" 상태로 확인할 수 있습니다.
    const existingCodes = new Set(Array.from(result.values()).map((row) => norm(row.code)).filter(Boolean));
    const existingNames = new Set(Array.from(result.values()).map((row) => normalizeStoreNameKey(row.name)).filter(Boolean));
    stores.forEach((store) => {
      const codeKey = norm(store.code);
      if (codeKey && retiredStoreCodes.has(codeKey)) return;
      const nameKey = normalizeStoreNameKey(store.name);
      if ((codeKey && existingCodes.has(codeKey)) || (nameKey && existingNames.has(nameKey))) return;

      result.set(store.code || store.name, {
        code: store.code || "-",
        name: store.name || store.code || "미지정",
        channel: store.channel || "미지정",
        manager: store.manager || "",
        storeType: store.storeType || "비매장",
        brand: displayBrand(store.brand),
        amount: 0,
        currentAmount: 0,
        prevAmount: 0,
        statusLabel: store.comparisonResultOverride === "기타" ? "기타" : "당월·전월 미거래",
        note: store.comparisonResultOverride === "기타"
          ? (store.comparisonNote?.trim() || store.memo?.trim() || "사용자가 기타로 분류한 거래처입니다.")
          : "거래처 마스터에는 존재하지만 당월과 전월 매출이 모두 없습니다.",
      });
      if (codeKey) existingCodes.add(codeKey);
      if (nameKey) existingNames.add(nameKey);
    });

    return Array.from(result.values()).sort((a, b) =>
      a.name.localeCompare(b.name, "ko-KR", { numeric: true }),
    );
  }, [currentRows, prevMonthRows, stores, retiredStoreCodes]);

  const prevYearCompareRows = useMemo(() => {
    const existingByCode = new Map(existingRows.map((row) => [norm(row.code), row]));
    const existingByName = new Map(
      existingRows.map((row) => [normalizeStoreNameKey(row.name), row]),
    );

    return prevYearRows
      .map((row) => {
        const byCode = existingByCode.get(norm(row.code));
        const byName = existingByName.get(normalizeStoreNameKey(row.name));
        const manual = codeMappings.find(
          (mapping) =>
            norm(mapping.oldCode) === norm(row.code) &&
            (!mapping.oldName ||
              normalizeStoreNameKey(mapping.oldName) ===
                normalizeStoreNameKey(row.name)),
        );
        let statusLabel = "기존 리스트에 없음";
        let note = "기존거래처 리스트에 없는 전년동월 거래처입니다.";
        let matchedCode = "";
        let matchedName = "";

        if (manual) {
          statusLabel = "수동 매핑";
          note = "저장된 거래처 코드 매핑이 적용됩니다.";
          matchedCode = manual.currentCode;
          matchedName = manual.currentName;
        } else if (byCode && byName) {
          statusLabel = "일치";
          note = "사업자번호와 거래처명이 모두 같습니다.";
          matchedCode = byCode.code;
          matchedName = byCode.name;
        } else if (byName && !byCode) {
          statusLabel = "사업자번호 다름";
          note = `동일 거래처명 기준: ${row.code} ↔ ${byName.code}`;
          matchedCode = byName.code;
          matchedName = byName.name;
        } else if (byCode && !byName) {
          statusLabel = "거래처명 다름";
          note = `동일 사업자번호 기준: ${row.name} ↔ ${byCode.name}`;
          matchedCode = byCode.code;
          matchedName = byCode.name;
        }

        return { ...row, statusLabel, note, matchedCode, matchedName };
      })
      .sort((a, b) =>
        a.statusLabel.localeCompare(b.statusLabel, "ko-KR") ||
        a.name.localeCompare(b.name, "ko-KR", { numeric: true }),
      );
  }, [prevYearRows, existingRows, codeMappings]);

  const totalRows = useMemo(() => {
    const map = new Map<string, Store>();
    existingRows.forEach((row) => {
      if (retiredStoreCodes.has(norm(row.code))) return;
      const saved = stores.find((store) => store.code === row.code);
      map.set(row.code, {
        code: row.code,
        name: row.name,
        channel: saved?.channel || row.channel || "미지정",
        manager: saved ? normalizeManagerCode(saved.manager) : "",
        storeType: saved?.storeType || row.storeType || "비매장",
        brand: saved?.brand && !["미지정", "당월 신규 거래처"].includes(displayBrand(saved.brand)) ? saved.brand : row.name,
        status: normalizeStatus(saved?.status || "거래중"),
        history: saved?.history || [],
        firstSaleMonth: saved?.firstSaleMonth,
        memo: saved?.memo || "",
        comparisonResultOverride: saved?.comparisonResultOverride,
        comparisonNote: saved?.comparisonNote || "",
      });
    });

    prevYearCompareRows.forEach((row) => {
      const targetCode = row.matchedCode || row.code;
      if (retiredStoreCodes.has(norm(targetCode))) return;
      const targetName = row.matchedName || row.name;
      if (map.has(targetCode)) return;
      const saved = stores.find((store) => store.code === targetCode);
      map.set(targetCode, {
        code: targetCode,
        name: targetName,
        channel: saved?.channel || row.channel || "미지정",
        manager: saved ? normalizeManagerCode(saved.manager) : "",
        storeType: saved?.storeType || row.storeType || "비매장",
        brand: saved?.brand && !["미지정", "당월 신규 거래처"].includes(displayBrand(saved.brand)) ? saved.brand : targetName,
        status: normalizeStatus(saved?.status || "거래종료"),
        history: saved?.history || [],
        firstSaleMonth: saved?.firstSaleMonth,
        memo: saved?.memo || "",
        comparisonResultOverride: saved?.comparisonResultOverride,
        comparisonNote: saved?.comparisonNote || "",
      });
    });

    return Array.from(map.values()).sort((a, b) =>
      a.name.localeCompare(b.name, "ko-KR", { numeric: true }),
    );
  }, [existingRows, prevYearCompareRows, stores, retiredStoreCodes]);

  // 매출현황이 월초관리의 "총 거래처 리스트"와 정확히 같은 거래처 기준을 쓰도록
  // 총 거래처 리스트의 사업자번호 스냅샷을 공유 저장소에 동기화합니다.
  useEffect(() => {
    if (section !== "list") return;
    const nextCodes = totalRows
      .map((row) => norm(row.code))
      .filter((code) => Boolean(code) && !retiredStoreCodes.has(code))
      .sort();
    const currentCodes = (totalStoreMasterCodes || []).map((code) => norm(code)).filter(Boolean).sort();
    if (nextCodes.length === currentCodes.length && nextCodes.every((code, index) => code === currentCodes[index])) return;
    setTotalStoreMasterCodes(nextCodes);
  }, [section, totalRows, totalStoreMasterCodes, setTotalStoreMasterCodes, retiredStoreCodes]);

  const comparisonResultOptions = useMemo(
    () => Array.from(new Set(existingRows.map((row) => row.statusLabel))).sort((a, b) => a.localeCompare(b, "ko-KR")),
    [existingRows],
  );
  const visibleExistingRows = existingRows.filter((row) => {
    const searchMatched = `${row.code} ${row.name} ${row.statusLabel} ${row.note}`
      .toLowerCase()
      .includes(normalizedSearch);
    const comparisonMatched = !listComparisonFilter || row.statusLabel === listComparisonFilter;
    const store = stores.find((item) => norm(item.code) === norm(row.code)) || stores.find((item) => normalizeStoreNameKey(item.name) === normalizeStoreNameKey(row.name));
    const managerMatched = !listManagerFilter || normalizeManager(store?.manager || row.manager) === listManagerFilter;
    const channelMatched = !listChannelFilter || store?.storeType === listChannelFilter || store?.channel === listChannelFilter || row.storeType === listChannelFilter || row.channel === listChannelFilter;
    return searchMatched && comparisonMatched && managerMatched && channelMatched;
  });
  const visiblePrevYearRows = prevYearCompareRows.filter((row) =>
    `${row.code} ${row.name} ${row.statusLabel} ${row.note}`
      .toLowerCase()
      .includes(normalizedSearch),
  );
  const newStoreCodes = new Set(
    existingRows
      .filter((row) => row.statusLabel === "당월 신규")
      .map((row) => row.code),
  );
  const visibleTotalRows = totalRows.filter((row) => {
    if (section !== "reference") {
      const searchMatched = !normalizedSearch || `${row.code} ${row.name} ${row.channel} ${row.manager} ${row.brand} ${row.status}`
        .toLowerCase()
        .includes(normalizedSearch);
      const managerMatched = !listManagerFilter || normalizeManager(row.manager) === listManagerFilter;
      const channelMatched = !listChannelFilter || row.storeType === listChannelFilter || row.channel === listChannelFilter;
      const statusMatched = !listStatusFilter || row.status === listStatusFilter;
      return searchMatched && managerMatched && channelMatched && statusMatched;
    }

    if (!normalizedSearch) return true;
    if (otherTab === "담당자 관리") {
      const manager = normalizeManager(row.manager);
      return normalizedSearch === "미지정"
        ? !manager
        : manager === normalizedSearch.toUpperCase();
    }
    if (otherTab === "브랜드 관리") {
      const brand = displayBrand(row.brand).trim().toLowerCase();
      const isNewStoreSearch = ["신규", "신규거래처", "신규 거래처", "당월 신규 거래처"]
        .includes(normalizedSearch.replace(/\s+/g, " "));
      if (isNewStoreSearch) {
        return newStoreCodes.has(row.code) || brand === "당월 신규 거래처";
      }
      return brand.includes(normalizedSearch);
    }
    if (otherTab === "채널 관리") {
      return row.channel.trim().toLowerCase() === normalizedSearch;
    }
    if (otherTab === "거래상태 관리") {
      const statusAlias = ["거래중지", "거래중단"].includes(normalizedSearch) ? "기타" : normalizedSearch;
      return row.status.trim().toLowerCase() === statusAlias;
    }
    return true;
  });
  const needsReferenceSetup = (row: Store) => {
    if (otherTab === "브랜드 관리") {
      const brand = displayBrand(row.brand).trim();
      return newStoreCodes.has(row.code) || !brand || brand === "당월 신규 거래처" || brand === "미지정";
    }
    if (otherTab === "채널 관리") {
      const channel = row.channel.trim();
      return newStoreCodes.has(row.code) || !channel || channel === "미지정";
    }
    return newStoreCodes.has(row.code) || !row.manager.trim();
  };
  const visibleOtherRows = showNewOnly && (otherTab !== "담당자 관리" || managerSubTab === "거래처 담당자 관리")
    ? visibleTotalRows.filter(needsReferenceSetup)
    : visibleTotalRows;
  const normalizedManagerConfigs = managerConfigs
    .map((config) => ({ ...config, name: normalizeManager(config.name) }))
    .filter((config, index, list) => Boolean(config.name) && list.findIndex((item) => item.name === config.name) === index)
    .sort((a, b) => a.order - b.order || a.name.localeCompare(b.name, "ko-KR"));
  const managerOptions = normalizedManagerConfigs.map((config) => config.name);
  const channel1Options: Channel[] = ["매장", "비매장"];
  const brandOptions = Array.from(
    new Set(totalRows.map((row) => displayBrand(row.brand)).filter(Boolean)),
  ).sort((a, b) => a.localeCompare(b, "ko-KR", { numeric: true }));

  const currentSaleCodes = useMemo(() => new Set(
    sales.filter((row) => row.period === "current" && inRange(row.saleDate, monthStart(month), monthEnd(month)))
      .map((row) => norm(row.storeCode)).filter(Boolean),
  ), [sales, month]);
  const historicalSaleCodes = useMemo(() => new Set(
    sales.filter((row) => row.saleDate && row.saleDate.slice(0, 7) < month)
      .map((row) => norm(row.storeCode)).filter(Boolean),
  ), [sales, month]);
  const savedByCode = useMemo(() => new Map(stores.map((row) => [norm(row.code), row])), [stores]);
  const needsFirstOrderSetup = (row: Store) => {
    const code = norm(row.code);
    const saved = savedByCode.get(code);
    return currentSaleCodes.has(code) && !historicalSaleCodes.has(code) && !normalizeManager(saved?.manager || "") && !saved?.firstSaleMonth;
  };
  const isNewForMonth = (row: Store) =>
    savedByCode.get(norm(row.code))?.firstSaleMonth === month || needsFirstOrderSetup(row);

  const referenceRows = useMemo(() => {
    const q = search.trim().toLowerCase();
    return totalRows.filter((row) => {
      const searchMatched = !q || `${row.code} ${row.name} ${row.manager} ${row.channel} ${row.storeType} ${row.brand} ${row.status}`.toLowerCase().includes(q);
      const managerMatched = !listManagerFilter || normalizeManager(row.manager) === listManagerFilter;
      const channelMatched = !listChannelFilter || row.storeType === listChannelFilter || row.channel === listChannelFilter;
      const statusMatched = !listStatusFilter || row.status === listStatusFilter;
      return searchMatched && managerMatched && channelMatched && statusMatched;
    }).sort((a, b) => {
      // 1) First-order stores awaiting setup, 2) active existing/new, 3) other, 4) ended.
      const rank = (row: Store) => needsFirstOrderSetup(row) ? 0 : row.status === "거래중" ? 1 : row.status === "기타" ? 2 : 3;
      return rank(a) - rank(b) || a.name.localeCompare(b.name, "ko-KR", { numeric: true });
    });
  }, [totalRows, search, listManagerFilter, listChannelFilter, listStatusFilter, currentSaleCodes, historicalSaleCodes, savedByCode, month]);

  const selectedReferenceStore =
    totalRows.find((row) => row.code === referenceSelectedCode) || referenceRows[0] || null;

  useEffect(() => {
    if (section !== "reference" || referenceMode !== "거래처 기준정보") return;
    if (!referenceSelectedCode && referenceRows[0]) {
      setReferenceSelectedCode(referenceRows[0].code);
      return;
    }
    if (referenceSelectedCode && !referenceRows.some((row) => row.code === referenceSelectedCode) && referenceRows[0]) {
      setReferenceSelectedCode(referenceRows[0].code);
    }
  }, [section, referenceMode, referenceSelectedCode, referenceRows]);

  useEffect(() => {
    if (section !== "reference" || referenceMode !== "거래처 기준정보") return;
    if (!selectedReferenceStore) {
      setReferenceDraft(null);
      return;
    }
    setReferenceDraft({
      ...selectedReferenceStore,
      brand: selectedReferenceStore.brand && !["미지정", "당월 신규 거래처"].includes(displayBrand(selectedReferenceStore.brand))
        ? selectedReferenceStore.brand
        : selectedReferenceStore.name,
      history: selectedReferenceStore.history || [],
    });
  }, [section, referenceMode, selectedReferenceStore?.code]);

  const [nameHistoryOpen, setNameHistoryOpen] = useState(false);

  function openListStoreEditor(row: typeof existingRows[number]) {
    const saved = stores.find((store) => norm(store.code) === norm(row.code))
      || stores.find((store) => normalizeStoreNameKey(store.name) === normalizeStoreNameKey(row.name));
    const draft: Store = saved ? { ...saved, history: saved.history || [] } : {
      code: row.code,
      name: row.name,
      channel: row.storeType === "매장" ? "매장" : "비매장",
      manager: normalizeManager(row.manager),
      storeType: row.storeType || "비매장",
      brand: row.name,
      status: "거래중",
      history: [],
      memo: "",
    };
    setNameHistoryOpen(false);
    setListEditCode(draft.code);
    setListEditDraft(draft);
    setPreviousCodeDraft("");
    setPreviousNameDraft("");
    setPreviousMemoDraft("");
  }

  function saveListEditDraft() {
    if (!listEditDraft) return;
    const original = stores.find((row) => norm(row.code) === norm(listEditDraft.code));
    const nextName = norm(listEditDraft.name);
    if (!nextName) return alert("거래처명을 입력해주세요.");
    const previousName = norm(original?.name);
    const changedName = Boolean(previousName && previousName !== nextName);
    const nameHistory: StoreHistoryEntry[] = changedName ? [{
      id: `store-name-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      createdAt: new Date().toISOString(),
      category: "기타",
      content: `거래처명 변경: ${previousName} → ${nextName}`,
      author: "관리자",
    }, ...(original?.history || [])] : (original?.history || listEditDraft.history || []);
    const saved: Store = {
      ...listEditDraft,
      name: nextName,
      history: nameHistory,
      manager: normalizeManager(listEditDraft.manager),
      brand: listEditDraft.brand.trim() || listEditDraft.name,
      channel: listEditDraft.storeType === "매장" ? "매장" : "비매장",
      status: normalizeStatus(listEditDraft.status),
      memo: listEditDraft.memo?.trim() || "",
      comparisonNote: listEditDraft.comparisonNote?.trim() || "",
    };
    setStores((prev) => {
      const byCode = prev.some((row) => norm(row.code) === norm(saved.code));
      return byCode ? prev.map((row) => norm(row.code) === norm(saved.code) ? saved : row) : [...prev, saved];
    });
    if (saved.manager && !managerConfigs.some((item) => normalizeManager(item.name) === normalizeManager(saved.manager))) {
      setManagerConfigs((prev) => [...prev, { name: normalizeManager(saved.manager), active: true, order: prev.length + 1, canTarget: false }]);
    }
    setListEditDraft(saved);
    alert(`${saved.name} 기준정보를 저장했습니다.`);
  }

  function addPreviousStoreMapping() {
    if (!listEditDraft) return;
    const oldCode = previousCodeDraft.trim();
    const oldName = previousNameDraft.trim();
    if (!oldCode && !oldName) return alert("이전 사업자번호 또는 이전 거래처명을 입력해주세요.");
    const next: StoreCodeMapping = {
      id: `monthly-map-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      oldCode,
      oldName,
      currentCode: listEditDraft.code,
      currentName: listEditDraft.name,
      memo: previousMemoDraft.trim() || "전년동월 비교용 이전 거래처 정보",
    };
    const withoutDuplicate = codeMappings.filter((mapping) => !(
      norm(mapping.currentCode) === norm(listEditDraft.code) &&
      norm(mapping.oldCode) === norm(oldCode) &&
      normalizeStoreNameKey(mapping.oldName) === normalizeStoreNameKey(oldName)
    ));
    setCodeMappings([...withoutDuplicate, next]);
    setPreviousCodeDraft("");
    setPreviousNameDraft("");
    setPreviousMemoDraft("");
  }

  function deletePreviousStoreMapping(id: string) {
    if (!window.confirm("이 이전 거래처 정보를 삭제할까요?")) return;
    setCodeMappings(codeMappings.filter((mapping) => mapping.id !== id));
  }

  async function migrateStoreSalesBetweenCodes(
    oldCodeInput: string,
    currentCodeInput: string,
    busyKey: string,
  ) {
    const oldCode = norm(oldCodeInput);
    const currentCode = norm(currentCodeInput);
    if (!oldCode) return alert("이관할 기존 거래처코드를 입력해주세요.");
    if (!currentCode) return alert("매출을 받을 현재 거래처코드를 입력해주세요.");
    if (oldCode === currentCode) return alert("기존 거래처코드와 현재 거래처코드가 같습니다.");
    const conflictingMapping = codeMappings.find((mapping) =>
      norm(mapping.oldCode) === oldCode && isConfirmedStoreCodeMigration(mapping) &&
      norm(mapping.currentCode) !== currentCode,
    );
    if (conflictingMapping) return alert(`기존 코드 ${oldCode}는 이미 다른 현재 코드 ${conflictingMapping.currentCode}로 이관 확정되어 있습니다.`);
    if (storeCodeMigrationBusy) return;

    const currentStore = totalRows.find((store) => norm(store.code) === currentCode)
      || stores.find((store) => norm(store.code) === currentCode);
    if (!currentStore) {
      return alert(
        `현재 거래처코드 ${currentCode}가 총 거래처 리스트에 없습니다.\n` +
        "현재 사용할 정상 거래처코드를 먼저 총 거래처 리스트에서 확인해주세요.",
      );
    }

    const oldStore = totalRows.find((store) => norm(store.code) === oldCode)
      || stores.find((store) => norm(store.code) === oldCode);
    const prevMonth = previousMonth(month);
    const prevYearMonth = previousYearMonth(month);
    const confirmed = window.confirm(
      `${oldStore?.name || oldCode} (${oldCode})의 매출을\n` +
      `${currentStore.name} (${currentCode})로 통합할까요?\n\n` +
      `- 당월(${month}) 매출을 현재 코드로 이관합니다.\n` +
      `- 전월(${prevMonth}) 매출과 전년동월(${prevYearMonth}) 매출도 현재 코드로 통합합니다.\n` +
      `- 거래처명은 서로 달라도 이관됩니다.\n` +
      `- 매출일자·품목·수량·단가·매출·이익은 그대로 유지됩니다.\n` +
      `- 거래처코드/거래처명은 현재 코드로 이관하며, 담당자는 월초관리 기준정보를 유지합니다.\n` +
      `- 이관 완료 후 기존 코드는 총 거래처 리스트에서 제거됩니다.`,
    );
    if (!confirmed) return;

    setStoreCodeMigrationBusy(busyKey);
    try {
      const [baseLoaded, prevMonthLoaded, prevYearLoaded] = await Promise.all([
        loadV3SalesForMonth(month, ["current", "prevMonth", "prevYear"]),
        loadV3SalesForMonth(prevMonth, ["current"]),
        loadV3SalesForMonth(prevYearMonth, ["current"]),
      ]);
      if (!baseLoaded.available && !prevMonthLoaded.available && !prevYearLoaded.available) {
        throw new Error("매출 데이터를 불러올 수 없습니다.");
      }

      type MigrationSource = {
        refMonth: string;
        period: PeriodType;
        rows: SalesRecord[];
      };

      const sources: MigrationSource[] = [
        {
          refMonth: month,
          period: "current",
          rows: baseLoaded.records.filter((row) =>
            row.period === "current" && (row.refMonth || row.saleDate.slice(0, 7)) === month,
          ),
        },
        {
          refMonth: month,
          period: "prevMonth",
          rows: baseLoaded.records.filter((row) => row.period === "prevMonth" && row.refMonth === month),
        },
        {
          refMonth: month,
          period: "prevYear",
          rows: baseLoaded.records.filter((row) => row.period === "prevYear" && row.refMonth === month),
        },
        {
          refMonth: prevMonth,
          period: "current",
          rows: prevMonthLoaded.records.filter((row) =>
            row.period === "current" && (row.refMonth || row.saleDate.slice(0, 7)) === prevMonth,
          ),
        },
        {
          refMonth: prevYearMonth,
          period: "current",
          rows: prevYearLoaded.records.filter((row) =>
            row.period === "current" && (row.refMonth || row.saleDate.slice(0, 7)) === prevYearMonth,
          ),
        },
      ];

      // 현재 코드의 최신 일별이익현황 정보를 가장 우선해서 사용합니다.
      const latestCurrentRow = [
        ...baseLoaded.records,
        ...prevMonthLoaded.records,
        ...prevYearLoaded.records,
      ]
        .filter((row) => norm(row.storeCode) === currentCode)
        .sort((a, b) => b.saleDate.localeCompare(a.saleDate))[0];

      const targetStoreName = norm(latestCurrentRow?.storeName) || currentStore.name;
      const targetManager = normalizeManagerCode(currentStore.manager || latestCurrentRow?.manager);
      const targetStoreType = norm(latestCurrentRow?.storeType) || currentStore.storeType;
      const targetChannel = norm(latestCurrentRow?.channel) || targetStoreType || currentStore.channel;
      const targetBrand = displayBrand(currentStore.brand || latestCurrentRow?.brand || currentStore.name);

      let migratedCount = 0;
      const migratedSourceKeys = new Set<string>();

      for (const source of sources) {
        const oldRows = source.rows.filter((row) => norm(row.storeCode) === oldCode);
        if (!oldRows.length) continue;

        const sourceKey = `${source.refMonth}|${source.period}`;
        if (migratedSourceKeys.has(sourceKey)) continue;
        migratedSourceKeys.add(sourceKey);

        const affectedDates = Array.from(new Set(oldRows.map((row) => row.saleDate))).sort();
        for (const saleDate of affectedDates) {
          const dateRows = source.rows
            .filter((row) => row.saleDate === saleDate)
            .map((row) => {
              if (norm(row.storeCode) !== oldCode) return row;
              return {
                ...row,
                id: `${row.period}|${row.refMonth}|${row.saleDate}|${currentCode}|${row.itemCode}|${row.itemName}|migrated-from:${oldCode}:${row.id}`,
                storeCode: currentCode,
                storeName: targetStoreName,
                manager: targetManager,
                storeType: targetStoreType,
                channel: targetChannel,
                brand: targetBrand,
              };
            });

          await replaceV3SalesBatch({
            period: source.period,
            refMonth: source.refMonth,
            fileName: `store-code-migration-${oldCode}-to-${currentCode}`,
            uploadedDates: [saleDate],
            rows: dateRows,
          });
        }
        migratedCount += oldRows.length;
      }

      if (!migratedCount) {
        // 매출은 이미 현재 코드로 정리됐지만 EST만 구 코드로 남은 경우를 지원합니다.
        // 실제 매출이 없다는 이유로 코드 매핑을 누락시키지 않습니다.
        const oldCodeEsts = ests.filter((entry) => norm(entry.storeCode) === oldCode);
        const totalOldEst = oldCodeEsts.reduce((sum, entry) => sum + Number(entry.amount || 0), 0);
        const approved = window.confirm(
          `${oldCode} 코드의 이관 대상 매출 행은 선택한 조회 범위에 없습니다.\n` +
          `구 코드 EST: ${oldCodeEsts.length}건 / ${won(totalOldEst)}원\n\n` +
          `${oldCode} → ${currentCode} 코드 연결을 확정할까요?\n` +
          `확정하면 기존 EST는 현재 거래처로 연결되어 집계되며 원본 금액은 삭제되지 않습니다.\n` +
          `기존 매출의 금액·수량·이익은 변경하지 않습니다.`,
        );
        if (!approved) return;
      }

      setStores((previous) => previous.filter((store) => norm(store.code) !== oldCode));
      setTotalStoreMasterCodes((previous) => {
        const next = new Set((previous || []).map((code) => norm(code)).filter(Boolean));
        next.delete(oldCode);
        next.add(currentCode);
        return Array.from(next).sort();
      });
      // 매출 이관이 완료된 기존 코드는 다시 거래처 목록/매출현황에 나타나지 않도록
      // 이전코드 -> 현재코드 이관 이력을 공유 설정에 남깁니다.
      setCodeMappings((previous) => {
        const withoutObsolete = previous.filter((mapping) =>
          norm(mapping.oldCode) !== oldCode && norm(mapping.currentCode) !== oldCode,
        );
        const migrationMapping: StoreCodeMapping = {
          id: `sales-migration-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
          oldCode,
          oldName: oldStore?.name || oldCode,
          currentCode,
          currentName: targetStoreName || currentStore.name,
          memo: `${migratedCount ? "매출 이관 완료" : "코드 연결 확정"} (${new Date().toISOString()})`,
        };
        return [...withoutObsolete, migrationMapping];
      });
      setSales((previous) => previous.map((row) => {
        if (norm(row.storeCode) !== oldCode) return row;
        const rowMonth = row.refMonth || row.saleDate.slice(0, 7);
        const shouldMigrate =
          (row.period === "current" && [month, prevMonth, prevYearMonth].includes(rowMonth)) ||
          ((row.period === "prevMonth" || row.period === "prevYear") && row.refMonth === month);
        if (!shouldMigrate) return row;
        return {
          ...row,
          id: `${row.period}|${row.refMonth}|${row.saleDate}|${currentCode}|${row.itemCode}|${row.itemName}|migrated-from:${oldCode}:${row.id}`,
          storeCode: currentCode,
          storeName: targetStoreName,
          manager: targetManager,
          storeType: targetStoreType,
          channel: targetChannel,
          brand: targetBrand,
        };
      }));

      if (listEditCode && norm(listEditCode) === oldCode) {
        setListEditCode(currentCode);
        setListEditDraft(currentStore);
      }
      [month, prevMonth, prevYearMonth].forEach(invalidatePriorYearStoreHistory);
      await salesActions.refresh();
      setManualMigrationOldCode("");
      setManualMigrationCurrentCode("");
      setManualStoreMigrationOpen(false);
      alert(
        `${migratedCount.toLocaleString("ko-KR")}개 매출 행을 ${currentCode}로 연결했습니다.\n` +
        `EST는 등록된 코드 이관 이력에 따라 현재 거래처로 합산됩니다.\n` +
        `기존 코드 ${oldCode}는 총 거래처 리스트에서 제거했습니다.`,
      );
    } catch (error) {
      console.error("거래처 코드 매출 이관 실패", error);
      alert(`거래처 코드 매출 이관에 실패했습니다.\n${error instanceof Error ? error.message : String(error)}`);
    } finally {
      setStoreCodeMigrationBusy("");
    }
  }

  async function migratePreviousStoreSalesToCurrent(mapping: StoreCodeMapping) {
    if (!listEditDraft) return;
    await migrateStoreSalesBetweenCodes(mapping.oldCode, listEditDraft.code, mapping.id);
  }

  async function migrateManualStoreSales() {
    await migrateStoreSalesBetweenCodes(
      manualMigrationOldCode,
      manualMigrationCurrentCode,
      "manual-store-code-migration",
    );
  }

  function saveReferenceDraft() {
    if (!referenceDraft) return;
    const saved: Store = {
      ...referenceDraft,
      manager: normalizeManager(referenceDraft.manager),
      brand: referenceDraft.brand.trim() || referenceDraft.name,
      channel: referenceDraft.storeType === "매장" ? "매장" : "비매장",
      status: normalizeStatus(referenceDraft.status),
      history: referenceDraft.history || [],
      firstSaleMonth: referenceDraft.firstSaleMonth || (needsFirstOrderSetup(referenceDraft) ? month : undefined),
    };
    setStores((prev) => {
      const exists = prev.some((row) => row.code === saved.code);
      return exists
        ? prev.map((row) => row.code === saved.code ? saved : row)
        : [...prev, saved];
    });
    if (saved.manager && !managerConfigs.some((item) => normalizeManager(item.name) === normalizeManager(saved.manager))) {
      setManagerConfigs((prev) => [...prev, { name: normalizeManager(saved.manager), active: true, order: prev.length + 1, canTarget: false }]);
    }
    setReferenceDraft(saved);
    alert(`${saved.name} 기준정보를 저장했습니다.`);
  }

  function saveReferenceHistory() {
    if (!referenceDraft || referenceDraft.status !== "기타") return;
    const content = historyContent.trim();
    if (!content) return alert("히스토리 내용을 입력해주세요.");
    const entry: StoreHistoryEntry = {
      id: `store-history-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      createdAt: new Date().toISOString(),
      category: historyCategory,
      content,
      author: referenceDraft.manager || "",
    };
    const saved: Store = { ...referenceDraft, history: [entry, ...(referenceDraft.history || [])] };
    const exists = stores.some((row) => row.code === saved.code);
    setStores(exists
      ? stores.map((row) => row.code === saved.code ? saved : row)
      : [...stores, saved]);
    setReferenceDraft(saved);
    setHistoryContent("");
  }
  const allVisibleSelected =
    visibleOtherRows.length > 0 &&
    visibleOtherRows.every((row) => selectedCodes.has(row.code));

  function toggleSelected(code: string) {
    setSelectedCodes((previous) => {
      const next = new Set(previous);
      if (next.has(code)) next.delete(code);
      else next.add(code);
      return next;
    });
  }

  function toggleVisibleSelection() {
    setSelectedCodes((previous) => {
      const next = new Set(previous);
      if (allVisibleSelected) {
        visibleOtherRows.forEach((row) => next.delete(row.code));
      } else {
        visibleOtherRows.forEach((row) => next.add(row.code));
      }
      return next;
    });
  }

  function applyBulkChange(field: "manager" | "brand" | "channel" | "status") {
    const rawValue = field === "manager"
      ? bulkManager
      : field === "brand"
        ? bulkBrand
        : field === "channel"
          ? bulkChannel1
          : bulkStatus;
    const value = field === "manager" ? normalizeManager(rawValue) : rawValue.trim();
    if (!selectedCodes.size) return alert("수정할 거래처를 먼저 선택해주세요.");
    if (!value) return alert("변경할 값을 선택하거나 입력해주세요.");
    const label = field === "manager" ? "담당자" : field === "brand" ? "브랜드" : field === "channel" ? "채널 1" : "거래상태";
    if (!window.confirm(`선택한 ${selectedCodes.size.toLocaleString("ko-KR")}개 거래처의 ${label}를 '${value}'(으)로 일괄 변경할까요?`)) return;
    const nextStores = totalRows.map((row) => selectedCodes.has(row.code) ? { ...row, [field]: value } : row);
    setStores(nextStores);
    if (field === "manager" && !managerConfigs.some((item) => normalizeManager(item.name) === value)) {
      setManagerConfigs((prev) => [
        ...prev,
        { name: value, active: true, order: prev.length + 1, canTarget: false },
      ]);
    }
    if (field === "channel" && !savedChannel1Options.some((item) => item.toLowerCase() === value.toLowerCase())) {
      setSavedChannel1Options([...savedChannel1Options, value]);
    }
    setSelectedCodes(new Set());
    alert(`${label}를 ${value}(으)로 일괄 변경했습니다.`);
  }

  function updateSingleStoreStatus(code: string, status: Store["status"]) {
    setStores(totalRows.map((row) => row.code === code ? { ...row, status } : row));
    if (status === "기타") setHistoryStoreCode(code);
    else if (historyStoreCode === code) {
      setHistoryStoreCode("");
      setHistoryContent("");
    }
  }

  function saveStoreHistory() {
    const content = historyContent.trim();
    if (!historyStoreCode) return;
    if (!content) return alert("히스토리 내용을 입력해주세요.");
    const target = totalRows.find((row) => row.code === historyStoreCode);
    if (!target || target.status !== "기타") return alert("거래상태가 기타인 거래처만 히스토리를 작성할 수 있습니다.");
    const entry: StoreHistoryEntry = {
      id: `store-history-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      createdAt: new Date().toISOString(),
      category: historyCategory,
      content,
      author: target.manager || "",
    };
    setStores(totalRows.map((row) => row.code === historyStoreCode ? { ...row, history: [entry, ...(row.history || [])] } : row));
    setHistoryContent("");
  }

  function addManager() {
    const value = normalizeManager(newManager);
    if (!value) return alert("추가할 담당자명을 입력해주세요.");
    if (managerOptions.includes(value)) {
      setBulkManager(value);
      setNewManager("");
      return alert("같은 철자의 담당자가 이미 있어 기존 담당자로 선택했습니다.");
    }
    setManagerConfigs((prev) => [
      ...prev,
      { name: value, active: true, order: prev.length + 1, canTarget: false },
    ]);
    setBulkManager(value);
    setNewManager("");
  }

  function updateManagerConfig(name: string, patch: Partial<ManagerConfig>) {
    const normalizedName = normalizeManager(name);
    setManagerConfigs((prev) =>
      prev.map((config) =>
        normalizeManager(config.name) === normalizedName
          ? { ...config, ...patch, name: normalizedName }
          : config,
      ),
    );
  }

  function deleteManagerConfig(name: string) {
    const value = normalizeManager(name);
    if (!value) return;
    const assignedCount = totalRows.filter((row) => normalizeManager(row.manager) === value).length;
    const assignedMessage = assignedCount
      ? `\n현재 ${assignedCount.toLocaleString("ko-KR")}개 거래처의 기준정보에 지정되어 있습니다. 삭제하면 그 거래처의 기준정보 담당자는 미지정으로 변경됩니다.`
      : "";
    if (!window.confirm(`EST 담당자 '${value}'를 삭제할까요?${assignedMessage}`)) return;

    setManagerConfigs((prev) =>
      prev.filter((config) => normalizeManager(config.name) !== value),
    );

    if (assignedCount) {
      setStores((prev) =>
        prev.map((row) =>
          normalizeManager(row.manager) === value ? { ...row, manager: "" } : row,
        ),
      );
    }

    if (bulkManager === value) setBulkManager("");
  }

  function deleteManager() {
    const value = normalizeManager(bulkManager);
    if (!value) return alert("삭제할 담당자를 먼저 선택해주세요.");
    const assignedCount = totalRows.filter((row) => normalizeManager(row.manager) === value).length;
    const assignedMessage = assignedCount
      ? `\n현재 ${assignedCount.toLocaleString("ko-KR")}개 거래처에 지정되어 있습니다. 삭제하면 해당 거래처의 담당자는 미지정으로 변경됩니다.`
      : "";
    if (!window.confirm(`담당자 '${value}'를 삭제할까요?${assignedMessage}`)) return;
    setManagerConfigs((prev) =>
      prev.filter((config) => normalizeManager(config.name) !== value),
    );
    if (assignedCount) {
      setStores(
        totalRows.map((row) =>
          normalizeManager(row.manager) === value ? { ...row, manager: "" } : row,
        ),
      );
    }
    setBulkManager("");
    setSelectedCodes(new Set());
  }


  function applyBrandDrafts() {
    const changes = Object.entries(brandDrafts)
      .map(([code, value]) => [code, value.trim()] as const)
      .filter(([, value]) => Boolean(value));
    if (!changes.length) return alert("수정할 브랜드 값을 먼저 입력해주세요.");
    if (!window.confirm(`입력한 ${changes.length.toLocaleString("ko-KR")}개 거래처의 브랜드를 한꺼번에 반영할까요?`)) return;
    const changeMap = new Map(changes);
    setStores(totalRows.map((row) => changeMap.has(row.code) ? { ...row, brand: changeMap.get(row.code) || row.brand } : row));
    setBrandDrafts({});
    alert(`브랜드 ${changes.length.toLocaleString("ko-KR")}건을 한꺼번에 반영했습니다.`);
  }

  function downloadBrandUploadTemplate() {
    const rows = totalRows.map((row) => ({
      사업자번호: row.code,
      거래처명: row.name,
      "현재 브랜드": displayBrand(row.brand),
      "변경할 브랜드": "",
    }));
    const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [{ 사업자번호: "", 거래처명: "", "현재 브랜드": "", "변경할 브랜드": "" }]);
    ws["!cols"] = [{ wch: 18 }, { wch: 32 }, { wch: 22 }, { wch: 24 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "브랜드 일괄수정");
    XLSX.writeFile(wb, `브랜드_일괄수정_양식_${month}.xlsx`);
  }

  async function previewBrandUpload(file: File) {
    try {
      const workbook = XLSX.read(await file.arrayBuffer(), { type: "array", cellDates: false });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      if (!sheet) throw new Error("첫 번째 시트를 찾을 수 없습니다.");
      const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: "", raw: false });
      const headerValue = (row: Record<string, unknown>, names: string[]) => {
        const found = Object.keys(row).find((key) => names.includes(norm(key).replace(/\s/g, "")));
        return found ? norm(row[found]) : "";
      };
      const codeKey = (value: unknown) => {
        const text = norm(value).replace(/\.0$/, "");
        const digits = text.replace(/\D/g, "");
        return digits || text.toLowerCase().replace(/\s/g, "");
      };
      const storesByCode = new Map<string, Store[]>();
      const storesByName = new Map<string, Store[]>();
      totalRows.forEach((store) => {
        const cKey = codeKey(store.code);
        const nKey = normalizeStoreNameKey(store.name);
        storesByCode.set(cKey, [...(storesByCode.get(cKey) || []), store]);
        storesByName.set(nKey, [...(storesByName.get(nKey) || []), store]);
      });

      const preview = rows.map((row, index): BrandUploadPreviewRow => {
        const inputCode = headerValue(row, ["사업자번호", "거래처코드", "사업자등록번호"]);
        const inputName = headerValue(row, ["거래처명", "사업자명", "상호", "거래처"]);
        const inputBrand = headerValue(row, ["변경할브랜드", "변경브랜드", "신규브랜드", "브랜드"]);
        const base = { rowNumber: index + 2, inputCode, inputName, inputBrand, storeCode: "", storeName: "", beforeBrand: "", afterBrand: "", status: "미매칭" as const, reason: "" };
        if (!inputBrand) return { ...base, status: "건너뜀", reason: "변경할 브랜드가 비어 있어 변경하지 않습니다." };
        const codeMatches = inputCode ? (storesByCode.get(codeKey(inputCode)) || []) : [];
        const nameMatches = inputName ? (storesByName.get(normalizeStoreNameKey(inputName)) || []) : [];
        if (codeMatches.length > 1 || nameMatches.length > 1) return { ...base, status: "충돌", reason: "같은 사업자번호 또는 거래처명을 가진 거래처가 여러 개입니다." };
        const byCode = codeMatches[0];
        const byName = nameMatches[0];
        if (byCode && byName && byCode.code !== byName.code) return { ...base, status: "충돌", reason: `사업자번호는 '${byCode.name}', 거래처명은 '${byName.name}'을(를) 가리킵니다.` };
        const matched = byCode || (!inputCode ? byName : undefined) || (!byCode ? byName : undefined);
        if (!matched) return { ...base, status: "미매칭", reason: "일치하는 거래처를 찾지 못했습니다." };
        if (inputCode && !byCode && byName) return { ...base, storeCode: matched.code, storeName: matched.name, beforeBrand: displayBrand(matched.brand), status: "충돌", reason: "사업자번호가 일치하지 않아 거래처명만으로 자동 반영하지 않습니다." };
        const afterBrand = ["삭제", "미지정"].includes(inputBrand.replace(/\s/g, "")) ? "미지정" : inputBrand.trim();
        return { ...base, storeCode: matched.code, storeName: matched.name, beforeBrand: displayBrand(matched.brand), afterBrand, status: "정상", reason: afterBrand === displayBrand(matched.brand) ? "현재 브랜드와 동일합니다." : "변경 가능" };
      });

      const normalByCode = new Map<string, number[]>();
      preview.forEach((row, index) => {
        if (row.status === "정상") normalByCode.set(row.storeCode, [...(normalByCode.get(row.storeCode) || []), index]);
      });
      normalByCode.forEach((indices) => {
        if (indices.length < 2) return;
        indices.forEach((index) => {
          preview[index] = { ...preview[index], status: "중복", reason: "파일 안에 같은 거래처가 두 번 이상 있습니다." };
        });
      });
      setBrandUploadFileName(file.name);
      setBrandUploadPreview(preview);
    } catch (error) {
      setBrandUploadFileName("");
      setBrandUploadPreview([]);
      alert(`브랜드 업로드 파일을 읽지 못했습니다.\n${error instanceof Error ? error.message : "파일 형식을 확인해주세요."}`);
    } finally {
      if (brandUploadInputRef.current) brandUploadInputRef.current.value = "";
    }
  }

  function applyBrandUpload() {
    const validRows = brandUploadPreview.filter((row) => row.status === "정상" && row.afterBrand !== row.beforeBrand);
    if (!validRows.length) return alert("실제로 변경할 수 있는 정상 행이 없습니다.");
    if (!window.confirm(`정상 확인된 ${validRows.length.toLocaleString("ko-KR")}개 거래처의 브랜드를 적용할까요?\n미매칭·충돌·중복 행은 반영되지 않습니다.`)) return;
    const changes = new Map(validRows.map((row) => [row.storeCode, row.afterBrand]));
    setStores(totalRows.map((store) => changes.has(store.code) ? { ...store, brand: changes.get(store.code) || store.brand } : store));
    setBrandUploadPreview([]);
    setBrandUploadFileName("");
    alert(`브랜드 ${validRows.length.toLocaleString("ko-KR")}건을 적용했습니다. 기존 EST 금액은 복사하지 않고 변경된 브랜드 기준으로 즉시 재분류됩니다.`);
  }

  function addChannel1Option() {
    const value = newChannel1.trim();
    if (!value) return alert("추가할 업종명을 입력해주세요.");
    const existing = channel1Options.find((item) => item.toLowerCase() === value.toLowerCase());
    if (existing) {
      setBulkChannel1(existing);
      setNewChannel1("");
      return alert("같은 업종이 이미 있어 기존 업종으로 선택했습니다.");
    }
    setSavedChannel1Options([...savedChannel1Options, value]);
    setBulkChannel1(value);
    setNewChannel1("");
  }

  function deleteStoreFromMaster(row: Store) {
    const confirmed = window.confirm(
      `${row.name} (${row.code}) 거래처를 총 거래처 리스트에서 삭제할까요?\n\n` +
      "거래처 기준정보와 해당 거래처 코드 매핑만 삭제됩니다. 과거 매출 원본은 삭제하지 않습니다.",
    );
    if (!confirmed) return;

    setStores(stores.filter((store) => norm(store.code) !== norm(row.code)));
    setTotalStoreMasterCodes((previous) => previous.filter((code) => norm(code) !== norm(row.code)));
    setCodeMappings(
      codeMappings.filter(
        (mapping) =>
          norm(mapping.currentCode) !== norm(row.code) &&
          norm(mapping.oldCode) !== norm(row.code),
      ),
    );
    setSelectedCodes((previous) => {
      const next = new Set(previous);
      next.delete(row.code);
      return next;
    });
  }

  function saveTotalList() {
    if (!window.confirm(
      `총 거래처 리스트 ${totalRows.length.toLocaleString("ko-KR")}건을 최종 거래처 기준으로 저장할까요?\n저장 후 매출현황과 거래처별 상세가 이 리스트를 기준으로 표시됩니다.`,
    )) return;
    setStores(totalRows);
    alert(`총 거래처 리스트 ${totalRows.length.toLocaleString("ko-KR")}건을 저장했습니다.`);
  }

  // The previous transaction list remains available inside unified Reference Information.
  // Preserve its code-migration, historical comparison, and master-list functions.
  if (section === "reference" && referenceMode === "거래처 코드 관리") {
    return (
      <div className="flex min-h-0 flex-1 flex-col gap-3 overflow-hidden pb-5">
        <div className="flex flex-wrap gap-2 rounded-xl border border-slate-200 bg-white p-2 shadow-sm">
          {(["거래처 기준정보", "EST 담당자 관리", "품목 관리", "거래처 코드 관리"] as const).map((mode) => (
            <button key={mode} type="button" onClick={() => setReferenceMode(mode)} className={`rounded-lg px-4 py-2 text-xs font-extrabold ${referenceMode === mode ? "bg-blue-600 text-white" : "bg-slate-50 text-slate-600 hover:bg-blue-50"}`}>{mode}</button>
          ))}
        </div>
        <div className="min-h-0 flex-1 overflow-auto">
          <StoreListManagement section="list" stores={stores} setStores={setStores} sales={sales} month={month}
            codeMappings={codeMappings} setCodeMappings={setCodeMappings} totalStoreMasterCodes={totalStoreMasterCodes}
            setTotalStoreMasterCodes={setTotalStoreMasterCodes} managerConfigs={managerConfigs} setManagerConfigs={setManagerConfigs} />
        </div>
      </div>
    );
  }

  if (section === "reference" && referenceMode === "품목 관리") {
    return (
      <div className="flex min-h-0 flex-1 flex-col gap-3 overflow-hidden pb-5">
        <div className="flex flex-wrap gap-2 rounded-xl border border-slate-200 bg-white p-2 shadow-sm">
          {(["거래처 기준정보", "EST 담당자 관리", "품목 관리", "거래처 코드 관리"] as const).map((mode) => (
            <button key={mode} type="button" onClick={() => setReferenceMode(mode)} className={`rounded-lg px-4 py-2 text-xs font-extrabold ${referenceMode === mode ? "bg-blue-600 text-white" : "bg-slate-50 text-slate-600 hover:bg-blue-50"}`}>{mode}</button>
          ))}
        </div>
        <ItemMasterManagement sales={sales} itemMasters={itemMasters || []} setItemMasters={setItemMasters} month={month} />
      </div>
    );
  }

  if (section === "reference" && referenceMode === "EST 담당자 관리") {
    return (
      <div className="flex min-h-0 flex-1 flex-col gap-3 overflow-auto pb-5">
        <div className="flex flex-wrap gap-2 rounded-xl border border-slate-200 bg-white p-2 shadow-sm">
          {(["거래처 기준정보", "EST 담당자 관리", "품목 관리", "거래처 코드 관리"] as const).map((mode) => (
            <button key={mode} type="button" onClick={() => setReferenceMode(mode)} className={`rounded-lg px-4 py-2 text-xs font-extrabold ${referenceMode === mode ? "bg-blue-600 text-white" : "bg-slate-50 text-slate-600 hover:bg-blue-50"}`}>{mode}</button>
          ))}
        </div>
        <div className="overflow-x-auto rounded-xl border border-slate-200 bg-white shadow-sm">
          <div className="border-b border-slate-200 px-4 py-3">
            <div><h2 className="text-sm font-black text-slate-900">EST 담당자 관리</h2><p className="mt-1 text-[11px] font-semibold text-slate-500">대시보드와 EST에서 사용할 담당자를 여기서 직접 추가·삭제할 수 있습니다. BM · YJ · SJ는 SCM으로 자동 통합됩니다.</p></div>
            <div className="mt-3 flex max-w-[520px] items-center gap-2 rounded-xl border border-blue-200 bg-blue-50 p-2">
              <input value={newManager} onChange={(event) => setNewManager(event.target.value)} onKeyDown={(event) => { if (event.key === "Enter") addManager(); }} placeholder="신규 담당자 코드 입력 (예: JK)" className="h-10 min-w-0 flex-1 rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold outline-none focus:border-blue-500" />
              <button type="button" onClick={addManager} className="h-10 shrink-0 rounded-lg bg-blue-600 px-5 text-xs font-black text-white hover:bg-blue-700">+ 담당자 추가</button>
            </div>
          </div>
          <table className="w-full min-w-[720px] border-collapse text-center text-xs">
            <thead><tr className="bg-slate-50 text-slate-700"><th className="border border-slate-200 px-3 py-2">담당자명</th><th className="border border-slate-200 px-3 py-2">EST 메뉴 사용</th><th className="border border-slate-200 px-3 py-2">표시 순서</th><th className="border border-slate-200 px-3 py-2">Target 입력 권한</th><th className="border border-slate-200 px-3 py-2">담당 거래처</th><th className="border border-slate-200 px-3 py-2">관리</th></tr></thead>
            <tbody>{normalizedManagerConfigs.map((config) => { const assignedCount = totalRows.filter((row) => normalizeManager(row.manager) === config.name).length; return <tr key={config.name} className="hover:bg-blue-50/40"><td className="border border-slate-200 px-3 py-2"><div className="flex items-center justify-center gap-2"><span className="font-extrabold">{config.name}</span><button type="button" onClick={() => deleteManagerConfig(config.name)} className="rounded-md border border-red-200 bg-red-50 px-2 py-1 text-[10px] font-black text-red-700 hover:bg-red-100">삭제</button></div></td><td className="border border-slate-200 px-3 py-2"><input type="checkbox" checked={config.active} onChange={(event) => updateManagerConfig(config.name, { active: event.target.checked })} className="h-4 w-4 accent-orange-500" /></td><td className="border border-slate-200 px-3 py-2"><input type="number" min={1} value={config.order} onChange={(event) => updateManagerConfig(config.name, { order: Math.max(1, Number(event.target.value) || 1) })} className="h-8 w-20 rounded-lg border border-slate-300 px-2 text-center font-bold" /></td><td className="border border-slate-200 px-3 py-2"><input type="checkbox" checked={config.canTarget} onChange={(event) => updateManagerConfig(config.name, { canTarget: event.target.checked })} className="h-4 w-4 accent-violet-600" /></td><td className="border border-slate-200 px-3 py-2 font-bold">{assignedCount.toLocaleString("ko-KR")}개</td><td className="border border-slate-200 px-3 py-2 text-[11px] font-bold text-slate-500">추가/삭제 즉시 저장</td></tr>; })}</tbody>
          </table>
        </div>
      </div>
    );
  }

  if (section === "reference" && referenceMode === "거래처 기준정보") {
    const current = referenceDraft;
    return (
      <div className="flex min-h-0 flex-1 flex-col gap-3 overflow-hidden pb-5">
        <div className="flex flex-wrap gap-2 rounded-xl border border-slate-200 bg-white p-2 shadow-sm">
          {(["거래처 기준정보", "EST 담당자 관리", "품목 관리", "거래처 코드 관리"] as const).map((mode) => (
            <button key={mode} type="button" onClick={() => setReferenceMode(mode)} className={`rounded-lg px-4 py-2 text-xs font-extrabold ${referenceMode === mode ? "bg-blue-600 text-white" : "bg-slate-50 text-slate-600 hover:bg-blue-50"}`}>{mode}</button>
          ))}
        </div>

        <div className="grid h-[min(74vh,800px)] min-h-[420px] gap-3 overflow-hidden xl:grid-cols-[315px_minmax(0,1fr)]">
          <aside className="flex min-h-0 flex-col overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-sm">
            <div className="border-b border-slate-200 p-3">
              <h2 className="text-sm font-black text-slate-900">거래처 검색</h2>
              <div className="relative mt-3"><span className="pointer-events-none absolute left-3 top-1/2 -translate-y-1/2 text-slate-400">⌕</span><input value={searchDraft} onChange={(event) => setSearchDraft(event.target.value)} onKeyDown={(event) => { if (event.key === "Enter") setSearch(searchDraft.trim()); }} placeholder="거래처명, 사업자번호 검색" className="h-10 w-full rounded-xl border border-slate-300 bg-white pl-8 pr-3 text-xs font-semibold outline-none focus:border-blue-500" /></div>
              <div className="mt-2 grid grid-cols-3 gap-1.5">
                <select value={listManagerFilter} onChange={(event) => setListManagerFilter(event.target.value)} className="h-8 min-w-0 rounded-lg border border-slate-300 bg-white px-1 text-[11px] font-bold"><option value="">담당자</option>{managerOptions.map((manager) => <option key={manager} value={manager}>{manager}</option>)}</select>
                <select value={listChannelFilter} onChange={(event) => setListChannelFilter(event.target.value)} className="h-8 min-w-0 rounded-lg border border-slate-300 bg-white px-1 text-[11px] font-bold"><option value="">채널</option><option value="매장">매장</option><option value="비매장">비매장</option></select>
                <select value={listStatusFilter} onChange={(event) => setListStatusFilter(event.target.value)} className="h-8 min-w-0 rounded-lg border border-slate-300 bg-white px-1 text-[11px] font-bold"><option value="">거래상태</option><option value="거래중">거래중</option><option value="기타">기타</option><option value="거래종료">거래종료</option></select>
              </div>
              <div className="mt-2 flex items-center justify-between text-[10px] font-bold text-slate-400"><span>총 {referenceRows.length.toLocaleString("ko-KR")}개 거래처</span><button type="button" onClick={() => { setSearch(""); setSearchDraft(""); setListManagerFilter(""); setListChannelFilter(""); setListStatusFilter(""); }} className="text-blue-600 hover:underline">필터 초기화</button></div>
            </div>
            <div className="min-h-0 flex-1 overscroll-contain overflow-y-auto p-2" tabIndex={0} aria-label="거래처 목록 스크롤">
              {referenceRows.map((row) => {
                const activeRow = selectedReferenceStore?.code === row.code;
                return <button key={row.code} type="button" onClick={() => setReferenceSelectedCode(row.code)} className={`mb-1.5 w-full rounded-xl border px-3 py-2.5 text-left transition ${activeRow ? "border-blue-200 bg-blue-50 shadow-sm" : "border-transparent hover:bg-slate-50"}`}><div className="flex items-center justify-between gap-2"><span className="min-w-0 truncate text-xs font-black text-slate-900">{row.name}</span>{isNewForMonth(row) && <span className="shrink-0 rounded-md bg-rose-100 px-1.5 py-0.5 text-[10px] font-black text-rose-700">NEW</span>}<span className="text-blue-500">›</span></div><div className="mt-1 flex flex-wrap items-center gap-1.5 text-[10px] font-semibold text-slate-500"><span>{row.code}</span><span>·</span><span>{normalizeManager(row.manager) || "미지정"}</span><span>·</span><span>{row.storeType === "매장" ? "매장" : "비매장"}</span>{row.status !== "거래중" && <span className={`ml-auto rounded-full px-2 py-0.5 font-extrabold ${row.status === "기타" ? "bg-amber-100 text-amber-800" : "bg-slate-200 text-slate-600"}`}>{row.status}</span>}</div></button>;
              })}
              {!referenceRows.length && <div className="px-3 py-10 text-center text-xs font-semibold text-slate-400">검색 조건에 맞는 거래처가 없습니다.</div>}
            </div>
          </aside>

          <main className="min-h-0 overflow-y-auto rounded-2xl border border-slate-200 bg-white shadow-sm">
            {!current ? <div className="flex h-full min-h-[420px] items-center justify-center text-sm font-bold text-slate-400">왼쪽에서 거래처를 선택해주세요.</div> : <div className="p-4">
              <div className="flex flex-wrap items-start justify-between gap-3 border-b border-slate-100 pb-4"><div><div className="flex items-center gap-2"><h2 className="text-lg font-black text-slate-900">거래처 기준정보</h2><span className={`rounded-full px-2.5 py-1 text-[11px] font-extrabold ${current.status === "거래중" ? "bg-emerald-100 text-emerald-800" : current.status === "기타" ? "bg-amber-100 text-amber-800" : "bg-slate-200 text-slate-600"}`}>{current.status}</span></div><div className="mt-2 flex items-center gap-2 text-base font-black text-blue-700">{current.name}{isNewForMonth(current) && <span className="rounded-md bg-rose-100 px-2 py-0.5 text-[10px] font-black text-rose-700">NEW · {month}</span>}</div></div><button type="button" onClick={saveReferenceDraft} className="h-10 rounded-xl bg-blue-600 px-6 text-xs font-black text-white hover:bg-blue-700">저장</button></div>

              <div className="mt-4 grid gap-x-5 gap-y-3 lg:grid-cols-2">
                <label className="text-[11px] font-extrabold text-slate-600">사업자번호<input value={current.code} readOnly className="mt-1 h-10 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 text-xs font-bold text-slate-500" /></label>
                <label className="text-[11px] font-extrabold text-slate-600">거래처명<input value={current.name} readOnly className="mt-1 h-10 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 text-xs font-bold text-slate-700" /></label>
                <label className="text-[11px] font-extrabold text-slate-600">담당자 <span className="font-semibold text-slate-400">· 기준정보 수정 가능 / 매출집계 담당자는 기준정보 우선</span><select value={normalizeManager(current.manager)} onChange={(event) => { const manager = normalizeManager(event.target.value); setReferenceDraft({ ...current, manager }); }} className="mt-1 h-10 w-full rounded-xl border border-slate-300 bg-white px-3 text-xs font-bold"><option value="">미지정</option>{managerOptions.map((manager) => <option key={manager} value={manager}>{manager}</option>)}</select></label>
                <label className="text-[11px] font-extrabold text-slate-600">매장/비매장 <span className="font-semibold text-slate-400">· 일별이익현황 우선</span><select value={current.storeType === "매장" ? "매장" : "비매장"} onChange={(event) => { const value = event.target.value as StoreType; setReferenceDraft({ ...current, storeType: value, channel: value }); }} className="mt-1 h-10 w-full rounded-xl border border-slate-300 bg-white px-3 text-xs font-bold"><option value="매장">매장</option><option value="비매장">비매장</option></select></label>
                <label className="text-[11px] font-extrabold text-slate-600">브랜드 <span className="font-semibold text-blue-500">· 기준정보 관리값</span><input list="unified-reference-brand-options" value={current.brand || current.name} onChange={(event) => setReferenceDraft({ ...current, brand: event.target.value })} className="mt-1 h-10 w-full rounded-xl border border-slate-300 bg-white px-3 text-xs font-bold outline-none focus:border-blue-500" /><datalist id="unified-reference-brand-options">{brandOptions.map((brand) => <option key={brand} value={brand} />)}</datalist></label>
                <label className="text-[11px] font-extrabold text-slate-600">거래상태 <span className="font-semibold text-blue-500">· 기준정보 관리값</span><select value={current.status} onChange={(event) => setReferenceDraft({ ...current, status: event.target.value as Store["status"] })} className={`mt-1 h-10 w-full rounded-xl border px-3 text-xs font-black ${current.status === "거래중" ? "border-emerald-200 bg-emerald-50 text-emerald-800" : current.status === "기타" ? "border-amber-300 bg-amber-50 text-amber-800" : "border-slate-300 bg-slate-100 text-slate-700"}`}><option value="거래중">거래중</option><option value="기타">기타</option><option value="거래종료">거래종료</option></select></label>
              </div>

              <div className="mt-4 rounded-xl border border-blue-100 bg-blue-50/50 px-3 py-2 text-[11px] font-semibold text-slate-600">담당자는 이 화면에서 기준정보로 수정·저장할 수 있습니다. 실제 매출 집계 담당자는 월초관리 기준정보를 우선 사용하고, 매장/비매장은 일별이익현황 값을 우선 사용합니다. 브랜드와 거래상태는 이 화면에서 저장한 기준정보를 유지합니다. 신규 거래처의 브랜드 기본값은 거래처명입니다.</div>

              {current.status === "기타" && <div className="mt-4 rounded-2xl border-2 border-amber-300 bg-amber-50 p-4 shadow-sm"><div className="flex items-center justify-between"><div><h3 className="text-sm font-black text-amber-950">기타 히스토리</h3><p className="mt-1 text-[11px] font-semibold text-amber-800">거래상태가 기타일 때만 새 기록을 작성할 수 있습니다.</p></div></div><div className="mt-3 grid gap-2 lg:grid-cols-[150px_minmax(0,1fr)_110px]"><select value={historyCategory} onChange={(event) => setHistoryCategory(event.target.value as StoreHistoryEntry["category"])} className="h-10 rounded-xl border border-amber-300 bg-white px-3 text-xs font-bold"><option value="일시중단">일시중단</option><option value="휴업">휴업</option><option value="폐업확인중">폐업확인중</option><option value="재거래예정">재거래예정</option><option value="담당자변경">담당자변경</option><option value="기타">기타</option></select><input value={historyContent} onChange={(event) => setHistoryContent(event.target.value)} onKeyDown={(event) => { if (event.key === "Enter") saveReferenceHistory(); }} placeholder="히스토리 내용을 입력하세요" className="h-10 rounded-xl border border-amber-300 bg-white px-3 text-xs font-semibold outline-none focus:border-amber-500" /><button type="button" onClick={saveReferenceHistory} className="h-10 rounded-xl bg-amber-600 px-3 text-xs font-black text-white hover:bg-amber-700">히스토리 저장</button></div><div className="mt-3 overflow-hidden rounded-xl border border-amber-200 bg-white">{(current.history || []).length ? (current.history || []).map((entry) => <div key={entry.id} className="grid gap-2 border-b border-amber-100 px-3 py-2 text-[11px] last:border-b-0 lg:grid-cols-[145px_100px_minmax(0,1fr)_70px]"><span className="font-bold text-slate-500">{new Date(entry.createdAt).toLocaleString("ko-KR")}</span><span className="font-extrabold text-amber-800">{entry.category}</span><span className="font-semibold text-slate-800">{entry.content}</span><span className="text-right font-bold text-slate-500">{entry.author || "-"}</span></div>) : <div className="px-3 py-5 text-center text-xs font-semibold text-slate-400">아직 저장된 히스토리가 없습니다.</div>}</div></div>}
            </div>}
          </main>
        </div>
      </div>
    );
  }

  if (section === "reference" && otherTab === "품목 관리") {
    return (
      <div className="grid min-h-0 flex-1 gap-3 overflow-hidden pb-5 lg:grid-cols-[150px_minmax(0,1fr)]">
        <aside className="h-fit rounded-xl border border-slate-300 bg-white p-2 shadow-sm">
          <div className="px-2 pb-2 text-[11px] font-extrabold uppercase tracking-wide text-slate-400">기준정보</div>
          <div className="space-y-1">
            {(["담당자 관리", "브랜드 관리", "채널 관리", "거래상태 관리", "품목 관리"] as const).map((menu) => (
              <Fragment key={menu}>
                <button
                  type="button"
                  onClick={() => {
                    setListTab("기타 관리");
                    setOtherTab(menu);
                    setSelectedCodes(new Set());
                    setShowNewOnly(false);
                    setBrandDrafts({});
                  }}
                  className={`w-full rounded-lg border-l-4 px-3 py-2 text-left text-xs font-bold transition ${otherTab === menu ? "border-blue-600 bg-blue-50 text-blue-800" : "border-transparent text-slate-600 hover:bg-slate-50 hover:text-slate-900"}`}
                >
                  {menu.replace(" 관리", "")}
                </button>
              </Fragment>
            ))}
          </div>
        </aside>
        <ItemMasterManagement
          sales={sales}
          itemMasters={itemMasters || []}
          setItemMasters={setItemMasters}
          month={month}
        />
      </div>
    );
  }

  const badgeClass = (label: string) => {
    if (["동일", "일치", "수동 매핑"].includes(label))
      return "bg-emerald-100 text-emerald-800";
    if (["당월 신규", "기존 리스트에 없음"].includes(label))
      return "bg-blue-100 text-blue-800";
    if (["당월 미거래"].includes(label))
      return "bg-slate-200 text-slate-700";
    if (label === "기타") return "bg-violet-100 text-violet-800";
    return "bg-amber-100 text-amber-900";
  };

  return (
    <div className="grid min-h-0 flex-1 gap-3 overflow-hidden pb-5 lg:grid-cols-[150px_minmax(0,1fr)]">
      <aside className="h-fit rounded-xl border border-slate-300 bg-white p-2 shadow-sm">
        <div className="px-2 pb-2 text-[11px] font-extrabold uppercase tracking-wide text-slate-400">
          {section === "list" ? "거래처 리스트" : "기준정보"}
        </div>
        <div className="space-y-1">
          {(section === "list"
            ? (["기존거래처 리스트", "전년동월 리스트", "총 거래처 리스트"] as const)
            : (["담당자 관리", "브랜드 관리", "채널 관리", "거래상태 관리", "품목 관리"] as const)
          ).map((menu) => {
            const active = section === "list" ? listTab === menu : otherTab === menu;
            return (
              <Fragment key={menu}>
                <button
                  type="button"
                  onClick={() => {
                    if (section === "list") setListTab(menu as ListTab);
                    else {
                      setListTab("기타 관리");
                      setOtherTab(menu as typeof otherTab);
                      setSearch("");
                      setSearchDraft("");
                      setSelectedCodes(new Set());
                      setShowNewOnly(false);
                      setBrandDrafts({});
                    }
                  }}
                  className={`w-full rounded-lg border-l-4 px-3 py-2 text-left text-xs font-bold transition ${active ? "border-blue-600 bg-blue-50 text-blue-800" : "border-transparent text-slate-600 hover:bg-slate-50 hover:text-slate-900"}`}
                >
                  {menu.replace(" 리스트", "").replace(" 관리", "")}
                </button>
                {section === "reference" && menu === "담당자 관리" && otherTab === "담당자 관리" && (
                  <div className="ml-3 space-y-1 border-l border-slate-200 pl-2">
                    {(["EST 담당자 관리", "거래처 담당자 관리"] as const).map((subMenu) => (
                      <button
                        key={subMenu}
                        type="button"
                        onClick={() => {
                          setManagerSubTab(subMenu);
                          setSearch("");
                          setSearchDraft("");
                          setSelectedCodes(new Set());
                          setShowNewOnly(false);
                        }}
                        className={`w-full rounded-md px-2 py-1.5 text-left text-[11px] font-bold transition ${managerSubTab === subMenu ? "bg-orange-50 text-orange-800" : "text-slate-500 hover:bg-slate-50 hover:text-slate-800"}`}
                      >
                        {subMenu}
                      </button>
                    ))}
                  </div>
                )}
              </Fragment>
            );
          })}
        </div>
      </aside>

      <main className="flex min-h-0 min-w-0 flex-col space-y-3 overflow-hidden">
        <div className="rounded-xl border border-slate-300 bg-white p-3 shadow-sm">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <h2 className="text-sm font-extrabold text-slate-900">{section === "list" ? listTab : otherTab === "담당자 관리" ? managerSubTab : otherTab}</h2>
            <div className="flex flex-wrap items-center gap-2">
              <input
                value={searchDraft}
                onChange={(event) => setSearchDraft(event.target.value)}
                onKeyDown={(event) => {
                  if (event.key !== "Enter") return;
                  event.preventDefault();
                  setSearch(searchDraft.trim());
                  setSelectedCodes(new Set());
                }}
                placeholder={section !== "reference"
                  ? "검색어 입력 후 Enter"
                  : otherTab === "담당자 관리"
                    ? "담당자 이니셜 또는 미지정 입력 후 Enter"
                    : otherTab === "브랜드 관리"
                      ? "브랜드명 또는 신규 거래처 입력 후 Enter"
                      : otherTab === "채널 관리"
                        ? "매장 또는 비매장 입력 후 Enter"
                        : otherTab === "거래상태 관리"
                          ? "거래중·거래종료·기타 입력 후 Enter"
                          : "검색어 입력 후 Enter"}
                className="h-8 w-[300px] rounded-lg border border-slate-300 px-3 text-xs outline-none focus:border-blue-500"
              />
              {search && (
                <button
                  type="button"
                  onClick={() => {
                    setSearch("");
                    setSearchDraft("");
                    setSelectedCodes(new Set());
                  }}
                  className="h-8 rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold text-slate-700 hover:bg-slate-100"
                >
                  검색 초기화
                </button>
              )}
              {section === "list" && (
                <button
                  type="button"
                  onClick={() => setManualStoreMigrationOpen(true)}
                  className="h-8 rounded-lg border border-violet-300 bg-violet-50 px-3 text-xs font-black text-violet-700 hover:bg-violet-100"
                >
                  거래처 매출 이관
                </button>
              )}
              {section === "list" && listTab === "총 거래처 리스트" && (
                <button type="button" onClick={saveTotalList} className="h-8 rounded-lg bg-blue-600 px-3 text-xs font-bold text-white hover:bg-blue-700">총 리스트 저장</button>
              )}
            </div>
          </div>

          {section === "list" && (
            <div className="mt-3 flex flex-wrap items-center gap-2 rounded-xl border border-slate-200 bg-slate-50 p-2.5">
              <span className="text-[11px] font-extrabold text-slate-500">빠른 필터</span>
              {listTab === "기존거래처 리스트" ? (
                <>
                  <select value={listComparisonFilter} onChange={(event) => setListComparisonFilter(event.target.value)} className="h-8 min-w-[145px] rounded-lg border border-slate-300 bg-white px-2 text-xs font-bold">
                    <option value="">비교결과 전체</option>{comparisonResultOptions.map((label) => <option key={label} value={label}>{label}</option>)}
                  </select>
                  <select value={listManagerFilter} onChange={(event) => setListManagerFilter(event.target.value)} className="h-8 min-w-[120px] rounded-lg border border-slate-300 bg-white px-2 text-xs font-bold">
                    <option value="">담당자 전체</option>{managerOptions.map((manager) => <option key={manager} value={manager}>{manager}</option>)}
                  </select>
                  <select value={listChannelFilter} onChange={(event) => setListChannelFilter(event.target.value)} className="h-8 min-w-[120px] rounded-lg border border-slate-300 bg-white px-2 text-xs font-bold">
                    <option value="">채널 전체</option><option value="매장">매장</option><option value="비매장">비매장</option>
                  </select>
                </>
              ) : (
                <>
                  <select value={listManagerFilter} onChange={(event) => setListManagerFilter(event.target.value)} className="h-8 min-w-[120px] rounded-lg border border-slate-300 bg-white px-2 text-xs font-bold"><option value="">담당자 전체</option>{managerOptions.map((manager) => <option key={manager} value={manager}>{manager}</option>)}</select>
                  <select value={listChannelFilter} onChange={(event) => setListChannelFilter(event.target.value)} className="h-8 min-w-[120px] rounded-lg border border-slate-300 bg-white px-2 text-xs font-bold"><option value="">채널 전체</option><option value="매장">매장</option><option value="비매장">비매장</option></select>
                  <select value={listStatusFilter} onChange={(event) => setListStatusFilter(event.target.value)} className="h-8 min-w-[120px] rounded-lg border border-slate-300 bg-white px-2 text-xs font-bold"><option value="">거래상태 전체</option><option value="거래중">거래중</option><option value="거래종료">거래종료</option><option value="기타">기타</option></select>
                </>
              )}
              {(listComparisonFilter || listManagerFilter || listChannelFilter || listStatusFilter) && <button type="button" onClick={() => { setListComparisonFilter(""); setListManagerFilter(""); setListChannelFilter(""); setListStatusFilter(""); }} className="h-8 rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold text-slate-600">필터 초기화</button>}
              <span className="ml-auto text-[11px] font-bold text-slate-500">표시 {(listTab === "기존거래처 리스트" ? visibleExistingRows.length : visibleTotalRows.length).toLocaleString("ko-KR")}개</span>
            </div>
          )}

          {section === "reference" && (
            <>
              {(otherTab !== "담당자 관리" || managerSubTab === "거래처 담당자 관리") && (
              <div className="mt-3 flex flex-wrap items-center gap-2 rounded-lg bg-slate-50 p-2">
                <span className="mr-1 text-[11px] font-semibold text-slate-600">선택 {selectedCodes.size.toLocaleString("ko-KR")}건 / 검색결과 {visibleOtherRows.length.toLocaleString("ko-KR")}건</span>
                <button type="button" onClick={toggleVisibleSelection} className="h-8 rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold text-slate-700 hover:bg-slate-100">{allVisibleSelected ? "검색결과 선택 해제" : "검색결과 전체 선택"}</button>
                <button type="button" onClick={() => setSelectedCodes(new Set())} className="h-8 rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold text-slate-700 hover:bg-slate-100">선택 초기화</button>
                {otherTab !== "담당자 관리" && (
                  <button
                    type="button"
                    onClick={() => {
                      setShowNewOnly((previous) => !previous);
                      setSelectedCodes(new Set());
                    }}
                    className={`h-8 rounded-lg border px-3 text-xs font-bold ${showNewOnly ? "border-orange-400 bg-orange-50 text-orange-800" : "border-slate-300 bg-white text-slate-700 hover:bg-slate-100"}`}
                  >
                    {showNewOnly ? "전체 거래처 보기" : "신규·미설정 거래처 보기"}
                  </button>
                )}
                {otherTab === "담당자 관리" && managerSubTab === "거래처 담당자 관리" && (
                  <>
                    <select value={bulkManager} onChange={(event) => setBulkManager(event.target.value)} className="h-8 min-w-[150px] rounded-lg border border-slate-300 bg-white px-2 text-xs font-semibold"><option value="">변경 담당자 선택</option>{managerOptions.map((manager) => <option key={manager} value={manager}>{manager}</option>)}</select>
                    <button type="button" onClick={() => applyBulkChange("manager")} className="h-8 rounded-lg bg-blue-600 px-3 text-xs font-bold text-white">담당자 일괄 수정</button>
                    <button type="button" onClick={deleteManager} className="h-8 rounded-lg border border-red-300 bg-red-50 px-3 text-xs font-bold text-red-700 hover:bg-red-100">담당자 삭제</button>
                    <span className="mx-1 h-5 w-px bg-slate-300" />
                    <input value={newManager} onChange={(event) => setNewManager(event.target.value)} onKeyDown={(event) => { if (event.key === "Enter") addManager(); }} placeholder="신규 담당자" className="h-8 w-[130px] rounded-lg border border-slate-300 bg-white px-2 text-xs" />
                    <button type="button" onClick={addManager} className="h-8 rounded-lg border border-blue-300 bg-blue-50 px-3 text-xs font-bold text-blue-700">담당자 추가</button>
                  </>
                )}
                {otherTab === "브랜드 관리" && (
                  <>
                    <input list="store-brand-options" value={bulkBrand} onChange={(event) => setBulkBrand(event.target.value)} placeholder="변경 브랜드 입력 또는 선택" className="h-8 min-w-[220px] rounded-lg border border-slate-300 bg-white px-2 text-xs font-semibold" />
                    <datalist id="store-brand-options">{brandOptions.map((brand) => <option key={brand} value={brand} />)}</datalist>
                    <button type="button" onClick={() => applyBulkChange("brand")} className="h-8 rounded-lg bg-blue-600 px-3 text-xs font-bold text-white">선택 브랜드 일괄 수정</button>
                    <span className="mx-1 h-5 w-px bg-slate-300" />
                    <button type="button" onClick={applyBrandDrafts} className="h-8 rounded-lg bg-orange-500 px-3 text-xs font-bold text-white hover:bg-orange-600">입력값 전체 반영</button>
                    <button type="button" onClick={() => setBrandDrafts({})} className="h-8 rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold text-slate-700">입력값 초기화</button>
                    <span className="mx-1 h-5 w-px bg-slate-300" />
                    <button type="button" onClick={downloadBrandUploadTemplate} className="h-8 rounded-lg border border-emerald-300 bg-emerald-50 px-3 text-xs font-bold text-emerald-800 hover:bg-emerald-100">브랜드 업로드 양식 다운로드</button>
                    <input
                      ref={brandUploadInputRef}
                      type="file"
                      accept=".xlsx,.xls,.csv"
                      onChange={(event) => {
                        const file = event.target.files?.[0];
                        if (file) void previewBrandUpload(file);
                      }}
                      className="hidden"
                    />
                    <button type="button" onClick={() => brandUploadInputRef.current?.click()} className="h-8 rounded-lg bg-emerald-600 px-3 text-xs font-bold text-white hover:bg-emerald-700">브랜드 파일 업로드</button>
                  </>
                )}
                {otherTab === "채널 관리" && (
                  <>
                    <select value={bulkChannel1} onChange={(event) => setBulkChannel1(event.target.value)} className="h-8 min-w-[150px] rounded-lg border border-slate-300 bg-white px-2 text-xs font-semibold"><option value="">채널 1 선택</option>{channel1Options.map((channel) => <option key={channel} value={channel}>{channel}</option>)}</select>
                    <button type="button" onClick={() => applyBulkChange("channel")} className="h-8 rounded-lg bg-blue-600 px-3 text-xs font-bold text-white">채널 1 일괄 수정</button>
                  </>
                )}
                {otherTab === "거래상태 관리" && (
                  <>
                    <select value={bulkStatus} onChange={(event) => setBulkStatus(event.target.value as "" | Store["status"])} className="h-8 min-w-[150px] rounded-lg border border-slate-300 bg-white px-2 text-xs font-semibold">
                      <option value="">거래상태 선택</option>
                      <option value="거래중">거래중</option>
                      <option value="기타">기타</option>
                      <option value="거래종료">거래종료</option>
                    </select>
                    <button type="button" onClick={() => applyBulkChange("status")} className="h-8 rounded-lg bg-violet-600 px-3 text-xs font-bold text-white">거래상태 일괄 수정</button>
                  </>
                )}
              </div>
              )}
              {otherTab === "담당자 관리" && managerSubTab === "EST 담당자 관리" && (
                <div className="mt-3 overflow-hidden rounded-xl border border-slate-200 bg-white">
                  <div className="flex flex-wrap items-center gap-2 border-b border-slate-200 bg-blue-50/60 p-3">
                    <input value={newManager} onChange={(event) => setNewManager(event.target.value)} onKeyDown={(event) => { if (event.key === "Enter") addManager(); }} placeholder="신규 담당자 코드 (예: JK)" className="h-9 min-w-[220px] flex-1 rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold outline-none focus:border-blue-500" />
                    <button type="button" onClick={addManager} className="h-9 rounded-lg bg-blue-600 px-4 text-xs font-black text-white hover:bg-blue-700">+ 담당자 추가</button>
                  </div>
                  <div className="overflow-x-auto">
                  <table className="w-full min-w-[780px] border-collapse text-center text-xs">
                    <thead>
                      <tr className="bg-slate-50 text-slate-700">
                        <th className="border border-slate-200 px-3 py-2">담당자명</th>
                        <th className="border border-slate-200 px-3 py-2">EST 메뉴 사용</th>
                        <th className="border border-slate-200 px-3 py-2">표시 순서</th>
                        <th className="border border-slate-200 px-3 py-2">Target 입력 권한</th>
                        <th className="border border-slate-200 px-3 py-2">담당 거래처</th>
                        <th className="border border-slate-200 px-3 py-2">관리</th>
                      </tr>
                    </thead>
                    <tbody>
                      {normalizedManagerConfigs.map((config) => {
                        const assignedCount = totalRows.filter((row) => normalizeManager(row.manager) === config.name).length;
                        return (
                          <tr key={config.name} className="hover:bg-blue-50/40">
                            <td className="border border-slate-200 px-3 py-2 font-extrabold text-slate-900">{config.name}</td>
                            <td className="border border-slate-200 px-3 py-2">
                              <input type="checkbox" checked={config.active} onChange={(event) => updateManagerConfig(config.name, { active: event.target.checked })} className="h-4 w-4 accent-orange-500" />
                            </td>
                            <td className="border border-slate-200 px-3 py-2">
                              <input type="number" min={1} value={config.order} onChange={(event) => updateManagerConfig(config.name, { order: Math.max(1, Number(event.target.value) || 1) })} className="h-8 w-20 rounded-lg border border-slate-300 px-2 text-center font-bold" />
                            </td>
                            <td className="border border-slate-200 px-3 py-2">
                              <input type="checkbox" checked={config.canTarget} onChange={(event) => updateManagerConfig(config.name, { canTarget: event.target.checked })} className="h-4 w-4 accent-violet-600" />
                            </td>
                            <td className="border border-slate-200 px-3 py-2 font-bold text-slate-700">{assignedCount.toLocaleString("ko-KR")}개</td>
                            <td className="border border-slate-200 px-3 py-2"><button type="button" onClick={() => deleteManagerConfig(config.name)} className="rounded-md border border-red-200 bg-red-50 px-3 py-1.5 text-[10px] font-black text-red-700 hover:bg-red-100">삭제</button></td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                  </div>
                  <div className="border-t border-slate-200 bg-slate-50 px-3 py-2 text-[11px] font-semibold text-slate-500">
                    사용 체크된 담당자만 EST 입력 왼쪽 메뉴에 표시되며, 표시 순서와 Target 입력 권한도 즉시 연동됩니다. BM · YJ · SJ는 자동으로 SCM으로 통합됩니다.
                  </div>
                </div>
              )}
            </>
          )}
        </div>

      {section === "reference" && otherTab === "브랜드 관리" && brandUploadPreview.length > 0 && (
        <div className="rounded-xl border border-emerald-300 bg-white p-3 shadow-sm">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <div className="text-sm font-extrabold text-slate-900">브랜드 업로드 미리보기</div>
              <div className="mt-1 text-[11px] font-semibold text-slate-500">{brandUploadFileName} · 정상 {brandUploadPreview.filter((row) => row.status === "정상").length.toLocaleString("ko-KR")}건 · 미매칭 {brandUploadPreview.filter((row) => row.status === "미매칭").length.toLocaleString("ko-KR")}건 · 충돌 {brandUploadPreview.filter((row) => row.status === "충돌").length.toLocaleString("ko-KR")}건 · 중복 {brandUploadPreview.filter((row) => row.status === "중복").length.toLocaleString("ko-KR")}건 · 건너뜀 {brandUploadPreview.filter((row) => row.status === "건너뜀").length.toLocaleString("ko-KR")}건</div>
            </div>
            <div className="flex gap-2">
              <button type="button" onClick={() => { setBrandUploadPreview([]); setBrandUploadFileName(""); }} className="h-8 rounded-lg border border-slate-300 bg-white px-3 text-xs font-bold text-slate-700">취소</button>
              <button type="button" onClick={applyBrandUpload} className="h-8 rounded-lg bg-emerald-600 px-3 text-xs font-bold text-white hover:bg-emerald-700">정상 건 최종 적용</button>
            </div>
          </div>
          <div className="mt-3 max-h-64 overflow-auto rounded-lg border border-slate-200">
            <table className="w-full min-w-[1050px] border-collapse text-center text-[11px] whitespace-nowrap">
              <thead><tr className="bg-emerald-50 text-slate-700"><th className="sticky top-0 border border-slate-200 bg-emerald-50 px-2 py-2">행</th><th className="sticky top-0 border border-slate-200 bg-emerald-50 px-2 py-2">입력 사업자번호</th><th className="sticky top-0 border border-slate-200 bg-emerald-50 px-2 py-2">입력 거래처명</th><th className="sticky top-0 border border-slate-200 bg-emerald-50 px-2 py-2">매칭 거래처</th><th className="sticky top-0 border border-slate-200 bg-emerald-50 px-2 py-2">변경 전</th><th className="sticky top-0 border border-slate-200 bg-emerald-50 px-2 py-2">변경 후</th><th className="sticky top-0 border border-slate-200 bg-emerald-50 px-2 py-2">결과</th><th className="sticky top-0 border border-slate-200 bg-emerald-50 px-2 py-2">확인 내용</th></tr></thead>
              <tbody>{brandUploadPreview.map((row) => <tr key={`${row.rowNumber}-${row.inputCode}-${row.inputName}`} className={row.status === "정상" ? "bg-emerald-50/30" : row.status === "건너뜀" ? "bg-slate-50" : "bg-red-50/40"}><td className="border border-slate-200 px-2 py-1.5">{row.rowNumber}</td><td className="border border-slate-200 px-2 py-1.5">{row.inputCode || "-"}</td><td className="border border-slate-200 px-2 py-1.5 text-left">{row.inputName || "-"}</td><td className="border border-slate-200 px-2 py-1.5 text-left">{row.storeName ? `${row.storeCode} / ${row.storeName}` : "-"}</td><td className="border border-slate-200 px-2 py-1.5">{row.beforeBrand || "-"}</td><td className="border border-slate-200 px-2 py-1.5 font-bold text-emerald-800">{row.afterBrand || row.inputBrand || "-"}</td><td className="border border-slate-200 px-2 py-1.5"><span className={`rounded-full px-2 py-0.5 font-bold ${row.status === "정상" ? "bg-emerald-100 text-emerald-800" : row.status === "건너뜀" ? "bg-slate-200 text-slate-700" : "bg-red-100 text-red-700"}`}>{row.status}</span></td><td className="border border-slate-200 px-2 py-1.5 text-left text-slate-600">{row.reason}</td></tr>)}</tbody>
            </table>
          </div>
        </div>
      )}

      <div className="min-h-0 overflow-hidden rounded-2xl border-2 border-slate-400 bg-white shadow-sm">
        <div className="min-h-0 flex-1 overflow-auto pb-8 pr-2" style={{ height: "clamp(420px, calc(100vh - 285px), 760px)" }}>
          {listTab === "기존거래처 리스트" && (
            <div className="grid h-full min-h-0 grid-cols-[minmax(520px,0.92fr)_minmax(620px,1.08fr)] divide-x-2 divide-slate-300 overflow-hidden">
              <div className="min-h-0 overflow-auto pr-2">
              <table className="w-full min-w-[1250px] border-separate border-spacing-0 text-center text-xs whitespace-nowrap">
                <thead><tr className="bg-slate-100"><th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">사업자번호</th><th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">거래처명</th><th className="sticky top-0 z-20 border border-slate-300 bg-blue-50 px-3 py-2">전월 매출</th><th className="sticky top-0 z-20 border border-slate-300 bg-orange-50 px-3 py-2">당월 매출</th><th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">비교 결과</th><th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">확인 내용</th></tr></thead>
                <tbody>{visibleExistingRows.map((row) => <tr key={`${row.code}|${row.name}`} onClick={() => openListStoreEditor(row)} className="cursor-pointer hover:bg-orange-50/50"><td className="border border-slate-300 px-3 py-2">{row.code}</td><td className="border border-slate-300 px-3 py-2 text-left font-semibold text-blue-700 hover:underline">{row.name}</td><td className="border border-slate-300 px-3 py-2 text-right font-semibold">{won(row.prevAmount)}</td><td className="border border-slate-300 px-3 py-2 text-right font-semibold">{won(row.currentAmount)}</td><td className="border border-slate-300 px-3 py-2"><span className={`rounded-full px-3 py-1 font-bold ${badgeClass(row.statusLabel)}`}>{row.statusLabel}</span></td><td className="border border-slate-300 px-3 py-2 text-left text-slate-600">{row.note}</td></tr>)}</tbody>
              </table>

              </div>
              <div className="min-h-0 overflow-y-auto bg-white pl-2">
                {listEditDraft ? (
              <div className="p-4">
                <div className="flex flex-wrap items-start justify-between gap-3 border-b border-slate-100 pb-4">
                  <div>
                    <div className="flex items-center gap-2"><h2 className="text-lg font-black text-slate-900">거래처 기준정보</h2><span className={`rounded-full px-2.5 py-1 text-[11px] font-extrabold ${listEditDraft.status === "거래중" ? "bg-emerald-100 text-emerald-800" : listEditDraft.status === "기타" ? "bg-amber-100 text-amber-800" : "bg-slate-200 text-slate-600"}`}>{listEditDraft.status}</span></div>
                    <button type="button" title="거래처명 변경 이력 확인" onClick={() => setNameHistoryOpen(true)} className="mt-2 text-left text-base font-black text-blue-700 hover:underline">{listEditDraft.name}</button>
                  </div>
                  <div className="flex gap-2"><button type="button" onClick={() => { setListEditCode(""); setListEditDraft(null); }} className="h-10 rounded-xl border border-slate-300 bg-white px-4 text-xs font-black text-slate-700 hover:bg-slate-50">← 목록으로 돌아가기</button><button type="button" onClick={saveListEditDraft} className="h-10 rounded-xl bg-blue-600 px-6 text-xs font-black text-white hover:bg-blue-700">저장</button></div>
                </div>

                {nameHistoryOpen && (
                  <div className="mt-3 rounded-xl border border-blue-200 bg-blue-50/40 p-3 text-xs">
                    <div className="flex items-center justify-between"><strong>거래처명 변경 이력 · {listEditDraft.code}</strong><button type="button" onClick={() => setNameHistoryOpen(false)} className="font-bold text-blue-700">닫기 ×</button></div>
                    {(listEditDraft.history || []).filter((entry) => entry.content.startsWith("거래처명 변경:")).length ? (
                      <div className="mt-2 space-y-1">{(listEditDraft.history || []).filter((entry) => entry.content.startsWith("거래처명 변경:")).map((entry) => <div key={entry.id} className="rounded-lg bg-white px-3 py-2"><span className="mr-3 text-slate-500">{entry.createdAt.slice(0, 10)}</span>{entry.content}</div>)}</div>
                    ) : <p className="mt-2 text-slate-500">기록된 거래처명 변경 이력이 없습니다. 기존 변경 내역은 자동으로 복원되지 않습니다.</p>}
                  </div>
                )}
                <div className="mt-4 grid gap-x-5 gap-y-3 lg:grid-cols-2">
                  <label className="text-[11px] font-extrabold text-slate-600">사업자번호<input value={listEditDraft.code} readOnly className="mt-1 h-10 w-full rounded-xl border border-slate-200 bg-slate-50 px-3 text-xs font-bold text-slate-500" /></label>
                  <label className="text-[11px] font-extrabold text-slate-600">거래처명 · 변경 시 저장 후 이력 기록<input value={listEditDraft.name} onChange={(event) => setListEditDraft({ ...listEditDraft, name: event.target.value })} className="mt-1 h-10 w-full rounded-xl border border-slate-300 bg-white px-3 text-xs font-bold text-slate-700" /></label>
                  <label className="text-[11px] font-extrabold text-slate-600">담당자 <span className="font-semibold text-slate-400">· 기준정보 수정 가능</span><select value={normalizeManager(listEditDraft.manager)} onChange={(event) => setListEditDraft({ ...listEditDraft, manager: normalizeManager(event.target.value) })} className="mt-1 h-10 w-full rounded-xl border border-slate-300 bg-white px-3 text-xs font-bold"><option value="">미지정</option>{managerOptions.map((manager) => <option key={manager} value={manager}>{manager}</option>)}</select></label>
                  <label className="text-[11px] font-extrabold text-slate-600">매장/비매장<select value={listEditDraft.storeType === "매장" ? "매장" : "비매장"} onChange={(event) => { const value = event.target.value as StoreType; setListEditDraft({ ...listEditDraft, storeType: value, channel: value }); }} className="mt-1 h-10 w-full rounded-xl border border-slate-300 bg-white px-3 text-xs font-bold"><option value="매장">매장</option><option value="비매장">비매장</option></select></label>
                  <label className="text-[11px] font-extrabold text-slate-600">브랜드 <span className="font-semibold text-blue-500">· 기준정보 관리값</span><input list="monthly-list-brand-options" value={listEditDraft.brand || listEditDraft.name} onChange={(event) => setListEditDraft({ ...listEditDraft, brand: event.target.value })} className="mt-1 h-10 w-full rounded-xl border border-slate-300 bg-white px-3 text-xs font-bold outline-none focus:border-blue-500" /><datalist id="monthly-list-brand-options">{brandOptions.map((brand) => <option key={brand} value={brand} />)}</datalist></label>
                  <label className="text-[11px] font-extrabold text-slate-600">거래상태 <span className="font-semibold text-blue-500">· 기준정보 관리값</span><select value={listEditDraft.status} onChange={(event) => setListEditDraft({ ...listEditDraft, status: event.target.value as Store["status"] })} className={`mt-1 h-10 w-full rounded-xl border px-3 text-xs font-black ${listEditDraft.status === "거래중" ? "border-emerald-200 bg-emerald-50 text-emerald-800" : listEditDraft.status === "기타" ? "border-amber-300 bg-amber-50 text-amber-800" : "border-slate-300 bg-slate-100 text-slate-700"}`}><option value="거래중">거래중</option><option value="기타">기타</option><option value="거래종료">거래종료</option></select></label>
                  <label className="lg:col-span-2 text-[11px] font-extrabold text-slate-600">거래처 메모 <span className="font-semibold text-slate-400">· 특이사항 / 변경 사유 / 관리 메모</span><textarea value={listEditDraft.memo || ""} onChange={(event) => setListEditDraft({ ...listEditDraft, memo: event.target.value })} rows={3} placeholder="예: 사업자번호 변경, 전년동월 비교 시 이전 코드 포함" className="mt-1 w-full resize-y rounded-xl border border-slate-300 bg-white px-3 py-2 text-xs font-semibold outline-none focus:border-blue-500" /></label>
                  <label className="text-[11px] font-extrabold text-slate-600">비교 결과 수동 분류<select value={listEditDraft.comparisonResultOverride || ""} onChange={(event) => setListEditDraft({ ...listEditDraft, comparisonResultOverride: event.target.value === "기타" ? "기타" : undefined, comparisonNote: event.target.value === "기타" ? listEditDraft.comparisonNote : "" })} className="mt-1 h-10 w-full rounded-xl border border-slate-300 bg-white px-3 text-xs font-bold"><option value="">자동 판정</option><option value="기타">기타</option></select></label>
                  <label className="text-[11px] font-extrabold text-slate-600">기타 내용<input value={listEditDraft.comparisonNote || ""} disabled={listEditDraft.comparisonResultOverride !== "기타"} onChange={(event) => setListEditDraft({ ...listEditDraft, comparisonNote: event.target.value })} placeholder={listEditDraft.comparisonResultOverride === "기타" ? "기타 분류 내용을 입력하세요" : "'기타' 선택 시 입력 가능"} className="mt-1 h-10 w-full rounded-xl border border-slate-300 bg-white px-3 text-xs font-semibold disabled:bg-slate-100 disabled:text-slate-400" /></label>
                </div>

                <div className="mt-5 rounded-2xl border border-blue-200 bg-blue-50/40 p-4">
                  <div className="flex flex-wrap items-center justify-between gap-2"><div><h3 className="text-sm font-black text-slate-900">이전 거래처 정보 <span className="text-blue-600">(전년동월 비교용)</span></h3><p className="mt-1 text-[11px] font-semibold text-slate-500">사업자번호나 거래처명이 바뀐 경우 이전 정보를 현재 거래처에 연결합니다. 현재 리스트에는 하나의 거래처로 표시됩니다. 매출 이관은 당월·전월·전년동월의 기존 코드 매출일자를 유지한 채 현재 코드로 통합합니다.</p></div></div>
                  <div className="mt-3 grid gap-2 lg:grid-cols-[180px_minmax(220px,1fr)_minmax(220px,1fr)_100px]"><input value={previousCodeDraft} onChange={(event) => setPreviousCodeDraft(event.target.value)} placeholder="이전 사업자번호" className="h-10 rounded-xl border border-slate-300 bg-white px-3 text-xs font-semibold" /><input value={previousNameDraft} onChange={(event) => setPreviousNameDraft(event.target.value)} placeholder="이전 거래처명" className="h-10 rounded-xl border border-slate-300 bg-white px-3 text-xs font-semibold" /><input value={previousMemoDraft} onChange={(event) => setPreviousMemoDraft(event.target.value)} placeholder="메모 (선택)" className="h-10 rounded-xl border border-slate-300 bg-white px-3 text-xs font-semibold" /><button type="button" onClick={addPreviousStoreMapping} className="h-10 rounded-xl bg-blue-600 px-3 text-xs font-black text-white hover:bg-blue-700">+ 추가</button></div>
                  <div className="mt-3 overflow-hidden rounded-xl border border-slate-200 bg-white">
                    {codeMappings.filter((mapping) => norm(mapping.currentCode) === norm(listEditDraft.code)).length ? <table className="w-full border-collapse text-center text-[11px]"><thead><tr className="bg-slate-50"><th className="border border-slate-200 px-2 py-2">이전 사업자번호</th><th className="border border-slate-200 px-2 py-2">이전 거래처명</th><th className="border border-slate-200 px-2 py-2">메모</th><th className="w-24 border border-slate-200 px-2 py-2">매출 통합</th><th className="w-16 border border-slate-200 px-2 py-2">삭제</th></tr></thead><tbody>{codeMappings.filter((mapping) => norm(mapping.currentCode) === norm(listEditDraft.code)).map((mapping) => <tr key={mapping.id}><td className="border border-slate-200 px-2 py-2 font-bold">{mapping.oldCode || "-"}</td><td className="border border-slate-200 px-2 py-2 text-left font-semibold">{mapping.oldName || "-"}</td><td className="border border-slate-200 px-2 py-2 text-left text-slate-600">{mapping.memo || "-"}</td><td className="border border-slate-200 px-2 py-2"><button type="button" disabled={!mapping.oldCode || Boolean(storeCodeMigrationBusy)} onClick={() => migratePreviousStoreSalesToCurrent(mapping)} className="rounded-lg border border-blue-200 bg-blue-50 px-2 py-1 font-black text-blue-700 hover:bg-blue-100 disabled:cursor-not-allowed disabled:opacity-40">{storeCodeMigrationBusy === mapping.id ? "이관 중..." : "매출 이관"}</button></td><td className="border border-slate-200 px-2 py-2"><button type="button" disabled={Boolean(storeCodeMigrationBusy)} onClick={() => deletePreviousStoreMapping(mapping.id)} className="rounded-lg border border-red-200 bg-red-50 px-2 py-1 font-black text-red-600 hover:bg-red-100 disabled:cursor-not-allowed disabled:opacity-40">삭제</button></td></tr>)}</tbody></table> : <div className="px-3 py-5 text-center text-xs font-semibold text-slate-400">등록된 이전 거래처 정보가 없습니다.</div>}
                  </div>
                </div>
              </div>

                ) : (
                  <div className="flex h-full min-h-[420px] items-center justify-center p-8 text-center">
                    <div><div className="text-sm font-black text-slate-600">수정할 거래처를 선택해주세요.</div><div className="mt-2 text-[11px] font-semibold text-slate-400">왼쪽 거래처 리스트는 독립적으로 스크롤되며, 선택한 거래처의 편집 화면은 오른쪽에 고정됩니다.</div></div>
                  </div>
                )}
              </div>
            </div>
          )}

          {listTab === "전년동월 리스트" && (
            <table className="w-full min-w-[1350px] border-separate border-spacing-0 text-center text-xs whitespace-nowrap">
              <thead>
                <tr className="bg-slate-100">
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">전년 사업자번호</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">전년 거래처명</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-emerald-50 px-3 py-2">전년동월 매출</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">비교 결과</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">기존 리스트 연결</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">확인 내용</th>
                </tr>
              </thead>
              <tbody>
                {visiblePrevYearRows.map((row) => (
                  <tr key={`${row.code}|${row.name}`} className="hover:bg-orange-50/50">
                    <td className="border border-slate-300 px-3 py-2">{row.code}</td>
                    <td className="border border-slate-300 px-3 py-2 text-left font-semibold">{row.name}</td>
                    <td className="border border-slate-300 px-3 py-2 text-right font-semibold">{won(row.amount)}</td>
                    <td className="border border-slate-300 px-3 py-2"><span className={`rounded-full px-3 py-1 font-bold ${badgeClass(row.statusLabel)}`}>{row.statusLabel}</span></td>
                    <td className="border border-slate-300 px-3 py-2 text-left">{row.matchedCode ? `${row.matchedCode} / ${row.matchedName}` : "-"}</td>
                    <td className="border border-slate-300 px-3 py-2 text-left text-slate-600">{row.note}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}

          {listTab === "총 거래처 리스트" && (
            <table className="w-full min-w-[1400px] border-separate border-spacing-0 text-center text-xs whitespace-nowrap">
              <thead>
                <tr className="bg-slate-100">
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">사업자번호</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">거래처명</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">담당자</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">채널</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">매장구분</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">브랜드</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">상태</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">관리</th>
                </tr>
              </thead>
              <tbody>
                {visibleTotalRows.map((row) => (
                  <tr key={row.code} className="hover:bg-orange-50/50">
                    <td className="border border-slate-300 px-3 py-2">{row.code}</td>
                    <td className="border border-slate-300 px-3 py-2 text-left font-semibold">{row.name}</td>
                    <td className="border border-slate-300 px-3 py-2 font-bold">{row.manager ? normalizeManager(row.manager) : "미지정"}</td>
                    <td className="border border-slate-300 px-3 py-2">{row.channel}</td>
                    <td className="border border-slate-300 px-3 py-2">{row.storeType}</td>
                    <td className="border border-slate-300 px-3 py-2 text-left">{row.brand}</td>
                    <td className="border border-slate-300 px-3 py-2"><span className={`rounded-full px-3 py-1 font-bold ${row.status === "거래중" ? "bg-emerald-100 text-emerald-800" : row.status === "기타" ? "bg-amber-100 text-amber-900" : "bg-slate-200 text-slate-700"}`}>{row.status}</span></td>
                    <td className="border border-slate-300 px-3 py-2">
                      <button
                        type="button"
                        onClick={() => deleteStoreFromMaster(row)}
                        className="rounded-md border border-red-200 bg-red-50 px-2.5 py-1 text-[11px] font-black text-red-700 hover:bg-red-100"
                      >
                        삭제
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}

          {section === "reference" && listTab === "기타 관리" && !(otherTab === "담당자 관리" && managerSubTab === "EST 담당자 관리") && (
            <table className="w-full min-w-[1150px] border-separate border-spacing-0 text-center text-xs whitespace-nowrap">
              <thead>
                <tr className="bg-slate-100">
                  <th className="sticky top-0 z-20 w-12 border border-slate-300 bg-slate-100 px-2 py-2">
                    <input
                      type="checkbox"
                      checked={allVisibleSelected}
                      onChange={toggleVisibleSelection}
                      aria-label="검색결과 전체 선택"
                      className="h-4 w-4 accent-blue-600"
                    />
                  </th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">사업자번호</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">거래처명</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-blue-50 px-3 py-2">현재 담당자</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-orange-50 px-3 py-2">현재 브랜드</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">채널</th>
                  <th className="sticky top-0 z-20 border border-slate-300 bg-slate-100 px-3 py-2">상태</th>
                </tr>
              </thead>
              <tbody>
                {visibleOtherRows.map((row) => {
                  const checked = selectedCodes.has(row.code);
                  return (
                    <tr
                      key={row.code}
                      className={checked ? "bg-blue-50" : "hover:bg-orange-50/50"}
                      onClick={() => toggleSelected(row.code)}
                    >
                      <td className="border border-slate-300 px-2 py-2">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleSelected(row.code)}
                          onClick={(event) => event.stopPropagation()}
                          aria-label={`${row.name} 선택`}
                          className="h-4 w-4 accent-blue-600"
                        />
                      </td>
                      <td className="border border-slate-300 px-3 py-2">{row.code}</td>
                      <td className="border border-slate-300 px-3 py-2 text-left font-semibold">{row.name}</td>
                      <td className="border border-slate-300 px-3 py-2 font-bold">{row.manager ? normalizeManager(row.manager) : "미지정"}</td>
                      <td className="border border-slate-300 px-3 py-2 text-left">
                        {otherTab === "브랜드 관리" ? (
                          <input
                            list="store-brand-options"
                            value={brandDrafts[row.code] ?? row.brand ?? ""}
                            onChange={(event) => setBrandDrafts((previous) => ({ ...previous, [row.code]: event.target.value }))}
                            onClick={(event) => event.stopPropagation()}
                            placeholder="브랜드 입력"
                            className="h-8 w-full min-w-[220px] rounded-lg border border-orange-200 bg-orange-50 px-2 text-xs font-semibold text-slate-900 outline-none focus:border-orange-500"
                          />
                        ) : (row.brand || "미지정")}
                      </td>
                      <td className="border border-slate-300 px-3 py-2">
                        {otherTab === "채널 관리" ? (
                          <select
                            value={row.channel === "매장" ? "매장" : row.channel === "비매장" ? "비매장" : ""}
                            onChange={(event) => {
                              event.stopPropagation();
                              const nextChannel = event.target.value as Channel;
                              if (!nextChannel) return;
                              setStores(
                                totalRows.map((store) =>
                                  store.code === row.code ? { ...store, channel: nextChannel } : store,
                                ),
                              );
                            }}
                            onClick={(event) => event.stopPropagation()}
                            className="h-8 min-w-[92px] rounded-lg border border-slate-300 bg-white px-2 text-xs font-bold text-slate-800 outline-none focus:border-blue-500"
                            aria-label={`${row.name} 채널 1 선택`}
                          >
                            <option value="">선택</option>
                            <option value="매장">매장</option>
                            <option value="비매장">비매장</option>
                          </select>
                        ) : (
                          row.channel
                        )}
                      </td>
                      <td className="border border-slate-300 px-3 py-2">
                        {otherTab === "거래상태 관리" ? (
                          <div className="flex items-center justify-center gap-1.5" onClick={(event) => event.stopPropagation()}>
                            <select value={row.status} onChange={(event) => updateSingleStoreStatus(row.code, event.target.value as Store["status"])} className={`h-8 rounded-lg border px-2 text-xs font-extrabold ${row.status === "거래중" ? "border-emerald-200 bg-emerald-50 text-emerald-800" : row.status === "기타" ? "border-amber-300 bg-amber-50 text-amber-800" : "border-slate-300 bg-slate-100 text-slate-700"}`}>
                              <option value="거래중">거래중</option><option value="거래종료">거래종료</option><option value="기타">기타</option>
                            </select>
                            {row.status === "기타" && <button type="button" onClick={() => setHistoryStoreCode(row.code)} className="h-8 rounded-lg border border-amber-300 bg-amber-50 px-2 text-[11px] font-extrabold text-amber-800 hover:bg-amber-100">히스토리</button>}
                          </div>
                        ) : (
                          <span className={`rounded-full px-3 py-1 font-bold ${row.status === "거래중" ? "bg-emerald-100 text-emerald-800" : row.status === "기타" ? "bg-amber-100 text-amber-900" : "bg-slate-200 text-slate-700"}`}>{row.status}</span>
                        )}
                      </td>
                    </tr>
                  );
                })}
                {!visibleOtherRows.length && (
                  <tr>
                    <td colSpan={7} className="border border-slate-300 px-4 py-12 text-center text-sm text-slate-500">
                      검색 조건에 맞는 거래처가 없습니다.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          )}
          {section === "reference" && otherTab === "거래상태 관리" && historyStoreCode && (() => {
            const historyStore = totalRows.find((row) => row.code === historyStoreCode);
            if (!historyStore || historyStore.status !== "기타") return null;
            return (
              <div className="m-3 rounded-2xl border-2 border-amber-300 bg-amber-50 p-4 shadow-sm">
                <div className="flex items-start justify-between gap-3">
                  <div><div className="text-sm font-black text-amber-950">기타 거래처 히스토리 · {historyStore.name}</div><div className="mt-1 text-[11px] font-semibold text-amber-800">거래상태가 기타일 때만 새 기록을 작성할 수 있습니다.</div></div>
                  <button type="button" onClick={() => { setHistoryStoreCode(""); setHistoryContent(""); }} className="rounded-lg px-2 py-1 text-sm font-black text-amber-700 hover:bg-amber-100">×</button>
                </div>
                <div className="mt-3 grid gap-2 lg:grid-cols-[150px_minmax(0,1fr)_110px]">
                  <select value={historyCategory} onChange={(event) => setHistoryCategory(event.target.value as StoreHistoryEntry["category"])} className="h-10 rounded-xl border border-amber-300 bg-white px-3 text-xs font-bold">
                    <option value="일시중단">일시중단</option><option value="휴업">휴업</option><option value="폐업확인중">폐업확인중</option><option value="재거래예정">재거래예정</option><option value="담당자변경">담당자변경</option><option value="기타">기타</option>
                  </select>
                  <input value={historyContent} onChange={(event) => setHistoryContent(event.target.value)} onKeyDown={(event) => { if (event.key === "Enter") saveStoreHistory(); }} placeholder="히스토리 내용을 입력하세요" className="h-10 rounded-xl border border-amber-300 bg-white px-3 text-xs font-semibold outline-none focus:border-amber-500" />
                  <button type="button" onClick={saveStoreHistory} className="h-10 rounded-xl bg-amber-600 px-3 text-xs font-black text-white hover:bg-amber-700">히스토리 저장</button>
                </div>
                <div className="mt-3 overflow-hidden rounded-xl border border-amber-200 bg-white">
                  {(historyStore.history || []).length ? (historyStore.history || []).map((entry) => <div key={entry.id} className="grid gap-2 border-b border-amber-100 px-3 py-2 text-[11px] last:border-b-0 lg:grid-cols-[130px_90px_minmax(0,1fr)_70px]"><span className="font-bold text-slate-500">{new Date(entry.createdAt).toLocaleString("ko-KR")}</span><span className="font-extrabold text-amber-800">{entry.category}</span><span className="font-semibold text-slate-800">{entry.content}</span><span className="text-right font-bold text-slate-500">{entry.author || "-"}</span></div>) : <div className="px-3 py-5 text-center text-xs font-semibold text-slate-400">아직 저장된 히스토리가 없습니다.</div>}
                </div>
              </div>
            );
          })()}
          {section === "reference" && listTab === "기타 관리" && !(otherTab === "담당자 관리" && managerSubTab === "EST 담당자 관리") && (
            <div className="border-t-4 border-slate-500 bg-slate-100 px-4 py-2 text-center text-[11px] font-extrabold text-slate-600">표 끝</div>
          )}
        </div>
      </div>
      {manualStoreMigrationOpen && (
        <div
          className="fixed inset-0 z-[260] flex items-center justify-center bg-slate-950/45 p-4"
          onMouseDown={(event) => { if (event.target === event.currentTarget && !storeCodeMigrationBusy) setManualStoreMigrationOpen(false); }}
        >
          <div className="w-full max-w-2xl overflow-hidden rounded-2xl border border-violet-200 bg-white shadow-2xl">
            <div className="flex items-start justify-between gap-3 border-b border-slate-200 bg-violet-50 px-5 py-4">
              <div>
                <h3 className="text-base font-black text-slate-900">거래처 매출 이관</h3>
                <p className="mt-1 text-[11px] font-semibold text-slate-500">거래처코드와 거래처명이 서로 달라도, 같은 사장님/같은 실제 거래처라면 기존 코드의 매출을 현재 코드로 통합할 수 있습니다.</p>
              </div>
              <button type="button" disabled={Boolean(storeCodeMigrationBusy)} onClick={() => setManualStoreMigrationOpen(false)} className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-bold text-slate-600 disabled:opacity-40">닫기</button>
            </div>
            <div className="space-y-4 p-5">
              <div className="grid gap-3 md:grid-cols-2">
                <label className="text-[11px] font-extrabold text-slate-600">
                  기존 거래처코드 <span className="font-semibold text-red-500">· 없어질 코드</span>
                  <input value={manualMigrationOldCode} onChange={(event) => setManualMigrationOldCode(event.target.value)} placeholder="예: 1234567891" className="mt-1 h-10 w-full rounded-xl border border-slate-300 bg-white px-3 text-xs font-bold outline-none focus:border-violet-500" />
                  {manualMigrationOldCode.trim() && <span className="mt-1 block text-[10px] font-semibold text-slate-400">{totalRows.find((row) => norm(row.code) === norm(manualMigrationOldCode))?.name || "총 거래처 리스트에 없는 코드도 매출 데이터에 존재하면 이관할 수 있습니다."}</span>}
                </label>
                <label className="text-[11px] font-extrabold text-slate-600">
                  현재 거래처코드 <span className="font-semibold text-emerald-600">· 남길 코드</span>
                  <input value={manualMigrationCurrentCode} onChange={(event) => setManualMigrationCurrentCode(event.target.value)} placeholder="예: 5678912345" className="mt-1 h-10 w-full rounded-xl border border-slate-300 bg-white px-3 text-xs font-bold outline-none focus:border-violet-500" />
                  {manualMigrationCurrentCode.trim() && <span className="mt-1 block text-[10px] font-semibold text-slate-400">{totalRows.find((row) => norm(row.code) === norm(manualMigrationCurrentCode))?.name || "현재 코드는 총 거래처 리스트에 존재해야 합니다."}</span>}
                </label>
              </div>
              <div className="rounded-xl border border-amber-200 bg-amber-50 p-3 text-[11px] font-semibold leading-5 text-amber-900">
                기준월 {month}의 당월 매출과 전월({previousMonth(month)}), 전년동월({previousYearMonth(month)}) 매출을 함께 현재 코드로 통합합니다. 매출일자·품목·수량·단가·매출·이익금액은 그대로 유지됩니다.
              </div>
              <div className="flex justify-end gap-2">
                <button type="button" disabled={Boolean(storeCodeMigrationBusy)} onClick={() => setManualStoreMigrationOpen(false)} className="h-10 rounded-xl border border-slate-300 bg-white px-4 text-xs font-bold text-slate-600 disabled:opacity-40">취소</button>
                <button type="button" disabled={Boolean(storeCodeMigrationBusy) || !manualMigrationOldCode.trim() || !manualMigrationCurrentCode.trim()} onClick={() => void migrateManualStoreSales()} className="h-10 rounded-xl bg-violet-600 px-5 text-xs font-black text-white hover:bg-violet-700 disabled:cursor-not-allowed disabled:opacity-40">{storeCodeMigrationBusy === "manual-store-code-migration" ? "이관 중..." : "매출 이관 실행"}</button>
              </div>
            </div>
          </div>
        </div>
      )}
      </main>
    </div>
  );
}

function MappingPage({
  stores,
  setStores,
  sales,
  month,
  codeMappings,
  setCodeMappings,
}: {
  stores: Store[];
  setStores: (v: Store[]) => void;
  sales: SalesRecord[];
  month: string;
  codeMappings: StoreCodeMapping[];
  setCodeMappings: (v: StoreCodeMapping[]) => void;
}) {
  const empty: Store = {
    code: "",
    name: "",
    channel: "도매",
    manager: "",
    storeType: "비매장",
    brand: "당월 신규 거래처",
    status: "거래중",
  };
  const [form, setForm] = useState<Store>(empty);
  const [search, setSearch] = useState("");
  const [searchDraft, setSearchDraft] = useState("");
  const [statusFilter, setStatusFilter] = useState<
    "all" | "active" | "inactive"
  >("active");
  const [mappingListOpen, setMappingListOpen] = useState(false);
  const [mappingModalOpen, setMappingModalOpen] = useState(false);
  const rows = stores
    .filter(
      (s) =>
        statusFilter === "all" ||
        (statusFilter === "active" && s.status === "거래중") ||
        (statusFilter === "inactive" && s.status === "거래종료"),
    )
    .filter((s) =>
      `${s.code} ${s.name} ${s.channel} ${s.manager} ${s.brand}`
        .toLowerCase()
        .includes(search.toLowerCase()),
    );
  const activeCount = stores.filter((s) => s.status === "거래중").length;
  const inactiveCount = stores.filter((s) => s.status === "거래종료").length;

  function save() {
    if (!form.code || !form.name)
      return alert("거래처코드와 거래처명은 필수입니다.");
    const exists = stores.some((s) => s.code === form.code);
    setStores(
      exists
        ? stores.map((s) => (s.code === form.code ? form : s))
        : [...stores, form],
    );
    setForm(empty);
  }

  function toggleStatus(store: Store, e: React.MouseEvent<HTMLButtonElement>) {
    e.stopPropagation();
    const nextStatus: Store["status"] =
      store.status === "거래중" ? "거래종료" : "거래중";
    setStores(
      stores.map((s) =>
        s.code === store.code ? { ...s, status: nextStatus } : s,
      ),
    );
    if (form.code === store.code) setForm({ ...store, status: nextStatus });
  }

  function deleteStore(store: Store, e: React.MouseEvent<HTMLButtonElement>) {
    e.stopPropagation();
    const usedCount = sales.filter((r) => r.storeCode === store.code).length;
    const warning = usedCount
      ? `\n\n이 거래처는 매출 데이터 ${usedCount.toLocaleString("ko-KR")}건에 사용되고 있습니다. 삭제해도 기존 매출 데이터는 남아 있지만, 거래처 매핑 정보는 삭제됩니다.`
      : "";
    if (!confirm(`${store.name} 거래처를 삭제할까요?${warning}`)) return;
    setStores(stores.filter((s) => s.code !== store.code));
    if (form.code === store.code) setForm(empty);
  }

  async function upload(file: File | null) {
    if (!file) return;
    const rows = await readFileRows(file);
    const parsed: Store[] = rows
      .map((r) => {
        const channel = normalizeChannel(r["채널1"] ?? r["채널"]);
        return {
          code: norm(r["거래처코드"] ?? r["거래처 코드"] ?? r["매장코드"]),
          name: norm(r["거래처명"] ?? r["매장명"]),
          channel,
          manager: norm(r["담당자"]) as Manager,
          storeType: normalizeStoreType(r["채널2"] ?? r["매장구분"], channel),
          brand: displayBrand(r["브랜드"]),
          status: normalizeStatus(r["거래상태"]),
        };
      })
      .filter((s) => s.code && s.name);

    const map = new Map(stores.map((s) => [s.code, s]));
    parsed.forEach((s) => map.set(s.code, { ...map.get(s.code), ...s }));
    setStores(Array.from(map.values()));
    alert(`거래처 매핑 ${parsed.length}건을 반영했습니다.`);
  }

  const currentSalesStores = useMemo(() => {
    const map = new Map<string, { code: string; name: string }>();
    sales
      .filter(
        (r) =>
          r.period === "current" &&
          inRange(r.saleDate, monthStart(month), monthEnd(month)),
      )
      .forEach((r) => {
        if (!map.has(r.storeCode))
          map.set(r.storeCode, { code: r.storeCode, name: r.storeName });
      });
    return Array.from(map.values()).sort((a, b) =>
      a.name.localeCompare(b.name, "ko-KR"),
    );
  }, [sales, month]);

  const mappingCheckRows = useMemo(() => {
    const currentByCode = new Map(currentSalesStores.map((s) => [s.code, s]));
    const currentByName = new Map<string, { code: string; name: string }>();
    currentSalesStores.forEach((s) => {
      const key = normalizeStoreNameKey(s.name);
      if (key && !currentByName.has(key)) currentByName.set(key, s);
    });

    const sourceMap = new Map<
      string,
      { period: PeriodType; code: string; name: string; amount: number }
    >();
    sales
      .filter((r) => r.period === "prevYear" && r.refMonth === month)
      .forEach((r) => {
        const key = `${r.period}|${r.storeCode}|${r.storeName}`;
        const item = sourceMap.get(key) || {
          period: r.period,
          code: r.storeCode,
          name: r.storeName,
          amount: 0,
        };
        item.amount += r.salesAmount;
        sourceMap.set(key, item);
      });

    return Array.from(sourceMap.values())
      .map((r) => {
        const byCode = currentByCode.get(r.code);
        const byName = currentByName.get(normalizeStoreNameKey(r.name));
        const manual = codeMappings.find(
          (m) =>
            norm(m.oldCode) === norm(r.code) &&
            (!m.oldName ||
              normalizeStoreNameKey(m.oldName) ===
                normalizeStoreNameKey(r.name)),
        );
        let category = "수동 매핑 필요";
        let reason = "당월 매출이 없어 전년동월 업로드 거래처 기준으로 표시";
        let targetCode = "";
        let targetName = "";

        if (manual) {
          category = "수동 매핑 완료";
          reason = "사용자가 현재 거래처로 직접 매핑함";
          targetCode = manual.currentCode;
          targetName = manual.currentName;
        } else if (
          byCode &&
          normalizeStoreNameKey(byCode.name) === normalizeStoreNameKey(r.name)
        ) {
          category = "자동 매핑";
          reason = "거래처명과 거래처코드가 모두 당월과 같음";
          targetCode = byCode.code;
          targetName = byCode.name;
        } else if (byCode) {
          category = "자동 매핑";
          reason = "거래처코드가 당월과 같음";
          targetCode = byCode.code;
          targetName = byCode.name;
        } else if (byName) {
          category = "자동 매핑";
          reason = "거래처명이 당월과 같음";
          targetCode = byName.code;
          targetName = byName.name;
        }

        return { ...r, category, reason, targetCode, targetName };
      })
      .sort(
        (a, b) =>
          a.category.localeCompare(b.category, "ko-KR") ||
          a.name.localeCompare(b.name, "ko-KR"),
      );
  }, [sales, month, currentSalesStores, codeMappings]);

  const mappingSummary = useMemo(() => {
    return mappingCheckRows.reduce(
      (acc, row) => {
        acc[row.category] = (acc[row.category] || 0) + 1;
        return acc;
      },
      {} as Record<string, number>,
    );
  }, [mappingCheckRows]);

  function saveManualMapping(row: {
    code: string;
    name: string;
    targetCode: string;
    targetName: string;
  }) {
    const currentCode = window.prompt(
      "현재 거래처코드를 입력하세요.",
      row.targetCode || "",
    );
    if (!currentCode) return;
    const matched =
      currentSalesStores.find((s) => s.code === currentCode) ||
      stores.find((s) => s.code === currentCode);
    const currentName = window.prompt(
      "현재 거래처명을 입력하세요.",
      row.targetName || matched?.name || "",
    );
    if (!currentName) return;
    const next: StoreCodeMapping = {
      id: `${row.code}|${row.name}|${currentCode}`,
      oldCode: row.code,
      oldName: row.name,
      currentCode,
      currentName,
    };
    setCodeMappings([
      ...codeMappings.filter(
        (m) =>
          !(
            norm(m.oldCode) === norm(row.code) &&
            normalizeStoreNameKey(m.oldName) === normalizeStoreNameKey(row.name)
          ),
      ),
      next,
    ]);
  }

  function deleteManualMapping(row: { code: string; name: string }) {
    setCodeMappings(
      codeMappings.filter(
        (m) =>
          !(
            norm(m.oldCode) === norm(row.code) &&
            normalizeStoreNameKey(m.oldName) === normalizeStoreNameKey(row.name)
          ),
      ),
    );
  }

  return (
    <div className="rounded-xl border border-gray-300/70 bg-white/80 p-4 shadow-sm backdrop-blur">
      <div className="mb-3 flex flex-col gap-2 lg:flex-row lg:items-center lg:justify-between">
        <div>
          <h2 className="text-base font-bold">거래처 매핑관리</h2>
        </div>
        <label className="shrink-0 cursor-pointer rounded-md bg-green-600 px-2 py-1 text-[11px] font-semibold text-white">
          매핑 엑셀 업로드
          <input
            type="file"
            accept=".xlsx,.xls,.csv"
            className="hidden"
            onChange={(e) => upload(e.target.files?.[0] || null)}
          />
        </label>
      </div>

      <div className="sticky top-0 z-20 mb-3 rounded-xl border border-blue-100 bg-blue-50/80 p-2 shadow-sm backdrop-blur">
        <div className="flex flex-wrap items-center gap-2">
          <input
            value={searchDraft}
            onChange={(e) => {
              const value = e.target.value;
              setSearchDraft(value);
              if (!value.trim()) setSearch("");
            }}
            onKeyDown={(e) => {
              if (e.key === "Enter") {
                setSearch(searchDraft.trim());
                setMappingListOpen(true);
              }
            }}
            placeholder="거래처 검색"
            className="h-8 w-[260px] rounded-lg border border-slate-300 bg-white px-2 py-1 text-xs outline-none focus:border-blue-500 focus:ring-2 focus:ring-blue-100"
          />
          <div className="flex overflow-hidden rounded-lg border border-slate-300 bg-white text-xs font-semibold shadow-sm">
            <button
              type="button"
              onClick={() => {
                setStatusFilter("all");
                setMappingListOpen(true);
              }}
              className={`px-3 py-1.5 ${statusFilter === "all" ? "bg-slate-900 text-white" : "text-slate-600 hover:bg-slate-50"}`}
            >
              전체 {stores.length.toLocaleString("ko-KR")}
            </button>
            <button
              type="button"
              onClick={() => {
                setStatusFilter("active");
                setMappingListOpen(true);
              }}
              className={`border-l border-slate-200 px-3 py-1.5 ${statusFilter === "active" ? "bg-emerald-600 text-white" : "text-slate-600 hover:bg-slate-50"}`}
            >
              활성 {activeCount.toLocaleString("ko-KR")}
            </button>
            <button
              type="button"
              onClick={() => {
                setStatusFilter("inactive");
                setMappingListOpen(true);
              }}
              className={`border-l border-slate-200 px-3 py-1.5 ${statusFilter === "inactive" ? "bg-slate-600 text-white" : "text-slate-600 hover:bg-slate-50"}`}
            >
              비활성 {inactiveCount.toLocaleString("ko-KR")}
            </button>
          </div>
          <button
            type="button"
            onClick={() => setMappingListOpen((v) => !v)}
            className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700 shadow-sm hover:bg-slate-50"
          >
            {mappingListOpen ? "거래처 목록 닫기" : "거래처 목록 열기"}
          </button>
          <button
            type="button"
            onClick={() => setMappingModalOpen(true)}
            className="rounded-lg bg-orange-500 px-3 py-1.5 text-xs font-semibold text-white shadow-sm hover:bg-orange-600"
          >
            검증표 열기
          </button>
          <span className="text-xs font-semibold text-slate-500">
            표시 {rows.length.toLocaleString("ko-KR")}건
          </span>
        </div>
      </div>

      {mappingListOpen && (
        <div className="mb-3 rounded-xl border border-gray-300 bg-slate-50 p-3">
          <div className="mb-2 text-xs font-bold text-slate-700">
            신규 매장 추가 / 거래처 수정
          </div>
          <div className="flex flex-wrap items-center gap-1.5">
            <input
              value={form.brand}
              onChange={(e) => setForm({ ...form, brand: e.target.value })}
              placeholder="브랜드"
              className="h-8 w-[150px] rounded-md border bg-white px-2 py-1 text-xs"
            />
            <input
              value={form.code}
              onChange={(e) => setForm({ ...form, code: e.target.value })}
              placeholder="거래처코드"
              className="h-8 w-[140px] rounded-md border bg-white px-2 py-1 text-xs"
            />
            <input
              value={form.name}
              onChange={(e) => setForm({ ...form, name: e.target.value })}
              placeholder="거래처명"
              className="h-8 w-[220px] rounded-md border bg-white px-2 py-1 text-xs"
            />
            <select
              value={form.channel}
              onChange={(e) =>
                setForm({ ...form, channel: e.target.value as Channel })
              }
              className="h-8 w-[110px] rounded-md border bg-white px-2 py-1 text-xs"
            >
              <option value="">채널1</option>
              {CHANNELS.map((c) => (
                <option key={c}>{c}</option>
              ))}
            </select>
            <select
              value={form.storeType}
              onChange={(e) =>
                setForm({ ...form, storeType: e.target.value as StoreType })
              }
              className="h-8 w-[105px] rounded-md border bg-white px-2 py-1 text-xs"
            >
              <option>매장</option>
              <option>비매장</option>
            </select>
            <select
              value={form.manager}
              onChange={(e) =>
                setForm({ ...form, manager: e.target.value as Manager })
              }
              className="h-8 w-[100px] rounded-md border bg-white px-2 py-1 text-xs"
            >
              <option value="">담당자</option>
              {MANAGERS.map((m) => (
                <option key={m}>{m}</option>
              ))}
            </select>
            <button
              onClick={save}
              className="h-8 w-[70px] rounded-md bg-blue-600 px-2 py-1 text-xs font-semibold text-white"
            >
              저장
            </button>
            <button
              type="button"
              onClick={() => setForm(empty)}
              className="h-8 rounded-md border border-slate-300 bg-white px-3 py-1 text-xs font-semibold text-slate-700"
            >
              초기화
            </button>
            <span className="text-[11px] font-medium text-slate-500">
              신규 추가 시 상태는 자동으로 활성 처리됩니다. 기존 거래처 수정 시
              상태는 유지됩니다.
            </span>
          </div>
        </div>
      )}

      {mappingModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/55 p-4">
          <div className="flex max-h-[92vh] w-full max-w-[96vw] flex-col rounded-2xl bg-white shadow-2xl">
            <div className="flex items-center justify-between border-b border-gray-300 p-4">
              <div>
                <h3 className="text-lg font-bold text-slate-900">
                  전년동월 거래처 매핑 검증
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setMappingModalOpen(false)}
                className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
              >
                닫기
              </button>
            </div>
            <div className="min-h-0 flex-1 overflow-auto bg-white px-4 pb-10 pt-0 scroll-pb-10">
              <div className="rounded-xl border border-gray-300 bg-slate-50 p-3">
                <div className="mb-2 flex flex-col gap-1 lg:flex-row lg:items-center lg:justify-between">
                  <div>
                    <h3 className="text-sm font-bold text-slate-900">
                      전년동월 거래처 매핑 검증
                    </h3>
                  </div>
                  <div className="flex flex-wrap gap-2 text-xs font-semibold text-slate-600">
                    <span>자동 {mappingSummary["자동 매핑"] || 0}건</span>
                    <span>
                      수동필요 {mappingSummary["수동 매핑 필요"] || 0}건
                    </span>
                    <span>
                      수동완료 {mappingSummary["수동 매핑 완료"] || 0}건
                    </span>
                  </div>
                </div>
                <div className="max-h-[72vh] overflow-auto">
                  <table className="w-full min-w-[960px] border-separate border-spacing-0 border border-gray-300 bg-white text-xs">
                    <thead>
                      <tr className="bg-slate-100">
                        <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-1.5 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                          구분
                        </th>
                        <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-1.5 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                          업로드구분
                        </th>
                        <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-1.5 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                          업로드코드
                        </th>
                        <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-1.5 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                          업로드거래처명
                        </th>
                        <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-1.5 text-right font-bold shadow-[0_2px_0_0_#e2e8f0]">
                          업로드매출금액
                        </th>
                        <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-1.5 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                          당월코드
                        </th>
                        <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-1.5 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                          당월거래처명
                        </th>
                        <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-1.5 text-left font-bold shadow-[0_2px_0_0_#e2e8f0]">
                          매핑방식
                        </th>
                        <th className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-1.5 text-right font-bold shadow-[0_2px_0_0_#e2e8f0]">
                          관리
                        </th>
                      </tr>
                    </thead>
                    <tbody>
                      {mappingCheckRows.length === 0 ? (
                        <tr>
                          <td
                            colSpan={9}
                            className="border p-5 text-center text-slate-500"
                          >
                            검증할 전년동월 매출 데이터가 없습니다.
                          </td>
                        </tr>
                      ) : (
                        mappingCheckRows.map((r) => (
                          <tr
                            key={`${r.period}|${r.code}|${r.name}`}
                            className="hover:bg-slate-50"
                          >
                            <td className="border px-2 py-1.5 font-semibold">
                              {r.category}
                            </td>
                            <td className="border px-2 py-1.5">전년동월</td>
                            <td className="border px-2 py-1.5">{r.code}</td>
                            <td className="border px-2 py-1.5 font-semibold">
                              {r.name}
                            </td>
                            <td className="border px-2 py-1.5 text-right font-semibold">
                              {won(r.amount)}
                            </td>
                            <td className="border px-2 py-1.5">
                              {r.targetCode || "-"}
                            </td>
                            <td className="border px-2 py-1.5">
                              {r.targetName || "-"}
                            </td>
                            <td className="border px-2 py-1.5">{r.reason}</td>
                            <td className="sticky top-0 z-[80] border border-slate-300 bg-white px-2 py-1.5 text-right font-bold shadow-[0_2px_0_0_#e2e8f0]">
                              {r.category === "수동 매핑 완료" ? (
                                <button
                                  type="button"
                                  onClick={() => deleteManualMapping(r)}
                                  className="rounded-md border border-red-200 bg-red-50 px-2 py-0.5 text-[11px] font-bold text-red-600 hover:bg-red-100"
                                >
                                  해제
                                </button>
                              ) : r.category === "수동 매핑 필요" ? (
                                <button
                                  type="button"
                                  onClick={() => saveManualMapping(r)}
                                  className="rounded-md bg-blue-600 px-2 py-0.5 text-[11px] font-bold text-white hover:bg-blue-700"
                                >
                                  수동매핑
                                </button>
                              ) : (
                                <span className="text-slate-400">자동</span>
                              )}
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {mappingListOpen && (
        <div className="max-h-[60vh] overflow-auto">
          <table className="w-auto table-fixed border text-xs">
            <colgroup>
              <col className="w-[130px]" />
              <col className="w-[200px]" />
              <col className="w-[92px]" />
              <col className="w-[86px]" />
              <col className="w-[86px]" />
              <col className="w-[120px]" />
              <col className="w-[78px]" />
              <col className="w-[56px]" />
            </colgroup>
            <thead>
              <tr className="bg-slate-100">
                <th className="border border-gray-300 bg-slate-100 px-2 py-1.5 text-left text-xs font-bold">
                  거래처코드
                </th>
                <th className="border border-gray-300 bg-slate-100 px-2 py-1.5 text-left text-xs font-bold">
                  거래처명
                </th>
                <th className="border border-gray-300 bg-slate-100 px-2 py-1.5 text-left text-xs font-bold">
                  채널
                </th>
                <th className="border border-gray-300 bg-slate-100 px-2 py-1.5 text-left text-xs font-bold">
                  담당자
                </th>
                <th className="border border-gray-300 bg-slate-100 px-2 py-1.5 text-left text-xs font-bold">
                  매장구분
                </th>
                <th className="border border-gray-300 bg-slate-100 px-2 py-1.5 text-left text-xs font-bold">
                  브랜드
                </th>
                <th className="border border-gray-300 bg-slate-100 px-2 py-1.5 text-left text-xs font-bold">
                  상태
                </th>
                <th className="border border-gray-300 bg-slate-100 px-2 py-1.5 text-right text-xs font-bold">
                  관리
                </th>
              </tr>
            </thead>
            <tbody>
              {rows.map((s) => (
                <tr
                  key={s.code}
                  onClick={() => setForm(s)}
                  className="cursor-pointer hover:bg-blue-50"
                >
                  <td
                    className="truncate border border-gray-300 bg-white px-2 py-1.5 text-left align-middle"
                    title={s.code}
                  >
                    {s.code}
                  </td>
                  <td
                    className="truncate border border-gray-300 bg-white px-2 py-1.5 text-left align-middle font-semibold"
                    title={s.name}
                  >
                    {s.name}
                  </td>
                  <td className="border border-gray-300 bg-white px-2 py-1.5 text-left align-middle">
                    {s.channel}
                  </td>
                  <td className="border border-gray-300 bg-white px-2 py-1.5 text-left align-middle">
                    {s.manager || "-"}
                  </td>
                  <td className="border border-gray-300 bg-white px-2 py-1.5 text-left align-middle">
                    {s.storeType}
                  </td>
                  <td
                    className="truncate border border-gray-300 bg-white px-2 py-1.5 text-left align-middle"
                    title={s.brand}
                  >
                    {s.brand}
                  </td>
                  <td className="border border-gray-300 bg-white px-2 py-1.5 text-left align-middle">
                    <button
                      type="button"
                      onClick={(e) => toggleStatus(s, e)}
                      className={`rounded-full px-2 py-0.5 text-[11px] font-semibold ${s.status === "거래중" ? "bg-emerald-50 text-emerald-700 ring-1 ring-emerald-200" : "bg-slate-100 text-slate-500 ring-1 ring-slate-200"}`}
                      title={
                        s.status === "거래중"
                          ? "클릭하면 비활성 처리됩니다."
                          : "클릭하면 다시 활성화됩니다."
                      }
                    >
                      {s.status === "거래중" ? "활성" : "비활성"}
                    </button>
                  </td>
                  <td className="border border-gray-300 bg-white px-2 py-1.5 text-right align-middle">
                    <button
                      type="button"
                      onClick={(e) => deleteStore(s, e)}
                      className="rounded-md border border-red-200 bg-red-50 px-2 py-0.5 text-[11px] font-bold text-red-600 hover:bg-red-100"
                      title="거래처 삭제"
                    >
                      X
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

function TargetByTypePage({
  records,
  setRecords,
  month,
}: {
  records: TargetRecord[];
  setRecords: (v: TargetRecord[]) => void;
  month: string;
}) {
  const [targetMonth, setTargetMonth] = useState(month);

  const getAmount = (storeType: StoreType) =>
    records
      .filter(
        (r) =>
          r.month === targetMonth &&
          (r.storeType === storeType ||
            (!r.storeType && storeType === "비매장")),
      )
      .reduce((a, b) => a + b.amount, 0);

  const storeAmount = getAmount("매장");
  const nonStoreAmount = getAmount("비매장");

  function updateAmount(storeType: StoreType, amount: number) {
    const next = { storeType, month: targetMonth, amount };
    setRecords([
      ...records.filter(
        (r) =>
          !(
            r.month === targetMonth &&
            (r.storeType === storeType ||
              (!r.storeType && storeType === "비매장"))
          ),
      ),
      next,
    ]);
  }

  async function upload(file: File | null) {
    if (!file) return;
    const fileRows = await readFileRows(file);
    const parsed = fileRows
      .map((r) => {
        const rawType = norm(
          r["매장구분"] ?? r["구분"] ?? r["타입"] ?? r["storeType"],
        );
        const storeType: StoreType =
          rawType.includes("매장") && !rawType.includes("비매장")
            ? "매장"
            : "비매장";
        return {
          storeType,
          month: monthText(r["기준월"] ?? r["월"] ?? r["년월"] ?? targetMonth),
          amount: num(
            r["Target"] ??
              r["TARGET"] ??
              r["금액"] ??
              r["목표"] ??
              r["목표매출"],
          ),
        };
      })
      .filter((r) => r.month && r.amount > 0);

    setRecords([
      ...records.filter(
        (r) =>
          !parsed.some(
            (p) => p.month === r.month && p.storeType === r.storeType,
          ),
      ),
      ...parsed,
    ]);
    alert(`Target ${parsed.length}건을 반영했습니다.`);
  }

  const excelRows = [
    { 기준월: targetMonth, 구분: "매장", Target: storeAmount },
    { 기준월: targetMonth, 구분: "비매장", Target: nonStoreAmount },
    {
      기준월: targetMonth,
      구분: "총 Target",
      Target: storeAmount + nonStoreAmount,
    },
  ];

  return (
    <div className="rounded-xl border border-gray-300/70 bg-white/80 p-4 shadow-sm backdrop-blur">
      <div className="mb-3 flex flex-col gap-2 lg:flex-row lg:items-center lg:justify-between">
        <div>
          <h2 className="text-lg font-bold">Target 관리</h2>
        </div>
        <div className="flex flex-wrap gap-2">
          <button
            onClick={() => exportExcel(excelRows, `Target관리_${targetMonth}`)}
            className="rounded-xl bg-emerald-600 px-4 py-2 text-sm font-semibold text-white shadow-sm hover:bg-emerald-700"
          >
            엑셀 다운로드
          </button>
          <label className="cursor-pointer rounded-lg bg-green-600 px-3 py-1.5 text-xs font-semibold text-white">
            엑셀 업로드
            <input
              type="file"
              accept=".xlsx,.xls,.csv"
              className="hidden"
              onChange={(e) => upload(e.target.files?.[0] || null)}
            />
          </label>
        </div>
      </div>

      <div className="mb-4 flex flex-wrap gap-2">
        <input
          type="month"
          value={targetMonth}
          onChange={(e) => setTargetMonth(e.target.value)}
          className="rounded-xl border px-3 py-2"
        />
      </div>

      <div className="grid grid-cols-1 gap-4 lg:grid-cols-4">
        <div className="rounded-2xl border border-blue-100 bg-blue-50/70 p-4">
          <p className="text-sm font-semibold text-slate-600">매장 Target</p>
          <input
            value={storeAmount ? won(storeAmount) : ""}
            onChange={(e) => updateAmount("매장", num(e.target.value))}
            className="mt-3 w-full rounded-xl border border-slate-300 bg-white px-3 py-3 text-right text-xl font-bold text-slate-900 outline-none focus:border-blue-500 focus:ring-2 focus:ring-blue-100"
            placeholder="0"
          />
        </div>
        <div className="rounded-2xl border border-amber-100 bg-amber-50/70 p-4">
          <p className="text-sm font-semibold text-slate-600">비매장 Target</p>
          <input
            value={nonStoreAmount ? won(nonStoreAmount) : ""}
            onChange={(e) => updateAmount("비매장", num(e.target.value))}
            className="mt-3 w-full rounded-xl border border-slate-300 bg-white px-3 py-3 text-right text-xl font-bold text-slate-900 outline-none focus:border-blue-500 focus:ring-2 focus:ring-blue-100"
            placeholder="0"
          />
        </div>
        <div className="rounded-2xl border border-gray-300 bg-slate-50 p-4">
          <p className="text-sm font-semibold text-slate-600">총 Target</p>
          <p className="mt-3 break-all text-right text-2xl font-bold text-slate-900">
            {won(storeAmount + nonStoreAmount)}
          </p>
        </div>
      </div>
    </div>
  );
}

function TargetOrEstPage({
  title,
  records,
  setRecords,
  stores,
  month,
}: {
  title: string;
  records: TargetRecord[] | EstRecord[];
  setRecords: (v: any[]) => void;
  stores: Store[];
  month: string;
}) {
  const [targetMonth, setTargetMonth] = useState(month);
  const [search, setSearch] = useState("");
  const [searchDraft, setSearchDraft] = useState("");
  const isEstPage = title.includes("EST");
  const stMap = storeMap(stores);

  const rows = stores
    .filter((s) => s.status === "거래중")
    .filter((s) =>
      `${s.code} ${s.name} ${s.manager} ${s.channel}`
        .toLowerCase()
        .includes(search.toLowerCase()),
    )
    .map((s) => {
      const existing = records.find(
        (r) => r.storeCode === s.code && r.month === targetMonth,
      );
      return { store: s, amount: existing?.amount || 0 };
    });

  const estSummary = records
    .filter((r) => r.month === targetMonth)
    .reduce(
      (acc, r) => {
        const type =
          stMap.get(r.storeCode || "")?.storeType === "매장"
            ? "매장"
            : "비매장";
        if (type === "매장") acc.store += r.amount || 0;
        else acc.nonStore += r.amount || 0;
        return acc;
      },
      { store: 0, nonStore: 0 },
    );

  function resetEst() {
    if (!confirm(`${targetMonth} EST 데이터를 초기화할까요?`)) return;
    setRecords(records.filter((r) => r.month !== targetMonth));
    alert(`${targetMonth} EST 데이터가 초기화되었습니다.`);
  }

  function updateAmount(store: Store, amount: number) {
    const next = {
      storeCode: store.code,
      storeName: store.name,
      month: targetMonth,
      amount,
    };
    setRecords([
      ...records.filter(
        (r) => !(r.storeCode === store.code && r.month === targetMonth),
      ),
      next,
    ]);
  }

  async function upload(file: File | null) {
    if (!file) return;
    const fileRows = await readFileRows(file);
    const parsed = fileRows
      .map((r) => ({
        storeCode: norm(r["거래처코드"] ?? r["매장코드"]),
        storeName: norm(r["거래처명"] ?? r["매장명"]),
        month: monthText(r["기준월"] ?? r["월"] ?? r["년월"] ?? targetMonth),
        amount: num(
          r["당월 EST"] ??
            r["EST"] ??
            r["금액"] ??
            r["Target"] ??
            r["TARGET"] ??
            r["목표"] ??
            r["목표매출"],
        ),
      }))
      .filter((r) => r.storeCode && r.month && r.amount > 0);

    setRecords([
      ...records.filter(
        (r) =>
          !parsed.some(
            (p) => p.storeCode === r.storeCode && p.month === r.month,
          ),
      ),
      ...parsed,
    ]);
    alert(`${title} ${parsed.length}건을 반영했습니다.`);
  }

  return (
    <div className="rounded-xl border border-gray-300/70 bg-white/80 p-4 shadow-sm backdrop-blur">
      <div className="mb-3 flex flex-col gap-2 lg:flex-row lg:items-center lg:justify-between">
        <div>
          <h2 className="text-lg font-bold">{title}</h2>
        </div>
        <div className="flex flex-wrap gap-2">
          <label className="cursor-pointer rounded-lg bg-green-600 px-3 py-1.5 text-xs font-semibold text-white">
            엑셀 업로드
            <input
              type="file"
              accept=".xlsx,.xls,.csv"
              className="hidden"
              onChange={(e) => upload(e.target.files?.[0] || null)}
            />
          </label>
          {isEstPage && (
            <button
              type="button"
              onClick={resetEst}
              className="rounded-lg border border-red-200 bg-red-50 px-3 py-1.5 text-xs font-semibold text-red-600 hover:bg-red-100"
            >
              EST 리셋
            </button>
          )}
        </div>
      </div>

      {isEstPage && (
        <div className="mb-4 grid grid-cols-1 gap-3 lg:grid-cols-3">
          <div className="rounded-2xl border border-orange-200 bg-orange-50 p-4 shadow-sm">
            <p className="text-sm font-semibold text-slate-600">매장 EST</p>
            <p className="mt-2 break-all text-right text-2xl font-bold text-slate-900">
              {won(estSummary.store)}
            </p>
          </div>
          <div className="rounded-2xl border border-orange-200 bg-orange-50 p-4 shadow-sm">
            <p className="text-sm font-semibold text-slate-600">비매장 EST</p>
            <p className="mt-2 break-all text-right text-2xl font-bold text-slate-900">
              {won(estSummary.nonStore)}
            </p>
          </div>
          <div className="rounded-2xl border border-orange-300 bg-orange-100 p-4 shadow-sm">
            <p className="text-sm font-semibold text-slate-600">총 EST</p>
            <p className="mt-2 break-all text-right text-2xl font-bold text-slate-900">
              {won(estSummary.store + estSummary.nonStore)}
            </p>
          </div>
        </div>
      )}

      <div className="mb-4 flex flex-wrap gap-2">
        <input
          type="month"
          value={targetMonth}
          onChange={(e) => setTargetMonth(e.target.value)}
          className="rounded-xl border px-3 py-2"
        />
        <input
          value={searchDraft}
          onChange={(e) => {
            const value = e.target.value;
            setSearchDraft(value);
            if (!value.trim()) setSearch("");
          }}
          onKeyDown={(e) => {
            if (e.key === "Enter") setSearch(searchDraft.trim());
          }}
          placeholder="거래처/담당자/채널 검색"
          className="w-[280px] rounded-xl border px-3 py-2"
        />
      </div>

      <div className="max-h-[62vh] overflow-auto">
        <table className="w-full min-w-[820px] border text-sm">
          <thead>
            <tr className="bg-slate-100">
              <Th>거래처코드</Th>
              <Th>거래처명</Th>
              <Th>채널</Th>
              <Th>담당자</Th>
              <Th right>금액</Th>
            </tr>
          </thead>
          <tbody>
            {rows.map(({ store, amount }) => (
              <tr key={store.code}>
                <Td>{store.code}</Td>
                <Td bold>{store.name}</Td>
                <Td>{store.channel}</Td>
                <Td>{store.manager || "-"}</Td>
                <Td right>
                  <input
                    value={amount ? won(amount) : ""}
                    onChange={(e) => updateAmount(store, num(e.target.value))}
                    className="w-[160px] rounded border px-2 py-1 text-right"
                    placeholder="0"
                  />
                </Td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function buildAutoClosedStoresFromPrevYear(
  parsed: SalesRecord[],
  stores: Store[],
) {
  const existingByCode = new Map(stores.map((s) => [norm(s.code), s]));
  const currentActiveByName = new Set(
    stores
      .filter((s) => s.status === "거래중")
      .map((s) => normalizeStoreNameKey(s.name))
      .filter(Boolean),
  );
  const map = new Map<string, Store>();

  parsed.forEach((r) => {
    const codeKey = norm(r.storeCode);
    const nameKey = normalizeStoreNameKey(r.storeName);
    if (
      !codeKey ||
      existingByCode.has(codeKey) ||
      (nameKey && currentActiveByName.has(nameKey))
    )
      return;

    map.set(codeKey, {
      code: r.storeCode,
      name: r.storeName || r.storeCode,
      channel: r.channel || "미지정",
      manager: (r.manager || "") as Manager,
      storeType: r.storeType || "비매장",
      brand: displayBrand(r.brand),
      status: "거래종료",
    });
  });

  return Array.from(map.values());
}

function UploadPage({
  stores,
  setStores,
  sales,
  setSales,
  salesActions,
  month,
  date,
  timeConfigs,
  setTimeConfigs,
  itemMasters,
  setItemMasters,
  ests,
  setEsts,
  saveEstsSafely,
  codeMappings,
  managerAliases,
  setManagerAliases,
  managerConfigs,
  setManagerConfigs,
}: {
  stores: Store[];
  setStores: (v: Store[]) => void;
  sales: SalesRecord[];
  setSales: React.Dispatch<React.SetStateAction<SalesRecord[]>>;
  salesActions: SalesStorageActions;
  month: string;
  date: string;
  timeConfigs: TimeConfig[];
  setTimeConfigs: (v: TimeConfig[]) => void;
  itemMasters: ItemMasterRecord[];
  setItemMasters: (v: ItemMasterRecord[]) => void;
  ests: EstRecord[];
  setEsts: (v: EstRecord[]) => void;
  saveEstsSafely: (base: EstRecord[], desired: EstRecord[]) => Promise<EstRecord[]>;
  codeMappings: StoreCodeMapping[];
  managerAliases: ManagerAlias[];
  setManagerAliases: React.Dispatch<React.SetStateAction<ManagerAlias[]>>;
  managerConfigs: ManagerConfig[];
  setManagerConfigs: React.Dispatch<React.SetStateAction<ManagerConfig[]>>;
}) {
  const [deleteDate, setDeleteDate] = useState(today());

  async function uploadSales(file: File | null) {
    if (!file) return;
    const rows = await readFileRows(file);
    const nextAliases = [...managerAliases];
    const newlyCreatedAliases: ManagerAlias[] = [];
    const resolveUploadedManager = (rawValue: unknown) => {
      const raw = norm(rawValue).replace(/\s+/g, "");
      if (!raw) return "";
      const existing = nextAliases.find((item) => norm(item.koreanName).replace(/\s+/g, "") === raw);
      if (existing) return normalizeManagerCode(existing.initial);
      if (/^[A-Za-z][A-Za-z0-9_-]*$/.test(raw)) return normalizeManagerCode(raw);
      const initial = normalizeManagerCode(uniqueManagerInitial(autoManagerInitial(raw), nextAliases));
      const alias = { koreanName: raw, initial };
      nextAliases.push(alias);
      newlyCreatedAliases.push(alias);
      return initial;
    };
    const parsed = rows
      .map((r, index) => {
        const saleDate = dateText(
          r["일자 No."] ??
            r["일자"] ??
            r["매출일"] ??
            r["판매일"] ??
            r["기준일"],
        );
        const storeCode = norm(
          r["거래처 코드"] ?? r["거래처코드"] ?? r["매장코드"],
        );
        const storeName = norm(r["거래처명"] ?? r["매장명"]);
        const uploadedManager = resolveUploadedManager(r["담당자"] ?? r["판매담당자"] ?? r["영업담당자"]);
        // ECOUNT 일별이익현황: 매장/비매장의 원본 기준은 채널2입니다.
        // 과거월 재업로드에도 동일하게 적용하며, 월초관리 기준값으로 덮어쓰지 않습니다.
        const uploadedTypeCandidates = [
          r["채널2"], r["매장/비매장"], r["매장구분"], r["채널 2"],
          r["storeType"], r["채널"], r["구분"],
        ];
        const uploadedStoreType: StoreType | undefined = uploadedTypeCandidates
          .map((value) => norm(value).replace(/\s+/g, ""))
          .find((value) => value === "매장" || value === "비매장");
        const itemCode = norm(r["품목 코드"] ?? r["품목코드"] ?? r["상품코드"]);
        const itemName = norm(r["품목명[규격]"] ?? r["품목명"] ?? r["상품명"]);
        const quantity = num(r["판매 수량"] ?? r["수량"]);
        const saleUnitPrice = num(
          r["판매 단가"] ?? r["판매단가"] ?? r["판매가"],
        );
        const costUnitPrice = num(
          r["원가 단가"] ?? r["원가단가"] ?? r["매입 단가"] ?? r["매입단가"],
        );
        const rawSalesAmount =
          r["판매 금액"] ??
          r["판매금액"] ??
          r["매출금액"] ??
          r["당월 매출"] ??
          r["매출"];
        const rawCostAmount = r["원가 금액"] ?? r["원가금액"] ?? r["원가"];
        const rawProfitAmount =
          r["이익 금액"] ??
          r["이익금액"] ??
          r["매출 이익"] ??
          r["매출이익"] ??
          r["매출총이익"] ??
          r["마진액"];
        const hasSalesAmount = norm(rawSalesAmount) !== "";
        const hasCostAmount = norm(rawCostAmount) !== "";
        const hasProfitAmount = norm(rawProfitAmount) !== "";
        const salesAmount = num(rawSalesAmount);
        const costAmount = num(rawCostAmount);
        const uploadedProfitAmount = num(rawProfitAmount);
        const profitAmount = hasProfitAmount
          ? uploadedProfitAmount
          : hasSalesAmount || hasCostAmount
            ? salesAmount - costAmount
            : 0;
        const uploadedProfitRate = profitRateValue(
          r["이익율"] ??
            r["이익률"] ??
            r["매출 이익율"] ??
            r["매출 이익률"] ??
            r["매출이익율"] ??
            r["매출이익률"] ??
            r["마진율"],
        );
        const remark = norm(r["적요"] ?? r["비고"] ?? r["메모"]);
        const mapping = storeMap(stores).get(storeCode);

        const saleMonth = saleDate.slice(0, 7);
        return makeSale(
          "current",
          saleMonth,
          saleDate,
          storeCode,
          storeName,
          itemCode || `ITEM-${index}`,
          itemName,
          quantity,
          saleUnitPrice,
          salesAmount,
          costUnitPrice,
          costAmount,
          profitAmount,
          stores,
          uploadedProfitRate,
          index + 2,
          remark,
          uploadedManager,
          uploadedStoreType,
        );
      })
      .filter(
        (r) =>
          r.saleDate &&
          r.storeCode &&
          (r.salesAmount !== 0 ||
            r.costAmount !== 0 ||
            r.profitAmount !== 0 ||
            r.quantity !== 0),
      );

    // 매장/비매장이 없는 일별이익현황은 정확한 채널별 집계가 불가능합니다.
    // 업로드 중단으로 기존 당월/전월/전년동월 및 거래처 기준정보를 보호합니다.
    const unclassifiedRows = parsed.filter((row) => row.storeType !== "매장" && row.storeType !== "비매장");
    if (unclassifiedRows.length) {
      const examples = unclassifiedRows.slice(0, 5)
        .map((row) => `${row.saleDate} / ${row.storeName || row.storeCode}`)
        .join("\n");
      alert(`업로드 중단: 일별이익현황의 매장/비매장(채널2) 값이 없는 행 ${unclassifiedRows.length.toLocaleString("ko-KR")}건이 있습니다.\n\n${examples}\n\n원본 파일의 채널2 열을 확인해 주세요. 기존 데이터는 변경하지 않았습니다.`);
      return;
    }


    if (new Set(parsed.map((row) => row.id)).size !== parsed.length) {
      alert(
        "엑셀 행별 고유번호를 만들지 못해 업로드를 중단했습니다. 기존 데이터는 변경하지 않았습니다.",
      );
      return;
    }

    // 일별이익현황에 있는 거래처 기본값을 거래처 코드별 최신 기준으로 반영합니다.
    // 같은 파일 안에서 동일 거래처가 여러 행이면 마지막으로 읽힌 값을 사용합니다.
    // 브랜드와 거래상태는 일별이익현황에 없는 관리 항목이므로 기존 값을 유지합니다.
    const parsedStoreInfo = new Map<string, {
      manager: Manager;
      channel: Channel;
      storeType: StoreType;
      name: string;
      allowMasterDetails: boolean;
    }>();
    const uploadToday = todayInSeoul();
    parsed.forEach((row) => {
      if (!row.storeCode) return;
      const previous = parsedStoreInfo.get(row.storeCode);
      const allowMasterDetails = row.saleDate >= uploadToday;
      parsedStoreInfo.set(row.storeCode, {
        manager: normalizeManagerCode(row.manager || previous?.manager),
        channel: row.channel || row.storeType || previous?.channel || "",
        storeType: row.storeType || previous?.storeType || "",
        // 과거 파일은 담당자/채널 보강 전용이므로 거래처명 같은 기준정보는 바꾸지 않습니다.
        name: allowMasterDetails ? row.storeName : previous?.name || "",
        allowMasterDetails: allowMasterDetails || Boolean(previous?.allowMasterDetails),
      });
    });
    const storeByCode = new Map(stores.map((store) => [store.code, store]));
    parsedStoreInfo.forEach((info, code) => {
      const existing = storeByCode.get(code);
      const nextChannel = info.channel === "매장" || info.channel === "비매장"
        ? info.channel
        : info.storeType || existing?.channel || "비매장";
      const nextStoreType = normalizeStoreType(info.storeType, nextChannel);
      if (existing) {
        storeByCode.set(code, {
          ...existing,
          // 과거 파일은 담당자/채널만 보강합니다. 오늘~미래 파일일 때만 거래처명도 최신값으로 반영합니다.
          name: info.allowMasterDetails ? info.name || existing.name : existing.name,
          // 담당자 마스터는 월초관리 값이 우선입니다. 업로드 파일은 기존 담당자를 덮어쓰지 않습니다.
          manager: normalizeManagerCode(existing.manager),
          channel: nextChannel,
          storeType: nextStoreType,
          // brand/status는 기존 관리자 설정을 그대로 보존합니다.
        });
      } else if (info.allowMasterDetails) {
        // 과거 재업로드만으로는 새로운 거래처 기준정보를 생성하지 않습니다.
        storeByCode.set(code, {
          code,
          name: info.name || code,
          channel: nextChannel,
          // New store ownership must be confirmed in Reference Info; do not silently
          // assign an uploaded salesperson or mark the store as configured.
          manager: "",
          storeType: nextStoreType,
          brand: info.name || code,
          status: "거래중",
        });
      }
    });

    if (parsed.length === 0) {
      alert(
        "업로드 파일에서 반영할 매출/원가/이익 행을 찾지 못했습니다. 기존 데이터는 삭제하지 않았습니다.",
      );
      return;
    }

    try {
      const rowsByMonth = new Map<string, SalesRecord[]>();
      parsed.forEach((row) => {
        const saleMonth = row.saleDate.slice(0, 7);
        rowsByMonth.set(saleMonth, [...(rowsByMonth.get(saleMonth) || []), row]);
      });
      const seoulToday = todayInSeoul();
      const uploadWarnings: string[] = [];
      for (const [saleMonth, monthRows] of Array.from(rowsByMonth.entries()).sort()) {
        const pastRows = monthRows.filter((row) => row.saleDate < seoulToday);
        const todayOrFutureRows = monthRows.filter((row) => row.saleDate >= seoulToday);

        if (pastRows.length) {
          const uploadedDates = Array.from(new Set(pastRows.map((row) => row.saleDate))).sort();
          // 과거 날짜도 새로 업로드한 일별이익현황을 원본으로 사용합니다.
          // 해당 날짜의 기존 행을 먼저 제거한 뒤 새 파일의 금액/수량/단가/이익/담당자/채널을 모두 다시 저장하므로
          // 중복 누적 없이 과거 매출 정정값까지 그대로 반영됩니다.
          const result = await salesActions.replaceUpload({
            period: "current",
            refMonth: saleMonth,
            fileName: `${file.name} (과거 매출 전체값 업데이트)`,
            uploadedDates,
            rows: pastRows,
          });
          if (result.mode === "legacy") {
            throw new Error("기존 저장 방식으로 전환되어 저장 결과를 검증할 수 없습니다.");
          }
          uploadWarnings.push(...(result.warnings || []));
        }

        if (todayOrFutureRows.length) {
          const uploadedDates = Array.from(new Set(todayOrFutureRows.map((row) => row.saleDate))).sort();
          const result = await salesActions.replaceUpload({
            period: "current",
            refMonth: saleMonth,
            fileName: file.name,
            uploadedDates,
            rows: todayOrFutureRows,
          });
          if (result.mode === "legacy") {
            throw new Error("기존 저장 방식으로 전환되어 저장 결과를 검증할 수 없습니다.");
          }
          uploadWarnings.push(...(result.warnings || []));
        }
      }

      // Read the server again after a verified upload. Stale browser-side totals
      // must not be treated as proof that data has reached D1.
      await salesActions.refresh();
      if (uploadWarnings.length) {
        alert(`매출 저장은 확인됐지만 캐시 갱신에 주의가 필요합니다.\n\n${Array.from(new Set(uploadWarnings)).join("\n")}`);
      }

      // 매출 저장 응답이 성공한 뒤에만 거래처·담당자 기준정보를 반영합니다.
      // 실패 전 기준정보만 먼저 바뀌는 불일치를 방지합니다.
      if (parsedStoreInfo.size) setStores(Array.from(storeByCode.values()));
      if (newlyCreatedAliases.length > 0) {
        setManagerAliases(nextAliases);
        const existingConfigNames = new Set(managerConfigs.map((item) => item.name.trim().toUpperCase()));
        const additions = newlyCreatedAliases
          .map((item) => item.initial.trim().toUpperCase())
          .filter((initial, index, list) => initial && list.indexOf(initial) === index && !existingConfigNames.has(initial))
          .map((initial, index) => ({ name: initial, active: true, order: managerConfigs.length + index + 1, canTarget: false }));
        if (additions.length) setManagerConfigs((prev) => [...prev, ...additions]);
      }
      const itemMasterMap = new Map(itemMasters.map((item) => [item.itemCode, item]));
      let addedItemCount = 0;
      // 품목 마스터 자동 추가 정책은 기존과 동일하게 오늘 이후 업로드분만 적용합니다.
      parsed.filter((row) => row.saleDate >= seoulToday).forEach((row) => {
        if (!row.itemCode || itemMasterMap.has(row.itemCode)) return;
        itemMasterMap.set(row.itemCode, {
          itemCode: row.itemCode,
          itemName: row.itemName || row.itemCode,
          category: "미지정",
          supplier: "미지정",
          source: "sales",
          firstSeenMonth: row.saleDate.slice(0, 7),
          active: true,
          memo: "통합 매출 로우 파일에서 자동 추가",
        });
        addedItemCount += 1;
      });
      if (addedItemCount > 0) setItemMasters(Array.from(itemMasterMap.values()));
    } catch (error) {
      console.error("매출 업로드 저장 실패", error);
      alert(`매출 저장 중 오류가 발생했습니다.\n${error instanceof Error ? error.message : String(error)}\n\n여러 날짜를 업로드했다면 일부 날짜는 먼저 저장되었을 수 있습니다. 재업로드 전 해당 날짜의 매출현황을 확인해주세요.`);
      return;
    }

    const dailySummary = Array.from(
      parsed.reduce((map, row) => {
        const current = map.get(row.saleDate) || { count: 0, salesAmount: 0 };
        current.count += 1;
        current.salesAmount += Number(row.salesAmount || 0);
        map.set(row.saleDate, current);
        return map;
      }, new Map<string, { count: number; salesAmount: number }>()),
    )
      .sort(([a], [b]) => a.localeCompare(b))
      .map(
        ([saleDate, summary]) =>
          `${saleDate}\n공급가액: ${Math.round(summary.salesAmount).toLocaleString("ko-KR")}원\n건수: ${summary.count.toLocaleString("ko-KR")}건`,
      )
      .join("\n\n");

    alert(`업데이트 완료\n\n${dailySummary}`);
  }

  async function uploadInitialEst(file: File | null) {
    if (!file) return;
    const fileRows = await readFileRows(file);

    // 월초관리 → 거래처 리스트 → 총 거래처 리스트를 저장하면 stores에 반영됩니다.
    // EST 업로드는 이 최종 거래처 목록을 기준으로 거래처코드만 매칭합니다.
    const storeByCode = new Map(
      stores.map((store) => [norm(store.code).toUpperCase(), store]),
    );

    const mappingByOldCode = new Map<string, StoreCodeMapping[]>();
    codeMappings.forEach((mapping) => {
      const oldCode = norm(mapping.oldCode).toUpperCase();
      if (!oldCode) return;
      mappingByOldCode.set(oldCode, [
        ...(mappingByOldCode.get(oldCode) || []),
        mapping,
      ]);
    });

    const matchedByKey = new Map<string, EstRecord>();
    const unmatched: string[] = [];

    fileRows.forEach((row, index) => {
      const rawStoreCode = norm(
        row["거래처코드"] ??
          row["거래처 코드"] ??
          row["매장코드"] ??
          row["매장 코드"],
      );
      const uploadedStoreName = norm(row["거래처명"] ?? row["매장명"]);

      const estHeader = Object.keys(row).find((key) => {
        const normalizedKey = norm(key).replace(/\s+/g, " ");
        return (
          ["당월 EST", "EST", "EST 금액", "금액"].includes(normalizedKey) ||
          /^\d{1,2}월\s*EST$/i.test(normalizedKey)
        );
      });

      const amount = num(estHeader ? row[estHeader] : undefined);
      const explicitMonth = monthText(
        row["기준월"] ?? row["월"] ?? row["년월"],
      );
      const monthFromHeader = estHeader?.match(/^(\d{1,2})월\s*EST$/i)?.[1];
      const targetMonth = explicitMonth ||
        (monthFromHeader
          ? `${month.slice(0, 4)}-${String(Number(monthFromHeader)).padStart(2, "0")}`
          : month);

      if (!rawStoreCode && !uploadedStoreName && amount === 0) return;
      if (!rawStoreCode) {
        unmatched.push(`${index + 2}행: 거래처코드 없음 / ${uploadedStoreName || "거래처명 없음"}`);
        return;
      }

      const normalizedCode = rawStoreCode.toUpperCase();
      let store = storeByCode.get(normalizedCode);
      let mappedCode = rawStoreCode;

      if (!store) {
        const candidates = mappingByOldCode.get(normalizedCode) || [];
        const nameMatched = candidates.find(
          (mapping) =>
            !mapping.oldName ||
            !uploadedStoreName ||
            normalizeStoreNameKey(mapping.oldName) ===
              normalizeStoreNameKey(uploadedStoreName),
        );
        const selectedMapping = nameMatched || candidates[0];
        if (selectedMapping) {
          mappedCode = norm(selectedMapping.currentCode) || rawStoreCode;
          store = storeByCode.get(mappedCode.toUpperCase());
        }
      }

      if (!store || !targetMonth) {
        unmatched.push(
          `${index + 2}행: ${rawStoreCode}${mappedCode !== rawStoreCode ? ` → ${mappedCode}` : ""} / ${uploadedStoreName || "거래처명 없음"}`,
        );
        return;
      }

      const record: EstRecord = {
        storeCode: store.code,
        storeName: store.name,
        month: targetMonth,
        amount,
      };
      matchedByKey.set(`${record.month}__${record.storeCode}`, record);
    });

    const matched = Array.from(matchedByKey.values());
    if (!matched.length) {
      alert(
        "총 거래처 리스트 또는 거래처코드 매핑과 일치하는 EST 행을 찾지 못했습니다.\n필수 헤더: 거래처코드, 거래처명, 담당자, n월 EST",
      );
      return;
    }

    const keyOf = (row: EstRecord) => `${row.month}__${row.storeCode}`;
    const uploadKeys = new Set(matched.map(keyOf));
    const next = [
      ...ests.filter((row) => !uploadKeys.has(keyOf(row))),
      ...matched,
    ];
    try {
      await saveEstsSafely(ests, next);
    } catch (error) {
      alert(error instanceof Error ? error.message : "EST 일괄 업로드 저장 실패. 기존 금액은 보존됩니다.");
      return;
    }

    const unmatchedPreview = unmatched.slice(0, 10).join("\n");
    alert(
      `초기 EST ${matched.length.toLocaleString("ko-KR")}건을 반영했습니다.\n매핑 기준: 총 거래처 리스트의 거래처코드 + 거래처코드 매핑` +
        (unmatched.length
          ? `\n\n미반영 ${unmatched.length.toLocaleString("ko-KR")}건\n${unmatchedPreview}${unmatched.length > 10 ? "\n..." : ""}`
          : ""),
    );
  }

  async function resetSalesPeriod(period: PeriodType) {
    const periodLabel = period === "current" ? "당월" : period === "prevMonth" ? "전월" : "전년동월";
    const targetRows = sales.filter((row) => row.period === period && row.refMonth === month);
    if (!targetRows.length) {
      alert(`${periodLabel} 매출에 리셋할 데이터가 없습니다.`);
      return;
    }
    if (!window.confirm(`${month} ${periodLabel} 매출 ${targetRows.length.toLocaleString("ko-KR")}건을 모두 리셋할까요?\n이 작업은 되돌릴 수 없습니다.`)) return;
    try {
      const uploadedDates = period === "current"
        ? Array.from(new Set(targetRows.map((row) => row.saleDate).filter(Boolean)))
        : [];
      await salesActions.replaceUpload({
        period,
        refMonth: month,
        fileName: `${periodLabel} 매출 리셋`,
        uploadedDates,
        rows: [],
      });
      alert(`${month} ${periodLabel} 매출 데이터를 모두 리셋했습니다.`);
    } catch (error) {
      console.error(`${periodLabel} 매출 리셋 실패`, error);
      alert(`${periodLabel} 매출 리셋에 실패했습니다. 기존 데이터는 유지됩니다.`);
    }
  }

  async function uploadItems(file: File | null) {
    if (!file) return;
    const rows = await readFileRows(file);
    const parsed = rows
      .map((row) => ({
        // 에이비랩 품목리스트.xlsx의 "품목등록" 양식을 기준으로 읽습니다.
        itemCode: norm(row["품목코드"] ?? row["품목 코드"] ?? row["상품코드"]),
        itemName: norm(row["품목명"] ?? row["품목명[규격]"] ?? row["상품명"]),
        specification: norm(row["규격정보"] ?? row["규격"]),
        packQuantity: norm(row["입수"] ?? row["박스입수"]),
        category:
          norm(
            row["품목그룹명"] ??
              row["품목그룹1명"] ??
              row["카테고리"] ??
              row["품목그룹"] ??
              row["분류"],
          ) || "미지정",
        stockUnit: norm(row["재고단위"] ?? row["단위"]),
        storageMethod: norm(row["보관방법명"] ?? row["보관방법"]),
        supplier:
          norm(row["매입처"] ?? row["매입처명"] ?? row["주매입처"] ?? row["공급처"]) ||
          "미지정",
        source: "initial" as const,
        firstSeenMonth: undefined,
        active: true,
        memo: norm(row["적요"] ?? row["메모"] ?? row["비고"]),
      }))
      .filter((row) => row.itemCode);

    if (!parsed.length) {
      alert(
        "품목코드가 있는 행을 찾지 못했습니다. 파일 헤더를 확인해 주세요.",
      );
      return;
    }

    const map = new Map(itemMasters.map((item) => [item.itemCode, item]));
    parsed.forEach((item) => {
      const previous = map.get(item.itemCode);
      map.set(item.itemCode, {
        ...previous,
        ...item,
        itemName: item.itemName || previous?.itemName || item.itemCode,
      });
    });
    setItemMasters(Array.from(map.values()));
    alert(
      `기초 품목정보 ${parsed.length}건을 반영했습니다.\n` +
        `적용 양식: 품목코드, 품목명, 규격정보, 입수, 품목그룹명, 재고단위, 보관방법명, 매입처, 적요`,
    );
  }


  async function deleteCurrentDate() {
    if (!confirm(`${deleteDate} 당월 매출 데이터를 삭제할까요?`)) return;
    try {
      await salesActions.deleteCurrentDate(month, deleteDate);
      alert(`${deleteDate} 당월 매출 데이터를 삭제 처리했습니다.`);
    } catch (error) {
      console.error("매출 삭제 실패", error);
      alert("삭제에 실패했습니다. 기존 데이터는 유지됩니다.");
    }
  }

  return (
    <div className="space-y-4">
      <div className="rounded-2xl border border-gray-300/70 bg-white/80 p-5 shadow-sm backdrop-blur">
        <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
          <h2 className="text-lg font-bold">매출 업로드</h2>
          <span className={`rounded-full px-3 py-1 text-xs font-bold ${salesActions.storageMode === "v3" ? "bg-emerald-100 text-emerald-800" : salesActions.storageMode === "checking" ? "bg-slate-100 text-slate-600" : "bg-amber-100 text-amber-800"}`}>
            {salesActions.storageMode === "v3" ? "안전 저장 V3" : salesActions.storageMode === "checking" ? "저장소 확인 중" : "기존 저장 방식"}
          </span>
        </div>
        <div className="grid grid-cols-1 gap-2 sm:grid-cols-2 xl:grid-cols-3">
          <UploadBox
            title="통합 매출 업로드"
            description="파일의 일자를 읽어 월별로 자동 저장합니다. 여러 월이 섞인 파일도 처리하며, 같은 날짜를 다시 올리면 해당 날짜 자료만 교체됩니다."
            onUpload={uploadSales}
          />
          <UploadBox
            title="품목 정보 업로드"
            description="에이비랩 품목리스트 양식(품목코드·품목명·규격정보·입수·품목그룹명·재고단위·보관방법명·매입처·적요)을 기준으로 최초 등록합니다. 이후 당월 매출에서 이 기준 리스트에 없는 품목코드는 최초 매출월에만 신규품목으로 표시됩니다."
            onUpload={uploadItems}
          />
          <UploadBox
            title="초기 EST 일괄 업로드"
            description="공유한 양식(거래처코드·거래처명·담당자·n월 EST)을 사용합니다. 총 거래처 리스트의 거래처코드를 우선 확인하고, 기존 코드인 경우 거래처코드 매핑을 적용해 EST를 업데이트합니다. 담당자는 참고용이며 매핑 기준에는 사용하지 않습니다."
            onUpload={uploadInitialEst}
          />
        </div>
        <div className="mt-3 grid grid-cols-1 gap-2 sm:grid-cols-3">
          <button
            type="button"
            onClick={() => resetSalesPeriod("current")}
            className="h-9 rounded-xl border border-red-300 bg-red-50 px-3 text-xs font-extrabold text-red-700 hover:bg-red-100"
          >
            당월 매출 전체 리셋
          </button>
          <button
            type="button"
            onClick={() => resetSalesPeriod("prevMonth")}
            className="h-9 rounded-xl border border-red-300 bg-red-50 px-3 text-xs font-extrabold text-red-700 hover:bg-red-100"
          >
            전월 매출 전체 리셋
          </button>
          <button
            type="button"
            onClick={() => resetSalesPeriod("prevYear")}
            className="h-9 rounded-xl border border-red-300 bg-red-50 px-3 text-xs font-extrabold text-red-700 hover:bg-red-100"
          >
            전년동월 매출 전체 리셋
          </button>
        </div>
      </div>


      <div className="rounded-2xl border border-gray-300/70 bg-white/80 p-5 shadow-sm backdrop-blur">
        <h2 className="mb-3 text-lg font-bold">당월 특정 날짜 삭제</h2>
        <input
          type="date"
          value={deleteDate}
          onChange={(e) => setDeleteDate(e.target.value)}
          className="mr-2 rounded-xl border px-3 py-2"
        />
        <button
          onClick={deleteCurrentDate}
          className="rounded-xl bg-red-600 px-4 py-2 text-white"
        >
          해당일 당월 매출 삭제
        </button>
      </div>


    </div>
  );
}

function ProfitValidationPanel({
  sales,
  month,
  date,
}: {
  sales: SalesRecord[];
  month: string;
  date: string;
}) {
  const monthRows = sales.filter(
    (s) =>
      s.period === "current" &&
      inRange(s.saleDate, monthStart(month), monthEnd(month)),
  );
  const toDateRows = sales.filter(
    (s) =>
      s.period === "current" && inRange(s.saleDate, monthStart(month), date),
  );
  const monthProfit = sum(monthRows, "profitAmount");
  const toDateProfit = sum(toDateRows, "profitAmount");
  const monthSales = sum(monthRows, "salesAmount");
  const toDateSales = sum(toDateRows, "salesAmount");
  const monthRate = weightedProfitRate(monthRows);
  const toDateRate = weightedProfitRate(toDateRows);

  const dailyRows: {
    date: string;
    salesAmount: number;
    profitAmount: number;
    profitRate: number;
  }[] = [];
  for (
    let d = monthStart(month), guard = 0;
    d <= monthEnd(month) && guard < 40;
    d = addDays(d, 1), guard += 1
  ) {
    const rows = monthRows.filter((s) => s.saleDate === d);
    dailyRows.push({
      date: d,
      salesAmount: sum(rows, "salesAmount"),
      profitAmount: sum(rows, "profitAmount"),
      profitRate: weightedProfitRate(rows),
    });
  }

  const excelRows = dailyRows.map((r) => ({
    날짜: r.date,
    매출금액: r.salesAmount,
    이익금액: r.profitAmount,
    이익률: pct(r.profitRate),
  }));

  return (
    <div className="rounded-2xl border border-gray-300/70 bg-white/80 p-5 shadow-sm backdrop-blur">
      <div className="mb-3 flex flex-col gap-2 lg:flex-row lg:items-center lg:justify-between">
        <div>
          <h2 className="text-lg font-bold">이익금액 검증</h2>
          <p className="mt-1 text-sm text-slate-500">
            당월 전체와 기준일({date})까지의 이익금액을 나누어 확인합니다.
          </p>
        </div>
        <button
          type="button"
          onClick={() =>
            exportExcel(excelRows, `이익금액_날짜별_검증_${month}`)
          }
          className="rounded-xl bg-emerald-600 px-4 py-2 text-sm font-semibold text-white shadow-sm hover:bg-emerald-700"
        >
          날짜별 검증표 다운로드
        </button>
      </div>

      <div className="mb-4 grid grid-cols-1 gap-3 md:grid-cols-2">
        <div className="rounded-xl border border-green-200 bg-green-50 p-4">
          <p className="text-sm font-semibold text-slate-600">당월 이익금액</p>
          <p className="mt-2 text-2xl font-bold text-slate-900">
            {won(monthProfit)}원
          </p>
          <p className="mt-1 text-xs text-slate-500">
            당월 매출 {won(monthSales)}원 · 이익률 {pct(monthRate)}
          </p>
        </div>
        <div className="rounded-xl border border-amber-200 bg-amber-50 p-4">
          <p className="text-sm font-semibold text-slate-600">
            당일까지의 이익
          </p>
          <p className="mt-2 text-2xl font-bold text-slate-900">
            {won(toDateProfit)}원
          </p>
          <p className="mt-1 text-xs text-slate-500">
            당일까지 매출 {won(toDateSales)}원 · 이익률 {pct(toDateRate)}
          </p>
        </div>
      </div>

      <div className="max-h-[360px] overflow-auto">
        <table className="w-full min-w-[640px] border border-gray-300 text-xs">
          <thead>
            <tr className="bg-slate-100">
              <th className="sticky top-0 border bg-slate-100 px-3 py-2 text-left font-bold">
                날짜
              </th>
              <th className="sticky top-0 border bg-slate-100 px-3 py-2 text-right font-bold">
                매출금액
              </th>
              <th className="sticky top-0 border bg-slate-100 px-3 py-2 text-right font-bold">
                이익금액
              </th>
              <th className="sticky top-0 border bg-slate-100 px-3 py-2 text-right font-bold">
                이익률
              </th>
            </tr>
          </thead>
          <tbody>
            {dailyRows.map((r) => (
              <tr
                key={r.date}
                className={
                  r.date <= date ? "bg-white" : "bg-slate-50 text-slate-500"
                }
              >
                <td className="border px-3 py-2 font-semibold">{r.date}</td>
                <td className="border px-3 py-2 text-right font-semibold text-slate-900">
                  {won(r.salesAmount)}
                </td>
                <td className="border px-3 py-2 text-right font-semibold text-slate-900">
                  {won(r.profitAmount)}
                </td>
                <td className="border px-3 py-2 text-right">
                  {pct(r.profitRate)}
                </td>
              </tr>
            ))}
          </tbody>
          <tfoot>
            <tr className="bg-slate-100 font-bold">
              <td className="border px-3 py-2">합계</td>
              <td className="border px-3 py-2 text-right">{won(monthSales)}</td>
              <td className="border px-3 py-2 text-right">
                {won(monthProfit)}
              </td>
              <td className="border px-3 py-2 text-right">{pct(monthRate)}</td>
            </tr>
          </tfoot>
        </table>
      </div>
    </div>
  );
}

function UploadBox({
  title,
  description,
  onUpload,
}: {
  title: string;
  description: string;
  onUpload: (file: File | null) => void | Promise<void>;
}) {
  const [dragging, setDragging] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [uploadMessage, setUploadMessage] = useState("");
  const handleFile = async (file: File | null) => {
    if (!file || uploading) return;
    if (!/\.(xlsx|xls|csv)$/i.test(file.name)) {
      setUploadMessage("xlsx, xls, csv 파일만 업로드할 수 있습니다.");
      return;
    }
    setUploading(true);
    setUploadMessage(`${file.name} 처리 중...`);
    try {
      await onUpload(file);
      // 실제 완료/미반영 건수는 업로드 함수의 결과 안내를 기준으로 확인합니다.
      setUploadMessage(`${file.name} 처리 종료 · 결과 안내와 매출현황을 확인하세요.`);
    } catch (error) {
      console.error("엑셀 업로드 처리 오류", error);
      const message = error instanceof Error ? error.message : String(error);
      setUploadMessage(`업로드 오류: ${message}`);
      alert(`파일을 처리하지 못했습니다.\n${message}\n\n기존 매출 데이터와 업로드 상태를 확인해주세요.`);
    } finally {
      setUploading(false);
      setDragging(false);
    }
  };
  return (
    <div
      className={`flex min-h-[140px] flex-col rounded-xl border-2 border-dashed p-3 transition-colors ${dragging ? "border-blue-500 bg-blue-100" : "border-gray-300 bg-slate-50/70"}`}
      onDragOver={(event) => { event.preventDefault(); event.dataTransfer.dropEffect = "copy"; setDragging(true); }}
      onDragLeave={(event) => { event.preventDefault(); if (!event.currentTarget.contains(event.relatedTarget as Node)) setDragging(false); }}
      onDrop={(event) => { event.preventDefault(); setDragging(false); void handleFile(event.dataTransfer.files?.[0] || null); }}
    >
      <h3 className="text-sm font-bold text-slate-900">{title}</h3>
      <p className="mt-1 line-clamp-2 flex-1 text-xs leading-5 text-slate-500">{description}</p>
      <p className="mt-2 text-center text-[11px] font-bold text-slate-500">엑셀 파일을 여기에 끌어다 놓으세요</p>
      <label className={`mt-2 inline-flex w-full items-center justify-center rounded-lg px-3 py-1.5 text-xs font-semibold text-white ${uploading ? "cursor-wait bg-slate-500" : "cursor-pointer bg-blue-600 hover:bg-blue-700"}`}>
        {uploading ? "파일 처리 중..." : "엑셀 파일 선택"}
        <input
          type="file"
          accept=".xlsx,.xls,.csv"
          className="hidden"
          disabled={uploading}
          onChange={(event) => {
            const file = event.currentTarget.files?.[0] || null;
            event.currentTarget.value = "";
            void handleFile(file);
          }}
        />
      </label>
      {uploadMessage && <p role="status" className="mt-2 break-words text-[11px] font-semibold text-slate-600">{uploadMessage}</p>}
    </div>
  );
}

function Th({
  children,
  right = false,
  tone = "default",
}: {
  children: React.ReactNode;
  right?: boolean;
  tone?: "default" | "mint" | "blue" | "pink" | "yellow" | "gray" | "purple" | "green" | "orange";
}) {
  const toneClass =
    tone === "mint"
      ? "border-[#E5E7EB] bg-[#F7FCEB] text-black"
      : tone === "blue"
        ? "border-[#E5E7EB] bg-[#F3FAFD] text-black"
        : tone === "pink"
          ? "border-[#E5E7EB] bg-[#FFF7FA] text-black"
          : tone === "yellow"
            ? "border-[#E5E7EB] bg-[#FFFDF2] text-black"
            : tone === "orange"
              ? "border-[#E5E7EB] bg-[#FFF9F3] text-black"
              : "border-slate-300 bg-white text-black";

  return (
    <th
      className={`sticky top-0 z-20 border p-2 text-xs font-bold leading-tight whitespace-normal break-keep ${toneClass} text-center`}
    >
      {children}
    </th>
  );
}

function Td({
  children,
  right = false,
  bold = false,
  color = "",
}: {
  children: React.ReactNode;
  right?: boolean;
  bold?: boolean;
  color?: string;
}) {
  return (
    <td
      className={`border border-gray-300 bg-white p-2 text-center ${bold ? "font-semibold" : ""} ${color}`}
    >
      {children}
    </td>
  );
}

type ChallengeRegistration = {name:string;start:string;end:string;goal:string;target:number;mode:string;channel:string;manager:string;item:string;reward:string;actual:number;description?:string;dormant?:string; channels?:string[]; managers?:string[]; itemCodes?:string[]};

const CHALLENGE_GOALS = ["신규 매장 수","매출금액","이익금액","특정 품목 발주 매장 수","특정 품목 판매수량","특정 품목 매출금액","미발주 매장 재활성화","기타"];
function ChallengeRegistrationForm({initial, channels, managers, items, onCancel, onSave}: {
  initial: ChallengeRegistration | null; channels: string[]; managers: ManagerConfig[]; items: ItemMasterRecord[];
  onCancel: () => void; onSave: (value: ChallengeRegistration) => Promise<void>;
}) {
  const split = (value?: string) => (value || "").split(/[,;\n]/).map(v => v.trim()).filter(v => v && v !== "전체");
  const [goal,setGoal] = useState(initial?.goal || CHALLENGE_GOALS[0]);
  const [selectedChannels,setChannels] = useState<string[]>((initial?.channels ?? split(initial?.channel)).filter(v => channels.includes(v)));
  const [selectedManagers,setManagers] = useState<string[]>(initial?.managers ?? split(initial?.manager));
  const [selectedItems,setItems] = useState<string[]>(initial?.itemCodes ?? split(initial?.item).map(v => items.find(i => norm(i.itemCode) === norm(v) || i.itemName === v)?.itemCode || v));
  const [search,setSearch] = useState("");
  const [saving,setSaving] = useState(false);
  const needsItems = CHALLENGE_GOALS.slice(3,6).includes(goal);
  const channelOptions = Array.from(new Set(channels));
  const managerOptions = Array.from(new Set([...managers.filter(m => m.active).sort((a,b)=>a.order-b.order).map(m=>normalizeManagerCode(m.name)),...selectedManagers].filter(Boolean)));
  const availableItems = items.filter(i=>i.active !== false && !i.hiddenFromManagement && i.itemCode).sort((a,b)=>a.itemCode.localeCompare(b.itemCode,"ko-KR",{numeric:true}));
  const visibleItems = availableItems.filter(i=>`${i.itemCode} ${i.itemName}`.toLowerCase().includes(search.trim().toLowerCase()));
  const toggle = (values:string[], value:string) => values.includes(value) ? values.filter(v=>v!==value) : [...values,value];
  const choices = (options:string[], selected:string[], change:(v:string[])=>void) => <div className="flex flex-wrap gap-2"><button type="button" onClick={()=>change([])} className={`rounded border px-3 py-2 ${!selected.length?"bg-blue-700 text-white":"bg-white"}`}>전체</button>{options.map(v=><button type="button" key={v} onClick={()=>change(toggle(selected,v))} className={`rounded border px-3 py-2 ${selected.includes(v)?"bg-blue-700 text-white":"bg-white"}`}>{v}</button>)}</div>;
  return <div className="rounded-xl border bg-white p-5"><form className="w-full max-w-4xl" onSubmit={async e=>{
    e.preventDefault(); if(saving)return; const data=new FormData(e.currentTarget); const str=(k:string)=>String(data.get(k)??"").trim();
    const value:ChallengeRegistration={name:str("name"),start:str("start"),end:str("end"),goal,target:Number(str("target")),mode:"수동",channel:selectedChannels.join(", ")||"전체",manager:selectedManagers.join(", ")||"전체",item:needsItems?selectedItems.join(", "):"",channels:selectedChannels,managers:selectedManagers,itemCodes:needsItems?selectedItems:[],reward:str("reward"),actual:Number(str("actual")),description:str("description"),dormant:str("dormant")};
    if(!value.name || !value.start || !value.end || value.start>value.end || !Number.isFinite(value.target) || value.target<=0 || !Number.isFinite(value.actual) || value.actual<0 || (needsItems && !selectedItems.length)){alert("입력 내용을 확인해 주세요. 품목 챌린지는 대상 품목을 선택해야 합니다.");return;}
    setSaving(true); try{await onSave(value);}catch{alert("저장하지 못했습니다.");}finally{setSaving(false);}
  }}><h2 className="mb-4 text-lg font-black">신규 챌린지 등록 / 수정</h2><div className="grid grid-cols-2 gap-3 text-sm">
  {([{key:"name",label:"챌린지명",type:"text"},{key:"start",label:"시작일",type:"date"},{key:"end",label:"종료일",type:"date"},{key:"goal",label:"목표 유형",type:"text"},{key:"target",label:"목표 수치",type:"number"},{key:"actual",label:"현재 실적 (수동)",type:"number"},{key:"reward",label:"보상",type:"text"}] as const).map(f=><label key={f.key} className="flex flex-col gap-1">{f.label}{f.key==="goal"?<select value={goal} onChange={e=>setGoal(e.target.value)} className="rounded border p-2">{CHALLENGE_GOALS.map(g=><option key={g}>{g}</option>)}</select>:<input name={f.key} type={f.type} defaultValue={initial?.[f.key]??(f.key==="actual"?0:"")} required={f.key!=="reward"} min={f.type==="number"?0:undefined} step={f.type==="number"?"any":undefined} className="rounded border p-2"/>}</label>)}
  </div><div className="mt-4 space-y-3 text-sm"><div><div className="mb-1 font-semibold">대상 채널 · 매장/비매장</div>{choices(channelOptions,selectedChannels,setChannels)}</div><div><div className="mb-1 font-semibold">대상 담당자 · 설정 연동</div>{choices(managerOptions,selectedManagers,setManagers)}</div>
  {needsItems && <div><div className="mb-1 font-semibold">대상 품목 · 품목 관리 연동 ({selectedItems.length}개 선택)</div><input value={search} onChange={e=>setSearch(e.target.value)} placeholder="품목코드 또는 품목명 검색" className="w-full rounded border p-2"/><div className="mt-2 max-h-56 overflow-y-auto rounded border p-2">{visibleItems.map(i=><label key={i.itemCode} className="flex items-center gap-2 border-b py-2"><input type="checkbox" checked={selectedItems.includes(i.itemCode)} onChange={()=>setItems(toggle(selectedItems,i.itemCode))}/><span>{i.itemCode} · {i.itemName}</span></label>)}{!visibleItems.length&&<p className="text-slate-500">선택 가능한 품목이 없습니다.</p>}</div><div className="mt-2 flex flex-wrap gap-2">{selectedItems.map(code=><button type="button" key={code} onClick={()=>setItems(toggle(selectedItems,code))} className="rounded border bg-blue-50 px-2 py-1">{items.find(i=>i.itemCode===code)?.itemName||code} ×</button>)}</div></div>}
  </div>{goal===CHALLENGE_GOALS[6]&&<label className="mt-3 block text-sm">미발주 기준<select name="dormant" defaultValue={initial?.dormant??"3"} className="ml-2 rounded border p-2"><option value="1">1개월</option><option value="3">3개월</option><option value="6">6개월</option></select></label>}<label className="mt-3 block text-sm">챌린지 설명 및 특이사항<textarea name="description" defaultValue={initial?.description??""} className="block w-full rounded border p-2"/></label><p className="my-3 text-xs text-slate-500">현재 수동 실적 입력 방식만 지원합니다. 선택한 대상은 챌린지 설정에 저장됩니다.</p><div className="flex justify-end gap-2"><button type="button" disabled={saving} onClick={onCancel} className="rounded border px-4 py-2">목록으로 돌아가기</button><button type="submit" disabled={saving} className="rounded bg-blue-700 px-4 py-2 text-white">{saving?"저장 중...":"저장"}</button></div></form></div>;
}
