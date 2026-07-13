import React, { useState, useMemo, useEffect, useRef } from "react";
import {
  AreaChart, Area, LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, ReferenceDot
} from "recharts";
import {
  AlertTriangle, TrendingUp, TrendingDown, Download, ChevronDown, ChevronUp,
  Copy, Search, CheckCircle2, Activity, Check, Wrench, ListTree, Upload, Pencil,
  FlaskConical, Target, ArrowUpRight, ArrowDownRight, Minus, Signal, FileSpreadsheet, Info
} from "lucide-react";
import * as XLSX from "xlsx";
import { storage } from "./storage";

// ---------- 디자인 토큰 ----------
const COLORS = {
  bg: "#EEF1F6", surface: "#FFFFFF", border: "#DCE2EC",
  textPrimary: "#0F1B2D", textSecondary: "#5D6B82", textMuted: "#8D98AC",
  accent: "#0E7C7B", accentSoft: "#E4F3F2",
  safe: "#12B76A", safeSoft: "#E7F8EF",
  warn: "#F5A524", warnSoft: "#FDF3DE",
  danger: "#E5484D", dangerSoft: "#FDECED",
  purple: "#7C5CFC", purpleSoft: "#EFEAFE",
};

const fontStyle = `
  @import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@500;600;700&family=Inter:wght@400;500;600&family=IBM+Plex+Mono:wght@400;500;600&display=swap');
  .font-display { font-family: 'Space Grotesk', sans-serif; }
  .font-body { font-family: 'Inter', sans-serif; }
  .font-mono { font-family: 'IBM Plex Mono', monospace; }
`;

function mulberry32(seed) {
  return function () {
    seed |= 0; seed = (seed + 0x6D2B79F5) | 0;
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

const ADVERTISERS = [
  { name: "라뮤어 뷰티", industry: "뷰티/화장품", budget: 9000000, seed: 11 },
  { name: "포레스트가구", industry: "가구/인테리어", budget: 5500000, seed: 22 },
  { name: "브루잉코 커피", industry: "F&B", budget: 3200000, seed: 33 },
  { name: "테일윈드 스포츠", industry: "스포츠용품", budget: 12000000, seed: 44 },
  { name: "소소한집 반찬가게", industry: "식품", budget: 2100000, seed: 55 },
  { name: "핀치와이드 여행사", industry: "여행/레저", budget: 7400000, seed: 66 },
];

const TODAY = new Date(2026, 6, 5); // 2026-07-05
const SAMPLE_HISTORY_DAYS = 60;

const TEAM_MEMBERS = ["김재연", "강희진", "황성인", "이지훈", "박용진", "황동수"];
const DEFAULT_ADMIN_PASSWORD = "admin1234"; // 관리자 초기 비밀번호 — 첫 로그인 후 꼭 변경하세요

function won(n) { return "₩" + Math.round(n || 0).toLocaleString("ko-KR"); }
function pct(n) { return (n * 100).toFixed(1) + "%"; }
function num(n) { return Math.round(n || 0).toLocaleString("ko-KR"); }
function toDateStr(d) { return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`; }

// ---------- 구매완료(다차원보고서 업로드) 데이터 병합 ----------
function mergeWithPurchaseData(daily, purchaseMap) {
  if (!purchaseMap) return daily.map((d) => ({ ...d, purchaseCnt: 0, purchaseAmt: 0 }));
  return daily.map((d) => ({
    ...d,
    purchaseCnt: purchaseMap[d.date]?.cnt || 0,
    purchaseAmt: purchaseMap[d.date]?.amt || 0,
  }));
}

// 업로드된 엑셀/CSV를 파싱해서 날짜별 {cnt, amt} 맵으로 변환 (제목행 스킵 + 헤더 이름 자동 인식)
function parsePurchaseFile(rows) {
  if (!rows || rows.length < 2) throw new Error("데이터가 비어있는 파일입니다.");

  // 상단 제목/메타데이터 줄이 섞여 있을 수 있어 앞 10줄 중 "구매완료" 단어가 있는 줄을 진짜 헤더로 판단
  let headerRowIdx = rows.findIndex((r, i) => i < 10 && r.some((cell) => String(cell || "").includes("구매완료")));
  if (headerRowIdx === -1) headerRowIdx = 0;

  const headers = rows[headerRowIdx].map((h) => String(h || "").trim());
  const dataRows = rows.slice(headerRowIdx + 1);

  const findIdx = (mustInclude, anyOf) => headers.findIndex((h) =>
    mustInclude.every((m) => h.includes(m)) && anyOf.some((a) => h.includes(a)));

  let dateIdx = headers.findIndex((h) => h.includes("날짜") || h.includes("일자") || h.includes("일별"));
  let cntIdx = findIdx(["구매완료"], ["전환수", "수"]);
  let amtIdx = findIdx(["구매완료"], ["매출", "금액"]);

  if (cntIdx === -1 || amtIdx === -1) {
    throw new Error(`"구매완료 전환수", "구매완료 전환매출액" 컬럼을 찾지 못했습니다. 감지된 헤더: ${headers.join(", ")}`);
  }
  if (dateIdx === -1) {
    throw new Error(`날짜(일자) 컬럼을 찾지 못했습니다. 다차원보고서에서 기준을 "검색어"가 아니라 "일자"로 바꿔서 다시 다운로드해주세요. 감지된 헤더: ${headers.join(", ")}`);
  }

  const map = {};
  for (const row of dataRows) {
    if (!row || row.length === 0) continue;
    let rawDate = row[dateIdx];
    let dateStr;
    if (rawDate instanceof Date) dateStr = toDateStr(rawDate);
    else {
      const s = String(rawDate || "").trim().replace(/\./g, "-").replace(/\//g, "-");
      const m = s.match(/(\d{4})-(\d{1,2})-(\d{1,2})/);
      if (!m) continue;
      dateStr = `${m[1]}-${m[2].padStart(2, "0")}-${m[3].padStart(2, "0")}`;
    }
    map[dateStr] = {
      cnt: (map[dateStr]?.cnt || 0) + (Number(row[cntIdx]) || 0),
      amt: (map[dateStr]?.amt || 0) + (Number(row[amtIdx]) || 0),
    };
  }
  if (Object.keys(map).length === 0) {
    throw new Error("날짜별 데이터를 하나도 읽지 못했습니다. 파일 형식을 확인해주세요.");
  }
  return map;
}

function detectAnomaly(daily) {
  let anomaly = null;
  for (let i = 1; i < daily.length; i++) {
    const windowArr = daily.slice(Math.max(0, i - 3), i);
    const avg = windowArr.reduce((s, x) => s + x.cost, 0) / (windowArr.length || 1);
    if (avg <= 0) continue;
    const diff = (daily[i].cost - avg) / avg;
    if (diff > 0.4) anomaly = { day: daily[i].day, type: "spike", diff };
    if (diff < -0.4) anomaly = { day: daily[i].day, type: "drop", diff };
  }
  return anomaly;
}

// ---------- 샘플 계정: 60일치 일별 데이터(비교/추이 기능 데모용) ----------
function genDaily(cfg) {
  const rng = mulberry32(cfg.seed);
  const dailyBudget = cfg.budget / 31;
  const daily = [];
  let rank = 3 + rng() * 4;

  for (let i = SAMPLE_HISTORY_DAYS - 1; i >= 0; i--) {
    const d = new Date(TODAY);
    d.setDate(d.getDate() - i);
    let cost = dailyBudget * (0.8 + rng() * 0.4);
    if (cfg.seed % 3 === 1 && i === 0) cost *= 1.9;
    if (cfg.seed % 3 === 2 && i === 0) cost *= 0.35;
    if (cfg.seed % 3 === 1 && i === 2) cost *= 1.5;

    const impressions = Math.round(cost / (35 + rng() * 20));
    const clicks = Math.round(impressions * (0.02 + rng() * 0.03));
    const conversions = Math.round(clicks * (0.02 + rng() * 0.05));
    const convAmt = Math.round(conversions * (cost / (clicks || 1)) * (8 + rng() * 6));
    rank = Math.max(1, Math.min(15, rank + (rng() - 0.5) * 1.2));

    daily.push({
      date: toDateStr(d), day: `${d.getMonth() + 1}/${d.getDate()}`,
      cost: Math.round(cost), impressions, clicks, conversions, convAmt,
      avgRank: +rank.toFixed(1),
    });
  }
  return daily;
}

function computeBaseMetrics(daily, budget, dayIndexInMonth, daysInMonth) {
  const anomaly = detectAnomaly(daily);
  const spentSoFar = Math.round(daily.reduce((s, d) => s + d.cost, 0));
  const expectedPacingRatio = dayIndexInMonth / daysInMonth;
  const actualPacingRatio = budget > 0 ? spentSoFar / budget : 0;
  const pacingGap = budget > 0 ? actualPacingRatio - expectedPacingRatio : 0;
  const projectedMonthEnd = daily.length > 0 ? Math.round((spentSoFar / daily.length) * daysInMonth) : 0;
  const projectedOverBudget = budget > 0 && projectedMonthEnd > budget * 1.05;

  let status = "normal";
  if (anomaly || projectedOverBudget || Math.abs(pacingGap) > 0.15) status = "danger";
  else if (Math.abs(pacingGap) > 0.07) status = "warn";

  return { anomaly, spentSoFar, pacingGap, projectedMonthEnd, status };
}

// ---------- 캠페인 > 그룹 > 키워드/소재 구조 + 진단 (샘플 전용) ----------
const KW_TEMPLATES = (name, industry) => [
  `${industry} 추천`, `${name}`, `${name} 할인`, `${name} 후기`,
  `${industry} 순위`, `${name} 이벤트`, `${industry} 정보`, `${name} 가격`,
];
const CAMPAIGN_TEMPLATES = ["브랜드검색 캠페인", "일반 키워드 캠페인"];
const GROUP_TEMPLATES = ["메인 상품군", "프로모션/이벤트"];

function genStructure(cfg) {
  const rng = mulberry32(cfg.seed * 1000 + 7);
  const targetCPA = cfg.budget / 90;
  const kwPool = KW_TEMPLATES(cfg.name, cfg.industry);

  const campaigns = CAMPAIGN_TEMPLATES.map((cname, ci) => {
    const groups = GROUP_TEMPLATES.map((gname, gi) => {
      const nKw = 3 + Math.floor(rng() * 2);
      const keywords = Array.from({ length: nKw }).map((_, ki) => {
        const impCnt = Math.round(200 + rng() * 2500);
        const clkCnt = Math.round(impCnt * (0.008 + rng() * 0.035));
        const bid = Math.round(300 + rng() * 1200);
        const salesAmt = Math.round(clkCnt * bid * (0.8 + rng() * 0.4));
        const convRate = rng() < 0.25 ? 0 : 0.01 + rng() * 0.06;
        const ccnt = Math.round(clkCnt * convRate);
        const convAmt = Math.round(ccnt * (salesAmt / (clkCnt || 1)) * (8 + rng() * 6));
        const avgRnk = +(1 + rng() * 6).toFixed(1);
        return {
          keyword: kwPool[(ki + gi * 2) % kwPool.length] + (ki > 3 ? ` ${ki}` : ""),
          matchType: rng() > 0.5 ? "확장검색" : "구문검색",
          stats: { impCnt, clkCnt, salesAmt, ccnt, convAmt, avgRnk },
        };
      });
      return { id: `G-${ci}${gi}`, name: gname, keywords };
    });
    return { id: `C-${ci}`, name: cname, groups };
  });
  return { campaigns, targetCPA };
}

// ---------- 캠페인/그룹 단위 롤업 집계 (샘플·실데이터 공통) ----------
function aggregateKeywordStats(keywords) {
  let impressions = 0, clicks = 0, cost = 0, conversions = 0, convAmt = 0, rankSum = 0, rankWeight = 0;
  (keywords || []).forEach((k) => {
    const s = k.stats || {};
    impressions += s.impCnt || 0;
    clicks += s.clkCnt || 0;
    cost += s.salesAmt || 0;
    conversions += s.ccnt || 0;
    convAmt += s.convAmt || 0;
    if (s.avgRnk && s.impCnt) { rankSum += s.avgRnk * s.impCnt; rankWeight += s.impCnt; }
  });
  return {
    impressions, clicks, cost, conversions, convAmt,
    ctr: impressions > 0 ? (clicks / impressions) * 100 : 0,
    cvr: clicks > 0 ? (conversions / clicks) * 100 : 0,
    roas: cost > 0 ? (convAmt / cost) * 100 : 0,
    cpa: conversions > 0 ? cost / conversions : null,
    cpc: clicks > 0 ? cost / clicks : null,
    avgRank: rankWeight > 0 ? +(rankSum / rankWeight).toFixed(1) : null,
  };
}
function groupAllKeywords(camp) { return (camp.groups || []).flatMap((g) => g.keywords || []); }

// ---------- 캠페인>그룹>키워드 구조에서 진단 이슈 생성 (샘플·실데이터 공통) ----------
function buildDiagnostics(campaigns, targetCPA) {
  const issues = [];
  let seq = 0;
  (campaigns || []).forEach((camp) => {
    (camp.groups || []).forEach((grp) => {
      const keywords = (grp.keywords || []).filter((k) => k.stats);
      const groupCost = keywords.reduce((s, k) => s + (k.stats.salesAmt || 0), 0) || 1;

      keywords.forEach((kw) => {
        const s = kw.stats;
        const impressions = s.impCnt || 0;
        const clicks = s.clkCnt || 0;
        const cost = s.salesAmt || 0;
        const conversions = s.ccnt || 0;
        const ctr = impressions > 0 ? clicks / impressions : 0;
        const cpa = conversions > 0 ? cost / conversions : null;

        if (clicks >= 15 && conversions === 0 && cost >= 30000) {
          issues.push({
            id: `I${seq++}`, level: "danger", scope: "키워드", path: `${camp.name} > ${grp.name} > "${kw.keyword}"`,
            issue: `클릭 ${clicks}회 발생, 전환 0건 · 누적 ${won(cost)} 소진`,
            action: `입찰가 20~30% 인하 또는 일시중지 검토. 검색어 리포트에서 실유입 검색어 확인 권장`,
          });
        }
        if (impressions >= 400 && ctr < 0.01) {
          issues.push({
            id: `I${seq++}`, level: "warn", scope: "키워드", path: `${camp.name} > ${grp.name} > "${kw.keyword}"`,
            issue: `노출 ${impressions.toLocaleString()}회 대비 클릭률 ${pct(ctr)}로 저조`,
            action: `소재 문구와 키워드 연관성 점검, ${kw.matchType === "확장검색" ? "구문검색으로 전환 권장" : "입찰가 소폭 조정 권장"}`,
          });
        }
        if (targetCPA && cpa && cpa > targetCPA * 1.5) {
          issues.push({
            id: `I${seq++}`, level: "danger", scope: "키워드", path: `${camp.name} > ${grp.name} > "${kw.keyword}"`,
            issue: `건당 전환비용 ${won(cpa)} · 목표 CPA(${won(targetCPA)}) 대비 초과`,
            action: `입찰가 인하 또는 해당 키워드 자동입찰 규칙 재설정 필요`,
          });
        }
      });

      const topKw = [...keywords].sort((a, b) => (b.stats.salesAmt || 0) - (a.stats.salesAmt || 0))[0];
      if (keywords.length >= 3 && topKw && (topKw.stats.salesAmt || 0) / groupCost > 0.6) {
        issues.push({
          id: `I${seq++}`, level: "warn", scope: "그룹", path: `${camp.name} > ${grp.name}`,
          issue: `"${topKw.keyword}" 키워드 1개가 그룹 비용의 ${pct((topKw.stats.salesAmt || 0) / groupCost)} 차지`,
          action: `해당 키워드를 별도 그룹으로 분리해 입찰가를 독립적으로 관리 권장`,
        });
      }
    });
  });
  return issues.sort((a, b) => (a.level === b.level ? 0 : a.level === "danger" ? -1 : 1));
}

// ---------- 실데이터: 캠페인별 stats를 계정 단위 일별로 합산 ----------
function buildRealDaily(raw) {
  const dateMap = {};
  (raw.stats || []).forEach((campStat) => {
    (campStat.data || []).forEach((row) => {
      const d = row.dateStart;
      if (!dateMap[d]) dateMap[d] = { cost: 0, impressions: 0, clicks: 0, conversions: 0, convAmt: 0, rankSum: 0, rankWeight: 0 };
      dateMap[d].cost += row.salesAmt || 0;
      dateMap[d].impressions += row.impCnt || 0;
      dateMap[d].clicks += row.clkCnt || 0;
      dateMap[d].conversions += row.ccnt || 0;
      dateMap[d].convAmt += row.convAmt || 0;
      if (row.avgRnk && row.impCnt) { dateMap[d].rankSum += row.avgRnk * row.impCnt; dateMap[d].rankWeight += row.impCnt; }
    });
  });
  const dates = Object.keys(dateMap).sort();
  return dates.map((d) => {
    const v = dateMap[d];
    const parts = d.split("-");
    return {
      date: d, day: `${parseInt(parts[1], 10)}/${parseInt(parts[2], 10)}`,
      cost: v.cost, impressions: v.impressions, clicks: v.clicks, conversions: v.conversions,
      convAmt: v.convAmt, avgRank: v.rankWeight > 0 ? +(v.rankSum / v.rankWeight).toFixed(1) : null,
    };
  });
}

// ---------- 기간 비교 계산 ----------
function aggregatePeriod(dailySlice) {
  const cost = dailySlice.reduce((s, d) => s + d.cost, 0);
  const impressions = dailySlice.reduce((s, d) => s + d.impressions, 0);
  const clicks = dailySlice.reduce((s, d) => s + d.clicks, 0);
  const conversions = dailySlice.reduce((s, d) => s + d.conversions, 0);
  const convAmt = dailySlice.reduce((s, d) => s + d.convAmt, 0);
  const purchaseCnt = dailySlice.reduce((s, d) => s + (d.purchaseCnt || 0), 0);
  const purchaseAmt = dailySlice.reduce((s, d) => s + (d.purchaseAmt || 0), 0);
  const rankPoints = dailySlice.filter((d) => d.avgRank != null);
  const avgRank = rankPoints.length > 0 ? +(rankPoints.reduce((s, d) => s + d.avgRank, 0) / rankPoints.length).toFixed(1) : null;
  return {
    cost, impressions, clicks, conversions, convAmt, avgRank, purchaseCnt, purchaseAmt,
    ctr: impressions > 0 ? (clicks / impressions) * 100 : 0,
    cvr: clicks > 0 ? (conversions / clicks) * 100 : 0,
    roas: cost > 0 ? (convAmt / cost) * 100 : 0,
    cpa: conversions > 0 ? cost / conversions : null,
    cpc: clicks > 0 ? cost / clicks : null,
    purchaseCvr: clicks > 0 ? (purchaseCnt / clicks) * 100 : 0,
    purchaseRoas: cost > 0 ? (purchaseAmt / cost) * 100 : 0,
    purchaseCpa: purchaseCnt > 0 ? cost / purchaseCnt : null,
  };
}

function computeComparison(daily, presetDays) {
  const sorted = [...daily].sort((a, b) => a.date.localeCompare(b.date));
  const n = sorted.length;
  const cur = sorted.slice(Math.max(0, n - presetDays));
  const prev = sorted.slice(Math.max(0, n - presetDays * 2), Math.max(0, n - presetDays));
  return {
    current: aggregatePeriod(cur), previous: aggregatePeriod(prev), curDays: cur.length, prevDays: prev.length,
    curStart: cur[0]?.date || null, curEnd: cur[cur.length - 1]?.date || null,
    prevStart: prev[0]?.date || null, prevEnd: prev[prev.length - 1]?.date || null,
  };
}

// 네이버 stats API 원본 행(dateStart 등)을 내부 daily 포맷으로 변환 (계정/캠페인/그룹/키워드 공통)
function dailyRowsFromRaw(rows) {
  const dateMap = {};
  (rows || []).forEach((row) => {
    const d = row.dateStart;
    if (!d) return;
    if (!dateMap[d]) dateMap[d] = { cost: 0, impressions: 0, clicks: 0, conversions: 0, convAmt: 0, rankSum: 0, rankWeight: 0 };
    dateMap[d].cost += row.salesAmt || 0;
    dateMap[d].impressions += row.impCnt || 0;
    dateMap[d].clicks += row.clkCnt || 0;
    dateMap[d].conversions += row.ccnt || 0;
    dateMap[d].convAmt += row.convAmt || 0;
    if (row.avgRnk && row.impCnt) { dateMap[d].rankSum += row.avgRnk * row.impCnt; dateMap[d].rankWeight += row.impCnt; }
  });
  return Object.keys(dateMap).sort().map((d) => {
    const v = dateMap[d];
    return {
      date: d, cost: v.cost, impressions: v.impressions, clicks: v.clicks, conversions: v.conversions,
      convAmt: v.convAmt, avgRank: v.rankWeight > 0 ? +(v.rankSum / v.rankWeight).toFixed(1) : null,
    };
  });
}

// raw.stats(캠페인별 일별 데이터)를 캠페인 id별로 분리
function perCampaignDaily(raw) {
  const map = {};
  (raw.stats || []).forEach((campStat) => {
    map[campStat.campaignId] = dailyRowsFromRaw(campStat.data || []);
  });
  return map;
}

// 사용자가 달력에서 고른 기간 vs 그 직전 동일 길이 기간을 비교
function computeComparisonByRange(daily, startDate, endDate) {
  const sorted = [...(daily || [])].sort((a, b) => a.date.localeCompare(b.date));
  const cur = sorted.filter((d) => d.date >= startDate && d.date <= endDate);
  const days = Math.max(1, Math.round((new Date(endDate) - new Date(startDate)) / 86400000) + 1);
  const prevEnd = new Date(startDate); prevEnd.setDate(prevEnd.getDate() - 1);
  const prevStart = new Date(startDate); prevStart.setDate(prevStart.getDate() - days);
  const prevStartStr = prevStart.toISOString().slice(0, 10);
  const prevEndStr = prevEnd.toISOString().slice(0, 10);
  const prev = sorted.filter((d) => d.date >= prevStartStr && d.date <= prevEndStr);
  return {
    current: aggregatePeriod(cur), previous: aggregatePeriod(prev),
    curDays: cur.length, prevDays: prev.length,
    curStart: startDate, curEnd: endDate,
    prevStart: prevStartStr, prevEnd: prevEndStr,
  };
}

// 프리셋(최근 N일) 또는 사용자 지정 기간 중 현재 활성화된 기준으로 비교 계산
function getComparison(daily, presetDays, customRange) {
  if (customRange && customRange.start && customRange.end) {
    return computeComparisonByRange(daily, customRange.start, customRange.end);
  }
  return computeComparison(daily, presetDays);
}

function shortDate(d) {
  if (!d) return "-";
  const parts = d.split("-");
  if (parts.length !== 3) return d;
  return `${Number(parts[1])}/${Number(parts[2])}`;
}

function delta(cur, prev) {
  if (cur === null || cur === undefined) return null;
  if (prev === null || prev === undefined || prev === 0) return null;
  return (cur - prev) / Math.abs(prev);
}

const GOAL_FIELDS = [
  { key: "ctr", label: "클릭률(CTR)", unit: "%", higherBetter: true, fmt: (v) => v.toFixed(2) + "%" },
  { key: "impressions", label: "노출수", unit: "회", higherBetter: true, fmt: (v) => num(v) + "회" },
  { key: "clicks", label: "클릭수", unit: "회", higherBetter: true, fmt: (v) => num(v) + "회" },
  { key: "avgRank", label: "평균 노출순위", unit: "위", higherBetter: false, fmt: (v) => v.toFixed(1) + "위" },
  { key: "conversions", label: "전환수", unit: "건", higherBetter: true, fmt: (v) => num(v) + "건" },
  { key: "cvr", label: "전환율", unit: "%", higherBetter: true, fmt: (v) => v.toFixed(2) + "%" },
  { key: "roas", label: "ROAS", unit: "%", higherBetter: true, fmt: (v) => v.toFixed(0) + "%" },
  { key: "cpa", label: "전환당비용(CPA)", unit: "원", higherBetter: false, fmt: (v) => won(v) },
];
// 전환 데이터가 없는 광고주에게는 아래 필드들을 비교 화면에서 제외합니다
const CONV_FIELD_KEYS = ["conversions", "cvr", "roas", "cpa"];

const STATUS_META = {
  normal: { label: "정상", color: COLORS.safe, soft: COLORS.safeSoft, Icon: CheckCircle2 },
  warn: { label: "주의", color: COLORS.warn, soft: COLORS.warnSoft, Icon: AlertTriangle },
  danger: { label: "위험", color: COLORS.danger, soft: COLORS.dangerSoft, Icon: AlertTriangle },
};

function Sparkline({ data, anomalyDay, width = 120, height = 32 }) {
  const values = data.map((d) => d.cost);
  const max = Math.max(...values, 1), min = Math.min(...values, 0);
  const range = max - min || 1;
  const stepX = width / Math.max(values.length - 1, 1);
  const points = values.map((v, i) => [i * stepX, height - ((v - min) / range) * (height - 6) - 3]);
  const pathD = points.map((p, i) => (i === 0 ? `M${p[0]},${p[1]}` : `L${p[0]},${p[1]}`)).join(" ");
  const anomalyIdx = data.findIndex((d) => d.day === anomalyDay);
  return (
    <svg width={width} height={height}>
      <path d={pathD} fill="none" stroke={COLORS.accent} strokeWidth="1.75" />
      {points.map((p, i) => (
        <circle key={i} cx={p[0]} cy={p[1]} r={i === points.length - 1 ? 2.5 : 1.5}
          fill={anomalyIdx === i ? COLORS.danger : COLORS.accent} />
      ))}
    </svg>
  );
}

function PacingGauge({ ratio, unset, size = 64 }) {
  if (unset) {
    return (
      <svg width={size} height={size} viewBox={`0 0 ${size} ${size}`}>
        <circle cx={size / 2} cy={size / 2} r={size / 2 - 6} fill="none" stroke={COLORS.border} strokeWidth="6" strokeDasharray="4 4" />
        <text x="50%" y="52%" textAnchor="middle" dominantBaseline="middle" fontSize="10.5" fill={COLORS.textMuted}>미설정</text>
      </svg>
    );
  }
  const clamped = Math.min(ratio, 1.3);
  const r = size / 2 - 6, circumference = 2 * Math.PI * r, filled = Math.min(clamped, 1) * circumference;
  let color = COLORS.safe;
  if (ratio > 1.05 || ratio < 0.7) color = COLORS.danger;
  else if (ratio > 0.95 || ratio < 0.85) color = COLORS.warn;
  return (
    <svg width={size} height={size} viewBox={`0 0 ${size} ${size}`}>
      <circle cx={size / 2} cy={size / 2} r={r} fill="none" stroke={COLORS.border} strokeWidth="6" />
      <circle cx={size / 2} cy={size / 2} r={r} fill="none" stroke={color} strokeWidth="6"
        strokeDasharray={`${filled} ${circumference}`} strokeLinecap="round" transform={`rotate(-90 ${size / 2} ${size / 2})`} />
      <text x="50%" y="52%" textAnchor="middle" dominantBaseline="middle" className="font-mono" fontSize="13" fontWeight="600" fill={COLORS.textPrimary}>
        {Math.round(ratio * 100)}%
      </text>
    </svg>
  );
}

function DeltaTag({ d, higherBetter = true }) {
  if (d === null) return <span style={{ fontSize: 11.5, color: COLORS.textMuted }}>—</span>;
  const good = higherBetter ? d >= 0 : d <= 0;
  const color = Math.abs(d) < 0.02 ? COLORS.textMuted : good ? COLORS.safe : COLORS.danger;
  const Icon = Math.abs(d) < 0.02 ? Minus : d >= 0 ? ArrowUpRight : ArrowDownRight;
  return (
    <span style={{ display: "inline-flex", alignItems: "center", gap: 2, fontSize: 11.5, fontWeight: 600, color }}>
      <Icon size={12} /> {d >= 0 ? "+" : ""}{(d * 100).toFixed(1)}%
    </span>
  );
}

function summarySentence(acc, cmp) {
  const c = cmp.current;
  let msg = acc.hasConversionTracking
    ? `[${acc.name}] 최근 ${cmp.curDays}일 집행액 ${won(c.cost)}, 노출 ${num(c.impressions)}회, 클릭 ${num(c.clicks)}회, 전환 ${num(c.conversions)}건.`
    : `[${acc.name}] 최근 ${cmp.curDays}일 집행액 ${won(c.cost)}, 노출 ${num(c.impressions)}회, 클릭 ${num(c.clicks)}회, CTR ${c.ctr.toFixed(2)}%.`;
  if (acc.anomaly) msg += ` ${acc.anomaly.day}에 전일 대비 비용이 ${acc.anomaly.type === "spike" ? "급증" : "급감"}(${pct(Math.abs(acc.anomaly.diff))})했습니다.`;
  if (!acc.budgetUnset) {
    msg += c.cost > acc.budget
      ? ` 설정 예산(${won(acc.budget)}) 대비 초과 집행 중입니다.`
      : ` 이 추세를 30일로 환산하면 약 ${won(cmp.curDays > 0 ? Math.round((c.cost / cmp.curDays) * 30) : 0)} 집행이 예상됩니다.`;
  }
  return msg;
}

const PERIOD_PRESETS = [
  { key: "7", label: "최근 7일", days: 7 },
  { key: "14", label: "최근 14일", days: 14 },
  { key: "30", label: "최근 30일", days: 30 },
];

export default function NaverAdsDashboard() {
  const [dataMode, setDataMode] = useState("sample");
  const [rawRealAccounts, setRawRealAccounts] = useState(null);
  const [rawStructureAccounts, setRawStructureAccounts] = useState(null);
  const [budgets, setBudgets] = useState({});
  const [drill, setDrill] = useState({}); // { [accId]: {campaignId, groupId} }
  const [purchaseData, setPurchaseData] = useState({}); // { [accountId]: { [date]: {cnt, amt} } }
  const [purchaseUploadError, setPurchaseUploadError] = useState(null);
  const [loadingReal, setLoadingReal] = useState(true);
  const [periodByAcc, setPeriodByAcc] = useState({}); // { [accId]: { preset: "7"|"14"|"30", customRange: {start,end}|null } }
  const [teamPasswords, setTeamPasswords] = useState({}); // { [name]: password }
  const [ownerMap, setOwnerMap] = useState({}); // { [customerId]: ownerName } (하위호환용, 실제 배정은 teamRegistry 사용)
  const [teamRegistry, setTeamRegistry] = useState([]); // [{ customerId, name, owner }]
  const [activeTab, setActiveTab] = useState(null); // 팀원 이름 or "admin" or null
  const [unlockedTabs, setUnlockedTabs] = useState({}); // { [name]: true }
  const [loginPasswordInput, setLoginPasswordInput] = useState("");
  const [loginError, setLoginError] = useState("");
  const [newAccountCustomerId, setNewAccountCustomerId] = useState("");
  const [newAccountName, setNewAccountName] = useState("");
  const [newPasswordDrafts, setNewPasswordDrafts] = useState({});
  const [adminNewCustomerId, setAdminNewCustomerId] = useState("");
  const [adminNewName, setAdminNewName] = useState("");
  const [adminNewOwner, setAdminNewOwner] = useState(TEAM_MEMBERS[0]);
  const [accountsJsonCopied, setAccountsJsonCopied] = useState(false);
  const fileInputRef = useRef(null);
  const structureFileInputRef = useRef(null);
  const purchaseInputRef = useRef(null);
  const purchaseUploadTargetRef = useRef(null);

  useEffect(() => {
    (async () => {
      try {
        const res = await storage.get("real_data_raw");
        if (res && res.value) { setRawRealAccounts(JSON.parse(res.value)); setDataMode("real"); }
      } catch (e) {}
      try {
        const resStruct = await storage.get("real_structure_raw");
        if (resStruct && resStruct.value) setRawStructureAccounts(JSON.parse(resStruct.value));
      } catch (e) {}
      try {
        const res2 = await storage.get("real_budgets");
        if (res2 && res2.value) setBudgets(JSON.parse(res2.value));
      } catch (e) {}
      try {
        const res4 = await storage.get("purchase_data_all");
        if (res4 && res4.value) setPurchaseData(JSON.parse(res4.value));
      } catch (e) {}
      try {
        const res5 = await storage.get("team_passwords");
        if (res5 && res5.value) setTeamPasswords(JSON.parse(res5.value));
      } catch (e) {}
      try {
        const res6 = await storage.get("account_owners");
        if (res6 && res6.value) setOwnerMap(JSON.parse(res6.value));
      } catch (e) {}
      try {
        const res7 = await storage.get("team_registry");
        if (res7 && res7.value) setTeamRegistry(JSON.parse(res7.value));
      } catch (e) {}
      try {
        const res8 = await storage.get("output_source_url");
        if (res8 && res8.value) { setSourceUrl(res8.value); setSourceUrlDraft(res8.value); }
      } catch (e) {}
      try {
        const res9 = await storage.get("structure_source_url");
        if (res9 && res9.value) { setStructureSourceUrl(res9.value); setStructureSourceUrlDraft(res9.value); }
      } catch (e) {}
      setLoadingReal(false);
    })();
  }, []);

  async function handleLogin(name, password) {
    if (name === "admin") {
      const adminPw = teamPasswords.admin || DEFAULT_ADMIN_PASSWORD;
      if (password === adminPw) { setUnlockedTabs((p) => ({ ...p, admin: true })); setLoginError(""); setLoginPasswordInput(""); }
      else setLoginError("관리자 비밀번호가 틀렸습니다.");
      return;
    }
    if (!teamPasswords[name]) {
      setLoginError("아직 비밀번호가 설정되지 않았습니다. 관리자에게 문의해주세요.");
      return;
    }
    if (password === teamPasswords[name]) { setUnlockedTabs((p) => ({ ...p, [name]: true })); setLoginError(""); setLoginPasswordInput(""); }
    else setLoginError("비밀번호가 틀렸습니다.");
  }

  async function updateTeamPassword(name, password) {
    const next = { ...teamPasswords, [name]: password };
    setTeamPasswords(next);
    try { await storage.set("team_passwords", JSON.stringify(next)); } catch (e) {}
  }

  async function addRegistryEntry(customerId, name, owner) {
    const next = [...teamRegistry, { customerId: String(customerId).trim(), name: name.trim(), owner }];
    setTeamRegistry(next);
    try { await storage.set("team_registry", JSON.stringify(next)); } catch (e) {}
  }

  async function removeRegistryEntry(idx) {
    const next = teamRegistry.filter((_, i) => i !== idx);
    setTeamRegistry(next);
    try { await storage.set("team_registry", JSON.stringify(next)); } catch (e) {}
  }

  async function reassignRegistryOwner(idx, owner) {
    const next = teamRegistry.map((r, i) => (i === idx ? { ...r, owner } : r));
    setTeamRegistry(next);
    try { await storage.set("team_registry", JSON.stringify(next)); } catch (e) {}
  }

  async function updateOwner(key, owner) {
    const next = { ...ownerMap, [key]: owner };
    setOwnerMap(next);
    try { await storage.set("account_owners", JSON.stringify(next)); } catch (e) {}
  }

  function openPurchaseUpload(accountId) {
    purchaseUploadTargetRef.current = accountId;
    purchaseInputRef.current?.click();
  }

  async function handlePurchaseFileUpload(e) {
    const file = e.target.files[0];
    const accountId = purchaseUploadTargetRef.current;
    if (!file || !accountId) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array", cellDates: true });
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });
      const map = parsePurchaseFile(rows);
      const next = { ...purchaseData, [accountId]: map };
      setPurchaseData(next);
      setPurchaseUploadError(null);
      try { await storage.set("purchase_data_all", JSON.stringify(next)); } catch (err) {}
    } catch (err) {
      setPurchaseUploadError(err.message);
      alert("구매완료 리포트를 읽는 중 문제가 발생했습니다.\n\n" + err.message);
    }
    e.target.value = "";
  }

  async function handleFileUpload(e) {
    const file = e.target.files[0];
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = JSON.parse(text);
      setRawRealAccounts(parsed);
      setDataMode("real");
      try { await storage.set("real_data_raw", text); } catch (err) {}
    } catch (err) {
      alert("파일을 읽는 중 문제가 발생했습니다. output.json 파일이 맞는지 확인해주세요.\n\n" + err.message);
    }
    e.target.value = "";
  }

  async function handleStructureFileUpload(e) {
    const file = e.target.files[0];
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = JSON.parse(text);
      setRawStructureAccounts(parsed);
      try { await storage.set("real_structure_raw", text); } catch (err) {}
    } catch (err) {
      alert("파일을 읽는 중 문제가 발생했습니다. structure.json 파일이 맞는지 확인해주세요.\n\n" + err.message);
    }
    e.target.value = "";
  }

  const [sourceUrl, setSourceUrl] = useState("");
  const [sourceUrlDraft, setSourceUrlDraft] = useState("");
  const [autoFetchStatus, setAutoFetchStatus] = useState(""); // "", "loading", "success", "error"
  const [autoFetchErrorMsg, setAutoFetchErrorMsg] = useState("");

  const [structureSourceUrl, setStructureSourceUrl] = useState("");
  const [structureSourceUrlDraft, setStructureSourceUrlDraft] = useState("");
  const [structureFetchStatus, setStructureFetchStatus] = useState("");
  const [structureFetchErrorMsg, setStructureFetchErrorMsg] = useState("");

  async function fetchFromSourceUrl(url) {
    if (!url) return;
    setAutoFetchStatus("loading");
    setAutoFetchErrorMsg("");
    try {
      const res = await fetch(url, { cache: "no-store" });
      if (!res.ok) throw new Error(`HTTP ${res.status} — 링크 주소가 정확한지 확인해주세요.`);
      const text = await res.text();
      const parsed = JSON.parse(text);
      setRawRealAccounts(parsed);
      setDataMode("real");
      setAutoFetchStatus("success");
      try {
        await storage.set("real_data_raw", text);
        await storage.set("output_source_url", url);
      } catch (e) {}
    } catch (err) {
      setAutoFetchStatus("error");
      setAutoFetchErrorMsg(err.message || String(err));
    }
  }

  async function fetchStructureFromSourceUrl(url) {
    if (!url) return;
    setStructureFetchStatus("loading");
    setStructureFetchErrorMsg("");
    try {
      const res = await fetch(url, { cache: "no-store" });
      if (!res.ok) throw new Error(`HTTP ${res.status} — 링크 주소가 정확한지 확인해주세요.`);
      const text = await res.text();
      const parsed = JSON.parse(text);
      setRawStructureAccounts(parsed);
      setStructureFetchStatus("success");
      try {
        await storage.set("real_structure_raw", text);
        await storage.set("structure_source_url", url);
      } catch (e) {}
    } catch (err) {
      setStructureFetchStatus("error");
      setStructureFetchErrorMsg(err.message || String(err));
    }
  }

  useEffect(() => {
    if (!loadingReal && sourceUrl) fetchFromSourceUrl(sourceUrl);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [loadingReal]);

  useEffect(() => {
    if (!loadingReal && structureSourceUrl) fetchStructureFromSourceUrl(structureSourceUrl);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [loadingReal]);

  async function updateBudget(id, value) {
    const next = { ...budgets, [id]: value };
    setBudgets(next);
    try { await storage.set("real_budgets", JSON.stringify(next)); } catch (e) {}
  }

  function getAccPeriod(accId) {
    return periodByAcc[accId] || { preset: "7", customRange: null };
  }
  function getAccPresetDays(accId) {
    return PERIOD_PRESETS.find((p) => p.key === getAccPeriod(accId).preset).days;
  }
  function setAccPreset(accId, key) {
    setPeriodByAcc((p) => ({ ...p, [accId]: { preset: key, customRange: null } }));
  }
  function setAccCustomRange(accId, range) {
    setPeriodByAcc((p) => ({ ...p, [accId]: { preset: getAccPeriod(accId).preset, customRange: range } }));
  }

  const sampleAccounts = useMemo(() => ADVERTISERS.map((cfg) => {
    const id = cfg.name.replace(/\s/g, "").toUpperCase();
    const dailyRaw = genDaily(cfg);
    const daily = mergeWithPurchaseData(dailyRaw, purchaseData[id]);
    const base = computeBaseMetrics(daily, cfg.budget, 5, 31);
    const structure = genStructure(cfg);
    const issues = buildDiagnostics(structure.campaigns, structure.targetCPA);
    const hasConversionTracking = daily.some((d) => d.conversions > 0) || !!purchaseData[id];
    return {
      id, name: cfg.name, industry: cfg.industry, budget: cfg.budget, budgetUnset: false,
      daily, ...base, issues, isReal: false, hasPurchaseData: !!purchaseData[id],
      structureCampaigns: structure.campaigns, targetCPA: structure.targetCPA,
      hasStructure: true, hasConversionTracking, campaignDaily: {},
    };
  }), [purchaseData]);

  const structureByCustomerId = useMemo(() => {
    const map = {};
    (rawStructureAccounts || []).forEach((r) => { map[String(r.customerId)] = r.structure || []; });
    return map;
  }, [rawStructureAccounts]);

  const realAccounts = useMemo(() => {
    if (!rawRealAccounts) return [];
    return rawRealAccounts.map((raw) => {
      const id = `REAL-${raw.customerId}`;
      const dailyRaw = buildRealDaily(raw);
      const daily = mergeWithPurchaseData(dailyRaw, purchaseData[id]);
      const budget = budgets[raw.customerId] || 0;
      const budgetUnset = !budget || budget <= 0;
      const base = computeBaseMetrics(daily, budget, daily.length, 30);
      const structureCampaigns = structureByCustomerId[String(raw.customerId)] || raw.structure || [];
      const targetCPA = !budgetUnset ? budget / 90 : null;
      const hasConversionTracking = daily.some((d) => d.conversions > 0) || !!purchaseData[id];
      const campaignDaily = perCampaignDaily(raw);
      return {
        id, customerId: raw.customerId,
        name: raw.name, industry: `실데이터 · 캠페인 ${raw.campaigns?.length || 0}개`,
        budget, budgetUnset, daily, ...base,
        status: budgetUnset ? (base.anomaly ? "warn" : "normal") : base.status,
        issues: buildDiagnostics(structureCampaigns, targetCPA), isReal: true,
        structureCampaigns, targetCPA, campaignDaily,
        hasStructure: !!(structureCampaigns && structureCampaigns.length > 0),
        hasPurchaseData: !!purchaseData[id],
        hasConversionTracking,
      };
    });
  }, [rawRealAccounts, budgets, purchaseData, structureByCustomerId]);

  const accountsAll = dataMode === "real" ? realAccounts : sampleAccounts;
  const accounts = (activeTab && activeTab !== "admin" && dataMode === "real")
    ? accountsAll.filter((a) => teamRegistry.some((r) => r.customerId === String(a.customerId) && r.owner === activeTab))
    : accountsAll;

  const myPendingAccounts = (activeTab && activeTab !== "admin")
    ? teamRegistry.filter((r) => r.owner === activeTab && !accountsAll.some((a) => String(a.customerId) === r.customerId))
    : [];

  const [query, setQuery] = useState("");
  const [expandedId, setExpandedId] = useState(null);
  const [copiedId, setCopiedId] = useState(null);
  const [sortKey, setSortKey] = useState("cost");

  const accountsWithCmp = useMemo(() => accounts.map((acc) => {
    const period = getAccPeriod(acc.id);
    return { acc, cmp: getComparison(acc.daily, getAccPresetDays(acc.id), period.customRange) };
  }), [accounts, periodByAcc]);

  const filtered = accountsWithCmp
    .filter(({ acc }) => acc.name.includes(query) || (acc.industry || "").includes(query))
    .sort((a, b) => {
      if (sortKey === "cost") return b.cmp.current.cost - a.cmp.current.cost;
      if (sortKey === "pacingGap") return Math.abs(b.acc.pacingGap) - Math.abs(a.acc.pacingGap);
      if (sortKey === "budget") return b.acc.budget - a.acc.budget;
      return a.acc.name.localeCompare(b.acc.name);
    });

  const budgetedWithCmp = accountsWithCmp.filter(({ acc }) => !acc.budgetUnset && acc.budget > 0);
  const kpis = {
    avgPacing: budgetedWithCmp.length > 0 ? budgetedWithCmp.reduce((s, { acc, cmp }) => s + cmp.current.cost / acc.budget, 0) / budgetedWithCmp.length : null,
    dangerCount: accounts.filter((a) => a.status === "danger").length,
    totalSpend: accountsWithCmp.reduce((s, { cmp }) => s + cmp.current.cost, 0),
  };

  function handleCopy(acc, cmp) {
    const text = summarySentence(acc, cmp);
    if (navigator.clipboard) navigator.clipboard.writeText(text).catch(() => {});
    setCopiedId(acc.id);
    setTimeout(() => setCopiedId(null), 1500);
  }

  function handleExportAccountReport(acc) {
    const period = getAccPeriod(acc.id);
    const presetDaysForAcc = getAccPresetDays(acc.id);
    const cmp = getComparison(acc.daily, presetDaysForAcc, period.customRange);
    const hasConv = acc.hasConversionTracking;
    const today = new Date().toISOString().slice(0, 10);
    const curLabel = `${shortDate(cmp.curStart)}~${shortDate(cmp.curEnd)}`;
    const prevLabel = `${shortDate(cmp.prevStart)}~${shortDate(cmp.prevEnd)}`;

    const wb = XLSX.utils.book_new();

    // ---- 1. 요약 시트 ----
    const summaryAoa = [];
    summaryAoa.push([`${acc.name} 네이버 검색광고 운영 리포트`]);
    summaryAoa.push([]);
    summaryAoa.push(["광고주명", acc.name]);
    summaryAoa.push(["이번 기간", `${cmp.curStart || "-"} ~ ${cmp.curEnd || "-"} (${cmp.curDays}일)`]);
    summaryAoa.push(["직전 기간", `${cmp.prevStart || "-"} ~ ${cmp.prevEnd || "-"} (${cmp.prevDays}일)`]);
    summaryAoa.push(["작성일", today]);
    summaryAoa.push([]);
    const metricHeaderRow = summaryAoa.length;
    summaryAoa.push(["지표", curLabel, prevLabel, "증감"]);

    const metricRows = []; // { row, kind, curCol:1, prevCol:2, deltaCol:3, delta:{value,fmt} }
    function pushMetric(label, curVal, prevVal, curFmt, prevFmt, deltaInfo) {
      const r = summaryAoa.length;
      summaryAoa.push([label, curVal, prevVal ?? "-", deltaInfo.value]);
      metricRows.push({ r, curFmt, prevFmt, deltaInfo });
    }
    pushMetric("비용", cmp.current.cost, cmp.previous.cost, FMT_WON, FMT_WON, excelPctDelta(cmp.current.cost, cmp.previous.cost));
    pushMetric("노출수", cmp.current.impressions, cmp.previous.impressions, FMT_CNT("회"), FMT_CNT("회"), excelPctDelta(cmp.current.impressions, cmp.previous.impressions));
    pushMetric("클릭수", cmp.current.clicks, cmp.previous.clicks, FMT_CNT("회"), FMT_CNT("회"), excelPctDelta(cmp.current.clicks, cmp.previous.clicks));
    pushMetric("CTR", +cmp.current.ctr.toFixed(2), +cmp.previous.ctr.toFixed(2), FMT_PCT2, FMT_PCT2, excelAbsDelta(cmp.current.ctr, cmp.previous.ctr, "%p"));
    pushMetric("평균 CPC", cmp.current.cpc != null ? Math.round(cmp.current.cpc) : "-", cmp.previous.cpc != null ? Math.round(cmp.previous.cpc) : null, FMT_WON, FMT_WON, excelPctDelta(cmp.current.cpc, cmp.previous.cpc));
    if (hasConv) {
      pushMetric("전환수", cmp.current.conversions, cmp.previous.conversions, FMT_CNT("건"), FMT_CNT("건"), excelPctDelta(cmp.current.conversions, cmp.previous.conversions));
      pushMetric("ROAS", +cmp.current.roas.toFixed(0), +cmp.previous.roas.toFixed(0), FMT_PCT2, FMT_PCT2, excelPctDelta(cmp.current.roas, cmp.previous.roas));
    }
    if (cmp.current.avgRank != null) {
      pushMetric("평균노출순위", cmp.current.avgRank, cmp.previous.avgRank, FMT_RANK, FMT_RANK, excelAbsDelta(cmp.current.avgRank, cmp.previous.avgRank, "위"));
    }

    summaryAoa.push([]);
    const commentRow = summaryAoa.length;
    summaryAoa.push(["종합 코멘트"]);
    summaryAoa.push([narrateChange(cmp.current, cmp, hasConv)]);

    const wsSummary = XLSX.utils.aoa_to_sheet(summaryAoa);
    wsSummary["!cols"] = [{ wch: 16 }, { wch: 24 }, { wch: 24 }, { wch: 14 }];
    wsSummary["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 3 } },
      { s: { r: commentRow, c: 0 }, e: { r: commentRow, c: 3 } },
      { s: { r: commentRow + 1, c: 0 }, e: { r: commentRow + 1, c: 3 } },
    ];
    metricRows.forEach(({ r, curFmt, prevFmt, deltaInfo }) => {
      setFmt(wsSummary, r, 1, curFmt);
      setFmt(wsSummary, r, 2, prevFmt);
      setFmt(wsSummary, r, 3, deltaInfo.fmt);
    });
    XLSX.utils.book_append_sheet(wb, wsSummary, "요약");

    // ---- 공용: 캠페인/그룹/키워드 표에 실제 수치 + 조건부 색상 서식 적용 ----
    function buildComparisonSheet(rows, extraCols, opts) {
      opts = opts || {};
      // extraCols: 앞쪽에 붙는 이름 열들 (예: 캠페인명, 그룹수 등)
      const header = [...extraCols, `비용(${curLabel})`, `비용(${prevLabel})`, "증감", "노출", "클릭", "CTR(%)", "평균 CPC"];
      if (hasConv) header.push("전환");
      header.push("평균순위");
      if (opts.showBid) header.push("입찰가");
      header.push("코멘트");
      const nameColCount = extraCols.length;

      const aoa = [header];
      const fmtPlan = []; // { r, col, fmt }
      rows.forEach(({ nameVals, cur, cmp: c, bidAmt }) => {
        const d = excelPctDelta(cur.cost, c ? c.previous.cost : null);
        const row = [...nameVals, cur.cost, c ? c.previous.cost : "-", d.value, cur.impressions, cur.clicks, +cur.ctr.toFixed(2), cur.cpc != null ? Math.round(cur.cpc) : "-"];
        if (hasConv) row.push(cur.conversions);
        row.push(cur.avgRank != null ? +Number(cur.avgRank).toFixed(1) : "-");
        if (opts.showBid) row.push(bidAmt != null ? bidAmt : "-");
        row.push(narrateChange(cur, c, hasConv));
        const r = aoa.length;
        aoa.push(row);
        let col = nameColCount;
        fmtPlan.push({ r, col: col, fmt: FMT_WON }); col++; // 비용
        fmtPlan.push({ r, col: col, fmt: FMT_WON }); col++; // 직전비용
        fmtPlan.push({ r, col: col, fmt: d.fmt }); col++;    // 증감
        fmtPlan.push({ r, col: col, fmt: FMT_CNT("회") }); col++; // 노출
        fmtPlan.push({ r, col: col, fmt: FMT_CNT("회") }); col++; // 클릭
        fmtPlan.push({ r, col: col, fmt: FMT_PCT2 }); col++; // CTR
        fmtPlan.push({ r, col: col, fmt: FMT_WON }); col++; // 평균 CPC
        if (hasConv) { fmtPlan.push({ r, col: col, fmt: FMT_CNT("건") }); col++; }
        fmtPlan.push({ r, col: col, fmt: FMT_RANK }); col++; // 평균순위
        if (opts.showBid) { fmtPlan.push({ r, col: col, fmt: FMT_WON }); col++; } // 입찰가
      });

      const ws = XLSX.utils.aoa_to_sheet(aoa);
      fmtPlan.forEach(({ r, col, fmt }) => setFmt(ws, r, col, fmt));
      return ws;
    }

    // ---- 2. 캠페인별 비교 ----
    const campRows = buildCampaignRows(acc, presetDaysForAcc, period.customRange).map(({ name, groupCount, cur, cmp: c }) => ({
      nameVals: [name, groupCount], cur, cmp: c,
    }));
    const wsCamp = buildComparisonSheet(campRows, ["캠페인명", "그룹수"]);
    wsCamp["!cols"] = [{ wch: 24 }, { wch: 8 }, { wch: 15 }, { wch: 15 }, { wch: 10 }, { wch: 11 }, { wch: 9 }, { wch: 8 }, { wch: 12 }, ...(hasConv ? [{ wch: 8 }] : []), { wch: 10 }, { wch: 55 }];
    XLSX.utils.book_append_sheet(wb, wsCamp, "캠페인별 비교");

    // ---- 3. 그룹별 비교 ----
    const grpRows = buildGroupRows(acc, presetDaysForAcc, period.customRange).map(({ campaign, name, cur, cmp: c }) => ({
      nameVals: [campaign, name], cur, cmp: c,
    }));
    const wsGrp = buildComparisonSheet(grpRows, ["소속 캠페인", "그룹명"]);
    wsGrp["!cols"] = [{ wch: 22 }, { wch: 22 }, { wch: 15 }, { wch: 15 }, { wch: 10 }, { wch: 11 }, { wch: 9 }, { wch: 8 }, { wch: 12 }, ...(hasConv ? [{ wch: 8 }] : []), { wch: 10 }, { wch: 55 }];
    XLSX.utils.book_append_sheet(wb, wsGrp, "그룹별 비교");

    // ---- 4. 주요 키워드 (비용/전환 상위, 기간 비교 가능한 것만) ----
    const kwRowsData = buildKeywordRows(acc, presetDaysForAcc, period.customRange).map(({ campaign, group, keyword, matchType, bidAmt, cur, cmp: c }) => ({
      nameVals: [campaign, group, keyword, matchType || "-"], cur, cmp: c, bidAmt,
    }));
    if (kwRowsData.length > 0) {
      const wsKw = buildComparisonSheet(kwRowsData, ["소속 캠페인", "소속 그룹", "키워드", "매치타입"], { showBid: true });
      wsKw["!cols"] = [{ wch: 20 }, { wch: 20 }, { wch: 20 }, { wch: 10 }, { wch: 15 }, { wch: 15 }, { wch: 10 }, { wch: 11 }, { wch: 9 }, { wch: 8 }, { wch: 12 }, ...(hasConv ? [{ wch: 8 }] : []), { wch: 10 }, { wch: 12 }, { wch: 44 }];
      XLSX.utils.book_append_sheet(wb, wsKw, "주요 키워드");
    }

    XLSX.writeFile(wb, `${acc.name}_네이버광고리포트_${cmp.curEnd || today}.xlsx`, { cellStyles: true });
  }

  return (
    <div className="font-body" style={{ background: COLORS.bg, minHeight: "100vh", color: COLORS.textPrimary }}>
      <style>{fontStyle}</style>
      <input ref={fileInputRef} type="file" accept=".json" style={{ display: "none" }} onChange={handleFileUpload} />
      <input ref={structureFileInputRef} type="file" accept=".json" style={{ display: "none" }} onChange={handleStructureFileUpload} />
      <input ref={purchaseInputRef} type="file" accept=".xlsx,.xls,.csv" style={{ display: "none" }} onChange={handlePurchaseFileUpload} />

      {/* 팀원별 탭 바 */}
      <div style={{ borderBottom: `1px solid ${COLORS.border}`, background: COLORS.surface }}>
        <div style={{ maxWidth: 1220, margin: "0 auto", padding: "10px 24px", display: "flex", gap: 6, flexWrap: "wrap", alignItems: "center" }}>
          <span style={{ fontSize: 12, color: COLORS.textMuted, marginRight: 4 }}>담당자:</span>
          {TEAM_MEMBERS.map((name) => (
            <button key={name} onClick={() => { setActiveTab(name); setLoginError(""); }} style={{
              fontSize: 13, fontWeight: 600, padding: "6px 12px", borderRadius: 999, cursor: "pointer",
              border: `1px solid ${activeTab === name ? COLORS.accent : COLORS.border}`,
              background: activeTab === name ? COLORS.accentSoft : "transparent",
              color: activeTab === name ? COLORS.accent : COLORS.textSecondary,
            }}>
              {unlockedTabs[name] ? <Check size={11} style={{ marginRight: 3, display: "inline" }} /> : null}
              {name}
            </button>
          ))}
          <div style={{ width: 1, height: 18, background: COLORS.border, margin: "0 4px" }} />
          <button onClick={() => { setActiveTab("admin"); setLoginError(""); }} style={{
            fontSize: 13, fontWeight: 600, padding: "6px 12px", borderRadius: 999, cursor: "pointer",
            border: `1px solid ${activeTab === "admin" ? COLORS.purple : COLORS.border}`,
            background: activeTab === "admin" ? COLORS.purpleSoft : "transparent",
            color: activeTab === "admin" ? COLORS.purple : COLORS.textSecondary,
          }}>관리자</button>
          {activeTab && unlockedTabs[activeTab] && (
            <button onClick={() => setActiveTab(null)} style={{
              marginLeft: "auto", fontSize: 12.5, color: COLORS.textMuted, background: "none", border: "none", cursor: "pointer",
            }}>탭 닫기</button>
          )}
        </div>
      </div>

      {!activeTab ? (
        <div style={{ maxWidth: 1220, margin: "0 auto", padding: "80px 24px", textAlign: "center", color: COLORS.textMuted }}>
          위에서 본인 이름 탭을 선택해주세요.
        </div>
      ) : !unlockedTabs[activeTab] ? (
        <div style={{ maxWidth: 380, margin: "60px auto", padding: "0 24px" }}>
          <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 12, padding: 24 }}>
            <div style={{ fontWeight: 700, fontSize: 16, marginBottom: 4 }}>{activeTab === "admin" ? "관리자 로그인" : `${activeTab}님 로그인`}</div>
            <div style={{ fontSize: 12.5, color: COLORS.textMuted, marginBottom: 14 }}>비밀번호를 입력해 본인 계정 화면에 접속하세요.</div>
            <input
              type="password" placeholder="비밀번호" value={loginPasswordInput}
              onChange={(e) => setLoginPasswordInput(e.target.value)}
              onKeyDown={(e) => { if (e.key === "Enter") handleLogin(activeTab, loginPasswordInput); }}
              style={{ width: "100%", boxSizing: "border-box", border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "9px 12px", fontSize: 14, marginBottom: 10 }}
            />
            {loginError && <div style={{ color: COLORS.danger, fontSize: 12.5, marginBottom: 10 }}>{loginError}</div>}
            <button onClick={() => handleLogin(activeTab, loginPasswordInput)} style={{
              width: "100%", background: COLORS.textPrimary, color: "#fff", border: "none", borderRadius: 8,
              padding: "10px 0", fontSize: 14, fontWeight: 600, cursor: "pointer",
            }}>입장하기</button>
            <div style={{ fontSize: 11.5, color: COLORS.textMuted, marginTop: 12, lineHeight: 1.5 }}>
              ⚠️ 이 비밀번호는 팀 내 화면 구분용이며, 보안을 위한 것이 아닙니다.
            </div>
          </div>
        </div>
      ) : (
      <>
      <div style={{ borderBottom: `1px solid ${COLORS.border}` }}>
        <div style={{ maxWidth: 1220, margin: "0 auto", padding: "28px 24px 20px" }}>
          <div style={{ display: "flex", alignItems: "flex-end", justifyContent: "space-between", flexWrap: "wrap", gap: 16 }}>
            <div>
              <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 6 }}>
                <Activity size={20} color={COLORS.accent} />
                <span className="font-mono" style={{ fontSize: 12, letterSpacing: 1, color: COLORS.textMuted }}>AGENCY ACCOUNT MONITOR</span>
              </div>
              <h1 className="font-display" style={{ fontSize: 26, fontWeight: 700, margin: 0 }}>네이버 검색광고 운영 대시보드</h1>
              <p style={{ color: COLORS.textSecondary, marginTop: 6, fontSize: 14 }}>위임 계정 {accounts.length}건 · 기간 비교·목표 진단·노출순위 통합</p>
            </div>
            <div style={{ display: "flex", gap: 10 }}>
              <button onClick={() => fileInputRef.current?.click()} style={{
                display: "flex", alignItems: "center", gap: 8, background: COLORS.surface, color: COLORS.textPrimary,
                border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "10px 16px", fontSize: 14, fontWeight: 500, cursor: "pointer",
              }}><Upload size={16} /> output.json 불러오기</button>
              <button onClick={() => structureFileInputRef.current?.click()} style={{
                display: "flex", alignItems: "center", gap: 8, background: COLORS.surface, color: COLORS.textPrimary,
                border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "10px 16px", fontSize: 14, fontWeight: 500, cursor: "pointer",
              }}><Upload size={16} /> structure.json 불러오기</button>
            </div>
          </div>

          <div style={{ display: "flex", gap: 8, marginTop: 12, flexWrap: "wrap", alignItems: "center" }}>
            <input
              value={sourceUrlDraft} onChange={(e) => setSourceUrlDraft(e.target.value)}
              placeholder="GitHub raw output.json 주소 (예: https://raw.githubusercontent.com/아이디/저장소/main/output.json)"
              style={{ flex: "1 1 320px", border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "8px 12px", fontSize: 13 }}
            />
            <button onClick={() => { setSourceUrl(sourceUrlDraft); fetchFromSourceUrl(sourceUrlDraft); }} style={{
              display: "flex", alignItems: "center", gap: 6, fontSize: 13, fontWeight: 600,
              background: COLORS.accentSoft, color: COLORS.accent, border: "none", borderRadius: 8, padding: "8px 14px", cursor: "pointer",
            }}>
              {autoFetchStatus === "loading" ? "불러오는 중..." : "링크로 자동 불러오기"}
            </button>
            {autoFetchStatus === "success" && <Check size={16} color={COLORS.safe} />}
          </div>
          {autoFetchStatus === "error" && (
            <div style={{ marginTop: 8, fontSize: 12.5, color: COLORS.danger, background: COLORS.dangerSoft, borderRadius: 8, padding: "8px 12px" }}>
              불러오기 실패: {autoFetchErrorMsg}
            </div>
          )}
          {autoFetchStatus === "success" && (
            <div style={{ marginTop: 8, fontSize: 12.5, color: COLORS.safe, background: COLORS.safeSoft, borderRadius: 8, padding: "8px 12px" }}>
              불러오기 성공! 계정 {rawRealAccounts?.length || 0}건을 가져왔습니다.
            </div>
          )}

          <div style={{ display: "flex", gap: 8, marginTop: 8, flexWrap: "wrap", alignItems: "center" }}>
            <input
              value={structureSourceUrlDraft} onChange={(e) => setStructureSourceUrlDraft(e.target.value)}
              placeholder="GitHub raw structure.json 주소 (예: https://raw.githubusercontent.com/아이디/저장소/main/structure.json)"
              style={{ flex: "1 1 320px", border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "8px 12px", fontSize: 13 }}
            />
            <button onClick={() => { setStructureSourceUrl(structureSourceUrlDraft); fetchStructureFromSourceUrl(structureSourceUrlDraft); }} style={{
              display: "flex", alignItems: "center", gap: 6, fontSize: 13, fontWeight: 600,
              background: COLORS.accentSoft, color: COLORS.accent, border: "none", borderRadius: 8, padding: "8px 14px", cursor: "pointer",
            }}>
              {structureFetchStatus === "loading" ? "불러오는 중..." : "링크로 자동 불러오기"}
            </button>
            {structureFetchStatus === "success" && <Check size={16} color={COLORS.safe} />}
          </div>
          {structureFetchStatus === "error" && (
            <div style={{ marginTop: 8, fontSize: 12.5, color: COLORS.danger, background: COLORS.dangerSoft, borderRadius: 8, padding: "8px 12px" }}>
              불러오기 실패: {structureFetchErrorMsg}
            </div>
          )}
          {structureFetchStatus === "success" && (
            <div style={{ marginTop: 8, fontSize: 12.5, color: COLORS.safe, background: COLORS.safeSoft, borderRadius: 8, padding: "8px 12px" }}>
              불러오기 성공! 구조 데이터 {rawStructureAccounts?.length || 0}개 계정분을 가져왔습니다.
            </div>
          )}

          <div style={{ display: "flex", gap: 8, marginTop: 16, flexWrap: "wrap" }}>
            <button onClick={() => setDataMode("sample")} style={{
              display: "flex", alignItems: "center", gap: 6, fontSize: 13, fontWeight: 600, padding: "7px 14px", borderRadius: 999,
              border: `1px solid ${dataMode === "sample" ? COLORS.accent : COLORS.border}`,
              background: dataMode === "sample" ? COLORS.accentSoft : COLORS.surface,
              color: dataMode === "sample" ? COLORS.accent : COLORS.textSecondary, cursor: "pointer",
            }}><FlaskConical size={13} /> 샘플 데이터</button>
            <button onClick={() => rawRealAccounts && setDataMode("real")} disabled={!rawRealAccounts} style={{
              display: "flex", alignItems: "center", gap: 6, fontSize: 13, fontWeight: 600, padding: "7px 14px", borderRadius: 999,
              border: `1px solid ${dataMode === "real" ? COLORS.accent : COLORS.border}`,
              background: dataMode === "real" ? COLORS.accentSoft : COLORS.surface,
              color: dataMode === "real" ? COLORS.accent : (rawRealAccounts ? COLORS.textSecondary : COLORS.textMuted),
              cursor: rawRealAccounts ? "pointer" : "not-allowed",
            }}><Activity size={13} /> 실제 연동 데이터 {rawRealAccounts ? `(${rawRealAccounts.length})` : "(업로드 필요)"}</button>
          </div>
        </div>
      </div>

      <div style={{ maxWidth: 1220, margin: "0 auto", padding: "24px" }}>
        {activeTab !== "admin" && (
          <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 12, padding: 16, marginBottom: 18 }}>
            <div style={{ fontWeight: 600, fontSize: 14, marginBottom: 4 }}>{activeTab}님의 계정</div>
            <div style={{ fontSize: 12.5, color: COLORS.textMuted, marginBottom: 10 }}>
              내 광고계정의 CUSTOMER_ID를 등록해두면, 배치 스크립트(accounts.json)에 반영된 뒤 자동으로 이 화면에 표시돼요.
            </div>
            <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
              <input value={newAccountCustomerId} onChange={(e) => setNewAccountCustomerId(e.target.value)} placeholder="CUSTOMER_ID"
                style={{ border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "8px 12px", fontSize: 13.5, width: 160 }} />
              <input value={newAccountName} onChange={(e) => setNewAccountName(e.target.value)} placeholder="광고주명"
                style={{ border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "8px 12px", fontSize: 13.5, width: 160 }} />
              <button onClick={() => {
                if (!newAccountCustomerId.trim() || !newAccountName.trim()) return;
                addRegistryEntry(newAccountCustomerId, newAccountName, activeTab);
                setNewAccountCustomerId(""); setNewAccountName("");
              }} style={{
                background: COLORS.textPrimary, color: "#fff", border: "none", borderRadius: 8, padding: "8px 16px", fontSize: 13.5, fontWeight: 600, cursor: "pointer",
              }}>내 계정 추가</button>
            </div>
            {myPendingAccounts.length > 0 && (
              <div style={{ marginTop: 12, display: "flex", flexDirection: "column", gap: 6 }}>
                {myPendingAccounts.map((r, i) => (
                  <div key={i} style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 12.5, color: COLORS.textMuted, background: COLORS.bg, borderRadius: 8, padding: "6px 10px" }}>
                    <AlertTriangle size={12} /> {r.name} ({r.customerId}) — 등록됨, 데이터 수집 대기 중
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {activeTab === "admin" && (
          <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.purple}55`, borderRadius: 12, padding: 16, marginBottom: 18 }}>
            <div style={{ fontWeight: 600, fontSize: 14, marginBottom: 10 }}>관리자 패널</div>

            <div style={{ fontSize: 12.5, color: COLORS.textMuted, marginBottom: 6 }}>팀원별 비밀번호 설정</div>
            <div style={{ display: "flex", flexDirection: "column", gap: 6, marginBottom: 16 }}>
              {TEAM_MEMBERS.map((name) => (
                <div key={name} style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <span style={{ width: 70, fontSize: 13 }}>{name}</span>
                  <input type="text" placeholder={teamPasswords[name] ? "설정됨 (변경하려면 입력)" : "비밀번호 설정"}
                    value={newPasswordDrafts[name] || ""}
                    onChange={(e) => setNewPasswordDrafts((p) => ({ ...p, [name]: e.target.value }))}
                    style={{ border: `1px solid ${COLORS.border}`, borderRadius: 6, padding: "6px 10px", fontSize: 13, flex: 1, maxWidth: 200 }} />
                  <button onClick={() => { if (newPasswordDrafts[name]) { updateTeamPassword(name, newPasswordDrafts[name]); setNewPasswordDrafts((p) => ({ ...p, [name]: "" })); } }}
                    style={{ fontSize: 12.5, background: COLORS.accentSoft, color: COLORS.accent, border: "none", borderRadius: 6, padding: "6px 10px", cursor: "pointer" }}>저장</button>
                  {teamPasswords[name] && <Check size={14} color={COLORS.safe} />}
                </div>
              ))}
            </div>

            <div style={{ fontSize: 12.5, color: COLORS.textMuted, marginBottom: 6 }}>계정 추가 (담당자 바로 지정)</div>
            <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 16 }}>
              <input value={adminNewCustomerId} onChange={(e) => setAdminNewCustomerId(e.target.value)} placeholder="CUSTOMER_ID"
                style={{ border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "8px 12px", fontSize: 13.5, width: 140 }} />
              <input value={adminNewName} onChange={(e) => setAdminNewName(e.target.value)} placeholder="광고주명"
                style={{ border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "8px 12px", fontSize: 13.5, width: 160 }} />
              <select value={adminNewOwner} onChange={(e) => setAdminNewOwner(e.target.value)}
                style={{ border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "8px 12px", fontSize: 13.5 }}>
                {TEAM_MEMBERS.map((n) => <option key={n} value={n}>{n}</option>)}
              </select>
              <button onClick={() => {
                if (!adminNewCustomerId.trim() || !adminNewName.trim()) return;
                addRegistryEntry(adminNewCustomerId, adminNewName, adminNewOwner);
                setAdminNewCustomerId(""); setAdminNewName("");
              }} style={{
                background: COLORS.textPrimary, color: "#fff", border: "none", borderRadius: 8, padding: "8px 16px", fontSize: 13.5, fontWeight: 600, cursor: "pointer",
              }}>추가</button>
            </div>

            <div style={{ fontSize: 12.5, color: COLORS.textMuted, marginBottom: 6 }}>등록된 계정 · 담당자 배정 ({teamRegistry.length}건)</div>
            <div style={{ display: "flex", flexDirection: "column", gap: 6, marginBottom: 12 }}>
              {teamRegistry.map((r, i) => (
                <div key={i} style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 13 }}>
                  <span style={{ flex: 1 }}>{r.name} ({r.customerId})</span>
                  <select value={r.owner} onChange={(e) => reassignRegistryOwner(i, e.target.value)}
                    style={{ border: `1px solid ${COLORS.border}`, borderRadius: 6, padding: "4px 8px", fontSize: 12.5 }}>
                    {TEAM_MEMBERS.map((n) => <option key={n} value={n}>{n}</option>)}
                  </select>
                  <button onClick={() => removeRegistryEntry(i)} style={{ background: "none", border: "none", color: COLORS.danger, cursor: "pointer", fontSize: 12.5 }}>삭제</button>
                </div>
              ))}
              {teamRegistry.length === 0 && <div style={{ fontSize: 12.5, color: COLORS.textMuted }}>아직 등록된 계정이 없습니다.</div>}
            </div>

            <button onClick={() => {
              const json = JSON.stringify(teamRegistry.map((r) => ({ customerId: Number(r.customerId) || r.customerId, name: r.name })), null, 2);
              if (navigator.clipboard) navigator.clipboard.writeText(json).catch(() => {});
              setAccountsJsonCopied(true);
              setTimeout(() => setAccountsJsonCopied(false), 2000);
            }} style={{
              display: "flex", alignItems: "center", gap: 6, fontSize: 13, fontWeight: 600,
              background: accountsJsonCopied ? COLORS.safe : COLORS.textPrimary, color: "#fff", border: "none", borderRadius: 8, padding: "8px 14px", cursor: "pointer",
            }}>{accountsJsonCopied ? <><Check size={14} /> 복사됨! accounts.json에 붙여넣으세요</> : <><Copy size={14} /> accounts.json 복사하기</>}</button>
          </div>
        )}

        {dataMode === "real" && !loadingReal && (
          <div style={{ background: COLORS.accentSoft, border: `1px solid ${COLORS.accent}33`, borderRadius: 10, padding: "10px 16px", fontSize: 13, color: COLORS.textSecondary, marginBottom: 18 }}>
            index.js에서 fields에 ctr·avgRnk·ccnt·convAmt를 추가하고 days를 30으로 늘려 재수집하면, 노출순위 추이·전환율·ROAS까지 전부 채워져요.
            아직 캠페인/그룹/키워드 상세 데이터는 수집 전이라, 종합 진단 리포트는 다음 단계 연동 이후 표시됩니다.
          </div>
        )}

        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(220px, 1fr))", gap: 14, marginBottom: 22 }}>
          <KpiCard label="평균 예산 소진율" value={kpis.avgPacing === null ? "예산 미설정" : pct(kpis.avgPacing)} tone={kpis.avgPacing !== null && kpis.avgPacing > 0.85 ? "warn" : "safe"} />
          <KpiCard label="위험 계정" value={`${kpis.dangerCount}건`} tone={kpis.dangerCount > 0 ? "danger" : "safe"} />
          <KpiCard label="누적 집행액 (전체)" value={won(kpis.totalSpend)} tone="neutral" />
        </div>

        <div style={{ display: "flex", gap: 10, marginBottom: 14, flexWrap: "wrap" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 8, background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "8px 12px", flex: "1 1 240px" }}>
            <Search size={16} color={COLORS.textMuted} />
            <input value={query} onChange={(e) => setQuery(e.target.value)} placeholder="광고주명 검색"
              style={{ border: "none", outline: "none", fontSize: 14, width: "100%", background: "transparent" }} />
          </div>
          <select value={sortKey} onChange={(e) => setSortKey(e.target.value)}
            style={{ border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "8px 12px", fontSize: 14, background: COLORS.surface }}>
            <option value="cost">소진 비용 큰 순</option>
            <option value="pacingGap">페이싱 이상 순</option>
            <option value="budget">예산 큰 순</option>
            <option value="name">이름순</option>
          </select>
        </div>

        {accounts.length === 0 ? (
          <div style={{ textAlign: "center", padding: "60px 20px", color: COLORS.textMuted, fontSize: 14 }}>
            {loadingReal ? "불러오는 중..." : "표시할 계정이 없습니다. 우측 상단에서 output.json을 업로드해주세요."}
          </div>
        ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
          {filtered.map(({ acc, cmp }) => {
            const meta = STATUS_META[acc.status];
            const isOpen = expandedId === acc.id;
            const periodSpend = cmp.current.cost;
            const pacingRatioNow = acc.budgetUnset ? 0 : periodSpend / acc.budget;

            return (
              <div key={acc.id} style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 12, overflow: "hidden" }}>
                <div onClick={() => setExpandedId(isOpen ? null : acc.id)}
                  style={{ display: "flex", alignItems: "center", gap: 18, padding: "14px 18px", cursor: "pointer", flexWrap: "wrap" }}>
                  <PacingGauge ratio={pacingRatioNow} unset={acc.budgetUnset} />
                  <div style={{ minWidth: 160 }}>
                    <div style={{ fontWeight: 600, fontSize: 15 }}>{acc.name}</div>
                    <div style={{ fontSize: 12.5, color: COLORS.textMuted }}>{acc.industry}</div>
                  </div>
                  <div style={{ minWidth: 170 }} className="font-mono" onClick={(e) => e.stopPropagation()}>
                    {acc.isReal ? (
                      <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                        <span style={{ fontSize: 13, color: COLORS.textSecondary }}>{won(periodSpend)} /</span>
                        <Pencil size={11} color={COLORS.textMuted} />
                        <input type="number" placeholder="목표예산" defaultValue={acc.budgetUnset ? "" : acc.budget}
                          onBlur={(e) => updateBudget(acc.customerId, Number(e.target.value) || 0)}
                          style={{ width: 90, fontSize: 12.5, border: `1px solid ${COLORS.border}`, borderRadius: 6, padding: "3px 6px", fontFamily: "'IBM Plex Mono', monospace" }} />
                      </div>
                    ) : (
                      <>
                        <div style={{ fontSize: 13, color: COLORS.textSecondary }}>{won(periodSpend)} <span style={{ color: COLORS.textMuted }}>/ {won(acc.budget)}</span></div>
                        <div style={{ fontSize: 11.5, color: acc.pacingGap > 0 ? COLORS.danger : COLORS.textMuted }}>진행 대비 {acc.pacingGap > 0 ? "+" : ""}{pct(acc.pacingGap)}</div>
                      </>
                    )}
                  </div>
                  <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                    <Sparkline data={acc.daily.slice(-14)} anomalyDay={acc.anomaly?.day} />
                    {acc.anomaly && (acc.anomaly.type === "spike" ? <TrendingUp size={16} color={COLORS.danger} /> : <TrendingDown size={16} color={COLORS.danger} />)}
                  </div>
                  <div style={{ marginLeft: "auto", display: "flex", alignItems: "center", gap: 12 }}>
                    <span style={{ display: "flex", alignItems: "center", gap: 6, background: meta.soft, color: meta.color, borderRadius: 999, padding: "5px 12px", fontSize: 12.5, fontWeight: 600 }}>
                      <meta.Icon size={13} /> {meta.label}
                    </span>
                    {isOpen ? <ChevronUp size={18} color={COLORS.textMuted} /> : <ChevronDown size={18} color={COLORS.textMuted} />}
                  </div>
                </div>

                {isOpen && (
                  <div style={{ borderTop: `1px solid ${COLORS.border}`, padding: "18px", background: "#FBFCFE" }}>
                    <div style={{ marginBottom: 16, display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 10 }}>
                      <PeriodPicker preset={getAccPeriod(acc.id).preset} customRange={getAccPeriod(acc.id).customRange}
                        onChangePreset={(key) => setAccPreset(acc.id, key)} onApplyCustomRange={(range) => setAccCustomRange(acc.id, range)} compact />
                      <button onClick={(e) => { e.stopPropagation(); handleExportAccountReport(acc); }} style={{
                        display: "flex", alignItems: "center", gap: 6, background: COLORS.textPrimary, color: "#fff",
                        border: "none", borderRadius: 8, padding: "8px 14px", fontSize: 13, fontWeight: 600, cursor: "pointer", whiteSpace: "nowrap",
                      }}><Download size={14} /> 이 계정 리포트 다운로드</button>
                    </div>
                    <div style={{ display: "grid", gridTemplateColumns: "1.4fr 1fr", gap: 20, alignItems: "start" }}>
                      <div>
                        <div style={{ fontSize: 12.5, color: COLORS.textMuted, marginBottom: 8, fontWeight: 500 }}>일별 집행 추이 (최근 {Math.min(30, acc.daily.length)}일)</div>
                        <div style={{ width: "100%", height: 170 }}>
                          <ResponsiveContainer>
                            <AreaChart data={acc.daily.slice(-30)} margin={{ top: 5, right: 10, left: 0, bottom: 0 }}>
                              <defs>
                                <linearGradient id={`grad-${acc.id}`} x1="0" y1="0" x2="0" y2="1">
                                  <stop offset="0%" stopColor={COLORS.accent} stopOpacity={0.35} />
                                  <stop offset="100%" stopColor={COLORS.accent} stopOpacity={0.02} />
                                </linearGradient>
                              </defs>
                              <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                              <XAxis dataKey="day" tick={{ fontSize: 10.5, fill: COLORS.textMuted }} axisLine={{ stroke: COLORS.border }} tickLine={false} minTickGap={20} />
                              <YAxis tick={{ fontSize: 11, fill: COLORS.textMuted }} axisLine={false} tickLine={false} tickFormatter={(v) => `${Math.round(v / 10000)}만`} />
                              <Tooltip formatter={(v) => won(v)} labelStyle={{ fontSize: 12 }} contentStyle={{ fontSize: 12, borderRadius: 8 }} />
                              <Area type="monotone" dataKey="cost" stroke={COLORS.accent} strokeWidth={2} fill={`url(#grad-${acc.id})`} />
                              {acc.anomaly && (
                                <ReferenceDot x={acc.anomaly.day} y={acc.daily.find((d) => d.day === acc.anomaly.day)?.cost} r={5} fill={COLORS.danger} stroke="#fff" strokeWidth={2} />
                              )}
                            </AreaChart>
                          </ResponsiveContainer>
                        </div>
                      </div>
                      <div>
                        <div style={{ fontSize: 12.5, color: COLORS.textMuted, marginBottom: 8, fontWeight: 500 }}>광고주 전달용 요약</div>
                        <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: 14, fontSize: 13.5, lineHeight: 1.6 }}>
                          {summarySentence(acc, cmp)}
                        </div>
                        <button onClick={(e) => { e.stopPropagation(); handleCopy(acc, cmp); }} style={{
                          marginTop: 10, display: "flex", alignItems: "center", gap: 6, fontSize: 13, fontWeight: 500,
                          background: copiedId === acc.id ? COLORS.safeSoft : COLORS.accentSoft,
                          color: copiedId === acc.id ? COLORS.safe : COLORS.accent,
                          border: "none", borderRadius: 8, padding: "8px 12px", cursor: "pointer",
                        }}>{copiedId === acc.id ? <><Check size={14} /> 복사됨</> : <><Copy size={14} /> 문구 복사하기</>}</button>
                      </div>
                    </div>

                    <div style={{ marginTop: 22 }}>
                      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 8, marginBottom: 10 }}>
                        <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                          <Signal size={15} color={COLORS.textSecondary} />
                          <span style={{ fontSize: 12.5, color: COLORS.textMuted, fontWeight: 500 }}>기간 비교 — {shortDate(cmp.curStart)}~{shortDate(cmp.curEnd)} vs {shortDate(cmp.prevStart)}~{shortDate(cmp.prevEnd)}</span>
                        </div>
                        <button onClick={(e) => { e.stopPropagation(); openPurchaseUpload(acc.id); }} style={{
                          display: "flex", alignItems: "center", gap: 6, fontSize: 12, fontWeight: 500,
                          background: acc.hasPurchaseData ? COLORS.safeSoft : COLORS.surface,
                          color: acc.hasPurchaseData ? COLORS.safe : COLORS.textSecondary,
                          border: `1px solid ${acc.hasPurchaseData ? COLORS.safe : COLORS.border}`,
                          borderRadius: 8, padding: "6px 10px", cursor: "pointer",
                        }}>
                          <FileSpreadsheet size={13} />
                          {acc.hasPurchaseData ? "구매완료 리포트 갱신" : "구매완료 리포트 업로드"}
                        </button>
                      </div>
                      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(130px, 1fr))", gap: 8 }}>
                        <CompareCard label="비용" cur={won(cmp.current.cost)} d={delta(cmp.current.cost, cmp.previous.cost)} higherBetter={false} />
                        <CompareCard label="노출" cur={num(cmp.current.impressions) + "회"} d={delta(cmp.current.impressions, cmp.previous.impressions)} />
                        <CompareCard label="클릭" cur={num(cmp.current.clicks) + "회"} d={delta(cmp.current.clicks, cmp.previous.clicks)} />
                        <CompareCard label="CTR" cur={cmp.current.ctr.toFixed(2) + "%"} d={delta(cmp.current.ctr, cmp.previous.ctr)} />
                        <CompareCard label="평균 CPC" cur={cmp.current.cpc != null ? won(Math.round(cmp.current.cpc)) : "—"} d={delta(cmp.current.cpc, cmp.previous.cpc)} higherBetter={false} />
                        {acc.hasConversionTracking && (
                          <>
                            <CompareCard label="총 전환수" cur={num(cmp.current.conversions) + "건"} d={delta(cmp.current.conversions, cmp.previous.conversions)} />
                            <CompareCard label="총 ROAS" cur={cmp.current.roas.toFixed(0) + "%"} d={delta(cmp.current.roas, cmp.previous.roas)} />
                          </>
                        )}
                        {acc.hasPurchaseData && (
                          <>
                            <CompareCard label="구매완료 전환수" cur={num(cmp.current.purchaseCnt) + "건"} d={delta(cmp.current.purchaseCnt, cmp.previous.purchaseCnt)} />
                            <CompareCard label="구매완료 ROAS" cur={cmp.current.purchaseRoas.toFixed(0) + "%"} d={delta(cmp.current.purchaseRoas, cmp.previous.purchaseRoas)} />
                          </>
                        )}
                      </div>
                      {!acc.hasConversionTracking ? (
                        <div style={{ display: "flex", alignItems: "flex-start", gap: 6, marginTop: 8, fontSize: 12, color: COLORS.textMuted }}>
                          <Info size={13} style={{ marginTop: 1, flexShrink: 0 }} />
                          <span>이 계정은 전환 데이터가 확인되지 않아요. 전환수·ROAS 대신 노출·클릭·CTR 등 트래픽 지표를 기준으로 성과를 분석하고 있어요.</span>
                        </div>
                      ) : !acc.hasPurchaseData && (
                        <div style={{ display: "flex", alignItems: "flex-start", gap: 6, marginTop: 8, fontSize: 12, color: COLORS.textMuted }}>
                          <Info size={13} style={{ marginTop: 1, flexShrink: 0 }} />
                          <span>위 "전환수/ROAS"는 구매완료·장바구니 등 설정된 모든 전환유형의 합계예요. 구매완료만 따로 보려면 검색광고 시스템 → 보고서 → 다차원보고서 → 전환에서 엑셀로 다운받아 업로드해주세요.</span>
                        </div>
                      )}
                    </div>

                    <div style={{ marginTop: 22 }}>
                      <div style={{ display: "flex", alignItems: "center", gap: 6, marginBottom: 8 }}>
                        <Target size={15} color={COLORS.textSecondary} />
                        <span style={{ fontSize: 12.5, color: COLORS.textMuted, fontWeight: 500 }}>평균 노출순위 추이 (낮을수록 상위 노출)</span>
                      </div>
                      <div style={{ width: "100%", height: 130 }}>
                        <ResponsiveContainer>
                          <LineChart data={acc.daily.slice(-30).filter((d) => d.avgRank != null)} margin={{ top: 5, right: 10, left: 0, bottom: 0 }}>
                            <CartesianGrid strokeDasharray="3 3" stroke={COLORS.border} />
                            <XAxis dataKey="day" tick={{ fontSize: 10.5, fill: COLORS.textMuted }} axisLine={{ stroke: COLORS.border }} tickLine={false} minTickGap={20} />
                            <YAxis reversed domain={[1, "dataMax + 2"]} tick={{ fontSize: 11, fill: COLORS.textMuted }} axisLine={false} tickLine={false} />
                            <Tooltip formatter={(v) => `${v}위`} contentStyle={{ fontSize: 12, borderRadius: 8 }} />
                            <Line type="monotone" dataKey="avgRank" stroke={COLORS.purple} strokeWidth={2} dot={false} />
                          </LineChart>
                        </ResponsiveContainer>
                      </div>
                    </div>

                    <div style={{ marginTop: 22 }}>
                      <div style={{ display: "flex", alignItems: "center", gap: 6, marginBottom: 10 }}>
                        <ListTree size={15} color={COLORS.textSecondary} />
                        <span style={{ fontSize: 12.5, color: COLORS.textMuted, fontWeight: 500 }}>
                          기간 비교 리포트 — 캠페인 → 그룹 → 키워드 ({shortDate(cmp.curStart)}~{shortDate(cmp.curEnd)} vs {shortDate(cmp.prevStart)}~{shortDate(cmp.prevEnd)})
                        </span>
                      </div>
                      {!acc.hasStructure ? (
                        <div style={{ fontSize: 13.5, color: COLORS.textMuted, padding: "10px 2px" }}>
                          {acc.isReal
                            ? "캠페인·그룹·키워드 데이터가 아직 수집되지 않았습니다. index-structure.js 실행 후 다시 확인해주세요."
                            : "표시할 구조 데이터가 없습니다."}
                        </div>
                      ) : (
                        <ComparisonExplorer
                          acc={acc}
                          presetDays={getAccPresetDays(acc.id)}
                          customRange={getAccPeriod(acc.id).customRange}
                          drillState={drill[acc.id] || {}}
                          setDrillState={(next) => setDrill((p) => ({ ...p, [acc.id]: next }))}
                        />
                      )}
                    </div>
                  </div>
                )}
              </div>
            );
          })}
        </div>
        )}
      </div>
      </>
      )}
    </div>
  );
}

function CompareCard({ label, cur, d, higherBetter = true }) {
  return (
    <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "10px 12px" }}>
      <div style={{ fontSize: 11.5, color: COLORS.textMuted, marginBottom: 4 }}>{label}</div>
      <div style={{ fontSize: 14.5, fontWeight: 600 }}>{cur}</div>
      <div style={{ marginTop: 3 }}><DeltaTag d={d} higherBetter={higherBetter} /></div>
    </div>
  );
}

function PeriodPicker({ preset, customRange, onChangePreset, onApplyCustomRange, compact }) {
  const [startDraft, setStartDraft] = useState(customRange?.start || "");
  const [endDraft, setEndDraft] = useState(customRange?.end || "");
  return (
    <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }} onClick={(e) => e.stopPropagation()}>
      {!compact && <span style={{ fontSize: 12.5, color: COLORS.textMuted, marginRight: 2 }}>비교 기간</span>}
      {PERIOD_PRESETS.map((p) => (
        <button key={p.key} onClick={() => onChangePreset(p.key)} style={{
          fontSize: 13, fontWeight: 600, padding: "7px 14px", borderRadius: 999,
          border: `1px solid ${!customRange && preset === p.key ? COLORS.purple : COLORS.border}`,
          background: !customRange && preset === p.key ? COLORS.purpleSoft : COLORS.surface,
          color: !customRange && preset === p.key ? COLORS.purple : COLORS.textSecondary, cursor: "pointer",
        }}>{p.label} 비교</button>
      ))}
      <div style={{ display: "flex", alignItems: "center", gap: 6, padding: "4px 10px", borderRadius: 999, border: `1px solid ${customRange ? COLORS.purple : COLORS.border}`, background: customRange ? COLORS.purpleSoft : COLORS.surface }}>
        <input type="date" value={startDraft} onChange={(e) => setStartDraft(e.target.value)}
          style={{ border: "none", background: "transparent", fontSize: 12.5, width: 124, padding: 0, color: customRange ? COLORS.purple : COLORS.textSecondary }} />
        <span style={{ fontSize: 12, color: COLORS.textMuted }}>~</span>
        <input type="date" value={endDraft} onChange={(e) => setEndDraft(e.target.value)}
          style={{ border: "none", background: "transparent", fontSize: 12.5, width: 124, padding: 0, color: customRange ? COLORS.purple : COLORS.textSecondary }} />
        <button onClick={() => { if (startDraft && endDraft) onApplyCustomRange({ start: startDraft, end: endDraft }); }} style={{
          fontSize: 12.5, fontWeight: 600, color: COLORS.purple, background: "none", border: "none", cursor: "pointer", padding: "0 2px",
        }}>기간 적용</button>
      </div>
    </div>
  );
}

// raw daily rows(구조 데이터의 dateStart 기반)에 대해 프리셋/커스텀 기간 비교를 계산 (그룹/키워드/캠페인 공통)
function cmpFromRawDaily(rawRows, presetDays, customRange) {
  const rows = dailyRowsFromRaw(rawRows);
  if (rows.length === 0) return null;
  return customRange && customRange.start && customRange.end
    ? computeComparisonByRange(rows, customRange.start, customRange.end)
    : computeComparison(rows, presetDays);
}

// 캠페인/그룹/키워드별 "이번 기간 vs 직전 기간" 비교 행 목록 (화면과 엑셀 리포트가 공유)
function buildCampaignRows(acc, presetDays, customRange) {
  return (acc.structureCampaigns || []).map((c) => {
    const rawCampDaily = acc.campaignDaily ? acc.campaignDaily[c.id] : null;
    const cmp = rawCampDaily && rawCampDaily.length > 0
      ? (customRange && customRange.start && customRange.end
          ? computeComparisonByRange(rawCampDaily, customRange.start, customRange.end)
          : computeComparison(rawCampDaily, presetDays))
      : null;
    const cur = cmp ? cmp.current : aggregateKeywordStats(groupAllKeywords(c));
    return { name: c.name, groupCount: c.groups?.length || 0, cur, cmp };
  }).sort((a, b) => b.cur.cost - a.cur.cost);
}

function buildGroupRows(acc, presetDays, customRange) {
  const rows = [];
  (acc.structureCampaigns || []).forEach((c) => {
    (c.groups || []).forEach((g) => {
      const agg = aggregateKeywordStats(g.keywords);
      const cmp = cmpFromRawDaily(g.daily, presetDays, customRange);
      const cur = cmp ? cmp.current : agg;
      if (cur.cost > 0 || (g.keywords && g.keywords.length > 0)) {
        rows.push({ campaign: c.name, name: g.name, cur, cmp });
      }
    });
  });
  return rows.sort((a, b) => b.cur.cost - a.cur.cost);
}

function buildKeywordRows(acc, presetDays, customRange) {
  const rows = [];
  (acc.structureCampaigns || []).forEach((c) => {
    (c.groups || []).forEach((g) => {
      (g.keywords || []).forEach((kw) => {
        if (!kw.daily) return; // 비용/전환 상위라 기간 비교가 가능한 키워드만
        const s = kw.stats || {};
        const impressions = s.impCnt || 0, clicks = s.clkCnt || 0;
        const cur = {
          cost: s.salesAmt || 0, impressions, clicks,
          ctr: impressions > 0 ? (clicks / impressions) * 100 : 0,
          cpc: clicks > 0 ? (s.salesAmt || 0) / clicks : null,
          conversions: s.ccnt || 0, avgRank: s.avgRnk != null ? +Number(s.avgRnk).toFixed(1) : null,
        };
        const cmp = cmpFromRawDaily(kw.daily, presetDays, customRange);
        rows.push({ campaign: c.name, group: g.name, keyword: kw.keyword, matchType: kw.matchType, bidAmt: kw.bidAmt, cur, cmp });
      });
    });
  });
  return rows.sort((a, b) => b.cur.cost - a.cur.cost);
}

function KpiCard({ label, value, tone }) {
  const toneColor = tone === "danger" ? COLORS.danger : tone === "warn" ? COLORS.warn : tone === "safe" ? COLORS.accent : COLORS.textPrimary;
  return (
    <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 12, padding: "16px 18px" }}>
      <div style={{ fontSize: 12.5, color: COLORS.textMuted, marginBottom: 6 }}>{label}</div>
      <div className="font-display" style={{ fontSize: 22, fontWeight: 700, color: toneColor }}>{value}</div>
    </div>
  );
}

function Breadcrumb({ items }) {
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 6, marginBottom: 10, flexWrap: "wrap" }} onClick={(e) => e.stopPropagation()}>
      {items.map((it, i) => (
        <span key={i} style={{ display: "flex", alignItems: "center", gap: 6 }}>
          {i > 0 && <span style={{ color: COLORS.textMuted, fontSize: 12 }}>›</span>}
          {it.onClick ? (
            <button onClick={it.onClick} style={{ background: "none", border: "none", color: COLORS.accent, cursor: "pointer", fontSize: 12.5, fontWeight: 600, padding: 0 }}>
              {it.label}
            </button>
          ) : (
            <span style={{ fontSize: 12.5, fontWeight: 600, color: COLORS.textPrimary }}>{it.label}</span>
          )}
        </span>
      ))}
    </div>
  );
}

// 지표 하나의 증감률 텍스트 + 색상
// Excel 셀서식(numFmt)만으로 색상까지 입히는 헬퍼 — 커뮤니티판 xlsx에서도 항상 지원되는 기능
const FMT_WON = '#,##0"원"';
const FMT_CNT = (unit) => `#,##0"${unit}"`;
const FMT_PCT2 = '0.00"%"';
const FMT_RANK = '0.0"위"';
const FMT_DELTA_PCT = '[Green]+0.0%;[Red]-0.0%;[Black]0.0%';
const FMT_DELTA_ABS = (suffix) => `[Green]+0.0"${suffix}";[Red]-0.0"${suffix}";[Black]0.0"${suffix}"`;

function excelPctDelta(cur, prev) {
  if (prev === null || prev === undefined || prev === 0 || cur === null || cur === undefined) {
    return { value: (cur === 0 || cur == null) ? "—" : "신규", fmt: null };
  }
  return { value: (cur - prev) / Math.abs(prev), fmt: FMT_DELTA_PCT };
}
function excelAbsDelta(cur, prev, suffix) {
  if (prev === null || prev === undefined || cur === null || cur === undefined) return { value: "—", fmt: null };
  return { value: cur - prev, fmt: FMT_DELTA_ABS(suffix) };
}
function setFmt(ws, r, c, fmt) {
  const addr = XLSX.utils.encode_cell({ r, c });
  if (ws[addr] && fmt) ws[addr].z = fmt;
}
// 참고: 헤더 배경색/굵게 같은 cell.s 스타일은 무료판 xlsx 라이브러리가 저장 시 그대로 버려서(검증 완료)
// 여기서는 시도하지 않아요. 색상 표현은 위 FMT_* 조건부 숫자서식(numFmt)만으로 처리합니다 — 이건 실제로 저장돼요.

function deltaCell(cur, prev) {
  if (cur === null || cur === undefined) return { text: "—", color: COLORS.textMuted };
  if (prev === null || prev === undefined || prev === 0) {
    if (cur === 0 || cur == null) return { text: "—", color: COLORS.textMuted };
    return { text: "신규", color: COLORS.textMuted };
  }
  const pct = ((cur - prev) / Math.abs(prev)) * 100;
  const sign = pct > 0 ? "+" : "";
  const color = pct > 0 ? COLORS.safe : pct < 0 ? COLORS.danger : COLORS.textMuted;
  return { text: `${sign}${pct.toFixed(1)}%`, color };
}
function deltaCellAbs(cur, prev, unit) {
  if (prev === null || prev === undefined || cur === null || cur === undefined) return { text: "—", color: COLORS.textMuted };
  const diff = cur - prev;
  const sign = diff > 0 ? "+" : "";
  const color = diff > 0 ? COLORS.safe : diff < 0 ? COLORS.danger : COLORS.textMuted;
  return { text: `${sign}${diff.toFixed(1)}${unit}`, color };
}

// 지표 변화를 글로 풀어 설명하는 한 줄 안내 문구 (추천/조언이 아니라 무슨 일이 있었는지 서술만 함)
function narrateChange(cur, cmp, hasConv) {
  if (!cmp) return "직전 기간과 비교할 데이터가 없어요 (최근 30일 누적 기준 수치예요).";
  const prev = cmp.previous;
  const bits = [];

  function pctPhrase(curV, prevV, label) {
    if (prevV === null || prevV === undefined || prevV === 0 || curV === null || curV === undefined) return null;
    const p = ((curV - prevV) / Math.abs(prevV)) * 100;
    if (Math.abs(p) < 0.5) return `${label} 큰 변화 없음`;
    return `${label} ${Math.abs(p).toFixed(1)}% ${p > 0 ? "증가" : "감소"}`;
  }

  const costPhrase = pctPhrase(cur.cost, prev.cost, "비용은");
  if (costPhrase) bits.push(costPhrase);
  const impPhrase = pctPhrase(cur.impressions, prev.impressions, "노출은");
  if (impPhrase) bits.push(impPhrase);
  const clickPhrase = pctPhrase(cur.clicks, prev.clicks, "클릭은");
  if (clickPhrase) bits.push(clickPhrase);

  if (prev.ctr !== null && prev.ctr !== undefined) {
    const diff = cur.ctr - prev.ctr;
    if (Math.abs(diff) >= 0.05) bits.push(`CTR은 ${Math.abs(diff).toFixed(1)}%p ${diff > 0 ? "상승" : "하락"}`);
  }
  if (hasConv) {
    const convPhrase = pctPhrase(cur.conversions, prev.conversions, "전환은");
    if (convPhrase) bits.push(convPhrase);
  }
  if (cur.avgRank != null && prev.avgRank != null) {
    const diff = cur.avgRank - prev.avgRank;
    if (Math.abs(diff) >= 0.1) bits.push(`평균순위는 ${Math.abs(diff).toFixed(1)}위 ${diff < 0 ? "상승" : "하락"}`);
  }

  if (bits.length === 0) return "직전 기간과 비교해 뚜렷한 변화가 없어요.";
  return bits.map((b, i) => (i === bits.length - 1 ? `${b}했어요.` : `${b}했고, `)).join("");
}

// 기간 비교 리포트: 캠페인 → 그룹 → 키워드 3단 드릴다운 (추천/목표 없이 순수 비교 데이터만 표시)
function ComparisonExplorer({ acc, presetDays, customRange, drillState, setDrillState }) {
  const campaigns = acc.structureCampaigns || [];
  const campId = drillState.campaignId;
  const groupId = drillState.groupId;
  const camp = campId ? campaigns.find((c) => c.id === campId) : null;
  const grp = camp && groupId ? (camp.groups || []).find((g) => g.id === groupId) : null;
  const hasConv = acc.hasConversionTracking;

  function cmpFromDailyRows(rawRows) {
    return cmpFromRawDaily(rawRows, presetDays, customRange);
  }

  const gridTemplate = hasConv
    ? "minmax(180px,2fr) 110px 100px 75px 65px 85px 75px 85px"
    : "minmax(180px,2fr) 110px 100px 75px 65px 85px 85px";

  function HeaderRow() {
    return (
      <div style={{ display: "grid", gridTemplateColumns: gridTemplate, gap: 6, padding: "0 14px", marginBottom: 4, fontSize: 11, color: COLORS.textMuted, fontWeight: 600 }}>
        <span>이름</span>
        <span style={{ textAlign: "right" }}>비용</span>
        <span style={{ textAlign: "right" }}>노출</span>
        <span style={{ textAlign: "right" }}>클릭</span>
        <span style={{ textAlign: "right" }}>CTR</span>
        <span style={{ textAlign: "right" }}>평균 CPC</span>
        {hasConv && <span style={{ textAlign: "right" }}>전환</span>}
        <span style={{ textAlign: "right" }}>평균순위</span>
      </div>
    );
  }

  // 현재/이전 값 + 증감을 한 줄에 표시하는 공용 행
  function CompareRow({ name, sub, cur, cmp, onClick, warnBorder }) {
    const d = cmp
      ? {
          cost: deltaCell(cur.cost, cmp.previous.cost),
          impressions: deltaCell(cur.impressions, cmp.previous.impressions),
          clicks: deltaCell(cur.clicks, cmp.previous.clicks),
          ctr: deltaCellAbs(cur.ctr, cmp.previous.ctr, "%p"),
          cpc: deltaCell(cur.cpc, cmp.previous.cpc),
          conversions: deltaCell(cur.conversions, cmp.previous.conversions),
          avgRank: cur.avgRank != null && cmp.previous.avgRank != null ? deltaCellAbs(cur.avgRank, cmp.previous.avgRank, "위") : null,
        }
      : null;
    return (
      <div style={{ background: COLORS.surface, border: `1px solid ${warnBorder || COLORS.border}`, borderRadius: 8, padding: "8px 14px", cursor: onClick ? "pointer" : "default" }}
        onClick={onClick}>
        <div style={{ display: "grid", gridTemplateColumns: gridTemplate, gap: 6, alignItems: "center", fontSize: 13 }}>
          <span style={{ fontWeight: 600, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={name}>
            {name} {sub && <span style={{ fontSize: 11, color: COLORS.textMuted, fontWeight: 400 }}>{sub}</span>}
          </span>
          <span style={{ textAlign: "right" }}>{won(cur.cost)}</span>
          <span style={{ textAlign: "right" }}>{num(cur.impressions)}</span>
          <span style={{ textAlign: "right" }}>{num(cur.clicks)}</span>
          <span style={{ textAlign: "right" }}>{cur.ctr.toFixed(2)}%</span>
          <span style={{ textAlign: "right" }}>{cur.cpc != null ? won(Math.round(cur.cpc)) : "—"}</span>
          {hasConv && <span style={{ textAlign: "right" }}>{num(cur.conversions)}</span>}
          <span style={{ textAlign: "right" }}>{cur.avgRank != null ? `${Number(cur.avgRank).toFixed(1)}위` : "—"}</span>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: gridTemplate, gap: 6, marginTop: 2, fontSize: 11 }}>
          <span></span>
          {d ? (
            <>
              <span style={{ textAlign: "right", color: d.cost.color }}>{d.cost.text}</span>
              <span style={{ textAlign: "right", color: d.impressions.color }}>{d.impressions.text}</span>
              <span style={{ textAlign: "right", color: d.clicks.color }}>{d.clicks.text}</span>
              <span style={{ textAlign: "right", color: d.ctr.color }}>{d.ctr.text}</span>
              <span style={{ textAlign: "right", color: d.cpc.color }}>{d.cpc.text}</span>
              {hasConv && <span style={{ textAlign: "right", color: d.conversions.color }}>{d.conversions.text}</span>}
              <span style={{ textAlign: "right", color: d.avgRank ? d.avgRank.color : COLORS.textMuted }}>{d.avgRank ? d.avgRank.text : "—"}</span>
            </>
          ) : (
            <span style={{ gridColumn: `2 / -1`, textAlign: "right", color: COLORS.textMuted }}>직전 기간 비교 데이터 없음 (최근 30일 누적 기준)</span>
          )}
        </div>
        <div style={{ display: "flex", alignItems: "flex-start", gap: 5, marginTop: 6, fontSize: 12, color: COLORS.textSecondary }}>
          <Info size={12} style={{ marginTop: 1.5, flexShrink: 0, color: COLORS.textMuted }} />
          <span>{narrateChange(cur, cmp, hasConv)}</span>
        </div>
      </div>
    );
  }

  // ---- 키워드 목록 (그룹 선택됨) ----
  if (camp && grp) {
    const keywords = [...(grp.keywords || [])].sort((a, b) => (b.stats?.salesAmt || 0) - (a.stats?.salesAmt || 0));
    return (
      <div>
        <Breadcrumb items={[
          { label: "전체 캠페인", onClick: () => setDrillState({}) },
          { label: camp.name, onClick: () => setDrillState({ campaignId: camp.id }) },
          { label: grp.name },
        ]} />
        <HeaderRow />
        <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
          {keywords.map((kw) => {
            const s = kw.stats || {};
            const impressions = s.impCnt || 0, clicks = s.clkCnt || 0;
            const cur = {
              cost: s.salesAmt || 0, impressions, clicks,
              ctr: impressions > 0 ? (clicks / impressions) * 100 : 0,
              cpc: clicks > 0 ? (s.salesAmt || 0) / clicks : null,
              conversions: s.ccnt || 0, avgRank: s.avgRnk != null ? +Number(s.avgRnk).toFixed(1) : null,
            };
            const cmp = kw.daily ? cmpFromDailyRows(kw.daily) : null;
            const subParts = [];
            if (kw.matchType) subParts.push(`(${kw.matchType})`);
            if (kw.bidAmt != null) subParts.push(`입찰가 ${won(kw.bidAmt)}`);
            return (
              <CompareRow key={kw.nccKeywordId || kw.keyword}
                name={kw.keyword} sub={subParts.join(" · ")}
                cur={cur} cmp={cmp} />
            );
          })}
          {keywords.length === 0 && (
            <div style={{ fontSize: 13, color: COLORS.textMuted, padding: "0 14px" }}>이 그룹에는 실적이 있는 키워드가 없습니다.</div>
          )}
        </div>
        <div style={{ fontSize: 11.5, color: COLORS.textMuted, marginTop: 8, padding: "0 2px" }}>
          비용·전환 상위 키워드만 기간 비교가 표시돼요. 나머지는 최근 30일 누적 값만 보여드려요.
        </div>
      </div>
    );
  }

  // ---- 그룹 목록 (캠페인 선택됨) ----
  if (camp) {
    const groupsWithCmp = (camp.groups || []).map((g) => {
      const agg = aggregateKeywordStats(g.keywords);
      const cmp = cmpFromDailyRows(g.daily);
      const cur = cmp ? cmp.current : agg;
      return { g, cur, cmp };
    }).sort((a, b) => b.cur.cost - a.cur.cost);
    return (
      <div>
        <Breadcrumb items={[
          { label: "전체 캠페인", onClick: () => setDrillState({}) },
          { label: camp.name },
        ]} />
        <HeaderRow />
        <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
          {groupsWithCmp.map(({ g, cur, cmp }) => (
            <CompareRow key={g.id} name={g.name} sub={`키워드 ${g.keywords?.length || 0}개`}
              cur={cur} cmp={cmp} onClick={() => setDrillState({ campaignId: camp.id, groupId: g.id })} />
          ))}
          {(!camp.groups || camp.groups.length === 0) && (
            <div style={{ fontSize: 13, color: COLORS.textMuted, padding: "0 14px" }}>이 캠페인에는 아직 수집된 그룹이 없습니다.</div>
          )}
        </div>
      </div>
    );
  }

  // ---- 캠페인 목록 (최상위) ----
  const campaignsWithCmp = campaigns.map((c) => {
    const rawCampDaily = acc.campaignDaily ? acc.campaignDaily[c.id] : null;
    const cmp = rawCampDaily && rawCampDaily.length > 0
      ? (customRange && customRange.start && customRange.end
          ? computeComparisonByRange(rawCampDaily, customRange.start, customRange.end)
          : computeComparison(rawCampDaily, presetDays))
      : null;
    const cur = cmp ? cmp.current : aggregateKeywordStats(groupAllKeywords(c));
    return { c, cur, cmp };
  }).sort((a, b) => b.cur.cost - a.cur.cost);

  return (
    <div>
      <HeaderRow />
      <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
        {campaignsWithCmp.map(({ c, cur, cmp }) => (
          <CompareRow key={c.id} name={c.name} sub={`그룹 ${c.groups?.length || 0}개`}
            cur={cur} cmp={cmp} onClick={() => setDrillState({ campaignId: c.id })} />
        ))}
        {campaigns.length === 0 && (
          <div style={{ fontSize: 13.5, color: COLORS.textMuted, padding: "0 14px" }}>캠페인 구조 데이터가 아직 없습니다.</div>
        )}
      </div>
    </div>
  );
}

