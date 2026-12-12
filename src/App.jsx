import { useState, useMemo, useRef, useEffect } from "react";
import * as XLSX from "xlsx";
import { onAuthStateChanged, signInWithPopup, signOut } from "firebase/auth";
import { doc, getDoc, setDoc } from "firebase/firestore";
import { auth, googleProvider, db } from "./firebase";

const POSITIONS = ["GK","CB","LB","RB","CDM","CM","CAM","LW","RW","ST"];

const POSITION_PROFILES = {
  GK:  {agility:0.9,balance:0.8,jumping:0.9,strength:0.7,composure:0.8,decisions:0.8,heading:0.6},
  CB:  {heading:0.9,strength:0.9,jumping:0.8,pace:0.6,composure:0.8,decisions:0.8,aggression:0.7},
  LB:  {pace:0.9,acceleration:0.8,crossing:0.8,stamina:0.8,agility:0.7,teamwork:0.8,workRate:0.8},
  RB:  {pace:0.9,acceleration:0.8,crossing:0.8,stamina:0.8,agility:0.7,teamwork:0.8,workRate:0.8},
  CDM: {strength:0.8,stamina:0.9,workRate:0.9,teamwork:0.8,composure:0.8,decisions:0.8,passing:0.7,aggression:0.7},
  CM:  {passing:0.9,vision:0.9,decisions:0.8,workRate:0.8,teamwork:0.8,stamina:0.8,technique:0.7,firstTouch:0.7},
  CAM: {vision:0.9,passing:0.8,technique:0.9,dribbling:0.8,decisions:0.8,firstTouch:0.8,composure:0.7},
  LW:  {pace:0.9,acceleration:0.9,dribbling:0.9,crossing:0.8,technique:0.8,agility:0.8,finishing:0.6},
  RW:  {pace:0.9,acceleration:0.9,dribbling:0.9,crossing:0.8,technique:0.8,agility:0.8,finishing:0.6},
  ST:  {finishing:0.95,composure:0.9,pace:0.8,acceleration:0.8,heading:0.8,strength:0.7,longShots:0.7,technique:0.6},
};
function defaultPosWeights(key){
  const r = {};
  Object.entries(POSITION_PROFILES).forEach(([pos, weights]) => { if(weights[key]!=null) r[pos]=weights[key]; });
  return r;
}
function calcPositionFits(attrs, abilities){
  const result = {};
  POSITIONS.forEach(pos => {
    let total = 0, wSum = 0;
    abilities.forEach(ab => {
      const w = ab.posWeights?.[pos];
      if(!w) return;
      const s = abScore(ab, attrs?.[ab.key]);
      if(s !== null){ total += s * w; wSum += w * 100; }
    });
    result[pos] = wSum > 0 ? Math.round(total / wSum * 100) : 0;
  });
  return result;
}

const ATTRS = {
  기술:[{k:"dribbling",l:"드리블"},{k:"passing",l:"패스"},{k:"finishing",l:"결정력"},{k:"technique",l:"테크닉"},{k:"crossing",l:"크로스"},{k:"longShots",l:"중거리슛"},{k:"heading",l:"헤딩"},{k:"firstTouch",l:"볼트래핑"}],
  신체:[{k:"pace",l:"속도"},{k:"acceleration",l:"가속"},{k:"strength",l:"피지컬"},{k:"stamina",l:"체력"},{k:"jumping",l:"점프"},{k:"agility",l:"민첩성"},{k:"balance",l:"균형감"}],
  정신:[{k:"vision",l:"비전"},{k:"decisions",l:"판단력"},{k:"composure",l:"침착함"},{k:"leadership",l:"리더십"},{k:"workRate",l:"활동량"},{k:"teamwork",l:"팀워크"},{k:"aggression",l:"투지"}],
};

// ── 사용자 편집 가능한 능력치 스키마 (그룹 + 능력치) ──
// 위 ATTRS를 기본 스키마의 씨앗으로 사용한다. 각 능력치의 key는 불변(이름 바꿔도 유지) → 선수 데이터 안전.
const DEFAULT_GROUP_META = [["기술","g_tech"],["신체","g_phys"],["정신","g_ment"]];
const DEFAULT_GROUPS = DEFAULT_GROUP_META.map(([name,id]) => ({ id, name }));
const DEFAULT_ABILITIES = DEFAULT_GROUP_META.flatMap(([name,id]) =>
  ATTRS[name].map(a => ({ key:a.k, label:a.l, group:id, unit:"", direction:"high", min:0, max:100, posWeights:defaultPosWeights(a.k) }))
);
// 레이더 기본 축(FM식 자유 구성) — 각 축은 이름 + 포함할 능력치 key 목록. 사용자가 편집 가능.
const DEFAULT_RADAR = [
  { id:"r_tech", label:"기술", keys:["dribbling","passing","technique","firstTouch"] },
  { id:"r_phys", label:"신체", keys:["pace","acceleration","strength","stamina"] },
  { id:"r_ment", label:"정신", keys:["vision","decisions","composure","leadership"] },
  { id:"r_att",  label:"공격", keys:["finishing","longShots","crossing","heading"] },
  { id:"r_def",  label:"수비", keys:["strength","jumping","decisions","aggression"] },
  { id:"r_cre",  label:"창의", keys:["vision","passing","technique","firstTouch"] },
];
const DEFAULT_SCHEMA = { groups: DEFAULT_GROUPS, abilities: DEFAULT_ABILITIES, radar: DEFAULT_RADAR };
const ALL_ATTR_KEYS = DEFAULT_ABILITIES.map(a => a.key);

// 모션탭 훈련 종류 기본값 (직렬화 가능 — formula 대신 minVal/maxVal 사용)
// dir="low": score = (maxVal-v)/(maxVal-minVal)*100, dir="high": (v-minVal)/(maxVal-minVal)*100
const DEFAULT_MT_TYPES = [
  { label:"수비 반응훈련",         col:"반응시간(평균)", unit:"초", dir:"low",  minVal:1.5, maxVal:4.5 },
  { label:"지그재그 드리블",        col:"반응시간(평균)", unit:"초", dir:"low",  minVal:2.0, maxVal:10.0 },
  { label:"10m 왕복 스프린트",      col:"반응시간(평균)", unit:"초", dir:"low",  minVal:1.5, maxVal:5.0 },
  { label:"4면 반응 패스 턴 훈련",  col:"운동 터치수",    unit:"회", dir:"high", minVal:20,  maxVal:60 },
];
function mtScore(mt, v){
  if(mt.maxVal === mt.minVal) return 50;
  if(mt.dir === "low") return Math.max(0,Math.min(100,Math.round((mt.maxVal-v)/(mt.maxVal-mt.minVal)*100)));
  return Math.max(0,Math.min(100,Math.round((v-mt.minVal)/(mt.maxVal-mt.minVal)*100)));
}
const DEFAULT_MT_MAP = {
  "수비 반응훈련":           "decisions",
  "지그재그 드리블":          "agility",
  "10m 왕복 스프린트":        "acceleration",
  "4면 반응 패스 턴 훈련":    "passing",
};

// 훈련 카탈로그 기본값 (groupId → 훈련 항목 목록)
const DEFAULT_TRAINING_CATALOG = {
  g_tech: ["콘 드리블 코스", "짧은 패스 벽패스 드릴", "1:1 슈팅 마무리", "볼 컨트롤 트래핑"],
  g_phys: ["인터벌 러닝", "래더 민첩성 훈련", "플라이오메트릭 점프", "코어 근력 서킷"],
  g_ment: ["소그룹 전술 게임", "압박 상황 의사결정 드릴", "팀 커뮤니케이션 세션", "루틴·심호흡 멘탈 루틴"],
};

// 능력치 추가/편집 시 고를 수 있는 단위 프리셋 ("" = 0~100 점수형)
const UNIT_PRESETS = ["", "회", "초", "분", "kg", "m", "cm", "점", "%", "골", "개"];

// 값(raw) → 0~100 정규화 점수. 방향(높을수록/낮을수록 좋음)과 기준범위(min~max)를 반영. 값 없으면 null.
function abScore(ab, raw){
  if(raw===null || raw===undefined || raw==="") return null;
  const n = Number(raw); if(Number.isNaN(n)) return null;
  const min = Number(ab?.min ?? 0), max = Number(ab?.max ?? 100), dir = ab?.direction || "high";
  if(max === min) return 50;
  let s = (n - min) / (max - min) * 100;
  if(dir === "low") s = 100 - s;
  return Math.max(0, Math.min(100, Math.round(s)));
}
// 종합 점수(OVR) = 값이 있는 모든 능력치의 정규화 점수 평균
function ovrFrom(attrs, abilities){
  if(!abilities || !abilities.length) return 0;
  const ss = abilities.map(ab => abScore(ab, attrs?.[ab.key])).filter(s => s!=null);
  return ss.length ? Math.round(ss.reduce((a,b)=>a+b,0)/ss.length) : 0;
}
// 그룹 평균 정규화 점수 (레이더/개요용)
function groupScore(groupId, attrs, abilities){
  const abs = abilities.filter(a => a.group === groupId);
  const ss = abs.map(ab => abScore(ab, attrs?.[ab.key])).filter(s => s!=null);
  return ss.length ? Math.round(ss.reduce((a,b)=>a+b,0)/ss.length) : 0;
}
// 표시용 값 문자열: "12회", "8.5초", "65"
function fmtVal(ab, raw){
  if(raw===null || raw===undefined || raw==="") return "-";
  return ab?.unit ? `${raw}${ab.unit}` : `${raw}`;
}
// 저장/불러온 스키마를 최신 형태로 보정(누락 필드 기본값 채움). 손상 시 기본 스키마로 폴백.
function normalizeSchema(s){
  if(!s || !Array.isArray(s.groups) || !Array.isArray(s.abilities) || !s.groups.length || !s.abilities.length) return DEFAULT_SCHEMA;
  const groups = s.groups.map(g => ({ id:String(g.id), name:String(g.name ?? "그룹") }));
  const gids = new Set(groups.map(g=>g.id));
  const seen = new Set();
  const abilities = s.abilities.filter(a=>a && a.key!=null && !seen.has(String(a.key)) && seen.add(String(a.key))).map(a => ({
    key: String(a.key),
    label: String(a.label ?? a.key),
    group: gids.has(a.group) ? a.group : groups[0].id,
    unit: typeof a.unit === "string" ? a.unit : "",
    direction: a.direction === "low" ? "low" : "high",
    min: Number.isFinite(Number(a.min)) ? Number(a.min) : 0,
    max: Number.isFinite(Number(a.max)) ? Number(a.max) : 100,
    posWeights: (a.posWeights && typeof a.posWeights === "object") ? a.posWeights : defaultPosWeights(String(a.key)),
  }));
  // 레이더 축 구성 (없으면 기본 6축). 각 축은 이름 + 능력치 key 목록.
  const radar = Array.isArray(s.radar) && s.radar.length
    ? s.radar.map(ax => ({
        id: String(ax.id ?? ("r_"+Math.random().toString(36).slice(2,8))),
        label: String(ax.label ?? "축"),
        keys: Array.isArray(ax.keys) ? ax.keys.map(String) : [],
      }))
    : DEFAULT_RADAR;
  return { groups, abilities, radar };
}

// 축 값 = 축에 속한 (현재 스키마에 존재하는) 능력치들의 정규화 점수 평균. 단위·방향 반영, 없는 key는 건너뜀.
function radarAxisScore(axis, attrs, abilities){
  const map = {}; (abilities||[]).forEach(a => { map[a.key] = a; });
  const ss = axis.keys.map(k => { const ab = map[k]; return ab ? abScore(ab, attrs?.[k]) : null; }).filter(s => s!=null);
  return ss.length ? Math.round(ss.reduce((a,b)=>a+b,0)/ss.length) : 0;
}

const FORMATIONS = {
  // ── 11 vs 11 ──
  "11v11 · 4-3-3":[{p:"GK",x:50,y:87},{p:"RB",x:82,y:70},{p:"CB",x:62,y:73},{p:"CB",x:38,y:73},{p:"LB",x:18,y:70},{p:"CM",x:72,y:50},{p:"CDM",x:50,y:55},{p:"CM",x:28,y:50},{p:"RW",x:80,y:27},{p:"ST",x:50,y:20},{p:"LW",x:20,y:27}],
  "11v11 · 4-4-2":[{p:"GK",x:50,y:87},{p:"RB",x:82,y:70},{p:"CB",x:62,y:73},{p:"CB",x:38,y:73},{p:"LB",x:18,y:70},{p:"RW",x:80,y:50},{p:"CM",x:60,y:52},{p:"CM",x:40,y:52},{p:"LW",x:20,y:50},{p:"ST",x:63,y:22},{p:"ST",x:37,y:22}],
  "11v11 · 4-2-3-1":[{p:"GK",x:50,y:87},{p:"RB",x:82,y:70},{p:"CB",x:62,y:73},{p:"CB",x:38,y:73},{p:"LB",x:18,y:70},{p:"CDM",x:63,y:57},{p:"CDM",x:37,y:57},{p:"RW",x:80,y:40},{p:"CAM",x:50,y:38},{p:"LW",x:20,y:40},{p:"ST",x:50,y:18}],
  "11v11 · 3-5-2":[{p:"GK",x:50,y:87},{p:"CB",x:70,y:72},{p:"CB",x:50,y:74},{p:"CB",x:30,y:72},{p:"RB",x:88,y:52},{p:"CM",x:68,y:50},{p:"CDM",x:50,y:55},{p:"CM",x:32,y:50},{p:"LB",x:12,y:52},{p:"ST",x:63,y:20},{p:"ST",x:37,y:20}],
  "11v11 · 3-4-3":[{p:"GK",x:50,y:87},{p:"CB",x:70,y:72},{p:"CB",x:50,y:74},{p:"CB",x:30,y:72},{p:"RB",x:85,y:52},{p:"CM",x:62,y:50},{p:"CM",x:38,y:50},{p:"LB",x:15,y:52},{p:"RW",x:78,y:24},{p:"ST",x:50,y:18},{p:"LW",x:22,y:24}],
  // ── 8 vs 8 (총 8명 = GK + 7명) ──
  "8v8 · 3-3-1":[{p:"GK",x:50,y:87},{p:"CB",x:70,y:72},{p:"CB",x:50,y:75},{p:"CB",x:30,y:72},{p:"CM",x:70,y:50},{p:"CM",x:50,y:52},{p:"CM",x:30,y:50},{p:"ST",x:50,y:22}],
  "8v8 · 2-3-2":[{p:"GK",x:50,y:87},{p:"CB",x:62,y:72},{p:"CB",x:38,y:72},{p:"RM",x:78,y:52},{p:"CM",x:50,y:54},{p:"LM",x:22,y:52},{p:"ST",x:62,y:22},{p:"ST",x:38,y:22}],
  "8v8 · 3-2-2":[{p:"GK",x:50,y:87},{p:"CB",x:72,y:72},{p:"CB",x:50,y:74},{p:"CB",x:28,y:72},{p:"CM",x:62,y:50},{p:"CM",x:38,y:50},{p:"RW",x:70,y:24},{p:"LW",x:30,y:24}],
  "8v8 · 2-4-1":[{p:"GK",x:50,y:87},{p:"CB",x:62,y:72},{p:"CB",x:38,y:72},{p:"RM",x:80,y:50},{p:"CM",x:60,y:52},{p:"CM",x:40,y:52},{p:"LM",x:20,y:50},{p:"ST",x:50,y:22}],
  "8v8 · 3-1-3":[{p:"GK",x:50,y:87},{p:"CB",x:72,y:72},{p:"CB",x:50,y:74},{p:"CB",x:28,y:72},{p:"CDM",x:50,y:52},{p:"RW",x:76,y:24},{p:"ST",x:50,y:20},{p:"LW",x:24,y:24}],
};

// 포메이션별 장단점 메모
const FORMATION_NOTES = {
  "11v11 · 4-3-3": {강점:"측면 공격력 강함, 압박 수비 용이, 넓은 공격 폭",약점:"측면 수비 부담, 미드필더 체력 소모 큼",추천:"공격적 팀, 압박 수비 선호 팀"},
  "11v11 · 4-4-2": {강점:"수비 안정성, 균형잡힌 라인업, 클래식한 조직력",약점:"미드필더 수적 열세, 창의성 부족",추천:"수비 안정 우선 팀, 카운터 공격 팀"},
  "11v11 · 4-2-3-1": {강점:"중원 장악력, 수비 안정성, 유연한 공격 전환",약점:"단독 스트라이커 부담, 측면 공격력 제한",추천:"중원 조직력 우수 팀, 밸런스형 팀"},
  "11v11 · 3-5-2": {강점:"미드필드 수적 우세, 윙백 활용 넓은 공격",약점:"윙백 체력 부담, 3백 수비 조율 어려움",추천:"윙백 활용도 높은 팀, 중원 지배 원할 때"},
  "11v11 · 3-4-3": {강점:"강력한 공격력, 높은 라인 유지, 압박 강도 높음",약점:"수비 뒷공간 노출, 3백 실수 시 위험",추천:"공격 지향 팀, 볼 소유율 높은 팀"},
  "8v8 · 3-3-1": {강점:"수비 안정, 중원 균형, 유소년 표준 포메이션",약점:"공격 옵션 제한, 골 결정력 낮을 수 있음",추천:"기본기 훈련용, 밸런스 학습"},
  "8v8 · 2-3-2": {강점:"공격력 강화, 2톱으로 다양한 조합 가능",약점:"수비 부담 큼, 뒷공간 노출 위험",추천:"공격적 팀, 골 결정력 좋은 팀"},
  "8v8 · 3-2-2": {강점:"측면 활용도 높음, 수비 안정",약점:"중원 수적 열세, 세컨볼 획득 어려움",추천:"측면 빠른 선수 보유 팀"},
  "8v8 · 2-4-1": {강점:"미드필드 지배, 볼 점유 유리",약점:"단독 공격 부담, 수비 뒷공간 위험",추천:"패스 능력 좋은 팀, 볼 소유 지향"},
  "8v8 · 3-1-3": {강점:"공격 라인 두터움, 압박 강도 높음",약점:"미드필드 얇음, 역습 취약",추천:"강한 압박 축구 지향 팀"},
};

// 포메이션 라인 연결용 포지션 그룹 (골키퍼는 제외 / 수비 / 미드필더 / 공격수)
const POSITION_GROUPS = [
  {key:"def", positions:["CB","LB","RB"], color:"#1b50a8"},
  {key:"mid", positions:["CDM","CM","CAM","LM","RM"], color:"#b7860b"},
  {key:"att", positions:["LW","RW","ST"], color:"#e8711c"},
];

// 선수 목록 "포지션별 보기"용 그룹
const PLAYER_GROUPS = [
  {key:"GK", label:"GK", positions:["GK"]},
  {key:"DF", label:"DF", positions:["CB","LB","RB"]},
  {key:"MF", label:"MF", positions:["CDM","CM","CAM"]},
  {key:"FW", label:"FW", positions:["LW","RW","ST"]},
];

// 피치 위 드래그 좌표(x,y 0~100, y가 작을수록 공격 진영)로 전술 포지션을 자동 판정
function classifyPosition(x,y){
  if(y>=80) return "GK";
  if(y>=62){
    if(x<35) return "LB";
    if(x>65) return "RB";
    return "CB";
  }
  if(y>=34){
    if(x<35) return "LM";
    if(x>65) return "RM";
    if(y>=54) return "CDM";
    if(y<44) return "CAM";
    return "CM";
  }
  if(x<35) return "LW";
  if(x>65) return "RW";
  return "ST";
}

function rng(a,b){return Math.floor(Math.random()*(b-a+1))+a;}

function mkAttrs(bias){
  const a = {};
  ALL_ATTR_KEYS.forEach(k => { a[k] = rng(54,70); });
  if(bias) Object.entries(bias).forEach(([k,v]) => { a[k]=v; });
  return a;
}

function getColor(v){
  if(v>=85) return "#15803d";
  if(v>=75) return "#1f9d55";
  if(v>=65) return "#b7860b";
  if(v>=55) return "#e8711c";
  return "#d8443a";
}

// 피치 좌표계: x/y 0~100, 실제 필드 경계는 x 3~97, y 3~155 (Pitch의 필드 마킹과 일치)
// y가 작을수록 공격 진영(상단), y가 클수록 골키퍼/수비 진영(하단)
const PITCH_BOUNDS = {x0:3, x1:97, y0:3, y1:155};

// 18존: 세로 6구역 × 가로 3구역. row 0=최상단(공격)…row 5=최하단(골키퍼 인근)
function zoneNumber(row, col){
  const zoneStart = (5-row)*3 + 1;
  return zoneStart + col;
}

const CHANNEL_LABELS = ["좌측 윙","좌측 하프스페이스","중앙","우측 하프스페이스","우측 윙"];
function channelIndex(x){
  const {x0,x1} = PITCH_BOUNDS;
  const cw = (x1-x0)/5;
  return Math.max(0, Math.min(4, Math.floor((x-x0)/cw)));
}

const TODAY = new Date().toISOString().split("T")[0];

function mkHistory(attrs){
  const h = [];
  for(let i=3;i>=1;i--){
    const y=2024-i, s={};
    Object.keys(attrs).forEach(k => { s[k]=Math.max(1,Math.min(99,attrs[k]-rng(2,9)+(3-i)*rng(1,3))); });
    h.push({date:`${y}-07-01`,label:`${y}/${y+1}`,attrs:s});
  }
  h.push({date:TODAY,label:"현재",attrs:{...attrs}});
  return h;
}

function mkPlayer(id,name,pos,age,club,tid,meta,bias){
  const attrs = mkAttrs(bias);
  return {id,name,pos,age,club,tid,number:meta.number,heightCm:meta.heightCm,weightKg:meta.weightKg,size:meta.size,photo:null,attrs,history:mkHistory(attrs)};
}

const INIT_TEAMS = [
  {id:"t1",name:"FC 서울스타",badge:"⭐",color:"#16428a"},
  {id:"t2",name:"부산 유나이티드",badge:"🔥",color:"#c0392b"},
];

const INIT_PLAYERS = [
  mkPlayer(1,"손흥민","LW",32,"토트넘","t1",{number:7,heightCm:183,weightKg:77,size:"L"},{pace:89,finishing:87,dribbling:86,vision:84}),
  mkPlayer(2,"이강인","CAM",23,"PSG","t1",{number:19,heightCm:173,weightKg:65,size:"M"},{passing:85,technique:88,dribbling:84,vision:83}),
  mkPlayer(3,"김민재","CB",27,"바이에른","t2",{number:3,heightCm:190,weightKg:88,size:"XL"},{strength:90,jumping:88,decisions:85,heading:87}),
  mkPlayer(4,"황희찬","RW",28,"울버햄튼","t2",{number:11,heightCm:177,weightKg:72,size:"M"},{pace:87,stamina:85,workRate:88,finishing:79}),
  mkPlayer(5,"조현우","GK",33,"울산","t1",{number:1,heightCm:189,weightKg:84,size:"XL"},{decisions:84,composure:83,jumping:79}),
  mkPlayer(6,"정우영","ST",28,"프라이부르크","t2",{number:9,heightCm:187,weightKg:80,size:"L"},{finishing:80,strength:78,pace:82}),
];

// ---------- UI atoms ----------

const INPUT = {background:"#ffffff",border:"1px solid #d6d2ca",color:"#14223b",borderRadius:4,padding:"5px 10px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,width:"100%",outline:"none"};

function GoogleIcon(){
  return (
    <svg width="16" height="16" viewBox="0 0 48 48">
      <path fill="#FFC107" d="M43.6 20.5H42V20H24v8h11.3C33.7 32.9 29.3 36 24 36c-6.6 0-12-5.4-12-12s5.4-12 12-12c3.1 0 5.9 1.2 8 3.1l5.7-5.7C34.5 6.1 29.5 4 24 4 12.9 4 4 12.9 4 24s8.9 20 20 20 20-8.9 20-20c0-1.2-.1-2.4-.4-3.5z"/>
      <path fill="#FF3D00" d="M6.3 14.7l6.6 4.8C14.6 15.8 18.9 13 24 13c3.1 0 5.9 1.2 8 3.1l5.7-5.7C34.5 6.1 29.5 4 24 4 16.3 4 9.6 8.3 6.3 14.7z"/>
      <path fill="#4CAF50" d="M24 44c5.2 0 10-2 13.6-5.2l-6.3-5.3C29.2 35.2 26.7 36 24 36c-5.3 0-9.7-3.4-11.3-8.1l-6.5 5C9.4 39.6 16.1 44 24 44z"/>
      <path fill="#1976D2" d="M43.6 20.5H42V20H24v8h11.3c-.8 2.3-2.3 4.3-4.1 5.8l6.3 5.3C41.4 36.5 44 30.9 44 24c0-1.2-.1-2.4-.4-3.5z"/>
    </svg>
  );
}

function Avatar({photo,name,size,color,ovrVal,mode,number,pos}){
  const c = color || getColor(ovrVal||60);
  const sz = size||48;
  const numberMode = mode==="number";
  const positionMode = mode==="position";
  return (
    <div style={{width:sz,height:sz,borderRadius:"50%",flexShrink:0,border:`2px solid ${c}`,overflow:"hidden",background:`${c}18`,display:"flex",alignItems:"center",justifyContent:"center"}}>
      {numberMode
        ? <span style={{fontSize:sz*0.44,fontWeight:900,color:c,fontFamily:"'Oswald',sans-serif"}}>{(number!==undefined&&number!==null&&number!=="")?number:"-"}</span>
        : positionMode
        ? <span style={{fontSize:sz*0.28,fontWeight:900,color:c,fontFamily:"'Barlow Condensed',sans-serif",letterSpacing:0.5}}>{pos||"-"}</span>
        : (photo
          ? <img src={photo} alt={name} style={{width:"100%",height:"100%",objectFit:"cover"}} />
          : <span style={{fontSize:sz*0.34,fontWeight:900,color:c,fontFamily:"'Oswald',sans-serif"}}>{ovrVal||"?"}</span>
        )
      }
    </div>
  );
}

function Bar({ab, value, editing, onChange, barColor}){
  const score = abScore(ab, value);                 // 0~100 정규화 점수 (값 없으면 null)
  const col = barColor || (score!=null ? getColor(score) : "#5b6b82");
  return (
    <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:5}}>
      <span style={{width:92,fontSize:11,color:"#6b7a90",fontFamily:"'Barlow Condensed',sans-serif",flexShrink:0,whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}} title={ab.label}>
        {ab.label}{ab.unit ? <span style={{color:"#6b7a90"}}> ({ab.unit})</span> : null}
      </span>
      {editing
        ? <>
            <input type="number" step={ab.unit ? "any" : "1"} value={value===null||value===undefined?"":value} placeholder="-"
              onChange={e=>onChange(e.target.value==="" ? "" : Number(e.target.value))}
              style={{...INPUT,width:64,padding:"2px 6px",fontWeight:700}} />
            {ab.direction==="low" && <span style={{fontSize:8,color:"#e8711c",flexShrink:0}} title="낮을수록 좋은 지표">↓좋음</span>}
          </>
        : <>
            <div style={{flex:1,height:5,background:"#ffffff",borderRadius:3,overflow:"hidden"}}>
              <div style={{width:`${score??0}%`,height:"100%",background:col,borderRadius:3}} />
            </div>
            <span style={{minWidth:44,textAlign:"right",fontSize:12,fontWeight:700,color:col,fontFamily:"'Barlow Condensed',sans-serif"}}>{fmtVal(ab, value)}</span>
          </>
      }
    </div>
  );
}

function Radar({attrs, prev, abilities, radar}){
  const axes = (radar && radar.length) ? radar : DEFAULT_RADAR;
  const size=200, cx=100, cy=100, r=68;
  const n = axes.length;
  if(n < 3){
    // 축이 3개 미만이면 다각형 대신 막대로 표시
    return (
      <div style={{width:size,display:"flex",flexDirection:"column",gap:9,padding:"18px 4px"}}>
        {axes.map(ax=>{const v=radarAxisScore(ax,attrs,abilities); return (
          <div key={ax.id}>
            <div style={{display:"flex",justifyContent:"space-between",fontSize:11,color:"#6b7a90",marginBottom:3}}><span>{ax.label}</span><span style={{color:getColor(v),fontWeight:700}}>{v}</span></div>
            <div style={{height:6,background:"#eef0f4",borderRadius:3,overflow:"hidden"}}><div style={{width:`${v}%`,height:"100%",background:getColor(v)}}/></div>
          </div>
        );})}
        {n===0 && <div style={{fontSize:11,color:"#6b7a90",textAlign:"center"}}>레이더 축이 없습니다</div>}
      </div>
    );
  }
  const ang = i => (Math.PI*2*i/n) - Math.PI/2;
  const pt = (i,v) => ({x:cx+r*(v/99)*Math.cos(ang(i)), y:cy+r*(v/99)*Math.sin(ang(i))});
  const path = vs => vs.map((v,i)=>{const p=pt(i,v); return `${i===0?"M":"L"}${p.x.toFixed(1)},${p.y.toFixed(1)}`;}).join(" ")+"Z";
  const vals = axes.map(ax=>radarAxisScore(ax,attrs,abilities));
  const pvals = prev ? axes.map(ax=>radarAxisScore(ax,prev,abilities)) : null;
  return (
    <svg width={size} height={size} style={{overflow:"visible"}}>
      {[25,50,75,99].map(lvl => (
        <polygon key={lvl} fill="none" stroke="#cfd6e2" strokeWidth={0.7} opacity={0.5}
          points={axes.map((_,i)=>{const p=pt(i,lvl); return `${p.x},${p.y}`;}).join(" ")} />
      ))}
      {axes.map((_,i)=>{const p=pt(i,99); return <line key={i} x1={cx} y1={cy} x2={p.x} y2={p.y} stroke="#cfd6e2" strokeWidth={0.7} opacity={0.4} />;  })}
      {pvals && <path d={path(pvals)} fill="rgba(255,152,0,0.1)" stroke="#e8711c" strokeWidth={1.2} strokeDasharray="4 3" />}
      <path d={path(vals)} fill="rgba(30,107,168,0.18)" stroke="#1b50a8" strokeWidth={2} />
      {vals.map((v,i)=>{const p=pt(i,v); return <circle key={i} cx={p.x} cy={p.y} r={3.5} fill={getColor(v)} stroke="#ffffff" strokeWidth={1} />;  })}
      {axes.map((ax,i)=>{const p=pt(i,99); const lx=cx+(p.x-cx)*1.24, ly=cy+(p.y-cy)*1.24;
        return <text key={ax.id||i} x={lx} y={ly} textAnchor="middle" dominantBaseline="middle" fontSize={9} fill="#5b6b82" fontFamily="'Barlow Condensed',sans-serif" fontWeight={700}>{ax.label}</text>;
      })}
    </svg>
  );
}

// 그룹(기술/신체/정신…)별 레이더 색상
const RADAR_GROUP_COLORS = ["#2a66c9","#1f9d55","#c47a12","#8b5cf6","#d94677","#0e9488","#65a30d","#e8711c"];
function groupColorAt(i){ return RADAR_GROUP_COLORS[i % RADAR_GROUP_COLORS.length]; }

// 그룹별 색상으로 겹쳐 보이는 레이더 + 그룹 클릭 시 세부 축(능력치) 드릴다운
function GroupRadar({attrs, groups, abilities, drillGroup, onDrill}){
  const size=214, cx=107, cy=102, r=72;
  const polar = (i,n,v) => { const a=(Math.PI*2*i/n)-Math.PI/2; return {x:cx+r*(v/99)*Math.cos(a), y:cy+r*(v/99)*Math.sin(a)}; };
  const axisPt = (i,n) => { const a=(Math.PI*2*i/n)-Math.PI/2; return {x:cx+r*Math.cos(a), y:cy+r*Math.sin(a)}; };

  // ── 드릴다운: 한 분류의 세부 축(능력치) ──
  if(drillGroup){
    const gi = groups.findIndex(g=>g.id===drillGroup);
    const g = groups[gi];
    if(!g){ return null; }
    const col = groupColorAt(gi);
    const abs = abilities.filter(a=>a.group===g.id);
    const n = abs.length;
    if(n < 3){
      return (
        <div style={{width:size,display:"flex",flexDirection:"column",gap:9,padding:"14px 8px"}}>
          {abs.map(ab=>{const v=abScore(ab,attrs?.[ab.key])??0;return (
            <div key={ab.key}>
              <div style={{display:"flex",justifyContent:"space-between",fontSize:11,color:"#6b7a90",marginBottom:3}}><span>{ab.label}</span><span style={{color:col,fontWeight:700}}>{fmtVal(ab,attrs?.[ab.key])}</span></div>
              <div style={{height:6,background:"#eef0f4",borderRadius:3,overflow:"hidden"}}><div style={{width:`${v}%`,height:"100%",background:col}}/></div>
            </div>
          );})}
          {n===0 && <div style={{fontSize:11,color:"#6b7a90",textAlign:"center"}}>이 분류에 세부 축이 없습니다</div>}
        </div>
      );
    }
    const vals = abs.map(ab=>abScore(ab,attrs?.[ab.key])??0);
    const path = vs => vs.map((v,i)=>{const p=polar(i,n,v);return `${i===0?"M":"L"}${p.x.toFixed(1)},${p.y.toFixed(1)}`;}).join(" ")+"Z";
    return (
      <svg width={size} height={size} style={{overflow:"visible"}}>
        {[25,50,75,99].map(lvl=><polygon key={lvl} fill="none" stroke="#cfd6e2" strokeWidth={0.7} opacity={0.5} points={abs.map((_,i)=>{const p=polar(i,n,lvl);return `${p.x},${p.y}`;}).join(" ")} />)}
        {abs.map((_,i)=>{const p=axisPt(i,n);return <line key={i} x1={cx} y1={cy} x2={p.x} y2={p.y} stroke="#cfd6e2" strokeWidth={0.7} opacity={0.4}/>;})}
        <path d={path(vals)} fill={col+"33"} stroke={col} strokeWidth={2}/>
        {vals.map((v,i)=>{const p=polar(i,n,v);return <circle key={i} cx={p.x} cy={p.y} r={3} fill={col} stroke="#ffffff" strokeWidth={1}/>;})}
        {abs.map((ab,i)=>{const p=axisPt(i,n);const lx=cx+(p.x-cx)*1.2,ly=cy+(p.y-cy)*1.2;return <text key={i} x={lx} y={ly} textAnchor="middle" dominantBaseline="middle" fontSize={8.5} fill="#5b6b82" fontFamily="'Barlow Condensed',sans-serif" fontWeight={700}>{ab.label}</text>;})}
      </svg>
    );
  }

  // ── 오버뷰: 전체 능력치를 그룹별 색상 페탈로 겹쳐 표시 ──
  const axesList = [];
  groups.forEach((g,gi)=>{ abilities.filter(a=>a.group===g.id).forEach(ab=>axesList.push({ab,gi,gid:g.id})); });
  const n = axesList.length;
  if(n < 3){
    return (
      <div style={{width:size,display:"flex",flexDirection:"column",gap:9,padding:"14px 8px"}}>
        {groups.map((g,gi)=>{const v=groupScore(g.id,attrs,abilities);const col=groupColorAt(gi);return (
          <div key={g.id} onClick={()=>onDrill&&onDrill(g.id)} style={{cursor:"pointer"}}>
            <div style={{display:"flex",justifyContent:"space-between",fontSize:11,marginBottom:3}}><span style={{color:col,fontWeight:700}}>{g.name} ▸</span><span style={{color:col,fontWeight:700}}>{v}</span></div>
            <div style={{height:6,background:"#eef0f4",borderRadius:3,overflow:"hidden"}}><div style={{width:`${v}%`,height:"100%",background:col}}/></div>
          </div>
        );})}
      </div>
    );
  }
  // 각 그룹을 "전체 원에 펼친 폴리곤"으로 그려 서로 겹쳐(superimpose) 표시
  const activeGroups = groups.filter(g => abilities.some(a => a.group === g.id));
  return (
    <svg width={size} height={size} style={{overflow:"visible"}}>
      {/* 참조 링 (그룹마다 축 수가 달라 공통 그리드는 원으로) */}
      {[25,50,75,99].map(lvl=><circle key={lvl} cx={cx} cy={cy} r={r*lvl/99} fill="none" stroke="#cfd6e2" strokeWidth={0.6} opacity={0.4}/>)}
      {/* 그룹별 폴리곤 겹침 */}
      {activeGroups.map(g=>{
        const gi = groups.indexOf(g);
        const col = groupColorAt(gi);
        const gAbs = abilities.filter(a=>a.group===g.id);
        const m = gAbs.length;
        const pts = gAbs.map((ab,i)=>{ const a=(Math.PI*2*i/m)-Math.PI/2; const v=abScore(ab,attrs?.[ab.key])??0; return {x:cx+r*(v/99)*Math.cos(a), y:cy+r*(v/99)*Math.sin(a)}; });
        const d = pts.map((p,i)=>`${i===0?"M":"L"}${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(" ")+"Z";
        return (
          <g key={g.id} style={{cursor:"pointer"}} onClick={()=>onDrill&&onDrill(g.id)}>
            <path d={d} fill={col+"26"} stroke={col} strokeWidth={1.9} strokeLinejoin="round"><title>{g.name} (클릭해서 세부 축 보기)</title></path>
            {pts.map((p,i)=><circle key={i} cx={p.x} cy={p.y} r={2} fill={col} />)}
          </g>
        );
      })}
      {activeGroups.length===0 && <text x={cx} y={cy} textAnchor="middle" fontSize={11} fill="#6b7a90">능력치가 없습니다</text>}
    </svg>
  );
}

// 단일 능력치의 스냅샷별 값 변화를 단위에 맞게 그리는 미니 라인차트 (방향 반영: 개선=초록)
function AbilityGrowthLine({ab, history}){
  const pts = history.map(h => ({ label:h.label, raw: h.attrs?.[ab.key] }));
  const nums = pts.map(p => (p.raw===""||p.raw==null||Number.isNaN(Number(p.raw))) ? null : Number(p.raw));
  const valid = nums.filter(v => v!=null);
  if(valid.length < 2) return null;
  const W=320,H=64,pl=8,pr=44,pt2=10,pb=8, iW=W-pl-pr, iH=H-pt2-pb;
  let mn=Math.min(...valid), mx=Math.max(...valid); if(mn===mx){mn-=1;mx+=1;}
  const xf = i => pl + i*(iW/(nums.length-1));
  const yf = v => pt2 + iH - ((v-mn)/(mx-mn))*iH;
  const seg = [];
  nums.forEach((v,i)=>{ if(v!=null) seg.push(`${seg.length?"L":"M"}${xf(i).toFixed(1)},${yf(v).toFixed(1)}`); });
  const first = valid[0], last = valid[valid.length-1];
  const improved = ab.direction==="low" ? last<first : last>first;
  const same = last===first;
  const trendCol = same ? "#6b7a90" : improved ? "#15803d" : "#d8443a";
  return (
    <div style={{display:"flex",alignItems:"center",gap:10,padding:"7px 0",borderBottom:"1px solid #e6e2db"}}>
      <div style={{width:82,flexShrink:0}}>
        <div style={{fontSize:12,fontWeight:700,color:"#14223b",whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}} title={ab.label}>{ab.label}</div>
        <div style={{fontSize:9,color:"#6b7a90"}}>{ab.direction==="low"?"낮을수록↑":"높을수록↑"}</div>
      </div>
      <svg width={W} height={H} style={{flex:1,maxWidth:W}}>
        <path d={seg.join(" ")} fill="none" stroke="#1b50a8" strokeWidth={2} strokeLinejoin="round" />
        {nums.map((v,i)=> v==null ? null : <circle key={i} cx={xf(i)} cy={yf(v)} r={3} fill="#1b50a8" stroke="#ffffff" strokeWidth={1} />)}
        <text x={xf(nums.length-1)+6} y={yf(last)+3} fontSize={11} fontWeight={700} fill={trendCol} fontFamily="'Barlow Condensed',sans-serif">{fmtVal(ab,last)}</text>
      </svg>
    </div>
  );
}

function GrowthLine({history, abilities}){
  if(!history||history.length<2) return <p style={{color:"#6b7a90",fontSize:12}}>스냅샷 2개 이상 필요</p>;
  const W=360,H=100,pl=32,pr=10,pt2=14,pb=26;
  const iW=W-pl-pr, iH=H-pt2-pb;
  const ov = h => ovrFrom(h.attrs, abilities);
  const ovrs = history.map(ov);
  const mn=Math.max(0,Math.min(...ovrs)-5), mx=Math.min(99,Math.max(...ovrs)+5);
  const xf = i => pl + i*(iW/(history.length-1));
  const yf = v => pt2 + iH - ((v-mn)/(mx-mn||1))*iH;
  const d = history.map((h,i)=>`${i===0?"M":"L"}${xf(i).toFixed(1)},${yf(ov(h)).toFixed(1)}`).join(" ");
  const area = d+` L${xf(history.length-1).toFixed(1)},${(pt2+iH).toFixed(1)} L${pl},${(pt2+iH).toFixed(1)} Z`;
  return (
    <svg width={W} height={H} style={{width:"100%",maxWidth:W}}>
      {[0,0.5,1].map(t=>{const y=pt2+iH*t; return <line key={t} x1={pl} y1={y} x2={pl+iW} y2={y} stroke="#cfd6e2" strokeWidth={0.6} strokeDasharray="4 3" />;  })}
      <path d={area} fill="rgba(30,107,168,0.1)" />
      <path d={d} fill="none" stroke="#1b50a8" strokeWidth={2} strokeLinejoin="round" />
      {history.map((h,i)=>{const v=ov(h),x=xf(i),y=yf(v); return (
        <g key={i}>
          <circle cx={x} cy={y} r={4} fill={getColor(v)} stroke="#ffffff" strokeWidth={1.5} />
          <text x={x} y={y-9} textAnchor="middle" fontSize={9} fill={getColor(v)} fontFamily="'Barlow Condensed',sans-serif" fontWeight={700}>{v}</text>
          <text x={x} y={pt2+iH+14} textAnchor="middle" fontSize={8} fill="#6b7a90" fontFamily="'Barlow Condensed',sans-serif">{h.label}</text>
        </g>
      );  })}
    </svg>
  );
}

function Pitch({formation,lineup,players,onSlot,selSlot,slotPositions,onDragEnd,slotPosOverrides,showZones,showChannels,cardMode,abilities}){
  const slots = FORMATIONS[formation]||[];
  const pitchRef = useRef();
  const dragging = useRef(null);
  const {x0,x1,y0,y1} = PITCH_BOUNDS;

  function getPos(e, el){
    const rect = el.getBoundingClientRect();
    const clientX = e.touches ? e.touches[0].clientX : e.clientX;
    const clientY = e.touches ? e.touches[0].clientY : e.clientY;
    const x = Math.max(5, Math.min(95, ((clientX - rect.left) / rect.width) * 100));
    const y = Math.max(5, Math.min(95, ((clientY - rect.top) / rect.height) * 100));
    return {x, y};
  }

  function onMouseDown(e, i){
    e.preventDefault();
    dragging.current = i;
    const move = ev => {
      if(dragging.current===null) return;
      if(ev.cancelable) ev.preventDefault();
      const pos = getPos(ev, pitchRef.current);
      onDragEnd(dragging.current, pos);
    };
    const up = () => {
      dragging.current = null;
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      window.removeEventListener('touchmove', move);
      window.removeEventListener('touchend', up);
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
    window.addEventListener('touchmove', move, {passive:false});
    window.addEventListener('touchend', up);
  }

  // 그룹별(수비/미드필더/공격수, 골키퍼 제외) 라인업 좌표 — x 순서로 이어서 포메이션 라인을 그린다.
  // 드래그로 위치가 바뀌면 자동 판정된 현재 포지션(slotPosOverrides)을 기준으로 소속 그룹도 함께 갱신된다.
  const groupLines = POSITION_GROUPS.map(g=>{
    const pts = slots
      .map((slot,i)=>{
        if(!lineup[i]) return null;
        const curPos = (slotPosOverrides&&slotPosOverrides[i]) || slot.p;
        if(!g.positions.includes(curPos)) return null;
        const pos = (slotPositions&&slotPositions[i]) || slot;
        return {x:pos.x, y:pos.y};
      })
      .filter(Boolean)
      .sort((a,b)=>a.x-b.x);
    return {...g, pts};
  });

  return (
    <div ref={pitchRef} style={{position:"relative",width:"100%",maxWidth:360,aspectRatio:"0.63",flexShrink:0,background:"#0a2010",borderRadius:10,overflow:"hidden",border:"2px solid #1a4020",margin:"0 auto",userSelect:"none",touchAction:"none"}}>
      <svg style={{position:"absolute",inset:0,width:"100%",height:"100%"}} viewBox="0 0 100 158" preserveAspectRatio="none">
        {[0,1,2,3,4,5,6].map(i=><rect key={i} x={0} y={i*23} width={100} height={11.5} fill={i%2===0?"#0a2010":"#0c2412"} />)}
        <rect x={3} y={3} width={94} height={152} fill="none" stroke="#1e5a30" strokeWidth={0.8} />
        <line x1={3} y1={79} x2={97} y2={79} stroke="#1e5a30" strokeWidth={0.6} />
        <circle cx={50} cy={79} r={12} fill="none" stroke="#1e5a30" strokeWidth={0.6} />
        <rect x={22} y={3} width={56} height={20} fill="none" stroke="#1e5a30" strokeWidth={0.6} />
        <rect x={22} y={135} width={56} height={20} fill="none" stroke="#1e5a30" strokeWidth={0.6} />
      </svg>
      {showZones && (
        <svg style={{position:"absolute",inset:0,width:"100%",height:"100%",zIndex:1}} viewBox="0 0 100 158" preserveAspectRatio="none">
          {Array.from({length:6}).map((_,row)=>{
            const rh=(y1-y0)/6, cw=(x1-x0)/3, y=y0+row*rh;
            return Array.from({length:3}).map((_,col)=>{
              const x=x0+col*cw;
              return (
                <g key={`${row}-${col}`}>
                  <rect x={x} y={y} width={cw} height={rh} fill="none" stroke="rgba(255,255,255,0.28)" strokeWidth={0.5} strokeDasharray="2 2" />
                  <text x={x+cw/2} y={y+rh/2} textAnchor="middle" dominantBaseline="middle" fontSize={7} fill="rgba(255,255,255,0.6)" fontFamily="'Oswald',sans-serif" fontWeight={700}>{zoneNumber(row,col)}</text>
                </g>
              );
            });
          })}
        </svg>
      )}
      {showChannels && (() => {
        const cw=(x1-x0)/5;
        const counts=[0,0,0,0,0];
        slots.forEach((slot,i)=>{
          if(!lineup[i]) return;
          const pos=(slotPositions&&slotPositions[i])||slot;
          counts[channelIndex(pos.x)]++;
        });
        return (
          <svg style={{position:"absolute",inset:0,width:"100%",height:"100%",zIndex:1}} viewBox="0 0 100 158" preserveAspectRatio="none">
            {CHANNEL_LABELS.map((label,i)=>{
              const x=x0+i*cw, cx=x+cw/2, cy=y0+(y1-y0)/2;
              return (
                <g key={i}>
                  <rect x={x} y={y0} width={cw} height={y1-y0} fill={i%2===0?"rgba(70,140,220,0.07)":"rgba(70,140,220,0.02)"} stroke="rgba(255,255,255,0.22)" strokeWidth={0.5} />
                  <text x={cx} y={cy} textAnchor="middle" dominantBaseline="middle" fontSize={5} fill="#cfe8ff" fontFamily="'Barlow Condensed',sans-serif" fontWeight={700} opacity={0.75} transform={`rotate(-90 ${cx} ${cy})`}>{label}</text>
                  <text x={cx} y={y0+14} textAnchor="middle" fontSize={9} fill="#69f0ae" fontFamily="'Oswald',sans-serif" fontWeight={900}>{counts[i]}명</text>
                </g>
              );
            })}
          </svg>
        );
      })()}
      <svg style={{position:"absolute",inset:0,width:"100%",height:"100%",zIndex:1,pointerEvents:"none"}} viewBox="0 0 100 100" preserveAspectRatio="none">
        {groupLines.map(g=> g.pts.length<2 ? null : (
          <polyline key={g.key} points={g.pts.map(p=>`${p.x},${p.y}`).join(" ")} fill="none" stroke={g.color} strokeWidth={0.8} opacity={0.6} strokeLinecap="round" strokeLinejoin="round" />
        ))}
      </svg>
      {slots.map((slot,i)=>{
        const pid=lineup[i], pl=players.find(x=>x.id===pid)||null;
        const v=pl?ovrFrom(pl.attrs, abilities):null, isSel=selSlot===i;
        const c=v?getColor(v):"#2a4a6a";
        const pos = (slotPositions&&slotPositions[i]) || slot;
        const curPos = (slotPosOverrides&&slotPosOverrides[i]) || slot.p;
        const numberMode = cardMode==="number";
        const positionMode = cardMode==="position";
        return (
          <div key={i}
            onMouseDown={e=>onMouseDown(e,i)}
            onTouchStart={e=>onMouseDown(e,i)}
            onClick={()=>onSlot(i)}
            style={{position:"absolute",left:`${pos.x}%`,top:`${pos.y}%`,transform:"translate(-50%,-50%)",display:"flex",flexDirection:"column",alignItems:"center",cursor:"grab",zIndex:2,touchAction:"none"}}>
            <div style={{width:40,height:40,borderRadius:"50%",border:`2.5px solid ${isSel?"#fff":c}`,boxShadow:isSel?`0 0 0 2px rgba(255,255,255,0.3),0 0 12px ${c}`:`0 0 6px ${c}55`,overflow:"hidden",background:pl?`${c}22`:"rgba(13,35,64,0.8)",display:"flex",alignItems:"center",justifyContent:"center"}}>
              {pl && numberMode
                ? <span style={{fontSize:14,fontWeight:900,color:c,fontFamily:"'Oswald',sans-serif"}}>{(pl.number!==undefined&&pl.number!==null&&pl.number!=="")?pl.number:"-"}</span>
                : pl && positionMode
                ? <span style={{fontSize:11,fontWeight:900,color:c,fontFamily:"'Barlow Condensed',sans-serif"}}>{curPos}</span>
                : (pl?.photo
                  ? <img src={pl.photo} style={{width:"100%",height:"100%",objectFit:"cover"}} alt={pl.name} />
                  : <span style={{fontSize:10,fontWeight:900,color:pl?c:"#3a6a9a",fontFamily:"'Barlow Condensed',sans-serif"}}>{pl?String(v):curPos}</span>
                )
              }
            </div>
            <div style={{marginTop:2,background:"rgba(3,12,20,0.85)",borderRadius:3,padding:"1px 5px",fontSize:9,fontWeight:700,color:pl?"#e6f1ff":"#4f82c4",fontFamily:"'Barlow Condensed',sans-serif",whiteSpace:"nowrap",maxWidth:56,overflow:"hidden",textOverflow:"ellipsis",textAlign:"center"}}>
              {pl?pl.name:curPos}
            </div>
          </div>
        );
      })}
    </div>
  );
}

// ---------- 프린트 / 공유 ----------

function escapeHtml(str){
  return String(str??"").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
}

function printDocShell(title, bodyHtml){
  return `<!DOCTYPE html><html lang="ko"><head><meta charset="UTF-8" />
<title>${escapeHtml(title)}</title>
<style>
  @page { margin: 14mm; }
  * { box-sizing: border-box; -webkit-print-color-adjust:exact; print-color-adjust:exact; }
  body { margin:0; background:#fff; color:#14223b; font-family:'Malgun Gothic','Apple SD Gothic Neo',sans-serif; }
  .sheet { width: 560px; padding: 0; }
  .page { width: 688px; margin: 20px auto 40px; display:flex; justify-content:center; }
  h1 { font-size: 21px; margin: 0 0 4px; color:#14223b; }
  .brand { font-size:11px; font-weight:700; letter-spacing:2px; color:#b7791f; border-bottom:3px solid #16428a; padding-bottom:6px; margin-bottom:14px; }
  h2 { font-size: 14px; margin: 18px 0 8px; color:#16428a; font-weight:700; border-left:3px solid #f5b133; padding-left:7px; }
  .meta { font-size: 12px; color:#5b6b82; margin-bottom: 4px; }
  table { width:100%; border-collapse: collapse; font-size: 13px; }
  th, td { border: 1px solid #d6d2ca; padding: 6px 8px; text-align:left; }
  th { background:#eef3fb; color:#16428a; }
  .pitch-wrap { display:flex; justify-content:center; margin: 10px 0; }
  .wm{ position:fixed; left:50%; top:50%; width:150mm; max-width:86vw; transform:translate(-50%,-50%); opacity:0.06; pointer-events:none; z-index:50; }
  .print-toolbar { text-align:center; margin: 16px 0; }
  .print-toolbar button { font-size:14px; padding:8px 18px; cursor:pointer; border:none; border-radius:6px; background:#16428a; color:#fff; font-weight:700; }
  @media print { .print-toolbar { display:none; } .page { margin: 0; } }
</style>
</head><body>
<div class="print-toolbar"><button onclick="window.print()">🖨 인쇄하기</button></div>
<img class="wm" src="${location.origin}/crest.png" alt="" aria-hidden="true"/>
<div class="page"><div class="sheet"><div class="brand">EZRA FM · EZRA FOOTBALL CLUB</div>${bodyHtml}</div></div>
<script>
  // A4 한 장(여백 14mm 제외: 182mm × 269mm)에 맞춰 내용 크기를 자동 조정 — 길면 줄이고 짧으면 키움
  (function(){
    var PX = 96/25.4, W = 182*PX, H = 268*PX;
    function fit(){
      var sh = document.querySelector('.sheet'); if(!sh) return;
      sh.style.zoom = 1;
      var h = sh.scrollHeight, w = sh.scrollWidth;
      var z = Math.min(H/h, W/w, 1.6);
      sh.style.zoom = z;
    }
    fit();
    window.addEventListener('load', fit);
    window.addEventListener('beforeprint', fit);
  })();
</script>
</body></html>`;
}

function openPrintWindow(title, bodyHtml){
  // 모바일(폰/태블릿)에서 window.open 은 팝업 차단으로 막히므로,
  // 화면에 보이지 않는 iframe에 인쇄 문서를 넣고 그 iframe을 인쇄한다.
  const iframe = document.createElement("iframe");
  iframe.setAttribute("aria-hidden", "true");
  Object.assign(iframe.style, { position:"fixed", right:"0", bottom:"0", width:"0", height:"0", border:"0" });
  document.body.appendChild(iframe);
  const doc = iframe.contentWindow && iframe.contentWindow.document;
  if(!doc){ console.error("[print] 인쇄용 iframe 문서를 열 수 없습니다."); alert("인쇄 준비에 실패했습니다."); iframe.remove(); return; }
  doc.open();
  doc.write(printDocShell(title, bodyHtml));
  doc.close();
  const cleanup = () => setTimeout(() => { try { iframe.remove(); } catch {} }, 1000);
  const go = () => {
    try { iframe.contentWindow.focus(); iframe.contentWindow.print(); }
    catch(e){ console.error("[print] 인쇄 실패:", e); alert("인쇄 중 오류가 발생했습니다."); }
    finally { cleanup(); }
  };
  // 사진 등 이미지 로딩이 끝난 뒤 인쇄 (안 끝나도 안전장치로 강제 실행)
  const imgs = Array.from(doc.images || []);
  if(imgs.length){
    let pending = imgs.length;
    const tick = () => { if(--pending <= 0) go(); };
    imgs.forEach(im => { if(im.complete) tick(); else { im.onload = tick; im.onerror = tick; } });
    setTimeout(go, 2000);
  } else {
    setTimeout(go, 200);
  }
}

function openPrintWindowFullDoc(fullHtml){
  const iframe = document.createElement("iframe");
  iframe.setAttribute("aria-hidden","true");
  Object.assign(iframe.style,{position:"fixed",right:"0",bottom:"0",width:"0",height:"0",border:"0"});
  document.body.appendChild(iframe);
  const doc = iframe.contentWindow && iframe.contentWindow.document;
  if(!doc){ alert("인쇄 준비에 실패했습니다."); iframe.remove(); return; }
  doc.open(); doc.write(fullHtml); doc.close();
  const cleanup = () => setTimeout(()=>{ try{iframe.remove();}catch{} },1200);
  const go = () => { try{ iframe.contentWindow.focus(); iframe.contentWindow.print(); }catch(e){ alert("인쇄 중 오류가 발생했습니다."); } finally{ cleanup(); } };
  const imgs = Array.from(doc.images||[]);
  if(imgs.length){ let pend=imgs.length; const tick=()=>{ if(--pend<=0) go(); }; imgs.forEach(im=>{ if(im.complete) tick(); else{ im.onload=tick; im.onerror=tick; } }); setTimeout(go,2500); }
  else { setTimeout(go,200); }
}

function buildPlayerReportFullDoc(p, team, abilities, groups, radarAxes, trainCatalog){
  const v = ovrFrom(p.attrs||{}, abilities);
  const fits = calcPositionFits(p.attrs||{}, abilities);
  const sorted = Object.entries(fits).sort((a,b)=>b[1]-a[1]);
  const topPos = sorted[0]?.[0]||"-";
  const maxFit = sorted[0]?.[1]||1;
  const date = new Date().toLocaleDateString("ko-KR");
  const teamName = team ? `${team.badge||""} ${team.name||""}`.trim() : "";
  const ovrC = v>=70?"#1f9d55":v>=50?"#d9900f":"#d8443a";
  const posC = {GK:"#d9900f",CB:"#16428a",LB:"#16428a",RB:"#16428a",CDM:"#1f9d55",CM:"#1f9d55",CAM:"#1f9d55",LW:"#d94677",RW:"#d94677",ST:"#d94677"};
  const grpC = ["#16428a","#1f9d55","#d9900f","#8b5cf6","#d94677","#0e9488","#65a30d","#e8711c"];
  const BG="#f2f6fc", BG2="#ffffff", BG3="#e8f0fb";
  const BORDER="#b0c4de", BORDER2="#c8d8ee";
  const TXT="#0d1b30", TXT2="#243654", TXT3="#4a6480", TXT4="#7a9ab8";
  const HDR="#0f2040";   // 섹션 헤더 배경 (진한 네이비)
  const HDR_T="#e8f0ff"; // 섹션 헤더 텍스트 (연한 블루-화이트)
  const GOLD="#f5b133";
  const E = escapeHtml;

  // ── 헤더 사진 (소형, 48×48) ──
  const photoEl = p.photo
    ? `<img src="${p.photo}" style="width:48px;height:48px;border-radius:50%;object-fit:cover;border:2px solid ${BORDER};flex-shrink:0;"/>`
    : `<div style="width:48px;height:48px;border-radius:50%;background:${BG3};border:2px solid ${BORDER};display:flex;align-items:center;justify-content:center;font-size:23px;flex-shrink:0;">👤</div>`;

  // ── OVR 링 (소형, 52×52) ──
  const rr=22, rc=2*Math.PI*rr;
  const ovrRing=`<svg width="52" height="52" xmlns="http://www.w3.org/2000/svg"><circle cx="26" cy="26" r="${rr}" fill="none" stroke="${BORDER}" stroke-width="4"/><circle cx="26" cy="26" r="${rr}" fill="none" stroke="${ovrC}" stroke-width="4" stroke-dasharray="${rc.toFixed(1)}" stroke-dashoffset="${(rc*(1-v/100)).toFixed(1)}" transform="rotate(-90 26 26)"/><text x="26" y="26" text-anchor="middle" dominant-baseline="central" font-size="14" font-weight="900" fill="${ovrC}" font-family="Arial Black,sans-serif">${v}</text></svg>`;

  // ── 레이더 SVG (160×160) ──
  let radarSvg="";
  {
    const sz=160, rcx=80, rcy=80, rr2=55;
    const rings=[25,50,75,99].map(lvl=>`<circle cx="${rcx}" cy="${rcy}" r="${(rr2*lvl/99).toFixed(1)}" fill="none" stroke="${BORDER2}" stroke-width="0.7"/>`).join("");
    const activeGroups=groups.filter(g=>abilities.some(a=>a.group===g.id));
    const polys=activeGroups.map((g,gi)=>{
      const col=grpC[gi%grpC.length];
      const gAbs=abilities.filter(a=>a.group===g.id);
      const m=gAbs.length; if(m<2) return "";
      const pts=gAbs.map((ab,i)=>{const a=(Math.PI*2*i/m)-Math.PI/2;const sv=abScore(ab,p.attrs?.[ab.key])??0;return {x:rcx+rr2*(sv/99)*Math.cos(a),y:rcy+rr2*(sv/99)*Math.sin(a)};});
      const d=pts.map((pt,i)=>`${i===0?"M":"L"}${pt.x.toFixed(1)},${pt.y.toFixed(1)}`).join(" ")+"Z";
      const dots=pts.map(pt=>`<circle cx="${pt.x.toFixed(1)}" cy="${pt.y.toFixed(1)}" r="2.5" fill="${col}" stroke="${BG2}" stroke-width="0.8"/>`).join("");
      return `<path d="${d}" fill="${col}" fill-opacity="0.18" stroke="${col}" stroke-width="1.6" stroke-linejoin="round"/>${dots}`;
    }).join("");
    if(activeGroups.length>=2){
      radarSvg=`<svg viewBox="0 0 ${sz} ${sz}" width="100%" style="max-width:250px;display:block;" xmlns="http://www.w3.org/2000/svg"><rect width="${sz}" height="${sz}" fill="${BG2}" rx="5"/>${rings}${polys}</svg>`;
    }
  }

  // ── 그룹별 카테고리 점수 바 ──
  const groupBars = groups.map((g,gi)=>{
    const sc=groupScore(g.id,p.attrs,abilities);
    const col=grpC[gi%grpC.length];
    return `<div style="margin-bottom:4px;"><div style="display:flex;justify-content:space-between;margin-bottom:2px;"><span style="font-size:9.2px;font-weight:700;color:${col};">${E(g.name)}</span><span style="font-size:9.2px;font-weight:700;color:${col};">${sc}</span></div><div style="height:5px;background:${BG3};border-radius:3px;overflow:hidden;"><div style="width:${sc}%;height:100%;background:${col};border-radius:3px;"></div></div></div>`;
  }).join("");

  // ── 능력치 바 (2단 컬럼, 초소형) ──
  const allAbRows = abilities.map(ab=>{
    const raw=p.attrs?.[ab.key]; const sc=abScore(ab,raw); const val=fmtVal(ab,raw);
    const gi=groups.findIndex(g=>g.id===ab.group); const col=grpC[gi<0?0:gi%grpC.length];
    const sc0=sc??0;
    return `<div style="margin-bottom:3px;display:flex;align-items:center;gap:3px;">
      <span style="font-size:8.6px;color:${TXT3};width:46px;flex-shrink:0;overflow:hidden;white-space:nowrap;">${E(ab.label)}</span>
      <div style="flex:1;height:5px;background:${BG3};border-radius:2px;overflow:hidden;"><div style="width:${sc0}%;height:100%;background:${col};border-radius:2px;"></div></div>
      <span style="font-size:9.2px;font-weight:700;color:${TXT};width:20px;text-align:right;">${E(val)}</span>
    </div>`;
  });
  const half=Math.ceil(allAbRows.length/2);
  const abilityHtml=`<div style="display:flex;gap:8px;flex:1;">
    <div class="col">${allAbRows.slice(0,half).join("")}</div>
    <div style="width:1px;background:${BORDER2};flex-shrink:0;"></div>
    <div class="col">${allAbRows.slice(half).join("")}</div>
  </div>`;

  // ── 포지션 적합도 (TOP 5 바 + TOP 3 포지션 chip) ──
  const fitRows = sorted.slice(0,10).map(([pos,score],i)=>{
    const col=i<3?(posC[pos]||"#16428a"):TXT4;
    const pct=(score/maxFit*100).toFixed(1);
    return `<div style="margin-bottom:3px;display:flex;align-items:center;gap:5px;">
      <span style="font-size:10.3px;font-weight:700;color:${col};width:30px;">${pos}</span>
      <div style="flex:1;height:6px;background:${BG3};border-radius:3px;overflow:hidden;"><div style="width:${pct}%;height:100%;background:${col};border-radius:3px;"></div></div>
      <span style="font-size:10.3px;font-weight:700;color:${col};width:22px;text-align:right;">${score}</span>
      <span style="width:10px;font-size:10.3px;color:#d9900f;">${i===0?"★":""}</span>
    </div>`;
  }).join("");

  const top3Chips = sorted.slice(0,3).map(([pos])=>{
    const col=posC[pos]||"#16428a";
    const weights = {};
    abilities.forEach(ab=>{ if(ab.posWeights?.[pos]) weights[ab.key]=ab.posWeights[pos]; });
    const wEntries=Object.entries(Object.keys(weights).length?weights:(POSITION_PROFILES[pos]||{})).sort((a,b)=>b[1]-a[1]).slice(0,4);
    const chips=wEntries.map(([key])=>{
      const ab=abilities.find(a=>a.key===key); if(!ab) return "";
      const sc=abScore(ab,p.attrs?.[key]);
      const cc=sc!=null?(sc>=70?"#1f9d55":sc>=50?"#d9900f":"#d8443a"):TXT4;
      return `<span style="display:inline-flex;align-items:center;gap:2px;padding:1px 5px;background:${BG3};border:1px solid ${cc}44;border-radius:3px;margin:1px 1px 1px 0;"><span style="font-size:8px;color:${TXT3};">${E(ab.label)}</span><span style="font-size:9.8px;font-weight:700;color:${cc};">${sc??"-"}</span></span>`;
    }).join("");
    return `<div style="margin-bottom:5px;"><span style="font-size:9.8px;font-weight:700;color:${col};border-left:2px solid ${col};padding-left:4px;margin-right:5px;">${pos}</span>${chips}</div>`;
  }).join("");

  // ── 성장 추적 (OVR 차트 + 최근 스냅샷 목록, 테이블 없음) ──
  let growthHtml="<div style='font-size:9.2px;color:"+TXT4+";'>스냅샷 없음</div>";
  const hist=(p.history||[]).slice(-6);
  if(hist.length>=1){
    const ovrs=hist.map(h=>ovrFrom(h.attrs||{},abilities));
    let lineSvg="";
    if(hist.length>=2){
      const W=300,H=110,pl=12,pr=6,pt2=10,pb=18;
      const iW=W-pl-pr, iH=H-pt2-pb;
      const mn=Math.max(0,Math.min(...ovrs)-6), mx=Math.min(99,Math.max(...ovrs)+6);
      const xf=i=>pl+i*(iW/(hist.length-1));
      const yf=val=>pt2+iH-(((val-mn)/(mx-mn||1))*iH);
      const pts=ovrs.map((val,i)=>`${xf(i).toFixed(1)},${yf(val).toFixed(1)}`).join(" ");
      const d=ovrs.map((val,i)=>`${i===0?"M":"L"}${xf(i).toFixed(1)},${yf(val).toFixed(1)}`).join(" ");
      const area=d+` L${xf(hist.length-1).toFixed(1)},${(pt2+iH).toFixed(1)} L${pl},${(pt2+iH).toFixed(1)} Z`;
      const dots=ovrs.map((val,i)=>{
        const cx=xf(i).toFixed(1),cy=yf(val).toFixed(1);
        const vc=val>=70?"#1f9d55":val>=50?"#d9900f":"#d8443a";
        const dateShort=E((hist[i].date||"").replace(/\d{4}\./,"").trim());
        return `<circle cx="${cx}" cy="${cy}" r="3" fill="${vc}" stroke="${BG2}" stroke-width="1"/>
          <text x="${cx}" y="${(Number(cy)-6).toFixed(1)}" text-anchor="middle" font-size="7" font-weight="700" fill="${vc}">${val}</text>
          <text x="${cx}" y="${(pt2+iH+10).toFixed(1)}" text-anchor="middle" font-size="6" fill="${TXT3}">${dateShort}</text>`;
      }).join("");
      lineSvg=`<svg width="100%" viewBox="0 0 ${W} ${H}" xmlns="http://www.w3.org/2000/svg" style="display:block;margin-bottom:5px;">
        <path d="${area}" fill="rgba(22,66,138,0.1)"/>
        <polyline points="${pts}" fill="none" stroke="#16428a" stroke-width="1.5" stroke-linejoin="round"/>
        ${dots}
      </svg>`;
    }
    const snapList=[...hist].reverse().slice(0,5).map((h,i,arr)=>{
      const ho=ovrFrom(h.attrs||{},abilities);
      const prev=arr[i+1]?ovrFrom((arr[i+1].attrs||{}),abilities):null;
      const diff=prev!=null?ho-prev:null;
      const hc=ho>=70?"#1f9d55":ho>=50?"#d9900f":"#d8443a";
      const dc=diff===null?"":diff>0?"#1f9d55":diff<0?"#d8443a":TXT3;
      const da=diff===null?"":diff>0?`+${diff}`:diff<0?`${diff}`:"±0";
      return `<div style="display:flex;align-items:center;gap:5px;padding:2px 0;border-bottom:1px solid ${BORDER2};">
        <span style="font-size:12.6px;font-weight:900;color:${hc};width:24px;">${ho}</span>
        <span style="font-size:8.6px;color:${TXT3};flex:1;overflow:hidden;white-space:nowrap;">${E(h.label||h.date||"")}</span>
        ${diff!==null?`<span style="font-size:9.2px;font-weight:700;color:${dc};">${da}</span>`:""}
      </div>`;
    }).join("");
    growthHtml=lineSvg+snapList;
  }

  // ── 훈련 추천 (TOP 3 약점, 추천 1개씩) ──
  let trainHtml="<div style='font-size:9.2px;color:"+TXT4+";'>능력치 데이터 없음</div>";
  {
    const catalog=trainCatalog||{};
    const scored=abilities.map(ab=>({ab,score:abScore(ab,p.attrs?.[ab.key])})).filter(x=>x.score!==null).sort((a,b)=>a.score-b.score);
    const weak3=scored.slice(0,Math.max(3,scored.filter(x=>x.score<60).length)).slice(0,3);
    if(weak3.length>0){
      trainHtml=weak3.map(({ab,score})=>{
        const gi=groups.findIndex(g=>g.id===ab.group); const gc=grpC[gi<0?0:gi%grpC.length];
        const recs=(catalog[ab.group]||[]).slice(0,2);
        const badge=score<60?`<span style="font-size:8px;color:#d8443a;font-weight:700;"> ⚠</span>`:"";
        const recItems=recs.map((r,i)=>`<div style="font-size:8.6px;color:${TXT2};padding:2px 5px;background:${BG3};border-radius:3px;margin-top:2px;">${i+1}. ${E(r)}</div>`).join("");
        return `<div style="border-left:2px solid ${gc};padding:4px 7px;background:${BG3};border-radius:0 4px 4px 0;margin-bottom:5px;">
          <div style="display:flex;align-items:center;gap:5px;margin-bottom:2px;">
            <span style="font-size:10.3px;font-weight:700;color:${gc};">${E(ab.label)}</span>
            <span style="background:${gc}33;color:${gc};border-radius:2px;padding:0 4px;font-size:9.2px;font-weight:700;">${score}</span>
            ${badge}
          </div>
          ${recItems}
        </div>`;
      }).join("");
    }
  }

  const body=`
  <!-- 헤더: 진한 네이비 배경 -->
  <div style="background:${HDR};border-radius:7px 7px 0 0;padding:10px 14px;display:flex;align-items:center;gap:12px;margin-bottom:0;border-bottom:3px solid ${GOLD};">
    ${photoEl.replace(/border:2px solid [^;]+/, `border:2px solid ${GOLD}44`)}
    <div style="flex:1;min-width:0;">
      <div style="font-size:7.5px;letter-spacing:2.5px;color:${GOLD};font-weight:700;text-transform:uppercase;margin-bottom:2px;">EZRA FOOTBALL CLUB · Player Report</div>
      <div style="font-size:22px;font-weight:900;letter-spacing:0.5px;line-height:1.1;color:#ffffff;">${E(p.name)}</div>
      <div style="display:flex;gap:7px;flex-wrap:wrap;margin-top:4px;">
        <span style="font-size:9px;color:#a0c0e8;"><b style="color:#c8ddf4;">포지션</b> ${E(p.pos||"-")}</span>
        ${p.age?`<span style="font-size:9px;color:#a0c0e8;"><b style="color:#c8ddf4;">나이</b> ${p.age}</span>`:""}
        ${p.number?`<span style="font-size:9px;color:#a0c0e8;"><b style="color:#c8ddf4;">#</b>${E(String(p.number))}</span>`:""}
        ${p.club?`<span style="font-size:9px;color:#a0c0e8;"><b style="color:#c8ddf4;">구단</b> ${E(p.club)}</span>`:""}
        ${teamName?`<span style="font-size:9px;color:#a0c0e8;">${E(teamName)}</span>`:""}
        <span style="font-size:9px;color:#7090b0;margin-left:auto;">${date}</span>
      </div>
    </div>
    <div style="text-align:center;flex-shrink:0;">
      ${ovrRing.replace(/fill="none" stroke="[^"]*" stroke-width="4"\/><circle/, `fill="none" stroke="#1e3a60" stroke-width="4"/><circle`)}
      <div style="font-size:7.5px;color:${ovrC};font-weight:700;margin-top:2px;letter-spacing:1px;">OVR</div>
    </div>
    <div style="text-align:center;flex-shrink:0;background:rgba(255,255,255,0.08);border:1px solid rgba(255,255,255,0.15);border-radius:6px;padding:6px 10px;">
      <div style="font-size:7.5px;color:#7090b0;margin-bottom:1px;">최적 포지션</div>
      <div style="font-size:20px;font-weight:900;color:${posC[topPos]||GOLD};">${topPos}</div>
    </div>
  </div>

  <!-- 헤더 하단 연결 바 -->
  <div style="background:${HDR};height:3px;margin-bottom:0;"></div>

  <!-- 콘텐츠 패딩 래퍼 -->
  <div style="padding:8px 10px;flex:1;display:flex;flex-direction:column;min-height:0;">

  <!-- 메인 3단 -->
  <div class="row" style="display:flex;gap:6px;margin-bottom:6px;flex:1.4;">
    <!-- 1단: 레이더 + 카테고리 점수 -->
    <div style="flex:1;min-width:0;border:1px solid ${BORDER};border-radius:6px;overflow:hidden;background:${BG2};display:flex;flex-direction:column;min-height:0;">
      <div style="background:${HDR};padding:5px 8px;"><span style="font-size:8.5px;font-weight:700;color:${HDR_T};letter-spacing:1.5px;">레이더 &amp; 카테고리</span></div>
      <div style="padding:7px;flex:1;display:flex;flex-direction:column;">
      <div class="fill" style="justify-content:space-evenly;"><div style="display:flex;justify-content:center;margin-bottom:6px;">${radarSvg}</div>
      <div>${groupBars}</div></div>
      </div>
    </div>
    <!-- 2단: 포지션 적합도 -->
    <div style="flex:1;min-width:0;border:1px solid ${BORDER};border-radius:6px;overflow:hidden;background:${BG2};display:flex;flex-direction:column;min-height:0;">
      <div style="background:${HDR};padding:5px 8px;"><span style="font-size:8.5px;font-weight:700;color:${HDR_T};letter-spacing:1.5px;">포지션 적합도</span></div>
      <div style="padding:7px;flex:1;display:flex;flex-direction:column;">
      <div class="fill">${fitRows}
      <div style="margin-top:7px;border-top:1px solid ${BORDER2};padding-top:5px;">
        <div style="font-size:7.5px;color:${TXT4};margin-bottom:3px;letter-spacing:0.5px;">TOP 3 핵심 능력치</div>
        ${top3Chips}
      </div></div>
      </div>
    </div>
    <!-- 3단: 능력치 분석 (2열) -->
    <div style="flex:1.1;min-width:0;border:1px solid ${BORDER};border-radius:6px;overflow:hidden;background:${BG2};display:flex;flex-direction:column;min-height:0;">
      <div style="background:${HDR};padding:5px 8px;"><span style="font-size:8.5px;font-weight:700;color:${HDR_T};letter-spacing:1.5px;">능력치 분석</span></div>
      <div style="padding:7px;flex:1;display:flex;flex-direction:column;">
      <div class="fill">${abilityHtml}</div>
      </div>
    </div>
  </div>

  <!-- 하단 2단: 성장 추적(좁) | 훈련 추천(넓) -->
  <div class="row" style="display:flex;gap:6px;margin-bottom:6px;flex:1;">
    <div style="flex:1;min-width:0;border:1px solid ${BORDER};border-radius:6px;overflow:hidden;background:${BG2};display:flex;flex-direction:column;min-height:0;">
      <div style="background:${HDR};padding:5px 8px;"><span style="font-size:8.5px;font-weight:700;color:${HDR_T};letter-spacing:1.5px;">📈 성장 추적 (스냅샷 ${hist.length}회)</span></div>
      <div style="padding:7px;flex:1;display:flex;flex-direction:column;">
      <div class="fill">${growthHtml}</div>
      </div>
    </div>
    <div style="flex:1.6;min-width:0;border:1px solid ${BORDER};border-radius:6px;overflow:hidden;background:${BG2};display:flex;flex-direction:column;min-height:0;">
      <div style="background:${HDR};padding:5px 8px;"><span style="font-size:8.5px;font-weight:700;color:${HDR_T};letter-spacing:1.5px;">⚽ 맞춤 훈련 추천</span></div>
      <div style="padding:7px;flex:1;display:flex;flex-direction:column;">
      <div class="fill" style="justify-content:space-evenly;">${trainHtml}</div>
      </div>
    </div>
  </div>

  <div style="padding-top:5px;border-top:1.5px solid ${BORDER2};font-size:8px;color:${TXT4};text-align:center;letter-spacing:1.5px;">EZRA FOOTBALL CLUB · ${E(p.name)} · ${date}</div>
  </div>`; /* 콘텐츠 패딩 래퍼 닫기 */

  return `<!DOCTYPE html><html lang="ko"><head><meta charset="UTF-8"/>
<title>${E(p.name)} 선수 리포트</title>
<style>
  @page { margin:5mm; size:A4 portrait; }
  *{ box-sizing:border-box; -webkit-print-color-adjust:exact; print-color-adjust:exact; }
  body{ margin:0; background:#e8eef8; color:#0d1b30; font-family:'Malgun Gothic','Apple SD Gothic Neo','Nanum Gothic',sans-serif; }
  html,body{ height:100%; }
  .sheet{ max-width:760px; margin:12px auto; padding:0; display:flex; flex-direction:column; min-height:1075px; background:#f2f6fc; border-radius:12px; border:1.5px solid #b0c4de; box-shadow:0 4px 24px rgba(14,32,64,0.10); overflow:hidden; }
  .fill{ flex:1; display:flex; flex-direction:column; justify-content:space-between; min-height:0; overflow:hidden; }
  .col{ flex:1; display:flex; flex-direction:column; justify-content:space-between; overflow:hidden; }
  .toolbar{ text-align:center; margin:10px 0; }
  .wm{ position:fixed; left:50%; top:50%; width:150mm; max-width:86vw; transform:translate(-50%,-50%); opacity:0.06; pointer-events:none; z-index:50; }
  .toolbar button{ font-size:14.9px; padding:8px 24px; cursor:pointer; border-radius:6px; border:none; background:#16428a; color:#ffffff; font-weight:700; }
  @media print{
    .toolbar{ display:none; }
    html,body{ width:210mm; height:297mm; overflow:hidden; background:#e8eef8 !important; }
    .sheet{
      max-width:none; width:100%; padding:0; margin:0;
      height:287mm; min-height:0; overflow:hidden;
      border-radius:0; border:none; box-shadow:none;
      background:#f2f6fc !important;
    }
    .row{ overflow:hidden; min-height:0; margin-bottom:4px !important; }
    .fill{ overflow:hidden; }
    .col{ overflow:hidden; }
  }
</style></head><body>
<div class="toolbar"><button onclick="window.print()">🖨 인쇄하기</button></div>
<img class="wm" src="${location.origin}/crest.png" alt="" aria-hidden="true"/>
<div class="sheet">${body}</div>
</body></html>`;
}

function pitchSvgForPrint(formationName, lineup, players, slotPositions, slotPosOverrides, abilities){
  const slots = FORMATIONS[formationName] || [];
  const {x0,x1,y0,y1} = PITCH_BOUNDS;
  // 화면의 피치와 동일하게 잔디 줄무늬(초록)를 그린다
  const stripes = [0,1,2,3,4,5,6].map(i =>
    `<rect x="0" y="${i*23}" width="100" height="11.5" fill="${i%2===0?"#0a2010":"#0c2412"}" />`
  ).join("");
  const markers = slots.map((slot,i) => {
    const pid = lineup[i];
    const p = players.find(x=>x.id===pid) || null;
    const pos = (slotPositions && slotPositions[i]) || slot;
    const curPos = (slotPosOverrides && slotPosOverrides[i]) || slot.p;
    const label = p ? escapeHtml(p.name) : escapeHtml(curPos);
    const hasNum = p && p.number!==undefined && p.number!==null && p.number!=="";
    const num = hasNum ? escapeHtml(String(p.number)) : "";
    const svgX = pos.x;
    const svgY = pos.y * 1.58;
    // 배치된 선수는 OVR 색, 빈 슬롯은 회색 — 화면과 동일한 색 체계
    const c = p ? getColor(ovrFrom(p.attrs, abilities)) : "#6f97c4";
    const inner = num || (p ? "" : "·");
    return `<circle cx="${svgX}" cy="${svgY}" r="4.6" fill="rgba(6,20,12,0.55)" stroke="${c}" stroke-width="1" />`
      + `<text x="${svgX}" y="${(svgY+1.5).toFixed(1)}" text-anchor="middle" font-size="4.2" font-weight="700" fill="${c}">${inner}</text>`
      + `<text x="${svgX}" y="${(svgY+8.2).toFixed(1)}" text-anchor="middle" font-size="3.6" font-weight="700" fill="#ffffff">${label}</text>`;
  }).join("");

  return `<svg viewBox="0 0 100 158" width="320" height="506" style="max-width:100%;height:auto;border-radius:8px;">`
    + `<rect x="0" y="0" width="100" height="158" fill="#0a2010" />`
    + stripes
    + `<rect x="${x0}" y="${y0}" width="${x1-x0}" height="${y1-y0}" fill="none" stroke="#2e6b42" stroke-width="0.7" />`
    + `<line x1="${x0}" y1="79" x2="${x1}" y2="79" stroke="#2e6b42" stroke-width="0.6" />`
    + `<circle cx="50" cy="79" r="12" fill="none" stroke="#2e6b42" stroke-width="0.6" />`
    + `<rect x="22" y="${y0}" width="56" height="20" fill="none" stroke="#2e6b42" stroke-width="0.6" />`
    + `<rect x="22" y="135" width="56" height="20" fill="none" stroke="#2e6b42" stroke-width="0.6" />`
    + markers
    + `</svg>`;
}

function radarSvgForPrint(attrs, abilities, radar){
  const axList = (radar && radar.length) ? radar : DEFAULT_RADAR;
  const n = axList.length;
  if(n < 3) return ""; // 축이 3개 미만이면 레이더 생략
  const size=200, cx=100, cy=100, r=68;
  const ang = i => (Math.PI*2*i/n) - Math.PI/2;
  const pt = (i,v) => ({x:cx+r*(v/99)*Math.cos(ang(i)), y:cy+r*(v/99)*Math.sin(ang(i))});
  const path = vs => vs.map((v,i)=>{const p=pt(i,v); return `${i===0?"M":"L"}${p.x.toFixed(1)},${p.y.toFixed(1)}`;}).join(" ")+"Z";
  const vals = axList.map(ax=>radarAxisScore(ax, attrs, abilities));
  const grid = [25,50,75,99].map(lvl =>
    `<polygon fill="none" stroke="#d6d2ca" stroke-width="0.6" points="${axList.map((_,i)=>{const p=pt(i,lvl); return `${p.x.toFixed(1)},${p.y.toFixed(1)}`;}).join(" ")}" />`
  ).join("");
  const axes = axList.map((_,i)=>{const p=pt(i,99); return `<line x1="${cx}" y1="${cy}" x2="${p.x.toFixed(1)}" y2="${p.y.toFixed(1)}" stroke="#e6e2db" stroke-width="0.6" />`;}).join("");
  const labels = axList.map((ax,i)=>{const p=pt(i,99); const lx=cx+(p.x-cx)*1.24, ly=cy+(p.y-cy)*1.24; return `<text x="${lx.toFixed(1)}" y="${ly.toFixed(1)}" text-anchor="middle" dominant-baseline="middle" font-size="9" fill="#333" font-weight="700">${escapeHtml(ax.label)}</text>`;}).join("");
  const dots = vals.map((v,i)=>{const p=pt(i,v); return `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="3" fill="#16428a" />`;}).join("");
  return `<svg width="${size}" height="${size}">${grid}${axes}<path d="${path(vals)}" fill="rgba(22,66,138,0.12)" stroke="#16428a" stroke-width="2" />${dots}${labels}</svg>`;
}

// 선수 프린트용 능력치 표(그룹별, 단위 포함)
function buildAbilityPrintTable(attrs, abilities, groups){
  const parts = (groups||[]).map(g => {
    const abs = (abilities||[]).filter(a => a.group === g.id);
    if(!abs.length) return "";
    const rows = abs.map(ab => {
      const raw = attrs?.[ab.key];
      const sc = abScore(ab, raw);
      return `<tr><td>${escapeHtml(ab.label)}${ab.unit?` <span style="color:#93a0b3">(${escapeHtml(ab.unit)})</span>`:""}</td>`
        + `<td style="text-align:right;font-weight:700">${escapeHtml(fmtVal(ab, raw))}</td>`
        + `<td style="text-align:right;color:#5b6b82">${sc!=null?sc:"-"}</td></tr>`;
    }).join("");
    return `<h2>${escapeHtml(g.name)}</h2><table><thead><tr><th>능력치</th><th style="text-align:right">값</th><th style="text-align:right">점수</th></tr></thead><tbody>${rows}</tbody></table>`;
  });
  return parts.join("");
}

function buildLineupTableRows(slots, lineup, players, slotPosOverrides, abilities){
  return slots.map((slot,i) => {
    const pid = lineup[i];
    const p = players.find(x=>x.id===pid) || null;
    const curPos = (slotPosOverrides && slotPosOverrides[i]) || slot.p;
    const v = p ? ovrFrom(p.attrs, abilities) : null;
    const num = p && p.number!==undefined && p.number!==null && p.number!=="" ? escapeHtml(String(p.number)) : "-";
    return `<tr><td>${escapeHtml(curPos)}</td><td>${p?escapeHtml(p.name):"-"}</td><td>${num}</td><td>${p?escapeHtml(p.club||"-"):"-"}</td><td>${v!=null?v:"-"}</td></tr>`;
  }).join("");
}

function buildBenchTableRows(bench, players, abilities){
  return (bench||[]).map(pid => {
    const p = players.find(x=>x.id===pid);
    if(!p) return "";
    const num = p.number!==undefined && p.number!==null && p.number!=="" ? escapeHtml(String(p.number)) : "-";
    return `<tr><td>${escapeHtml(p.pos)}</td><td>${escapeHtml(p.name)}</td><td>${num}</td><td>${escapeHtml(p.club||"-")}</td><td>${ovrFrom(p.attrs, abilities)}</td></tr>`;
  }).join("");
}

function buildLineupPrintBody({teamName,badge,formationName,matchInfo,slots,lineup,players,slotPositions,slotPosOverrides,bench,abilities}){
  const pitch = pitchSvgForPrint(formationName, lineup, players, slotPositions, slotPosOverrides, abilities);
  const rows = buildLineupTableRows(slots, lineup, players, slotPosOverrides, abilities);
  const benchRows = buildBenchTableRows(bench, players, abilities);
  const filled = lineup.filter(Boolean);
  const avg = filled.length ? Math.round(filled.map(pid=>ovrFrom(players.find(p=>p.id===pid)?.attrs||{}, abilities)).reduce((a,b)=>a+b,0)/filled.length) : null;
  return `<h1>${badge?escapeHtml(badge)+" ":""}${escapeHtml(teamName||"베스트 11")}</h1>`
    + `<h2 style="margin-top:0;">포메이션: ${escapeHtml(formationName)}${avg!=null?` · 평균 OVR ${avg}`:""}</h2>`
    + (matchInfo ? `<div class="meta">${escapeHtml(matchInfo)}</div>` : "")
    + `<div class="pitch-wrap">${pitch}</div>`
    + `<h2>선발 라인업</h2>`
    + `<table><thead><tr><th>포지션</th><th>이름</th><th>등번호</th><th>구단</th><th>OVR</th></tr></thead><tbody>${rows}</tbody></table>`
    + (bench && bench.length ? `<h2>벤치</h2><table><thead><tr><th>포지션</th><th>이름</th><th>등번호</th><th>구단</th><th>OVR</th></tr></thead><tbody>${benchRows}</tbody></table>` : "");
}

function buildPlayerPrintBody(p, team, abilities, groups, radarAxes){
  const v = ovrFrom(p.attrs, abilities);
  const radar = radarSvgForPrint(p.attrs, abilities, radarAxes);
  const num = p.number!==undefined && p.number!==null && p.number!=="" ? escapeHtml(String(p.number)) : "-";
  const photo = p.photo
    ? `<img src="${p.photo}" style="width:96px;height:96px;border-radius:50%;object-fit:cover;border:2px solid #16428a;" />`
    : `<div style="width:96px;height:96px;border-radius:50%;border:2px solid #16428a;display:flex;align-items:center;justify-content:center;font-size:26px;font-weight:900;color:#16428a;">${v}</div>`;
  return `<div style="display:flex;align-items:center;gap:20px;">`
    + photo
    + `<div>`
    + `<h1>${escapeHtml(p.name)}</h1>`
    + `<div class="meta">등번호 ${num} · ${escapeHtml(p.pos)}${team?` · ${escapeHtml(team.badge||"")} ${escapeHtml(team.name||"")}`:""}</div>`
    + `<div class="meta">나이 ${p.age??"-"} · 구단 ${escapeHtml(p.club||"-")} · OVR ${v}</div>`
    + `</div></div>`
    + (radar ? `<h2>능력치 레이더</h2><div class="pitch-wrap">${radar}</div>` : "")
    + buildAbilityPrintTable(p.attrs, abilities, groups);
}

function buildLineupShareText({teamName,formationName,matchInfo,slots,lineup,players,slotPosOverrides,bench}){
  const lines = [];
  lines.push(`⚽ ${teamName||"베스트 11"} - ${formationName}`);
  if(matchInfo) lines.push(matchInfo);
  lines.push("");
  lines.push("[선발 라인업]");
  slots.forEach((slot,i) => {
    const pid = lineup[i];
    const p = players.find(x=>x.id===pid);
    const curPos = (slotPosOverrides && slotPosOverrides[i]) || slot.p;
    const numTag = p && p.number!==undefined && p.number!==null && p.number!=="" ? ` (#${p.number})` : "";
    lines.push(`${curPos} - ${p ? `${p.name}${numTag}` : "미배치"}`);
  });
  if(bench && bench.length){
    lines.push("");
    lines.push("[벤치]");
    bench.forEach(pid => {
      const p = players.find(x=>x.id===pid);
      if(!p) return;
      const numTag = p.number!==undefined && p.number!==null && p.number!=="" ? ` (#${p.number})` : "";
      lines.push(`${p.pos} - ${p.name}${numTag}`);
    });
  }
  return lines.join("\n");
}

async function shareOrCopy(title, text){
  if(navigator.share){
    try { await navigator.share({title, text}); return; }
    catch(e){ if(e?.name === "AbortError") return; }
  }
  try {
    await navigator.clipboard.writeText(text);
    alert("클립보드에 복사되었습니다.");
  } catch {
    alert("공유하기가 지원되지 않는 환경입니다.\n\n"+text);
  }
}

function inferLineupTeam(lineup, players, teamMap, teamFilter){
  if(teamFilter && teamFilter!=="all" && teamFilter!=="none") return teamMap[teamFilter] || null;
  const counts = {};
  lineup.forEach(pid => {
    const p = players.find(x=>x.id===pid);
    if(p?.tid) counts[p.tid] = (counts[p.tid]||0)+1;
  });
  const top = Object.entries(counts).sort((a,b)=>b[1]-a[1])[0];
  return top ? (teamMap[top[0]] || null) : null;
}

// ---------- MAIN ----------

// ---------- 멘탈 설문 (정신력 자가 평가) ----------
const MENTAL_SURVEY = [
  {label:"자신감",attrKey:"leadership",questions:["어려운 상대나 낯선 일 앞에서도 나는 해낼 수 있다고 믿는다","실수나 실패를 한 뒤에도 다시 자신 있게 도전한다","중요한 순간(경기·시험·발표 등)에 내가 해결할 수 있다고 생각한다","나의 강점을 알고 경기와 생활에서 그것을 활용한다"]},
  {label:"집중력",attrKey:"workRate",questions:["주변 소리나 휴대폰 같은 방해에 흔들리지 않고 집중한다","경기든 공부·일이든 끝날 때까지 집중을 유지한다","일이 잘 풀리지 않아도 다시 지금 할 일에 마음을 모은다","훈련이나 해야 할 일을 할 때 딴생각 없이 몰입한다"]},
  {label:"투지·승부욕",attrKey:"aggression",questions:["불리한 상황에서도 끝까지 포기하지 않는다","부딪혀야 하는 어려운 상황을 피하지 않고 맞선다","더 잘하고 싶고 목표를 이루고 싶은 마음이 강하다","힘든 훈련이나 과제도 끝까지 해내려고 노력한다"]},
  {label:"감정 조절",attrKey:"composure",questions:["억울하거나 불공평하다고 느껴도 흥분하지 않고 할 일에 집중한다","실수했을 때 화내기보다 빨리 마음을 추스른다","긴장되는 순간에도 몸과 마음이 굳지 않고 평소처럼 행동한다","다른 사람의 실수에도 짜증 내지 않고 격려한다"]},
  {label:"팀워크·소통",attrKey:"teamwork",questions:["팀이나 가족·친구에게 내 생각을 먼저 표현하고 소통한다","나 혼자 돋보이기보다 함께 잘되는 것을 더 중요하게 생각한다","주변 사람이 어려워할 때 먼저 도와주려 한다","코치나 주변 사람의 조언을 귀 기울여 듣고 실천하려 한다"]},
  {label:"회복탄력성",attrKey:"vision",questions:["경기에서 지거나 일이 실패해도 다음을 위해 마음을 다잡는다","잘 풀리지 않는 시기에도 더 성실하게 노력하려 한다","비판이나 지적을 들어도 성장의 기회로 받아들인다","부상·슬럼프·힘든 일을 겪어도 다시 일어설 수 있다고 믿는다"]},
  {label:"경기 지능·판단력",attrKey:"decisions",questions:["상황을 빠르게 파악하고 다음에 일어날 일을 예측한다","선택의 순간에 상황에 맞는 결정을 내린다","문제가 생기면 원인을 찾아 해결 방법을 생각한다","상황이 바뀌면 내 역할과 행동을 스스로 조절한다"]},
];

function QuickInputModal({ab, color, initVal, onSave, onClose}){
  const [tmpVal, setTmpVal] = useState(initVal!=null&&initVal!==""?String(initVal):"");
  const adjust = d => {
    const cur = tmpVal===""?(ab.min??0):Number(tmpVal);
    setTmpVal(String(Math.min(ab.max??100, Math.max(ab.min??0, cur+d))));
  };
  const commit = () => {
    if(tmpVal==="") { onSave(null); return; }
    const n = Number(tmpVal);
    const v = ab.unit ? n : Math.min(ab.max??100, Math.max(ab.min??0, Math.round(n)));
    onSave(v);
  };
  const presets = ab.unit ? [] : [40,50,60,70,75,80,85,90,95,99];
  return (
    <div onClick={onClose} style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.65)",zIndex:3000,display:"flex",alignItems:"center",justifyContent:"center"}}>
      <div onClick={e=>e.stopPropagation()} style={{background:"#ffffff",border:`2px solid ${color}`,borderRadius:14,padding:"22px 24px",minWidth:290,maxWidth:350,boxShadow:"0 10px 40px rgba(0,0,0,0.7)"}}>
        <div style={{fontSize:10,color:"#6b7a90",marginBottom:4,letterSpacing:1,textTransform:"uppercase"}}>능력치 입력</div>
        <div style={{fontSize:17,fontWeight:700,color:color,marginBottom:18,fontFamily:"'Barlow Condensed',sans-serif"}}>
          {ab.label}{ab.unit?<span style={{fontSize:11,color:"#6b7a90",fontWeight:400}}> ({ab.unit})</span>:null}
        </div>
        <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:16}}>
          <button onPointerDown={()=>adjust(-1)} style={{width:50,height:50,fontSize:26,fontWeight:700,background:"#ffffff",border:`1px solid ${color}66`,color:color,borderRadius:10,cursor:"pointer",flexShrink:0,touchAction:"manipulation"}}>−</button>
          <input type="number" value={tmpVal} onChange={e=>setTmpVal(e.target.value)}
            onKeyDown={e=>{if(e.key==="Enter")commit();if(e.key==="Escape")onClose();}}
            autoFocus
            style={{flex:1,fontSize:32,fontWeight:900,color:color,background:"#f6f5f2",border:`2px solid ${color}`,borderRadius:10,textAlign:"center",padding:"8px 4px",outline:"none",fontFamily:"'Barlow Condensed',sans-serif"}} />
          <button onPointerDown={()=>adjust(1)} style={{width:50,height:50,fontSize:26,fontWeight:700,background:"#ffffff",border:`1px solid ${color}66`,color:color,borderRadius:10,cursor:"pointer",flexShrink:0,touchAction:"manipulation"}}>+</button>
        </div>
        {presets.length>0 && (
          <div style={{display:"flex",flexWrap:"wrap",gap:6,marginBottom:18}}>
            {presets.map(v=>(
              <button key={v} onPointerDown={()=>setTmpVal(String(v))}
                style={{padding:"7px 11px",background:String(v)===tmpVal?color:"#14223b",border:`1px solid ${color}55`,color:String(v)===tmpVal?"#ffffff":color,borderRadius:7,fontSize:13,fontWeight:700,cursor:"pointer",fontFamily:"'Barlow Condensed',sans-serif",touchAction:"manipulation"}}>{v}</button>
            ))}
          </div>
        )}
        <div style={{display:"flex",gap:8}}>
          <button onClick={onClose} style={{flex:1,padding:"13px",background:"#ffffff",border:"1px solid #d6d2ca",color:"#6b7a90",borderRadius:9,fontSize:14,fontWeight:700,cursor:"pointer",touchAction:"manipulation"}}>취소</button>
          <button onClick={commit} style={{flex:2,padding:"13px",background:color,border:"none",color:"#14223b",borderRadius:9,fontSize:15,fontWeight:900,cursor:"pointer",touchAction:"manipulation"}}>저장</button>
        </div>
      </div>
    </div>
  );
}

function MentalSurveyModal({player,abilities,onSave,onClose}){
  const SCALE=[1,2,3,4,5];
  const SCALE_LABELS={1:"전혀 아니다",2:"아니다",3:"보통",4:"그렇다",5:"매우 그렇다"};
  const TOTAL_Q=MENTAL_SURVEY.length*4;
  const [answers,setAnswers]=useState(()=>MENTAL_SURVEY.map(d=>d.questions.map(()=>null)));
  const [step,setStep]=useState("survey");
  const answered=answers.flat().filter(x=>x!==null).length;
  const allDone=answered===TOTAL_Q;
  const domainAvgs=MENTAL_SURVEY.map((_d,di)=>{const vals=answers[di].filter(x=>x!==null);return vals.length===4?vals.reduce((s,x)=>s+x,0)/4:null;});
  const attrLabelOf=k=>abilities?.find(a=>a.key===k)?.label||k;
  function toAttrScale(avg){return Math.round(((avg-1)/4)*69+30);}
  function setAnswer(di,qi,val){setAnswers(prev=>prev.map((d,i)=>i===di?d.map((v,j)=>j===qi?val:v):d));}
  function handleSave(){const u={};MENTAL_SURVEY.forEach((d,di)=>{const avg=domainAvgs[di];if(avg!==null)u[d.attrKey]=toAttrScale(avg);});onSave(u);}
  return (
    <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.88)",display:"flex",alignItems:"flex-start",justifyContent:"center",zIndex:1000,overflowY:"auto",padding:"16px 0",WebkitOverflowScrolling:"touch"}}>
      <div style={{background:"#ffffff",border:"1px solid #d6d2ca",borderRadius:10,width:"min(520px,94vw)",display:"flex",flexDirection:"column",maxHeight:"92vh",position:"relative",overflow:"hidden",isolation:"isolate"}}>
        <img src="/crest.png" alt="" aria-hidden="true" style={{position:"absolute",left:"50%",top:"55%",width:"78%",maxWidth:400,transform:"translate(-50%,-50%)",opacity:0.07,pointerEvents:"none",zIndex:-1}} />
        <div style={{padding:"14px 16px",borderBottom:"3px solid #f5b133",background:"#16428a",flexShrink:0}}>
          <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:step==="survey"?8:0}}>
            <img src="/elephant-logo.png" alt="EZRA" style={{width:36,height:36,flexShrink:0}} />
            <div style={{flex:1}}>
              <div style={{fontFamily:"'Oswald',sans-serif",fontSize:10,fontWeight:600,color:"#f5b133",letterSpacing:2}}>EZRA FM · MENTAL SURVEY</div>
              <div style={{fontFamily:"'Oswald',sans-serif",fontSize:16,fontWeight:700,color:"#ffffff",letterSpacing:0.5}}>멘탈 설문 측정</div>
              <div style={{fontSize:11,color:"#dce6f7",marginTop:2}}>{player?.name} · 정신력 자가 평가 (28문항)</div>
              <div style={{fontSize:10,color:"#f5b133",marginTop:2}}>축구할 때와 생활(학교·일·가정)의 내 모습을 함께 떠올리며 답해 주세요</div>
            </div>
            <button onClick={onClose} style={{background:"transparent",border:"none",color:"#dce6f7",fontSize:20,cursor:"pointer",lineHeight:1,padding:"4px 6px"}}>✕</button>
          </div>
          {step==="survey"&&<><div style={{height:5,background:"rgba(255,255,255,0.22)",borderRadius:3,overflow:"hidden"}}><div style={{width:`${(answered/TOTAL_Q)*100}%`,height:"100%",background:"#f5b133",borderRadius:3,transition:"width 0.25s"}} /></div><div style={{fontSize:10,color:"#dce6f7",marginTop:3,textAlign:"right"}}>{answered} / {TOTAL_Q} 문항 완료</div></>}
          {step==="preview"&&<div style={{fontSize:12,color:"#f5b133",fontWeight:700,marginTop:4}}>✅ 28문항 완료 — 결과 확인 후 저장하세요</div>}
        </div>
        {step==="survey"&&(
          <div style={{flex:1,overflowY:"auto",padding:"12px 16px",WebkitOverflowScrolling:"touch"}}>
            {MENTAL_SURVEY.map((domain,di)=>(
              <div key={di} style={{marginBottom:20}}>
                <div style={{fontSize:13,fontWeight:700,color:"#2a4a7a",letterSpacing:0.5,marginBottom:8,paddingBottom:5,borderBottom:"1px solid #e6e2db",fontFamily:"'Oswald',sans-serif",display:"flex",alignItems:"center",gap:6,flexWrap:"wrap"}}>
                  <span style={{color:"#b7791f"}}>{di+1}.</span> {domain.label}
                  <span style={{fontSize:10,color:"#6b7a90",fontWeight:400,fontFamily:"'Barlow Condensed',sans-serif"}}>→ {attrLabelOf(domain.attrKey)}</span>
                  {answers[di].filter(x=>x!==null).length===4&&<span style={{fontSize:10,color:"#1f9d55",marginLeft:"auto"}}>✓ 완료</span>}
                </div>
                {domain.questions.map((q,qi)=>{
                  const val=answers[di][qi];const qNum=di*4+qi+1;
                  return (
                    <div key={qi} style={{marginBottom:12,background:"rgba(255,255,255,0.55)",borderRadius:7,padding:"10px 12px"}}>
                      <div style={{fontSize:12,color:"#5b6b82",marginBottom:8,lineHeight:1.55}}><span style={{color:"#6b7a90",fontWeight:700}}>{qNum}. </span>{q}</div>
                      <div style={{display:"flex",gap:4,marginBottom:4}}>
                        {SCALE.map(s=><button key={s} onClick={()=>setAnswer(di,qi,s)} style={{flex:1,padding:"8px 2px",background:val===s?"#b7791f":"#ffffff",border:val===s?"1px solid #b7791f":"1px solid #cfd6e2",color:val===s?"#ffffff":"#5b6b82",borderRadius:5,fontSize:14,fontWeight:700,fontFamily:"'Barlow Condensed',sans-serif",cursor:"pointer"}} title={SCALE_LABELS[s]}>{s}</button>)}
                      </div>
                      <div style={{display:"flex",justifyContent:"space-between",fontSize:9,color:"#6b7a90"}}><span>전혀 아니다</span><span>매우 그렇다</span></div>
                    </div>
                  );
                })}
              </div>
            ))}
          </div>
        )}
        {step==="preview"&&(
          <div style={{flex:1,overflowY:"auto",padding:"14px 16px",WebkitOverflowScrolling:"touch"}}>
            <div style={{fontFamily:"'Oswald',sans-serif",fontSize:13,fontWeight:700,color:"#b7791f",marginBottom:10}}>📊 영역별 평균 점수</div>
            <div style={{fontSize:11,color:"#5b6b82",marginBottom:12}}>아래 점수가 선수의 정신 능력치에 반영됩니다.</div>
            {MENTAL_SURVEY.map((domain,di)=>{
              const avg=domainAvgs[di];const attrLabel=attrLabelOf(domain.attrKey);const attrScore=avg!==null?toAttrScale(avg):null;
              return (
                <div key={di} style={{display:"flex",alignItems:"center",gap:10,padding:"10px 12px",background:"rgba(255,255,255,0.6)",border:"1px solid #e6e2db",borderRadius:7,marginBottom:7}}>
                  <div style={{flex:1}}>
                    <div style={{fontSize:12,fontWeight:700,color:"#14223b",marginBottom:2}}>{domain.label}</div>
                    <div style={{fontSize:10,color:"#6b7a90"}}>→ {attrLabel}</div>
                    <div style={{marginTop:5,height:4,background:"#ffffff",borderRadius:2,overflow:"hidden"}}><div style={{width:attrScore?`${attrScore}%`:"0%",height:"100%",background:getColor(attrScore||0),borderRadius:2}} /></div>
                  </div>
                  <div style={{textAlign:"right",flexShrink:0}}>
                    <div style={{fontSize:17,fontWeight:900,color:"#2a4a7a",fontFamily:"'Oswald',sans-serif"}}>{avg!==null?avg.toFixed(1):"-"}<span style={{fontSize:10,color:"#6b7a90"}}> / 5</span></div>
                    <div style={{fontSize:12,fontWeight:700,color:getColor(attrScore||0)}}>{attrScore||"-"}<span style={{fontSize:9,color:"#6b7a90"}}> / 99</span></div>
                  </div>
                </div>
              );
            })}
            <div style={{marginTop:12,padding:"10px 12px",background:"#eef0f4",border:"1px solid #d6d2ca",borderRadius:7,fontSize:10,color:"#5b6b82",lineHeight:1.8}}>
              <div style={{fontWeight:700,color:"#2a4a7a",marginBottom:5,fontSize:11}}>🔗 능력치 매칭 안내</div>
              {MENTAL_SURVEY.map((d,i)=>(<div key={i} style={{display:"flex",alignItems:"center",gap:6}}><span style={{color:"#2a4a7a"}}>{d.label}</span><span style={{color:"#6b7a90"}}>→</span><span style={{color:"#b7791f"}}>{attrLabelOf(d.attrKey)}</span></div>))}
              <div style={{marginTop:6,fontSize:9,color:"#6b7a90"}}>설문 점수(1–5)는 능력치 범위(30–99)로 변환됩니다.</div>
            </div>
          </div>
        )}
        <div style={{padding:"10px 16px",borderTop:"1px solid #e6e2db",flexShrink:0,display:"flex",gap:8}}>
          {step==="survey"&&<><button onClick={onClose} style={{background:"#f4f6f9",border:"1px solid #d6d2ca",color:"#6b7a90",borderRadius:5,padding:"9px 14px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,cursor:"pointer"}}>취소</button><button onClick={()=>setStep("preview")} disabled={!allDone} style={{flex:1,background:allDone?"#16428a":"#ffffff",border:"none",color:allDone?"#fff":"#6b7a90",borderRadius:5,padding:"9px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,fontWeight:700,cursor:allDone?"pointer":"default",opacity:allDone?1:0.6}}>{allDone?"완료 → 결과 확인":`완료 (${answered}/${TOTAL_Q} 답변)`}</button></>}
          {step==="preview"&&<><button onClick={()=>setStep("survey")} style={{background:"#f4f6f9",border:"1px solid #d6d2ca",color:"#6b7a90",borderRadius:5,padding:"9px 14px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,cursor:"pointer"}}>← 수정</button><button onClick={handleSave} style={{flex:1,background:"linear-gradient(135deg,#f5b133,#e09a22)",border:"none",color:"#14223b",borderRadius:5,padding:"9px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,fontWeight:700,cursor:"pointer"}}>✅ 저장하기</button></>}
        </div>
      </div>
    </div>
  );
}

export default function App(){
  const [nav, setNav] = useState("선수");
  const [teams, setTeams] = useState(INIT_TEAMS);
  const [players, setPlayers] = useState(INIT_PLAYERS);
  const [sel, setSel] = useState(INIT_PLAYERS[0]);
  const [dtab, setDtab] = useState("개요");
  const [aCat, setACat] = useState("g_tech"); // 능력치 탭에서 선택된 그룹 id
  const [editing, setEditing] = useState(false);
  const [editD, setEditD] = useState(null);
  const [quickInput, setQuickInput] = useState(null); // {ab, color} for touch quick-edit
  const [adding, setAdding] = useState(false);
  const [newP, setNewP] = useState(null);
  const [fTeam, setFTeam] = useState("all");
  const [search, setSearch] = useState("");
  const [newTeam, setNewTeam] = useState({name:"",badge:"🏆",color:"#16428a"});
  const [addTeam, setAddTeam] = useState(false);
  const [snapModal, setSnapModal] = useState(false);
  const [importOpen, setImportOpen] = useState(false); // 아카데미 회원 불러오기
  const [importText, setImportText] = useState("");
  const [importPreview, setImportPreview] = useState(null); // {fresh, skipped, raw}
  const [importManual, setImportManual] = useState(false);
  const [snapLabel, setSnapLabel] = useState("");
  const [selPosTab, setSelPosTab] = useState(null);
  const [formation, setFormation] = useState("11v11 · 4-3-3");
  const [lineup, setLineup] = useState(Array(11).fill(null));
  const [selSlot, setSelSlot] = useState(null);
  const [slotPositions, setSlotPositions] = useState({});
  const [slotPosOverrides, setSlotPosOverrides] = useState({});
  const [formFilter, setFormFilter] = useState("all");
  const [bench, setBench] = useState([]);
  const [showBench, setShowBench] = useState(true);
  const [showZones, setShowZones] = useState(false);
  const [showChannels, setShowChannels] = useState(false);
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [sidebarViewMode, setSidebarViewMode] = useState("all"); // "all" | "position"
  const [cardMode, setCardMode] = useState("stats"); // "stats" | "number" | "position"
  const [cmpScope, setCmpScope] = useState("all"); // 평균 비교 대상: all | pos | team
  const [schema, setSchema] = useState(DEFAULT_SCHEMA); // 사용자 편집 가능한 능력치 스키마
  const [attrMgrOpen, setAttrMgrOpen] = useState(false); // 능력치 관리 모달
  const [trainCatalog, setTrainCatalog] = useState(DEFAULT_TRAINING_CATALOG); // 훈련 카탈로그
  const [trainCatalogOpen, setTrainCatalogOpen] = useState(false); // 훈련 카탈로그 편집 모달
  const [recFormOpen, setRecFormOpen] = useState(false); // 추천 포메이션 모달
  const [playerReportOpen, setPlayerReportOpen] = useState(false); // 선수 리포트 모달
  const [motionTabOpen, setMotionTabOpen] = useState(false); // 모션탭 불러오기 모달
  const [mtFile, setMtFile] = useState(null);
  const [mtRows, setMtRows] = useState(null);
  const [mtAgg, setMtAgg] = useState("best");
  const [mtTypes, setMtTypes] = useState(() => { try { const s=localStorage.getItem("ezra_mt_types"); return s?JSON.parse(s):DEFAULT_MT_TYPES; } catch{ return DEFAULT_MT_TYPES; } });
  const [mtMap, setMtMap] = useState({...DEFAULT_MT_MAP});
  const [mtMsg, setMtMsg] = useState("");
  const [mtEditOpen, setMtEditOpen] = useState(false); // 훈련 항목 편집 UI
  const [mtNewLabel, setMtNewLabel] = useState("");
  const [mtNewCol, setMtNewCol] = useState("반응시간(평균)");
  const [mtNewDir, setMtNewDir] = useState("low");
  const [mtNewMin, setMtNewMin] = useState("");
  const [mtNewMax, setMtNewMax] = useState("");
  const [radarEditOpen, setRadarEditOpen] = useState(false); // 선수별 레이더 편집 모달
  const [mentalSurveyPlayer, setMentalSurveyPlayer] = useState(null); // 멘탈 설문 대상 선수
  const [radarGroup, setRadarGroup] = useState(null); // 그룹 레이더 드릴다운 대상(그룹 id) / null=오버뷰

  const [matches, setMatches] = useState([]);
  const [activeMatchId, setActiveMatchId] = useState(null);
  const [addingMatch, setAddingMatch] = useState(false);
  const [newMatch, setNewMatch] = useState({date:TODAY, opponent:"", homeAway:"home", competition:""});

  const photoRef = useRef();
  const editPhotoRef = useRef();
  const profilePhotoRef = useRef();

  const [user, setUser] = useState(null);
  const [authLoading, setAuthLoading] = useState(true);
  const [cloudReady, setCloudReady] = useState(false);
  const [cloudError, setCloudError] = useState(null);
  const [retryTick, setRetryTick] = useState(0);

  function loadLocalData(){
    const sp = localStorage.getItem("ezra-players");
    const st = localStorage.getItem("ezra-teams");
    const sm = localStorage.getItem("ezra-matches");
    const ss = localStorage.getItem("ezra-schema");
    const sc = localStorage.getItem("ezra-training-catalog");
    const p = sp ? JSON.parse(sp) : INIT_PLAYERS;
    const t = st ? JSON.parse(st) : INIT_TEAMS;
    const m = sm ? JSON.parse(sm) : [];
    setPlayers(p); setSel(p[0]||null); setTeams(t); setMatches(m);
    setSchema(ss ? normalizeSchema(JSON.parse(ss)) : DEFAULT_SCHEMA);
    setTrainCatalog(sc ? JSON.parse(sc) : DEFAULT_TRAINING_CATALOG);
  }

  // 이 기기가 마지막으로 동기화한 클라우드 버전의 시각(uid별로 저장) — 기기 간 자동 동기화 기준점
  function getLocalSyncedAt(uid){
    return Number(localStorage.getItem(`ezra-syncedAt-${uid}`)) || 0;
  }
  function setLocalSyncedAt(uid, ts){
    localStorage.setItem(`ezra-syncedAt-${uid}`, String(ts));
  }

  // 로그인 상태 감지
  useEffect(() => {
    const unsub = onAuthStateChanged(auth, u => { setUser(u); setAuthLoading(false); });
    return unsub;
  }, []);

  // 로그아웃 상태: 이 기기(localStorage)의 데이터를 불러옴
  useEffect(() => {
    if(!user){ setCloudReady(false); setCloudError(null); loadLocalData(); }
  }, [user]);

  // 로그인 상태: Firestore의 클라우드 데이터를 우선 확인.
  // 여러 기기를 오갈 때 매번 "어느 쪽을 쓸지" 묻지 않도록, updatedAt 타임스탬프를 기준으로
  // 더 최신 쪽을 자동으로 채택한다 (마지막에 저장한 기기의 데이터가 항상 이긴다).
  // 클라우드 접근에 실패하면(권한/네트워크 오류) "동기화됨"으로 위장하지 않고 에러를 표시한다.
  useEffect(() => {
    if(!user) return;
    let cancelled = false;
    setCloudReady(false);
    setCloudError(null);
    (async () => {
      try {
        const ref = doc(db, "users", user.uid);
        const snap = await getDoc(ref);
        if(cancelled) return;
        if(snap.exists()){
          const data = snap.data();
          const cloudUpdatedAt = data.updatedAt || 0;
          const localSyncedAt = getLocalSyncedAt(user.uid);
          if(cloudUpdatedAt >= localSyncedAt){
            // 클라우드가 이 기기가 마지막으로 알던 것과 같거나 더 최신 → 클라우드 데이터를 그대로 채택
            const cloudPlayers = data.players || [];
            const cloudTeams = data.teams || [];
            const cloudMatches = data.matches || [];
            setPlayers(cloudPlayers); setSel(cloudPlayers[0]||null); setTeams(cloudTeams); setMatches(cloudMatches);
            setSchema(data.attrSchema ? normalizeSchema(data.attrSchema) : DEFAULT_SCHEMA);
            setTrainCatalog(data.trainingCatalog || DEFAULT_TRAINING_CATALOG);
            setLocalSyncedAt(user.uid, cloudUpdatedAt);
            setCloudReady(true);
          } else {
            // 이 기기에 클라우드보다 최신인(아직 못 올라간) 데이터가 있음 → 밀어올림
            const ts = Date.now();
            await setDoc(ref, { players, teams, matches, attrSchema: schema, updatedAt: ts });
            setLocalSyncedAt(user.uid, ts);
            setCloudReady(true);
          }
        } else {
          const ts = Date.now();
          await setDoc(ref, { players, teams, matches, attrSchema: schema, updatedAt: ts });
          setLocalSyncedAt(user.uid, ts);
          setCloudReady(true);
        }
      } catch(e){
        console.error("클라우드 데이터 로드 실패", e);
        if(!cancelled) setCloudError(e.code || e.message || String(e));
      }
    })();
    return () => { cancelled = true; };
  }, [user, retryTick]);

  // 로그아웃 상태: 이 기기에만 저장
  useEffect(() => {
    if(user) return;
    localStorage.setItem("ezra-players", JSON.stringify(players));
  }, [players, user]);

  useEffect(() => {
    if(user) return;
    localStorage.setItem("ezra-teams", JSON.stringify(teams));
  }, [teams, user]);

  useEffect(() => {
    if(user) return;
    localStorage.setItem("ezra-matches", JSON.stringify(matches));
  }, [matches, user]);

  useEffect(() => {
    if(user) return;
    localStorage.setItem("ezra-schema", JSON.stringify(schema));
  }, [schema, user]);

  useEffect(() => {
    if(user) return;
    localStorage.setItem("ezra-training-catalog", JSON.stringify(trainCatalog));
  }, [trainCatalog, user]);

  useEffect(() => {
    localStorage.setItem("ezra_mt_types", JSON.stringify(mtTypes));
  }, [mtTypes]);

  // 로그인 상태: 변경될 때마다 자동으로 Firebase에 저장하고, 이 기기의 동기화 시각도 갱신
  useEffect(() => {
    if(!user || !cloudReady) return;
    const ts = Date.now();
    setDoc(doc(db, "users", user.uid), { players, teams, matches, attrSchema: schema, trainingCatalog: trainCatalog, updatedAt: ts }, { merge: true })
      .then(() => setLocalSyncedAt(user.uid, ts))
      .catch(e => { console.error("클라우드 저장 실패", e); setCloudError(e.code || e.message || String(e)); });
  }, [players, teams, matches, schema, trainCatalog, user, cloudReady]);

  async function handleLogin(){
    try { await signInWithPopup(auth, googleProvider); }
    catch(e){ console.error(e); alert("로그인 실패: " + e.message); }
  }
  function handleLogout(){ signOut(auth); }

  function retryCloudSync(){
    setCloudError(null);
    setRetryTick(t => t+1);
  }

  // ── 능력치 스키마 편집 (그룹/능력치 CRUD) ──
  // 선수 데이터(attrs)는 절대 건드리지 않는다. 능력치 key는 불변이라 이름 변경/삭제해도 값이 안전하게 유지된다.
  function updateSchema(mut){ setSchema(s => normalizeSchema(mut(structuredClone(s)))); }
  function addGroup(){ const id="g_"+Date.now(); updateSchema(s=>{ s.groups.push({id,name:"새 그룹"}); return s; }); setACat(id); }
  function renameGroup(id,name){ updateSchema(s=>{ const g=s.groups.find(x=>x.id===id); if(g) g.name=name; return s; }); }
  function deleteGroup(id){
    if(schema.groups.length<=1){ alert("그룹은 최소 1개 필요합니다."); return; }
    const rest = schema.groups.filter(g=>g.id!==id);
    updateSchema(s=>{
      s.groups = s.groups.filter(g=>g.id!==id);
      const fb = s.groups[0]?.id;
      s.abilities.forEach(a=>{ if(a.group===id) a.group=fb; }); // 소속 능력치는 삭제하지 않고 첫 그룹으로 이동
      return s;
    });
    if(aCat===id) setACat(rest[0]?.id || "");
  }
  function addAbility(groupId){ const key="a_"+Date.now()+"_"+Math.floor(Math.random()*1000); updateSchema(s=>{ s.abilities.push({key,label:"새 능력치",group:groupId,unit:"",direction:"high",min:0,max:100}); return s; }); }
  function updateAbility(key, patch){ updateSchema(s=>{ const a=s.abilities.find(x=>x.key===key); if(a) Object.assign(a, patch); return s; }); }
  function deleteAbility(key){ updateSchema(s=>{ s.abilities = s.abilities.filter(a=>a.key!==key); return s; }); } // attrs[key]는 보존

  // ── 레이더 축 편집 (FM식 자유 구성) ──
  function addRadarAxis(){ updateSchema(s=>{ s.radar = (s.radar||[]).concat({id:"r_"+Date.now(),label:"새 축",keys:[]}); return s; }); }
  function renameRadarAxis(id,label){ updateSchema(s=>{ const a=(s.radar||[]).find(x=>x.id===id); if(a) a.label=label; return s; }); }
  function deleteRadarAxis(id){ updateSchema(s=>{ s.radar = (s.radar||[]).filter(a=>a.id!==id); return s; }); }
  function toggleRadarKey(id,key){ updateSchema(s=>{ const a=(s.radar||[]).find(x=>x.id===id); if(a){ a.keys = a.keys.includes(key) ? a.keys.filter(k=>k!==key) : a.keys.concat(key); } return s; }); }

  // ── 선수별 레이더 편집 (선수마다 다른 테스트 항목을 레이더로) ──
  // player.radar가 있으면 그 선수 전용 레이더, 없으면 기본(schema.radar) 사용.
  function updatePlayerRadar(mut){
    if(!sel) return;
    const sid = sel.id;
    // 함수형 업데이트로 연속 호출이 이전 상태에 누적되게(스테일 방지). 최초 편집 시 기본 레이더를 시드로 사용.
    const apply = obj => {
      const base = Array.isArray(obj.radar) ? obj.radar : schema.radar;
      return {...obj, radar: mut(structuredClone(base))};
    };
    setPlayers(ps => ps.map(p => p.id===sid ? apply(p) : p));
    setSel(s => s && s.id===sid ? apply(s) : s);
    if(editing) setEditD(d => d ? apply(d) : d);
  }
  function clearPlayerRadar(){  // 비우고 이 선수만의 축을 새로 만들기 시작
    if(!sel) return; const sid=sel.id;
    setPlayers(ps => ps.map(p => p.id===sid ? {...p, radar: []} : p));
    setSel(s => s && s.id===sid ? {...s, radar: []} : s);
    if(editing) setEditD(d => d ? {...d, radar: []} : d);
  }
  function addPlayerAxisFromAbility(key){
    const ab = abilities.find(a=>a.key===key);
    updatePlayerRadar(axes => axes.concat({ id:"r_"+Date.now()+"_"+Math.floor(Math.random()*1000), label: ab?ab.label:"축", keys:[key] }));
  }
  function addPlayerAxis(){ updatePlayerRadar(axes => axes.concat({ id:"r_"+Date.now(), label:"새 축", keys:[] })); }
  function renamePlayerAxis(id,label){ updatePlayerRadar(axes => axes.map(a=>a.id===id?{...a,label}:a)); }
  function deletePlayerAxis(id){ updatePlayerRadar(axes => axes.filter(a=>a.id!==id)); }
  function togglePlayerAxisKey(id,key){ updatePlayerRadar(axes => axes.map(a => a.id===id ? {...a, keys: a.keys.includes(key)?a.keys.filter(k=>k!==key):a.keys.concat(key)} : a)); }
  function resetPlayerRadar(){
    if(!sel) return;
    setPlayers(ps => ps.map(p => p.id===sel.id ? {...p, radar: null} : p));
    setSel(s => s ? {...s, radar: null} : s);
    if(editing) setEditD(d => d ? {...d, radar: null} : d);
  }

  const teamMap = useMemo(()=>Object.fromEntries(teams.map(t=>[t.id,t])),[teams]);
  // 능력치 스키마 파생값 + OVR(정규화 평균) 로컬 헬퍼 — 컴포넌트 내 모든 ovr() 호출이 이걸 사용
  const groups = schema.groups;
  const abilities = schema.abilities;
  const ovr = (attrs) => ovrFrom(attrs, abilities);
  const abilitiesByGroup = useMemo(() => {
    const m = {};
    groups.forEach(g => { m[g.id] = abilities.filter(a => a.group === g.id); });
    return m;
  }, [schema]);
  const display = editing ? editD : sel;
  // 선수별 레이더: player.radar가 배열이면(빈 배열 포함) 이 선수 전용, 없으면(null) 기본 레이더(schema.radar)
  const usingCustomRadar = Array.isArray(display?.radar);
  const playerRadar = usingCustomRadar ? display.radar : schema.radar;

  // ── 평균 비교: 선택 선수를 비교 대상(전체/같은 포지션/같은 팀)의 평균과 견줌 ──
  const cmpPlayers = useMemo(() => {
    if(!display) return players;
    if(cmpScope==="pos")   return players.filter(p => p.pos === display.pos);
    if(cmpScope==="team")  return players.filter(p => p.tid && p.tid === display.tid);
    if(cmpScope==="age"){ const a=Number(display.age); return Number.isFinite(a) ? players.filter(p=>Number.isFinite(Number(p.age)) && Math.abs(Number(p.age)-a)<=1) : players; } // 같은 나이대(±1)
    if(cmpScope==="gender"){ const g=display.gender||""; return g ? players.filter(p=>(p.gender||"")===g) : players; }
    if(cmpScope==="level"){ const l=display.level||""; return l ? players.filter(p=>(p.level||"")===l) : players; } // 취미/전문 등 수준
    return players;
  }, [players, cmpScope, display?.pos, display?.tid, display?.age, display?.gender, display?.level]);
  const cmpAvg = useMemo(() => {
    const rawSum={}, scoreSum={}, cnt={};
    abilities.forEach(ab => { rawSum[ab.key]=0; scoreSum[ab.key]=0; cnt[ab.key]=0; });
    let ovrSum=0, ovrCnt=0;
    const gSum={}, gCnt={}; groups.forEach(g=>{ gSum[g.id]=0; gCnt[g.id]=0; });
    cmpPlayers.forEach(p => {
      abilities.forEach(ab => {
        const raw = p.attrs?.[ab.key]; const sc = abScore(ab, raw);
        if(sc!=null){ rawSum[ab.key]+=Number(raw); scoreSum[ab.key]+=sc; cnt[ab.key]++; }
      });
      ovrSum += ovrFrom(p.attrs, abilities); ovrCnt++;
      groups.forEach(g => { gSum[g.id]+=groupScore(g.id,p.attrs,abilities); gCnt[g.id]++; });
    });
    const avgRaw={}, avgScore={}, avgGroup={};
    abilities.forEach(ab => { avgRaw[ab.key]=cnt[ab.key]?rawSum[ab.key]/cnt[ab.key]:null; avgScore[ab.key]=cnt[ab.key]?Math.round(scoreSum[ab.key]/cnt[ab.key]):null; });
    groups.forEach(g => { avgGroup[g.id]=gCnt[g.id]?Math.round(gSum[g.id]/gCnt[g.id]):0; });
    return { avgRaw, avgScore, avgGroup, avgOvr: ovrCnt?Math.round(ovrSum/ovrCnt):0, count: cmpPlayers.length };
  }, [cmpPlayers, schema]);
  // 평균 대비 표시(값 축약 + 위/아래 화살표)
  function cmpMark(sc, avgSc){
    if(sc==null || avgSc==null) return {arrow:"", col:"#6b7a90"};
    if(sc>avgSc) return {arrow:"▲", col:"#15803d"};
    if(sc<avgSc) return {arrow:"▼", col:"#d8443a"};
    return {arrow:"=", col:"#6b7a90"};
  }
  const fmtAvg = (ab, v) => v==null ? "-" : (ab.unit ? `${Math.round(v*10)/10}${ab.unit}` : `${Math.round(v)}`);
  useEffect(() => { setRadarGroup(null); }, [sel?.id]); // 선수 바꾸면 레이더는 오버뷰로
  const ovrVal = display ? ovr(display.attrs) : 0;
  const prevSnap = sel?.history?.length>=2 ? sel.history[sel.history.length-2] : null;
  const selTeam = display?.tid ? teamMap[display.tid] : null;

  const filtered = useMemo(()=>players.filter(p=>{
    const tm = fTeam==="all" || p.tid===fTeam || (fTeam==="none"&&!p.tid);
    const sm = p.name.includes(search)||p.pos.includes(search)||p.club.includes(search);
    return tm&&sm;
  }),[players,fTeam,search]);

  const slots = FORMATIONS[formation]||[];
  const formPlayers = formFilter==="all" ? players : players.filter(p=>p.tid===formFilter||(formFilter==="none"&&!p.tid));
  const activeMatch = activeMatchId ? matches.find(m=>m.id===activeMatchId)||null : null;
  const sortedMatches = useMemo(()=>[...matches].sort((a,b)=>a.date.localeCompare(b.date)),[matches]);

  // 사진을 최대 420px로 축소·JPEG 압축해서 data URL 생성 (Firestore 1MB 문서 한도 대비, 클라우드 저장 안정화)
  function processPhoto(file, cb){
    if(!file){ cb(null); return; }
    const fr = new FileReader();
    fr.onload = e => {
      const src = e.target.result;
      const img = new Image();
      img.onload = () => {
        const MAX = 420;
        let w = img.width, h = img.height;
        if(w > MAX || h > MAX){ const s = MAX/Math.max(w,h); w = Math.round(w*s); h = Math.round(h*s); }
        try {
          const c = document.createElement("canvas"); c.width = w; c.height = h;
          c.getContext("2d").drawImage(img, 0, 0, w, h);
          cb(c.toDataURL("image/jpeg", 0.82));
        } catch(err){ console.error("[photo] 축소 실패, 원본 사용:", err); cb(src); }
      };
      img.onerror = () => cb(src);
      img.src = src;
    };
    fr.readAsDataURL(file);
  }

  function loadPhoto(file,target){
    if(!file) return;
    processPhoto(file, dataUrl => {
      if(!dataUrl) return;
      if(target==="edit") setEditD(d=>({...d,photo:dataUrl}));
      else setNewP(p=>({...p,photo:dataUrl}));
    });
  }

  // 편집 모드가 아니어도 프로필에서 바로 사진 추가/교체 (선택된 선수에 즉시 반영·저장)
  function setProfilePhoto(file){
    if(!file || !sel) return;
    processPhoto(file, dataUrl => {
      if(!dataUrl) return;
      setPlayers(ps => ps.map(p => p.id===sel.id ? {...p, photo:dataUrl} : p));
      setSel(s => s ? {...s, photo:dataUrl} : s);
      if(editing) setEditD(d => d ? {...d, photo:dataUrl} : d);
    });
  }
  function removeProfilePhoto(){
    if(!sel) return;
    setPlayers(ps => ps.map(p => p.id===sel.id ? {...p, photo:null} : p));
    setSel(s => s ? {...s, photo:null} : s);
    if(editing) setEditD(d => d ? {...d, photo:null} : d);
  }

  function saveEdit(){ setPlayers(ps=>ps.map(p=>p.id===editD.id?editD:p)); setSel(editD); setEditing(false); }
  function handleMentalSurveySave(attrUpdates){
    const pid=mentalSurveyPlayer?.id;
    if(!pid){ setMentalSurveyPlayer(null); return; }
    setPlayers(ps=>ps.map(p=>p.id===pid?{...p,attrs:{...p.attrs,...attrUpdates}}:p));
    if(sel?.id===pid) setSel(s=>({...s,attrs:{...s.attrs,...attrUpdates}}));
    if(editing&&editD?.id===pid) setEditD(d=>({...d,attrs:{...d.attrs,...attrUpdates}}));
    setMentalSurveyPlayer(null);
  }
  function startEdit(){ setEditD(JSON.parse(JSON.stringify(sel))); setEditing(true); }
  function cancelEdit(){ setEditing(false); setEditD(null); }
  function delPlayer(){ const r=players.filter(p=>p.id!==sel.id); setPlayers(r); setSel(r[0]||null); }

  function startAdd(){
    const seedAttrs = Object.fromEntries(abilities.map(a => [a.key, a.unit ? "" : 65]));
    setNewP({id:Date.now(),name:"",pos:"ST",age:20,gender:"",level:"",club:"",number:"",heightCm:"",weightKg:"",size:"",tid:teams[0]?.id||"",photo:null,attrs:seedAttrs,history:[]});
    setAdding(true);
  }
  function saveNew(){
    if(!newP.name.trim()) return;
    const p={...newP,history:[{date:TODAY,label:"등록",attrs:{...newP.attrs}}]};
    setPlayers(ps=>[...ps,p]); setSel(p); setAdding(false); setNewP(null);
  }
  // 아카데미(EZRA FOOTBALL CLUB) 회원 명단 파싱 (텍스트 → 미리보기 데이터)
  function parseImportText(text){
    let data;
    try { data = JSON.parse(text.trim()); }
    catch(e){ return {error:"형식이 올바르지 않습니다.\n클럽앱에서 '📤 FM → 복사'한 내용을 그대로 붙여넣으세요."}; }
    const arr = Array.isArray(data) ? data : (data && Array.isArray(data.players) ? data.players : null);
    if(!arr || !arr.length) return {error:"불러올 회원 데이터가 없습니다."};
    const POSMAP = {FW:"ST", MF:"CM", DF:"CB", GK:"GK"};
    const ageFromBirth = b => {
      if(!b) return 20;
      const d = new Date(b); if(isNaN(d.getTime())) return 20;
      const t = new Date(); let a = t.getFullYear()-d.getFullYear();
      const md = t.getMonth()-d.getMonth();
      if(md<0 || (md===0 && t.getDate()<d.getDate())) a--;
      return (a>0 && a<100) ? a : 20;
    };
    const existing = new Set(players.map(p => (p.name||"").trim()));
    const seedAttrs = Object.fromEntries(abilities.map(a => [a.key, a.unit ? "" : 65]));
    const fresh = []; let skipped = 0;
    arr.forEach((r, i) => {
      const name = String(r && r.name || "").trim();
      if(!name || existing.has(name)){ skipped++; return; }
      existing.add(name);
      fresh.push({
        id: Date.now()+i, name,
        pos: POSMAP[r.pos] || (r.pos || "ST"),
        age: ageFromBirth(r.birth),
        gender:"", level:"", club:"에스라 풋볼 클럽", number:"",
        heightCm:"", weightKg:"", size:"", tid: teams[0]?.id || "", photo:null,
        attrs: {...seedAttrs},
        history: [{date:TODAY, label:"아카데미 등록", attrs:{...seedAttrs}}]
      });
    });
    return {fresh, skipped};
  }
  function confirmImport(){
    if(!importPreview?.fresh?.length) return;
    setPlayers(ps => [...ps, ...importPreview.fresh]);
    setSel(importPreview.fresh[0]);
    const {fresh, skipped} = importPreview;
    setImportOpen(false); setImportText(""); setImportPreview(null); setImportManual(false);
    alert(`${fresh.length}명 불러오기 완료${skipped ? ` · ${skipped}명 건너뜀(중복/이름 없음)` : ""}`);
  }
  function importAcademy(){
    const result = parseImportText(importText);
    if(result.error){ alert(result.error); return; }
    setImportPreview(result);
  }
  async function pasteFromClipboard(){
    try {
      const text = await navigator.clipboard.readText();
      const result = parseImportText(text);
      if(result.error){ alert(result.error); return; }
      setImportPreview(result);
    } catch(e){
      setImportManual(true);
    }
  }
  function recordSnap(){
    if(!sel) return;
    const snap={date:TODAY,label:snapLabel||"스냅샷",attrs:{...sel.attrs}};
    const up={...sel,history:[...sel.history,snap]};
    setPlayers(ps=>ps.map(p=>p.id===sel.id?up:p)); setSel(up);
    setSnapModal(false); setSnapLabel("");
  }

  function saveTeamFn(){
    if(!newTeam.name.trim()) return;
    setTeams(ts=>[...ts,{id:"t"+Date.now(),...newTeam}]);
    setAddTeam(false); setNewTeam({name:"",badge:"🏆",color:"#16428a"});
  }
  function delTeam(tid){ setTeams(ts=>ts.filter(t=>t.id!==tid)); setPlayers(ps=>ps.map(p=>p.tid===tid?{...p,tid:""}:p)); }
  function assignTeam(pid,tid){ setPlayers(ps=>ps.map(p=>p.id===pid?{...p,tid}:p)); if(sel?.id===pid) setSel(s=>({...s,tid})); }

  function handleSlot(i){ setSelSlot(prev=>prev===i?null:i); }
  function assignSlot(pid){
    if(selSlot===null) return;
    const nl=[...lineup];
    const old=nl.indexOf(pid); if(old!==-1) nl[old]=null;
    nl[selSlot]=pid; setLineup(nl); setSelSlot(null);
    setBench(bs=>bs.filter(x=>x!==pid));
  }
  function clearLineup(){ setLineup(Array(FORMATIONS[formation]?.length||11).fill(null)); setSelSlot(null); setSlotPositions({}); setSlotPosOverrides({}); }
  function handleDragEnd(i, pos){
    setSlotPositions(prev=>({...prev,[i]:pos}));
    setSlotPosOverrides(prev=>({...prev,[i]:classifyPosition(pos.x,pos.y)}));
  }
  function toggleBench(pid){
    setBench(bs => bs.includes(pid) ? bs.filter(x=>x!==pid) : [...bs, pid]);
    setLineup(ls => ls.includes(pid) ? ls.map(x=>x===pid?null:x) : ls);
  }

  function startAddMatch(){
    setNewMatch({date:TODAY, opponent:"", homeAway:"home", competition:""});
    setAddingMatch(true);
  }
  function saveNewMatch(){
    if(!newMatch.opponent.trim()) return;
    const defaultFormation = "11v11 · 4-3-3";
    const m = {
      id:"m"+Date.now(), date:newMatch.date||TODAY, opponent:newMatch.opponent.trim(),
      homeAway:newMatch.homeAway, competition:newMatch.competition.trim(),
      formation:defaultFormation, lineup:Array(FORMATIONS[defaultFormation].length).fill(null),
      slotPositions:{}, slotPosOverrides:{}, bench:[],
    };
    setMatches(ms=>[...ms,m]);
    setAddingMatch(false);
  }
  function delMatch(mid){
    setMatches(ms=>ms.filter(m=>m.id!==mid));
    if(activeMatchId===mid) setActiveMatchId(null);
  }
  function openMatch(m){
    const f = m.formation||"11v11 · 4-3-3";
    setFormation(f);
    setLineup(m.lineup&&m.lineup.length ? [...m.lineup] : Array(FORMATIONS[f].length).fill(null));
    setSlotPositions(m.slotPositions||{});
    setSlotPosOverrides(m.slotPosOverrides||{});
    setBench(m.bench||[]);
    setSelSlot(null);
    setActiveMatchId(m.id);
    setNav("베스트 11");
  }
  function saveMatchLineup(){
    if(!activeMatchId) return;
    setMatches(ms=>ms.map(m=>m.id===activeMatchId
      ? {...m, formation, lineup:[...lineup], slotPositions:{...slotPositions}, slotPosOverrides:{...slotPosOverrides}, bench:[...bench]}
      : m));
  }
  function exitMatchEdit(){ setActiveMatchId(null); }
  function matchAvgOvr(m){
    const filled = (m.lineup||[]).filter(Boolean);
    if(!filled.length) return null;
    return Math.round(filled.map(pid=>ovr(players.find(p=>p.id===pid)?.attrs||{})).reduce((a,b)=>a+b,0)/filled.length);
  }
  function formationShort(f){
    if(!f) return "-";
    const parts = f.split("·");
    return parts.length>1 ? parts[1].trim() : f;
  }

  function matchInfoText(m){
    return `${m.date} · vs ${m.opponent} (${m.homeAway==="home"?"홈":"원정"})${m.competition?` · ${m.competition}`:""}`;
  }

  function handlePrintLineup(){
    const team = inferLineupTeam(lineup, players, teamMap, formFilter);
    const body = buildLineupPrintBody({
      teamName: team?.name, badge: team?.badge, formationName: formation,
      matchInfo: activeMatch ? matchInfoText(activeMatch) : null,
      slots, lineup, players, slotPositions, slotPosOverrides, bench, abilities,
    });
    openPrintWindow(`${team?.name||"베스트 11"} - ${formation}`, body);
  }
  function handleShareLineup(){
    const team = inferLineupTeam(lineup, players, teamMap, formFilter);
    const text = buildLineupShareText({
      teamName: team?.name, formationName: formation,
      matchInfo: activeMatch ? matchInfoText(activeMatch) : null,
      slots, lineup, players, slotPosOverrides, bench,
    });
    shareOrCopy(`${team?.name||"베스트 11"} 라인업`, text);
  }
  function handlePrintMatch(m){
    const mslots = FORMATIONS[m.formation]||[];
    const team = inferLineupTeam(m.lineup||[], players, teamMap, "all");
    const body = buildLineupPrintBody({
      teamName: team?.name, badge: team?.badge, formationName: m.formation,
      matchInfo: matchInfoText(m),
      slots: mslots, lineup: m.lineup||[], players, slotPositions: m.slotPositions||{}, slotPosOverrides: m.slotPosOverrides||{}, bench: m.bench||[], abilities,
    });
    openPrintWindow(`vs ${m.opponent} - ${m.formation}`, body);
  }
  function handleShareMatch(m){
    const mslots = FORMATIONS[m.formation]||[];
    const team = inferLineupTeam(m.lineup||[], players, teamMap, "all");
    const text = buildLineupShareText({
      teamName: team?.name, formationName: m.formation, matchInfo: matchInfoText(m),
      slots: mslots, lineup: m.lineup||[], players, slotPosOverrides: m.slotPosOverrides||{}, bench: m.bench||[],
    });
    shareOrCopy(`vs ${m.opponent} 라인업`, text);
  }
  function handlePrintPlayer(){
    if(!display) return;
    const team = display.tid ? teamMap[display.tid] : null;
    const printRadar = groups.map(g => ({ id:g.id, label:g.name, keys:(abilitiesByGroup[g.id]||[]).map(a=>a.key) }));
    openPrintWindowFullDoc(buildPlayerReportFullDoc(display, team, abilities, groups, printRadar, trainCatalog));
  }

  const NAV=["선수","팀 관리","베스트 11","경기 일정"];
  const DTABS=["개요","능력치","포지션 적합도","성장 추적","훈련 추천"];

  // 반투명(글래스) 카드 — 배경 엠블럼이 은은하게 비치도록
  const GLASS = "rgba(255,255,255,0.58)";
  const GLASS_FX = {backdropFilter:"blur(8px) saturate(1.15)",WebkitBackdropFilter:"blur(8px) saturate(1.15)"};
  const cardStyle = {background:GLASS,...GLASS_FX,border:"1px solid rgba(22,66,138,0.13)",borderRadius:12,padding:"12px 15px",boxShadow:"0 1px 2px rgba(20,34,59,0.04), 0 6px 18px rgba(22,66,138,0.06)"};

  function renderPlayerRow(p){
    const v=ovr(p.attrs), isSel=sel?.id===p.id;
    const tc=p.tid?teamMap[p.tid]?.color:"#16428a";
    return (
      <div key={p.id} onClick={()=>{setSel(p);setEditing(false);setEditD(null);setDtab("개요");}}
        style={{background:isSel?"rgba(255,255,255,0.88)":"rgba(255,255,255,0.5)",boxShadow:isSel?"0 4px 14px rgba(22,66,138,0.12)":"none",border:isSel?`1px solid ${tc}55`:"1px solid rgba(22,66,138,0.08)",borderLeft:isSel?`3px solid ${tc}`:"3px solid transparent",borderRadius:9,padding:"9px 11px",cursor:"pointer",display:"flex",alignItems:"center",gap:10,marginBottom:5,transition:"all 0.15s"}}>
        <Avatar photo={p.photo} name={p.name} size={36} ovrVal={v} color={getColor(v)} mode={cardMode} number={p.number} pos={p.pos} />
        <div style={{flex:1,minWidth:0}}>
          <div style={{fontFamily:"'Barlow Condensed',sans-serif",fontWeight:700,fontSize:13,color:"#14223b",whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{p.name}</div>
          <div style={{fontSize:10,color:"#5b6b82"}}>{p.club}</div>
        </div>
        <div style={{background:"#e9edf3",borderRadius:3,padding:"2px 6px",fontSize:11,fontWeight:700,color:"#1b50a8",fontFamily:"'Barlow Condensed',sans-serif",flexShrink:0}}>{p.pos}</div>
      </div>
    );
  }

  return (
    <div className="app-shell" style={{position:"relative",isolation:"isolate",background:"linear-gradient(165deg,#e9eef7 0%,#f3f4f7 45%,#f6f2e8 100%)",fontFamily:"'Barlow Condensed',sans-serif",color:"#14223b",display:"flex",flexDirection:"column"}}>
      <div aria-hidden="true" style={{position:"fixed",inset:0,zIndex:-1,pointerEvents:"none",backgroundImage:"url(/crest.png)",backgroundRepeat:"no-repeat",backgroundPosition:"center 58%",backgroundSize:"min(72vmin,640px)",opacity:0.07}} />
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Barlow+Condensed:wght@400;700;900&family=Oswald:wght@400;700&display=swap');
        *{box-sizing:border-box}
        ::-webkit-scrollbar{width:4px}
        ::-webkit-scrollbar-thumb{background:#cfd6e2;border-radius:2px}
        select option{background:#ffffff}
        .app-shell{height:100vh;height:100dvh;}
        .app-header button,.app-header .player-count-label{white-space:nowrap;}
        .sidebar-toggle-btn{display:none;}
        @media (max-width:480px){
          .app-header{flex-wrap:wrap;row-gap:8px;padding:8px 12px !important;}
          .app-title-main{font-size:20px !important;}
          .nav-row{order:2;}
          .card-mode-toggle{order:3;}
          .auth-controls{margin-left:0 !important;order:4;width:100%;justify-content:flex-end;flex-wrap:wrap;row-gap:6px;}
          .player-count-label{order:5;width:100%;}

          .sidebar-toggle-btn{display:flex !important;}
          .player-layout{flex-direction:column !important;height:auto !important;overflow:visible !important;}
          .player-sidebar{width:100% !important;height:42vh !important;border-right:none !important;border-bottom:1px solid #e6e2db;}
          .player-sidebar.collapsed{display:none !important;}
          .player-main{height:auto !important;overflow-y:visible !important;padding:12px 14px !important;}
          .player-header-card{flex-wrap:wrap !important;}
          .add-player-grid{grid-template-columns:1fr 1fr !important;}

          .team-view{padding:12px 14px !important;}

          .best11-layout{flex-direction:column !important;height:auto !important;overflow:visible !important;}
          .best11-pitch-col{flex:none !important;width:100% !important;overflow-y:visible !important;padding:12px !important;}
          .best11-picker-col{flex:none !important;width:100% !important;border-left:none !important;border-top:1px solid #e6e2db;overflow:visible !important;}
          .best11-picker-col > div{overflow-y:visible !important;}

          button{min-height:40px;padding-top:8px !important;padding-bottom:8px !important;}
          input, select{min-height:38px;font-size:14px !important;}
        }
      `}</style>

      {/* HEADER */}
      <div className="app-header" style={{background:"#16428a",borderBottom:"3px solid #f5b133",padding:"9px 16px",display:"flex",alignItems:"center",gap:10,flexShrink:0}}>


        <div style={{display:"flex",alignItems:"center",gap:8,flexShrink:0}}>
          <img src="/elephant-logo.png" alt="에스라 풋볼 클럽 로고" className="app-title-logo" style={{width:36,height:36,flexShrink:0,display:"block"}} />
          <div>
          <div className="app-title-main" style={{fontFamily:"'Oswald',sans-serif",fontSize:23,fontWeight:700,letterSpacing:2,color:"#f5b133",lineHeight:1}}>EZRA FM</div>
          <div style={{fontSize:9,color:"#c9d6f2",fontWeight:400,letterSpacing:0.3,marginTop:2,whiteSpace:"nowrap"}}>EZRA FOOTBALL MANAGER · 선수 능력치 관리</div>
          </div>
        </div>
        <div className="nav-row" style={{display:"flex",gap:3,marginLeft:6,flexWrap:"wrap"}}>
          {NAV.map(n=>(
            <button key={n} onClick={()=>{
              if(n==="베스트 11" && nav!=="베스트 11" && activeMatchId!==null){
                // 경기에 연결되지 않은 프리스타일 상태로 진입 (이전 경기 편집 잔여 데이터를 남기지 않음)
                setActiveMatchId(null);
                setFormation("11v11 · 4-3-3");
                setLineup(Array(FORMATIONS["11v11 · 4-3-3"].length).fill(null));
                setSlotPositions({}); setSlotPosOverrides({}); setBench([]); setSelSlot(null);
              }
              setNav(n);
            }} style={{background:nav===n?"#f5b133":"transparent",border:nav===n?"1px solid #f5b133":"1px solid rgba(255,255,255,0.35)",color:nav===n?"#14223b":"#e3ebf9",borderRadius:5,padding:"5px 13px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>
              {n==="베스트 11"?"🏆 "+n:n==="경기 일정"?"📅 "+n:n}
            </button>
          ))}
        </div>
        <div className="card-mode-toggle" style={{display:"flex",gap:2,background:"rgba(255,255,255,0.12)",border:"1px solid rgba(255,255,255,0.3)",borderRadius:5,padding:2}}>
          <button onClick={()=>setCardMode("stats")} style={{background:cardMode==="stats"?"#ffffff":"transparent",border:"none",color:cardMode==="stats"?"#16428a":"#c9d6f2",borderRadius:4,padding:"4px 10px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>능력치</button>
          <button onClick={()=>setCardMode("number")} style={{background:cardMode==="number"?"#ffffff":"transparent",border:"none",color:cardMode==="number"?"#16428a":"#c9d6f2",borderRadius:4,padding:"4px 10px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>등번호</button>
          <button onClick={()=>setCardMode("position")} style={{background:cardMode==="position"?"#ffffff":"transparent",border:"none",color:cardMode==="position"?"#16428a":"#c9d6f2",borderRadius:4,padding:"4px 10px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>포지션</button>
        </div>
        <button onClick={()=>setAttrMgrOpen(true)} title="능력치 항목 관리" style={{background:"transparent",border:"1px solid rgba(255,255,255,0.35)",color:"#e3ebf9",borderRadius:5,padding:"5px 10px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>⚙ 능력치</button>
        <span className="player-count-label" style={{marginLeft:"auto",fontSize:10,color:"#c9d6f2"}}>선수 {players.length}명 · 팀 {teams.length}개</span>

        {!authLoading && (user ? (
          <div className="auth-controls" style={{display:"flex",alignItems:"center",gap:8}}>
            <div style={{display:"flex",alignItems:"center",gap:6}}>
              {user.photoURL
                ? <img src={user.photoURL} alt={user.displayName||"user"} referrerPolicy="no-referrer" style={{width:22,height:22,borderRadius:"50%"}} />
                : <div style={{width:22,height:22,borderRadius:"50%",background:"#e9edf3"}} />
              }
              <span style={{fontSize:11,color:"#e3ebf9",maxWidth:100,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{user.displayName||user.email}</span>
            </div>
            {cloudError ? (
              <>
                <button title={cloudError} onClick={()=>alert("동기화 실패 원인:\n"+cloudError)} style={{background:"transparent",border:"none",color:"#d8443a",fontSize:9,fontFamily:"'Barlow Condensed',sans-serif",cursor:"pointer",textDecoration:"underline"}}>⚠ 동기화 실패 (탭하여 원인 보기)</button>
                <button onClick={retryCloudSync} style={{background:"transparent",border:"1px solid #fca5a5",color:"#fecaca",borderRadius:5,padding:"4px 9px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,cursor:"pointer"}}>재시도</button>
              </>
            ) : (
              <span style={{fontSize:9,color:cloudReady?"#86efac":"#fdba74"}}>{cloudReady?"☁ 동기화됨":"⏳ 동기화 중…"}</span>
            )}
            <button onClick={handleLogout} style={{background:"transparent",border:"1px solid rgba(255,255,255,0.35)",color:"#e3ebf9",borderRadius:5,padding:"5px 11px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,cursor:"pointer"}}>로그아웃</button>
          </div>
        ) : (
          <button className="auth-controls" onClick={handleLogin} style={{display:"flex",alignItems:"center",gap:6,background:"#fff",border:"1px solid #ccc",color:"#333",borderRadius:5,padding:"5px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>
            <GoogleIcon /> Google로 로그인
          </button>
        ))}

      </div>

      {/* ===== PLAYER VIEW ===== */}
      {nav==="선수" && (
        <div className="player-layout" style={{display:"flex",flex:1,minHeight:0,overflow:"hidden"}}>
          <button className="sidebar-toggle-btn" onClick={()=>setSidebarOpen(v=>!v)} style={{alignItems:"center",justifyContent:"center",gap:6,background:"#e9edf3",border:"none",borderBottom:"1px solid #d6d2ca",color:"#2a4a7a",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,fontWeight:700,cursor:"pointer",flexShrink:0}}>
            ☰ 선수 목록 {sidebarOpen?"숨기기":`보기 (${players.length})`}
          </button>
          {/* sidebar */}
          <div className={`player-sidebar${sidebarOpen?"":" collapsed"}`} style={{width:232,background:"rgba(233,238,247,0.55)",backdropFilter:"blur(8px)",WebkitBackdropFilter:"blur(8px)",borderRight:"1px solid rgba(22,66,138,0.12)",display:"flex",flexDirection:"column",flexShrink:0}}>
            <div style={{padding:"9px 10px",borderBottom:"1px solid #e6e2db",display:"flex",flexDirection:"column",gap:5}}>
              <input value={search} onChange={e=>setSearch(e.target.value)} placeholder="검색…" style={{...INPUT,fontSize:11,padding:"5px 9px"}} />
              <select value={fTeam} onChange={e=>setFTeam(e.target.value)} style={{...INPUT,fontSize:11,padding:"4px 8px"}}>
                <option value="all">전체 팀</option>
                {teams.map(t=><option key={t.id} value={t.id}>{t.badge} {t.name}</option>)}
                <option value="none">팀 없음</option>
              </select>
              <div style={{display:"flex",gap:2,background:"#ffffff",border:"1px solid #d6d2ca",borderRadius:5,padding:2}}>
                <button onClick={()=>setSidebarViewMode("all")} style={{flex:1,background:sidebarViewMode==="all"?"#16428a":"transparent",border:"none",color:sidebarViewMode==="all"?"#fff":"#5b6b82",borderRadius:4,padding:"4px 6px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:10,fontWeight:700,cursor:"pointer"}}>전체 보기</button>
                <button onClick={()=>setSidebarViewMode("position")} style={{flex:1,background:sidebarViewMode==="position"?"#16428a":"transparent",border:"none",color:sidebarViewMode==="position"?"#fff":"#5b6b82",borderRadius:4,padding:"4px 6px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:10,fontWeight:700,cursor:"pointer"}}>포지션별 보기</button>
              </div>
            </div>
            <div style={{flex:1,overflowY:"auto",padding:"7px 9px"}}>
              {sidebarViewMode==="position" ? (
                <>
                  {PLAYER_GROUPS.map(g=>{
                    const groupPlayers = filtered.filter(p=>g.positions.includes(p.pos));
                    if(groupPlayers.length===0) return null;
                    return (
                      <div key={g.key} style={{marginBottom:12}}>
                        <div style={{fontSize:10,color:"#1b50a8",fontWeight:700,letterSpacing:2,marginBottom:5,borderBottom:"1px solid #e6e2db",paddingBottom:3}}>{g.label} ({groupPlayers.length})</div>
                        {groupPlayers.map(renderPlayerRow)}
                      </div>
                    );
                  })}
                  {filtered.length===0 && <p style={{color:"#6b7a90",fontSize:12,textAlign:"center",marginTop:20}}>검색 결과 없음</p>}
                </>
              ) : (
                <>
                  {filtered.map(renderPlayerRow)}
                  {filtered.length===0 && <p style={{color:"#6b7a90",fontSize:12,textAlign:"center",marginTop:20}}>검색 결과 없음</p>}
                </>
              )}
            </div>
            <div style={{padding:"9px 10px",borderTop:"1px solid #e6e2db",display:"flex",flexDirection:"column",gap:6}}>
              <button onClick={startAdd} style={{width:"100%",background:"linear-gradient(135deg,#1b50a8,#16428a)",border:"none",color:"#fff",borderRadius:5,padding:"8px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,fontWeight:700,cursor:"pointer"}}>+ 선수 추가</button>
              <button onClick={()=>{setImportText("");setImportOpen(true);}} style={{width:"100%",background:"transparent",border:"1px solid #d6d2ca",color:"#5b6b82",borderRadius:5,padding:"7px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>📥 아카데미 회원 불러오기</button>
            </div>
          </div>

          {/* main */}
          <div className="player-main" style={{flex:1,overflowY:"auto",padding:"15px 20px"}}>

            {/* ADD FORM */}
            {adding && newP && (
              <div>
                <div style={{fontFamily:"'Oswald',sans-serif",fontSize:18,fontWeight:700,marginBottom:14,color:"#1b50a8",letterSpacing:2}}>새 선수 등록</div>
                <div style={{display:"flex",alignItems:"center",gap:14,marginBottom:14}}>
                  <div style={{position:"relative",cursor:"pointer"}} onClick={()=>photoRef.current?.click()}>
                    <Avatar photo={newP.photo} name={newP.name||"?"} size={68} ovrVal={65} color="#1b50a8" />
                    <div style={{position:"absolute",bottom:0,right:0,background:"#16428a",borderRadius:"50%",width:22,height:22,display:"flex",alignItems:"center",justifyContent:"center",fontSize:12,border:"1px solid #2a66c9",cursor:"pointer"}}>📷</div>
                  </div>
                  <div style={{fontSize:11,color:"#2a66c9"}}>클릭해서 사진 업로드<br/><span style={{fontSize:10,color:"#6b7a90"}}>JPG / PNG</span></div>
                  <input ref={photoRef} type="file" accept="image/*" style={{display:"none"}} onChange={e=>loadPhoto(e.target.files[0],"new")} />
                </div>
                <div className="add-player-grid" style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:9,marginBottom:14}}>
                  {[{l:"이름",k:"name",t:"text"},{l:"등번호",k:"number",t:"number"},{l:"나이",k:"age",t:"number"},{l:"구단",k:"club",t:"text"},{l:"키(cm)",k:"heightCm",t:"number"},{l:"몸무게(kg)",k:"weightKg",t:"number"},{l:"사이즈",k:"size",t:"text"}].map(({l,k,t})=>(
                    <div key={k}>
                      <div style={{fontSize:10,color:"#2a66c9",marginBottom:3}}>{l}</div>
                      <input type={t} value={newP[k]} onChange={e=>setNewP(p=>({...p,[k]:e.target.value}))} style={INPUT} />
                    </div>
                  ))}
                  <div>
                    <div style={{fontSize:10,color:"#2a66c9",marginBottom:3}}>포지션</div>
                    <select value={newP.pos} onChange={e=>setNewP(p=>({...p,pos:e.target.value}))} style={INPUT}>
                      {POSITIONS.map(pos=><option key={pos}>{pos}</option>)}
                    </select>
                  </div>
                  <div>
                    <div style={{fontSize:10,color:"#2a66c9",marginBottom:3}}>팀</div>
                    <select value={newP.tid} onChange={e=>setNewP(p=>({...p,tid:e.target.value}))} style={INPUT}>
                      <option value="">팀 없음</option>
                      {teams.map(t=><option key={t.id} value={t.id}>{t.badge} {t.name}</option>)}
                    </select>
                  </div>
                  <div>
                    <div style={{fontSize:10,color:"#2a66c9",marginBottom:3}}>성별</div>
                    <select value={newP.gender||""} onChange={e=>setNewP(p=>({...p,gender:e.target.value}))} style={INPUT}>
                      {["","남","여"].map(o=><option key={o} value={o}>{o===""?"-":o}</option>)}
                    </select>
                  </div>
                  <div>
                    <div style={{fontSize:10,color:"#2a66c9",marginBottom:3}}>수준</div>
                    <select value={newP.level||""} onChange={e=>setNewP(p=>({...p,level:e.target.value}))} style={INPUT}>
                      {["","취미","전문"].map(o=><option key={o} value={o}>{o===""?"-":o}</option>)}
                    </select>
                  </div>
                </div>
                {groups.map(g=>(
                  <div key={g.id} style={{marginBottom:12}}>
                    <div style={{fontSize:10,color:"#1b50a8",fontWeight:700,letterSpacing:2,marginBottom:5,borderBottom:"1px solid #e6e2db",paddingBottom:3}}>{g.name}</div>
                    {(abilitiesByGroup[g.id]||[]).map(ab=>(
                      <Bar key={ab.key} ab={ab} value={newP.attrs[ab.key]} editing={true} onChange={v=>setNewP(p=>({...p,attrs:{...p.attrs,[ab.key]:v}}))} />
                    ))}
                  </div>
                ))}
                <div style={{display:"flex",gap:8,marginTop:10}}>
                  <button onClick={saveNew} style={{background:"#16428a",border:"none",color:"#fff",borderRadius:5,padding:"8px 20px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,fontWeight:700,cursor:"pointer"}}>저장</button>
                  <button onClick={()=>{setAdding(false);setNewP(null);}} style={{background:"#f4f6f9",border:"1px solid #d6d2ca",color:"#6b7a90",borderRadius:5,padding:"8px 14px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,cursor:"pointer"}}>취소</button>
                </div>
              </div>
            )}

            {/* PLAYER DETAIL */}
            {!adding && display && (
              <div>
                {/* header */}
                <div className="player-header-card" style={{...cardStyle,border:`1px solid ${selTeam?.color||"#d6d2ca"}`,marginBottom:12,display:"flex",alignItems:"center",gap:14}}>
                  <div style={{position:"relative",flexShrink:0}}>
                    <Avatar photo={display.photo} name={display.name} size={62} ovrVal={ovrVal} color={getColor(ovrVal)} mode={cardMode} number={display.number} pos={display.pos} />
                    {editing && (
                      <>
                        <div onClick={()=>editPhotoRef.current?.click()} style={{position:"absolute",bottom:0,right:0,background:"#16428a",borderRadius:"50%",width:20,height:20,display:"flex",alignItems:"center",justifyContent:"center",fontSize:11,cursor:"pointer",border:"1px solid #2a66c9"}}>📷</div>
                        <input ref={editPhotoRef} type="file" accept="image/*" style={{display:"none"}} onChange={e=>loadPhoto(e.target.files[0],"edit")} />
                      </>
                    )}
                    {!editing && (
                      <div style={{position:"absolute",bottom:-2,right:-2,background:"#e9edf3",borderRadius:3,padding:"1px 5px",fontSize:10,fontWeight:900,color:getColor(ovrVal),fontFamily:"'Oswald',sans-serif",border:`1px solid ${getColor(ovrVal)}44`}}>{ovrVal}</div>
                    )}
                  </div>
                  <div style={{flex:1}}>
                    {editing
                      ? <input value={editD.name} onChange={e=>setEditD(d=>({...d,name:e.target.value}))} style={{...INPUT,fontSize:18,fontWeight:700,fontFamily:"'Oswald',sans-serif",marginBottom:5}} />
                      : <div style={{fontFamily:"'Oswald',sans-serif",fontSize:20,fontWeight:700,letterSpacing:1,marginBottom:5}}>{display.name}</div>
                    }
                    <div style={{display:"flex",gap:5,flexWrap:"wrap"}}>
                      <div style={{background:"rgba(255,255,255,0.7)",border:"1px solid rgba(22,66,138,0.08)",borderRadius:6,padding:"3px 8px"}}>
                        <span style={{fontSize:9,color:"#6b7a90"}}>포지션 </span>
                        {editing
                          ? <select value={editD.pos} onChange={e=>setEditD(d=>({...d,pos:e.target.value}))} style={{background:"transparent",border:"none",color:"#1b50a8",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700}}>
                              {POSITIONS.map(o=><option key={o}>{o}</option>)}
                            </select>
                          : <span style={{fontSize:12,fontWeight:700,color:"#1b50a8"}}>{display.pos}</span>
                        }
                      </div>
                      {[{k:"number",l:"등번호",unit:""},{k:"age",l:"나이",unit:""},{k:"club",l:"구단",unit:""},{k:"heightCm",l:"키",unit:"cm"},{k:"weightKg",l:"몸무게",unit:"kg"},{k:"size",l:"사이즈",unit:""}].map(({k,l,unit})=>(
                        <div key={k} style={{background:"rgba(255,255,255,0.7)",border:"1px solid rgba(22,66,138,0.08)",borderRadius:6,padding:"3px 8px"}}>
                          <span style={{fontSize:9,color:"#6b7a90"}}>{l} </span>
                          {editing
                            ? <input type={k==="club"||k==="size"?"text":"number"} value={editD[k]} onChange={e=>setEditD(d=>({...d,[k]:e.target.value}))} style={{background:"transparent",border:"none",color:"#1b50a8",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,width:70,outline:"none"}} />
                            : <span style={{fontSize:12,fontWeight:700,color:"#1b50a8"}}>{display[k]}{display[k]!==""&&display[k]!=null?unit:""}</span>
                          }
                        </div>
                      ))}
                      {/* 성별 / 수준(취미·전문) — 비교 기준 */}
                      {[{k:"gender",l:"성별",opts:["","남","여"]},{k:"level",l:"수준",opts:["","취미","전문"]}].map(({k,l,opts})=>(
                        <div key={k} style={{background:"rgba(255,255,255,0.7)",border:"1px solid rgba(22,66,138,0.08)",borderRadius:6,padding:"3px 8px"}}>
                          <span style={{fontSize:9,color:"#6b7a90"}}>{l} </span>
                          {editing
                            ? <select value={editD[k]||""} onChange={e=>setEditD(d=>({...d,[k]:e.target.value}))} style={{background:"transparent",border:"none",color:"#1b50a8",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,outline:"none"}}>
                                {opts.map(o=><option key={o} value={o}>{o===""?"-":o}</option>)}
                              </select>
                            : <span style={{fontSize:12,fontWeight:700,color:"#1b50a8"}}>{display[k]||"-"}</span>
                          }
                        </div>
                      ))}
                      {selTeam && <div style={{background:selTeam.color+"22",borderRadius:4,padding:"3px 9px",border:`1px solid ${selTeam.color}55`}}><span style={{fontSize:12,fontWeight:700,color:selTeam.color}}>{selTeam.badge} {selTeam.name}</span></div>}
                    </div>
                  </div>
                  <div style={{display:"flex",gap:5,flexShrink:0,flexDirection:"column"}}>
                    {editing ? (
                      <>
                        <button onClick={saveEdit} style={{background:"#16428a",border:"none",color:"#fff",borderRadius:5,padding:"7px 13px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>저장</button>
                        <button onClick={cancelEdit} style={{background:"#f4f6f9",border:"1px solid #d6d2ca",color:"#6b7a90",borderRadius:5,padding:"7px 10px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,cursor:"pointer"}}>취소</button>
                      </>
                    ) : (
                      <>
                        <button onClick={startEdit} style={{background:"#e9edf3",border:"1px solid #9ec0ee",color:"#2a4a7a",borderRadius:5,padding:"7px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>✏ 편집</button>
                        <button onClick={handlePrintPlayer} style={{background:"transparent",border:"1px solid #d6d2ca",color:"#2a4a7a",borderRadius:5,padding:"7px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>🖨 프린트</button>
                        <button onClick={()=>setPlayerReportOpen(true)} style={{background:"linear-gradient(135deg,#1b50a8,#16428a)",border:"1px solid #2a66c9",color:"#fff",borderRadius:5,padding:"7px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>📋 리포트</button>
                        <button onClick={()=>setMotionTabOpen(true)} style={{background:"linear-gradient(135deg,#1a5c3c,#0d3a24)",border:"1px solid #2a8a56",color:"#6fe0a8",borderRadius:5,padding:"7px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>📡 모션탭</button>
                        <button onClick={()=>setMentalSurveyPlayer(sel)} style={{background:"linear-gradient(135deg,#f5b133,#e09a22)",border:"none",color:"#14223b",borderRadius:5,padding:"7px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>🧠 멘탈 설문</button>
                        <button onClick={delPlayer} style={{background:"#fbeceb",border:"1px solid #f0b6b1",color:"#d8443a",borderRadius:5,padding:"7px 10px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,cursor:"pointer"}}>삭제</button>
                      </>
                    )}
                  </div>
                </div>

                {/* tabs */}
                <div style={{display:"flex",gap:4,marginBottom:12,overflowX:"auto",WebkitOverflowScrolling:"touch"}}>
                  {DTABS.map(t=>(
                    <button key={t} onClick={()=>setDtab(t)} style={{flexShrink:0,whiteSpace:"nowrap",background:dtab===t?"#16428a":"rgba(255,255,255,0.6)",border:dtab===t?"1px solid #16428a":"1px solid rgba(22,66,138,0.14)",boxShadow:dtab===t?"0 3px 10px rgba(22,66,138,0.25)":"none",color:dtab===t?"#fff":"#3d4f6b",borderRadius:8,padding:"6px 14px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>{t}</button>
                  ))}
                </div>

                {dtab==="개요" && (
                  <div style={{display:"flex",gap:14,flexWrap:"wrap",alignItems:"flex-start"}}>
                    {/* 좌: 프로필 사진 + 레이더 + OVR (FM식 프로필) */}
                    <div style={{...cardStyle,display:"flex",flexDirection:"column",alignItems:"center",flex:"0 0 240px"}}>
                      <div onClick={()=>profilePhotoRef.current?.click()} title="클릭해서 사진 추가/교체" style={{width:150,height:180,borderRadius:10,overflow:"hidden",border:`2px solid ${selTeam?.color||"#d6d2ca"}`,background:"linear-gradient(160deg,#ffffff,#ffffff)",display:"flex",alignItems:"center",justifyContent:"center",cursor:"pointer",position:"relative",marginBottom:12}}>
                        {display.photo
                          ? <img src={display.photo} alt={display.name} style={{width:"100%",height:"100%",objectFit:"cover"}} />
                          : <div style={{textAlign:"center",color:"#5b6b82"}}><div style={{fontSize:44,lineHeight:1}}>👤</div><div style={{fontSize:11,fontWeight:700,marginTop:6}}>사진 추가</div></div>}
                        <div style={{position:"absolute",bottom:7,right:7,background:"rgba(30,107,168,0.92)",borderRadius:"50%",width:28,height:28,display:"flex",alignItems:"center",justifyContent:"center",fontSize:14,border:"1px solid #2a66c9"}}>📷</div>
                      </div>
                      {display.photo && <button onClick={removeProfilePhoto} style={{background:"transparent",border:"1px solid #f0b6b1",color:"#d8443a",borderRadius:5,padding:"3px 10px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:10,cursor:"pointer",marginBottom:10}}>사진 삭제</button>}
                      <input ref={profilePhotoRef} type="file" accept="image/*" style={{display:"none"}} onChange={e=>{setProfilePhoto(e.target.files[0]); e.target.value="";}} />
                      <div style={{fontSize:10,color:"#1b50a8",fontWeight:700,letterSpacing:2,marginBottom:6,display:"flex",alignItems:"center",gap:6}}>
                        {radarGroup ? `${groups.find(g=>g.id===radarGroup)?.name||""} 세부 축` : "레이더 차트"}
                      </div>
                      <GroupRadar attrs={display.attrs} groups={groups} abilities={abilities} drillGroup={radarGroup} onDrill={setRadarGroup} />
                      {radarGroup
                        ? <button onClick={()=>setRadarGroup(null)} style={{marginTop:8,background:"transparent",border:"1px solid #d6d2ca",color:"#2a4a7a",borderRadius:5,padding:"5px 14px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>← 전체 보기</button>
                        : (
                          <div style={{marginTop:8,display:"flex",gap:5,flexWrap:"wrap",justifyContent:"center"}}>
                            {groups.map((g,gi)=>(
                              <button key={g.id} onClick={()=>setRadarGroup(g.id)} style={{background:"transparent",border:`1px solid ${groupColorAt(gi)}`,color:groupColorAt(gi),borderRadius:100,padding:"2px 10px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:10,fontWeight:700,cursor:"pointer"}}>● {g.name}</button>
                            ))}
                          </div>
                        )
                      }
                      <div style={{fontSize:9,color:"#5b6b82",marginTop:5}}>{radarGroup?"위 항목이 이 분류의 세부 축입니다":"그룹(색)을 누르면 세부 축이 보입니다"}</div>
                      <div style={{marginTop:10,display:"flex",alignItems:"baseline",gap:6}}>
                        <span style={{fontSize:11,color:"#5b6b82",fontWeight:700}}>OVR</span>
                        <span style={{fontSize:26,fontWeight:900,color:getColor(ovrVal),fontFamily:"'Oswald',sans-serif"}}>{ovrVal}</span>
                        {(()=>{const m=cmpMark(ovrVal,cmpAvg.avgOvr);const d=ovrVal-cmpAvg.avgOvr;return <span style={{fontSize:11,fontWeight:700,color:m.col}}>{m.arrow} 평균 {cmpAvg.avgOvr} ({d>0?"+":""}{d})</span>;})()}
                      </div>
                      {/* 평균 비교 대상 선택 */}
                      <div style={{marginTop:8,display:"flex",alignItems:"center",gap:4,flexWrap:"wrap",justifyContent:"center"}}>
                        <span style={{fontSize:9,color:"#6b7a90"}}>비교</span>
                        {[["all","전체"],["pos","포지션"],["team","팀"],["age","나이"],["gender","성별"],["level","수준"]].map(([v,l])=>(
                          <button key={v} onClick={()=>setCmpScope(v)} style={{background:cmpScope===v?"#cfd6e2":"transparent",border:cmpScope===v?"1px solid #2a66c9":"1px solid #e6e2db",color:cmpScope===v?"#2a4a7a":"#2a66c9",borderRadius:5,padding:"2px 8px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:10,fontWeight:700,cursor:"pointer"}}>{l}</button>
                        ))}
                      </div>
                      <div style={{fontSize:9,color:"#5b6b82",marginTop:3}}>비교 대상 {cmpAvg.count}명</div>
                      <button onClick={()=>setAttrMgrOpen(true)} style={{marginTop:8,background:"transparent",border:"1px solid #d6d2ca",color:"#5b6b82",borderRadius:5,padding:"5px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>⚙ 레이더 · 능력치 설정</button>
                    </div>
                    {/* 우: FM식 능력치 그리드 (그룹별 열, 항목마다 숫자값) */}
                    <div style={{flex:1,minWidth:240,display:"flex",gap:12,flexWrap:"wrap",alignItems:"flex-start"}}>
                      {groups.map((g,gi)=>{
                        const atrs=abilitiesByGroup[g.id]||[];
                        if(!atrs.length) return null;
                        const avg=groupScore(g.id, display.attrs, abilities);
                        const gAvg=cmpAvg.avgGroup[g.id]; const gm=cmpMark(avg,gAvg);
                        const gc = groupColorAt(gi);
                        return (
                          <div key={g.id} style={{...cardStyle,flex:"1 1 220px",minWidth:200,padding:0,overflow:"hidden",borderTop:`3px solid ${gc}`}}>
                            <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",padding:"9px 14px 8px",background:`linear-gradient(90deg,${gc}1f,${gc}08)`,borderBottom:`1px solid ${gc}33`}}>
                              <span style={{fontSize:13,fontWeight:700,color:gc,letterSpacing:1}}>{g.name}</span>
                              <span style={{display:"flex",alignItems:"baseline",gap:5}}>
                                <span style={{fontSize:9,color:"#6b7a90"}}>Ø{gAvg}</span>
                                <span style={{fontSize:15,fontWeight:900,color:gc,fontFamily:"'Oswald',sans-serif"}}>{avg}</span>
                                <span style={{fontSize:10,color:gm.col}}>{gm.arrow}</span>
                              </span>
                            </div>
                            <div style={{padding:"4px 8px 8px"}}>
                            {atrs.map((ab,ai)=>{
                              const raw=display.attrs[ab.key]; const sc=abScore(ab,raw);
                              const aRaw=cmpAvg.avgRaw[ab.key]; const aSc=cmpAvg.avgScore[ab.key]; const m=cmpMark(sc,aSc);
                              return (
                                <div key={ab.key} style={{display:"flex",alignItems:"center",gap:6,padding:"5px 6px",borderRadius:6,background:ai%2?"transparent":"rgba(22,66,138,0.035)"}}>
                                  <span style={{flex:1,minWidth:0,textAlign:"left",fontSize:12.5,color:"#2b3a52",whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}} title={ab.label}>
                                    {ab.label}{ab.unit?<span style={{color:"#6b7a90",fontSize:10}}> ({ab.unit})</span>:null}{ab.direction==="low"?<span style={{color:"#e8711c",fontSize:9}} title="낮을수록 좋음"> ↓</span>:null}
                                  </span>
                                  <span style={{fontSize:10,color:"#6b7a90",minWidth:34,textAlign:"right",flexShrink:0}} title="비교 대상 평균">Ø{fmtAvg(ab,aRaw)}</span>
                                  <span style={{fontSize:12.5,fontWeight:700,color:gc,fontFamily:"'Barlow Condensed',sans-serif",minWidth:34,textAlign:"right",flexShrink:0}}>{fmtVal(ab,raw)}</span>
                                  <span style={{fontSize:9,color:m.col,width:9,textAlign:"center",flexShrink:0}}>{m.arrow}</span>
                                </div>
                              );
                            })}
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  </div>
                )}

                {dtab==="능력치" && (()=>{
                  const curGroup = groups.find(g=>g.id===aCat) || groups[0];
                  const curAbs = curGroup ? (abilitiesByGroup[curGroup.id]||[]) : [];
                  const curGi = groups.findIndex(g=>g.id===aCat);
                  const curGrpColor = groupColorAt(curGi);
                  return (
                  <div>
                    <div style={{display:"flex",gap:3,marginBottom:10,flexWrap:"wrap",alignItems:"center"}}>
                      {groups.map((g,gi)=>{
                        const gc=groupColorAt(gi);
                        const active=curGroup?.id===g.id;
                        return (
                        <button key={g.id} onClick={()=>setACat(g.id)} style={{background:active?gc+"33":"transparent",border:`1px solid ${active?gc:"#e6e2db"}`,color:active?gc:"#2a66c9",borderRadius:5,padding:"4px 13px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>{g.name}</button>
                        );
                      })}
                      <button onClick={()=>setAttrMgrOpen(true)} title="능력치 항목 관리" style={{marginLeft:"auto",background:"transparent",border:"1px solid #e6e2db",color:"#5b6b82",borderRadius:5,padding:"4px 10px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>⚙ 능력치 관리</button>
                    </div>
                    <div style={{...cardStyle,padding:0,overflow:"hidden",borderTop:`3px solid ${curGrpColor}`}}>
                      <div style={{textAlign:"left",fontSize:13,color:curGrpColor,fontWeight:700,letterSpacing:1,padding:"9px 15px 8px",background:`linear-gradient(90deg,${curGrpColor}1f,${curGrpColor}08)`,borderBottom:`1px solid ${curGrpColor}33`,marginBottom:6}}>{curGroup?.name||""}</div>
                      <div style={{padding:"2px 12px 10px"}}>
                      {curAbs.length===0 && <div style={{fontSize:12,color:"#6b7a90"}}>이 그룹에 능력치가 없습니다. ⚙ 능력치 관리에서 추가하세요.</div>}
                      {curAbs.map(ab=>{
                        const val = editing ? editD.attrs[ab.key] : display.attrs[ab.key];
                        const sc = abScore(ab, val);
                        return editing ? (
                          <Bar key={ab.key} ab={ab} value={val} editing={true} onChange={v=>setEditD(d=>({...d,attrs:{...d.attrs,[ab.key]:v}}))} barColor={curGrpColor} />
                        ) : (
                          <div key={ab.key} onClick={()=>setQuickInput({ab, color:curGrpColor})}
                            style={{display:"flex",alignItems:"center",gap:8,marginBottom:5,cursor:"pointer",borderRadius:6,padding:"3px 4px",transition:"background 0.15s"}}
                            onMouseEnter={e=>e.currentTarget.style.background="rgba(22,66,138,0.05)"}
                            onMouseLeave={e=>e.currentTarget.style.background="transparent"}>
                            <span style={{width:92,textAlign:"left",fontSize:12,color:"#2b3a52",fontFamily:"'Barlow Condensed',sans-serif",flexShrink:0,whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{ab.label}</span>
                            <div style={{flex:1,height:8,background:"rgba(22,66,138,0.08)",borderRadius:4,overflow:"hidden"}}>
                              <div style={{width:`${sc??0}%`,height:"100%",background:`linear-gradient(90deg,${curGrpColor}cc,${curGrpColor})`,borderRadius:4}} />
                            </div>
                            <span style={{minWidth:36,textAlign:"right",fontSize:13,fontWeight:700,color:curGrpColor,fontFamily:"'Barlow Condensed',sans-serif"}}>{val!=null&&val!==""?val:"-"}</span>
                            <span style={{fontSize:10,color:"#5b6b82",flexShrink:0}}>✏</span>
                          </div>
                        );
                      })}
                      </div>
                    </div>
                  </div>
                  );
                })()}

                {dtab==="포지션 적합도" && (()=>{
                  const fits = calcPositionFits(display.attrs, abilities);
                  const sorted = Object.entries(fits).sort((a,b)=>b[1]-a[1]);
                  const max = sorted[0]?.[1] || 1;
                  const topPos = sorted[0]?.[0];
                  const posColors = {GK:"#c47a12",CB:"#1b50a8",LB:"#1b50a8",RB:"#1b50a8",CDM:"#1f9d55",CM:"#1f9d55",CAM:"#1f9d55",LW:"#e8711c",RW:"#e8711c",ST:"#e8711c"};
                  const posGroupLabel = {GK:"GK",CB:"수비",LB:"수비",RB:"수비",CDM:"미드",CM:"미드",CAM:"미드",LW:"공격",RW:"공격",ST:"공격"};
                  const POS_ORDER = ["GK","CB","LB","RB","CDM","CM","CAM","LW","RW","ST"];
                  return (
                  <div>
                    {/* 포지션 선택 버튼 */}
                    <div style={{...cardStyle,marginBottom:12,padding:"10px 12px"}}>
                      <div style={{fontSize:10,color:"#1b50a8",fontWeight:700,letterSpacing:2,marginBottom:8}}>포지션 선택</div>
                      <div style={{display:"flex",flexWrap:"wrap",gap:6}}>
                        {POS_ORDER.map(pos=>{
                          const s = fits[pos]??0;
                          const active = selPosTab===pos;
                          const col = posColors[pos];
                          return (
                            <button key={pos} onClick={()=>setSelPosTab(active?null:pos)}
                              style={{padding:"5px 11px",borderRadius:6,fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer",
                                border:`1.5px solid ${active?col:"#e6e2db"}`,
                                background:active?col+"22":"#eef0f4",
                                color:active?col:"#5b6b82"}}>
                              {pos}
                              <span style={{marginLeft:4,fontSize:11,fontWeight:900,color:active?col:s>=70?"#15803d":s>=50?"#b7860b":"#d8443a"}}>{s}</span>
                            </button>
                          );
                        })}
                        {selPosTab&&<button onClick={()=>setSelPosTab(null)} style={{padding:"5px 11px",borderRadius:6,fontSize:11,cursor:"pointer",border:"1px solid #e6e2db",background:"transparent",color:"#5b6b82"}}>전체보기</button>}
                      </div>
                    </div>

                    {/* 선택 포지션 상세 분석 */}
                    {selPosTab ? (()=>{
                      const pos = selPosTab;
                      const score = fits[pos]??0;
                      const col = posColors[pos];
                      const weights = POSITION_PROFILES[pos]||{};
                      const allKeys = Object.entries(weights).sort((a,b)=>b[1]-a[1]);
                      return (
                        <div>
                          <div style={{...cardStyle,marginBottom:12,display:"flex",alignItems:"center",gap:16}}>
                            <div style={{textAlign:"center",minWidth:72}}>
                              <div style={{fontSize:36,fontWeight:900,color:col,fontFamily:"'Oswald',sans-serif",lineHeight:1}}>{pos}</div>
                              <div style={{fontSize:10,color:"#5b6b82",marginTop:3}}>{posGroupLabel[pos]}</div>
                            </div>
                            <div style={{flex:1}}>
                              <div style={{fontSize:11,color:"#5b6b82",marginBottom:4}}>{display.name} 포지션 적합도</div>
                              <div style={{display:"flex",alignItems:"baseline",gap:6}}>
                                <div style={{fontSize:38,fontWeight:900,color:score>=70?"#15803d":score>=50?"#b7860b":"#d8443a",fontFamily:"'Oswald',sans-serif",lineHeight:1}}>{score}</div>
                                <div style={{fontSize:12,color:"#93a0b3"}}>/100</div>
                              </div>
                              <div style={{marginTop:6,height:6,background:"#eef0f4",borderRadius:3,overflow:"hidden"}}>
                                <div style={{width:`${score}%`,height:"100%",background:score>=70?"#15803d":score>=50?"#b7860b":"#d8443a",borderRadius:3}} />
                              </div>
                            </div>
                          </div>
                          <div style={cardStyle}>
                            <div style={{fontSize:10,color:"#1b50a8",fontWeight:700,letterSpacing:2,marginBottom:12}}>핵심 능력치 분석</div>
                            {allKeys.map(([key, w])=>{
                              const ab = abilities.find(a=>a.key===key);
                              if(!ab) return null;
                              const val = display.attrs?.[key];
                              const s = abScore(ab, val);
                              const needed = Math.round(w*100);
                              return (
                                <div key={key} style={{marginBottom:10}}>
                                  <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:3}}>
                                    <div style={{flex:1,fontSize:11,color:"#2a66c9"}}>{ab.label}</div>
                                    <div style={{fontSize:10,color:"#93a0b3"}}>필요 {needed}</div>
                                    <div style={{fontSize:13,fontWeight:700,color:s===null?"#93a0b3":s>=70?"#15803d":s>=50?"#b7860b":"#d8443a",fontFamily:"'Oswald',sans-serif",width:28,textAlign:"right"}}>{s??"-"}</div>
                                  </div>
                                  <div style={{height:6,background:"#eef0f4",borderRadius:3,overflow:"hidden",position:"relative"}}>
                                    <div style={{position:"absolute",left:`${needed}%`,top:0,bottom:0,width:2,background:"#e9edf3"}} />
                                    {s!==null&&<div style={{width:`${s}%`,height:"100%",background:s>=70?"#15803d":s>=50?"#b7860b":"#d8443a",borderRadius:3,opacity:0.85}} />}
                                  </div>
                                </div>
                              );
                            })}
                          </div>
                          <div style={{...cardStyle,marginTop:12}}>
                            <div style={{fontSize:10,color:"#1b50a8",fontWeight:700,letterSpacing:2,marginBottom:8}}>강점 / 보완 필요</div>
                            <div style={{display:"flex",gap:8}}>
                              <div style={{flex:1}}>
                                <div style={{fontSize:10,color:"#15803d",marginBottom:6}}>✓ 강점</div>
                                {allKeys.filter(([key])=>{const ab=abilities.find(a=>a.key===key);const s=abScore(ab,display.attrs?.[key]);return s!==null&&s>=70;}).slice(0,4).map(([key])=>{
                                  const ab=abilities.find(a=>a.key===key);
                                  const s=abScore(ab,display.attrs?.[key]);
                                  return <div key={key} style={{fontSize:11,color:"#15803d",marginBottom:4}}>● {ab.label} <span style={{fontWeight:700}}>{s}</span></div>;
                                })}
                                {allKeys.filter(([key])=>{const ab=abilities.find(a=>a.key===key);const s=abScore(ab,display.attrs?.[key]);return s!==null&&s>=70;}).length===0&&<div style={{fontSize:11,color:"#93a0b3"}}>—</div>}
                              </div>
                              <div style={{flex:1}}>
                                <div style={{fontSize:10,color:"#d8443a",marginBottom:6}}>↑ 보완</div>
                                {allKeys.filter(([key])=>{const ab=abilities.find(a=>a.key===key);const s=abScore(ab,display.attrs?.[key]);return s===null||s<50;}).slice(0,4).map(([key])=>{
                                  const ab=abilities.find(a=>a.key===key);
                                  const s=abScore(ab,display.attrs?.[key]);
                                  return <div key={key} style={{fontSize:11,color:"#d8443a",marginBottom:4}}>● {ab.label} <span style={{fontWeight:700}}>{s??"-"}</span></div>;
                                })}
                                {allKeys.filter(([key])=>{const ab=abilities.find(a=>a.key===key);const s=abScore(ab,display.attrs?.[key]);return s===null||s<50;}).length===0&&<div style={{fontSize:11,color:"#93a0b3"}}>—</div>}
                              </div>
                            </div>
                          </div>
                        </div>
                      );
                    })() : (
                    /* 전체 순위 개요 */
                    <div>
                      <div style={{...cardStyle,marginBottom:12,display:"flex",alignItems:"center",gap:16}}>
                        <div style={{textAlign:"center",minWidth:72}}>
                          <div style={{fontSize:32,fontWeight:900,color:posColors[topPos]||"#1b50a8",fontFamily:"'Oswald',sans-serif",lineHeight:1}}>{topPos}</div>
                          <div style={{fontSize:10,color:"#5b6b82",marginTop:3}}>최적 포지션</div>
                        </div>
                        <div style={{flex:1}}>
                          <div style={{fontSize:12,color:"#2a66c9",fontWeight:700,marginBottom:4}}>{display.name}의 능력치 프로필 분석</div>
                          <div style={{fontSize:11,color:"#5b6b82"}}>상위 3: {sorted.slice(0,3).map(([p,s])=>`${p}(${s})`).join(" · ")}</div>
                          <div style={{fontSize:10,color:"#93a0b3",marginTop:4}}>※ 포지션 선택 시 상세 분석</div>
                        </div>
                      </div>
                      <div style={cardStyle}>
                        <div style={{fontSize:10,color:"#1b50a8",fontWeight:700,letterSpacing:2,marginBottom:12}}>포지션별 적합도</div>
                        {sorted.map(([pos, score], i) => (
                          <div key={pos} style={{marginBottom:9,cursor:"pointer"}} onClick={()=>setSelPosTab(pos)}>
                            <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:3}}>
                              <div style={{width:38,fontSize:12,fontWeight:700,color:i<3?posColors[pos]:"#5b6b82",fontFamily:"'Barlow Condensed',sans-serif"}}>{pos}</div>
                              <div style={{fontSize:10,color:"#93a0b3",width:32}}>{posGroupLabel[pos]}</div>
                              <div style={{flex:1,height:8,background:"#eef0f4",borderRadius:4,overflow:"hidden"}}>
                                <div style={{width:`${score/max*100}%`,height:"100%",background:i<3?posColors[pos]:"#9ec0ee",borderRadius:4}} />
                              </div>
                              <div style={{width:32,textAlign:"right",fontSize:13,fontWeight:700,color:i<3?posColors[pos]:"#5b6b82",fontFamily:"'Oswald',sans-serif"}}>{score}</div>
                              {i===0&&<span style={{fontSize:10,color:"#c47a12"}}>★</span>}
                            </div>
                          </div>
                        ))}
                      </div>
                    </div>
                    )}
                  </div>
                  );
                })()}

                {dtab==="훈련 추천" && (()=>{
                  const scored = abilities
                    .map(ab => ({ ab, score: abScore(ab, display.attrs?.[ab.key]) }))
                    .filter(x => x.score !== null)
                    .sort((a, b) => a.score - b.score);
                  const weak = scored.slice(0, Math.max(3, scored.filter(x=>x.score<60).length));
                  const topWeak = weak.slice(0, Math.max(3, weak.filter(x=>x.score<60).length)).slice(0,Math.max(3,1));
                  // TOP 3 (또는 score<60 전부, 최소 3개)
                  const finalWeak = scored.slice(0, Math.max(3, scored.filter(x=>x.score<60).length)).slice(0,10);
                  const displayWeak = finalWeak.slice(0,3).concat(finalWeak.slice(3).filter(x=>x.score<60));
                  return (
                  <div>
                    <div style={{...cardStyle,marginBottom:12,display:"flex",alignItems:"center",justifyContent:"space-between",flexWrap:"wrap",gap:8}}>
                      <span style={{fontSize:11,color:"#2a66c9",fontWeight:700,letterSpacing:1}}>⚽ 약점 역량 기반 맞춤 훈련 제안</span>
                      <button onClick={()=>setTrainCatalogOpen(true)} style={{background:"transparent",border:"1px solid #d6d2ca",color:"#5b6b82",borderRadius:5,padding:"4px 11px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>🔧 카탈로그 편집</button>
                    </div>
                    {displayWeak.length===0 && (
                      <div style={{...cardStyle,color:"#6b7a90",fontSize:12,textAlign:"center",padding:24}}>능력치 데이터가 없습니다. 능력치를 입력해주세요.</div>
                    )}
                    {displayWeak.map(({ab, score})=>{
                      const gi = groups.findIndex(g=>g.id===ab.group);
                      const gc = groupColorAt(gi < 0 ? 0 : gi);
                      const grpName = groups.find(g=>g.id===ab.group)?.name || "";
                      const recs = (trainCatalog[ab.group] || []).slice(0,2);
                      return (
                        <div key={ab.key} style={{...cardStyle,marginBottom:10,borderLeft:`3px solid ${gc}`}}>
                          <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:8}}>
                            <span style={{fontWeight:700,color:gc,fontSize:13,fontFamily:"'Barlow Condensed',sans-serif"}}>{ab.label}</span>
                            <span style={{background:gc+"33",color:gc,borderRadius:4,padding:"1px 7px",fontSize:11,fontWeight:700}}>{score}점</span>
                            <span style={{fontSize:10,color:"#6b7a90",marginLeft:2}}>{grpName}</span>
                            {score<60 && <span style={{fontSize:10,color:"#d8443a",fontWeight:700,marginLeft:"auto"}}>⚠ 취약</span>}
                          </div>
                          {recs.length > 0 ? (
                            <div>
                              <div style={{fontSize:10,color:"#6b7a90",marginBottom:5,letterSpacing:0.5}}>추천 훈련</div>
                              {recs.map((r,i)=>(
                                <div key={i} style={{display:"flex",alignItems:"center",gap:7,padding:"5px 8px",background:"#eef0f4",borderRadius:5,marginBottom:4}}>
                                  <span style={{color:gc,fontSize:12,fontWeight:700}}>{i+1}</span>
                                  <span style={{fontSize:12,color:"#5b6b82"}}>{r}</span>
                                </div>
                              ))}
                            </div>
                          ) : (
                            <div style={{fontSize:11,color:"#6b7a90"}}>이 그룹에 훈련 항목이 없습니다. 카탈로그 편집에서 추가하세요.</div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                  );
                })()}

                {dtab==="성장 추적" && (
                  <div>
                    <div style={{display:"flex",alignItems:"center",marginBottom:11}}>
                      <span style={{fontSize:11,color:"#2a66c9",fontWeight:700,letterSpacing:1}}>OVR 성장 추이</span>
                      <button onClick={()=>setSnapModal(true)} style={{marginLeft:"auto",background:"#e9edf3",border:"1px solid #9ec0ee",color:"#2a4a7a",borderRadius:5,padding:"5px 13px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>📸 스냅샷 기록</button>
                    </div>
                    <div style={{...cardStyle,marginBottom:12}}>
                      <GrowthLine history={sel?.history||[]} abilities={abilities} />
                    </div>
                    <div style={{...cardStyle,marginBottom:12}}>
                      <div style={{fontSize:10,color:"#1b50a8",fontWeight:700,letterSpacing:2,marginBottom:9}}>능력치별 변화 (단위 기준)</div>
                      {(sel?.history||[]).length<2 && <p style={{color:"#6b7a90",fontSize:12}}>스냅샷 2개 이상이면 능력치별 추이가 표시됩니다</p>}
                      {(sel?.history||[]).length>=2 && (() => {
                        const rows = abilities.map(ab => <AbilityGrowthLine key={ab.key} ab={ab} history={sel.history} />).filter(Boolean);
                        return rows.length ? rows : <p style={{color:"#6b7a90",fontSize:12}}>변화를 표시할 데이터가 없습니다</p>;
                      })()}
                    </div>
                    <div style={cardStyle}>
                      <div style={{fontSize:10,color:"#1b50a8",fontWeight:700,letterSpacing:2,marginBottom:9}}>스냅샷 이력 (OVR)</div>
                      {(sel?.history||[]).length===0 && <p style={{color:"#6b7a90",fontSize:12}}>스냅샷이 없습니다</p>}
                      {[...(sel?.history||[])].reverse().map((h,i,arr)=>{
                        const v2=ovr(h.attrs), p2=arr[i+1], diff=p2?v2-ovr(p2.attrs):0;
                        return (
                          <div key={i} style={{display:"flex",alignItems:"center",gap:10,padding:"6px 0",borderBottom:"1px solid #e6e2db"}}>
                            <span style={{fontSize:17,fontWeight:900,color:getColor(v2),fontFamily:"'Oswald',sans-serif",width:32}}>{v2}</span>
                            <div style={{flex:1}}>
                              <div style={{fontSize:12,fontWeight:700,color:"#14223b"}}>{h.label}</div>
                              <div style={{fontSize:10,color:"#6b7a90"}}>{h.date}</div>
                            </div>
                            {diff!==0 && <span style={{fontSize:12,fontWeight:700,color:diff>0?"#15803d":"#d8443a"}}>{diff>0?"+":""}{diff}</span>}
                          </div>
                        );
                      })}
                    </div>
                  </div>
                )}
              </div>
            )}

            {!adding && !display && <p style={{color:"#6b7a90",textAlign:"center",marginTop:80,fontSize:15}}>선수를 선택하세요</p>}
          </div>
        </div>
      )}

      {/* ===== TEAM VIEW ===== */}
      {nav==="팀 관리" && (
        <div className="team-view" style={{flex:1,overflowY:"auto",padding:"16px 24px"}}>
          <div style={{display:"flex",alignItems:"center",marginBottom:16}}>
            <span style={{fontFamily:"'Oswald',sans-serif",fontSize:19,fontWeight:700,letterSpacing:2}}>팀 관리</span>
            <button onClick={()=>setAddTeam(true)} style={{marginLeft:"auto",background:"linear-gradient(135deg,#1b50a8,#16428a)",border:"none",color:"#fff",borderRadius:5,padding:"7px 16px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,fontWeight:700,cursor:"pointer"}}>+ 팀 추가</button>
          </div>
          {addTeam && (
            <div style={{...cardStyle,border:"1px solid #d6d2ca",marginBottom:16}}>
              <div style={{fontSize:11,color:"#1b50a8",fontWeight:700,letterSpacing:1,marginBottom:9}}>새 팀 만들기</div>
              <div style={{display:"flex",gap:9,alignItems:"flex-end",flexWrap:"wrap"}}>
                <div style={{flex:2,minWidth:110}}><div style={{fontSize:10,color:"#2a66c9",marginBottom:3}}>팀 이름</div><input value={newTeam.name} onChange={e=>setNewTeam(t=>({...t,name:e.target.value}))} style={INPUT} /></div>
                <div style={{flex:1,minWidth:70}}><div style={{fontSize:10,color:"#2a66c9",marginBottom:3}}>배지</div><input value={newTeam.badge} onChange={e=>setNewTeam(t=>({...t,badge:e.target.value}))} style={INPUT} /></div>
                <div style={{flex:1,minWidth:70}}><div style={{fontSize:10,color:"#2a66c9",marginBottom:3}}>컬러</div><input type="color" value={newTeam.color} onChange={e=>setNewTeam(t=>({...t,color:e.target.value}))} style={{...INPUT,padding:2,height:33}} /></div>
                <button onClick={saveTeamFn} style={{background:"#16428a",border:"none",color:"#fff",borderRadius:5,padding:"8px 16px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,fontWeight:700,cursor:"pointer"}}>저장</button>
                <button onClick={()=>setAddTeam(false)} style={{background:"#f4f6f9",border:"1px solid #d6d2ca",color:"#6b7a90",borderRadius:5,padding:"8px 11px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,cursor:"pointer"}}>취소</button>
              </div>
            </div>
          )}
          <div style={{display:"flex",flexDirection:"column",gap:14}}>
            {teams.map(team=>{
              const roster=players.filter(p=>p.tid===team.id);
              const avgO=roster.length?Math.round(roster.reduce((s,p)=>s+ovr(p.attrs),0)/roster.length):0;
              return (
                <div key={team.id} style={{background:"#ffffff",border:`1px solid ${team.color}44`,borderLeft:`4px solid ${team.color}`,borderRadius:8,padding:"14px 18px"}}>
                  <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:10}}>
                    <span style={{fontSize:26}}>{team.badge}</span>
                    <div>
                      <div style={{fontFamily:"'Oswald',sans-serif",fontSize:17,fontWeight:700}}>{team.name}</div>
                      <div style={{fontSize:11,color:"#6b7a90"}}>선수 {roster.length}명{roster.length>0?` · 평균 OVR `:""}{roster.length>0&&<span style={{color:getColor(avgO),fontWeight:700}}>{avgO}</span>}</div>
                    </div>
                    <button onClick={()=>delTeam(team.id)} style={{marginLeft:"auto",background:"#fbeceb",border:"1px solid #f0b6b1",color:"#d8443a",borderRadius:5,padding:"5px 11px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,cursor:"pointer"}}>팀 삭제</button>
                  </div>
                  {roster.length===0 && <p style={{color:"#6b7a90",fontSize:12,marginBottom:10}}>소속 선수 없음</p>}
                  <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(180px,1fr))",gap:7}}>
                    {roster.map(p=>{
                      const v=ovr(p.attrs);
                      return (
                        <div key={p.id} style={{display:"flex",alignItems:"center",gap:8,background:"#eef0f4",borderRadius:5,padding:"7px 10px"}}>
                          <Avatar photo={p.photo} name={p.name} size={30} ovrVal={v} color={getColor(v)} mode={cardMode} number={p.number} pos={p.pos} />
                          <div style={{flex:1,minWidth:0}}>
                            <div style={{fontSize:12,fontWeight:700,color:"#14223b",whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{p.name}</div>
                            <div style={{fontSize:10,color:"#2a66c9"}}>{p.pos} · {p.club}</div>
                          </div>
                          <button onClick={()=>assignTeam(p.id,"")} style={{background:"transparent",border:"none",color:"#6b7a90",cursor:"pointer",fontSize:11}}>✕</button>
                        </div>
                      );
                    })}
                  </div>
                  <div style={{marginTop:10}}>
                    <select onChange={e=>{if(e.target.value){assignTeam(parseInt(e.target.value),team.id);e.target.value="";}}} style={{...INPUT,maxWidth:210,fontSize:11,color:"#2a66c9"}}>
                      <option value="">+ 선수 영입하기</option>
                      {players.filter(p=>p.tid!==team.id).map(p=><option key={p.id} value={p.id}>{p.name} ({p.pos}) OVR {ovr(p.attrs)}</option>)}
                    </select>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* ===== BEST 11 VIEW ===== */}
      {nav==="베스트 11" && (
        <div className="best11-layout" style={{display:"flex",flex:1,minHeight:0,overflow:"hidden"}}>
          {/* pitch */}
          <div className="best11-pitch-col" style={{flex:"0 0 420px",padding:"14px 14px 14px 18px",display:"flex",flexDirection:"column",gap:10,overflowY:"auto"}}>
            {activeMatch && (
              <div style={{background:"#e7f4ec",border:"1px solid #b7dfc6",borderRadius:8,padding:"9px 13px",display:"flex",alignItems:"center",gap:10,flexWrap:"wrap"}}>
                <div style={{flex:1,minWidth:120}}>
                  <div style={{fontSize:9,color:"#1f9d55",fontWeight:700,letterSpacing:1}}>📌 경기 라인업 편집 중</div>
                  <div style={{fontSize:12,fontWeight:700,color:"#14223b"}}>{activeMatch.date} · vs {activeMatch.opponent} ({activeMatch.homeAway==="home"?"홈":"원정"})</div>
                </div>
                <button onClick={saveMatchLineup} style={{background:"#16428a",border:"none",color:"#fff",borderRadius:5,padding:"6px 13px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>💾 라인업 저장</button>
                <button onClick={exitMatchEdit} style={{background:"transparent",border:"1px solid #d6d2ca",color:"#5b6b82",borderRadius:5,padding:"6px 11px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,cursor:"pointer"}}>닫기</button>
              </div>
            )}
            <div style={{display:"flex",gap:8,alignItems:"center",flexWrap:"wrap"}}>
              <span style={{fontFamily:"'Oswald',sans-serif",fontSize:15,fontWeight:700,letterSpacing:2}}>🏆 베스트 11</span>
              <select value={formation} onChange={e=>{const f=e.target.value;setFormation(f);setLineup(Array(FORMATIONS[f].length).fill(null));setSelSlot(null);setSlotPositions({});setSlotPosOverrides({});}} style={{...INPUT,width:"auto",fontSize:12,padding:"5px 10px",flex:1,minWidth:90}}>
                {Object.keys(FORMATIONS).map(f=><option key={f}>{f}</option>)}
              </select>
              <button onClick={()=>setRecFormOpen(true)} style={{background:"linear-gradient(135deg,#16428a,#8e44ad)",border:"none",color:"#fff",borderRadius:5,padding:"5px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>🎯 추천</button>
              <button onClick={clearLineup} style={{background:"transparent",border:"1px solid #d6d2ca",color:"#5b6b82",borderRadius:5,padding:"5px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,cursor:"pointer"}}>초기화</button>
            </div>
            <div style={{display:"flex",gap:6,flexWrap:"wrap"}}>
              <button onClick={()=>setShowBench(v=>!v)} style={{background:showBench?"#16428a":"transparent",border:showBench?"1px solid #2a66c9":"1px solid #cfd6e2",color:showBench?"#fff":"#5b6b82",borderRadius:5,padding:"5px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>🪑 벤치 {showBench?"끄기":"켜기"}</button>
              <button onClick={()=>setShowZones(v=>!v)} style={{background:showZones?"#16428a":"transparent",border:showZones?"1px solid #2a66c9":"1px solid #cfd6e2",color:showZones?"#fff":"#5b6b82",borderRadius:5,padding:"5px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>🔢 18존 {showZones?"끄기":"켜기"}</button>
              <button onClick={()=>setShowChannels(v=>!v)} style={{background:showChannels?"#16428a":"transparent",border:showChannels?"1px solid #2a66c9":"1px solid #cfd6e2",color:showChannels?"#fff":"#5b6b82",borderRadius:5,padding:"5px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>📐 5채널 {showChannels?"끄기":"켜기"}</button>
              <button onClick={handlePrintLineup} style={{background:"transparent",border:"1px solid #d6d2ca",color:"#2a4a7a",borderRadius:5,padding:"5px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>🖨 프린트</button>
              <button onClick={handleShareLineup} style={{background:"transparent",border:"1px solid #d6d2ca",color:"#2a4a7a",borderRadius:5,padding:"5px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>📤 공유</button>
            </div>
            {/* Formation notes */}
            {FORMATION_NOTES[formation] && (
              <div style={{background:"#ffffff",border:"1px solid #e6e2db",borderRadius:8,padding:"10px 13px"}}>
                <div style={{fontSize:10,color:"#1b50a8",fontWeight:700,letterSpacing:2,marginBottom:7}}>📋 포메이션 메모</div>
                <div style={{display:"flex",flexDirection:"column",gap:4}}>
                  <div style={{display:"flex",gap:8,alignItems:"flex-start"}}>
                    <span style={{fontSize:10,fontWeight:700,color:"#1f9d55",width:32,flexShrink:0}}>강점</span>
                    <span style={{fontSize:11,color:"#14223b",flex:1}}>{FORMATION_NOTES[formation].강점}</span>
                  </div>
                  <div style={{display:"flex",gap:8,alignItems:"flex-start"}}>
                    <span style={{fontSize:10,fontWeight:700,color:"#d8443a",width:32,flexShrink:0}}>약점</span>
                    <span style={{fontSize:11,color:"#14223b",flex:1}}>{FORMATION_NOTES[formation].약점}</span>
                  </div>
                  <div style={{display:"flex",gap:8,alignItems:"flex-start"}}>
                    <span style={{fontSize:10,fontWeight:700,color:"#e8711c",width:32,flexShrink:0}}>추천</span>
                    <span style={{fontSize:11,color:"#6b7a90",flex:1}}>{FORMATION_NOTES[formation].추천}</span>
                  </div>
                </div>
              </div>
            )}
            {selSlot!==null && (
              <div style={{background:"#e7f4ec",border:"1px solid #b7dfc6",borderRadius:6,padding:"7px 12px",fontSize:12,color:"#1f9d55",fontWeight:700}}>
                📌 슬롯 {selSlot+1} ({slots[selSlot]?.p}) — 오른쪽에서 선수를 클릭하세요
              </div>
            )}
            <Pitch formation={formation} lineup={lineup} players={players} onSlot={handleSlot} selSlot={selSlot} slotPositions={slotPositions} onDragEnd={handleDragEnd} slotPosOverrides={slotPosOverrides} showZones={showZones} showChannels={showChannels} cardMode={cardMode} abilities={abilities} />
            {/* lineup table */}
            <div style={{...cardStyle}}>
              <div style={{fontSize:10,color:"#1b50a8",fontWeight:700,letterSpacing:2,marginBottom:8}}>라인업</div>
              {slots.map((slot,i)=>{
                const pid=lineup[i], p=players.find(x=>x.id===pid)||null, v=p?ovr(p.attrs):null;
                const curPos = slotPosOverrides[i] || slot.p;
                return (
                  <div key={i} style={{display:"flex",alignItems:"center",gap:8,padding:"5px 0",borderBottom:"1px solid #e6e2db"}}>
                    {/* Position input */}
                    <input value={curPos}
                      onChange={e=>setSlotPosOverrides(prev=>({...prev,[i]:e.target.value.toUpperCase().slice(0,4)}))}
                      style={{background:"#e9edf3",border:"1px solid #d6d2ca",color:"#1b50a8",
                        borderRadius:4,padding:"2px 4px",fontFamily:"'Barlow Condensed',sans-serif",
                        fontSize:11,fontWeight:700,width:48,flexShrink:0,textAlign:"center",outline:"none"}}/>
                    {p ? (
                      <>
                        <Avatar photo={p.photo} name={p.name} size={22} ovrVal={v} color={getColor(v)} mode={cardMode} number={p.number} pos={p.pos} />
                        <span style={{flex:1,fontSize:12,fontWeight:700,color:"#14223b",whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{p.name}</span>
                        <span style={{fontSize:11,fontWeight:700,color:getColor(v),flexShrink:0}}>{v}</span>
                        <button onClick={()=>{const nl=[...lineup];nl[i]=null;setLineup(nl);}} style={{background:"transparent",border:"none",color:"#6b7a90",cursor:"pointer",fontSize:10,flexShrink:0}}>✕</button>
                      </>
                    ) : (
                      <span style={{flex:1,fontSize:11,color:"#6b7a90"}}>미배치</span>
                    )}
                  </div>
                );
              })}
              {lineup.filter(Boolean).length===slots.length && (
                <div style={{marginTop:9,background:"#e7f4ec",borderRadius:5,padding:"6px 10px",fontSize:11,color:"#1f9d55",fontWeight:700,textAlign:"center"}}>
                  ✅ 완성! 평균 OVR: {Math.round(lineup.filter(Boolean).map(pid=>ovr(players.find(p=>p.id===pid)?.attrs||{})).reduce((a,b)=>a+b,0)/slots.length)}
                </div>
              )}
            </div>
            {/* bench */}
            {showBench && (
              <div style={{...cardStyle}}>
                <div style={{fontSize:10,color:"#e8711c",fontWeight:700,letterSpacing:2,marginBottom:8}}>🪑 벤치 ({bench.length}명)</div>
                {bench.length===0 && <p style={{color:"#6b7a90",fontSize:12}}>오른쪽 선수 목록에서 "벤치+" 버튼으로 후보를 추가하세요</p>}
                {bench.map(pid=>{
                  const p=players.find(x=>x.id===pid);
                  if(!p) return null;
                  const v=ovr(p.attrs);
                  return (
                    <div key={pid} style={{display:"flex",alignItems:"center",gap:8,padding:"5px 0",borderBottom:"1px solid #e6e2db"}}>
                      <Avatar photo={p.photo} name={p.name} size={22} ovrVal={v} color={getColor(v)} mode={cardMode} number={p.number} pos={p.pos} />
                      <span style={{flex:1,fontSize:12,fontWeight:700,color:"#14223b",whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{p.name}</span>
                      <span style={{background:"#e9edf3",borderRadius:3,padding:"1px 6px",fontSize:10,fontWeight:700,color:"#1b50a8",fontFamily:"'Barlow Condensed',sans-serif"}}>{p.pos}</span>
                      <span style={{fontSize:11,fontWeight:700,color:getColor(v),flexShrink:0}}>{v}</span>
                      <button onClick={()=>toggleBench(pid)} style={{background:"transparent",border:"none",color:"#6b7a90",cursor:"pointer",fontSize:10,flexShrink:0}}>✕</button>
                    </div>
                  );
                })}
              </div>
            )}
          </div>

          {/* picker */}
          <div className="best11-picker-col" style={{flex:1,background:"#eef0f4",borderLeft:"1px solid #e6e2db",display:"flex",flexDirection:"column",overflow:"hidden"}}>
            <div style={{padding:"10px 12px",borderBottom:"1px solid #e6e2db",flexShrink:0}}>
              <div style={{fontSize:11,color:"#1b50a8",fontWeight:700,letterSpacing:1,marginBottom:7}}>선수 선택 {selSlot!==null?`— ${slots[selSlot]?.p} 슬롯`:""}</div>
              <select value={formFilter} onChange={e=>setFormFilter(e.target.value)} style={{...INPUT,fontSize:11,padding:"4px 8px"}}>
                <option value="all">전체</option>
                {teams.map(t=><option key={t.id} value={t.id}>{t.badge} {t.name}</option>)}
                <option value="none">팀 없음</option>
              </select>
            </div>
            <div style={{flex:1,overflowY:"auto",padding:"7px 10px"}}>
              {[...formPlayers].sort((a,b)=>ovr(b.attrs)-ovr(a.attrs)).map(p=>{
                const v=ovr(p.attrs), inL=lineup.includes(p.id), inBench=bench.includes(p.id);
                return (
                  <div key={p.id} onClick={()=>selSlot!==null?assignSlot(p.id):null}
                    style={{display:"flex",alignItems:"center",gap:9,background:inL?"#e7f4ec":inBench?"#fdf3dd":"#ffffff",border:inL?"1px solid #e8f5e9":inBench?"1px solid #f3d3a8":"1px solid #e6e2db",borderRadius:6,padding:"8px 10px",marginBottom:5,cursor:selSlot!==null?"pointer":"default",opacity:inL&&selSlot===null?0.6:1,transition:"all 0.15s"}}>
                    <Avatar photo={p.photo} name={p.name} size={36} ovrVal={v} color={getColor(v)} mode={cardMode} number={p.number} pos={p.pos} />
                    <div style={{flex:1,minWidth:0}}>
                      <div style={{fontSize:13,fontWeight:700,color:"#14223b",whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>{p.name}</div>
                      <div style={{fontSize:10,color:"#5b6b82"}}>{p.club}</div>
                    </div>
                    <div style={{display:"flex",flexDirection:"column",alignItems:"flex-end",gap:2}}>
                      <div style={{background:"#e9edf3",borderRadius:3,padding:"1px 6px",fontSize:11,fontWeight:700,color:"#1b50a8",fontFamily:"'Barlow Condensed',sans-serif"}}>{p.pos}</div>
                      <div style={{fontSize:14,fontWeight:900,color:getColor(v),fontFamily:"'Oswald',sans-serif"}}>{v}</div>
                    </div>
                    {inL && <span style={{fontSize:9,color:"#1f9d55",fontWeight:700,flexShrink:0}}>✓</span>}
                    <button onClick={e=>{e.stopPropagation(); toggleBench(p.id);}} style={{background:"transparent",border:`1px solid ${inBench?"#f3d3a8":"#d6d2ca"}`,color:inBench?"#e8711c":"#5b6b82",borderRadius:4,padding:"3px 7px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:10,fontWeight:700,cursor:"pointer",flexShrink:0}}>{inBench?"벤치 제외":"벤치+"}</button>
                  </div>
                );
              })}
            </div>
          </div>
        </div>
      )}

      {/* ===== MATCH SCHEDULE VIEW ===== */}
      {nav==="경기 일정" && (
        <div className="team-view" style={{flex:1,overflowY:"auto",padding:"16px 24px"}}>
          <div style={{display:"flex",alignItems:"center",marginBottom:16}}>
            <span style={{fontFamily:"'Oswald',sans-serif",fontSize:19,fontWeight:700,letterSpacing:2}}>📅 경기 일정</span>
            <button onClick={startAddMatch} style={{marginLeft:"auto",background:"linear-gradient(135deg,#1b50a8,#16428a)",border:"none",color:"#fff",borderRadius:5,padding:"7px 16px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,fontWeight:700,cursor:"pointer"}}>+ 경기 추가</button>
          </div>
          {addingMatch && (
            <div style={{...cardStyle,border:"1px solid #d6d2ca",marginBottom:16}}>
              <div style={{fontSize:11,color:"#1b50a8",fontWeight:700,letterSpacing:1,marginBottom:9}}>새 경기 등록</div>
              <div style={{display:"flex",gap:9,alignItems:"flex-end",flexWrap:"wrap"}}>
                <div style={{flex:1,minWidth:130}}>
                  <div style={{fontSize:10,color:"#2a66c9",marginBottom:3}}>날짜</div>
                  <input type="date" value={newMatch.date} onChange={e=>setNewMatch(m=>({...m,date:e.target.value}))} style={INPUT} />
                </div>
                <div style={{flex:2,minWidth:150}}>
                  <div style={{fontSize:10,color:"#2a66c9",marginBottom:3}}>상대팀</div>
                  <input value={newMatch.opponent} onChange={e=>setNewMatch(m=>({...m,opponent:e.target.value}))} placeholder="예: 안양 유나이티드" style={INPUT} />
                </div>
                <div style={{flex:1,minWidth:100}}>
                  <div style={{fontSize:10,color:"#2a66c9",marginBottom:3}}>홈/원정</div>
                  <select value={newMatch.homeAway} onChange={e=>setNewMatch(m=>({...m,homeAway:e.target.value}))} style={INPUT}>
                    <option value="home">홈</option>
                    <option value="away">원정</option>
                  </select>
                </div>
                <div style={{flex:2,minWidth:150}}>
                  <div style={{fontSize:10,color:"#2a66c9",marginBottom:3}}>리그/대회 (선택)</div>
                  <input value={newMatch.competition} onChange={e=>setNewMatch(m=>({...m,competition:e.target.value}))} placeholder="예: 사회인리그 3부" style={INPUT} />
                </div>
                <button onClick={saveNewMatch} style={{background:"#16428a",border:"none",color:"#fff",borderRadius:5,padding:"8px 16px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,fontWeight:700,cursor:"pointer"}}>저장</button>
                <button onClick={()=>setAddingMatch(false)} style={{background:"#f4f6f9",border:"1px solid #d6d2ca",color:"#6b7a90",borderRadius:5,padding:"8px 11px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,cursor:"pointer"}}>취소</button>
              </div>
            </div>
          )}
          <div style={{display:"flex",flexDirection:"column",gap:10}}>
            {sortedMatches.map(m=>{
              const avgO = matchAvgOvr(m);
              return (
                <div key={m.id} onClick={()=>openMatch(m)}
                  style={{background:"#ffffff",border:activeMatchId===m.id?"1px solid #2a66c9":"1px solid #e6e2db",borderLeft:`4px solid ${m.homeAway==="home"?"#16428a":"#c0392b"}`,borderRadius:8,padding:"12px 16px",cursor:"pointer",display:"flex",alignItems:"center",gap:14}}>
                  <div style={{flex:1,minWidth:0}}>
                    <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:4,flexWrap:"wrap"}}>
                      <span style={{fontFamily:"'Oswald',sans-serif",fontSize:15,fontWeight:700}}>vs {m.opponent}</span>
                      <span style={{fontSize:10,fontWeight:700,color:m.homeAway==="home"?"#1b50a8":"#d8443a",background:m.homeAway==="home"?"#e6e2db":"#fbeceb",borderRadius:3,padding:"2px 7px"}}>{m.homeAway==="home"?"홈":"원정"}</span>
                    </div>
                    <div style={{fontSize:11,color:"#5b6b82"}}>{m.date}{m.competition?` · ${m.competition}`:""}</div>
                  </div>
                  <div style={{display:"flex",flexDirection:"column",alignItems:"flex-end",gap:2,flexShrink:0}}>
                    <span style={{fontSize:11,fontWeight:700,color:"#2a4a7a"}}>{formationShort(m.formation)}</span>
                    <span style={{fontSize:14,fontWeight:900,color:avgO!=null?getColor(avgO):"#6b7a90",fontFamily:"'Oswald',sans-serif"}}>{avgO!=null?`OVR ${avgO}`:"미배치"}</span>
                  </div>
                  <button onClick={e=>{e.stopPropagation(); handlePrintMatch(m);}} style={{background:"transparent",border:"1px solid #d6d2ca",color:"#2a4a7a",borderRadius:5,padding:"5px 9px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,cursor:"pointer",flexShrink:0}}>🖨</button>
                  <button onClick={e=>{e.stopPropagation(); handleShareMatch(m);}} style={{background:"transparent",border:"1px solid #d6d2ca",color:"#2a4a7a",borderRadius:5,padding:"5px 9px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,cursor:"pointer",flexShrink:0}}>📤</button>
                  <button onClick={e=>{e.stopPropagation(); delMatch(m.id);}} style={{background:"#fbeceb",border:"1px solid #f0b6b1",color:"#d8443a",borderRadius:5,padding:"5px 9px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,cursor:"pointer",flexShrink:0}}>삭제</button>
                </div>
              );
            })}
            {sortedMatches.length===0 && <p style={{color:"#6b7a90",fontSize:12,textAlign:"center",marginTop:20}}>등록된 경기가 없습니다. "+ 경기 추가"로 새 경기를 등록하세요.</p>}
          </div>
        </div>
      )}

      {/* 선수별 레이더 편집 모달 */}
      {radarEditOpen && sel && (
        <div onClick={()=>setRadarEditOpen(false)} style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.75)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:1000,padding:16}}>
          <div onClick={e=>e.stopPropagation()} style={{background:"#eef0f4",border:"1px solid #d6d2ca",borderRadius:12,width:640,maxWidth:"96vw",maxHeight:"90vh",display:"flex",flexDirection:"column"}}>
            <div style={{display:"flex",alignItems:"center",gap:8,padding:"14px 18px",borderBottom:"1px solid #d6d2ca"}}>
              <div style={{fontFamily:"'Oswald',sans-serif",fontSize:16,fontWeight:700,color:"#1b50a8"}}>🎯 {sel.name} 레이더 편집</div>
              {usingCustomRadar
                ? <span style={{fontSize:9,color:"#1f9d55",border:"1px solid #b7dfc6",borderRadius:100,padding:"2px 8px"}}>선수 전용</span>
                : <span style={{fontSize:9,color:"#5b6b82",border:"1px solid #d6d2ca",borderRadius:100,padding:"2px 8px"}}>기본 레이더 사용 중</span>}
              <button onClick={()=>setRadarEditOpen(false)} style={{marginLeft:"auto",background:"transparent",border:"none",color:"#5b6b82",fontSize:18,cursor:"pointer"}}>✕</button>
            </div>
            <div style={{padding:"14px 18px",overflowY:"auto"}}>
              <div style={{fontSize:11,color:"#5b6b82",marginBottom:12,lineHeight:1.6,background:"#ffffff",border:"1px solid #e6e2db",borderRadius:6,padding:"8px 11px"}}>
                선수마다 테스트 항목이 다를 수 있으니 <b style={{color:"#2a4a7a"}}>이 선수만의 레이더</b>를 만들 수 있어요. 아래에서 능력치를 누르면 <b style={{color:"#2a4a7a"}}>그 능력치 하나가 축</b>으로 추가되고, 여러 능력치를 한 축에 묶을 수도 있습니다. 편집하지 않으면 기본 레이더로 표시됩니다.
              </div>

              <div style={{fontSize:11,color:"#1b50a8",fontWeight:700,letterSpacing:1,marginBottom:6}}>＋ 능력치를 축으로 추가 (개별 항목)</div>
              <div style={{display:"flex",flexWrap:"wrap",gap:5,marginBottom:14}}>
                {abilities.map(ab=>(
                  <button key={ab.key} onClick={()=>addPlayerAxisFromAbility(ab.key)} style={{background:"transparent",border:"1px solid #d6d2ca",color:"#2a4a7a",borderRadius:100,padding:"3px 10px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>+ {ab.label}</button>
                ))}
                {abilities.length===0 && <span style={{fontSize:11,color:"#6b7a90"}}>능력치가 없습니다</span>}
              </div>

              <div style={{fontSize:11,color:"#1b50a8",fontWeight:700,letterSpacing:1,marginBottom:6}}>현재 축 ({playerRadar.length}) — {usingCustomRadar?"이 선수 전용":"기본값(편집 시 전용으로 전환)"}</div>
              {playerRadar.map(ax=>(
                <div key={ax.id} style={{border:"1px solid #e6e2db",borderRadius:8,marginBottom:10,overflow:"hidden"}}>
                  <div style={{display:"flex",alignItems:"center",gap:8,background:"#ffffff",padding:"8px 10px",flexWrap:"wrap"}}>
                    <span style={{fontSize:9,color:"#6b7a90"}}>축</span>
                    <input value={ax.label} onChange={e=>renamePlayerAxis(ax.id,e.target.value)} style={{...INPUT,fontWeight:700,width:150}} />
                    <span style={{fontSize:10,color:"#6b7a90"}}>{ax.keys.length}개</span>
                    <button onClick={()=>deletePlayerAxis(ax.id)} style={{marginLeft:"auto",background:"transparent",border:"1px solid #f0b6b1",color:"#d8443a",borderRadius:5,padding:"4px 8px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,cursor:"pointer"}}>축 삭제</button>
                  </div>
                  <div style={{padding:"8px 10px",display:"flex",flexWrap:"wrap",gap:5}}>
                    {abilities.map(ab=>{
                      const on = ax.keys.includes(ab.key);
                      return <button key={ab.key} onClick={()=>togglePlayerAxisKey(ax.id,ab.key)} style={{background:on?"#16428a":"transparent",border:on?"1px solid #2a66c9":"1px solid #cfd6e2",color:on?"#fff":"#5b6b82",borderRadius:100,padding:"3px 10px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>{on?"✓ ":""}{ab.label}</button>;
                    })}
                  </div>
                </div>
              ))}
              <button onClick={addPlayerAxis} style={{background:"#e9edf3",border:"1px solid #9ec0ee",color:"#2a4a7a",borderRadius:6,padding:"7px 14px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>+ 빈 축 추가</button>
            </div>
            <div style={{padding:"12px 18px",borderTop:"1px solid #d6d2ca",display:"flex",justifyContent:"space-between",alignItems:"center",gap:8,flexWrap:"wrap"}}>
              <div style={{display:"flex",gap:8}}>
                <button onClick={()=>{ if(window.confirm("축을 모두 비우고 이 선수만의 레이더를 새로 만들까요?")) clearPlayerRadar(); }} style={{background:"transparent",border:"1px solid #d6d2ca",color:"#5b6b82",borderRadius:5,padding:"7px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,cursor:"pointer"}}>비우고 새로 만들기</button>
                <button onClick={()=>{ if(window.confirm("이 선수의 레이더를 기본 레이더로 되돌릴까요?")) resetPlayerRadar(); }} disabled={!usingCustomRadar} style={{background:"transparent",border:"1px solid #d6d2ca",color:usingCustomRadar?"#5b6b82":"#e9edf3",borderRadius:5,padding:"7px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,cursor:usingCustomRadar?"pointer":"default"}}>기본 레이더로 되돌리기</button>
              </div>
              <button onClick={()=>setRadarEditOpen(false)} style={{background:"#16428a",border:"none",color:"#fff",borderRadius:5,padding:"8px 22px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,fontWeight:700,cursor:"pointer"}}>완료</button>
            </div>
          </div>
        </div>
      )}

      {/* 능력치 관리 모달 */}
      {attrMgrOpen && (
        <div onClick={()=>setAttrMgrOpen(false)} style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.75)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:1000,padding:16}}>
          <datalist id="unit-presets">{UNIT_PRESETS.filter(Boolean).map(u=><option key={u} value={u} />)}</datalist>
          <div onClick={e=>e.stopPropagation()} style={{background:"#eef0f4",border:"1px solid #d6d2ca",borderRadius:12,width:680,maxWidth:"96vw",maxHeight:"90vh",display:"flex",flexDirection:"column"}}>
            <div style={{display:"flex",alignItems:"center",padding:"14px 18px",borderBottom:"1px solid #d6d2ca"}}>
              <div style={{fontFamily:"'Oswald',sans-serif",fontSize:16,fontWeight:700,color:"#1b50a8"}}>⚙ 능력치 관리</div>
              <button onClick={()=>setAttrMgrOpen(false)} style={{marginLeft:"auto",background:"transparent",border:"none",color:"#5b6b82",fontSize:18,cursor:"pointer"}}>✕</button>
            </div>
            <div style={{padding:"14px 18px",overflowY:"auto"}}>
              <div style={{fontSize:11,color:"#5b6b82",marginBottom:12,lineHeight:1.6,background:"#ffffff",border:"1px solid #e6e2db",borderRadius:6,padding:"8px 11px"}}>
                이름을 바꾸거나 항목을 삭제해도 <b style={{color:"#2a4a7a"}}>기존 선수 데이터는 안전하게 유지</b>됩니다. 단위가 있는 항목은 "기준 최소~최대"와 방향으로 0~100 점수(OVR·색상)를 계산합니다. 단위를 비우면 0~100 점수형입니다.
              </div>
              {groups.map(g=>(
                <div key={g.id} style={{border:"1px solid #e6e2db",borderRadius:8,marginBottom:12,overflow:"hidden"}}>
                  <div style={{display:"flex",alignItems:"center",gap:8,background:"#ffffff",padding:"8px 10px",flexWrap:"wrap"}}>
                    <span style={{fontSize:9,color:"#6b7a90"}}>그룹</span>
                    <input value={g.name} onChange={e=>renameGroup(g.id,e.target.value)} style={{...INPUT,fontWeight:700,width:150}} />
                    <span style={{fontSize:10,color:"#6b7a90"}}>{(abilitiesByGroup[g.id]||[]).length}개</span>
                    <button onClick={()=>addAbility(g.id)} style={{marginLeft:"auto",background:"#e7f4ec",border:"1px solid #b7dfc6",color:"#1f9d55",borderRadius:5,padding:"4px 10px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>+ 능력치</button>
                    <button onClick={()=>{ if(window.confirm(`'${g.name}' 그룹을 삭제할까요?\n소속 능력치는 삭제되지 않고 첫 그룹으로 이동합니다.`)) deleteGroup(g.id); }} style={{background:"#fbeceb",border:"1px solid #f0b6b1",color:"#d8443a",borderRadius:5,padding:"4px 8px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,cursor:"pointer"}}>그룹 삭제</button>
                  </div>
                  <div style={{padding:"4px 10px 8px"}}>
                    {(abilitiesByGroup[g.id]||[]).map(ab=>{
                      const PW_LEVELS = [0, 0.5, 0.7, 0.9];
                      const PW_LABELS = {0:"—", 0.5:"보조", 0.7:"중요", 0.9:"핵심"};
                      const PW_COLORS = {0:"#6b7a90", 0.5:"#1b50a8", 0.7:"#c47a12", 0.9:"#15803d"};
                      return (
                      <div key={ab.key} style={{padding:"7px 0",borderBottom:"1px solid #e6e2db"}}>
                        <div style={{display:"flex",alignItems:"center",gap:5,flexWrap:"wrap",marginBottom:6}}>
                          <input value={ab.label} onChange={e=>updateAbility(ab.key,{label:e.target.value})} placeholder="이름" style={{...INPUT,width:104}} />
                          <input list="unit-presets" value={ab.unit} onChange={e=>updateAbility(ab.key,{unit:e.target.value})} placeholder="점수" title="단위 (비우면 0~100 점수)" style={{...INPUT,width:60}} />
                          <select value={ab.direction} onChange={e=>updateAbility(ab.key,{direction:e.target.value})} title="좋은 방향" style={{...INPUT,width:98}}>
                            <option value="high">↑ 높을수록</option>
                            <option value="low">↓ 낮을수록</option>
                          </select>
                          <span style={{fontSize:9,color:"#6b7a90"}}>기준</span>
                          <input type="number" value={ab.min} onChange={e=>updateAbility(ab.key,{min:e.target.value===""?0:Number(e.target.value)})} title="기준 최소" style={{...INPUT,width:52,padding:"5px 4px"}} />
                          <span style={{fontSize:10,color:"#6b7a90"}}>~</span>
                          <input type="number" value={ab.max} onChange={e=>updateAbility(ab.key,{max:e.target.value===""?100:Number(e.target.value)})} title="기준 최대" style={{...INPUT,width:52,padding:"5px 4px"}} />
                          <select value={ab.group} onChange={e=>updateAbility(ab.key,{group:e.target.value})} title="그룹" style={{...INPUT,width:84}}>
                            {groups.map(gg=><option key={gg.id} value={gg.id}>{gg.name}</option>)}
                          </select>
                          <button onClick={()=>{ if(window.confirm(`'${ab.label}' 능력치를 삭제할까요?\n선수에 입력된 값은 보존됩니다.`)) deleteAbility(ab.key); }} style={{marginLeft:"auto",background:"transparent",border:"1px solid #f0b6b1",color:"#d8443a",borderRadius:5,padding:"4px 8px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,cursor:"pointer"}}>삭제</button>
                        </div>
                        <div style={{display:"flex",alignItems:"center",gap:4,flexWrap:"wrap"}}>
                          <span style={{fontSize:9,color:"#6b7a90",marginRight:2}}>포지션</span>
                          {POSITIONS.map(pos=>{
                            const cur = ab.posWeights?.[pos] ?? 0;
                            const idx = PW_LEVELS.indexOf(cur) === -1 ? 0 : PW_LEVELS.indexOf(cur);
                            const next = PW_LEVELS[(idx+1)%PW_LEVELS.length];
                            const col = PW_COLORS[cur];
                            return (
                              <button key={pos} title={`${pos}: ${PW_LABELS[cur]} → 클릭하면 ${PW_LABELS[next]}`}
                                onClick={()=>{ const pw={...(ab.posWeights||{})}; if(next===0) delete pw[pos]; else pw[pos]=next; updateAbility(ab.key,{posWeights:pw}); }}
                                style={{padding:"2px 7px",borderRadius:4,fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer",
                                  border:`1px solid ${cur>0?col:"#e6e2db"}`,background:cur>0?col+"22":"transparent",color:col}}>
                                {pos}{cur>0&&<span style={{fontSize:9,marginLeft:2,opacity:0.8}}>{PW_LABELS[cur]}</span>}
                              </button>
                            );
                          })}
                          <button onClick={()=>updateAbility(ab.key,{posWeights:{}})} style={{padding:"2px 6px",borderRadius:4,fontSize:9,cursor:"pointer",border:"1px solid #e6e2db",background:"transparent",color:"#6b7a90"}} title="전체 해제">✕</button>
                        </div>
                      </div>
                      );
                    })}
                    {(abilitiesByGroup[g.id]||[]).length===0 && <div style={{fontSize:11,color:"#6b7a90",padding:"7px 0"}}>능력치 없음 — "+ 능력치"로 추가하세요.</div>}
                  </div>
                </div>
              ))}
              <button onClick={addGroup} style={{background:"#e9edf3",border:"1px solid #9ec0ee",color:"#2a4a7a",borderRadius:6,padding:"7px 14px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>+ 그룹 추가</button>

              {/* 레이더는 이제 그룹(기술/신체/정신…) 기준으로 자동 구성됩니다 */}
              <div style={{marginTop:18,paddingTop:12,borderTop:"1px solid #d6d2ca",fontSize:11,color:"#5b6b82",lineHeight:1.6}}>
                📊 레이더는 위 <b style={{color:"#2a4a7a"}}>그룹(기술/신체/정신…)</b> 기준으로 색깔별로 겹쳐 표시되고, 프로필에서 그룹을 누르면 그 그룹의 세부 축(능력치)이 보입니다. 그룹·능력치를 여기서 편집하면 레이더에도 그대로 반영됩니다.
              </div>
            </div>
            <div style={{padding:"12px 18px",borderTop:"1px solid #d6d2ca",display:"flex",justifyContent:"space-between",alignItems:"center",gap:8}}>
              <button onClick={()=>{ if(window.confirm("모든 그룹/능력치를 기본값으로 되돌릴까요?\n선수에 입력된 값 자체는 유지됩니다.")){ setSchema(DEFAULT_SCHEMA); setACat(DEFAULT_SCHEMA.groups[0].id); } }} style={{background:"transparent",border:"1px solid #d6d2ca",color:"#5b6b82",borderRadius:5,padding:"7px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,cursor:"pointer"}}>기본값 복원</button>
              <button onClick={()=>setAttrMgrOpen(false)} style={{background:"#16428a",border:"none",color:"#fff",borderRadius:5,padding:"8px 22px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,fontWeight:700,cursor:"pointer"}}>완료</button>
            </div>
          </div>
        </div>
      )}

      {/* 훈련 카탈로그 편집 모달 */}
      {trainCatalogOpen && (
        <div onClick={()=>setTrainCatalogOpen(false)} style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.75)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:1000,padding:16}}>
          <div onClick={e=>e.stopPropagation()} style={{background:"#eef0f4",border:"1px solid #d6d2ca",borderRadius:12,width:520,maxWidth:"96vw",maxHeight:"90vh",display:"flex",flexDirection:"column"}}>
            <div style={{display:"flex",alignItems:"center",padding:"14px 18px",borderBottom:"1px solid #d6d2ca"}}>
              <div style={{fontFamily:"'Oswald',sans-serif",fontSize:16,fontWeight:700,color:"#1b50a8"}}>🔧 훈련 카탈로그 편집</div>
              <button onClick={()=>setTrainCatalogOpen(false)} style={{marginLeft:"auto",background:"transparent",border:"none",color:"#5b6b82",fontSize:18,cursor:"pointer"}}>✕</button>
            </div>
            <div style={{padding:"14px 18px",overflowY:"auto"}}>
              <div style={{fontSize:11,color:"#5b6b82",marginBottom:12,lineHeight:1.6,background:"#ffffff",border:"1px solid #e6e2db",borderRadius:6,padding:"8px 11px"}}>
                그룹별 훈련 항목을 추가·수정·삭제할 수 있습니다. 각 약점 역량에 이 목록에서 2개씩 추천됩니다.
              </div>
              {groups.map((g,gi)=>{
                const gc = groupColorAt(gi);
                const items = trainCatalog[g.id] || [];
                return (
                  <div key={g.id} style={{border:`1px solid ${gc}44`,borderLeft:`3px solid ${gc}`,borderRadius:8,marginBottom:12,overflow:"hidden"}}>
                    <div style={{display:"flex",alignItems:"center",gap:8,background:"#ffffff",padding:"8px 12px"}}>
                      <span style={{fontWeight:700,color:gc,fontSize:13,fontFamily:"'Barlow Condensed',sans-serif"}}>{g.name}</span>
                      <span style={{fontSize:10,color:"#6b7a90"}}>{items.length}개</span>
                      <button
                        onClick={()=>setTrainCatalog(c=>({...c,[g.id]:[...(c[g.id]||[]),"새 훈련 항목"]}))}
                        style={{marginLeft:"auto",background:"#e7f4ec",border:"1px solid #b7dfc6",color:"#1f9d55",borderRadius:5,padding:"4px 10px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,fontWeight:700,cursor:"pointer"}}>
                        + 항목 추가
                      </button>
                    </div>
                    <div style={{padding:"6px 12px 10px"}}>
                      {items.map((item, idx)=>(
                        <div key={idx} style={{display:"flex",alignItems:"center",gap:6,marginBottom:5}}>
                          <input
                            value={item}
                            onChange={e=>{
                              const updated=[...items]; updated[idx]=e.target.value;
                              setTrainCatalog(c=>({...c,[g.id]:updated}));
                            }}
                            style={{...INPUT,flex:1}}
                          />
                          <button
                            onClick={()=>setTrainCatalog(c=>({...c,[g.id]:items.filter((_,i)=>i!==idx)}))}
                            style={{background:"transparent",border:"1px solid #f0b6b1",color:"#d8443a",borderRadius:5,padding:"4px 8px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:11,cursor:"pointer"}}>
                            삭제
                          </button>
                        </div>
                      ))}
                      {items.length===0 && <div style={{fontSize:11,color:"#6b7a90",padding:"4px 0"}}>항목 없음 — "+ 항목 추가"로 추가하세요.</div>}
                    </div>
                  </div>
                );
              })}
            </div>
            <div style={{padding:"12px 18px",borderTop:"1px solid #d6d2ca",display:"flex",justifyContent:"space-between",alignItems:"center",gap:8}}>
              <button
                onClick={()=>{ if(window.confirm("훈련 카탈로그를 기본값으로 되돌릴까요?")) setTrainCatalog(DEFAULT_TRAINING_CATALOG); }}
                style={{background:"transparent",border:"1px solid #d6d2ca",color:"#5b6b82",borderRadius:5,padding:"7px 12px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,cursor:"pointer"}}>
                기본값 복원
              </button>
              <button onClick={()=>setTrainCatalogOpen(false)} style={{background:"#16428a",border:"none",color:"#fff",borderRadius:5,padding:"8px 22px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,fontWeight:700,cursor:"pointer"}}>완료</button>
            </div>
          </div>
        </div>
      )}

      {/* 추천 포메이션 모달 */}
      {recFormOpen && (()=>{
        // 그리디 배정 알고리즘: 포지션별 최적 선수를 순서대로 배정 (한 선수는 한 자리)
        function calcFormScore(formKey, candPlayers){
          const slots = FORMATIONS[formKey] || [];
          const usedIds = new Set();
          const assignedLineup = [];
          let total = 0;
          for(const slot of slots){
            const pos = slot.p;
            let best = null, bestScore = -1;
            for(const p of candPlayers){
              if(usedIds.has(p.id)) continue;
              const fits = calcPositionFits(p.attrs||{}, abilities);
              const sc = fits[pos] ?? 0;
              if(sc > bestScore){ bestScore = sc; best = p; }
            }
            if(best){ usedIds.add(best.id); assignedLineup.push(best.id); total += bestScore; }
            else { assignedLineup.push(null); }
          }
          const score = slots.length > 0 ? Math.round(total / slots.length) : 0;
          return { score, lineup: assignedLineup };
        }
        const candPlayers = formFilter==="all" ? players : players.filter(p=>p.tid===formFilter||(formFilter==="none"&&!p.tid));
        const ranked = Object.keys(FORMATIONS)
          .map(fk => { const r=calcFormScore(fk, candPlayers); return {fk, score:r.score, lineup:r.lineup}; })
          .sort((a,b)=>b.score-a.score)
          .slice(0,3);
        const MEDAL = ["🥇","🥈","🥉"];
        return (
          <div onClick={()=>setRecFormOpen(false)} style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.78)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:1200,padding:16}}>
            <div onClick={e=>e.stopPropagation()} style={{background:"#eef0f4",border:"1px solid #d6d2ca",borderRadius:14,width:520,maxWidth:"96vw",maxHeight:"90vh",display:"flex",flexDirection:"column"}}>
              <div style={{display:"flex",alignItems:"center",padding:"14px 18px",borderBottom:"1px solid #d6d2ca"}}>
                <div style={{fontFamily:"'Oswald',sans-serif",fontSize:16,fontWeight:700,color:"#1b50a8"}}>🎯 추천 포메이션</div>
                <div style={{marginLeft:10,fontSize:11,color:"#6b7a90"}}>현재 선수 {candPlayers.length}명 기준</div>
                <button onClick={()=>setRecFormOpen(false)} style={{marginLeft:"auto",background:"transparent",border:"none",color:"#5b6b82",fontSize:18,cursor:"pointer"}}>✕</button>
              </div>
              <div style={{padding:"14px 18px",overflowY:"auto"}}>
                {candPlayers.length===0 && (
                  <div style={{color:"#6b7a90",fontSize:12,textAlign:"center",padding:24}}>선수가 없습니다. 오른쪽에서 팀 필터를 확인하세요.</div>
                )}
                {ranked.map(({fk, score, lineup:newLineup}, ri)=>{
                  const notes = FORMATION_NOTES[fk];
                  const slots = FORMATIONS[fk]||[];
                  const filled = newLineup.filter(Boolean).length;
                  const missing = slots.length - filled;
                  const scoreColor = score>=70?"#1f9d55":score>=50?"#c47a12":"#d8443a";
                  return (
                    <div key={fk} style={{border:"1px solid #d6d2ca",borderRadius:10,marginBottom:12,overflow:"hidden"}}>
                      <div style={{background:"#eef0f4",padding:"10px 14px",display:"flex",alignItems:"center",gap:10}}>
                        <span style={{fontSize:20}}>{MEDAL[ri]}</span>
                        <div style={{flex:1}}>
                          <div style={{fontFamily:"'Barlow Condensed',sans-serif",fontWeight:700,fontSize:15,color:"#14223b"}}>{fk}</div>
                          {missing>0 && <div style={{fontSize:10,color:"#c47a12"}}>선수 {missing}명 부족</div>}
                        </div>
                        <div style={{textAlign:"right"}}>
                          <div style={{fontFamily:"'Oswald',sans-serif",fontSize:22,fontWeight:700,color:scoreColor,lineHeight:1}}>{score}</div>
                          <div style={{fontSize:9,color:"#6b7a90"}}>스쿼드 적합도</div>
                        </div>
                      </div>
                      {notes && (
                        <div style={{padding:"9px 14px",background:"#ffffff",display:"flex",flexDirection:"column",gap:4}}>
                          <div style={{display:"flex",gap:8}}>
                            <span style={{fontSize:10,fontWeight:700,color:"#1f9d55",width:28,flexShrink:0}}>강점</span>
                            <span style={{fontSize:11,color:"#5b6b82"}}>{notes.강점}</span>
                          </div>
                          <div style={{display:"flex",gap:8}}>
                            <span style={{fontSize:10,fontWeight:700,color:"#d8443a",width:28,flexShrink:0}}>약점</span>
                            <span style={{fontSize:11,color:"#5b6b82"}}>{notes.약점}</span>
                          </div>
                          <div style={{display:"flex",gap:8}}>
                            <span style={{fontSize:10,fontWeight:700,color:"#c47a12",width:28,flexShrink:0}}>추천</span>
                            <span style={{fontSize:11,color:"#6b7a90"}}>{notes.추천}</span>
                          </div>
                        </div>
                      )}
                      <div style={{padding:"8px 14px",background:"#eef0f4",borderTop:"1px solid #e6e2db",display:"flex",alignItems:"center",gap:8,flexWrap:"wrap"}}>
                        <div style={{flex:1,fontSize:11,color:"#6b7a90"}}>
                          {newLineup.map((pid,si)=>{
                            const p=players.find(x=>x.id===pid); const pos=slots[si]?.p||"";
                            return <span key={si} style={{marginRight:6,color:pid?"#2a4a7a":"#6b7a90"}}>{pos}{pid?` ${p?.name?.split(" ").pop()||""}`:"(-)"}</span>;
                          })}
                        </div>
                        <button
                          onClick={()=>{
                            setFormation(fk);
                            setLineup(newLineup.length===slots.length ? [...newLineup] : [...newLineup, ...Array(Math.max(0,slots.length-newLineup.length)).fill(null)]);
                            setSlotPositions({}); setSlotPosOverrides({}); setSelSlot(null);
                            setRecFormOpen(false);
                          }}
                          style={{background:"#16428a",border:"none",color:"#fff",borderRadius:6,padding:"7px 14px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer",flexShrink:0}}>
                          이 포메이션 적용
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>
        );
      })()}

      {/* MOTIONTAB IMPORT MODAL */}
      {motionTabOpen && display && (()=>{

        function parseMtFile(file){
          const reader = new FileReader();
          reader.onload = e => {
            try {
              const wb = XLSX.read(new Uint8Array(e.target.result), {type:"array"});
              const ws = wb.Sheets[wb.SheetNames[0]];
              const data = XLSX.utils.sheet_to_json(ws, {header:1});
              if(!data || data.length < 2){ setMtRows([]); return; }
              const header = data[0].map(h => String(h||"").trim());
              const rows = data.slice(1).map(r => {
                const obj = {};
                header.forEach((h,i) => { obj[h] = r[i] ?? ""; });
                return obj;
              }).filter(r => r["게임시컨텐츠"]);
              setMtRows(rows);
              // 파일의 열 이름을 메시지로 표시 (매칭 디버그)
              setMtMsg(`📋 열: ${header.filter(h=>h).join(" · ")}`);

            } catch(err) {
              setMtMsg("파일 파싱 오류: " + err.message);
            }
          };
          reader.readAsArrayBuffer(file);
        }

        function aggregate(trainLabel, colKey, dir){
          if(!mtRows) return { raw: null, vals: [] };
          const vals = mtRows
            .filter(r => String(r["게임시컨텐츠"]||"").includes(trainLabel))
            .map(r => Number(r[colKey]))
            .filter(v => !isNaN(v) && v > 0);
          if(!vals.length) return { raw: null, vals: [] };
          let raw;
          if(mtAgg === "best") raw = dir === "low" ? Math.min(...vals) : Math.max(...vals);
          else if(mtAgg === "last") raw = vals[vals.length-1];
          else raw = Math.round(vals.reduce((a,b)=>a+b,0)/vals.length * 100)/100;
          return { raw, vals };
        }

        const trainData = mtTypes.map(mt => {
          const { raw, vals } = aggregate(mt.label, mt.col, mt.dir);
          const score = raw != null ? mtScore(mt, raw) : null;
          return { ...mt, raw, score, vals };
        });

        const hasAny = mtRows && mtRows.length > 0;
        const canApply = hasAny && trainData.some(t => t.score != null && mtMap[t.label]);

        // 능력치 적용 시: 단위가 있는 능력치 → 원값(raw), 단위 없는(0-100 스케일) → 환산 점수
        function resolveApply(abilKey, t){
          // 📡 MotionTab 이름 옵션 → 라벨로 스키마 능력치 찾기
          let ab = abilities.find(a => a.key === abilKey) || abilities.find(a => a.label === abilKey);
          const finalKey = ab ? ab.key : abilKey;
          const val = (ab?.unit && t.raw != null) ? t.raw : t.score;
          return { finalKey, ab, val };
        }

        function applyOne(t){
          if(t.score == null || !mtMap[t.label]) return;
          const { finalKey, ab, val } = resolveApply(mtMap[t.label], t);
          setPlayers(prev => prev.map(p => p.id === display.id
            ? {...p, attrs: {...(p.attrs||{}), [finalKey]: val}}
            : p));
          const valStr = ab?.unit ? `${val}${ab.unit}` : `${val}점`;
          setMtMsg(`✅ ${t.label} → ${ab?.label || finalKey} (${valStr}) 반영`);
        }

        function applyToPlayer(){
          const newAttrs = { ...(display.attrs || {}) };
          trainData.forEach(t => {
            if(t.score != null && mtMap[t.label]){
              const { finalKey, val } = resolveApply(mtMap[t.label], t);
              newAttrs[finalKey] = val;
            }
          });
          const snap = { date: TODAY, label: "📡 모션탭 측정", attrs: { ...newAttrs } };
          setPlayers(prev => prev.map(p => p.id === display.id
            ? { ...p, attrs: newAttrs, history: [...(p.history||[]), snap] }
            : p));
          setMtMsg(`✅ ${display.name} 측정 기록 저장됨 (성장 추적에 반영)`);
        }

        function addMtType(){
          const label = mtNewLabel.trim();
          if(!label){ return; }
          const minV = Number(mtNewMin), maxV = Number(mtNewMax);
          if(isNaN(minV)||isNaN(maxV)||minV===maxV){ setMtMsg("100점/0점 기준값을 올바르게 입력하세요."); return; }
          const unit = mtNewCol === "운동 터치수" ? "회" : "초"; // 반응시간, 운동시간 모두 초
          const newItem = { label, col:mtNewCol, unit, dir:mtNewDir, minVal: mtNewDir==="low"?maxV:minV, maxVal: mtNewDir==="low"?minV:maxV };
          setMtTypes(prev => [...prev, newItem]);
          setMtMap(m => ({...m, [label]: ""}));
          setMtNewLabel(""); setMtNewMin(""); setMtNewMax(""); setMtMsg("");
        }

        const abilityOptions = [
          ...abilities.map(ab => ({ key: ab.key, label: ab.label })),
          // 모션탭 훈련 이름 자체를 능력치 키로 사용 (커스텀 능력치 항목)
          ...mtTypes
            .filter(mt => !abilities.some(ab => ab.key === mt.label || ab.label === mt.label))
            .map(mt => ({ key: mt.label, label: `📡 ${mt.label}` })),
        ];
        const ovl = { position:"fixed", inset:0, background:"rgba(5,13,28,0.88)", zIndex:2100, display:"flex", alignItems:"center", justifyContent:"center" };
        const box = { background:"#0c1f38", border:"1px solid #1d4a86", borderRadius:10, padding:24, maxWidth:600, width:"95vw", maxHeight:"92vh", overflowY:"auto", fontFamily:"'Barlow Condensed',sans-serif", color:"#e6f1ff" };
        const inp = { background:"#071526", border:"1px solid #1d4a86", color:"#e6f1ff", borderRadius:4, padding:"4px 8px", fontSize:12, outline:"none" };

        return (
          <div style={ovl} onClick={()=>setMotionTabOpen(false)}>
            <div style={box} onClick={e=>e.stopPropagation()}>
              <div style={{display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:16}}>
                <span style={{fontSize:18, fontWeight:700, color:"#6fe0a8"}}>📡 모션탭 불러오기</span>
                <button onClick={()=>setMotionTabOpen(false)} style={{background:"transparent",border:"none",color:"#5b8ab0",fontSize:20,cursor:"pointer"}}>✕</button>
              </div>
              <div style={{fontSize:12, color:"#7ea8cc", marginBottom:16}}>
                모션탭 앱에서 내보낸 엑셀(.xlsx)/.numbers 파일을 선택하면 훈련 종류별 측정값을 자동으로 능력치에 반영합니다.
              </div>

              {/* 파일 선택 */}
              <label style={{display:"block", border:"2px dashed #1d4a86", borderRadius:8, padding:"12px", textAlign:"center", cursor:"pointer", marginBottom:16, background:"rgba(29,74,134,0.1)"}}>
                <input type="file" accept=".xlsx,.numbers,.csv" style={{display:"none"}} onChange={e=>{
                  const f = e.target.files[0]; if(!f) return;
                  setMtFile(f); setMtRows(null); setMtMsg(""); parseMtFile(f);
                }}/>
                {mtFile ? <span style={{color:"#6fe0a8", fontWeight:700}}>{mtFile.name}</span> : <span style={{color:"#5b8ab0"}}>📂 파일을 클릭하여 선택</span>}
              </label>

              {/* ── 훈련 항목 관리 ── */}
              <div style={{border:"1px solid #1d4a86", borderRadius:8, marginBottom:16, overflow:"hidden"}}>
                <div style={{display:"flex", justifyContent:"space-between", alignItems:"center", padding:"8px 12px", background:"rgba(29,74,134,0.2)", cursor:"pointer"}}
                  onClick={()=>setMtEditOpen(o=>!o)}>
                  <span style={{fontSize:13, fontWeight:700, color:"#a0d8ff"}}>⚙ 훈련 항목 관리</span>
                  <span style={{color:"#5b8ab0", fontSize:12}}>{mtEditOpen ? "▲ 접기" : "▼ 펼치기"}</span>
                </div>
                {mtEditOpen && (
                  <div style={{padding:"10px 12px"}}>
                    {/* 기존 항목 목록 */}
                    {mtTypes.map((mt, i) => (
                      <div key={mt.label+i} style={{display:"flex", alignItems:"center", gap:8, marginBottom:6, fontSize:12}}>
                        <span style={{flex:1, color:"#e6f1ff"}}>{mt.label}</span>
                        <span style={{color:"#5b8ab0", fontSize:11}}>{mt.col === "운동 터치수" ? "터치수" : "반응시간"} · {mt.dir==="low"?"낮을수록↓":"높을수록↑"} · {mt.dir==="low"?mt.maxVal:mt.minVal}→{mt.dir==="low"?mt.minVal:mt.maxVal}{mt.unit}</span>
                        <button onClick={()=>{
                          setMtTypes(prev => prev.filter((_,j)=>j!==i));
                          setMtMap(m => { const n={...m}; delete n[mt.label]; return n; });
                        }} style={{background:"rgba(180,40,40,0.2)", border:"1px solid #8a2a2a", color:"#f07070", borderRadius:4, padding:"2px 8px", fontSize:11, cursor:"pointer"}}>✕</button>
                      </div>
                    ))}
                    {/* 새 항목 추가 폼 */}
                    <div style={{borderTop:"1px solid #1d4a86", marginTop:8, paddingTop:10}}>
                      <div style={{fontSize:12, color:"#5b8ab0", marginBottom:6}}>새 훈련 항목 추가</div>
                      <div style={{display:"grid", gridTemplateColumns:"1fr 1fr", gap:6, marginBottom:6}}>
                        <input placeholder="훈련 이름 (모션탭 이름과 동일하게)" value={mtNewLabel} onChange={e=>setMtNewLabel(e.target.value)}
                          style={{...inp, gridColumn:"1/-1"}}/>
                        <select value={mtNewCol} onChange={e=>setMtNewCol(e.target.value)} style={inp}>
                          <option value="반응시간(평균)">반응시간(평균) — 초</option>
                          <option value="운동 터치수">운동 터치수 — 회</option>
                          <option value="운동시간(초)">운동시간(초) — 초</option>
                        </select>
                        <select value={mtNewDir} onChange={e=>setMtNewDir(e.target.value)} style={inp}>
                          <option value="low">낮을수록 좋음 ↓</option>
                          <option value="high">높을수록 좋음 ↑</option>
                        </select>
                        <input type="number" placeholder={mtNewDir==="low"?"100점 기준 (최고 기록)":"100점 기준 (최고 기록)"} value={mtNewMin} onChange={e=>setMtNewMin(e.target.value)} style={inp}/>
                        <input type="number" placeholder="0점 기준 (최저 기록)" value={mtNewMax} onChange={e=>setMtNewMax(e.target.value)} style={inp}/>
                      </div>
                      <button onClick={addMtType} style={{background:"linear-gradient(135deg,#1a4a7a,#0d2d50)", border:"1px solid #2a66c9", color:"#a0d8ff", borderRadius:4, padding:"5px 12px", fontSize:12, fontWeight:700, cursor:"pointer"}}>+ 추가</button>
                      <button onClick={()=>{ if(window.confirm("기본값으로 되돌릴까요?")){ setMtTypes(DEFAULT_MT_TYPES); setMtMap({...DEFAULT_MT_MAP}); }}}
                        style={{marginLeft:8, background:"transparent", border:"1px solid #3a5a7a", color:"#5b8ab0", borderRadius:4, padding:"5px 12px", fontSize:12, cursor:"pointer"}}>기본값 복원</button>
                    </div>
                  </div>
                )}
              </div>

              {hasAny && <>
                {/* 집계 방식 */}
                <div style={{display:"flex", gap:12, marginBottom:12, alignItems:"center"}}>
                  <span style={{fontSize:12, color:"#7ea8cc"}}>집계 방식:</span>
                  {[["best","최고값"],["last","최근값"],["avg","평균 (재평균 주의)"]].map(([v,l]) => (
                    <label key={v} style={{fontSize:12, color: mtAgg===v ? "#6fe0a8" : "#7ea8cc", cursor:"pointer", display:"flex", gap:4, alignItems:"center"}}>
                      <input type="radio" name="mtAgg" value={v} checked={mtAgg===v} onChange={()=>setMtAgg(v)} style={{accentColor:"#6fe0a8"}}/> {l}
                    </label>
                  ))}
                </div>

                {/* 훈련별 카드 */}
                <div style={{display:"flex", flexDirection:"column", gap:8, marginBottom:12}}>
                  {trainData.map(t => {
                    const canOne = t.score != null && !!mtMap[t.label];
                    const scoreColor = t.score>=70?"#6fe0a8":t.score>=40?"#f0c850":"#e06060";
                    const inGroup = groups.find(g => (trainCatalog[g.id]||[]).includes(t.label));
                    // 이 훈련의 메타 정보 (단위, 방향, 범위)
                    const mtType = mtTypes.find(mt => mt.label === t.label);
                    return (
                      <div key={t.label} style={{background:"rgba(7,21,38,0.6)", border:"1px solid #1d4a86", borderRadius:8, padding:"10px 12px"}}>
                        {/* 훈련명 + 측정값 + 점수 */}
                        <div style={{display:"flex", alignItems:"center", justifyContent:"space-between", marginBottom:8}}>
                          <span style={{fontSize:13, fontWeight:700, color: t.raw!=null?"#e6f1ff":"#3a5a7a"}}>{t.label}</span>
                          <div style={{display:"flex", alignItems:"center", gap:10}}>
                            {t.raw != null
                              ? <span style={{fontSize:12, color:"#a0d8ff"}}>{t.raw}{t.unit}</span>
                              : <span style={{fontSize:12, color:"#3a5a7a"}}>데이터 없음</span>}
                            {t.score != null &&
                              <span style={{fontSize:16, fontWeight:900, color:scoreColor, minWidth:28, textAlign:"right"}}>{t.score}</span>}
                          </div>
                        </div>
                        {/* 읽힌 값 목록 (차이 확인용) */}
                        {t.vals && t.vals.length > 0 && (
                          <div style={{fontSize:10, color:"#4a7a9a", marginBottom:6, lineHeight:"1.6"}}>
                            읽힌 {t.vals.length}개: {t.vals.join(", ")}{t.unit} → {mtAgg==="best"?"최고":"최근값"||"평균"}: <strong style={{color:"#a0d8ff"}}>{t.raw}{t.unit}</strong>
                          </div>
                        )}

                        {/* ① 그룹에 추가 (카탈로그 + 능력치 항목 자동 등록 + 측정값 반영) */}
                        <div style={{display:"flex", gap:6, alignItems:"center", marginBottom:6}}>
                          <span style={{fontSize:11, color:"#5b8ab0", flexShrink:0}}>그룹에 추가:</span>
                          {inGroup ? (
                            <>
                              <span style={{fontSize:11, color:"#6fe0a8", flex:1}}>{inGroup.name} 그룹에 등록됨</span>
                              <button onClick={()=>{
                                setTrainCatalog(prev => ({...prev, [inGroup.id]: (prev[inGroup.id]||[]).filter(n=>n!==t.label)}));
                                setMtMsg(`🗑 "${t.label}" 그룹에서 삭제됨`);
                              }} style={{flexShrink:0, background:"rgba(140,30,30,0.3)", border:"1px solid #8a2a2a", color:"#f07070", borderRadius:4, padding:"3px 10px", fontSize:11, cursor:"pointer"}}>삭제</button>
                            </>
                          ) : (
                            <>
                              <select id={`cat-sel-${t.label}`} defaultValue={groups[0]?.id||""}
                                style={{flex:1, background:"#071526", border:"1px solid #1d4a86", color:"#e6f1ff", borderRadius:4, padding:"3px 6px", fontSize:11}}>
                                {groups.map(g => <option key={g.id} value={g.id}>{g.name}</option>)}
                              </select>
                              <button onClick={()=>{
                                const selEl = document.getElementById(`cat-sel-${t.label}`);
                                const gid = selEl?.value || groups[0]?.id;
                                if(!gid) return;

                                // ① 훈련 카탈로그에 추가
                                setTrainCatalog(prev => ({...prev, [gid]: [...new Set([...(prev[gid]||[]), t.label])]}));

                                // ② 스키마에 능력치 항목이 없으면 자동 생성
                                const existingAb = schema.abilities.find(a => a.label === t.label);
                                let abilKey = existingAb?.key;
                                if(!existingAb && mtType) {
                                  abilKey = "a_" + Date.now() + "_" + Math.floor(Math.random()*1000);
                                  const capturedKey = abilKey;
                                  updateSchema(s => {
                                    s.abilities.push({
                                      key: capturedKey,
                                      label: t.label,
                                      group: gid,
                                      unit: mtType.unit,
                                      direction: mtType.dir,
                                      min: mtType.minVal,
                                      max: mtType.maxVal,
                                    });
                                    return s;
                                  });
                                }

                                // ③ 측정값이 있으면 선수에게 반영 + 성장 스냅샷 추가
                                if(abilKey && t.raw != null) {
                                  setPlayers(prev => prev.map(p => {
                                    if(p.id !== display.id) return p;
                                    const newAttrs = {...(p.attrs||{}), [abilKey]: t.raw};
                                    const snap = { date: TODAY, label: `📡 ${t.label}`, attrs: {...newAttrs} };
                                    return { ...p, attrs: newAttrs, history: [...(p.history||[]), snap] };
                                  }));
                                }

                                const gName = groups.find(g=>g.id===gid)?.name||gid;
                                setMtMsg(`✅ "${t.label}" → ${gName} 등록, 측정값 기록 저장`);
                              }} style={{flexShrink:0, background:"rgba(20,60,100,0.5)", border:"1px solid #2a66c9", color:"#a0d8ff", borderRadius:4, padding:"3px 10px", fontSize:11, fontWeight:700, cursor:"pointer"}}>+ 추가</button>
                            </>
                          )}
                        </div>

                        {/* ② 능력치 점수 반영 */}
                        <div style={{display:"flex", gap:8, alignItems:"center"}}>
                          <select value={mtMap[t.label]||""} onChange={e=>setMtMap(m=>({...m,[t.label]:e.target.value}))}
                            style={{flex:1, background:"#071526", border:"1px solid #1d4a86", color:"#e6f1ff", borderRadius:4, padding:"5px 8px", fontSize:12}}>
                            <option value="">— 능력치 적용 안함 —</option>
                            {abilityOptions.map(ab => <option key={ab.key} value={ab.key}>{ab.label}</option>)}
                          </select>
                          <button disabled={!canOne} onClick={()=>applyOne(t)}
                            style={{flexShrink:0, background: canOne?"linear-gradient(135deg,#1a5c3c,#0d3a24)":"#071526", border:`1px solid ${canOne?"#2a8a56":"#1d3a2e"}`, color: canOne?"#6fe0a8":"#2a4a3a", borderRadius:6, padding:"5px 16px", fontSize:13, fontWeight:700, cursor: canOne?"pointer":"default"}}>
                            적용
                          </button>
                        </div>
                      </div>
                    );
                  })}
                </div>

                <button disabled={!canApply} onClick={applyToPlayer}
                  style={{width:"100%", background: canApply?"linear-gradient(135deg,#1a5c3c,#0d3a24)":"#0d2a1e", border:`1px solid ${canApply?"#2a8a56":"#1a4a2e"}`, color: canApply?"#6fe0a8":"#3a6a4a", borderRadius:6, padding:"10px", fontSize:14, fontWeight:700, cursor: canApply?"pointer":"default"}}>
                  전체 반영
                </button>
              </>}

              {mtMsg && <div style={{marginTop:12, padding:"8px 12px", borderRadius:6, background: mtMsg.startsWith("✅")?"rgba(31,80,46,0.4)":"rgba(80,20,20,0.4)", border:`1px solid ${mtMsg.startsWith("✅")?"#2a8a56":"#8a2a2a"}`, color: mtMsg.startsWith("✅")?"#6fe0a8":"#f07070", fontSize:13}}>{mtMsg}</div>}
            </div>
          </div>
        );
      })()}

      {/* PLAYER REPORT MODAL */}
      {playerReportOpen && display && (()=>{
        const rp = display;
        const rpTeam = rp.tid ? teamMap[rp.tid] : null;
        const rpOvr = ovr(rp.attrs);
        const rpColor = getColor(rpOvr);
        const fits = calcPositionFits(rp.attrs||{}, abilities);
        const topFits = Object.entries(fits).sort((a,b)=>b[1]-a[1]).slice(0,3);
        const history = rp.history || [];
        const latestSnap = history[history.length-1];
        const prevSnapR = history.length>=2 ? history[history.length-2] : null;
        const ovrDiff = latestSnap && prevSnapR ? ovr(latestSnap.attrs) - ovr(prevSnapR.attrs) : null;
        // 훈련 추천 — 약점 TOP3
        const scoredAbs = abilities
          .map(ab=>({ab, score: abScore(ab, rp.attrs?.[ab.key])}))
          .filter(x=>x.score!==null)
          .sort((a,b)=>a.score-b.score);
        const weakTop3 = scoredAbs.slice(0, Math.max(3, scoredAbs.filter(x=>x.score<60).length)).slice(0,3);

        const reportRef = {current:null};
        async function handleShare(){
          const el = document.getElementById("ezra-player-report-capture");
          if(!el) return;
          try{
            const html2canvas = (await import("https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.esm.js")).default;
            const canvas = await html2canvas(el, {backgroundColor:"#ffffff", scale:2, useCORS:true, logging:false});
            canvas.toBlob(async blob=>{
              const file = new File([blob], `${rp.name}_리포트.png`, {type:"image/png"});
              if(navigator.share && navigator.canShare && navigator.canShare({files:[file]})){
                try{ await navigator.share({files:[file], title:`${rp.name} 선수 리포트`}); return; } catch(e){}
              }
              const url = URL.createObjectURL(blob);
              const a = document.createElement("a"); a.href=url; a.download=`${rp.name}_리포트.png`;
              document.body.appendChild(a); a.click(); document.body.removeChild(a);
              setTimeout(()=>URL.revokeObjectURL(url),2000);
            },"image/png");
          }catch(e){ alert("캡처 실패: "+e.message); }
        }

        const BG="#ffffff", BG2="#ffffff", BORDER="#cfd6e2";
        const TXT="#14223b", TXT2="#5b6b82", TXT3="#6b7a90";
        const card={background:BG2,border:`1px solid ${BORDER}`,borderRadius:8,padding:"12px 14px",marginBottom:10};
        return (
          <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.82)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:1500,padding:16}}>
            <div style={{background:"#eef0f4",border:"1px solid #d6d2ca",borderRadius:12,width:"min(560px,100%)",maxHeight:"90vh",overflowY:"auto",display:"flex",flexDirection:"column"}}>
              {/* 모달 헤더 */}
              <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",padding:"14px 18px",borderBottom:"1px solid #e6e2db",flexShrink:0}}>
                <span style={{fontSize:14,fontWeight:700,color:TXT,fontFamily:"'Barlow Condensed',sans-serif",letterSpacing:1}}>📋 선수 리포트</span>
                <div style={{display:"flex",gap:8}}>
                  <button onClick={handleShare} style={{background:"linear-gradient(135deg,#16428a,#16428a)",border:"none",color:"#fff",borderRadius:6,padding:"6px 14px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,fontWeight:700,cursor:"pointer"}}>
                    {(typeof navigator!=="undefined"&&navigator.share)?"📤 공유":"⬇ 저장"}
                  </button>
                  <button onClick={()=>setPlayerReportOpen(false)} style={{background:"transparent",border:"1px solid #d6d2ca",color:TXT3,borderRadius:6,padding:"6px 10px",fontSize:13,cursor:"pointer"}}>✕</button>
                </div>
              </div>

              {/* 캡처 영역 */}
              <div id="ezra-player-report-capture" style={{padding:"18px 18px 14px",background:BG}}>
                {/* 헤더: 이름 + 기본 정보 */}
                <div style={{display:"flex",alignItems:"center",gap:14,marginBottom:14}}>
                  {rp.photo
                    ? <img src={rp.photo} alt={rp.name} style={{width:70,height:84,objectFit:"cover",borderRadius:8,border:`2px solid ${rpTeam?.color||BORDER}`,flexShrink:0}}/>
                    : <div style={{width:70,height:84,borderRadius:8,background:"#ffffff",border:`2px solid ${BORDER}`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:28,flexShrink:0}}>👤</div>
                  }
                  <div style={{flex:1}}>
                    <div style={{fontSize:22,fontWeight:900,fontFamily:"'Oswald',sans-serif",color:TXT,letterSpacing:1,marginBottom:4}}>{rp.name}</div>
                    <div style={{display:"flex",gap:6,flexWrap:"wrap"}}>
                      {rp.number&&<span style={{background:"#ffffff",border:`1px solid ${BORDER}`,borderRadius:4,padding:"2px 7px",fontSize:11,color:"#1b50a8",fontFamily:"'Barlow Condensed',sans-serif",fontWeight:700}}>#{rp.number}</span>}
                      <span style={{background:"#ffffff",border:`1px solid ${BORDER}`,borderRadius:4,padding:"2px 7px",fontSize:11,color:"#1b50a8",fontFamily:"'Barlow Condensed',sans-serif",fontWeight:700}}>{rp.pos}</span>
                      {rp.age&&<span style={{background:"#ffffff",border:`1px solid ${BORDER}`,borderRadius:4,padding:"2px 7px",fontSize:11,color:TXT3,fontFamily:"'Barlow Condensed',sans-serif"}}>만 {rp.age}세</span>}
                      {rp.club&&<span style={{background:"#ffffff",border:`1px solid ${BORDER}`,borderRadius:4,padding:"2px 7px",fontSize:11,color:TXT3,fontFamily:"'Barlow Condensed',sans-serif"}}>{rp.club}</span>}
                      {rpTeam&&<span style={{background:rpTeam.color+"22",border:`1px solid ${rpTeam.color}55`,borderRadius:4,padding:"2px 8px",fontSize:11,color:rpTeam.color,fontWeight:700}}>{rpTeam.badge} {rpTeam.name}</span>}
                    </div>
                  </div>
                  <div style={{textAlign:"center",flexShrink:0}}>
                    <div style={{fontSize:40,fontWeight:900,fontFamily:"'Oswald',sans-serif",color:rpColor,lineHeight:1}}>{rpOvr}</div>
                    <div style={{fontSize:10,color:TXT3,fontWeight:700,letterSpacing:1}}>OVR</div>
                  </div>
                </div>

                {/* 레이더 + 카테고리 점수 */}
                <div style={{display:"flex",gap:12,marginBottom:10,alignItems:"flex-start"}}>
                  <div style={{...card,flex:"0 0 auto",padding:10,marginBottom:0}}>
                    <GroupRadar attrs={rp.attrs} groups={groups} abilities={abilities} drillGroup={null} onDrill={null}/>
                  </div>
                  <div style={{flex:1,display:"flex",flexDirection:"column",gap:7}}>
                    {groups.map((g,gi)=>{
                      const sc=groupScore(g.id,rp.attrs,abilities);
                      const col=groupColorAt(gi);
                      return (
                        <div key={g.id}>
                          <div style={{display:"flex",justifyContent:"space-between",marginBottom:4}}>
                            <span style={{fontSize:12,fontWeight:700,color:col,fontFamily:"'Barlow Condensed',sans-serif"}}>{g.name}</span>
                            <span style={{fontSize:12,fontWeight:700,color:col}}>{sc}점</span>
                          </div>
                          <div style={{height:8,background:"#eef0f4",borderRadius:4,overflow:"hidden"}}>
                            <div style={{width:`${sc}%`,height:"100%",background:col,borderRadius:4}}/>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>

                {/* 포지션 적합도 TOP 3 */}
                <div style={card}>
                  <div style={{fontSize:10,color:"#1b50a8",fontWeight:700,letterSpacing:2,marginBottom:9}}>포지션 적합도 TOP 3</div>
                  <div style={{display:"flex",gap:10}}>
                    {topFits.map(([pos,sc],i)=>(
                      <div key={pos} style={{flex:1,textAlign:"center",background:"#eef0f4",borderRadius:7,padding:"10px 6px"}}>
                        <div style={{fontSize:11,color:TXT3,marginBottom:4}}>{"🥇🥈🥉"[i]}</div>
                        <div style={{fontSize:16,fontWeight:900,fontFamily:"'Barlow Condensed',sans-serif",color:"#1b50a8"}}>{pos}</div>
                        <div style={{fontSize:12,fontWeight:700,color:getColor(sc)}}>{sc}점</div>
                      </div>
                    ))}
                    {topFits.length===0&&<div style={{color:TXT3,fontSize:12}}>데이터 없음</div>}
                  </div>
                </div>

                {/* 성장 이력 요약 */}
                {history.length>0&&(
                  <div style={card}>
                    <div style={{fontSize:10,color:"#1b50a8",fontWeight:700,letterSpacing:2,marginBottom:9}}>성장 이력</div>
                    <div style={{display:"flex",gap:12,alignItems:"center",flexWrap:"wrap"}}>
                      {latestSnap&&(
                        <div style={{display:"flex",alignItems:"center",gap:8}}>
                          <span style={{fontSize:11,color:TXT3}}>최근</span>
                          <span style={{fontSize:22,fontWeight:900,fontFamily:"'Oswald',sans-serif",color:getColor(ovr(latestSnap.attrs))}}>{ovr(latestSnap.attrs)}</span>
                          <div>
                            <div style={{fontSize:11,fontWeight:700,color:TXT2}}>{latestSnap.label}</div>
                            <div style={{fontSize:10,color:TXT3}}>{latestSnap.date}</div>
                          </div>
                        </div>
                      )}
                      {ovrDiff!==null&&(
                        <div style={{display:"flex",alignItems:"center",gap:4}}>
                          <span style={{fontSize:14,fontWeight:700,color:ovrDiff>0?"#1f9d55":ovrDiff<0?"#d8443a":TXT3}}>{ovrDiff>0?"+":""}{ovrDiff}</span>
                          <span style={{fontSize:10,color:TXT3}}>vs 이전</span>
                        </div>
                      )}
                      <div style={{marginLeft:"auto",fontSize:10,color:TXT3}}>스냅샷 {history.length}개</div>
                    </div>
                  </div>
                )}

                {/* 약점 & 추천 훈련 */}
                {weakTop3.length>0&&(
                  <div style={card}>
                    <div style={{fontSize:10,color:"#1b50a8",fontWeight:700,letterSpacing:2,marginBottom:9}}>보완이 필요한 역량</div>
                    {weakTop3.map(({ab,score})=>{
                      const gi=groups.findIndex(g=>g.id===ab.group);
                      const gc=groupColorAt(gi<0?0:gi);
                      const recs=(trainCatalog[ab.group]||[]).slice(0,2);
                      return (
                        <div key={ab.key} style={{display:"flex",alignItems:"flex-start",gap:10,padding:"7px 0",borderBottom:"1px solid #e6e2db"}}>
                          <div style={{flex:1}}>
                            <div style={{display:"flex",alignItems:"center",gap:7,marginBottom:4}}>
                              <span style={{fontWeight:700,color:gc,fontSize:12,fontFamily:"'Barlow Condensed',sans-serif"}}>{ab.label}</span>
                              <span style={{background:gc+"33",color:gc,borderRadius:3,padding:"1px 6px",fontSize:11,fontWeight:700}}>{score}점</span>
                              {score<60&&<span style={{fontSize:10,color:"#d8443a",fontWeight:700}}>⚠ 취약</span>}
                            </div>
                            {recs.length>0&&<div style={{fontSize:11,color:TXT3}}>{recs.map((r,i)=><span key={i}>{i>0?" · ":""}{r}</span>)}</div>}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                )}

                {/* 발급일 푸터 */}
                <div style={{textAlign:"right",fontSize:9,color:"#93a0b3",marginTop:6}}>
                  EZRA FM · {new Date().toLocaleDateString("ko-KR")} 발급
                </div>
              </div>
            </div>
          </div>
        );
      })()}

      {/* SNAPSHOT MODAL */}
      {snapModal && (
        <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.7)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:999}}>
          <div style={{background:"#eef0f4",border:"1px solid #d6d2ca",borderRadius:10,padding:"20px 24px",width:280}}>
            <div style={{fontFamily:"'Oswald',sans-serif",fontSize:15,fontWeight:700,marginBottom:11,color:"#1b50a8"}}>📸 스냅샷 기록</div>
            <div style={{fontSize:11,color:"#2a66c9",marginBottom:5}}>스냅샷 이름</div>
            <input value={snapLabel} onChange={e=>setSnapLabel(e.target.value)} placeholder="예: 2025 시즌 종료" style={{...INPUT,marginBottom:13}} />
            <div style={{display:"flex",gap:8}}>
              <button onClick={recordSnap} style={{background:"#16428a",border:"none",color:"#fff",borderRadius:5,padding:"7px 17px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,fontWeight:700,cursor:"pointer"}}>기록</button>
              <button onClick={()=>setSnapModal(false)} style={{background:"#f4f6f9",border:"1px solid #d6d2ca",color:"#6b7a90",borderRadius:5,padding:"7px 11px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,cursor:"pointer"}}>취소</button>
            </div>
          </div>
        </div>
      )}

      {/* 아카데미 회원 불러오기 모달 */}
      {importOpen && (
        <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.7)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:999,padding:16}}>
          <div style={{background:"#eef0f4",border:"1px solid #d6d2ca",borderRadius:12,padding:"20px 22px",width:"100%",maxWidth:380}}>
            <div style={{display:"flex",alignItems:"center",marginBottom:14}}>
              <div style={{fontFamily:"'Oswald',sans-serif",fontSize:15,fontWeight:700,color:"#1b50a8"}}>📥 아카데미 회원 불러오기</div>
              <button onClick={()=>{setImportOpen(false);setImportText("");setImportPreview(null);setImportManual(false);}} style={{marginLeft:"auto",background:"transparent",border:"none",color:"#5b6b82",fontSize:18,cursor:"pointer"}}>✕</button>
            </div>

            {/* 미리보기 상태 */}
            {importPreview ? (
              <div>
                <div style={{background:"#eef0f4",border:"1px solid #e6e2db",borderRadius:8,padding:"12px 14px",marginBottom:12}}>
                  <div style={{fontSize:12,color:"#15803d",fontWeight:700,marginBottom:8}}>
                    ✓ {importPreview.fresh.length}명 불러올 수 있습니다
                    {importPreview.skipped>0&&<span style={{color:"#c47a12",marginLeft:8,fontWeight:400}}>(중복 {importPreview.skipped}명 제외)</span>}
                  </div>
                  <div style={{maxHeight:160,overflowY:"auto",display:"flex",flexDirection:"column",gap:5}}>
                    {importPreview.fresh.map((p,i)=>(
                      <div key={i} style={{display:"flex",alignItems:"center",gap:8,padding:"4px 0",borderBottom:"1px solid #e6e2db"}}>
                        <span style={{fontSize:13,fontWeight:700,color:"#5b6b82",flex:1}}>{p.name}</span>
                        <span style={{fontSize:11,color:"#1b50a8",fontFamily:"'Barlow Condensed',sans-serif"}}>{p.pos}</span>
                        <span style={{fontSize:11,color:"#93a0b3"}}>{p.age}세</span>
                      </div>
                    ))}
                  </div>
                </div>
                <div style={{display:"flex",gap:8}}>
                  <button onClick={()=>setImportPreview(null)} style={{flex:1,background:"#f4f6f9",border:"1px solid #d6d2ca",color:"#6b7a90",borderRadius:5,padding:"9px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,cursor:"pointer"}}>← 다시</button>
                  <button onClick={confirmImport} style={{flex:2,background:"linear-gradient(135deg,#1b50a8,#16428a)",border:"none",color:"#fff",borderRadius:5,padding:"9px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:14,fontWeight:700,cursor:"pointer"}}>등록 확정</button>
                </div>
              </div>
            ) : importManual ? (
              /* 직접 입력 폴백 */
              <div>
                <div style={{fontSize:11,color:"#5b6b82",marginBottom:8}}>클럽앱에서 복사한 내용을 아래에 붙여넣으세요.</div>
                <textarea value={importText} onChange={e=>setImportText(e.target.value)} placeholder='{"source":"ezra-academy", ...}'
                  style={{width:"100%",height:110,background:"#eef0f4",border:"1px solid #d6d2ca",borderRadius:7,color:"#5b6b82",fontSize:11,fontFamily:"monospace",padding:9,resize:"none",boxSizing:"border-box"}} />
                <div style={{display:"flex",gap:8,marginTop:10}}>
                  <button onClick={()=>setImportManual(false)} style={{flex:1,background:"#f4f6f9",border:"1px solid #d6d2ca",color:"#6b7a90",borderRadius:5,padding:"8px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,cursor:"pointer"}}>← 뒤로</button>
                  <button onClick={importAcademy} style={{flex:2,background:"linear-gradient(135deg,#1b50a8,#16428a)",border:"none",color:"#fff",borderRadius:5,padding:"8px",fontFamily:"'Barlow Condensed',sans-serif",fontSize:13,fontWeight:700,cursor:"pointer"}}>확인</button>
                </div>
              </div>
            ) : (
              /* 기본 상태: 클립보드 붙여넣기 버튼 */
              <div>
                <div style={{fontSize:11.5,color:"#5b6b82",lineHeight:1.7,marginBottom:16,background:"#eef0f4",border:"1px solid #e6e2db",borderRadius:7,padding:"10px 12px"}}>
                  EZRA FOOTBALL CLUB 앱에서<br/>
                  <b style={{color:"#5b6b82"}}>회원 탭 → 📤 FM으로 내보내기 → 복사</b><br/>
                  하고 아래 버튼을 누르세요.
                </div>
                <button onClick={pasteFromClipboard}
                  style={{width:"100%",padding:"14px",background:"linear-gradient(135deg,#1b50a8,#16428a)",border:"none",color:"#fff",borderRadius:8,fontFamily:"'Barlow Condensed',sans-serif",fontSize:16,fontWeight:700,cursor:"pointer",marginBottom:10,letterSpacing:1}}>
                  📋 클립보드에서 붙여넣기
                </button>
                <button onClick={()=>setImportManual(true)} style={{width:"100%",padding:"8px",background:"transparent",border:"1px solid #e6e2db",color:"#5b6b82",borderRadius:6,fontFamily:"'Barlow Condensed',sans-serif",fontSize:12,cursor:"pointer"}}>
                  직접 입력
                </button>
              </div>
            )}
          </div>
        </div>
      )}

      {/* MENTAL SURVEY MODAL */}
      {mentalSurveyPlayer && (
        <MentalSurveyModal player={mentalSurveyPlayer} abilities={abilities} onSave={handleMentalSurveySave} onClose={()=>setMentalSurveyPlayer(null)} />
      )}

      {quickInput && sel && (
        <QuickInputModal ab={quickInput.ab} color={quickInput.color} initVal={sel.attrs?.[quickInput.ab.key]}
          onSave={v=>{
            setPlayers(ps=>ps.map(p=>p.id===sel.id?{...p,attrs:{...p.attrs,[quickInput.ab.key]:v}}:p));
            setSel(s=>s?{...s,attrs:{...s.attrs,[quickInput.ab.key]:v}}:s);
            setQuickInput(null);
          }}
          onClose={()=>setQuickInput(null)} />
      )}
    </div>
  );
}
