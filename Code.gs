/**
 * ============================================================================
 * 2026 PNU AI+X VIBETHON — 치이카와 테마 모바일 웹앱
 * 「부산 정착 청년 교육 가이드 (Busan Settle-Up)」 서버 코드 (Code.gs)
 * ----------------------------------------------------------------------------
 * - 모든 시트 읽기에 .getDisplayValues() 사용 (Date 직렬화 오류 원천 차단)
 * - 06_청년_주거_창업_평생학습: 맞춤 필터링 + 07번 후기 평점 실시간 JOIN
 * - 15분 지도 실좌표: 06 거점(25곳) + 04 도서관(222곳) + 02 도시철도(114역)
 * - 07_시민제보_참여DB: 11개 컬럼 유지 CRUD (등록/조회/공감+1/삭제)
 * - 실시간 환율: open.er-api.com (실패 시 1 USD = 1,430원 Fallback)
 * ============================================================================
 */

var TAB_YOUTH   = '06_청년_주거_창업_평생학습';
var TAB_REVIEWS = '07_시민제보_참여DB';
var TAB_SOC     = '04_15분도시_공원_도서관_생활SOC';
var TAB_TRAFFIC = '02_도시철도_교통_주차빅데이터';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('치이카와와 부산 정착 가이드 🌿')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

/**
 * 공통 헬퍼: 시트를 .getDisplayValues()로 안전하게 객체 배열 변환
 */
function readSheetDisplay_(tabName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(tabName);
  if (!sheet) return [];

  var values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) return [];

  var headers = values[0].map(function(h) { return String(h).trim(); });
  var rows = [];

  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    if (!row[0] && !row[1] && !row[2]) continue;
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      obj[headers[j]] = String(row[j] || '').trim();
    }
    rows.push(obj);
  }
  return rows;
}

/**
 * [호환용] 기존 getTabData 유지 (.getDisplayValues() 적용)
 */
function getTabData(tabName, limit) {
  var rows = readSheetDisplay_(tabName || TAB_YOUTH);
  if (limit && limit > 0) return rows.slice(0, limit);
  return rows;
}

/**
 * 07_시민제보_참여DB에서 [★5][대상ID] 태그를 파싱해 대상ID별 평균 평점 맵 생성
 */
function buildRatingMap_() {
  var rows = readSheetDisplay_(TAB_REVIEWS);
  var map = {};

  for (var i = 0; i < rows.length; i++) {
    var title = rows[i]['제목'] || '';
    var mStar = title.match(/\[★([1-5])(?:\/5)?\]/);
    var mId   = title.match(/\[★[1-5](?:\/5)?\]\[([^\]]+)\]/);
    if (mStar && mId) {
      var star = Number(mStar[1]);
      var targetId = String(mId[1]).trim();
      if (!map[targetId]) map[targetId] = { sum: 0, count: 0 };
      map[targetId].sum += star;
      map[targetId].count += 1;
    }
  }

  var result = {};
  var keys = Object.keys(map);
  for (var k = 0; k < keys.length; k++) {
    var id = keys[k];
    result[id] = {
      avg: Math.round((map[id].sum / map[id].count) * 10) / 10,
      count: map[id].count
    };
  }
  return result;
}

/**
 * ① 맞춤 필터링 + 평점 JOIN (06_청년_주거_창업_평생학습)
 * params: { gugun, goal, keyword, excludeKids, freeOnly, onlineOnly, limit }
 */
function searchYouthPrograms(params) {
  params = params || {};
  var rows = readSheetDisplay_(TAB_YOUTH);
  var ratingMap = buildRatingMap_();

  var gugun       = (params.gugun && params.gugun !== '전체') ? String(params.gugun).trim() : '';
  var goal        = params.goal || 'all';
  var keyword     = params.keyword ? String(params.keyword).trim().toLowerCase() : '';
  var excludeKids = (params.excludeKids !== false); // 기본 ON
  var freeOnly    = Boolean(params.freeOnly);
  var onlineOnly  = Boolean(params.onlineOnly);
  var maxOut      = Number(params.limit || 60);

  var kidsRe   = /(유아|초등|어린이|키즈|영유아|아동|초1|초2|초3|초4|초5|초6|미취학|유치부)/;
  var freeRe   = /(무료|0원|전액|지원금|장학|공공|청년정책|행복주택|창업보육|일자리)/;
  var onlineRe = /(온라인|비대면|화상|zoom|줌|사이버|인터넷|lms|유튜브)/i;

  var matched = [];
  var totalMatched = 0;

  for (var i = 0; i < rows.length; i++) {
    var it = rows[i];
    var id     = it['ID'] || '';
    var org    = it['구군_운영기관'] || '';
    var title  = it['정책_시설_강좌명'] || '';
    var field  = it['분야'] || '';
    var target = it['대상_유형'] || '';
    var detail = it['상세내용_규모'] || '';
    var period = it['기간_주소위치'] || '';
    var joined = (org + ' ' + title + ' ' + field + ' ' + target + ' ' + detail + ' ' + period).toLowerCase();

    // 1) 구·군 필터
    if (gugun && org.indexOf(gugun) === -1 && period.indexOf(gugun) === -1) continue;

    // 2) 유아·초등 강좌 제외 (기본 ON)
    if (excludeKids && kidsRe.test(title + ' ' + target + ' ' + field)) continue;

    // 3) 정착 목표 필터
    if (goal === 'housing') {
      if (!/(주택|주거|임대|월세|전세|보증금|행복주택)/.test(joined)) continue;
    } else if (goal === 'job') {
      if (!/(취업|일자리|면접|구직|채용|직무|인턴|진로)/.test(joined)) continue;
    } else if (goal === 'startup') {
      if (!/(창업|보육|스타트업|사업화|입주|소상공인)/.test(joined)) continue;
    } else if (goal === 'skill') {
      if (!/(ai|코딩|파이썬|컴퓨터|엑셀|영어|일본어|중국어|한국어|어학|토익|자격증|정보화|디지털|회화)/i.test(joined)) continue;
    } else if (goal === 'hobby') {
      if (!/(평생|취미|문화|예술|요리|바리스타|공예|악기|미술|운동|요가|필라테스|사진|독서|인문)/.test(joined)) continue;
    }

    // 4) 무료만 / 온라인만 토글
    if (freeOnly) {
      var isPaid = /([1-9][0-9,]*\s*원)/.test(detail + ' ' + title) && detail.indexOf('무료') === -1 && detail.indexOf('지원') === -1;
      if (isPaid || (!freeRe.test(joined) && detail.indexOf('유료') !== -1)) continue;
    }
    if (onlineOnly && !onlineRe.test(joined)) continue;

    // 5) 키워드 검색
    if (keyword && joined.indexOf(keyword) === -1) continue;

    totalMatched++;

    // 평점 JOIN + 추천 점수 부여
    var rInfo = ratingMap[id] || null;
    var score = 78;
    if (rInfo) score += Math.min(15, Math.round(rInfo.avg * 3));
    if (freeRe.test(joined)) score += 6;
    if (it['위도'] && it['경도']) score += 4;

    matched.push({
      id: id,
      gugun: org,
      title: title,
      field: field,
      target: target,
      detail: detail,
      period: period,
      lat: it['위도'] || '',
      lon: it['경도'] || '',
      link: it['문의처_링크'] || '',
      source: it['데이터출처'] || '',
      avgRating: rInfo ? rInfo.avg : null,
      reviewCount: rInfo ? rInfo.count : 0,
      recScore: Math.min(99, score)
    });
  }

  // 리뷰 있는 항목·추천 점수 높은 순 정렬
  matched.sort(function(a, b) {
    if (b.reviewCount !== a.reviewCount) return b.reviewCount - a.reviewCount;
    return b.recScore - a.recScore;
  });

  return {
    totalMatched: totalMatched,
    items: matched.slice(0, maxOut)
  };
}

/**
 * [호환용] 기존 searchTabData 유지
 */
function searchTabData(tabName, gugun, keyword, category, limit) {
  return searchYouthPrograms({
    gugun: gugun,
    keyword: keyword,
    excludeKids: false,
    limit: limit || 60
  });
}

/**
 * ② 15분 지도용 실좌표 마커 통합 로드
 * - 06 거점(취업/창업 25곳) + 04 도서관(~222곳) + 02 도시철도역(114역)
 */
function getMapMarkers() {
  var markers = [];
  var ratingMap = buildRatingMap_();

  // 1) 06번 탭 실좌표 보유 거점 (취업거점 + 창업보육센터)
  var yRows = readSheetDisplay_(TAB_YOUTH);
  for (var i = 0; i < yRows.length; i++) {
    var y = yRows[i];
    var lat = parseFloat(y['위도']);
    var lon = parseFloat(y['경도']);
    if (isNaN(lat) || isNaN(lon)) continue;
    var rInfo = ratingMap[y['ID']] || null;
    markers.push({
      type: 'hub',
      id: y['ID'],
      name: y['정책_시설_강좌명'],
      gugun: y['구군_운영기관'],
      category: y['분야'] || '청년거점',
      addr: y['기간_주소위치'] || '',
      detail: y['상세내용_규모'] || '',
      link: y['문의처_링크'] || '',
      lat: lat,
      lon: lon,
      avgRating: rInfo ? rInfo.avg : null,
      reviewCount: rInfo ? rInfo.count : 0
    });
  }

  // 2) 04번 탭 도서관 (실좌표 보유)
  var socRows = readSheetDisplay_(TAB_SOC);
  for (var j = 0; j < socRows.length; j++) {
    var s = socRows[j];
    var catS = (s['분류'] || '') + ' ' + (s['시설명'] || '');
    if (catS.indexOf('도서관') === -1) continue;
    var sLat = parseFloat(s['위도']);
    var sLon = parseFloat(s['경도']);
    if (isNaN(sLat) || isNaN(sLon)) continue;
    markers.push({
      type: 'library',
      id: s['ID'],
      name: s['시설명'],
      gugun: s['구군'],
      category: '공공도서관',
      addr: s['도로명주소'] || '',
      detail: s['이용시간_휴관일'] || '',
      link: s['연락처_홈페이지'] || '',
      lat: sLat,
      lon: sLon
    });
  }

  // 3) 02번 탭 도시철도역 (1~4호선 114역)
  var trRows = readSheetDisplay_(TAB_TRAFFIC);
  for (var k = 0; k < trRows.length; k++) {
    var t = trRows[k];
    var catT = (t['분류'] || '') + ' ' + (t['명칭'] || '');
    if (catT.indexOf('철도') === -1 && catT.indexOf('역') === -1 && catT.indexOf('호선') === -1) continue;
    if (catT.indexOf('주차') !== -1) continue;
    var tLat = parseFloat(t['위도']);
    var tLon = parseFloat(t['경도']);
    if (isNaN(tLat) || isNaN(tLon)) continue;
    markers.push({
      type: 'subway',
      id: t['ID'],
      name: t['명칭'],
      gugun: t['구군'],
      category: t['분류'] || '도시철도',
      addr: t['도로명주소'] || '',
      detail: t['무장애_편의정보'] || '',
      link: '',
      lat: tLat,
      lon: tLon
    });
  }

  return markers;
}

/**
 * ③ [CRUD - R] 07_시민제보_참여DB 조회 (최신순, 별점·대상ID 파싱 포함)
 */
function getCitizenReports() {
  var rows = readSheetDisplay_(TAB_REVIEWS);
  rows.reverse();
  return rows.map(function(r) {
    var rawTitle = r['제목'] || '';
    var mStar = rawTitle.match(/\[★([1-5])(?:\/5)?\]/);
    var mId   = rawTitle.match(/\[★[1-5](?:\/5)?\]\[([^\]]+)\]/);
    var cleanTitle = rawTitle
      .replace(/\[★[1-5](?:\/5)?\]/, '')
      .replace(/^\[[^\]]+\]\s*/, '')
      .trim();

    return {
      id: r['제보ID'] || '',
      createdAt: r['등록일시'] || '',
      gugun: r['구군'] || '부산전체',
      category: r['카테고리'] || '교육후기',
      rawTitle: rawTitle,
      cleanTitle: cleanTitle || rawTitle,
      rating: mStar ? Number(mStar[1]) : 5,
      targetId: mId ? mId[1] : '',
      detail: r['상세내용'] || '',
      lat: r['위도'] || '',
      lon: r['경도'] || '',
      author: r['작성자'] || '익명청년',
      likes: Number(r['공감수'] || 0),
      status: r['처리상태'] || '게시중'
    };
  });
}

/**
 * ③ [CRUD - C] 후기·평점·스터디 모집 등록 (기존 11컬럼 완벽 유지)
 * 제목 형식: [★5][대상ID] 제목 (대상ID 없으면 [★5] 제목)
 */
function appendCitizenReport(payload) {
  if (!payload || !String(payload.title || '').trim() || !String(payload.detail || '').trim()) {
    throw new Error('제목과 내용을 모두 입력해 주세요.');
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(TAB_REVIEWS);
  if (!sheet) throw new Error(TAB_REVIEWS + ' 탭을 찾을 수 없습니다.');

  var id = 'RPT-' + String(new Date().getTime()).slice(-6);
  var nowStr = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
  var rating = Math.min(5, Math.max(1, Number(payload.rating || 5)));
  var targetTag = payload.targetId ? '[' + String(payload.targetId).trim() + ']' : '';
  var formattedTitle = '[★' + rating + ']' + targetTag + ' ' + String(payload.title).trim();

  sheet.appendRow([
    id,
    nowStr,
    payload.gugun || '금정구',
    payload.category || '교육후기',
    formattedTitle,
    String(payload.detail).trim(),
    payload.lat || '',
    payload.lon || '',
    String(payload.author || '').trim() || '치이카와청년',
    0,
    '게시중'
  ]);
  return { ok: true, id: id, createdAt: nowStr };
}

/**
 * ③ [CRUD - U] 공감 / 스터디 참여 +1
 */
function upvoteCitizenReport(reportId) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(TAB_REVIEWS);
  if (!sheet) throw new Error(TAB_REVIEWS + ' 탭이 없습니다.');

  var values = sheet.getDataRange().getDisplayValues();
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === String(reportId).trim()) {
      var next = (parseInt(values[i][9], 10) || 0) + 1;
      sheet.getRange(i + 1, 10).setValue(next);
      return { ok: true, id: reportId, likes: next };
    }
  }
  return { ok: false, error: '해당 글을 찾을 수 없습니다.' };
}

/**
 * ③ [CRUD - D] 작성 글 삭제
 */
function deleteCitizenReport(reportId) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(TAB_REVIEWS);
  if (!sheet) throw new Error(TAB_REVIEWS + ' 탭이 없습니다.');

  var values = sheet.getDataRange().getDisplayValues();
  for (var i = values.length - 1; i >= 1; i--) {
    if (String(values[i][0]).trim() === String(reportId).trim()) {
      sheet.deleteRow(i + 1);
      return { ok: true, id: reportId };
    }
  }
  return { ok: false, error: '삭제할 글을 찾을 수 없습니다.' };
}

/**
 * ④ 실시간 원화→달러 환율 조회 (실패 시 1 USD = 1,430원 Fallback)
 */
function getKrwExchangeRates() {
  try {
    var res = UrlFetchApp.fetch('https://open.er-api.com/v6/latest/KRW', { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) {
      return { ok: false, krwPerUsd: 1430, fallback: true };
    }
    var r = JSON.parse(res.getContentText()).rates || {};
    var usdRate = r.USD ? Math.round(1 / r.USD) : 1430;
    return {
      ok: true,
      krwPerUsd: usdRate,
      fallback: false
    };
  } catch (e) {
    return { ok: false, krwPerUsd: 1430, fallback: true };
  }
}