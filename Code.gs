/**
 * 교사 코딩 동아리 공유 게시판 - 새 저장소용 Apps Script
 *
 * 사용법
 * 1) 새 구글 스프레드시트를 만든다. (기존 클래스 앱 아카이브 시트와 반드시 분리)
 * 2) 확장 프로그램 > Apps Script 를 열고, 기존 코드를 모두 지운 뒤 이 코드 전체를 붙여넣는다.
 * 3) 배포 > 새 배포 > 유형: 웹 앱
 *    - 실행 계정: 나
 *    - 액세스 권한: 모든 사용자
 * 4) 배포 후 나오는 웹 앱 URL(.../exec)을 게시판의 동기화 설정에 붙여넣는다.
 *
 * 저장 구조 (시트 5개가 자동 생성됨)
 * - 게시글: 글 1개 = 1행
 * - 카테고리: 카테고리 1개 = 1행
 * - 삭제기록: 삭제된 글/카테고리 기록 (오래된 화면이 삭제된 글을 되살리는 것 방지)
 * - 설정: 마지막 저장 시각
 * - 회원: 회원 1명 = 1행 (비밀번호는 솔트+SHA-256 해시로만 저장, 평문 저장 안 함)
 *
 * 여러 선생님이 동시에 올려도 서로의 글이 지워지지 않도록
 * 글 id 기준으로 병합하고, 잠금(LockService)으로 동시 저장을 직렬화한다.
 */

var SHEET_ITEMS = '게시글';
var SHEET_CATEGORIES = '카테고리';
var SHEET_TOMBSTONES = '삭제기록';
var SHEET_META = '설정';
var SHEET_MEMBERS = '회원';
var SHEET_COMMENTS = '댓글';

var ITEM_HEADERS = ['id', '제목', 'URL', '카테고리', '태그(JSON)', '메모', '공유한 선생님', '등록일', '수정일', '작성자아이디', '조회수', '좋아요(아이디 JSON)', '종류', '포럼분류'];
var CATEGORY_HEADERS = ['이름', '색상', '수정일'];
var TOMBSTONE_HEADERS = ['종류(item/category)', '키(id 또는 이름)', '삭제일'];
var MEMBER_HEADERS = ['아이디', '이름(닉네임)', '비밀번호해시', '솔트', '소속학교', '관심분야', '권한', '가입일', '이름', '이메일'];
var COMMENT_HEADERS = ['id', '글id', '아이디', '이름(닉네임)', '내용', '작성일'];
var MAX_ITEMS = 2000;

function doGet() {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    // 인증 없는 조회는 제목·카테고리·설명만 반환한다. 링크·태그·작성자는 로그인 후에만.
    // 포럼 글은 본문(메모)을 빼고 제목·분류·수만 반환한다.
    var data = readAll_();
    var commentCounts = {};
    readComments_().forEach(function (c) {
      commentCounts[c.itemId] = (commentCounts[c.itemId] || 0) + 1;
    });
    return jsonOutput_({
      items: data.items.map(function (item) {
        return {
          id: item.id, title: item.title, subjects: item.subjects,
          note: item.type === '포럼' ? '' : item.note,
          type: item.type, forumKind: item.forumKind,
          views: item.views, likes: item.likeIds.length,
          commentCount: commentCounts[item.id] || 0,
          createdAt: item.createdAt, updatedAt: item.updatedAt
        };
      }),
      categories: data.categories,
      updatedAt: data.updatedAt
    });
  } finally {
    lock.releaseLock();
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var payload = {};
    try {
      payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    } catch (err) {
      return jsonOutput_({ ok: false, error: 'JSON 파싱 실패' });
    }
    if (payload.action === 'signup' || payload.action === 'login' ||
        payload.action === 'members' || payload.action === 'deleteMember' ||
        payload.action === 'approveMember' || payload.action === 'updateNickname' ||
        payload.action === 'changePassword' || payload.action === 'resetPassword' ||
        payload.action === 'forgotPassword' || payload.action === 'resetWithCode') {
      return jsonOutput_(handleMemberAction_(payload));
    }
    if (payload.action === 'commentAdd' || payload.action === 'commentDelete') {
      return jsonOutput_(handleCommentAction_(payload));
    }
    // 전체 조회와 저장은 로그인 토큰이 있어야 한다.
    var member = verifyAuth_(payload.auth);
    if (!member) {
      return jsonOutput_({ ok: false, error: '로그인이 필요해요.' });
    }
    if (payload.action === 'like' || payload.action === 'view') {
      return jsonOutput_(handleEngagementAction_(payload, member));
    }
    if (payload.action !== 'list') mergeAndSave_(payload, member);
    var result = readAll_();
    result.items = result.items.map(function (item) { return publicItem_(item, member); });
    result.comments = readComments_();
    result.ok = true;
    return jsonOutput_(result);
  } finally {
    lock.releaseLock();
  }
}

/** 처음 한 번만 실행하면 시트 구조가 미리 만들어진다. (실행하지 않아도 첫 접속 때 자동 생성) */
function setup() {
  ensureSheets_();
}

function jsonOutput_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function ensureSheets_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet_(ss, SHEET_ITEMS, ITEM_HEADERS);
  ensureSheet_(ss, SHEET_CATEGORIES, CATEGORY_HEADERS);
  ensureSheet_(ss, SHEET_TOMBSTONES, TOMBSTONE_HEADERS);
  ensureSheet_(ss, SHEET_MEMBERS, MEMBER_HEADERS);
  ensureSheet_(ss, SHEET_COMMENTS, COMMENT_HEADERS);
  var meta = ensureSheet_(ss, SHEET_META, ['키', '값']);
  return { ss: ss, meta: meta };
}

function ensureSheet_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  var firstRow = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  var hasHeader = firstRow.some(function (v) { return String(v || '').trim() !== ''; });
  if (!hasHeader) {
    var range = sheet.getRange(1, 1, 1, headers.length);
    range.setNumberFormat('@');
    range.setValues([headers]);
    range.setFontWeight('bold');
    sheet.setFrozenRows(1);
  } else {
    // 열이 새로 추가된 경우(작성자아이디 등) 비어 있는 헤더 칸만 채운다.
    for (var i = 0; i < headers.length; i++) {
      if (String(firstRow[i] || '').trim() === '') {
        var cell = sheet.getRange(1, i + 1, 1, 1);
        cell.setNumberFormat('@');
        cell.setValues([[headers[i]]]);
        cell.setFontWeight('bold');
      }
    }
  }
  return sheet;
}

function readRows_(sheetName, colCount) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, colCount).getValues();
}

function writeRows_(sheetName, headers, rows) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureSheet_(ss, sheetName, headers);
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, headers.length).clearContent();
  }
  if (rows.length > 0) {
    var range = sheet.getRange(2, 1, rows.length, headers.length);
    range.setNumberFormat('@'); // 수식으로 해석되지 않도록 전부 텍스트로 저장
    range.setValues(rows);
  }
}

function toIso_(value) {
  if (!value) return '';
  if (value instanceof Date) return value.toISOString();
  var d = new Date(value);
  return isNaN(d.getTime()) ? String(value) : d.toISOString();
}

function timeOf_(iso) {
  var t = new Date(iso || 0).getTime();
  return isNaN(t) ? 0 : t;
}

function cleanText_(value, maxLen) {
  return String(value == null ? '' : value).trim().slice(0, maxLen);
}

function cleanUrl_(value) {
  var url = cleanText_(value, 2000);
  return /^https?:\/\//i.test(url) ? url : '';
}

// 다중 분류: subjects 배열로 주고받고, 시트에는 JSON 문자열로 저장한다.
// 기존 단일 값('업무')이나 쉼표 구분('업무,수업 도구')도 배열로 읽힌다.
function parseSubjects_(value) {
  var list = [];
  if (Array.isArray(value)) {
    list = value;
  } else if (typeof value === 'string' && value.trim() !== '') {
    var trimmed = value.trim();
    if (trimmed.charAt(0) === '[') {
      try {
        var parsed = JSON.parse(trimmed);
        if (Array.isArray(parsed)) list = parsed;
      } catch (err) {
        list = trimmed.split(',');
      }
    } else {
      list = trimmed.split(',');
    }
  }
  var seen = {};
  var result = [];
  list.forEach(function (entry) {
    var name = cleanText_(entry, 50);
    if (name && name !== '전체' && !seen[name]) {
      seen[name] = true;
      result.push(name);
    }
  });
  return result.length > 0 ? result.slice(0, 10) : ['기타'];
}

function parseType_(value) {
  return String(value || '').trim() === '포럼' ? '포럼' : '자료';
}

function parseForumKind_(value) {
  var kind = String(value || '').trim();
  if (kind === '토론') return '자유게시판';
  return (kind === '후기' || kind === '팁공유' || kind === '자유게시판') ? kind : '질문';
}

function parseViews_(value) {
  var n = Math.floor(Number(value));
  return isNaN(n) || n < 0 ? 0 : n;
}

function parseLikeIds_(value) {
  var list = [];
  if (Array.isArray(value)) {
    list = value;
  } else if (typeof value === 'string' && value.trim() !== '') {
    try {
      var parsed = JSON.parse(value);
      if (Array.isArray(parsed)) list = parsed;
    } catch (err) {
      list = value.split(',');
    }
  }
  var seen = {};
  var result = [];
  list.forEach(function (entry) {
    var id = cleanText_(entry, 20);
    if (id && !seen[id]) {
      seen[id] = true;
      result.push(id);
    }
  });
  return result;
}

function publicItem_(item, member) {
  var pub = {};
  Object.keys(item).forEach(function (key) {
    if (key !== 'likeIds') pub[key] = item[key];
  });
  pub.views = item.views;
  pub.likes = item.likeIds.length;
  pub.likedByMe = Boolean(member) && item.likeIds.indexOf(member.id) !== -1;
  return pub;
}

function readAll_() {
  ensureSheets_();

  var items = readRows_(SHEET_ITEMS, ITEM_HEADERS.length)
    .filter(function (row) { return String(row[0] || '').trim() !== ''; })
    .map(function (row) {
      var purposes = [];
      try {
        var parsed = JSON.parse(row[4] || '[]');
        if (Array.isArray(parsed)) purposes = parsed.map(function (p) { return String(p); });
      } catch (err) {
        purposes = String(row[4] || '').split(',').map(function (p) { return p.trim(); }).filter(Boolean);
      }
      return {
        id: String(row[0]),
        title: String(row[1] || ''),
        url: String(row[2] || ''),
        subjects: parseSubjects_(row[3]),
        purposes: purposes,
        note: String(row[5] || ''),
        author: String(row[6] || ''),
        createdAt: toIso_(row[7]),
        updatedAt: toIso_(row[8]),
        ownerId: String(row[9] || ''),
        views: parseViews_(row[10]),
        likeIds: parseLikeIds_(row[11]),
        type: parseType_(row[12]),
        forumKind: parseType_(row[12]) === '포럼' ? parseForumKind_(row[13]) : ''
      };
    });

  var categories = readRows_(SHEET_CATEGORIES, CATEGORY_HEADERS.length)
    .filter(function (row) { return String(row[0] || '').trim() !== ''; })
    .map(function (row) {
      return { name: String(row[0]), color: String(row[1] || 'slate'), updatedAt: toIso_(row[2]) };
    });

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var meta = ss.getSheetByName(SHEET_META);
  var updatedAt = '';
  if (meta && meta.getLastRow() >= 2) {
    var metaRows = meta.getRange(2, 1, meta.getLastRow() - 1, 2).getValues();
    for (var i = 0; i < metaRows.length; i++) {
      if (String(metaRows[i][0]) === 'updatedAt') updatedAt = toIso_(metaRows[i][1]);
    }
  }

  return { items: items, categories: categories, updatedAt: updatedAt };
}

function mergeAndSave_(payload, member) {
  ensureSheets_();
  var current = readAll_();
  var isAdmin = member && member.role === 'admin';
  // 글 소유권: 본인 글(ownerId 일치)이나 관리자만 수정·삭제할 수 있다.
  // 기존 글(ownerId 빈 값)은 관리자만 수정·삭제할 수 있다.
  var currentById = {};
  current.items.forEach(function (item) { currentById[item.id] = item; });
  function canEditItem_(item) {
    return isAdmin || (item && item.ownerId !== '' && item.ownerId === member.id);
  }

  // 삭제 기록 불러오기
  var tombstones = {}; // "item:id" / "category:이름" -> 삭제일 ISO
  readRows_(SHEET_TOMBSTONES, TOMBSTONE_HEADERS.length).forEach(function (row) {
    var type = String(row[0] || '');
    var key = String(row[1] || '');
    if (type && key) tombstones[type + ':' + key] = toIso_(row[2]);
  });

  function addTombstone(type, key, deletedAt) {
    var mapKey = type + ':' + key;
    if (!tombstones[mapKey] || timeOf_(deletedAt) > timeOf_(tombstones[mapKey])) {
      tombstones[mapKey] = deletedAt || new Date().toISOString();
    }
  }

  (Array.isArray(payload.deletedIds) ? payload.deletedIds : []).forEach(function (entry) {
    if (!entry || !entry.id) return;
    // 남의 글 삭제 기록은 무시한다. 서버에 없는 글은 관리자만 기록할 수 있다.
    if (!canEditItem_(currentById[String(entry.id)])) return;
    addTombstone('item', String(entry.id), toIso_(entry.deletedAt));
  });
  // 카테고리 삭제는 관리자만 반영한다.
  if (isAdmin) {
    (Array.isArray(payload.deletedCategories) ? payload.deletedCategories : []).forEach(function (entry) {
      if (entry && entry.name) addTombstone('category', String(entry.name), toIso_(entry.deletedAt));
    });
  }

  // 게시글 병합: id 기준, 더 최근에 수정된 쪽이 이긴다. 다른 선생님 글은 건드리지 않는다.
  var itemMap = {};
  current.items.forEach(function (item) { itemMap[item.id] = item; });

  (Array.isArray(payload.items) ? payload.items : []).slice(0, MAX_ITEMS).forEach(function (raw) {
    if (!raw || !raw.id) return;
    var existing = itemMap[cleanText_(raw.id, 100)];
    var type = raw.type !== undefined ? parseType_(raw.type) : (existing ? existing.type : '자료');
    var forumKind = type === '포럼'
      ? (raw.forumKind !== undefined ? parseForumKind_(raw.forumKind)
        : (existing ? parseForumKind_(existing.forumKind) : '질문'))
      : '';
    var item = {
      id: cleanText_(raw.id, 100),
      title: cleanText_(raw.title, 200) || '제목 없음',
      url: type === '포럼' ? '' : cleanUrl_(raw.url),
      subjects: type === '포럼' ? ['기타']
        : parseSubjects_(raw.subjects !== undefined ? raw.subjects : raw.subject),
      purposes: type === '포럼' ? []
        : (Array.isArray(raw.purposes) ? raw.purposes : [])
          .map(function (p) { return cleanText_(p, 50); }).filter(Boolean).slice(0, 10),
      // 포럼 본문은 메모 필드를 길게 쓴다 (줄바꿈 유지).
      note: cleanText_(raw.note, type === '포럼' ? 10000 : 2000),
      author: cleanText_(raw.author, 50),
      createdAt: toIso_(raw.createdAt) || new Date().toISOString(),
      updatedAt: toIso_(raw.updatedAt) || new Date().toISOString(),
      ownerId: '',
      views: 0,
      likeIds: [],
      type: type,
      forumKind: forumKind
    };
    if (existing) {
      // 기존 글은 본인/관리자만 수정할 수 있고, ownerId는 클라이언트가 바꿀 수 없다.
      if (!canEditItem_(existing)) return;
      item.ownerId = existing.ownerId;
      item.views = existing.views;
      item.likeIds = existing.likeIds;
    } else {
      // 새 글의 작성자는 로그인한 회원으로 강제 기록한다.
      item.ownerId = member.id;
    }
    var deletedAt = tombstones['item:' + item.id];
    if (deletedAt && timeOf_(deletedAt) >= timeOf_(item.updatedAt)) return; // 삭제된 글 되살림 방지
    if (!existing || timeOf_(item.updatedAt) >= timeOf_(existing.updatedAt)) {
      itemMap[item.id] = item;
    }
  });

  var mergedItems = Object.keys(itemMap)
    .map(function (id) { return itemMap[id]; })
    .filter(function (item) {
      var deletedAt = tombstones['item:' + item.id];
      return !(deletedAt && timeOf_(deletedAt) >= timeOf_(item.updatedAt));
    })
    .sort(function (a, b) { return timeOf_(b.updatedAt) - timeOf_(a.updatedAt); })
    .slice(0, MAX_ITEMS);

  // 카테고리 병합: 보낸 순서 우선 + 다른 선생님이 만든 카테고리는 뒤에 유지
  // 카테고리 변경은 관리자만 반영하고, 일반 회원의 변경은 무시한다.
  var incomingCats = (isAdmin && Array.isArray(payload.categories) ? payload.categories : [])
    .map(function (c) {
      return {
        name: cleanText_(c && c.name, 50),
        color: cleanText_(c && c.color, 30) || 'slate',
        updatedAt: toIso_(c && c.updatedAt)
      };
    })
    .filter(function (c) { return c.name && c.name !== '전체'; });

  var catMap = {};
  current.categories.forEach(function (c) { catMap[c.name] = c; });
  incomingCats.forEach(function (c) {
    var existing = catMap[c.name];
    if (!existing || timeOf_(c.updatedAt) >= timeOf_(existing.updatedAt)) catMap[c.name] = c;
  });

  var orderedNames = [];
  incomingCats.forEach(function (c) {
    if (orderedNames.indexOf(c.name) === -1) orderedNames.push(c.name);
  });
  current.categories.forEach(function (c) {
    if (orderedNames.indexOf(c.name) === -1) orderedNames.push(c.name);
  });

  var mergedCategories = orderedNames
    .map(function (name) { return catMap[name]; })
    .filter(function (c) {
      if (!c) return false;
      var deletedAt = tombstones['category:' + c.name];
      return !(deletedAt && timeOf_(deletedAt) >= timeOf_(c.updatedAt));
    });
  if (!mergedCategories.some(function (c) { return c.name === '기타'; })) {
    mergedCategories.push({ name: '기타', color: 'slate', updatedAt: '' });
  }

  // 삭제된 카테고리는 글의 분류에서만 빠지고, 남은 분류가 없으면 '기타'가 된다.
  var liveCategoryNames = {};
  mergedCategories.forEach(function (c) { liveCategoryNames[c.name] = true; });
  mergedItems.forEach(function (item) {
    if (item.type === '포럼') return;
    var kept = (item.subjects || []).filter(function (name) {
      return liveCategoryNames[name] || !tombstones['category:' + name];
    });
    item.subjects = kept.length > 0 ? kept : ['기타'];
  });

  // 저장
  writeRows_(SHEET_ITEMS, ITEM_HEADERS, mergedItems.map(function (item) {
    return [item.id, item.title, item.url, JSON.stringify(item.subjects), JSON.stringify(item.purposes),
      item.note, item.author, item.createdAt, item.updatedAt, item.ownerId || '',
      item.views || 0, JSON.stringify(item.likeIds || []),
      item.type || '자료', item.forumKind || ''];
  }));
  writeRows_(SHEET_CATEGORIES, CATEGORY_HEADERS, mergedCategories.map(function (c) {
    return [c.name, c.color, c.updatedAt || ''];
  }));
  writeRows_(SHEET_TOMBSTONES, TOMBSTONE_HEADERS, Object.keys(tombstones).map(function (mapKey) {
    var sep = mapKey.indexOf(':');
    return [mapKey.slice(0, sep), mapKey.slice(sep + 1), tombstones[mapKey]];
  }));

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var meta = ensureSheet_(ss, SHEET_META, ['키', '값']);
  var metaRange = meta.getRange(2, 1, 1, 2);
  metaRange.setNumberFormat('@');
  metaRange.setValues([['updatedAt', new Date().toISOString()]]);
}

// =========================================================================
// 회원 가입 / 로그인 (비밀번호는 솔트+SHA-256 해시로만 저장한다)
// GET 응답에는 회원 정보가 절대 포함되지 않는다.
// =========================================================================

function hashPassword_(salt, password) {
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, salt + ':' + password, Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var v = (b + 256) % 256;
    return (v < 16 ? '0' : '') + v.toString(16);
  }).join('');
}

function makeSalt_() {
  return Utilities.getUuid().replace(/-/g, '');
}

function readMembers_() {
  ensureSheets_();
  return readRows_(SHEET_MEMBERS, MEMBER_HEADERS.length)
    .filter(function (row) { return String(row[0] || '').trim() !== ''; })
    .map(function (row) {
      return {
        id: String(row[0]),
        nickname: String(row[1] || ''),
        passwordHash: String(row[2] || ''),
        salt: String(row[3] || ''),
        school: String(row[4] || ''),
        interest: String(row[5] || ''),
        role: String(row[6] || 'member'),
        joinedAt: toIso_(row[7]),
        name: String(row[8] || ''),
        email: String(row[9] || '')
      };
    });
}

function publicMember_(member) {
  return {
    id: member.id,
    name: member.name || '',
    nickname: member.nickname,
    school: member.school,
    interest: member.interest,
    role: member.role,
    email: member.email || '',
    joinedAt: member.joinedAt
  };
}

function findMember_(members, id) {
  for (var i = 0; i < members.length; i++) {
    if (members[i].id === id) return members[i];
  }
  return null;
}

function verifyMember_(members, id, password) {
  var member = findMember_(members, id);
  if (!member) return null;
  return hashPassword_(member.salt, String(password || '')) === member.passwordHash ? member : null;
}

// 로그인 시도 제한: 같은 아이디 5회 연속 실패 시 10분 잠금.
function loginLockedUntil_(id) {
  var props = PropertiesService.getScriptProperties();
  var until = Number(props.getProperty('LOGIN_LOCK_' + id) || 0);
  if (until && until <= Date.now()) {
    props.deleteProperty('LOGIN_LOCK_' + id);
    props.deleteProperty('LOGIN_FAIL_' + id);
    return 0;
  }
  return until;
}

function recordPasswordFailure_(id) {
  var props = PropertiesService.getScriptProperties();
  var fails = Number(props.getProperty('LOGIN_FAIL_' + id) || 0) + 1;
  props.setProperty('LOGIN_FAIL_' + id, String(fails));
  if (fails >= 5) {
    props.setProperty('LOGIN_LOCK_' + id, String(Date.now() + 10 * 60 * 1000));
  }
  return fails;
}

function clearPasswordFailures_(id) {
  var props = PropertiesService.getScriptProperties();
  props.deleteProperty('LOGIN_FAIL_' + id);
  props.deleteProperty('LOGIN_LOCK_' + id);
}

function verifyAdmin_(members, payload) {
  var adminId = cleanText_(payload.adminId, 20);
  if (loginLockedUntil_(adminId)) return null;
  var admin = verifyMember_(members, adminId, payload.adminPassword);
  if (!admin) {
    if (findMember_(members, adminId)) recordPasswordFailure_(adminId);
    return null;
  }
  clearPasswordFailures_(adminId);
  return admin.role === 'admin' ? admin : null;
}

function handleMemberAction_(payload) {
  var members = readMembers_();

  if (payload.action === 'signup') {
    var id = cleanText_(payload.id, 20);
    var name = String(payload.name || '').trim();
    var nickname = String(payload.nickname || '').trim();
    var password = String(payload.password || '');
    if (!/^[A-Za-z0-9_]{3,20}$/.test(id)) {
      return { ok: false, error: '아이디는 영문/숫자/_ 3~20자로 입력해 주세요.' };
    }
    if (!name) return { ok: false, error: '이름을 입력해 주세요.' };
    if (name.length > 20) return { ok: false, error: '이름은 20자 이내로 입력해 주세요.' };
    if (!nickname) return { ok: false, error: '닉네임을 입력해 주세요.' };
    if (nickname.length > 20) return { ok: false, error: '닉네임은 20자 이내로 입력해 주세요.' };
    if (password.length < 8) return { ok: false, error: '비밀번호는 8자 이상으로 입력해 주세요.' };
    var email = String(payload.email || '').trim();
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return { ok: false, error: '이메일을 올바르게 입력해 주세요.' };
    }
    if (findMember_(members, id)) return { ok: false, error: '이미 사용 중인 아이디예요.' };
    var salt = makeSalt_();
    var member = {
      id: id,
      name: name,
      nickname: nickname,
      passwordHash: hashPassword_(salt, password),
      salt: salt,
      school: cleanText_(payload.school, 50),
      interest: cleanText_(payload.interest, 100),
      email: email,
      role: id === 'admin' ? 'admin' : 'pending',
      joinedAt: new Date().toISOString()
    };
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensureSheet_(ss, SHEET_MEMBERS, MEMBER_HEADERS);
  ensureSheet_(ss, SHEET_COMMENTS, COMMENT_HEADERS);
    var range = sheet.getRange(sheet.getLastRow() + 1, 1, 1, MEMBER_HEADERS.length);
    range.setNumberFormat('@');
    range.setValues([[member.id, member.nickname, member.passwordHash, member.salt,
      member.school, member.interest, member.role, member.joinedAt, member.name, member.email]]);
    if (member.role === 'pending') {
      return { ok: true, pending: true, member: publicMember_(member) };
    }
    return { ok: true, member: publicMemberWithToken_(member) };
  }

  if (payload.action === 'login') {
    var loginId = cleanText_(payload.id, 20);
    if (loginLockedUntil_(loginId)) {
      return { ok: false, error: '로그인 시도가 많아 10분 뒤에 다시 시도해 주세요.' };
    }
    var loggedIn = verifyMember_(members, loginId, payload.password);
    if (!loggedIn) {
      if (findMember_(members, loginId)) recordPasswordFailure_(loginId);
      if (loginLockedUntil_(loginId)) {
        return { ok: false, error: '로그인 시도가 많아 10분 뒤에 다시 시도해 주세요.' };
      }
      return { ok: false, error: '아이디 또는 비밀번호가 맞지 않아요.' };
    }
    clearPasswordFailures_(loginId);
    if (loggedIn.role === 'pending') {
      return { ok: false, error: '관리자 승인 후 로그인할 수 있어요.' };
    }
    return { ok: true, member: publicMemberWithToken_(loggedIn) };
  }

  if (payload.action === 'members') {
    if (!verifyAdmin_(members, payload)) {
      return { ok: false, error: '관리자만 회원 목록을 볼 수 있어요.' };
    }
    return { ok: true, members: members.map(publicMember_) };
  }

  if (payload.action === 'approveMember') {
    if (!verifyAdmin_(members, payload)) {
      return { ok: false, error: '관리자만 회원을 승인할 수 있어요.' };
    }
    var approveId = cleanText_(payload.targetId, 20);
    var approveTarget = findMember_(members, approveId);
    if (!approveTarget) return { ok: false, error: '해당 회원을 찾을 수 없어요.' };
    if (approveTarget.role !== 'pending') {
      return { ok: false, error: '이미 승인된 회원이에요.' };
    }
    approveTarget.role = 'member';
    writeRows_(SHEET_MEMBERS, MEMBER_HEADERS, members.map(function (m) {
      return [m.id, m.nickname, m.passwordHash, m.salt, m.school, m.interest, m.role, m.joinedAt, m.name || '', m.email || ''];
    }));
    return { ok: true, members: members.map(publicMember_) };
  }

  if (payload.action === 'deleteMember') {
    if (!verifyAdmin_(members, payload)) {
      return { ok: false, error: '관리자만 회원을 삭제할 수 있어요.' };
    }
    var targetId = cleanText_(payload.targetId, 20);
    if (targetId === 'admin') return { ok: false, error: '관리자 계정은 삭제할 수 없어요.' };
    var target = findMember_(members, targetId);
    if (!target) return { ok: false, error: '해당 회원을 찾을 수 없어요.' };
    var remaining = members.filter(function (m) { return m.id !== targetId; });
    writeRows_(SHEET_MEMBERS, MEMBER_HEADERS, remaining.map(function (m) {
      return [m.id, m.nickname, m.passwordHash, m.salt, m.school, m.interest, m.role, m.joinedAt, m.name || '', m.email || ''];
    }));
    return { ok: true, members: remaining.map(publicMember_) };
  }

  if (payload.action === 'updateNickname') {
    var me = verifyAuth_(payload.auth);
    if (!me) return { ok: false, error: '로그인이 필요해요.' };
    var newNickname = String(payload.nickname || '').trim();
    if (!newNickname) return { ok: false, error: '닉네임을 입력해 주세요.' };
    if (newNickname.length > 20) return { ok: false, error: '닉네임은 20자 이내로 입력해 주세요.' };
    var duplicated = members.some(function (m) {
      return m.id !== me.id && m.nickname === newNickname;
    });
    if (duplicated) return { ok: false, error: '이미 사용 중인 닉네임이에요.' };
    var meRow = findMember_(members, me.id);
    meRow.nickname = newNickname;
    writeRows_(SHEET_MEMBERS, MEMBER_HEADERS, members.map(function (m) {
      return [m.id, m.nickname, m.passwordHash, m.salt, m.school, m.interest, m.role, m.joinedAt, m.name || '', m.email || ''];
    }));
    return { ok: true, member: publicMemberWithToken_(meRow) };
  }

  if (payload.action === 'changePassword') {
    var mePw = verifyAuth_(payload.auth);
    if (!mePw) return { ok: false, error: '로그인이 필요해요.' };
    var newPassword = String(payload.newPassword || '');
    if (newPassword.length < 8) {
      return { ok: false, error: '새 비밀번호는 8자 이상으로 입력해 주세요.' };
    }
    var pwRow = findMember_(members, mePw.id);
    if (hashPassword_(pwRow.salt, String(payload.currentPassword || '')) !== pwRow.passwordHash) {
      return { ok: false, error: '현재 비밀번호가 맞지 않아요.' };
    }
    pwRow.salt = makeSalt_();
    pwRow.passwordHash = hashPassword_(pwRow.salt, newPassword);
    writeRows_(SHEET_MEMBERS, MEMBER_HEADERS, members.map(function (m) {
      return [m.id, m.nickname, m.passwordHash, m.salt, m.school, m.interest, m.role, m.joinedAt, m.name || '', m.email || ''];
    }));
    // 해시가 바뀌어 토큰도 새로 발급된다(옛 토큰은 무효).
    return { ok: true, member: publicMemberWithToken_(pwRow) };
  }

  if (payload.action === 'resetPassword') {
    if (!verifyAdmin_(members, payload)) {
      return { ok: false, error: '관리자만 비밀번호를 초기화할 수 있어요.' };
    }
    var resetId = cleanText_(payload.targetId, 20);
    var resetTarget = findMember_(members, resetId);
    if (!resetTarget) return { ok: false, error: '해당 회원을 찾을 수 없어요.' };
    var tempPassword = String(payload.newPassword || '');
    if (tempPassword.length < 8) {
      return { ok: false, error: '임시 비밀번호는 8자 이상으로 입력해 주세요.' };
    }
    resetTarget.salt = makeSalt_();
    resetTarget.passwordHash = hashPassword_(resetTarget.salt, tempPassword);
    writeRows_(SHEET_MEMBERS, MEMBER_HEADERS, members.map(function (m) {
      return [m.id, m.nickname, m.passwordHash, m.salt, m.school, m.interest, m.role, m.joinedAt, m.name || '', m.email || ''];
    }));
    // 해시가 바뀌어 대상 회원의 기존 토큰은 무효가 된다.
    return { ok: true, members: members.map(publicMember_) };
  }

  if (payload.action === 'forgotPassword') {
    // 계정 존재 여부를 노출하지 않도록 응답은 항상 같다.
    // 신청만으로 비밀번호는 바뀌지 않고, 인증번호를 입력해야 교체된다.
    var forgotId = cleanText_(payload.id, 20);
    var forgotEmail = String(payload.email || '').trim().toLowerCase();
    var forgotTarget = findMember_(members, forgotId);
    if (forgotTarget && forgotTarget.role !== 'pending' &&
        forgotTarget.email && forgotTarget.email.toLowerCase() === forgotEmail) {
      var props = PropertiesService.getScriptProperties();
      var lastSent = Number(props.getProperty('RESET_MAIL_' + forgotId) || 0);
      if (Date.now() - lastSent >= 10 * 60 * 1000) {
        var code = String(Math.floor(100000 + Math.random() * 900000));
        props.setProperty('RESET_CODE_' + forgotId, JSON.stringify({
          hash: sha256Hex_(forgotId + ':' + code + ':' + boardSecret_()),
          expires: Date.now() + 10 * 60 * 1000,
          attempts: 0
        }));
        MailApp.sendEmail(forgotTarget.email,
          '[경운초 교사 코딩 동아리] 비밀번호 인증번호 안내',
          '인증번호: ' + code + '\n10분 안에 게시판 비밀번호 찾기 화면에 입력해 주세요.');
        props.setProperty('RESET_MAIL_' + forgotId, String(Date.now()));
      }
    }
    return { ok: true };
  }

  if (payload.action === 'resetWithCode') {
    var resetCodeId = cleanText_(payload.id, 20);
    var codeInput = String(payload.code || '').trim();
    var codeNewPassword = String(payload.newPassword || '');
    if (codeNewPassword.length < 8) {
      return { ok: false, error: '새 비밀번호는 8자 이상으로 입력해 주세요.' };
    }
    var codeTarget = findMember_(members, resetCodeId);
    var codeProps = PropertiesService.getScriptProperties();
    var saved = null;
    try { saved = JSON.parse(codeProps.getProperty('RESET_CODE_' + resetCodeId) || 'null'); } catch (err) { saved = null; }
    if (!codeTarget || codeTarget.role === 'pending' || !saved || saved.expires <= Date.now()) {
      codeProps.deleteProperty('RESET_CODE_' + resetCodeId);
      return { ok: false, error: '인증번호가 맞지 않거나 만료됐어요. 다시 신청해 주세요.' };
    }
    if (sha256Hex_(resetCodeId + ':' + codeInput + ':' + boardSecret_()) !== saved.hash) {
      saved.attempts = Number(saved.attempts || 0) + 1;
      if (saved.attempts >= 5) {
        codeProps.deleteProperty('RESET_CODE_' + resetCodeId);
      } else {
        codeProps.setProperty('RESET_CODE_' + resetCodeId, JSON.stringify(saved));
      }
      return { ok: false, error: '인증번호가 맞지 않거나 만료됐어요. 다시 신청해 주세요.' };
    }
    codeProps.deleteProperty('RESET_CODE_' + resetCodeId);
    codeTarget.salt = makeSalt_();
    codeTarget.passwordHash = hashPassword_(codeTarget.salt, codeNewPassword);
    writeRows_(SHEET_MEMBERS, MEMBER_HEADERS, members.map(function (m) {
      return [m.id, m.nickname, m.passwordHash, m.salt, m.school, m.interest, m.role, m.joinedAt, m.name || '', m.email || ''];
    }));
    clearPasswordFailures_(resetCodeId);
    return { ok: true };
  }

  return { ok: false, error: '알 수 없는 요청이에요.' };
}

// =========================================================================
// 로그인 토큰: 가입/로그인 때 발급하고, 저장·전체 조회·댓글 요청에서 검증한다.
// 토큰 = 만료시각 + '.' + SHA-256(아이디 + ':' + 저장된 비밀번호해시 + ':' + 서버 비밀값 + ':' + 만료시각)
// 발급 후 30일이 지나면 만료되어 다시 로그인해야 한다.
// =========================================================================

function boardSecret_() {
  var props = PropertiesService.getScriptProperties();
  var secret = props.getProperty('BOARD_SECRET');
  if (!secret) {
    secret = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    props.setProperty('BOARD_SECRET', secret);
  }
  return secret;
}

function sha256Hex_(text) {
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var v = (b + 256) % 256;
    return (v < 16 ? '0' : '') + v.toString(16);
  }).join('');
}

function memberToken_(member, expiresAt) {
  return expiresAt + '.' + sha256Hex_(
    member.id + ':' + member.passwordHash + ':' + boardSecret_() + ':' + expiresAt);
}

function publicMemberWithToken_(member) {
  var pub = publicMember_(member);
  pub.token = memberToken_(member, Date.now() + 30 * 24 * 60 * 60 * 1000);
  return pub;
}

/** auth {id, token} 검증. 통과하면 회원 객체, 아니면 null. */
function verifyAuth_(auth) {
  if (!auth || !auth.id || !auth.token) return null;
  var member = findMember_(readMembers_(), cleanText_(auth.id, 20));
  if (!member || member.role === 'pending') return null;
  var token = String(auth.token);
  var sep = token.indexOf('.');
  if (sep <= 0) return null; // 만료 시각 없는 구 토큰은 무효
  var expiresAt = Number(token.slice(0, sep));
  if (!expiresAt || expiresAt <= Date.now()) return null;
  return token === memberToken_(member, expiresAt) ? member : null;
}

// =========================================================================
// 좋아요 / 조회수 (로그인한 회원만, 본인 글도 가능)
// =========================================================================

function handleEngagementAction_(payload, member) {
  var itemId = cleanText_(payload.itemId, 100);
  var data = readAll_();
  var item = null;
  data.items.forEach(function (entry) { if (entry.id === itemId) item = entry; });
  if (!item) return { ok: false, error: '해당 글을 찾을 수 없어요.' };

  if (payload.action === 'view') {
    item.views = parseViews_(item.views) + 1;
  } else {
    var idx = item.likeIds.indexOf(member.id);
    if (idx === -1) item.likeIds.push(member.id);
    else item.likeIds.splice(idx, 1);
  }

  // 해당 글 행의 조회수·좋아요 열만 갱신한다.
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureSheet_(ss, SHEET_ITEMS, ITEM_HEADERS);
  var lastRow = sheet.getLastRow();
  var ids = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 1).getValues() : [];
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === itemId) {
      var range = sheet.getRange(i + 2, 11, 1, 2); // 조회수(11열)·좋아요(12열)
      range.setNumberFormat('@');
      range.setValues([[item.views, JSON.stringify(item.likeIds)]]);
      break;
    }
  }

  return {
    ok: true,
    itemId: itemId,
    views: item.views,
    likes: item.likeIds.length,
    likedByMe: item.likeIds.indexOf(member.id) !== -1
  };
}

// =========================================================================
// 댓글 (로그인한 회원만 보고 쓸 수 있다)
// =========================================================================

function readComments_() {
  ensureSheets_();
  return readRows_(SHEET_COMMENTS, COMMENT_HEADERS.length)
    .filter(function (row) { return String(row[0] || '').trim() !== ''; })
    .map(function (row) {
      return {
        id: String(row[0]),
        itemId: String(row[1] || ''),
        memberId: String(row[2] || ''),
        nickname: String(row[3] || ''),
        content: String(row[4] || ''),
        createdAt: toIso_(row[5])
      };
    })
    .sort(function (a, b) { return timeOf_(a.createdAt) - timeOf_(b.createdAt); });
}

function writeComments_(comments) {
  writeRows_(SHEET_COMMENTS, COMMENT_HEADERS, comments.map(function (c) {
    return [c.id, c.itemId, c.memberId, c.nickname, c.content, c.createdAt];
  }));
}

function handleCommentAction_(payload) {
  var member = verifyAuth_(payload.auth);
  if (!member) return { ok: false, error: '로그인이 필요해요.' };

  if (payload.action === 'commentAdd') {
    var itemId = cleanText_(payload.itemId, 100);
    var content = cleanText_(payload.content, 500);
    if (!content) return { ok: false, error: '댓글 내용을 입력해 주세요.' };
    var exists = readAll_().items.some(function (item) { return item.id === itemId; });
    if (!exists) return { ok: false, error: '해당 글을 찾을 수 없어요.' };
    var comments = readComments_();
    comments.push({
      id: 'cmt-' + new Date().getTime() + '-' + Utilities.getUuid().slice(0, 8),
      itemId: itemId,
      memberId: member.id,
      nickname: member.nickname,
      content: content,
      createdAt: new Date().toISOString()
    });
    writeComments_(comments);
    return { ok: true, comments: readComments_() };
  }

  if (payload.action === 'commentDelete') {
    var commentId = cleanText_(payload.commentId, 100);
    var all = readComments_();
    var target = null;
    all.forEach(function (c) { if (c.id === commentId) target = c; });
    if (!target) return { ok: false, error: '해당 댓글을 찾을 수 없어요.' };
    if (target.memberId !== member.id && member.role !== 'admin') {
      return { ok: false, error: '본인 댓글만 삭제할 수 있어요.' };
    }
    writeComments_(all.filter(function (c) { return c.id !== commentId; }));
    return { ok: true, comments: readComments_() };
  }

  return { ok: false, error: '알 수 없는 요청이에요.' };
}
