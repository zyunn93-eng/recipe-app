/**
 * レシピ帳 - Google Apps Script Webアプリ
 * URL（クックパッド / クラシル / YouTube / その他レシピサイト）からレシピを読み取り、
 * Googleドライブ上のスプレッドシートに保存する。
 */

const SHEET_NAME = 'recipes';
const HEADERS = ['id', 'createdAt', 'updatedAt', 'source', 'url', 'title', 'image',
  'servings', 'time', 'ingredients', 'steps', 'memo', 'tags', 'videoId'];

// ===================== Webアプリ入口 =====================

function doGet(e) {
  const t = HtmlService.createTemplateFromFile('Index');
  // ?url=... 付きで開くと自動で読み取りを開始（共有・ショートカット用）
  t.sharedUrl = (e && e.parameter && e.parameter.url) || '';
  return t.evaluate()
    .setTitle('レシピ帳')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ===================== データベース（スプレッドシート） =====================

function getSheet_() {
  const props = PropertiesService.getUserProperties();
  const id = props.getProperty('SHEET_ID');
  let ss = null;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (err) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('レシピ帳データ');
    props.setProperty('SHEET_ID', ss.getId());
    const sh = ss.getSheets()[0];
    sh.setName(SHEET_NAME);
    sh.getRange('A:N').setNumberFormat('@'); // 文字列のまま保存（日付などの自動変換を防ぐ）
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
}

/** データが入っているスプレッドシートのURL（画面から開けるように） */
function getSheetUrl() {
  return getSheet_().getParent().getUrl();
}

function listRecipes() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const rows = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  return rows.filter(r => r[0]).map(rowToObj_).reverse(); // 新しい順
}

function saveRecipe(r) {
  const lock = LockService.getUserLock();
  lock.waitLock(10000);
  try {
    const sh = getSheet_();
    const now = new Date().toISOString();
    const rec = {
      id: r.id || Utilities.getUuid(),
      createdAt: r.createdAt || now,
      updatedAt: now,
      source: str_(r.source),
      url: str_(r.url),
      title: str_(r.title) || '無題のレシピ',
      image: str_(r.image),
      servings: str_(r.servings),
      time: str_(r.time),
      ingredients: JSON.stringify(toList_(r.ingredients)),
      steps: JSON.stringify(toList_(r.steps)),
      memo: str_(r.memo),
      tags: str_(r.tags),
      videoId: str_(r.videoId),
    };
    const row = HEADERS.map(h => rec[h]);
    const idx = r.id ? findRow_(sh, r.id) : -1;
    if (idx > 0) {
      sh.getRange(idx, 1, 1, HEADERS.length).setValues([row]);
    } else {
      sh.appendRow(row);
    }
    return rowToObj_(row);
  } finally {
    lock.releaseLock();
  }
}

function deleteRecipe(id) {
  const lock = LockService.getUserLock();
  lock.waitLock(10000);
  try {
    const sh = getSheet_();
    const idx = findRow_(sh, id);
    if (idx > 0) sh.deleteRow(idx);
    return true;
  } finally {
    lock.releaseLock();
  }
}

function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return -1;
}

function rowToObj_(row) {
  const o = {};
  HEADERS.forEach((h, i) => {
    const v = row[i];
    o[h] = v instanceof Date ? v.toISOString() : (v == null ? '' : String(v));
  });
  o.ingredients = parseList_(o.ingredients);
  o.steps = parseList_(o.steps);
  return o;
}

function parseList_(s) {
  if (!s) return [];
  try { const a = JSON.parse(s); return Array.isArray(a) ? a.map(String) : []; } catch (e) { return [String(s)]; }
}
function toList_(v) {
  if (Array.isArray(v)) return v.map(x => String(x).trim()).filter(Boolean);
  return String(v || '').split('\n').map(x => x.trim()).filter(Boolean);
}
function str_(v) { return v == null ? '' : String(v).trim(); }

// ===================== レシピ読み取り =====================

/** 画面から呼ばれる：URLからレシピを読み取る（保存はしない） */
function extractRecipe(url) {
  url = String(url || '').trim();
  const m = url.match(/https?:\/\/[^\s]+/); // 共有テキストに文章が混ざっていてもURL部分だけ取り出す
  if (!m) throw new Error('URLを入力してください');
  url = m[0];
  const vid = youtubeId_(url);
  if (vid) return extractYouTube_(vid);
  return extractWeb_(url);
}

function youtubeId_(url) {
  const m = url.match(/(?:youtube\.com\/(?:watch\?(?:.*&)?v=|shorts\/|embed\/|live\/)|youtu\.be\/)([A-Za-z0-9_-]{11})/);
  return m ? m[1] : null;
}

function fetchHtml_(url) {
  const res = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: {
      'Accept-Language': 'ja,en;q=0.8',
      'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0 Safari/537.36',
    },
  });
  const code = res.getResponseCode();
  if (code >= 400) throw new Error('ページを取得できませんでした（HTTP ' + code + '）');
  return res.getContentText('UTF-8');
}

function sourceName_(url) {
  if (/cookpad\./.test(url)) return 'クックパッド';
  if (/kurashiru\./.test(url)) return 'クラシル';
  if (/delishkitchen\./.test(url)) return 'デリッシュキッチン';
  if (/youtube\.com|youtu\.be/.test(url)) return 'YouTube';
  const h = url.match(/^https?:\/\/([^\/?#]+)/);
  return h ? h[1].replace(/^www\./, '') : '';
}

/** 通常のレシピサイト：構造化データ（JSON-LD の Recipe）を読む */
function extractWeb_(url) {
  const html = fetchHtml_(url);
  const r = findJsonLdRecipe_(html);
  const out = {
    source: sourceName_(url), url: url, title: '', image: '', servings: '', time: '',
    ingredients: [], steps: [], memo: '', tags: '', videoId: '',
  };
  if (r) {
    out.title = clean_(r.name);
    out.image = imageUrl_(r.image);
    // recipeYield は "2人分" / ["2", "2人前"] などの形がある → 単位付きのものを優先
    const ys = [].concat(r.recipeYield || []).map(clean_).filter(Boolean);
    out.servings = ys.filter(y => /\D/.test(y)).pop() || ys[0] || '';
    out.time = isoDuration_(r.totalTime || r.cookTime || r.prepTime);
    out.ingredients = [].concat(r.recipeIngredient || r.ingredients || []).map(clean_).filter(Boolean);
    out.steps = flattenSteps_(r.recipeInstructions);
    const split = v => [].concat(v || []).join(',').split(/[,、]/).map(clean_).filter(Boolean);
    const cats = split(r.recipeCategory);
    out.tags = (cats.length ? cats.slice(0, 5) : split(r.keywords).slice(0, 3)).join(', ');
  }
  if (!out.title) out.title = meta_(html, 'og:title') || titleTag_(html);
  if (!out.image) out.image = meta_(html, 'og:image');
  out.found = out.ingredients.length > 0 || out.steps.length > 0;
  return out;
}

function findJsonLdRecipe_(html) {
  const re = /<script[^>]*type=["']application\/ld\+json["'][^>]*>([\s\S]*?)<\/script>/gi;
  let m;
  while ((m = re.exec(html))) {
    let data;
    try { data = JSON.parse(m[1].trim()); } catch (e) { continue; }
    const found = searchRecipe_(data);
    if (found) return found;
  }
  return null;
}

function searchRecipe_(node) {
  if (!node || typeof node !== 'object') return null;
  if (Array.isArray(node)) {
    for (const n of node) { const f = searchRecipe_(n); if (f) return f; }
    return null;
  }
  const t = node['@type'];
  if (t === 'Recipe' || (Array.isArray(t) && t.indexOf('Recipe') >= 0)) return node;
  if (node['@graph']) return searchRecipe_(node['@graph']);
  if (node.mainEntity) return searchRecipe_(node.mainEntity);
  return null;
}

function flattenSteps_(ins) {
  const out = [];
  (function walk(x) {
    if (!x) return;
    if (typeof x === 'string') {
      x.split(/\n+/).map(clean_).filter(Boolean).forEach(s => out.push(s));
      return;
    }
    if (Array.isArray(x)) { x.forEach(walk); return; }
    if (x.itemListElement) {
      if (x.name) out.push('【' + clean_(x.name) + '】');
      walk(x.itemListElement);
      return;
    }
    const s = clean_(x.text || x.name || '').replace(/\n+/g, ' ');
    if (s) out.push(s);
  })(ins);
  return out;
}

function imageUrl_(img) {
  if (!img) return '';
  if (typeof img === 'string') return img;
  if (Array.isArray(img)) return imageUrl_(img[0]);
  return img.url || img.contentUrl || '';
}

function isoDuration_(s) {
  if (!s) return '';
  const m = String(s).match(/P(?:(\d+)D)?T?(?:(\d+)H)?(?:(\d+)M)?/);
  if (!m) return clean_(s);
  const d = +(m[1] || 0), h = +(m[2] || 0) + d * 24, min = +(m[3] || 0);
  if (!h && !min) return '';
  return (h ? h + '時間' : '') + (min ? min + '分' : '');
}

function meta_(html, prop) {
  const p = prop.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re1 = new RegExp('<meta[^>]+(?:property|name)=["\']' + p + '["\'][^>]*content=["\']([^"\']*)["\']', 'i');
  const re2 = new RegExp('<meta[^>]+content=["\']([^"\']*)["\'][^>]*(?:property|name)=["\']' + p + '["\']', 'i');
  const m = html.match(re1) || html.match(re2);
  return m ? clean_(m[1]) : '';
}

function titleTag_(html) {
  const m = html.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
  return m ? clean_(m[1]) : '';
}

function clean_(s) {
  if (s == null) return '';
  s = String(s).replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, '');
  s = s.replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n))
    .replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16)))
    .replace(/&quot;/g, '"').replace(/&#39;|&apos;/g, "'")
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&');
  return s.replace(/[ \t　]+/g, ' ').replace(/ *\n */g, '\n').trim();
}

// ===================== YouTube =====================

function extractYouTube_(vid) {
  let title = '', desc = '', channel = '';
  let image = 'https://i.ytimg.com/vi/' + vid + '/hqdefault.jpg';
  try {
    // 高度なサービス「YouTube Data API」（appsscript.json で有効化済み）
    const res = YouTube.Videos.list('snippet', { id: vid });
    if (res.items && res.items.length) {
      const s = res.items[0].snippet;
      title = s.title; desc = s.description; channel = s.channelTitle;
      const th = s.thumbnails || {};
      const best = th.maxres || th.standard || th.high || th.medium || th.default;
      if (best) image = best.url;
    }
  } catch (err) {
    // APIが使えない場合は動画ページから説明文を取り出す
    const html = fetchHtml_('https://www.youtube.com/watch?v=' + vid + '&hl=ja');
    const m = html.match(/"shortDescription":"((?:[^"\\]|\\.)*)"/);
    if (m) { try { desc = JSON.parse('"' + m[1] + '"'); } catch (e) { desc = ''; } }
    const c = html.match(/"ownerChannelName":"((?:[^"\\]|\\.)*)"/);
    if (c) { try { channel = JSON.parse('"' + c[1] + '"'); } catch (e) { } }
    title = meta_(html, 'og:title') || titleTag_(html).replace(/ - YouTube$/, '');
  }
  const p = parseRecipeText_(desc);
  return {
    source: 'YouTube', url: 'https://www.youtube.com/watch?v=' + vid, title: title, image: image,
    servings: p.servings, time: '', ingredients: p.ingredients, steps: p.steps,
    memo: channel ? 'チャンネル: ' + channel : '', tags: '', videoId: vid,
    found: p.ingredients.length > 0 || p.steps.length > 0,
  };
}

/** 動画の説明文から「材料」「作り方」を推定して取り出す */
function parseRecipeText_(text) {
  const lines = String(text || '').replace(/\r/g, '').split('\n');
  const ING_HEAD = /^[\s【\[［■◆◇●○◎★☆▼▽▶︎►<＜〈《「『・\-—=＝]*(材料|用意するもの|ingredients?)/i;
  const STEP_HEAD = /^[\s【\[［■◆◇●○◎★☆▼▽▶︎►<＜〈《「『・\-—=＝]*(作り方|つくり方|作りかた|手順|調理方法|how to make|directions|instructions|method)/i;
  const STOP = /(https?:\/\/|^#|^[━─=＝\-_~～*＊・]{3,}|チャンネル登録|instagram|twitter|tiktok|facebook|^sns|楽天|amazon|^bgm|^music|使用(した)?(道具|機材|曲)|お仕事|お問い合わせ|^\d{1,2}:\d{2})/i;
  const SERV = /[（(]([^）)]*?(\d+[^）)]*?(人分|人前|個分|枚分|本分|杯分|皿分|台分|切れ分)))[）)]/;
  const NUM = /^\s*(?:step\s*\d+[.:：)]?|手順\s*\d+[.:：)]?|[①-⑳]|[❶-❿]|[⑴-⒇]|[(（]\d{1,2}[)）]|\d{1,2}\s*[.)．。:：、）]|\d{1,2}(?=\s))\s*/i;

  let mode = '', blanks = 0, servings = '';
  const ings = [], steps = [];
  let lastNumbered = false;

  for (const raw of lines) {
    const line = raw.trim();
    if (!line) { blanks++; if (blanks >= 2 && mode) mode = ''; continue; }
    const wasBlank = blanks > 0;
    blanks = 0;

    if (STEP_HEAD.test(line) && line.length < 30) { mode = 'step'; lastNumbered = false; continue; }
    if (ING_HEAD.test(line) && line.length < 40) {
      mode = 'ing';
      const s = line.match(SERV) || line.match(/(\d+\s*[〜~～\-]?\s*\d*\s*(?:人分|人前|個分|枚分|本分|杯分|皿分|台分))/);
      if (s && !servings) servings = s[1];
      continue;
    }
    if (STOP.test(line)) { mode = ''; continue; }

    if (mode === 'ing') {
      const s = line.replace(/^[・\-－●○◎■□◆◇*＊►▶︎]\s*/, '').trim();
      if (s) ings.push(s);
    } else if (mode === 'step') {
      if (NUM.test(line)) {
        steps.push(line.replace(NUM, '').trim());
        lastNumbered = true;
      } else if (lastNumbered && steps.length && !wasBlank) {
        steps[steps.length - 1] += ' ' + line; // 番号付き手順の続きの行
      } else {
        steps.push(line.replace(/^[・\-－●○◎■□◆◇*＊►▶︎]\s*/, ''));
      }
    }
  }

  // 「材料」見出しがない説明文：分量っぽい行を材料として拾う
  if (!ings.length) {
    const Q = /(大さじ|小さじ|カップ|\d+\s*(g|ｇ|kg|ml|ｍｌ|cc|個|本|枚|片|かけ|束|袋|パック|丁|合|尾|切れ)|適量|適宜|少々|ひとつまみ|お好みで)/i;
    lines.map(l => l.trim()).forEach(l => {
      if (l && l.length <= 40 && Q.test(l) && !STOP.test(l)) ings.push(l.replace(/^[・\-－●○◎■□◆◇*＊]\s*/, ''));
    });
  }
  return { ingredients: ings, steps: steps.filter(Boolean), servings: servings };
}
