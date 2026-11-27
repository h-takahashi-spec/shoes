/**
 * 「不揃いな靴に選ばれる」オンラインワーク — Apps Script
 *
 * スクリプトプロパティ（プロジェクトの設定 → スクリプト プロパティ）に以下を登録してください。
 *   OPENAI_API_KEY : OpenAI の API キー（必須）
 *   ADMIN_KEY      : ダッシュボード用の合言葉（必須。学生に教えない）
 *   OPENAI_MODEL   : 使うモデル名（任意。未設定なら下の DEFAULT_MODEL）
 *
 * デプロイ：デプロイ → 新しいデプロイ → 種類「ウェブアプリ」
 *   次のユーザーとして実行：自分 ／ アクセスできるユーザー：全員
 */

const DEFAULT_MODEL = 'gpt-4.1-mini';
const SHEET_RESP = 'responses';
const SHEET_ANALYSIS = 'analysis';
const HEADERS = ['timestamp', 'session', 'studentId', 'nickname', 'camp', 'campReason',
                 'stance', 'stanceReason', 'copy', 'copyNote', 'userAgent'];

// ------------------------------------------------------------------ 入口
function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (!d.studentId || !d.camp || !d.stance || !d.copy) return json_({ ok: false, error: 'missing fields' });
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const sh = sheet_(SHEET_RESP, HEADERS);
      sh.appendRow([new Date(), clip_(d.session, 40), clip_(d.studentId, 40), clip_(d.nickname, 30),
        d.camp === 'moon' ? 'moon' : 'earth', clip_(d.campReason, 600),
        d.stance === 'allow' ? 'allow' : 'deny', clip_(d.stanceReason, 600),
        clip_(d.copy, 80), clip_(d.copyNote, 300), clip_(d.userAgent, 200)]);
    } finally { lock.releaseLock(); }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doGet(e) {
  const p = e.parameter || {};
  try {
    if (p.action === 'ping') return json_({ ok: true });
    if (p.key !== prop_('ADMIN_KEY')) return json_({ ok: false, error: 'bad key' });
    const session = p.session || '';
    if (p.action === 'list') return json_({ ok: true, rows: rows_(session) });
    if (p.action === 'latest') return json_({ ok: true, analyses: latest_(session) });
    if (p.action === 'analyze') {
      const rows = rows_(session);
      if (rows.length < 3) return json_({ ok: false, error: '回答が3件未満です' });
      let result;
      if (p.part === 'camp') result = analyzeChoice_(rows, 'camp');
      else if (p.part === 'stance') result = analyzeChoice_(rows, 'stance');
      else if (p.part === 'copy') result = analyzeCopy_(rows);
      else return json_({ ok: false, error: 'unknown part' });
      result.n = rows.length;
      result.at = new Date().toISOString();
      sheet_(SHEET_ANALYSIS, ['timestamp', 'session', 'part', 'json'])
        .appendRow([new Date(), session, p.part, JSON.stringify(result)]);
      return json_({ ok: true, result: result });
    }
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

// ------------------------------------------------------------------ データ
function rows_(session) {
  const sh = sheet_(SHEET_RESP, HEADERS);
  const v = sh.getDataRange().getValues();
  // Map は最初に登場した順を保つ → 再送信しても番号(i)が変わらず、新しい回答は後ろに付く
  const latest = new Map();
  for (let r = 1; r < v.length; r++) {
    const row = v[r];
    if (session && String(row[1]) !== session) continue;
    latest.set(String(row[2]), row); // 同じ学籍番号は最後の回答を採用
  }
  return Array.from(latest.keys()).map(function (k, i) {
    const row = latest.get(k);
    return { i: i + 1, nickname: String(row[3] || ''), camp: row[4], campReason: String(row[5] || ''),
             stance: row[6], stanceReason: String(row[7] || ''), copy: String(row[8] || ''),
             copyNote: String(row[9] || '') };
  });
}

function latest_(session) {
  const sh = sheet_(SHEET_ANALYSIS, ['timestamp', 'session', 'part', 'json']);
  const v = sh.getDataRange().getValues();
  const out = {};
  for (let r = 1; r < v.length; r++) {
    if (String(v[r][1]) !== session) continue;
    try { out[v[r][2]] = JSON.parse(v[r][3]); } catch (e) {}
  }
  return out;
}

// ------------------------------------------------------------------ GPT 分析
const COMMON_RULES =
  'あなたは大学の授業で学生の意見を整理するファシリテーターです。' +
  'どちらの立場も正解として扱わず、学生の言葉に根拠のない解釈や心理的な決めつけを足さないでください。' +
  'カテゴリ名は学生がスクリーンで一目でわかる短い日本語にしてください。出力は指定のJSONのみ。';

function analyzeChoice_(rows, field) {
  const isCamp = field === 'camp';
  const labelA = isCamp ? '地球派' : '許せる';
  const labelB = isCamp ? '月派' : '許せない';
  const items = rows.map(function (r) {
    const side = isCamp ? (r.camp === 'moon' ? '月派' : '地球派') : (r.stance === 'allow' ? '許せる' : '許せない');
    return { i: r.i, side: side, text: isCamp ? r.campReason : r.stanceReason };
  });
  const q = isCamp
    ? '問い：最適化社会である「地球りんねメトロポリス」と、異なるまま共在する社会「月面つくもタウン」、あなたはどちらが理想？（地球派／月派）とその理由'
    : '問い：自我をもつ靴AIが「今日は靴になりたくない」と、自分に履かれないことを選ぶのを許せる？許せない？とその理由';
  const user =
    q + '\n\n回答一覧(JSON)：\n' + JSON.stringify(items) + '\n\n' +
    '指示：\n' +
    '1. 「' + labelA + '」「' + labelB + '」それぞれについて、理由を2〜5個のカテゴリにまとめてください（回答が少ない側は少なくてよい）。\n' +
    '2. カテゴリ名は12文字以内、desc は40文字以内。\n' +
    '3. その側の全回答の i を、必ずどれか1つのカテゴリの ids に入れてください（重複・漏れなし）。\n' +
    '4. examples には、そのカテゴリをよく表す回答の i を最大2件。\n' +
    '5. axis：両派の意見を分けている対立軸を「AかBか」の形で20文字以内。\n' +
    '6. summary：全体の傾向を2〜3文。人数の多寡で優劣をつけない。\n' +
    '出力形式：{"groups":[{"side":"' + labelA + '","categories":[{"name":"","desc":"","ids":[],"examples":[]}]},' +
    '{"side":"' + labelB + '","categories":[...]}],"axis":"","summary":""}';
  const res = gpt_(COMMON_RULES, user);
  return { part: field, groups: res.groups || [], axis: res.axis || '', summary: res.summary || '' };
}

function analyzeCopy_(rows) {
  const items = rows.map(function (r) {
    return { i: r.i, camp: r.camp === 'moon' ? '月派' : '地球派', stance: r.stance === 'allow' ? '許せる' : '許せない',
             copy: r.copy, note: r.copyNote };
  });
  const user =
    '課題：学生は「自我をもつ靴AI」（ときどき予定と違う道を提案し、履かれたくない日もある靴）のセールス担当として、' +
    'キャッチコピーをつけました。地球派や「許せない」派の学生も、本気で売るコピーを書いています。\n\n' +
    '回答一覧(JSON)：\n' + JSON.stringify(items) + '\n\n' +
    '指示：\n' +
    '1. コピーの「訴求のしかた」で4〜6個のカテゴリをつくる（例のイメージ：冒険・発見、相棒・関係、安心・便利、ユーモア、逆手にとる など。データに合わせて決めてよい）。カテゴリ名は10文字以内、desc は40文字以内。\n' +
    '2. 全コピーの i を必ずどれか1つのカテゴリの ids に入れる（重複・漏れなし）。\n' +
    '3. frames：各コピーが靴の「自我」をどう扱っているかを1つ判定。' +
    '"embrace"=自我そのものを魅力として前に出す、"tame"=自我を弱める・制御できる・気にならないと売る、"neutral"=自我に触れない。\n' +
    '4. compare_camp：地球派と月派のコピーの傾向の違いを2〜3文。差がはっきりしなければ、そう書く。\n' +
    '5. compare_stance：「許せない」派と「許せる」派のコピーの違いを2〜3文。とくに、自我を許せない人が自我のある靴をどう売ったかに注目。\n' +
    '6. highlights：議論のきっかけになりそうなコピーを最大4件、i と30文字以内の理由。\n' +
    '出力形式：{"categories":[{"name":"","desc":"","ids":[]}],"frames":[{"i":1,"frame":"embrace"}],' +
    '"compare_camp":"","compare_stance":"","highlights":[{"i":1,"why":""}]}';
  const res = gpt_(COMMON_RULES, user);
  return { part: 'copy', categories: res.categories || [], frames: res.frames || [],
           compare_camp: res.compare_camp || '', compare_stance: res.compare_stance || '',
           highlights: res.highlights || [] };
}

function gpt_(system, user) {
  const key = prop_('OPENAI_API_KEY');
  if (!key) throw new Error('OPENAI_API_KEY が未設定です');
  const model = prop_('OPENAI_MODEL') || DEFAULT_MODEL;
  const resp = UrlFetchApp.fetch('https://api.openai.com/v1/chat/completions', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + key },
    payload: JSON.stringify({
      model: model,
      response_format: { type: 'json_object' },
      messages: [{ role: 'system', content: system }, { role: 'user', content: user }]
    })
  });
  const code = resp.getResponseCode();
  const body = JSON.parse(resp.getContentText());
  if (code !== 200) throw new Error('OpenAI ' + code + ': ' + (body.error && body.error.message));
  return JSON.parse(body.choices[0].message.content);
}

// ------------------------------------------------------------------ ユーティリティ
function sheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(headers); sh.setFrozenRows(1); }
  return sh;
}
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function clip_(s, n) { return String(s == null ? '' : s).slice(0, n); }
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** 動作確認用：エディタから実行すると GPT への接続をテストします */
function testGPT() {
  Logger.log(JSON.stringify(gpt_('JSONで返答', '{"hello":"world"} をそのまま返して')));
}
