'use strict';

const fs = require('node:fs');
const path = require('node:path');

const gasFile = 'gas/chochousei_onefile.gs';
const pagesUrl = 'https://chochousei.github.io/chochousei/';
const apiUrl = 'https://script.google.com/macros/s/AKfycby_XEylTaJNw0wQ9fXoYQzELOqroNrsTKElRJy-RySDcrPBM0C7xjE0Q-Bk0lZTf69P/exec';
const participantApis = ['api_getEvent', 'api_submitResponse', 'api_deleteResponse'];

function read(file) {
  try {
    return fs.readFileSync(path.join(__dirname, '..', file), 'utf8');
  } catch (error) {
    throw new Error(`${file} を読み込めません（${error.code}）。`);
  }
}

function checkSyntax(source, label) {
  try {
    new Function(source);
  } catch (error) {
    throw new Error(`${label} に構文エラーがあります（${error.message}）。`);
  }
}

function checkUrl(source, pattern, expected, label) {
  const matches = [...source.matchAll(pattern)];
  if (matches.length !== 1 || matches[0][2] !== expected) {
    throw new Error(`${label} は ${expected} に設定してください。`);
  }
}

function getApiNames(gas) {
  const table = gas.match(/^const\s+API_FUNCS_\s*=\s*\{([^}]*)\}/m);
  if (!table) throw new Error(`${gasFile} に const API_FUNCS_ = { がありません。`);

  const functions = new Set(
    [...gas.matchAll(/^(?:async\s+)?function\s+([\w$]+)\s*\(/gm)].map(match => match[1])
  );
  if (!functions.has('doPost')) {
    throw new Error(`${gasFile} に function doPost( の定義がありません。`);
  }

  const names = new Set();
  const entries = table[1].replace(/\/\*[\s\S]*?\*\/|\/\/[^\r\n]*/g, '').trim().replace(/,$/, '');
  for (const entry of entries ? entries.split(',') : []) {
    const mapping = entry.trim().match(/^([\w$]+)(?:\s*:\s*([\w$]+))?$/);
    if (!mapping) throw new Error(`API_FUNCS_ の項目を読み取れません（${entry.trim()}）。`);
    const [, name, handler = name] = mapping;
    if (!functions.has(handler)) {
      throw new Error(`API_FUNCS_ の ${name} が参照する関数 ${handler} が ${gasFile} にありません。`);
    }
    names.add(name);
  }
  return names;
}

function getEmbeddedPages(gas) {
  const start = /^const\s+FILES_\s*=\s*\{/m.exec(gas);
  if (!start) throw new Error(`${gasFile} に FILES_ がありません。`);

  // FILES_ の値は JSON 形式のダブルクォート付き文字列。
  const entry = /\s*([\w$]+)\s*:\s*("(?:[^"\\]|\\[\s\S])*")\s*(,|(?=\}))/y;
  let offset = start.index + start[0].length;
  const pages = [];
  while (!/^\s*\}/.test(gas.slice(offset))) {
    entry.lastIndex = offset;
    const match = entry.exec(gas);
    if (!match) throw new Error('FILES_ の画面を文字列として読み取れません。');
    try {
      pages.push([match[1], JSON.parse(match[2])]);
    } catch (error) {
      throw new Error(`FILES_.${match[1]} の文字列を復元できません（${error.message}）。`);
    }
    offset = entry.lastIndex;
  }
  if (!pages.length) throw new Error('FILES_ に画面がありません。');
  return pages;
}

function checkScripts(html, label) {
  const scripts = [];
  const tags = /<!--[\s\S]*?-->|<script\b(?:[^>"']|"[^"]*"|'[^']*')*>([\s\S]*?)<\/script\s*>|<script\b/gi;
  for (const [tag, body] of html.matchAll(tags)) {
    if (tag.startsWith('<!--')) continue;
    const scriptLabel = `${label} の script ${scripts.length + 1}`;
    if (body === undefined) throw new Error(`${scriptLabel} に閉じタグがありません。`);
    // Apps Script が出力する式は構文確認用の値に置き換える。
    const source = label.startsWith('FILES_') ? body.replace(/<\?!=?[\s\S]*?\?>/g, 'null') : body;
    checkSyntax(source, scriptLabel);
    scripts.push(source);
  }
  return scripts.join('\n');
}

function getCalledApis(source) {
  const names = new Set();
  // 文字列を一つのトークンにして、ハンドラ内の括弧と区別する。
  const tokens = [...source.matchAll(/\/\*[\s\S]*?\*\/|\/\/[^\r\n]*|"(?:[^"\\]|\\[\s\S])*"|'(?:[^'\\]|\\[\s\S])*'|`(?:[^`\\]|\\[\s\S])*`|[\w$]+|[^\s]/g)]
    .map(match => match[0])
    .filter(token => !token.startsWith('//') && !token.startsWith('/*'));
  for (let i = 0; i < tokens.length; i++) {
    if (tokens[i] === 'call' && tokens[i + 1] === '(') {
      const name = tokens[i + 2]?.match(/^(['"])(api_[\w$]+)\1$/);
      if (name) names.add(name[2]);
    }
    if (tokens.slice(i, i + 5).join(' ') !== 'google . script . run') continue;
    let cursor = i + 5;
    while (tokens[cursor] === '.' || tokens[cursor] === '[') {
      const member = tokens[cursor + 1];
      const bracket = tokens[cursor] === '[';
      if (bracket && tokens[cursor + 2] !== ']') break;
      const method = bracket ? member?.match(/^(['"])([\w$]+)\1$/)?.[2] : member;
      if (!method || !/^[\w$]+$/.test(method)) break;
      cursor += bracket ? 3 : 2;
      if (tokens[cursor] !== '(') break;
      if (!['withSuccessHandler', 'withFailureHandler', 'withUserObject'].includes(method)) {
        names.add(method);
        break;
      }
      let depth = 1;
      for (cursor++; depth > 0 && cursor < tokens.length; cursor++) {
        if (tokens[cursor] === '(') depth++;
        if (tokens[cursor] === ')') depth--;
      }
    }
  }
  return names;
}

function removeBlockComments(source) {
  // 行頭のブロックコメントに残った宣言を有効な宣言と誤認しない。
  return source.replace(/^[ \t]*\/\*[\s\S]*?\*\//gm, '');
}

function main() {
  const rawGas = read(gasFile);
  const html = read('index.html');

  checkSyntax(rawGas, gasFile);
  const gas = removeBlockComments(rawGas);
  const apiNames = getApiNames(gas);
  const source = checkScripts(html, 'index.html');
  for (const [name, page] of getEmbeddedPages(gas)) {
    checkScripts(page, `FILES_.${name}`);
  }

  checkUrl(gas, /^const\s+PARTICIPANT_URL\s*=\s*(['"])([^'"\r\n]*)\1[ \t]*(?:;|$)/gm, pagesUrl, 'PARTICIPANT_URL');
  checkUrl(removeBlockComments(source), /^\s*window\.CHO_API\s*=\s*(['"])([^'"\r\n]*)\1[ \t]*(?:;|$)/gm, apiUrl, 'window.CHO_API');

  for (const name of participantApis) {
    if (!apiNames.has(name)) throw new Error(`参加者用の ${name} が API_FUNCS_ にありません。`);
  }
  for (const name of getCalledApis(source)) {
    if (!apiNames.has(name)) {
      console.warn(`警告: index.html が呼び出す ${name} は API_FUNCS_ にありません。`);
    }
  }
  console.log('参加者ページと Apps Script の契約チェックに成功しました。');
}

try {
  main();
} catch (error) {
  console.error(`失敗: ${error.message}`);
  process.exitCode = 1;
}
