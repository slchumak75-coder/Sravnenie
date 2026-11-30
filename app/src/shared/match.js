'use strict';
/**
 * Сопоставление названий товаров из двух прайсов.
 *
 * Идея:
 *  1) нормализация названия (регистр, ё→е, латиница→кириллица для визуально
 *     одинаковых букв, пунктуация → пробел);
 *  2) кандидаты ищутся через инвертированный индекс по токенам и префиксам
 *     (полный перебор 3000×3000 слишком дорог);
 *  3) итоговая близость = максимум из:
 *       - Dice по символьным биграммам,
 *       - Dice по токенам,
 *       - «вложенность» токенов (все слова одного названия есть в другом),
 *     плюс бонус за совпадение «модельных» кодов (132/3, ЗВ4-70.06, 0203 …);
 *  4) возвращаются все пары с близостью не ниже порога.
 */

const LAT2CYR = {
  a: 'а', b: 'в', c: 'с', e: 'е', h: 'н', k: 'к', m: 'м', o: 'о', p: 'р', t: 'т',
  x: 'х', y: 'у', A: 'а', B: 'в', C: 'с', E: 'е', H: 'н', K: 'к', M: 'м', O: 'о',
  P: 'р', T: 'т', X: 'х', Y: 'у',
};

/** Нормализует название для сравнения. */
function normalizeName(raw) {
  let s = String(raw || '');
  s = s.replace(/ё/gi, 'е').replace(/Ё/g, 'Е');
  s = s.replace(/[a-zA-Z]/g, (ch) => LAT2CYR[ch] || ch.toLowerCase());
  s = s.toLowerCase();
  s = s.replace(/[^0-9a-zа-я]+/g, ' ');
  s = s.replace(/\s+/g, ' ').trim();
  return s;
}

/** Токены: слова, «модельные» коды помечаются отдельно. */
function tokenize(normalized) {
  if (!normalized) return [];
  return normalized.split(' ').filter(Boolean);
}

const STOP_TOKENS = new Set([
  'замок', 'замки', 'дверной', 'дверная', 'дверные', 'для', 'под', 'на', 'с', 'и',
  'шт', 'мм', 'см', 'м', 'р', 'руб', 'китай', 'россия', 'рф', 'компл', 'комплект',
  'цвет', 'материал', 'новый', 'новая', 'оригинал', 'оригинальный', 'производитель',
]);

/** «Модельные» токены — содержат цифру, либо смесь цифр и букв. */
function isModelToken(tok) {
  return /\d/.test(tok) && tok.length >= 2;
}

/**
 * Артикулы вроде «зв4-70.06» / «132/3-61а» / «0203» — главный признак модели.
 * Нормализация: убираем пробелы, оставляем буквы и цифры.
 */
function modelSignature(normalized) {
  // Полная подпись артикула: буквенный префикс + цифры + разделители (-, /, .)
  // Пробелы внутри артикула допускаются: «ЗВ4-70.06», «132 / 3-61А», «MAX60».
  const out = new Set();
  // «max 60» -> «max60»: в прайсах артикул часто разделён пробелом
  const joined = normalized.replace(/([a-zа-я]) (?=\d)/g, '$1');
  const matches = joined.match(/[a-zа-я]{1,6}\d(?:[\d\-/. ]*\d)?[a-zа-я]{0,3}/g) || [];
  for (const m of matches) {
    const compact = m.replace(/[\s.]+/g, '');
    if (compact.length < 3) continue;
    out.add(compact);
  }
  return out;
}

/**
 * Длинные «серийные» числа (4+ цифр подряд): 2600, 1870, 0214 …
 * Для них требуем точного совпадения, иначе 1-2 цифры разницы склеивают модели.
 */
function longNumbers(normalized) {
  const out = new Set();
  for (const m of normalized.match(/\d{4,}/g) || []) out.add(m);
  return out;
}

function bigrams(s) {
  const compact = s.replace(/\s+/g, '');
  const out = new Set();
  if (compact.length < 2) {
    if (compact.length === 1) out.add(compact);
    return out;
  }
  for (let i = 0; i < compact.length - 1; i++) out.add(compact.substr(i, 2));
  return out;
}

function diceSets(a, b) {
  if (!a.size || !b.size) return 0;
  let inter = 0;
  const [small, big] = a.size <= b.size ? [a, b] : [b, a];
  for (const x of small) if (big.has(x)) inter++;
  return (2 * inter) / (a.size + b.size);
}

function tokenDice(a, b) {
  if (!a.length || !b.length) return 0;
  const setB = new Map();
  for (const t of b) setB.set(t, (setB.get(t) || 0) + 1);
  let inter = 0;
  for (const t of a) {
    const n = setB.get(t);
    if (n) {
      inter++;
      setB.set(t, n - 1);
    }
  }
  return (2 * inter) / (a.length + b.length);
}

function containment(a, b) {
  if (!a.length || !b.length) return 0;
  const setB = new Set(b);
  let inter = 0;
  for (const t of a) if (setB.has(t)) inter++;
  return inter / Math.min(a.length, b.length);
}

/** Признаки товара для сопоставления. */
function prepareItem(name) {
  const normalized = normalizeName(name);
  const tokens = tokenize(normalized);
  const meaningful = tokens.filter((t) => !STOP_TOKENS.has(t));
  const models = tokens.filter(isModelToken);
  return {
    normalized,
    tokens,
    meaningful,
    models,
    signatures: modelSignature(normalized),
    longNums: longNumbers(normalized),
    bigrams: bigrams(normalized),
  };
}

/**
 * Близость двух подготовленных названий, 0..1.
 * Возвращает { score, bigram, token, contain, modelHit }
 */
function similarity(a, b) {
  const bg = diceSets(a.bigrams, b.bigrams);
  const td = tokenDice(a.tokens, b.tokens);
  const cd = containment(a.meaningful, b.meaningful);
  let modelHit = 0;
  if (a.models.length && b.models.length) {
    const setB = new Set(b.models);
    let hits = 0;
    for (const m of a.models) if (setB.has(m)) hits++;
    if (hits) modelHit = hits / Math.max(a.models.length, b.models.length);
  }
  // совпадение «подписи» артикула (зв4-70 / 132/3) — куда важнее отдельных цифр
  let sigHit = 0;
  let sigExact = false;
  if (a.signatures && b.signatures) {
    let hits = 0;
    for (const s of a.signatures) {
      for (const t of b.signatures) {
        if (s === t) {
          sigExact = true;
          hits++;
          break;
        }
        if ((s.length >= 4 && t.startsWith(s)) || (t.length >= 4 && s.startsWith(t))) {
          hits++;
          break;
        }
      }
    }
    if (hits) sigHit = Math.min(1, hits / Math.min(a.signatures.size || 1, 3));
  }
  // конфликт длинных чисел (2600 vs 1870): разные модели, даже если слова общие
  let numConflict = false;
  if (a.longNums && b.longNums && a.longNums.size && b.longNums.size) {
    let shared = false;
    for (const n of a.longNums) if (b.longNums.has(n)) { shared = true; break; }
    if (!shared) numConflict = true;
  }
  let score = 0.62 * bg + 0.38 * td;
  // «одно название является частью другого» — очень сильный сигнал,
  // но во втором прайсе к названию часто дописывают цвет/тип/производителя.
  if (cd >= 0.8) score = Math.max(score, 0.78 + 0.2 * (cd - 0.8) / 0.2);
  if (cd === 1 && (a.meaningful.length >= 2 || b.meaningful.length >= 2)) score = Math.max(score, 0.94);
  if (modelHit > 0) score = Math.min(1, score + 0.05 * modelHit);
  // Совпадение подписи артикула поднимает скор только при достаточном
  // текстовом сходстве: «ЗВ4» есть у десятков разных моделей.
  const textSim = Math.max(bg, td);
  if (sigExact) {
    // подпись совпала: весомо только при осмысленном текстовом сходстве
    score = Math.max(score, (0.5 + 0.35 * sigHit) * (textSim >= 0.35 ? 1 : 0.7) + 0.25 * textSim);
  } else if (sigHit > 0) {
    score = Math.max(score, 0.3 + 0.3 * sigHit + 0.3 * textSim);
  }
  if (numConflict) score *= 0.8;
  score = Math.max(0, Math.min(1, score));
  return { score, bigram: bg, token: td, contain: cd, modelHit, sigHit, numConflict };
}

/** Инвертированный индекс: токен/префикс -> список индексов. */
function buildIndex(prepared) {
  const tokenIndex = new Map();
  const prefixIndex = new Map();
  const modelIndex = new Map();
  const signIndex = new Map();
  prepared.forEach((p, i) => {
    const seen = new Set();
    for (const t of p.tokens) {
      if (seen.has(t)) continue;
      seen.add(t);
      if (t.length < 2) continue;
      let arr = tokenIndex.get(t);
      if (!arr) tokenIndex.set(t, (arr = []));
      if (arr.length < 4000) arr.push(i);
    }
    const pref = p.normalized.slice(0, 4);
    if (pref.length >= 3) {
      let arr = prefixIndex.get(pref);
      if (!arr) prefixIndex.set(pref, (arr = []));
      if (arr.length < 4000) arr.push(i);
    }
    for (const m of p.models) {
      let arr = modelIndex.get(m);
      if (!arr) modelIndex.set(m, (arr = []));
      if (arr.length < 4000) arr.push(i);
    }
    for (const sig of p.signatures || []) {
      let arr = signIndex.get(sig);
      if (!arr) signIndex.set(sig, (arr = []));
      if (arr.length < 4000) arr.push(i);
      // и по «голове» артикула
      const head = /^([a-zа-я]{1,6}\d{1,4})/.exec(sig);
      if (head && head[1] !== sig) {
        let arr2 = signIndex.get(head[1]);
        if (!arr2) signIndex.set(head[1], (arr2 = []));
        if (arr2.length < 4000) arr2.push(i);
      }
    }
  });
  return { tokenIndex, prefixIndex, modelIndex, signIndex };
}

/** Кандидаты для строки: объединение по токенам, префиксу и модельным кодам. */
function candidatesFor(prepared, index, item) {
  const set = new Set();
  const add = (arr) => {
    if (!arr) return;
    for (const v of arr) set.add(v);
  };
  for (const t of item.tokens) {
    add(index.tokenIndex.get(t));
  }
  for (const m of item.models) add(index.modelIndex.get(m));
  for (const sig of item.signatures || []) add(index.signIndex.get(sig));
  const pref = item.normalized.slice(0, 4);
  add(index.prefixIndex.get(pref));
  // страховка: если кандидатов совсем мало — берём по первым двум буквам
  if (set.size < 3 && pref.length >= 2) {
    const short = [...index.tokenIndex.entries()].filter(([t]) => t.startsWith(pref.slice(0, 2)));
    for (const [, arr] of short) add(arr);
  }
  return set;
}

/**
 * Основная функция. itemsA/itemsB: [{id, name}]
 * threshold — 0..1
 * Возвращает Map(idA -> [{idB, score, ...}]) и обратную Map(idB -> [...])
 */
function matchItems(itemsA, itemsB, threshold = 0.6, opts = {}) {
  const maxPerItem = opts.maxPerItem || 40;
  const lowerBound = opts.lowerBound !== undefined ? opts.lowerBound : 0.25;
  const prepA = itemsA.map((it) => prepareItem(it.name));
  const prepB = itemsB.map((it) => prepareItem(it.name));
  const idxB = buildIndex(prepB);
  const idxA = buildIndex(prepA);
  const dirA = new Map();
  const dirB = new Map();
  const pairScore = new Map(); // "a|b" -> best score

  // «взаимная лучшая пара»: счёт считается по шкале [lowerBound; 1].
  // Порог задаёт пользователь: при 0% показываются все кандидаты из индекса,
  // при 100% — только почти точные совпадения.
  const span = Math.max(0.05, 1 - lowerBound);
  const consider = (ia, ib, sim) => {
    const score = Math.max(0, (sim.score - lowerBound) / span);
    if (score <= 0 || score < threshold) return;
    const key = ia + '|' + ib;
    const prev = pairScore.get(key);
    if (prev === undefined || score > prev) pairScore.set(key, score);
  };

  for (let i = 0; i < itemsA.length; i++) {
    const cands = candidatesFor(prepA, idxB, prepA[i]);
    for (const j of cands) {
      const sim = similarity(prepA[i], prepB[j]);
      consider(i, j, sim);
    }
  }
  // Обратное направление — чтобы не потерять пары из-за асимметрии кандидатов
  for (let j = 0; j < itemsB.length; j++) {
    const cands = candidatesFor(prepB, idxA, prepB[j]);
    for (const i of cands) {
      const sim = similarity(prepB[j], prepA[i]);
      consider(i, j, sim);
    }
  }

  for (const [key, score] of pairScore) {
    const [ia, ib] = key.split('|').map(Number);
    push(dirA, ia, { id: itemsB[ib].id, index: ib, score });
    push(dirB, ib, { id: itemsA[ia].id, index: ia, score });
  }
  // сортировка и ограничение
  for (const map of [dirA, dirB]) {
    for (const [k, arr] of map) {
      arr.sort((x, y) => y.score - x.score);
      if (arr.length > maxPerItem) map.set(k, arr.slice(0, maxPerItem));
    }
  }
  return { forward: dirA, backward: dirB, pairs: pairScore.size };
}

function push(map, key, value) {
  let arr = map.get(key);
  if (!arr) map.set(key, (arr = []));
  arr.push(value);
}

module.exports = {
  normalizeName,
  prepareItem,
  similarity,
  matchItems,
  buildIndex,
  candidatesFor,
  tokenize,
  bigrams,
  diceSets,
  LAT2CYR,
};
