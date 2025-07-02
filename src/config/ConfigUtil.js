/** "279:283" → [279,280,281,282,283] */
function parseRowRange(txt) {
    const [a,b] = txt.split(':').map(n=>parseInt(n,10));
    const out = [];
    for(let i=a;i<=b;i++) out.push(i);
    return out;
}

/** "[E:G;J:L]" → [[5,7],[10,12]] */
function parseBlockRanges(txt) {
    return txt.replace(/[\[\]]/g,'')
        .split(';')
        .map(s=>s.split(':').map(_colLetterToNumber));
}

/** JSON.parse от '["h1","h2",...]' */
function parseIgnoredHeaders(txt) {
    try { return JSON.parse(txt); }
    catch(e){ throw new Error('Invalid JSON for ignoredHeaders'); }
}

/**
 * A->1, Z->26, AA->27…
 */
function _colLetterToNumber(letters) {
    const A = 'A'.charCodeAt(0);
    return letters.toUpperCase().split('')
        .reduce((r,c)=> r*26 + (c.charCodeAt(0)-A+1), 0);
}




/**
 * Конвертує "279:283" → { start: 279, end: 283, rows: [279, 280, 281, 282, 283] }
 */
function _parseRowRange(txt) {
    const [start, end] = txt.split(':').map(n => parseInt(n.trim(), 10));
    if (isNaN(start) || isNaN(end) || start > end) {
        throw new Error(`❌ Некоректний діапазон рядків: "${txt}"`);
    }
    const rows = [];
    for (let i = start; i <= end; i++) rows.push(i);
    return { start, end, rows };
}

/**
 * Конвертує "[E:G;J:L]" → { ranges: [[5, 7], [10, 12]] }
 */
function _parseBlockRanges(txt) {
    const cleaned = txt.replace(/[[\]]/g, '').trim();
    const ranges = cleaned.split(';').map(range =>
        range.split(':').map(_colLetterToNumber)
    );
    return { ranges };
}

/**
 * Парсить JSON з ігнорованими заголовками: '["Name","Type"]' → { headers: ["Name", "Type"] }
 */
function _parseIgnoredHeaders(txt) {
    try {
        const parsed = JSON.parse(txt);
        if (!Array.isArray(parsed)) throw new Error();
        return { headers: parsed };
    } catch (e) {
        throw new Error("❌ Некоректний JSON у ignoredHeaders");
    }
}

/**
 * "A" → 1, "Z" → 26, "AA" → 27
 */
function _colLetterToNumber(letters) {
    const A = 'A'.charCodeAt(0);
    return letters.toUpperCase().split('')
        .reduce((r, c) => r * 26 + (c.charCodeAt(0) - A + 1), 0);
}

/
