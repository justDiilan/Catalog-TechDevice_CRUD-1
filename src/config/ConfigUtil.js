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