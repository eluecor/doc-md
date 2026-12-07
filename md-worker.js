/* Web Worker for Docx ↔ Markdown Studio (zero DOM APIs)
   Handles background line indexing, fast search, outline extraction, and snapshot diffs */

function computeLineOffsets(text) {
  const offs = [0];
  let idx = 0;
  while (true) {
    const nxt = text.indexOf('\n', idx);
    if (nxt === -1) break;
    offs.push(nxt + 1);
    idx = nxt + 1;
  }
  return offs;
}

function searchMatches(text, query, caseSensitive = false, maxResults = 500) {
  if (!query) return { matches: [], total: 0 };
  const hay = caseSensitive ? text : text.toLowerCase();
  const needle = caseSensitive ? query : query.toLowerCase();
  const qLen = needle.length;
  const matches = [];
  let total = 0;
  let idx = 0;
  while (true) {
    const hit = hay.indexOf(needle, idx);
    if (hit === -1) break;
    total++;
    if (matches.length < maxResults) {
      matches.push({ start: hit, end: hit + qLen });
    }
    idx = hit + Math.max(1, qLen);
  }
  return { matches, total };
}

function extractOutlineAndStats(text) {
  const normalized = (text || '').replace(/\r\n/g, '\n');
  const lines = normalized.split('\n');
  const headings = [];
  let inFence = false;
  let offset = 0;
  let footnotes = 0;
  let comments = 0;

  for (let i = 0; i < lines.length; i++) {
    const ln = lines[i];
    const tr = ln.trim();
    if (/^(```|~~~)/.test(tr)) {
      inFence = !inFence;
    } else if (!inFence) {
      const hm = tr.match(/^(#{1,4})\s+(.+)$/);
      if (hm) {
        const cleanText = hm[2].replace(/\s+\{[^}]+\}\s*$/, '').trim();
        const isDocTitle = /\{\.Titulo\b/i.test(hm[2]);
        headings.push({
          line: i,
          pos: offset,
          lvl: isDocTitle ? 0 : hm[1].length,
          text: cleanText,
        });
      } else if (/^\[\^([^\]]+)\]:\s+/.test(tr)) {
        footnotes++;
      } else if (/^<!--\s*comment:/i.test(tr)) {
        comments++;
      }
    }
    offset += ln.length + 1;
  }

  return {
    lineCount: lines.length,
    headings,
    footnotes,
    comments,
  };
}

function computeLineDiff(oldText, newText, maxOps = 180) {
  const a = (oldText || '').replace(/\r\n/g, '\n').split('\n');
  const b = (newText || '').replace(/\r\n/g, '\n').split('\n');
  let prefix = 0;
  const minLen = Math.min(a.length, b.length);
  while (prefix < minLen && a[prefix] === b[prefix]) prefix++;

  let suffix = 0;
  while (suffix < minLen - prefix && a[a.length - 1 - suffix] === b[b.length - 1 - suffix]) {
    suffix++;
  }

  const aMid = a.slice(prefix, a.length - suffix);
  const bMid = b.slice(prefix, b.length - suffix);
  const hunks = [];

  if (aMid.length === 0 && bMid.length === 0) {
    return { identical: true, added: 0, removed: 0, hunks: [] };
  }

  // LCS inside changed window when bounded; otherwise paired slice fallback for 20k-line safety
  if (aMid.length * bMid.length <= 240000 && aMid.length <= 450 && bMid.length <= 450) {
    const m = aMid.length;
    const n = bMid.length;
    const dp = Array.from({ length: m + 1 }, () => new Uint16Array(n + 1));
    for (let i = m - 1; i >= 0; i--) {
      for (let j = n - 1; j >= 0; j--) {
        dp[i][j] = aMid[i] === bMid[j] ? 1 + dp[i + 1][j + 1] : Math.max(dp[i + 1][j], dp[i][j + 1]);
      }
    }
    let i = 0;
    let j = 0;
    let added = 0;
    let removed = 0;
    while (i < m || j < n) {
      if (i < m && j < n && aMid[i] === bMid[j]) {
        if (hunks.length < maxOps && hunks.length > 0 && hunks[hunks.length - 1].type !== 'eq') {
          hunks.push({ type: 'eq', oldLine: prefix + i + 1, newLine: prefix + j + 1, text: aMid[i] });
        }
        i++;
        j++;
      } else if (j < n && (i === m || dp[i][j + 1] >= dp[i + 1][j])) {
        added++;
        if (hunks.length < maxOps) hunks.push({ type: 'add', newLine: prefix + j + 1, text: bMid[j] });
        j++;
      } else {
        removed++;
        if (hunks.length < maxOps) hunks.push({ type: 'del', oldLine: prefix + i + 1, text: aMid[i] });
        i++;
      }
    }
    return { identical: false, added, removed, hunks, truncated: added + removed > maxOps };
  }

  const removed = aMid.length;
  const added = bMid.length;
  for (let i = 0; i < Math.min(aMid.length, Math.floor(maxOps / 2)); i++) {
    hunks.push({ type: 'del', oldLine: prefix + i + 1, text: aMid[i] });
  }
  for (let j = 0; j < Math.min(bMid.length, Math.floor(maxOps / 2)); j++) {
    hunks.push({ type: 'add', newLine: prefix + j + 1, text: bMid[j] });
  }
  return { identical: false, added, removed, hunks, truncated: aMid.length + bMid.length > maxOps };
}

self.addEventListener('message', (e) => {
  const { id, type, payload } = e.data || {};
  try {
    let result = null;
    if (type === 'index') {
      const text = (payload?.text || '').replace(/\r\n/g, '\n');
      result = {
        lineOffsets: computeLineOffsets(text),
        ...extractOutlineAndStats(text),
      };
    } else if (type === 'search') {
      result = searchMatches(payload?.text || '', payload?.query || '', Boolean(payload?.caseSensitive), payload?.maxResults || 500);
    } else if (type === 'diff') {
      result = computeLineDiff(payload?.oldText || '', payload?.newText || '', payload?.maxOps || 180);
    }
    self.postMessage({ id, ok: true, result });
  } catch (err) {
    self.postMessage({ id, ok: false, error: err?.message || String(err) });
  }
});
