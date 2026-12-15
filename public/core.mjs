const DEMO_ARTICLE = '44222-5211';
export const DEMO_MARKER = 'BNM-PILOT-TEST';
const articlePattern = /^[0-9]{5}-[0-9]{4}$/u;
const unsafeField = /[\p{Cc}\p{Cf}\p{Zl}\p{Zp}]/u;
const separator = /[\s,;:!?()[\]{}"'«»“”‘’]/u;
// Outlook often returns plain-text/Gmail bodies with leading blank lines, indentation, NBSP,
// zero-width characters or a BOM, and may prepend an external-sender notice.
const invisible = /[\u200B-\u200D\u2060\uFEFF\u00AD]/gu;
const MARKER_SEARCH_LINES = 5;

export function hasDemoMarker(body) {
  if (typeof body !== 'string') return false;
  let seen = 0;
  for (const raw of body.split(/\r\n|\n|\r|\u2028|\u2029/u)) {
    const line = raw.replace(invisible, '').trim();
    if (!line) continue;
    if (line === DEMO_MARKER) return true;
    if (++seen >= MARKER_SEARCH_LINES) return false;
  }
  return false;
}

export function isArticle(value) {
  return typeof value === 'string' && value.length === 10 && articlePattern.test(value);
}

export function analyzeBody(body) {
  if (typeof body !== 'string' || body.length > 250_000) return null;
  const articles = new Set();
  for (const match of body.matchAll(/[0-9]{5}-[0-9]{4}/gu)) {
    const start = match.index;
    const end = start + match[0].length;
    if (start && !separator.test(body[start - 1])) continue;
    if (end < body.length && !separator.test(body[end]) &&
        !(body[end] === '.' && (end + 1 === body.length || separator.test(body[end + 1])))) continue;
    articles.add(match[0]);
  }
  return { articles: [...articles], demoMarked: hasDemoMarker(body) };
}

export function demoLookup(articleNumber) {
  return articleNumber === DEMO_ARTICLE ? Object.freeze({
    articleNumber, name: 'Demo Jacket (fictitious)',
    category: 'Demo Apparel', brand: 'Demo Brand',
    source: 'demo',
  }) : null;
}

export function mayOpenReply(product, demoMarked) {
  return product?.source === 'pim' || (product?.source === 'demo' && demoMarked === true);
}

export function validateLiveProduct(data, article) {
  if (!isArticle(article) || !data || typeof data !== 'object' || Array.isArray(data) ||
      Object.keys(data).length !== 5 || data.articleNumber !== article || data.brandVerified !== true) return null;
  const fields = {};
  for (const [key, max] of [['name', 180], ['category', 100], ['brand', 100]]) {
    const value = data[key];
    if (typeof value !== 'string' || value.length > max || unsafeField.test(value) || !value.trim()) return null;
    fields[key] = value.trim();
  }
  if (!/\p{L}/u.test(fields.brand) ||
      /^(?:\{?[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\}?|[0-9a-f]{24,}|(?:brand|id)[-_:# ]*[0-9]+)$/iu.test(fields.brand)) return null;
  return Object.freeze({ articleNumber: article, ...fields, source: 'pim' });
}

export function escapeHtml(value) {
  return value.replace(/[&<>"']/gu, char => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;',
  })[char]);
}

export function buildReply(product) {
  const paragraphs = [
    ...(product.source === 'demo' ? ['PILOTTEST — FICTIEVE PRODUCTGEGEVENS — NIET VERZENDEN'] : []),
    'Beste klant,',
    'Bedankt voor uw bericht. Dit zijn de gegevens bij het bevestigde artikelnummer:',
    `Artikelnummer: ${product.articleNumber}`,
    `Product: ${product.name}`,
    `Categorie: ${product.category}`,
    `Merk: ${product.brand}`,
    'Met vriendelijke groet,',
    'Boards & More',
  ];
  return {
    text: paragraphs.join('\n\n'),
    html: paragraphs.map(line => `<p>${escapeHtml(line)}</p>`).join(''),
  };
}
