import katex from 'katex';
import { marked } from 'marked';
import {
  AlignmentType,
  Document,
  HeadingLevel,
  ImportedXmlComponent,
  Packer,
  Paragraph,
  TextRun,
} from 'docx';
import { mml2omml } from '@hungknguyen/mathml2omml';

const EM_DASH = '\u2014';
const EN_DASH = '\u2013';
const LEFT_GUILLEMET = '\u00AB';
const RIGHT_GUILLEMET = '\u00BB';
const TOKEN_PREFIX = 'GPTCLEAN_MATH_';
const SUBSCRIPT_PATTERN = /((?:\p{Lu}[\p{L}\p{N}]*|[\p{Ll}\p{Lo}]))_([\p{L}\p{N}]+)/gu;

type MathToken = {
  key: string;
  source: string;
  displayMode: boolean;
};

export type WordPayload = {
  plainText: string;
  html: string;
};

type InlinePiece =
  | { type: 'text'; value: string }
  | { type: 'math'; token: MathToken };

type TextPiece =
  | { type: 'text'; value: string }
  | { type: 'subscript'; base: string; sub: string };

function emDashToEnDash(text: string): string {
  return text.split(EM_DASH).join(EN_DASH);
}

function quotesToGuillemets(text: string): string {
  let s = text;
  s = s.replace(/\u201C/g, LEFT_GUILLEMET).replace(/\u201D/g, RIGHT_GUILLEMET);

  let out = '';
  let depth = 0;
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    if (c === '"') {
      out += depth % 2 === 0 ? LEFT_GUILLEMET : RIGHT_GUILLEMET;
      depth++;
    } else {
      out += c;
    }
  }
  return out;
}

function semicolonsToPeriodAndCapitalize(text: string): string {
  const segments = text.split(';');
  if (segments.length === 1) return text;

  function capitalizeFirstLetter(s: string): string {
    const re = /\p{L}/u;
    const m = re.exec(s);
    if (!m || m.index === undefined) return s;
    const i = m.index;
    return s.slice(0, i) + s[i]!.toLocaleUpperCase('ru-RU') + s.slice(i + 1);
  }

  let out = segments[0] ?? '';
  for (let i = 1; i < segments.length; i++) {
    let seg = segments[i] ?? '';
    if (/^\s*$/.test(seg)) {
      out += '.';
      continue;
    }
    seg = seg.replace(/^\s+/, '');
    out += '. ' + capitalizeFirstLetter(seg);
  }
  return out;
}

function normalizeText(text: string): string {
  return semicolonsToPeriodAndCapitalize(quotesToGuillemets(emDashToEnDash(text)));
}

function looksLikeFormulaLine(line: string): boolean {
  const trimmed = line.trim();
  if (!trimmed) return false;
  if (/^#{1,6}\s/.test(trimmed)) return false;
  if (/^[-*+]\s/.test(trimmed)) return false;
  if (/^\d+\.\s/.test(trimmed)) return false;

  return (
    /[=≤≥⊆∈∑Σ√+\-*/^]/u.test(trimmed) ||
    /\b(argmax|argmin|min|max|lim|sum|prod)\b/i.test(trimmed) ||
    /[A-Za-zА-Яа-я]+_[A-Za-z0-9]+/.test(trimmed)
  );
}

function normalizeMathSource(source: string): string {
  let s = source.trim();
  s = s.replace(/–/g, '-');
  s = s.replace(/·/g, String.raw`\cdot `);
  s = s.replace(/≤/g, String.raw`\le `);
  s = s.replace(/≥/g, String.raw`\ge `);
  s = s.replace(/⊆/g, String.raw`\subseteq `);
  s = s.replace(/⊂/g, String.raw`\subset `);
  s = s.replace(/Σ/g, String.raw`\sum `);
  s = s.replace(/\bargmax\b/gi, String.raw`\operatorname{argmax}`);
  s = s.replace(/\bargmin\b/gi, String.raw`\operatorname{argmin}`);
  s = s.replace(/\bmax\b/g, String.raw`\max`);
  s = s.replace(/\bmin\b/g, String.raw`\min`);
  s = s.replace(/\bTime\s*\(/g, String.raw`\mathrm{Time}(`);
  s = s.replace(/\bGain\s*\(/g, String.raw`\mathrm{Gain}(`);
  s = s.replace(/\bEquipment\s*\(/g, String.raw`\mathrm{Equipment}(`);
  s = s.replace(/\bPrerequisites\s*\(/g, String.raw`\mathrm{Prerequisites}(`);
  s = s.replace(/\bEffectiveness\s*\(/g, String.raw`\mathrm{Effectiveness}(`);
  s = s.replace(/\bMasteredSkills_([A-Za-z0-9]+)/g, String.raw`\mathrm{MasteredSkills}_{$1}`);
  s = s.replace(/\bAvailableEquipment\b/g, String.raw`\mathrm{AvailableEquipment}`);
  s = s.replace(/\bPlan_([A-Za-z0-9]+)\*/g, String.raw`\mathrm{Plan}_{$1}^{*}`);
  s = s.replace(/\b([A-Za-z]+)_([A-Za-z0-9]+)\b/g, '$1_{$2}');
  s = s.replace(/\s+/g, ' ').trim();
  return s;
}

function autoDetectFormulaBlocks(markdown: string): string {
  return markdown
    .split('\n')
    .map((line) => {
      if (!looksLikeFormulaLine(line)) {
        return line;
      }

      const trimmed = line.trim();
      if (trimmed.startsWith(TOKEN_PREFIX)) {
        return line;
      }

      return TOKEN_PREFIX + normalizeMathSource(trimmed);
    })
    .join('\n');
}

function extractMath(markdown: string): { markdown: string; tokens: MathToken[] } {
  const tokens: MathToken[] = [];
  let index = 0;

  const pushToken = (source: string, displayMode: boolean) => {
    const key = `${TOKEN_PREFIX}${index++}__`;
    tokens.push({ key, source: normalizeMathSource(source), displayMode });
    return key;
  };

  let prepared = markdown.replace(/```math\s*([\s\S]*?)```/g, (_, source: string) =>
    `\n\n${pushToken(source, true)}\n\n`,
  );

  prepared = prepared.replace(/\$\$([\s\S]+?)\$\$/g, (_, source: string) =>
    pushToken(source, true),
  );

  prepared = prepared.replace(/(^|[^\$])\$([^\n$]+?)\$/g, (_, prefix: string, source: string) =>
    `${prefix}${pushToken(source, false)}`,
  );

  prepared = autoDetectFormulaBlocks(prepared);
  prepared = prepared.replace(new RegExp(`${TOKEN_PREFIX}(?!\\d+__)([^\\n]+)`, 'g'), (_, source: string) =>
    pushToken(source, true),
  );

  return { markdown: prepared, tokens };
}

function renderMath(token: MathToken): string {
  const markup = katex.renderToString(token.source, {
    displayMode: token.displayMode,
    output: 'mathml',
    throwOnError: false,
  });

  if (token.displayMode) {
    return `<div class="word-math-block" style="margin: 0.65em 0; text-align: center;">${markup}</div>`;
  }

  return `<span class="word-math-inline" style="display: inline-block; vertical-align: middle;">${markup}</span>`;
}

function renderMathMl(token: MathToken): string | null {
  const markup = katex.renderToString(token.source, {
    displayMode: token.displayMode,
    output: 'mathml',
    throwOnError: false,
  });

  const match = markup.match(/<math[\s\S]*?<\/math>/);
  return match?.[0] ?? null;
}

function toOmmlComponent(token: MathToken): ImportedXmlComponent | null {
  const mathmlMarkup = renderMathMl(token);
  if (!mathmlMarkup) {
    return null;
  }
  const omml = mml2omml(mathmlMarkup);
  const imported = ImportedXmlComponent.fromXmlString(omml) as ImportedXmlComponent & {
    root?: unknown[];
    rootKey?: string;
  };

  const firstChild = imported.root?.[0];
  if (firstChild && typeof firstChild === 'object') {
    return firstChild as ImportedXmlComponent;
  }

  return null;
}

function replaceMathTokens(root: ParentNode, tokens: MathToken[]) {
  if (!tokens.length) return;

  const tokenMap = new Map(tokens.map((token) => [token.key, token]));
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  const textNodes: Text[] = [];

  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    textNodes.push(node as Text);
  }

  for (const node of textNodes) {
    const text = node.nodeValue ?? '';
    const matches = tokens.filter((token) => text.includes(token.key));
    if (!matches.length) continue;

    const parent = node.parentNode;
    if (!parent) continue;

    const fragment = document.createDocumentFragment();
    let cursor = 0;

    while (cursor < text.length) {
      const next = matches
        .map((token) => ({ token, index: text.indexOf(token.key, cursor) }))
        .filter((entry) => entry.index >= 0)
        .sort((a, b) => a.index - b.index)[0];

      if (!next) {
        fragment.append(document.createTextNode(text.slice(cursor)));
        break;
      }

      if (next.index > cursor) {
        fragment.append(document.createTextNode(text.slice(cursor, next.index)));
      }

      const token = tokenMap.get(next.token.key);
      if (token) {
        const template = document.createElement('template');
        template.innerHTML = renderMath(token);
        fragment.append(template.content.cloneNode(true));
      }

      cursor = next.index + next.token.key.length;
    }

    parent.replaceChild(fragment, node);
  }
}

function splitSubscriptText(text: string): TextPiece[] {
  const pieces: TextPiece[] = [];
  let cursor = 0;

  for (const match of text.matchAll(SUBSCRIPT_PATTERN)) {
    const index = match.index ?? 0;
    if (index > cursor) {
      pieces.push({ type: 'text', value: text.slice(cursor, index) });
    }
    pieces.push({
      type: 'subscript',
      base: match[1] ?? '',
      sub: match[2] ?? '',
    });
    cursor = index + match[0].length;
  }

  if (cursor < text.length) {
    pieces.push({ type: 'text', value: text.slice(cursor) });
  }

  return pieces;
}

function replaceSubscriptTokens(root: ParentNode) {
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  const textNodes: Text[] = [];

  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    textNodes.push(node as Text);
  }

  for (const node of textNodes) {
    const parentElement = node.parentElement;
    if (parentElement?.closest('math')) continue;

    const text = node.nodeValue ?? '';
    if (!SUBSCRIPT_PATTERN.test(text)) continue;
    SUBSCRIPT_PATTERN.lastIndex = 0;

    const parts = splitSubscriptText(text);
    const fragment = document.createDocumentFragment();

    for (const part of parts) {
      if (part.type === 'text') {
        fragment.append(document.createTextNode(part.value));
      } else {
        fragment.append(document.createTextNode(part.base));
        const sub = document.createElement('sub');
        sub.textContent = part.sub;
        fragment.append(sub);
      }
    }

    node.parentNode?.replaceChild(fragment, node);
  }
}

function normalizeTextNodes(root: ParentNode) {
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  const textNodes: Text[] = [];

  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    textNodes.push(node as Text);
  }

  for (const node of textNodes) {
    node.nodeValue = normalizeText(node.nodeValue ?? '');
  }
}

function makeWordFriendlyHtml(root: HTMLElement): string {
  root.querySelectorAll('p').forEach((p) => {
    p.setAttribute('style', 'margin: 0 0 0.7em;');
  });

  root.querySelectorAll('ul, ol').forEach((list) => {
    list.setAttribute('style', 'margin: 0 0 0.7em 1.4em; padding: 0;');
  });

  root.querySelectorAll('li').forEach((li) => {
    li.setAttribute('style', 'margin: 0 0 0.3em;');
  });

  root.querySelectorAll('h1, h2, h3, h4, h5, h6').forEach((heading) => {
    heading.setAttribute('style', 'margin: 1em 0 0.45em; font-weight: 700;');
  });

  root.querySelectorAll('code').forEach((code) => {
    code.setAttribute('style', "font-family: 'Courier New', monospace;");
  });

  return `<div style="font-family: 'Times New Roman', serif; font-size: 12pt; line-height: 1.35; color: #000;">${root.innerHTML}</div>`;
}

function visiblePlainText(root: HTMLElement): string {
  const clone = root.cloneNode(true) as HTMLElement;
  clone.querySelectorAll('annotation').forEach((node) => node.remove());
  const text = clone.innerText ?? clone.textContent ?? '';
  return text.replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
}

export function prepareForWord(markdown: string): WordPayload {
  const extracted = extractMath(markdown);
  const html = marked.parse(extracted.markdown, { async: false }) as string;
  const doc = new DOMParser().parseFromString(html, 'text/html');

  normalizeTextNodes(doc.body);
  replaceMathTokens(doc.body, extracted.tokens);
  replaceSubscriptTokens(doc.body);

  const plainText = visiblePlainText(doc.body);

  return {
    plainText,
    html: makeWordFriendlyHtml(doc.body),
  };
}

function splitInline(text: string, tokens: MathToken[]): InlinePiece[] {
  const byKey = new Map(tokens.map((token) => [token.key, token]));
  const pattern = new RegExp(`${TOKEN_PREFIX}\\d+__`, 'g');
  const pieces: InlinePiece[] = [];
  let cursor = 0;

  for (const match of text.matchAll(pattern)) {
    const index = match.index ?? 0;
    if (index > cursor) {
      pieces.push({ type: 'text', value: text.slice(cursor, index) });
    }
    const token = byKey.get(match[0]);
    if (token) {
      pieces.push({ type: 'math', token });
    }
    cursor = index + match[0].length;
  }

  if (cursor < text.length) {
    pieces.push({ type: 'text', value: text.slice(cursor) });
  }

  return pieces;
}

function textRuns(text: string, bold = false): TextRun[] {
  const normalized = normalizeText(text);
  const lines = normalized.split('\n');
  const runs: TextRun[] = [];

  lines.forEach((line, index) => {
    const parts = splitSubscriptText(line);
    for (const part of parts) {
      if (part.type === 'text') {
        if (!part.value) continue;
        runs.push(
          new TextRun({
            text: part.value,
            bold,
            font: 'Times New Roman',
            size: 24,
          }),
        );
      } else {
        runs.push(
          new TextRun({
            text: part.base,
            bold,
            font: 'Times New Roman',
            size: 24,
          }),
        );
        runs.push(
          new TextRun({
            text: part.sub,
            bold,
            font: 'Times New Roman',
            size: 24,
            subScript: true,
          }),
        );
      }
    }
    if (index < lines.length - 1) {
      runs.push(
        new TextRun({
          break: 1,
          font: 'Times New Roman',
          size: 24,
        }),
      );
    }
  });

  return runs;
}

function inlineChildren(text: string, tokens: MathToken[]) {
  const pieces = splitInline(text, tokens);
  const children: unknown[] = [];

  for (const piece of pieces) {
    if (piece.type === 'text') {
      children.push(...textRuns(piece.value));
    } else {
      const omml = toOmmlComponent(piece.token);
      if (omml) {
        children.push(omml as unknown);
      } else {
        children.push(...textRuns(piece.token.source));
      }
    }
  }

  return children as never[];
}

function blockMathParagraph(token: MathToken): Paragraph {
  const omml = toOmmlComponent(token);
  if (!omml) {
    return new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 160 },
      children: textRuns(token.source),
    });
  }

  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 160 },
    children: [omml as unknown as never],
  });
}

function headingLevel(depth: number): (typeof HeadingLevel)[keyof typeof HeadingLevel] {
  switch (depth) {
    case 1:
      return HeadingLevel.HEADING_1;
    case 2:
      return HeadingLevel.HEADING_2;
    case 3:
      return HeadingLevel.HEADING_3;
    default:
      return HeadingLevel.HEADING_4;
  }
}

function paragraphFromText(text: string, tokens: MathToken[], options?: ConstructorParameters<typeof Paragraph>[0]): Paragraph {
  return new Paragraph({
    spacing: { after: 140 },
    ...options,
    children: inlineChildren(text, tokens),
  });
}

function paragraphsFromMarkdown(markdown: string): Paragraph[] {
  const extracted = extractMath(markdown);
  const tokens = extracted.tokens;
  const lexed = marked.lexer(extracted.markdown);
  const paragraphs: Paragraph[] = [];
  const tokenMap = new Map(tokens.map((token) => [token.key, token]));

  for (const token of lexed) {
    if (token.type === 'space') continue;

    if (token.type === 'heading') {
      paragraphs.push(
        paragraphFromText(token.text, tokens, {
          heading: headingLevel(token.depth),
          spacing: { before: 200, after: 120 },
        }),
      );
      continue;
    }

    if (token.type === 'paragraph') {
      const onlyMath = token.text.trim();
      if (tokenMap.has(onlyMath) && tokenMap.get(onlyMath)?.displayMode) {
        paragraphs.push(blockMathParagraph(tokenMap.get(onlyMath)!));
      } else {
        paragraphs.push(paragraphFromText(token.text, tokens));
      }
      continue;
    }

    if (token.type === 'list') {
      for (const item of token.items) {
        paragraphs.push(
          paragraphFromText(item.text, tokens, {
            bullet: { level: 0 },
            spacing: { after: 80 },
          }),
        );
      }
      continue;
    }

    if (token.type === 'code') {
      const codeText = normalizeText(token.text);
      paragraphs.push(
        new Paragraph({
          spacing: { after: 140 },
          children: [
            new TextRun({
              text: codeText,
              font: 'Courier New',
              size: 22,
            }),
          ],
        }),
      );
      continue;
    }

    if (token.type === 'blockquote') {
      for (const child of token.tokens ?? []) {
        if ('text' in child && typeof child.text === 'string') {
          paragraphs.push(paragraphFromText(child.text, tokens));
        }
      }
      continue;
    }

    if ('text' in token && typeof token.text === 'string') {
      paragraphs.push(paragraphFromText(token.text, tokens));
    }
  }

  if (!paragraphs.length) {
    paragraphs.push(new Paragraph(''));
  }

  return paragraphs;
}

export async function generateWordDocument(markdown: string): Promise<Blob> {
  const doc = new Document({
    sections: [
      {
        properties: {},
        children: paragraphsFromMarkdown(markdown),
      },
    ],
  });

  return Packer.toBlob(doc);
}
