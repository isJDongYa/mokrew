const MATH_FENCE_LANGUAGES = new Set(['katex', 'latex', 'math', 'tex']);
const BARE_BLOCK_MATH_ENVIRONMENTS = new Set([
  'aligned',
  'align',
  'align*',
  'array',
  'bmatrix',
  'Bmatrix',
  'cases',
  'equation',
  'equation*',
  'gather',
  'gather*',
  'matrix',
  'multline',
  'multline*',
  'pmatrix',
  'split',
  'vmatrix',
  'Vmatrix',
]);

function transformLineOutsideCodeSpans(line: string, transform: (segment: string) => string): string {
  let result = '';
  let cursor = 0;

  while (cursor < line.length) {
    const tickIndex = line.indexOf('`', cursor);
    if (tickIndex === -1) {
      result += transform(line.slice(cursor));
      break;
    }

    result += transform(line.slice(cursor, tickIndex));

    let tickCount = 1;
    while (line[tickIndex + tickCount] === '`') {
      tickCount += 1;
    }

    const fence = '`'.repeat(tickCount);
    const closingIndex = line.indexOf(fence, tickIndex + tickCount);
    if (closingIndex === -1) {
      result += line.slice(tickIndex);
      break;
    }

    result += line.slice(tickIndex, closingIndex + tickCount);
    cursor = closingIndex + tickCount;
  }

  return result;
}

function hasBareBlockMathEnvironment(text: string): boolean {
  const beginMatches = text.matchAll(/\\begin\{([^}]+)\}/g);
  for (const match of beginMatches) {
    if (BARE_BLOCK_MATH_ENVIRONMENTS.has(match[1] ?? '')) {
      return true;
    }
  }

  return false;
}

function isMarkdownStructuralLine(line: string): boolean {
  return /^#{1,6}\s/.test(line)
    || /^>\s?/.test(line)
    || /^[-*+]\s/.test(line)
    || /^\d+\.\s/.test(line)
    || /^\|/.test(line);
}

function looksLikeBareMathLine(line: string): boolean {
  const trimmed = line.trim();

  if (!trimmed
    || trimmed.includes('`')
    || trimmed.includes('$')
    || isMarkdownStructuralLine(trimmed)
    || /^[A-Za-z]+:/.test(trimmed)
    || /[\u4e00-\u9fff]/.test(trimmed)
    || /^(const|let|var|return|function|import|export|if|else|for|while)\b/.test(trimmed)
    || !/^[\\A-Za-z0-9\s{}[\]()^_.,+\-*/=|&<>%!]+$/.test(trimmed)) {
    return false;
  }

  const hasStrongMathSignal = hasBareBlockMathEnvironment(trimmed)
    || /\\[A-Za-z]+/.test(trimmed)
    || /[_^&]/.test(trimmed)
    || /[=]/.test(trimmed)
    || /[{}]/.test(trimmed);

  if (!hasStrongMathSignal) {
    return false;
  }

  const plainWordCount = (trimmed.match(/\b[A-Za-z]{2,}\b/g) ?? []).length;
  if (!/\\[A-Za-z]+|[_^&]/.test(trimmed) && plainWordCount > 1) {
    return false;
  }

  return true;
}

function looksLikeBareInlineMath(text: string): boolean {
  const trimmed = text.trim();

  if (!trimmed
    || trimmed.includes('`')
    || trimmed.includes('$')
    || /[\u4e00-\u9fff]/.test(trimmed)
    || !/^[\\A-Za-z0-9\s{}[\]()^_.,+\-*/=|&<>!]+$/.test(trimmed)) {
    return false;
  }

  const hasStrongMathSignal = /\\[A-Za-z]+/.test(trimmed)
    || /[_^]/.test(trimmed)
    || /^[A-Za-z]\s*=/.test(trimmed)
    || /^\w+\([^)]*\)\s*=/.test(trimmed)
    || /\s=\s/.test(trimmed);

  if (!hasStrongMathSignal) {
    return false;
  }

  const plainWordCount = (trimmed.match(/\b[A-Za-z]{2,}\b/g) ?? []).length;
  return /\\[A-Za-z]+|[_^]/.test(trimmed) || plainWordCount <= 2;
}

function normalizeMalformedInlineMathExpression(expression: string): string {
  let normalized = expression.trim();

  if (/^\\left\\(?:frac|dfrac|tfrac|sqrt)/.test(normalized) && /\\right\s*$/.test(normalized)) {
    normalized = normalized
      .replace(/^\\left/, '\\left|')
      .replace(/\\right\s*$/, '\\right|');
  }

  if (/^\\left\\\\[A-Za-z]+/.test(normalized) && /\\right\\\s*$/.test(normalized)) {
    normalized = normalized
      .replace(/^\\left/, '\\left\\|')
      .replace(/\\right\\\s*$/, '\\right\\|');
  }

  return normalized;
}

function replaceInlineMathDelimiters(line: string): string {
  return transformLineOutsideCodeSpans(line, (segment) => segment.replace(/\\\((.+?)\\\)/g, (_match, expression: string) => `$${expression}$`));
}

function escapeShellPromptLine(line: string): string {
  return line.replace(/^(\s*)\$\s+([A-Za-z][\w.-]*(?:\s+.*)?)$/u, (_match, leadingWhitespace: string, commandText: string) => {
    return `${leadingWhitespace}\\$ ${commandText}`;
  });
}

function wrapBareInlineMathSegments(line: string): string {
  return transformLineOutsideCodeSpans(line, (segment) => {
    if (segment.includes('$')) {
      return segment;
    }

    return segment.replace(
      /([:：]\s*|[\u4e00-\u9fff]\s+)([^。；？（）]+?)(?=(?:\s+[\u4e00-\u9fff]|[。；？]|[（]|$))/gu,
      (match, prefix: string, candidate: string) => {
        if (!looksLikeBareInlineMath(candidate)) {
          return match;
        }

        return `${prefix}$${candidate.trim()}$`;
      },
    );
  });
}

function isExplicitMathParagraph(lines: string[]): boolean {
  const trimmedLines = lines.map((line) => line.trim()).filter(Boolean);
  return trimmedLines.some((line) => line === '$$');
}

function normalizeBareMathEnvironmentParagraph(lines: string[]): string[] {
  const firstMatch = lines[0]?.trim().match(/^\\begin\{([^}]+)\}$/);
  const lastMatch = lines.at(-1)?.trim().match(/^\\end\{([^}]+)\}$/);

  if (!firstMatch || !lastMatch || firstMatch[1] !== lastMatch[1]) {
    return lines;
  }

  const innerLines = lines.slice(1, -1);
  switch (firstMatch[1]) {
    case 'equation':
    case 'equation*':
    case 'multline':
    case 'multline*':
      return innerLines;
    case 'align':
    case 'align*':
      return ['\\begin{aligned}', ...innerLines, '\\end{aligned}'];
    case 'gather':
    case 'gather*':
      return ['\\begin{gathered}', ...innerLines, '\\end{gathered}'];
    default:
      return lines;
  }
}

function isBareMathParagraph(lines: string[]): boolean {
  const trimmedLines = lines.map((line) => line.trim()).filter(Boolean);
  if (trimmedLines.length === 0 || trimmedLines.some((line) => line === '$$' || line.startsWith('$$') || line.endsWith('$$'))) {
    return false;
  }

  return trimmedLines.every((line) => looksLikeBareMathLine(line));
}

function normalizeTextMathDelimiters(content: string): string {
  const normalizedBlocks = content.replace(
    /(^|\n)[ \t]*\\\[\s*\n?([\s\S]*?)\n?[ \t]*\\\][ \t]*(?=\n|$)/g,
    (_match, prefix: string, expression: string) => `${prefix}$$\n${expression.trim()}\n$$`,
  );

  const normalizedInlineBlocks = normalizedBlocks.replace(
    /(?<!\$)\$((?=[^$\n]*\\)[^$\n][\s\S]*?)\n\$(?!\$)/g,
    (_match, expression: string) => `$${normalizeMalformedInlineMathExpression(expression)}$`,
  );

  const lines = normalizedInlineBlocks.split('\n');
  const normalizedLines: string[] = [];
  let paragraph: string[] = [];

  const flushParagraph = () => {
    if (paragraph.length === 0) {
      return;
    }

    const normalizedParagraph = paragraph
      .map((line) => escapeShellPromptLine(line))
      .map((line) => replaceInlineMathDelimiters(line));

    if (isExplicitMathParagraph(normalizedParagraph)) {
      normalizedLines.push(...normalizedParagraph);
    } else if (isBareMathParagraph(normalizedParagraph)) {
      normalizedLines.push('$$', ...normalizeBareMathEnvironmentParagraph(normalizedParagraph), '$$');
    } else {
      normalizedLines.push(...normalizedParagraph.map((line) => wrapBareInlineMathSegments(line)));
    }

    paragraph = [];
  };

  for (const line of lines) {
    if (line.trim().length === 0) {
      flushParagraph();
      normalizedLines.push('');
      continue;
    }

    paragraph.push(line);
  }

  flushParagraph();
  return normalizedLines.join('\n');
}

export function normalizeMarkdownMathContent(content: string): string {
  const lines = content.split(/\r?\n/);
  const segments: string[] = [];
  let textBuffer: string[] = [];
  let activeFence: {
    info: string;
    length: number;
    lines: string[];
    marker: string;
    opener: string;
  } | null = null;

  const flushTextBuffer = () => {
    if (textBuffer.length === 0) {
      return;
    }

    segments.push(normalizeTextMathDelimiters(textBuffer.join('\n')));
    textBuffer = [];
  };

  for (const line of lines) {
    if (activeFence) {
      const closingPattern = new RegExp(`^\\s*${activeFence.marker}{${activeFence.length},}\\s*$`);
      if (closingPattern.test(line)) {
        if (MATH_FENCE_LANGUAGES.has(activeFence.info)) {
          segments.push(`$$\n${activeFence.lines.join('\n')}\n$$`);
        } else {
          segments.push([activeFence.opener, ...activeFence.lines, line].join('\n'));
        }
        activeFence = null;
      } else {
        activeFence.lines.push(line);
      }
      continue;
    }

    const fenceMatch = line.match(/^\s*(`{3,}|~{3,})([^\n]*)$/);
    const marker = fenceMatch?.[1];
    if (marker) {
      flushTextBuffer();
      activeFence = {
        info: fenceMatch?.[2]?.trim().split(/\s+/)[0]?.toLowerCase() ?? '',
        length: marker.length,
        lines: [],
        marker: marker.charAt(0),
        opener: line,
      };
      continue;
    }

    textBuffer.push(line);
  }

  flushTextBuffer();

  if (activeFence) {
    segments.push([activeFence.opener, ...activeFence.lines].join('\n'));
  }

  return segments.join('\n');
}
