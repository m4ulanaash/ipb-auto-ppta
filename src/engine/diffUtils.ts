export type DiffChunkType = 'equal' | 'remove' | 'add';

export interface DiffChunk {
  type: DiffChunkType;
  text: string;
}

/**
 * Tokenizes text into words, numbers (keeping decimal/thousand dots intact),
 * punctuation, and whitespace so inline diffs read naturally without breaking numbers.
 */
function tokenizeForDiff(text: string): string[] {
  if (!text) return [];
  return (
    text.match(
      /(\s+|\d+(?:[.,]\d+)*[A-Za-zÀ-ÿµ°]+|\d+(?:[.,]\d+)*|[A-Za-zÀ-ÿ0-9_-]+|[.,;:!?()[\]{}"'°–—]+|.)/g,
    ) || [text]
  );
}

function mergeChunks(chunks: DiffChunk[]): DiffChunk[] {
  const merged: DiffChunk[] = [];
  for (const ch of chunks) {
    if (!ch.text) continue;
    const prev = merged[merged.length - 1];
    if (prev && prev.type === ch.type) {
      prev.text += ch.text;
    } else {
      merged.push({ ...ch });
    }
  }
  return merged;
}

/**
 * Computes a clean token-level diff between `before` and `after` using
 * common prefix/suffix trimming + LCS dynamic programming.
 */
export function computeWordDiff(before: string, after: string): DiffChunk[] {
  if (before === after) {
    return before ? [{ type: 'equal', text: before }] : [];
  }

  const a = tokenizeForDiff(before);
  const b = tokenizeForDiff(after);

  // Trim shared prefix
  let start = 0;
  while (start < a.length && start < b.length && a[start] === b[start]) {
    start++;
  }

  // Trim shared suffix
  let endA = a.length - 1;
  let endB = b.length - 1;
  while (endA >= start && endB >= start && a[endA] === b[endB]) {
    endA--;
    endB--;
  }

  const prefixText = a.slice(0, start).join('');
  const suffixText = a.slice(endA + 1).join('');
  const midA = a.slice(start, endA + 1);
  const midB = b.slice(start, endB + 1);

  const chunks: DiffChunk[] = [];
  if (prefixText) chunks.push({ type: 'equal', text: prefixText });

  if (midA.length === 0) {
    if (midB.length > 0) chunks.push({ type: 'add', text: midB.join('') });
  } else if (midB.length === 0) {
    chunks.push({ type: 'remove', text: midA.join('') });
  } else if (midA.length * midB.length > 80000) {
    // Safety fallback for unusually huge paragraphs
    chunks.push({ type: 'remove', text: midA.join('') });
    chunks.push({ type: 'add', text: midB.join('') });
  } else {
    const m = midA.length;
    const n = midB.length;
    const dp: number[][] = Array.from({ length: m + 1 }, () => new Array<number>(n + 1).fill(0));

    for (let i = m - 1; i >= 0; i--) {
      for (let j = n - 1; j >= 0; j--) {
        if (midA[i] === midB[j]) {
          dp[i][j] = dp[i + 1][j + 1] + 1;
        } else {
          dp[i][j] = dp[i + 1][j] >= dp[i][j + 1] ? dp[i + 1][j] : dp[i][j + 1];
        }
      }
    }

    let i = 0;
    let j = 0;
    while (i < m && j < n) {
      if (midA[i] === midB[j]) {
        chunks.push({ type: 'equal', text: midA[i] });
        i++;
        j++;
      } else if (dp[i + 1][j] >= dp[i][j + 1]) {
        chunks.push({ type: 'remove', text: midA[i] });
        i++;
      } else {
        chunks.push({ type: 'add', text: midB[j] });
        j++;
      }
    }
    while (i < m) {
      chunks.push({ type: 'remove', text: midA[i++] });
    }
    while (j < n) {
      chunks.push({ type: 'add', text: midB[j++] });
    }
  }

  if (suffixText) chunks.push({ type: 'equal', text: suffixText });

  return mergeChunks(chunks);
}
