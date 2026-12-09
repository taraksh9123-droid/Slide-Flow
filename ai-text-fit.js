function wrappedLineCount(text, maxWidth, fontSize, measureText) {
  let lineCount = 0;
  for (const paragraph of String(text).split('\n')) {
    let line = '';
    for (const word of paragraph.split(/\s+/).filter(Boolean)) {
      if (measureText(word, fontSize) > maxWidth) {
        if (line) {
          lineCount++;
          line = '';
        }
        let chunk = '';
        for (const character of word) {
          if (chunk && measureText(chunk + character, fontSize) > maxWidth) {
            lineCount++;
            chunk = character;
          } else {
            chunk += character;
          }
        }
        line = chunk;
        continue;
      }
      const candidate = line ? `${line} ${word}` : word;
      if (line && measureText(candidate, fontSize) > maxWidth) {
        lineCount++;
        line = word;
      } else {
        line = candidate;
      }
    }
    lineCount++;
  }
  return lineCount;
}

export function fitTextFontSize(text, width, height, baseFontSize, minFontSize, measureText) {
  const maxWidth = Math.max(1, width);
  const maxHeight = Math.max(1, height);
  for (let fontSize = Math.max(1, Math.floor(baseFontSize)); fontSize >= minFontSize; fontSize--) {
    const lineCount = wrappedLineCount(text, maxWidth, fontSize, measureText);
    if (lineCount * fontSize * 1.18 <= maxHeight) return fontSize;
  }
  return minFontSize;
}
