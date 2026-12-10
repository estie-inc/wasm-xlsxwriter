export function packMatrix(matrix) {
  if (!Array.isArray(matrix)) return undefined;
  const rowLengths = [];
  const kinds = [];
  const numbers = [];
  const strings = [];
  const objects = [];
  let rowIsNotArray = false;
  for (const row of matrix) {
    if (!Array.isArray(row)) {
      rowIsNotArray = true;
      break;
    }
    let length = 0;
    for (const value of row) {
      length++;
      switch (typeof value) {
        case "undefined":
          kinds.push(0);
          break;
        case "number":
          kinds.push(1);
          numbers.push(value);
          break;
        case "string":
          kinds.push(2);
          strings.push(value);
          break;
        case "boolean":
          kinds.push(value ? 3 : 4);
          break;
        default:
          if (value === null) {
            kinds.push(0);
          } else {
            kinds.push(5);
            objects.push(value);
          }
      }
    }
    rowLengths.push(length);
  }
  return {
    rowLengths,
    kinds,
    numbers,
    // Each string is followed by \0 so that a lone surrogate at the end of one string
    // cannot form a pair with one at the start of the next when the text is encoded.
    text: strings.join("\0") + "\0",
    textLengths: strings.map((string) => string.length),
    objects,
    rowIsNotArray,
  };
}
