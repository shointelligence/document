/**
 * dom.js
 * 小さなDOM生成ヘルパー。innerHTML を使わずに要素を組み立てます。
 */

/**
 * @param {string} tag
 * @param {Record<string, any>} [attrs] 値が false / null / undefined の属性は付けない
 * @param {...(Node|string)} children
 */
export function el(tag, attrs = {}, ...children) {
  const node = document.createElement(tag);
  for (const [key, value] of Object.entries(attrs)) {
    if (value === null || value === undefined || value === false) continue;
    if (key === "class") node.className = value;
    else if (key === "onclick") node.addEventListener("click", value);
    else if (key === "selected") node.selected = true;
    else node.setAttribute(key, value === true ? "" : String(value));
  }
  for (const child of children) {
    node.append(child instanceof Node ? child : document.createTextNode(String(child)));
  }
  return node;
}
