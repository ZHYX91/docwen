// Validate the authored link without rewriting it or invoking host protocol handlers.
export function isMarkdownNavigation(value: string): boolean {
  if (!value || value.length > 8192 || [...value].length > 4096 ||
      /[\u0000-\u0020\u007f\\\ud800-\udfff]/u.test(value)) return false;
  try {
    if (/[\u0000-\u001f\u007f\\]/u.test(decodeURIComponent(value))) return false;
    if (/^obsidian:\/\/open\?/iu.test(value)) {
      if (value.includes("#")) return false;
      const pairs = value.slice(value.indexOf("?") + 1).split("&");
      if (pairs.length !== 2) return false;
      const fields = new Map<string, string>();
      for (const pair of pairs) {
        const separator = pair.indexOf("=");
        if (separator < 1) return false;
        const decode = (part: string) => decodeURIComponent(part.replace(/\+/gu, " "));
        fields.set(decode(pair.slice(0, separator)), decode(pair.slice(separator + 1)));
      }
      const vault = fields.get("vault");
      const path = fields.get("file")?.split("#", 1)[0];
      const safe = (part: string) => !!part.trim() && part !== "." && part !== "..";
      return !!vault && !vault.includes("/") && safe(vault) && !!path &&
        !/^[a-z][a-z0-9+.-]*:/iu.test(path) && path.split("/").every(safe);
    }
    if (/^mailto:[^/?#]/iu.test(value)) return true;
    const authority = /^https?:\/\/([^/?#]+)/iu.exec(value)?.[1];
    if (!authority || authority.includes("@")) return false;
    const host = /^(?:[^:[\]]+|\[[0-9a-f:.]+\])(?::([0-9]+))?$/iu.exec(authority);
    if (!host || (host[1] && (Number(host[1]) === 0 || Number(host[1]) > 65535))) return false;
    // Only bracketed IPv6 literals need the URL parser's address grammar.
    if (authority.startsWith("[")) new URL("https://" + authority);
    return true;
  } catch {
    return false;
  }
}
