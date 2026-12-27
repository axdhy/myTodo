export function readViewHash(hash = location.hash): string {
  try {
    const value = decodeURIComponent(hash.slice(1));
    return value && value.length <= 100 ? value : "myday";
  } catch {
    return "myday";
  }
}
