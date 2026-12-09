const BASE64_DATA_URL_SOURCE = /^url\(\s*(["']?)data:[^,]*;base64,([^"')]*)\1\s*\)$/i;

export function decodeBase64FontSource(source: string): Uint8Array<ArrayBuffer> | null {
  const match = BASE64_DATA_URL_SOURCE.exec(source.trim());
  if (!match) return null;
  const binary = atob(match[2]);
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index += 1) bytes[index] = binary.charCodeAt(index);
  return bytes;
}
