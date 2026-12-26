export function resolvePublicAssetBase(basePath: string, publicOrigin: string): string {
  const origin = new URL(publicOrigin);
  if (!/^https?:$/.test(origin.protocol) || origin.username || origin.password || origin.pathname !== '/' || origin.search || origin.hash) {
    throw new Error('The configured add-in origin is invalid.');
  }
  const base = new URL(basePath, `${origin.origin}/`);
  if (base.origin !== origin.origin || !/^https?:$/.test(base.protocol)) {
    throw new Error('The configured asset base is invalid.');
  }
  return base.href;
}

export function resolvePublicAssetUrl(path: string, basePath: string, publicOrigin: string): string {
  const base = new URL(resolvePublicAssetBase(basePath, publicOrigin));
  const result = new URL(path, base);
  if (result.origin !== base.origin || result.protocol !== base.protocol) {
    throw new Error('The requested asset is outside the add-in origin.');
  }
  return result.href;
}
