export type AuthMode = "code" | "password";
export type StorageMode = "browser" | "local";

export interface RuntimeModeInfo {
  authMode: AuthMode;
  storageMode: StorageMode;
  maxUploadMb: number;
}

export const BROWSER_MAX_UPLOAD_MB = 50;
export const LOCAL_MAX_UPLOAD_MB = 50;

export type RuntimeEnv = Record<string, string | undefined>;

export function isBrowserOnlyStorage(
  env: RuntimeEnv = process.env
): boolean {
  return (
    env.VERCEL === "1" ||
    env.STORAGE_MODE?.trim().toLowerCase() === "browser"
  );
}

export function getStorageMode(
  env: RuntimeEnv = process.env
): StorageMode {
  return isBrowserOnlyStorage(env) ? "browser" : "local";
}

export function isAccessCodeConfigured(
  env: RuntimeEnv = process.env
): boolean {
  return Boolean(env.ACCESS_CODE?.trim());
}

export function getAuthMode(
  env: RuntimeEnv = process.env
): AuthMode {
  return isAccessCodeConfigured(env) ? "code" : "password";
}

export function getMaxUploadMb(
  env: RuntimeEnv = process.env
): number {
  return isBrowserOnlyStorage(env)
    ? BROWSER_MAX_UPLOAD_MB
    : LOCAL_MAX_UPLOAD_MB;
}

export function getRuntimeModeInfo(
  env: RuntimeEnv = process.env
): RuntimeModeInfo {
  return {
    authMode: getAuthMode(env),
    storageMode: getStorageMode(env),
    maxUploadMb: getMaxUploadMb(env),
  };
}
