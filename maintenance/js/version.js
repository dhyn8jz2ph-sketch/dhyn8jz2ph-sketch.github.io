/**
 * Single source of truth for the site version.
 * 1.0 first installable site.
 * 1.2 forklift and granulator compliance planners.
 * 1.4 staff list and the new icon.
 * 1.5 this release: the version is shown in the app.
 * The backup file's own "version" field stays 1. That number is the file shape, not this app version.
 */
export const APP_VERSION = "1.5";
export const APP_RELEASED = "3 Dec 2026";
export const VERSION_LABEL = `Version ${APP_VERSION} · ${APP_RELEASED}`;
/** Bump when the cached files change. v4 was the staff and icon release. */
export const CACHE_NAME = "cp-maintenance-v5";
