/**
 * Single source of truth for the site version.
 * 1.0 first installable site.
 * 1.2 forklift and granulator compliance planners.
 * 1.4 staff list and the new icon.
 * 1.5 the version is shown in the app.
 * 1.6 add, edit, archive and delete for machines, people and routines, plus search, hour readings, defects and photos.
 * 1.7 skip or delete an overdue or due routine.
 * The backup file's own "version" field stays 1. That number is the file shape, not this app version.
 */
export const APP_VERSION = "1.7";
export const APP_RELEASED = "16 Dec 2026";
export const VERSION_LABEL = `Version ${APP_VERSION} · ${APP_RELEASED}`;
/** Bump when the cached files change. v6 was editing tools and photos. */
export const CACHE_NAME = "cp-maintenance-v7";
