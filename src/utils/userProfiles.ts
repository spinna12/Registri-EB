/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

export interface UserProfile {
  id: string;
  name: string;
  createdAt: number;
  colorIndex: number;
}

export const MAX_USERS = 5;

export const USER_PALETTES = [
  {
    bg: 'bg-blue-600',
    ring: 'ring-blue-500',
    light: 'bg-blue-50 text-blue-800 border-blue-200',
    badge: 'bg-blue-600 text-white',
    border: 'border-blue-500',
  },
  {
    bg: 'bg-emerald-600',
    ring: 'ring-emerald-500',
    light: 'bg-emerald-50 text-emerald-800 border-emerald-200',
    badge: 'bg-emerald-600 text-white',
    border: 'border-emerald-500',
  },
  {
    bg: 'bg-purple-600',
    ring: 'ring-purple-500',
    light: 'bg-purple-50 text-purple-800 border-purple-200',
    badge: 'bg-purple-600 text-white',
    border: 'border-purple-500',
  },
  {
    bg: 'bg-amber-600',
    ring: 'ring-amber-500',
    light: 'bg-amber-50 text-amber-800 border-amber-200',
    badge: 'bg-amber-600 text-white',
    border: 'border-amber-500',
  },
  {
    bg: 'bg-rose-600',
    ring: 'ring-rose-500',
    light: 'bg-rose-50 text-rose-800 border-rose-200',
    badge: 'bg-rose-600 text-white',
    border: 'border-rose-500',
  },
];

const USERS_LIST_KEY = 'docufill_segreteria_users_v1';
const CURRENT_USER_KEY = 'docufill_segreteria_current_user_id';

const DEFAULT_USERS: UserProfile[] = [
  {
    id: 'user_1',
    name: 'Operatore 1',
    createdAt: Date.now(),
    colorIndex: 0,
  },
];

export function getStoredUsers(): UserProfile[] {
  try {
    const raw = localStorage.getItem(USERS_LIST_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length > 0) {
        return parsed.slice(0, MAX_USERS);
      }
    }
  } catch (err) {
    console.error('Errore lettura lista utenti:', err);
  }
  return DEFAULT_USERS;
}

export function saveStoredUsers(users: UserProfile[]): void {
  try {
    localStorage.setItem(USERS_LIST_KEY, JSON.stringify(users.slice(0, MAX_USERS)));
  } catch (err) {
    console.error('Errore salvataggio lista utenti:', err);
  }
}

export function getCurrentUserId(): string {
  try {
    const saved = localStorage.getItem(CURRENT_USER_KEY);
    if (saved) return saved;
  } catch {
    // ignore
  }
  return 'user_1';
}

export function setCurrentUserId(userId: string): void {
  try {
    localStorage.setItem(CURRENT_USER_KEY, userId);
  } catch {
    // ignore
  }
}

// =============================================================================
// Helper generici di salvataggio/caricamento con isolamento per utente
// =============================================================================

export function getUserStorageItem<T>(userId: string, keySuffix: string, fallback: T): T {
  try {
    const fullKey = `docufill_u_${userId}_${keySuffix}`;
    const raw = localStorage.getItem(fullKey);
    if (raw) {
      return JSON.parse(raw) as T;
    }
  } catch (err) {
    console.error(`Errore lettura storage per utente ${userId} (${keySuffix}):`, err);
  }
  return fallback;
}

export function setUserStorageItem<T>(userId: string, keySuffix: string, value: T): void {
  try {
    const fullKey = `docufill_u_${userId}_${keySuffix}`;
    localStorage.setItem(fullKey, JSON.stringify(value));
  } catch (err) {
    console.error(`Errore scrittura storage per utente ${userId} (${keySuffix}):`, err);
  }
}

export function clearUserData(userId: string): void {
  try {
    const prefix = `docufill_u_${userId}_`;
    const keysToRemove: string[] = [];
    for (let i = 0; i < localStorage.length; i++) {
      const key = localStorage.key(i);
      if (key && key.startsWith(prefix)) {
        keysToRemove.push(key);
      }
    }
    keysToRemove.forEach((k) => localStorage.removeItem(k));
  } catch (err) {
    console.error(`Errore eliminazione dati per utente ${userId}:`, err);
  }
}
