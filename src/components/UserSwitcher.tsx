/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState } from 'react';
import {
  User,
  Users,
  Check,
  Plus,
  Trash2,
  Edit2,
  X,
  UserCheck,
  ShieldAlert,
} from 'lucide-react';
import {
  UserProfile,
  MAX_USERS,
  USER_PALETTES,
} from '../utils/userProfiles';

interface UserSwitcherProps {
  currentUser: UserProfile;
  users: UserProfile[];
  onSelectUser: (user: UserProfile) => void;
  onAddUser: (name: string) => void;
  onRenameUser: (userId: string, newName: string) => void;
  onDeleteUser: (userId: string) => void;
}

export function UserSwitcher({
  currentUser,
  users,
  onSelectUser,
  onAddUser,
  onRenameUser,
  onDeleteUser,
}: UserSwitcherProps) {
  const [isOpen, setIsOpen] = useState(false);
  const [newUserName, setNewUserName] = useState('');
  const [editingUserId, setEditingUserId] = useState<string | null>(null);
  const [editingName, setEditingName] = useState('');
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const currentPalette = USER_PALETTES[currentUser.colorIndex % USER_PALETTES.length];

  const handleOpenModal = () => {
    setErrorMsg(null);
    setNewUserName('');
    setEditingUserId(null);
    setIsOpen(true);
  };

  const handleCreateUser = (e: React.FormEvent) => {
    e.preventDefault();
    const clean = newUserName.trim();
    if (!clean) {
      setErrorMsg('Inserisci un nome utente valido.');
      return;
    }
    if (users.length >= MAX_USERS) {
      setErrorMsg(`Limite massimo di ${MAX_USERS} utenti raggiunto.`);
      return;
    }
    const alreadyExists = users.some(
      (u) => u.name.toLowerCase() === clean.toLowerCase()
    );
    if (alreadyExists) {
      setErrorMsg(`L'utente "${clean}" esiste già. Scegli un nome diverso.`);
      return;
    }

    onAddUser(clean);
    setNewUserName('');
    setErrorMsg(null);
  };

  const handleStartRename = (u: UserProfile) => {
    setEditingUserId(u.id);
    setEditingName(u.name);
    setErrorMsg(null);
  };

  const handleSaveRename = (userId: string) => {
    const clean = editingName.trim();
    if (!clean) {
      setErrorMsg('Il nome utente non può essere vuoto.');
      return;
    }
    onRenameUser(userId, clean);
    setEditingUserId(null);
    setEditingName('');
    setErrorMsg(null);
  };

  const handleDelete = (u: UserProfile) => {
    if (users.length <= 1) {
      setErrorMsg('Deve rimanere almeno un profilo utente.');
      return;
    }
    if (
      confirm(
        `Sei sicuro di voler eliminare l'utente "${u.name}"? Tutti i suoi dati salvati verranno cancellati.`
      )
    ) {
      onDeleteUser(u.id);
    }
  };

  return (
    <>
      {/* Badge Compatto in Alto a Destra */}
      <div className="flex items-center gap-2">
        <button
          type="button"
          onClick={handleOpenModal}
          className={`flex items-center gap-2.5 px-3 py-1.5 rounded-xl border bg-white shadow-2xs hover:shadow-xs transition-all cursor-pointer ${currentPalette.border}`}
          title="Clicca per cambiare utente o gestire i profili segreteria"
        >
          <div
            className={`w-7 h-7 rounded-lg ${currentPalette.bg} text-white font-black text-xs flex items-center justify-center shrink-0 shadow-2xs`}
          >
            {currentUser.name.charAt(0).toUpperCase()}
          </div>
          <div className="text-left hidden sm:block">
            <div className="text-[10px] uppercase font-bold text-slate-500 tracking-wider">
              Operatore
            </div>
            <div className="text-xs font-black text-slate-900 leading-tight">
              {currentUser.name}
            </div>
          </div>
          <span className="text-[11px] font-semibold text-blue-600 bg-blue-50 px-2 py-0.5 rounded-md border border-blue-200">
            Cambia ({users.length}/{MAX_USERS})
          </span>
        </button>
      </div>

      {/* Modal di Gestione Utenti */}
      {isOpen && (
        <div className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-xs flex items-center justify-center p-4 animate-in fade-in duration-200">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-lg overflow-hidden flex flex-col max-h-[90vh]">
            {/* Header del Modal */}
            <div className="px-5 py-4 bg-slate-50 border-b border-slate-200 flex items-center justify-between">
              <div className="flex items-center gap-2.5">
                <div className="w-9 h-9 rounded-xl bg-blue-100 text-blue-700 flex items-center justify-center shrink-0">
                  <Users className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="text-sm font-extrabold text-slate-900">
                    Chi sta lavorando in segreteria?
                  </h3>
                  <p className="text-xs text-slate-500">
                    {users.length} di {MAX_USERS} profili attivi • Dati salvati separatamente
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setIsOpen(false)}
                className="w-8 h-8 rounded-lg hover:bg-slate-200 text-slate-500 hover:text-slate-800 flex items-center justify-center transition-colors cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {/* Contenuto del Modal */}
            <div className="p-5 space-y-4 overflow-y-auto">
              {errorMsg && (
                <div className="p-3 bg-rose-50 border border-rose-200 text-rose-800 rounded-xl text-xs flex items-center gap-2">
                  <ShieldAlert className="w-4 h-4 shrink-0 text-rose-600" />
                  <span>{errorMsg}</span>
                </div>
              )}

              {/* Spiegazione Rassicurante */}
              <div className="bg-blue-50/70 border border-blue-200 rounded-xl p-3 text-xs text-blue-900 leading-relaxed">
                💡 <strong>Come funziona:</strong> Ogni operatore ha la propria memoria indipendente.
                Se inserisci azienda, codice piano, orari o allievi, la piattaforma li ricorderà per il tuo nome utente anche quando riapri il browser.
              </div>

              {/* Lista Utenti Esistenti */}
              <div className="space-y-2">
                <div className="text-[11px] font-bold text-slate-500 uppercase tracking-wider">
                  Seleziona il tuo profilo
                </div>

                <div className="grid grid-cols-1 gap-2">
                  {users.map((u) => {
                    const palette = USER_PALETTES[u.colorIndex % USER_PALETTES.length];
                    const isActive = u.id === currentUser.id;
                    const isEditing = editingUserId === u.id;

                    return (
                      <div
                        key={u.id}
                        className={`p-3 rounded-xl border-2 transition-all flex items-center justify-between gap-3 ${
                          isActive
                            ? 'bg-blue-50/70 border-blue-500 shadow-2xs'
                            : 'bg-white border-slate-200 hover:border-slate-300'
                        }`}
                      >
                        <div className="flex items-center gap-3 flex-1 min-w-0">
                          <div
                            className={`w-9 h-9 rounded-xl ${palette.bg} text-white font-black text-sm flex items-center justify-center shrink-0 shadow-2xs`}
                          >
                            {u.name.charAt(0).toUpperCase()}
                          </div>

                          {isEditing ? (
                            <div className="flex items-center gap-1.5 flex-1">
                              <input
                                type="text"
                                value={editingName}
                                onChange={(e) => setEditingName(e.target.value)}
                                className="px-2.5 py-1 text-xs font-bold border border-blue-400 rounded-lg focus:outline-hidden focus:ring-2 focus:ring-blue-500 w-full"
                                autoFocus
                              />
                              <button
                                type="button"
                                onClick={() => handleSaveRename(u.id)}
                                className="px-2.5 py-1 bg-blue-600 text-white rounded-lg text-xs font-bold hover:bg-blue-700 cursor-pointer"
                              >
                                Salva
                              </button>
                              <button
                                type="button"
                                onClick={() => setEditingUserId(null)}
                                className="px-2 py-1 bg-slate-200 text-slate-700 rounded-lg text-xs font-semibold hover:bg-slate-300 cursor-pointer"
                              >
                                Annulla
                              </button>
                            </div>
                          ) : (
                            <div className="truncate">
                              <div className="text-xs font-black text-slate-900 flex items-center gap-1.5">
                                <span>{u.name}</span>
                                {isActive && (
                                  <span className="text-[10px] font-bold text-blue-700 bg-blue-100 px-2 py-0.5 rounded-full border border-blue-300">
                                    In uso
                                  </span>
                                )}
                              </div>
                              <div className="text-[11px] text-slate-500">
                                Memoria dati separata
                              </div>
                            </div>
                          )}
                        </div>

                        {!isEditing && (
                          <div className="flex items-center gap-1.5 shrink-0">
                            {isActive ? (
                              <div className="inline-flex items-center gap-1 px-3 py-1.5 bg-blue-600 text-white text-xs font-bold rounded-lg shadow-2xs">
                                <Check className="w-3.5 h-3.5" />
                                <span>Attivo</span>
                              </div>
                            ) : (
                              <button
                                type="button"
                                onClick={() => {
                                  onSelectUser(u);
                                  setIsOpen(false);
                                }}
                                className="inline-flex items-center gap-1 px-3 py-1.5 bg-slate-100 hover:bg-blue-600 text-slate-700 hover:text-white text-xs font-bold rounded-lg transition-colors cursor-pointer"
                              >
                                <UserCheck className="w-3.5 h-3.5" />
                                <span>Accedi</span>
                              </button>
                            )}

                            <button
                              type="button"
                              onClick={() => handleStartRename(u)}
                              className="p-1.5 text-slate-400 hover:text-slate-700 hover:bg-slate-100 rounded-lg transition-colors cursor-pointer"
                              title="Rinomina utente"
                            >
                              <Edit2 className="w-3.5 h-3.5" />
                            </button>

                            {users.length > 1 && (
                              <button
                                type="button"
                                onClick={() => handleDelete(u)}
                                className="p-1.5 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-lg transition-colors cursor-pointer"
                                title="Elimina utente e i suoi dati salvati"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            )}
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              </div>

              {/* Sezione Aggiungi Nuovo Utente (fino a 5) */}
              <div className="pt-3 border-t border-slate-200">
                <div className="flex items-center justify-between mb-2">
                  <span className="text-[11px] font-bold text-slate-500 uppercase tracking-wider">
                    Aggiungi nuovo operatore
                  </span>
                  <span className="text-xs font-bold text-slate-600">
                    {users.length} / {MAX_USERS}
                  </span>
                </div>

                {users.length < MAX_USERS ? (
                  <form onSubmit={handleCreateUser} className="flex gap-2">
                    <div className="relative flex-1">
                      <User className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
                      <input
                        type="text"
                        value={newUserName}
                        onChange={(e) => setNewUserName(e.target.value)}
                        placeholder="Es. Francesca, Marco..."
                        className="w-full pl-9 pr-3 py-2 text-xs font-medium border border-slate-300 rounded-xl focus:ring-2 focus:ring-blue-500 focus:border-blue-500"
                        maxLength={30}
                      />
                    </div>
                    <button
                      type="submit"
                      disabled={!newUserName.trim()}
                      className="inline-flex items-center gap-1.5 px-4 py-2 bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white text-xs font-bold rounded-xl shadow-2xs transition-colors cursor-pointer"
                    >
                      <Plus className="w-4 h-4" />
                      <span>Aggiungi</span>
                    </button>
                  </form>
                ) : (
                  <div className="p-3 bg-amber-50 border border-amber-200 rounded-xl text-xs text-amber-800">
                    🔒 Raggiunto il limite massimo di 5 operatori. Per aggiungerne uno nuovo, puoi eliminare o rinominare uno di quelli esistenti.
                  </div>
                )}
              </div>
            </div>

            {/* Footer Modal */}
            <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex justify-end">
              <button
                type="button"
                onClick={() => setIsOpen(false)}
                className="px-4 py-2 bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 rounded-xl text-xs font-bold transition-colors cursor-pointer"
              >
                Chiudi
              </button>
            </div>
          </div>
        </div>
      )}
    </>
  );
}
