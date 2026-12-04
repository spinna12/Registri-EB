import React, { useState, useEffect } from 'react';
import {
  FileText,
  BookOpen,
  Layers,
  FileCheck2,
  CheckCircle2,
  ArrowRight,
} from 'lucide-react';
import { FadDeclarationsView } from './components/FadDeclarationsView';
import { RegisterCourseView } from './components/RegisterCourseView';
import { IndividualRegisterView } from './components/IndividualRegisterView';
import { InteraziendaleRegisterView } from './components/InteraziendaleRegisterView';
import { UserSwitcher } from './components/UserSwitcher';
import {
  UserProfile,
  MAX_USERS,
  getStoredUsers,
  saveStoredUsers,
  getCurrentUserId,
  setCurrentUserId,
  getUserStorageItem,
  setUserStorageItem,
  clearUserData,
} from './utils/userProfiles';

type SectionType = 'interaziendale' | 'registro' | 'individuale' | 'fad';

interface DocumentOption {
  id: SectionType;
  title: string;
  badge: string;
  badgeColor: string;
  description: string;
  features: string[];
  icon: React.ComponentType<{ className?: string }>;
}

const DOCUMENT_OPTIONS: DocumentOption[] = [
  {
    id: 'interaziendale',
    title: 'Registro Individuale Interaziendale',
    badge: 'Consigliato • 2 Pagine',
    badgeColor: 'bg-emerald-100 text-emerald-800 border-emerald-300',
    description: 'Foglio firma (Pag. 1) + Dichiarazione sostitutiva compilata da Codice Fiscale (Pag. 2).',
    features: ['Scarica file singolo o archivio ZIP con 1 file per ogni allievo', 'Decodifica automatica CF per data e luogo nascita'],
    icon: FileCheck2,
  },
  {
    id: 'registro',
    title: 'Registro Presenze Corso d\'Aula',
    badge: 'Collettivo • Aula',
    badgeColor: 'bg-blue-100 text-blue-800 border-blue-300',
    description: 'Registro presenze d\'aula collettivo con fogli firma giornalieri, orari, materie e docenti.',
    features: ['Fogli firma giornalieri mattina/pomeriggio', 'Elenco numerato e procedura compilazione'],
    icon: BookOpen,
  },
  {
    id: 'individuale',
    title: 'Registro Foglio Firma Individuale',
    badge: '1 Pagina • Telepresenza / Aula',
    badgeColor: 'bg-purple-100 text-purple-800 border-purple-300',
    description: 'Foglio firma individuale singolo per ciascun allievo con timbro e firma laterale.',
    features: ['Tabella orari e presenze individuali', 'Compatibile telepresenza o presenza'],
    icon: Layers,
  },
  {
    id: 'fad',
    title: 'Dichiarazioni FAD Autoapprendimento',
    badge: 'FAD Asincrono',
    badgeColor: 'bg-amber-100 text-amber-800 border-amber-300',
    description: 'Attestazione singola per corsi in autoapprendimento con decodifica Codice Fiscale.',
    features: ['Calcolo automatico anagrafica da CF', 'Generazione certificazione individuale'],
    icon: FileText,
  },
];

export default function App() {
  const [users, setUsers] = useState<UserProfile[]>(getStoredUsers);
  const [currentUserId, setCurrentUserIdState] = useState<string>(() => {
    const saved = getCurrentUserId();
    const stored = getStoredUsers();
    return stored.some(u => u.id === saved) ? saved : (stored[0]?.id || 'user_1');
  });

  const currentUser = users.find(u => u.id === currentUserId) || users[0] || {
    id: 'user_1',
    name: 'Operatore 1',
    createdAt: Date.now(),
    colorIndex: 0,
  };

  const [activeSection, setActiveSection] = useState<SectionType>(() => {
    return getUserStorageItem<SectionType>(currentUserId, 'active_section', 'interaziendale');
  });

  // Notifica cambio utente
  const [userNotification, setUserNotification] = useState<string | null>(null);

  const showUserNotice = (text: string) => {
    setUserNotification(text);
    setTimeout(() => setUserNotification(null), 3000);
  };

  // Cambio utente attivo
  const handleSelectUser = (user: UserProfile) => {
    setCurrentUserIdState(user.id);
    setCurrentUserId(user.id);
    const section = getUserStorageItem<SectionType>(user.id, 'active_section', 'interaziendale');
    setActiveSection(section);
    showUserNotice(`Accesso effettuato: stai lavorando come "${user.name}". Dati salvati caricati!`);
  };

  // Cambio tipologia documento
  const handleChangeSection = (section: SectionType) => {
    setActiveSection(section);
    setUserStorageItem(currentUserId, 'active_section', section);
  };

  // Aggiungi nuovo utente (fino a 5)
  const handleAddUser = (name: string) => {
    if (users.length >= MAX_USERS) return;
    const newId = `user_${Date.now()}`;
    const newProfile: UserProfile = {
      id: newId,
      name: name.trim(),
      createdAt: Date.now(),
      colorIndex: users.length % 5,
    };
    const updated = [...users, newProfile];
    setUsers(updated);
    saveStoredUsers(updated);
    handleSelectUser(newProfile);
  };

  // Rinomina utente
  const handleRenameUser = (userId: string, newName: string) => {
    const updated = users.map(u => u.id === userId ? { ...u, name: newName.trim() } : u);
    setUsers(updated);
    saveStoredUsers(updated);
    showUserNotice(`Profilo rinominato in "${newName.trim()}".`);
  };

  // Elimina utente
  const handleDeleteUser = (userId: string) => {
    if (users.length <= 1) return;
    const deletedName = users.find(u => u.id === userId)?.name || '';
    const updated = users.filter(u => u.id !== userId);
    setUsers(updated);
    saveStoredUsers(updated);
    clearUserData(userId);
    showUserNotice(`Profilo "${deletedName}" eliminato.`);
    if (currentUserId === userId) {
      handleSelectUser(updated[0]);
    }
  };

  return (
    <div className="min-h-screen bg-slate-100 flex flex-col text-slate-800 font-sans relative py-3 sm:py-5">
      {/* Toast Notifica Cambio Utente */}
      {userNotification && (
        <div className="fixed top-3 right-4 z-50 flex items-center gap-2 bg-slate-900 text-emerald-300 px-4 py-2.5 rounded-xl shadow-2xl text-xs font-bold animate-in fade-in slide-in-from-top-2 duration-200 border border-slate-700">
          <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
          <span>{userNotification}</span>
        </div>
      )}

      {/* Intestazione minimale con Selettore Operatore Segreteria */}
      <div className="max-w-7xl mx-auto px-4 w-full flex items-center justify-between gap-3 mb-3">
        <div className="flex items-center gap-2.5">
          <div className="w-8 h-8 rounded-xl bg-blue-600 text-white flex items-center justify-center font-black text-xs shadow-xs">
            DF
          </div>
          <div>
            <h1 className="text-xs sm:text-sm font-extrabold text-slate-900 leading-tight">
              Piattaforma Segreteria
            </h1>
            <p className="text-[10px] sm:text-[11px] text-slate-500">
              Registri Formativi Ebilog & Dichiarazioni
            </p>
          </div>
        </div>

        <UserSwitcher
          currentUser={currentUser}
          users={users}
          onSelectUser={handleSelectUser}
          onAddUser={handleAddUser}
          onRenameUser={handleRenameUser}
          onDeleteUser={handleDeleteUser}
        />
      </div>

      {/* Area Principale */}
      <main className="max-w-7xl mx-auto px-4 w-full flex-1 space-y-4">
        
        {/* ========================================================================= */}
        {/* PASSO 1: SCELTA DEL TIPO DI DOCUMENTO (IN PRIMO PIANO ASSOLUTO)           */}
        {/* ========================================================================= */}
        <section className="bg-white rounded-2xl border border-slate-200 shadow-xs p-4 sm:p-5 space-y-3.5">
          <div className="flex items-center gap-2.5">
            <span className="w-7 h-7 rounded-full bg-blue-600 text-white font-black text-xs flex items-center justify-center shrink-0 shadow-xs">
              1
            </span>
            <div>
              <h2 className="text-sm sm:text-base font-extrabold text-slate-900 leading-tight">
                Passo 1: Scegli che tipo di documento devi preparare
              </h2>
              <p className="text-xs text-slate-500">
                Clicca sul riquadro corrispondente al tipo di registro o attestazione di cui hai bisogno
              </p>
            </div>
          </div>

          {/* Griglia a 4 Grandi Schede Visuali */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
            {DOCUMENT_OPTIONS.map((doc) => {
              const Icon = doc.icon;
              const isSelected = doc.id === activeSection;

              return (
                <button
                  key={doc.id}
                  type="button"
                  onClick={() => handleChangeSection(doc.id)}
                  className={`text-left p-3.5 rounded-xl border-2 transition-all cursor-pointer relative flex flex-col justify-between gap-3 ${
                    isSelected
                      ? 'border-blue-600 bg-blue-50/60 shadow-xs ring-2 ring-blue-500/20'
                      : 'border-slate-200 bg-white hover:border-slate-300 hover:bg-slate-50/70'
                  }`}
                >
                  <div className="space-y-2">
                    <div className="flex items-center justify-between gap-2">
                      <div
                        className={`w-8 h-8 rounded-lg flex items-center justify-center shrink-0 border ${
                          isSelected
                            ? 'bg-blue-600 text-white border-blue-600'
                            : 'bg-slate-100 text-slate-700 border-slate-200'
                        }`}
                      >
                        <Icon className="w-4 h-4" />
                      </div>

                      <span
                        className={`text-[10px] font-bold px-2 py-0.5 rounded-full border ${
                          isSelected ? 'bg-blue-600 text-white border-blue-600' : doc.badgeColor
                        }`}
                      >
                        {isSelected ? '✓ Selezionato' : doc.badge}
                      </span>
                    </div>

                    <div>
                      <h3
                        className={`text-xs font-bold leading-snug ${
                          isSelected ? 'text-blue-900' : 'text-slate-900'
                        }`}
                      >
                        {doc.title}
                      </h3>
                      <p className="text-[11px] text-slate-500 mt-1 line-clamp-2 leading-relaxed">
                        {doc.description}
                      </p>
                    </div>
                  </div>

                  <div className="pt-2 border-t border-slate-200/80 flex items-center justify-between text-[11px]">
                    <span className={isSelected ? 'font-bold text-blue-700' : 'text-slate-400'}>
                      {isSelected ? 'Pronto per compilazione' : 'Clicca per scegliere'}
                    </span>
                    <ArrowRight
                      className={`w-3.5 h-3.5 ${
                        isSelected ? 'text-blue-700 transform translate-x-0.5' : 'text-slate-300'
                      }`}
                    />
                  </div>
                </button>
              );
            })}
          </div>

          {/* Stepper Progression Bar Rassicurante */}
          <div className="pt-2 flex items-center gap-2 flex-wrap text-xs text-slate-600 bg-slate-50 p-2.5 rounded-xl border border-slate-200">
            <span className="font-bold text-slate-700">Guida rapida:</span>
            <span className="inline-flex items-center gap-1 font-semibold text-emerald-700">
              <CheckCircle2 className="w-3.5 h-3.5" /> 1. Documento scelto
            </span>
            <span className="text-slate-300">➔</span>
            <span className="inline-flex items-center gap-1 font-bold text-blue-700 bg-blue-100/70 px-2 py-0.5 rounded-md">
              2. Incolla dati da Excel
            </span>
            <span className="text-slate-300">➔</span>
            <span className="inline-flex items-center gap-1 text-slate-500">
              3. Scarica i file Word (.docx)
            </span>
          </div>
        </section>

        {/* ========================================================================= */}
        {/* CONTENUTO DEL MODULO SELEZIONATO                                          */}
        {/* ========================================================================= */}
        {activeSection === 'interaziendale' ? (
          <InteraziendaleRegisterView userId={currentUserId} />
        ) : activeSection === 'registro' ? (
          <RegisterCourseView userId={currentUserId} />
        ) : activeSection === 'individuale' ? (
          <IndividualRegisterView userId={currentUserId} />
        ) : (
          <FadDeclarationsView userId={currentUserId} />
        )}

      </main>
    </div>
  );
}
