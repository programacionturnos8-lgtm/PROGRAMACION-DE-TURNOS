import React, { useState, useEffect } from 'react';
import { ShiftProvider, useShifts } from './context/ShiftContext';
import { Header } from './components/Header';
import { SearchScreen } from './components/SearchScreen';
import { ResultsScreen } from './components/ResultsScreen';
import { AdminPortalScreen } from './components/AdminPortalScreen';
import { AdminLoginModal } from './components/AdminLoginModal';
import { EquivalenceModal } from './components/EquivalenceModal';
import { ErrorBoundary } from './components/ErrorBoundary';
import { safeSessionGet } from './utils/safeStorage';

function MainAppContent() {
  const { activeQueryResult, clearSearch, googleUser } = useShifts();
  const [portalMode, setPortalMode] = useState<'user' | 'admin'>('user');
  const [isAdminLoginOpen, setIsAdminLoginOpen] = useState(false);
  const [isEquivalenceOpen, setIsEquivalenceOpen] = useState(false);
  const [isAdminAuthenticated, setIsAdminAuthenticated] = useState(false);

  useEffect(() => {
    const isAuthed = safeSessionGet('turnos_admin_auth') === 'true' || !!googleUser;
    setIsAdminAuthenticated(isAuthed);
  }, [googleUser, portalMode]);

  const handleOpenAdmin = () => {
    const isAuthed = safeSessionGet('turnos_admin_auth') === 'true' || !!googleUser;
    if (isAuthed) {
      setPortalMode('admin');
    } else {
      setIsAdminLoginOpen(true);
    }
  };

  const handleAdminLoginSuccess = () => {
    setIsAdminLoginOpen(false);
    setIsAdminAuthenticated(true);
    setPortalMode('admin');
  };

  const handleGoHome = () => {
    clearSearch();
  };

  // VISTA 1: Consola Exclusiva de Administrador (Carga de Excel, Google Drive, Edición de Equivalencias y Personal)
  if (portalMode === 'admin') {
    return (
      <>
        <AdminPortalScreen
          onBackToUserPortal={() => setPortalMode('user')}
          onOpenEquivalences={() => setIsEquivalenceOpen(true)}
        />
        <EquivalenceModal
          isOpen={isEquivalenceOpen}
          onClose={() => setIsEquivalenceOpen(false)}
        />
      </>
    );
  }

  // VISTA 2: Portal Exclusivo del Colaborador (Consulta rápida por cédula y visualización de turnos)
  const activeView = activeQueryResult ? 'results' : 'search';

  return (
    <div className="min-h-screen bg-neutral-50 flex flex-col font-sans">
      <Header
        activeView={activeView}
        onOpenAdmin={handleOpenAdmin}
        onOpenEquivalences={() => setIsEquivalenceOpen(true)}
        onGoHome={handleGoHome}
        isAdminAuthenticated={isAdminAuthenticated}
      />

      <main className="flex-1 flex flex-col">
        {activeQueryResult ? (
          <ResultsScreen
            onBack={handleGoHome}
            onOpenEquivalences={() => setIsEquivalenceOpen(true)}
          />
        ) : (
          <SearchScreen
            onSuccessQuery={() => {}}
            onOpenAdmin={handleOpenAdmin}
          />
        )}
      </main>

      {/* Modal de acceso de administrador */}
      <AdminLoginModal
        isOpen={isAdminLoginOpen}
        onClose={() => setIsAdminLoginOpen(false)}
        onSuccess={handleAdminLoginSuccess}
      />

      {/* Modal de visualización de equivalencias para colaboradores */}
      <EquivalenceModal
        isOpen={isEquivalenceOpen}
        onClose={() => setIsEquivalenceOpen(false)}
        readOnly={true}
      />
    </div>
  );
}

export default function App() {
  return (
    <ErrorBoundary>
      <ShiftProvider>
        <MainAppContent />
      </ShiftProvider>
    </ErrorBoundary>
  );
}
