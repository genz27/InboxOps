import React, { useEffect } from 'react';
import { BrowserRouter, Navigate, Route, Routes } from 'react-router-dom';
import MainLayout from './layouts/MainLayout';
import Login from './pages/Login';
import { FeedbackProvider } from './components/Feedback';
import { getAuthMe } from './lib/api';
import { useAppStore } from './store/useAppStore';

const Workspace = React.lazy(() => import('./pages/Workspace'));
const Accounts = React.lazy(() => import('./pages/Accounts'));

function AuthBootstrap() {
  const authReady = useAppStore((state) => state.authReady);
  const setAuthState = useAppStore((state) => state.setAuthState);

  useEffect(() => {
    let cancelled = false;

    void (async () => {
      try {
        const payload = await getAuthMe();
        if (!cancelled) {
          setAuthState(payload.authenticated, payload.username);
        }
      } catch {
        if (!cancelled) {
          setAuthState(false, null);
        }
      }
    })();

    return () => {
      cancelled = true;
    };
  }, [setAuthState]);

  if (!authReady) {
    return (
      <div className="flex min-h-[100dvh] items-center justify-center bg-black text-sm text-white/45">
        正在初始化前端...
      </div>
    );
  }

  return (
    <React.Suspense fallback={<div role="status" className="grid min-h-dvh place-content-center text-sm text-white/65">加载中…</div>}>
      <Routes>
        <Route path="/login" element={<Login />} />
        <Route element={<MainLayout />}>
          <Route path="/" element={<Workspace />} />
          <Route path="/accounts" element={<Accounts />} />
        </Route>
        <Route path="*" element={<Navigate to="/" replace />} />
      </Routes>
    </React.Suspense>
  );
}

export default function App() {
  return (
    <BrowserRouter>
      <FeedbackProvider>
        <AuthBootstrap />
      </FeedbackProvider>
    </BrowserRouter>
  );
}
