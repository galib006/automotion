import React from 'react';
import { Routes, Route, Navigate } from 'react-router-dom';
import Sidebar from './components/Sidebar';
import Topbar from './components/Topbar';
import Modals from './components/Modals';
import DashboardHome from './pages/DashboardHome';
import BuyerWorkspace from './pages/BuyerWorkspace';
import { REGISTERED_ROUTES } from './tools';

export default function App() {
  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 flex font-sans antialiased">
      <Sidebar />

      <div className="flex-1 flex flex-col min-w-0">
        <Topbar />

        <main className="flex-1 p-4 sm:p-6 lg:p-8 max-w-7xl w-full mx-auto">
          <Routes>
            <Route path="/" element={<DashboardHome />} />
            <Route path="/buyer/:buyerId" element={<BuyerWorkspace />} />
            {REGISTERED_ROUTES.map(({ path, Component }) => (
              <Route key={path} path={path} element={<Component />} />
            ))}
            <Route path="*" element={<Navigate to="/" replace />} />
          </Routes>
        </main>
      </div>

      <Modals />
    </div>
  );
}