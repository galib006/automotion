import React from 'react';
import { useLocation } from 'react-router-dom';
import { ArrowLeft, Search, Menu, X, ChevronRight } from 'lucide-react';
import { useWorkspace } from '../context/WorkspaceContext';

export default function Topbar() {
  const location = useLocation();
  const {
    menus,
    previousRouteMenu,
    goBackRoute,
    globalSearch,
    setGlobalSearch,
    setMobileMenuOpen,
  } = useWorkspace();

  const currentMenu =
    menus.find((m) => m.path === location.pathname) || menus[0];

  return (
    <header className="sticky top-0 z-30 h-16 bg-white/90 backdrop-blur-md border-b border-slate-200/80 px-4 sm:px-6 flex items-center justify-between gap-3">
      <div className="flex items-center gap-3 min-w-0">
        <button
          onClick={() => setMobileMenuOpen(true)}
          className="p-2 rounded-xl text-slate-600 hover:bg-slate-100 lg:hidden"
        >
          <Menu className="w-5 h-5" />
        </button>

        {previousRouteMenu && (
          <button
            onClick={goBackRoute}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-full bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border border-indigo-200/80 text-xs font-semibold transition-all shrink-0"
          >
            <ArrowLeft className="w-3.5 h-3.5" />
            <span>Back to {previousRouteMenu.label}</span>
          </button>
        )}

        <div className="hidden md:flex items-center gap-1.5 text-xs text-slate-400 truncate">
          <span>AutoWeb</span>
          <ChevronRight className="w-3.5 h-3.5" />
          <span className="font-semibold text-slate-800 truncate">
            {currentMenu?.label}
          </span>
        </div>
      </div>

      <div className="flex items-center flex-1 max-w-xs justify-end">
        <div className="relative w-full">
          <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="text"
            value={globalSearch}
            onChange={(e) => setGlobalSearch(e.target.value)}
            placeholder="Search buyers or tools..."
            className="w-full pl-9 pr-8 py-1.5 text-sm bg-slate-100/90 border border-slate-200 rounded-xl focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 focus:border-indigo-500 transition-all"
          />
          {globalSearch && (
            <button
              onClick={() => setGlobalSearch('')}
              className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          )}
        </div>
      </div>
    </header>
  );
}