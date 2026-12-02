import React, { useMemo } from 'react';
import { NavLink } from 'react-router-dom';
import {
  Home,
  Settings2,
  Sparkles,
  X,
  PanelLeftClose,
  PanelLeftOpen,
} from 'lucide-react';
import { useWorkspace } from '../context/WorkspaceContext';
import { COLOR_MAP, COLOR_KEYS } from '../data/initialData';

export default function Sidebar() {
  const {
    menus,
    automations,
    sidebarCollapsed,
    setSidebarCollapsed,
    mobileMenuOpen,
    setMobileMenuOpen,
    setMenuManagerOpen,
  } = useWorkspace();

  const visibleMenus = useMemo(() => {
    const existingIds = new Set(menus.map((m) => m.id));
    const palette = COLOR_KEYS.filter((k) => k !== 'indigo');

    const autoMenus = [...new Set(automations.map((a) => a.menuId).filter(Boolean))]
      .filter((id) => !existingIds.has(id))
      .map((id, idx) => ({
        id,
        label: id
          .replace(/[-_]+/g, ' ')
          .replace(/\b\w/g, (c) => c.toUpperCase()),
        path: `/buyer/${id}`,
        type: 'buyer',
        color: palette[idx % palette.length] || 'indigo',
        visible: true,
      }));

    return [...menus.filter((m) => m.visible), ...autoMenus];
  }, [menus, automations]);

  return (
    <>
      {mobileMenuOpen && (
        <div
          className="fixed inset-0 z-40 bg-slate-950/60 backdrop-blur-xs lg:hidden"
          onClick={() => setMobileMenuOpen(false)}
        />
      )}

      <aside
        className={`fixed inset-y-0 left-0 z-50 bg-slate-900 text-slate-100 flex flex-col border-r border-slate-800 transition-all duration-200 lg:static ${
          sidebarCollapsed ? 'lg:w-20' : 'lg:w-72'
        } w-72 ${mobileMenuOpen ? 'translate-x-0' : '-translate-x-full lg:translate-x-0'}`}
      >
        <div className="h-16 px-4 flex items-center justify-between border-b border-slate-800/90 shrink-0">
          <NavLink
            to="/"
            onClick={() => setMobileMenuOpen(false)}
            className="flex items-center gap-3 min-w-0"
          >
            <div className="w-9 h-9 rounded-xl bg-gradient-to-br from-indigo-500 to-cyan-500 flex items-center justify-center shadow-lg shadow-indigo-500/25 shrink-0">
              <Sparkles className="w-5 h-5 text-white" />
            </div>
            {!sidebarCollapsed && (
              <div className="truncate">
                <div className="font-bold text-white tracking-tight leading-none">
                  AutoWeb Pro
                </div>
                <div className="text-[11px] text-slate-400 mt-1">
                  Buyer Command Center
                </div>
              </div>
            )}
          </NavLink>

          <button
            onClick={() => setSidebarCollapsed((c) => !c)}
            className="hidden lg:flex p-1.5 rounded-lg text-slate-400 hover:text-white hover:bg-slate-800"
            title={sidebarCollapsed ? 'Expand sidebar' : 'Collapse sidebar'}
          >
            {sidebarCollapsed ? (
              <PanelLeftOpen className="w-4 h-4" />
            ) : (
              <PanelLeftClose className="w-4 h-4" />
            )}
          </button>

          <button
            onClick={() => setMobileMenuOpen(false)}
            className="p-1.5 rounded-lg text-slate-400 hover:text-white hover:bg-slate-800 lg:hidden"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <nav className="flex-1 overflow-y-auto px-3 py-4 space-y-1">
          {!sidebarCollapsed && (
            <div className="px-3 pb-1.5 flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-slate-400">
              <span>Workspaces</span>
              <span>{visibleMenus.length}</span>
            </div>
          )}

          {visibleMenus.map((menu) => {
            const count =
              menu.type === 'home'
                ? automations.length
                : automations.filter((a) => a.menuId === menu.id).length;
            const col = COLOR_MAP[menu.color] || COLOR_MAP.indigo;

            return (
              <NavLink
                key={menu.id}
                to={menu.path}
                end={menu.path === '/'}
                onClick={() => setMobileMenuOpen(false)}
                title={sidebarCollapsed ? menu.label : undefined}
                className={({ isActive }) =>
                  `flex items-center ${
                    sidebarCollapsed ? 'justify-center px-2' : 'justify-between px-3'
                  } py-2.5 rounded-xl text-sm font-medium transition-all ${
                    isActive
                      ? 'bg-indigo-600 text-white shadow-md shadow-indigo-950/50'
                      : 'text-slate-300 hover:bg-slate-800/80 hover:text-white'
                  }`
                }
              >
                {({ isActive }) => (
                  <>
                    <div className="flex items-center gap-3 min-w-0">
                      {menu.type === 'home' ? (
                        <Home
                          className={`w-4 h-4 shrink-0 ${
                            isActive ? 'text-white' : 'text-indigo-400'
                          }`}
                        />
                      ) : (
                        <span
                          className={`w-2.5 h-2.5 rounded-full shrink-0 ${
                            isActive ? 'bg-white' : col.dot
                          }`}
                        />
                      )}
                      {!sidebarCollapsed && (
                        <span className="truncate">{menu.label}</span>
                      )}
                    </div>

                    {!sidebarCollapsed && (
                      <span
                        className={`text-xs px-2 py-0.5 rounded-full font-semibold ${
                          isActive
                            ? 'bg-indigo-500/80 text-white'
                            : 'bg-slate-800 text-slate-400'
                        }`}
                      >
                        {count}
                      </span>
                    )}
                  </>
                )}
              </NavLink>
            );
          })}
        </nav>

        <div className="p-3 border-t border-slate-800/90 shrink-0">
          <button
            onClick={() => setMenuManagerOpen(true)}
            title="Customize Menu"
            className="w-full flex items-center justify-center gap-2 px-3 py-2.5 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-100 text-sm font-medium transition-colors border border-slate-700/70"
          >
            <Settings2 className="w-4 h-4 text-indigo-400 shrink-0" />
            {!sidebarCollapsed && <span>Customize Menu</span>}
          </button>
        </div>
      </aside>
    </>
  );
}