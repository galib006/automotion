import React, { useState, useEffect, useMemo } from 'react';
import { Link } from 'react-router-dom';
import {
  Clock,
  Settings2,
  Pin,
  Eye,
  ExternalLink,
  FolderKanban,
  ChevronRight,
  FileCode2,
  ArrowRight,
} from 'lucide-react';
import { useWorkspace } from '../context/WorkspaceContext';
import { COLOR_MAP } from '../data/initialData';

export default function DashboardHome() {
  const {
    menus,
    automations,
    globalSearch,
    setMenuManagerOpen,
    setPreviewItem,
    togglePin,
  } = useWorkspace();

  const [now, setNow] = useState(new Date());

  useEffect(() => {
    const t = setInterval(() => setNow(new Date()), 30000);
    return () => clearInterval(t);
  }, []);

  const buyerMenus = useMemo(
    () => menus.filter((m) => m.visible && m.type === 'buyer'),
    [menus]
  );

  const pinnedAutomations = useMemo(
    () => automations.filter((a) => a.pinned),
    [automations]
  );

  const filteredAutomations = useMemo(() => {
    const q = globalSearch.trim().toLowerCase();
    if (!q) return automations;
    return automations.filter((item) => {
      const buyer = menus.find((m) => m.id === item.menuId)?.label || '';
      return (
        item.title.toLowerCase().includes(q) ||
        item.category.toLowerCase().includes(q) ||
        item.notes.toLowerCase().includes(q) ||
        buyer.toLowerCase().includes(q)
      );
    });
  }, [automations, globalSearch, menus]);

  const greeting =
    now.getHours() < 12
      ? 'Good Morning'
      : now.getHours() < 17
      ? 'Good Afternoon'
      : 'Good Evening';

  const getMenu = (id) => menus.find((m) => m.id === id);

  return (
    <div className="space-y-8">
      {/* Executive Welcome Hero */}
      <section className="relative overflow-hidden rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 lg:p-10 shadow-xl">
        <div className="relative z-10 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-6">
          <div className="space-y-3 max-w-2xl">
            <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-white/10 border border-white/15 text-xs font-medium text-indigo-200">
              <Clock className="w-3.5 h-3.5" />
              <span>
                {now.toLocaleDateString(undefined, {
                  weekday: 'long',
                  year: 'numeric',
                  month: 'short',
                  day: 'numeric',
                })}{' '}
                •{' '}
                {now.toLocaleTimeString(undefined, {
                  hour: '2-digit',
                  minute: '2-digit',
                })}
              </span>
            </div>

            <h1 className="text-2xl sm:text-3xl lg:text-4xl font-bold tracking-tight">
              {greeting}, Welcome to{' '}
              <span className="text-transparent bg-clip-text bg-gradient-to-r from-indigo-300 to-cyan-300">
                AutoWeb Pro
              </span>
            </h1>

            <p className="text-slate-300 text-sm sm:text-base leading-relaxed">
              Your centralized buyer &amp; automation workspace. Launch poly stickers, hangtags, offset tools, and buyer trackers from one clean dashboard.
            </p>

            <div className="pt-2">
              <button
                onClick={() => setMenuManagerOpen(true)}
                className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl bg-white text-slate-900 hover:bg-indigo-50 text-sm font-semibold transition-colors shadow-sm"
              >
                <Settings2 className="w-4 h-4 text-indigo-600" />
                <span>Customize Menus</span>
              </button>
            </div>
          </div>

          <div className="grid grid-cols-3 gap-3 sm:gap-4 shrink-0">
            <div className="bg-white/10 backdrop-blur-md border border-white/15 rounded-2xl p-4 text-center">
              <div className="text-2xl sm:text-3xl font-bold">{buyerMenus.length}</div>
              <div className="text-xs text-indigo-200 mt-1">Active Buyers</div>
            </div>
            <div className="bg-white/10 backdrop-blur-md border border-white/15 rounded-2xl p-4 text-center">
              <div className="text-2xl sm:text-3xl font-bold text-cyan-300">
                {automations.length}
              </div>
              <div className="text-xs text-indigo-200 mt-1">Total Tools</div>
            </div>
            <div className="bg-white/10 backdrop-blur-md border border-white/15 rounded-2xl p-4 text-center">
              <div className="text-2xl sm:text-3xl font-bold text-amber-300">
                {pinnedAutomations.length}
              </div>
              <div className="text-xs text-indigo-200 mt-1">Pinned Tools</div>
            </div>
          </div>
        </div>
      </section>

      {/* Pinned Tools */}
      {pinnedAutomations.length > 0 && !globalSearch && (
        <section className="space-y-3">
          <h2 className="text-base font-bold text-slate-900 flex items-center gap-2">
            <Pin className="w-4 h-4 text-amber-500" />
            <span>Pinned Quick-Launch Tools</span>
          </h2>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
            {pinnedAutomations.map((item) => {
              const menu = getMenu(item.menuId);
              const badge = (COLOR_MAP[menu?.color] || COLOR_MAP.indigo).badge;
             const isReactTool = Boolean(item.path?.startsWith('/'));
              return (
                <div
                  key={item.id}
                  className="bg-white rounded-2xl border border-slate-200/90 p-4 hover:border-indigo-300 hover:shadow-md transition-all flex flex-col justify-between gap-3"
                >
                  <div>
                    <div className="flex items-center justify-between gap-2 mb-2">
                      <span
                        className={`text-[11px] font-semibold px-2.5 py-0.5 rounded-full border ${badge}`}
                      >
                        {menu?.label || 'General'}
                      </span>
                      <button
                        onClick={() => togglePin(item.id)}
                        className="text-amber-500 hover:text-slate-400 p-1"
                        title="Unpin"
                      >
                        <Pin className="w-3.5 h-3.5 fill-amber-500" />
                      </button>
                    </div>
                    <h3 className="font-semibold text-slate-900 line-clamp-1">
                      {item.title}
                    </h3>
                    {item.notes && (
                      <p className="text-xs text-slate-500 line-clamp-1 mt-1">
                        {item.notes}
                      </p>
                    )}
                  </div>

                  <div className="flex items-center gap-2 pt-2 border-t border-slate-100">
                    <button
                      onClick={() => setPreviewItem(item)}
                      className="flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-1.5 rounded-xl bg-slate-900 hover:bg-indigo-600 text-white text-xs font-semibold transition-colors"
                    >
                      <Eye className="w-3.5 h-3.5" />
                      <span>Preview</span>
                    </button>
                    {isReactTool ? (
                      <Link
                        to={item.path}
                        className="inline-flex items-center justify-center gap-1.5 px-3 py-1.5 rounded-xl bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border border-indigo-200/80 text-xs font-semibold transition-colors"
                      >
                        <span>Open Tool</span>
                        <ArrowRight className="w-3.5 h-3.5" />
                      </Link>
                    ) : (
                      <a
                        href={item.path}
                        target="_blank"
                        rel="noopener noreferrer"
                        className="inline-flex items-center justify-center gap-1.5 px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-semibold transition-colors"
                      >
                        <ExternalLink className="w-3.5 h-3.5" />
                        <span>Launch</span>
                      </a>
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        </section>
      )}

      {/* Buyer Workspaces Grid */}
      {!globalSearch && (
        <section className="space-y-3">
          <div className="flex items-center justify-between">
            <h2 className="text-base font-bold text-slate-900 flex items-center gap-2">
              <FolderKanban className="w-4 h-4 text-indigo-600" />
              <span>Buyer Workspaces</span>
            </h2>
            <button
              onClick={() => setMenuManagerOpen(true)}
              className="text-xs font-semibold text-indigo-600 hover:text-indigo-700"
            >
              Arrange Menus →
            </button>
          </div>

          <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-4 gap-3.5">
            {buyerMenus.map((buyer) => {
              const count = automations.filter((a) => a.menuId === buyer.id).length;
              const col = COLOR_MAP[buyer.color] || COLOR_MAP.indigo;
              return (
                <Link
                  key={buyer.id}
                  to={buyer.path}
                  className="group bg-white rounded-2xl border border-slate-200/90 p-4 hover:border-indigo-300 hover:shadow-md transition-all flex items-center justify-between"
                >
                  <div className="min-w-0">
                    <div className="flex items-center gap-2">
                      <span className={`w-2.5 h-2.5 rounded-full shrink-0 ${col.dot}`} />
                      <span className="font-semibold text-slate-900 truncate group-hover:text-indigo-600 transition-colors">
                        {buyer.label}
                      </span>
                    </div>
                    <div className="text-xs text-slate-500 mt-1.5">
                      {count} {count === 1 ? 'automation' : 'automations'}
                    </div>
                  </div>
                  <ChevronRight className="w-4 h-4 text-slate-400 group-hover:text-indigo-600 group-hover:translate-x-0.5 transition-all shrink-0" />
                </Link>
              );
            })}
          </div>
        </section>
      )}

      {/* Master Directory Table (No File Paths or Edit Icons) */}
      <section className="space-y-3">
        <h2 className="text-base font-bold text-slate-900 flex items-center gap-2">
          <FileCode2 className="w-4 h-4 text-emerald-600" />
          <span>
            {globalSearch
              ? `Search Results (${filteredAutomations.length})`
              : `All Automation Tools (${automations.length})`}
          </span>
        </h2>

        <div className="bg-white rounded-2xl border border-slate-200/90 overflow-hidden shadow-xs">
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="bg-slate-50/80 border-b border-slate-200 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                  <th className="py-3 px-4">Automation Name</th>
                  <th className="py-3 px-4">Buyer Workspace</th>
                  <th className="py-3 px-4 hidden md:table-cell">Category</th>
                  <th className="py-3 px-4 text-right">Action</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-sm">
                {filteredAutomations.map((item) => {
                  const menu = getMenu(item.menuId);
                  const badge = (COLOR_MAP[menu?.color] || COLOR_MAP.indigo).badge;
                  const isReactTool = Boolean(item.path?.startsWith('/'));

                  return (
                    <tr key={item.id} className="hover:bg-slate-50/90">
                      <td className="py-3 px-4">
                        <div className="font-semibold text-slate-900">
                          {item.title}
                        </div>
                        {item.notes && (
                          <div className="text-xs text-slate-500 hidden sm:block">
                            {item.notes}
                          </div>
                        )}
                      </td>
                      <td className="py-3 px-4">
                        <Link
                          to={menu?.path || '/'}
                          className={`text-xs font-semibold px-2.5 py-0.5 rounded-full border ${badge}`}
                        >
                          {menu?.label || 'General'}
                        </Link>
                      </td>
                      <td className="py-3 px-4 hidden md:table-cell">
                        <span className="text-xs font-medium px-2.5 py-0.5 rounded-md bg-slate-100 text-slate-700">
                          {item.category}
                        </span>
                      </td>
                      <td className="py-3 px-4">
                        <div className="flex items-center justify-end gap-1.5">
                          <button
                            onClick={() => setPreviewItem(item)}
                            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-slate-900 hover:bg-indigo-600 text-white text-xs font-semibold transition-colors"
                          >
                            <Eye className="w-3.5 h-3.5" />
                            <span>Preview</span>
                          </button>
                          {isReactTool ? (
                            <Link
                              to={item.path}
                              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-semibold transition-colors"
                            >
                              <span>Open Tool</span>  
                              <ArrowRight className="w-3.5 h-3.5" />
                            </Link>
                          ) : (
                            <a
                              href={item.path}
                              target="_blank"
                              rel="noopener noreferrer"
                              className="p-1.5 rounded-lg text-slate-600 hover:bg-slate-100"
                              title="Open in new tab"
                            >
                              <ExternalLink className="w-4 h-4" />
                            </a>
                          )}
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      </section>
    </div>
  );
}