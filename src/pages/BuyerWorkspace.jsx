import React, { useState, useMemo } from 'react';
import { useParams, Navigate, Link } from 'react-router-dom';
import {
  Pin,
  PinOff,
  Eye,
  ExternalLink,
  FolderOpen,
  ArrowRight,
} from 'lucide-react';
import { useWorkspace } from '../context/WorkspaceContext';
import { COLOR_MAP } from '../data/initialData';

export default function BuyerWorkspace() {
  const { buyerId } = useParams();
  const {
    menus,
    automations,
    globalSearch,
    setPreviewItem,
    togglePin,
  } = useWorkspace();

  const [categoryFilter, setCategoryFilter] = useState('All');

  const buyerMenu = menus.find((m) => m.id === buyerId && m.type === 'buyer');

  const buyerItems = useMemo(() => {
    const list = automations.filter((a) => a.menuId === buyerId);
    const q = globalSearch.trim().toLowerCase();
    return list.filter((item) => {
      const matchCat = categoryFilter === 'All' || item.category === categoryFilter;
      const matchSearch =
        !q ||
        item.title.toLowerCase().includes(q) ||
        item.category.toLowerCase().includes(q) ||
        item.notes.toLowerCase().includes(q);
      return matchCat && matchSearch;
    });
  }, [automations, buyerId, categoryFilter, globalSearch]);

  const categories = useMemo(() => {
    const set = new Set(
      automations.filter((a) => a.menuId === buyerId).map((a) => a.category)
    );
    return ['All', ...Array.from(set)];
  }, [automations, buyerId]);

  if (!buyerMenu) {
    return <Navigate to="/" replace />;
  }

  const col = COLOR_MAP[buyerMenu.color] || COLOR_MAP.indigo;

  return (
    <div className="space-y-6">
      <div className="bg-white rounded-3xl border border-slate-200/90 p-6 sm:p-8 shadow-xs">
        <div className="flex items-center gap-2.5">
          <span className={`w-3.5 h-3.5 rounded-full ${col.dot}`} />
          <h1 className="text-2xl sm:text-3xl font-bold text-slate-900">
            {buyerMenu.label}
          </h1>
        </div>
        <p className="text-sm text-slate-500 mt-1">
          Dedicated automation workspace for{' '}
          <span className="font-semibold text-slate-700">{buyerMenu.label}</span>.
        </p>
      </div>

      {categories.length > 1 && (
        <div className="flex flex-wrap items-center gap-2">
          {categories.map((cat) => (
            <button
              key={cat}
              onClick={() => setCategoryFilter(cat)}
              className={`px-3.5 py-1.5 rounded-full text-xs font-semibold transition-all ${
                categoryFilter === cat
                  ? 'bg-slate-900 text-white'
                  : 'bg-white text-slate-600 border border-slate-200 hover:bg-slate-100'
              }`}
            >
              {cat}
            </button>
          ))}
        </div>
      )}

      {buyerItems.length === 0 ? (
        <div className="bg-white rounded-3xl border border-dashed border-slate-300 p-12 text-center space-y-3">
          <FolderOpen className="w-10 h-10 text-slate-400 mx-auto" />
          <h3 className="font-semibold text-slate-900">No tools available</h3>
          <p className="text-sm text-slate-500">
            No automation tools match your current filter.
          </p>
        </div>
      ) : (
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-5">
          {buyerItems.map((item) => {
            const isReactTool = item.path.startsWith('/');
            return (
              <div
                key={item.id}
                className="bg-white rounded-2xl border border-slate-200/90 p-5 hover:border-indigo-300 hover:shadow-lg transition-all flex flex-col justify-between gap-4"
              >
                <div className="space-y-2">
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-xs font-semibold px-2.5 py-0.5 rounded-md bg-indigo-50 text-indigo-700 border border-indigo-100">
                      {item.category}
                    </span>
                    <button
                      onClick={() => togglePin(item.id)}
                      className={`p-1.5 rounded-lg transition-colors ${
                        item.pinned
                          ? 'text-amber-500 bg-amber-50'
                          : 'text-slate-400 hover:bg-slate-100'
                      }`}
                      title={item.pinned ? 'Unpin from Home' : 'Pin to Home'}
                    >
                      {item.pinned ? (
                        <Pin className="w-4 h-4 fill-amber-500" />
                      ) : (
                        <PinOff className="w-4 h-4" />
                      )}
                    </button>
                  </div>

                  <h3 className="text-lg font-bold text-slate-900">
                    {item.title}
                  </h3>
                  {item.notes && (
                    <p className="text-xs text-slate-500 leading-relaxed">
                      {item.notes}
                    </p>
                  )}
                </div>

                <div className="flex items-center gap-2 pt-3 border-t border-slate-100">
                  <button
                    onClick={() => setPreviewItem(item)}
                    className="flex-1 inline-flex items-center justify-center gap-1.5 px-3.5 py-2 rounded-xl bg-slate-900 hover:bg-indigo-600 text-white text-xs font-semibold transition-colors"
                  >
                    <Eye className="w-4 h-4" />
                    <span>Preview</span>
                  </button>
                  {isReactTool ? (
                    <Link
                      to={item.path}
                      className="inline-flex items-center justify-center gap-1.5 px-3.5 py-2 rounded-xl bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border border-indigo-200/80 text-xs font-semibold transition-colors"
                    >
                      <span>Open Tool</span>
                      <ArrowRight className="w-3.5 h-3.5" />
                    </Link>
                  ) : (
                    <a
                      href={item.path}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="inline-flex items-center justify-center gap-1.5 px-3.5 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-800 text-xs font-semibold transition-colors"
                    >
                      <ExternalLink className="w-4 h-4" />
                      <span>New Tab</span>
                    </a>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}