import React from 'react';
import { Link } from 'react-router-dom';
import {
  X,
  ExternalLink,
  Undo2,
  RotateCcw,
  ArrowUp,
  ArrowDown,
  Eye,
  EyeOff,
  Maximize2,
} from 'lucide-react';
import { useWorkspace } from '../context/WorkspaceContext';
import { COLOR_MAP } from '../data/initialData';
import { REACT_TOOLS } from '../tools';

export default function Modals() {
  const {
    menus,
    menuHistoryStack,
    undoMenuChange,
    resetMenusToDefault,
    moveMenu,
    toggleMenuVisibility,
    previewItem,
    setPreviewItem,
    menuManagerOpen,
    setMenuManagerOpen,
  } = useWorkspace();

  const ActiveReactTool = previewItem ? REACT_TOOLS[previewItem.path] : null;

  return (
    <>
      {/* 1. In-App Quick Preview Modal (Supports both React Tools & HTML Files) */}
      {previewItem && (
        <div className="fixed inset-0 z-50 bg-slate-950/75 backdrop-blur-xs flex items-center justify-center p-3 sm:p-6">
          <div className="bg-slate-50 w-full max-w-6xl h-[90vh] rounded-3xl shadow-2xl flex flex-col overflow-hidden border border-slate-200">
            <div className="px-5 py-3.5 bg-slate-900 text-white flex items-center justify-between gap-4 shrink-0">
              <div className="flex items-center gap-2.5 min-w-0">
                <span className="px-2.5 py-0.5 rounded-full bg-indigo-500/20 border border-indigo-400/30 text-[11px] font-semibold text-indigo-200">
                  Quick Preview
                </span>
                <h3 className="font-bold truncate">{previewItem.title}</h3>
              </div>

              <div className="flex items-center gap-2 shrink-0">
                {ActiveReactTool ? (
                  <Link
                    to={previewItem.path}
                    onClick={() => setPreviewItem(null)}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-indigo-600 hover:bg-indigo-500 text-white text-xs font-semibold transition-colors"
                  >
                    <Maximize2 className="w-3.5 h-3.5" />
                    <span>Open Full Page</span>
                  </Link>
                ) : (
                  <a
                    href={previewItem.path}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-indigo-600 hover:bg-indigo-500 text-white text-xs font-semibold transition-colors"
                  >
                    <ExternalLink className="w-3.5 h-3.5" />
                    <span>Full Tab</span>
                  </a>
                )}
                <button
                  onClick={() => setPreviewItem(null)}
                  className="p-2 rounded-xl bg-slate-800 hover:bg-slate-700 text-slate-300 hover:text-white"
                >
                  <X className="w-5 h-5" />
                </button>
              </div>
            </div>

            {ActiveReactTool ? (
              <div className="flex-1 overflow-y-auto p-4 sm:p-6">
                <ActiveReactTool />
              </div>
            ) : (
              <iframe
                src={previewItem.path}
                title={previewItem.title}
                className="flex-1 w-full border-0 bg-white"
              />
            )}
          </div>
        </div>
      )}

      {/* 2. Menu Order & Visibility Customizer */}
      {menuManagerOpen && (
        <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white w-full max-w-lg max-h-[85vh] rounded-3xl shadow-2xl flex flex-col overflow-hidden">
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h2 className="text-lg font-bold text-slate-900">
                  Arrange Navigation Menu
                </h2>
                <p className="text-xs text-slate-500">
                  Reorder or hide buyer menus temporarily.
                </p>
              </div>
              <button
                onClick={() => setMenuManagerOpen(false)}
                className="p-2 rounded-xl text-slate-400 hover:bg-slate-100"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="px-6 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center gap-2">
              <button
                onClick={undoMenuChange}
                disabled={menuHistoryStack.length === 0}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-white border border-slate-200 text-xs font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-40"
              >
                <Undo2 className="w-3.5 h-3.5 text-indigo-600" />
                <span>Undo ({menuHistoryStack.length})</span>
              </button>
              <button
                onClick={resetMenusToDefault}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-white border border-slate-200 text-xs font-semibold text-rose-600 hover:bg-rose-50"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                <span>Reset Default</span>
              </button>
            </div>

            <div className="flex-1 overflow-y-auto p-6 space-y-2">
              {menus.map((m, idx) => {
                const col = COLOR_MAP[m.color] || COLOR_MAP.indigo;
                return (
                  <div
                    key={m.id}
                    className={`flex items-center justify-between gap-3 p-3 rounded-2xl border ${
                      m.visible ? 'bg-white border-slate-200' : 'bg-slate-50 opacity-60'
                    }`}
                  >
                    <div className="flex items-center gap-3 min-w-0 flex-1">
                      <span className={`w-3 h-3 rounded-full shrink-0 ${col.dot}`} />
                      <span className="font-semibold text-sm text-slate-900 truncate">
                        {m.label}
                      </span>
                    </div>

                    <div className="flex items-center gap-1">
                      <button
                        onClick={() => moveMenu(idx, -1)}
                        disabled={idx === 0}
                        className="p-1.5 rounded-lg text-slate-500 hover:bg-slate-100 disabled:opacity-30"
                        title="Move up"
                      >
                        <ArrowUp className="w-4 h-4" />
                      </button>
                      <button
                        onClick={() => moveMenu(idx, 1)}
                        disabled={idx === menus.length - 1}
                        className="p-1.5 rounded-lg text-slate-500 hover:bg-slate-100 disabled:opacity-30"
                        title="Move down"
                      >
                        <ArrowDown className="w-4 h-4" />
                      </button>
                      {m.id !== 'home' && (
                        <button
                          onClick={() => toggleMenuVisibility(m.id)}
                          className="p-1.5 rounded-lg text-slate-500 hover:bg-slate-100"
                          title={m.visible ? 'Hide' : 'Show'}
                        >
                          {m.visible ? (
                            <Eye className="w-4 h-4" />
                          ) : (
                            <EyeOff className="w-4 h-4" />
                          )}
                        </button>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        </div>
      )}
    </>
  );
}