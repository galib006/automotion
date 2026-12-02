import React, { createContext, useContext, useState, useEffect, useRef } from 'react';
import { useLocation, useNavigate } from 'react-router-dom';
import { INITIAL_MENUS, INITIAL_AUTOMATIONS } from '../data/initialData';

const WorkspaceContext = createContext(null);

export function WorkspaceProvider({ children }) {
  const location = useLocation();
  const navigate = useNavigate();

  const [menus, setMenus] = useState(INITIAL_MENUS);
  const [automations, setAutomations] = useState(INITIAL_AUTOMATIONS);

  const [menuHistoryStack, setMenuHistoryStack] = useState([]);
  const [routeHistory, setRouteHistory] = useState([]);
  const prevPathRef = useRef(location.pathname);

  const [globalSearch, setGlobalSearch] = useState('');
  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);

  const [previewItem, setPreviewItem] = useState(null);
  const [menuManagerOpen, setMenuManagerOpen] = useState(false);

  // Track React Router navigation for reversible "Back to [Previous Menu]"
  useEffect(() => {
    if (prevPathRef.current !== location.pathname) {
      setRouteHistory((prev) => [...prev.slice(-14), prevPathRef.current]);
      prevPathRef.current = location.pathname;
    }
  }, [location.pathname]);

  const goBackRoute = () => {
    if (routeHistory.length === 0) return;
    const targetPath = routeHistory[routeHistory.length - 1];
    setRouteHistory((prev) => prev.slice(0, -1));
    prevPathRef.current = targetPath;
    navigate(targetPath);
  };

  const previousRouteMenu = (() => {
    if (routeHistory.length === 0) return null;
    const prevPath = routeHistory[routeHistory.length - 1];
    return menus.find((m) => m.path === prevPath) || { label: 'Welcome Home', path: '/' };
  })();

  // Dynamic & Reversible Menu Actions (in-memory)
  const updateMenusWithUndo = (updater) => {
    setMenuHistoryStack((prev) => [...prev.slice(-9), menus]);
    setMenus(updater);
  };

  const undoMenuChange = () => {
    if (menuHistoryStack.length === 0) return;
    const last = menuHistoryStack[menuHistoryStack.length - 1];
    setMenuHistoryStack((prev) => prev.slice(0, -1));
    setMenus(last);
  };

  const resetMenusToDefault = () => {
    setMenuHistoryStack((prev) => [...prev.slice(-9), menus]);
    setMenus(INITIAL_MENUS);
    navigate('/');
  };

  const moveMenu = (index, direction) => {
    const target = index + direction;
    if (target < 0 || target >= menus.length) return;
    updateMenusWithUndo((prev) => {
      const copy = [...prev];
      const [item] = copy.splice(index, 1);
      copy.splice(target, 0, item);
      return copy;
    });
  };

  const toggleMenuVisibility = (id) => {
    if (id === 'home') return;
    const target = menus.find((m) => m.id === id);
    updateMenusWithUndo((prev) =>
      prev.map((m) => (m.id === id ? { ...m, visible: !m.visible } : m))
    );
    if (target && location.pathname === target.path) {
      navigate('/');
    }
  };

  const togglePin = (id) => {
    setAutomations((prev) =>
      prev.map((a) => (a.id === id ? { ...a, pinned: !a.pinned } : a))
    );
  };

  return (
    <WorkspaceContext.Provider
      value={{
        menus,
        automations,
        menuHistoryStack,
        undoMenuChange,
        resetMenusToDefault,
        moveMenu,
        toggleMenuVisibility,
        previousRouteMenu,
        goBackRoute,
        globalSearch,
        setGlobalSearch,
        sidebarCollapsed,
        setSidebarCollapsed,
        mobileMenuOpen,
        setMobileMenuOpen,
        previewItem,
        setPreviewItem,
        menuManagerOpen,
        setMenuManagerOpen,
        togglePin,
      }}
    >
      {children}
    </WorkspaceContext.Provider>
  );
}

export const useWorkspace = () => useContext(WorkspaceContext);