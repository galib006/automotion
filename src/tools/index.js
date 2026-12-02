// Automatically discovers every .jsx tool in src/tools/
const toolModules = import.meta.glob('./*.jsx', { eager: true });

export const REGISTERED_ROUTES = [];
export const REACT_TOOLS = {};

Object.values(toolModules).forEach((mod) => {
  const Component = mod.default;
  const paths = mod.TOOL_META?.paths || [];

  if (Component && paths.length > 0) {
    paths.forEach((path) => {
      REGISTERED_ROUTES.push({ path, Component });
      REACT_TOOLS[path] = Component;
    });
  }
});