/**
 * ============================================================================
 * COST CONTROL DASHBOARD — ROUTER & BOOTSTRAP SERVICE
 * ============================================================================
 */

function getDashboardBootstrap() {
  return {
    appName: DASHBOARD_CONFIG.appName,
    appSubtitle: DASHBOARD_CONFIG.appSubtitle,
    version: DASHBOARD_CONFIG.version,
    categories: DASHBOARD_CONFIG.categories,
    tools: DASHBOARD_CONFIG.tools,
    preservedIds: DASHBOARD_CONFIG.preservedIds
  };
}

function resolveDashboardPage_(pageParam) {
  var id = String(pageParam || 'dashboard').toLowerCase().trim();
  if (id === 'dashboard' || id === 'home') {
    return 'dashboard';
  }
  var adminPages = ['tools', 'analysis', 'reports', 'finding', 'favorites', 'history', 'settings', 'about'];
  if (adminPages.indexOf(id) >= 0) {
    return id;
  }
  for (var i = 0; i < DASHBOARD_CONFIG.tools.length; i++) {
    if (DASHBOARD_CONFIG.tools[i].id === id) {
      return id;
    }
  }
  return 'dashboard';
}
