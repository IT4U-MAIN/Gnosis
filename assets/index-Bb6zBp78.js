const clearReactNowCache = async () => {
  if ("serviceWorker" in navigator) {
    const registrations = await navigator.serviceWorker.getRegistrations();
    await Promise.all(
      registrations
        .filter((registration) => registration.scope.includes("/react-now/"))
        .map((registration) => registration.unregister())
    );
  }

  if ("caches" in window) {
    const cacheNames = await caches.keys();
    await Promise.all(cacheNames.map((cacheName) => caches.delete(cacheName)));
  }
};

clearReactNowCache().finally(() => {
  window.location.replace(`/react-now/?cache_recovered=${Date.now()}`);
});
