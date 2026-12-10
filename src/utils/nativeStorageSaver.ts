export function showStorageNotification(message: string, type: 'success' | 'warning' | 'error' | 'info' = 'success') {
  // Create a toast notification element
  const toast = document.createElement('div');
  toast.className = `fixed bottom-6 right-6 z-[99999] px-4 py-3 rounded-xl shadow-2xl text-white text-sm font-medium transition-all duration-300 flex items-center gap-2 animate-bounce ${
    type === 'success'
      ? 'bg-emerald-600'
      : type === 'warning'
      ? 'bg-amber-600'
      : type === 'error'
      ? 'bg-rose-600'
      : 'bg-blue-600'
  }`;
  toast.textContent = message;
  document.body.appendChild(toast);
  setTimeout(() => {
    toast.style.opacity = '0';
    setTimeout(() => toast.remove(), 300);
  }, 3000);
}
