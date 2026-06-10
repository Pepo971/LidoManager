import React from 'react'
import ReactDOM from 'react-dom/client'
import App from './App.jsx'

// Storage shim: nell'app web usa localStorage (in attesa del database Supabase).
// Quando collegheremo Supabase, sostituiremo questo blocco.
if (!window.storage) {
  window.storage = {
    async get(key)   { const v = localStorage.getItem(key); return v ? { key, value: v } : null; },
    async set(key, value) { localStorage.setItem(key, value); return { key, value }; },
    async delete(key){ localStorage.removeItem(key); return { key, deleted: true }; },
    async list(prefix=''){ const keys=[]; for(let i=0;i<localStorage.length;i++){const k=localStorage.key(i); if(k.startsWith(prefix)) keys.push(k);} return { keys }; },
  };
}

// Registra il service worker (fa funzionare l'app installata / offline)
if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('/sw.js').catch(()=>{});
  });
}

ReactDOM.createRoot(document.getElementById('root')).render(
  <React.StrictMode>
    <App />
  </React.StrictMode>
)
