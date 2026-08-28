import { doc, getDoc, setDoc, deleteDoc, collection, getDocs } from 'firebase/firestore';
import { db } from './firebase.js';

// Todos os dados do app ficam numa única coleção, usando a "key" original
// (ex: "pcp:settings", "pcp:project:abc123") como ID do documento.
// Isso reproduz o comportamento do window.storage (get/set/delete/list) do
// ambiente de artifacts do Claude, mas gravando em um Firestore real —
// os dados ficam disponíveis para todos que acessarem o link, em qualquer
// navegador ou computador, como pede o requisito de persistência do projeto.
const COLLECTION = 'pcp_kv';

export const storage = {
  async get(key) {
    const ref = doc(db, COLLECTION, key);
    const snap = await getDoc(ref);
    if (!snap.exists()) throw new Error(`chave não encontrada: ${key}`);
    return { key, value: snap.data().value, shared: true };
  },

  async set(key, value) {
    const ref = doc(db, COLLECTION, key);
    await setDoc(ref, { value, updatedAt: Date.now() });
    return { key, value, shared: true };
  },

  async delete(key) {
    const ref = doc(db, COLLECTION, key);
    await deleteDoc(ref);
    return { key, deleted: true, shared: true };
  },

  async list(prefix = '') {
    const snap = await getDocs(collection(db, COLLECTION));
    const keys = [];
    snap.forEach((d) => {
      if (!prefix || d.id.startsWith(prefix)) keys.push(d.id);
    });
    return { keys, prefix, shared: true };
  },
};
