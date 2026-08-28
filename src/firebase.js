import { initializeApp } from 'firebase/app';
import { getFirestore } from 'firebase/firestore';
import { getAuth, signInAnonymously, onAuthStateChanged } from 'firebase/auth';

// 1) Crie um projeto gratuito em https://console.firebase.google.com
// 2) Adicione um "App da Web" ao projeto e cole a configuração gerada aqui embaixo.
// 3) Ative o Firestore (Build > Firestore Database > Criar banco de dados).
// 4) Ative o método de login "Anônimo" (Build > Authentication > Sign-in method > Anonymous).
const firebaseConfig = {
  apiKey: 'AIzaSyBWJDqPXbqzQiBqFeEOOfVkSXepu8hm7K8',
  authDomain: 'pcpautoindustrial.firebaseapp.com',
  projectId: 'pcpautoindustrial',
  storageBucket: 'pcpautoindustrial.firebasestorage.app',
  messagingSenderId: '468403746486',
  appId: '1:468403746486:web:fd66583cc999c636091817',
};

const app = initializeApp(firebaseConfig);
export const db = getFirestore(app);
export const auth = getAuth(app);

// Garante que o navegador esteja autenticado (anonimamente) antes de ler/gravar dados.
// Isso é o que permite que as regras de segurança do Firestore exijam "request.auth != null".
export function ensureAuth() {
  return new Promise((resolve, reject) => {
    const unsub = onAuthStateChanged(
      auth,
      (user) => {
        if (user) {
          unsub();
          resolve(user);
        }
      },
      reject
    );
    signInAnonymously(auth).catch(reject);
  });
}
