import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

// IMPORTANTE: troque "pcp-automacao" pelo nome EXATO do seu repositório no GitHub.
// Se o repositório se chamar "meu-repo", a linha deve ficar: base: '/meu-repo/'
export default defineConfig({
  plugins: [react()],
  base: '/pcp-automacao/',
});
