import { defineConfig } from 'vite';
import { fileURLToPath } from 'node:url';
const page=path=>fileURLToPath(new URL(path,import.meta.url));
export default defineConfig({
 base:'./',
 server:{port:5173,strictPort:true},
 build:{rollupOptions:{input:{
  app:page('./index.html'),
  docs:page('./docs/index.html'),
  gettingStarted:page('./docs/getting-started.html'),
  sql:page('./docs/sql.html'),
  formulas:page('./docs/formulas.html'),
  javascript:page('./docs/javascript.html'),
  excel:page('./docs/excel.html'),
  safety:page('./docs/safety.html')
 }}}
});
