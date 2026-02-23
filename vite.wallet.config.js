import { defineConfig } from 'vite';

export default defineConfig({
  build: {
    lib: {
      entry: 'js/wallet-connect-src.js',
      name: 'WalletConnectFreePdf',
      fileName: () => 'wallet-connect.bundle.js',
      formats: ['iife'],
    },
    outDir: 'js',
    emptyOutDir: false,
    rollupOptions: {
      output: {
        inlineDynamicImports: true,
        globals: { ethers: 'ethers' },
      },
      external: ['ethers'],
    },
  },
});
