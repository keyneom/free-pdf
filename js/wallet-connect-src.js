/**
 * WalletConnect integration for Ethereum wallet payments.
 * Get a Project ID at https://cloud.walletconnect.com
 */
import { EthereumProvider } from '@walletconnect/ethereum-provider';

const WALLETCONNECT_PROJECT_ID = 'a0b8490f4bf34dc44d8ad683c8e0e0d1';

/** @returns {Promise<import('@walletconnect/ethereum-provider').EthereumProvider|null>} */
export async function initWalletConnectProvider() {
  try {
    return await EthereumProvider.init({
      projectId: WALLETCONNECT_PROJECT_ID,
      metadata: {
        name: 'Free PDF',
        description: 'PDF Editor',
        url: typeof window !== 'undefined' ? window.location.origin : 'https://micaelsanchez.github.io/free-pdf',
        icons: [],
      },
      chains: [8453],
      optionalChains: [1, 10, 137, 8453, 42161],
      showQrModal: true,
    });
  } catch (e) {
    console.warn('WalletConnect init failed:', e);
    return null;
  }
}
