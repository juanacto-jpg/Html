export const INGEMAN_LOGO_URL = '/assets/ingeman-logo.png';
export const INGEMAN_LOGO_WIDTH = 360;
export const INGEMAN_LOGO_HEIGHT = 245;

let cachedLogoData: {
  dataUrl: string;
  bytes: Uint8Array;
  width: number;
  height: number;
} | null = null;

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

export async function loadIngemanLogo(): Promise<{
  dataUrl: string;
  bytes: Uint8Array;
  width: number;
  height: number;
}> {
  if (cachedLogoData) {
    return cachedLogoData;
  }

  const response = await fetch(INGEMAN_LOGO_URL);
  if (!response.ok) {
    throw new Error('No se pudo cargar el logotipo de Ingeman.');
  }

  const buffer = await response.arrayBuffer();
  const bytes = new Uint8Array(buffer);
  const dataUrl = `data:image/png;base64,${arrayBufferToBase64(buffer)}`;

  cachedLogoData = {
    dataUrl,
    bytes,
    width: INGEMAN_LOGO_WIDTH,
    height: INGEMAN_LOGO_HEIGHT,
  };

  return cachedLogoData;
}
