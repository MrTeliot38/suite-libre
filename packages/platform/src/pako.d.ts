declare module 'pako' {
  const pako: { deflate(b: Uint8Array): Uint8Array; inflate(b: Uint8Array): Uint8Array; deflateRaw(b: Uint8Array): Uint8Array; inflateRaw(b: Uint8Array): Uint8Array };
  export default pako;
}
