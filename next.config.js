/** @type {import('next').NextConfig} */
const nextConfig = {
  reactStrictMode: true,
  webpack: (config) => {
    // pdfjs-dist optionally requires the Node-only 'canvas' package.
    // It is not needed in the browser (we only extract text), so tell
    // webpack to ignore it instead of failing the Vercel build.
    config.resolve.alias.canvas = false;
    return config;
  },
};

module.exports = nextConfig;
