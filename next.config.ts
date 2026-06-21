import type { NextConfig } from "next";

const nextConfig: NextConfig = {
  // Évite que Next.js remonte au lockfile parent (~/package-lock.json)
  turbopack: {
    root: __dirname,
  },
};

export default nextConfig;
