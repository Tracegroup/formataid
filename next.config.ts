import type { NextConfig } from "next";

const nextConfig: NextConfig = {
  // The bundled templates are read from disk at runtime; ship them with the functions that use them.
  outputFileTracingIncludes: {
    "/api/jobs": ["./templates/**"],
    "/api/quarterly": ["./templates/tmg-quarterly-template.docx"],
  },
  async headers() {
    return [
      {
        source: "/(.*)",
        headers: [
          { key: "X-Frame-Options", value: "DENY" },
          { key: "X-Content-Type-Options", value: "nosniff" },
          { key: "Referrer-Policy", value: "strict-origin-when-cross-origin" },
          { key: "Strict-Transport-Security", value: "max-age=63072000; includeSubDomains; preload" },
        ],
      },
    ];
  },
};

export default nextConfig;
