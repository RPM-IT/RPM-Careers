import type { NextConfig } from "next";

const nextConfig: NextConfig = {
  outputFileTracingIncludes: {
    "/api/applications": ["./public/pdf/**/*"],
  },
};

export default nextConfig;
