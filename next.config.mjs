/** @type {import('next').NextConfig} */
const nextConfig = {
  reactStrictMode: true,
  // Mencegah proses "Collecting build traces" Vercel menelusuri file yang tidak dibutuhkan runtime.
  // File SQL dan library xlsx hanya dipakai di browser/upload, jadi aman dikecualikan dari server trace.
  outputFileTracingExcludes: {
    "/*": [
      "./database/**/*",
      "./node_modules/xlsx/**/*"
    ]
  }
};

export default nextConfig;
