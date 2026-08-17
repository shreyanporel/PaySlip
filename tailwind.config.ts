import type { Config } from "tailwindcss";

const config: Config = {
  content: [
    "./app/**/*.{js,ts,jsx,tsx,mdx}",
  ],
  theme: {
    extend: {
      colors: {
        brand: {
          50: "#eef6ff",
          100: "#d9ecff",
          500: "#0b5fae",
          600: "#094e8e",
          700: "#073d6f",
        },
      },
    },
  },
  plugins: [],
};

export default config;
