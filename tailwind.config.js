/** @type {import('tailwindcss').Config} */
module.exports = {
  content: ['./app/**/*.{ts,tsx}', './components/**/*.{ts,tsx}', './public/**/*.html'],
  theme: {
    extend: {
      colors: {
        pc: { blue: '#003b7a', dark: '#002752', light: '#e6eef7', red: '#c0392b' },
        // Sistema visual v3 "Corporativo + Terreno"
        marca: { DEFAULT: '#003b7a', osc: '#002a59', claro: '#e8f0fb' },
        bosque: '#12352a',
        verde: { DEFAULT: '#1d7a46', claro: '#e7f5ec' },
        sol: { DEFAULT: '#ffd23f', osc: '#3a2c00', claro: '#fff7d9' },
        alerta: { DEFAULT: '#d7263d', claro: '#fdecef' },
        tinta: '#0f1729',
        suave: '#5b6478',
        tenue: '#8a93a6',
        linea: '#e6e9f0',
        fondo: '#f5f7fa',
      },
      fontFamily: { sans: ['var(--font-inter)', 'Inter', 'system-ui', 'sans-serif'] },
    },
  },
  plugins: [],
};
