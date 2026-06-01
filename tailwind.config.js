module.exports = {
  content: [
    './templates/**/*.html',
    './static/js/**/*.js'
  ],
  theme: {
    extend: {
      colors: {
        brand: {
          50: '#eff6ff',
          100: '#dbeafe',
          500: '#2563eb',
          600: '#1d4ed8',
          700: '#1e40af',
          900: '#172554'
        }
      },
      boxShadow: {
        glow: '0 20px 50px rgba(37, 99, 235, 0.18)'
      }
    }
  },
  plugins: []
};
