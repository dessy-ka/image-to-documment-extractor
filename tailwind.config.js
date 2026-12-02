/** @type {import('tailwindcss').Config} */
module.exports = {
  content: ['./static/index.html', './static/app-*.js'],
  theme: {
    extend: {
      fontFamily: {
        sans: ['"Inter"', 'system-ui', '-apple-system', 'sans-serif'],
      },
      colors: {
        ui: {
          canvas: '#E4E8EE',
          surface: '#F3F5F8',
          recessed: '#D8DEE8',
          focus: '#EBF0F7',
        },
        ink: {
          primary: '#111827',
          secondary: '#475569',
          muted: '#64748B',
        },
        line: {
          subtle: '#CBD5E1',
          strong: '#94A3B8',
        },
        cobalt: {
          DEFAULT: '#1D4ED8',
          hover: '#1E40AF',
          dark: '#1E3A8A',
          tint: '#DBEAFE',
        },
        pine: {
          DEFAULT: '#047857',
          hover: '#065F46',
          tint: '#D1FAE5',
        },
        warn: {
          DEFAULT: '#B45309',
          bg: '#FEF3C7',
          border: '#D97706',
          text: '#78350F',
        },
        danger: {
          DEFAULT: '#B91C1C',
          bg: '#FEE2E2',
          border: '#FCA5A5',
        }
      }
    }
  }
}
