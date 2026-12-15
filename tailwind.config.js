// بناء ملف التنسيق: npx tailwindcss@3 -c tailwind.config.js -i input.css -o styles.css --minify
module.exports = Object.assign({ content: ['./index.html'] }, {
      theme: {
        extend: {
          colors: {
            brand: {
              50: '#F4F7FB',
              100: '#E4EBF4',
              200: '#C9D6E6',
              600: '#4D6F96',
              700: '#3D5E86',
              800: '#334F72',
              900: '#2B435F'
            },
            accent: {
              50: '#FAF7F1',
              100: '#F2EADB',
              600: '#A88449',
              700: '#8C6D3A'
            }
          },
          fontFamily: {
            sans: ['Heebo', '"Noto Sans Arabic"', '"Segoe UI"', 'Tahoma', 'Arial', 'sans-serif']
          }
        }
      }
    });
