module.exports = {
  content: ['./index.html'],
  theme: {
    extend: {
      fontFamily: {
        sans: ['"Plus Jakarta Sans"', 'sans-serif'],
        display: ['"Space Grotesk"', 'sans-serif'],
      },
      colors: {
        nbYellow: '#FFE853', nbPink: '#FF6584', nbGreen: '#84EC6B', nbPurple: '#BA99FF',
        nbCyan: '#67D5FF', nbBg: '#FAF7EE', nbCard: '#FFFFFF', nbBorder: '#121212',
      },
      boxShadow: {
        'brutal-sm': '2px 2px 0 #121212',
        'brutal': '4px 4px 0 #121212',
        'brutal-lg': '6px 6px 0 #121212',
      }
    }
  }
}
