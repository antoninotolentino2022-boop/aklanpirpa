/* =====================================================================
   SETTINGS — edit freely; no other file needs to change.
   ===================================================================== */
window.PIRPA_CONFIG = {
  /* After deploying backend/Code.gs as a Web App, paste its /exec URL here.
     Empty = DEMO mode (data stays in each browser). */
  backendUrl: 'https://script.google.com/macros/s/AKfycbzlSyMiL4BCIEeRC2wpKUPcIdrGOL58BBwxFcAioaffEK6EV5Z-jMOJ0zxR08ZqjzRd/exec',
  siteUrl: 'https://antoninotolentino2022-boop.github.io/aklanpirpa/',
  shortUrl: 'https://tinyurl.com/aklanpirpa',  // shown with the QR code (img/qr.png)
  division: 'Schools Division of Aklan',
  credit: 'Designed and developed by: Mr. Antoniño F. Tolentino, Head Teacher I, Camanci Sur Elementary School',

  /* Credits page */
  thanks: [
    { name: 'Feliciano C. Buenafe Jr., CESO V', role: 'Schools Division Superintendent' },
    { name: 'Luz U. Banson, EdD, CESO VI', role: 'Assistant Schools Division Superintendent' },
    { name: 'June R. Patricio', role: 'Senior Education Program Specialist, School Management Monitoring and Evaluation Section' },
    { name: 'Joyce M. Toriaga, PhD', role: 'Public Schools District Supervisor, District of Numancia' }
  ],
  thanksGroup: {
    text: 'The School Heads of the District of Numancia, for testing and early evaluation of the tool, especially',
    name: "Ma'am Jannie P. Nagamos", role: 'Principal III, Bulwang Integrated School · District PIRPA Coordinator'
  },

  /* About the designer page */
  designer: {
    name: 'Mr. Antoniño F. Tolentino',
    title: 'Head Teacher I, Camanci Sur Elementary School · District ICT Coordinator, District of Numancia',
    photo: 'img/designer.jpg',
    lines: [
      'Presently Head Teacher I of Camanci Sur Elementary School in the District of Numancia, and the District’s ICT Coordinator.',
      'A former journalist with almost two decades of writing for print and online, before moving into teaching and school leadership.',
      'Began his DepEd service at Altavas Elementary School, and served as Teacher-in-Charge of Eahog Elementary School and Sapa Primary School before becoming Head Teacher of Camanci Sur Elementary School in 2016.',
      'Builds tools that save teachers and school heads time and effort: CIAN (Complete Intelligent Attendance Network), a DTR system; MARTH (Mentoring And Readying Tomorrow’s Headliners), a Schools Press Conference trainer app; the Division of Aklan MOOE Portal, for a fast and accurate system of liquidation; and PIRPA One-Encode.',
      'Also designs and vibe-codes games that make learning fun — among them Laging Handa, a Roblox-like game that teaches survival during active-shooter incidents, earthquakes and other disasters, plus other games that promote learning and Aklanon culture.'
    ]
  },

  /* Support page */
  support: {
    contacts: [
      { who: 'System questions and problems', name: 'Antoniño F. Tolentino', detail: 'Camanci Sur Elementary School · 114919@deped.gov.ph · 0906 023 8448' },
      { who: 'District PIRPA concerns (District of Numancia)', name: 'Jannie P. Nagamos', detail: 'Principal III, Bulwang Integrated School · District PIRPA Coordinator' },
      { who: 'Forgotten PIN', name: 'Your district', detail: 'The PSDS or District PIRPA Coordinator can reset it from Accounts.' }
    ],
    donate: {
      message: 'If you find this app helpful, please support the creation of more apps like this.',
      gcash: '0906 023 8448',
      qr: 'img/gcash_qr.jpg'
    }
  },

  /* Generic narrative used for every school (tokens are listed in js/narrative.js).
     Leave empty to use the built-in wording; fill any key to replace it. */
  narrative: {}
};
