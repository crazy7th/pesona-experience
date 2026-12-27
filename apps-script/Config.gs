const APP_CONFIG = Object.freeze({
  APP_TITLE: 'RFID Player Assignment',
  // Isi dengan Spreadsheet ID jika project Apps Script tidak bound ke spreadsheet.
  SPREADSHEET_ID: '1Z0y4l-zUwm6sqKYzdMGAGceCWPwL-T1fjEX6mb6PGn4',
  SHEETS: { PLAYERS: 'Players', RFID: 'RFID', ASSIGNMENTS: 'Assignments' },
  HEADERS: {
    PLAYERS: ['player_id', 'player_name'],
    RFID: ['rfid_id', 'team'],
    ASSIGNMENTS: ['timestamp', 'player_id', 'player_name', 'rfid_id', 'team']
  },
  VALID_TEAMS: ['MERAH', 'BIRU', 'KUNING', 'HIJAU'],
  DEMO_PLAYERS: [
    ['P001','Aditya'],['P002','Agus'],['P003','Aldi'],['P004','Anisa'],['P005','Bagas'],
    ['P006','Bima'],['P007','Citra'],['P008','Daffa'],['P009','Dewi'],['P010','Dimas'],
    ['P011','Fajar'],['P012','Farhan'],['P013','Gita'],['P014','Hana'],['P015','Indra'],
    ['P016','Kevin'],['P017','Maya'],['P018','Nadia'],['P019','Putra'],['P020','Raka'],
    ['P021','Rani'],['P022','Rizky'],['P023','Salsa'],['P024','Tania'],['P025','Zidan']
  ],
  DEMO_RFID: [
    ['100001','MERAH'],['100002','BIRU'],['100003','KUNING'],['100004','HIJAU'],
    ['100005','MERAH'],['100006','BIRU'],['100007','KUNING'],['100008','HIJAU']
  ]
});
