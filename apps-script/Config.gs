const APP_CONFIG = Object.freeze({
  APP_TITLE: 'Spirit of The Warrior – RFID System',
  // Isi dengan Spreadsheet ID jika project Apps Script tidak bound ke spreadsheet.
  SPREADSHEET_ID: '1Z0y4l-zUwm6sqKYzdMGAGceCWPwL-T1fjEX6mb6PGn4',
  SHEETS: Object.freeze({
    PLAYERS: 'Players',
    RFID: 'RFID',
    ASSIGNMENTS: 'Assignments',
    WRISTBAND: 'Wristband',
    TEAM: 'Team',
    TEAM_LINEUP: 'TeamLineup'
  }),
  HEADERS: Object.freeze({
    PLAYERS: ['player_id', 'player_name'],
    RFID: ['rfid_id', 'team'],
    ASSIGNMENTS: ['timestamp', 'player_id', 'player_name', 'rfid_id', 'team'],
    WRISTBAND: ['timestamp', 'rfid_id', 'team', 'player_id', 'player_name'],
    TEAM: ['team', 'assignment_status', 'locked_at'],
    TEAM_LINEUP: ['player_id', 'team', 'session', 'queue_order', 'locked_at', 'updated_at']
  }),
  VALID_TEAMS: Object.freeze(['tiger', 'cobra', 'crocodile', 'leopard']),
  VALID_SESSIONS: Object.freeze(['S1', 'S2']),
  TEAM_STATUS: Object.freeze({
    DRAFT: 'DRAFT',
    LOCKED: 'LOCKED'
  }),
  LOCK_TIMEOUT_MS: 10000,
  DEMO_PLAYERS: [
    ['1','Aditya'],['2','Agus'],['3','Aldi'],['4','Anisa'],['5','Bagas'],
    ['6','Bima'],['7','Citra'],['8','Daffa'],['9','Dewi'],['10','Dimas'],
    ['11','Fajar'],['12','Farhan'],['13','Gita'],['14','Hana'],['15','Indra'],
    ['16','Kevin'],['17','Maya'],['18','Nadia'],['19','Putra'],['20','Raka'],
    ['21','Rani'],['22','Rizky'],['23','Salsa'],['24','Tania'],['25','Zidan']
  ],
  DEMO_RFID: [
    ['100001','tiger'],['100002','cobra'],['100003','crocodile'],['100004','leopard'],
    ['100005','tiger'],['100006','cobra'],['100007','crocodile'],['100008','leopard']
  ]
});