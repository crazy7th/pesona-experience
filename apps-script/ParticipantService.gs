/**
 * Lookup khusus halaman peserta.
 * Tidak mengembalikan RFID ke browser; hanya nama pemain dan faksi/zona.
 * Jika ada assignment ganda, menolak agar tidak memilih pemain secara acak.
 */
const ParticipantService = {
  lookup: function(rfidId) {
    const id = ValidationService.normalizeId(rfidId);
    ValidationService.requireValue(id, 'Gelang belum terbaca. Silakan scan kembali.');

    const matches = AssignmentService.getAll().filter(function(a) {
      return ValidationService.normalizeId(a.rfidId) === id;
    });

    if (matches.length === 0) {
      throw new Error('Gelang belum terdaftar pada pemain. Silakan hubungi petugas.');
    }
    if (matches.length > 1) {
      throw new Error('Data gelang terdeteksi ganda. Silakan hubungi petugas.');
    }

    const assignment = matches[0];
    return {
      playerName: assignment.playerName,
      team: ValidationService.validateTeam(assignment.team),
      zone: ValidationService.validateTeam(assignment.team) + ' ZONE'
    };
  }
};
