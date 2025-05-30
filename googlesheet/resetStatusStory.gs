function resetStatusStory() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[1]; // ganti index jika perlu
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) return; // tidak ada data

  const numRows = lastRow - 1;

  const statusRange = sheet.getRange(2, 11, numRows); // Kolom STATUS (kolom 11)
  const storyRange = sheet.getRange(2, 12, numRows);  // Kolom STORY (kolom 12)

  // Hapus isi
  statusRange.clearContent();
  storyRange.clearContent();

  // Hapus background warna
  statusRange.setBackground(null);
  storyRange.setBackground(null);
}
