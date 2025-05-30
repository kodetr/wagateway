function sendTeachingReminders() {
  const token = "a29kZXRyOmFkbWlua29kZXRy"; 
  const authHeader = "Basic " + token;

  const headers = {
    'Authorization': authHeader,
    'Content-Type': 'application/json',
    'Accept': 'application/json'
  };

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[1];
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 13).getValues();
  const now = new Date();

  const timeZone = Session.getScriptTimeZone();
  const dayInEnglish = Utilities.formatDate(now, timeZone, 'EEEE');

  const daysTranslation = {
    'Sunday': 'MINGGU',
    'Monday': 'SENIN',
    'Tuesday': 'SELASA',
    'Wednesday': 'RABU',
    'Thursday': 'KAMIS',
    'Friday': 'JUMAT',
    'Saturday': 'SABTU'
  };

  const currentDay = daysTranslation[dayInEnglish];
  // Logger.log(currentDay); 

  for (let i = 0; i < data.length; i++) {
    let [
      jamMasukRaw, jamKeluarRaw, hari, sks, lab,
      mataKuliah, namaDosen, nowaDosen, namaAsisten, nowaAsisten,
      statusSend, statusFinish
    ] = data[i];

    // Logger.log('nowa '+nowaAsisten);

    if (!jamMasukRaw || !jamKeluarRaw || !hari) continue;

    if (hari.toLowerCase() !== currentDay.toLowerCase()) continue;

    let jamMasuk = new Date(now);
    let jamKeluar = new Date(now);

    // Logger.log('jam now '+jamMasuk);

    const [jamMasukH, jamMasukM] = jamMasukRaw.split(":").map(Number);
    const [jamKeluarH, jamKeluarM] = jamKeluarRaw.split(":").map(Number);

    Logger.log('jamMasukH '+jamMasukH);
    Logger.log('jamMasukM '+jamMasukM);

    jamMasuk.setHours(jamMasukH, jamMasukM, 0, 0);
    jamKeluar.setHours(jamKeluarH, jamKeluarM, 0, 0);

    Logger.log('jamMasuk '+jamMasuk);

    const waktu20MenitSebelumMasuk = new Date(jamMasuk.getTime() - 1 * 60 * 1000); // 20 menit sebelum masuk

    const isTimeToSendReminder = now >= waktu20MenitSebelumMasuk && now < jamMasuk;
    const isTimeToSendFinished = now >= jamKeluar && now < new Date(jamKeluar.getTime() + 5 * 60 * 1000);

    Logger.log('isTimeToSendReminder '+isTimeToSendReminder);

    if (isTimeToSendReminder) {
      if (nowaDosen) {
        let message = generateReminderMessage(namaDosen, jamMasuk, jamMasukRaw, hari, sks, lab, mataKuliah);
        kirimPesan(nowaDosen, message);
        updateStatusSent(sheet, i);
      }

      if (nowaAsisten) {
        let message = generateReminderMessage(namaAsisten, jamMasuk, jamMasukRaw, hari, sks, lab, mataKuliah);
        kirimPesan(nowaAsisten, message);
        updateStatusSent(sheet, i);
      }
    }

    const statusText = statusFinish ? statusFinish.toString().toLowerCase() : '';

    if (isTimeToSendFinished) {
      if (nowaDosen && !statusText.includes('finished')) {
        kirimPesan(
          nowaDosen,
          `*_Ini adalah pesan yang dibuat secara otomatis, mohon jangan membalas._*\n\nYth. ${namaDosen},\nSesi pengajaran untuk mata kuliah ${mataKuliah} telah selesai. Terima kasih.`
        );
        updateStatusFinish(sheet, i);
      }

      if (nowaAsisten && !statusText.includes('finished')) {
        kirimPesan(
          nowaAsisten,
          `*_Ini adalah pesan yang dibuat secara otomatis, mohon jangan membalas._*\n\nYth. ${namaAsisten},\nSesi asistensi mata kuliah ${mataKuliah} telah selesai. Terima kasih.`
        );
        updateStatusFinish(sheet, i);
      }
    }
  }

  function kirimPesan(nowa, message) {
    const payload = {
      phone: nowa + '@s.whatsapp.net',
      message: message
    };

    try {
      UrlFetchApp.fetch('https://3000-01jwcxphhtrv43h3p2m1vnnq8a.cloudspaces.litng.ai/send/message', {
        method: 'POST',
        payload: JSON.stringify(payload),
        headers: headers,
        muteHttpExceptions: true
      });
    } catch (err) {
      Logger.log('Gagal kirim ke ' + nowa + ': ' + err);
    }
  }

  function updateStatusSent(sheet, rowIndex) {
    sheet.getRange(rowIndex + 2, 11).setValue('SENT').setBackground('#b7e1cd');
  }
    function updateStatusFinish(sheet, rowIndex) {
    sheet.getRange(rowIndex + 2, 12).setValue('FINISHED').setBackground('#b7e1cd');
  }

  function generateReminderMessage(nama, jamMasuk, jamMasukRaw, hari, sks, lab, mataKuliah) {
    return '*_Ini adalah pesan yang dibuat secara otomatis, mohon jangan membalas._*\n\n' +
      'Yth. ' + nama + ',\n' +
      'Ini adalah pengingat bahwa hari ini Jadwal Praktikum Anda akan dimulai dalam 10 menit:\n\n' +
      'Tanggal : ' + Utilities.formatDate(jamMasuk, Session.getScriptTimeZone(), "dd MMMM yyyy") + '\n' +
      'Jam Masuk : ' + jamMasukRaw + '\n' +
      'Hari : ' + hari + '\n' +
      'SKS : ' + sks + '\n' +
      'Ruangan : ' + lab + '\n' +
      'Matakuliah : ' + mataKuliah + '\n\n' +
      'Mohon untuk segera bersiap dan datang tepat waktu.';
  }
}
