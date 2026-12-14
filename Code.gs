/**
 * KHO HỌC LIỆU SỐ — TRƯỜNG TIỂU HỌC VĂN PHÚ
 * Đã cấu hình sẵn Thư mục Google Drive: 1UyOe27ysf6qsVZoezwCKd9hnhM1FXEuo
 */

const TARGET_FOLDER_ID = '1UyOe27ysf6qsVZoezwCKd9hnhM1FXEuo';
const SHEET_FILE_NAME = 'CSDL_Kho_Hoc_Lieu_So_TH_Van_Phu';
const SHEET_NAME = 'DanhMucHocLieu';
const HEADERS = ['id', 'title', 'grade', 'subject', 'type', 'author', 'week', 'desc', 'fileName', 'fileSize', 'fileMime', 'driveFileId', 'link', 'downloadUrl', 'downloads'];

function getTargetFolder_() {
  const folder = DriveApp.getFolderById(TARGET_FOLDER_ID);
  try {
    folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}
  return folder;
}

function getOrCreateSheet_() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty('SPREADSHEET_ID');
  let ss = null;
  if (ssId) {
    try { ss = SpreadsheetApp.openById(ssId); } catch (e) { ss = null; }
  }
  const folder = getTargetFolder_();
  if (!ss) {
    const existing = folder.getFilesByName(SHEET_FILE_NAME);
    if (existing.hasNext()) {
      ss = SpreadsheetApp.openById(existing.next().getId());
    } else {
      ss = SpreadsheetApp.create(SHEET_FILE_NAME);
      try {
        DriveApp.getFileById(ss.getId()).moveTo(folder);
      } catch (e) {}
    }
    props.setProperty('SPREADSHEET_ID', ss.getId());
  }
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.getSheets()[0];
    sheet.setName(SHEET_NAME);
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function inferTypeFromName_(name) {
  const ext = (name.split('.').pop() || '').toLowerCase();
  if (['ppt', 'pptx'].indexOf(ext) !== -1) return 'slide';
  if (['doc', 'docx'].indexOf(ext) !== -1) return 'lesson';
  if (['pdf'].indexOf(ext) !== -1) return 'exam';
  if (['mp4', 'mp3', 'png', 'jpg', 'jpeg', 'webp'].indexOf(ext) !== -1) return 'media';
  return 'other';
}

function syncManualDriveFiles_(sheet) {
  const folder = getTargetFolder_();
  const ssId = sheet.getParent().getId();
  const values = sheet.getDataRange().getValues();
  const knownIds = {};
  for (let i = 1; i < values.length; i++) {
    if (values[i][11]) knownIds[String(values[i][11])] = true;
  }
  const files = folder.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    const fid = f.getId();
    if (fid === ssId || knownIds[fid]) continue;
    try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    const fname = f.getName();
    const title = fname.replace(/\.[^.]+$/, '').replace(/[_-]+/g, ' ');
    sheet.appendRow([
      'drv_' + fid.slice(0, 10),
      title,
      'Dùng chung',
      'Tài liệu chung',
      inferTypeFromName_(fname),
      'Trường Tiểu học Văn Phú',
      '',
      'Tệp đồng bộ từ thư mục Google Drive của trường.',
      fname,
      f.getSize() || 0,
      f.getMimeType() || '',
      fid,
      'https://drive.google.com/file/d/' + fid + '/view',
      'https://drive.google.com/uc?export=download&id=' + fid,
      0
    ]);
  }
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'list';
    if (action === 'list') {
      const sheet = getOrCreateSheet_();
      syncManualDriveFiles_(sheet);
      const values = sheet.getDataRange().getValues();
      const items = [];
      for (let i = values.length - 1; i >= 1; i--) {
        const r = values[i];
        if (!r[0]) continue;
        items.push({
          id: String(r[0]),
          title: String(r[1] || ''),
          grade: String(r[2] || 'Dùng chung'),
          subject: String(r[3] || 'Tài liệu chung'),
          type: String(r[4] || 'other'),
          author: String(r[5] || 'Người đóng góp (TH Văn Phú)'),
          week: String(r[6] || ''),
          desc: String(r[7] || ''),
          fileName: String(r[8] || ''),
          fileSize: Number(r[9]) || 0,
          fileMime: String(r[10] || ''),
          driveFileId: String(r[11] || ''),
          link: String(r[12] || ''),
          downloadUrl: String(r[13] || ''),
          downloads: Number(r[14]) || 0,
          hasBlob: false,
          htmlContent: ''
        });
      }
      return jsonResponse_({ ok: true, items: items });
    }
    return jsonResponse_({ ok: true, status: 'Kho Hoc Lieu So TH Van Phu API Ready' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) || '{}';
    const payload = JSON.parse(raw);
    const action = payload.action;
    const sheet = getOrCreateSheet_();

    if (action === 'upload') {
      const item = payload.item || {};
      const id = item.id || ('vp_' + Date.now());
      let driveFileId = '';
      let viewLink = item.link || '';
      let downloadUrl = '';
      let fileSize = Number(item.fileSize) || 0;

      if (payload.fileBase64) {
        const folder = getTargetFolder_();
        const bytes = Utilities.base64Decode(payload.fileBase64);
        const mime = item.fileMime || 'application/octet-stream';
        const fname = item.fileName || (item.title + '.dat');
        const blob = Utilities.newBlob(bytes, mime, fname);
        const file = folder.createFile(blob);
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        driveFileId = file.getId();
        viewLink = 'https://drive.google.com/file/d/' + driveFileId + '/view';
        downloadUrl = 'https://drive.google.com/uc?export=download&id=' + driveFileId;
        fileSize = bytes.length;
      }

      const row = [
        id,
        item.title || 'Tài liệu mới',
        item.grade || 'Dùng chung',
        item.subject || 'Tài liệu chung',
        item.type || 'other',
        item.author || 'Người đóng góp (TH Văn Phú)',
        item.week || '',
        item.desc || '',
        item.fileName || '',
        fileSize,
        item.fileMime || '',
        driveFileId,
        viewLink,
        downloadUrl,
        0
      ];
      sheet.appendRow(row);

      return jsonResponse_({
        ok: true,
        item: {
          id: id,
          title: row[1],
          grade: row[2],
          subject: row[3],
          type: row[4],
          author: row[5],
          week: row[6],
          desc: row[7],
          fileName: row[8],
          fileSize: row[9],
          fileMime: row[10],
          driveFileId: driveFileId,
          link: viewLink,
          downloadUrl: downloadUrl,
          downloads: 0,
          hasBlob: false,
          htmlContent: ''
        }
      });
    }

    if (action === 'download' && payload.id) {
      const values = sheet.getDataRange().getValues();
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]) === String(payload.id)) {
          const nextCount = (Number(values[i][14]) || 0) + 1;
          sheet.getRange(i + 1, 15).setValue(nextCount);
          return jsonResponse_({ ok: true, downloads: nextCount });
        }
      }
      return jsonResponse_({ ok: false, error: 'Not found' });
    }

    if (action === 'delete' && payload.id) {
      const values = sheet.getDataRange().getValues();
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]) === String(payload.id)) {
          const driveId = String(values[i][11] || '');
          if (driveId) {
            try { DriveApp.getFileById(driveId).setTrashed(true); } catch (err) {}
          }
          sheet.deleteRow(i + 1);
          return jsonResponse_({ ok: true });
        }
      }
      return jsonResponse_({ ok: false, error: 'Not found' });
    }

    return jsonResponse_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}
