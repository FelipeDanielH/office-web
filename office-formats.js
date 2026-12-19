const path = require('node:path');

const formats = {
  docx: {
    name: 'Word', extension: 'docx', mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    editorSurface: '[contenteditable=true]', homeUrl: 'https://word.cloud.microsoft/'
  },
  xlsx: {
    name: 'Excel', extension: 'xlsx', mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    editorSurface: '#gridKeyboardContentEditable', homeUrl: 'https://excel.cloud.microsoft/'
  },
  pptx: {
    name: 'PowerPoint', extension: 'pptx', mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    editorSurface: '[id^=SlideRootViewElement]', homeUrl: 'https://powerpoint.cloud.microsoft/'
  }
};

formats.csv = { ...formats.xlsx, extension: 'csv', theme: 'xlsx', mime: 'text/csv', workbook: true };
formats.ods = { ...formats.xlsx, extension: 'ods', theme: 'xlsx', mime: 'application/vnd.oasis.opendocument.spreadsheet' };
formats.odp = { ...formats.pptx, extension: 'odp', theme: 'pptx', mime: 'application/vnd.oasis.opendocument.presentation' };

function formatFor(file) {
  const extension = path.extname(file).slice(1).toLowerCase();
  return Object.hasOwn(formats, extension) ? formats[extension] : undefined;
}

const services = {
  word: formats.docx,
  excel: formats.xlsx,
  powerpoint: formats.pptx,
  onedrive: { name: 'OneDrive', extension: 'onedrive', homeUrl: 'https://onedrive.live.com/my' }
};

module.exports = { formats, services, formatFor, officeFile: args => args.find(formatFor) };
