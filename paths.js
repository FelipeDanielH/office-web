const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

const packaged = fs.existsSync(path.join(__dirname, '.packaged'));
const stateDir = process.env.OFFICE_WEB_STATE_DIR || (packaged
  ? path.join(process.env.XDG_DATA_HOME || path.join(os.homedir(), '.local', 'share'), 'office-web')
  : path.join(__dirname, '.state'));
const syncUnit = packaged ? 'office-web-sync.service' : 'word-local-poc-sync.service';

module.exports = { stateDir, syncUnit };
