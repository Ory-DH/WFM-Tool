const fs = require('fs');

const tabCode = fs.readFileSync('patch_opt_tab.py', 'utf8');
const logicCode = fs.readFileSync('patch_opt_logic.py', 'utf8');

// We have build_run_opt_thread returning the code in logicCode, let's extract the actual code string
const match = logicCode.match(/code = """([\s\S]*?)"""/);
const logicActual = match[1];

let appCode = fs.readFileSync('wfm_app.py', 'utf8');
appCode = appCode.replace('if __name__ == "__main__":', tabCode + '\n\n' + logicActual + '\n\nif __name__ == "__main__":');
fs.writeFileSync('wfm_app.py', appCode);

console.log("Patched successfully!");
