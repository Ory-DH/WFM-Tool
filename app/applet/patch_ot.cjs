const fs = require('fs');
let code = fs.readFileSync('wfm_app.py', 'utf8');
const otTabCode = `        self.tab_opt = self.tabview.add("Automated Shift Optimization")
        self.tab_ot = self.tabview.add("Overtime Recommender")`;
code = code.replace(`        self.tab_opt = self.tabview.add("Automated Shift Optimization")`, otTabCode);

const setupOtCode = `        self.setup_opt_tab()
        self.setup_ot_tab()`;
code = code.replace(`        self.setup_opt_tab()`, setupOtCode);

fs.writeFileSync('wfm_app.py', code);
console.log("Patched tab init");
