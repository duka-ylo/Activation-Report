// ======================================================
//  Logo.gs  -  the DUKA logo lives here, so you paste it ONCE
//  In your OLD Workbook.gs find:  const DUKA_LOGO_B64 = '....';
//  Copy only the long text between the quotes and paste it below.
// ======================================================
const LOGO_B64 = 'PASTE_LOGO_BASE64_HERE';

// used by Index.html and Workbook.html (returns '' until you paste the logo)
function getLogo() {
  return LOGO_B64.indexOf('PASTE_') === 0 ? '' : 'data:image/png;base64,' + LOGO_B64;
}
