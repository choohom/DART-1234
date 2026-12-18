export default async function handler(req: any, res: any) {
  try {
    const GOOGLE_SHEET_ID = '1BucWhfksqE1Rs_c_t2NWMY15Sx9h__7qv79I51b1U2k';
    const response = await fetch(`https://docs.google.com/spreadsheets/d/${GOOGLE_SHEET_ID}/htmlview`);
    if (!response.ok) {
      throw new Error(`Failed to fetch spreadsheet: ${response.statusText}`);
    }
    const html = await response.text();
    
    const matches = [...html.matchAll(/name:\s*"([^"]+)"[\s\S]*?gid:\s*"(\d+)"/g)];
    const sheets = matches.map(m => {
      let sheetName = m[1];
      try {
        sheetName = JSON.parse(`"${sheetName}"`);
      } catch {
        sheetName = sheetName.replace(/\\/g, '');
      }
      return {
        name: sheetName,
        gid: m[2]
      };
    }).filter(s => s.name.includes('ครั้งที่'));

    res.setHeader('Content-Type', 'application/json');
    return res.status(200).json({ sheets });
  } catch (error: any) {
    console.error('Error fetching sheets:', error);
    return res.status(500).json({ error: error.message || 'Failed to fetch sheets' });
  }
}
