import { NextRequest, NextResponse } from 'next/server';
import { google } from 'googleapis';
import { getAuth } from '@/lib/googleAuth';

const SHEET_ID = process.env.GOOGLE_SHEET_ID!;

export async function GET() {
  try {
    console.log('[sheets] GET start');
    console.log('[sheets] SHEET_ID:', process.env.GOOGLE_SHEET_ID);
    console.log('[sheets] EMAIL:', process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL);
    const rawKey = process.env.GOOGLE_PRIVATE_KEY ?? '';
    const processedKey = rawKey.replace(/\\n/g, '\n');
    console.log('[sheets] KEY raw length:', rawKey.length);
    console.log('[sheets] KEY processed length:', processedKey.length);
    console.log('[sheets] KEY starts:', processedKey.slice(0, 50));
    console.log('[sheets] KEY ends:', processedKey.slice(-50));
    const auth = getAuth();
    console.log('[sheets] auth created');
    const sheets = google.sheets({ version: 'v4', auth });
    console.log('[sheets] calling spreadsheets.values...');

    const [cobros, reintegros, sobrantes, reversos] = await Promise.all([
      sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: 'Cobros!A:D' }),
      sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: 'Reintegros!A:B' }),
      sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: 'Sobrantes!A:F' }),
      sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range: 'Reversos!A:I' }),
    ]);

    console.log('[sheets] data fetched OK');
    return NextResponse.json({
      cobros: cobros.data.values ?? [],
      reintegros: reintegros.data.values ?? [],
      sobrantes: sobrantes.data.values ?? [],
      reversos: reversos.data.values ?? [],
    });
  } catch (e: any) {
    console.error('[sheets] ERROR:', e.message);
    console.error('[sheets] ERROR stack:', e.stack);
    return NextResponse.json({ error: e.message }, { status: 500 });
  }
}

export async function POST(req: NextRequest) {
  try {
    const auth = getAuth();
    const sheets = google.sheets({ version: 'v4', auth });
    const body = await req.json();
    const { action, sheet, rows } = body;

    if (action === 'append') {
      await sheets.spreadsheets.values.append({
        spreadsheetId: SHEET_ID,
        range: sheet + '!A:A',
        valueInputOption: 'USER_ENTERED',
        requestBody: { values: rows },
      });
    }

    return NextResponse.json({ ok: true });
  } catch (e: any) {
    return NextResponse.json({ error: e.message }, { status: 500 });
  }
}
