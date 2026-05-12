'use client';
import { useState, useEffect } from 'react';
import * as XLSX from 'xlsx';

const ARS = (v: number) =>
  new Intl.NumberFormat('es-AR', { style: 'currency', currency: 'ARS', minimumFractionDigits: 2 }).format(v);

const fmtDFull = (s: string) =>
  new Date(s + 'T12:00:00').toLocaleDateString('es-AR', { day: '2-digit', month: 'long', year: 'numeric' });

type CobroRow = { fecha: string; monto: number; credito: number; forma: string };
type SimpleRow = { fecha: string; monto: number };
type SobranteRow = { fecha: string; forma: string; declarado: number; cobrado: number; sobrante: number };
type ReversoRow = { fecha: string; credito: number; monto: number; forma: string };

export default function Dashboard() {
  const [cobros, setCobros] = useState<CobroRow[]>([]);
  const [reintegros, setReintegros] = useState<SimpleRow[]>([]);
  const [sobrantes, setSobrantes] = useState<SobranteRow[]>([]);
  const [reversos, setReversos] = useState<ReversoRow[]>([]);
  const [activeTab, setActiveTab] = useState('carga');
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState('');
  const [reiF, setReiF] = useState('');
  const [reiM, setReiM] = useState('');

  useEffect(() => { loadData(); }, []);

  async function loadData() {
    setLoading(true);
    setError('');
    try {
      const r = await fetch('/api/sheets');
      const d = await r.json();
      if (d.error) throw new Error(d.error);

      if (d.cobros?.length > 1) {
        setCobros(d.cobros.slice(1).map((row: string[]) => ({
          fecha: row[0] || '',
          monto: +row[1] || 0,
          credito: +row[2] || 0,
          forma: row[3] || '',
        })));
      }
      if (d.reintegros?.length > 1) {
        setReintegros(d.reintegros.slice(1).map((row: string[]) => ({
          fecha: row[0] || '',
          monto: +row[1] || 0,
        })));
      }
      if (d.sobrantes?.length > 1) {
        setSobrantes(d.sobrantes.slice(1).map((row: string[]) => ({
          fecha: row[0] || '',
          forma: row[1] || '',
          declarado: +row[2] || 0,
          cobrado: +row[3] || 0,
          sobrante: +row[4] || 0,
        })));
      }
      if (d.reversos?.length > 1) {
        setReversos(d.reversos.slice(1).map((row: string[]) => ({
          fecha: row[0] || '',
          monto: +row[2] || 0,
          credito: +row[3] || 0,
          forma: row[5] || '',
        })));
      }
    } catch (e: any) {
      setError('Error al cargar datos: ' + e.message);
    }
    setLoading(false);
  }

  async function appendToSheet(sheet: string, rows: (string | number)[][]) {
    setSaving(true);
    try {
      const res = await fetch('/api/sheets', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'append', sheet, rows }),
      });
      const d = await res.json();
      if (d.error) throw new Error(d.error);
    } catch (e: any) {
      setError('Error al guardar: ' + e.message);
    }
    setSaving(false);
  }

  function handleFile(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    const dm = file.name.match(/(\d{1,2})-(\d{1,2})-(\d{4})/);
    const fecha = dm ? `${dm[3]}-${dm[2].padStart(2, '0')}-${dm[1].padStart(2, '0')}` : '';
    if (!fecha) {
      setError('El nombre del archivo debe incluir la fecha (ej: 14-05-2026.xlsx)');
      return;
    }
    const nombre = file.name;
    let forma = 'COMERCIO';
    if (/CR|Regional/i.test(nombre)) forma = 'CREDITO REGIONAL';
    else if (/Meridian/i.test(nombre)) forma = 'MERIDIAN';
    else if (/Fiserv|Tarjeta/i.test(nombre)) forma = 'TARJETA FISERV';
    else if (/Comercio/i.test(nombre)) forma = 'COMERCIO';

    const reader = new FileReader();
    reader.onload = async (ev) => {
      const wb = XLSX.read(new Uint8Array(ev.target!.result as ArrayBuffer), { type: 'array' });
      const rows: any[][] = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: null });

      // Declarado: buscar fila que contenga 'por $'
      let declarado = 0;
      for (let i = 0; i < Math.min(rows.length, 20); i++) {
        const row = rows[i];
        if (!row) continue;
        const porIdx = row.findIndex((v: any) => typeof v === 'string' && v.includes('por $'));
        if (porIdx >= 0) {
          const num = row.slice(porIdx + 1).find((v: any) => typeof v === 'number' && v > 1000);
          if (num) { declarado = +num; break; }
        }
      }

      // Total real: buscar en las últimas 5 filas de derecha a izquierda
      let totalReal = 0;
      for (let i = rows.length - 1; i >= Math.max(0, rows.length - 5); i--) {
        const row = rows[i];
        if (!row) continue;
        for (let j = row.length - 1; j >= 0; j--) {
          if (typeof row[j] === 'number' && row[j] > 1000) {
            totalReal = row[j];
            break;
          }
        }
        if (totalReal > 0) break;
      }

      const sobrante = declarado > 0 && totalReal > 0 ? Math.max(declarado - totalReal, 0) : 0;

      // Extraer créditos e importes
      const newCobros: CobroRow[] = [];
      for (let i = 16; i < rows.length - 1; i++) {
        const row = rows[i];
        if (!row) continue;
        let deuda = '';
        let colDeuda = -1;
        for (let j = 0; j < row.length; j++) {
          const v = row[j];
          if (typeof v === 'string' && v.includes('CASA')) {
            deuda = v;
            colDeuda = j;
            break;
          }
        }
        if (!deuda) continue;
        const m = deuda.match(/(\d{4,6})\s+de\s+CASA/i);
        if (!m) continue;
        const cred = +m[1];
        let imp = 0;
        for (let j = colDeuda + 1; j < row.length; j++) {
          if (typeof row[j] === 'number' && row[j] > 0) { imp = row[j]; break; }
        }
        if (cred && imp > 0) {
          newCobros.push({ fecha, monto: imp, credito: cred, forma });
        }
      }

      // Fetch fresco antes de appendear
      const freshResp = await fetch('/api/sheets');
      const freshData = await freshResp.json();
      const freshCobros: CobroRow[] = (freshData.cobros?.length > 1)
        ? freshData.cobros.slice(1).map((row: string[]) => ({
            fecha: row[0] || '', monto: +row[1] || 0, credito: +row[2] || 0, forma: row[3] || '',
          }))
        : cobros;
      const freshSobrantes: SobranteRow[] = (freshData.sobrantes?.length > 1)
        ? freshData.sobrantes.slice(1).map((row: string[]) => ({
            fecha: row[0] || '', forma: row[1] || '', declarado: +row[2] || 0,
            cobrado: +row[3] || 0, sobrante: +row[4] || 0,
          }))
        : sobrantes;

      const cobradoDia = newCobros.reduce((a, c) => a + c.monto, 0);
      const newSobranteRow: SobranteRow = { fecha, forma, declarado, cobrado: cobradoDia, sobrante: Math.max(declarado - cobradoDia, 0) };

      setCobros([...freshCobros, ...newCobros]);
      setSobrantes([...freshSobrantes, newSobranteRow]);

      if (newCobros.length > 0) {
        const startRow = (freshData.cobros?.length ?? 1) + 1;
        await appendToSheet('Cobros', newCobros.map((r, i) => {
          const row = startRow + i;
          return [
            r.fecha,
            r.monto,
            `=BUSCARV(E${row};Base!D:J;7;0)`,
            r.forma,
            r.credito,
            `=BUSCARV(E${row};Base!D:G;4;0)`,
            `=BUSCARV(E${row};Base!D:I;6;0)`,
            `=BUSCARV(E${row};Base!D:F;3;0)`,
            `=BUSCARV(E${row};Base!D:H;5;0)`,
            `=BUSCARV(E${row};Base!D:W;20;0)`,
            `=BUSCARV(E${row};Base!D:O;12;0)`,
          ];
        }));
      }
      await appendToSheet('Sobrantes', [[newSobranteRow.fecha, newSobranteRow.declarado, newSobranteRow.cobrado, newSobranteRow.sobrante, newSobranteRow.forma]]);

      setError(`✓ ${newCobros.length} cobros guardados · sobrante: ${ARS(newSobranteRow.sobrante)}`);
      setActiveTab('cobros');
      e.target.value = '';
    };
    reader.readAsArrayBuffer(file);
  }

  async function addRei() {
    if (!reiF || !reiM) return;
    const nr = { fecha: reiF, monto: +reiM };
    setReintegros(prev => [...prev, nr]);
    setReiF(''); setReiM('');
    await appendToSheet('Reintegros', [[nr.fecha, nr.monto]]);
  }

  function handleReversos(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async (ev) => {
      const wb = XLSX.read(new Uint8Array(ev.target!.result as ArrayBuffer), { type: 'array', cellDates: true });
      const rows: any[][] = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: null });

      const newReversos: ReversoRow[] = [];
      for (let i = 1; i < rows.length; i++) {
        const row = rows[i];
        if (!row || !row[0]) continue;
        const raw = row[0];
        const fecha = raw instanceof Date
          ? `${raw.getFullYear()}-${String(raw.getMonth() + 1).padStart(2, '0')}-${String(raw.getDate()).padStart(2, '0')}`
          : String(raw);
        newReversos.push({ fecha, credito: +row[1] || 0, monto: +row[2] || 0, forma: String(row[3] || '') });
      }

      if (newReversos.length === 0) {
        setError('No se encontraron reversos en el archivo');
        return;
      }

      const freshResp = await fetch('/api/sheets');
      const freshData = await freshResp.json();
      const startRow = (freshData.reversos?.length ?? 1) + 1;

      setReversos(prev => [...prev, ...newReversos]);

      await appendToSheet('Reversos', newReversos.map((r, i) => {
        const row = startRow + i;
        return [
          r.fecha,
          `=BUSCARV(D${row};Base!D:W;20;0)`,
          r.monto,
          r.credito,
          `=BUSCARV(B${row};Base!B:J;9;0)`,
          r.forma,
          `=BUSCARV(D${row};Base!D:O;12;0)`,
          `=BUSCARV(D${row};Base!D:G;4;0)`,
          `=BUSCARV(D${row};Base!D:F;3;0)`,
        ];
      }));

      setError(`✓ ${newReversos.length} reversos guardados`);
      setActiveTab('reversos');
      e.target.value = '';
    };
    reader.readAsArrayBuffer(file);
  }

  const tabs = [
    { id: 'carga', label: '📤 Carga diaria' },
    { id: 'cobros', label: 'Cobros' },
    { id: 'reintegros', label: 'Reintegros' },
    { id: 'sobrantes', label: 'Sobrantes' },
    { id: 'reversos', label: 'Reversos' },
  ];

  return (
    <div className="min-h-screen bg-gray-50">
      <div className="max-w-5xl mx-auto px-4 py-6">

        {/* Header */}
        <div className="flex items-center gap-3 mb-6">
          <div className="w-3 h-3 rounded-full bg-[#06C263]" />
          <h1 className="text-xl font-semibold text-[#003333]">Dashboard Protecap</h1>
        </div>

        {error && (
          <div className={`mb-4 px-4 py-3 rounded-lg text-sm ${error.startsWith('✓') ? 'bg-green-50 text-green-700 border border-green-200' : 'bg-red-50 text-red-700 border border-red-200'}`}>
            {error}
            <button onClick={() => setError('')} className="ml-2 opacity-50 hover:opacity-100">×</button>
          </div>
        )}

        {/* Tabs */}
        <div className="flex border-b border-gray-200 mb-6">
          {tabs.map(t => (
            <button key={t.id} onClick={() => setActiveTab(t.id)}
              className={`px-5 py-2.5 text-sm font-medium border-b-2 transition-colors ${activeTab === t.id ? 'border-[#06C263] text-[#06C263]' : 'border-transparent text-gray-500 hover:text-gray-700'}`}>
              {t.label}
            </button>
          ))}
          {saving && <span className="ml-auto self-center text-xs text-gray-400 animate-pulse">Guardando…</span>}
          {loading && <span className="ml-auto self-center text-xs text-gray-400 animate-pulse">Cargando…</span>}
        </div>

        {/* Tab: Carga diaria */}
        {activeTab === 'carga' && (
          <div className="bg-white border rounded-xl p-6 shadow-sm">
            <h3 className="font-semibold text-gray-800 mb-2">Carga diaria de cobros</h3>
            <p className="text-sm text-gray-500 mb-5">El archivo debe tener la fecha en el nombre (ej: <code className="bg-gray-100 px-1 rounded">14-05-2026_Comercio.xlsx</code>). Se detecta la forma de cobro por el nombre.</p>
            <label className="inline-flex items-center gap-2 px-5 py-2.5 bg-[#06C263] text-white rounded-lg text-sm cursor-pointer hover:bg-[#05a854] transition-all font-medium">
              📤 Subir archivo del día
              <input type="file" accept=".xlsx" className="hidden" onChange={handleFile} />
            </label>
            <div className="mt-6 grid grid-cols-2 gap-3 text-sm text-gray-500">
              <div className="bg-gray-50 rounded-lg p-3">
                <div className="font-medium text-gray-700 mb-1">Detección de forma</div>
                <div>· <code className="text-xs bg-gray-100 px-1 rounded">Comercio</code> → COMERCIO</div>
                <div>· <code className="text-xs bg-gray-100 px-1 rounded">Meridian</code> → MERIDIAN</div>
                <div>· <code className="text-xs bg-gray-100 px-1 rounded">Fiserv / Tarjeta</code> → TARJETA FISERV</div>
                <div>· <code className="text-xs bg-gray-100 px-1 rounded">CR / Regional</code> → CREDITO REGIONAL</div>
              </div>
              <div className="bg-gray-50 rounded-lg p-3">
                <div className="font-medium text-gray-700 mb-1">Qué se guarda</div>
                <div>· Fecha, Crédito, Monto, Forma → hoja <strong>Cobros</strong></div>
                <div>· Declarado, Cobrado, Sobrante → hoja <strong>Sobrantes</strong></div>
                <div className="text-xs mt-2 text-gray-400">El resto lo completa el BUSCARV de la sheet</div>
              </div>
            </div>
          </div>
        )}

        {/* Tab: Cobros */}
        {activeTab === 'cobros' && (
          <div className="bg-white border rounded-xl shadow-sm overflow-hidden">
            <div className="p-4 border-b flex items-center justify-between">
              <h3 className="font-semibold text-gray-800">Cobros</h3>
              <span className="text-sm text-gray-500">{cobros.length} registros</span>
            </div>
            <div className="overflow-x-auto max-h-[500px] overflow-y-auto">
              <table className="w-full text-sm">
                <thead className="sticky top-0 bg-gray-50 z-10">
                  <tr>
                    {['Fecha', 'Crédito', 'Monto', 'Forma'].map(h => (
                      <th key={h} className="px-4 py-3 text-left text-xs font-semibold text-gray-500 uppercase tracking-wide border-b">{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {cobros.length === 0 ? (
                    <tr><td colSpan={4} className="px-4 py-10 text-center text-gray-400">Sin cobros registrados</td></tr>
                  ) : cobros.map((r, i) => (
                    <tr key={i} className="border-b hover:bg-gray-50">
                      <td className="px-4 py-2.5 text-gray-600">{fmtDFull(r.fecha)}</td>
                      <td className="px-4 py-2.5 font-mono text-gray-700">{r.credito}</td>
                      <td className="px-4 py-2.5 text-right font-mono text-[#003333] font-semibold">{ARS(r.monto)}</td>
                      <td className="px-4 py-2.5 text-gray-500">{r.forma}</td>
                    </tr>
                  ))}
                </tbody>
                {cobros.length > 0 && (
                  <tfoot className="sticky bottom-0 bg-white border-t-2 border-gray-200">
                    <tr>
                      <td colSpan={2} className="px-4 py-3 font-semibold text-gray-700">Total</td>
                      <td className="px-4 py-3 text-right font-mono font-bold text-[#06C263]">{ARS(cobros.reduce((a, r) => a + r.monto, 0))}</td>
                      <td />
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>
          </div>
        )}

        {/* Tab: Reintegros */}
        {activeTab === 'reintegros' && (
          <div className="bg-white border rounded-xl p-5 shadow-sm">
            <h3 className="font-semibold text-gray-800 mb-4">Reintegros</h3>
            <div className="flex gap-2 mb-5 flex-wrap">
              <input type="date" value={reiF} onChange={e => setReiF(e.target.value)}
                className="border rounded-lg px-3 py-2 text-sm" />
              <input type="number" value={reiM} onChange={e => setReiM(e.target.value)}
                placeholder="Monto" className="border rounded-lg px-3 py-2 text-sm w-44" />
              <button onClick={addRei} disabled={!reiF || !reiM || saving}
                className="px-4 py-2 bg-[#003333] text-white rounded-lg text-sm hover:bg-[#004444] disabled:opacity-40 transition-all">
                + Agregar reintegro
              </button>
            </div>
            {reintegros.length === 0 ? (
              <p className="text-sm text-gray-400 py-4 text-center">Sin reintegros registrados</p>
            ) : (
              <table className="w-full text-sm">
                <thead>
                  <tr className="border-b">
                    <th className="text-left py-2 text-xs text-gray-500 font-semibold uppercase tracking-wide">Fecha</th>
                    <th className="text-right py-2 text-xs text-gray-500 font-semibold uppercase tracking-wide">Monto</th>
                  </tr>
                </thead>
                <tbody>
                  {reintegros.map((r, i) => (
                    <tr key={i} className="border-b hover:bg-gray-50">
                      <td className="py-2.5">{fmtDFull(r.fecha)}</td>
                      <td className="py-2.5 text-right font-mono text-[#06C263] font-semibold">{ARS(r.monto)}</td>
                    </tr>
                  ))}
                  <tr className="border-t-2 border-gray-200 font-semibold">
                    <td className="py-2.5 text-gray-600">Total reintegros</td>
                    <td className="py-2.5 text-right font-mono text-[#06C263]">{ARS(reintegros.reduce((a, r) => a + r.monto, 0))}</td>
                  </tr>
                </tbody>
              </table>
            )}
          </div>
        )}

        {/* Tab: Reversos */}
        {activeTab === 'reversos' && (
          <div className="bg-white border rounded-xl shadow-sm overflow-hidden">
            <div className="p-4 border-b flex items-center justify-between">
              <h3 className="font-semibold text-gray-800">Reversos</h3>
              <label className="inline-flex items-center gap-2 px-4 py-2 bg-[#06C263] text-white rounded-lg text-sm cursor-pointer hover:bg-[#05a854] transition-all font-medium">
                📤 Subir reversos
                <input type="file" accept=".xlsx" className="hidden" onChange={handleReversos} />
              </label>
            </div>
            <div className="overflow-x-auto max-h-[500px] overflow-y-auto">
              <table className="w-full text-sm">
                <thead className="sticky top-0 bg-gray-50 z-10">
                  <tr>
                    {['Fecha', 'Crédito', 'Monto', 'Forma'].map(h => (
                      <th key={h} className="px-4 py-3 text-left text-xs font-semibold text-gray-500 uppercase tracking-wide border-b">{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {reversos.length === 0 ? (
                    <tr><td colSpan={4} className="px-4 py-10 text-center text-gray-400">Sin reversos registrados</td></tr>
                  ) : reversos.map((r, i) => (
                    <tr key={i} className="border-b hover:bg-gray-50">
                      <td className="px-4 py-2.5 text-gray-600">{fmtDFull(r.fecha)}</td>
                      <td className="px-4 py-2.5 font-mono text-gray-700">{r.credito}</td>
                      <td className="px-4 py-2.5 text-right font-mono text-[#003333] font-semibold">{ARS(r.monto)}</td>
                      <td className="px-4 py-2.5 text-gray-500">{r.forma}</td>
                    </tr>
                  ))}
                </tbody>
                {reversos.length > 0 && (
                  <tfoot className="sticky bottom-0 bg-white border-t-2 border-gray-200">
                    <tr>
                      <td colSpan={2} className="px-4 py-3 font-semibold text-gray-700">Total</td>
                      <td className="px-4 py-3 text-right font-mono font-bold text-[#06C263]">{ARS(reversos.reduce((a, r) => a + r.monto, 0))}</td>
                      <td />
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>
          </div>
        )}

        {/* Tab: Sobrantes */}
        {activeTab === 'sobrantes' && (
          <div className="bg-white border rounded-xl shadow-sm overflow-hidden">
            <div className="p-4 border-b flex items-center justify-between">
              <h3 className="font-semibold text-gray-800">Sobrantes</h3>
              <span className="text-sm text-gray-500">{sobrantes.length} registros</span>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-sm">
                <thead className="bg-gray-50">
                  <tr>
                    {['Fecha', 'Forma', 'Declarado', 'Cobrado', 'Sobrante'].map(h => (
                      <th key={h} className="px-4 py-3 text-left text-xs font-semibold text-gray-500 uppercase tracking-wide border-b">{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {sobrantes.length === 0 ? (
                    <tr><td colSpan={5} className="px-4 py-10 text-center text-gray-400">Sin sobrantes registrados</td></tr>
                  ) : sobrantes.map((r, i) => (
                    <tr key={i} className="border-b hover:bg-gray-50">
                      <td className="px-4 py-2.5 text-gray-600">{fmtDFull(r.fecha)}</td>
                      <td className="px-4 py-2.5 text-gray-500">{r.forma}</td>
                      <td className="px-4 py-2.5 text-right font-mono text-gray-700">{ARS(r.declarado)}</td>
                      <td className="px-4 py-2.5 text-right font-mono text-gray-700">{ARS(r.cobrado)}</td>
                      <td className="px-4 py-2.5 text-right font-mono font-semibold text-red-600">{ARS(r.sobrante)}</td>
                    </tr>
                  ))}
                </tbody>
                {sobrantes.length > 0 && (
                  <tfoot className="bg-white border-t-2 border-gray-200">
                    <tr>
                      <td colSpan={4} className="px-4 py-3 font-semibold text-gray-700">Total sobrante</td>
                      <td className="px-4 py-3 text-right font-mono font-bold text-red-600">{ARS(sobrantes.reduce((a, r) => a + r.sobrante, 0))}</td>
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>
          </div>
        )}

      </div>
    </div>
  );
}
