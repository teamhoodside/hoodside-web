import { useState, useRef, useEffect } from 'react'
import QRCode from 'qrcode'
import * as XLSX from 'xlsx'
import { deflate } from 'pako'
import './App.css'

type Tab = 'home' | 'generator' | 'protocols' | 'submit' | 'privacy' | 'terms'

interface ProtocolItem {
  id: string
  title: string
  category: string
  description: string
  steps: number
  compactProtocol: object
  downloadUrl?: string
}

function uint8ArrayToBase64(bytes: Uint8Array): string {
  let binary = ''
  const len = bytes.byteLength
  const chunkSize = 4096
  for (let i = 0; i < len; i += chunkSize) {
    const slice = bytes.subarray(i, Math.min(i + chunkSize, len))
    for (let j = 0; j < slice.length; j++) {
      binary += String.fromCharCode(slice[j])
    }
  }
  return btoa(binary)
}

function encodeToHoodSidePayload(compactObj: object, maxChunkBytes: number = 600): string[] {
  const jsonStr = JSON.stringify(compactObj)
  const compressed = deflate(new TextEncoder().encode(jsonStr))
  const fullPayload = 'LP1:' + uint8ArrayToBase64(compressed)

  const totalBytes = new TextEncoder().encode(fullPayload).length
  if (totalBytes <= maxChunkBytes) {
    return [fullPayload]
  }

  const sessionId = Math.random().toString(36).substring(2, 6).toUpperCase()
  const headerReserve = 18
  const sliceSize = maxChunkBytes - headerReserve
  const totalParts = Math.ceil(fullPayload.length / sliceSize)
  const chunks: string[] = []

  for (let i = 0; i < totalParts; i++) {
    const slice = fullPayload.substring(i * sliceSize, (i + 1) * sliceSize)
    chunks.push(`LPC:${sessionId}:${i + 1}/${totalParts}:${slice}`)
  }

  return chunks
}

function extractTableFromWorkbook(workbook: any, rawSource: string) {
  let targetSheetName = ''
  let targetRange: string | undefined = undefined
  const trimmed = String(rawSource || '').trim().replace(/^=/, '')

  const names = workbook.Workbook?.Names || []
  const foundNamedRange = names.find((n: any) => n.Name && n.Name.toLowerCase() === trimmed.toLowerCase())
  const refToParse = (foundNamedRange && (foundNamedRange as any).Ref) ? (foundNamedRange as any).Ref : trimmed

  if (refToParse.includes('!')) {
    const parts = refToParse.split('!')
    targetSheetName = parts[0].replace(/^['"]|['"]$/g, '')
    targetRange = parts[1].replace(/\$/g, '')
  } else {
    const matchingSheet = workbook.SheetNames.find((s: string) => s.toLowerCase() === refToParse.toLowerCase())
    if (matchingSheet) {
      targetSheetName = matchingSheet
    } else {
      const fallbackSheet = workbook.SheetNames.find((s: string) => !['variables', 'steps'].includes(s.toLowerCase())) || workbook.SheetNames[0]
      targetSheetName = fallbackSheet
      targetRange = refToParse.replace(/\$/g, '')
    }
  }

  const actualSheetKey = Object.keys(workbook.Sheets).find((k) => k.toLowerCase() === targetSheetName.toLowerCase())
  const sheet = actualSheetKey ? workbook.Sheets[actualSheetKey] : undefined
  if (!sheet) return { headers: ['Error'], rows: [[`Sheet "${targetSheetName}" not found`]] }

  const rangeToUse = targetRange || sheet['!ref']
  if (!rangeToUse) return { headers: [], rows: [] }

  try {
    const decodedRange = XLSX.utils.decode_range(rangeToUse)
    const rawGrid: string[][] = []

    for (let r = decodedRange.s.r; r <= decodedRange.e.r; r++) {
      const rowCells: string[] = []
      for (let c = decodedRange.s.c; c <= decodedRange.e.c; c++) {
        const cellAddress = XLSX.utils.encode_cell({ r, c })
        const cell = sheet[cellAddress]
        let cellValue = ''
        if (cell) {
          if (cell.v !== undefined && cell.v !== null) cellValue = String(cell.v).trim()
          else if (cell.w !== undefined && cell.w !== null) cellValue = String(cell.w).trim()
          else if (cell.f) cellValue = String(cell.f).trim()
        }
        rowCells.push(cellValue)
      }
      rawGrid.push(rowCells)
    }

    if (rawGrid.length === 0) return { headers: [], rows: [] }
    let headerRowIdx = 0
    while (headerRowIdx < rawGrid.length && (!rawGrid[headerRowIdx] || rawGrid[headerRowIdx].every((c) => c === ''))) {
      headerRowIdx++
    }
    if (headerRowIdx >= rawGrid.length) return { headers: [], rows: [] }

    const headers = (rawGrid[headerRowIdx] || []).map((h: any) => String(h ?? '').trim())
    let maxCols = headers.length
    for (let r = headerRowIdx + 1; r < rawGrid.length; r++) {
      if (rawGrid[r] && rawGrid[r].length > maxCols) maxCols = rawGrid[r].length
    }
    while (headers.length < maxCols) headers.push('')

    const rows: string[][] = []
    for (let r = headerRowIdx + 1; r < rawGrid.length; r++) {
      const row = rawGrid[r] || []
      if (row.every((c: any) => c === '')) continue
      const rowCells: string[] = []
      for (let c = 0; c < maxCols; c++) rowCells.push(String(row[c] ?? '').trim())
      rows.push(rowCells)
    }
    return { headers, rows }
  } catch (err: any) {
    return { headers: ['Error'], rows: [[err.message || 'Could not parse table']] }
  }
}

function parseWorkbookToCompact(workbook: any, defaultTitle: string) {
  const variables: any[] = []
  const varSheetKey = workbook.SheetNames.find((s: string) => s.toLowerCase() === 'variables')
  if (varSheetKey) {
    const rawVars: any[] = XLSX.utils.sheet_to_json(workbook.Sheets[varSheetKey])
    rawVars.forEach((row: any) => {
      const key = String(row.VariableKey || row.variablekey || row.Variable || row.variable || '').trim()
      if (key) {
        variables.push([
          key,
          String(row.Label || row.label || key).trim(),
          String(row.Type || row.type || 'text').toLowerCase() === 'number' ? 1 : 0,
          String(row.Default ?? row.default ?? ''),
          row.Unit || row.unit ? String(row.Unit || row.unit).trim() : ''
        ])
      }
    })
  }

  const stepsSheetKey = workbook.SheetNames.find((s: string) => s.toLowerCase() === 'steps')
  if (!stepsSheetKey) throw new Error("Missing required 'Steps' worksheet")

  const rawSteps: any[] = XLSX.utils.sheet_to_json(workbook.Sheets[stepsSheetKey], { defval: '' })
  const steps: any[] = []
  let currentStep: any = null

  rawSteps.forEach((rawRow: any) => {
    const row: Record<string, any> = {}
    Object.entries(rawRow).forEach(([k, v]) => {
      row[k.trim().toLowerCase().replace(/[\s-]+/g, '_')] = v
    })

    const rawTitle = String(row['title'] || '').trim()
    const rawInstruction = String(row['instruction'] || '').trim()
    const rawTimer = String(row['timer'] || '').trim()
    const rawStepVal = row['step']
    const parsedStepVal = rawStepVal !== undefined && String(rawStepVal).trim() !== '' ? parseInt(String(rawStepVal), 10) : undefined

    const isNewStep = !currentStep || (parsedStepVal !== undefined && parsedStepVal !== currentStep.n) || (parsedStepVal === undefined && rawTitle !== '')

    if (isNewStep) {
      const stepNumber = parsedStepVal !== undefined ? parsedStepVal : steps.length + 1
      currentStep = {
        n: stepNumber,
        t: rawTitle || `Step ${stepNumber}`,
        i: rawInstruction || '',
        tm: rawTimer || '',
        e: []
      }
      steps.push(currentStep)
    } else {
      if (!currentStep.t && rawTitle) currentStep.t = rawTitle
      if (!currentStep.i && rawInstruction) currentStep.i = rawInstruction
      if (!currentStep.tm && rawTimer) currentStep.tm = rawTimer
    }

    const rawType = String(row['type'] || '').trim().toLowerCase()
    const cleanType = rawType.replace(/[\s_-]+/g, '')
    const rawLabel = String(row['label'] || row['input_description'] || row['calculation_label'] || '').trim()
    const rawVar = String(row['variable'] || row['input_variable'] || row['output_variable'] || '').trim()
    const rawValExpr = String(row['value_or_expression'] ?? row['value'] ?? row['expression'] ?? row['calculation_formula'] ?? '').trim()
    const rawUnit = String(row['unit'] || row['output_units'] || '').trim()
    const rawOptions = String(row['options'] || '').trim()
    const rawOptionsLower = rawOptions.toLowerCase()
    const hasCheckbox = rawOptionsLower.includes('chk') || rawOptionsLower.includes('check') ? 1 : 0
    const isSilent = rawOptionsLower.includes('silent') || String(row['silent'] ?? '').toLowerCase() === 'true' || String(row['silent'] ?? '').toLowerCase() === 'yes' ? 1 : 0
    const scaleMatch = rawOptions.match(/scale:([a-zA-Z0-9_.]+)/i)
    const scaleVar = scaleMatch ? scaleMatch[1].trim() : ''

    if (cleanType === 'platemap' || cleanType === 'plate') {
      const { headers, rows } = extractTableFromWorkbook(workbook, rawValExpr || rawLabel)
      currentStep.e.push(['pm', rawLabel || 'Plate Map', rawValExpr, headers, rows])
    } else if (cleanType === 'table') {
      const { headers, rows } = extractTableFromWorkbook(workbook, rawValExpr || rawLabel)
      currentStep.e.push(['tb', rawLabel || 'Reference Table', rawValExpr, headers, rows, scaleVar, hasCheckbox])
    } else if (cleanType === 'number' || cleanType === 'text') {
      currentStep.e.push(['r', rawVar, rawLabel, cleanType === 'number' ? 1 : 0, rawValExpr])
    } else if (cleanType === 'calc' || rawValExpr) {
      currentStep.e.push(['c', rawLabel, rawValExpr, rawUnit, rawVar, hasCheckbox, isSilent])
    }
  })

  return {
    t: defaultTitle || 'Standard Laboratory Protocol',
    v: variables,
    s: steps
  }
}

const DEFAULT_PRESET_PROTOCOLS: ProtocolItem[] = [
  {
    id: 'bradford-assay',
    title: 'Bradford Protein Assay',
    category: 'Biochemistry',
    description: 'Standard 96-well microplate colorimetric total protein quantification assay using Coomassie G-250.',
    steps: 7,
    compactProtocol: {
      t: 'Bradford Protein Assay',
      v: [
        ['sampleCount', 'Sample Count', 1, '12', 'samples'],
        ['cuvetteVol', 'Working Volume', 1, '250', 'µL']
      ],
      s: [
        { n: 1, t: 'Thaw Samples', i: 'Thaw BSA standards and protein samples on wet ice.', tm: '5m', e: [] },
        { n: 2, t: 'Serial Dilutions', i: 'Prepare serial dilutions of BSA standard (0 to 2 mg/mL).', tm: '10m', e: [] },
        { n: 3, t: 'Load Microplate', i: 'Pipette 5 µL of standard and unknown samples into 96-well plate.', tm: '8m', e: [] },
        {
          n: 4,
          t: 'Add Reagent',
          i: 'Add Coomassie Bradford reagent to each well.',
          tm: '4m',
          e: [['c', 'Total Reagent Needed', '{sampleCount} * {cuvetteVol}', 'µL', 'totalReagent', 0, 0]]
        },
        { n: 5, t: 'Plate Agitation', i: 'Mix plate thoroughly on microplate shaker for 30 seconds.', tm: '30s', e: [] },
        { n: 6, t: 'Incubation', i: 'Incubate at room temperature protected from light.', tm: '10m', e: [] },
        { n: 7, t: 'Spectrophotometry', i: 'Read absorbance at 595 nm on microplate reader.', tm: '2m', e: [] }
      ]
    }
  },
  {
    id: 'western-blot-strip',
    title: 'Western Blot Mild Stripping',
    category: 'Cell Biology',
    description: 'Mild stripping buffer protocol for reprobing nitrocellulose or PVDF membranes.',
    steps: 5,
    compactProtocol: {
      t: 'Western Blot Stripping',
      v: [['bufferVol', 'Stripping Buffer Vol', 1, '20', 'mL']],
      s: [
        { n: 1, t: 'Submerge Membrane', i: 'Submerge membrane in mild stripping buffer (pH 2.2 glycine/SDS).', tm: '15m', e: [] },
        { n: 2, t: 'PBS Washes', i: 'Wash membrane twice with 1x PBS for 10 minutes each on rocker.', tm: '20m', e: [] },
        { n: 3, t: 'TBST Washes', i: 'Wash twice with 1x TBST for 5 minutes each.', tm: '10m', e: [] },
        { n: 4, t: 'Re-block Membrane', i: 'Re-block membrane in 5% BSA/TBST on orbital rocker.', tm: '60m', e: [] },
        { n: 5, t: 'Secondary Probing', i: 'Incubate with secondary loading control antibody.', tm: '120m', e: [] }
      ]
    }
  },
  {
    id: 'c1v1-dilution',
    title: 'Serial C1V1 Dilution',
    category: 'General Lab',
    description: 'Step-by-step mastermix reagent dilution with explicit volume checks.',
    steps: 4,
    compactProtocol: {
      t: 'Serial C1V1 Dilution',
      v: [
        ['stockConc', 'Stock Conc', 1, '100', 'mM'],
        ['targetConc', 'Target Conc', 1, '10', 'mM']
      ],
      s: [
        { n: 1, t: 'Label Tubes', i: 'Label four 1.5 mL tubes (1:10, 1:100, 1:1000, 1:10000).', tm: '2m', e: [] },
        { n: 2, t: 'Dispense Diluent', i: 'Dispense 900 µL of sterile PBS diluent into each tube.', tm: '3m', e: [] },
        { n: 3, t: 'Tube 1 Transfer', i: 'Transfer 100 µL of stock into Tube 1, pulse vortex 5 sec.', tm: '1m', e: [] },
        { n: 4, t: 'Serial Transfer', i: 'Transfer 100 µL progressively down tubes 2 through 4.', tm: '4m', e: [] }
      ]
    }
  }
]

export default function App() {
  const [activeTab, setActiveTab] = useState<Tab>('home')
  const [dragActive, setDragActive] = useState(false)
  const [generatorStatus, setGeneratorStatus] = useState<string>('')
  const [qrFrames, setQrFrames] = useState<string[]>([])
  const [currentFrameIndex, setCurrentFrameIndex] = useState(0)
  const [modalProtocol, setModalProtocol] = useState<ProtocolItem | null>(null)
  const [modalFrames, setModalFrames] = useState<string[]>([])
  const [modalFrameIndex, setModalFrameIndex] = useState(0)
  const [protocols, setProtocols] = useState<ProtocolItem[]>(DEFAULT_PRESET_PROTOCOLS)
  const [loadingProtocols, setLoadingProtocols] = useState<boolean>(false)

  const fileInputRef = useRef<HTMLInputElement>(null)
  const canvasRef = useRef<HTMLCanvasElement>(null)
  const modalCanvasRef = useRef<HTMLCanvasElement>(null)

  // Auto-populate protocols from public/protocols/index.json
  useEffect(() => {
    async function fetchDynamicProtocols() {
      try {
        setLoadingProtocols(true)
        const res = await fetch('/protocols/index.json')
        if (!res.ok) return
        const manifest: Array<{ filename: string; category?: string; description?: string }> = await res.json()
        if (!Array.isArray(manifest) || manifest.length === 0) return

        const loadedItems: ProtocolItem[] = []
        for (const entry of manifest) {
          try {
            const fileRes = await fetch(`/protocols/${entry.filename}`)
            if (!fileRes.ok) continue
            const buffer = await fileRes.arrayBuffer()
            const data = new Uint8Array(buffer)
            const workbook = XLSX.read(data, { type: 'array', cellFormula: true, cellNF: true, cellText: true })
            const title = entry.filename.replace(/\.[^/.]+$/, '').replace(/_/g, ' ')
            const compact = parseWorkbookToCompact(workbook, title)
            loadedItems.push({
              id: entry.filename,
              title: compact.t || title,
              category: entry.category || 'Validated SOP',
              description: entry.description || `Validated workbook containing ${compact.s.length} steps.`,
              steps: compact.s.length,
              compactProtocol: compact,
              downloadUrl: `/protocols/${entry.filename}`
            })
          } catch (e) {
            console.warn(`Could not parse protocol file ${entry.filename}:`, e)
          }
        }

        if (loadedItems.length > 0) {
          setProtocols([...loadedItems, ...DEFAULT_PRESET_PROTOCOLS])
        }
      } catch (err) {
        console.info('Using default starter protocols.')
      } finally {
        setLoadingProtocols(false)
      }
    }

    fetchDynamicProtocols()
  }, [])

  // Animated QR loop for Generator
  useEffect(() => {
    if (qrFrames.length <= 1) return
    const interval = setInterval(() => {
      setCurrentFrameIndex((prev) => (prev + 1) % qrFrames.length)
    }, 400)
    return () => clearInterval(interval)
  }, [qrFrames])

  // Draw Generator QR
  useEffect(() => {
    if (qrFrames.length > 0 && canvasRef.current) {
      QRCode.toCanvas(canvasRef.current, qrFrames[currentFrameIndex], {
        width: 320,
        margin: 2,
        errorCorrectionLevel: 'L',
        color: { dark: '#000000', light: '#ffffff' }
      }).catch((e: any) => console.error('Canvas render error:', e))
    }
  }, [qrFrames, currentFrameIndex])

  // Animated QR loop for Modal
  useEffect(() => {
    if (modalFrames.length <= 1) return
    const interval = setInterval(() => {
      setModalFrameIndex((prev) => (prev + 1) % modalFrames.length)
    }, 400)
    return () => clearInterval(interval)
  }, [modalFrames])

  // Draw Modal QR
  useEffect(() => {
    if (modalFrames.length > 0 && modalCanvasRef.current) {
      QRCode.toCanvas(modalCanvasRef.current, modalFrames[modalFrameIndex], {
        width: 300,
        margin: 2,
        errorCorrectionLevel: 'L',
        color: { dark: '#000000', light: '#ffffff' }
      }).catch((e: any) => console.error('Modal canvas render error:', e))
    }
  }, [modalFrames, modalFrameIndex])

  const processWorkbook = (file: File) => {
    setGeneratorStatus(`Parsing ${file.name}...`)
    const reader = new FileReader()
    reader.onload = async (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer)
        const workbook = XLSX.read(data, {
          type: 'array',
          cellFormula: true,
          cellNF: true,
          cellText: true
        })

        const title = file.name.replace(/\.[^/.]+$/, '')
        const compactProtocol = parseWorkbookToCompact(workbook, title)

        const chunks = encodeToHoodSidePayload(compactProtocol, 600)
        setCurrentFrameIndex(0)
        setQrFrames(chunks)
        setGeneratorStatus(
          `Success: "${title}" parsed! ${compactProtocol.s.length} steps generated ${chunks.length} optical QR code${chunks.length === 1 ? '' : 's'}.`
        )
      } catch (err: any) {
        setGeneratorStatus(`Error reading spreadsheet: ${err.message || String(err)}`)
      }
    }
    reader.readAsArrayBuffer(file)
  }

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault()
    setDragActive(false)
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      processWorkbook(e.dataTransfer.files[0])
    }
  }

  const handleOpenModal = (item: ProtocolItem) => {
    setModalProtocol(item)
    const chunks = encodeToHoodSidePayload(item.compactProtocol, 600)
    setModalFrameIndex(0)
    setModalFrames(chunks)
  }

  return (
    <div className="app-container">
      {/* Navigation Bar */}
      <header className="navbar">
        <div className="brand" onClick={() => setActiveTab('home')}>
          <div className="brand-icon">H</div>
          <span className="brand-name">HoodSide</span>
        </div>
        <nav className="nav-links">
          <button className={`nav-btn ${activeTab === 'home' ? 'active' : ''}`} onClick={() => setActiveTab('home')}>Home</button>
          <button className={`nav-btn ${activeTab === 'generator' ? 'active' : ''}`} onClick={() => setActiveTab('generator')}>Web QR Generator</button>
          <button className={`nav-btn ${activeTab === 'protocols' ? 'active' : ''}`} onClick={() => setActiveTab('protocols')}>Protocol Library</button>
          <button className={`nav-btn ${activeTab === 'submit' ? 'active' : ''}`} onClick={() => setActiveTab('submit')}>Community</button>
        </nav>
      </header>

      {/* Main Content */}
      <main className="main-content">
        {activeTab === 'home' && (
          <div>
            <section className="hero-section">
              <div className="badge-tag">
                <span>🛡️ Cleanroom & Biosafety Cabinet Ready</span>
              </div>
              <h1 className="hero-title">
                The Touchless SOP Protocol Runner for <span className="gradient-text">Wet-Lab Scientists</span>
              </h1>
              <p className="hero-sub">
                Designed for laminar flow hoods and cleanrooms. Transfer complex Excel protocols air-gapped straight off your monitor screen with zero cloud lag and zero contamination risk.
              </p>
              <div className="hero-ctas">
                <button className="btn-primary" onClick={() => setActiveTab('generator')}>
                  Launch Web SOP Generator ⚡
                </button>
                <button className="btn-secondary" onClick={() => setActiveTab('protocols')}>
                  Browse Starter SOPs
                </button>
              </div>
            </section>

            <div className="features-grid">
              <div className="feature-card">
                <div className="feature-icon">🧤</div>
                <h3>Glove-Friendly Touchless Bench Runner</h3>
                <p>Large high-contrast touch targets, auto-advancing timers, and voice cues prevent sterile sash contamination.</p>
              </div>
              <div className="feature-card">
                <div className="feature-icon">⚡</div>
                <h3>Zero-Backend Air-Gap Architecture</h3>
                <p>Spreadsheets convert directly into animated high-density visual optical data packets. No IT compliance barrier or internet access required.</p>
              </div>
              <div className="feature-card">
                <div className="feature-icon">📊</div>
                <h3>Excel Hotfix & Compliance Audit Trail</h3>
                <p>Adapt step parameters and hotfix volumes mid-run without overwriting master SOP templates. Exports run records cleanly back to .xlsx.</p>
              </div>
            </div>
          </div>
        )}

        {activeTab === 'generator' && (
          <div className="generator-box">
            <h2>Web SOP QR Generator</h2>
            <p style={{ color: 'var(--text-muted)', marginBottom: '24px' }}>
              Drag and drop any validated HoodSide <code>.xlsx</code> protocol template. It parses completely client-side in your browser into the official LP1/LPC optical format.
            </p>

            <div
              className={`dropzone ${dragActive ? 'drag-active' : ''}`}
              onDragOver={(e) => { e.preventDefault(); setDragActive(true); }}
              onDragLeave={() => setDragActive(false)}
              onDrop={handleDrop}
              onClick={() => fileInputRef.current?.click()}
            >
              <div className="dropzone-icon">📁</div>
              <h3>Drag & drop your .xlsx workbook here</h3>
              <p style={{ color: 'var(--text-muted)', fontSize: '14px' }}>or click to browse files from your computer</p>
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.xls"
                style={{ display: 'none' }}
                onChange={(e) => {
                  if (e.target.files && e.target.files[0]) {
                    processWorkbook(e.target.files[0])
                  }
                }}
              />
            </div>

            {generatorStatus && <p style={{ marginTop: '20px', fontWeight: 600, color: 'var(--accent-cyan)' }}>{generatorStatus}</p>}

            {qrFrames.length > 0 && (
              <div className="qr-display-container">
                <canvas ref={canvasRef} className="qr-canvas"></canvas>
                <div className="qr-meta">
                  {qrFrames.length > 1
                    ? `Animated Frame ${currentFrameIndex + 1} of ${qrFrames.length} (Scan with HoodSide App)`
                    : 'HoodSide LP1 Optical QR (Ready to Scan)'}
                </div>
              </div>
            )}
          </div>
        )}

        {activeTab === 'protocols' && (
          <div>
            <h2>Validated Protocol Library</h2>
            <p style={{ color: 'var(--text-muted)', marginBottom: '24px' }}>
              Open-source starter SOP templates. Inspect the protocol, download the original Excel workbook, or open the LP1 optical QR to scan directly into HoodSide.
            </p>

            {loadingProtocols && (
              <p style={{ color: 'var(--accent-cyan)', marginBottom: '16px' }}>Refreshing protocols from repository...</p>
            )}

            <div className="library-grid">
              {protocols.map((p) => (
                <div key={p.id} className="protocol-card">
                  <div>
                    <span className="protocol-badge">{p.category}</span>
                    <h3>{p.title}</h3>
                    <p>{p.description}</p>
                  </div>
                  <div>
                    <div style={{ fontSize: '13px', color: 'var(--text-muted)', marginBottom: '14px' }}>
                      📋 {p.steps} bench steps with built-in timers
                    </div>
                    <div className="card-actions" style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
                      <button className="btn-card-action" onClick={() => handleOpenModal(p)}>
                        View SOP QR 📱
                      </button>
                      {p.downloadUrl && (
                        <a href={p.downloadUrl} download className="btn-secondary" style={{ padding: '8px 14px', fontSize: '13px', textDecoration: 'none' }}>
                          📥 Download .xlsx
                        </a>
                      )}
                    </div>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {activeTab === 'submit' && (
          <div className="generator-box">
            <h2>Share Your SOP With The Wet-Lab Community</h2>
            <p style={{ color: 'var(--text-muted)', maxWidth: '640px', margin: '0 auto 24px' }}>
              HoodSide protocols are standardized Excel workbooks. Help other researchers avoid bench errors and contamination by contributing your validated workflows.
            </p>
            <div style={{ display: 'flex', justifyContent: 'center', gap: '16px', flexWrap: 'wrap' }}>
              <a
                href="https://github.com/teamhoodside/HoodSide/issues/new?title=Protocol+Submission"
                target="_blank"
                rel="noreferrer"
                className="btn-primary"
              >
                Submit via GitHub PR / Issue 🚀
              </a>
            </div>
          </div>
        )}

        {activeTab === 'privacy' && (
          <div className="legal-container">
            <h1>Privacy Policy</h1>
            <p><strong>Effective Date:</strong> March 2025</p>
            <p>HoodSide is engineered from the ground up for strict wet-lab and biosecurity data privacy.</p>
            <h2>1. Zero Telemetry & Air-Gapped Operation</h2>
            <p>HoodSide operates completely air-gapped on your mobile device. Protocol spreadsheets, step notes, timer settings, and hotfix audit logs never leave your device.</p>
            <h2>2. Camera Usage</h2>
            <p>The device camera is utilized strictly for optical recognition of high-density QR codes directly off monitor screens or paper binders. No video, images, or frames are ever stored or uploaded.</p>
            <h2>3. Contact</h2>
            <p>For questions regarding our privacy practices, contact us at <code>support@hoodside.com</code>.</p>
          </div>
        )}

        {activeTab === 'terms' && (
          <div className="legal-container">
            <h1>Terms of Service</h1>
            <p><strong>Effective Date:</strong> March 2025</p>
            <h2>1. Standard Wet-Lab Disclaimers</h2>
            <p>HoodSide is designed as a workflow execution and timing assistant. Researchers remain solely responsible for chemical hygiene, biosafety levels (BSL-1 to BSL-4), and experimental protocol accuracy.</p>
            <h2>2. Subscriptions & In-App Purchases</h2>
            <p>Pro subscriptions are handled securely through the Google Play Store and Apple App Store in accordance with standard store billing policies.</p>
          </div>
        )}
      </main>

      {modalProtocol && (
        <div className="modal-overlay" onClick={() => setModalProtocol(null)}>
          <div className="modal-content" onClick={(e) => e.stopPropagation()}>
            <button className="modal-close" onClick={() => setModalProtocol(null)}>×</button>
            <h3 style={{ margin: '0 0 8px' }}>{modalProtocol.title}</h3>
            <p style={{ color: 'var(--text-muted)', fontSize: '13px', margin: '0 0 16px' }}>
              Point HoodSide's camera at this screen to import instantly.
            </p>
            <div style={{ display: 'inline-block', background: '#fff', padding: '12px', borderRadius: '12px' }}>
              <canvas ref={modalCanvasRef} className="qr-canvas"></canvas>
            </div>
            {modalFrames.length > 1 && (
              <div style={{ marginTop: '8px', fontSize: '13px', color: 'var(--accent-cyan)' }}>
                Frame {modalFrameIndex + 1} of {modalFrames.length}
              </div>
            )}
            <div style={{ marginTop: '16px' }}>
              <button className="btn-secondary" onClick={() => setModalProtocol(null)}>Close</button>
            </div>
          </div>
        </div>
      )}

      <footer className="footer">
        <div>© {new Date().getFullYear()} HoodSide. Built for cleanrooms, biosafety cabinets, and wet-labs.</div>
        <div className="footer-links">
          <button onClick={() => setActiveTab('privacy')}>Privacy Policy</button>
          <span>•</span>
          <button onClick={() => setActiveTab('terms')}>Terms of Service</button>
          <span>•</span>
          <a href="https://github.com/teamhoodside" target="_blank" rel="noreferrer">GitHub</a>
        </div>
      </footer>
    </div>
  )
}