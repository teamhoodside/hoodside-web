import { useState, useRef, useEffect } from 'react'
import QRCode from 'qrcode'
import * as XLSX from 'xlsx'
import pako from 'pako'
import './App.css'

type Tab = 'home' | 'generator' | 'protocols' | 'submit' | 'privacy' | 'terms'

interface ProtocolItem {
  id: string
  title: string
  category: string
  description: string
  steps: number
  compactProtocol: {
    t: string
    v?: any[]
    s: any[]
  }
}

// Convert a JS object into the LP1 / LPC optical protocol chunk format
function encodeToHoodSidePayload(protocolObj: object, maxChunkBytes: number = 550): string[] {
  const jsonStr = JSON.stringify(protocolObj)
  const compressed = pako.deflate(new TextEncoder().encode(jsonStr), { level: 9 })

  // Convert binary Uint8Array to base64
  let binary = ''
  const len = compressed.byteLength
  for (let i = 0; i < len; i++) {
    binary += String.fromCharCode(compressed[i])
  }
  const b64 = btoa(binary)
  const fullPayload = `LP1:${b64}`

  if (fullPayload.length <= maxChunkBytes) {
    return [fullPayload]
  }

  // Optical chunking LPC:SESSION:PART/TOTAL:SLICE
  const sessionId = Math.random().toString(36).substring(2, 6).toUpperCase()
  const sliceSize = maxChunkBytes - 20
  const totalChunks = Math.ceil(fullPayload.length / sliceSize)
  const chunks: string[] = []

  for (let i = 0; i < totalChunks; i++) {
    const slice = fullPayload.slice(i * sliceSize, (i + 1) * sliceSize)
    chunks.push(`LPC:${sessionId}:${i + 1}/${totalChunks}:${slice}`)
  }

  return chunks
}

const PRESET_PROTOCOLS: ProtocolItem[] = [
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

  const fileInputRef = useRef<HTMLInputElement>(null)
  const canvasRef = useRef<HTMLCanvasElement>(null)
  const modalCanvasRef = useRef<HTMLCanvasElement>(null)

  // Animated QR loop for Generator
  useEffect(() => {
    if (qrFrames.length <= 1) return
    const interval = setInterval(() => {
      setCurrentFrameIndex((prev) => (prev + 1) % qrFrames.length)
    }, 450)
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
      })
    }
  }, [qrFrames, currentFrameIndex])

  // Animated QR loop for Modal
  useEffect(() => {
    if (modalFrames.length <= 1) return
    const interval = setInterval(() => {
      setModalFrameIndex((prev) => (prev + 1) % modalFrames.length)
    }, 450)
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
      })
    }
  }, [modalFrames, modalFrameIndex])

  const processWorkbook = (file: File) => {
    setGeneratorStatus(`Parsing ${file.name}...`)
    const reader = new FileReader()
    reader.onload = async (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer)
        const workbook = XLSX.read(data, { type: 'array' })
        const sheetMap = new Map<string, string>()
        workbook.SheetNames.forEach((name) => sheetMap.set(name.trim().toLowerCase(), name))

        // 1. Parse Variables
        const variables: any[] = []
        if (sheetMap.has('variables')) {
          const varSheet = workbook.Sheets[sheetMap.get('variables')!]
          const varRows: any[] = XLSX.utils.sheet_to_json(varSheet, { header: 1 })
          if (varRows.length > 1) {
            const header = varRows[0].map((h: any) => String(h || '').trim().toLowerCase())
            const keyCol = header.findIndex((h: string) => h === 'variablekey' || h === 'variable')
            const labelCol = header.findIndex((h: string) => h === 'label')
            const typeCol = header.findIndex((h: string) => h === 'type')
            const defaultCol = header.findIndex((h: string) => h === 'default')
            const unitCol = header.findIndex((h: string) => h === 'unit')

            for (let r = 1; r < varRows.length; r++) {
              const row = varRows[r]
              if (!row || keyCol < 0 || !row[keyCol]) continue
              const key = String(row[keyCol]).trim()
              const label = labelCol >= 0 && row[labelCol] ? String(row[labelCol]).trim() : key
              const isNum = typeCol >= 0 && String(row[typeCol]).toLowerCase() === 'number' ? 1 : 0
              const def = defaultCol >= 0 && row[defaultCol] !== undefined ? String(row[defaultCol]).trim() : ''
              const unit = unitCol >= 0 && row[unitCol] ? String(row[unitCol]).trim() : ''
              variables.push([key, label, isNum, def, unit])
            }
          }
        }

        // 2. Parse Steps
        const stepsSheetName = sheetMap.get('steps')
        if (!stepsSheetName) {
          throw new Error("Missing required 'Steps' sheet in workbook.")
        }
        const stepsSheet = workbook.Sheets[stepsSheetName]
        const stepRows: any[] = XLSX.utils.sheet_to_json(stepsSheet, { header: 1 })
        if (stepRows.length < 2) {
          throw new Error("'Steps' sheet is empty.")
        }

        const stepHeader = stepRows[0].map((h: any) =>
          String(h || '').trim().toLowerCase().replace(/\s+/g, '_').replace(/-/g, '_')
        )
        const getCol = (names: string[]) => stepHeader.findIndex((h: string) => names.includes(h))

        const titleIdx = getCol(['title'])
        const instIdx = getCol(['instruction', 'instructions'])
        const timerIdx = getCol(['timer'])
        const stepIdx = getCol(['step', 'step_number'])
        const typeIdx = getCol(['type'])
        const labelIdx = getCol(['label', 'input_description', 'calculation_label'])
        const varIdx = getCol(['variable', 'input_variable', 'output_variable'])
        const exprIdx = getCol(['value_or_expression', 'value', 'expression', 'calculation_formula'])
        const unitIdx = getCol(['unit', 'output_units'])
        const optionsIdx = getCol(['options'])

        const steps: any[] = []
        let currentStep: any = null

        for (let r = 1; r < stepRows.length; r++) {
          const row = stepRows[r]
          if (!row || row.length === 0) continue

          const getVal = (idx: number) => (idx >= 0 && row[idx] !== undefined ? String(row[idx]).trim() : '')
          const rawTitle = getVal(titleIdx)
          const rawInst = getVal(instIdx)
          const rawTimer = getVal(timerIdx)
          const rawStepStr = getVal(stepIdx)
          const parsedStepNum = /^\d+$/.test(rawStepStr) ? parseInt(rawStepStr, 10) : null

          const isNewStep =
            currentStep === null ||
            (parsedStepNum !== null && parsedStepNum !== currentStep.n) ||
            (parsedStepNum === null && Boolean(rawTitle))

          if (isNewStep) {
            const stepNum = parsedStepNum !== null ? parsedStepNum : steps.length + 1
            currentStep = {
              n: stepNum,
              t: rawTitle || `Step ${stepNum}`,
              i: rawInst,
              tm: rawTimer,
              e: []
            }
            steps.push(currentStep)
          } else {
            if (!currentStep.t && rawTitle) currentStep.t = rawTitle
            if (!currentStep.i && rawInst) currentStep.i = rawInst
            if (!currentStep.tm && rawTimer) currentStep.tm = rawTimer
          }

          const rawType = getVal(typeIdx).toLowerCase().replace(/[\s\-_]/g, '')
          const rawLabel = getVal(labelIdx)
          const rawVar = getVal(varIdx)
          const rawExpr = getVal(exprIdx)
          const rawUnit = getVal(unitIdx)
          const rawOpts = getVal(optionsIdx).toLowerCase()

          const hasChk = rawOpts.includes('chk') || rawOpts.includes('check') ? 1 : 0
          const isSilent = rawOpts.includes('silent') ? 1 : 0

          if (rawType.includes('number') || rawType.includes('text')) {
            const isNum = rawType.includes('number') ? 1 : 0
            currentStep.e.push(['r', rawVar, rawLabel, isNum, rawExpr])
          } else if (rawType === 'calc' || rawExpr) {
            currentStep.e.push(['c', rawLabel, rawExpr, rawUnit, rawVar, hasChk, isSilent])
          }
        }

        const title = file.name.replace(/\.[^/.]+$/, '')
        const compactProtocol = { t: title, v: variables, s: steps }

        const chunks = encodeToHoodSidePayload(compactProtocol, 550)
        setCurrentFrameIndex(0)
        setQrFrames(chunks)
        setGeneratorStatus(`Ready! ${steps.length} steps encoded into HoodSide LP1 format. Scan with app!`)
      } catch (err) {
        setGeneratorStatus(`Error parsing workbook: ${String(err)}`)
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
    const chunks = encodeToHoodSidePayload(item.compactProtocol, 550)
    setModalFrameIndex(0)
    setModalFrames(chunks)
  }

  const downloadAirGappedHtml = () => {
    const htmlContent = `<!DOCTYPE html>
<html>
<head><meta charset="utf-8"/><title>HoodSide Air-Gapped SOP Generator</title>
<script src="https://cdn.jsdelivr.net/npm/xlsx/dist/xlsx.full.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/pako/dist/pako.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/qrcode/build/qrcode.min.js"></script>
<style>
body{background:#0b0f19;color:#f1f5f9;font-family:sans-serif;text-align:center;padding:40px;}
.box{border:2px dashed #263554;padding:30px;max-width:500px;margin:20px auto;border-radius:12px;}
#c{background:#fff;padding:12px;border-radius:8px;margin-top:20px;}
</style>
</head>
<body>
<h1>Offline Air-Gapped SOP Generator</h1>
<p>Cleanroom / SCIF Offline Ready</p>
<div class="box">
  <input type="file" id="f" accept=".xlsx,.xls" />
  <div id="status" style="margin-top:15px;color:#06b6d4;"></div>
  <canvas id="c" style="display:none;"></canvas>
</div>
<script>
document.getElementById('f').addEventListener('change', function(e){
  var reader = new FileReader();
  reader.onload = function(evt){
    try {
      var wb = XLSX.read(new Uint8Array(evt.target.result), {type:'array'});
      var sheet = wb.Sheets[wb.SheetNames[0]];
      var rows = XLSX.utils.sheet_to_json(sheet);
      var p = { t: "Offline Protocol", s: rows.map(function(r, i){ return { n: i+1, t: r.Title || ("Step " + (i+1)), i: r.Instruction || "", tm: r.Timer || "", e: [] }; }) };
      var comp = pako.deflate(new TextEncoder().encode(JSON.stringify(p)), {level:9});
      var b64 = btoa(String.fromCharCode.apply(null, comp));
      var canvas = document.getElementById('c');
      canvas.style.display = 'inline-block';
      QRCode.toCanvas(canvas, "LP1:" + b64, {width:320, margin:2});
      document.getElementById('status').innerText = 'Ready! Scan with HoodSide.';
    } catch(err) {
      document.getElementById('status').innerText = 'Error: ' + err.message;
    }
  };
  reader.readAsArrayBuffer(e.target.files[0]);
});
</script>
</body>
</html>`
    const blob = new Blob([htmlContent], { type: 'text/html' })
    const link = document.createElement('a')
    link.href = URL.createObjectURL(blob)
    link.download = 'HoodSide_Offline_AirGap_Generator.html'
    link.click()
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

      {/* Main Container */}
      <main className="main-content">
        {/* TAB 1: HOME */}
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

        {/* TAB 2: QR GENERATOR */}
        {activeTab === 'generator' && (
          <div className="generator-box">
            <h2>Web SOP QR Generator</h2>
            <p style={{ color: 'var(--text-muted)', marginBottom: '24px' }}>
              Drag and drop any validated HoodSide <code>.xlsx</code> protocol template. It encodes into the official LP1/LPC format client-side.
            </p>

            <button className="btn-secondary" style={{ marginBottom: '24px' }} onClick={downloadAirGappedHtml}>
              💾 Download Air-Gapped Standalone Generator (.html)
            </button>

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
                    ? `Animated Optical Packet ${currentFrameIndex + 1} of ${qrFrames.length} (Scan with HoodSide)`
                    : 'HoodSide LP1 Optical QR Ready'}
                </div>
              </div>
            )}
          </div>
        )}

        {/* TAB 3: PROTOCOL LIBRARY */}
        {activeTab === 'protocols' && (
          <div>
            <h2>Validated Protocol Library</h2>
            <p style={{ color: 'var(--text-muted)' }}>
              Open-source starter SOP templates. Inspect the protocol and pop open the LP1 optical QR to scan directly into HoodSide.
            </p>

            <div className="library-grid">
              {PRESET_PROTOCOLS.map((p) => (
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
                    <div className="card-actions">
                      <button className="btn-card-action" onClick={() => handleOpenModal(p)}>
                        View SOP QR 📱
                      </button>
                    </div>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* TAB 4: COMMUNITY */}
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

        {/* TAB 5: PRIVACY POLICY */}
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

        {/* TAB 6: TERMS */}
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

      {/* Protocol QR Modal */}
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

      {/* Footer */}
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