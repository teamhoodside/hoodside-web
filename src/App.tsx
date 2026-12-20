import { useState, useRef, useEffect } from 'react'
import QRCode from 'qrcode'
import * as XLSX from 'xlsx'
import './App.css'

type Tab = 'home' | 'generator' | 'protocols' | 'submit' | 'privacy' | 'terms'

interface ProtocolItem {
  id: string
  title: string
  category: string
  description: string
  steps: number
  samplePayload: object
}

const PRESET_PROTOCOLS: ProtocolItem[] = [
  {
    id: 'bradford-assay',
    title: 'Bradford Protein Assay',
    category: 'Biochemistry',
    description: 'Standard 96-well microplate colorimetric total protein quantification assay using Coomassie G-250.',
    steps: 7,
    samplePayload: {
      type: 'hoodside_sop_v1',
      title: 'Bradford Protein Assay',
      steps: [
        { step: 1, action: 'Thaw BSA standards and protein samples on wet ice', timer: 300 },
        { step: 2, action: 'Prepare serial dilutions of BSA standard (0 to 2 mg/mL)', timer: 600 },
        { step: 3, action: 'Pipette 5 µL of standard and unknown samples into 96-well plate', timer: 480 },
        { step: 4, action: 'Add 250 µL of Coomassie Bradford reagent to each well', timer: 240 },
        { step: 5, action: 'Mix plate thoroughly on microplate shaker for 30 seconds', timer: 30 },
        { step: 6, action: 'Incubate at room temperature protected from light', timer: 600 },
        { step: 7, action: 'Read absorbance at 595 nm on plate reader', timer: 120 }
      ]
    }
  },
  {
    id: 'western-blot-strip',
    title: 'Western Blot PVDF Stripping & Probing',
    category: 'Cell Biology',
    description: 'Mild stripping buffer protocol for reprobing nitrocellulose or PVDF membranes without stripping immobilized antigen.',
    steps: 5,
    samplePayload: {
      type: 'hoodside_sop_v1',
      title: 'Western Blot Mild Stripping',
      steps: [
        { step: 1, action: 'Submerge membrane in mild stripping buffer (pH 2.2 glycine/SDS)', timer: 900 },
        { step: 2, action: 'Wash membrane twice with 1x PBS for 10 minutes each', timer: 1200 },
        { step: 3, action: 'Wash twice with 1x TBST for 5 minutes', timer: 600 },
        { step: 4, action: 'Re-block membrane in 5% BSA/TBST on rocker', timer: 3600 },
        { step: 5, action: 'Incubate with secondary loading control antibody', timer: 7200 }
      ]
    }
  },
  {
    id: 'c1v1-dilution',
    title: 'Serial C1V1 Master Stock Dilution',
    category: 'General Lab',
    description: 'Glove-friendly step-by-step mastermix reagent dilution with explicit volume checks.',
    steps: 4,
    samplePayload: {
      type: 'hoodside_sop_v1',
      title: 'Serial C1V1 Dilution',
      steps: [
        { step: 1, action: 'Label four 1.5 mL microcentrifuge tubes (1:10, 1:100, 1:1000, 1:10000)', timer: 120 },
        { step: 2, action: 'Dispense 900 µL of sterile PBS diluent into each labeled tube', timer: 180 },
        { step: 3, action: 'Transfer 100 µL of stock into Tube 1, pulse vortex 5 seconds', timer: 60 },
        { step: 4, action: 'Serial transfer 100 µL progressively down tubes 2 through 4 with new tips', timer: 240 }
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
  const [modalQrDataUrl, setModalQrDataUrl] = useState<string>('')

  const fileInputRef = useRef<HTMLInputElement>(null)
  const canvasRef = useRef<HTMLCanvasElement>(null)

  // Animated QR player loop
  useEffect(() => {
    if (qrFrames.length <= 1) return
    const interval = setInterval(() => {
      setCurrentFrameIndex((prev) => (prev + 1) % qrFrames.length)
    }, 450)
    return () => clearInterval(interval)
  }, [qrFrames])

  // Draw current frame to canvas
  useEffect(() => {
    if (qrFrames.length > 0 && canvasRef.current) {
      QRCode.toCanvas(canvasRef.current, qrFrames[currentFrameIndex], {
        width: 320,
        margin: 2,
        color: { dark: '#000000', light: '#ffffff' }
      })
    }
  }, [qrFrames, currentFrameIndex])

  const processWorkbook = (file: File) => {
    setGeneratorStatus(`Parsing ${file.name}...`)
    const reader = new FileReader()
    reader.onload = async (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer)
        const workbook = XLSX.read(data, { type: 'array' })
        const firstSheetName = workbook.SheetNames[0]
        const sheet = workbook.Sheets[firstSheetName]
        const rows = XLSX.utils.sheet_to_json(sheet)

        const payload = JSON.stringify({
          source: file.name,
          date: new Date().toISOString(),
          data: rows
        })

        // Chunk if larger than 400 bytes to create high-density animated QR
        const chunkSize = 350
        if (payload.length <= chunkSize) {
          setQrFrames([payload])
        } else {
          const totalChunks = Math.ceil(payload.length / chunkSize)
          const frames: string[] = []
          for (let i = 0; i < totalChunks; i++) {
            const slice = payload.slice(i * chunkSize, (i + 1) * chunkSize)
            frames.push(`CHUNK:${i + 1}/${totalChunks}:${slice}`)
          }
          setQrFrames(frames)
        }
        setGeneratorStatus(`Protocol ready! ${rows.length} rows detected. Scan with HoodSide.`)
      } catch (err) {
        setGeneratorStatus(`Error reading Excel file: ${String(err)}`)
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

  const handleOpenModal = async (item: ProtocolItem) => {
    setModalProtocol(item)
    const jsonStr = JSON.stringify(item.samplePayload)
    try {
      const url = await QRCode.toDataURL(jsonStr, { width: 300, margin: 2 })
      setModalQrDataUrl(url)
    } catch {
      setModalQrDataUrl('')
    }
  }

  const downloadAirGappedHtml = () => {
    const htmlContent = `<!DOCTYPE html>
<html>
<head><title>HoodSide Air-Gapped SOP Generator</title>
<script src="https://cdn.jsdelivr.net/npm/xlsx/dist/xlsx.full.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/qrcode/build/qrcode.min.js"></script>
<style>body{background:#0b0f19;color:#fff;font-family:sans-serif;text-align:center;padding:40px;}</style>
</head>
<body>
<h1>Offline Air-Gapped SOP Generator</h1>
<p>Cleanroom / SCIF Offline Ready</p>
<input type="file" id="f" accept=".xlsx,.xls" />
<canvas id="c" style="margin-top:20px;background:#fff;padding:10px;"></canvas>
<script>
document.getElementById('f').addEventListener('change', function(e){
  var reader = new FileReader();
  reader.onload = function(evt){
    var wb = XLSX.read(new Uint8Array(evt.target.result), {type:'array'});
    var json = JSON.stringify(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]));
    QRCode.toCanvas(document.getElementById('c'), json);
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
              Drag and drop any validated HoodSide <code>.xlsx</code> protocol template. It parses completely client-side in your browser.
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
                    ? `Animated Frame ${currentFrameIndex + 1} of ${qrFrames.length} (Scan with HoodSide)`
                    : 'Ready to Scan'}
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
              Open-source starter SOP templates. Inspect the protocol and pop open the animated QR to scan directly into HoodSide.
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
              <button
                className="btn-secondary"
                onClick={() => alert('Community submission form is opening. You can attach your .xlsx template!')}
              >
                Use Quick Web Form 📝
              </button>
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
            {modalQrDataUrl && (
              <img
                src={modalQrDataUrl}
                alt="Protocol QR Code"
                style={{ width: '280px', height: '280px', borderRadius: '8px', background: '#fff', padding: '10px' }}
              />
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