const { useEffect, useMemo, useState } = React;

function StatusLight({ status }) {
  return (
    <div className="status-card">
      <span className={`status-dot ${status.state}`}></span>
      <div>
        <div className="status-label">{status.label}</div>
        <div className="status-message">{status.message}</div>
      </div>
    </div>
  );
}

function ResultPanel({ result }) {
  if (!result) {
    return (
      <div className="result-empty">
        <h2>1분 엘리베이터 스피치</h2>
        <p>좌측에 메모를 붙여 넣고 생성하면, 여기에서 3문장 결과와 잠금화면 이미지를 함께 확인할 수 있습니다.</p>
      </div>
    );
  }

  return (
    <div className="result-content">
      <div className="result-header">
        <div>
          <div className="eyebrow">Generated Speech</div>
          <h2>{result.appName}</h2>
        </div>
        <div className="generated-at">{result.generatedAt}</div>
      </div>

      <div className="sentence-grid">
        <div className="sentence-card">
          <div className="sentence-label">WOW</div>
          <p>{result.segments.wow}</p>
        </div>
        <div className="sentence-card">
          <div className="sentence-label">NOW</div>
          <p>{result.segments.now}</p>
        </div>
        <div className="sentence-card">
          <div className="sentence-label">HOW</div>
          <p>{result.segments.how}</p>
        </div>
      </div>

      <div className="meta-row">
        <div>
          <div className="meta-label">Spreadsheet</div>
          <div className="meta-value">{result.spreadsheetPath}</div>
        </div>
        <div>
          <div className="meta-label">Source Files</div>
          <div className="meta-value">{result.sourceFiles.length ? result.sourceFiles.map((file) => file.name).join(', ') : '없음'}</div>
        </div>
      </div>

      <div className="image-card">
        <img src={result.imageUrl} alt="Generated lock screen" />
      </div>
    </div>
  );
}

function App() {
  const [appInfo, setAppInfo] = useState(null);
  const [pastedText, setPastedText] = useState('');
  const [result, setResult] = useState(null);
  const [statuses, setStatuses] = useState([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');

  const canGenerate = useMemo(() => !loading, [loading]);

  async function loadHealth() {
    const response = await fetch('/api/health');
    const data = await response.json();
    setAppInfo(data);
    setStatuses(data.statuses || []);
  }

  useEffect(() => {
    loadHealth().catch((err) => setError(err.message));
  }, []);

  async function handleGenerate(event) {
    event.preventDefault();
    setLoading(true);
    setError('');

    try {
      const response = await fetch('/api/generate', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ pastedText }),
      });
      const data = await response.json();
      if (!response.ok) {
        throw new Error(data.error || 'Generation failed');
      }
      setResult(data);
      setStatuses(data.statuses || []);
    } catch (err) {
      setError(err.message);
      await loadHealth();
    } finally {
      setLoading(false);
    }
  }

  return (
    <div className="page-shell">
      <header className="topbar">
        <div>
          <div className="eyebrow">Investor-ready summary studio</div>
          <h1>{appInfo?.appName || "Today's Elevator Speech"}</h1>
        </div>
        <button className="secondary-button" onClick={loadHealth}>상태 새로고침</button>
      </header>

      <main className="workspace-grid">
        <section className="panel input-panel">
          <div className="panel-header">
            <h2>Input</h2>
            <p>붙여 넣은 텍스트와 `Documents/company_status` 자료를 함께 읽고 요약합니다.</p>
          </div>
          <form onSubmit={handleGenerate}>
            <label className="input-label" htmlFor="pastedText">Pasted Text</label>
            <textarea
              id="pastedText"
              placeholder="회의 메모, 뉴스, 고객 반응, 투자자 업데이트 등을 붙여 넣으세요."
              value={pastedText}
              onChange={(event) => setPastedText(event.target.value)}
            />
            <div className="helper-row">
              <span>모델: {appInfo?.model || 'gpt-5.4'}</span>
              <span>자료 폴더: {appInfo?.companyStatusDir || '-'}</span>
            </div>
            <button className="primary-button" type="submit" disabled={!canGenerate}>
              {loading ? '생성 중...' : '3문장 + 잠금화면 이미지 생성'}
            </button>
          </form>
          {error ? <div className="error-box">{error}</div> : null}
        </section>

        <section className="panel result-panel">
          <ResultPanel result={result} />
        </section>
      </main>

      <footer className="status-strip panel">
        <div className="panel-header compact">
          <h2>System Status</h2>
          <p>.env, OpenAI 연결 준비 상태, 자료 폴더, 저장 경로를 확인합니다.</p>
        </div>
        <div className="status-grid">
          {statuses.map((status) => <StatusLight key={status.label} status={status} />)}
        </div>
      </footer>
    </div>
  );
}

ReactDOM.createRoot(document.getElementById('root')).render(<App />);
