import { useEffect, useState } from 'react';

const apiBaseUrl = (import.meta.env.VITE_API_BASE_URL ?? '').replace(/\/+$/, '');

const columns = [
  ['submittedAt', 'Submitted'],
  ['personalFileNumber', 'Personal file no.'],
  ['employeeFullName', 'Employee full name'],
  ['employeeInitialsName', 'Name with initials'],
  ['gender', 'Gender'],
  ['civilStatus', 'Civil status'],
  ['nicNumber', 'Employee NIC'],
  ['dateOfBirth', 'Employee date of birth'],
  ['email', 'Email'],
  ['whatsappNumber', 'WhatsApp'],
  ['plan', 'Plan'],
  ['dependants', 'Dependants'],
  ['declaration', 'Declaration'],
];

async function readApiResponse(response) {
  const text = await response.text();
  if (!text) return null;

  try {
    return JSON.parse(text);
  } catch {
    const message = response.ok
      ? 'The server returned an invalid response. Please try again.'
      : `The request failed (${response.status}). Please try again.`;
    throw new Error(message);
  }
}

function valueOrDash(value) {
  return value || '—';
}

function App() {
  const [status, setStatus] = useState('loading');
  const [submissions, setSubmissions] = useState([]);
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [errorMessage, setErrorMessage] = useState('');
  const [exportError, setExportError] = useState('');
  const [isExporting, setIsExporting] = useState(false);

  const loadSubmissions = async () => {
    const response = await fetch(`${apiBaseUrl}/api/admin/submissions`, { credentials: 'include' });
    const result = await readApiResponse(response);

    if (response.status === 401) {
      setStatus('login');
      return;
    }
    if (!response.ok) {
      throw new Error(result?.error || 'We could not load the submitted applications.');
    }
    if (!Array.isArray(result?.submissions)) {
      throw new Error('The server returned an unexpected response while loading applications.');
    }

    setSubmissions(result.submissions);
    setStatus('ready');
    setErrorMessage('');
  };

  useEffect(() => {
    loadSubmissions().catch((error) => {
      setErrorMessage(error.message || 'Unable to reach the service. Check your connection and try again.');
      setStatus('error');
    });
  }, []);

  const signIn = async (event) => {
    event.preventDefault();
    setErrorMessage('');
    setStatus('loading');

    try {
      const response = await fetch(`${apiBaseUrl}/api/admin/login`, {
        method: 'POST',
        credentials: 'include',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ email, password }),
      });
      const result = await readApiResponse(response);
      if (!response.ok) {
        throw new Error(result?.error || 'Sign in failed. Check your email and password.');
      }
      if (!result || typeof result !== 'object') {
        throw new Error('The server returned an unexpected sign-in response. Please try again.');
      }

      setPassword('');
      await loadSubmissions();
    } catch (error) {
      setErrorMessage(error.message || 'Unable to reach the service. Check your connection and try again.');
      setStatus('login');
    }
  };

  const signOut = async () => {
    setErrorMessage('');
    try {
      const response = await fetch(`${apiBaseUrl}/api/admin/logout`, {
        method: 'POST',
        credentials: 'include',
      });
      if (!response.ok) {
        throw new Error('We could not sign you out. Please try again.');
      }
      setSubmissions([]);
      setStatus('login');
    } catch (error) {
      setErrorMessage(error.message || 'Unable to reach the service. Check your connection and try again.');
    }
  };

  const downloadSpreadsheet = async () => {
    setExportError('');
    setIsExporting(true);

    try {
      const { default: ExcelJS } = await import('exceljs');
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet('Applications');

      worksheet.columns = columns.map(([key, header]) => ({
        header,
        key,
        width: key === 'dependants' ? 42 : Math.max(18, header.length + 2),
      }));
      worksheet.views = [{ state: 'frozen', ySplit: 1 }];
      worksheet.getRow(1).font = { bold: true };
      worksheet.getColumn('submittedAt').numFmt = 'yyyy-mm-dd hh:mm:ss';
      worksheet.getColumn('dependants').alignment = { vertical: 'top', wrapText: true };

      submissions.forEach((submission) => {
        const submittedAt = new Date(submission.submittedAt);
        const dependantDetails = submission.dependants.length
          ? submission.dependants.map((dependant, index) => [
            `Dependant ${index + 1}`,
            `Full name: ${valueOrDash(dependant.fullName)}`,
            `Name with initials: ${valueOrDash(dependant.initialsName)}`,
            `Relationship: ${valueOrDash(dependant.relationship)}`,
            `Date of birth: ${valueOrDash(dependant.dateOfBirth)}`,
            `NIC: ${valueOrDash(dependant.nicNumber)}`,
          ].join('\n')).join('\n\n')
          : 'None';

        worksheet.addRow(columns.map(([field]) => {
          if (field === 'submittedAt') {
            return Number.isNaN(submittedAt.getTime()) ? valueOrDash(submission.submittedAt) : submittedAt;
          }
          if (field === 'dependants') return dependantDetails;
          if (field === 'declaration') return submission.declaration ? 'Confirmed' : 'Not confirmed';
          return valueOrDash(submission[field]);
        }));
      });

      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const downloadUrl = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = downloadUrl;
      link.download = `medical-insurance-applications-${new Date().toISOString().slice(0, 10)}.xlsx`;
      link.click();
      window.setTimeout(() => URL.revokeObjectURL(downloadUrl), 0);
    } catch (error) {
      setExportError(error.message || 'We could not create the Excel file. Please try again.');
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <main className="page-shell">
      <header className="masthead">
        <div className="brand">
          <span className="brand-mark" aria-hidden="true">
            <svg viewBox="0 0 32 32"><path d="M16 5v22M5 16h22" /></svg>
          </span>
          <span className="brand-name">HEALTH<span> / </span>BENEFITS</span>
        </div>
        {status === 'ready' && <button className="button button-outline" type="button" onClick={signOut}>Sign out</button>}
      </header>

      <section className="data-page">
        <p className="eyebrow"><span className="eyebrow-line" /> AUTHORIZED PERSONNEL</p>
        <div className="data-heading">
          <div>
            <h1>Application data</h1>
            <p>Submitted applications for the 2027 Medical Insurance Scheme.</p>
          </div>
          {status === 'ready' && submissions.length > 0 && (
            <div className="heading-actions">
              <span className="record-count">{submissions.length} applications</span>
              <button className="button button-outline" type="button" onClick={downloadSpreadsheet} disabled={isExporting}>
                {isExporting ? 'Preparing Excel…' : 'Download Excel'}
              </button>
            </div>
          )}
        </div>

        {status === 'loading' && <p className="data-message" role="status">Loading application data…</p>}

        {status === 'ready' && exportError && <p className="form-error" role="alert">{exportError}</p>}

        {status === 'login' && (
          <form className="login-card" onSubmit={signIn}>
            <h2>Sign in to view applications</h2>
            <p>Enter your authorized personnel account to access confidential applicant information.</p>
            <label className="field" htmlFor="admin-email">
              <span className="field-label">Email address</span>
              <input id="admin-email" type="email" autoComplete="username" value={email} onChange={(event) => setEmail(event.target.value)} required />
            </label>
            <label className="field" htmlFor="admin-password">
              <span className="field-label">Password</span>
              <input id="admin-password" type="password" autoComplete="current-password" value={password} onChange={(event) => setPassword(event.target.value)} required />
            </label>
            {errorMessage && <p className="form-error" role="alert">{errorMessage}</p>}
            <button className="button button-primary" type="submit">Sign in</button>
          </form>
        )}

        {status === 'error' && (
          <div className="data-message" role="alert">
            <p>{errorMessage}</p>
            <button className="button button-primary" type="button" onClick={() => {
              setStatus('loading');
              loadSubmissions().catch((error) => {
                setErrorMessage(error.message || 'We could not load the submitted applications.');
                setStatus('error');
              });
            }}>
              Try again
            </button>
          </div>
        )}

        {status === 'ready' && (
          submissions.length === 0
            ? <p className="data-message">No applications have been submitted yet.</p>
            : (
              <div className="data-table-wrap">
                <table className="data-table">
                  <thead>
                    <tr>{columns.map(([, label]) => <th key={label} scope="col">{label}</th>)}</tr>
                  </thead>
                  <tbody>
                    {submissions.map((submission) => (
                      <tr key={submission.id}>
                        {columns.map(([field]) => (
                          <td key={field}>
                            {field === 'submittedAt'
                              ? new Date(submission.submittedAt).toLocaleString()
                              : field === 'dependants'
                                ? submission.dependants.length
                                  ? <ul className="dependant-data">{submission.dependants.map((dependant, index) => (
                                    <li key={`${submission.id}-dependant-${index}`}>
                                      <b>Dependant {index + 1}</b>
                                      <span>Full name: {valueOrDash(dependant.fullName)}</span>
                                      <span>Name with initials: {valueOrDash(dependant.initialsName)}</span>
                                      <span>Relationship: {valueOrDash(dependant.relationship)}</span>
                                      <span>Date of birth: {valueOrDash(dependant.dateOfBirth)}</span>
                                      <span>NIC: {valueOrDash(dependant.nicNumber)}</span>
                                    </li>
                                  ))}</ul>
                                  : 'None'
                                : field === 'declaration'
                                  ? submission.declaration ? 'Confirmed' : 'Not confirmed'
                                  : valueOrDash(submission[field])}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )
        )}
      </section>

      <footer className="page-footer">MEDICAL INSURANCE SCHEME <span>·</span> 2027</footer>
    </main>
  );
}

export default App;
