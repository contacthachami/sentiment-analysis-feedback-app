import { useEffect, useMemo, useState } from "react";
import {
  analyzeBatchSentiment,
  analyzeSentiment,
  clearHistoryApi,
  fetchCurrentUser,
  fetchHistory,
  fetchStats,
  loginApi,
  logoutApi,
} from "./services/api";

const SENTIMENT_COLORS = {
  POSITIVE: "positive",
  NEGATIVE: "negative",
  NEUTRAL: "neutral",
};

const PAGE_SIZE = 6;
const QUICK_SAMPLES = [
  "Le service client a ete tres reactif et professionnel.",
  "L'interface est correcte mais certains boutons manquent de clarte.",
  "Le produit est lent et je rencontre souvent des erreurs de paiement.",
];

const MODULES = {
  DASHBOARD: "DASHBOARD",
  BATCH: "BATCH",
  REPORTS: "REPORTS",
};

const INITIAL_STATS = {
  total: 0,
  positives: 0,
  negatives: 0,
  neutrals: 0,
  positivePercent: 0,
  negativePercent: 0,
  neutralPercent: 0,
  averageScore: 0,
  engine: "N/A",
};

function getUserFriendlyError(error) {
  if (error?.response?.status === 401) {
    return "Session invalide ou expiree. Merci de vous reconnecter.";
  }

  if (error?.response?.status === 403) {
    return "Vous n'avez pas les permissions necessaires pour cette action.";
  }

  if (error?.response?.data?.error) {
    return error.response.data.error;
  }

  if (error?.code === "ECONNABORTED") {
    return "La requete a expire. Verifiez votre connexion et reessayez.";
  }

  if (!error?.response) {
    return "Impossible de joindre le serveur Flask. Verifiez que le backend tourne sur le port 5000.";
  }

  return "Une erreur est survenue durant l'analyse. Merci de reessayer.";
}

function buildCsv(historyRows) {
  const headers = ["id", "timestamp", "text", "sentiment", "score"];
  const escapeCell = (value) => {
    const cleanValue = String(value ?? "").replace(/"/g, '""');
    return `"${cleanValue}"`;
  };

  const lines = historyRows.map((row) =>
    [row.id, row.createdAt, row.text, row.label, Number(row.score).toFixed(4)]
      .map(escapeCell)
      .join(","),
  );

  return [headers.join(","), ...lines].join("\n");
}

function App() {
  const [activeModule, setActiveModule] = useState(MODULES.DASHBOARD);
  const [userInputText, setUserInputText] = useState("");
  const [batchInput, setBatchInput] = useState("");
  const [batchResults, setBatchResults] = useState([]);
  const [sentimentResult, setSentimentResult] = useState(null);
  const [history, setHistory] = useState([]);
  const [filter, setFilter] = useState("ALL");
  const [searchQuery, setSearchQuery] = useState("");
  const [currentPage, setCurrentPage] = useState(1);
  const [isLoading, setIsLoading] = useState(false);
  const [isBatchLoading, setIsBatchLoading] = useState(false);
  const [authBooting, setAuthBooting] = useState(true);
  const [authLoading, setAuthLoading] = useState(false);
  const [errorMessage, setErrorMessage] = useState("");
  const [authUser, setAuthUser] = useState(null);
  const [credentials, setCredentials] = useState({
    username: "admin",
    password: "Admin@2026",
  });
  const [stats, setStats] = useState(INITIAL_STATS);

  const refreshData = async () => {
    if (!authUser) {
      setHistory([]);
      setStats(INITIAL_STATS);
      return;
    }

    try {
      const [historyResponse, statsResponse] = await Promise.all([
        fetchHistory(500),
        fetchStats(),
      ]);

      setHistory(
        Array.isArray(historyResponse.data?.items)
          ? historyResponse.data.items
          : [],
      );
      setStats({
        total: Number(statsResponse.data?.total || 0),
        positives: Number(statsResponse.data?.positives || 0),
        negatives: Number(statsResponse.data?.negatives || 0),
        neutrals: Number(statsResponse.data?.neutrals || 0),
        positivePercent: Number(statsResponse.data?.positivePercent || 0),
        negativePercent: Number(statsResponse.data?.negativePercent || 0),
        neutralPercent: Number(statsResponse.data?.neutralPercent || 0),
        averageScore: Number(statsResponse.data?.averageScore || 0),
        engine: statsResponse.data?.engine || "N/A",
      });
    } catch (error) {
      if (error?.response?.status === 401) {
        setAuthUser(null);
      }
      setErrorMessage(getUserFriendlyError(error));
    }
  };

  useEffect(() => {
    const bootstrapAuth = async () => {
      try {
        const response = await fetchCurrentUser();
        setAuthUser(response.data?.user || null);
      } catch (error) {
        if (error?.response?.status !== 401) {
          setErrorMessage(getUserFriendlyError(error));
        }
      } finally {
        setAuthBooting(false);
      }
    };

    bootstrapAuth();
  }, []);

  useEffect(() => {
    refreshData();
  }, [authUser]);

  const chartStyle = useMemo(() => {
    const positiveStop = stats.positivePercent;
    const neutralStop = stats.positivePercent + stats.neutralPercent;

    if (!stats.total) {
      return {
        background: "conic-gradient(#d5deed 0deg 360deg)",
      };
    }

    return {
      background: `conic-gradient(var(--positive-strong) 0% ${positiveStop}%, var(--neutral-strong) ${positiveStop}% ${neutralStop}%, var(--negative-strong) ${neutralStop}% 100%)`,
    };
  }, [stats]);

  const filteredHistory = useMemo(() => {
    const normalizedQuery = searchQuery.trim().toLowerCase();
    const byFilter =
      filter === "ALL"
        ? history
        : history.filter((item) => item.label === filter);

    if (!normalizedQuery) {
      return byFilter;
    }

    return byFilter.filter((item) =>
      item.text.toLowerCase().includes(normalizedQuery),
    );
  }, [filter, history, searchQuery]);

  const totalPages = Math.max(1, Math.ceil(filteredHistory.length / PAGE_SIZE));

  const paginatedHistory = useMemo(() => {
    const startIndex = (currentPage - 1) * PAGE_SIZE;
    return filteredHistory.slice(startIndex, startIndex + PAGE_SIZE);
  }, [currentPage, filteredHistory]);

  const dominantSentiment = useMemo(() => {
    if (!stats.total) {
      return "Aucun";
    }

    const candidates = [
      { label: "POSITIVE", value: stats.positives },
      { label: "NEUTRAL", value: stats.neutrals },
      { label: "NEGATIVE", value: stats.negatives },
    ];

    return candidates.sort((a, b) => b.value - a.value)[0].label;
  }, [stats.negatives, stats.neutrals, stats.positives, stats.total]);

  useEffect(() => {
    setCurrentPage(1);
  }, [filter, searchQuery]);

  useEffect(() => {
    if (currentPage > totalPages) {
      setCurrentPage(totalPages);
    }
  }, [currentPage, totalPages]);

  const handleLogin = async (event) => {
    event.preventDefault();

    if (!credentials.username.trim() || !credentials.password.trim()) {
      setErrorMessage("Veuillez saisir le username et le mot de passe.");
      return;
    }

    try {
      setErrorMessage("");
      setAuthLoading(true);
      const response = await loginApi(
        credentials.username.trim().toLowerCase(),
        credentials.password,
      );
      setAuthUser(response.data?.user || null);
    } catch (error) {
      setErrorMessage(getUserFriendlyError(error));
    } finally {
      setAuthLoading(false);
    }
  };

  const handleLogout = async () => {
    try {
      await logoutApi();
    } catch {
      // Ignore backend logout errors while clearing local state.
    } finally {
      setAuthUser(null);
      setActiveModule(MODULES.DASHBOARD);
      setHistory([]);
      setSentimentResult(null);
      setBatchResults([]);
      setStats(INITIAL_STATS);
    }
  };

  const handleSentimentAnalysis = async () => {
    if (!userInputText.trim()) {
      setErrorMessage("Veuillez saisir un feedback avant de lancer l'analyse.");
      return;
    }

    try {
      setErrorMessage("");
      setSentimentResult(null);
      setIsLoading(true);

      const response = await analyzeSentiment(userInputText.trim());
      const sentimentData = response?.data?.sentiment;

      if (!sentimentData?.label || typeof sentimentData?.score !== "number") {
        throw new Error("Invalid backend response");
      }

      setSentimentResult(sentimentData);
      setUserInputText("");
      setCurrentPage(1);
      await refreshData();
    } catch (error) {
      setErrorMessage(getUserFriendlyError(error));
    } finally {
      setIsLoading(false);
    }
  };

  const handleBatchAnalysis = async () => {
    const lines = batchInput
      .split("\n")
      .map((line) => line.trim())
      .filter(Boolean);

    if (!lines.length) {
      setErrorMessage("Ajoutez au moins une phrase dans l'analyse batch.");
      return;
    }

    try {
      setErrorMessage("");
      setIsBatchLoading(true);
      const response = await analyzeBatchSentiment(lines);
      setBatchResults(
        Array.isArray(response.data?.results) ? response.data.results : [],
      );
      setBatchInput("");
      await refreshData();
    } catch (error) {
      setErrorMessage(getUserFriendlyError(error));
    } finally {
      setIsBatchLoading(false);
    }
  };

  const exportAsJson = () => {
    const blob = new Blob([JSON.stringify(history, null, 2)], {
      type: "application/json",
    });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = "sentiment-history.json";
    anchor.click();
    URL.revokeObjectURL(url);
  };

  const exportAsCsv = () => {
    const csvData = buildCsv(history);
    const blob = new Blob([csvData], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = "sentiment-history.csv";
    anchor.click();
    URL.revokeObjectURL(url);
  };

  const clearHistory = () => {
    clearHistoryApi()
      .then(async () => {
        setFilter("ALL");
        setSearchQuery("");
        setCurrentPage(1);
        setBatchResults([]);
        setSentimentResult(null);
        await refreshData();
      })
      .catch((error) => {
        setErrorMessage(getUserFriendlyError(error));
      });
  };

  const latestSentimentClass = sentimentResult
    ? SENTIMENT_COLORS[sentimentResult.label] || "neutral"
    : "neutral";
  const latestEngine = sentimentResult?.engine || stats.engine || "N/A";
  const isAdmin = authUser?.role === "admin";

  if (authBooting) {
    return (
      <main className="app-shell">
        <section className="card login-card">
          <h2>Chargement de session...</h2>
          <p className="muted">
            Verification de votre authentification en cours.
          </p>
        </section>
      </main>
    );
  }

  if (!authUser) {
    return (
      <main className="app-shell">
        <section className="card login-card">
          <p className="eyebrow">Secure Access</p>
          <h1>Connexion a la plateforme</h1>
          <p className="subtitle">
            Authentification requise pour acceder aux modules d'analyse et aux
            donnees de session.
          </p>

          <form className="login-form" onSubmit={handleLogin}>
            <label htmlFor="username">Username</label>
            <input
              id="username"
              type="text"
              value={credentials.username}
              onChange={(event) =>
                setCredentials((prev) => ({
                  ...prev,
                  username: event.target.value,
                }))
              }
              placeholder="admin"
              autoComplete="username"
            />

            <label htmlFor="password">Mot de passe</label>
            <input
              id="password"
              type="password"
              value={credentials.password}
              onChange={(event) =>
                setCredentials((prev) => ({
                  ...prev,
                  password: event.target.value,
                }))
              }
              placeholder="��������"
              autoComplete="current-password"
            />

            <button
              className="btn btn-primary"
              type="submit"
              disabled={authLoading}
            >
              {authLoading ? "Connexion..." : "Se connecter"}
            </button>
          </form>

          <div className="hint-box">
            <p>
              <strong>Comptes de test:</strong>
            </p>
            <p>admin / Admin@2026 (role admin)</p>
            <p>analyst / Analyst@2026 (role analyst)</p>
          </div>

          {errorMessage && (
            <p className="error-banner" role="alert">
              {errorMessage}
            </p>
          )}
        </section>
      </main>
    );
  }

  return (
    <main className="app-shell">
      <section className="card clean-toolbar">
        <div className="module-tabs">
          <button
            className={`btn ${activeModule === MODULES.DASHBOARD ? "btn-primary" : "btn-secondary"}`}
            onClick={() => setActiveModule(MODULES.DASHBOARD)}
          >
            Dashboard Decisionnel
          </button>
          <button
            className={`btn ${activeModule === MODULES.BATCH ? "btn-primary" : "btn-secondary"}`}
            onClick={() => setActiveModule(MODULES.BATCH)}
          >
            Analyse Batch
          </button>
          {isAdmin && (
            <button
              className={`btn ${activeModule === MODULES.REPORTS ? "btn-primary" : "btn-secondary"}`}
              onClick={() => setActiveModule(MODULES.REPORTS)}
            >
              Rapports & Evidence
            </button>
          )}
        </div>
        <div className="role-actions">
          <span className="role-badge">Role: {authUser.role}</span>
          <button
            className="btn btn-secondary danger-lite"
            onClick={handleLogout}
          >
            Deconnexion
          </button>
        </div>
      </section>

      {activeModule === MODULES.DASHBOARD && (
        <>
          <section className="hero-card">
            <div className="hero-header-row">
              <div>
                <p className="eyebrow">Operations Analytics Workspace</p>
                <h1>Sentiment Analysis Feedback App</h1>
                <p className="subtitle">
                  Plateforme d'analyse de feedbacks: prediction du sentiment,
                  suivi statistique de session et export de donnees exploitables
                  pour le pilotage decisionnel.
                </p>
              </div>

              <div className="identity-block" aria-hidden="true">
                <p className="identity-title">Data Intelligence Cell</p>
                <p className="identity-code">
                  Session {new Date().toLocaleDateString()}
                </p>
                <div className="identity-line" />
                <p className="identity-meta">Faculty Edition</p>
              </div>
            </div>

            <div className="signal-tape" aria-hidden="true">
              <span>NLP</span>
              <span>Sentiment Mining</span>
              <span>Dashboarding</span>
              <span>Research Ready</span>
            </div>

            <div className="sample-row">
              <p>Exemples rapides:</p>
              <div className="sample-actions">
                {QUICK_SAMPLES.map((sampleText) => (
                  <button
                    key={sampleText}
                    type="button"
                    className="sample-pill"
                    onClick={() => setUserInputText(sampleText)}
                  >
                    {sampleText}
                  </button>
                ))}
              </div>
            </div>

            <div className="input-panel">
              <label htmlFor="feedback-input">Texte du feedback</label>
              <textarea
                id="feedback-input"
                value={userInputText}
                onChange={(event) => setUserInputText(event.target.value)}
                placeholder="Exemple: L'application est fluide, mais le temps de chargement est long."
                aria-label="Text input for sentiment analysis"
                disabled={isLoading}
              />

              <div className="actions-row">
                <button
                  onClick={handleSentimentAnalysis}
                  disabled={isLoading}
                  className="btn btn-primary"
                >
                  {isLoading ? (
                    <span className="loader-wrap" aria-live="polite">
                      <span className="spinner" />
                      Analyse en cours...
                    </span>
                  ) : (
                    "Analyser le sentiment"
                  )}
                </button>

                <button
                  onClick={exportAsCsv}
                  disabled={!history.length}
                  className="btn btn-secondary"
                >
                  Export CSV
                </button>
                <button
                  onClick={exportAsJson}
                  disabled={!history.length}
                  className="btn btn-secondary"
                >
                  Export JSON
                </button>
                <button
                  onClick={clearHistory}
                  disabled={!history.length || !isAdmin}
                  className="btn btn-secondary danger-lite"
                  title={!isAdmin ? "Action reservee au role admin" : ""}
                >
                  Vider l'historique
                </button>
              </div>
            </div>
          </section>

          <section className="dashboard-grid">
            <article className="card">
              <h2>Statistiques de session</h2>
              <div className="kpi-grid">
                <div>
                  <p className="kpi-label">Feedbacks analyses</p>
                  <p className="kpi-value">{stats.total}</p>
                </div>
                <div>
                  <p className="kpi-label">Positif</p>
                  <p className="kpi-value tone-positive">{stats.positives}</p>
                </div>
                <div>
                  <p className="kpi-label">Neutre</p>
                  <p className="kpi-value tone-neutral">{stats.neutrals}</p>
                </div>
                <div>
                  <p className="kpi-label">Negatif</p>
                  <p className="kpi-value tone-negative">{stats.negatives}</p>
                </div>
              </div>

              <div className="insight-strip">
                <span>
                  Sentiment dominant: <strong>{dominantSentiment}</strong>
                </span>
                <span>
                  Confiance moyenne:{" "}
                  <strong>{(stats.averageScore * 100).toFixed(1)}%</strong>
                </span>
              </div>

              <div className="stats-layout">
                <div className="bars">
                  <div className="bar-item">
                    <div className="bar-label-row">
                      <span>Positif</span>
                      <span>{stats.positivePercent.toFixed(1)}%</span>
                    </div>
                    <div className="bar-track">
                      <div
                        className="bar-fill positive"
                        style={{ width: `${stats.positivePercent}%` }}
                      />
                    </div>
                  </div>
                  <div className="bar-item">
                    <div className="bar-label-row">
                      <span>Neutre</span>
                      <span>{stats.neutralPercent.toFixed(1)}%</span>
                    </div>
                    <div className="bar-track">
                      <div
                        className="bar-fill neutral"
                        style={{ width: `${stats.neutralPercent}%` }}
                      />
                    </div>
                  </div>
                  <div className="bar-item">
                    <div className="bar-label-row">
                      <span>Negatif</span>
                      <span>{stats.negativePercent.toFixed(1)}%</span>
                    </div>
                    <div className="bar-track">
                      <div
                        className="bar-fill negative"
                        style={{ width: `${stats.negativePercent}%` }}
                      />
                    </div>
                  </div>
                </div>

                <div
                  className="sentiment-wheel-wrap"
                  aria-label="Repartition circulaire des sentiments"
                >
                  <div className="sentiment-wheel" style={chartStyle}>
                    <div className="wheel-center">
                      <span className="wheel-total">{stats.total}</span>
                      <span className="wheel-label">Samples</span>
                    </div>
                  </div>
                </div>
              </div>
            </article>

            <article className="card">
              <h2>Derniere prediction</h2>
              {sentimentResult ? (
                <div className={`result-chip ${latestSentimentClass}`}>
                  <p className="result-title">{sentimentResult.label}</p>
                  <p>Confiance: {(sentimentResult.score * 100).toFixed(2)}%</p>
                  <p>Moteur: {latestEngine}</p>
                </div>
              ) : (
                <p className="muted">Aucune prediction pour l'instant.</p>
              )}

              <div className="legend-block" aria-hidden="true">
                <div>
                  <span className="legend-dot positive" /> Positif
                </div>
                <div>
                  <span className="legend-dot neutral" /> Neutre
                </div>
                <div>
                  <span className="legend-dot negative" /> Negatif
                </div>
              </div>
            </article>
          </section>

          <section className="card history-card">
            <div className="history-header">
              <h2>Historique des feedbacks</h2>
              <div className="table-controls">
                <div className="filter-wrap">
                  <label htmlFor="filter">Filtrer :</label>
                  <select
                    id="filter"
                    value={filter}
                    onChange={(event) => setFilter(event.target.value)}
                  >
                    <option value="ALL">Tous</option>
                    <option value="POSITIVE">Positif</option>
                    <option value="NEUTRAL">Neutre</option>
                    <option value="NEGATIVE">Negatif</option>
                  </select>
                </div>

                <div className="filter-wrap search-wrap">
                  <label htmlFor="search">Recherche :</label>
                  <input
                    id="search"
                    type="text"
                    value={searchQuery}
                    onChange={(event) => setSearchQuery(event.target.value)}
                    placeholder="Mot-cle feedback"
                  />
                </div>
              </div>
            </div>

            <div className="table-wrapper">
              <table>
                <thead>
                  <tr>
                    <th>#</th>
                    <th>Feedback</th>
                    <th>Sentiment</th>
                    <th>Confiance</th>
                    <th>Date</th>
                  </tr>
                </thead>
                <tbody>
                  {paginatedHistory.length ? (
                    paginatedHistory.map((entry, index) => (
                      <tr key={entry.id}>
                        <td>{(currentPage - 1) * PAGE_SIZE + index + 1}</td>
                        <td className="feedback-cell">{entry.text}</td>
                        <td>
                          <span
                            className={`badge ${SENTIMENT_COLORS[entry.label] || "neutral"}`}
                          >
                            {entry.label}
                          </span>
                        </td>
                        <td>{(entry.score * 100).toFixed(1)}%</td>
                        <td>{new Date(entry.createdAt).toLocaleString()}</td>
                      </tr>
                    ))
                  ) : (
                    <tr>
                      <td colSpan={5} className="empty-row">
                        Aucun feedback dans ce filtre.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            <div className="pagination-bar">
              <p>
                {filteredHistory.length
                  ? `Affichage ${(currentPage - 1) * PAGE_SIZE + 1}-${Math.min(currentPage * PAGE_SIZE, filteredHistory.length)} sur ${filteredHistory.length}`
                  : "Aucun resultat"}
              </p>
              <div className="pagination-actions">
                <button
                  type="button"
                  className="btn btn-secondary"
                  onClick={() =>
                    setCurrentPage((page) => Math.max(1, page - 1))
                  }
                  disabled={currentPage === 1}
                >
                  Precedent
                </button>
                <span>
                  Page {currentPage}/{totalPages}
                </span>
                <button
                  type="button"
                  className="btn btn-secondary"
                  onClick={() =>
                    setCurrentPage((page) => Math.min(totalPages, page + 1))
                  }
                  disabled={currentPage >= totalPages}
                >
                  Suivant
                </button>
              </div>
            </div>
          </section>
        </>
      )}

      {activeModule === MODULES.BATCH && (
        <section className="hero-card">
          <div className="hero-header-row">
            <div>
              <p className="eyebrow">Batch Pipeline</p>
              <h1>Analyse Multi-Feedback</h1>
              <p className="subtitle">
                Collez plusieurs retours (une ligne par feedback), puis lancez
                une analyse de lot pour alimenter automatiquement la base de
                donnees et les statistiques globales.
              </p>
            </div>
          </div>

          <div className="input-panel">
            <label htmlFor="batch-input">
              Feedbacks en lot (une ligne = un feedback)
            </label>
            <textarea
              id="batch-input"
              value={batchInput}
              onChange={(event) => setBatchInput(event.target.value)}
              placeholder={
                "Exemple:\nApplication rapide et intuitive\nLe paiement est instable\nInterface acceptable mais manque de clarte"
              }
              disabled={isBatchLoading}
            />
            <div className="actions-row">
              <button
                className="btn btn-primary"
                onClick={handleBatchAnalysis}
                disabled={isBatchLoading}
              >
                {isBatchLoading
                  ? "Analyse batch en cours..."
                  : "Lancer analyse batch"}
              </button>
              <button
                className="btn btn-secondary"
                onClick={() => setBatchInput("")}
                disabled={isBatchLoading}
              >
                Reinitialiser le lot
              </button>
            </div>
          </div>

          <div className="table-wrapper batch-table-wrap">
            <table>
              <thead>
                <tr>
                  <th>#</th>
                  <th>Texte</th>
                  <th>Sentiment</th>
                  <th>Confiance</th>
                  <th>Moteur</th>
                </tr>
              </thead>
              <tbody>
                {batchResults.length ? (
                  batchResults.map((entry, index) => (
                    <tr key={entry.id || `${entry.text}-${index}`}>
                      <td>{index + 1}</td>
                      <td className="feedback-cell">{entry.text}</td>
                      <td>
                        <span
                          className={`badge ${SENTIMENT_COLORS[entry.label] || "neutral"}`}
                        >
                          {entry.label}
                        </span>
                      </td>
                      <td>{(Number(entry.score || 0) * 100).toFixed(1)}%</td>
                      <td>{entry.engine}</td>
                    </tr>
                  ))
                ) : (
                  <tr>
                    <td colSpan={5} className="empty-row">
                      Aucun resultat batch pour le moment.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </section>
      )}

      {activeModule === MODULES.REPORTS &&
        (isAdmin ? (
          <section className="hero-card">
            <div className="hero-header-row">
              <div>
                <p className="eyebrow">Reporting Center</p>
                <h1>Rapports & Mesures Techniques</h1>
                <p className="subtitle">
                  Cette vue centralise les metriques backend et un resume
                  interpretable pour la soutenance.
                </p>
              </div>
            </div>

            <div className="report-grid">
              <article className="card report-card">
                <h2>Volume d'analyses</h2>
                <p className="report-value">{stats.total}</p>
                <p className="muted">
                  Total des feedbacks enregistres en base SQLite.
                </p>
              </article>

              <article className="card report-card">
                <h2>Precision moyenne</h2>
                <p className="report-value">
                  {(stats.averageScore * 100).toFixed(1)}%
                </p>
                <p className="muted">
                  Confiance moyenne calculee sur toutes les analyses.
                </p>
              </article>

              <article className="card report-card">
                <h2>Repartition dominante</h2>
                <p className="report-value">{dominantSentiment}</p>
                <p className="muted">
                  Classe majoritaire observee sur la session courante.
                </p>
              </article>
            </div>

            <div className="card report-note">
              <h2>Synthese automatique</h2>
              <p>
                Le systeme full-stack a traite <strong>{stats.total}</strong>{" "}
                feedbacks. La tendance dominante est
                <strong> {dominantSentiment}</strong> avec une confiance moyenne
                de
                <strong> {(stats.averageScore * 100).toFixed(1)}%</strong>. Le
                moteur actif est
                <strong> {stats.engine}</strong>. Cette synthese peut etre
                integree telle quelle dans un rapport d'analyse decisionnelle.
              </p>
            </div>
          </section>
        ) : (
          <section className="card">
            <p className="error-banner" role="alert">
              Le module Rapports & Evidence est reserve au role admin.
            </p>
          </section>
        ))}

      {errorMessage && (
        <section className="card">
          <p className="error-banner" role="alert">
            {errorMessage}
          </p>
        </section>
      )}
    </main>
  );
}

export default App;
