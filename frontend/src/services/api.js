import axios from "axios";

/**
 * Base URL for the sentiment analysis backend API
 * During development, the API runs on localhost port 5000
 * @constant {string}
 */
const SENTIMENT_API_BASE_URL = "http://localhost:5000";

const httpClient = axios.create({
  baseURL: SENTIMENT_API_BASE_URL,
  timeout: 15000,
  withCredentials: true,
});

/**
 * Sends a text to the backend for sentiment analysis
 * @param {string} text - The text content to analyze
 * @returns {Promise<Object>} Response containing sentiment analysis results
 *    - score: number (sentiment score)
 *    - label: string (positive/negative/neutral)
 * @throws {Error} If the API request fails
 */
export const analyzeSentiment = (text) => {
  return httpClient.post("/analyze", { text });
};

export const analyzeBatchSentiment = (texts) => {
  return httpClient.post("/analyze/batch", { texts });
};

export const fetchHistory = (limit = 500) => {
  return httpClient.get("/history", { params: { limit } });
};

export const fetchStats = () => {
  return httpClient.get("/stats");
};

export const clearHistoryApi = () => {
  return httpClient.delete("/history");
};

export const fetchHealth = () => {
  return httpClient.get("/health");
};

export const loginApi = (username, password) => {
  return httpClient.post("/auth/login", { username, password });
};

export const logoutApi = () => {
  return httpClient.post("/auth/logout");
};

export const fetchCurrentUser = () => {
  return httpClient.get("/auth/me");
};
