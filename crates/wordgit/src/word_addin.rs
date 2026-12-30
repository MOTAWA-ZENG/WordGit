//! Static files of the Word for Mac (Office.js) task pane add-in.
//!
//! The pane is served by the local service itself at `http://localhost:<port>/word-addin/`, the
//! same origin as `/api/v1/*`: every call is a plain same-origin request (no CORS, no `file://`
//! page, no file API needed to find `service.json`). The page receives the session token through
//! `config.js`, which the guard lets through without a token just like the static files; it is
//! only reachable for the allowed origins on loopback (see `service::guard`).
//!
//! The files are compiled into the binary from `addins/word-officejs/`, so `wordgit serve` alone
//! is enough to serve the pane.

use crate::service::AppState;
use axum::extract::State;
use axum::http::{header, StatusCode, Uri};
use axum::response::{IntoResponse, Response};

pub const PREFIX: &str = "/word-addin/";

const INDEX_HTML: &str = include_str!("../../../addins/word-officejs/taskpane.html");
const TASKPANE_CSS: &str = include_str!("../../../addins/word-officejs/taskpane.css");
const TASKPANE_JS: &str = include_str!("../../../addins/word-officejs/taskpane.js");
const COMMANDS_HTML: &str = include_str!("../../../addins/word-officejs/commands.html");
const COMMANDS_JS: &str = include_str!("../../../addins/word-officejs/commands.js");
const ICON_16: &[u8] = include_bytes!("../../../addins/word-officejs/icon-16.png");
const ICON_32: &[u8] = include_bytes!("../../../addins/word-officejs/icon-32.png");
const ICON_64: &[u8] = include_bytes!("../../../addins/word-officejs/icon-64.png");
const ICON_80: &[u8] = include_bytes!("../../../addins/word-officejs/icon-80.png");

fn asset(content_type: &'static str, body: impl Into<axum::body::Body>, cache: &'static str) -> Response {
    let mut response = Response::new(body.into());
    response.headers_mut().insert(header::CONTENT_TYPE, header::HeaderValue::from_static(content_type));
    response.headers_mut().insert(header::CACHE_CONTROL, header::HeaderValue::from_static(cache));
    response
}

/// `GET /word-addin/` and `/word-addin/<name>`.
pub async fn serve(State(state): State<AppState>, uri: Uri) -> Response {
    let name = uri.path().strip_prefix(PREFIX).unwrap_or("");
    match name {
        "" | "index.html" | "taskpane.html" => asset("text/html; charset=utf-8", INDEX_HTML, "no-cache"),
        "taskpane.css" => asset("text/css; charset=utf-8", TASKPANE_CSS, "no-cache"),
        "taskpane.js" => asset("application/javascript; charset=utf-8", TASKPANE_JS, "no-cache"),
        "commands.html" => asset("text/html; charset=utf-8", COMMANDS_HTML, "no-cache"),
        "commands.js" => asset("application/javascript; charset=utf-8", COMMANDS_JS, "no-cache"),
        "config.js" => asset("application/javascript; charset=utf-8", config_script(&state), "no-store"),
        "icon-16.png" => asset("image/png", ICON_16, "max-age=600"),
        "icon-32.png" => asset("image/png", ICON_32, "max-age=600"),
        "icon-64.png" => asset("image/png", ICON_64, "max-age=600"),
        "icon-80.png" => asset("image/png", ICON_80, "max-age=600"),
        _ => (StatusCode::NOT_FOUND, "not found").into_response(),
    }
}

/// `window.WORDGIT_BOOT`: the port the service listens on and the token every `/api/v1` call
/// must carry (`X-WordGit-Token`).
fn config_script(state: &AppState) -> String {
    let boot = serde_json::json!({
        "port": state.port,
        "version": env!("CARGO_PKG_VERSION"),
        "token": state.token,
    });
    format!("window.WORDGIT_BOOT = {boot};\n")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn assets_are_embedded() {
        assert!(INDEX_HTML.contains("/word-addin/taskpane.js"));
        assert!(TASKPANE_JS.contains("/api/v1/"));
        assert!(COMMANDS_HTML.contains("/word-addin/commands.js"));
        assert!(!ICON_16.is_empty() && !ICON_32.is_empty() && !ICON_64.is_empty() && !ICON_80.is_empty());
    }
}