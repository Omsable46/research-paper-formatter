#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use serde::Serialize;
use std::io::{Read, Write};
use std::net::{TcpListener, TcpStream};
use std::fs::OpenOptions;
use std::path::PathBuf;
use std::sync::Mutex;
use std::time::Duration;
use tauri::Manager;
use tauri_plugin_shell::process::{CommandChild, CommandEvent};
use tauri_plugin_shell::ShellExt;

struct BackendState {
    base_url: String,
    port: Option<u16>,
    session_token: String,
    startup_error: Option<String>,
    log_path: Option<PathBuf>,
    child: Mutex<Option<CommandChild>>,
}

fn write_log(path: Option<&PathBuf>, message: &str) {
    if let Some(path) = path {
        if let Ok(mut file) = OpenOptions::new().create(true).append(true).open(path) {
            let _ = writeln!(file, "{}", message);
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct BackendConfig {
    base_url: String,
    session_token: String,
}

fn is_healthy(port: u16) -> bool {
    let Ok(mut stream) = TcpStream::connect_timeout(
        &format!("127.0.0.1:{port}").parse().expect("valid loopback address"),
        Duration::from_millis(350),
    ) else {
        return false;
    };
    let _ = stream.set_read_timeout(Some(Duration::from_millis(350)));
    let request = format!(
        "GET /health HTTP/1.1\r\nHost: 127.0.0.1:{port}\r\nConnection: close\r\n\r\n"
    );
    if stream.write_all(request.as_bytes()).is_err() {
        return false;
    }
    let mut response = [0_u8; 256];
    let Ok(length) = stream.read(&mut response) else {
        return false;
    };
    response[..length].starts_with(b"HTTP/1.1 200")
        || response[..length].starts_with(b"HTTP/1.0 200")
}

#[tauri::command]
fn backend_config(state: tauri::State<'_, BackendState>) -> Result<BackendConfig, String> {
    if let Some(error) = &state.startup_error {
        return Err(error.clone());
    }
    let port = state
        .port
        .ok_or_else(|| "The local backend port could not be determined.".to_string())?;

    for _ in 0..60 {
        if is_healthy(port) {
            return Ok(BackendConfig {
                base_url: state.base_url.clone(),
                session_token: state.session_token.clone(),
            });
        }
        std::thread::sleep(Duration::from_millis(500));
    }
    write_log(
        state.log_path.as_ref(),
        "ERROR local backend failed its health check within 30 seconds",
    );
    Err("The local formatter backend did not become ready. Check the application log and try restarting the app.".to_string())
}

fn application_data_dir(app: &tauri::App) -> Result<(PathBuf, bool), String> {
    let executable = std::env::current_exe()
        .map_err(|error| format!("Could not locate the application: {error}"))?;
    let executable_dir = executable
        .parent()
        .ok_or_else(|| "Could not locate the application folder.".to_string())?;
    if executable_dir.join("portable.flag").is_file() {
        let data_dir = executable_dir.join("PortableData");
        std::fs::create_dir_all(&data_dir)
            .map_err(|error| format!("PortableData is not writable: {error}"))?;
        return Ok((data_dir, true));
    }
    let data_dir = app
        .path()
        .app_local_data_dir()
        .map_err(|error| format!("Could not locate the Windows user data folder: {error}"))?;
    std::fs::create_dir_all(&data_dir)
        .map_err(|error| format!("Could not create the application data folder: {error}"))?;
    Ok((data_dir, false))
}

fn start_backend(app: &tauri::App) -> BackendState {
    let token = uuid::Uuid::new_v4().to_string();
    let mut startup_error = None;
    let mut child = None;
    let mut port = 0;
    let (data_dir, portable) = match application_data_dir(app) {
        Ok(value) => value,
        Err(error) => {
            return BackendState {
                base_url: String::new(),
                port: None,
                session_token: token,
                startup_error: Some(error),
                log_path: None,
                child: Mutex::new(None),
            };
        }
    };
    let log_dir = data_dir.join("logs");
    if let Err(error) = std::fs::create_dir_all(&log_dir) {
        return BackendState {
            base_url: String::new(),
            port: None,
            session_token: token,
            startup_error: Some(format!("Could not create the application log folder: {error}")),
            log_path: None,
            child: Mutex::new(None),
        };
    }
    let log_path = log_dir.join("desktop.log");
    write_log(Some(&log_path), "INFO starting local formatter backend");
    let data_dir_arg = data_dir.to_string_lossy().into_owned();
    let log_dir_arg = log_dir.to_string_lossy().into_owned();
    let mode_arg = if portable { "portable" } else { "installed" };
    let bundled_office = app.path().resource_dir().ok().map(|path| {
        path.join("LibreOffice")
            .join("program")
            .join("soffice.exe")
    });

    match TcpListener::bind("127.0.0.1:0") {
        Ok(listener) => {
            port = listener.local_addr().map(|address| address.port()).unwrap_or(0);
            drop(listener);
            if port == 0 {
                startup_error = Some("Could not select a local backend port.".to_string());
            } else {
                write_log(
                    Some(&log_path),
                    &format!("INFO selected loopback backend port {port}"),
                );
                let port_arg = port.to_string();
                match app
                    .shell()
                    .sidecar("rpf-backend")
                    .map(|command| {
                        command
                            .args([
                                "--host", "127.0.0.1", "--port", &port_arg,
                                "--data-dir", &data_dir_arg, "--mode", mode_arg,
                            ])
                            .env("RPF_SESSION_TOKEN", &token)
                            .env("RPF_LOG_DIR", &log_dir_arg)
                            .env(
                                "RPF_LIBREOFFICE_PATH",
                                bundled_office
                                    .as_ref()
                                    .filter(|path| path.is_file())
                                    .map(|path| path.to_string_lossy().into_owned())
                                    .unwrap_or_default(),
                            )
                            .spawn()
                    })
                {
                    Ok(Ok((mut events, backend_child))) => {
                        child = Some(backend_child);
                        let event_log_path = log_path.clone();
                        tauri::async_runtime::spawn(async move {
                            while let Some(event) = events.recv().await {
                                match event {
                                    CommandEvent::Stdout(line) | CommandEvent::Stderr(line) => {
                                        write_log(
                                            Some(&event_log_path),
                                            &format!("INFO backend: {}", String::from_utf8_lossy(&line)),
                                        );
                                    }
                                    CommandEvent::Error(error) => {
                                        write_log(
                                            Some(&event_log_path),
                                            &format!("ERROR backend process: {error}"),
                                        );
                                    }
                                    CommandEvent::Terminated(payload) => {
                                        write_log(
                                            Some(&event_log_path),
                                            &format!("INFO backend process exited: {payload:?}"),
                                        );
                                        break;
                                    }
                                    _ => {}
                                }
                            }
                        });
                    }
                    Ok(Err(error)) => {
                        let message = format!("Could not start the local formatter backend: {error}");
                        write_log(Some(&log_path), &format!("ERROR {message}"));
                        startup_error = Some(message);
                    }
                    Err(error) => {
                        let message = format!("The packaged formatter backend is unavailable: {error}");
                        write_log(Some(&log_path), &format!("ERROR {message}"));
                        startup_error = Some(message);
                    }
                }
            }
        }
        Err(error) => {
            let message = format!("Could not select a local backend port: {error}");
            write_log(Some(&log_path), &format!("ERROR {message}"));
            startup_error = Some(message);
        }
    }

    BackendState {
        base_url: format!("http://127.0.0.1:{port}/api"),
        port: (port != 0).then_some(port),
        session_token: token,
        startup_error,
        log_path: Some(log_path),
        child: Mutex::new(child),
    }
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_shell::init())
        .setup(|app| {
            let state = start_backend(app);
            app.manage(state);
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![backend_config])
        .run(|app_handle, event| {
            if let tauri::RunEvent::Exit = event {
                if let Some(state) = app_handle.try_state::<BackendState>() {
                    if let Ok(mut child) = state.child.lock() {
                        if let Some(mut child) = child.take() {
                            let _ = child.kill();
                        }
                    }
                }
            }
        })
        .expect("Research Paper Formatter desktop shell failed to start");
}

fn main() {
    run();
}

