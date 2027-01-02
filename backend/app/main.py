from pathlib import Path
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse
import hmac
import os
from app.models.database import init_db
from app.api.upload import router as upload_router
from app.api.template import router as template_router
from app.api.manuscript import router as manuscript_router
from app.api.format import router as format_router
from app.api.jobs import router as jobs_router
PROJECT_ROOT = Path(__file__).resolve().parents[2]
FRONTEND_DIST = PROJECT_ROOT / "frontend" / "dist"
app = FastAPI(
    title="Research Paper Formatter",
    description="Automated journal-style research paper formatting system",
    version="1.0.0"
)
@app.on_event("startup")
def initialize_database():
    init_db()
# Allow React frontend to communicate with backend
app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://localhost:5173",
        "http://127.0.0.1:5173",
        "http://tauri.localhost",
        "https://tauri.localhost",
    ],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.middleware("http")
async def require_desktop_session(request, call_next):
    """Require the per-launch capability token in packaged desktop mode."""
    expected = os.environ.get("RPF_SESSION_TOKEN")
    if expected and request.url.path != "/health" and request.method != "OPTIONS":
        supplied = request.headers.get("x-rpf-session") or request.query_params.get("session", "")
        if not hmac.compare_digest(supplied, expected):
            return JSONResponse(
                status_code=401,
                content={"detail": "This local request is not authorized."},
            )
    return await call_next(request)


@app.get("/")
def home():
    frontend_index = FRONTEND_DIST / "index.html"

    if frontend_index.is_file():
        return FileResponse(frontend_index)

    return {
        "message": "Research Paper Formatter API is running!",
        "status": "success"
    }


@app.get("/health")
def health_check():
    return {
        "status": "healthy",
        "application": "Research Paper Formatter"
    }


@app.post("/__desktop/shutdown")
def request_desktop_shutdown():
    """Gracefully stop only the packaged local sidecar after an authorized request."""
    if os.environ.get("RPF_DESKTOP_MODE") != "1":
        raise HTTPException(status_code=404, detail="Not found.")

    request_shutdown = getattr(app.state, "desktop_shutdown", None)
    if not callable(request_shutdown):
        raise HTTPException(status_code=503, detail="Desktop shutdown is unavailable.")

    request_shutdown()
    return {"status": "shutting_down"}


app.include_router(
    upload_router,
    prefix="/api",
    tags=["Document Upload"]
)

app.include_router(
    template_router,
    prefix="/api",
    tags=["Journal Template Analysis"]
)

app.include_router(
    manuscript_router,
    prefix="/api",
    tags=["Manuscript Structure Analysis"]
)

app.include_router(format_router, prefix="/api", tags=["Document Formatting"])
app.include_router(
    jobs_router,
    prefix="/api",
    tags=["Job Processing"]
)

if FRONTEND_DIST.is_dir():
    app.mount(
        "/",
        StaticFiles(directory=FRONTEND_DIST, html=True),
        name="frontend"
    )
