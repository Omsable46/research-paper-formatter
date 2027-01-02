# Third-party notices

Research Paper Formatter includes or may bundle the following direct
third-party components. Their licenses remain with their respective authors.

| Component | License | Source |
| --- | --- | --- |
| React and React DOM | MIT | https://github.com/facebook/react |
| Vite | MIT | https://github.com/vitejs/vite |
| Tauri | MIT or Apache-2.0 | https://github.com/tauri-apps/tauri |
| FastAPI | MIT | https://github.com/fastapi/fastapi |
| Uvicorn | BSD-3-Clause | https://github.com/encode/uvicorn |
| python-multipart | Apache-2.0 | https://github.com/Kludex/python-multipart |
| python-docx | MIT | https://github.com/python-openxml/python-docx |
| lxml | BSD-3-Clause | https://github.com/lxml/lxml |
| PyMuPDF / MuPDF | GNU AGPL-3.0 or separate Artifex commercial license | https://pymupdf.io/licensing |
| LibreOffice | MPL-2.0 and component-specific licenses | https://www.libreoffice.org/about-us/licenses/ |
| Microsoft Edge WebView2 Runtime | Microsoft distribution terms | https://developer.microsoft.com/microsoft-edge/webview2/ |

The Windows bundle uses PyMuPDF from the existing backend requirements. The
AGPL distribution route requires the distributor to satisfy the license terms,
including the applicable corresponding-source obligations. The repository
does not currently declare an application-wide license, so public distribution
must be reviewed before release. This notice does not grant additional rights.

The release workflow also contains transitive dependencies. The corresponding
Python requirements, npm lockfile, and Cargo lockfile are the version records
for those components. A release should publish the licenses for the exact
resolved transitive dependency set alongside this notice.
