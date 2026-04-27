# Browser PDF to DOCX Converter

This project is a fully client-side PDF to DOCX converter. It uses
`@bentopdf/pymupdf-wasm` in the browser by instantiating the exported
`PyMuPDF` class, then calling its `pdfToDocx()` method on the uploaded PDF.

## How it works

1. The page accepts a PDF through the file picker or drag and drop.
2. JavaScript reads the file into an `ArrayBuffer`.
3. `@bentopdf/pymupdf-wasm` receives the PDF `Blob` and handles the in-memory
   VFS, PyMuPDF/pdf2docx execution, and conversion pipeline.
4. The returned DOCX `Blob` is turned into a browser download.
5. The browser triggers a native `.docx` download.

## Run locally

Serve the folder with any static web server. For example:

```powershell
python -m http.server 8000
```

Then open `http://localhost:8000`.

## Notes

- The app imports PyMuPDF and Ghostscript WASM assets directly from jsDelivr.
- Everything happens in the browser; no PDF upload to a backend is required.
- The runtime is loaded on demand the first time you convert a file.
