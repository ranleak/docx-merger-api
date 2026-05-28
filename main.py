import io
import modal
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import StreamingResponse, RedirectResponse

# 1. Define the Modal App and the environment image
app = modal.App("docx-merger-api")

# We need fastapi (with multipart support for file uploads) and docxcompose
image = modal.Image.debian_slim().pip_install(
    "fastapi[standard]", 
    "python-multipart",
    "python-docx",
    "docxcompose"
)

# 2. Initialize the FastAPI app
web_app = FastAPI(
    title="Docx Merger API",
    description="Upload up to 3 .docx files to merge them into a single downloadable document."
)

@web_app.get("/")
async def root():
    """
    Redirect the base URL to the interactive API documentation.
    """
    return RedirectResponse(url="/docs")

@web_app.post("/merge")
async def merge_docx(files: list[UploadFile] = File(...)):
    """
    Accepts 2 or 3 .docx files and merges them in the order they are uploaded.
    """
    # Validate the number of files
    if len(files) < 2 or len(files) > 3:
        raise HTTPException(
            status_code=400, 
            detail="Please upload between 2 and 3 files."
        )

    # Validate file extensions
    for file in files:
        if not file.filename.lower().endswith(".docx"):
            raise HTTPException(
                status_code=400, 
                detail=f"Invalid file type for '{file.filename}'. Only .docx files are allowed."
            )

    # Defer imports to runtime inside the container
    from docx import Document
    from docxcompose.composer import Composer

    try:
        # Load the first document as the "master" template
        master_bytes = await files[0].read()
        master_doc = Document(io.BytesIO(master_bytes))
        composer = Composer(master_doc)

        # Append the remaining documents in order
        for file in files[1:]:
            file_bytes = await file.read()
            doc_to_append = Document(io.BytesIO(file_bytes))
            composer.append(doc_to_append)

        # Save the merged document into an in-memory buffer
        output_buffer = io.BytesIO()
        composer.save(output_buffer)
        output_buffer.seek(0)

        # Force the browser/client to download the file
        headers = {
            "Content-Disposition": 'attachment; filename="merged_document.docx"'
        }

        return StreamingResponse(
            output_buffer,
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            headers=headers
        )

    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error merging documents: {str(e)}")

# 3. Mount the FastAPI app to Modal
@app.function(image=image)
@modal.asgi_app()
def fastapi_app():
    return web_app