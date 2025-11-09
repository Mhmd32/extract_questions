# from fastapi import FastAPI, File, UploadFile, HTTPException, BackgroundTasks
# from fastapi.responses import JSONResponse, FileResponse
# import os
# import tempfile
# from pathlib import Path
# from azure.ai.formrecognizer import DocumentAnalysisClient
# from azure.core.credentials import AzureKeyCredential
# from openai import AzureOpenAI
# import json
# from datetime import datetime
# from dotenv import load_dotenv
# import traceback
# import logging
# import shutil
# from urllib.parse import quote
# import pandas as pd
# from openpyxl import load_workbook
# from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
# from openpyxl.utils import get_column_letter

# # Configure logging
# logging.basicConfig(
#     level=logging.INFO,
#     format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
# )
# logger = logging.getLogger(__name__)

# # Load environment variables
# load_dotenv()

# app = FastAPI(title="PDF Question Extractor API with Azure")

# # Add exception handler
# @app.exception_handler(Exception)
# async def global_exception_handler(request, exc):
#     logger.error(f"Global exception handler caught: {str(exc)}")
#     logger.error(traceback.format_exc())
#     return JSONResponse(
#         status_code=500,
#         content={
#             "error": "Internal Server Error",
#             "detail": str(exc),
#             "type": type(exc).__name__
#         }
#     )

# # Azure Configuration
# class AzureConfig:
#     def __init__(self):
#         self.doc_intelligence_endpoint = None
#         self.doc_intelligence_key = None
#         self.openai_endpoint = None
#         self.openai_key = None
#         self.openai_deployment = None
#         self.openai_api_version = None
#         self.client = None
#         self.openai_client = None
    
#     def configure_from_env(self):
#         try:
#             doc_endpoint = os.getenv("AZURE_DOC_INTELLIGENCE_ENDPOINT")
#             doc_key = os.getenv("AZURE_DOC_INTELLIGENCE_KEY")
#             openai_endpoint = os.getenv("AZURE_OPENAI_ENDPOINT")
#             openai_key = os.getenv("AZURE_OPENAI_KEY")
#             openai_deployment = os.getenv("AZURE_OPENAI_DEPLOYMENT")
#             openai_api_version = os.getenv("AZURE_OPENAI_API_VERSION", "2024-02-15-preview")

#             required_vars = {
#                 "AZURE_DOC_INTELLIGENCE_ENDPOINT": doc_endpoint,
#                 "AZURE_DOC_INTELLIGENCE_KEY": doc_key,
#                 "AZURE_OPENAI_ENDPOINT": openai_endpoint,
#                 "AZURE_OPENAI_KEY": openai_key,
#                 "AZURE_OPENAI_DEPLOYMENT": openai_deployment
#             }
            
#             missing = [key for key, value in required_vars.items() if not value]
#             if missing:
#                 raise ValueError(f"Missing required environment variables: {', '.join(missing)}")
            
#             self.doc_intelligence_endpoint = doc_endpoint
#             self.doc_intelligence_key = doc_key
#             self.client = DocumentAnalysisClient(endpoint=doc_endpoint, credential=AzureKeyCredential(doc_key))
            
#             self.openai_endpoint = openai_endpoint
#             self.openai_key = openai_key
#             self.openai_deployment = openai_deployment
#             self.openai_api_version = openai_api_version
#             self.openai_client = AzureOpenAI(azure_endpoint=openai_endpoint, api_key=openai_key, api_version=self.openai_api_version)
            
#             logger.info("Azure services configured successfully")
            
#         except Exception as e:
#             logger.error(f"Configuration error: {str(e)}")
#             raise

# azure_config = AzureConfig()

# @app.on_event("startup")
# async def startup_event():
#     try:
#         logger.info("Starting application initialization...")
#         azure_config.configure_from_env()
#     except Exception as e:
#         logger.error(f"❌ Application startup failed: {e}")

# def extract_text_from_pdf_azure(pdf_path: str) -> dict:
#     if not azure_config.client:
#         raise HTTPException(status_code=400, detail="Azure Document Intelligence not configured.")
    
#     try:
#         with open(pdf_path, "rb") as f:
#             poller = azure_config.client.begin_analyze_document("prebuilt-read", body=f)
#         result = poller.result()
        
#         pages_info = []
#         for page in result.pages:
#             page_info = {
#                 "page_number": page.page_number,
#                 "text": "\n".join([line.content for line in page.lines]) if page.lines else ""
#             }
#             pages_info.append(page_info)
        
#         detected_languages = [lang.locale for lang in result.languages] if result.languages else []
        
#         return {
#             "pages": pages_info,
#             "page_count": len(pages_info),
#             "languages": detected_languages
#         }
#     except Exception as e:
#         logger.error(f"Document Intelligence extraction error: {e}")
#         raise HTTPException(status_code=500, detail=f"Azure Document Intelligence failed: {e}")

# def extract_questions_from_page(page_text: str, page_metadata: dict) -> list:
#     if not azure_config.openai_client:
#         raise HTTPException(status_code=400, detail="Azure OpenAI not configured.")
    
#     try:
#         prompt = f"""You are an expert educational content analyzer. Your task is to extract all questions from the text of a single page provided below.

#         Page Information:
#         - Page Number: {page_metadata.get('page_number', 'Unknown')}
#         - Document Languages: {', '.join(page_metadata.get('languages', ['Unknown']))}

#         Task: Analyze the following page text and extract ALL questions.

#         Instructions:
#         1. Identify every question on the page.
#         2. For each question, extract the full question text, any sub-parts (a, b, c), and any provided answer.
#         3. Preserve the original language (e.g., Arabic, English) and formatting.

#         Output Format:
#         Return ONLY a JSON array of objects with this exact structure:
#         [
#         {{
#             "question_number": "Q1.a",
#             "question_text": "Complete question text.",
#             "answer": "Answer if provided, otherwise empty.",
#             "language": "ar" or "en",
#             "question_type": "multiple_choice|short_answer|other",
#             "page_number": {page_metadata.get('page_number')}
#         }}
#         ]
#         If no questions are found on this page, return an empty array [].

#         Page Text to Analyze:
#         {page_text}

#         JSON Output:"""

#         response = azure_config.openai_client.chat.completions.create(
#             model=azure_config.openai_deployment,
#             messages=[{"role": "system", "content": "You are an expert at extracting educational questions from text."}, {"role": "user", "content": prompt}],
#             temperature=0.1, max_tokens=4000, top_p=0.95
#         )
        
#         result_text = response.choices[0].message.content.strip()
#         if result_text.startswith("```json"):
#             result_text = result_text[7:-3].strip()
        
#         questions = json.loads(result_text)
#         return questions
        
#     except json.JSONDecodeError as e:
#         logger.error(f"JSON parsing error on page {page_metadata.get('page_number')}: {e}")
#         return []
#     except Exception as e:
#         logger.error(f"OpenAI extraction error on page {page_metadata.get('page_number')}: {e}")
#         raise HTTPException(status_code=500, detail=f"Azure OpenAI extraction failed: {e}")
    
# def save_questions_to_excel(questions, output_path):
#     df = pd.DataFrame(questions)
#     df.to_excel(output_path, index=False)
#     print(f"Excel file saved: {output_path}")
    
# def cleanup_temp_dir(temp_dir: str):
#     """Background task to cleanup temporary directory"""
#     try:
#         if temp_dir and os.path.exists(temp_dir):
#             shutil.rmtree(temp_dir)
#             logger.info(f"Cleaned up temporary directory: {temp_dir}")
#     except Exception as e:
#         logger.error(f"Error cleaning up temporary directory: {e}")

# @app.post("/extract")
# async def extract_questions(
#     background_tasks: BackgroundTasks,
#     file: UploadFile = File(..., description="PDF file to process"), 
#     return_format: str = "json"
# ):
#     """
#     Extract questions from PDF and return as JSON or Excel file
    
#     Parameters:
#     - file: PDF file to process
#     - return_format: "json" (default) or "excel"
#     """
#     if not file.filename.endswith('.pdf'):
#         raise HTTPException(status_code=400, detail="Only PDF files are supported")

#     temp_dir = None
#     try:
#         temp_dir = tempfile.mkdtemp()
#         pdf_path = os.path.join(temp_dir, file.filename)
        
#         with open(pdf_path, "wb") as f:
#             shutil.copyfileobj(file.file, f)
        
#         logger.info("Starting text extraction from PDF...")
#         extraction_result = extract_text_from_pdf_azure(pdf_path)
        
#         if not extraction_result["pages"]:
#             raise HTTPException(status_code=400, detail="No text could be extracted from the PDF.")

#         all_questions = []
#         for page in extraction_result["pages"]:
#             page_number = page['page_number']
#             page_text = page['text']
            
#             if not page_text.strip():
#                 logger.info(f"Page {page_number} is empty, skipping.")
#                 continue

#             logger.info(f"Processing page {page_number}/{extraction_result['page_count']}...")
#             page_metadata = {
#                 "page_number": page_number,
#                 "languages": extraction_result['languages']
#             }
#             questions_from_page = extract_questions_from_page(page_text, page_metadata)
            
#             if questions_from_page:
#                 all_questions.extend(questions_from_page)
#                 logger.info(f"Found {len(questions_from_page)} questions on page {page_number}.")
        
#         if not all_questions:
#             raise HTTPException(status_code=404, detail="No questions were found in the document.")
        
#         logger.info(f"Successfully extracted a total of {len(all_questions)} questions from the document.")
        
#         # Debug: Log a sample of the extracted questions
#         if all_questions:
#             logger.info(f"Sample question type: {type(all_questions[0])}")
#             logger.info(f"Sample question: {json.dumps(all_questions[0], ensure_ascii=False)}")
#             logger.info(f"All questions type: {type(all_questions)}")
        
#         # Return format based on parameter
#         if return_format.lower() == "excel":
#             # Generate Excel file
#             timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
#             original_name = Path(file.filename).stem
#             excel_filename = f"{original_name}_questions_{timestamp}.xlsx"
#             excel_path = os.path.join(temp_dir, excel_filename)
            
#             # Verify data structure before saving
#             logger.info(f"Preparing to save {len(all_questions)} questions to Excel")
            
#             # Ensure we're passing a proper list of dicts, not a JSON string
#             if isinstance(all_questions, str):
#                 logger.warning("all_questions is a string, parsing...")
#                 all_questions = json.loads(all_questions)
            
#             save_questions_to_excel(all_questions, excel_path, file.filename)
            
#             # Verify the file exists and is valid
#             if not os.path.exists(excel_path):
#                 raise HTTPException(status_code=500, detail="Failed to create Excel file")
            
#             # Schedule cleanup after response is sent
#             background_tasks.add_task(cleanup_temp_dir, temp_dir)
            
#             return FileResponse(
#                 path=excel_path,
#                 filename=excel_filename,
#                 media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
#                 headers={
#                     "Content-Disposition": f"attachment; filename*=UTF-8''{quote(excel_filename)}",
#                     "Cache-Control": "no-cache"
#                 }
#             )
#         else:
#             # Return JSON and cleanup immediately
#             if temp_dir and os.path.exists(temp_dir):
#                 shutil.rmtree(temp_dir)
#             return all_questions
        
#     except HTTPException:
#         # Cleanup on error
#         if temp_dir and os.path.exists(temp_dir):
#             shutil.rmtree(temp_dir)
#         raise
#     except Exception as e:
#         # Cleanup on error
#         if temp_dir and os.path.exists(temp_dir):
#             shutil.rmtree(temp_dir)
#         logger.error(f"Unexpected error during extraction: {e}")
#         logger.error(traceback.format_exc())
#         raise HTTPException(status_code=500, detail=f"An unexpected error occurred: {e}")

# @app.get("/health")
# async def health_check():
#     return { "api": "healthy", "timestamp": datetime.now().isoformat() }

# @app.get("/")
# async def root():
#     return { "name": "PDF Question Extractor API", "version": "4.0-excel-support" }

# if __name__ == "__main__":
#     import uvicorn
#     uvicorn.run(app, host="0.0.0.0", port=8000)