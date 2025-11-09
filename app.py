from fastapi import FastAPI, File, UploadFile, HTTPException, BackgroundTasks
from fastapi.responses import JSONResponse, FileResponse
import os
import tempfile
from pathlib import Path
from azure.ai.documentintelligence import DocumentIntelligenceClient
from azure.core.credentials import AzureKeyCredential
from openai import AzureOpenAI
import json
from datetime import datetime
from dotenv import load_dotenv
import traceback
import logging
import shutil
from azure.ai.documentintelligence.models import DocumentContentFormat, AnalyzeResult
from urllib.parse import quote
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

# Load environment variables
load_dotenv()

app = FastAPI(title="PDF Math Question Extractor API with Azure")

# Add exception handler
@app.exception_handler(Exception)
async def global_exception_handler(request, exc):
    logger.error(f"Global exception handler caught: {str(exc)}")
    logger.error(traceback.format_exc())
    return JSONResponse(
        status_code=500,
        content={
            "error": "Internal Server Error",
            "detail": str(exc),
            "type": type(exc).__name__
        }
    )

# Azure Configuration
class AzureConfig:
    def __init__(self):
        self.doc_intelligence_endpoint = None
        self.doc_intelligence_key = None
        self.openai_endpoint = None
        self.openai_key = None
        self.openai_deployment = None
        self.openai_api_version = None
        self.client = None
        self.openai_client = None
    
    def configure_from_env(self):
        try:
            doc_endpoint = os.getenv("AZURE_DOC_INTELLIGENCE_ENDPOINT")
            doc_key = os.getenv("AZURE_DOC_INTELLIGENCE_KEY")
            openai_endpoint = os.getenv("AZURE_OPENAI_ENDPOINT")
            openai_key = os.getenv("AZURE_OPENAI_KEY")
            openai_deployment = os.getenv("AZURE_OPENAI_DEPLOYMENT")
            openai_api_version = os.getenv("AZURE_OPENAI_API_VERSION", "2024-02-15-preview")

            required_vars = {
                "AZURE_DOC_INTELLIGENCE_ENDPOINT": doc_endpoint,
                "AZURE_DOC_INTELLIGENCE_KEY": doc_key,
                "AZURE_OPENAI_ENDPOINT": openai_endpoint,
                "AZURE_OPENAI_KEY": openai_key,
                "AZURE_OPENAI_DEPLOYMENT": openai_deployment
            }
            
            missing = [key for key, value in required_vars.items() if not value]
            if missing:
                raise ValueError(f"Missing required environment variables: {', '.join(missing)}")
            
            self.doc_intelligence_endpoint = doc_endpoint
            self.doc_intelligence_key = doc_key
            self.client = DocumentIntelligenceClient(endpoint=doc_endpoint, credential=AzureKeyCredential(doc_key))
            
            self.openai_endpoint = openai_endpoint
            self.openai_key = openai_key
            self.openai_deployment = openai_deployment
            self.openai_api_version = openai_api_version
            self.openai_client = AzureOpenAI(azure_endpoint=openai_endpoint, api_key=openai_key, api_version=self.openai_api_version)
            
            logger.info("Azure services configured successfully")
            
        except Exception as e:
            logger.error(f"Configuration error: {str(e)}")
            raise

azure_config = AzureConfig()

@app.on_event("startup")
async def startup_event():
    try:
        logger.info("Starting application initialization...")
        azure_config.configure_from_env()
    except Exception as e:
        logger.error(f"❌ Application startup failed: {e}")

def extract_markdown_from_pdf_azure(pdf_path: str) -> dict:
    """
    Extract text from PDF as markdown format using Azure Document Intelligence
    """
    if not azure_config.client:
        raise HTTPException(status_code=400, detail="Azure Document Intelligence not configured.")
    
    try:
        with open(pdf_path, "rb") as f:
            # Use prebuilt-layout for better structure extraction with markdown output
            poller = azure_config.client.begin_analyze_document(
                "prebuilt-layout",
                body=f,
                output_content_format=DocumentContentFormat.MARKDOWN
            )
        result = poller.result()
        
        pages_info = []
        full_content = ""
        
        # Get full document content in markdown
        if hasattr(result, 'content') and result.content:
            full_content = result.content
        
        # Extract page information
        for page in result.pages:
            page_info = {
                "page_number": page.page_number,
                "width": page.width if hasattr(page, 'width') else None,
                "height": page.height if hasattr(page, 'height') else None,
                "unit": page.unit if hasattr(page, 'unit') else None
            }
            pages_info.append(page_info)
        
        detected_languages = [lang.locale for lang in result.languages] if result.languages else []
        
        logger.info(f"Extracted {len(pages_info)} pages, content length: {len(full_content)} chars")
        
        return {
            "pages": pages_info,
            "page_count": len(pages_info),
            "languages": detected_languages,
            "full_content": full_content
        }
    except Exception as e:
        logger.error(f"Document Intelligence extraction error: {e}")
        raise HTTPException(status_code=500, detail=f"Azure Document Intelligence failed: {e}")

def extract_questions_from_markdown(markdown_content: str, page_metadata: dict) -> list:
    """
    Extract complex math questions and solutions from markdown-formatted content.
    Optimized for Arabic mathematics textbooks with complex numbers, radicals, and multi-step solutions.
    """
    if not azure_config.openai_client:
        raise HTTPException(status_code=400, detail="Azure OpenAI not configured.")
    
    try:
        system_prompt = """أنت خبير في التعليم الرياضي متخصص في الكتب الرياضية العربية. لديك خبرة عميقة في:
- الأعداد المركبة وعمليات الوحدة التخيلية (i, i², i³, i⁴)
- الجذور التربيعية والجذور والأعداد غير النسبية (√2, √3, √-1)
- العمليات الجبرية مع التعبيرات المركبة
- الحلول الرياضية متعددة الخطوات والاشتقاقات
- المصطلحات والرموز الرياضية العربية
- بنية المحتوى التعليمي في الكتب المدرسية العربية

مهمتك هي استخراج جميع المسائل/الأمثلة الرياضية وحلولها الكاملة من المحتوى المقدم."""

        user_prompt = f"""**معلومات الوثيقة:**
- إجمالي الصفحات: {page_metadata.get('page_count', 'غير معروف')}
- اللغات: {', '.join(page_metadata.get('languages', ['ar']))}
- نوع المحتوى: كتاب رياضيات (عربي)

**تعليمات الاستخراج:**

1. **تحديد جميع الأمثلة والتمارين:**
   - ابحث عن الأمثلة المرقمة: مثال / مثال 1، 2، 3... أو ①، ②، ③، إلخ.
   - ابحث عن مسائل التمارين ذات الأرقام أو التسميات
   - قم بتضمين الأمثلة المحلولة (مع الحلول) ومسائل الممارسة
   - تعرف على عناوين الأقسام مثل "قوى (i)" أو "العمليات على مجموعة الأعداد المركبة"

2. **استخراج الحلول الكاملة:**
   - التقط الحل الكامل خطوة بخطوة، وليس الإجابة النهائية فقط
   - قم بتضمين جميع الخطوات الوسيطة الموضحة في الحل
   - احتفظ بالتسلسل المنطقي: المسألة ← الخطوات ← الإجابة النهائية
   - احتفظ بالملاحظات التوضيحية بالعربية (مثل "بالتربيع"، "لذلك"، إلخ.)

3. **الترميز الرياضي - مهم جداً:**
   - الأعداد المركبة: i, i², i³, i⁴, (a + bi), (-3 + 2i)، إلخ.
   - الجذور التربيعية: √1, √4, √9, √49, √100, √-1, √-4, √-16، إلخ.
   - الجذور مع المعاملات: 3√3, 2√2, 5√3, 7√2، إلخ.
   - القوى والأسس: i¹³, i¹⁷, i²⁵, i⁹⁹, i⁵⁵⁵, i⁹⁹⁸، إلخ.
   - الكسور: 3/2, 1/4, 7/4, -3/2، إلخ.
   - العمليات: +, -, ×, ÷, =, ≠, ≃, ≤, ≥
   - احتفظ بالترميز الدقيق كما هو مكتوب

4. **التعرف على البنية:**
   - **الموضوع الرئيسي/القسم:** استخرج عناوين الأقسام (مثل "مدخل الى موضوع الاعداد المركبة")
   - **رقم المثال:** المعرّف (مثل "مثال 1"، "①"، "Example 1")
   - **نص المسألة:** السؤال المطروح (مثل "جد ناتج ما يأتي: i¹³")
   - **خطوات الحل:** كل سطر من عملية الحل
   - **الإجابة النهائية:** النتيجة النهائية
   - **السياق/الملاحظات:** أي مربعات صفراء أو زرقاء أو ملاحظات مهمة

5. **فهم السياق العربي:**
   - "جد ناتج" = أوجد النتيجة
   - "بالتربيع" = بالتربيع
   - "لذلك" / "إذن" = لذلك/إذن
   - "خلاصة" = ملخص
   - "مثال" = مثال
   - "(خطأ)" = (خطأ)
   - تعرف على المربعات الملونة للمفاهيم المهمة

6. **التعامل مع التخطيطات المعقدة:**
   - أعمدة متعددة من المسائل
   - أمثلة جنباً إلى جنب
   - مربعات مميزة مع الصيغ الرئيسية
   - جداول تظهر النتائج

**تنسيق الإخراج - مصفوفة JSON:**

أرجع مصفوفة JSON حيث يمثل كل كائن مثالاً/مسألة واحدة مع الحل الكامل:

**ملاحظة مهمة جداً: جميع النصوص يجب أن تكون باللغة العربية فقط**

```json
[
  {{
    "رقم_المثال": "1" أو "مثال 1" أو "①",
    "عنوان_القسم": "قوى (i)" أو اسم القسم,
    "نص_المسألة": "جد ناتج ما يأتي: i¹³",
    "خطوات_الحل": [
      "i¹³ = (i⁴)³ · i¹",
      "= (1)(i) = i"
    ],
    "الإجابة_النهائية": "i",
    "نوع_المسألة": "أعداد_مركبة|جذور|جبر|معادلات|أخرى",
    "المواضيع_الرياضية": ["الأعداد المركبة", "قوى i"],
    "يحتوي_رسم": false,
    "وصف_الرسم": "",
    "ملاحظات": "أي ملاحظات مهمة أو سياق من المربعات الملونة",
    "اللغة_الأصلية": "ar",
    "مستوى_الصعوبة": "أساسي|متوسط|متقدم",
    "مراجع_الصفحات": "أرقام الصفحات إن أمكن تحديدها"
  }}
]
```

**قواعد حرجة:**
- استخرج كل مثال/مسألة، حتى لو كان هناك 50+ في الصفحة
- قم بتضمين الحل الكامل، وليس ملخصات
- احتفظ بالترميز الرياضي تماماً كما هو مكتوب
- احتفظ بالنص العربي في الخط الأصلي
- إذا كان الحل يحتوي على 5 خطوات، قم بتضمين جميع الخطوات الخمس
- ضع علامة على المسائل بدون حلول بمصفوفة خطوات_الحل فارغة
- لا تتخطى الأمثلة لأنها تبدو متشابهة
- **جميع أسماء الحقول والنصوص يجب أن تكون بالعربية**

**محتوى Markdown للتحليل:**

{markdown_content}

**أرجع مصفوفة JSON فقط، بدون نصوص أخرى. جميع المفاتيح والقيم النصية يجب أن تكون بالعربية:**"""

        response = azure_config.openai_client.chat.completions.create(
            model=azure_config.openai_deployment,
            messages=[
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt}
            ],
            temperature=0.05,  # Very low for consistency
            max_tokens=16000,  # Maximum for detailed solutions
            top_p=0.95
        )
        
        result_text = response.choices[0].message.content.strip()
        
        # Clean up markdown code blocks if present
        if result_text.startswith("```json"):
            result_text = result_text[7:]
        elif result_text.startswith("```"):
            result_text = result_text[3:]
        if result_text.endswith("```"):
            result_text = result_text[:-3]
        result_text = result_text.strip()
        
        # Log the raw response for debugging
        logger.info(f"LLM Response length: {len(result_text)} chars")
        logger.debug(f"First 500 chars: {result_text[:500]}")
        
        try:
            questions = json.loads(result_text)
        except json.JSONDecodeError as e:
            logger.error(f"JSON parsing failed: {e}")
            logger.error(f"Problematic JSON (first 1000 chars): {result_text[:1000]}")
            # Try to fix common JSON issues
            result_text = result_text.replace("'", '"')  # Replace single quotes
            result_text = result_text.replace('\n', ' ')  # Remove newlines that break JSON
            try:
                questions = json.loads(result_text)
            except:
                return []
        
        # Validate structure
        if not isinstance(questions, list):
            logger.warning(f"Expected list of questions, got {type(questions)}")
            return []
        
        logger.info(f"Successfully extracted {len(questions)} examples/problems")
        return questions
        
    except Exception as e:
        logger.error(f"OpenAI extraction error: {e}")
        logger.error(traceback.format_exc())
        # Return empty list instead of raising to allow partial processing
        return []

def save_questions_to_excel(questions, output_path, original_filename=None):
    """
    Save extracted questions to a formatted Excel file optimized for Arabic math content
    """
    try:
        # Create DataFrame
        df = pd.DataFrame(questions)
        
        # Reorder columns for better readability (Arabic field names)
        column_order = [
            'رقم_المثال', 'عنوان_القسم', 'نص_المسألة', 
            'خطوات_الحل', 'الإجابة_النهائية', 'نوع_المسألة',
            'المواضيع_الرياضية', 'مستوى_الصعوبة', 'ملاحظات',
            'يحتوي_رسم', 'وصف_الرسم', 
            'اللغة_الأصلية', 'مراجع_الصفحات'
        ]
        
        # Only include columns that exist
        existing_columns = [col for col in column_order if col in df.columns]
        df = df[existing_columns]
        
        # Convert solution_steps array to text for Excel
        if 'خطوات_الحل' in df.columns:
            df['خطوات_الحل'] = df['خطوات_الحل'].apply(
                lambda x: '\n'.join(x) if isinstance(x, list) else str(x)
            )
        
        # Convert mathematical_topics array to text
        if 'المواضيع_الرياضية' in df.columns:
            df['المواضيع_الرياضية'] = df['المواضيع_الرياضية'].apply(
                lambda x: ', '.join(x) if isinstance(x, list) else str(x)
            )
        
        # Save to Excel
        df.to_excel(output_path, index=False, engine='openpyxl')
        
        # Format the Excel file
        wb = load_workbook(output_path)
        ws = wb.active
        
        # Set RTL for Arabic content
        ws.sheet_view.rightToLeft = True
        
        # Style header row
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        
        # Adjust column widths and wrap text (Arabic field names)
        column_widths = {
            'رقم_المثال': 15,
            'عنوان_القسم': 35,
            'نص_المسألة': 50,
            'خطوات_الحل': 70,
            'الإجابة_النهائية': 30,
            'نوع_المسألة': 20,
            'المواضيع_الرياضية': 30,
            'مستوى_الصعوبة': 15,
            'ملاحظات': 40,
            'يحتوي_رسم': 15,
            'وصف_الرسم': 30,
            'اللغة_الأصلية': 12,
            'مراجع_الصفحات': 15
        }
        
        for idx, column in enumerate(ws.columns, 1):
            column_letter = get_column_letter(idx)
            column_name = column[0].value
            
            # Set width
            if column_name in column_widths:
                ws.column_dimensions[column_letter].width = column_widths[column_name]
            else:
                ws.column_dimensions[column_letter].width = 20
            
            # Wrap text for data cells and set alignment for RTL (Arabic columns)
            for cell in column[1:]:
                cell.alignment = Alignment(
                    wrap_text=True, 
                    vertical="top",
                    horizontal="right" if column_name in ['نص_المسألة', 'خطوات_الحل', 'الإجابة_النهائية', 'ملاحظات', 'عنوان_القسم'] else "left"
                )
                
                # Add borders
                thin_border = Border(
                    left=Side(style='thin'),
                    right=Side(style='thin'),
                    top=Side(style='thin'),
                    bottom=Side(style='thin')
                )
                cell.border = thin_border
        
        # Set row heights for better readability
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            ws.row_dimensions[row[0].row].height = 60
        
        # Save formatted workbook
        wb.save(output_path)
        logger.info(f"Excel file saved and formatted: {output_path}")
        
    except Exception as e:
        logger.error(f"Error saving Excel file: {e}")
        logger.error(traceback.format_exc())
        raise
    
def cleanup_temp_dir(temp_dir: str):
    """Background task to cleanup temporary directory"""
    try:
        if temp_dir and os.path.exists(temp_dir):
            shutil.rmtree(temp_dir)
            logger.info(f"Cleaned up temporary directory: {temp_dir}")
    except Exception as e:
        logger.error(f"Error cleaning up temporary directory: {e}")

@app.post("/extract")
async def extract_questions(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(..., description="PDF file to process"), 
    return_format: str = "json"
):
    """
    Extract math questions from PDF and return as JSON or Excel file
    
    Parameters:
    - file: PDF file to process
    - return_format: "json" (default) or "excel"
    """
    if not file.filename.endswith('.pdf'):
        raise HTTPException(status_code=400, detail="Only PDF files are supported")

    temp_dir = None
    try:
        temp_dir = tempfile.mkdtemp()
        pdf_path = os.path.join(temp_dir, file.filename)
        
        with open(pdf_path, "wb") as f:
            shutil.copyfileobj(file.file, f)
        
        logger.info(f"Processing file: {file.filename}")
        logger.info("Starting markdown extraction from PDF...")
        extraction_result = extract_markdown_from_pdf_azure(pdf_path)
        
        if not extraction_result.get("full_content") and not extraction_result["pages"]:
            raise HTTPException(status_code=400, detail="No content could be extracted from the PDF.")

        all_questions = []
        
        # Process full document content
        if extraction_result.get("full_content"):
            logger.info(f"Processing document with {extraction_result['page_count']} pages...")
            page_metadata = {
                "page_count": extraction_result['page_count'],
                "languages": extraction_result['languages']
            }
            
            # For large documents, consider processing in chunks
            content = extraction_result["full_content"]
            content_length = len(content)
            
            logger.info(f"Document content length: {content_length} characters")
            
            # Process entire content (Azure OpenAI can handle large context)
            questions = extract_questions_from_markdown(content, page_metadata)
            
            if questions:
                all_questions.extend(questions)
                logger.info(f"Found {len(questions)} examples/problems in document.")
            else:
                logger.warning("No questions extracted from document content")
        
        if not all_questions:
            raise HTTPException(
                status_code=404, 
                detail="No mathematical examples or problems were found in the document. Please ensure the PDF contains mathematical content."
            )
        
        logger.info(f"✓ Successfully extracted {len(all_questions)} examples/problems from the document.")
        
        # Debug: Log a sample of the extracted questions
        if all_questions:
            logger.info(f"Sample extraction: {json.dumps(all_questions[0], ensure_ascii=False, indent=2)[:500]}...")
        
        # Return format based on parameter
        if return_format.lower() == "excel":
            # Generate Excel file
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            original_name = Path(file.filename).stem
            excel_filename = f"{original_name}_extracted_{timestamp}.xlsx"
            excel_path = os.path.join(temp_dir, excel_filename)
            
            logger.info(f"Preparing to save {len(all_questions)} examples/problems to Excel")
            
            save_questions_to_excel(all_questions, excel_path, file.filename)
            
            # Verify the file exists
            if not os.path.exists(excel_path):
                raise HTTPException(status_code=500, detail="Failed to create Excel file")
            
            file_size = os.path.getsize(excel_path)
            logger.info(f"Excel file created: {excel_filename} ({file_size} bytes)")
            
            # Schedule cleanup after response is sent
            background_tasks.add_task(cleanup_temp_dir, temp_dir)
            
            return FileResponse(
                path=excel_path,
                filename=excel_filename,
                media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                headers={
                    "Content-Disposition": f"attachment; filename*=UTF-8''{quote(excel_filename)}",
                    "Cache-Control": "no-cache"
                }
            )
        else:
            # Return JSON and cleanup immediately
            if temp_dir and os.path.exists(temp_dir):
                shutil.rmtree(temp_dir)
            return JSONResponse(
                content=all_questions,
                media_type="application/json; charset=utf-8"
            )
        
    except HTTPException:
        if temp_dir and os.path.exists(temp_dir):
            shutil.rmtree(temp_dir)
        raise
    except Exception as e:
        if temp_dir and os.path.exists(temp_dir):
            shutil.rmtree(temp_dir)
        logger.error(f"Unexpected error during extraction: {e}")
        logger.error(traceback.format_exc())
        raise HTTPException(status_code=500, detail=f"An unexpected error occurred: {e}")

@app.get("/health")
async def health_check():
    return {
        "api": "healthy",
        "timestamp": datetime.now().isoformat(),
        "version": "6.0-arabic-math-optimized"
    }

@app.get("/")
async def root():
    return {
        "name": "PDF Math Question Extractor API",
        "version": "6.0-arabic-math-optimized",
        "description": "Extracts complex mathematical problems and solutions from Arabic textbooks",
        "supported_content": [
            "Complex numbers and imaginary unit operations",
            "Square roots and radicals",
            "Multi-step solutions",
            "Arabic mathematical notation",
            "Mixed Arabic-English content"
        ]
    }

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)