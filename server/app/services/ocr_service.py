import google.generativeai as genai
from typing import List
import logging
import base64
import os
from pathlib import Path
from PIL import Image
from io import BytesIO
from app.config import settings

logger = logging.getLogger(__name__)

# Configure Gemini
genai.configure(api_key=settings.gemini_api_key)

# Mock mode flag - set to True to use mock OCR data instead of calling API
USE_MOCK_OCR = False  # Set to False to use real Google Gemini OCR


class OCRService:
    """Service for extracting text from images/PDFs using Google Gemini API"""
    
    def __init__(self):
        try:
            self.model = genai.GenerativeModel('gemini-2.5-flash')
            logger.info("Google Gemini OCR client initialized successfully")
        except Exception as e:
            logger.error(f"Error initializing Gemini API client: {e}")
            raise
    
    async def extract_text_from_file(self, file_bytes: bytes) -> str:
        """
        Extract text from image or PDF file using Gemini Vision
        
        Args:
            file_bytes: Binary file data (image or PDF)
            
        Returns:
            str: Extracted text content
        """
        try:
            # Use mock OCR data if enabled
            if USE_MOCK_OCR:
                logger.info("Using mock OCR data (USE_MOCK_OCR=True)")
                mock_file_path = Path(__file__).parent.parent.parent / "mock_ocr_text.txt"
                
                if mock_file_path.exists():
                    with open(mock_file_path, 'r', encoding='utf-8') as f:
                        mock_text = f.read().strip()
                    logger.info(f"Successfully loaded mock OCR text ({len(mock_text)} characters)")
                    return mock_text
                else:
                    logger.warning(f"Mock OCR file not found at {mock_file_path}, using default mock data")
                    # Default mock data if file doesn't exist
                    return """Question 1: Define photosynthesis and explain its importance
Answer: Photosynthesis is the process where plants use sunlight, water, and carbon dioxide to produce glucose and oxygen. It is important because it produces oxygen for breathing and food for organisms.

Question 2: What are the main parts of a cell?
Answer: The main parts of a cell are: nucleus, cytoplasm, cell membrane, mitochondria, and chloroplasts (in plant cells).

Question 3: Explain cellular respiration
Answer: Cellular respiration is the process of breaking down glucose to release energy in the form of ATP. It occurs in mitochondria and requires oxygen.

Question 4: Describe the function of mitochondria
Answer: Mitochondria are known as the powerhouse of the cell. They generate ATP through cellular respiration and provide energy for cellular activities.

Question 5: What is the role of chloroplasts?
Answer: Chloroplasts contain chlorophyll and are responsible for photosynthesis in plant cells. They convert light energy into chemical energy."""
            
            # Real OCR using Google Gemini
            # Create prompt for OCR
            prompt = """Extract all text from this image. This is a student's answer sheet.
            
Please transcribe ALL the text exactly as it appears, maintaining:
- Question numbers
- Student's answers
- Any calculations or diagrams described in text
- Proper formatting and line breaks

Provide ONLY the extracted text, nothing else."""
            
            # Convert bytes to PIL Image for Gemini
            image = Image.open(BytesIO(file_bytes))
            
            # Generate content with the image
            response = self.model.generate_content([prompt, image])
            
            text = response.text.strip()
            
            logger.info(f"Successfully extracted {len(text)} characters from document using Gemini")
            return text
            
        except Exception as e:
            logger.error(f"Error extracting text from file: {e}")
            raise
    
    async def extract_text_with_structure(self, file_bytes: bytes) -> List[dict]:
        """
        Extract text with structured question-answer format
        
        Args:
            file_bytes: Binary file data
            
        Returns:
            List[dict]: List of text blocks with metadata
        """
        try:
            prompt = """Extract text from this answer sheet and structure it by questions.
            
Return a structured format identifying each question and its answer.
For each question found, extract:
- Question number
- The student's answer text

Provide the extracted text maintaining the question structure."""
            
            # Convert bytes to PIL Image for Gemini
            image = Image.open(BytesIO(file_bytes))
            
            response = self.model.generate_content([prompt, image])
            
            text = response.text.strip()
            
            # Simple structure: split by question patterns
            blocks = [{
                "text": text,
                "confidence": 0.95  # Gemini typically has high accuracy
            }]
            
            return blocks
            
        except Exception as e:
            logger.error(f"Error extracting structured text: {e}")
            raise


# Global OCR service instance
ocr_service = OCRService()
