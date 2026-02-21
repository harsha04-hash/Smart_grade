import google.generativeai as genai
from typing import List, Dict
import logging
import json
from app.config import settings
from app.models import QuestionCorrection

logger = logging.getLogger(__name__)

# Configure Gemini
genai.configure(api_key=settings.gemini_api_key)


class LLMService:
    """Service for AI-powered grading and chat using Google Gemini"""
    
    def __init__(self):
        try:
            self.model = genai.GenerativeModel('gemini-2.5-flash')
            logger.info("Google Gemini client initialized successfully")
        except Exception as e:
            logger.error(f"Error initializing Gemini client: {e}")
            raise
    
    async def grade_submission(
        self, 
        ocr_text: str, 
        questions_and_contexts: List[Dict[str, str]], 
        total_marks: int
    ) -> Dict:
        """
        Grade a student's submission using Gemini
        
        Args:
            ocr_text: Extracted text from student's answer sheet
            questions_and_contexts: List of {question, context} dicts from reference material
            total_marks: Maximum marks for the exam
            
        Returns:
            dict: Grading result with score, feedback, and corrections
        """
        try:
            # Format questions and contexts for the prompt
            questions_text = ""
            for idx, qc in enumerate(questions_and_contexts, 1):
                questions_text += f"\n\n**Question {idx}:** {qc['question']}\n"
                questions_text += f"**Reference Context:** {qc['context']}\n"
            
            prompt = f"""You are an expert exam evaluator. Analyze the student's answer sheet and provide detailed grading.

**Questions and Reference Material:**{questions_text}

**Student's Answers (OCR extracted):**
{ocr_text}

**Total Marks:** {total_marks}
**Number of Questions:** {len(questions_and_contexts)}

IMPORTANT: You MUST provide your evaluation in EXACTLY the following JSON format. ALL FIELDS ARE MANDATORY and you must strictly adhere to this schema:

{{
    "score": <total marks obtained as integer>,
    "feedback": "<overall feedback on strengths and weaknesses as string>",
    "corrections": [
        {{
            "question_number": <number as integer - REQUIRED>,
            "question": "<the actual question text as string - REQUIRED>",
            "student_answer": "<what student wrote as string - REQUIRED>",
            "model_answer": "<expected answer based on reference context as string - REQUIRED>",
            "marks_obtained": <marks as integer - REQUIRED>,
            "max_marks": <max marks for this question as integer - REQUIRED>,
            "feedback": "<specific feedback for this question as string - REQUIRED>"
        }}
    ]
}}

CRITICAL REQUIREMENTS:
- Return ONLY valid JSON, no extra text before or after
- ALL fields marked as REQUIRED must be included for every question
- Use proper data types: integers for numbers, strings for text
- The "corrections" array must contain one object per question
- Do NOT omit any fields even if you think they're not applicable

Evaluate each answer based on:
1. Accuracy compared to the reference context
2. Completeness of the answer
3. Understanding of the concept

Be fair, constructive, and educational in your feedback. Identify specific areas of improvement."""

            print(prompt)
            response = self.model.generate_content(prompt)
            result_text = response.text.strip()
            
            # Extract JSON from markdown code blocks if present
            if "```json" in result_text:
                result_text = result_text.split("```json")[1].split("```")[0].strip()
            elif "```" in result_text:
                result_text = result_text.split("```")[1].split("```")[0].strip()
            
            result = json.loads(result_text)
            
            # Calculate grade
            percentage = (result["score"] / total_marks) * 100
            grade = self._calculate_grade(percentage)
            result["grade"] = grade
            
            logger.info(f"Successfully graded submission: {result['score']}/{total_marks}")
            return result
            
        except Exception as e:
            logger.error(f"Error grading submission: {e}")
            raise
    
    async def chat_with_tutor(
        self, 
        context: str, 
        question: str, 
        chat_history: List[Dict] = None
    ) -> str:
        """
        Answer student questions using RAG context
        
        Args:
            context: Retrieved context from ChromaDB
            question: Student's question
            chat_history: Previous chat messages
            
        Returns:
            str: AI tutor's response
        """
        try:
            history_text = ""
            if chat_history:
                for msg in chat_history[-5:]:  # Last 5 messages for context
                    history_text += f"{msg['role'].capitalize()}: {msg['content']}\n"
            
            prompt = f"""You are an intelligent tutor helping a student understand their exam performance.

**Exam Context:**
{context}

**Conversation History:**
{history_text}

**Student's Question:**
{question}

Provide a clear, educational response. Reference specific parts of their exam where relevant. 
Be encouraging but honest about areas needing improvement. If the question is about marks lost,
explain the reasoning based on the grading feedback."""

            response = self.model.generate_content(prompt)
            answer = response.text.strip()
            
            logger.info("Generated chat response successfully")
            return answer
            
        except Exception as e:
            logger.error(f"Error generating chat response: {e}")
            raise
    
    def _calculate_grade(self, percentage: float) -> str:
        """Convert percentage to letter grade"""
        if percentage >= 90:
            return "A+"
        elif percentage >= 80:
            return "A"
        elif percentage >= 70:
            return "B"
        elif percentage >= 60:
            return "C"
        elif percentage >= 50:
            return "D"
        else:
            return "F"


# Global LLM service instance
llm_service = LLMService()
