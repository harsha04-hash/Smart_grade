from fastapi import APIRouter, HTTPException, status, Depends
from typing import List
import logging

from app.models import Exam, Submission, User, UserRole, ChatRequest, ChatResponse
from app.routes.auth import get_current_user
from app.services.db_service import get_database
from app.services.rag_service import rag_service
from app.services.llm_service import llm_service

logger = logging.getLogger(__name__)
router = APIRouter(prefix="/student", tags=["Student"])


def require_student(current_user: User = Depends(get_current_user)) -> User:
    """Dependency to ensure user is a student"""
    if current_user.role != UserRole.STUDENT:
        raise HTTPException(
            status_code=status.HTTP_403_FORBIDDEN,
            detail="Only students can access this endpoint"
        )
    return current_user


@router.get("/exams", response_model=List[dict])
async def get_student_exams(
    current_user: User = Depends(require_student),
    db=Depends(get_database)
):
    """
    Get all exams for the student's class
    Returns exam info along with submission status
    """
    try:
        # Get all exams for student's class
        exam_cursor = db.exams.find({"class_name": current_user.class_name})
        exams_data = []
        
        async for exam_doc in exam_cursor:
            # Check if student has a submission for this exam
            submission = await db.submissions.find_one({
                "exam_id": exam_doc["_id"],
                "student_id": current_user.id
            })
            
            exam_data = {
                "id": exam_doc["_id"],
                "subject": exam_doc["subject"],
                "topic": exam_doc["topic"],
                "class_name": exam_doc["class_name"],
                "total_marks": exam_doc.get("total_marks", exam_doc.get("num_questions", 5) * 10),
                "created_at": exam_doc["created_at"],
                "has_submission": submission is not None,
                "status": submission.get("score") is not None if submission else False,
                "score": submission.get("score") if submission else None,
                "grade": submission.get("grade") if submission else None
            }
            
            exams_data.append(exam_data)
        
        return exams_data
        
    except Exception as e:
        logger.error(f"Error fetching student exams: {e}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail="Failed to fetch exams"
        )


@router.get("/exam/{exam_id}", response_model=Submission)
async def get_exam_results(
    exam_id: str,
    current_user: User = Depends(require_student),
    db=Depends(get_database)
):
    """
    Get detailed results for a specific exam
    Shows score, grade, question-by-question breakdown, and AI feedback
    """
    try:
        # Get submission
        submission = await db.submissions.find_one({
            "exam_id": exam_id,
            "student_id": current_user.id
        })
        
        if not submission:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail="No submission found for this exam"
            )
        
        # Convert _id to id for Pydantic model
        submission["id"] = submission.pop("_id")
        return Submission(**submission)
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Error fetching exam results: {e}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail="Failed to fetch exam results"
        )


@router.post("/chat", response_model=ChatResponse)
async def chat_with_tutor(
    chat_request: ChatRequest,
    current_user: User = Depends(require_student),
    db=Depends(get_database)
):
    """
    Context-aware chatbot powered by RAG
    Student can ask questions specific to their exam performance
    """
    try:
        # Verify submission exists
        submission = await db.submissions.find_one({
            "exam_id": chat_request.exam_id,
            "student_id": current_user.id
        })
        
        if not submission:
            raise HTTPException(
                status_code=status.HTTP_404_NOT_FOUND,
                detail="No submission found for this exam"
            )
        
        # Retrieve relevant context from ChromaDB
        # Temporarily disabled RAG service
        # logger.info(f"Retrieving context for student {current_user.id}, exam {chat_request.exam_id}")
        # context = await rag_service.retrieve_context(
        #     exam_id=chat_request.exam_id,
        #     student_id=current_user.id,
        #     query=chat_request.question,
        #     n_results=5
        # )
        context = "No context available - RAG service disabled"
        
        # Generate response using LLM with RAG context
        logger.info(f"Generating chat response for student {current_user.id}")
        answer = await llm_service.chat_with_tutor(
            context=context,
            question=chat_request.question,
            chat_history=[msg.dict() for msg in chat_request.chat_history]
        )
        
        return ChatResponse(
            answer=answer,
            sources=["Exam Context", "Grading Feedback", "Answer Key"]
        )
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Error in chat: {e}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to generate response: {str(e)}"
        )


@router.get("/dashboard-stats")
async def get_dashboard_stats(
    current_user: User = Depends(require_student),
    db=Depends(get_database)
):
    """Get student dashboard statistics"""
    try:
        # Count total exams for the class
        total_exams = await db.exams.count_documents({"class_name": current_user.class_name})
        
        # Get all submissions for this student
        submission_cursor = db.submissions.find({"student_id": current_user.id})
        submissions = []
        total_score = 0
        total_marks = 0
        
        async for sub in submission_cursor:
            submissions.append(sub)
            total_score += sub["score"]
            total_marks += sub["total_marks"]
        
        completed_exams = len(submissions)
        average_percentage = (total_score / total_marks * 100) if total_marks > 0 else 0
        
        # Get grade distribution
        grade_counts = {}
        for sub in submissions:
            grade = sub["grade"]
            grade_counts[grade] = grade_counts.get(grade, 0) + 1
        
        return {
            "total_exams": total_exams,
            "completed_exams": completed_exams,
            "pending_exams": total_exams - completed_exams,
            "average_percentage": round(average_percentage, 2),
            "grade_distribution": grade_counts,
            "total_score": total_score,
            "total_marks": total_marks
        }
        
    except Exception as e:
        logger.error(f"Error fetching dashboard stats: {e}")
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail="Failed to fetch dashboard statistics"
        )
