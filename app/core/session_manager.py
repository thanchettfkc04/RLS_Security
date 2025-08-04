import json
import os
import time
from datetime import datetime, timedelta
from typing import Dict, Optional
import secrets
from app.core.logger import webapp_logger

class SessionManager:
    """Session management for RLS Security WebApp"""
    
    def __init__(self, session_file="sessions.json", session_timeout_hours=1):
        self.session_file = session_file
        self.session_timeout_hours = session_timeout_hours
        self.sessions = self._load_sessions()
    
    def _load_sessions(self) -> Dict:
        """Load sessions from file"""
        try:
            if os.path.exists(self.session_file):
                with open(self.session_file, 'r', encoding='utf-8') as f:
                    sessions = json.load(f)
                    # Clean expired sessions
                    current_time = time.time()
                    sessions = {k: v for k, v in sessions.items() 
                              if current_time - v.get('created_at', 0) < self.session_timeout_hours * 3600}
                    return sessions
        except Exception as e:
            webapp_logger.log_error(
                error_type="session_load_error",
                error_message=str(e),
                context={"session_file": self.session_file}
            )
        return {}
    
    def _save_sessions(self):
        """Save sessions to file"""
        try:
            with open(self.session_file, 'w', encoding='utf-8') as f:
                json.dump(self.sessions, f, indent=2, ensure_ascii=False)
        except Exception as e:
            webapp_logger.log_error(
                error_type="session_save_error",
                error_message=str(e),
                context={"session_file": self.session_file}
            )
    
    def create_session(self, user: str, credentials: Dict) -> str:
        """Create a new session for user"""
        session_id = secrets.token_urlsafe(32)
        current_time = time.time()
        
        session_data = {
            'user': user,
            'credentials': credentials,
            'uploaded_file': None,  # Store uploaded file info
            'created_at': current_time,
            'last_activity': current_time,
            'expires_at': current_time + (self.session_timeout_hours * 3600)
        }
        
        self.sessions[session_id] = session_data
        self._save_sessions()
        
        webapp_logger.log_activity(
            activity_type="session_created",
            user=user,
            action="login",
            details={"session_id": session_id[:8] + "...", "timeout_hours": self.session_timeout_hours}
        )
        
        return session_id
    
    def get_session(self, session_id: str) -> Optional[Dict]:
        """Get session data by session ID"""
        if session_id not in self.sessions:
            return None
        
        session = self.sessions[session_id]
        current_time = time.time()
        
        # Check if session is expired
        if current_time > session['expires_at']:
            self.delete_session(session_id)
            return None
        
        # Update last activity
        session['last_activity'] = current_time
        self._save_sessions()
        
        return session
    
    def update_session_activity(self, session_id: str):
        """Update session last activity time"""
        if session_id in self.sessions:
            self.sessions[session_id]['last_activity'] = time.time()
            self._save_sessions()
    
    def delete_session(self, session_id: str):
        """Delete a session"""
        if session_id in self.sessions:
            user = self.sessions[session_id].get('user', 'unknown')
            del self.sessions[session_id]
            self._save_sessions()
            
            webapp_logger.log_activity(
                activity_type="session_deleted",
                user=user,
                action="logout",
                details={"session_id": session_id[:8] + "..."}
            )
    
    def delete_user_sessions(self, user: str):
        """Delete all sessions for a specific user"""
        sessions_to_delete = []
        for session_id, session in self.sessions.items():
            if session.get('user') == user:
                sessions_to_delete.append(session_id)
        
        for session_id in sessions_to_delete:
            self.delete_session(session_id)
    
    def cleanup_expired_sessions(self):
        """Remove expired sessions"""
        current_time = time.time()
        expired_sessions = []
        
        for session_id, session in self.sessions.items():
            if current_time > session['expires_at']:
                expired_sessions.append(session_id)
        
        for session_id in expired_sessions:
            self.delete_session(session_id)
        
        if expired_sessions:
            webapp_logger.log_activity(
                activity_type="session_cleanup",
                user="system",
                action="cleanup_expired",
                details={"expired_count": len(expired_sessions)}
            )
    
    def get_active_sessions_count(self) -> int:
        """Get count of active sessions"""
        self.cleanup_expired_sessions()
        return len(self.sessions)
    
    def get_session_info(self, session_id: str) -> Optional[Dict]:
        """Get session info without credentials"""
        session = self.get_session(session_id)
        if session:
            return {
                'user': session['user'],
                'server_url': session['credentials'].get('server_url', ''),
                'uploaded_file': session.get('uploaded_file'),
                'created_at': session['created_at'],
                'last_activity': session['last_activity'],
                'expires_at': session['expires_at'],
                'session_id': session_id[:8] + "...",
                'created_date': datetime.fromtimestamp(session['created_at']).isoformat(),
                'last_activity_date': datetime.fromtimestamp(session['last_activity']).isoformat(),
                'expires_date': datetime.fromtimestamp(session['expires_at']).isoformat()
            }
        return None
    
    def update_uploaded_file(self, session_id: str, filename: str, upload_user: str):
        """Update session with uploaded file information"""
        if session_id in self.sessions:
            self.sessions[session_id]['uploaded_file'] = {
                'filename': filename,
                'upload_user': upload_user,
                'upload_time': time.time()
            }
            self._save_sessions()
            
            webapp_logger.log_activity(
                activity_type="file_uploaded",
                user=upload_user,
                action="upload_file",
                details={"filename": filename, "session_id": session_id[:8] + "..."}
            )
    


# Create global session manager instance
session_manager = SessionManager() 