import json
import os
import time
from datetime import datetime, timezone, timedelta
from typing import List, Dict, Optional
from app.core.logger import webapp_logger

class ProcessingHistory:
    """Processing history management for RLS Security WebApp"""
    
    def __init__(self, history_file="processing_history.json", max_history=100):
        self.history_file = history_file
        self.max_history = max_history
        self.history = self._load_history()
    
    def _load_history(self) -> List[Dict]:
        """Load processing history from file"""
        try:
            if os.path.exists(self.history_file):
                with open(self.history_file, 'r', encoding='utf-8') as f:
                    history = json.load(f)
                    # Ensure it's a list
                    if not isinstance(history, list):
                        history = []
                    return history
        except Exception as e:
            webapp_logger.log_error(
                error_type="history_load_error",
                error_message=str(e),
                context={"history_file": self.history_file}
            )
        return []
    
    def _save_history(self):
        """Save processing history to file"""
        try:
            with open(self.history_file, 'w', encoding='utf-8') as f:
                json.dump(self.history, f, indent=2, ensure_ascii=False)
        except Exception as e:
            webapp_logger.log_error(
                error_type="history_save_error",
                error_message=str(e),
                context={"history_file": self.history_file}
            )
    
    def add_processing_record(self, mode: str, start_time: float, processing_log: List[str], 
                            success_count: int = 0, error_count: int = 0, user: str = "unknown") -> str:
        """Add a new processing record"""
        record_id = f"proc_{int(start_time)}_{mode}"
        
        # Convert to UTC+7 timezone
        utc_time = datetime.fromtimestamp(start_time, tz=timezone.utc)
        utc_plus_7 = utc_time.astimezone(timezone(timedelta(hours=7)))
        
        record = {
            'id': record_id,
            'mode': mode,  # 'security' or 'rls'
            'start_time': start_time,
            'start_datetime': utc_plus_7.isoformat(),
            'processing_log': processing_log,
            'success_count': success_count,
            'error_count': error_count,
            'total_count': success_count + error_count,
            'user': user,
            'status': 'completed' if error_count == 0 else 'completed_with_errors'
        }
        
        # Add to beginning of list (most recent first)
        self.history.insert(0, record)
        
        # Keep only max_history records
        if len(self.history) > self.max_history:
            self.history = self.history[:self.max_history]
        
        self._save_history()
        
        # Log the processing record
        webapp_logger.log_activity(
            activity_type="processing_completed",
            user=user,
            action=f"process_{mode}",
            details={
                "record_id": record_id,
                "success_count": success_count,
                "error_count": error_count,
                "total_count": success_count + error_count
            }
        )
        
        return record_id
    
    def get_all_history(self) -> List[Dict]:
        """Get all processing history"""
        return self.history
    
    def get_history_by_mode(self, mode: str) -> List[Dict]:
        """Get processing history filtered by mode"""
        return [record for record in self.history if record['mode'] == mode]
    
    def get_recent_history(self, limit: int = 10) -> List[Dict]:
        """Get recent processing history"""
        return self.history[:limit]
    
    def get_record_by_id(self, record_id: str) -> Optional[Dict]:
        """Get a specific processing record by ID"""
        for record in self.history:
            if record['id'] == record_id:
                return record
        return None
    
    def delete_record(self, record_id: str) -> bool:
        """Delete a processing record"""
        for i, record in enumerate(self.history):
            if record['id'] == record_id:
                deleted_record = self.history.pop(i)
                self._save_history()
                
                webapp_logger.log_activity(
                    activity_type="processing_record_deleted",
                    user="web_interface",
                    action="delete_record",
                    details={"record_id": record_id}
                )
                return True
        return False
    
    def clear_history(self, mode: Optional[str] = None):
        """Clear processing history"""
        if mode:
            # Clear history for specific mode
            self.history = [record for record in self.history if record['mode'] != mode]
            webapp_logger.log_activity(
                activity_type="processing_history_cleared",
                user="web_interface",
                action="clear_history_mode",
                details={"mode": mode}
            )
        else:
            # Clear all history
            self.history = []
            webapp_logger.log_activity(
                activity_type="processing_history_cleared",
                user="web_interface",
                action="clear_all_history",
                details={}
            )
        
        self._save_history()
    
    def get_statistics(self) -> Dict:
        """Get processing statistics"""
        if not self.history:
            return {
                'total_records': 0,
                'security_count': 0,
                'rls_count': 0,
                'total_success': 0,
                'total_errors': 0
            }
        
        security_records = [r for r in self.history if r['mode'] == 'security']
        rls_records = [r for r in self.history if r['mode'] == 'rls']
        
        total_success = sum(r['success_count'] for r in self.history)
        total_errors = sum(r['error_count'] for r in self.history)
        
        return {
            'total_records': len(self.history),
            'security_count': len(security_records),
            'rls_count': len(rls_records),
            'total_success': total_success,
            'total_errors': total_errors,
            'success_rate': (total_success / (total_success + total_errors) * 100) if (total_success + total_errors) > 0 else 0
        }

# Create global processing history instance
processing_history = ProcessingHistory() 