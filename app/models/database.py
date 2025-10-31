from datetime import datetime
from typing import Optional, List
from sqlmodel import SQLModel, Field, Relationship
from enum import Enum

class TaskType(str, Enum):
    MERGE = "merge"
    SPLIT = "split"

class TaskStatus(str, Enum):
    PENDING = "pending"
    PROCESSING = "processing" 
    COMPLETED = "completed"
    FAILED = "failed"

class User(SQLModel, table=True):
    id: Optional[int] = Field(default=None, primary_key=True)
    user_uuid: str = Field(unique=True, index=True)
    session_id: Optional[str] = Field(default=None)
    ip_address: Optional[str] = Field(default=None)
    created_at: datetime = Field(default_factory=datetime.now)
    last_active: datetime = Field(default_factory=datetime.now)
    
    # 关系
    tasks: List["Task"] = Relationship(back_populates="user")

class Task(SQLModel, table=True):
    id: Optional[int] = Field(default=None, primary_key=True)
    task_id: str = Field(unique=True, index=True)  # 用作目录名的任务ID
    user_id: int = Field(foreign_key="user.id")
    task_type: TaskType
    status: TaskStatus = Field(default=TaskStatus.PENDING)
    
    # 任务参数
    title_rows: Optional[int] = Field(default=None)  # 标题行数（合并用）
    group_column: Optional[str] = Field(default=None)  # 分组列名（拆分用）
    
    # 文件信息
    input_files: str = Field(default="[]")  # JSON字符串存储文件信息列表，格式：[{"temp_path": "...", "original_name": "..."}]
    output_file: Optional[str] = Field(default=None)  # 输出文件路径
    
    # 时间戳
    created_at: datetime = Field(default_factory=datetime.now)
    started_at: Optional[datetime] = Field(default=None)
    completed_at: Optional[datetime] = Field(default=None)
    
    # 错误信息
    error_message: Optional[str] = Field(default=None)
    
    # 关系
    user: User = Relationship(back_populates="tasks")