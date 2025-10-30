import uuid
from datetime import datetime
from typing import Optional
from sqlmodel import Session, select
from fastapi import Request
from ..models.database import User
from loguru import logger

class UserService:
    
    @staticmethod
    def get_or_create_user(session: Session, request: Request, user_uuid: Optional[str] = None) -> User:
        """
        获取或创建用户
        基于 user_uuid、session 或 IP 进行用户识别
        """
        client_ip = request.client.host if request.client else "unknown"
        
        # 获取或生成 session_id
        session_id = None
        if hasattr(request, "session"):
            session_id = request.session.get("session_id")
            # 如果session中没有session_id，生成一个新的
            if not session_id:
                session_id = str(uuid.uuid4())
                request.session["session_id"] = session_id
                logger.info(f"Generated new session_id: {session_id}")
        
        user = None
        
        # 1. 优先通过 user_uuid 查找
        if user_uuid:
            user = session.exec(select(User).where(User.user_uuid == user_uuid)).first()
            if user:
                # 更新最后活跃时间
                user.last_active = datetime.now()
                user.ip_address = client_ip
                if session_id:
                    user.session_id = session_id
                session.add(user)
                session.commit()
                session.refresh(user)
                logger.info(f"Found existing user by UUID: {user_uuid}")
                return user
        
        # 2. 通过 session_id 查找
        if session_id:
            user = session.exec(select(User).where(User.session_id == session_id)).first()
            if user:
                user.last_active = datetime.now()
                user.ip_address = client_ip
                session.add(user)
                session.commit()
                session.refresh(user)
                logger.info(f"Found existing user by session: {session_id}")
                return user
        
        # 3. 通过 IP 查找最近的用户（1小时内）
        recent_time = datetime.now().timestamp() - 3600  # 1小时前
        user = session.exec(
            select(User)
            .where(User.ip_address == client_ip)
            .where(User.last_active >= datetime.fromtimestamp(recent_time))
            .order_by(User.last_active.desc())
        ).first()
        
        if user:
            user.last_active = datetime.now()
            if session_id:
                user.session_id = session_id
            session.add(user)
            session.commit()
            session.refresh(user)
            logger.info(f"Found existing user by IP: {client_ip}")
            return user
        
        # 4. 创建新用户
        new_user_uuid = str(uuid.uuid4())
        user = User(
            user_uuid=new_user_uuid,
            session_id=session_id,
            ip_address=client_ip,
        )
        session.add(user)
        session.commit()
        session.refresh(user)
        logger.info(f"Created new user: {new_user_uuid}")
        return user
    
    @staticmethod
    def update_user_activity(session: Session, user_id: int):
        """更新用户活跃时间"""
        user = session.get(User, user_id)
        if user:
            user.last_active = datetime.now()
            session.add(user)
            session.commit()