from sqlmodel import create_engine, SQLModel, Session
from typing import Generator
import json
import os
from loguru import logger

# 配置加载
def load_config():
    config_path = os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(__file__))), "config.json")
    with open(config_path, "r", encoding="utf-8") as f:
        return json.load(f)

config = load_config()

# 数据库连接
def get_database_url():
    db_config = config.get("database", {})
    if db_config.get("enabled", False) and db_config.get("type") == "mysql":
        # MySQL 配置
        user = db_config.get("user")
        password = db_config.get("password") 
        host = db_config.get("host", "localhost")
        port = db_config.get("port", 3306)
        database = db_config.get("database")
        return f"mysql+pymysql://{user}:{password}@{host}:{port}/{database}"
    else:
        # SQLite 配置（默认）
        sqlite_path = os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(__file__))), "excel_tools.db")
        return f"sqlite:///{sqlite_path}"

DATABASE_URL = get_database_url()
logger.info(f"Using database: {DATABASE_URL}")

# 创建数据库引擎
if "sqlite" in DATABASE_URL:
    engine = create_engine(DATABASE_URL, connect_args={"check_same_thread": False}, echo=False)
else:
    engine = create_engine(DATABASE_URL, echo=False)

def create_db_and_tables():
    """创建数据库表"""
    SQLModel.metadata.create_all(engine)

def get_session() -> Generator[Session, None, None]:
    """获取数据库会话"""
    with Session(engine) as session:
        yield session