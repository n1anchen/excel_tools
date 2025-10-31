from fastapi import FastAPI, Depends, HTTPException, UploadFile, File, Form, Request, Header
from fastapi.middleware.cors import CORSMiddleware
from starlette.middleware.sessions import SessionMiddleware
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from sqlmodel import Session
from typing import List, Optional
import os
import uuid
import json
from datetime import datetime
import shutil
from loguru import logger
import asyncio

from .models import get_session, create_db_and_tables
from .models.database import User, Task, TaskType, TaskStatus
from .services.user_service import UserService
from .services.excel_service import ExcelService
from .services.cleanup_service import CleanupService

# 配置日志
logger.add("logs/excel_tools.log", rotation="1 day", retention="30 days", level="INFO")

# 配置常量
MAX_FILE_SIZE = 100 * 1024 * 1024  # 100MB
MAX_FILE_SIZE_MB = 100

app = FastAPI(title="Excel 处理工具", description="Excel 文件合并与拆分工具", version="1.0.0")

# CORS 配置
app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://localhost:5173", "http://127.0.0.1:5173"],  # Vue 开发服务器
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Session 中间件
app.add_middleware(
    SessionMiddleware,
    secret_key="excel_tools_secret_key_change_in_production"  # 在生产环境中应该使用更安全的密钥
)

# 创建必要目录
os.makedirs("temp_files", exist_ok=True)
os.makedirs("result_files/merge", exist_ok=True)
os.makedirs("result_files/split", exist_ok=True)
os.makedirs("logs", exist_ok=True)

# 后台清理任务
async def cleanup_task():
    """后台定期清理过期文件"""
    while True:
        try:
            # 等待 24 小时
            await asyncio.sleep(24 * 60 * 60)

            # 执行清理
            logger.info("开始执行定期文件清理...")
            stats = CleanupService.cleanup_all(temp_days=7, result_days=30)
            logger.info(f"定期清理完成: {stats}")
        except Exception as e:
            logger.error(f"定期清理任务异常: {str(e)}")

@app.on_event("startup")
async def on_startup():
    create_db_and_tables()

    # 启动时执行一次清理
    try:
        logger.info("启动时执行文件清理...")
        stats = CleanupService.cleanup_all(temp_days=7, result_days=30)
        logger.info(f"启动清理完成: {stats}")
    except Exception as e:
        logger.error(f"启动清理失败: {str(e)}")

    # 启动后台清理任务
    asyncio.create_task(cleanup_task())

    logger.info("Excel 处理工具启动成功")

def get_current_user(
    request: Request,
    session: Session = Depends(get_session),
    x_user_id: Optional[str] = Header(None)
) -> User:
    """获取当前用户"""
    user = UserService.get_or_create_user(session, request, x_user_id)
    return user

def generate_task_id() -> str:
    """生成任务ID"""
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    random_part = str(uuid.uuid4())[:8]
    return f"{timestamp}_{random_part}"

@app.get("/")
async def read_root():
    return {"message": "Excel 处理工具 API"}

@app.get("/api/user/info")
async def get_user_info(
    request: Request,
    user: User = Depends(get_current_user)
):
    """获取用户信息"""
    # 获取客户端IP
    client_ip = request.client.host if request.client else "未知"

    # 尝试从代理头中获取真实IP
    forwarded_for = request.headers.get("X-Forwarded-For")
    if forwarded_for:
        client_ip = forwarded_for.split(",")[0].strip()

    real_ip = request.headers.get("X-Real-IP")
    if real_ip:
        client_ip = real_ip

    # 获取Session ID (从request.session中获取，这是SessionMiddleware存储的位置)
    session_id = request.session.get("session_id", "未设置")

    # 如果session中没有session_id，尝试从用户数据库记录中获取
    if session_id == "未设置" and user.session_id:
        session_id = user.session_id

    return {
        "user_id": user.user_uuid,
        "created_at": user.created_at,
        "last_active": user.last_active,
        "client_ip": client_ip,
        "session_id": session_id[:16] if len(session_id) > 16 else session_id  # 只显示前16位
    }

@app.get("/api/user/tasks")
async def get_user_tasks(
    user: User = Depends(get_current_user),
    session: Session = Depends(get_session)
):
    """获取用户任务列表"""
    tasks = session.query(Task).filter(Task.user_id == user.id).order_by(Task.created_at.desc()).all()

    task_list = []
    for task in tasks:
        task_info = {
            "task_id": task.task_id,
            "task_type": task.task_type,
            "status": task.status,
            "created_at": task.created_at,
            "completed_at": task.completed_at,
            "error_message": task.error_message,
        }

        # 提取原始文件名
        try:
            input_files = json.loads(task.input_files)
            original_filenames = []

            # 检查新格式（包含文件信息）还是旧格式（只有路径）
            if input_files and isinstance(input_files[0], dict):
                # 新格式：[{"temp_path": "...", "original_name": "..."}]
                for file_info in input_files:
                    original_filenames.append(file_info.get("original_name", "未知文件"))
            else:
                # 旧格式：["path1", "path2"]，兼容处理
                for file_path in input_files:
                    # 从文件路径中提取原始文件名
                    filename = os.path.basename(file_path)
                    if "_ORIG_" in filename:
                        # 提取 ORIG_ 后面的部分
                        original_part = filename.split("_ORIG_", 1)[1]
                        # 获取真实的文件扩展名（从临时文件名末尾获取）
                        file_ext = os.path.splitext(filename)[1]  # 如 .xlsx
                        # 去掉扩展名后还原原始文件名（将 _DOT_ 和 _SPACE_ 替换回来）
                        name_without_ext = os.path.splitext(original_part)[0]
                        restored_name = name_without_ext.replace("_DOT_", ".").replace("_SPACE_", " ")
                        # 重新组合完整的原始文件名
                        original_name = restored_name + file_ext
                        original_filenames.append(original_name)
                    else:
                        original_filenames.append(filename)

            # 如果是单个文件，直接使用第一个文件名；如果是多个文件，用逗号连接
            if len(original_filenames) == 1:
                task_info["original_filename"] = original_filenames[0]
            elif len(original_filenames) > 1:
                task_info["original_filename"] = ", ".join(original_filenames)
            else:
                task_info["original_filename"] = None
        except (json.JSONDecodeError, IndexError, KeyError):
            task_info["original_filename"] = None

        # 检查输出文件是否存在
        if task.output_file and os.path.exists(task.output_file):
            task_info["download_available"] = True
            task_info["file_size"] = os.path.getsize(task.output_file)
        else:
            task_info["download_available"] = False

        task_list.append(task_info)

    return {"tasks": task_list}

@app.post("/api/upload")
async def upload_files(
    files: List[UploadFile] = File(...),
    user: User = Depends(get_current_user)
):
    """上传文件"""
    uploaded_files = []

    for file in files:
        # 验证文件格式
        if not file.filename.lower().endswith(('.xlsx', '.xls', '.csv')):
            raise HTTPException(status_code=400, detail=f"不支持的文件格式: {file.filename}")

        # 验证文件大小
        # 读取文件内容来检查大小
        file_content = await file.read()
        file_size = len(file_content)

        if file_size > MAX_FILE_SIZE:
            raise HTTPException(
                status_code=400,
                detail=f"文件过大: {file.filename} ({file_size / 1024 / 1024:.2f}MB)，最大支持 {MAX_FILE_SIZE_MB}MB"
            )

        # 重置文件指针
        await file.seek(0)

        # 生成简洁的唯一文件名，保留正确的扩展名
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        # 获取文件扩展名
        file_ext = os.path.splitext(file.filename)[1]  # 包含点号，如 .xlsx
        # 创建简洁的临时文件名：UUID_时间戳 + 真实扩展名
        filename = f"{user.user_uuid}_{timestamp}{file_ext}"
        file_path = os.path.join("temp_files", filename)

        # 保存文件（使用已读取的内容）
        with open(file_path, "wb") as buffer:
            buffer.write(file_content)

        uploaded_files.append({
            "original_name": file.filename,
            "temp_path": file_path,
            "size": file_size
        })

        logger.info(f"用户 {user.user_uuid} 上传文件: {file.filename} ({file_size / 1024 / 1024:.2f}MB) -> {filename}")

    return {"files": uploaded_files}

@app.post("/api/merge")
async def merge_excel(
    title_rows: int = Form(...),
    file_infos: str = Form(...),  # JSON 字符串，包含文件信息列表
    user: User = Depends(get_current_user),
    session: Session = Depends(get_session)
):
    """合并 Excel 文件"""
    try:
        # 解析文件信息
        file_info_list = json.loads(file_infos)
        if not file_info_list:
            raise HTTPException(status_code=400, detail="未选择文件")

        # 生成任务ID
        task_id = generate_task_id()

        # 创建任务记录
        task = Task(
            task_id=task_id,
            user_id=user.id,
            task_type=TaskType.MERGE,
            title_rows=title_rows,
            input_files=json.dumps(file_info_list),  # 存储完整文件信息
            status=TaskStatus.PROCESSING,
            started_at=datetime.now()
        )
        session.add(task)
        session.commit()

        logger.info(f"开始合并任务: {task_id}, 用户: {user.user_uuid}")

        try:
            # 执行合并，传递完整文件信息
            output_file = ExcelService.merge_excel_files(
                file_info_list, title_rows, task_id, "result_files"
            )

            # 更新任务状态
            task.status = TaskStatus.COMPLETED
            task.output_file = output_file
            task.completed_at = datetime.now()
            session.add(task)
            session.commit()

            logger.info(f"合并任务完成: {task_id}")

            return {
                "task_id": task_id,
                "status": "completed",
                "download_url": f"/api/download/{task_id}"
            }

        except Exception as e:
            # 更新任务状态为失败
            task.status = TaskStatus.FAILED
            task.error_message = str(e)
            task.completed_at = datetime.now()
            session.add(task)
            session.commit()

            logger.error(f"合并任务失败: {task_id}, 错误: {str(e)}")
            raise HTTPException(status_code=500, detail=f"合并失败: {str(e)}")

    except json.JSONDecodeError:
        raise HTTPException(status_code=400, detail="文件信息格式错误")

@app.post("/api/split/preview-headers")
async def preview_headers(
    title_rows: int = Form(...),
    file_path: str = Form(None),  # 兼容旧版本
    file_info: str = Form(None),  # 新版本，JSON 字符串，包含文件信息
    user: User = Depends(get_current_user)
):
    """预览 Excel 文件的标题行列名"""
    try:
        # 兼容处理新旧格式
        if file_info:
            # 新格式：使用文件信息
            file_info_data = json.loads(file_info)
            actual_file_path = file_info_data.get('temp_path')
        elif file_path:
            # 旧格式：直接使用文件路径
            actual_file_path = file_path
        else:
            raise HTTPException(status_code=400, detail="未选择文件")

        if not actual_file_path or not os.path.exists(actual_file_path):
            raise HTTPException(status_code=400, detail="文件不存在")

        # 提取标题行
        headers = ExcelService.extract_headers(actual_file_path, title_rows)

        logger.info(f"预览标题行成功，用户: {user.user_uuid}, 文件: {actual_file_path}")

        return {
            "headers": headers,
            "count": len(headers)
        }

    except json.JSONDecodeError:
        raise HTTPException(status_code=400, detail="文件信息格式错误")
    except ValueError as e:
        logger.error(f"预览标题行失败: {str(e)}")
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        logger.error(f"预览标题行异常: {str(e)}")
        raise HTTPException(status_code=500, detail=f"处理失败: {str(e)}")

@app.post("/api/split")
async def split_excel(
    title_rows: int = Form(...),
    group_column: str = Form(...),
    file_path: str = Form(None),  # 兼容旧版本
    file_info: str = Form(None),  # 新版本，JSON 字符串，包含文件信息
    user: User = Depends(get_current_user),
    session: Session = Depends(get_session)
):
    """拆分 Excel 文件"""
    try:
        # 兼容处理新旧格式
        if file_info:
            # 新格式：使用文件信息
            file_info_data = json.loads(file_info)
            if not file_info_data or not file_info_data.get("temp_path"):
                raise HTTPException(status_code=400, detail="未选择文件")
            actual_file_path = file_info_data['temp_path']
            file_data_for_storage = [file_info_data]
        elif file_path:
            # 旧格式：直接使用文件路径
            if not file_path:
                raise HTTPException(status_code=400, detail="未选择文件")
            actual_file_path = file_path
            file_data_for_storage = [file_path]  # 存储为旧格式，历史记录会正确处理
        else:
            raise HTTPException(status_code=400, detail="未选择文件")

        # 生成任务ID
        task_id = generate_task_id()

        # 创建任务记录
        task = Task(
            task_id=task_id,
            user_id=user.id,
            task_type=TaskType.SPLIT,
            title_rows=title_rows,
            group_column=group_column,
            input_files=json.dumps(file_data_for_storage),  # 存储文件信息
            status=TaskStatus.PROCESSING,
            started_at=datetime.now()
        )
        session.add(task)
        session.commit()

        logger.info(f"开始拆分任务: {task_id}, 用户: {user.user_uuid}")

        try:
            # 执行拆分
            output_file = ExcelService.split_excel_file(
                actual_file_path, title_rows, group_column, task_id, "result_files"
            )

            # 更新任务状态
            task.status = TaskStatus.COMPLETED
            task.output_file = output_file
            task.completed_at = datetime.now()
            session.add(task)
            session.commit()

            logger.info(f"拆分任务完成: {task_id}")

            return {
                "task_id": task_id,
                "status": "completed",
                "download_url": f"/api/download/{task_id}"
            }

        except Exception as e:
            # 更新任务状态为失败
            task.status = TaskStatus.FAILED
            task.error_message = str(e)
            task.completed_at = datetime.now()
            session.add(task)
            session.commit()

            logger.error(f"拆分任务失败: {task_id}, 错误: {str(e)}")
            raise HTTPException(status_code=500, detail=f"拆分失败: {str(e)}")

    except json.JSONDecodeError:
        raise HTTPException(status_code=400, detail="文件信息格式错误")
    except Exception as e:
        if "HTTPException" not in str(type(e)):
            logger.error(f"拆分任务异常: {str(e)}")
            raise HTTPException(status_code=500, detail=f"处理失败: {str(e)}")
        raise e

@app.api_route("/api/download/{task_id}", methods=["GET", "HEAD"])
async def download_file(
    task_id: str,
    request: Request,
    user: User = Depends(get_current_user),
    session: Session = Depends(get_session)
):
    """下载处理结果"""
    # 查找任务
    task = session.query(Task).filter(
        Task.task_id == task_id,
        Task.user_id == user.id
    ).first()

    if not task:
        raise HTTPException(status_code=404, detail="任务不存在")

    if task.status != TaskStatus.COMPLETED:
        raise HTTPException(status_code=400, detail="任务未完成")

    if not task.output_file or not os.path.exists(task.output_file):
        raise HTTPException(status_code=404, detail="文件不存在")

    filename = os.path.basename(task.output_file)

    # 根据文件类型设置正确的 MIME 类型
    if filename.endswith('.zip'):
        media_type = 'application/zip'
    elif filename.endswith(('.xlsx', '.xls')):
        media_type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    else:
        media_type = 'application/octet-stream'

    # 添加额外的响应头来确保正确的文件类型识别
    headers = {
        'Content-Disposition': f'attachment; filename="{filename}"',
        'Cache-Control': 'no-cache, no-store, must-revalidate',
        'Pragma': 'no-cache',
        'Expires': '0'
    }

    # 对于 HEAD 请求，返回带有正确头信息的响应，但不包含文件内容
    if request.method == "HEAD":
        file_size = os.path.getsize(task.output_file)
        headers['Content-Length'] = str(file_size)
        from fastapi.responses import Response
        return Response(
            content="",
            media_type=media_type,
            headers=headers
        )

    # 对于 GET 请求，返回文件内容
    return FileResponse(
        path=task.output_file,
        filename=filename,
        media_type=media_type,
        headers=headers
    )

@app.delete("/api/tasks/{task_id}")
async def delete_task(
    task_id: str,
    user: User = Depends(get_current_user),
    session: Session = Depends(get_session)
):
    """删除任务"""
    task = session.query(Task).filter(
        Task.task_id == task_id,
        Task.user_id == user.id
    ).first()

    if not task:
        raise HTTPException(status_code=404, detail="任务不存在")

    # 删除输出文件
    if task.output_file and os.path.exists(task.output_file):
        try:
            # 删除文件
            os.remove(task.output_file)
            # 删除任务目录（如果为空）
            task_dir = os.path.dirname(task.output_file)
            if os.path.exists(task_dir) and not os.listdir(task_dir):
                os.rmdir(task_dir)
        except Exception as e:
            logger.warning(f"删除文件失败: {task.output_file}, 错误: {str(e)}")

    # 删除数据库记录
    session.delete(task)
    session.commit()

    logger.info(f"删除任务: {task_id}, 用户: {user.user_uuid}")

    return {"message": "任务删除成功"}

@app.delete("/api/user/tasks/all")
async def delete_all_tasks(
    user: User = Depends(get_current_user),
    session: Session = Depends(get_session)
):
    """清空用户所有历史任务"""
    tasks = session.query(Task).filter(Task.user_id == user.id).all()

    if not tasks:
        return {"message": "没有需要删除的任务", "deleted_count": 0}

    deleted_count = 0
    for task in tasks:
        # 删除输出文件
        if task.output_file and os.path.exists(task.output_file):
            try:
                os.remove(task.output_file)
                task_dir = os.path.dirname(task.output_file)
                if os.path.exists(task_dir) and not os.listdir(task_dir):
                    os.rmdir(task_dir)
            except Exception as e:
                logger.warning(f"删除文件失败: {task.output_file}, 错误: {str(e)}")

        # 删除数据库记录
        session.delete(task)
        deleted_count += 1

    session.commit()

    logger.info(f"清空所有任务: 用户 {user.user_uuid}, 删除 {deleted_count} 个任务")

    return {"message": f"已删除 {deleted_count} 个任务", "deleted_count": deleted_count}

@app.delete("/api/user/tasks/failed")
async def delete_failed_tasks(
    user: User = Depends(get_current_user),
    session: Session = Depends(get_session)
):
    """清空用户失败的任务"""
    tasks = session.query(Task).filter(
        Task.user_id == user.id,
        Task.status == TaskStatus.FAILED
    ).all()

    if not tasks:
        return {"message": "没有失败的任务", "deleted_count": 0}

    deleted_count = 0
    for task in tasks:
        # 删除输出文件（虽然失败任务一般没有输出文件）
        if task.output_file and os.path.exists(task.output_file):
            try:
                os.remove(task.output_file)
                task_dir = os.path.dirname(task.output_file)
                if os.path.exists(task_dir) and not os.listdir(task_dir):
                    os.rmdir(task_dir)
            except Exception as e:
                logger.warning(f"删除文件失败: {task.output_file}, 错误: {str(e)}")

        # 删除数据库记录
        session.delete(task)
        deleted_count += 1

    session.commit()

    logger.info(f"清空失败任务: 用户 {user.user_uuid}, 删除 {deleted_count} 个任务")

    return {"message": f"已删除 {deleted_count} 个失败任务", "deleted_count": deleted_count}

@app.post("/api/admin/cleanup")
async def manual_cleanup(
    temp_days: int = 7,
    result_days: int = 30
):
    """
    手动触发文件清理（管理员功能）

    Args:
        temp_days: 临时文件保留天数
        result_days: 结果文件保留天数
    """
    try:
        stats = CleanupService.cleanup_all(temp_days=temp_days, result_days=result_days)
        return {
            "message": "清理完成",
            "stats": stats
        }
    except Exception as e:
        logger.error(f"手动清理失败: {str(e)}")
        raise HTTPException(status_code=500, detail=f"清理失败: {str(e)}")

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)