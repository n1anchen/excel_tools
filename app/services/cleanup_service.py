import os
import time
from datetime import datetime, timedelta
from loguru import logger
from pathlib import Path


class CleanupService:
    """文件清理服务"""
    
    @staticmethod
    def clean_old_temp_files(temp_dir: str = "temp_files", days: int = 7) -> dict:
        """
        清理指定天数前的临时文件
        
        Args:
            temp_dir: 临时文件目录
            days: 保留天数，默认7天
            
        Returns:
            清理统计信息
        """
        if not os.path.exists(temp_dir):
            logger.warning(f"临时文件目录不存在: {temp_dir}")
            return {"deleted_count": 0, "freed_space": 0}
        
        cutoff_time = time.time() - (days * 24 * 60 * 60)
        deleted_count = 0
        freed_space = 0
        
        try:
            for filename in os.listdir(temp_dir):
                file_path = os.path.join(temp_dir, filename)
                
                # 只处理文件，跳过目录
                if not os.path.isfile(file_path):
                    continue
                
                # 获取文件修改时间
                file_mtime = os.path.getmtime(file_path)
                
                # 如果文件超过保留期限，删除
                if file_mtime < cutoff_time:
                    file_size = os.path.getsize(file_path)
                    try:
                        os.remove(file_path)
                        deleted_count += 1
                        freed_space += file_size
                        logger.info(f"删除过期临时文件: {filename} ({file_size} bytes)")
                    except Exception as e:
                        logger.error(f"删除文件失败: {filename}, 错误: {str(e)}")
            
            if deleted_count > 0:
                logger.info(f"临时文件清理完成: 删除 {deleted_count} 个文件，释放 {freed_space / 1024 / 1024:.2f} MB 空间")
            
            return {
                "deleted_count": deleted_count,
                "freed_space": freed_space,
                "freed_space_mb": round(freed_space / 1024 / 1024, 2)
            }
            
        except Exception as e:
            logger.error(f"清理临时文件时发生错误: {str(e)}")
            return {"deleted_count": 0, "freed_space": 0, "error": str(e)}
    
    @staticmethod
    def clean_old_result_files(result_dir: str = "result_files", days: int = 30) -> dict:
        """
        清理指定天数前的结果文件
        
        Args:
            result_dir: 结果文件目录
            days: 保留天数，默认30天
            
        Returns:
            清理统计信息
        """
        if not os.path.exists(result_dir):
            logger.warning(f"结果文件目录不存在: {result_dir}")
            return {"deleted_count": 0, "freed_space": 0}
        
        cutoff_time = time.time() - (days * 24 * 60 * 60)
        deleted_count = 0
        freed_space = 0
        deleted_dirs = 0
        
        try:
            # 遍历 merge 和 split 子目录
            for task_type in ["merge", "split"]:
                task_type_dir = os.path.join(result_dir, task_type)
                if not os.path.exists(task_type_dir):
                    continue
                
                # 遍历任务目录
                for task_id in os.listdir(task_type_dir):
                    task_dir = os.path.join(task_type_dir, task_id)
                    
                    # 只处理目录
                    if not os.path.isdir(task_dir):
                        continue
                    
                    # 获取目录修改时间
                    dir_mtime = os.path.getmtime(task_dir)
                    
                    # 如果目录超过保留期限，删除整个目录
                    if dir_mtime < cutoff_time:
                        try:
                            # 计算目录大小
                            dir_size = sum(
                                os.path.getsize(os.path.join(dirpath, filename))
                                for dirpath, dirnames, filenames in os.walk(task_dir)
                                for filename in filenames
                            )
                            
                            # 删除目录及其所有内容
                            import shutil
                            shutil.rmtree(task_dir)
                            
                            deleted_dirs += 1
                            # 统计目录中的文件数量（估算）
                            file_count = sum(
                                len(filenames)
                                for dirpath, dirnames, filenames in os.walk(task_dir)
                            ) if os.path.exists(task_dir) else 0
                            deleted_count += file_count
                            freed_space += dir_size
                            
                            logger.info(f"删除过期结果目录: {task_type}/{task_id} ({dir_size / 1024 / 1024:.2f} MB)")
                        except Exception as e:
                            logger.error(f"删除目录失败: {task_dir}, 错误: {str(e)}")
            
            if deleted_dirs > 0:
                logger.info(f"结果文件清理完成: 删除 {deleted_dirs} 个任务目录，释放 {freed_space / 1024 / 1024:.2f} MB 空间")
            
            return {
                "deleted_dirs": deleted_dirs,
                "deleted_count": deleted_count,
                "freed_space": freed_space,
                "freed_space_mb": round(freed_space / 1024 / 1024, 2)
            }
            
        except Exception as e:
            logger.error(f"清理结果文件时发生错误: {str(e)}")
            return {"deleted_count": 0, "freed_space": 0, "error": str(e)}
    
    @staticmethod
    def cleanup_all(temp_days: int = 7, result_days: int = 30) -> dict:
        """
        执行完整清理
        
        Args:
            temp_days: 临时文件保留天数
            result_days: 结果文件保留天数
            
        Returns:
            完整的清理统计信息
        """
        logger.info("开始执行文件清理任务...")
        
        temp_stats = CleanupService.clean_old_temp_files(days=temp_days)
        result_stats = CleanupService.clean_old_result_files(days=result_days)
        
        total_freed = temp_stats.get("freed_space", 0) + result_stats.get("freed_space", 0)
        
        logger.info(f"清理任务完成，总共释放 {total_freed / 1024 / 1024:.2f} MB 空间")
        
        return {
            "temp_files": temp_stats,
            "result_files": result_stats,
            "total_freed_space_mb": round(total_freed / 1024 / 1024, 2)
        }
