#123.py
import sys
import os
import time
import math
import tempfile
import subprocess
from pathlib import Path
from datetime import datetime
from typing import List, Dict, Tuple, Optional
import json
import random
import threading
import requests

from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QFileDialog, QComboBox, QSpinBox, QGroupBox,
    QProgressBar, QTextEdit, QMessageBox, QSplitter, QListWidget,
    QListWidgetItem, QAbstractItemView, QFrame, QDialog, QTabWidget,
    QTextBrowser, QCheckBox, QSlider, QMenu, QAction, QSystemTrayIcon
)
from PyQt5.QtCore import Qt, QThread, pyqtSignal, QPropertyAnimation, QEasingCurve, QTimer, QSize
from PyQt5.QtGui import QFont, QPalette, QColor, QLinearGradient, QDragEnterEvent, QDropEvent, QIcon, QPixmap, QPainter, QBrush, QPen
try:
    import fitz  # PyMuPDF

    HAS_FITZ = True
except ImportError:
    HAS_FITZ = False

try:
    from PIL import Image

    HAS_PIL = True
except ImportError:
    HAS_PIL = False

# 版本信息
VERSION = "2.1.0"
UPDATE_URL = "https://github.com/zhangzz0613/File2Image/releases/latest"  # 替换为实际URL


class ConversionWorker(QThread):
    """转换工作线程"""
    progress = pyqtSignal(int, int, str)
    page_done = pyqtSignal(int, int, str)
    finished = pyqtSignal(int, int, float)
    error = pyqtSignal(str)
    size_estimate = pyqtSignal(str, int)

    def __init__(self, input_files, output_dir, format_type, dpi, quality, estimate_only=False):
        super().__init__()
        self.input_files = input_files
        self.output_dir = output_dir
        self.format_type = format_type.lower()
        self.dpi = dpi
        self.quality = quality
        self.is_running = True
        self.estimate_only = estimate_only
        self.current_page = 0  # 当前页码
        self.current_file = ""  # 当前文件名
        self.total_pages_current_file = 0  # 当前文件总页数

    def stop(self):
        self.is_running = False

    def run(self):
        start_time = time.time()
        total_files = len(self.input_files)
        success_count = 0

        for file_idx, input_file in enumerate(self.input_files, 1):
            if not self.is_running:
                break

            try:
                self.progress.emit(file_idx, total_files, f"正在处理: {Path(input_file).name}")
                ext = Path(input_file).suffix.lower()

                if ext == '.pdf':
                    success = self.convert_pdf(input_file, file_idx, total_files)
                elif ext in ['.docx', '.doc']:
                    success = self.convert_office_file(input_file, file_idx, 'word')
                elif ext in ['.pptx', '.ppt']:
                    success = self.convert_office_file(input_file, file_idx, 'powerpoint')
                else:
                    self.error.emit(f"不支持的文件格式: {ext}")
                    success = False

                if success:
                    success_count += 1

            except Exception as e:
                self.error.emit(f"转换 {input_file} 时出错: {str(e)}")

        elapsed_time = time.time() - start_time
        self.finished.emit(success_count, total_files, elapsed_time)

    def convert_pdf(self, pdf_path, file_idx, total_files):
        """转换PDF文件为图片"""
        try:
            if not HAS_FITZ:
                self.error.emit("需要安装 PyMuPDF 库: pip install PyMuPDF")
                return False

            doc = fitz.open(pdf_path)
            total_pages = len(doc)
            self.current_file = Path(pdf_path).name

            zoom = self.dpi / 72
            mat = fitz.Matrix(zoom, zoom)

            for page_num in range(total_pages):
                if not self.is_running:
                    doc.close()
                    return False

                self.current_page = page_num + 1

                # 计算总体进度：已完成文件数 + 当前文件进度
                overall_progress = (file_idx - 1) + (page_num + 1) / total_pages
                overall_percent = int((overall_progress / total_files) * 100)

                # 发送进度信号，包含总体百分比
                self.progress.emit(overall_percent, 100,
                                   f"正在处理: {self.current_file} - 第{self.current_page}/{total_pages}页")

                page = doc.load_page(page_num)
                pix = page.get_pixmap(matrix=mat, alpha=False)

                base_name = Path(pdf_path).stem
                output_name = f"{base_name}_第{page_num + 1}页.{self.format_type}"
                output_path = os.path.join(self.output_dir, output_name)

                # 保存并计算文件大小
                if self.format_type == 'jpg':
                    pix.save(output_path, jpg_quality=self.quality)
                elif self.format_type == 'png':
                    pix.save(output_path)
                else:
                    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    img.save(output_path, self.format_type.upper())

                # 计算文件大小
                if os.path.exists(output_path):
                    file_size = os.path.getsize(output_path) // 1024
                    self.size_estimate.emit(output_name, file_size)

                self.page_done.emit(page_num + 1, total_pages, output_path)

            doc.close()
            return True

        except Exception as e:
            self.error.emit(f"PDF转换失败: {str(e)}")
            return False

    def convert_office_file(self, office_path, file_idx, office_type):
        """转换Office文件为图片（使用LibreOffice或Word）"""
        try:
            # 方法1: 尝试使用LibreOffice (免费，跨平台)
            libreoffice_path = self.find_libreoffice()
            if libreoffice_path:
                return self.convert_with_libreoffice(office_path, file_idx, libreoffice_path)

            # 方法2: 尝试使用Microsoft Word (Windows)
            if sys.platform == 'win32':
                try:
                    import win32com.client
                    import pythoncom
                    return self.convert_with_word_com(office_path, file_idx, office_type)
                except ImportError:
                    self.error.emit("需要安装 pywin32 和 Microsoft Office")
                    return False

            self.error.emit("未找到Office转换工具，请安装LibreOffice或Microsoft Office")
            return False

        except Exception as e:
            self.error.emit(f"Office转换失败: {str(e)}")
            return False

    def find_libreoffice(self):
        """查找LibreOffice安装路径"""
        possible_paths = [
            "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
            "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe",
            "/usr/bin/libreoffice",
            "/usr/local/bin/libreoffice",
            "C:\\Program Files\\LibreOffice\\program\\swriter.exe",
            "C:\\Program Files (x86)\\LibreOffice\\program\\swriter.exe"
        ]

        for path in possible_paths:
            if os.path.exists(path):
                return path
        return None

    def convert_with_libreoffice(self, office_path, file_idx, libreoffice_path):
        """使用LibreOffice转换"""
        try:
            # 创建临时目录
            temp_dir = os.path.join(self.output_dir, f".temp_{file_idx}_{int(time.time())}")
            os.makedirs(temp_dir, exist_ok=True)

            # 使用LibreOffice转换为PDF
            cmd = [
                libreoffice_path,
                '--headless',
                '--convert-to', 'pdf',
                '--outdir', temp_dir,
                str(Path(office_path).absolute())
            ]

            # 执行转换
            result = subprocess.run(cmd, capture_output=True, text=True, timeout=60)

            # 查找生成的PDF文件
            pdf_files = list(Path(temp_dir).glob("*.pdf"))
            if not pdf_files:
                self.error.emit("LibreOffice转换失败：未生成PDF文件")
                return False

            pdf_path = str(pdf_files[0])

            # 转换PDF为图片
            success = self.convert_pdf(pdf_path)

            # 清理临时文件
            try:
                import shutil
                shutil.rmtree(temp_dir, ignore_errors=True)
            except:
                pass

            return success

        except subprocess.TimeoutExpired:
            self.error.emit("LibreOffice转换超时")
            return False
        except Exception as e:
            self.error.emit(f"LibreOffice转换失败: {str(e)}")
            return False

    import os
    import time
    import subprocess
    from pathlib import Path

    def kill_office_processes(self, office_type):
        """强制结束残留的Office进程"""
        try:
            if office_type == 'word':
                proc_name = "WINWORD.EXE"
            else:
                proc_name = "POWERPNT.EXE"

            # 使用 taskkill 强制结束进程
            subprocess.call(f'taskkill /F /IM {proc_name} /T', shell=True, stdout=subprocess.DEVNULL,
                            stderr=subprocess.DEVNULL)
            time.sleep(1)  # 等待进程彻底退出
        except Exception:
            pass

    def convert_with_word_com(self, office_path, file_idx, office_type):
        """使用Microsoft Word/PowerPoint COM组件转换 - 修复版"""
        # 1. 预检查：清理可能存在的僵尸进程
        self.kill_office_processes(office_type)

        try:
            import win32com.client
            import pythoncom
            import os
            import time
            from pathlib import Path

            pythoncom.CoInitialize()

            # 创建临时PDF文件 (确保输出目录存在)
            if not os.path.exists(self.output_dir):
                os.makedirs(self.output_dir)

            temp_pdf = os.path.join(self.output_dir, f"temp_{file_idx}_{int(time.time())}.pdf")
            app = None

            try:
                # 根据文件类型选择应用程序
                if office_type == 'word':
                    app = win32com.client.Dispatch("Word.Application")
                    # 关键修复：设置为 wdAlertsNone (0)，防止任何弹窗阻塞
                    app.DisplayAlerts = 0
                    app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable (禁用宏)
                else:
                    app = win32com.client.Dispatch("PowerPoint.Application")
                    app.DisplayAlerts = 0

                app.Visible = False

                # 2. 路径处理：确保是绝对路径，且去除可能的 UNC 路径问题
                abs_path = os.path.abspath(str(office_path))

                # 3. 打开文档
                if office_type == 'word':
                    # ReadOnly=True, AddToRecentFiles=False, OpenAndRepair=True
                    doc = app.Documents.Open(abs_path, False, True, False, "", "", True)

                    # 4. 转换 PDF (17 = wdFormatPDF)
                    doc.ExportAsFixedFormat(temp_pdf, 17)
                    doc.Close(False)  # False = 不保存更改

                else:
                    # PowerPoint
                    pres = app.Presentations.Open(abs_path, ReadOnly=True)
                    # 32 = ppSaveAsPDF
                    pres.SaveAs(temp_pdf, 32)
                    pres.Close()

                # 5. 退出应用
                app.Quit()
                app = None  # 释放引用

                # 等待文件系统同步
                time.sleep(1)

                # 检查生成结果
                if os.path.exists(temp_pdf) and os.path.getsize(temp_pdf) > 0:
                    result = self.convert_pdf(temp_pdf)
                    try:
                        if os.path.exists(temp_pdf):
                            os.remove(temp_pdf)
                    except:
                        pass
                    return result
                else:
                    self.error.emit("PDF文件生成失败或文件为空")
                    return False

            except Exception as e:
                self.error.emit(f"COM转换失败: {str(e)}")
                return False

            finally:
                # 确保应用关闭
                if app is not None:
                    try:
                        app.Quit()
                    except:
                        pass
                pythoncom.CoUninitialize()

        except ImportError:
            self.error.emit("缺少pywin32库，请安装: pip install pywin32")
            return False
        except Exception as e:
            self.error.emit(f"COM转换异常: {str(e)}")
            return False


class MeteorBackground(QWidget):
    """流星效果背景"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.meteors = []
        self.timer = QTimer()
        self.timer.timeout.connect(self.update_meteors)
        self.timer.start(50)  # 改为50ms，减少CPU占用
        self.setAttribute(Qt.WA_TranslucentBackground)

        # 延迟初始化流星，等窗口大小确定后
        QTimer.singleShot(100, self.init_meteors)

    def init_meteors(self):
        """初始化流星"""
        width = self.width() if self.width() > 0 else 1000
        height = self.height() if self.height() > 0 else 800

        for _ in range(25):
            self.meteors.append({
                'x': random.randint(-200, width),
                'y': random.randint(0, height),
                'length': random.randint(40,200),
                'speed': random.uniform(2, 6),
                'angle': random.uniform(20, 40),
                'alpha': random.randint(100, 300),
                'active': random.choice([True, False])
            })

    def update_meteors(self):
        """更新流星位置"""
        for m in self.meteors:
            if m['active']:
                # 根据角度移动
                rad = math.radians(m['angle'])
                m['x'] += m['speed'] * math.cos(rad)
                m['y'] += m['speed'] * math.sin(rad)

                # 超出边界则重置
                if m['x'] > self.width() + 200 or m['y'] > self.height() + 200:
                    m['x'] = random.randint(-200, -50)
                    m['y'] = random.randint(0, self.height() // 2)
                    m['active'] = random.choice([True, False])
            else:
                # 随机激活流星
                if random.random() < 0.02:  # 2%概率激活
                    m['active'] = True
                    m['x'] = random.randint(-200, -50)
                    m['y'] = random.randint(0, self.height() // 2)

        self.update()

    def paintEvent(self, event):
        """绘制流星"""
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)

        for m in self.meteors:
            if not m['active']:
                continue

            # 计算流星尾部
            rad = math.radians(m['angle'])
            end_x = m['x'] - m['length'] * math.cos(rad)
            end_y = m['y'] - m['length'] * math.sin(rad)

            # 创建渐变（头部亮，尾部暗）
            gradient = QLinearGradient(m['x'], m['y'], end_x, end_y)
            gradient.setColorAt(0, QColor(255, 255, 0, m['alpha']))  # 亮黄色
            gradient.setColorAt(0.3, QColor(255, 200, 0, m['alpha'] // 2))  # 金黄色
            gradient.setColorAt(1, QColor(255, 100, 0, 0))  # 橙红色

            painter.setPen(QPen(Qt.NoPen))
            painter.setBrush(QBrush(gradient))

            # 绘制流星（线条或椭圆）
            painter.drawLine(int(m['x']), int(m['y']), int(end_x), int(end_y))

            # 修改：头部光晕也改成亮黄色
            painter.setBrush(QBrush(QColor(255, 255, 0, m['alpha'])))
            painter.drawEllipse(int(m['x']) - 3, int(m['y']) - 3, 6, 6)

        painter.end()

    def resizeEvent(self, event):
        """窗口大小改变时调整背景"""
        # 不需要检查 meteor_bg，因为这是自己
        super().resizeEvent(event)

class FileListWidget(QListWidget):
    """自定义文件列表组件 - 修复拖拽"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setDragEnabled(True)
        self.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.setStyleSheet("""
            QListWidget {
                border: 2px dashed #cccccc;
                border-radius: 12px;
                padding: 8px;
                background-color: #fefefe;  /* 接近白色的淡灰 */
                min-height: 300px;
                color: #333333;
            }
            QListWidget::item {
                padding: 14px;
                margin: 3px;
                border-radius: 8px;
                color: #333333;
                background-color: white;  /* 项目背景白色 */
            }
            QListWidget::item:selected {
                background-color: #4CAF50;
                color: white;
            }
            QListWidget::item:hover {
                background-color: #f5f5f5;
            }
        """)

    def dragEnterEvent(self, event: QDragEnterEvent):
        """拖拽进入事件 - 修复"""
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        """拖拽移动事件 - 修复"""
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragMoveEvent(event)

    def dropEvent(self, event: QDropEvent):
        """拖拽释放事件 - 修复"""
        files = []
        for url in event.mimeData().urls():
            file_path = url.toLocalFile()
            if os.path.isfile(file_path):
                ext = Path(file_path).suffix.lower()
                if ext in ['.pdf', '.docx', '.doc', '.pptx', '.ppt']:
                    files.append(file_path)

        if files:
            # 查找父窗口的add_files方法
            parent = self.parent()
            while parent:
                if hasattr(parent, 'add_files'):
                    parent.add_files(files)
                    break
                parent = parent.parent()
            event.acceptProposedAction()
        else:
            event.ignore()


class ModernButton(QPushButton):
    """现代风格按钮 - 增加颜色变化"""

    def __init__(self, text, color='green', parent=None):
        super().__init__(text, parent)
        self.color = color
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumHeight(60)
        self.setMinimumWidth(155)
        self.update_style()

        # 添加动画
        self.animation = QPropertyAnimation(self, b"geometry")
        self.animation.setDuration(200)

    def update_style(self):
        colors = {
            'green': '#4CAF50',
            'blue': '#2196F3',
            'red': '#f44336',
            'orange': '#ff9800',
            'purple': '#9c27b0'
        }
        bg_color = colors.get(self.color, '#4CAF50')
        hover_color = self.lighten_color(bg_color)
        press_color = self.darken_color(bg_color)

        self.setStyleSheet(f"""
            QPushButton {{
                background-color: {bg_color};
                color: white;
                border: none;
                border-radius: 10px;
                padding: 14px 28px;
                font-size: 24px;
                font-weight: 1200;  /* 更粗的字体 */
                font-family: "Microsoft YaHei", "Segoe UI", "PingFang SC", "Microsoft YaHei", "WenQuanYi Micro Hei", "PingFang SC", "Noto Sans CJK SC", "Source Han Sans SC", sans-serif;
                letter-spacing: 1.5px;  /* 稍微增加字间距 */
            }}
            QPushButton:hover {{
                background-color: {hover_color};
            }}
            QPushButton:pressed {{
                background-color: {press_color};
            }}
            QPushButton:disabled {{
                background-color: #cccccc;
                color: #666666;
            }}
        """)

    def lighten_color(self, color):
        # 简单颜色变亮
        return color

    def darken_color(self, color):
        # 简单颜色变暗
        return color


class SizeEstimator:
    """文件大小预估器"""

    @staticmethod
    def quick_estimate(page_count, dpi, format_type, quality=90):
        """快速预估 - 基于公式计算"""
        # 基础像素数 (A4纸大小约 8.27x11.69 英寸)
        width_inch = 8.27
        height_inch = 11.69

        # 计算像素数
        width_px = width_inch * dpi
        height_px = height_inch * dpi
        pixels = width_px * height_px

        # 每像素字节数
        bytes_per_pixel = {
            'png': 4,  # RGBA
            'jpg': 3,  # RGB
            'bmp': 3,  # RGB
            'tiff': 4  # RGBA
        }

        bpp = bytes_per_pixel.get(format_type, 3)

        # 原始大小 (字节)
        raw_size = pixels * bpp

        # 压缩率估算
        compression_ratio = {
            'png': 0.3,  # PNG压缩率约30%
            'jpg': (100 - quality) / 100 * 0.5 + 0.05,  # JPG质量影响
            'bmp': 1.0,  # BMP无压缩
            'tiff': 0.4  # TIFF压缩率约40%
        }

        ratio = compression_ratio.get(format_type, 0.3)
        if format_type == 'jpg':
            ratio = max(0.02, min(0.5, ratio))

        # 预估大小 (KB)
        estimated_size_kb = (raw_size * ratio) / 4096

        # 总大小
        total_size_kb = estimated_size_kb * page_count

        return estimated_size_kb, total_size_kb

    @staticmethod
    def accurate_estimate(file_path, dpi, format_type, quality):
        """准确预估 - 实际转换第一页"""
        try:
            if not HAS_FITZ:
                return None, None

            # 创建临时文件
            with tempfile.NamedTemporaryFile(suffix=f'.{format_type}', delete=False) as tmp:
                temp_path = tmp.name

            try:
                # 转换第一页
                doc = fitz.open(file_path)
                if len(doc) == 0:
                    return None, None

                page = doc.load_page(0)
                zoom = dpi / 72
                mat = fitz.Matrix(zoom, zoom)
                pix = page.get_pixmap(matrix=mat, alpha=False)

                # 保存并获取大小
                if format_type == 'jpg':
                    pix.save(temp_path, jpg_quality=quality)
                elif format_type == 'png':
                    pix.save(temp_path)
                else:
                    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    img.save(temp_path, format_type.upper())

                doc.close()

                # 获取文件大小
                size_kb = os.path.getsize(temp_path) // 1024

                return size_kb, None

            finally:
                # 清理临时文件
                try:
                    if os.path.exists(temp_path):
                        os.remove(temp_path)
                except:
                    pass

        except Exception as e:
            print(f"准确预估失败: {e}")
            return None, None


class SettingsDialog(QDialog):
    """设置对话框 - 增强版"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("设置")
        self.setGeometry(100, 100, 1500, 1000)
        self.setStyleSheet("""
            QDialog {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
                    stop:0 #f8f9fa, stop:1 #e9ecef);
            }
            QTabWidget::pane {
                border: 1px solid #dee2e6;
                border-radius: 12px;
                background-color: white;
            }
            QTabBar::tab {
                padding: 12px 24px;
                margin: 2px;
                border-radius: 6px;
                font-weight: bold;
            }
            QTabBar::tab:selected {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #667eea, stop:1 #764ba2);
                color: white;
            }
        """)

        layout = QVBoxLayout(self)

        # 创建标签页
        tabs = QTabWidget()

        # 版本更新标签页
        update_tab = self.create_update_tab()
        tabs.addTab(update_tab, "📦 版本更新")

        # 软件介绍标签页
        about_tab = self.create_about_tab()
        tabs.addTab(about_tab, "ℹ️ 软件介绍")

        # 使用技巧标签页
        tips_tab = self.create_tips_tab()
        tabs.addTab(tips_tab, "💡 使用技巧")

        layout.addWidget(tabs)

        # 关闭按钮
        close_btn = ModernButton("关闭", 'blue')
        close_btn.clicked.connect(self.accept)
        layout.addWidget(close_btn)

    def create_update_tab(self):
        """创建版本更新标签页"""
        widget = QWidget()
        layout = QVBoxLayout(widget)

        # 当前版本信息
        version_group = QGroupBox("当前版本")
        version_group.setStyleSheet("""
            QGroupBox {
                border: 2px solid #e9ecef;
                border-radius: 16px;
                margin-top: 1ex;
                font-weight: bold;
            }
        """)
        version_layout = QVBoxLayout(version_group)
        version_label = QLabel(f"文件转图片工具 v{VERSION}")
        version_label.setFont(QFont("Microsoft YaHei", 20, QFont.Bold))
        version_label.setStyleSheet("color: #4CAF50; padding: 5px;")
        version_layout.addWidget(version_label)
        layout.addWidget(version_group)

        # 检查更新按钮
        self.check_btn = ModernButton("检查更新", 'blue')
        self.check_btn.clicked.connect(self.check_for_updates)
        layout.addWidget(self.check_btn)

        # 更新信息显示
        self.update_info = QTextBrowser()
        self.update_info.setStyleSheet("""
            QTextBrowser {
                border: 1px solid #dee2e6;
                border-radius: 12px;
                padding: 16px;
                background-color: #f8f9fa;
                font-size: 16px;
            }
        """)
        layout.addWidget(self.update_info)

        layout.addStretch()
        return widget

    def create_about_tab(self):
        """创建软件介绍标签页"""
        widget = QWidget()
        layout = QVBoxLayout(widget)

        about_text = QTextBrowser()
        about_text.setHtml(f"""
        <div style="padding: 22px; font-size: 16px;">  <!-- 添加全局字号 -->
        <h2 style="color: #667eea; text-align: center; font-size: 28px;">📄 文件转图片工具</h2>
        <p style="text-align: center; color: #666; font-size: 16px;">Version {VERSION}</p>

        <h3 style="color: #4CAF50; font-size: 20px;">✨ 核心功能</h3>
        <ul style="font-size: 15px;">
            <li>✓ PDF 转图片 (保留原始格式)</li>
            <li>✓ Word 文档转图片 (需要Office或LibreOffice)</li>
            <li>✓ PowerPoint 转图片 (需要Office或LibreOffice)</li>
            <li>✓ 支持 PNG、JPG、BMP、TIFF 格式</li>
            <li>✓ 可调节 DPI (72-1200)</li>
            <li>✓ 实时文件大小预估</li>
            <li>✓ 拖放文件支持</li>
            <li>✓ 批量转换</li>
        </ul>

        <h3 style="color: #ff9800; font-size: 20px;">🎨 技术特点</h3>
        <ul style="font-size: 15px;">
            <li>基于 PyMuPDF 的高质量PDF渲染</li>
            <li>支持 LibreOffice 和 Microsoft Office 双引擎</li>
            <li>美观的现代UI设计</li>
            <li>多线程处理，界面不卡顿</li>
        </ul>

        <h3 style="color: #9c27b0; font-size: 20px;">📋 系统要求</h3>
        <ul style="font-size: 15px;">
            <li>Windows 7/8/10/11 或 Linux/macOS</li>
            <li>Python 3.6+ (运行版)</li>
            <li>推荐安装 LibreOffice 以获得最佳Office支持</li>
        </ul>

        <hr>
        <p style="color: #999; text-align: center; font-size: 14px;">© 2024 文件转图片工具 | 开源免费</p>
        </div>
        """)

        about_text.setStyleSheet("""
            QTextBrowser {
                border: none;
                background-color: transparent;
                font-size: 15px;  /* 增加基础字号 */
            }
        """)
        layout.addWidget(about_text)

        return widget

    def create_tips_tab(self):
        """创建使用技巧标签页"""
        widget = QWidget()
        layout = QVBoxLayout(widget)

        tips_text = QTextBrowser()
        tips_text.setHtml("""
        <div style="padding: 22px; font-size: 16px;">
        <h3 style="color: #4CAF50; font-size: 22px;">💡 使用技巧</h3>

        <h4 style="font-size: 18px; margin-top: 20px;">1. 如何获得最佳转换质量？</h4>
        <p style="font-size: 15px;">• 提高 DPI 值可以获得更清晰的图片，建议 300-600 DPI</p>
        <p style="font-size: 15px;">• PNG 格式无损压缩，适合文字和图表</p>
        <p style="font-size: 15px;">• JPG 格式文件较小，适合照片，质量建议 85-95</p>

        <h4 style="font-size: 18px; margin-top: 20px;">2. Word/PPT 转换失败怎么办？</h4>
        <p style="font-size: 15px;">• 安装 LibreOffice (免费) 可以获得更好的兼容性</p>
        <p style="font-size: 15px;">• 确保已安装 Microsoft Office 并激活</p>
        <p style="font-size: 15px;">• 检查文件是否损坏或加密</p>

        <h4 style="font-size: 18px; margin-top: 20px;">3. 如何快速预估文件大小？</h4>
        <p style="font-size: 15px;">• 使用"快速预估"模式，基于公式计算</p>
        <p style="font-size: 15px;">• 快速预估速度快，适合批量文件</p>
        <p style="font-size: 15px;">• 准确预估会实际转换第一页，更精确但较慢</p>

        <h4 style="font-size: 18px; margin-top: 20px;">4. 批量转换建议</h4>
        <p style="font-size: 15px;">• 建议先测试单个文件，确认效果</p>
        <p style="font-size: 15px;">• 使用快速预估了解总体大小</p>
        <p style="font-size: 15px;">• 确保有足够的磁盘空间</p>

        <h4 style="font-size: 18px; margin-top: 20px;">5. 常见问题</h4>
        <p style="font-size: 15px;"><b>Q:</b> 转换后的图片颜色不对？</p>
        <p style="font-size: 15px;"><b>A:</b> 检查PDF/Office文件的颜色模式，RGB模式最兼容</p>

        <p style="font-size: 15px; margin-top: 10px;"><b>Q:</b> 转换速度慢？</p>
        <p style="font-size: 15px;"><b>A:</b> 降低DPI可以提高速度，使用快速模式</p>

        <p style="font-size: 15px; margin-top: 10px;"><b>Q:</b> 内存不足？</p>
        <p style="font-size: 15px;"><b>A:</b> 分批转换大文件，或降低DPI设置</p>
        </div>
        """)

        tips_text.setStyleSheet("""
            QTextBrowser {
                border: none;
                background-color: transparent;
                font-size: 15px;  /* 增加基础字号 */
            }
        """)
        layout.addWidget(tips_text)

        return widget

    def check_for_updates(self):
        """检查更新 - 真实网络请求"""
        self.check_btn.setEnabled(False)
        self.update_info.setText("🔍 正在检查更新...")

        # 在新线程中检查更新
        thread = threading.Thread(target=self._check_update_thread)
        thread.daemon = True
        thread.start()

    def _check_update_thread(self):
        """检查更新的线程函数"""
        try:
            import urllib.request
            import urllib.error

            # 尝试从GitHub获取最新版本
            latest_version = VERSION
            release_notes = ""

            try:
                headers = {
                    'User-Agent': 'File2ImageConverter/2.0',
                    'Accept': 'application/vnd.github.v3+json'
                }
                req = urllib.request.Request(UPDATE_URL, headers=headers)

                with urllib.request.urlopen(req, timeout=10) as response:
                    data = json.loads(response.read().decode())
                    latest_version = data.get('tag_name', '').lstrip('v')
                    release_notes = data.get('body', '无更新说明')

                    # 获取发布时间
                    published_at = data.get('published_at', '')
                    if published_at:
                        release_notes += f"\n\n发布时间: {published_at[:10]}"

            except urllib.error.URLError as e:
                # 网络错误
                release_notes = f"无法连接到更新服务器\n错误: {str(e)}\n请检查网络连接"
                latest_version = VERSION
            except Exception as e:
                release_notes = f"检查更新失败\n错误: {str(e)}"
                latest_version = VERSION

            current_version = VERSION

            # 版本比较
            def compare_versions(v1, v2):
                v1_parts = [int(x) for x in v1.split('.')]
                v2_parts = [int(x) for x in v2.split('.')]
                return (v1_parts > v2_parts) - (v1_parts < v2_parts)

            if compare_versions(latest_version, current_version) > 0:
                update_html = f"""
                <div style="padding: 16px;">
                <h3 style="color: #4CAF50;">🎉 发现新版本！</h3>
                <p><b>当前版本:</b> v{current_version}</p>
                <p><b>最新版本:</b> v{latest_version}</p>
                <h4>📝 更新内容：</h4>
                <pre style="background: #f5f5f5; padding: 16px; border-radius: 10px; overflow: auto;">{release_notes}</pre>
                <p style="margin-top: 16px;">
                <b>💡 建议立即更新以获得更好的体验！</b><br>
                <a href="{UPDATE_URL.replace('latest', 'tag/v' + latest_version)}" style="color: #2196F3;">点击查看下载页面</a>
                </p>
                </div>
                """
            else:
                update_html = f"""
                <div style="padding: 16px; text-align: center;">
                <h3 style="color: #4CAF50;">✅ 当前已是最新版本</h3>
                <p>版本: v{current_version}</p>
                <p>感谢您的使用！</p>
                </div>
                """

            # 更新UI
            QTimer.singleShot(0, lambda: self.update_info.setHtml(update_html))

        except Exception as e:
            error_html = f"""
            <div style="padding: 16px;">
            <h3 style="color: #f44336;">❌ 检查更新失败</h3>
            <p>错误信息: {str(e)}</p>
            <p>请检查网络连接后重试。</p>
            </div>
            """
            QTimer.singleShot(0, lambda: self.update_info.setHtml(error_html))

        finally:
            QTimer.singleShot(0, lambda: self.check_btn.setEnabled(True))


def create_update_tab(self):
    """创建版本更新标签页"""
    widget = QWidget()
    layout = QVBoxLayout(widget)

    # 当前版本信息
    version_group = QGroupBox("当前版本")
    version_group.setStyleSheet("""
        QGroupBox {
            border: 2px solid #e9ecef;
            border-radius: 16px;
            margin-top: 1ex;
            font-weight: bold;
        }
    """)
    version_layout = QVBoxLayout(version_group)
    version_label = QLabel(f"文件转图片工具 v{VERSION}")
    version_label.setFont(QFont("Microsoft YaHei", 20, QFont.Bold))
    version_label.setStyleSheet("color: #4CAF50; padding: 5px;")
    version_layout.addWidget(version_label)
    layout.addWidget(version_group)

    # 按钮布局
    btn_layout = QHBoxLayout()

    # 检查更新按钮
    self.check_btn = ModernButton("检查更新", 'blue')
    self.check_btn.clicked.connect(self.check_for_updates)
    btn_layout.addWidget(self.check_btn)

    # 添加下载按钮
    self.download_btn = ModernButton("下载最新版", 'green')
    self.download_btn.clicked.connect(self.download_latest_version)
    self.download_btn.setEnabled(False)
    btn_layout.addWidget(self.download_btn)

    layout.addLayout(btn_layout)

    # 更新信息显示
    self.update_info = QTextBrowser()
    self.update_info.setStyleSheet("""
        QTextBrowser {
            border: 1px solid #dee2e6;
            border-radius: 12px;
            padding: 16px;
            background-color: #f8f9fa;
            font-size: 16px;
        }
        QTextBrowser a {
            color: #2196F3;
            text-decoration: none;
        }
    """)
    layout.addWidget(self.update_info)

    layout.addStretch()
    return widget


def download_latest_version(self):
    """下载最新版本"""
    import webbrowser
    # 打开 GitHub releases 页面
    releases_url = UPDATE_URL.replace("releases/latest", "releases")
    webbrowser.open(releases_url)


class File2ImageConverter(QMainWindow):
    """主窗口"""

    def __init__(self):
        super().__init__()
        self.input_files = []
        self.output_dir = ""
        self.worker = None
        self.init_ui()
        self.check_dependencies()
        QTimer.singleShot(100, self.showMaximized)  # 延迟100ms确保全屏
    def init_ui(self):
        self.setWindowTitle("文件转图片工具-File2Image")
        self.setGeometry(100, 100, 1500, 1000)
        self.showMaximized()
        # 设置窗口渐变背景 - 夜空效果
        self.setAutoFillBackground(True)
        palette = self.palette()
        gradient = QLinearGradient(0, 0, 0, self.height())
        gradient.setColorAt(0.0, QColor(255, 250, 220))  # 淡粉色
        gradient.setColorAt(0.5, QColor(255, 200, 230))  # 粉红
        gradient.setColorAt(1.0, QColor(255, 230, 200))  # 深粉色
        palette.setBrush(QPalette.Window, gradient)
        self.setPalette(palette)

        # 中央部件
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        main_layout.setSpacing(20)
        main_layout.setContentsMargins(25, 25, 25, 25)

        # 创建流星背景
        self.meteor_bg = MeteorBackground(central_widget)
        self.meteor_bg.setGeometry(0, 0, self.width(), self.height())
        self.meteor_bg.lower()

        # 半透明容器
        # 白色容器
        container = QWidget()
        container.setStyleSheet("""
            QWidget {
                background-color: white;
                border-radius: 15px;
                border: 1px solid #e0e0e0;
            }
        """)
        container_layout = QVBoxLayout(container)
        container_layout.setSpacing(15)
        container_layout.setContentsMargins(20, 20, 20, 20)

        # 标题栏
        title_layout = QHBoxLayout()
        title_widget = QWidget()
        title_widget_layout = QHBoxLayout(title_widget)
        title_widget_layout.setContentsMargins(0, 0, 0, 0)

        title_label = QLabel("📄 文件转图片工具")
        title_font = QFont("Microsoft YaHei", 24, QFont.Bold)
        title_label.setFont(title_font)
        title_label.setStyleSheet("color: #333333; margin: 16px;")  # 深灰色
        title_widget_layout.addWidget(title_label)

        version_label = QLabel(f"v{VERSION}")
        version_label.setStyleSheet("""
    color: #F7AE1A; 
    font-size: 16px; 
    font-weight: bold;  /* 添加加粗 */
    margin-top: 18px;    /* 减少上边距 */
    margin-bottom: 18px; /* 减少下边距 */
    padding: 0px;       /* 减少内边距 */
""")
        title_widget_layout.addWidget(version_label)
        title_widget_layout.addStretch()

        title_layout.addWidget(title_widget)
        title_layout.addStretch()

        # 设置按钮
        self.settings_btn = ModernButton("⚙️ 设置", 'purple')
        self.settings_btn.setMaximumWidth(120)
        self.settings_btn.clicked.connect(self.open_settings)
        title_layout.addWidget(self.settings_btn)

        container_layout.addLayout(title_layout)

        # 创建分割器
        splitter = QSplitter(Qt.Horizontal)
        container_layout.addWidget(splitter)

        # 左侧面板
        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)
        left_layout.setSpacing(10)

        file_label = QLabel("📁 文件列表 (支持拖放 PDF, Word, PPT)")
        file_label.setFont(QFont("Microsoft YaHei", 18, QFont.Bold))
        file_label.setStyleSheet("color: F7AE1A;")
        left_layout.addWidget(file_label)

        self.file_list = FileListWidget()
        left_layout.addWidget(self.file_list)

        # 文件操作按钮组
        file_btn_layout = QHBoxLayout()
        self.add_files_btn = ModernButton("➕ 添加文件", 'green')
        self.add_files_btn.clicked.connect(lambda: self.add_files())
        self.remove_files_btn = ModernButton("❌ 移除选中", 'orange')
        self.remove_files_btn.clicked.connect(self.remove_selected)
        self.clear_files_btn = ModernButton("🗑️ 清空列表", 'red')
        self.clear_files_btn.clicked.connect(self.clear_files)

        self.add_files_btn.setMinimumWidth(120)  # 添加这行

        self.remove_files_btn.setMinimumWidth(120)  # 添加这行

        self.clear_files_btn.setMinimumWidth(120)  # 添加这行






        file_btn_layout.addWidget(self.add_files_btn)
        file_btn_layout.addWidget(self.remove_files_btn)
        file_btn_layout.addWidget(self.clear_files_btn)
        left_layout.addLayout(file_btn_layout)

        # 文件计数
        self.file_count_label = QLabel("已添加 0 个文件")
        self.file_count_label.setAlignment(Qt.AlignCenter)
        self.file_count_label.setStyleSheet(
            """
    color: #F7AE1A; 
    padding: 16px; 
    background-color: #f5f5f5; 
    border-radius: 8px;
    font-size: 18px;  /* 添加字体大小 */
    font-weight: bold;  /* 加粗 */
""")
        left_layout.addWidget(self.file_count_label)

        splitter.addWidget(left_widget)

        # 右侧面板
        right_widget = QWidget()
        right_layout = QVBoxLayout(right_widget)
        right_layout.setSpacing(12)
        right_layout.setContentsMargins(0, 0, 0, 0)
        right_layout.setAlignment(Qt.AlignTop)

        # 输出格式设置
        # 输出格式设置
        format_group = QGroupBox("📸 图片格式设置")
        format_group.setFont(QFont("Microsoft YaHei", 16, QFont.Bold))
        format_group.setStyleSheet("""
            QGroupBox {
                border: 2px solid #e0e0e0;
                border-radius: 16px;
                margin-top: 1ex;
                padding-top: 20px;
                color: #333333;
                background-color: #fafafa;  /* 添加淡灰色背景 */
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 16px;
                padding: 0 8px;
                color: #333333;
                background-color: #fafafa;  /* 标题背景 */
            }
        """)
        format_layout = QVBoxLayout(format_group)

        # 改为两列布局
        formats_widget = QWidget()
        formats_layout = QHBoxLayout(formats_widget)
        formats_layout.setSpacing(20)

        # 左列
        left_column = QWidget()
        left_layout = QVBoxLayout(left_column)
        left_layout.setSpacing(10)

        # 输出格式行
        format_row1 = QHBoxLayout()
        format_label = QLabel("输出格式:")
        format_label.setFont(QFont("Microsoft YaHei", 14))
        format_label.setStyleSheet("color: #333333;")
        format_row1.addWidget(format_label)

        self.format_combo = QComboBox()
        self.format_combo.addItems(["png", "jpg", "bmp", "tiff"])
        self.format_combo.currentTextChanged.connect(self.on_format_changed)
        self.format_combo.setFont(QFont("Microsoft YaHei", 12))
        self.format_combo.setMinimumHeight(35)
        self.format_combo.setMinimumWidth(150)
        self.format_combo.setStyleSheet("color: #333333;")
        format_row1.addWidget(self.format_combo)

        # 添加这行 - 创建 format_info 标签
        self.format_info = QLabel()
        self.format_info.setStyleSheet("color: #666666; font-size: 12px; padding: 5px;")
        format_row1.addWidget(self.format_info)

        format_row1.addStretch()
        left_layout.addLayout(format_row1)

        # 质量设置
        quality_row = QHBoxLayout()
        quality_label = QLabel("质量 (仅JPG):")
        quality_label.setFont(QFont("Microsoft YaHei", 14))
        quality_label.setStyleSheet("color: #333333;")
        quality_row.addWidget(quality_label)

        self.quality_spin = QSpinBox()
        self.quality_spin.setRange(1, 100)
        self.quality_spin.setValue(90)
        self.quality_spin.setEnabled(False)
        self.quality_spin.setFont(QFont("Microsoft YaHei", 12))
        self.quality_spin.setMinimumHeight(35)
        self.quality_spin.setMinimumWidth(100)
        self.quality_spin.setStyleSheet("color: #333333;")
        quality_row.addWidget(self.quality_spin)
        quality_row.addStretch()
        left_layout.addLayout(quality_row)

        # 右列 - 修改变量名避免冲突
        right_column = QWidget()
        right_column_layout = QVBoxLayout(right_column)  # 改为 right_column_layout
        right_column_layout.setSpacing(10)

        # DPI设置
        dpi_row = QHBoxLayout()
        dpi_label = QLabel("DPI (清晰度):")
        dpi_label.setFont(QFont("Microsoft YaHei", 14))
        dpi_label.setStyleSheet("color: #333333;")
        dpi_row.addWidget(dpi_label)

        self.dpi_spin = QSpinBox()
        self.dpi_spin.setRange(36, 1500)
        self.dpi_spin.setValue(150)
        self.dpi_spin.setSingleStep(50)
        self.dpi_spin.setFont(QFont("Microsoft YaHei", 12))
        self.dpi_spin.setMinimumHeight(35)
        self.dpi_spin.setMinimumWidth(100)
        self.dpi_spin.setStyleSheet("color: #333333;")
        dpi_row.addWidget(self.dpi_spin)
        dpi_row.addStretch()
        right_column_layout.addLayout(dpi_row)  # 使用 right_column_layout

        # 预估模式
        estimate_row = QHBoxLayout()
        estimate_label = QLabel("预估模式:")
        estimate_label.setFont(QFont("Microsoft YaHei", 12))
        estimate_label.setStyleSheet("color: #333333;")
        estimate_row.addWidget(estimate_label)

        self.estimate_mode = QComboBox()
        self.estimate_mode.addItems(["快速预估", "准确预估"])
        self.estimate_mode.setMinimumWidth(120)
        self.estimate_mode.setFont(QFont("Microsoft YaHei", 11))
        self.estimate_mode.setMinimumHeight(35)
        self.estimate_mode.setStyleSheet("color: #333333;")
        estimate_row.addWidget(self.estimate_mode)
        estimate_row.addStretch()

        self.estimate_btn = ModernButton("📊 预估\n文件大小", 'blue')
        self.estimate_btn.setMinimumWidth(150)
        self.estimate_btn.setMinimumHeight(70)  # 增加高度以容纳两行文字
        self.estimate_btn.clicked.connect(self.estimate_file_size)
        estimate_row.addWidget(self.estimate_btn)
        right_column_layout.addLayout(estimate_row)  # 使用 right_column_layout

        # 添加左右两列
        formats_layout.addWidget(left_column)
        formats_layout.addWidget(right_column)
        formats_layout.addStretch()

        format_layout.addWidget(formats_widget)

        # 预估大小显示
        self.estimate_label = QLabel("预估大小: 未选择文件")
        self.estimate_label.setStyleSheet("""
            color: #333333;
            padding: 16px;
            background-color: #f5f5f5;
            border-radius: 14px;
            border: 1px solid #e0e0e0;
            font-size: 18px;
            font-weight: bold;
            font-family: "Microsoft YaHei", "Segoe UI", "PingFang SC", sans-serif;
        """)
        format_layout.addWidget(self.estimate_label)

        right_layout.addWidget(format_group)


        # 输出目录设置
        output_group = QGroupBox("💾 输出设置")
        output_group.setFont(QFont("Microsoft YaHei", 16, QFont.Bold))
        output_group.setStyleSheet("""
            QGroupBox {
                border: 2px solid #e0e0e0;
                border-radius: 16px;
                margin-top: 1ex;
                padding-top: 20px;
                color: #333333;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 16px;
                padding: 0 8px;
                color: #333333;
            }
        """)
        output_layout = QVBoxLayout(output_group)

        output_dir_row = QHBoxLayout()
        self.output_dir_label = QLabel("未选择输出目录")
        self.output_dir_label.setStyleSheet("""
            border: 2px solid rgba(255,255,255,0.3);
            padding: 16px;
            border-radius: 18px;
            background-color:#f5f5f5;
            color:#333333;
                font-size: 16px;
    font-weight: 500;
        """)
        self.output_dir_label.setWordWrap(True)
        output_dir_row.addWidget(self.output_dir_label, 1)

        self.select_dir_btn = ModernButton("📂 选择目录", 'green')
        self.select_dir_btn.clicked.connect(self.select_output_dir)
        output_dir_row.addWidget(self.select_dir_btn)

        output_layout.addLayout(output_dir_row)
        right_layout.addWidget(output_group)

        # 进度显示
        progress_group = QGroupBox("📊 转换进度")
        progress_group.setFont(QFont("Microsoft YaHei", 16, QFont.Bold))
        progress_group.setStyleSheet("""
            QGroupBox {
                border: 2px solid #e0e0e0;
                border-radius: 16px;
                margin-top: 1ex;
                padding-top: 20px;
                color: #333333;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 16px;
                padding: 0 8px;
                color: #333333;
            }
        """)
        progress_layout = QVBoxLayout(progress_group)

        self.progress_bar = QProgressBar()
        self.progress_bar.setStyleSheet("""
            QProgressBar {
                border: 1px solid #e0e0e0;
                border-radius: 8px;
                text-align: center;
                height: 30px;
                background-color: #f5f5f5;
                color: #333333;
            }
            QProgressBar::chunk {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #667eea, stop:1 #764ba2);
                border-radius: 8px;
            }
        """)
        progress_layout.addWidget(self.progress_bar)

        self.status_label = QLabel("就绪")
        self.status_label.setAlignment(Qt.AlignCenter)
        self.status_label.setStyleSheet("color: #333333; font-weight: bold;")  # 改为深色
        progress_layout.addWidget(self.status_label)

        right_layout.addWidget(progress_group)

        # 日志输出
        log_group = QGroupBox("📝 转换日志")
        log_group.setFont(QFont("Microsoft YaHei", 16, QFont.Bold))
        log_group.setStyleSheet("""
            QGroupBox {
                border: 2px solid #e0e0e0;
                border-radius: 16px;
                margin-top: 1ex;
                padding-top: 20px;
                color: #333333;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 16px;
                padding: 0 8px;
                color: #333333;
            }
        """)
        log_layout = QVBoxLayout(log_group)

        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        self.log_text.setMaximumHeight(200)
        self.log_text.setStyleSheet("""
            font-family: Consolas, 'Courier New', monospace;
            font-size: 12pt;
            background-color: #fafafa;
            border: 1px solid #e0e0e0;
            border-radius: 6px;
            padding: 8px;
            color: #333333;
        """)
        log_layout.addWidget(self.log_text)

        right_layout.addWidget(log_group)

        # 控制按钮
        btn_layout = QHBoxLayout()
        self.start_btn = ModernButton("▶ 开始转换", 'blue')
        self.start_btn.clicked.connect(self.start_conversion)

        self.stop_btn = ModernButton("⏹ 停止转换", 'red')
        self.stop_btn.clicked.connect(self.stop_conversion)

        self.start_btn.setMinimumWidth(140)  # 添加这行

        self.stop_btn.setMinimumWidth(140)  # 添加这行
        self.stop_btn.setEnabled(False)




        btn_layout.addWidget(self.start_btn)
        btn_layout.addWidget(self.stop_btn)
        right_layout.addLayout(btn_layout)

        splitter.addWidget(right_widget)
        splitter.setSizes([450, 1050])

        main_layout.addWidget(container)

        # 更新格式说明
        self.update_format_info()

        # 状态栏
        # 状态栏
        self.statusBar().showMessage("就绪")
        self.statusBar().setStyleSheet("color: #333333;")  # 添加这行
    def update_format_info(self):
        """更新格式说明"""
        format_info = {
            "png": "PNG - 无损压缩，支持透明，文件较大，适合高质量图像",
            "jpg": "JPG - 有损压缩，文件较小，可调节质量，适合照片",
            "bmp": "BMP - 无压缩，文件最大，兼容性好，适合Windows",
            "tiff": "TIFF - 支持多页，无损压缩，适合印刷存档"
        }
        current_format = self.format_combo.currentText()
        self.format_info.setText(format_info.get(current_format, ""))

    def open_settings(self):
        """打开设置对话框"""
        dialog = SettingsDialog(self)
        dialog.exec_()

    def check_dependencies(self):
        """检查依赖库"""
        missing_libs = []
        if not HAS_FITZ:
            missing_libs.append("PyMuPDF")

        if missing_libs:
            msg = f"缺少以下库: {', '.join(missing_libs)}\n建议安装: pip install {' '.join(missing_libs)}"
            QMessageBox.warning(self, "缺少依赖", msg)
            self.log_message(msg)

    def estimate_file_size(self):
        """预估文件大小"""
        if not self.input_files:
            QMessageBox.warning(self, "提示", "请先添加要转换的文件")
            return

        if not self.output_dir:
            QMessageBox.warning(self, "提示", "请先选择输出目录")
            return

        mode = self.estimate_mode.currentText()

        if mode == "快速预估":
            self.quick_estimate_files()
        else:
            self.accurate_estimate_files()

    def quick_estimate_files(self):
        """快速预估文件大小"""
        self.estimate_btn.setEnabled(False)
        self.estimate_btn.setText("估算中...")

        total_size_kb = 0
        file_details = []

        for file in self.input_files:
            try:
                # 获取页数
                ext = Path(file).suffix.lower()
                page_count = 1

                if ext == '.pdf' and HAS_FITZ:
                    doc = fitz.open(file)
                    page_count = len(doc)
                    doc.close()
                elif ext in ['.docx', '.doc', '.pptx', '.ppt']:
                    # Office文件快速预估，假设平均10页
                    page_count = 10

                # 快速计算
                per_page_kb, total_file_kb = SizeEstimator.quick_estimate(
                    page_count,
                    self.dpi_spin.value(),
                    self.format_combo.currentText(),
                    self.quality_spin.value()
                )

                total_size_kb += total_file_kb
                file_details.append(f"{Path(file).name}: ~{self.format_size(total_file_kb)} ({page_count}页)")

            except Exception as e:
                file_details.append(f"{Path(file).name}: 预估失败")

        self.display_estimate_result(total_size_kb, file_details)
        self.estimate_btn.setEnabled(True)
        self.estimate_btn.setText("📊 预估\n文件大小")

    def accurate_estimate_files(self):
        """准确预估文件大小（转换第一页）"""
        if not self.input_files:
            return

        self.estimate_btn.setEnabled(False)
        self.estimate_btn.setText("准确估算中...")
        self.log_message("开始准确预估，请稍候...")

        # 创建临时工作线程
        self.accurate_worker = ConversionWorker(
            [self.input_files[0]],
            self.output_dir,
            self.format_combo.currentText(),
            self.dpi_spin.value(),
            self.quality_spin.value(),
            estimate_only=True
        )

        self.accurate_worker.page_done.connect(self.on_accurate_estimate_page)
        self.accurate_worker.finished.connect(self.on_accurate_estimate_finished)
        self.accurate_worker.error.connect(lambda e: self.log_message(f"预估错误: {e}"))

        self.accurate_worker.start()

    def on_accurate_estimate_page(self, page_num, total_pages, output_path):
        """准确预估页面完成"""
        if os.path.exists(output_path):
            per_page_kb = os.path.getsize(output_path) // 1024

            # 计算总大小
            total_size_kb = per_page_kb * total_pages

            # 为所有文件计算总大小
            total_all_kb = total_size_kb * len(self.input_files)

            file_details = [
                f"{Path(self.input_files[0]).name}: 单页{self.format_size(per_page_kb)}, 共{total_pages}页, 总计{self.format_size(total_size_kb)}"]
            for file in self.input_files[1:]:
                file_details.append(f"{Path(file).name}: 估算 {self.format_size(total_size_kb)}")

            self.display_estimate_result(total_all_kb, file_details)

            # 清理临时文件
            try:
                os.remove(output_path)
            except:
                pass

    def on_accurate_estimate_finished(self, success_count, total_count, elapsed_time):
        """准确预估完成"""
        self.estimate_btn.setEnabled(True)
        self.estimate_btn.setText("📊 预估\n文件大小")
        self.log_message(f"准确预估完成，耗时: {elapsed_time:.2f}秒")

    def format_size(self, size_kb):
        """格式化文件大小"""
        if size_kb < 1024:
            return f"{size_kb:.0f} KB"
        elif size_kb < 1024 * 1024:
            return f"{size_kb / 1024:.2f} MB"
        else:
            return f"{size_kb / (1024 * 1024):.2f} GB"

    def display_estimate_result(self, total_size_kb, file_details):
        """显示预估结果"""
        total_size_str = self.format_size(total_size_kb)

        result_text = f"📊 预估结果:\n总大小: {total_size_str}\n\n文件详情:\n"
        result_text += "\n".join(file_details)

        self.estimate_label.setText(result_text)
        self.log_message(result_text)

    def add_files(self, files=None):
        """添加文件 - 修复拖拽"""
        if files is None:
            files, _ = QFileDialog.getOpenFileNames(
                self,
                "选择文件",
                "",
                "支持的文件 (*.pdf *.docx *.doc *.pptx *.ppt);;PDF文件 (*.pdf);;Word文件 (*.docx *.doc);;PowerPoint文件 (*.pptx *.ppt)"
            )

        if not files:
            return

        added = 0
        for file in files:
            if file not in self.input_files:
                self.input_files.append(file)
                item = QListWidgetItem(os.path.basename(file))
                item.setToolTip(file)
                self.file_list.addItem(item)
                added += 1

        if added > 0:
            self.update_file_count()
            self.log_message(f"✓ 已添加 {added} 个文件")

    def remove_selected(self):
        """移除选中文件"""
        selected_items = self.file_list.selectedItems()
        if not selected_items:
            return

        for item in reversed(selected_items):
            index = self.file_list.row(item)
            self.file_list.takeItem(index)
            if index < len(self.input_files):
                del self.input_files[index]

        self.update_file_count()
        self.log_message(f"✓ 已移除 {len(selected_items)} 个文件")

    def clear_files(self):
        """清空文件列表"""
        self.file_list.clear()
        self.input_files.clear()
        self.update_file_count()
        self.log_message("✓ 已清空文件列表")

    def update_file_count(self):
        """更新文件计数"""
        count = len(self.input_files)
        self.file_count_label.setText(f"📄 已添加 {count} 个文件")
        self.statusBar().showMessage(f"已添加 {count} 个文件")

    def select_output_dir(self):
        """选择输出目录"""
        dir_path = QFileDialog.getExistingDirectory(self, "选择输出目录")
        if dir_path:
            self.output_dir = dir_path
            self.output_dir_label.setText(dir_path)

    def on_format_changed(self, format_type):
        """格式改变时的处理"""
        self.quality_spin.setEnabled(format_type.lower() == 'jpg')
        self.update_format_info()

    def log_message(self, message):
        """添加日志消息"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.append(f"[{timestamp}] {message}")
        self.log_text.ensureCursorVisible()

    def start_conversion(self):
        """开始转换"""
        if not self.input_files:
            QMessageBox.warning(self, "提示", "请先添加要转换的文件")
            return

        if not self.output_dir:
            QMessageBox.warning(self, "提示", "请先选择输出目录")
            return

        # 检查并创建输出目录
        os.makedirs(self.output_dir, exist_ok=True)

        # 禁用按钮
        self.start_btn.setEnabled(False)
        self.stop_btn.setEnabled(True)
        self.add_files_btn.setEnabled(False)
        self.remove_files_btn.setEnabled(False)
        self.clear_files_btn.setEnabled(False)
        self.select_dir_btn.setEnabled(False)
        self.settings_btn.setEnabled(False)

        # 清空日志
        self.log_text.clear()
        self.progress_bar.setValue(0)

        # 创建并启动工作线程
        self.worker = ConversionWorker(
            self.input_files,
            self.output_dir,
            self.format_combo.currentText(),
            self.dpi_spin.value(),
            self.quality_spin.value()
        )

        self.worker.progress.connect(self.on_progress)
        self.worker.page_done.connect(self.on_page_done)
        self.worker.finished.connect(self.on_finished)
        self.worker.error.connect(self.log_message)
        self.worker.size_estimate.connect(self.on_size_estimate)

        self.worker.start()
        self.log_message("🚀 开始转换...")

    def stop_conversion(self):
        """停止转换"""
        if self.worker and self.worker.isRunning():
            self.worker.stop()
            self.log_message("⏸ 正在停止转换...")

    def on_progress(self, current, total, message):
        """进度更新 - current是当前进度值，total是最大值"""
        try:
            # current 是进度值，total 是最大值（通常是100）
            if total > 0:
                progress_value = int(current)
                self.progress_bar.setValue(progress_value)
                self.status_label.setText(message)
            else:
                self.progress_bar.setValue(0)
                self.status_label.setText(message)
        except Exception as e:
            print(f"进度更新错误: {e}")

    def on_page_done(self, page_num, total_pages, output_path):
        """页面转换完成"""
        self.log_message(f"  ✓ 第 {page_num}/{total_pages} 页: {os.path.basename(output_path)}")

    def on_size_estimate(self, filename, size_kb):
        """文件大小预估"""
        size_str = self.format_size(size_kb)
        self.log_message(f"📏 输出文件大小: {filename} - {size_str}")

    def on_finished(self, success_count, total_count, elapsed_time):
        """转换完成"""
        self.start_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)
        self.add_files_btn.setEnabled(True)
        self.remove_files_btn.setEnabled(True)
        self.clear_files_btn.setEnabled(True)
        self.select_dir_btn.setEnabled(True)
        self.settings_btn.setEnabled(True)

        self.progress_bar.setValue(100)
        message = f"✨ 转换完成！成功: {success_count}/{total_count} 个文件，耗时: {elapsed_time:.2f} 秒"
        self.status_label.setText(message)
        self.log_message(message)

        if success_count == total_count and total_count > 0:
            QMessageBox.information(self, "完成", message)

    def closeEvent(self, event):
        """关闭事件"""
        if self.worker and self.worker.isRunning():
            reply = QMessageBox.question(self, "确认退出",
                                         "正在执行转换任务，确定要退出吗？",
                                         QMessageBox.Yes | QMessageBox.No,
                                         QMessageBox.No)

            if reply == QMessageBox.Yes:
                self.worker.stop()
                self.worker.wait(3000)
                event.accept()
            else:
                event.ignore()
        else:
            event.accept()


def main():
    app = QApplication(sys.argv)
    app.setStyle('Fusion')

    # 设置应用图标
    try:
        # 使用绝对路径设置图标
        icon_path = r"H:\Desktop\002.ico"  # 修改为你的桌面路径
        if os.path.exists(icon_path):
            app.setWindowIcon(QIcon(icon_path))
        else:
            # 如果找不到，尝试其他常见路径
            icon_path = os.path.join(os.path.expanduser("~"), "Desktop", "002.ico")
            if os.path.exists(icon_path):
                app.setWindowIcon(QIcon(icon_path))
    except Exception as e:
        print(f"设置图标失败: {e}")

    converter = File2ImageConverter()
    converter.showMaximized()  # 全屏显示

    sys.exit(app.exec_())


if __name__ == '__main__':
    main()