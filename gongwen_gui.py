#!/usr/bin/env python3
"""
公文格式修正工具 - 桌面版
支持拖拽文件、一键修正格式
"""
import os
import sys
import platform
import subprocess
from pathlib import Path
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QFileDialog, QMessageBox, QFrame,
    QScrollArea, QSizePolicy
)
from PySide6.QtCore import Qt, QMimeData, QThread, Signal, QUrl
from PySide6.QtGui import QDragEnterEvent, QDropEvent, QFont, QIcon, QDesktopServices

SYSTEM_FONT = "Microsoft YaHei" if platform.system() == "Windows" else ".AppleSystemUIFont"

# 导入核心处理模块
from gongwen.core.document import DocumentHandler
from gongwen.core.format_checker import FormatChecker
from gongwen.core.numbering_fixer import NumberingFixer
from gongwen.core.style_unifier import StyleUnifier


class FormatWorker(QThread):
    """后台处理线程，避免界面卡顿"""
    progress_updated = Signal(str)
    finished = Signal(bool, str, str)  # 成功状态, 消息, 输出路径

    def __init__(self, input_path: str):
        super().__init__()
        self.input_path = input_path

    def run(self):
        try:
            # 生成输出路径
            input_path = Path(self.input_path)
            output_path = input_path.parent / f"{input_path.stem}_格式修正{input_path.suffix}"
            output_path_str = str(output_path)

            self.progress_updated.emit("📄 正在加载文档...")

            # 1. 加载文档
            doc_handler = DocumentHandler(self.input_path)

            self.progress_updated.emit("🔍 正在检查格式...")

            # 2. 格式检查
            checker = FormatChecker(doc_handler)
            check_report = checker.check()
            error_count = check_report['summary']['total_errors']
            self.progress_updated.emit(f"✅ 检查完成，发现{error_count}个格式错误")

            self.progress_updated.emit("🔧 正在修正编号...")

            # 3. 编号修正
            fixer = NumberingFixer(doc_handler, checker.paragraph_types)
            fix_report = fixer.fix_numbering(auto_fix=True)
            fixed_count = fix_report['fixed_count']
            self.progress_updated.emit(f"✅ 编号修正完成，修复{fixed_count}个编号错误")

            self.progress_updated.emit("🎨 正在统一格式...")

            # 4. 格式统一
            unifier = StyleUnifier(doc_handler, checker.paragraph_types)
            unify_report = unifier.unify_format()
            style_count = unify_report['summary']['style_applications']
            self.progress_updated.emit(f"✅ 格式统一完成，应用{style_count}个段落样式")

            self.progress_updated.emit("💾 正在保存文档...")

            # 5. 保存文档
            doc_handler.save(output_path_str)

            self.finished.emit(
                True,
                f"共修正 {fixed_count} 个编号错误，统一 {style_count} 个段落格式",
                output_path_str
            )

        except Exception as e:
            self.finished.emit(
                False,
                f"❌ 处理失败：\n{str(e)}",
                ""
            )


class DropArea(QFrame):
    """拖拽区域组件"""
    file_dropped = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setFrameStyle(QFrame.StyledPanel | QFrame.Sunken)
        self.setMinimumHeight(140)
        self.setMaximumHeight(180)
        self.setStyleSheet("""
            DropArea {
                background-color: #f8f9fa;
                border: 2px dashed #adb5bd;
                border-radius: 12px;
            }
            DropArea:hover {
                background-color: #e9ecef;
                border-color: #007bff;
            }
        """)

        # 布局
        layout = QVBoxLayout(self)
        layout.setAlignment(Qt.AlignCenter)
        layout.setSpacing(8)

        # 图标
        self.icon_label = QLabel("📁")
        self.icon_label.setAlignment(Qt.AlignCenter)
        self.icon_label.setFont(QFont(SYSTEM_FONT, 36))
        self.icon_label.setMaximumHeight(48)

        # 提示文字 / 文件名
        self.text_label = QLabel("拖拽 Word 文档到这里\n或点击下方按钮选择文件")
        self.text_label.setAlignment(Qt.AlignCenter)
        self.text_label.setFont(QFont(SYSTEM_FONT, 14))
        self.text_label.setStyleSheet("color: #6c757d;")
        self.text_label.setWordWrap(True)

        layout.addWidget(self.icon_label)
        layout.addWidget(self.text_label)

    def set_file_selected(self, file_path: str):
        """选择文件后更新拖拽区域显示"""
        file_name = Path(file_path).name
        self.icon_label.setText("✅")
        self.text_label.setText(file_name)
        self.text_label.setStyleSheet("color: #28a745; font-weight: bold; font-size: 14px;")
        self.setStyleSheet("""
            DropArea {
                background-color: #f0faf0;
                border: 2px solid #28a745;
                border-radius: 12px;
            }
        """)

    def reset(self):
        """重置为初始状态"""
        self.icon_label.setText("📁")
        self.text_label.setText("拖拽 Word 文档到这里\n或点击下方按钮选择文件")
        self.text_label.setStyleSheet("color: #6c757d;")
        self.setStyleSheet("""
            DropArea {
                background-color: #f8f9fa;
                border: 2px dashed #adb5bd;
                border-radius: 12px;
            }
            DropArea:hover {
                background-color: #e9ecef;
                border-color: #007bff;
            }
        """)

    def dragEnterEvent(self, event: QDragEnterEvent):
        """拖拽进入事件"""
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.toLocalFile().lower().endswith('.docx'):
                    event.acceptProposedAction()
                    self.setStyleSheet("""
                        DropArea {
                            background-color: #e3f2fd;
                            border: 2px dashed #2196f3;
                            border-radius: 12px;
                        }
                    """)
                    return

    def dragLeaveEvent(self, event):
        """拖拽离开事件"""
        self.setStyleSheet("""
            DropArea {
                background-color: #f8f9fa;
                border: 2px dashed #adb5bd;
                border-radius: 12px;
            }
            DropArea:hover {
                background-color: #e9ecef;
                border-color: #007bff;
            }
        """)

    def dropEvent(self, event: QDropEvent):
        """文件放下事件"""
        self.setStyleSheet("""
            DropArea {
                background-color: #f8f9fa;
                border: 2px dashed #adb5bd;
                border-radius: 12px;
            }
            DropArea:hover {
                background-color: #e9ecef;
                border-color: #007bff;
            }
        """)

        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                file_path = url.toLocalFile()
                if file_path.lower().endswith('.docx'):
                    self.file_dropped.emit(file_path)
                    return


class MainWindow(QMainWindow):
    """主窗口"""
    def __init__(self):
        super().__init__()
        self.current_file = None
        self.worker = None

        self.init_ui()

    def init_ui(self):
        """初始化界面"""
        self.setWindowTitle("公文格式修正工具")
        self.resize(600, 660)
        self.setMinimumSize(480, 480)

        # 核心部件用 QScrollArea 包裹，防止内容溢出重叠
        scroll_area = QScrollArea()
        scroll_area.setWidgetResizable(True)
        scroll_area.setFrameShape(QFrame.NoFrame)
        scroll_area.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setCentralWidget(scroll_area)

        # 内容容器
        central_widget = QWidget()
        scroll_area.setWidget(central_widget)

        # 主布局
        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(40, 30, 40, 30)
        main_layout.setSpacing(14)

        # 标题
        title_label = QLabel("📝 公文格式一键修正")
        title_label.setFont(QFont(SYSTEM_FONT, 22, QFont.Bold))
        title_label.setMaximumHeight(40)
        title_label.setAlignment(Qt.AlignCenter)
        main_layout.addWidget(title_label)

        # 副标题
        subtitle_label = QLabel("符合GB/T 9704-2012国家标准")
        subtitle_label.setFont(QFont(SYSTEM_FONT, 13))
        subtitle_label.setMaximumHeight(24)
        subtitle_label.setAlignment(Qt.AlignCenter)
        subtitle_label.setStyleSheet("color: #6c757d;")
        main_layout.addWidget(subtitle_label)

        main_layout.addSpacing(12)

        # 拖拽区域
        self.drop_area = DropArea()
        self.drop_area.setMinimumHeight(130)
        self.drop_area.setMaximumHeight(170)
        self.drop_area.file_dropped.connect(self.on_file_selected)
        main_layout.addWidget(self.drop_area)

        # 选择文件按钮
        self.select_btn = QPushButton("📂 选择 Word 文档")
        self.select_btn.setFont(QFont(SYSTEM_FONT, 14))
        self.select_btn.setFixedHeight(42)
        self.select_btn.setCursor(Qt.PointingHandCursor)
        self.select_btn.setStyleSheet("""
            QPushButton {
                background-color: #007bff;
                color: white;
                border: none;
                border-radius: 8px;
            }
            QPushButton:hover {
                background-color: #0056b3;
            }
            QPushButton:pressed {
                background-color: #004085;
            }
            QPushButton:disabled {
                background-color: #6c757d;
            }
        """)
        self.select_btn.clicked.connect(self.open_file_dialog)
        main_layout.addWidget(self.select_btn)

        main_layout.addSpacing(6)

        # 处理按钮
        self.process_btn = QPushButton("🚀 开始修正格式")
        self.process_btn.setFont(QFont(SYSTEM_FONT, 15, QFont.Bold))
        self.process_btn.setFixedHeight(46)
        self.process_btn.setCursor(Qt.PointingHandCursor)
        self.process_btn.setStyleSheet("""
            QPushButton {
                background-color: #28a745;
                color: white;
                border: none;
                border-radius: 8px;
            }
            QPushButton:hover {
                background-color: #218838;
            }
            QPushButton:pressed {
                background-color: #1e7e34;
            }
            QPushButton:disabled {
                background-color: #6c757d;
            }
        """)
        self.process_btn.clicked.connect(self.start_process)
        self.process_btn.setEnabled(False)
        main_layout.addWidget(self.process_btn)

        # 进度显示
        self.progress_label = QLabel("")
        self.progress_label.setFont(QFont(SYSTEM_FONT, 13))
        self.progress_label.setMinimumHeight(26)
        self.progress_label.setAlignment(Qt.AlignCenter)
        self.progress_label.setStyleSheet("color: #17a2b8;")
        self.progress_label.setWordWrap(True)
        main_layout.addWidget(self.progress_label)

        # 结果按钮（处理完成后显示，简约风格）
        self.result_frame = QFrame()
        self.result_frame.hide()
        result_layout = QVBoxLayout(self.result_frame)
        result_layout.setContentsMargins(0, 0, 0, 0)
        result_layout.setSpacing(0)
        self.result_frame.setStyleSheet("QFrame { background: transparent; }")

        self.open_folder_btn = QPushButton("📂 打开文件夹查看文件")
        self.open_folder_btn.setFont(QFont(SYSTEM_FONT, 16, QFont.Bold))
        self.open_folder_btn.setFixedHeight(52)
        self.open_folder_btn.setCursor(Qt.PointingHandCursor)
        self.open_folder_btn.setStyleSheet("""
            QPushButton {
                background-color: #1976d2;
                color: white;
                border: none;
                border-radius: 10px;
            }
            QPushButton:hover {
                background-color: #1565c0;
            }
            QPushButton:pressed {
                background-color: #0d47a1;
            }
        """)
        self.open_folder_btn.clicked.connect(self.open_output_folder)
        result_layout.addWidget(self.open_folder_btn)

        main_layout.addWidget(self.result_frame)

        # 底部留白
        main_layout.addStretch(1)

    def open_file_dialog(self):
        """打开文件选择对话框"""
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "选择Word文档",
            str(Path.home() / "Downloads"),
            "Word文档 (*.docx)"
        )
        if file_path:
            self.on_file_selected(file_path)

    def on_file_selected(self, file_path: str):
        """文件选择后的处理"""
        self.current_file = file_path
        self.drop_area.set_file_selected(file_path)
        self.process_btn.setEnabled(True)
        self.progress_label.setText("")
        self.result_frame.hide()

    def start_process(self):
        """开始处理文档"""
        if not self.current_file:
            QMessageBox.warning(self, "警告", "请先选择Word文档")
            return

        # 禁用按钮
        self.process_btn.setEnabled(False)
        self.select_btn.setEnabled(False)
        self.progress_label.setText("🚀 开始处理...")
        self.result_frame.hide()

        # 创建后台线程处理
        self.worker = FormatWorker(self.current_file)
        self.worker.progress_updated.connect(self.update_progress)
        self.worker.finished.connect(self.on_process_finished)
        self.worker.start()

    def update_progress(self, message: str):
        """更新进度显示"""
        self.progress_label.setText(message)

    def on_process_finished(self, success: bool, message: str, output_path: str):
        """处理完成回调"""
        self.process_btn.setEnabled(True)
        self.select_btn.setEnabled(True)

        if success:
            self.progress_label.setText("✅ 处理完成！")
            self.output_path = output_path
            self.open_folder_btn.setText("📂 打开文件夹查看文件")
            self.result_frame.show()
            QMessageBox.information(self, "成功", "文档格式修正完成！")
        else:
            self.progress_label.setText("❌ 处理失败")
            QMessageBox.critical(self, "错误", message)

    def open_output_folder(self):
        """打开输出文件所在文件夹"""
        if hasattr(self, 'output_path') and self.output_path:
            folder_path = str(Path(self.output_path).parent)
            QDesktopServices.openUrl(QUrl.fromLocalFile(folder_path))


def main():
    """程序入口"""
    os.environ["QT_ENABLE_HIGHDPI_SCALING"] = "1"
    os.environ["QT_AUTO_SCREEN_SCALE_FACTOR"] = "1"

    app = QApplication(sys.argv)
    app.setApplicationName("公文格式修正工具")
    app.setApplicationVersion("1.0")

    window = MainWindow()
    window.show()

    sys.exit(app.exec())


if __name__ == "__main__":
    main()
