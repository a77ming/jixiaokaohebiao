#!/usr/bin/env python3
"""
绩效考核表生成器 - 启动脚本
运行此脚本启动Streamlit网页应用
"""

import subprocess
import sys
import os

def install_requirements():
    """安装依赖包"""
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", "requirements.txt"])
        print("✅ 依赖包安装完成")
    except subprocess.CalledProcessError as e:
        print(f"❌ 依赖包安装失败: {e}")
        return False
    return True

def run_streamlit():
    """启动Streamlit应用"""
    try:
        print("🚀 启动绩效考核表生成器...")
        print("📱 应用将在浏览器中自动打开")
        print("🔗 如果没有自动打开，请访问: http://localhost:8501")
        print("⏹️  按 Ctrl+C 停止应用")
        
        subprocess.run([
            sys.executable, "-m", "streamlit", "run", "streamlit_app.py",
            "--server.address", "0.0.0.0",
            "--server.port", "8501",
            "--browser.gatherUsageStats", "false"
        ])
    except KeyboardInterrupt:
        print("\n👋 应用已停止")
    except Exception as e:
        print(f"❌ 启动失败: {e}")

if __name__ == "__main__":
    print("📊 绩效考核表生成器")
    print("=" * 40)
    
    # 检查文件是否存在
    if not os.path.exists("streamlit_app.py"):
        print("❌ 找不到 streamlit_app.py 文件")
        sys.exit(1)
    
    if not os.path.exists("requirements.txt"):
        print("❌ 找不到 requirements.txt 文件")
        sys.exit(1)
    
    # 安装依赖并启动应用
    if install_requirements():
        run_streamlit()