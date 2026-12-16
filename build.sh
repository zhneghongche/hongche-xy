#!/usr/bin/env bash
# ============================================================
# 大乐透 / 双色球 梅花易数 · 安卓 APK 一键打包脚本
# 适用: Ubuntu / Debian / WSL2 (Windows 里装 Ubuntu 子系统)
# 用法:  bash build.sh
# 产物:  bin/dltssqmeihua-0.2.0-arm64-v8a-debug.apk
# ============================================================
set -e

echo "==> 1/4 安装系统依赖(需要 sudo 权限)"
sudo apt-get update
sudo apt-get install -y \
    git zip unzip openjdk-17-jdk python3-pip python3-venv \
    autoconf libtool pkg-config zlib1g-dev libncurses5-dev \
    libncursesw5-dev cmake libffi-dev libssl-dev

echo "==> 2/4 安装 buildozer 与 cython"
python3 -m pip install --user --upgrade \
    buildozer "cython==0.29.36" virtualenv

echo "==> 3/4 开始打包(首次会下载 Android SDK/NDK, 约 1.5G, 请耐心等待)"
export PATH="$HOME/.local/bin:$PATH"
yes | buildozer -v android debug

echo "==> 4/4 完成, 安装包在:"
ls -lh bin/*.apk
