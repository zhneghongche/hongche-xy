[app]

# 应用显示名称(手机上看到的图标名字, 可中文)
title = 大乐透双色球梅花易数

# 包名: 只能用小写字母/数字/下划线, 不能中文
package.name = dltssqmeihua
package.domain = org.dlt

source.dir = .
# 打进 apk 的文件类型(ttf 是自带中文字体)
source.include_exts = py,png,jpg,atlas,ttf,ttc
# 不打包进 apk 的内容: 编译产物 / 原始桌面脚本 / 测试生成的表格
source.exclude_dirs = bin,.buildozer,__pycache__,原脚本
source.exclude_patterns = *.pyc,*.xlsx,*.zip,*.apk

version = 0.2.0

# 依赖: Kivy 界面 + 网络/Excel/农历三个库(纯 Python, 会由 pip 自动装入 apk)
requirements = python3,kivy==2.3.1,requests,urllib3,certifi,charset-normalizer,idna,openpyxl,lunardate

orientation = portrait
fullscreen = 0

# 应用图标
icon.filename = %(source.dir)s/appicon.png

# ---------------- Android 参数 ----------------
# INTERNET 用于抓开奖数据; 读写存储用于把 Excel 导出到 Download 目录
android.permissions = INTERNET,WRITE_EXTERNAL_STORAGE,READ_EXTERNAL_STORAGE
# api 29 让旧版存储权限继续生效(Android 11+ 上仍可写入 Download 目录), 自己用不上架, 无需更高
android.api = 29
android.minapi = 21
android.ndk = 25b
android.ndk_api = 21
# 现代手机都是 arm64; 若要兼容 2016 年前的老机型, 改成: arm64-v8a, armeabi-v7a (编译时间翻倍)
android.archs = arm64-v8a
android.allow_backup = True
android.accept_sdk_license = True

p4a.bootstrap = sdl2
android.skip_update = True
android.build_tools_version = 35.0.0
[buildozer]
log_level = 2
warn_on_root = 1
