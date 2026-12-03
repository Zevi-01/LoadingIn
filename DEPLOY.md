# =================================================================
# 一键 Git 上传 + Streamlit 部署指引
# =================================================================

# 1) 在 GitHub 上创建一个空仓库 (不要勾选 README / .gitignore / License)
#    例如命名为  outbound-truck-optimizer
#    得到地址如:  https://github.com/你的用户名/outbound-truck-optimizer.git

# 2) 用 Git Bash 或 SourceTree 执行下面命令:

cd "c:\Users\QXI029\OneDrive - Maersk Group\桌面\工作\work\temp_20261130_01"

git init
git add app.py outbound_truck_optimizer.py requirements.txt .gitignore README.md
git commit -m "feat: 出仓排车优化器 v4 —— 最低总成本Q + Streamlit UI"
git branch -M main
git remote add origin https://github.com/你的用户名/outbound-truck-optimizer.git
git push -u origin main

# =================================================================
# 3) Streamlit Community Cloud 部署 (30秒完成, 免费)
# =================================================================
# 浏览器打开: https://share.streamlit.io
#   - Sign in with GitHub
#   - My apps → New app
#   - Repository: 选刚 push 的那个
#   - Branch:  main
#   - Main file path:  app.py
#   - Domain: 可自定义, 如  outbound-truck-optimizer.streamlit.app
#   - Advanced settings: Python 3.12  (Streamlit 会自动装 requirements.txt)
#   - Deploy!
#
# 部署完成后得到一个公网链接, 任何人都能上传 Excel 用
# =================================================================
