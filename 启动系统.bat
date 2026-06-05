@echo off
echo 正在启动地质灾害危险性评估规范辅助系统...
python -m streamlit run app.py --server.headless false --browser.gatherUsageStats false
pause
