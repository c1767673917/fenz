#!/bin/bash
# 人员抽奖分组系统启动脚本

cd "$(dirname "$0")"

# 检查是否安装了依赖
if ! python3 -c "import flask" 2>/dev/null; then
    echo "正在安装依赖..."
    pip3 install -r requirements.txt
fi

# 创建示例Excel文件（如果不存在）
if [ ! -f "人员.xlsx" ]; then
    echo "正在创建示例人员文件..."
    python3 create_sample_excel.py
fi

echo ""
echo "=================================================="
echo "      人员抽奖随机分组系统"
echo "=================================================="
echo ""
echo "  管理页面: http://localhost:5001"
echo "  用户加入: http://localhost:5001/join"
echo ""
echo "=================================================="
echo ""

python3 app.py
