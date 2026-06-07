import sys
import os

# 将项目根目录加入 sys.path，使 tests/ 能 import server 和 tools
sys.path.insert(0, os.path.dirname(__file__))
