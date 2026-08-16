# -*- coding: utf-8 -*-
"""pytest 根配置：把项目根目录加进 sys.path，方便测试直接 import make_template。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
