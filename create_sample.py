#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import pandas as pd

# 创建示例问题数据
data = {
    '题目': [
        'Python的主要特点是什么？',
        '如何使用pandas读取Excel文件？',
        'playwright和selenium的区别是什么？',
        '如何在Python中实现异常处理？',
        '什么是面向对象编程？'
    ]
}

# 创建DataFrame
df = pd.DataFrame(data)

# 保存为Excel文件
df.to_excel('sample_questions.xlsx', index=False, engine='openpyxl')
print('示例Excel文件已成功创建！')