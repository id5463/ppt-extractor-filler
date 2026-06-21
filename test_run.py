import sys
import io

# 模拟输入序列
inputs = [
    'test_template.pptx',  # 模板路径
    'n',                   # 是否重新扫描 (n)
    '测试演示',            # 主题
    '1',                   # 语言选择 1=中文
    '1',                   # 大纲来源 1=本地Markdown
    'outline.md',          # Markdown文件路径
    'test_output.pptx'     # 输出文件名
]

input_iterator = iter(inputs)
original_input = __builtins__.input
def mock_input(prompt=''):
    # 打印提示以便调试
    print(prompt, end='')
    val = next(input_iterator)
    print(val)
    return val

__builtins__.input = mock_input

# 导入并运行main
import main
main.main()

# 恢复
__builtins__.input = original_input