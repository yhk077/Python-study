import torch
# 创建一个在 CPU 上的张量
x = torch.rand(3, 3)
print(x)

# 如果 GPU 可用，尝试创建一个 GPU 张量
if torch.cuda.is_available():
    y = torch.rand(3, 3).cuda()
    print(y)
    # 测试 GPU 加法
    print(y + y)
    print(torch.cuda.is_available())
print(torch.version.cuda)