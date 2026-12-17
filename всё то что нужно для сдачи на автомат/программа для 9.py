# Практическая работа № 9, вариант 5
# y' = y/x + x, y(1) = 2, [1; 2], h = 0,1 (метод Эйлера)

def f(x, y):
    return y / x + x

x, y = 1.0, 2.0
b, h = 2.0, 0.1
n = round((b - x) / h)

print(" i    x_i      y_i")
for i in range(n + 1):
    print(f"{i:2d}  {x:4.1f}  {y:9.4f}")
    y = y + h * f(x, y)
    x = x + h
