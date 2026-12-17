from math import *

def f(x):
    return 3*cos(x)/(2*x + 1.7)

a = 0
b = 1
n = 10
h = (b - a)/n

s = 0
for i in range(n):
    xi = a + i*h
    s += f(xi + h/2 - h/(2*sqrt(3))) + f(xi + h/2 + h/(2*sqrt(3)))
I_G = h/2*s

I = 1.0149521      # значение из SMath
print("I_G =", round(I_G, 7))
print("I   =", I)
print("Абсолютная погрешность =", format(abs(I_G - I), ".8f"))
print("Относительная погрешность =", format(abs(I_G - I)/abs(I), ".8f"))
