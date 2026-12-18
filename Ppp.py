def f(n):
    s = bin(n)[2:]
    s += str(s.count('1') % 2)
    s += str(s.count('1') % 2)
    return int(s, 2)

# Проверка на примере из условия: для N = 13 должно вывести 54
# print(f(13))

for n in range(1, 1000):
    if f(n) > 154:
        print(n)
        break
