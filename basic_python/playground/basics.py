# Find the largest of three numbers without using max()
def ismax(lst):
    sort_lst = sorted(lst,reverse=True)
    return sort_lst[0]
lst_input = [2,3,1]

# print(ismax(lst_input))

# Check whether a number is prime.
def isprime(number):
    if number%2==0 or number %3==0:
        return False
    else:
        return True

# print(isprime(5))
# Print all prime numbers between 1 and N
def p_prime(lst:list):
    output = []
    for i in lst:
        if isprime(i):
            output.append(i)
        else:
            continue
    return output
    
pr_lst = [i for i in range(1,20)]
# print(p_prime(pr_lst))

# Reverse an integer without converting it into a string.
def reverse_int(num):
    rev = 0
    while num>0:
        digit = num%10
        rev = (rev*10)+digit
        num = num//10
    return rev
# print(reverse_int(1234))

# Check whether if it is a palindrome.
def palandrom(str_inp):
    if isinstance(str_inp,str) and str_inp == str_inp[::-1]:
        return "Str Palandrom"
    elif isinstance(str_inp,int) and str_inp==reverse_int(str_inp):
        return "Integer Palandrom"
    else:
        return False
# print(palandrom(1221))

def digit_sum(input_value):
    sum_value=0
    lst = [int(i) for i in str(input_value)]
    for digit in lst:
        sum_value+=digit
    return sum_value
# Method 2
def sum_sum(num):
    sum_value = 0
    while num>0:
        digit = num%10
        sum_value +=digit
        num = num//10
    return sum_value

# print(sum_sum(2432))

# Find the factorial of a number using a loop.
def num_factorial(num):
    multi=1
    for i in range(1,num+1):
        multi*=i
    return multi
print(num_factorial(10))

def fibonacci(n):
    a = 0
    b = 1

    for i in range(n):
        print(a)

        a, b = b, a + b

fibonacci(10)