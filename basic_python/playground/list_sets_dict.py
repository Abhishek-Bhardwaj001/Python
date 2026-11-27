# Find the second-largest unique element in a list.

def sec_largest(lst):
    out_lst = []
    for i in lst:
        if i in out_lst:
            continue
        else:
            out_lst.append(i)
        print(out_lst)
    return sorted(out_lst,reverse=True)[1]

# print(sec_largest([1,32,12,32,45]))
def dedup_lst(lst):
    out_lst = []
    for i in lst:
        if i in out_lst:
            continue
        else:
            out_lst.append(i)
    return out_lst
# print(dedup_lst(['w','q','w','l','p','q']))

# Find common elements between two lists.
def find_common(lst1,lst2):
    common_elements = [i for i in lst1 if i in lst2]
    return common_elements

# print(find_common([2,3,1,4,4],[3,2,4]))

def missing(lst):
    out_lst=[]
    for i in range(1,max(lst)):
        if i in lst:
            continue
        else:
            out_lst.append(i)
    return out_lst

# print(missing([10,5,3,4,1]))

# Move all zeros to the end of a list without changing the order of other elements

def get_zeros(lst):
    out_lst = []
    cntr=0
    for i in lst:
        if i!=0:
            out_lst.append(i)
        else:
            cntr +=1
    for i in range(cntr):
        out_lst.append(0) 
    return out_lst
print(get_zeros([1,2,0,0,3,1,3,0,5,4,6]))

# Find the frequency of every character in a string.
def count_freq(str_inp):
    map = {}
    for i in str_inp:
        if i in map:
            map[i]+=1
        else:
            map[i]=1
    return map

# print(count_freq("wwqqrc"))

# Two Strings are anagram of each other
def anagram(str1,str2):
    if sorted(str1)==sorted(str2):
        return True
    else:
        return False

# print(anagram('listen',"salten"))

# First non repeative String Character
def norepeat(str_inp):
    map = {}
    for i in str_inp:
        if i in map:
            map[i]+=1
        else:
            map[i]=1
    for key in map:
        if map[key]==1:
            return key
        else:
            continue
# print(norepeat("wwewrq"))

# Find the longest word in a sentence.

def max_char(str_inp):
    map = {}
    for i in str_inp.split(" "):
        map[i]=len(i)
    for key in map:
        if map[key]==max(map.values()):
            return key
# print(max_char("I Will Not stop before i make it"))
# Reverse every individual word in a sentence.
def reverse(str_inp):
    rev_sent=""
    for ind_word in str_inp.split(" "):
        print(ind_word)
        rev_sent = rev_sent + " " +ind_word[::-1]
    return rev_sent
# print(reverse("Hello World"))

def consecutive(sorted_lst):
    # sorted_lst = sorted(lst)
    max_seq =1
    highest_seq=1
    for i in range(len(sorted_lst)):
        if sorted_lst[i]==sorted_lst[i-1]:
            continue
        if sorted_lst[i]==sorted_lst[i-1]+1:
            highest_seq+=1
        else:
            highest_seq =1
        max_seq = max(highest_seq,max_seq)
    return max_seq

# print(consecutive([2,1,4,3,1,2,20,10,11,12]))