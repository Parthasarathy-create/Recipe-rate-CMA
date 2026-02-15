

var = ['p','a','r','t','h','a']
count={}
for i in var:
    if i in count:
        count[i]+=1
    else:
        count[i]= 1
print (count)
for key in count:
    print (key, 'appears',count[key],'times')