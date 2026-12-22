import sys
t=open(sys.argv[1],encoding='utf8').read(); c=open(sys.argv[2]).read()
open(sys.argv[3],'w',encoding='utf8').write(t.replace('/*CSV*/',c))
