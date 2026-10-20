import os, signal, time
n=0
for pid in filter(str.isdigit, os.listdir('/proc')):
    try: argv=open(f'/proc/{pid}/cmdline','rb').read().split(b'\0')
    except OSError: continue
    if len(argv)>=2 and argv[0].endswith(b'python3') and argv[1].endswith(b'app.py'):
        os.kill(int(pid), signal.SIGTERM); n+=1
time.sleep(1); print('stoppede',n,'testserver(e)')
