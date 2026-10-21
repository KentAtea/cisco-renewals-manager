import os, signal, time
n=0
for pid in filter(str.isdigit, os.listdir('/proc')):
    try: argv=open(f'/proc/{pid}/cmdline','rb').read().split(b'\0')
    except OSError: continue
    # v1.24.0: genkend både 'python' og 'python3' (før blev en server startet med 'python app.py' ikke stoppet)
    if len(argv)>=2 and os.path.basename(argv[0]).startswith(b'python') and argv[1].endswith(b'app.py'):
        os.kill(int(pid), signal.SIGTERM); n+=1
time.sleep(1); print('stoppede',n,'testserver(e)')
