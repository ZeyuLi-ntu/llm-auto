"""One durable journal and bounded recovery policy for local workflow stages."""
import json
from contextlib import contextmanager
import os
from pathlib import Path
import re
import sqlite3
import subprocess
import time
import queue
import threading
from datetime import datetime,timezone
from .common import save
from .network_retry import transient
from .office_dialog_guard import OfficeActivationGuard

def reason(error):
    text=str(error)
    if 'TASK_RECOVERY_EXHAUSTED' in text or 'CAPTURE_REQUIRES_REVIEW' in text:return None
    if 'OFFICE_ACTIVATION_BLOCKED' in text:return None
    if 'TASK_WORKER_TIMEOUT' in text:return 'worker_timeout'
    # Data validation failures are never repaired by blindly rerunning a model.
    if re.search(r'证据被修改|证据.*校验失败|hash mismatch|Source evidence modified|内容定位不唯一|字段不匹配',text,re.I):return None
    if re.search(r'无法连接本地Ollama|本地Ollama.*(?:超时|HTTP (?:500|502|503|504))|model.*(?:timed out|connection)',text,re.I):return 'local_model'
    if re.search(r'0x80010001|RPC_E_CALL_REJECTED|0x8001010A|RPC_E_SERVERCALL_RETRYLATER|0x800AC472',text,re.I):return 'excel_busy'
    if transient(error):return 'network'
    if '官网持续变化' in text:return 'source_changing'
    return None

class CommandFailed(RuntimeError):
    pass

def command_error(label,path,start=0):
    with Path(path).open('rb') as f:f.seek(start);tail=f.read().decode('utf8','replace')[-18000:]
    return CommandFailed(label+'失败：'+tail+'\n日志：'+str(path))

def _stop_child_tree(process):
    if process.poll() is not None:return
    if os.name=='nt':
        try:subprocess.run(['taskkill','/PID',str(process.pid),'/T','/F'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,timeout=20)
        except (OSError,subprocess.TimeoutExpired):pass
    if process.poll() is None:process.kill()
    process.wait(timeout=20)

def execute(cmd,*,cwd,env,log_path,allowed=(0,),idle_timeout=None):
    # The outer runner watches for this exact Office dialog throughout each
    # child stage, including native style checks after Excel generation.
    if os.name=='nt' and env.get('RATE_OFFICE_DIALOG_GUARD')!='1':
        guard_log=Path(log_path).parent/'office-activation-guard.log'
        child_env=dict(env,RATE_OFFICE_DIALOG_GUARD='1',RATE_OFFICE_DIALOG_GUARD_LOG=str(guard_log))
        with OfficeActivationGuard(guard_log):
            return _execute_unguarded(cmd,cwd=cwd,env=child_env,log_path=log_path,allowed=allowed,idle_timeout=idle_timeout)
    return _execute_unguarded(cmd,cwd=cwd,env=env,log_path=log_path,allowed=allowed,idle_timeout=idle_timeout)

def _execute_unguarded(cmd,*,cwd,env,log_path,allowed=(0,),idle_timeout=None):
    if idle_timeout is None:
        idle_timeout=600 if any(str(x).startswith(('scripts.capture_','scripts.probe_')) for x in cmd) else 1800
    log_path=Path(log_path);log_path.parent.mkdir(parents=True,exist_ok=True)
    start=log_path.stat().st_size if log_path.exists() else 0
    with log_path.open('a',encoding='utf8') as log:
        with subprocess.Popen(list(map(str,cmd)),cwd=cwd,env=env,stdout=subprocess.PIPE,stderr=subprocess.STDOUT,text=True,encoding='utf8',errors='replace') as process:
            output=queue.Queue()
            def read_output():
                try:
                    for line in process.stdout:output.put(line)
                finally:output.put(None)
            reader=threading.Thread(target=read_output,daemon=True);reader.start()
            try:
                while True:
                    try:line=output.get(timeout=idle_timeout)
                    except queue.Empty:
                        _stop_child_tree(process)
                        raise CommandFailed(f'TASK_WORKER_TIMEOUT：子任务连续 {idle_timeout} 秒无进展，已结束本次尝试；保存的证据将用于自动续跑。日志：{log_path}')
                    if line is None:break
                    log.write(line);log.flush();print(line.rstrip(),flush=True)
                try:code=process.wait(timeout=idle_timeout)
                except subprocess.TimeoutExpired:
                    _stop_child_tree(process);raise CommandFailed('TASK_WORKER_TIMEOUT：子任务关闭输出后未退出，已结束本次尝试。')
            finally:reader.join(timeout=5)
    if code not in allowed:raise command_error(log_path.stem,log_path,start)
    return code

class Journal:
    def __init__(self,work):
        self.work=Path(work);self.work.mkdir(parents=True,exist_ok=True)
        self.db=Path(os.environ.get('RATE_TASK_DB',self.work/'tasks.sqlite3'))
        self.db.parent.mkdir(parents=True,exist_ok=True)
        with self.connect() as db:
            db.execute('CREATE TABLE IF NOT EXISTS tasks (id TEXT PRIMARY KEY, status TEXT NOT NULL, attempts INTEGER NOT NULL, error TEXT, next_at REAL, updated TEXT NOT NULL)')
            db.execute('CREATE TABLE IF NOT EXISTS events (seq INTEGER PRIMARY KEY, task TEXT, status TEXT, detail TEXT, at TEXT)')
    @contextmanager
    def connect(self):
        db=sqlite3.connect(self.db,timeout=30)
        try:
            db.execute('PRAGMA synchronous=FULL')
            with db:yield db
        finally:db.close()
    def identity(self,key):return str(self.work.resolve())+'::'+key
    def record(self,key,status,detail='',next_at=None):
        name=self.identity(key);now=datetime.now(timezone.utc).isoformat()
        with self.connect() as db:
            db.execute('INSERT INTO tasks VALUES (?,?,0,?,?,?) ON CONFLICT(id) DO UPDATE SET status=excluded.status,error=excluded.error,next_at=excluded.next_at,updated=excluded.updated',(name,status,detail,next_at,now))
            if status=='running':db.execute('UPDATE tasks SET attempts=attempts+1 WHERE id=?',(name,))
            db.execute('INSERT INTO events(task,status,detail,at) VALUES (?,?,?,?)',(name,status,detail,now))
    def wait(self,seconds,sleep=time.sleep):
        # Visible heartbeat; the worker remains interruptible during long outages.
        while seconds>0:
            delay=min(seconds,30);sleep(delay);seconds-=delay
            if seconds:print(f'正在等待恢复，{int(seconds)} 秒后重试。',flush=True)
    def run(self,key,operation,*,completed=False,recover_model=None,delays=None,sleep=time.sleep):
        if completed:
            self.record(key,'reused');return
        delays=tuple(delays if delays is not None else (15,30,60,120,180))
        with self.connect() as db:old=db.execute('SELECT status,next_at FROM tasks WHERE id=?',(self.identity(key),)).fetchone()
        if old and old[0]=='running':self.record(key,'interrupted','上次进程在本步骤中断；使用该步骤的保存进度恢复')
        if old and old[0]=='waiting' and old[1]:self.wait(max(0,min(old[1]-time.time(),180)),sleep)
        for attempt in range(len(delays)+1):
            self.record(key,'running')
            try:
                value=operation()
            except Exception as exc:
                why=reason(exc)
                if why is None or attempt==len(delays) or (why=='excel_busy' and attempt>=2):
                    self.record(key,'failed',str(exc))
                    if why:raise CommandFailed('TASK_RECOVERY_EXHAUSTED：自动恢复已达上限，已保存进度。'+str(exc)) from exc
                    raise
                delay=delays[attempt]
                self.record(key,'waiting',json.dumps(dict(reason=why,error=str(exc)),ensure_ascii=False),time.time()+delay)
                print(f'{key} 暂时失败（{why}），已保存进度，{delay} 秒后自动继续。',flush=True)
                self.wait(delay,sleep)
                if why=='local_model' and recover_model:
                    try:recover_model()
                    except Exception as startup:self.record(key,'model_restart_failed',str(startup))
            else:
                self.record(key,'complete');return value
    def summary(self):
        with self.connect() as db:
            tasks=[dict(zip(['task','status','attempts','error','next_at','updated'],r)) for r in db.execute('SELECT * FROM tasks ORDER BY id')]
            events=[dict(zip(['task','status','detail','at'],r)) for r in db.execute('SELECT task,status,detail,at FROM events ORDER BY seq')]
        return dict(tasks=tasks,events=events,automatic_retries=sum(e['status']=='waiting' for e in events),interrupted_steps=sum(e['status']=='interrupted' for e in events))

def stage(journal,state,manifest,key,fn,*,recover_model=None):
    def operation():
        state.update(stage=key,status='running');state.pop('error',None);save(manifest,state)
        value=fn()
        if key not in state['completed']:state['completed'].append(key)
        save(manifest,state);return value
    return journal.run(key,operation,completed=key in state['completed'],recover_model=recover_model)
