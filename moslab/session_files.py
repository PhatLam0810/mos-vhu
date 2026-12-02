"""Immutable exam starters and per-attempt working copies.

A fresh attempt MUST have a fresh directory and a fresh copy of the starter.
Never open or write the catalog's master source directly.
"""
from pathlib import Path
import shutil, secrets, datetime, hashlib, os


def digest(path):
    h=hashlib.sha256()
    with Path(path).open('rb') as stream:
        for block in iter(lambda:stream.read(1024*1024),b''):h.update(block)
    return h.hexdigest()


def create_attempt_directory(data_dir, student_id, pack_id):
    import re
    sid=re.sub(r'[^\w.-]+','_',str(student_id))[:35] or 'student'
    root=Path(data_dir)/sid
    root.mkdir(parents=True,exist_ok=True)
    # ns precision + random nonce + exclusive mkdir to remove the same-second collision.
    for _ in range(10):
        label=datetime.datetime.now().strftime('%Y%m%d_%H%M%S_%f')+'_'+pack_id+'_'+secrets.token_hex(5)
        path=root/label
        try:path.mkdir(exist_ok=False);return path
        except FileExistsError:continue
    raise RuntimeError('Cannot allocate a unique student attempt')


def fresh_project_copy(master_path, target_path, expected_sha256=None):
    master=Path(master_path).resolve()
    target=Path(target_path).resolve()
    if master==target:raise ValueError('Refusing to overwrite master starter')
    if not master.is_file():raise FileNotFoundError(master)
    if expected_sha256 and digest(master)!=expected_sha256:
        raise ValueError('Starter hash mismatch: project template was altered')
    target.parent.mkdir(parents=True,exist_ok=True)
    temp=target.parent/(target.name+'.new_'+secrets.token_hex(5))
    try:
        shutil.copy2(master,temp)
        if digest(master)!=digest(temp):raise IOError('Failed to clone starter cleanly')
        os.replace(temp,target)
    finally:
        temp.unlink(missing_ok=True)
    return target
