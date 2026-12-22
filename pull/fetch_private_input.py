"""Fetch an exact named private build input using the existing Drive grant."""
import hashlib
import json
import os
from pathlib import Path
import re
import sys
import urllib.request

TOKEN_URL = 'https://lwoysbznsqjebkwpwjvb.supabase.co/functions/v1/kfg-pull?token=1'
INPUTS = {
    'template': ('KFG_WBR_TEMPLATE_FILE_ID', '4b6e6097d7e6ee0b730c040264cc9c4e96bdb42cca5340bf231b7ad53fa29bc1', 3_100_000),
    'reference': ('KFG_REFERENCE_FILE_ID', 'd94f4c7ebb0e8a7e878280c18bd58c22f999b89e2fea00be1b9e00117162661f', 65_536),
}


def fetch(kind, dest):
    env, expected, limit = INPUTS[kind]
    file_id = os.environ[env]
    if not re.fullmatch(r'[0-9A-Za-z_-]{10,150}', file_id):
        raise ValueError('invalid Drive identifier')
    token_req = urllib.request.Request(TOKEN_URL, headers={'x-kfg-key': os.environ['KFG_TRIGGER_KEY']})
    with urllib.request.urlopen(token_req, timeout=60) as r:
        token = json.load(r)['access_token']
    url = f'https://www.googleapis.com/drive/v3/files/{file_id}?alt=media'
    file_req = urllib.request.Request(url, headers={'Authorization': 'Bearer ' + token})
    with urllib.request.urlopen(file_req, timeout=90) as r:
        data = r.read(limit + 1)
    if len(data) > limit or hashlib.sha256(data).hexdigest() != expected:
        raise ValueError('private input did not match the locked revision')
    dest.write_bytes(data)


if __name__ == '__main__':
    try:
        kind, path = sys.argv[1:]
        fetch(kind, Path(path))
    except Exception:
        raise SystemExit('Private build input could not be verified; publication stopped.') from None
    print('Private build input verified.')
