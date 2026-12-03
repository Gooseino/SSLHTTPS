import ftplib
import getpass
import hashlib
import io
import pathlib
import ssl
import sys

BASE = pathlib.Path(__file__).resolve().parent / 'ssl-demo'
USER = 'if0_43605947'
HOST = 'ftpupload.net'
f = ftplib.FTP_TLS(context=ssl.create_default_context(), timeout=30)
try:
    print('Connecting to InfinityFree using verified FTPS...', flush=True)
    password = getpass.getpass('FTP password: ') if sys.stdin.isatty() else sys.stdin.readline().strip()
    f.connect(HOST, 21)
    f.login(USER, password)
    del password
    f.prot_p()
    print('Authenticated successfully.')
    print('Root directory entries:', f.nlst())
    f.cwd('htdocs')
    print('htdocs directory entries:', f.nlst())
    for name in ['index.html', '.htaccess']:
        contents = (BASE / name).read_bytes()
        if name == '.htaccess':
            old = io.BytesIO()
            try:
                f.retrbinary('RETR ' + name, old.write)
                previous = old.getvalue()
                if contents.strip() not in previous:
                    contents = previous.rstrip() + b'\n\n' + contents
                else:
                    contents = previous
            except ftplib.error_perm as e:
                if not str(e).startswith('550'):
                    raise
        f.storbinary('STOR ' + name, io.BytesIO(contents))
        check = io.BytesIO()
        f.retrbinary('RETR ' + name, check.write)
        if check.getvalue() != contents:
            raise RuntimeError('File verification mismatch for ' + name)
        print('Uploaded and verified', name, len(contents), 'bytes', hashlib.sha256(contents).hexdigest())
    print('SUCCESS: files published to /htdocs')
    f.quit()
except Exception as e:
    print('ERROR:', type(e).__name__, e)
    sys.exit(1)
