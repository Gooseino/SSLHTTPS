import ssl, socket, json, http.client
host = 'ssl-https-lab-261203.infinityfreeapp.com'
ctx = ssl.create_default_context()
with socket.create_connection((host,443), timeout=20) as raw:
    with ctx.wrap_socket(raw, server_hostname=host) as tls:
        cert=tls.getpeercert()
        result={'domain':host, 'tls':tls.version(), 'cipher':tls.cipher(), 'certificate':cert, 'hostname_and_chain_validated':True}
        print(json.dumps(result,ensure_ascii=False,indent=2))
        open('ssl-demo/tls-check.json','w',encoding='utf-8').write(json.dumps(result,ensure_ascii=False,indent=2))
for scheme in ('https','http'):
    try:
        conn=http.client.HTTPSConnection(host,timeout=15,context=ctx) if scheme=='https' else http.client.HTTPConnection(host,timeout=15)
        conn.request('GET','/',headers={'User-Agent':'Mozilla/5.0'})
        response=conn.getresponse()
        print(scheme.upper(),response.status,response.reason, 'location:',response.getheader('Location'), 'content type:',response.getheader('Content-Type'))
        conn.close()
    except Exception as e:
        print(scheme.upper(),type(e).__name__,e)
