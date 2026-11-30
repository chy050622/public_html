import http.server, socketserver, sys, os
os.chdir(sys.argv[2])
class H(http.server.SimpleHTTPRequestHandler):
    def log_message(self,*a): pass
    def guess_type(self,p):
        if p.endswith('.mjs'): return 'text/javascript'
        return super().guess_type(p)
socketserver.TCPServer.allow_reuse_address=True
socketserver.TCPServer(('127.0.0.1',int(sys.argv[1])),H).serve_forever()
