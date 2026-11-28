import os, sys, json, re, hashlib, socket, threading, time, urllib.parse, urllib.request
from http.server import SimpleHTTPRequestHandler
from socketserver import ThreadingTCPServer

PORT = 8080
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CUSTOM_UPLOADS_DIR = os.path.join(BASE_DIR, 'Brother Wedding Music', 'Custom Uploads')
os.makedirs(CUSTOM_UPLOADS_DIR, exist_ok=True)

CUSTOM_SONGS_FILE = os.path.join(BASE_DIR, 'custom_songs.json')
OVERRIDES_FILE = os.path.join(BASE_DIR, 'song_overrides.json')
DELETED_SONGS_FILE = os.path.join(BASE_DIR, 'deleted_songs.json')

def load_json(filepath, default):
    if os.path.exists(filepath):
        try:
            with open(filepath, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            return default
    return default

def save_json(filepath, data):
    try:
        with open(filepath, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
    except Exception as e:
        sys.stderr.write(f"Error saving {filepath}: {e}\n")

# Global DJ in-memory state
dj_state = {
    "current_song_id": 1,
    "is_playing": False,
    "current_time": 0,
    "duration": 0,
    "volume": 1.0,
    "is_ducked": False,
    "bass_boost": False,
    "repeat_mode": "off",
    "is_shuffle": False,
    "queue": [],
    "intro_skip": 5,
    "tempo": 1.0,
    "playback_mode": "remote", # 'remote' vs 'direct'
    "is_emergency_stopped": False,
    "is_muted": False,
    "last_update": time.time()
}

# Crowd requests
crowd_requests = []
request_id_counter = 1

# YouTube Search Cache
yt_search_cache = {}

def search_youtube_first_id(query):
    """Searches YouTube and returns the first matching video ID in real-time."""
    q_norm = query.strip().lower()
    if q_norm in yt_search_cache:
        return yt_search_cache[q_norm]

    search_term = query if any(w in q_norm for w in ['song', 'music', 'official', 'remix', 'video']) else f"{query} official song"
    url = "https://www.youtube.com/results?search_query=" + urllib.parse.quote(search_term)
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"})
    try:
        with urllib.request.urlopen(req, timeout=6) as response:
            content = response.read().decode("utf-8", errors="ignore")
            video_ids = re.findall(r'"videoId":"([a-zA-Z0-9_-]{11})"', content)
            if video_ids:
                vid = video_ids[0]
                yt_search_cache[q_norm] = vid
                return vid
    except Exception as e:
        sys.stderr.write(f"YouTube search error for {query}: {e}\n")
    return None

# Active SSE client queues
sse_clients = set()
sse_lock = threading.Lock()

def broadcast_event(event_type, data):
    """Broadcasts a JSON event to all connected SSE clients."""
    payload = f"event: {event_type}\ndata: {json.dumps(data)}\n\n"
    with sse_lock:
        dead_clients = set()
        for q in sse_clients:
            try:
                q.put_nowait(payload)
            except Exception:
                dead_clients.add(q)
        for dead in dead_clients:
            sse_clients.discard(dead)

def get_local_ip():
    """Detects active local Wi-Fi or LAN IPv4 address."""
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(('10.255.255.255', 1))
        ip = s.getsockname()[0]
    except Exception:
        try:
            ip = socket.gethostbyname(socket.gethostname())
        except Exception:
            ip = '127.0.0.1'
    finally:
        s.close()
    return ip

class WeddingDJRequestHandler(SimpleHTTPRequestHandler):
    """
    Advanced HTTP Request Handler for Wedding DJ Console:
    - Full HTTP 206 Partial Content (Range requests) for flawless audio scrubbing on iOS Safari and Chrome.
    - Server-Sent Events (SSE) stream at /api/events for real-time mobile sync.
    - REST API for mobile remote control, song management, file uploads, and guest requests.
    """

    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=BASE_DIR, **kwargs)

    def log_message(self, format, *args):
        path = getattr(self, 'path', '')
        if '/api/' in path:
            sys.stderr.write(f"[{time.strftime('%H:%M:%S')}] API {format % args}\n")
        elif not any(path.endswith(ext) for ext in ['.webm', '.m4a', '.mp3', '.png', '.jpg', '.css', '.js']):
            sys.stderr.write(f"[{time.strftime('%H:%M:%S')}] {format % args}\n")

    def end_headers(self):
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS, DELETE, PUT')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type, Range, X-Requested-With')
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(200)
        self.end_headers()

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        # 1. API: Server-Sent Events (SSE)
        if path == '/api/events':
            self.handle_sse()
            return

        # 2. API: Current DJ State
        if path == '/api/state':
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(json.dumps(dj_state).encode('utf-8'))
            return

        # 3. API: Song Management - Get Custom Songs & Overrides
        if path == '/api/songs':
            custom = load_json(CUSTOM_SONGS_FILE, [])
            overrides = load_json(OVERRIDES_FILE, {})
            deleted = load_json(DELETED_SONGS_FILE, [])
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(json.dumps({
                "status": "ok",
                "custom_songs": custom,
                "overrides": overrides,
                "deleted_ids": deleted
            }).encode('utf-8'))
            return

        # 4. API: Storage Stats & Duplicates Analysis
        if path == '/api/stats':
            custom = load_json(CUSTOM_SONGS_FILE, [])
            deleted = load_json(DELETED_SONGS_FILE, [])
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(json.dumps({
                "status": "ok",
                "custom_count": len(custom),
                "deleted_count": len(deleted),
                "server_time": time.time()
            }).encode('utf-8'))
            return

        # 5. API: List Crowd Requests
        if path == '/api/requests':
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(json.dumps({"requests": crowd_requests}).encode('utf-8'))
            return

        # 6. API: Local IP info
        if path == '/api/ip':
            local_ip = get_local_ip()
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.end_headers()
            self.wfile.write(json.dumps({
                "local_ip": local_ip,
                "port": PORT,
                "laptop_url": f"http://localhost:{PORT}",
                "mobile_url": f"http://{local_ip}:{PORT}"
            }).encode('utf-8'))
            return

        # Favicon handler
        if path == '/favicon.ico':
            self.send_response(200)
            self.send_header('Content-Type', 'image/svg+xml')
            self.send_header('Cache-Control', 'max-age=86400')
            self.end_headers()
            self.wfile.write("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100'><text y='.9em' font-size='90'>👑</text></svg>".encode('utf-8'))
            return

        # 7. API: YouTube Instant Search
        if path == '/api/search_yt':
            query_params = urllib.parse.parse_qs(parsed.query)
            q = query_params.get('q', [''])[0].strip()
            if not q:
                self.send_error(400, "Missing query")
                return

            vid = search_youtube_first_id(q)
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.send_header('Cache-Control', 'max-age=3600')
            self.end_headers()
            if vid:
                self.wfile.write(json.dumps({"status": "ok", "videoId": vid, "query": q}).encode('utf-8'))
            else:
                self.wfile.write(json.dumps({"status": "not_found", "query": q}).encode('utf-8'))
            return

        # Default static files with HTTP Range Request Support
        self.serve_file_with_range()

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        content_len = int(self.headers.get('Content-Length', 0))
        body_bytes = self.rfile.read(content_len) if content_len > 0 else b'{}'
        
        try:
            data = json.loads(body_bytes.decode('utf-8')) if body_bytes else {}
        except Exception:
            data = {}

        # 1. Control Action (from Pocket Remote or Master Console)
        if path == '/api/control':
            action = data.get('action')
            if not action:
                self.send_error(400, "Missing action")
                return

            # Apply state changes
            if action == 'play':
                dj_state['is_playing'] = True
                dj_state['is_emergency_stopped'] = False
            elif action == 'pause':
                dj_state['is_playing'] = False
            elif action == 'toggle':
                dj_state['is_playing'] = not dj_state['is_playing']
            elif action in ['kill', 'emergency_stop']:
                dj_state['is_playing'] = False
                dj_state['volume'] = 0.0
                dj_state['is_emergency_stopped'] = True
            elif action == 'mute':
                dj_state['is_muted'] = not dj_state.get('is_muted', False)
            elif action == 'volume':
                dj_state['volume'] = float(data.get('value', 1.0))
                dj_state['is_muted'] = False
            elif action == 'duck':
                dj_state['is_ducked'] = bool(data.get('value', False))
            elif action == 'duck_toggle':
                dj_state['is_ducked'] = not dj_state['is_ducked']
            elif action == 'bass_boost':
                dj_state['bass_boost'] = bool(data.get('value', not dj_state['bass_boost']))
            elif action == 'intro_skip':
                dj_state['intro_skip'] = int(data.get('seconds', 5))
            elif action == 'tempo':
                dj_state['tempo'] = float(data.get('speed', 1.0))
            elif action == 'playback_mode':
                dj_state['playback_mode'] = data.get('mode', 'remote')
            elif action == 'play_song':
                dj_state['current_song_id'] = int(data.get('song_id', 1))
                dj_state['is_playing'] = True
                dj_state['is_emergency_stopped'] = False
                dj_state['current_time'] = 0
            elif action == 'queue_add':
                s_id = int(data.get('song_id', 0))
                if s_id and s_id not in dj_state['queue']:
                    dj_state['queue'].append(s_id)
            elif action == 'queue_remove':
                s_id = int(data.get('song_id', 0))
                if s_id in dj_state['queue']:
                    dj_state['queue'].remove(s_id)
            elif action == 'queue_clear':
                dj_state['queue'] = []

            dj_state['last_update'] = time.time()
            broadcast_event('control', {"action": action, "payload": data, "state": dj_state})

            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.end_headers()
            self.wfile.write(json.dumps({"status": "ok", "action": action, "state": dj_state}).encode('utf-8'))
            return

        # 2. Master DJ State Sync
        if path == '/api/sync_state':
            dj_state.update(data)
            dj_state['last_update'] = time.time()
            broadcast_event('state_sync', dj_state)
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.end_headers()
            self.wfile.write(json.dumps({"status": "ok"}).encode('utf-8'))
            return

        # 3. Add Custom Song
        if path == '/api/songs':
            custom = load_json(CUSTOM_SONGS_FILE, [])
            # Generate ID starting from 1001 upwards to avoid base 1-508 collisions
            max_id = 1000
            for s in custom:
                if s.get('id', 0) > max_id:
                    max_id = s['id']
            new_id = max_id + 1

            new_song = {
                "id": new_id,
                "title": data.get('title', 'Untitled Custom Track').strip(),
                "artist": data.get('artist', 'Unknown Singer').strip(),
                "movie": data.get('movie', '').strip(),
                "year": data.get('year', time.strftime('%Y')),
                "category": data.get('category', 'Groom Dance Anthems').strip(),
                "language": data.get('language', 'Hindi & Bollywood').strip(),
                "day_key": data.get('day_key', 'day2'),
                "day_name": data.get('day_name', '11 Dec: Mehndi & Sangeet'),
                "function": data.get('function', 'Family Celebration').strip(),
                "filename": data.get('filename', ''),
                "sub_path": data.get('sub_path', ''),
                "root_path": data.get('root_path', ''),
                "stream_url": data.get('stream_url', ''),
                "size_mb": float(data.get('size_mb', 3.5)),
                "sha256": data.get('sha256', ''),
                "added_at": time.strftime('%Y-%m-%d %H:%M:%S')
            }
            custom.append(new_song)
            save_json(CUSTOM_SONGS_FILE, custom)
            broadcast_event('new_song', new_song)

            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.end_headers()
            self.wfile.write(json.dumps({"status": "ok", "song": new_song}).encode('utf-8'))
            return

        # 4. Edit Song Metadata (Works for both base songs and custom songs)
        if path == '/api/songs/edit':
            song_id = str(data.get('id', ''))
            if not song_id:
                self.send_error(400, "Missing song id")
                return

            overrides = load_json(OVERRIDES_FILE, {})
            overrides[song_id] = {
                "title": data.get('title', '').strip(),
                "artist": data.get('artist', '').strip(),
                "movie": data.get('movie', '').strip(),
                "function": data.get('function', '').strip(),
                "language": data.get('language', '').strip(),
                "category": data.get('category', '').strip(),
                "day_key": data.get('day_key', '').strip()
            }
            save_json(OVERRIDES_FILE, overrides)
            broadcast_event('song_updated', {"id": int(song_id), "updates": overrides[song_id]})

            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.end_headers()
            self.wfile.write(json.dumps({"status": "ok", "id": song_id, "updates": overrides[song_id]}).encode('utf-8'))
            return

        # 5. Soft-Remove Song from Library (Preserves physical file!)
        if path == '/api/songs/delete':
            song_id = int(data.get('id', 0))
            if not song_id:
                self.send_error(400, "Missing song id")
                return

            deleted = load_json(DELETED_SONGS_FILE, [])
            if song_id not in deleted:
                deleted.append(song_id)
                save_json(DELETED_SONGS_FILE, deleted)
            broadcast_event('song_deleted', {"id": song_id})

            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.end_headers()
            self.wfile.write(json.dumps({"status": "ok", "id": song_id}).encode('utf-8'))
            return

        # 6. Audio File Upload Handler (Base64 payload or raw binary)
        if path == '/api/upload':
            filename = data.get('filename', f"upload_{int(time.time())}.mp3")
            # Sanitize filename
            clean_name = re.sub(r'[^a-zA-Z0-9_\-\. ]', '_', filename)
            save_path = os.path.join(CUSTOM_UPLOADS_DIR, clean_name)
            
            raw_b64 = data.get('base64', '')
            import base64
            try:
                if raw_b64.startswith('data:'):
                    raw_b64 = raw_b64.split(',', 1)[1]
                file_bytes = base64.b64decode(raw_b64)
                with open(save_path, 'wb') as f:
                    f.write(file_bytes)
                file_size = len(file_bytes)
                file_hash = hashlib.sha256(file_bytes).hexdigest()
                size_mb = round(file_size / (1024 * 1024), 2)

                sub_path = f"Custom Uploads/{clean_name}"
                root_path = f"Brother Wedding Music/Custom Uploads/{clean_name}"

                self.send_response(200)
                self.send_header('Content-Type', 'application/json')
                self.end_headers()
                self.wfile.write(json.dumps({
                    "status": "ok",
                    "filename": clean_name,
                    "sub_path": sub_path,
                    "root_path": root_path,
                    "size_mb": size_mb,
                    "sha256": file_hash
                }).encode('utf-8'))
                return
            except Exception as e:
                self.send_error(500, f"Upload error: {e}")
                return

        # 7. Crowd Request Submission
        if path == '/api/requests':
            global request_id_counter
            song_id = data.get('song_id')
            guest_name = data.get('guest_name', 'Wedding Guest').strip() or 'Wedding Guest'
            note = data.get('note', '').strip()
            song_title = data.get('song_title', f'Song #{song_id}')
            cero = data.get('ceremony', '')

            req_obj = {
                "id": request_id_counter,
                "song_id": song_id,
                "song_title": song_title,
                "guest_name": guest_name,
                "note": note,
                "ceremony": cero,
                "time": time.strftime('%H:%M'),
                "status": "pending"
            }
            request_id_counter += 1
            crowd_requests.append(req_obj)

            if len(crowd_requests) > 50:
                crowd_requests.pop(0)

            broadcast_event('new_request', req_obj)

            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.end_headers()
            self.wfile.write(json.dumps({"status": "ok", "request": req_obj}).encode('utf-8'))
            return

        self.send_error(404, "Endpoint not found")

    def do_DELETE(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path.startswith('/api/requests/'):
            try:
                req_id = int(path.split('/')[-1])
                global crowd_requests
                crowd_requests = [r for r in crowd_requests if r['id'] != req_id]
                broadcast_event('request_removed', {"id": req_id})
                self.send_response(200)
                self.send_header('Content-Type', 'application/json')
                self.end_headers()
                self.wfile.write(json.dumps({"status": "ok"}).encode('utf-8'))
                return
            except Exception as e:
                self.send_error(400, str(e))
                return

        if path.startswith('/api/songs/'):
            try:
                song_id = int(path.split('/')[-1])
                deleted = load_json(DELETED_SONGS_FILE, [])
                if song_id not in deleted:
                    deleted.append(song_id)
                    save_json(DELETED_SONGS_FILE, deleted)
                broadcast_event('song_deleted', {"id": song_id})
                self.send_response(200)
                self.send_header('Content-Type', 'application/json')
                self.end_headers()
                self.wfile.write(json.dumps({"status": "ok", "id": song_id}).encode('utf-8'))
                return
            except Exception as e:
                self.send_error(400, str(e))
                return

        self.send_error(404, "Not found")

    def handle_sse(self):
        """Streams Server-Sent Events to keep mobile remotes & DJ console in lockstep."""
        import queue
        q = queue.Queue(maxsize=100)
        with sse_lock:
            sse_clients.add(q)

        self.send_response(200)
        self.send_header('Content-Type', 'text/event-stream')
        self.send_header('Cache-Control', 'no-cache')
        self.send_header('Connection', 'keep-alive')
        self.end_headers()

        init_payload = f"event: state_sync\ndata: {json.dumps(dj_state)}\n\n"
        try:
            self.wfile.write(init_payload.encode('utf-8'))
            self.wfile.flush()
        except Exception:
            with sse_lock:
                sse_clients.discard(q)
            return

        try:
            while True:
                try:
                    msg = q.get(timeout=20.0)
                    self.wfile.write(msg.encode('utf-8'))
                    self.wfile.flush()
                except queue.Empty:
                    self.wfile.write(b": heartbeat\n\n")
                    self.wfile.flush()
        except (BrokenPipeError, ConnectionResetError, Exception):
            pass
        finally:
            with sse_lock:
                sse_clients.discard(q)

    def serve_file_with_range(self):
        """
        Custom file server that supports HTTP 206 Partial Content (Byte Ranges).
        Crucial for instant scrubbing, audio seek, and mobile Safari/Chrome playback.
        """
        path = self.translate_path(self.path)
        if os.path.isdir(path):
            parts = urllib.parse.urlsplit(self.path)
            if not parts.path.endswith('/'):
                self.send_response(301)
                new_parts = (parts[0], parts[1], parts[2] + '/', parts[3], parts[4])
                new_url = urllib.parse.urlunsplit(new_parts)
                self.send_header("Location", new_url)
                self.end_headers()
                return
            for index in "index.html", "index.htm":
                index_path = os.path.join(path, index)
                if os.path.exists(index_path):
                    path = index_path
                    break
            else:
                return self.list_directory(path)

        ctype = self.guess_type(path)
        try:
            f = open(path, 'rb')
        except OSError:
            self.send_error(404, "File not found")
            return

        range_header = self.headers.get('Range', None)
        if not range_header or not any(path.endswith(ext) for ext in ['.webm', '.m4a', '.mp3', '.ogg', '.wav']):
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            fs = os.fstat(f.fileno())
            self.send_header("Content-Length", str(fs[6]))
            self.send_header("Last-Modified", self.date_time_string(fs.st_mtime))
            self.send_header("Accept-Ranges", "bytes")
            if any(path.endswith(ext) for ext in ['.html', '.js', '.json']):
                self.send_header("Cache-Control", "no-cache, must-revalidate")
            self.end_headers()
            try:
                self.copyfile(f, self.wfile)
            finally:
                f.close()
            return

        try:
            size = os.fstat(f.fileno()).st_size
            range_match = re.match(r'bytes=(\d+)-(\d*)', range_header)
            if not range_match:
                self.send_error(416, "Requested Range Not Satisfiable")
                f.close()
                return

            first_byte = int(range_match.group(1))
            last_byte = int(range_match.group(2)) if range_match.group(2) else size - 1

            if first_byte >= size:
                self.send_error(416, "Requested Range Not Satisfiable")
                self.send_header("Content-Range", f"bytes */{size}")
                f.close()
                return

            last_byte = min(last_byte, size - 1)
            length = last_byte - first_byte + 1

            self.send_response(206)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Range", f"bytes {first_byte}-{last_byte}/{size}")
            self.send_header("Content-Length", str(length))
            self.send_header("Accept-Ranges", "bytes")
            self.send_header("Cache-Control", "no-cache")
            self.end_headers()

            f.seek(first_byte)
            bytes_left = length
            chunk_size = 64 * 1024
            while bytes_left > 0:
                to_read = min(chunk_size, bytes_left)
                data = f.read(to_read)
                if not data:
                    break
                self.wfile.write(data)
                bytes_left -= len(data)
        except (BrokenPipeError, ConnectionResetError):
            pass
        finally:
            f.close()

def run_server():
    local_ip = get_local_ip()
    server_address = ('0.0.0.0', PORT)
    ThreadingTCPServer.allow_reuse_address = True
    httpd = ThreadingTCPServer(server_address, WeddingDJRequestHandler)

    print("=" * 76)
    print("   👑 RAMESH BROTHER WEDDING DJ PRO — GROOM-SIDE STAGE & MOBILE CONSOLE")
    print("                     10, 11 & 12 DECEMBER 2026")
    print("=" * 76)
    print(f"  [✔] Range Requests (206 Partial Content): ENABLED (Fast Mobile Seek)")
    print(f"  [✔] Server-Sent Events (SSE Stream):       ENABLED (Real-time Remote Sync)")
    print(f"  [✔] Song Management & Upload API:          ENABLED (/api/songs & /api/upload)")
    print(f"  [✔] Live Crowd Request Kiosk API:          ENABLED (/api/requests)")
    print("-" * 76)
    print(f"  💻 LAPTOP / STAGE MASTER:   http://localhost:{PORT}")
    print(f"  📱 MOBILE DJ CONTROLLER:    http://{local_ip}:{PORT}")
    print(f"  🎉 CROWD REQUEST KIOSK:    http://{local_ip}:{PORT}?mode=crowd")
    print("-" * 76)
    print("  Press Ctrl+C to stop the server anytime.\n")

    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down Wedding DJ Server gracefully...")
        httpd.server_close()

if __name__ == '__main__':
    run_server()
