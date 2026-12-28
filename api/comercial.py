"""File-based Vercel function for projects using the Other framework preset."""
from urllib.parse import parse_qsl, urlencode

from wsgi import application as serve


def application(environ, start_response):
    if environ.get("PATH_INFO") in {"/api/comercial", "/api/comercial.py"}:
        query = parse_qsl(environ.get("QUERY_STRING", ""), keep_blank_values=True)
        forwarded = next((value for key, value in query if key == "__c360_path"), None)
        if forwarded and forwarded.startswith("/"):
            environ = {
                **environ,
                "PATH_INFO": forwarded,
                "QUERY_STRING": urlencode([(key, value) for key, value in query if key != "__c360_path"]),
            }
    return serve(environ, start_response)
