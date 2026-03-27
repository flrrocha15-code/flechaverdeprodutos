import os
from functools import wraps
from flask import session, redirect, url_for, request


def check_credentials(username, password):
    # Lê sempre na hora da chamada, nunca no import
    admin_user = os.environ.get('ADMIN_USER', 'admin')
    admin_pass = os.environ.get('ADMIN_PASSWORD', 'flecha2024')
    return username == admin_user and password == admin_pass


def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get('logged_in'):
            return redirect(url_for('login', next=request.path))
        return f(*args, **kwargs)
    return decorated
