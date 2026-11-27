"""Flask entry point for Gunicorn and local Waitress."""
from viewer import app, run_local

if __name__ == "__main__":
    run_local()
