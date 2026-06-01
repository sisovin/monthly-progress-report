import os
from typing import Any, cast

from ReportGenerator import app as flask_app

app = cast(Any, flask_app)


def main() -> None:
    debug = os.getenv("FLASK_DEBUG", "1").lower() in {"1", "true", "yes", "on"}
    host = os.getenv("FLASK_HOST", "127.0.0.1")
    port = int(os.getenv("FLASK_PORT", "5000"))
    app.run(host=host, port=port, debug=debug)


if __name__ == "__main__":
    main()
