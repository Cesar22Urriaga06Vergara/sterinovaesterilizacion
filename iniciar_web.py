from app.config import get_runtime_base_dir, load_config
from app.main import create_app


if __name__ == "__main__":
    config = load_config(get_runtime_base_dir() / "piloto_web", copiar_protocolos=False)
    app = create_app(config, modo_web=True)
    app.config["TRUSTED_HOSTS"] = ["127.0.0.1", "localhost"]
    app.run(host="127.0.0.1", port=3002, threaded=False)
