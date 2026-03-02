from flask import Flask
from flask_cors import CORS
from app.routers.excel import excel_bp

# cria a app WSGI esperada pelo Passenger
application = Flask(__name__)
CORS(application, resources={r"/*": {"origins": "*"}})

# regista o blueprint no prefix /api/excel
application.register_blueprint(excel_bp, url_prefix="/api/excel")

# rota raiz simples para teste
@application.route("/")
def index():
    return {"mensagem": "Funcionando (Flask)!"}