import sys
import os

# adiciona a pasta atual (excel/) ao path
sys.path.insert(0, os.path.dirname(__file__))

# importa a app Flask (variável 'application' esperada pelo Passenger)
from app.main import application