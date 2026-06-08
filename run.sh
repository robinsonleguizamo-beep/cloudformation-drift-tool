#!/bin/bash

echo "Instalando dependencias..."
pip install -r requirements.txt

echo "Ejecutando script..."
python CloudFormationDrift.py