# SWIFT-3010 - ISMS Asset Management
# Script to run the SWIFT module App
#activate the flask environment by executing the following line at the prompt
#..\..\flaskDev\local_env\Script\activate

#set environment variables
$env:FLASK_APP = "swift-app-3010.py"
$env:FLASK_ENV = "development"
$env:FLASK_DEBUG = 1

# run the module on required port number
flask run -h localhost -p 3010
# for access over a network
#flask run -h 0.0.0.0 -p 3000