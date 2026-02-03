init:
	pip install virtualenv
	python -m venv venv
	venv\Scripts\python -m pip install --upgrade pip

venv:
	venv\Scripts\activate

build: init venv
	pip install -r requirements.txt

run: venv
	python main.py

dist: venv
	pyinstaller screening.spec

clean:
	rmdir venv /s /q
