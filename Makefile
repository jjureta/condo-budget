PYTHON ?= python3
VENV   ?= .venv
BIN    := $(VENV)/bin

.PHONY: help venv install dev test cov lint format build clean

help:  ## Show this help
	@grep -E '^[a-z]+:.*##' $(MAKEFILE_LIST) | awk -F':.*## ' '{printf "  make %-8s %s\n", $$1, $$2}'

$(BIN)/python:
	$(PYTHON) -m venv $(VENV)
	$(BIN)/pip install --upgrade pip

venv: $(BIN)/python  ## Create the virtual environment (.venv)

install: venv  ## Install the tool into .venv
	$(BIN)/pip install .

dev: venv  ## Install in editable mode with dev tools
	$(BIN)/pip install -e '.[dev]'

test: dev  ## Run the test suite
	$(BIN)/pytest

cov: dev  ## Run tests with coverage report
	$(BIN)/pytest --cov=condo_budget --cov-report=term-missing

lint: dev  ## Lint and check formatting
	$(BIN)/ruff check src tests
	$(BIN)/ruff format --check src tests

format: dev  ## Auto-format and fix lint issues
	$(BIN)/ruff format src tests
	$(BIN)/ruff check --fix src tests

build: dev  ## Build sdist and wheel into dist/
	$(BIN)/python -m build

clean:  ## Remove build artifacts and the venv
	rm -rf $(VENV) build dist *.egg-info src/*.egg-info .pytest_cache .ruff_cache .coverage htmlcov
	find . -name __pycache__ -type d -prune -exec rm -rf {} +
