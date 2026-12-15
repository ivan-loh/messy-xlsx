.PHONY: install test test-fast test-contracts test-release-parity test-artifacts lint format typecheck ci clean benchmark docs docs-build

install:
	pip install -e ".[dev,all]"

test:
	python -m pytest tests/ --import-mode=importlib -v --tb=short --cov=messy_xlsx --cov-report=term-missing --cov-fail-under=75

test-fast:
	pytest tests/ -v --tb=short -m "not slow"

test-contracts:
	python -m pytest tests/ --import-mode=importlib -o addopts= -q --tb=short -m contract --benchmark-disable

test-release-parity:
	python tests/test_release_parity.py

test-artifacts:
	python tests/test_release_artifacts.py dist

lint:
	ruff check src/messy_xlsx/ tests/ benchmarks/ test_auto_header.py hatch_build.py
	ruff format --check src/messy_xlsx/ tests/ benchmarks/ test_auto_header.py hatch_build.py

format:
	ruff check --fix src/messy_xlsx/ tests/ benchmarks/ test_auto_header.py hatch_build.py
	ruff format src/messy_xlsx/ tests/ benchmarks/ test_auto_header.py hatch_build.py

typecheck:
	mypy src/messy_xlsx/ --ignore-missing-imports

ci: lint typecheck test

clean:
	rm -rf dist/ build/ *.egg-info .coverage htmlcov/ .mypy_cache/ .ruff_cache/ .pytest_cache/

benchmark:
	pytest tests/test_performance/ -v --benchmark-only

docs:
	mkdocs serve

docs-build:
	mkdocs build --strict
