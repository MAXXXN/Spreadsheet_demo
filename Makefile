.PHONY: generate validate oracle noop model test clean

generate:
	python scripts/generate_dataset.py --config configs/dataset.yaml

validate:
	python scripts/validate_dataset.py SpreadsheetEval

oracle:
	bash scripts/run_oracle.sh

noop:
	bash scripts/run_noop.sh

model:
	bash scripts/run_model.sh

test:
	pytest -q tests

clean:
	rm -rf SpreadsheetEval/* results/*.csv results/*.json results/*.md
	touch SpreadsheetEval/.gitkeep results/.gitkeep
