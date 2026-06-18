# Fixtures

The generator must run offline by default. Use `scripts/fetch_fixtures.py` only
to refresh raw SEC/FRED data, then normalize the data into CSV files under
`fixtures/normalized/`.

Generated benchmark tasks should depend only on these frozen fixture files,
task configs, and seeds.

