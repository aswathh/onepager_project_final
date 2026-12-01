 python -c "from llm.questionnaire_extractor import get_extraction_definitions; d=get_extraction_definitions(); print('Company fields:', len(d['company'])); print('Product fields:', len(d['product'])); print('Employee definition:', d['company']['employee_count'])"

## Run the UI
    uv sync
    ollama serve            # model: qwen3:8b
    uv run streamlit run app.py
Type a company name (optional: product, questionnaire) -> Generate one-pager. Logos come from the official websites.
Behind a corporate proxy: `uv add truststore` (already in pyproject) and set HTTPS_PROXY if needed.
