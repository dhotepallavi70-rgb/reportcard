# DMA AI Student Performance Analyzer

Render-safe Streamlit project for generating:
- AI student remarks
- Parent messages
- Improvement action plans
- Personalized PDF report cards
- Combined PDF
- Individual PDFs ZIP
- Excel analysis report

## Required file columns

Use either `Student Name` or `Name`.

Example:

| Student Name | Maths | Science | English | Attendance |
|---|---:|---:|---:|---|
| Rahul Sharma | 85 | 78 | 90 | 95% |

Subject marks should be numbers out of 100.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy on Render

Build command:

```bash
pip install -r requirements.txt
```

Start command:

```bash
streamlit run app.py --server.port=$PORT --server.address=0.0.0.0
```
