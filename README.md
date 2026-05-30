# Academic Performance Appraisal Studio – Dr. Alok Tiwari

An interactive Streamlit app for preparing, reviewing, presenting, and downloading an academic performance appraisal and annual academic work plan.

## Features

- Select appraisal/work-plan cycle.
- Edit all major appraisal sections through guided forms and editable tables.
- Pre-filled academic profile, teaching, research, MDP/FDP, outreach, competencies, and career-goal defaults.
- Dashboard with teaching credits, courses, research pipeline, MDP/consultancy items, and effort distribution.
- Meeting Mode for executive discussion.
- Rule-based writing support for reflection and career-goal sections.
- Validation panel for missing/weak fields.
- Upload the official appraisal DOCX template and generate a completed DOCX.
- Generate a professional PowerPoint presentation for the appraisal meeting.
- Export and reload all data as JSON.
- No paid API key required.

## Folder Structure

```text
academic_appraisal_studio/
├── app.py
├── requirements.txt
├── README.md
├── data_defaults.py
├── docx_generator.py
├── ppt_generator.py
├── validators.py
├── utils.py
├── sample_data/
│   └── sample_appraisal_data.json
├── templates/
│   ├── GIM_Appraisal_Template_2023_24.docx
│   └── GIM_Appraisal_Template_2024_25.docx
├── outputs/
└── assets/
```

## Installation

## Important Anaconda / Python 3.13 Note

If your Anaconda base environment shows a `pyarrow`, `protobuf`, or `absl` symbol error, do **not** run the app from the base environment. Create a clean Python 3.11 environment:

```bash
conda create -n appraisalstudio python=3.11 -y
conda activate appraisalstudio
cd academic_appraisal_studio
pip install --no-cache-dir -r requirements.txt
streamlit run app.py
```

This version of the app is also Arrow-safe: it avoids `st.dataframe` and `st.data_editor`, which are the Streamlit components that normally trigger `pyarrow` import errors in mismatched Anaconda installations.


```bash
cd academic_appraisal_studio
python -m venv .venv
source .venv/bin/activate   # macOS/Linux
# .venv\Scripts\activate    # Windows
pip install -r requirements.txt
streamlit run app.py
```

## How to Use

1. Open the app.
2. Select the appraisal cycle from the sidebar.
3. Edit profile details if needed.
4. Fill each section using tabs.
5. Upload the official appraisal DOCX template in the sidebar for closest layout preservation.
6. Review the validation panel.
7. Go to **Download Centre**.
8. Click **Generate DOCX and PPT**.
9. Download the completed appraisal form and appraisal-meeting PowerPoint.

## Streamlit Community Cloud Deployment

1. Create a GitHub repository.
2. Upload all project files.
3. Go to Streamlit Community Cloud.
4. Select the repository and set `app.py` as the entry file.
5. Deploy.

## Template Notes

The app uses `python-docx` to preserve as much of the uploaded DOCX layout as possible. For the closest output:

- Upload the official GIM appraisal template before generating.
- Keep table headers unchanged where possible.
- Review the downloaded DOCX once in Microsoft Word or LibreOffice.

Exact DOCX preservation can vary because Word documents contain complex internal XML formatting. The app therefore uses a conservative table-filling approach and preserves the uploaded template wherever possible.

## Troubleshooting

- **DOCX generation fails:** Check that the uploaded template is a valid `.docx` file.
- **PPT does not open:** Upgrade `python-pptx` and regenerate.
- **Charts do not display in Streamlit:** Check `plotly` installation.
- **pyarrow/protobuf symbol error in Anaconda:** Use the clean Python 3.11 environment commands above. Avoid running from Anaconda base with Python 3.13.
- **Streamlit Cloud build fails:** Ensure all packages in `requirements.txt` are supported and committed.

## Suggested Future Improvements

- Add evidence-file bundling.
- Add PDF export through LibreOffice in local mode.
- Add authenticated multi-user storage.
- Add richer template mapping for institution-specific forms.
- Add local LLM support for offline writing refinement.
