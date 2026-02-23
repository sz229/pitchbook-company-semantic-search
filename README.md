# Robot Company Semantic Ranker

This tool ranks company search results exported from PitchBook using configurable, criteria-driven keyword scoring.

PitchBook currently allows filtering by broad categories such as AI, Robotics, or Healthcare, but it does not support semantic or detailed sub-category search. As a result, identifying companies that match highly specific investment theses (e.g., general-purpose robot foundation models, embodied AI, dexterous manipulation, simulation infrastructure, etc.) can be time-consuming and manual.

This tool enables users to define precise search criteria and automatically rank companies based on how closely their descriptions match those criteria.

It is designed to:
- Refine broad PitchBook exports into targeted thematic shortlists
- Surface high-relevance companies aligned with specific theses
- De-prioritize irrelevant verticals (e.g., healthcare, agriculture, defense, etc.)
- Provide transparent and adjustable scoring logic

The scoring system is fully configurable, allowing users to modify positive signals, exclusion criteria, weights, and ranking thresholds for different research themes.

## How to Use

1. Install dependencies:
   pip install -r requirements.txt

2. Put your Excel file in the same folder.

3. Edit input_path and description_col inside the script.

4. Run:
   python semantic_company_ranker.py
