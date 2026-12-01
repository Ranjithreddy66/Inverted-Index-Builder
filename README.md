# Inverted Index Builder using MapReduce

A classroom-ready interactive mini document-search application built with Python and Streamlit.

## Requirements
- Python 3.9 or newer
- pip
- A web browser

## Run on macOS

1. Extract this ZIP file.
2. Open Terminal.
3. Move into the project folder. For example:

   ```bash
   cd ~/Downloads/inverted_index_mapreduce
   ```

4. Create and activate a virtual environment:

   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   ```

5. Install dependencies:

   ```bash
   python -m pip install --upgrade pip
   pip install -r requirements.txt
   ```

6. Start the application:

   ```bash
   streamlit run app.py
   ```

7. A browser tab should open. If it does not, copy the Local URL shown in Terminal (usually http://localhost:8501) into your browser.

## Demo steps for presentation

1. Show the three sample documents on the home page.
2. Open the Mapper tab. Explain that each word is emitted with its document ID.
3. Open Shuffle & Sort. Explain that identical words are grouped together.
4. Open Reducer. Explain that each word is mapped to a sorted list of unique document IDs.
5. Search for `Hadoop`. Show that D1 and D2 are returned.
6. Search for `Python`. Show that D3 is returned.
7. Search for `database`. Show the not-found result.
8. Upload a new `.txt` document and repeat the search.
9. Download the generated index as CSV.

## How the algorithm works

- Mapper: emits `(word, document_id)` for each token.
- Shuffle and Sort: groups all document IDs by word.
- Reducer: removes duplicate document IDs and creates the final inverted index.
- Search: looks up a word in the index and returns matching documents.

## Important academic note

This project demonstrates MapReduce logic in a single-machine educational simulation. It is not a Hadoop cluster and does not distribute tasks across multiple machines. For a true Hadoop implementation, the mapper and reducer must be run as Hadoop Streaming jobs (or equivalent Hadoop MapReduce programs).
