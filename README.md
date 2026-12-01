[![English](https://img.shields.io/badge/Language-English-red)](README.md)
[![한국어](https://img.shields.io/badge/Language-Korean-blue)](README.ko.md)
# Piano_Performance_Evaluation_Datasetv2

A repository of **raw evaluator data** for piano performance assessment.
The original **Excel (.xlsx)** files collected from multiple evaluators are preserved without modification. Each worksheet follows the same layout for qualitative assessments (dropdown selections) and contains **string values that have not been converted into numerical scores**.

---

## Contents

* Original Excel files are stored in the `Evaluator_Raw_Data/` directory.
  
  * Filename pattern: `데이터 라벨링_remain_{연주자명}.xlsx`
  * Examples: `데이터 라벨링_remain_김진희.xlsx`, `데이터 라벨링_remain_박재오.xlsx`, …


```
Piano_Performance_Evaluation_Datasetv2/
├─ Evaluator_Raw_Data/
│  ├─ 데이터 라벨링_remain_김진희.xlsx
│  ├─ 데이터 라벨링_remain_박재오.xlsx
│  └─ 데이터 라벨링_remain_{연주자명}.xlsx
├─ Score_Conversion/
│  ├─ README.md
│  ├─ vba/
│  │  ├─ Convert_SelectedRange_STRICT.bas
│  │  └─ CheckFieldsByFill.bas
│  └─ config/
│     ├─ Mapping.xlsx
│     └─ QuestionMap.xlsx
└─ README.md
```


## Data Layout

* File format: Microsoft Excel (.xlsx)
* Worksheets: five musical pieces(bach, beethoven, chopin, chopin_prelude, mozart)
* Header location: `C2` (column headers)
* Data start: `C3`
* Part identifiers: `part0, part1, …` in the `평가항목` (Evaluation Item) column.
  
  * Each part number is repeated across a **group of three rows** (sub-questions 1, 2, and 3).
  * The final part number varies by worksheet (e.g., part10, part15, or part17).

---

## Columns

Each evaluation criterion consists of a **pair** of columns: a **single-choice question** column and an **evaluation result** column. These appear in the following order, starting at `C2`.

```
Evaluation Item
Tone (Select One) | Tone Evaluation Result
Legato (Select One) | Legato Evaluation Result
Interpretation (Select One) | Interpretation Evaluation Result
Phrasing (Select One) | Phrasing Evaluation Result
Melody (Select One) | Melody Evaluation Result
Musical Expressiveness (Select One) | Musical Expressiveness Evaluation Result
Musical Structure (Select One) | Musical Structure Evaluation Result
Voicing (Select One) | Voicing Evaluation Result
Articulation Related to Note Duration (Select One) | Articulation Related to Note Duration Evaluation Result
Rhythm (Select One) | Rhythm Evaluation Result
Pitch Accuracy (Select One) | Pitch Accuracy Evaluation Result
Dynamics (Select One) | Dynamics Evaluation Result
Pedaling (Select One) | Pedaling Evaluation Result
```

* **Single-choice question column**: Text of the corresponding sub-question.
* **Evaluation result column**: The **string value** selected by the evaluator from a dropdown menu.
  *(Rows with empty question cells may correspond to sub-questions that are not applicable to that part.)*

---

## Evaluation Criteria and Label Values (Taxonomy)

> Original notation and spelling are preserved, including labels such as `Patially Legato` and `Uncorrect`.

| Criterion | Sub-question | Possible Values (Original Labels) |
| --- | ---: | --- |
| Tone | 1 | `High`, `Medium`, `Low` |
| Tone | 2 | `Clear`, `Moderate`, `Messy` |
| Tone | 3 | `Beautiful`, `Plain`, `Harsh` |
| Legato | 1 | `Legato`, `Patially Legato`, `Unlegato` |
| Interpretation | 1 | `Convincing`, `Moderately Convincing`, `Unsatisfactory` |
| Phrasing | 1 | `Long`, `Moderate`, `Short` |
| Phrasing | 2 | `Convincing`, `Moderately Convincing`, `Unconvincing` |
| Melody | 1 | `Free`, `Moderate`, `Constrained` |
| Musical Expressiveness | 1 | `Spacious`, `Neutral`, `Flat` |
| Musical Expressiveness | 2 | `Pure`, `Balanced`, `Dramatic` |
| Musical Structure | 1 | `Structured`, `Moderately Structured`, `Unstructured` |
| Voicing | 1 | `Balanced`, `Moderately Balanced`, `Unbalanced` |
| Articulation Related to Note Duration | 1 | `Strict`, `Moderately Strict`, `Loose` |
| Articulation Related to Note Duration | 2 | `Cushioned`, `Balanced`, `Solid` |
| Rhythm | 1 | `Rhythmical`, `Moderately Rhythmical`, `Unrhythmical` |
| Pitch Accuracy | 1 | `Correct`, `Moderately Correct`, `Uncorrect` *(some files may contain `Incorrect`)* |
| Dynamics | 1 | `Soft`, `Moderate`, `Loud` |
| Dynamics | 2 | `Sophisticated`, `Moderate`, `Raw` |
| Dynamics | 3 | `Large range`, `Moderate range`, `Little range` |
| Pedaling | 1 | `Sparse(dry)`, `Moderate`, `Saturated(wet)` |
| Pedaling | 2 | `Clean`, `Moderate`, `Blurred` |

---

## Example Questions (Sub-questions)

* **Tone**: `Is the sound quality good?` / `Is the tone well controlled?` / `Is the sound beautiful?`
* **Legato**: `Is legato executed effectively?`
* **Interpretation**: `Does the interpretation convey conviction?`
* **Phrasing**: `Is the phrasing long or short?` / `Is the phrasing clearly conveyed?`
* **Melody**: `Freedom of melodic expression, expressiveness of the right-hand melody, and effective use of rubato`
* **Musical Expressiveness**: `Does the music sound flat?` / `Musicality and musical expressiveness`
* **Musical Structure**: `How effectively is the overall musical structure conveyed?`
* **Voicing**: `Balance between the right and left hands, audibility of the melody, and whether the accompaniment is too loud`
* **Articulation**: `Is the prescribed articulation observed?` / `Quality of touch, sound texture, and degree of aggressiveness`
* **Rhythm**: `Is the performance rhythmically effective?`
* **Pitch Accuracy**: `Are the correct pitches played?`
* **Dynamics**: `Volume, sound pressure, emotional intensity, and suitability to the musical flow` / `Accuracy of dynamics` / `Range and variety of volume levels`
* **Pedaling**: `Extent of pedal use and resonance (sense of space)` / `Assessment of note clarity, lingering resonance, and separation between notes`

---

## Example Snippet (Sample)

> Illustrative example of the data structure (not actual data).

| Evaluation Item | Tone (Select One) | Tone Evaluation Result | Legato (Select One) | Legato Evaluation Result |
| :---: | --- | :---: | --- | :---: |
| part0 | Is the sound quality good? | Medium | Is legato executed effectively? | Legato |
| part0 | Is the tone well controlled? | Moderate | | |
| part0 | Is the sound beautiful? | Plain | | |

---

## 🔧 Score Conversion

For macros and configuration files used to convert the original evaluation values (strings) into integer scores, refer to the **[`Score_Conversion/`](./Score_Conversion/)** directory.
