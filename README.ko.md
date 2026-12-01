[![한국어](https://img.shields.io/badge/Language-Korean-blue)](README.ko.md)
[![English](https://img.shields.io/badge/Language-English-red)](README.md)
# Piano_Performance_Evaluation_Datasetv2

피아노 연주 **평가자 원본 데이터(raw)** 저장소.
여러 평가자로부터 수집한 **엑셀(.xlsx)** 원본을 그대로 보존합니다. 각 시트에는 동일 레이아웃의 정성 평가(드롭다운 선택)가 포함되어 있으며, **숫자 점수로 변환되지 않은 문자열 값**이 담겨 있습니다.

---

## 구성 (Contents)

* `Evaluator_Raw_Data/` 폴더에 원본 엑셀 파일 저장

  * 파일명 패턴: `데이터 라벨링_remain_{연주자명}.xlsx`
  * 예: `데이터 라벨링_remain_김진희.xlsx`, `데이터 라벨링_remain_박재오.xlsx`, …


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


## 데이터 형태 (Data Layout)

* 파일 형식: Microsoft Excel (.xlsx)
* 시트 수: 곡 5개(bach, beethoven, chopin, chopin_prelude, mozart)
* 헤더 위치: `C2` (열 제목)
* 데이터 시작: `C3`
* 파트 표기: `평가항목` 열에 `part0, part1, …`

  * 같은 번호의 파트는 **3행 묶음**(서브문항 1·2·3)으로 반복
  * 마지막 파트 번호는 시트마다 다름 (예: part10 / part15 / part17)

---

## 컬럼 스키마 (Columns)

각 평가요소는 **(택1) 질문 열**과 **“… 평가 결과” 열**의 **쌍(pair)** 으로 구성되며, `C2`부터 아래 순서로 반복됩니다.

```
평가항목
톤 (택1) | 톤 평가 결과
레가토 (택1) | 레가토 평가 결과
해석 (택1) | 해석 평가 결과
프레이징 (택1) | 프레이징 평가 결과
멜로디 (택1) | 멜로디 평가 결과
음악적 표현력 (택1) | 음악적 표현력 평가 결과
음악의 구조 (택1) | 음악의 구조 평가 결과
보이싱 (택1) | 보이싱 평가 결과
음의 길이와 관련된 아티큘레이션 (택1) | 음의 길이와 관련된 아티큘레이션 평가 결과
리듬 (택1) | 리듬 평가 결과
음정의 정확성 (택1) | 음정의 정확성 평가 결과
셈여림 (택1) | 셈여림 평가 결과
페달링 (택1) | 페달링 평가 결과
```

* **(택1) 질문 열**: 서브문항의 질문 텍스트
* **“… 평가 결과”**: 평가자가 드롭다운에서 선택한 **문자열 값**
  *(질문 열이 비어 있는 행은 해당 파트에서 없는 서브문항일 수 있음)*

---

## 평가요소 & 라벨 값 (Taxonomy)

> 표기·철자는 **원본 그대로** 표시(예: `Patially Legato`, `Uncorrect` 등 표기 포함).

| 항목                | 서브 | 가능한 값(원문 유지)                                                           |
| ----------------- | -: | ---------------------------------------------------------------------- |
| 톤                 |  1 | `High`, `Medium`, `Low`                                                |
| 톤                 |  2 | `Clear`, `Moderate`, `Messy`                                           |
| 톤                 |  3 | `Beautiful`, `Plain`, `Harsh`                                          |
| 레가토               |  1 | `Legato`, `Patially Legato`, `Unlegato`                                |
| 해석                |  1 | `Convincing`, `Moderately Convincing`, `Unsatisfactory`                |
| 프레이징              |  1 | `Long`, `Moderate`, `Short`                                            |
| 프레이징              |  2 | `Convincing`, `Moderately Convincing`, `Unconvincing`                  |
| 멜로디               |  1 | `Free`, `Moderate`, `Constrained`                                      |
| 음악적 표현력           |  1 | `Spacious`, `Neutral`, `Flat`                                          |
| 음악적 표현력           |  2 | `Pure`, `Balanced`, `Dramatic`                                         |
| 음악의 구조            |  1 | `Structured`, `Moderately Structured`, `Unstructured`                  |
| 보이싱               |  1 | `Balanced`, `Moderately Balanced`, `Unbalanced`                        |
| 음의 길이와 관련된 아티큘레이션 |  1 | `Strict`, `Moderately Strict`, `Loose`                                 |
| 음의 길이와 관련된 아티큘레이션 |  2 | `Cushioned`, `Balanced`, `Solid`                                       |
| 리듬                |  1 | `Rhythmical`, `Moderately Rhythmical`, `Unrhythmical`                  |
| 음정의 정확성           |  1 | `Correct`, `Moderately Correct`, `Uncorrect` *(일부 파일 `Incorrect` 가능성)* |
| 셈여림               |  1 | `Soft`, `Moderate`, `Loud`                                             |
| 셈여림               |  2 | `Sophisticated`, `Moderate`, `Raw`                                     |
| 셈여림               |  3 | `Large range`, `Moderate range`, `Little range`                        |
| 페달링               |  1 | `Sparse(dry)`, `Moderate`, `Saturated(wet)`                            |
| 페달링               |  2 | `Clean`, `Moderate`, `Blurred`                                         |

---

## 질문(서브문항) 예시

* **톤**: `소리의 질이 좋은지` / `톤이 잘 정리 됐는지` / `소리가 아름다운지`
* **레가토**: `레가토가 잘 되는지?`
* **해석**: `해석에 확신이 느껴지는지`
* **프레이징**: `프레이징이 긴지 짧은지` / `프레이징이 잘 나타나는지`
* **멜로디**: `멜로디의 자유로움, 오른손 멜로디의 표현력, 루바토를 잘하는지`
* **음악적 표현력**: `음악이 flat한지` / `음악성, 음악적 표현력`
* **음악의 구조**: `음악의 구조를 전체적으로 얼마나 잘 표현했는가`
* **보이싱**: `오른손과 왼손 소리 크기의 비율, 멜로디가 잘 들리는지, 반주가 너무 크지는 않은지`
* **아티큘레이션**: `아티큘레이션을 잘 지켜서 연주하는지` / `연주의 터치감, 음의 질감, 공격성의 정도`
* **리듬**: `리드미컬하게 잘 연주하는지`
* **음정의 정확성**: `정확한 음정으로 연주하는지`
* **셈여림**: `연주의 볼륨/음압/감정 강도/흐름 적합성`, `정확한 셈여림`, `음량의 폭과 다양성`
* **페달링**: `페달의 사용 정도와 울림(공간감)`, `음의 선명도/잔향/구분도 판단`

---

## 예시 스니펫 (샘플)

> 구조 설명용 예시(실데이터 아님)

|  평가항목 | 톤 (택1)      |  톤 평가 결과 | 레가토 (택1)    | 레가토 평가 결과 |
| :---: | ----------- | :------: | ----------- | :-------: |
| part0 | 소리의 질이 좋은지  |  Medium  | 레가토가 잘 되는지? |   Legato  |
| part0 | 톤이 잘 정리 됐는지 | Moderate |             |           |
| part0 | 소리가 아름다운지   |   Plain  |             |           |


---

## 🔧 점수 변환 도구 (Score Conversion)

원본 평가값(문자열)을 정수 점수로 변환하는 매크로/설정은 **[`Score_Conversion/`](./Score_Conversion/)** 폴더를 참고하세요.

