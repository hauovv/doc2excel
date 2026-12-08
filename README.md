# doc2excel

이미 파싱된 문단·표·스타일 데이터를 **편집 가능한 Excel 셀**로 재구성하는 TypeScript 엔진입니다. 문서의 가로 경계를 바탕으로 열을 구성하고, 셀 병합·행 높이·텍스트 배치를 계산해 XLSX를 만듭니다.

HR Policy Codex에서 작성한 문서 재구성 프로토타입을 독립 모듈로 분리한 실험 단계 프로젝트입니다. 문서의 구조를 활용할 수 있는 Excel 출력을 목표로 하며, 모든 문서의 원본 배치를 완전히 재현하는 변환기는 아닙니다.

현재 버전은 **0.2.0**입니다. HR Policy Codex 개발 중 보완한 문단 간격·정렬·줄바꿈과 표 선택 범위 처리를 반영했습니다. 변경 내역은 [CHANGELOG](CHANGELOG.md)에 정리했습니다.

## 담당하는 범위

- 파싱된 문단과 표를 입력받아 셀·행·열·병합 범위를 계산합니다.
- 표의 행·열 병합과 문단의 표시 정보를 Excel 배치로 옮깁니다.
- 본문 문자열과 표시용 번호를 구분하고, 출력 셀에서 입력 문단을 추적할 수 있는 정보를 만듭니다.
- 원문을 유지하면서 조건에 맞는 줄바꿈과 이어지는 문단의 표시를 보정합니다.
- 표 전체와 관련 제목을 함께 선택할 수 있도록 원문 단위의 묶음을 제공합니다.
- 계산한 배치와 XLSX 파일 데이터를 반환합니다.

ALIO 수집, HWP/HWPX/PDF 파싱, OCR, Excel VBA와 사용자 화면, SQLite 저장·갱신은 상위 애플리케이션의 역할입니다. Kordoc이나 다른 문서 파서는 이 저장소에 포함하지 않습니다.

```mermaid
flowchart LR
    A[상위 앱의 문서 파싱] --> B[문단·표·스타일 입력]
    B --> C[열 경계·셀·병합·행 높이 계산]
    C --> D[편집 가능한 XLSX]
    C --> E[배치와 원문 연결 정보]
```

## 0.2.0에서 개선한 부분

| 항목 | 처리 방식 |
| --- | --- |
| 문단 간격·행 높이 | 글자별 폭과 셀의 사용 가능한 폭으로 줄 수를 계산합니다. 글꼴 측정 함수, 문단 여백과 줄 높이를 지정할 수 있습니다. |
| 들여쓰기·정렬 | HWP/HWPX의 이어지는 문단은 순서·위치·내어쓰기 정보가 맞을 때 앞 번호 문단의 본문 위치에 맞춥니다. PDF 본문의 가운데·오른쪽 정렬도 제한된 규칙으로 보정합니다. |
| PDF 줄·페이지 연결 | 텍스트 레이어에서 추출한 본문의 인쇄 줄바꿈을 조건부로 이어 표시합니다. 페이지 크기·좌표 등의 근거가 맞으면 페이지 사이의 문단도 연결하고 판별된 쪽번호 행을 숨깁니다. |
| 표 선택 범위 | 표 전체, 연결된 제목과 중첩 표를 하나의 묶음으로 제공합니다. 헤더·열 폭·좌표가 일치하는 PDF 연속 표도 조건부로 같은 묶음에 포함합니다. |
| 원문 보존 | 본문·원문 연결 정보·내용 해시와 화면 표시용 수정 정보를 분리합니다. 이어 표시한 뒤에도 원래 단위를 추적할 수 있습니다. |

표 선택 범위는 `layout.selection_groups`에 담긴 ID 목록입니다. Excel 체크박스, 선택 상태, Review로 보내기 같은 화면 동작은 상위 앱에서 구현합니다.

## 실행

Node.js 22.18 이상에서 TypeScript 소스를 직접 실행합니다. 현재 소스 저장소로 제공하며 npm 레지스트리에 배포한 패키지는 아닙니다.

저장소를 내려받아 해당 폴더에서 의존성을 설치하고 합성 예제를 변환합니다. 잠금 파일을 사용하는 설치 명령은 다음과 같습니다.

```sh
pnpm install --frozen-lockfile
node src/cli.ts examples/basic.document.json --output output/basic.xlsx
```

`npm install`로 설치할 수도 있습니다. 저장소에 포함된 잠금 파일은 `pnpm-lock.yaml`입니다.

중간 배치를 JSON으로 남기려면 `--layout output/basic.layout.json`을 추가합니다. 기존 출력 파일을 교체하려면 `--force`를 지정합니다.

검사 명령:

```sh
npm test
npm run typecheck
```

예제와 테스트 데이터는 이 저장소를 위해 만든 합성 자료입니다. 실제 기관 규정이나 회사 문서를 포함하지 않습니다.

## API와 입력

공개 API는 [src/index.ts](src/index.ts)의 동기 함수 `convertDocument(input, options?)`이며, `layout`과 `xlsx`를 반환합니다.

```ts
import { convertDocument } from './src/index.ts';

const { layout, xlsx } = convertDocument(input, {
  maxColumns: 160,
  normalizePdfAlignment: true,
  normalizeContinuationIndent: true,
  normalizePdfFlow: true,
});
```

`layout`에는 원문 연결 정보, 셀·행·열·병합·스타일, 경고와 배치 지표가 담깁니다. `xlsx`는 파일로 기록할 수 있는 바이트 데이터입니다. 입력과 옵션의 타입은 [src/types.ts](src/types.ts)를 참고하세요.

가장 작은 입력 예시는 다음과 같습니다.

```json
{
  "title": "합성 예제 문서",
  "blocks": [
    {
      "id": "paragraph-1",
      "type": "paragraph",
      "text": "제1조(목적) 이 문서는 셀 배치 예시를 설명한다."
    }
  ]
}
```

입력 문단 ID와 출력 단위 ID는 해당 입력과 변환 결과를 연결하기 위한 식별자입니다. 개정 전후의 동일 조항을 자동으로 식별하는 영구 ID가 아닙니다. 버전 비교와 주석·태그 연결은 상위 앱에서 별도로 설계해야 합니다.

### 배치 저장과 다시 표시하기

새 변환 결과의 배치 형식은 `doc2excel-layout/3`입니다. `renderXlsx(layout)`으로 저장된 배치에서 XLSX를 다시 만들 수 있으며, 기존 `/1`, `/2` 배치도 읽습니다.

상위 앱에서 JSON이나 SQLite에 저장할 때는 원문 단위 외에 `displayEdits`, `continuationOf`, `presentation_flow`, 행의 숨김 속성과 `selection_groups` 등 배치 정보도 보존해야 합니다. 원문만 저장하면 표시용 줄 연결이나 표 선택 범위를 그대로 복원할 수 없습니다. SQLite 저장과 기존 데이터의 마이그레이션은 이 모듈에 포함되지 않습니다.

### 실제 Excel 측정값으로 높이 보정하기

기본 변환은 Excel을 실행하지 않고 행 높이를 추정합니다. 상위 앱이 실제 Excel에서 문단 높이를 측정한다면 `applyMeasuredParagraphHeights(layout, measurements)`를 별도로 호출해 해당 값을 반영할 수 있습니다.

이 API는 문단 ID·본문 표시 해시·글꼴·범위·측정 폭을 확인하고, 조건에 맞는 독립 본문 행만 보정합니다. 표·표 제목·숨김 행·여러 행에 걸친 문단 등은 제외합니다. 측정 자체를 수행하거나 `convertDocument()`에서 자동으로 실행되는 기능은 아닙니다. 입력 형식과 제외 사유는 [높이 보정 API](src/paragraph-height-calibration.ts)에 정의되어 있습니다.

## 현재 제한

기본 행 높이는 추정값이므로 Excel의 실제 줄바꿈과 차이가 생겨 본문이 잘리거나 빈 공간이 남을 수 있습니다. 수동 선행 공백과 내어쓰기의 조합, 글자 구간별 자간, 복잡한 표와 중첩 표도 원본과 다르게 표시될 수 있습니다.

문단 연결과 표 제목 연결은 파서가 제공한 정보와 제한된 규칙을 사용합니다. 근거가 부족하면 원래 구분을 유지하며, 누락된 원문이나 OCR 오류를 교정하지 않습니다. 텍스트 레이어 PDF용 줄·페이지 연결은 OCR 본문에 적용하지 않습니다. `normalizePdfAlignment`, `normalizeContinuationIndent`, `normalizePdfFlow`를 각각 `false`로 지정해 해당 보정을 끌 수 있습니다.

출력의 경고와 원본을 함께 확인해 주세요. 지원 범위와 확인된 미해결 사항은 [알려진 제한](docs/known-limitations.md)에 정리했습니다.

- [구조와 데이터 흐름](docs/architecture.md)
- [코드·예제의 출처와 포함 범위](docs/provenance.md)
- [버전별 변경 내역](CHANGELOG.md)

## 라이선스

이 프로젝트는 [MIT 라이선스](LICENSE)로 배포합니다.
