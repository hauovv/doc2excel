# doc2excel

이미 파싱된 문단·표·스타일 데이터를 **편집 가능한 Excel 셀**로 재구성하는 TypeScript 엔진입니다. 문서의 가로 경계를 바탕으로 열을 구성하고, 셀 병합·행 높이·텍스트 배치를 계산해 XLSX를 만듭니다.

HR Policy Codex에서 작성한 문서 재구성 프로토타입을 독립 모듈로 분리한 실험 단계 프로젝트입니다. 문서의 구조를 활용할 수 있는 Excel 출력을 목표로 하며, 모든 문서의 원본 배치를 완전히 재현하는 변환기는 아닙니다.

## 담당하는 범위

- 파싱된 문단과 표를 입력받아 셀·행·열·병합 범위를 계산합니다.
- 표의 행·열 병합과 문단의 표시 정보를 Excel 배치로 옮깁니다.
- 본문 문자열과 표시용 번호를 구분하고, 출력 셀에서 입력 문단을 추적할 수 있는 정보를 만듭니다.
- 계산한 배치와 XLSX 파일 데이터를 반환합니다.

ALIO 수집, HWP/HWPX/PDF 파싱, OCR, Excel VBA와 사용자 화면, SQLite 저장·갱신은 상위 애플리케이션의 역할입니다. Kordoc이나 다른 문서 파서는 이 저장소에 포함하지 않습니다.

```mermaid
flowchart LR
    A[상위 앱의 문서 파싱] --> B[문단·표·스타일 입력]
    B --> C[열 경계·셀·병합·행 높이 계산]
    C --> D[편집 가능한 XLSX]
    C --> E[배치와 원문 연결 정보]
```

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

## 현재 제한

행 높이는 추정값이므로 Excel의 실제 줄바꿈과 차이가 생겨 본문이 잘릴 수 있습니다. 수동 선행 공백과 내어쓰기의 조합, 글자 구간별 자간, 복잡한 표와 중첩 표도 원본과 다르게 표시될 수 있습니다. PDF 입력의 번호 본문에 대한 정렬 보정은 포함하지만, 파싱이나 OCR 오류를 교정하는 기능은 아닙니다.

출력의 경고와 원본을 함께 확인해 주세요. 지원 범위와 확인된 미해결 사항은 [알려진 제한](docs/known-limitations.md)에 정리했습니다.

- [구조와 데이터 흐름](docs/architecture.md)
- [코드·예제의 출처와 포함 범위](docs/provenance.md)

## 라이선스

라이선스는 아직 정하지 않았으며 `package.json`은 `UNLICENSED`로 표시합니다. 저장소 공개 자체를 별도의 재사용 라이선스 부여로 안내하지 않습니다.
