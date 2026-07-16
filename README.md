# Excel → JSON

Excel에서 복사한 표를 브라우저 안에서 JSON으로 바꾸고, 같은 결과를 표로 확인하는 단일 HTML 도구다.

- 실행 파일: [excel-to-json.html](./excel-to-json.html)
- 서버와 외부 라이브러리 없음
- 입력 데이터는 브라우저 밖으로 전송되지 않음
- 별도 빌드 없이 HTML 파일을 열어서 사용

## 가장 중요한 원리

이 도구는 입력이 Excel에서 왔는지 알아내지 않는다.

Excel에서 여러 셀을 복사한 뒤 텍스트 입력창에 붙여넣으면, 운영체제의 클립보드에 들어 있던 **일반 텍스트 표현**이 입력된다. 이 텍스트는 보통 다음 규칙을 따른다.

- 열과 열 사이는 탭 문자: `\t`
- 행과 행 사이는 줄바꿈 문자: `\n` 또는 `\r\n`
- 일반 띄어쓰기: 셀 내부의 문자일 뿐이며 열을 나누지 않음

예를 들어 Excel에서 다음 영역을 복사한다고 하자.

| 이름 | 나이 | 사용 여부 |
| --- | ---: | --- |
| 김 민수 | 31 | true |
| 이서연 | 28 | false |

텍스트 입력창에는 개념적으로 다음 문자열이 들어온다.

```text
이름\t나이\t사용 여부\r\n
김 민수\t31\ttrue\r\n
이서연\t28\tfalse
```

사람이 보기 쉽게 탭과 줄바꿈을 기호로 바꾸면 다음과 같다.

```text
이름 → 나이 → 사용 여부 ↵
김 민수 → 31 → true ↵
이서연 → 28 → false
```

여기서 `김 민수` 사이의 띄어쓰기는 평범한 공백 문자이므로 하나의 셀로 남는다. 열이 나뉘는 지점은 공백이 아니라 탭이다.

따라서 이 방식은 Excel뿐 아니라 Google Sheets, Numbers처럼 복사할 때 같은 구조의 일반 텍스트를 만드는 프로그램에서도 동작할 수 있다.

## 전체 데이터 흐름

```text
Excel 셀 복사
    ↓
textarea에 일반 텍스트로 붙여넣기
    ↓
탭과 줄바꿈을 해석해 2차원 배열 생성
    ↓
헤더 이름 정리 + 각 셀의 자료형 추론
    ↓
{ headers, records, fixes }
    ↓
JSON 보기 ───────── 표 보기
```

JSON과 표는 서로 따로 데이터를 만들지 않는다. 동일한 `records`를 각각 다른 방식으로 보여주기 때문에 표에서 확인한 값과 복사·다운로드되는 JSON 값이 일치한다.

## 1. 붙여넣은 텍스트 읽기

브라우저가 textarea에 붙여넣기를 처리한다. 코드는 클립보드 프로그램이 Excel인지 검사하지 않고 입력창의 현재 문자열만 읽는다.

```js
const headerRows = parseClipboardTable(headerInput.value);
const bodyRows = parseClipboardTable(bodyInput.value);
```

입력이 바뀔 때마다 150ms를 기다린 뒤 자동 변환한다.

```js
function scheduleConversion() {
  clearTimeout(conversionTimer);
  updateInputMeta();
  conversionTimer = setTimeout(convertInputs, 150);
}

headerInput.addEventListener("input", scheduleConversion);
bodyInput.addEventListener("input", scheduleConversion);
```

이 짧은 대기 시간을 디바운스(debounce)라고 한다. 여러 글자가 한꺼번에 붙는 동안 매 글자마다 큰 표를 다시 그리지 않고, 입력이 잠시 멈췄을 때 한 번만 변환하기 위한 장치다.

## 2. 탭은 열로, 줄바꿈은 행으로 구분하기

파서의 핵심 조건은 다음 두 개다.

```js
if (!quoted && character === "\t") {
  row.push(cell);
  cell = "";
}

if (!quoted && (character === "\n" || character === "\r")) {
  pushRow();
}
```

- 탭을 만나면 현재까지 읽은 문자를 하나의 셀로 확정한다.
- 줄바꿈을 만나면 현재 셀과 행을 확정한다.
- `quoted`가 `true`일 때는 탭이나 줄바꿈도 셀 내용으로 취급한다.

단순히 `text.split("\n")`과 `row.split("\t")`만 사용하지 않는 이유가 바로 따옴표가 있는 셀 때문이다.

## 3. 셀 내부의 탭과 줄바꿈 처리하기

Excel 셀 자체에 줄바꿈, 탭 또는 큰따옴표가 들어 있으면 일반적인 탭 분리만으로는 셀의 경계를 알 수 없다. 이런 데이터는 보통 큰따옴표로 감싸져 복사된다.

```text
이름\t메모
홍길동\t"첫 번째 줄
두 번째 줄"
```

메모 안의 줄바꿈은 새로운 행이 아니라 같은 셀의 내용이어야 한다. 이를 위해 파서는 현재 큰따옴표 안에 있는지를 `quoted` 상태로 기억한다.

```js
if (character === '"') {
  if (quoted && nextCharacter === '"') {
    cell += '"';
    index += 1;
  } else if (!quoted && cell.length === 0) {
    quoted = true;
  } else if (quoted && isDelimiter(nextCharacter)) {
    quoted = false;
  } else {
    cell += character;
  }
}
```

실제 구현은 별도 `isDelimiter` 함수 없이 같은 조건을 직접 작성했지만 원리는 위와 같다.

- 셀 시작의 `"`: 따옴표 셀 시작
- 따옴표 안의 `""`: 실제 큰따옴표 한 글자
- 탭·줄바꿈·텍스트 끝 직전의 `"`: 따옴표 셀 끝
- 따옴표 안의 탭·줄바꿈: 셀 내용

이처럼 문자열을 한 글자씩 읽으면서 현재 상태를 기억하는 방식을 상태 기반 파싱이라고 이해하면 된다.

## 4. 헤더를 JSON 키로 만들기

헤더 입력창의 첫 번째 행이 JSON 객체의 키가 된다.

```text
이름    부서    이메일
```

```json
{
  "이름": "홍길동",
  "부서": "기획팀",
  "이메일": "hong@example.com"
}
```

JSON 객체에서는 같은 키를 여러 번 사용하는 것이 안전하지 않다. 빈 헤더와 중복 헤더는 다음처럼 고친다.

| 원래 헤더 | 변환된 키 |
| --- | --- |
| 빈 헤더 | `column_1`, `column_2` 등 |
| 두 번째 `name` | `name_2` |
| 세 번째 `name` | `name_3` |

핵심 로직은 이미 사용한 키를 `Set`에 저장하는 것이다.

```js
const used = new Set();

while (used.has(candidate)) {
  suffix += 1;
  candidate = `${base}_${suffix}`;
}

used.add(candidate);
```

헤더 입력창에 여러 행을 넣어도 첫 행만 헤더로 사용하며 나머지는 상태 메시지로 안내한다.

## 5. 문자열을 JSON 자료형으로 추론하기

textarea에서 읽은 모든 값의 출발점은 문자열이다. 하지만 JSON에서는 숫자, 불리언, null과 문자열이 구분된다.

```js
function inferValue(rawValue) {
  const trimmed = rawValue.trim();

  if (trimmed === "true") return true;
  if (trimmed === "false") return false;
  if (trimmed === "null") return null;

  const hasLeadingZero = /^-?0\d+/.test(trimmed);
  const isNumber =
    trimmed !== "" &&
    !hasLeadingZero &&
    /^-?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(trimmed);

  if (isNumber && Number.isFinite(Number(trimmed))) {
    return Number(trimmed);
  }

  return rawValue;
}
```

현재 변환 규칙은 다음과 같다.

| 입력 | JSON 결과 | 이유 |
| --- | --- | --- |
| `42` | `42` | 숫자로 변환 |
| `-3.14` | `-3.14` | 소수도 숫자로 변환 |
| `1e3` | `1000` | 지수 표기 숫자 |
| `true` | `true` | 불리언 |
| `false` | `false` | 불리언 |
| `null` | `null` | JSON null |
| `00123` | `"00123"` | 사번·우편번호일 수 있어 앞자리 0 보존 |
| 빈 셀 | `""` | null이 아닌 빈 문자열 |
| `2026-07-16` | `"2026-07-16"` | 날짜를 임의 변환하지 않음 |
| `TRUE` | `"TRUE"` | 현재는 소문자 값만 불리언으로 인식 |

중요한 점은 이 도구가 Excel의 셀 서식이나 원래 자료형을 읽는 것이 아니라는 사실이다. 복사된 일반 텍스트를 보고 안전한 범위 안에서 자료형을 추론한다.

Excel 수식도 마찬가지다. 이 도구에는 수식 파일 자체가 전달되지 않으므로, 클립보드의 일반 텍스트에 들어온 표시 결과만 처리한다.

## 6. 헤더와 데이터 행 연결하기

파싱된 데이터는 먼저 다음과 같은 2차원 배열이다.

```js
[
  ["홍길동", "기획팀", "hong@example.com"],
  ["김하늘", "개발팀", "sky@example.com"]
]
```

각 행에서 같은 위치의 헤더와 셀을 연결한다.

```js
const record = headers.reduce((result, header, columnIndex) => {
  result[header] = inferValue(row[columnIndex] ?? "");
  return result;
}, {});
```

개념적으로는 다음 위치 대응이다.

```text
headers[0] ↔ row[0]
headers[1] ↔ row[1]
headers[2] ↔ row[2]
...
```

열 개수에 A–AE 같은 제한이 없는 이유도 여기에 있다. 배열 길이만큼 반복하므로 AF, AZ, ZZ처럼 열이 늘어나도 같은 규칙을 적용한다. 실제 한계는 고정된 열 이름이 아니라 브라우저 메모리다.

## 7. 행마다 셀 개수가 다를 때

헤더와 데이터의 열 개수가 다르면 다음 규칙을 사용한다.

- 데이터 셀이 부족함: 빠진 값을 빈 문자열 `""`로 채움
- 데이터 셀이 더 많음: 헤더가 없는 초과 셀은 무시
- 보정 발생: 화면 아래 상태 메시지에 행 번호와 보정 내용을 표시

예를 들어 헤더가 세 개인데 데이터가 두 개라면 다음과 같다.

```text
헤더: 이름    부서    이메일
행:   홍길동  기획팀
```

```json
{
  "이름": "홍길동",
  "부서": "기획팀",
  "이메일": ""
}
```

초과 셀을 자동으로 새로운 키에 넣지 않는 이유는 의미를 알 수 없는 데이터를 임의의 구조로 만드는 것보다 문제를 알려주는 편이 안전하기 때문이다.

## 8. JSON을 보기 좋게 만드는 방법

실제 복사·다운로드 문자열은 브라우저 표준 함수로 만든다.

```js
const currentJson = JSON.stringify(records, null, 2);
```

세 번째 인수 `2`는 들여쓰기 칸 수다.

- `JSON.stringify(records)`: 한 줄 JSON
- `JSON.stringify(records, null, 2)`: 2칸 들여쓰기
- `JSON.stringify(records, null, 4)`: 4칸 들여쓰기

화면에서는 키, 문자열, 숫자, 불리언, null을 서로 다른 색으로 보여준다. 이때 JSON 값을 HTML 문자열로 직접 삽입하지 않고 `textContent`와 텍스트 노드를 사용한다.

```js
span.textContent = token;
fragment.append(span);
```

이 방식은 셀 값에 `<script>` 같은 문자열이 들어 있어도 HTML 코드로 실행되지 않고 평범한 글자로 보이게 한다.

## 9. 표 보기가 JSON과 일치하는 이유

변환 결과는 한 번만 만든다.

```js
return { headers, records, fixes };
```

그 결과를 두 렌더러가 함께 사용한다.

```js
renderJson(JSON.stringify(result.records, null, 2));
renderTable(result);
```

따라서 표 보기는 원본 Excel을 다시 파싱한 별도 결과가 아니라, JSON으로 변환될 바로 그 `records`를 행과 열 형태로 펼친 것이다.

표에서 다음 표시를 확인할 수 있다.

- 행 번호: JSON 배열에서 몇 번째 객체인지 표시
- 헤더: 실제 JSON 키
- 숫자·불리언·null: 자료형별 색상
- 빈 값: 빈 문자열임을 알아볼 수 있도록 `빈 값`으로 표시

## 10. 스크롤과 고정 버튼의 원리

JSON과 표 영역에는 세로 최대 높이를 두지 않는다. 따라서 긴 결과는 내부 창이 아니라 문서 전체 높이를 늘리고 브라우저 바깥쪽 스크롤을 사용한다.

```css
.json-frame,
.table-frame {
  min-height: 330px;
  overflow-x: auto;
}
```

열이 아주 많을 때 필요한 가로 스크롤만 결과 영역에 남는다.

복사·다운로드 버튼이 있는 결과 툴바는 sticky 요소다.

```css
.result-toolbar {
  position: sticky;
  top: 0;
  z-index: 10;
}
```

`position: sticky`는 원래 위치에서는 일반 요소처럼 보이다가, 스크롤로 화면 상단에 닿으면 그 위치에 붙는다. 결과 영역을 완전히 지나가면 자신의 부모 영역을 벗어나지 않고 함께 올라간다.

좌측 하단의 맨 위 버튼은 화면 기준으로 고정되는 fixed 요소다.

```css
.to-top-button {
  position: fixed;
  left: 20px;
  bottom: 20px;
}
```

스크롤이 320px를 넘었을 때만 버튼을 활성화하고, 클릭하면 문서 최상단으로 이동한다.

```js
const isVisible = window.scrollY > 320;

window.scrollTo({
  top: 0,
  behavior: "smooth",
});
```

사용자가 운영체제에서 동작 줄이기를 선택했다면 부드러운 이동 대신 즉시 이동한다.

## 직접 실험해서 원리 확인하기

아래 실험은 코드를 읽는 것보다 원리를 빠르게 체득하는 방법이다.

### 실험 1: 공백과 탭의 차이

1. 헤더 첫 셀에 `full name`처럼 띄어쓰기를 넣는다.
2. 옆 셀에는 `age`를 넣는다.
3. 두 셀을 함께 복사해 헤더 입력창에 붙인다.
4. 감지된 열 개수가 2인지 확인한다.

`full name`의 공백은 셀을 나누지 않고, 두 Excel 셀 사이의 탭만 열을 나눈다.

### 실험 2: 앞자리 0

데이터에 `00123`과 `123`을 각각 넣는다.

```json
{
  "codeWithZero": "00123",
  "number": 123
}
```

식별자와 수량이 왜 다르게 취급되어야 하는지 확인할 수 있다.

### 실험 3: 셀 안에서 줄바꿈

Excel 셀 하나에서 줄바꿈을 입력한 뒤 여러 셀과 함께 복사한다. 표 보기에서 해당 값이 한 행의 한 셀 안에 유지되는지 확인한다.

### 실험 4: 데이터 열 부족

헤더는 세 개, 데이터는 두 개만 붙여넣는다. JSON의 마지막 값이 `""`가 되고 상태 메시지에 자동 보정이 표시되는지 확인한다.

### 실험 5: 31열 이후

AE보다 오른쪽 열까지 포함해 복사한다. 고정된 Excel 열 문자를 사용하지 않고 배열 길이대로 처리하므로 모든 헤더가 JSON과 표에 나타난다.

## 기억할 핵심

1. 이 도구는 Excel을 감지하지 않는다.
2. 클립보드의 일반 텍스트에서 탭은 열, 줄바꿈은 행이다.
3. 띄어쓰기는 셀 안의 값이며 구분자가 아니다.
4. 따옴표 상태를 추적해야 셀 내부 줄바꿈과 탭을 보존할 수 있다.
5. 모든 입력은 처음에는 문자열이고, 일부 값만 안전하게 JSON 자료형으로 추론한다.
6. 헤더 배열과 데이터 배열에서 같은 인덱스를 연결해 객체를 만든다.
7. JSON과 표는 하나의 변환 결과를 공유한다.

이 일곱 문장을 설명할 수 있다면 이 도구의 동작 원리를 이해한 것이다.
