# 모임기록 — 청년부 출석 관리

2027 출석시트와 연결하는 Android 출석 앱입니다. 회원 출석, 비회원의 날짜별 출석, 이름·상태·구역 수정과 월별 달력을 지원합니다.

## 개인 설정과 명단

- `.env.local`: 실제 시트 ID, 웹 앱 URL, 공유 코드, 단체 이름. Git에 포함하지 않습니다.
- `.env.example`: 값이 비어 있는 공개용 설정 예시입니다.
- `private/`: 실제 명단과 설정이 포함된 Apps Script 배포 파일. Git에 포함하지 않습니다.
- `config.local.js`, `www/`, APK: 로컬 설정이 포함된 생성 파일. Git에 포함하지 않습니다.
- `Code.gs`: 공개 가능한 서버 원본입니다. 설정은 별도 생성 파일에서 받습니다.

처음 받은 프로젝트에서는 `.env.example`을 `.env.local`로 복사하고 본인의 정보를 입력하세요. Node.js 22 이상을 사용합니다.

```bash
npm ci
npm test
npm run copy:web
```

`npm run copy:web`는 `.env.local`을 읽어 앱 파일과 `private/Code.gs`를 생성합니다. `.env.local`이 없으면 설정 안내와 함께 중단합니다. 실제 명단 파일은 앱에 자동 포함되지 않습니다.

## Android에 반영

```bash
npm run android:sync
```

Android Studio에서 빌드·실행하세요. 프로젝트에 포함된 `android/`를 사용하므로 다시 추가할 필요가 없습니다. 웹 확인은 `npm start`로 실행합니다.

## Apps Script 배포

1. `npm run copy:web`를 실행합니다.
2. 생성된 `private/Code.gs` 전체를 Apps Script의 Code.gs에 붙여넣습니다. 루트의 Code.gs만 복사하면 설정이 누락됩니다.
3. 서버 공유 코드는 Apps Script의 스크립트 속성 `ACCESS_KEY`에 설정합니다. 기존 값은 자동으로 변경하지 않습니다.
4. 기존 배포 관리에서 새 버전으로 배포하고 앱을 동기화합니다.

대신 원본 `Code.gs`와 생성된 `private/Config.gs`를 각각 별도 파일로 등록해도 됩니다. 합본과 별도 파일을 동시에 등록하지 마세요.

## 공개 범위

`.gitignore`는 개인 설정·명단·생성 파일·빌드 결과·서명 키·개발환경 폴더를 제외합니다. 이미 Git에 등록된 파일은 `.gitignore`만으로 제거되지 않으므로 업로드 전 추적 파일도 확인하세요.

`SYNC_ACCESS_KEY`를 설정하면 기존처럼 앱에 기본 공유 코드가 들어갑니다. 이 방식은 GitHub 소스에서 값을 분리할 뿐, APK에서 추출되는 것을 막지는 않습니다. APK에 기본 코드를 넣지 않으려면 값을 비우고 각 기기의 설정 화면에서 입력하세요. 기기에 이미 저장한 연결 설정은 기본값보다 우선합니다.
