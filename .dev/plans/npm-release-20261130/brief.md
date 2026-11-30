---
work_id: npm-release-20261130
artifact_type: execution-brief
status: qa_ready
owner_role: executor
source_request: HANDOFF.md의 남은 npm 배포 작업 진행
last_updated: 2026-11-30
---

Office 7개 패키지를 `@barocss/office-*` 이름으로 배포 준비한다. 앱은 private으로 유지한다. doc-sync의 현재 릴리스 리허설도 수정한다.

완료 조건:
- Office 공개 manifest와 lock에서 로컬 경로 의존성을 제거한다.
- Changesets, OIDC 사전 검사, 명시적 수동 발행 워크플로를 추가한다.
- 빌드, 타입 검사, 단위 테스트, 웹 빌드, 격리 tarball 소비 검사를 통과한다.
- npm 인증과 공개 설치 상태를 별도로 기록한다. 실제 발행은 인증이 있어야 진행할 수 있다.

실행 결과: 설치된 Node 24.22.1로 구현과 검증을 진행했다. Office 테스트 23개, 루트·웹 TSX 타입 검사, 웹 빌드, README 예제 7개, Node 24/22 tarball 소비자 검사, 워크플로 구문·발행 제어 모의 검사가 통과했다. 제품 소스·테스트 34개 파일의 변경은 패키지 import 리네임뿐임을 원본과 비교했다.

doc-sync는 타입 검사, 테스트(2,503 통과 / 2 건너뜀 / 실패 0), tarball 소비자 12개, 릴리스 리허설, main GitHub 배포 전 검증을 통과했다. 리허설 스크립트 수정 PR: https://github.com/barocss/doc-sync/pull/36.

사용자 인증 후 검증한 원본 tarball로 17개 패키지의 0.1.0 발행 명령이 모두 성공했다. 공개 버전 메타데이터와 tarball integrity도 17개 모두 확인했다. 일반 npm 설치의 음성 캐시 전파가 해소된 뒤 두 저장소 모두 인증 없음·새 캐시 공개 소비자 설치와 실행·strict 타입 검사를 통과했다. Office 루트의 공개 registry 기반 npm ci도 통과했다. 새 npm의 기본 설치 스크립트 허용 정책은 별도 증거에 기록했다. 패키지별 GitHub tag와 Release도 17개 생성했다.

Trusted Publisher 연결 17개와 직접 npm publish 권한은 사용자가 승인했다. doc-sync 10개와 Office 7개, 총 17개 연결을 모두 저장했다. 저장소, npm-release.yml, npm 환경, 직접 publish 권한 및 Pending validation 상태를 확인했다. 완료 보고서는 output/package-artifacts/oidc-setup.json이다. 추가 설정을 위한 인증 코드 대기는 없다. 연결은 최초 CI 발행 전까지 Pending validation이다. npm은 저장 후 2일 안에 최초 CI 발행을 요구하며, 만료하면 다시 생성해야 한다. 검증을 위한 불필요한 패키지 버전은 만들지 않는다.

코드와 문서는 작업 브랜치에 push했다. draft PR: https://github.com/barocss/office/pull/1, https://github.com/barocss/doc-sync/pull/36. 아직 main에 합치지 않았다. PR CI는 두 저장소 모두 성공했고 Office OIDC preflight는 main 병합 후 실행한다. 현재 OIDC 진행 상태 문서 갱신은 로컬 작업 트리에 있다.

근거: Office output/package-artifacts/{report,root-public-ci,public-registry-install}.json 및 doc-sync output/release-preparation/의 리허설·공개 설치 보고서. 웹의 기존 약 904KB 청크 경고는 남아 있다.

발행 후 확인: 각 버전의 npm 조회와 빈 디렉터리 설치를 확인한다. 문제가 있으면 추가 발행을 중단하고 수정 버전을 준비한다. 공개된 버전은 같은 번호로 덮어쓰지 않는다.
