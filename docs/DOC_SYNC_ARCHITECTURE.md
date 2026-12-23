# `@barocss/doc-sync` ↔ `barocss/office` 동기화 아키텍처 및 역할 경계

이 문서는 `barocss/office` 모노레포의 멀티 앱 오피스 워크스페이스(`packages/workspace-core`, `packages/schemas`, `packages/sdk`, `apps/server`)와 순수 CRDT 코어 라이브러리인 `@barocss/doc-sync` 간의 역할 경계, 런타임 프로토콜 차이점, 영속화 구조 및 향후 통합 로드맵을 정의합니다 (Issue #3).

## 1. 계층별 역할 경계 (Role Boundary)

| 계층 | 패키지 / 모듈 | 핵심 책임 | 비책임 (상위/하위 계층 위임) |
| --- | --- | --- | --- |
| CRDT 커널 | `@barocss/doc-sync` (`Client`, `Doc`, `StructuralSheet`, `SharedMap`, `DocHub`, `createDataHub`) | 결정론적 트리/그리드/맵 CRDT 병합, 스키마 검증, 로컬 Undo/Redo 히스토리, 인메모리 `Envelope` 순서 부여 및 가비지 컬렉션(`replayGc`) | 디스크/SQLite 영속화, HTTP/인증/권한, 멀티 테넌트 라우팅, 오피스 포맷(`.docx`/`.xlsx`/`.pptx`) 직렬화 |
| 오피스 스키마 | `@barocss/office-schemas` | 17종 오피스 유닛 트리 스키마(`OFFICE_DOC_SCHEMA`, `OFFICE_SLIDE_SCHEMA`, `OFFICE_SPEC_SCHEMA` 등), `OFFICE_SHEET_SCHEMA`, `WORKSPACE_META_SCHEMA` 및 스키마 버전 매핑 | 네트워크 전송 및 스토리지 어댑터 |
| 아이소모픽 코어 | `@barocss/office-core` (`Workspace`, `DocUnit`, `SheetUnit`, `PollingHttpTransport`, `HubTransport`) | 브라우저·Node·CLI·AI 에이전트 단일 `Workspace` 수명주기, 로컬 스냅샷(`saveLocal`/`openLocal`), HTTP/1.1 무소켓 폴링 전송 및 탭 간 `BroadcastChannel` 동기화 | SQLite 파일 핸들링, OAuth/세션 쿠키 발급, 과금 쿼터 |
| 영속 협업 서버 | `@doc-office/server` (`DurableHubStore`, `DurableSheetStore`, `SqliteWorkspaceStore`) | 멀티 워크스페이스(`/api/w/:wsId/*`) 격리, SQLite WAL / JSONL `Envelope` 및 `StructuralSheetOp` 영속 로그, 재시작 시 리플레이 복구, 원격 HTTP MCP 게이트웨이 | 개별 CRDT 충돌 해결 알고리즘 (`@barocss/doc-sync`에 전적으로 위임) |

## 2. 유닛 유형별 CRDT 매핑 구조

`barocss/office`는 모든 문서를 별도 RDBMS 테이블로 분해하지 않고 `@barocss/doc-sync`의 3가지 CRDT 프리미티브 위에 매핑합니다.

1. **트리 기반 유닛 (`DocUnit` → `@barocss/doc-sync` `Client` + `DocHub`)**
   - 대상 유닛: `doc`, `slide`, `board`(`slide` 스키마 공유), `form`, `database`, `notebook`, `spec` 및 9종 확장 도메인 유닛.
   - `DocUnit`은 `treeSchemaForUnitKind(kind)`로 선택된 `Schema`로 `Client`를 초기화하며, `readSlice()`와 `previewEdits()`는 `Doc.fromSnapshot()` 분리 인스턴스에서 무변이(read-only) 프리뷰 및 부분 슬라이스 읽기를 수행합니다.
2. **워크스페이스 메타데이터 (`__workspace_meta__` → `Client.data` `SharedMap` + `createDataHub`)**
   - `Workspace`는 예약 유닛 ID `__workspace_meta__`(`WORKSPACE_META_SCHEMA`)의 루트 `SharedMap`에 `units`, `projects`, `workspaceProfile`, `auditLogs`를 저장합니다.
   - 유닛 생성·이름 변경·폴더 이동·거버넌스 감사 로그가 일반 문서와 동일한 CRDT `Envelope` 스트림으로 전파됩니다.
3. **2D 가상화 스프레드시트 (`SheetUnit` → `@barocss/doc-sync` `StructuralSheet`)**
   - 대용량 희소 셀 그리드와 행·열 삽입/삭제/이동 시 안정적 셀 ID 유지를 위해 트리 `Client` 대신 `StructuralSheet`(`OFFICE_SHEET_SCHEMA`)를 사용합니다.
   - 로컬 변경은 `subscribeLocalOps(listener)`로 `StructuralSheetOp[]` 스트림을 방출하고, 원격 변경은 `receive(ops)`로 병합합니다.

## 3. 런타임 전송 프로토콜: `DocUnit` vs `SheetUnit` 차이점

| 구분 | `DocUnit` & `__workspace_meta__` | `SheetUnit` (`StructuralSheet`) |
| --- | --- | --- |
| 클라이언트 모드 | `mode: "local"`(오프라인/스냅샷) 및 `mode: "sync"`(`Transport` 주입) 모두 지원 | `SheetUnit` 자체는 `mode: "local"` 래퍼로 동작하며 `subscribeLocalOps` / `receive`로 상위 동기화 루프와 연결 |
| 서버 허브 / 스토어 | `DurableHubStore` (`DocHub` / `createDataHub`, `Envelope[]` 리플레이) | `DurableSheetStore` (`SheetRoom` + `StructuralSheet`, `StructuralSheetOp[]` 리플레이 및 브로드캐스트) |
| HTTP 동기화 방식 | `PollingHttpTransport`: 영구 SSE 소켓을 점유하지 않는 원샷 `GET /api/w/:wsId/docs/:id/events?since=&hello=&epoch=` + 즉시 `POST .../changes` / `ack` / `presence` | 시트 전용 엔드포인트(`opsLog` 제출 및 SSE/폴링 수신)와 `StructuralSheet.captureState()` 스냅샷 결합 |
| 브라우저 연결 제한 대응 | 영구 HTTP/1.1 소켓 0개 점유 + `BroadcastChannel` 탭 간 즉시 깨우기 + `Workspace.closeOtherUnits()`로 비활성 유닛 정리 | 메모리 내 희소 패치(`SparseCellPatch`) 유지 및 필요 시 서버 `SheetRoom`과 연산 단위 동기화 |
| 에포크 불일치 복구 | 서버 재초기화 시 `x-doc-sync-epoch` 헤더 대조 → `409 Conflict` 수신 즉시 `currentEpoch` 초기화 후 `hello=1` 전체 스냅샷 재동기화 | `DurableSheetStore` 리플레이 시 스키마 비호환 레거시 op 안전 스킵 및 최신 상태 수렴 |

## 4. 오프라인 ↔ 클라우드 전환 및 AI Worktree 격리

1. **로컬 스냅샷 영속화 (`Workspace.saveLocal` / `Workspace.openLocal`)**
   - 네트워크 없이 동작하는 로컬·게스트·데스크톱(Tauri) 환경에서는 `StorageAdapter`(메모리, IndexedDB, 로컬 파일)에 `metaClient.captureState()`와 각 열린 유닛의 `captureState()`를 저장하고 `Client.fromState` / `StructuralSheet.fromState`로 복원합니다.
   - 로컬 복원 상태(`restoredState`)는 서버 에포크와 시퀀스가 다르므로 `SyncHubProvider`에 직접 연결하지 않고 명시적 게스트→클라우드 마이그레이션(claim/handoff) 절차를 거쳐 서버 허브로 이관합니다.
2. **AI 에이전트 Worktree 격리 (`OfficeWorktree` & `InMemoryHubRegistry`)**
   - 멀티 에이전트 공동 편집 및 MCP `worktree_propose` 도구는 라이브 워크스페이스를 직접 변이하지 않고 스냅샷을 분기해 격리 검증(`previewEdits`, `lintAll`, `SpecFacade.lint`)을 통과한 뒤 원자적으로 병합합니다.

## 5. 향후 통합 및 고도화 방향 (Roadmap)

1. **`StructuralSheet` 전용 `Transport` 추상화 통합**
   - 현재 `DocUnit`은 `@barocss/doc-sync/sync`의 `Transport` 인터페이스를 통해 `Workspace.openUnit()` 시점에 자동으로 `HubTransport` / `PollingHttpTransport`에 연결되지만, `SheetUnit`은 `subscribeLocalOps` / `receive` 훅을 통해 별도 브리지로 서버 `DurableSheetStore`와 통신합니다.
   - 향후 `@barocss/doc-sync`의 시트 동기화 프로토콜이 `Envelope` 기반 `SheetHub`로 통합되면 `SheetUnit`에도 동일한 `PollingHttpTransport` 계약을 주입하여 `DocUnit`과 완전히 동일한 `mode: "local" | "sync"` 수명주기를 공유하도록 일원화합니다.
2. **장기 실행 워크스페이스 스냅샷 컴팩션 (`DocHub` GC + 베이스라인 체크포인트)**
   - `DurableHubStore`와 `DurableSheetStore`에서 누적된 `Envelope[]` / `StructuralSheetOp[]` 길이가 임계치를 넘을 때 최신 스냅샷 체크포인트와 `hub.replayGc()`를 결합해 콜드 스타트 리플레이 시간을 일정하게 유지합니다.
3. **크로스 유닛 반응형 바인딩 그래프 증분 갱신**
   - `{{sheet!A1}}` 및 `{{nb!cell}}` 라이브 바인딩과 Slide 차트(`sourceUnitId` + `sourceRange`)가 소스 유닛의 `revisionBase().revision` 변경 이벤트를 구독해 변경된 타깃 유닛만 선택적으로 재평가하도록 확장합니다.
