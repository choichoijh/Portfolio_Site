import { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";

/**
 * 게임 기획자 포트폴리오 — React + TypeScript / Vite
 *
 * 메인: 창작 기획서(강철의 탑) / 개인 프로젝트(Hide and Seek) / 자기 소개서
 * 문서: 기획서 8개 (PPT 1개 + WORD 7개) + 데이터 DB 7개 (EXCEL) = 총 15개
 * PPT·WORD는 PDF, EXCEL은 XLSX 원본을 사이트에서 읽기 전용으로 열람합니다.
 *
 * 실제 공개할 PDF/XLSX: public/documents/ 아래에 파일을 넣으세요.
 * 로컬에서 ?edit=1 을 붙이면 PDF/XLSX 파일을 선택해 임시로 미리 볼 수 있습니다.
 * 주의: 브라우저에서 선택한 파일은 서버에 저장되지 않습니다.
 */

type MainTab = "intro" | "projects" | "documents";
type DocumentType = "PPT" | "EXCEL" | "WORD";
type DocumentFilter = "기획서" | "데이터 DB";

type DocumentItem = {
  id: string;
  title: string;
  subtitle: string;
  type: DocumentType;
  description: string;
  fileName: string;
};

// GitHub Pages의 하위 경로에서도 PDF와 사진이 열리도록 BASE_URL을 사용합니다.
const BASE_URL = import.meta.env.BASE_URL;

const PROFILE = {
  name: "성명을 입력하세요",
  role: "게임 시스템·밸런스 기획자 지망",
  email: "email@example.com",
  phone: "연락처를 입력하세요",
  photo: `${BASE_URL}profile.jpg`,
};

// 제목과 설명은 이 배열에서 수정하세요.
// PDF/XLSX는 public/documents/ 폴더에 아래 fileName 이름으로 넣으면 자동 연결됩니다.
const DOCUMENTS: DocumentItem[] = [
  // ── 콘텐츠 기획서 PPT 1개 ──
  { id: "ppt-01", type: "PPT", title: "콘텐츠 기획서", subtitle: "Presentation 01", description: "콘텐츠 기획서", fileName: "ppt-01.pdf" },

  // ── EXCEL 7개 (통합 스키마 1개 + 시스템별 구현 데이터 6개) ──
  { id: "excel-01", type: "EXCEL", title: "게임 시스템 스키마 DB", subtitle: "Database Schema", description: "데이터베이스 테이블 구조와 참조 관계", fileName: "excel-01.xlsx" },
  { id: "excel-02", type: "EXCEL", title: "던전 시스템 데이터 테이블", subtitle: "Dungeon Data", description: "던전 구성 및 경로·보상 데이터", fileName: "excel-02.xlsx" },
  { id: "excel-03", type: "EXCEL", title: "몬스터·AI 시스템 데이터 테이블", subtitle: "Monster & AI Data", description: "몬스터 스탯, 행동 및 패시브 데이터", fileName: "excel-03.xlsx" },
  { id: "excel-04", type: "EXCEL", title: "캐릭터·스킬·전투 시스템 데이터 테이블", subtitle: "Character, Skill & Combat Data", description: "캐릭터, 스킬 및 전투 데이터", fileName: "excel-04.xlsx" },
  { id: "excel-05", type: "EXCEL", title: "축복·침식 시스템 데이터 테이블", subtitle: "Blessing & Corruption Data", description: "축복·침식 효과 및 확률 데이터", fileName: "excel-05.xlsx" },
  { id: "excel-06", type: "EXCEL", title: "유물 시스템 데이터 테이블", subtitle: "Relic Data", description: "유물 및 효과 데이터", fileName: "excel-06.xlsx" },
  { id: "excel-07", type: "EXCEL", title: "신체강화 시스템 데이터 테이블", subtitle: "Body Augmentation Data", description: "신체강화 부품 및 효과 데이터", fileName: "excel-07.xlsx" },

  // ── WORD 7개 (PDF로 변환하여 열람) ──
  { id: "word-02", type: "WORD", title: "던전 시스템 개발명세서", subtitle: "Dungeon System", description: "던전 구성과 진행 규칙 명세", fileName: "word-02.pdf" },
  { id: "word-03", type: "WORD", title: "AI·몬스터 시스템 개발명세서", subtitle: "AI & Monster System", description: "몬스터 전투 행동과 AI 명세", fileName: "word-03.pdf" },
  { id: "word-04", type: "WORD", title: "캐릭터 스킬 시스템 개발명세서", subtitle: "Character Skill System", description: "캐릭터 스킬 구조 및 실행 규칙", fileName: "word-04.pdf" },
  { id: "word-05", type: "WORD", title: "축복·침식 시스템 개발명세서", subtitle: "Blessing & Corruption", description: "축복과 침식 시스템 규칙", fileName: "word-05.pdf" },
  { id: "word-06", type: "WORD", title: "유물 시스템 개발명세서", subtitle: "Relic System", description: "유물 효과 및 적용 조건", fileName: "word-06.pdf" },
  { id: "word-07", type: "WORD", title: "신체강화 시스템 개발명세서", subtitle: "Body Augmentation", description: "신체강화 장착 및 효과 명세", fileName: "word-07.pdf" },
  { id: "word-08", type: "WORD", title: "밸런싱 설계 및 검증 문서", subtitle: "Balancing & Validation", description: "밸런싱 산식과 검증 과정", fileName: "word-08.pdf" },
];

const documentPath = (document: DocumentItem) =>
  `${BASE_URL}documents/${document.fileName}`;

const isExcel = (document: DocumentItem) => document.type === "EXCEL";
const DOCUMENT_FILTERS: DocumentFilter[] = ["기획서", "데이터 DB"];
const getDocumentCategory = (document: DocumentItem): DocumentFilter =>
  isExcel(document) ? "데이터 DB" : "기획서";
const documentFormat = (document: DocumentItem) => isExcel(document) ? "XLSX" : "PDF";


const TABS: { id: MainTab; label: string; number: string }[] = [
  { id: "documents", label: "창작 기획서", number: "01" },
  { id: "projects", label: "개인 프로젝트", number: "02" },
  { id: "intro", label: "자기 소개서", number: "03" },
];

export default function GamePlannerPortfolio() {
  const [tab, setTab] = useState<MainTab>("documents");
  const [filter, setFilter] = useState<DocumentFilter>("기획서");
  const [selectedDocument, setSelectedDocument] = useState<DocumentItem | null>(null);
  const [photoFailed, setPhotoFailed] = useState(false);
  const [isEditorMode] = useState(() => new URLSearchParams(window.location.search).has("edit"));
  const [availableFiles, setAvailableFiles] = useState<Record<string, boolean>>({});
  const [previewFiles, setPreviewFiles] = useState<Record<string, string>>({});
  const [checkedFiles, setCheckedFiles] = useState(false);
  const previewFilesRef = useRef<Record<string, string>>({});

  // 정적 파일이 실제로 있는지 확인. Vite의 404 → index.html fallback을 거릅니다.
  useEffect(() => {
    let cancelled = false;
    Promise.all(DOCUMENTS.map(async (document) => {
      try {
        const response = await fetch(documentPath(document), { method: "HEAD" });
        const contentType = (response.headers.get("content-type") || "").toLowerCase();
        // 서버마다 XLSX의 Content-Type이 다를 수 있습니다.
        // MIME을 좁게 제한하면 정상 파일도 '등록 대기'로 잘못 표시됩니다.
        // 존재하지 않는 파일에 Vite가 index.html을 돌려주는 경우만 배제합니다.
        const isValid = isExcel(document)
          ? response.ok && !contentType.includes("text/html")
          : response.ok && contentType.includes("application/pdf");
        return [document.id, isValid] as const;
      } catch {
        return [document.id, false] as const;
      }
    })).then((entries) => {
      if (!cancelled) {
        setAvailableFiles(Object.fromEntries(entries));
        setCheckedFiles(true);
      }
    });
    return () => { cancelled = true; };
  }, []);

  useEffect(() => () => {
    Object.values(previewFilesRef.current).forEach((url) => URL.revokeObjectURL(url));
  }, []);

  const handleFileSelect = (document: DocumentItem, file: File | undefined) => {
    if (!file) return;
    const format = documentFormat(document);
    if (!file.name.toLowerCase().endsWith(`.${format.toLowerCase()}`)) {
      window.alert(`${format} 파일만 선택할 수 있습니다.`);
      return;
    }
    const oldUrl = previewFilesRef.current[document.id];
    if (oldUrl) URL.revokeObjectURL(oldUrl);
    const url = URL.createObjectURL(file);
    previewFilesRef.current[document.id] = url;
    setPreviewFiles((current) => ({ ...current, [document.id]: url }));
  };

  const getDocumentSource = (document: DocumentItem) =>
    previewFiles[document.id] ||
    // Excel은 HEAD 응답의 MIME 오판정과 관계없이 실제 파일을 직접 읽습니다.
    // 파일이 없다면 ExcelViewer 내부에 정확한 HTTP/형식 오류가 표시됩니다.
    (isExcel(document) || availableFiles[document.id] ? documentPath(document) : null);

  const filteredDocuments = useMemo(
    () => DOCUMENTS.filter((item) => getDocumentCategory(item) === filter),
    [filter],
  );

  useEffect(() => {
    if (!selectedDocument) return;
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") setSelectedDocument(null);
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [selectedDocument]);

  return (
    <main className="planner-site">
      <style>{styles}</style>
      <header className="topbar">
        <div className="container topbar-inner">
          <a className="brand" href="#top" aria-label="포트폴리오 처음으로">
            <span className="brand-symbol" />
            <span>GAME DESIGN <span className="brand-thin">/ PORTFOLIO</span></span>
          </a>
          <nav className="header-nav" aria-label="상단 메뉴">
            <a href="#about">About</a>
            <a href="#portfolio">Portfolio</a>
            <a href={`mailto:${PROFILE.email}`}>Contact</a>
          </nav>
        </div>
      </header>

      <section id="top" className="hero">
        <div className="container hero-content" id="about">
          <div className="profile-photo" aria-label="프로필 사진 영역">
            {!photoFailed ? (
              <img src={PROFILE.photo} alt="프로필 사진" onError={() => setPhotoFailed(true)} />
            ) : (
              <div className="photo-placeholder">
                <span className="photo-circle">+</span>
                <strong>PROFILE PHOTO</strong>
                <small>public/profile.jpg 파일을 추가하세요</small>
              </div>
            )}
          </div>

          <div className="hero-info">
            <p className="eyebrow">ASPIRING GAME SYSTEM DESIGNER</p>
            <h1>게임 기획자<br />포트폴리오<span className="dot">.</span></h1>
            <p className="hero-description">
              <strong>규칙을 설계하고, 데이터로 검증합니다.</strong><br />
              플레이 경험을 시스템의 구조와 수치로 구체화하고,
              기획 의도가 구현까지 이어지도록 문서화합니다.
            </p>

            <div className="contact-area">
              <h2 className="contact-heading">Contact <span> / Profile</span></h2>
              <dl className="contact-grid">
                <div><dt>NAME</dt><dd>{PROFILE.name}</dd></div>
                <div><dt>POSITION</dt><dd>{PROFILE.role}</dd></div>
                <div><dt>EMAIL</dt><dd><a href={`mailto:${PROFILE.email}`}>{PROFILE.email}</a></dd></div>
                <div><dt>PHONE</dt><dd>{PROFILE.phone}</dd></div>
              </dl>
            </div>
          </div>
        </div>
      </section>

      <section className="portfolio-section" id="portfolio">
        <div className="container">
          <div className="section-heading">
            <p className="eyebrow">EXPLORE MY WORK</p>
            <h2>포트폴리오</h2>
            <p>창작 기획서, 개인 프로젝트, 자기 소개서를 카테고리별로 확인할 수 있습니다.</p>
          </div>

          <div className="main-tabs" role="tablist" aria-label="포트폴리오 카테고리">
            {TABS.map((item) => (
              <button
                key={item.id}
                type="button"
                id={`tab-${item.id}`}
                role="tab"
                aria-controls={`panel-${item.id}`}
                aria-selected={tab === item.id}
                className={`main-tab ${tab === item.id ? "is-active" : ""}`}
                onClick={() => setTab(item.id)}
              >
                <span className="tab-index">{item.number}</span>
                {item.label}
                <span className="tab-arrow" aria-hidden="true">↗</span>
              </button>
            ))}
          </div>

          {tab === "intro" && (
            <div className="tab-panel intro-panel" id="panel-intro" role="tabpanel" aria-labelledby="tab-intro">
              <div className="panel-heading">
                <p className="eyebrow">ABOUT ME</p>
                <h3>자기 소개서</h3>
                <p>이 영역은 별도의 페이지로 이동하지 않고, 현재 페이지 안에서 아래로 스크롤하며 읽습니다.</p>
              </div>
              <article className="intro-article">
                <section>
                  <span className="article-num">01 — INTRODUCTION</span>
                  <h4>소개</h4>
                  <p>자기소개서 내용을 입력할 영역입니다. 실제 경험과 강점, 게임 기획자를 지망하게 된 계기 등을 작성해 주세요.</p>
                </section>
                <section>
                  <span className="article-num">02 — COMPETENCY</span>
                  <h4>핵심 역량</h4>
                  <p>시스템 구조 설계, 기획 문서 작성, 밸런싱 검증 등 본인의 강점을 사례 중심으로 작성할 수 있습니다.</p>
                </section>
                <section>
                  <span className="article-num">03 — GOAL</span>
                  <h4>기획자로서의 목표</h4>
                  <p>어떤 게임 경험을 설계하고 싶은지, 어떤 방식으로 팀에 기여하고 싶은지 소개하는 영역입니다.</p>
                </section>
              </article>
            </div>
          )}

          {tab === "projects" && (
            <div className="tab-panel project-panel" id="panel-projects" role="tabpanel" aria-labelledby="tab-projects">
              <div className="panel-heading">
                <p className="eyebrow">GAME DEVELOPMENT PROJECTS</p>
                <h3>참여 및 제작 프로젝트</h3>
                <p>직접 참여한 게임 제작 과정과 담당 시스템, 구현 과정에서 얻은 경험을 소개합니다.</p>
              </div>

              <article className="case-study" aria-labelledby="hide-and-seek-title">
                <div className="case-hero">
                  <div className="case-heading">
                    <span className="case-kicker"><span className="case-kicker-line" /> PROJECT 01 <span className="case-kicker-separator">/</span> CAPSTONE DESIGN</span>
                    <h4 id="hide-and-seek-title">Hide and Seek<span className="dot">.</span></h4>
                    <p className="case-lead">폐교에 숨겨진 비밀을 추적하며 귀신의 추격을 피해 탈출하는 3D 심리 공포 게임</p>
                    <div className="case-tags" aria-label="프로젝트 키워드">
                      <span>3D Horror</span><span>Exploration</span><span>Puzzle</span><span>Enemy AI</span>
                    </div>
                  </div>
                  <dl className="case-facts" aria-label="프로젝트 기본 정보">
                    <div><dt>PROJECT</dt><dd>캡스톤 디자인</dd></div>
                    <div><dt>GENRE</dt><dd>심리 공포 / 추격 / 퍼즐</dd></div>
                    <div><dt>VISUAL</dt><dd>3D Low Polygon</dd></div>
                    <div><dt>STRUCTURE</dt><dd>존 기반 선형 진행</dd></div>
                  </dl>
                </div>

                <div className="case-media">
                  <div className="case-video">
                    <iframe
                      title="Hide and Seek 게임 플레이 시연 영상"
                      src="https://www.youtube-nocookie.com/embed/e7fmjIZBuXc"
                      loading="lazy"
                      allow="accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture; web-share"
                      referrerPolicy="strict-origin-when-cross-origin"
                      allowFullScreen
                    />
                  </div>
                  <div className="case-video-caption">
                    <span><span className="case-media-dot" /> GAMEPLAY SHOWCASE <span className="case-caption-muted">· 프로젝트 시연 영상</span></span>
                    <a href="https://youtu.be/e7fmjIZBuXc" target="_blank" rel="noopener noreferrer">YouTube에서 보기 ↗</a>
                  </div>
                </div>

                <nav className="case-nav" aria-label="프로젝트 내용 바로가기">
                  <a href="#case-overview">01 <span>게임 소개</span></a>
                  <a href="#case-contributions">02 <span>담당 시스템</span></a>
                  <a href="#case-challenges">03 <span>개발 이슈</span></a>
                  <a href="#case-reflection">04 <span>회고</span></a>
                </nav>

                <section className="case-section" id="case-overview">
                  <div className="case-section-side">
                    <span className="case-section-index">01 / OVERVIEW</span>
                    <h5>게임 소개</h5>
                  </div>
                  <div className="case-section-main">
                    <p className="case-intro-strong">탐색, 퍼즐 해결, 적의 추격을 하나의 진행 흐름으로 연결한 심리 공포 게임입니다.</p>
                    <p>플레이어는 영상 촬영을 위해 버려진 학교에서 ‘나 혼자 숨바꼭질’ 의식을 진행합니다. 의식 이후 인형에 깃든 귀신의 추격을 피해 학교를 탐색하고, 숨겨진 지하 벙커에서 단서를 수집하며 탈출 방법을 찾아야 합니다.</p>
                    <div className="case-pillars">
                      <div><span>01</span><strong>탐색과 추격</strong><p>다음 구역으로 이동하기 위해 공간을 탐색하는 과정에 적의 추격을 결합했습니다.</p></div>
                      <div><span>02</span><strong>환경 공포</strong><p>조명 변화, 갑작스러운 문 닫힘, 소리 등 환경 이벤트로 심리적 압박을 구성했습니다.</p></div>
                      <div><span>03</span><strong>공간 기반 서사</strong><p>폐교와 지하 벙커에 배치된 단서를 통해 사건의 배경을 알아가도록 설계했습니다.</p></div>
                    </div>
                  </div>
                </section>

                <section className="case-section" id="case-contributions">
                  <div className="case-section-side">
                    <span className="case-section-index">02 / CONTRIBUTIONS</span>
                    <h5>담당 시스템</h5>
                    <p className="case-aside-note">개인적으로 담당한 설계/구현 범위를 중심으로 정리했습니다.</p>
                  </div>
                  <div className="case-section-main">
                    <div className="case-feature case-feature-first">
                      <div className="case-feature-heading"><span className="case-feature-num">01</span><div><h6>FSM 기반 적 AI 설계 및 구현</h6><p>외부 FSM 패키지 없이 코드로 상태 머신을 직접 구현했습니다.</p></div></div>
                      <p>적의 행동을 상태 단위로 분리하고, 플레이어의 움직임/감지 여부/거리 변화에 따라 탐색과 추격이 진행되도록 구성했습니다.</p>
                      <div className="fsm-diagram" aria-label="적 AI 상태 흐름 개념도">
                        <div className="fsm-step"><span className="fsm-state">IDLE</span><small>지정 구역 대기</small></div>
                        <div className="fsm-connector"><span>움직임/거리 감지</span><b>→</b></div>
                        <div className="fsm-step"><span className="fsm-state">SEARCH</span><small>플레이어 탐색</small></div>
                        <div className="fsm-connector"><span>플레이어 발견</span><b>→</b></div>
                        <div className="fsm-step fsm-step-active"><span className="fsm-state">CHASE</span><small>플레이어 추격</small></div>
                        <div className="fsm-connector"><span>거리 이탈</span><b>→</b></div>
                        <div className="fsm-step"><span className="fsm-state">RESET</span><small>위치 초기화</small></div>
                      </div>
                      <p className="case-diagram-note">※ 문서에 기록된 4개 상태를 이해하기 쉽게 단순화한 흐름입니다. 세부 전이 조건과 Animator 연결 로직은 별도 코드 기준입니다.</p>
                    </div>

                    <div className="case-feature">
                      <div className="case-feature-heading"><span className="case-feature-num">02</span><div><h6>상호작용 및 퍼즐 구현</h6><p>환경 오브젝트의 상호작용과 퍼즐 진행 기능을 구현했습니다.</p></div></div>
                      <p>숨겨진 열쇠를 탐색하거나 주변 쪽지에서 번호를 확인해 키패드를 해제하는 등, 주변 환경을 관찰하고 단서를 찾는 행동을 게임 진행과 연결했습니다.</p>
                    </div>
                    <div className="case-feature">
                      <div className="case-feature-heading"><span className="case-feature-num">03</span><div><h6>씬 구성 및 플레이 동선 설계</h6><p>공포 게임의 탐색과 추격 흐름을 고려한 공간을 구성했습니다.</p></div></div>
                      <p>폐교의 교실과 복도, 지하 벙커의 연구실,감금실,통로 등 공간별 분위기를 구분하고, 진행 동선과 환경 이벤트를 고려해 씬을 설계했습니다.</p>
                    </div>
                    <div className="case-feature">
                      <div className="case-feature-heading"><span className="case-feature-num">04</span><div><h6>Cinemachine 기반 컷신 제작</h6><p>주요 스토리 이벤트에 맞춰 카메라 연출을 제작했습니다.</p></div></div>
                      <p>게임 초반 의식 실행 장면과 지하 벙커 발견 장면 등에 Cinemachine을 활용하여 사건의 전환점과 공간의 분위기를 전달했습니다.</p>
                    </div>
                    <div className="case-feature">
                      <div className="case-feature-heading"><span className="case-feature-num">05</span><div><h6>코드 구조 및 매니저 관리</h6><p>싱글톤 패턴을 활용한 매니저 관리 구조를 적용했습니다.</p></div></div>
                      <p>프로젝트 진행 중 디자인 패턴과 객체지향 설계 원칙을 학습하며, 기능 구현뿐 아니라 코드의 책임과 구조를 고려하는 경험을 쌓았습니다.</p>
                    </div>
                  </div>
                </section>

                <section className="case-section" id="case-challenges">
                  <div className="case-section-side">
                    <span className="case-section-index">03 / CHALLENGES</span>
                    <h5>개발 과정의<br />주요 이슈</h5>
                    <p className="case-aside-note">문제 상황과 그 과정에서 얻은 교훈을 구분했습니다.</p>
                  </div>
                  <div className="case-section-main">
                    <div className="case-issue">
                      <div className="case-issue-head"><span>ISSUE 01</span><h6>코드 규모 증가와 구조 관리의 어려움</h6></div>
                      <div className="case-issue-content"><div><strong>문제 상황</strong><p>초기에는 기능 구현에 집중했지만, 스크립트와 코드가 늘어나면서 파일별 역할과 기능 간 관계를 파악하기 어려워졌습니다. 새로운 기능을 추가하거나 기존 기능을 수정할 때 코드 구조의 중요성을 체감했습니다.</p></div><div><strong>배운 점</strong><p>각 클래스와 스크립트의 책임을 명확히 나누고 의존성을 관리해야 유지보수가 수월해진다는 점을 배웠습니다. 이후 디자인 패턴과 객체지향 설계 원칙을 더 중요하게 생각하게 되었습니다.</p></div></div>
                    </div>
                    <div className="case-issue">
                      <div className="case-issue-head"><span>ISSUE 02</span><h6>FSM 상태 설계와 Animator 연동의 간극</h6></div>
                      <div className="case-issue-content"><div><strong>문제 상황</strong><p>Idle, Search, Chase, Reset처럼 필요한 상태를 정의하는 일은 비교적 명확했습니다. 그러나 상태 전환 조건을 실제 코드로 구현하고, Animator의 애니메이션 전환과 일치시키는 과정은 예상보다 까다로웠습니다.</p></div><div><strong>배운 점</strong><p>FSM은 상태 목록만 정하는 것으로 완성되지 않는다는 점을 이해했습니다. 각 상태의 진입/종료 조건과 전환 시 실행할 동작, 애니메이션 제어까지 함께 고려해야 했습니다.</p></div></div>
                    </div>
                    <div className="case-issue">
                      <div className="case-issue-head"><span>ISSUE 03</span><h6>역할과 의사결정 체계가 불명확했던 협업</h6></div>
                      <div className="case-issue-content"><div><strong>문제 상황</strong><p>별도의 개발 팀장이나 전담 기획자 없이 팀원들이 함께 논의하며 개발했습니다. 기능 우선순위, 작업 범위, 구현 방식을 사전에 충분히 정리하지 않은 채 진행하면서 협업 방식의 한계를 경험했습니다.</p></div><div><strong>배운 점</strong><p>개발 착수 전 요구사항과 우선순위를 정리하고, 담당 범위와 의사결정 기준을 공유하는 과정이 중요하다는 점을 배웠습니다. 기획 문서가 팀의 공통된 구현 기준이 될 수 있다는 사실을 체감했습니다.</p></div></div>
                    </div>
                  </div>
                </section>

                <section className="case-section case-section-last" id="case-reflection">
                  <div className="case-section-side">
                    <span className="case-section-index">04 / REFLECTION</span>
                    <h5>프로젝트 회고</h5>
                  </div>
                  <div className="case-section-main">
                    <p className="case-reflection-quote">“기능이 동작하는 것에서 나아가, 왜 그렇게 동작해야 하는지 정의하고 팀이 같은 기준으로 구현하도록 만드는 일이 중요하다는 것을 배웠습니다.”</p>
                    <p>Hide and Seek는 적 AI, 오브젝트 상호작용, 씬 구성, 시네마틱 연출을 직접 다루면서 시스템 설계와 실제 구현의 차이를 경험한 프로젝트입니다. 코드 구조 관리와 FSM 구현의 시행착오, 역할이 명확하지 않았던 협업 경험은 이후 시스템의 조건/규칙/예외를 구체적으로 문서화하는 일의 중요성을 인식하는 계기가 되었습니다.</p>
                    <p className="case-reflection-small">추가로 Git을 활용한 팀 협업과 기본적인 디자인 패턴을 학습했습니다.</p>
                  </div>
                </section>
              </article>
            </div>
          )}

          {tab === "documents" && (
            <div className="tab-panel" id="panel-documents" role="tabpanel" aria-labelledby="tab-documents">
              <div className="documents-head">
                <div className="panel-heading">
                  <p className="eyebrow">SYSTEM DESIGN DOCUMENTS</p>
                  <h3>강철의 탑 / 게임 기획서</h3>
                  <p>총 {DOCUMENTS.length}개 문서 · 기획서 {DOCUMENTS.filter((doc) => getDocumentCategory(doc) === "기획서").length}개 / 데이터 DB {DOCUMENTS.filter((doc) => getDocumentCategory(doc) === "데이터 DB").length}개 </p>
                </div>
                <div className="filters" aria-label="문서 유형 필터"> 
                  {DOCUMENT_FILTERS.map((item) => (
                    <button
                      type="button"
                      key={item}
                      className={`filter ${filter === item ? "is-active" : ""}`}
                      aria-pressed={filter === item}
                      onClick={() => setFilter(item)}
                    >
                      {item}
                      <span className="filter-count">{DOCUMENTS.filter((doc) => getDocumentCategory(doc) === item).length}</span>
                    </button>
                  ))}
                </div>
              </div>

              {isEditorMode && (
                <div className="edit-hint">
                  <strong>문서 연결 모드</strong>
                  <p>각 항목의 파일 선택 버튼으로 PDF 또는 XLSX를 즉시 미리 볼 수 있습니다. 선택만으로는 게시되지 않으며,
                    실제 공개하려면 <code>public/documents/</code>에 표시된 파일명으로 파일을 복사하세요.</p>
                </div>
              )}

              <div className={`doc-list ${isEditorMode ? "is-editing" : ""}`}>
                {filteredDocuments.map((item) => {
                  const isTemporary = Boolean(previewFiles[item.id]);
                  const isReady = Boolean(availableFiles[item.id]) || isTemporary;
                  return (
                    <article className="doc-row" key={item.id}>
                      <span className={`doc-type type-${item.type.toLowerCase()}`}>{item.type}</span>
                      <div className="doc-main">
                        <h4>{item.title}</h4>
                        <small>{item.subtitle}</small>
                        {isEditorMode && <code className="doc-filename">documents/{item.fileName}</code>}
                        <span className={`doc-status ${isReady ? "ready" : ""}`}>
                          {isTemporary ? "임시 미리보기" : !checkedFiles ? "파일 확인 중" : isReady ? `${documentFormat(item)} 연결됨` : isExcel(item) ? "파일 상태 확인 필요 · 클릭하여 진단" : `${documentFormat(item)} 등록 대기`}
                        </span>
                      </div>
                      <p>{item.description}</p>
                      <div className="doc-actions">
                        {isEditorMode && (
                          <label className="doc-upload">
                            {documentFormat(item)} 선택
                            <input
                              type="file"
                              accept={isExcel(item) ? ".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" : ".pdf,application/pdf"}
                              aria-label={`${item.title} ${documentFormat(item)} 선택`}
                              onChange={(event) => {
                                handleFileSelect(item, event.target.files?.[0]);
                                event.target.value = "";
                              }}
                            />
                          </label>
                        )}
                        <button type="button" className="doc-open" onClick={() => setSelectedDocument(item)}>
                          {isReady || isExcel(item) ? "문서 보기" : "등록 안내"} <span>↗</span>
                        </button>
                      </div>
                    </article>
                  );
                })}
              </div>
            </div>
          )}
        </div>
      </section>

      <footer className="footer">
        <div className="container footer-inner">
          <span>GAME DESIGN PORTFOLIO</span>
          <span>© Portfolio · Designed for readable system documentation</span>
        </div>
      </footer>

      {selectedDocument && (
        <div className="modal-backdrop" role="presentation" onMouseDown={(event) => {
          if (event.target === event.currentTarget) setSelectedDocument(null);
        }}>
          <div className="modal" role="dialog" aria-modal="true" aria-label={`${selectedDocument.title} 문서 미리보기`}>
            <div className="modal-header">
              <div>
                <strong>{selectedDocument.title}</strong>
                <small>{selectedDocument.type} · {isExcel(selectedDocument) ? "Excel 시트 뷰어" : "PDF 열람"}</small>
              </div>
              <div className="modal-controls">
                {getDocumentSource(selectedDocument) && (
                  <a
                    href={getDocumentSource(selectedDocument)!}
                    target={isExcel(selectedDocument) ? undefined : "_blank"}
                    rel="noopener noreferrer"
                    download={isExcel(selectedDocument) ? selectedDocument.fileName : undefined}
                  >
                    {isExcel(selectedDocument) ? "XLSX 다운로드 ↓" : "새 탭에서 열기 ↗"}
                  </a>
                )}
                <button type="button" onClick={() => setSelectedDocument(null)} aria-label="문서 닫기">닫기 ×</button>
              </div>
            </div>
            <div className="modal-body">
              {getDocumentSource(selectedDocument) ? (
                isExcel(selectedDocument) ? (
                  <ExcelViewer
                    key={getDocumentSource(selectedDocument)!}
                    src={getDocumentSource(selectedDocument)!}
                    title={selectedDocument.title}
                  />
                ) : (
                  <iframe
                    key={getDocumentSource(selectedDocument)!}
                    className="pdf-frame"
                    title={`${selectedDocument.title} PDF`}
                    src={`${getDocumentSource(selectedDocument)}#toolbar=1&navpanes=0`}
                  />
                )
              ) : (
                <div className="no-pages">
                  <span>DOCUMENT NOT CONNECTED</span>
                  <h3>아직 등록되지 않은 문서입니다.</h3>
                  <p>{documentFormat(selectedDocument)} 파일을 아래 경로에 넣으면 자동으로 연결됩니다.</p>
                  <code>public/documents/{selectedDocument.fileName}</code>
                  {isEditorMode && (
                    <label className="doc-upload modal-upload">
                      이 문서 {documentFormat(selectedDocument)} 선택 (임시 미리보기)
                      <input
                        type="file"
                        accept={isExcel(selectedDocument) ? ".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" : ".pdf,application/pdf"}
                        aria-label={`${selectedDocument.title} ${documentFormat(selectedDocument)} 선택`}
                        onChange={(event) => {
                          handleFileSelect(selectedDocument, event.target.files?.[0]);
                          event.target.value = "";
                        }}
                      />
                    </label>
                  )}
                </div>
              )}
            </div>
          </div>
        </div>
      )}
    </main>
  );
}


// 원본 병합 범위의 좌표는 시트 전체 기준(0부터 시작)입니다.
// 현재 표시 범위에 맞춰 잘라내고, 병합의 좌상단 셀만 렌더링합니다.
type ExcelMergedCell = { rowSpan: number; colSpan: number; value: string } | null;
function buildExcelMergeMap(sheet: XLSX.WorkSheet, visibleRange: XLSX.Range) {
  const cells = new Map<string, ExcelMergedCell>();
  for (const merge of sheet["!merges"] ?? []) {
    const r1 = Math.max(merge.s.r, visibleRange.s.r);
    const c1 = Math.max(merge.s.c, visibleRange.s.c);
    const r2 = Math.min(merge.e.r, visibleRange.e.r);
    const c2 = Math.min(merge.e.c, visibleRange.e.c);
    if (r1 > r2 || c1 > c2) continue;
    const anchor = sheet[XLSX.utils.encode_cell(merge.s)];
    const value = anchor ? XLSX.utils.format_cell(anchor) : "";
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        cells.set(`${r - visibleRange.s.r}:${c - visibleRange.s.c}`,
          r === r1 && c === c1 ? { rowSpan: r2 - r1 + 1, colSpan: c2 - c1 + 1, value } : null);
      }
    }
  }
  return cells;
}

/**
 * XLSX 읽기 전용 뷰어. 셀 값은 React 텍스트로 렌더링되므로 HTML을 실행하지 않습니다.
 * 한 번에 150행씩 보여주어 대용량 시트의 초기 렌더링 부담을 줄입니다.
 * 수식은 계산하지 않으며, 파일에 저장된 표시값만 보여줍니다.
 */
function ExcelViewer({ src, title }: { src: string; title: string }) {
  const [workbook, setWorkbook] = useState<XLSX.WorkBook | null>(null);
  const [sheetName, setSheetName] = useState("");
  const [visibleRows, setVisibleRows] = useState(150);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    const controller = new AbortController();
    // src가 변경되면 부모의 key={src}로 새 뷰어가 마운트됩니다.
    // 따라서 이 effect에서 상태를 동기적으로 초기화할 필요가 없습니다.
    async function load() {
      try {
        const response = await fetch(src, { signal: controller.signal });
        if (!response.ok) throw new Error(`파일 요청 실패 (HTTP ${response.status})`);
        const contentType = (response.headers.get("content-type") || "").toLowerCase();
        if (contentType.includes("text/html")) {
          throw new Error("XLSX 대신 HTML이 반환되었습니다. 파일 경로를 확인하세요.");
        }
        const data = await response.arrayBuffer();
        if (controller.signal.aborted) return;
        // XLSX는 ZIP 컨테이너이므로 보통 PK(0x50 0x4B)로 시작합니다.
        // HTML, PDF, 잘못된 확장자 파일이 들어온 경우 구체적으로 안내합니다.
        const signature = new Uint8Array(data.slice(0, 4));
        if (signature.length < 4 || signature[0] !== 0x50 || signature[1] !== 0x4b) {
          throw new Error("파일이 실제 XLSX 형식이 아닙니다. Excel에서 'Excel 통합 문서(.xlsx)'로 저장한 원본 파일인지 확인하세요.");
        }
        const parsed = XLSX.read(data, { type: "array", cellDates: false });
        if (!parsed.SheetNames.length) throw new Error("표시할 시트가 없습니다.");
        setWorkbook(parsed);
        setSheetName(parsed.SheetNames[0]);
      } catch (cause) {
        if (controller.signal.aborted) return;
        setError(cause instanceof Error ? cause.message : "엑셀 파일을 읽지 못했습니다.");
      } finally {
        if (!controller.signal.aborted) setLoading(false);
      }
    }
    void load();
    return () => controller.abort();
  }, [src]);

  const sheetView = useMemo(() => {
    if (!workbook || !sheetName) return null;
    const sheet = workbook.Sheets[sheetName];
    if (!sheet || !sheet["!ref"]) return { rows: [] as string[][], startRow: 0, startCol: 0, totalRows: 0, totalCols: 0, shownCols: 0, mergedCells: new Map<string, ExcelMergedCell>() };
    const range = XLSX.utils.decode_range(sheet["!ref"]);
    const totalRows = range.e.r - range.s.r + 1;
    const totalCols = range.e.c - range.s.c + 1;
    // 브라우저가 너무 많은 열을 동시에 그리지 않도록 100열까지 표시합니다.
    const shownCols = Math.min(totalCols, 100);
    const visibleRange = {
      s: { r: range.s.r, c: range.s.c },
      e: { r: Math.min(range.e.r, range.s.r + visibleRows - 1), c: range.s.c + shownCols - 1 },
    };
    const rows = XLSX.utils.sheet_to_json<string[]>(sheet, {
      header: 1,
      range: visibleRange,
      raw: false,
      defval: "",
      blankrows: true,
    });
    return { rows, startRow: range.s.r, startCol: range.s.c, totalRows, totalCols, shownCols, mergedCells: buildExcelMergeMap(sheet, visibleRange) };
  }, [workbook, sheetName, visibleRows]);

  if (loading) return <div className="excel-message" role="status">Excel 파일을 불러오는 중입니다…</div>;
  if (error) return <div className="excel-message excel-error" role="alert"><strong>Excel 파일을 열 수 없습니다.</strong><p>{error}</p><p>확인할 경로: <code>{src}</code></p></div>;
  if (!workbook || !sheetView) return <div className="excel-message">표시할 데이터가 없습니다.</div>;

  return (
    <div className="excel-viewer">
      <div className="excel-toolbar">
        <div className="excel-toolbar-title"><strong>{title}</strong><span>읽기 전용 · 원본 XLSX</span></div>
        <span className="excel-count">{sheetView.totalRows.toLocaleString()}행 · {sheetView.totalCols.toLocaleString()}열</span>
      </div>
      <div className="excel-sheet-tabs" role="tablist" aria-label="엑셀 시트 선택">
        {workbook.SheetNames.map((name) => (
          <button
            type="button"
            role="tab"
            key={name}
            aria-selected={sheetName === name}
            className={`excel-sheet-tab ${sheetName === name ? "is-active" : ""}`}
            onClick={() => { setSheetName(name); setVisibleRows(150); }}
          >{name}</button>
        ))}
      </div>
      {sheetView.totalRows === 0 ? (
        <div className="excel-message">빈 시트입니다.</div>
      ) : (
        <div className="excel-scroll" role="region" tabIndex={0} aria-label={`${sheetName} 시트 데이터, 가로·세로 스크롤 가능`}>
          <table className="excel-table">
            <thead><tr>
              <th className="excel-corner" scope="col">#</th>
              {Array.from({ length: sheetView.shownCols }, (_, index) => (
                <th scope="col" key={index}>{XLSX.utils.encode_col(sheetView.startCol + index)}</th>
              ))}
            </tr></thead>
            <tbody>
              {sheetView.rows.map((row, rowIndex) => (
                <tr key={rowIndex}>
                  <th scope="row">{sheetView.startRow + rowIndex + 1}</th>
                  {Array.from({ length: sheetView.shownCols }, (_, colIndex) => {
                    const merge = sheetView.mergedCells.get(`${rowIndex}:${colIndex}`);
                    if (merge === null) return null; // 병합 영역에 포함된 나머지 셀은 출력하지 않음
                    const value = merge?.value ?? String(row?.[colIndex] ?? "");
                    return (
                      <td
                        key={colIndex}
                        rowSpan={merge?.rowSpan}
                        colSpan={merge?.colSpan}
                        className={merge ? "excel-merged-cell" : undefined}
                        title={value}
                      >{value}</td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      <div className="excel-bottom">
        <span>
          {Math.min(visibleRows, sheetView.totalRows).toLocaleString()} / {sheetView.totalRows.toLocaleString()}행 표시
          {sheetView.totalCols > 100 && " · 열은 처음 100개까지만 표시"}
        </span>
        {visibleRows < sheetView.totalRows && (
          <button type="button" onClick={() => setVisibleRows((value) => value + 150)}>다음 150행 더 보기 ↓</button>
        )}
      </div>
    </div>
  );
}

const styles = `
  :root { color-scheme: light; }
  * { box-sizing: border-box; }
  html { scroll-behavior: smooth; }
  body { margin: 0; }
  button, a { font: inherit; }
  button { cursor: pointer; }
  .planner-site {
    --ink: #172333;
    --muted: #657487;
    --line: #DFE6EB;
    --light: #F6F8FA;
    --navy: #172B49;
    --accent: #0A867E;
    --accent-light: #E8F7F4;
    min-height: 100vh;
    background: #FFFFFF;
    color: var(--ink);
    font-family: Inter, Pretendard, 'Noto Sans KR', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
    -webkit-font-smoothing: antialiased;
    word-break: keep-all;
  }
  .container { width: min(1160px, calc(100% - 64px)); margin: 0 auto; }
  .topbar { border-bottom: 1px solid var(--line); background: #fff; }
  .topbar-inner { display: flex; align-items: center; justify-content: space-between; min-height: 76px; gap: 24px; }
  .brand { display: flex; align-items: center; gap: 14px; color: var(--ink); text-decoration: none; font-size: 13px; font-weight: 850; letter-spacing: .035em; }
  .brand-symbol { width: 10px; height: 26px; background: var(--accent); display: inline-block; box-shadow: 7px 0 0 #A7DAE0; }
  .brand-thin { color: var(--muted); font-weight: 600; }
  .header-nav { display: flex; gap: 31px; }
  .header-nav a { text-decoration: none; color: var(--muted); font-size: 13px; font-weight: 700; }
  .header-nav a:hover { color: var(--accent); }
  .hero { border-bottom: 1px solid var(--line); padding: 86px 0 92px; }
  .hero-content { display: grid; grid-template-columns: 330px minmax(0, 1fr); gap: 86px; align-items: center; }
  .profile-photo { width: 100%; aspect-ratio: 4/5; background: #F1F5F6; border: 1px solid var(--line); overflow: hidden; }
  .profile-photo > img { width: 100%; height: 100%; display: block; object-fit: cover; }
  .photo-placeholder { height: 100%; padding: 20px; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 12px; text-align: center; color: #78909E; }
  .photo-circle { display: grid; place-items: center; width: 74px; height: 74px; border: 1px dashed #AABAC4; border-radius: 100%; font-size: 36px; font-weight: 300; }
  .photo-placeholder strong { font-size: 12px; letter-spacing: .1em; }
  .photo-placeholder small { font-size: 11px; }
  .hero-info { text-align: left; min-width: 0; }
  .eyebrow { margin: 0 0 18px; color: var(--accent); font-size: 11px; font-weight: 850; letter-spacing: .15em; }
  .hero-info h1 { margin: 0; font-size: clamp(46px, 5vw, 72px); line-height: 1.13; letter-spacing: -.065em; font-weight: 850; }
  .dot { color: var(--accent); }
  .hero-description { margin: 25px 0 38px; max-width: 680px; color: #546479; font-size: 17px; line-height: 1.95; }
  .hero-description strong { color: var(--ink); font-size: 20px; }
  .contact-area { border-top: 1px solid var(--line); padding-top: 21px; }
  .contact-heading { margin: 0 0 22px; font-size: 19px; font-weight: 850; letter-spacing: -.025em; }
  .contact-heading span { color: #91A0AA; font-size: 12px; font-weight: 650; letter-spacing: .02em; }
  .contact-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 17px 28px; margin: 0; }
  .contact-grid > div { min-width: 0; }
  .contact-grid dt { margin-bottom: 6px; color: #8896A3; font-weight: 850; font-size: 10px; letter-spacing: .13em; }
  .contact-grid dd { margin: 0; font-size: 14px; font-weight: 650; overflow-wrap: anywhere; }
  .contact-grid dd a { color: var(--ink); text-decoration: none; border-bottom: 1px solid #BFD8D5; }
  .portfolio-section { padding: 90px 0 120px; }
  .section-heading h2 { font-size: clamp(34px, 4vw, 48px); letter-spacing: -.05em; margin: 0; }
  .section-heading > p:last-child { color: var(--muted); line-height: 1.75; margin: 14px 0 0; font-size: 15px; }
  .main-tabs { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 0; margin-top: 47px; border-bottom: 1px solid var(--line); }
  .main-tab { padding: 18px 20px 20px; background: #fff; border: 0; border-bottom: 3px solid transparent; color: #8592A0; text-align: left; display: flex; align-items: center; gap: 12px; font-size: 17px; font-weight: 800; }
  .main-tab:hover { background: var(--light); color: var(--ink); }
  .main-tab.is-active { color: var(--navy); border-bottom-color: var(--accent); }
  .tab-index { font-size: 11px; font-weight: 850; color: #A6B4BE; }
  .main-tab.is-active .tab-index { color: var(--accent); }
  .tab-arrow { margin-left: auto; color: #A6B4BE; font-weight: 600; }
  .tab-panel { min-height: 410px; padding-top: 54px; }
  .panel-heading h3 { font-size: clamp(29px, 3vw, 38px); letter-spacing: -.05em; margin: 0; }
  .panel-heading p:last-child { margin: 11px 0 0; color: var(--muted); line-height: 1.7; font-size: 14px; }
  .intro-article { max-width: 850px; margin-top: 38px; }
  .intro-article section { display: grid; grid-template-columns: 180px 1fr; gap: 0 26px; border-top: 1px solid var(--line); padding: 33px 0 39px; }
  .article-num { color: var(--accent); font-weight: 800; font-size: 11px; letter-spacing: .09em; }
  .intro-article h4 { grid-column: 2; margin: 0; font-size: 23px; }
  .intro-article p { grid-column: 2; color: var(--muted); font-size: 16px; line-height: 1.95; margin: 13px 0 0; }
  .project-layout { margin-top: 38px; border-top: 1px solid var(--line); padding-top: 32px; display: grid; grid-template-columns: 1.05fr 1fr; gap: 44px; align-items: center; }
  .project-image-placeholder { aspect-ratio: 16/10; background: #F1F5F7; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 12px; color: #8B9DAA; font-size: 14px; font-weight: 800; letter-spacing: .06em; text-align: center; padding: 18px; }
  .project-image-placeholder small { font-weight: 500; font-size: 12px; letter-spacing: normal; }
  .project-detail h4 { font-size: 29px; letter-spacing: -.035em; margin: 12px 0 10px; }
  .project-detail > p { line-height: 1.9; font-size: 15px; color: var(--muted); }
  .project-detail dl { border-top: 1px solid var(--line); margin-top: 25px; }
  .project-detail dl div { display: flex; gap: 20px; border-bottom: 1px solid var(--line); padding: 13px 0; }
  .project-detail dt { width: 80px; flex: none; color: #98A5B1; font-size: 11px; font-weight: 800; }
  .project-detail dd { margin: 0; font-size: 13px; }
  .helper-note { color: var(--muted); font-size: 13px; margin-top: 27px; }

  /* Hide and Seek — 프로젝트 사례 연구. 기존 사이트와 동일한 색상·그리드 사용 */
  .case-study { margin-top: 34px; }
  .case-hero { border-top: 1px solid var(--line); padding: 46px 0 39px; display: grid; grid-template-columns: minmax(0, 1.45fr) minmax(235px, .55fr); gap: 70px; align-items: end; }
  .case-kicker { display: inline-flex; align-items: center; gap: 10px; color: var(--accent); font-size: 11px; font-weight: 850; letter-spacing: .1em; }
  .case-kicker-line { width: 20px; height: 2px; background: var(--accent); }
  .case-kicker-separator { color: #A5B4BE; }
  .case-heading h4 { margin: 20px 0 16px; font-size: clamp(46px, 5.2vw, 76px); letter-spacing: -.06em; line-height: 1.08; font-weight: 850; }
  .case-lead { max-width: 660px; margin: 0; color: #485B70; font-size: 19px; font-weight: 600; line-height: 1.8; }
  .case-tags { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 24px; }
  .case-tags span { border: 1px solid #D5E2E5; padding: 7px 12px; border-radius: 100px; font-size: 11px; font-weight: 700; color: #54717C; }
  .case-facts { margin: 0; display: grid; grid-template-columns: 1fr 1fr; gap: 20px 16px; border-top: 2px solid var(--navy); padding-top: 19px; }
  .case-facts div { min-width: 0; }
  .case-facts dt { font-size: 10px; font-weight: 850; letter-spacing: .1em; color: #8B9DAA; margin-bottom: 8px; }
  .case-facts dd { font-size: 13px; font-weight: 700; color: var(--ink); margin: 0; line-height: 1.6; }
  .case-media { background: #F2F5F6; }
  .case-video { aspect-ratio: 16/9; width: 100%; background: #152435; overflow: hidden; }
  .case-video iframe { display: block; width: 100%; height: 100%; border: 0; }
  .case-video-caption { display: flex; justify-content: space-between; align-items: center; gap: 16px; padding: 16px 22px; background: #F5F8F9; border: 1px solid var(--line); border-top: none; font-size: 11px; font-weight: 850; letter-spacing: .035em; }
  .case-media-dot { display: inline-block; width: 7px; height: 7px; margin-right: 8px; border-radius: 50%; background: var(--accent); }
  .case-caption-muted { font-weight: 550; color: #8494A1; letter-spacing: 0; }
  .case-video-caption a { color: #087268; text-decoration: none; font-size: 12px; white-space: nowrap; }
  .case-video-caption a:hover { text-decoration: underline; }
  .case-nav { margin-top: 44px; display: grid; grid-template-columns: repeat(4, 1fr); border-top: 1px solid var(--line); border-bottom: 1px solid var(--line); }
  .case-nav a { display: flex; align-items: center; gap: 13px; padding: 17px 10px; color: var(--accent); text-decoration: none; font-size: 11px; font-weight: 850; }
  .case-nav a + a { border-left: 1px solid var(--line); padding-left: 20px; }
  .case-nav a span { color: var(--ink); font-size: 13px; font-weight: 750; }
  .case-nav a:hover span { color: var(--accent); }
  .case-section { scroll-margin-top: 28px; display: grid; grid-template-columns: 245px minmax(0, 1fr); gap: 45px; padding: 69px 0 75px; border-bottom: 1px solid var(--line); }
  .case-section-index { display: block; font-size: 11px; font-weight: 850; letter-spacing: .1em; color: var(--accent); }
  .case-section-side h5 { margin: 14px 0 0; font-size: clamp(25px, 2.6vw, 32px); line-height: 1.3; letter-spacing: -.04em; }
  .case-aside-note { max-width: 190px; margin: 15px 0 0; font-size: 12px; line-height: 1.9; color: #8594A1; }
  .case-section-main > p { color: #596B7D; line-height: 1.95; font-size: 15px; margin: 0 0 19px; }
  .case-section-main > .case-intro-strong { color: var(--ink); font-size: 21px; font-weight: 750; line-height: 1.7; margin-bottom: 15px; }
  .case-pillars { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 25px; margin-top: 33px; padding-top: 24px; border-top: 1px solid var(--line); }
  .case-pillars > div { min-width: 0; }
  .case-pillars span { display: block; margin-bottom: 15px; color: var(--accent); font-size: 11px; font-weight: 850; }
  .case-pillars strong { display: block; font-size: 15px; }
  .case-pillars p { margin: 9px 0 0; font-size: 13px; line-height: 1.85; color: var(--muted); }
  .case-feature { padding: 30px 0 33px; border-top: 1px solid var(--line); }
  .case-feature-first { padding-top: 0; border-top: 0; }
  .case-feature-heading { display: flex; align-items: flex-start; gap: 20px; }
  .case-feature-num { flex: none; width: 29px; padding-top: 5px; color: var(--accent); font-size: 12px; font-weight: 850; }
  .case-feature-heading h6 { margin: 0; font-size: 20px; line-height: 1.45; letter-spacing: -.025em; }
  .case-feature-heading p { margin: 8px 0 0; color: #64788B; font-size: 13px; line-height: 1.7; }
  .case-feature > p { margin: 17px 0 0 49px; color: #586B7C; font-size: 14px; line-height: 1.95; }
  .fsm-diagram { margin: 27px 0 0 49px; padding: 23px 20px; background: #F5F8F8; border: 1px solid #E4ECEB; display: flex; align-items: center; justify-content: center; gap: 8px; }
  .fsm-step { flex: 1 1 0; min-width: 0; text-align: center; padding: 16px 6px; border: 1px solid #CEDCE0; background: #fff; }
  .fsm-state { display: block; font-size: 12px; font-weight: 850; letter-spacing: .035em; color: #233B50; }
  .fsm-step small { display: block; margin-top: 8px; font-size: 10px; color: #6F8291; }
  .fsm-step-active { border-color: #81BFB5; background: #E6F6F2; }
  .fsm-step-active .fsm-state { color: #087268; }
  .fsm-connector { flex: 0 1 73px; min-width: 35px; display: flex; flex-direction: column; align-items: center; gap: 3px; text-align: center; }
  .fsm-connector span { font-size: 9px; color: #788D98; line-height: 1.5; }
  .fsm-connector b { font-size: 23px; font-weight: 400; color: #829BA5; }
  .case-feature > .case-diagram-note { margin-top: 10px; font-size: 11px; line-height: 1.7; color: #8494A0; }
  .case-issue { border-top: 1px solid var(--line); padding: 26px 0 33px; }
  .case-issue:first-child { border-top: 0; padding-top: 0; }
  .case-issue-head { display: flex; align-items: baseline; gap: 16px; }
  .case-issue-head span { flex: none; color: var(--accent); font-size: 10px; font-weight: 850; letter-spacing: .06em; }
  .case-issue-head h6 { margin: 0; font-size: 19px; letter-spacing: -.025em; line-height: 1.5; }
  .case-issue-content { margin-top: 20px; display: grid; grid-template-columns: 1fr 1fr; gap: 26px; }
  .case-issue-content > div { border-left: 2px solid #E0E9ED; padding-left: 15px; }
  .case-issue-content > div:last-child { border-left-color: #7CBFB5; }
  .case-issue-content strong { font-size: 12px; color: #35556B; }
  .case-issue-content p { margin: 9px 0 0; font-size: 13px; line-height: 1.9; color: #607386; }
  .case-section-last { border-bottom: 0; padding-bottom: 0; }
  .case-reflection-quote { padding: 0 0 22px; border-bottom: 1px solid var(--line); color: var(--navy) !important; font-size: 22px !important; font-weight: 750; line-height: 1.75 !important; letter-spacing: -.025em; }
  .case-section-main > .case-reflection-small { color: #8594A1; font-size: 13px; }

  .documents-head { display: flex; align-items: end; justify-content: space-between; gap: 30px; }
  .filters { display: flex; flex-wrap: wrap; gap: 7px; flex-shrink: 0; }
  .filter { border: 1px solid var(--line); color: #697789; background: #fff; border-radius: 999px; font-weight: 750; font-size: 12px; padding: 8px 15px; }
  .filter-count { margin-left: 7px; opacity: .65; font-size: 10px; }
  .filter.is-active { background: var(--accent-light); border-color: #8FCFC4; color: #087268; }
  .edit-hint { margin-top: 26px; padding: 18px 22px; border-left: 3px solid var(--accent); background: #F0F8F7; }
  .edit-hint strong { color: #087268; font-size: 14px; }
  .edit-hint p { margin: 6px 0 0; color: #536B73; font-size: 13px; line-height: 1.8; }
  .edit-hint code, .no-pages code { color: #0A766F; background: #E4F1EF; padding: 3px 6px; border-radius: 4px; overflow-wrap: anywhere; }
  .doc-list.is-editing .doc-row { grid-template-columns: 75px minmax(0, 1.3fr) minmax(0, 1fr) 214px; }
  .doc-list { border-top: 1px solid var(--line); margin-top: 30px; }
  .doc-row { display: grid; grid-template-columns: 75px minmax(0, 1.3fr) minmax(0, 1fr) 118px; align-items: center; gap: 24px; border-bottom: 1px solid var(--line); padding: 25px 0; }
  .doc-type { justify-self: start; min-width: 60px; padding: 5px 9px; text-align: center; border-radius: 999px; border: 1px solid currentColor; font-size: 11px; font-weight: 850; letter-spacing: .04em; }
  .type-ppt { color: #A16A12; background: #FFF8E7; }
  .type-word { color: #25669D; background: #EEF6FF; }
  .type-excel { color: #127A54; background: #EBF8F2; }
  .doc-main h4 { font-size: 16px; margin: 0; letter-spacing: -.015em; }
  .doc-main small { display: block; margin-top: 5px; color: var(--muted); font-size: 12px; }
  .doc-filename { display: block; margin-top: 8px; color: #71808E; font-size: 11px; overflow-wrap: anywhere; }
  .doc-status { display: inline-block; margin-top: 9px; font-size: 11px; font-weight: 750; color: #9A7A47; }
  .doc-status.ready { color: #0A867E; }
  .doc-row > p { color: var(--muted); font-size: 13px; line-height: 1.6; margin: 0; }
  .doc-actions { display: flex; align-items: center; justify-content: flex-end; gap: 8px; flex-wrap: wrap; }
  .doc-upload { display: inline-flex; align-items: center; justify-content: center; border: 1px solid #A9CFC9; background: #EAF7F4; color: #087268; padding: 11px 12px; border-radius: 8px; font-size: 12px; font-weight: 800; cursor: pointer; white-space: nowrap; }
  .doc-upload:hover { background: #D7F0EB; }
  .doc-upload input { position: absolute; width: 1px; height: 1px; opacity: 0; overflow: hidden; }
  .doc-open { border: 1px solid #C5D1D9; padding: 11px 13px; background: #fff; border-radius: 8px; color: var(--navy); font-weight: 800; font-size: 12px; white-space: nowrap; }
  .doc-open span { margin-left: 7px; }
  .doc-open:hover { background: var(--navy); border-color: var(--navy); color: #fff; }
  .footer { border-top: 1px solid var(--line); padding: 28px 0; }
  .footer-inner { display: flex; justify-content: space-between; gap: 16px; color: #8C99A5; font-size: 11px; font-weight: 600; }
  .modal-backdrop { z-index: 100; position: fixed; inset: 0; padding: 26px; display: grid; place-items: center; background: rgba(17,31,48,.75); }
  .modal { width: min(1150px, 96vw); height: min(92vh, 900px); border-radius: 12px; background: #F4F6F7; display: grid; grid-template-rows: auto minmax(0,1fr); overflow: hidden; box-shadow: 0 22px 65px rgba(0,0,0,.25); }
  .modal-header { padding: 19px 24px; background: #fff; border-bottom: 1px solid var(--line); display: flex; align-items: center; justify-content: space-between; gap: 20px; }
  .modal-header strong { display: block; font-size: 15px; }
  .modal-header small { display: block; color: var(--muted); margin-top: 5px; font-size: 11px; }
  .modal-controls { display: flex; align-items: center; gap: 10px; }
  .modal-controls a { color: #087268; text-decoration: none; font-size: 12px; font-weight: 800; }
  .modal-controls a:hover { text-decoration: underline; }
  .modal-header button { border: 1px solid var(--line); padding: 9px 14px; border-radius: 7px; background: #fff; font-weight: 800; }
  .modal-body { min-height: 0; overflow: hidden; display: flex; flex-direction: column; padding: 0; }
  .pdf-frame { display: block; width: 100%; height: 100%; min-height: 0; flex: 1; border: 0; background: #F3F6F7; }
  .modal-upload { margin-top: 8px; }
  .document-page { margin: 0 auto 22px; max-width: 980px; background: #fff; box-shadow: 0 3px 18px rgba(18,42,67,.08); }
  .document-page img { display: block; width: 100%; height: auto; }
  .document-page figcaption { padding: 9px; text-align: center; font-size: 11px; color: var(--muted); background: #fff; }
  .no-pages { min-height: 350px; padding: 30px; display: flex; flex-direction: column; justify-content: center; align-items: center; gap: 14px; text-align: center; max-width: 600px; margin: 0 auto; }
  .no-pages > span { letter-spacing: .17em; color: var(--accent); font-weight: 850; font-size: 11px; }
  .no-pages h3 { margin: 0; font-size: 27px; }
  .no-pages p { color: var(--muted); line-height: 1.8; }
  /* Excel 전용 뷰어 */
  .excel-viewer { display: flex; flex-direction: column; flex: 1; min-height: 0; background: #fff; }
  .excel-toolbar { flex: none; display: flex; justify-content: space-between; align-items: center; gap: 14px; padding: 14px 20px; background: #F7FAF9; border-bottom: 1px solid var(--line); }
  .excel-toolbar-title { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; }
  .excel-toolbar-title strong { font-size: 13px; }
  .excel-toolbar-title span, .excel-count { font-size: 11px; color: #708190; }
  .excel-sheet-tabs { flex: none; display: flex; align-items: stretch; gap: 2px; padding: 9px 14px 0; border-bottom: 1px solid #DCE6E3; overflow-x: auto; background: #fff; }
  .excel-sheet-tab { flex: none; background: #F2F6F6; border: 1px solid #E2EAE9; border-bottom: none; border-radius: 6px 6px 0 0; padding: 9px 15px; color: #60747B; font-size: 12px; font-weight: 750; white-space: nowrap; }
  .excel-sheet-tab.is-active { background: #E6F6F0; border-color: #8FCDB9; color: #0A7656; }
  .excel-scroll { flex: 1; min-height: 0; overflow: auto; overscroll-behavior: contain; background: #fff; }
  .excel-table { border-collapse: separate; border-spacing: 0; width: max-content; min-width: 100%; font-family: 'Noto Sans KR', Inter, sans-serif; font-size: 12px; }
  .excel-table th, .excel-table td { border-right: 1px solid #E2E9E8; border-bottom: 1px solid #E2E9E8; padding: 9px 12px; min-width: 115px; max-width: 380px; white-space: pre-wrap; overflow-wrap: anywhere; vertical-align: top; text-align: left; }
  .excel-table thead th { position: sticky; top: 0; z-index: 2; background: #EDF3F1; text-align: center; color: #4C6660; font-size: 11px; font-weight: 800; }
  .excel-table tbody th { position: sticky; left: 0; z-index: 1; background: #F6F9F8; text-align: center; color: #71867F; min-width: 52px; width: 52px; font-weight: 600; }
  .excel-table thead .excel-corner { position: sticky; left: 0; z-index: 3; min-width: 52px; width: 52px; }
  .excel-table tbody tr:hover td { background: #F5FBF9; }
  .excel-table td.excel-merged-cell { vertical-align: middle; }
  .excel-bottom { flex: none; display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 10px; padding: 10px 18px; background: #F7FAF9; border-top: 1px solid var(--line); font-size: 11px; color: #6E7E88; }
  .excel-bottom button { border: 1px solid #9FCBBF; background: #E9F6F1; color: #0C7256; border-radius: 6px; padding: 7px 11px; font-size: 11px; font-weight: 750; }
  .excel-message { flex: 1; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 12px; padding: 30px; text-align: center; color: #657487; }
  .excel-error strong { color: #B44444; }
  .excel-error p { margin: 0; font-size: 13px; line-height: 1.8; }
  @media (max-width: 960px) {
    .case-hero { gap: 32px; grid-template-columns: minmax(0, 1.2fr) minmax(215px, .8fr); }
    .case-section { grid-template-columns: 190px minmax(0, 1fr); gap: 26px; }
    .case-pillars { gap: 16px; }
    .fsm-diagram { flex-wrap: wrap; }
    .fsm-step { flex-basis: 110px; }

    .hero-content { grid-template-columns: 280px minmax(0, 1fr); gap: 40px; }
    .hero-info h1 { font-size: 48px; }
    .hero-description { font-size: 15px; }
    .hero-description strong { font-size: 17px; }
    .documents-head { align-items: flex-start; flex-direction: column; }
    .doc-row { grid-template-columns: 65px minmax(0, 1fr) 118px; gap: 18px; }
    .doc-list.is-editing .doc-row { grid-template-columns: 65px minmax(0, 1fr) 214px; }
    .doc-row > p { display: none; }
  }
  @media (max-width: 680px) {
    .case-study { margin-top: 27px; }
    .case-hero { padding: 30px 0; grid-template-columns: 1fr; gap: 28px; }
    .case-heading h4 { font-size: clamp(42px, 12vw, 62px); }
    .case-lead { font-size: 16px; }
    .case-facts { gap: 15px; }
    .case-video-caption { padding: 13px; font-size: 10px; }
    .case-caption-muted { display: none; }
    .case-nav { margin-top: 28px; grid-template-columns: repeat(2, 1fr); }
    .case-nav a { padding: 13px 8px; }
    .case-nav a + a { padding-left: 10px; }
    .case-nav a:nth-child(3) { border-left: 0; border-top: 1px solid var(--line); }
    .case-nav a:nth-child(4) { border-top: 1px solid var(--line); }
    .case-section { display: block; padding: 45px 0; }
    .case-section-side { margin-bottom: 27px; }
    .case-section-side h5 { font-size: 27px; }
    .case-aside-note { max-width: none; }
    .case-section-main > .case-intro-strong { font-size: 18px; }
    .case-pillars { grid-template-columns: 1fr; gap: 15px; }
    .case-pillars > div { padding-bottom: 15px; border-bottom: 1px solid var(--line); }
    .case-pillars span { margin-bottom: 6px; }
    .case-feature-heading { gap: 12px; }
    .case-feature-heading h6 { font-size: 18px; }
    .case-feature > p { margin-left: 0; }
    .fsm-diagram { margin-left: 0; padding: 15px 10px; display: grid; grid-template-columns: 1fr; gap: 3px; }
    .fsm-step { padding: 10px; }
    .fsm-connector { min-width: 0; gap: 0; }
    .fsm-connector b { transform: rotate(90deg); line-height: 1; }
    .case-issue-head { gap: 9px; align-items: flex-start; }
    .case-issue-head h6 { font-size: 17px; }
    .case-issue-content { grid-template-columns: 1fr; gap: 15px; }
    .case-reflection-quote { font-size: 19px !important; }

    .container { width: min(100% - 36px, 1160px); }
    .topbar-inner { min-height: 65px; }
    .brand { font-size: 11px; }
    .header-nav { display: none; }
    .hero { padding: 42px 0 59px; }
    .hero-content { grid-template-columns: 1fr; gap: 29px; }
    .profile-photo { width: min(100%, 270px); aspect-ratio: 4/4; }
    .hero-info h1 { font-size: clamp(40px, 11vw, 55px); }
    .hero-description { margin: 20px 0 28px; }
    .contact-grid { gap: 16px 22px; }
    .contact-grid dd { font-size: 12px; }
    .portfolio-section { padding: 60px 0 78px; }
    .main-tabs { margin-top: 30px; }
    .main-tab { padding: 15px 8px; font-size: 13px; gap: 6px; }
    .tab-index { font-size: 9px; }
    .tab-arrow { display: none; }
    .tab-panel { padding-top: 40px; }
    .intro-article section { display: block; padding: 26px 0; }
    .intro-article h4 { margin-top: 9px; }
    .project-layout { grid-template-columns: 1fr; gap: 22px; }
    .doc-row { grid-template-columns: 1fr auto; gap: 10px; }
    .doc-type { grid-column: 1; }
    .doc-main { grid-column: 1; }
    .doc-actions { grid-column: 2; grid-row: 1 / 3; align-self: center; }
    .doc-list.is-editing .doc-row { grid-template-columns: 1fr auto; }
    .doc-list.is-editing .doc-actions { max-width: 130px; }
    .doc-open, .doc-upload { padding: 9px 10px; }
    .modal-controls { gap: 7px; }
    .modal-header { padding: 14px; }
    .modal-header strong { font-size: 13px; }
    .footer-inner { flex-direction: column; }
    .modal-backdrop { padding: 8px; }
    .modal { width: 100%; height: 97vh; }
    .modal-body { padding: 0; }
  }
`;
