# Onyx Local RAG & PPTX → PDF CLI Pipeline

Onyx `v5.2.0` + Ollama 로컬 RAG 환경과, PowerPoint 없이 `LibreOffice`로 `.pptx`를 PDF로 변환해 Onyx `Connectors → File`에 자동 업로드하는 `rich` 기반 CLI 도구입니다.

## 사전 요구사항

- Docker & Docker Compose v2 *(GPU 사용 시 NVIDIA 드라이버 + NVIDIA Container Toolkit)*
- Miniconda 또는 Anaconda
- LibreOffice *(PPTX → PDF 변환용, PowerPoint 불필요)*
  - Ubuntu / WSL: `sudo apt update && sudo apt install -y libreoffice-impress fonts-noto-cjk`
  - macOS: `brew install --cask libreoffice`
  - Windows: `winget install TheDocumentFoundation.LibreOffice`

## 1. 저장소 받기

```bash
git clone <YOUR_REPO_URL>
cd onyx-rag-pipeline
```

## 2. Docker 실행 (Onyx + Ollama)

```bash
cd deployment

# 1) 환경 변수 파일 생성 및 인증 시크릿 발급 (외부 공개 시 DB/S3 비밀번호도 변경)
cp env.template .env
sed -i "s/^USER_AUTH_SECRET=\"\"$/USER_AUTH_SECRET=\"$(openssl rand -hex 32)\"/" .env

# 2) Onyx v5.2.0 이미지 다운로드 및 실행
docker compose pull
docker compose up -d --no-build

# 3) 상태 확인 (api_server, nginx가 healthy 될 때까지 대기)
docker compose ps

# 4) Ollama 실행 (CPU 전용 환경은 docker-compose.ollama.yml의 deploy 블록 삭제 후 실행)
docker compose -f docker-compose.ollama.yml up -d

# 5) LLM 모델 다운로드 (예: 32GB VRAM 기준 qwen3.5:35b / 16GB 이하이면 qwen3.5:9b 또는 qwen3:14b)
docker exec -it ollama ollama pull qwen3.5:35b

cd ..
```

> 기존에 구버전 Onyx(`onyx` 프로젝트) 볼륨이 남아 있으면 인덱스 엔진(Vespa → OpenSearch) 충돌이 날 수 있으므로, 새 환경에서 실행하거나 기존 볼륨을 정리하세요.

## 3. Onyx UI 초기 연결

1. 브라우저에서 `http://localhost:3000` 접속 후 관리자 계정 생성
2. **Admin Panel → Configuration → LLM → Ollama** 선택
   - **API Base URL:** `http://host.docker.internal:11434`
   - 다운로드한 모델(예: `qwen3.5:35b`) 선택 후 **Connect**
   - *(팁: 대형 모델 첫 로딩이 10초를 넘어 타임아웃이 뜨면 아래 명령으로 워밍업한 뒤 다시 **Connect**)*
     ```bash
     docker exec ollama ollama run qwen3.5:35b "hi"
     ```
3. **API Key** 또는 **Personal Access Token(PAT)** 발급 *(CLI 실행 시 `[6] 설정`에서 이메일/비밀번호 로그인도 가능)*

## 4. Conda 가상환경 및 패키지 설치

```bash
conda create -n onyx python=3.12 -y
conda activate onyx
pip install -r requirements.txt
```

*(선택)* 토큰을 미리 저장하려면:

```bash
cp .env.example .env
# .env 파일의 ONYX_API_KEY="" 에 발급한 토큰 입력
```

## 5. CLI 실행 및 사용

1. 변환할 `.pptx` 파일을 `pptx_inbox/` 폴더에 복사
2. CLI 실행:
   ```bash
   conda activate onyx
   python main.py
   ```
3. 메뉴 번호로 작업 진행 (`[1]` 대기 PPTX 조회 → `[2]` PDF 변환 → `[3]` 변환 + Onyx 업로드 → `[4]` 저장된 PDF 업로드 → `[5]` File Connector 관리 → `[6]` 설정)
   - 변환된 PDF는 `pdf_output/`에 저장됩니다.
   - 변환 성공한 원본 PPTX는 `pptx_done/`으로 자동 이동되어 `[1]` 목록에서 제외됩니다.

## 폴더 구조

```text
.
├── main.py                              # Rich 대화형 CLI
├── pipeline.py                          # LibreOffice 변환 & Onyx File Connector API 클라이언트
├── requirements.txt                     # Python 패키지 (rich, requests)
├── .env.example                         # CLI 인증 토큰 템플릿
├── pptx_inbox/                          # 변환 대기 PPT/PPTX 투입 폴더
├── pdf_output/                          # 변환 완료 PDF 저장 폴더
├── pptx_done/                           # 변환 완료 원본 PPT/PPTX 보관 폴더
├── data/nginx/                          # Onyx Nginx 설정 템플릿
└── deployment/
    ├── docker-compose.yml               # Onyx v5.2.0 Compose
    ├── docker-compose.ollama.yml        # Ollama 독립 컨테이너 Compose
    └── env.template                     # Onyx 환경 변수 템플릿 (IMAGE_TAG=v5.2.0)
```
