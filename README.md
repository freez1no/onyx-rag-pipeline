# onyx-rag-pipeline

Onyx v5.2.0 + Ollama + PPTX→PDF 업로드 CLI.

## 0. 사전 설치
- Docker / Docker Compose v2 (GPU는 NVIDIA Container Toolkit 포함)
- Conda
- LibreOffice
  - Ubuntu/WSL: `sudo apt update && sudo apt install -y libreoffice-impress fonts-noto-cjk`
  - macOS: `brew install --cask libreoffice`
  - Windows: `winget install TheDocumentFoundation.LibreOffice`

## 1. Clone
```bash
git clone https://github.com/freez1no/onyx-rag-pipeline.git
cd onyx-rag-pipeline
```

## 2. Docker 실행
```bash
cd deployment
cp env.template .env
sed -i "s/^USER_AUTH_SECRET=\"\"$/USER_AUTH_SECRET=\"$(openssl rand -hex 32)\"/" .env
docker compose pull
docker compose up -d --no-build
docker compose -f docker-compose.ollama.yml up -d
docker exec -it ollama ollama pull qwen3.5:35b
cd ..
```
- CPU 전용은 `deployment/docker-compose.ollama.yml`에서 `deploy` 블록 제거 후 실행함.

## 3. Onyx UI 설정
1. `http://localhost:3000` 접속 → 관리자 계정 생성
2. `Admin Panel → Configuration → LLM → Ollama`
3. API Base URL: `http://host.docker.internal:11434` 입력 → `qwen3.5:35b` 선택 → `Connect`
   - 타임아웃 뜨면 `docker exec ollama ollama run qwen3.5:35b "hi"` 실행 후 다시 `Connect` 누름.
4. API Key 또는 PAT 발급

## 4. Conda 환경 설정
```bash
conda create -n onyx python=3.12 -y
conda activate onyx
pip install -r requirements.txt
```

## 5. 실행
1. `.pptx` 파일을 `pptx_inbox/`에 넣음.
2. 실행:
```bash
conda activate onyx
python main.py
```
3. `[6] 설정`에서 토큰 입력(또는 로그인) 후 번호 선택해서 변환/업로드함.
   - PDF 저장: `pdf_output/`
   - 완료 원본 이동: `pptx_done/`
