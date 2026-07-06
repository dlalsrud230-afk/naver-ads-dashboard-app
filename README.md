# 네이버 검색광고 운영 대시보드 (배포용)

## 1. Supabase 무료 저장소 만들기
1. https://supabase.com 접속 → 무료 가입 → New Project
2. 프로젝트 생성 후, 왼쪽 메뉴 SQL Editor에서 아래 SQL 실행:

```sql
create table kv_store (
  key text primary key,
  value text
);
alter table kv_store enable row level security;
create policy "public read" on kv_store for select using (true);
create policy "public write" on kv_store for insert with check (true);
create policy "public update" on kv_store for update using (true);
```

3. 왼쪽 메뉴 Project Settings → API 에서 `Project URL`과 `anon public` 키 복사

## 2. 환경변수 설정
`.env.example`을 복사해서 `.env` 파일을 만들고 값 채우기:
```
VITE_SUPABASE_URL=복사한 Project URL
VITE_SUPABASE_ANON_KEY=복사한 anon public 키
```

## 3. 로컬 테스트 (선택)
```
npm install
npm run dev
```

## 4. GitHub에 올리기
이 폴더 전체를 새 GitHub 저장소에 업로드 (.env는 올리지 마세요, .gitignore에 이미 포함됨)

## 5. Vercel 배포
1. https://vercel.com 가입 (GitHub 계정으로 로그인 가능)
2. New Project → 방금 만든 저장소 선택
3. Environment Variables에 아래 2개 추가:
   - VITE_SUPABASE_URL
   - VITE_SUPABASE_ANON_KEY
4. Deploy 클릭

배포되면 `https://프로젝트명.vercel.app` 주소가 생기고, 팀원 누구나 그 주소로 접속하면 됩니다.
