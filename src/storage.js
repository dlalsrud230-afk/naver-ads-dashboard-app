import { createClient } from "@supabase/supabase-js";

const url = import.meta.env.VITE_SUPABASE_URL;
const anonKey = import.meta.env.VITE_SUPABASE_ANON_KEY;

if (!url || !anonKey) {
  // eslint-disable-next-line no-console
  console.error(
    "Supabase 환경변수가 설정되지 않았습니다. .env 파일에 VITE_SUPABASE_URL, VITE_SUPABASE_ANON_KEY를 넣어주세요."
  );
}

const supabase = createClient(url, anonKey);

// 기존 Claude 아티팩트의 window.storage와 동일한 사용법(get/set)을 유지하기 위한 래퍼입니다.
// 팀 전체가 공유하는 단일 키-값 테이블(kv_store)을 사용합니다.
export const storage = {
  async get(key) {
    const { data, error } = await supabase
      .from("kv_store")
      .select("value")
      .eq("key", key)
      .maybeSingle();
    if (error) throw error;
    if (!data) return null;
    return { key, value: data.value };
  },

  async set(key, value) {
    const { error } = await supabase
      .from("kv_store")
      .upsert({ key, value }, { onConflict: "key" });
    if (error) throw error;
    return { key, value };
  },
};
