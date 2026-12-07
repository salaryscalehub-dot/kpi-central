// إعداد الاتصال بالمشروع الحقيقي. المفتاح هنا هو المفتاح العام (publishable/anon) المصمم للمتصفح،
// وصلاحياته تحكمها سياسات RLS في القاعدة (T15). لا يوضع هنا مفتاح service_role أو secret أبداً.
window.KPI_CONFIG = {
  supabaseUrl: 'https://ogbcuxkniowyhxcmncyg.supabase.co',
  supabaseKey: 'sb_publishable_BH5fa4zJWCdWZ79MByY_YA_-3sRl4DQ' // المفتاح العام (publishable)
};
