// إعداد الاتصال بالمشروع الحقيقي. المفتاح هنا هو المفتاح العام (publishable/anon) المصمم للمتصفح،
// وصلاحياته تحكمها سياسات RLS في القاعدة (T15). لا يوضع هنا مفتاح service_role أو secret أبداً.
window.KPI_CONFIG = {
  supabaseUrl: 'https://ogbcuxkniowyhxcmncyg.supabase.co',
  supabaseKey: '' // يُملأ بالمفتاح العام للمشروع
};
