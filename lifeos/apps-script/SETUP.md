# LifeOS Google Sheet बॅकअप: एकदाच करायची सेटिंग (५ मिनिटे)

1. https://sheets.google.com वर नवीन रिकामी Sheet बनवा, नाव द्या `LifeOS बॅकअप`.
2. वर **Extensions → Apps Script** दाबा.
3. तेथील जुना कोड पुसून `Code.gs` मधील सगळा कोड चिकटवा.
4. वरच्या `var KEY = '...'` मध्ये स्वतःचा पासवर्ड लिहा (उदा. `rani-2026-xyz`). हा पासवर्ड कुणाला सांगू नका.
5. **Save** करा. नंतर वर उजवीकडे **Deploy → New deployment** दाबा.
   - प्रकार (गियर चिन्ह): **Web app**
   - Execute as: **Me**
   - Who has access: **Anyone**
   - **Deploy** दाबा; परवानगी मागितल्यास तुमचे Google खाते निवडून "Allow" करा.
   (Advanced/unsafe असा इशारा आला तर: Advanced → Go to project → Allow.)
6. मिळालेली **Web app URL** कॉपी करा (`https://script.google.com/macros/s/…/exec` असते).
7. **सेटअप कोड** = URL + `#` + पासवर्ड, म्हणजे:
   `https://script.google.com/macros/s/…/exec#rani-2026-xyz`
8. LifeOS app → **नोंद** टॅब → **Google Sheet बॅकअप सुरू करा** → हा कोड चिकटवा → **जोडा**.
9. हा सेटअप कोड Notes मध्ये सुरक्षित ठेवा. app काढून पुन्हा बसवला तर फक्त हा कोड चिकटवला की सगळी कामे परत येतात.

माहिती कशी साठते: मूळ माहिती `_data` या लपवलेल्या पानात, आणि वाचण्यासाठी `कामे` व `नोंद` पाने आपोआप भरतात.
