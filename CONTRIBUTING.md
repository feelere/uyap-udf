# Katkı / Contributing

**Türkçe.** Hata bildirimi ve çekme isteği (pull request) memnuniyetle karşılanır.

1. Depoyu çatallayın, `python -m pip install -e ".[dev]"` ile kurun.
2. Değişikliğinizi bir testle birlikte yapın; `python -m pytest -q` yeşil kalmalı.
3. **Gerçek dava evrakı, kişi adı, T.C. kimlik no, IBAN, adres ya da esas numarası eklemeyin.** Test ve örnekler yalnız
   açıkça uydurma metin kullanır (ör. «Deneme Örnekoğlu», «2099/0 Esas»). Bir hatayı gerçek bir UDF'de gördüyseniz
   aynı yapıyı sentetik metinle yeniden üretin.
4. UDF yapısıyla ilgili bir varsayım ekliyorsanız, UYAP Doküman Editörü'nde açılıp açılmadığını PR açıklamasında belirtin.

**English.** Bug reports and pull requests are welcome.

1. Fork, then install with `python -m pip install -e ".[dev]"`.
2. Add a test with your change; `python -m pytest -q` must stay green.
3. **Never commit real court documents or personal data** (names, national ID numbers, IBANs, addresses, case
   numbers). Tests and examples use clearly fictitious text only. If you hit a bug on a real UDF, reproduce the same
   structure with synthetic text.
4. If you change an assumption about the UDF structure, say in the PR whether the result opens in UYAP Doküman Editörü.
