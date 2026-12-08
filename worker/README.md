# نسخة الـ Worker (بديل، مش منشور)

الصفحة الحالية بتاخد نتيجة التلميذ من `functions/api/result.js` (Pages Function) وبياناتها المشفرة في `functions/_data.js`.

النسخة اللي في الفولدر ده هي نفس الـ API بس على Worker مستقل، ومحتاجة توكن كلاودفلير فيه صلاحية **Account → Workers Scripts → Edit** عشان تتنشر:

    CLOUDFLARE_ACCOUNT_ID=<account id> CLOUDFLARE_API_TOKEN=<token> node deploy.mjs

ميزتها إن البحث فيها بيقبل جزء من الاسم (لو طابق تلميذ واحد بس) وبيرجّع عدد النتائج لو أكتر من واحد، بدل ما يطلب الاسم الرباعي كامل زي النسخة الحالية. البيانات بتتحط جوه الـ Worker مش في المستودع.
