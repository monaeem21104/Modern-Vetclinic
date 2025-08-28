// تحسينات الأداء للعيادة البيطرية
console.log('تم تحميل ملف JavaScript بنجاح! 🚀');

// تحسين التمرير
document.addEventListener('DOMContentLoaded', function() {
    
    // تحسين التمرير السلس
    document.querySelectorAll('a[href^="#"]').forEach(anchor => {
        anchor.addEventListener('click', function (e) {
            e.preventDefault();
            const target = document.querySelector(this.getAttribute('href'));
            if (target) {
                target.scrollIntoView({
                    behavior: 'smooth',
                    block: 'start'
                });
            }
        });
    });

    // تحسين الأداء للصور
    const images = document.querySelectorAll('img');
    images.forEach(img => {
        img.loading = 'lazy';
        img.decoding = 'async';
    });

    // تحسين النافبار للموبايل
    const mobileMenuBtn = document.querySelector('.md\\:hidden');
    const navMenu = document.querySelector('.hidden.md\\:flex');
    
    if (mobileMenuBtn && navMenu) {
        mobileMenuBtn.addEventListener('click', function() {
            navMenu.classList.toggle('hidden');
            navMenu.classList.toggle('flex');
            navMenu.classList.toggle('flex-col');
            navMenu.classList.toggle('absolute');
            navMenu.classList.toggle('top-full');
            navMenu.classList.toggle('left-0');
            navMenu.classList.toggle('w-full');
            navMenu.classList.toggle('bg-green-700');
            navMenu.classList.toggle('p-4');
            navMenu.classList.toggle('space-y-4');
        });
    }

    console.log('تم تطبيق جميع التحسينات! ✨');
});
