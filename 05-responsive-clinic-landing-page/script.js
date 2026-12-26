document.addEventListener('DOMContentLoaded', () => {
  // Mobile menu toggle
  const menuToggle = document.getElementById('menuToggle');
  const navLinks = document.getElementById('navLinks');

  if (menuToggle && navLinks) {
    menuToggle.addEventListener('click', () => {
      navLinks.classList.toggle('open');
    });
    navLinks.querySelectorAll('a').forEach((link) => {
      link.addEventListener('click', () => navLinks.classList.remove('open'));
    });
  }

  // Interactive time slot chips sync with booking form
  const slotChips = document.querySelectorAll('.slot-chip');
  const preferredTimeInput = document.getElementById('preferredTime');

  slotChips.forEach((chip) => {
    chip.addEventListener('click', () => {
      slotChips.forEach((c) => c.classList.remove('active'));
      chip.classList.add('active');
      if (preferredTimeInput) {
        preferredTimeInput.value = chip.dataset.time || chip.textContent.trim();
      }
    });
  });

  // Sync pricing package buttons with select dropdown
  const packageButtons = document.querySelectorAll('[data-package]');
  const serviceSelect = document.getElementById('serviceSelect');

  packageButtons.forEach((btn) => {
    btn.addEventListener('click', () => {
      if (serviceSelect) {
        serviceSelect.value = btn.dataset.package;
      }
    });
  });

  // Booking form handler
  const bookingForm = document.getElementById('bookingForm');
  const feedback = document.getElementById('formFeedback');

  if (bookingForm && feedback) {
    bookingForm.addEventListener('submit', (e) => {
      e.preventDefault();
      const name = document.getElementById('fullName').value.trim();
      const phone = document.getElementById('phone').value.trim();
      const service = serviceSelect ? serviceSelect.value : '';
      const time = preferredTimeInput ? preferredTimeInput.value.trim() : '';

      if (name.length < 2 || phone.length < 8) {
        feedback.className = 'form-feedback error';
        feedback.textContent = 'يرجى إدخال الاسم الكامل ورقم جوال صحيح لتأكيد الحجز.';
        return;
      }

      feedback.className = 'form-feedback success';
      feedback.textContent = `تم استلام طلبك بنجاح يا ${name}! تم حجز (${service}) الساعة ${time} وسنتواصل معك خلال 15 دقيقة.`;
      bookingForm.reset();
    });
  }
});
