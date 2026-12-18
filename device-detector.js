/**
 * device-detector.js
 * ตรวจจับและแยกอุปกรณ์ระหว่าง Desktop/Notebook กับ Mobile และ Tablet (iPhone, Android Phone, iPad, Android Tablet)
 * รองรับ iPadOS ที่เปิดโหมด Request Desktop Website (รายงาน UA เป็น Macintosh แต่มี TouchPoints > 1)
 * กฎสำคัญ: หากเป็น Desktop จะไม่เพิ่ม Class ใดๆ และไม่แก้ไขพฤติกรรมของระบบเดิม 100%
 */
(function () {
  'use strict';

  function detectTouchDeviceProfile() {
    var ua = navigator.userAgent || '';
    var platform = navigator.platform || '';
    var maxTouchPoints = navigator.maxTouchPoints || 0;

    // 1. ตรวจสอบ iPhone / iPod
    var isIPhone = /iPhone|iPod/i.test(ua);

    // 2. ตรวจสอบ iPad (รองรับทั้ง UA เก่า และ iPadOS 13+ โหมด Request Desktop Website ที่ส่ง UA เป็น MacIntel)
    var isIPadUA = /iPad/i.test(ua);
    var isIPadDesktopMode = (/Macintosh/i.test(ua) || platform === 'MacIntel') && maxTouchPoints > 1;
    var isIPad = isIPadUA || isIPadDesktopMode;

    // 3. ตรวจสอบ Android Smartphone vs Android Tablet
    var isAndroid = /Android/i.test(ua);
    var isAndroidMobile = isAndroid && /Mobile/i.test(ua);
    var isAndroidTablet = isAndroid && !/Mobile/i.test(ua);

    // 4. ตรวจสอบ Tablet อื่นๆ (เช่น Silk, PlayBook, หรือจอสัมผัสขนาดใหญ่ที่ไม่ใช่ Windows/Linux Desktop)
    var isGenericTablet = /Tablet|PlayBook|Silk/i.test(ua);

    // สรุปกลุ่มอุปกรณ์
    var isMobile = isIPhone || isAndroidMobile;
    var isTablet = isIPad || isAndroidTablet || isGenericTablet;

    // หากไม่ใช่ Mobile และไม่ใช่ Tablet -> ถือเป็น Desktop / Notebook 100%
    if (!isMobile && !isTablet) {
      return {
        type: 'desktop',
        isTouch: false,
        isMobile: false,
        isTablet: false,
        os: 'desktop'
      };
    }

    var os = 'other';
    if (isIPhone || isIPad) os = 'ios';
    else if (isAndroid) os = 'android';

    var deviceModel = 'unknown-touch';
    if (isIPhone) deviceModel = 'iphone';
    else if (isAndroidMobile) deviceModel = 'android-phone';
    else if (isIPad) deviceModel = 'ipad';
    else if (isAndroidTablet) deviceModel = 'android-tablet';

    return {
      type: isTablet ? 'tablet' : 'mobile',
      model: deviceModel,
      isTouch: true,
      isMobile: isMobile,
      isTablet: isTablet,
      os: os
    };
  }

  function applyDeviceClasses() {
    var profile = detectTouchDeviceProfile();
    var root = document.documentElement;

    // เก็บข้อมูลโปรไฟล์ไว้สำหรับตรวจสอบ (Read-only)
    window.__PEA_DEVICE_PROFILE__ = profile;

    // หากเป็น Desktop: ห้ามเพิ่ม Class ใดๆ เด็ดขาด เพื่อคงค่าเริ่มต้น 100%
    if (!profile.isTouch) {
      root.classList.remove(
        'is-touch-device',
        'mobile-device',
        'tablet-device',
        'mobile-tablet-print',
        'device-iphone',
        'device-android-phone',
        'device-ipad',
        'device-android-tablet',
        'os-ios',
        'os-android',
        'touch-portrait',
        'touch-landscape'
      );
      return;
    }

    // เพิ่ม Class เฉพาะ Mobile และ Tablet
    root.classList.add('is-touch-device', 'mobile-tablet-print');

    if (profile.isMobile) {
      root.classList.add('mobile-device');
    }
    if (profile.isTablet) {
      root.classList.add('tablet-device');
    }
    if (profile.os === 'ios') {
      root.classList.add('os-ios');
    } else if (profile.os === 'android') {
      root.classList.add('os-android');
    }
    if (profile.model) {
      root.classList.add('device-' + profile.model);
    }

    // อัปเดตแนวตั้ง/แนวนอน สำหรับ iPad และ Mobile
    updateTouchOrientation(root);
  }

  function updateTouchOrientation(root) {
    if (!root.classList.contains('is-touch-device')) return;
    var isLandscape = window.innerWidth > window.innerHeight;
    root.classList.toggle('touch-landscape', isLandscape);
    root.classList.toggle('touch-portrait', !isLandscape);
  }

  // รันทันทีตั้งแต่โหลด <head> เพื่อให้ Class พร้อมก่อน Render และก่อน window.print()
  applyDeviceClasses();

  // อัปเดตแนวหน้าจอเมื่อหมุนเครื่อง iPhone / iPad
  window.addEventListener('resize', function () {
    updateTouchOrientation(document.documentElement);
  }, { passive: true });

  window.addEventListener('orientationchange', function () {
    setTimeout(function () {
      updateTouchOrientation(document.documentElement);
    }, 60);
  }, { passive: true });

  // ยืนยันว่า Class ถูกติดตั้งครบถ้วนก่อนเข้าสู่กระบวนการพิมพ์บน Mobile/Tablet เสมอ
  window.addEventListener('beforeprint', function () {
    applyDeviceClasses();
  });
})();