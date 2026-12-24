/**
 * =========================================================================
 * CẦU NỐI XÁC THỰC SSO 2 CHIỀU & NẠP DANH SÁCH AN TOÀN (PHIÊN BẢN 2.0)
 * Liên kết trực tiếp giữa Góc Tự Học, Ôn Tập Ngữ Văn 12 (nguvan12)
 * và Nhật Kí Đánh Giá Thường Xuyên (so-diem-12 v2.2)
 * -------------------------------------------------------------------------
 * 1. Xác thực chữ ký Google id_token + Mã phiên HMAC-SHA256 từ máy chủ so-diem-12.
 * 2. Đăng nhập Google trực tiếp ở BẤT KỲ ứng dụng nào (nguvan12 hoặc so-diem-12)
 *    đều tự động đồng bộ sang ứng dụng còn lại.
 * 3. Loại bỏ hoàn toàn mã PIN tĩnh và hộp thoại gõ email giả mạo Giáo viên.
 * 4. Nạp danh sách lớp & học sinh trực tiếp từ Google Sheets sau khi đăng nhập
 *    (0% họ tên học sinh lưu công khai trên GitHub).
 * =========================================================================
 */
(function (global) {
  'use strict';

  const SSO_CONFIG = {
    soDiemApiUrl: 'https://script.google.com/macros/s/AKfycbwAjPSnGDJt6_SAoiolcDkd0BJv8IMY5ovTK9D2MvzIqJj85oq1y5z8pM7Wmf5oHqZ2/exec',
    soDiemAppUrl: 'https://duyban86-svg.github.io/so-diem-12/',
    soDiemSheetUrl: 'https://docs.google.com/spreadsheets/d/11s3QtsIdAM2olvElo2SWEPtAquBWef70r4HS7FVO5bY/edit',
    googleClientId: '379511470217-348sa1feq99bcfmbft5912o9df1v0ne0.apps.googleusercontent.com'
  };

  let verifiedSessionCache = null; // { valid, isTeacher, email, name, picture, bound, student }
  let gsiInitialized = false;
  let activeLoginCallback = null;

  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function getSessionToken() {
    return localStorage.getItem('app_session_token') || '';
  }

  function isLocalTokenUnexpired() {
    const token = getSessionToken();
    if (!token) return false;
    const expSec = parseInt(localStorage.getItem('app_session_exp') || '0', 10);
    if (expSec > 0 && expSec <= Math.floor(Date.now() / 1000)) {
      return false;
    }
    return true;
  }

  function getStoredUser() {
    try {
      const s = localStorage.getItem('app_logged_user');
      return s ? JSON.parse(s) : null;
    } catch (e) {
      return null;
    }
  }

  function getStoredBoundStudent() {
    try {
      const s = localStorage.getItem('app_bound_student');
      return s ? JSON.parse(s) : null;
    } catch (e) {
      return null;
    }
  }

  function clearSession() {
    verifiedSessionCache = null;
    localStorage.removeItem('app_session_token');
    localStorage.removeItem('app_session_exp');
    localStorage.removeItem('app_logged_user');
    localStorage.removeItem('app_bound_student');
    try { sessionStorage.removeItem('app_students_roster_v2'); } catch (e) {}
  }

  async function callSoDiemApi(payload) {
    const bodyObj = Object.assign({}, payload);
    const token = getSessionToken();
    if (token && !bodyObj.sessionToken && payload.action !== 'auth_login') {
      bodyObj.sessionToken = token;
    }

    const res = await fetch(SSO_CONFIG.soDiemApiUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(bodyObj),
      redirect: 'follow'
    });
    const text = await res.text();
    let data = null;
    try {
      data = JSON.parse(text);
    } catch (e) {
      throw new Error('Phản hồi từ máy chủ xác thực không hợp lệ.');
    }
    if (data && data.authError) {
      clearSession();
    }
    return data;
  }

  function saveRosterCache(students, classes) {
    if (!Array.isArray(students)) return;
    try {
      sessionStorage.setItem('app_students_roster_v2', JSON.stringify({
        classes: Array.isArray(classes) ? classes : [],
        students: students,
        savedAt: Date.now()
      }));
    } catch (e) {}
  }

  function buildStudentsDatabase(studentsArr, includeTeacherTestClass) {
    const db = {};
    if (includeTeacherTestClass) {
      const u = getStoredUser();
      db['TEST'] = [
        { stt: 'GV', name: (u && u.name) ? (u.name + ' (Giáo viên)') : 'Giáo viên (Kiểm thử)' }
      ];
    }
    if (Array.isArray(studentsArr)) {
      studentsArr.forEach(function (s) {
        if (!s || !s.lop || !s.name) return;
        const cls = String(s.lop).trim();
        if (!db[cls]) db[cls] = [];
        db[cls].push({ stt: s.stt, name: String(s.name).trim(), maHS: s.maHS || '' });
      });
    }
    return db;
  }

  /**
   * Xác thực phiên hiện tại trực tiếp với máy chủ so-diem-12 (kiểm tra chữ ký HMAC-SHA256).
   * Tuyệt đối KHÔNG tin vào chuỗi email tự ghi trong localStorage khi không có sessionToken hợp lệ.
   */
  async function verifySessionWithServer(forceRefresh) {
    if (verifiedSessionCache && !forceRefresh) {
      return verifiedSessionCache;
    }

    if (!isLocalTokenUnexpired()) {
      clearSession();
      verifiedSessionCache = { valid: false, isTeacher: false, bound: false, student: null, user: null };
      return verifiedSessionCache;
    }

    try {
      const data = await callSoDiemApi({ action: 'check_email' });
      if (!data || data.status !== 'success') {
        verifiedSessionCache = { valid: false, isTeacher: false, bound: false, student: null, user: null };
        return verifiedSessionCache;
      }

      const storedUser = getStoredUser() || {};
      const isTeacher = !!data.isTeacher;
      const boundStudent = isTeacher ? null : (data.bound && data.student ? data.student : null);

      const syncedUser = {
        email: (boundStudent && boundStudent.email) || storedUser.email || '',
        name: storedUser.name || (boundStudent ? boundStudent.name : ''),
        picture: storedUser.picture || '',
        sub: storedUser.sub || '',
        isTeacher: isTeacher
      };
      if (syncedUser.email) {
        localStorage.setItem('app_logged_user', JSON.stringify(syncedUser));
      }
      if (boundStudent) {
        localStorage.setItem('app_bound_student', JSON.stringify(boundStudent));
      } else if (isTeacher) {
        localStorage.removeItem('app_bound_student');
      }

      verifiedSessionCache = {
        valid: true,
        isTeacher: isTeacher,
        bound: !!boundStudent,
        student: boundStudent,
        user: syncedUser
      };
      return verifiedSessionCache;
    } catch (err) {
      console.warn('SSOBridge verify error:', err);
      return { valid: false, networkError: true, isTeacher: false, bound: false, student: null, user: null };
    }
  }

  /**
   * Đăng nhập Google trực tiếp trên nguvan12 (gửi id_token sang so-diem-12 v2.1 để cấp HMAC sessionToken)
   */
  async function loginWithGoogleIdToken(idToken) {
    const authData = await callSoDiemApi({
      action: 'auth_login',
      id_token: idToken
    });
    if (!authData || authData.status !== 'success' || !authData.sessionToken) {
      throw new Error((authData && authData.message) || 'Xác thực Google thất bại.');
    }

    localStorage.setItem('app_session_token', authData.sessionToken);
    if (authData.exp) localStorage.setItem('app_session_exp', String(authData.exp));

    const u = authData.user || {};
    const loggedUser = {
      email: String(u.email || '').toLowerCase(),
      name: u.name || u.email || '',
      picture: u.picture || '',
      sub: u.sub || '',
      isTeacher: !!u.isTeacher
    };
    localStorage.setItem('app_logged_user', JSON.stringify(loggedUser));

    if (!loggedUser.isTeacher && authData.bound && authData.student) {
      localStorage.setItem('app_bound_student', JSON.stringify(authData.student));
    } else {
      localStorage.removeItem('app_bound_student');
    }

    if (Array.isArray(authData.students)) {
      saveRosterCache(authData.students, authData.classes);
    }

    verifiedSessionCache = {
      valid: true,
      isTeacher: loggedUser.isTeacher,
      bound: !loggedUser.isTeacher && !!(authData.bound && authData.student),
      student: (!loggedUser.isTeacher && authData.bound && authData.student) ? authData.student : null,
      user: loggedUser
    };
    return verifiedSessionCache;
  }

  /**
   * Nạp danh sách học sinh an toàn từ bộ đệm phiên hoặc máy chủ Google Sheets (chỉ sau khi đăng nhập)
   */
  async function loadStudentsDatabase(includeTeacherTestClass) {
    if (!isLocalTokenUnexpired()) {
      return buildStudentsDatabase([], false);
    }

    try {
      const cached = sessionStorage.getItem('app_students_roster_v2');
      if (cached) {
        const parsed = JSON.parse(cached);
        if (parsed && Array.isArray(parsed.students) && parsed.students.length > 0) {
          return buildStudentsDatabase(parsed.students, includeTeacherTestClass);
        }
      }
    } catch (e) {}

    try {
      const data = await callSoDiemApi({ action: 'get_students_list' });
      if (data && data.status === 'success' && Array.isArray(data.students)) {
        saveRosterCache(data.students, data.classes);
        return buildStudentsDatabase(data.students, includeTeacherTestClass);
      }
    } catch (err) {
      console.warn('SSOBridge roster load error:', err);
    }

    return buildStudentsDatabase([], includeTeacherTestClass);
  }

  /**
   * Khởi tạo & hiển thị nút Đăng nhập Google chính thức ngay trên các trang nguvan12
   */
  function renderGoogleSignInButton(containerEl, onSuccess, onError) {
    if (!containerEl) return;
    activeLoginCallback = { onSuccess: onSuccess, onError: onError };

    function tryRender(attemptsLeft) {
      if (global.google && global.google.accounts && global.google.accounts.id) {
        if (!gsiInitialized) {
          global.google.accounts.id.initialize({
            client_id: SSO_CONFIG.googleClientId,
            callback: async function (response) {
              if (!response || !response.credential) return;
              try {
                const session = await loginWithGoogleIdToken(response.credential);
                if (activeLoginCallback && typeof activeLoginCallback.onSuccess === 'function') {
                  activeLoginCallback.onSuccess(session);
                }
              } catch (err) {
                if (activeLoginCallback && typeof activeLoginCallback.onError === 'function') {
                  activeLoginCallback.onError(err);
                } else {
                  alert('❌ ' + (err && err.message ? err.message : 'Đăng nhập Google thất bại!'));
                }
              }
            }
          });
          gsiInitialized = true;
        }
        containerEl.innerHTML = '';
        global.google.accounts.id.renderButton(containerEl, {
          theme: 'filled_blue',
          size: 'medium',
          shape: 'pill',
          text: 'signin_with',
          locale: 'vi'
        });
      } else if (attemptsLeft > 0) {
        setTimeout(function () { tryRender(attemptsLeft - 1); }, 350);
      } else {
        containerEl.innerHTML = '<a href="' + SSO_CONFIG.soDiemAppUrl + '" style="padding:7px 14px;background:#2563eb;color:#fff;border-radius:999px;font-size:0.8rem;font-weight:700;text-decoration:none;display:inline-flex;align-items:center;gap:6px;">🔐 Đăng nhập Google tại Nhật Kí Đánh Giá</a>';
      }
    }

    tryRender(15);
  }

  global.SSOBridge = {
    config: SSO_CONFIG,
    escapeHtml: escapeHtml,
    getSessionToken: getSessionToken,
    isLocalTokenUnexpired: isLocalTokenUnexpired,
    getStoredUser: getStoredUser,
    getStoredBoundStudent: getStoredBoundStudent,
    clearSession: clearSession,
    verifySessionWithServer: verifySessionWithServer,
    loginWithGoogleIdToken: loginWithGoogleIdToken,
    loadStudentsDatabase: loadStudentsDatabase,
    renderGoogleSignInButton: renderGoogleSignInButton
  };
})(window);
