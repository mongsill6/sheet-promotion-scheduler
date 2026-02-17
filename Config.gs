/**
 * sheet-promotion-scheduler - Config.gs
 * 설정 파일
 */

const CONFIG = {
  // 시트 이름
  SHEET: {
    PROMOTIONS: '프로모션일정',
    DASHBOARD: '대시보드',
    PERFORMANCE: '성과기록'
  },

  // 헤더 정의
  HEADERS: {
    PROMOTIONS: [
      'ID', '프로모션명', '채널', '시작일', '종료일',
      '할인율(%)', '할인유형', '상태', 'D-day',
      '담당자', '메모', '캘린더등록', '생성일'
    ],
    PERFORMANCE: [
      'ID', '프로모션ID', '프로모션명', '채널', '기간',
      '매출(원)', '주문수', '할인금액(원)', 'ROAS(%)', '메모'
    ],
    DASHBOARD: [
      '구분', '건수', '비율(%)'
    ]
  },

  // 상태 값
  STATUS: {
    SCHEDULED: '예정',
    ACTIVE: '진행중',
    ENDED: '종료',
    CANCELLED: '취소'
  },

  // 채널 목록
  CHANNELS: [
    '쿠팡', '네이버', '11번가', 'G마켓', '옥션',
    '위메프', '티몬', '자사몰', 'SSG', '롯데ON'
  ],

  // 알림 설정
  ALERT: {
    DAYS_BEFORE_START: 3,   // 시작 N일 전 알림
    DAYS_BEFORE_END: 1,     // 종료 N일 전 알림
    EMAIL: Session.getEffectiveUser().getEmail()
  },

  // 색상
  COLORS: {
    HEADER: '#1a73e8',
    HEADER_TEXT: '#ffffff',
    ACTIVE: '#e6f4ea',
    SCHEDULED: '#e8f0fe',
    ENDED: '#f1f3f4',
    CANCELLED: '#fce8e6',
    WARNING: '#fef7e0'
  }
};
