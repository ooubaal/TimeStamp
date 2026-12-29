/**
 * Client for communicating with the TimeStamp Google Apps Script Web App API.
 *
 * Security notes:
 * - Public GET endpoints return read-only summary data (no medical certificate links, no PII).
 * - Admin POST endpoints require an Admin Passcode verified server-side against Script Properties.
 * - Passcode is never hardcoded in source code.
 */

export class TimeStampApiClient {
  constructor({ webAppUrl = '', adminPasscode = '' } = {}) {
    this.webAppUrl = webAppUrl.trim();
    this.adminPasscode = adminPasscode;
  }

  isConfigured() {
    return Boolean(this.webAppUrl);
  }

  async getPublicSummary(fiscalYear) {
    return this._get('getPublicSummary', fiscalYear ? { fiscalYear } : {});
  }

  async getUpcomingLeaves(days = 7) {
    return this._get('getUpcomingLeaves', { days });
  }

  async verifyAdmin() {
    return this._post('verifyAdmin', {});
  }

  async getAdminBootstrap(fiscalYear) {
    return this._post('getAdminBootstrap', fiscalYear ? { fiscalYear } : {});
  }

  async upsertEmployee(employee) {
    return this._post('upsertEmployee', { employee });
  }

  async addAdjustment(adjustment) {
    return this._post('addAdjustment', { adjustment });
  }

  async deleteAdjustment(id) {
    return this._post('deleteAdjustment', { id });
  }

  async uploadAttachment({ fileName, mimeType, base64Data, fiscalMonth, employeeId, recordId }) {
    return this._post('uploadAttachment', {
      fileName,
      mimeType,
      base64Data,
      fiscalMonth,
      employeeId,
      recordId,
    });
  }

  async saveReconcileNote(note) {
    return this._post('saveReconcileNote', { note });
  }

  async saveSettings(settings) {
    return this._post('saveSettings', { settings });
  }

  async saveHolidays(holidays) {
    return this._post('saveHolidays', { holidays });
  }

  async sendTeamsTestAlert() {
    return this._post('sendTeamsTestAlert', {});
  }

  async _get(action, params = {}) {
    if (!this.webAppUrl) {
      throw new Error('ยังไม่ได้ตั้งค่า Google Apps Script Web App URL');
    }
    const url = new URL(this.webAppUrl);
    url.searchParams.set('action', action);
    Object.entries(params).forEach(([key, value]) => {
      if (value !== undefined && value !== null && value !== '') {
        url.searchParams.set(key, String(value));
      }
    });

    const response = await fetch(url.toString(), {
      method: 'GET',
      redirect: 'follow',
    });
    return this._parseResponse(response);
  }

  async _post(action, payload = {}) {
    if (!this.webAppUrl) {
      throw new Error('ยังไม่ได้ตั้งค่า Google Apps Script Web App URL');
    }
    // Use text/plain to avoid CORS preflight issues with Google Apps Script Web Apps
    const response = await fetch(this.webAppUrl, {
      method: 'POST',
      redirect: 'follow',
      headers: {
        'Content-Type': 'text/plain;charset=utf-8',
      },
      body: JSON.stringify({
        action,
        adminPasscode: this.adminPasscode,
        ...payload,
      }),
    });
    return this._parseResponse(response);
  }

  async _parseResponse(response) {
    if (!response.ok) {
      throw new Error(`HTTP ${response.status}: ไม่สามารถเชื่อมต่อ Apps Script ได้`);
    }
    const data = await response.json();
    if (!data.ok) {
      throw new Error(data.error || 'เกิดข้อผิดพลาดจากเซิร์ฟเวอร์');
    }
    return data;
  }
}
