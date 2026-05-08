/**
 * 智能 PPT 生成工具 - 前端 API 工具函数
 *
 * 使用方式：
 *   <script src="script.js"></script>
 *
 * 所有 HTML 页面也各自有内联脚本，此文件提供共享的通用函数。
 */

const API_BASE = 'http://127.0.0.1:5000';

// ── 认证 ──

function getToken() {
    return localStorage.getItem('token');
}

function getEmail() {
    return localStorage.getItem('email');
}

function requireAuth() {
    if (!getToken()) {
        window.location.href = 'login.html';
    }
}

function logout() {
    localStorage.clear();
    window.location.href = 'login.html';
}

// ── HTTP 请求 ──

async function apiGet(path) {
    const res = await fetch(`${API_BASE}${path}`);
    return res.json();
}

async function apiPost(path, body, isJson = true) {
    const opts = {
        method: 'POST',
    };
    if (isJson) {
        opts.headers = { 'Content-Type': 'application/json' };
        opts.body = JSON.stringify(body);
    } else {
        opts.body = body; // FormData
    }
    const res = await fetch(`${API_BASE}${path}`, opts);
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || '请求失败');
    return data;
}

// ── PPT 操作 ──

async function generatePpt(formData) {
    return apiPost('/api/ppt/generate', formData, false);
}

async function getTaskStatus(taskId) {
    return apiGet(`/api/ppt/status/${taskId}`);
}

function getDownloadUrl(taskId) {
    return `${API_BASE}/api/ppt/download/${taskId}`;
}
