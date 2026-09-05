import { useEffect, useState } from 'react';

export default function OfflineStatus() {
  const [status, setStatus] = useState('正在准备离线使用，请保持联网…');
  const [online, setOnline] = useState(navigator.onLine);
  const [update, setUpdate] = useState(false);
  useEffect(() => {
    let disposed = false;
    let registration;
    const check = async () => {
      if (disposed) return;
      setOnline(navigator.onLine);
      const worker = navigator.serviceWorker?.controller;
      if (!worker) return;
      const channel = new MessageChannel();
      const timer = setTimeout(() => {
        channel.port1.close();
        if (!disposed) setStatus('暂未确认离线就绪，请联网后重新打开');
      }, 8000);
      channel.port1.onmessage = ({ data }) => {
        clearTimeout(timer);
        channel.port1.close();
        if (!disposed) setStatus(data.ready ? '离线功能已就绪' : '离线文件不完整，请联网后重新打开');
      };
      worker.postMessage({ type: 'CHECK_OFFLINE', online: navigator.onLine }, [channel.port2]);
    };
    const register = async () => {
      if (!import.meta.env.PROD) return setStatus('本地开发模式；构建预览后可测试离线');
      if (!('serviceWorker' in navigator) || !window.isSecureContext) return setStatus('当前环境不支持离线，请使用 HTTPS 和 Safari');
      // An update request may hang offline; inspect the controlling worker first.
      await check();
      try {
        registration = await navigator.serviceWorker.register('/sw.js', { updateViaCache: 'none' });
        if (disposed) return;
        setUpdate(Boolean(registration.waiting));
        registration.onupdatefound = () => {
          const worker = registration.installing;
          worker.onstatechange = () => {
            if (disposed) return;
            if (worker.state === 'installed') setUpdate(Boolean(registration.waiting && navigator.serviceWorker.controller));
            if (worker.state === 'redundant') setStatus('本次离线下载失败，请联网后重新打开');
          };
        };
        await check();
      } catch {
        if (!disposed) {
          if (navigator.serviceWorker.controller) await check();
          else setStatus('离线准备失败，请保持联网后重新打开');
        }
      }
    };
    void register();
    navigator.serviceWorker?.addEventListener('controllerchange', check);
    window.addEventListener('online', check);
    window.addEventListener('offline', check);
    window.addEventListener('pageshow', check);
    return () => {
      disposed = true;
      if (registration) registration.onupdatefound = null;
      navigator.serviceWorker?.removeEventListener('controllerchange', check);
      window.removeEventListener('online', check);
      window.removeEventListener('offline', check);
      window.removeEventListener('pageshow', check);
    };
  }, []);
  return <aside className="mx-4 mt-3 rounded-lg border border-purple-200 bg-purple-50 p-3 text-xs text-purple-900" aria-live="polite">
    <p className="font-bold">{status}{!online && ' · 当前无网络'}</p>
    <details className="mt-1"><summary>苹果手机安装与备份说明</summary>
      <p className="mt-2">Safari 分享 → 添加到主屏幕。首次从桌面图标打开时请保持联网，等到离线就绪，再开启飞行模式测试。若桌面应用没有旧账本，请导入之前保存的 JSON 备份。</p>
      <p className="mt-2">离线文件不等于账本备份，请每天在设置中下载 JSON。清理网站数据或系统回收缓存后可能需要重新联网加载。</p>
    </details>
    {update && <p className="mt-2">新版已下载。请保存当前记录，再关闭此网站的所有标签页和桌面应用，重新打开即可更新。</p>}
  </aside>;
}
