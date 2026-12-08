(() => {
  const origin = 'https://performance-app.nsl-system.com';
  const token = new URLSearchParams(location.search).get('casePdf');
  if (!token || !window.opener) return;

  window.nslSaveCasePdf = (kind, file, fileName) => new Promise((resolve, reject) => {
    const opener = window.opener;
    if (!opener || opener.closed) {
      reject(Error('実績管理のタブを開いた状態で、案件修正から作成ページを開き直してください。'));
      return;
    }

    function receive(event) {
      if (event.origin !== origin || event.source !== opener || event.data?.token !== token
          || event.data.type !== 'nsl-case-pdf-result') return;
      clearTimeout(timer);
      window.removeEventListener('message', receive);
      if (event.data.ok) resolve(event.data.message);
      else reject(Error(event.data.message || '案件に保存できませんでした。'));
    }
    const timer = setTimeout(() => {
      window.removeEventListener('message', receive);
      reject(Error('実績管理から保存結果が届きませんでした。案件の表示ボタンを確認してください。'));
    }, 60000);
    window.addEventListener('message', receive);
    opener.postMessage({type:'nsl-case-pdf', token, kind, file, fileName}, origin);
  });
})();
