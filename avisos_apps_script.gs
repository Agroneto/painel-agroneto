/**
 * Avisos do Painel Agroneto (Google Apps Script, conta agroneto.sistema@gmail.com).
 *
 * Depois de cada atualização do painel (6h31 e 18h31), confere no GitHub se o
 * dados.json foi atualizado há pouco e, se foi, manda uma notificação pelo
 * OneSignal para todos os celulares que ativaram os avisos.
 *
 * Configuração: Configurações do projeto → Propriedades do script →
 *   ONESIGNAL_KEY = chave de API do OneSignal (App API Key / REST API Key).
 * Depois, executar uma vez a função instalarHorarios.
 */
const APP_ID = '25f2a2fc-35a4-4431-b6f2-8ae9425849a6';
const PAINEL = 'https://agroneto.github.io/painel-agroneto/';
const COMMITS = 'https://api.github.com/repos/Agroneto/painel-agroneto/commits?path=dados.json&per_page=1';
const JANELA_MIN = 60; // só avisa se o painel foi atualizado nos últimos 60 minutos

/** Roda pelos horários: avisa só se houve atualização recente. */
function avisarSeAtualizou() {
  const quando = ultimaAtualizacao_();
  if (quando && (Date.now() - quando.getTime()) / 60000 > JANELA_MIN) {
    console.log('Painel não foi atualizado agora (última: ' + quando + '). Sem aviso.');
    return;
  }
  enviar_('Números atualizados. Toque para ver o faturamento de hoje.');
}

/** Para testar: manda um aviso agora, sem conferir o GitHub. */
function testarAviso() {
  enviar_('Teste: os avisos do painel estão funcionando ✅');
}

/** Executar uma vez: cria os dois horários diários (perto de 6h50 e 18h50). */
function instalarHorarios() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'avisarSeAtualizou')
    .forEach(t => ScriptApp.deleteTrigger(t));
  [6, 18].forEach(h => ScriptApp.newTrigger('avisarSeAtualizou')
    .timeBased().everyDays(1).atHour(h).nearMinute(50)
    .inTimezone('America/Fortaleza').create());
  console.log('Horários criados: todo dia perto de 6h50 e 18h50.');
}

function ultimaAtualizacao_() {
  try {
    const r = UrlFetchApp.fetch(COMMITS, { muteHttpExceptions: true, headers: { 'User-Agent': 'painel-agroneto-avisos' } });
    if (r.getResponseCode() !== 200) return null; // sem conferir: avisa assim mesmo
    const c = JSON.parse(r.getContentText())[0];
    return c ? new Date(c.commit.committer.date) : null;
  } catch (e) {
    return null;
  }
}

function enviar_(texto) {
  const chave = PropertiesService.getScriptProperties().getProperty('ONESIGNAL_KEY');
  if (!chave) throw new Error('Falta a propriedade ONESIGNAL_KEY nas configurações do projeto.');
  const r = UrlFetchApp.fetch('https://api.onesignal.com/notifications?c=push', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Key ' + chave },
    muteHttpExceptions: true,
    payload: JSON.stringify({
      app_id: APP_ID,
      target_channel: 'push',
      included_segments: ['Total Subscriptions'],
      headings: { en: 'Painel Agroneto', pt: 'Painel Agroneto' },
      contents: { en: texto, pt: texto },
      url: PAINEL,
    }),
  });
  console.log('OneSignal respondeu ' + r.getResponseCode() + ': ' + r.getContentText());
  if (r.getResponseCode() >= 300) throw new Error('Falha ao enviar o aviso: ' + r.getContentText());
}
