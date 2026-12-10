import React, { useMemo } from 'react';
import { Icon } from '../icons';
import { t, useLang } from '../i18n';
import { fmtFullDate, fmtDateTime, fmtSize } from '../utils';
import type { ItemDetail, MailCategory } from '../../../shared/types';

interface ReadingPaneProps {
  item: ItemDetail | null;
  loading: boolean;
  onSaveAttachment: (attachIndex: number) => void;
  /** Abrir anexo direto (cópia temporária, aplicativo padrão do SO). */
  onOpenAttachment?: (attachIndex: number) => void;
  /** "Salvar todos": grava todos os anexos numa pasta escolhida. */
  onSaveAllAttachments?: () => void;
  /** Baixar imagens externas no HTML dos emails (configuração de privacidade) */
  loadRemoteImages: boolean;
  /** Responder convite de reunião: aceitar, recusar ou propor novo horário. */
  onRespondInvite?: (
    response: 'accept' | 'decline' | 'counter',
    newStart?: string,
    newEnd?: string,
  ) => void;
  /** Ações do cabeçalho da mensagem (Responder/Encaminhar/…). */
  onReply?: () => void;
  onReplyAll?: () => void;
  onForward?: () => void;
  onDelete?: () => void;
  onPrint?: () => void;
  onSaveAs?: () => void;
  /** Editar compromisso/contato/tarefa criado nesta base (X-UM-*). */
  onEditItem?: () => void;
  /** Lista-mestre de categorias — selos coloridos no cabeçalho. */
  categories?: MailCategory[];
}

/** Reescreve links do HTML para abrir fora do app: target=_blank + noopener.
 *  Dentro do iframe sandboxed o clique gera um popup que o main intercepta
 *  (setWindowOpenHandler) e manda para o navegador do SO / mailto no app.
 *  O primeiro atributo target vence — duplicatas originais são ignoradas. */
export function externalizeLinks(html: string): string {
  return html.replace(/<a(?=[\s>])/gi, '<a target="_blank" rel="noopener noreferrer"');
}

/** URLs em corpo de texto puro viram <a> clicável — o <pre> antes mostrava
 *  texto seco (links de fatura/boleto que chegam sem HTML ficavam mortos). */
function linkifyText(text: string): React.ReactNode[] {
  const out: React.ReactNode[] = [];
  const re = /(https?:\/\/[^\s<>"']+|www\.[^\s<>"']+)/gi;
  let last = 0;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text))) {
    const trail = m[0].match(/[.,;:!?)\]}»"]+$/)?.[0] ?? '';
    const url = m[0].slice(0, m[0].length - trail.length);
    if (m.index > last) out.push(text.slice(last, m.index));
    const href = /^https?:/i.test(url) ? url : `https://${url}`;
    out.push(
      <a
        key={`lk${m.index}`}
        href={href}
        onClick={(e) => {
          e.preventDefault();
          void window.outlook.openExternal(href);
        }}
      >
        {url}
      </a>,
      trail,
    );
    last = m.index + m[0].length;
  }
  if (last < text.length) out.push(text.slice(last));
  return out;
}

/** Remove <script> do HTML exibido — o iframe sandboxed já bloquearia a
 *  execução, mas tirar da árvore elimina os warnings "Blocked script
 *  execution" no console e enxuga o documento. */
function stripScripts(html: string): string {
  return html
    .replace(/<script\b[^>]*>[\s\S]*?<\/script[^>]*>/gi, '')
    .replace(/<script\b[^>]*\/?>/gi, '');
}

/**
 * Remove carregadores de CSS/fontes REMOTOS do HTML do email:
 *  - <link href="http…"> (stylesheets e fontes externas — ex.: Google Fonts)
 *  - blocos @font-face { … url(http…) } e linhas @import http…
 * Fonte remota é vetor de rastreamento igual a imagem externa — e a CSP do
 * srcdoc bloquearia de qualquer forma, gerando warnings no console.
 * Não toca em <img>/background — esses respeitam a opção "baixar imagens".
 */
function stripRemoteStyles(html: string): string {
  return html
    .replace(/<link\b[^>]*\bhref\s*=\s*["']https?:\/\/[^>]*>/gi, '')
    .replace(/@font-face[^{}]*\{[^{}]*url\(\s*['"]?https?:\/\/[^{}]*\}/gi, '')
    .replace(/@import\s+(?:url\(\s*)?['"]?https?:\/\/[^;'")]*['"]?\s*\)?[^;]*;/gi, '');
}

/** Esconde imagens remotas (src http/https e url()) — privacidade, como o Outlook bloqueia por padrão. */
function stripRemoteImages(html: string): { html: string; blocked: boolean } {
  let blocked = false;
  const out = html
    .replace(/(<img[^>]+src\s*=\s*["'])https?:\/\/[^"']*["']/gi, (m) => {
      blocked = true;
      return m.replace(/src\s*=\s*["']https?:\/\/[^"']*["']/i, 'src="about:blank" style="display:none"');
    })
    .replace(/url\(\s*['"]?https?:\/\/[^)'"]*['"]?\s*\)/gi, (m) => {
      blocked = true;
      return 'url(about:blank)';
    });
  return { html: out, blocked };
}

function MailBody({ item, loadRemoteImages }: { item: ItemDetail; loadRemoteImages: boolean }) {
  if (item.bodyHTML) {
    const { html, blocked } = loadRemoteImages
      ? { html: item.bodyHTML, blocked: false }
      : stripRemoteImages(item.bodyHTML);
    return (
      <>
        {blocked && (
          <div className="img-blocked-bar">
            {t('Para proteger sua privacidade, as imagens externas desta mensagem foram bloqueadas. Ative em Configurações de Conta → Geral.')}
          </div>
        )}
        {/* iframe sandboxed: sem scripts. allow-same-origin permite anexar o
            interceptador de clique — links http(s) abrem via openExternal
            direto, sem depender do caminho de popup (frágil em iframe
            sandboxed). Esquemas externos (chatgpt:// etc.) morrem no deny do
            handler de janela; mailto: segue o fluxo normal → rascunho no app. */}
        <iframe
          sandbox="allow-same-origin allow-popups allow-popups-to-escape-sandbox"
          title="email"
          srcDoc={externalizeLinks(stripScripts(stripRemoteStyles(html)))}
          onLoad={(e) => {
            const doc = (e.currentTarget as HTMLIFrameElement).contentDocument;
            doc?.addEventListener('click', (ev) => {
              const a = (ev.target as HTMLElement | null)?.closest?.('a[href]');
              const href = (a?.getAttribute('href') || '').trim();
              // http(s), //protocol-relative e www. sem esquema → navegador
              // do SO (o main normaliza/valida). mailto: segue pelo popup →
              // rascunho no app; demais esquemas morrem no deny do handler.
              if (!/^(https?:|\/\/|www\.)/i.test(href)) return;
              ev.preventDefault();
              void window.outlook.openExternal(href);
            });
          }}
        />
      </>
    );
  }
  return <pre>{item.body ? linkifyText(item.body) : t('(sem conteúdo)')}</pre>;
}

/** Acima desta quantidade a faixa de anexos vira um resumo expansível. */
const ATTACH_COLLAPSE_AT = 9;

/** Ícone + cor do anexo por extensão (estilo dos ícones de arquivo do SO). */
export function attachIcon(filename: string): { icon: string; color: string } {
  const ext = (filename.split('.').pop() || '').toLowerCase();
  const map: Record<string, { icon: string; color: string }> = {
    pdf: { icon: 'fileTxt', color: '#c9382c' },
    doc: { icon: 'fileTxt', color: '#2b579a' },
    docx: { icon: 'fileTxt', color: '#2b579a' },
    odt: { icon: 'fileTxt', color: '#2b579a' },
    rtf: { icon: 'fileTxt', color: '#2b579a' },
    xls: { icon: 'fileTxt', color: '#217346' },
    xlsx: { icon: 'fileTxt', color: '#217346' },
    csv: { icon: 'fileTxt', color: '#217346' },
    ods: { icon: 'fileTxt', color: '#217346' },
    ppt: { icon: 'fileTxt', color: '#d24726' },
    pptx: { icon: 'fileTxt', color: '#d24726' },
    odp: { icon: 'fileTxt', color: '#d24726' },
    txt: { icon: 'fileTxt', color: '#6b6b6b' },
    md: { icon: 'fileTxt', color: '#6b6b6b' },
    log: { icon: 'fileTxt', color: '#6b6b6b' },
    msg: { icon: 'fileMail', color: '#0078d4' },
    eml: { icon: 'fileMail', color: '#0078d4' },
    zip: { icon: 'fileZip', color: '#87643a' },
    rar: { icon: 'fileZip', color: '#87643a' },
    '7z': { icon: 'fileZip', color: '#87643a' },
    tar: { icon: 'fileZip', color: '#87643a' },
    gz: { icon: 'fileZip', color: '#87643a' },
    png: { icon: 'fileImg', color: '#7a5ea6' },
    jpg: { icon: 'fileImg', color: '#7a5ea6' },
    jpeg: { icon: 'fileImg', color: '#7a5ea6' },
    gif: { icon: 'fileImg', color: '#7a5ea6' },
    bmp: { icon: 'fileImg', color: '#7a5ea6' },
    svg: { icon: 'fileImg', color: '#7a5ea6' },
    webp: { icon: 'fileImg', color: '#7a5ea6' },
    ico: { icon: 'fileImg', color: '#7a5ea6' },
    mp3: { icon: 'fileAudio', color: '#d62598' },
    wav: { icon: 'fileAudio', color: '#d62598' },
    ogg: { icon: 'fileAudio', color: '#d62598' },
    flac: { icon: 'fileAudio', color: '#d62598' },
    mp4: { icon: 'fileVideo', color: '#1073c7' },
    mkv: { icon: 'fileVideo', color: '#1073c7' },
    avi: { icon: 'fileVideo', color: '#1073c7' },
    mov: { icon: 'fileVideo', color: '#1073c7' },
    webm: { icon: 'fileVideo', color: '#1073c7' },
  };
  return map[ext] || { icon: 'file', color: '#8a8a8a' };
}

function AppointmentDetail({ item, loadRemoteImages }: { item: ItemDetail; loadRemoteImages: boolean }) {
  return (
    <div className="detail-card">
      <h2>{item.subject}</h2>
      <div className="field">
        <span className="k">{t('Início')}</span>
        <span>{fmtDateTime(item.startTime)}</span>
      </div>
      <div className="field">
        <span className="k">{t('Término')}</span>
        <span>{fmtDateTime(item.endTime)}</span>
      </div>
      {item.location && (
        <div className="field">
          <span className="k">{t('Local')}</span>
          <span>{item.location}</span>
        </div>
      )}
      {item.organizer && (
        <div className="field">
          <span className="k">{t('Organizador')}</span>
          <span>{item.organizer}</span>
        </div>
      )}
      {item.requiredAttendees && (
        <div className="field">
          <span className="k">{t('Participantes')}</span>
          <span>{item.requiredAttendees}</span>
        </div>
      )}
      {item.isRecurring && (
        <div className="field">
          <span className="k">{t('Recorrência')}</span>
          <span>{item.recurrencePattern || t('Sim')}</span>
        </div>
      )}
      {(item.body || item.bodyHTML) && (
        <div style={{ marginTop: 14 }}>
          <MailBody item={item} loadRemoteImages={loadRemoteImages} />
        </div>
      )}
    </div>
  );
}

function ContactDetailView({ item }: { item: ItemDetail }) {
  const c = item.contact;
  if (!c) return <pre>{linkifyText(item.body)}</pre>;
  const rows: Array<[string, string]> = [
    ['Nome', [c.displayName, `${c.givenName} ${c.middleName} ${c.surname}`.trim()].filter(Boolean)[0]],
    ['Empresa', c.company],
    ['Cargo', c.jobTitle],
    ['Departamento', c.department],
    ['Email', c.email1Address || c.email1],
    ['Email 2', c.email2Address],
    ['Email 3', c.email3Address],
    ['Tel. Comercial', c.businessPhone],
    ['Tel. Residencial', c.homePhone],
    ['Celular', c.mobilePhone],
    ['Endereço Comercial', c.businessAddress],
    ['Endereço Residencial', c.homeAddress],
    ['Aniversário', c.birthday ? fmtDateTime(c.birthday).split(' ')[0] : ''],
  ];
  return (
    <div className="detail-card">
      <h2>{c.displayName || item.subject}</h2>
      {rows
        .filter(([, v]) => v)
        .map(([k, v]) => (
          <div className="field" key={k}>
            <span className="k">{t(k)}</span>
            <span>{v}</span>
          </div>
        ))}
      {c.notes && <div className="notes">{c.notes}</div>}
    </div>
  );
}

const TASK_STATUS = ['Não iniciada', 'Em andamento', 'Concluída', 'Aguardando', 'Adiada'];

function TaskDetailView({ item }: { item: ItemDetail }) {
  const task = item.task;
  if (!task) return <pre>{linkifyText(item.body)}</pre>;
  return (
    <div className="detail-card">
      <h2>{item.subject}</h2>
      <div className="field">
        <span className="k">{t('Status')}</span>
        <span>{t(TASK_STATUS[task.status] ?? String(task.status))}</span>
      </div>
      <div className="field">
        <span className="k">{t('% concluída')}</span>
        <span>{task.percentComplete}%</span>
      </div>
      <div className="field">
        <span className="k">{t('Início')}</span>
        <span>{fmtDateTime(task.startDate)}</span>
      </div>
      <div className="field">
        <span className="k">{t('Vencimento')}</span>
        <span>{fmtDateTime(task.dueDate)}</span>
      </div>
      {task.dateCompleted && (
        <div className="field">
          <span className="k">{t('Concluída em')}</span>
          <span>{fmtDateTime(task.dateCompleted)}</span>
        </div>
      )}
      {task.owner && (
        <div className="field">
          <span className="k">{t('Responsável')}</span>
          <span>{task.owner}</span>
        </div>
      )}
      {task.body && <div className="notes">{task.body}</div>}
    </div>
  );
}

/** Converte ISO → valor de input datetime-local. */
function toLocalInput(iso: string | null | undefined): string {
  if (!iso) return '';
  const d = new Date(iso);
  if (isNaN(d.getTime())) return '';
  const p = (n: number) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}T${p(d.getHours())}:${p(d.getMinutes())}`;
}

/** Barra de ações de convite de reunião (estilo Outlook). */
function InviteBar({
  item,
  onRespond,
}: {
  item: ItemDetail;
  onRespond?: ReadingPaneProps['onRespondInvite'];
}) {
  const [counter, setCounter] = React.useState(false);
  const [ns, setNs] = React.useState(toLocalInput(item.invite?.start));
  const [ne, setNe] = React.useState(toLocalInput(item.invite?.end));
  const [done, setDone] = React.useState('');
  const inv = item.invite!;

  // Resposta já enviada (nesta sessão ou registrada em disco) — o Outlook
  // mostra o estado "Você respondeu" em vez dos botões.
  const persisted = inv.responded
    ? inv.responded === 'accept'
      ? t('Convite aceito')
      : inv.responded === 'decline'
        ? t('Convite recusado')
        : inv.responded === 'sent'
          ? t('Convite enviado')
          : t('Nova proposta de horário enviada')
    : '';
  if (done || persisted) {
    return <div className="invite-bar responded">✔ {done || persisted}</div>;
  }
  if (inv.method === 'CANCEL') {
    return (
      <div className="invite-bar cancelled">
        {t('Esta reunião foi cancelada pelo organizador.')}
      </div>
    );
  }
  if (inv.method === 'REPLY') {
    return <div className="invite-bar">{t('Esta mensagem é uma resposta a um convite de reunião.')}</div>;
  }
  return (
    <div className="invite-bar">
      <div className="invite-info">
        <Icon name="calendar" size={18} />
        <div>
          <strong>{inv.summary || item.subject}</strong>
          <span>
            {fmtDateTime(inv.start)}
            {inv.end ? ` – ${fmtDateTime(inv.end)}` : ''}
            {inv.location ? ` · ${inv.location}` : ''}
            {inv.organizer ? ` · ${t('Organizador')}: ${inv.organizer}` : ''}
          </span>
        </div>
      </div>
      <div className="invite-actions">
        <button
          className="accept"
          onClick={() => {
            onRespond?.('accept');
            setDone(t('Convite aceito'));
          }}
        >
          {t('Aceitar')}
        </button>
        <button
          onClick={() => {
            onRespond?.('decline');
            setDone(t('Convite recusado'));
          }}
        >
          {t('Recusar')}
        </button>
        <button onClick={() => setCounter((v) => !v)}>
          {counter ? t('Cancelar proposta') : t('Propor novo horário…')}
        </button>
      </div>
      {counter && (
        <div className="invite-counter">
          <label>
            {t('Início')}
            <input
              type="datetime-local"
              value={ns}
              onChange={(e) => setNs(e.target.value)}
            />
          </label>
          <label>
            {t('Término')}
            <input
              type="datetime-local"
              value={ne}
              onChange={(e) => setNe(e.target.value)}
            />
          </label>
          <button
            className="accept"
            disabled={!ns}
            onClick={() => {
              onRespond?.('counter', new Date(ns).toISOString(), ne ? new Date(ne).toISOString() : undefined);
              setDone(t('Nova proposta de horário enviada'));
            }}
          >
            {t('Enviar proposta')}
          </button>
        </div>
      )}
    </div>
  );
}

export function ReadingPane({
  item,
  loading,
  onSaveAttachment,
  onOpenAttachment,
  onSaveAllAttachments,
  loadRemoteImages,
  onRespondInvite,
  onReply,
  onReplyAll,
  onForward,
  onDelete,
  onPrint,
  onSaveAs,
  onEditItem,
  categories,
}: ReadingPaneProps) {
  const lang = useLang();
  // Menu do anexo em position:fixed — dentro da lista rolável (.clipped) um
  // menu absolute seria cortado pelo overflow. {x,y} = rect do botão ▾.
  const [attachMenu, setAttachMenu] = React.useState<{ index: number; x: number; y: number } | null>(null);
  const [moreOpen, setMoreOpen] = React.useState(false);
  const [attachExpanded, setAttachExpanded] = React.useState(false);
  const catById = useMemo(
    () => new Map((categories ?? []).map((c) => [c.id, c])),
    [categories],
  );

  React.useEffect(() => {
    setAttachMenu(null);
    setMoreOpen(false);
    setAttachExpanded(false);
  }, [item]);

  const isAppointment =
    item?.messageClass.startsWith('IPM.Appointment') ||
    item?.messageClass.startsWith('IPM.Schedule.Meeting');
  const isContact = item?.messageClass === 'IPM.Contact';
  const isTask = item?.messageClass === 'IPM.Task';
  const showActions = !!onReply && !isContact && !isTask;
  // Acima de N anexos a faixa vira um resumo expansível — sem isso ~100 chips
  // empurram o corpo do email para fora da tela (boletins com logo por cliente).
  const manyAttach = (item?.attachments.length ?? 0) > ATTACH_COLLAPSE_AT;
  const attachSizeTotal = item
    ? item.attachments.reduce((s, a) => s + (a.size || 0), 0)
    : 0;

  const openAttach = (attachIndex: number) => {
    setAttachMenu(null);
    if (onOpenAttachment) onOpenAttachment(attachIndex);
    else onSaveAttachment(attachIndex);
  };
  const saveAttach = (attachIndex: number) => {
    setAttachMenu(null);
    onSaveAttachment(attachIndex);
  };

  const header = useMemo(() => {
    if (!item) return null;
    return (
      <div className="rp-head-main">
        <div className="rp-subject">{item.subject}</div>
        {item.categories?.length ? (
          <div className="rp-cats">
            {item.categories.map((id) => {
              const c = catById.get(id);
              return c ? (
                <span key={id} className="cat-chip" style={{ borderColor: c.color, color: c.color }}>
                  <span className="cat-dot" style={{ background: c.color }} />
                  {c.name}
                </span>
              ) : null;
            })}
          </div>
        ) : null}
        {!isContact && !isTask && (
          <div className="rp-meta">
            <span className="lbl">{t('De')}:</span>
            <span>
              {item.senderName}
              {item.senderEmailAddress ? ` <${item.senderEmailAddress}>` : ''}
            </span>
            {item.displayTo && (
              <>
                <span className="lbl">{t('Para')}:</span>
                <span>{item.displayTo}</span>
              </>
            )}
            {item.displayCC && (
              <>
                <span className="lbl">Cc:</span>
                <span>{item.displayCC}</span>
              </>
            )}
            {isAppointment && (
              <>
                <span className="lbl">{t('Início')}:</span>
                <span>
                  {fmtDateTime(item.startTime)} – {fmtDateTime(item.endTime)}
                </span>
              </>
            )}
            {!showActions && !isAppointment && (
              <>
                <span className="lbl">{t('Data')}:</span>
                <span>{fmtFullDate(item.deliveryTime || item.sentTime)}</span>
              </>
            )}
          </div>
        )}
      </div>
    );
  }, [item, isContact, isTask, isAppointment, showActions, catById, lang]);

  if (loading) {
    return (
      <div className="reading-pane">
        <div className="rp-empty">
          <div className="spinner" />
        </div>
      </div>
    );
  }

  if (!item) {
    return (
      <div className="reading-pane">
        <div className="rp-empty">
          <Icon name="envelope" />
          <div>{t('Selecione um item para ler')}</div>
        </div>
      </div>
    );
  }

  return (
    <div className="reading-pane">
      <div className="rp-header">
        {header}
        {(showActions || (onEditItem && (isContact || isTask))) && (
          <div className="rp-head-actions">
            <div className="rp-action-row">
              {onEditItem && (
                <button onClick={onEditItem} title={t('Editar')}>
                  <Icon name="pen" size={14} />
                  {t('Editar')}
                </button>
              )}
              {showActions && (
              <>
              <button onClick={onReply} title={t('Responder')}>
                <Icon name="reply" size={14} />
                {t('Responder')}
              </button>
              <button onClick={onReplyAll} title={t('Responder a todos')}>
                <Icon name="replyAll" size={14} />
                {t('Responder a Todos')}
              </button>
              <button onClick={onForward} title={t('Encaminhar')}>
                <Icon name="forward" size={14} />
                {t('Encaminhar')}
              </button>
              <span className="rp-more">
                <button
                  className="rp-more-btn"
                  title={t('Mais ações')}
                  onClick={() => setMoreOpen((v) => !v)}
                >
                  …
                </button>
                {moreOpen && (
                  <>
                    <div className="menu-backdrop" onClick={() => setMoreOpen(false)} />
                    <div className="rp-more-menu">
                      {onSaveAs && (
                        <button
                          onClick={() => {
                            setMoreOpen(false);
                            onSaveAs();
                          }}
                        >
                          <Icon name="fileTxt" size={14} />
                          {t('Salvar como…')}
                        </button>
                      )}
                      {onPrint && (
                        <button
                          onClick={() => {
                            setMoreOpen(false);
                            onPrint();
                          }}
                        >
                          <Icon name="printer" size={14} />
                          {t('Imprimir…')}
                        </button>
                      )}
                      {onDelete && (
                        <button
                          className="danger"
                          onClick={() => {
                            setMoreOpen(false);
                            onDelete();
                          }}
                        >
                          <Icon name="trash" size={14} />
                          {t('Excluir')}
                        </button>
                      )}
                    </div>
                  </>
                )}
              </span>
              </>
              )}
            </div>
            {!isAppointment && (
              <div className="rp-date">{fmtFullDate(item.deliveryTime || item.sentTime)}</div>
            )}
          </div>
        )}
      </div>
      {item.invite && <InviteBar item={item} onRespond={onRespondInvite} />}
      {item.attachments.length > 0 && (
        <>
          {manyAttach && (
            <div className="rp-attachments-head">
              <button
                className="attach-many"
                title={attachExpanded ? t('Ocultar anexos') : t('Mostrar anexos')}
                onClick={() => setAttachExpanded((v) => !v)}
              >
                <Icon name="clip" size={14} />
                {t('{n} anexos', { n: item.attachments.length })}
                {attachSizeTotal > 0 && <span className="size">({fmtSize(attachSizeTotal)})</span>}
                <span className={`attach-chev${attachExpanded ? ' open' : ''}`}>
                  <Icon name="chevronD" size={12} />
                </span>
              </button>
              {onSaveAllAttachments && (
                <button className="attach-saveall" onClick={onSaveAllAttachments}>
                  <Icon name="download" size={14} />
                  {t('Salvar todos')}
                </button>
              )}
            </div>
          )}
          {(!manyAttach || attachExpanded) && (
            <div
              className={`rp-attachments${manyAttach ? ' clipped' : ''}`}
              onScroll={() => attachMenu && setAttachMenu(null)}
            >
              {item.attachments.map((a) => {
                const badge = attachIcon(a.filename);
                return (
                  <span key={a.index} className="attach-chip">
                    <button
                      className="attach-main"
                      title={a.filename}
                      onClick={() => openAttach(a.index)}
                    >
                      <span className="attach-badge" style={{ color: badge.color }}>
                        <Icon name={badge.icon} size={18} />
                      </span>
                      <span className="attach-name">{a.filename}</span>
                      {a.size > 0 && <span className="size">({fmtSize(a.size)})</span>}
                    </button>
                    <button
                      className="attach-caret"
                      title={t('Opções do anexo')}
                      onClick={(e) => {
                        if (attachMenu?.index === a.index) {
                          setAttachMenu(null);
                        } else {
                          const r = e.currentTarget.getBoundingClientRect();
                          setAttachMenu({
                            index: a.index,
                            // Sem sair pelas bordas — menu tem ~140px de largura,
                            // ~80px de altura.
                            x: Math.max(4, Math.min(r.left, window.innerWidth - 150)),
                            y: Math.min(r.bottom + 4, window.innerHeight - 110),
                          });
                        }
                      }}
                    >
                      <Icon name="chevronD" size={12} />
                    </button>
                  </span>
                );
              })}
              {item.attachments.length > 1 && !manyAttach && onSaveAllAttachments && (
                <button className="attach-saveall" onClick={onSaveAllAttachments}>
                  <Icon name="download" size={14} />
                  {t('Salvar todos')}
                </button>
              )}
            </div>
          )}
        </>
      )}
      {/* Menu do anexo fora da lista — fixed para não ser cortado pelo
          overflow da área rolável (.rp-attachments.clipped). */}
      {attachMenu && (
        <>
          <div className="menu-backdrop" onClick={() => setAttachMenu(null)} />
          <span
            className="attach-menu"
            style={{ position: 'fixed', left: attachMenu.x, top: attachMenu.y }}
          >
            <button onClick={() => openAttach(attachMenu.index)}>
              <Icon name="open" size={14} />
              {t('Abrir')}
            </button>
            <button onClick={() => saveAttach(attachMenu.index)}>
              <Icon name="download" size={14} />
              {t('Salvar como…')}
            </button>
          </span>
        </>
      )}
      {/* mail-html: o iframe do email ocupa o corpo todo e é o único que
          rola — evita um segundo scrollbar externo no painel/janela. */}
      <div className={`rp-body${!isAppointment && !isContact && !isTask && item.bodyHTML ? ' mail-html' : ''}`}>
        {isAppointment ? (
          <AppointmentDetail item={item} loadRemoteImages={loadRemoteImages} />
        ) : isContact ? (
          <ContactDetailView item={item} />
        ) : isTask ? (
          <TaskDetailView item={item} />
        ) : (
          <MailBody item={item} loadRemoteImages={loadRemoteImages} />
        )}
      </div>
    </div>
  );
}
