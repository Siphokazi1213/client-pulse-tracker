'use client';

import React, { useEffect, useMemo, useState } from 'react';

export interface BulkMessageTemplate {
  id: string;
  title: string;
  channel: 'whatsapp' | 'email';
  subject?: string;
  body: string;
  italicWhatsApp?: boolean;
}

export interface BulkClientItem {
  id: string;
  name: string;
  address: string;
  phone: string;
  email: string;
  clientStatus: 'Active' | 'Inactive';
  serviceType: 'Monthly' | 'Ad-Hoc';
  status: 'unpaid' | 'paid';
}

const DEFAULT_BULK_TEMPLATES: BulkMessageTemplate[] = [
  {
    id: 'tpl-billing-update',
    title: 'Billing & Statement Update',
    channel: 'whatsapp',
    italicWhatsApp: true,
    body: 'Hi {Name}, warm greetings from Laduma Garden Services. Please note an update regarding your account and statement for {Address}. Kindly send your proof of payment with your name or invoice number as reference once paid. Thank you!',
  },
  {
    id: 'tpl-unpaid-reminder',
    title: 'Unpaid Balance Reminder',
    channel: 'whatsapp',
    italicWhatsApp: true,
    body: 'Hi {Name}, friendly reminder from Laduma Garden Services regarding the outstanding balance for {Address}. Please let us know if payment has already been made so we can reconcile your account promptly. Thank you!',
  },
  {
    id: 'tpl-jan-2027-rate',
    title: 'Jan 2027 Rate Adjustment Notice',
    channel: 'whatsapp',
    italicWhatsApp: true,
    body: 'Hi {Name}, thank you for trusting Laduma Garden Services with {Address}. Please be advised that our standard service rates will adjust by R100 starting 1 January 2027 to cover rising operating and fuel costs. We appreciate your continued support!',
  },
  {
    id: 'tpl-email-statement',
    title: 'Email Account & Rate Notice',
    channel: 'email',
    subject: 'Laduma Garden Services — Account Update ({Address})',
    italicWhatsApp: false,
    body: 'Dear {Name},\n\nGreetings from Laduma Garden Services regarding {Address}.\n\nPlease reply to this email or send your proof of payment with your reference so we can keep your records up to date.\n\nKind regards,\nLaduma Garden Services',
  },
];

function formatPersonalisedMessage(
  rawText: string,
  client: BulkClientItem,
  channel: 'whatsapp' | 'email',
  italicWhatsApp: boolean
): string {
  const safeName = (client.name || 'Client').trim();
  const safeAddress = (client.address || 'your property').trim();

  let filled = rawText
    .replace(/\{Name\}/gi, safeName)
    .replace(/\{Address\}/gi, safeAddress)
    .trim();

  if (channel === 'whatsapp' && italicWhatsApp) {
    filled = filled
      .split('\n')
      .map((line) => {
        const trimmed = line.trim();
        if (!trimmed) return '';
        const unwrapped = trimmed.replace(/^_+|_+$/g, '');
        return `_${unwrapped}_`;
      })
      .join('\n');
  }

  return filled;
}

function normalisePhoneForWhatsApp(phone?: string): string {
  if (!phone) return '';
  const digits = phone.replace(/\D/g, '');
  if (!digits) return '';
  if (digits.startsWith('0') && digits.length === 10) {
    return `27${digits.slice(1)}`;
  }
  return digits;
}

export interface BulkMessagingViewProps {
  clients: BulkClientItem[];
  storageKey?: string;
}

export default function BulkMessagingView({
  clients,
  storageKey = 'laduma_bulk_templates_v1',
}: BulkMessagingViewProps) {
  const [templates, setTemplates] = useState<BulkMessageTemplate[]>(() => {
    try {
      const saved = localStorage.getItem(storageKey);
      if (saved) {
        const parsed = JSON.parse(saved);
        if (Array.isArray(parsed) && parsed.length > 0) return parsed;
      }
    } catch {
      // ignore storage read error
    }
    return DEFAULT_BULK_TEMPLATES;
  });

  const [selectedTemplateId, setSelectedTemplateId] = useState<string>(
    DEFAULT_BULK_TEMPLATES[0].id
  );
  const [newTemplateTitle, setNewTemplateTitle] = useState('');
  const [channel, setChannel] = useState<'whatsapp' | 'email'>('whatsapp');
  const [italicWhatsApp, setItalicWhatsApp] = useState<boolean>(true);
  const [emailSubject, setEmailSubject] = useState<string>(
    DEFAULT_BULK_TEMPLATES[3].subject || ''
  );
  const [messageBody, setMessageBody] = useState<string>(
    DEFAULT_BULK_TEMPLATES[0].body
  );

  const [segmentFilter, setSegmentFilter] = useState<
    'all' | 'monthly' | 'adhoc' | 'unpaid' | 'inactive'
  >('all');
  const [searchQuery, setSearchQuery] = useState('');
  const [selectedIds, setSelectedIds] = useState<string[]>([]);
  const [queueIndex, setQueueIndex] = useState<number>(0);
  const [sentIdsInBatch, setSentIdsInBatch] = useState<string[]>([]);
  const [statusBanner, setStatusBanner] = useState<string>('');

  useEffect(() => {
    try {
      localStorage.setItem(storageKey, JSON.stringify(templates));
    } catch {
      // ignore storage write error
    }
  }, [templates, storageKey]);

  const filteredClients = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return clients.filter((c) => {
      const seg = c.clientStatus === 'Inactive'
        ? 'inactive'
        : c.serviceType === 'Ad-Hoc'
          ? 'adhoc'
          : 'monthly';
      if (segmentFilter === 'all' && seg === 'inactive') return false;
      if (segmentFilter === 'monthly' && seg !== 'monthly') return false;
      if (segmentFilter === 'adhoc' && seg !== 'adhoc') return false;
      if (segmentFilter === 'inactive' && seg !== 'inactive') return false;
      if (segmentFilter === 'unpaid' && c.status !== 'unpaid') return false;

      if (!q) return true;
      return (
        (c.name || '').toLowerCase().includes(q) ||
        (c.address || '').toLowerCase().includes(q) ||
        (c.phone || '').toLowerCase().includes(q) ||
        (c.email || '').toLowerCase().includes(q)
      );
    });
  }, [clients, segmentFilter, searchQuery]);

  const selectedClients = useMemo(
    () => clients.filter((c) => selectedIds.includes(c.id)),
    [clients, selectedIds]
  );

  const activeQueueClient = selectedClients[queueIndex] || null;
  const previewClient =
    activeQueueClient ||
    selectedClients[0] ||
    filteredClients[0] || {
      id: 'preview',
      name: 'Thabo Mokoena',
      address: '14 Palm Street, Witpoortjie',
    };

  const renderedPreview = useMemo(
    () =>
      formatPersonalisedMessage(messageBody, previewClient, channel, italicWhatsApp),
    [messageBody, previewClient, channel, italicWhatsApp]
  );

  const handleLoadTemplate = (tplId: string) => {
    setSelectedTemplateId(tplId);
    const found = templates.find((t) => t.id === tplId);
    if (!found) return;
    setChannel(found.channel);
    setItalicWhatsApp(found.italicWhatsApp ?? found.channel === 'whatsapp');
    setEmailSubject(found.subject || '');
    setMessageBody(found.body);
    setStatusBanner(`Loaded template: "${found.title}"`);
  };

  const handleUpdateCurrentTemplate = () => {
    setTemplates((prev) =>
      prev.map((t) =>
        t.id === selectedTemplateId
          ? {
              ...t,
              channel,
              italicWhatsApp,
              subject: emailSubject,
              body: messageBody,
            }
          : t
      )
    );
    setStatusBanner('Saved changes to the active template.');
  };

  const handleSaveAsNewTemplate = () => {
    const cleanTitle = newTemplateTitle.trim();
    if (!cleanTitle || !messageBody.trim()) {
      setStatusBanner('Enter a template name and message text first.');
      return;
    }
    const created: BulkMessageTemplate = {
      id: `tpl-${Date.now()}`,
      title: cleanTitle,
      channel,
      italicWhatsApp,
      subject: emailSubject,
      body: messageBody,
    };
    setTemplates((prev) => [created, ...prev]);
    setSelectedTemplateId(created.id);
    setNewTemplateTitle('');
    setStatusBanner(`Saved new template "${cleanTitle}".`);
  };

  const handleDeleteTemplate = (tplId: string) => {
    if (templates.length <= 1) {
      setStatusBanner('Keep at least one template available.');
      return;
    }
    const remaining = templates.filter((t) => t.id !== tplId);
    setTemplates(remaining);
    if (selectedTemplateId === tplId) {
      handleLoadTemplate(remaining[0].id);
    }
    setStatusBanner('Template removed.');
  };

  const insertPlaceholder = (tag: '{Name}' | '{Address}') => {
    setMessageBody((prev) => (prev ? `${prev} ${tag}` : tag));
  };

  const toggleClientCheckbox = (id: string) => {
    setSelectedIds((prev) =>
      prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id]
    );
  };

  const handleSelectAllFiltered = () => {
    const filteredIds = filteredClients.map((c) => c.id);
    const allSelected =
      filteredIds.length > 0 && filteredIds.every((id) => selectedIds.includes(id));

    if (allSelected) {
      setSelectedIds((prev) => prev.filter((id) => !filteredIds.includes(id)));
    } else {
      setSelectedIds((prev) => Array.from(new Set([...prev, ...filteredIds])));
    }
  };

  const launchMessageForClient = (client: BulkClientItem, idx: number) => {
    const personalised = formatPersonalisedMessage(
      messageBody,
      client,
      channel,
      italicWhatsApp
    );

    if (channel === 'whatsapp') {
      const waPhone = normalisePhoneForWhatsApp(client.phone);
      if (!waPhone) {
        setStatusBanner(`No valid mobile number for ${client.name}. Skipped opening chat.`);
        return;
      }
      const url = `https://wa.me/${waPhone}?text=${encodeURIComponent(personalised)}`;
      window.open(url, '_blank', 'noopener,noreferrer');
    } else {
      if (!client.email) {
        setStatusBanner(`No email address for ${client.name}. Skipped opening mail client.`);
        return;
      }
      const subj = encodeURIComponent(
        formatPersonalisedMessage(
          emailSubject || 'Laduma Garden Services Update',
          client,
          'email',
          false
        )
      );
      const bodyParam = encodeURIComponent(personalised);
      window.location.href = `mailto:${encodeURIComponent(client.email)}?subject=${subj}&body=${bodyParam}`;
    }

    setQueueIndex(idx);
    setSentIdsInBatch((prev) => Array.from(new Set([...prev, client.id])));
    setStatusBanner(
      `Prepared ${channel === 'whatsapp' ? 'WhatsApp' : 'Email'} ${idx + 1} of ${
        selectedClients.length
      } for ${client.name}.`
    );
  };

  const handleStartOrNextInQueue = () => {
    if (selectedClients.length === 0) {
      setStatusBanner('Select at least one client using the checkboxes first.');
      return;
    }
    const targetIdx = Math.min(queueIndex, selectedClients.length - 1);
    launchMessageForClient(selectedClients[targetIdx], targetIdx);
    if (targetIdx + 1 < selectedClients.length) {
      setQueueIndex(targetIdx + 1);
    }
  };

  const handleCopyPreview = async () => {
    try {
      await navigator.clipboard.writeText(renderedPreview);
      setStatusBanner('Copied personalised preview message to clipboard.');
    } catch {
      setStatusBanner('Could not copy automatically—select and copy from the preview box.');
    }
  };

  const allFilteredChecked =
    filteredClients.length > 0 &&
    filteredClients.every((c) => selectedIds.includes(c.id));

  return (
    <div className="space-y-6 text-[#3d2b22]">
      {/* Header & Batch Controls */}
      <div className="bg-[#fdfaf6] border border-[#e6dcd0] rounded-2xl p-5 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
        <div>
          <h2 className="text-xl font-semibold text-[#3d2b22]">Bulk Messaging</h2>
          <p className="text-sm text-[#7a5c4d] mt-0.5">
            Edit messages in-app, insert{' '}
            <code className="px-1.5 py-0.5 rounded bg-[#f3ebe1] text-xs">{'{Name}'}</code> and{' '}
            <code className="px-1.5 py-0.5 rounded bg-[#f3ebe1] text-xs">{'{Address}'}</code>, choose
            recipients by checkbox, and send cleanly.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          <span className="px-3 py-1.5 rounded-xl bg-[#f3ebe1] text-sm font-medium text-[#5c4033]">
            Selected: {selectedIds.length} of {clients.length}
          </span>
          <span className="px-3 py-1.5 rounded-xl bg-[#efe7f5] text-sm font-medium text-[#4a3558]">
            Batch Progress: {sentIdsInBatch.length}/{selectedClients.length}
          </span>
          <button
            type="button"
            onClick={handleStartOrNextInQueue}
            className="px-4 py-2 rounded-xl bg-[#5c4033] text-[#fdfaf6] text-sm font-medium hover:bg-[#463026] transition"
          >
            {sentIdsInBatch.length === 0
              ? 'Start Sending Selected'
              : queueIndex < selectedClients.length
              ? `Open Next (${Math.min(queueIndex + 1, selectedClients.length)}/${selectedClients.length})`
              : 'Batch Complete'}
          </button>
        </div>
      </div>

      {statusBanner && (
        <div className="bg-[#f7efe6] border border-[#decbb6] rounded-xl px-4 py-2.5 text-sm text-[#4d3529] flex items-center justify-between gap-3">
          <span>{statusBanner}</span>
          <button
            type="button"
            onClick={() => setStatusBanner('')}
            className="text-xs underline text-[#7a5c4d] hover:text-[#3d2b22]"
          >
            Dismiss
          </button>
        </div>
      )}

      <div className="grid grid-cols-1 xl:grid-cols-12 gap-6">
        {/* Left Column: Client Selection Checkboxes */}
        <div className="xl:col-span-5 bg-[#fdfaf6] border border-[#e6dcd0] rounded-2xl p-5 space-y-4">
          <div className="flex items-center justify-between gap-2">
            <h3 className="font-semibold text-base text-[#3d2b22]">1. Choose Recipients</h3>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={handleSelectAllFiltered}
                className="px-2.5 py-1 rounded-lg text-xs font-medium bg-[#f3ebe1] text-[#5c4033] hover:bg-[#e6d9ca]"
              >
                {allFilteredChecked ? 'Uncheck Filtered' : `Select Filtered (${filteredClients.length})`}
              </button>
              {selectedIds.length > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    setSelectedIds([]);
                    setQueueIndex(0);
                    setSentIdsInBatch([]);
                  }}
                  className="px-2.5 py-1 rounded-lg text-xs font-medium bg-[#f9ece8] text-[#7c3f34] hover:bg-[#f2dbd5]"
                >
                  Clear All
                </button>
              )}
            </div>
          </div>

          <input
            type="text"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="Search client name, address, phone, or email..."
            className="w-full px-3.5 py-2 rounded-xl border border-[#dfd2c3] bg-white text-sm focus:outline-none focus:ring-2 focus:ring-[#b8927a]"
          />

          <div className="flex flex-wrap gap-1.5">
            {(
              [
                ['all', 'Active'],
                ['monthly', 'Monthly'],
                ['adhoc', 'Ad-Hoc'],
                ['unpaid', 'Unpaid'],
                ['inactive', 'Inactive'],
              ] as const
            ).map(([key, label]) => (
              <button
                key={key}
                type="button"
                onClick={() => setSegmentFilter(key)}
                className={`px-2.5 py-1 rounded-lg text-xs font-medium transition ${
                  segmentFilter === key
                    ? 'bg-[#8c6249] text-[#fdfaf6]'
                    : 'bg-[#f5efe8] text-[#5c4033] hover:bg-[#eadfd3]'
                }`}
              >
                {label}
              </button>
            ))}
          </div>

          <div className="max-h-[430px] overflow-y-auto divide-y divide-[#efe6dc] border border-[#ece2d7] rounded-xl bg-white">
            {filteredClients.length === 0 ? (
              <div className="p-6 text-center text-sm text-[#8a6d5e]">
                No clients match the current filter.
              </div>
            ) : (
              filteredClients.map((client) => {
                const checked = selectedIds.includes(client.id);
                const alreadySent = sentIdsInBatch.includes(client.id);
                return (
                  <label
                    key={client.id}
                    className={`flex items-start gap-3 p-3 cursor-pointer transition ${
                      checked ? 'bg-[#fbf4ed]' : 'hover:bg-[#fcf9f5]'
                    }`}
                  >
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => toggleClientCheckbox(client.id)}
                      className="mt-1 h-4 w-4 rounded border-[#b8927a] text-[#5c4033] focus:ring-[#8c6249]"
                    />
                    <div className="min-w-0 flex-1">
                      <div className="flex items-center justify-between gap-2">
                        <span className="font-medium text-sm text-[#3d2b22] truncate">
                          {client.name}
                        </span>
                        <div className="flex items-center gap-1.5 shrink-0">
                          {client.status === 'unpaid' && (
                            <span className="px-2 py-0.5 rounded-full text-[11px] font-medium bg-[#faece6] text-[#8a4332]">
                              Unpaid
                            </span>
                          )}
                          {alreadySent && (
                            <span className="px-2 py-0.5 rounded-full text-[11px] font-medium bg-[#e7f2eb] text-[#2f6344]">
                              Sent
                            </span>
                          )}
                        </div>
                      </div>
                      <p className="text-xs text-[#7a5c4d] truncate mt-0.5">
                        {client.address || 'No street address recorded'}
                      </p>
                      <p className="text-[11px] text-[#9c7f70] mt-0.5">
                        {channel === 'whatsapp'
                          ? client.phone || 'Missing phone'
                          : client.email || 'Missing email'}
                      </p>
                    </div>
                  </label>
                );
              })
            )}
          </div>
        </div>

        {/* Right Column: Saved Templates, In-App Editor & Live Preview */}
        <div className="xl:col-span-7 space-y-5">
          {/* Saved Templates Bar */}
          <div className="bg-[#fdfaf6] border border-[#e6dcd0] rounded-2xl p-5 space-y-3">
            <div className="flex items-center justify-between">
              <h3 className="font-semibold text-base text-[#3d2b22]">2. Saved Templates</h3>
              <span className="text-xs text-[#8a6d5e]">Stored locally in your browser</span>
            </div>

            <div className="flex flex-wrap gap-2">
              {templates.map((tpl) => {
                const active = tpl.id === selectedTemplateId;
                return (
                  <div
                    key={tpl.id}
                    className={`inline-flex items-center rounded-xl border text-xs font-medium overflow-hidden ${
                      active
                        ? 'bg-[#5c4033] text-[#fdfaf6] border-[#5c4033]'
                        : 'bg-white text-[#4d3529] border-[#dfd2c3]'
                    }`}
                  >
                    <button
                      type="button"
                      onClick={() => handleLoadTemplate(tpl.id)}
                      className="px-3 py-1.5 text-left"
                    >
                      {tpl.title}
                    </button>
                    {templates.length > 1 && (
                      <button
                        type="button"
                        onClick={() => handleDeleteTemplate(tpl.id)}
                        title="Delete template"
                        className={`px-2 py-1.5 border-l ${
                          active
                            ? 'border-[#775647] hover:bg-[#463026]'
                            : 'border-[#e8ddd1] text-[#8a6d5e] hover:bg-[#f7efe6]'
                        }`}
                      >
                        ×
                      </button>
                    )}
                  </div>
                );
              })}
            </div>

            <div className="flex flex-col sm:flex-row gap-2 pt-1">
              <input
                type="text"
                value={newTemplateTitle}
                onChange={(e) => setNewTemplateTitle(e.target.value)}
                placeholder="New template name (e.g., January 2027 Reminder)"
                className="flex-1 px-3 py-1.5 rounded-xl border border-[#dfd2c3] bg-white text-xs focus:outline-none focus:ring-2 focus:ring-[#b8927a]"
              />
              <button
                type="button"
                onClick={handleSaveAsNewTemplate}
                className="px-3.5 py-1.5 rounded-xl bg-[#8c6249] text-[#fdfaf6] text-xs font-medium hover:bg-[#734f3a]"
              >
                Save as New Template
              </button>
              <button
                type="button"
                onClick={handleUpdateCurrentTemplate}
                className="px-3.5 py-1.5 rounded-xl bg-[#f3ebe1] text-[#5c4033] text-xs font-medium hover:bg-[#e6d9ca]"
              >
                Overwrite Selected
              </button>
            </div>
          </div>

          {/* In-App Editor */}
          <div className="bg-[#fdfaf6] border border-[#e6dcd0] rounded-2xl p-5 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <h3 className="font-semibold text-base text-[#3d2b22]">3. Edit Message</h3>

              <div className="flex flex-wrap items-center gap-2">
                <div className="inline-flex rounded-xl bg-[#f3ebe1] p-0.5 text-xs font-medium">
                  <button
                    type="button"
                    onClick={() => {
                      setChannel('whatsapp');
                      setItalicWhatsApp(true);
                    }}
                    className={`px-3 py-1 rounded-lg transition ${
                      channel === 'whatsapp'
                        ? 'bg-[#5c4033] text-[#fdfaf6]'
                        : 'text-[#5c4033]'
                    }`}
                  >
                    WhatsApp
                  </button>
                  <button
                    type="button"
                    onClick={() => setChannel('email')}
                    className={`px-3 py-1 rounded-lg transition ${
                      channel === 'email'
                        ? 'bg-[#5c4033] text-[#fdfaf6]'
                        : 'text-[#5c4033]'
                    }`}
                  >
                    Email
                  </button>
                </div>

                {channel === 'whatsapp' && (
                  <label className="inline-flex items-center gap-1.5 px-3 py-1 rounded-xl bg-[#f5efe8] border border-[#e3d6c7] text-xs font-medium text-[#4d3529] cursor-pointer">
                    <input
                      type="checkbox"
                      checked={italicWhatsApp}
                      onChange={(e) => setItalicWhatsApp(e.target.checked)}
                      className="rounded border-[#b8927a] text-[#5c4033]"
                    />
                    WhatsApp Italics (_text_)
                  </label>
                )}
              </div>
            </div>

            {channel === 'email' && (
              <div>
                <label className="block text-xs font-medium text-[#6b4f40] mb-1">
                  Email Subject
                </label>
                <input
                  type="text"
                  value={emailSubject}
                  onChange={(e) => setEmailSubject(e.target.value)}
                  className="w-full px-3.5 py-2 rounded-xl border border-[#dfd2c3] bg-white text-sm focus:outline-none focus:ring-2 focus:ring-[#b8927a]"
                />
              </div>
            )}

            <div className="flex flex-wrap items-center gap-2">
              <span className="text-xs text-[#7a5c4d]">Insert tag:</span>
              <button
                type="button"
                onClick={() => insertPlaceholder('{Name}')}
                className="px-2.5 py-1 rounded-lg bg-[#f3ebe1] hover:bg-[#e6d9ca] text-xs font-medium text-[#5c4033]"
              >
                + {'{Name}'}
              </button>
              <button
                type="button"
                onClick={() => insertPlaceholder('{Address}')}
                className="px-2.5 py-1 rounded-lg bg-[#f3ebe1] hover:bg-[#e6d9ca] text-xs font-medium text-[#5c4033]"
              >
                + {'{Address}'}
              </button>
            </div>

            <textarea
              rows={5}
              value={messageBody}
              onChange={(e) => setMessageBody(e.target.value)}
              placeholder="Write your message here using {Name} and {Address}..."
              className="w-full px-3.5 py-2.5 rounded-xl border border-[#dfd2c3] bg-white text-sm leading-relaxed focus:outline-none focus:ring-2 focus:ring-[#b8927a]"
            />

            {/* Live Preview */}
            <div className="rounded-xl bg-[#f7f1ea] border border-[#e5d9cc] p-4 space-y-2">
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-semibold uppercase tracking-wide text-[#7a5c4d]">
                  Preview for {previewClient.name}
                </span>
                <button
                  type="button"
                  onClick={handleCopyPreview}
                  className="px-2.5 py-1 rounded-lg bg-white border border-[#dfd2c3] text-xs font-medium text-[#5c4033] hover:bg-[#fbf6f0]"
                >
                  Copy Preview
                </button>
              </div>
              <p className="text-sm text-[#3d2b22] whitespace-pre-line">{renderedPreview}</p>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}