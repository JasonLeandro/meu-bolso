'use strict';

const STORAGE_KEY = 'meu-bolso-transactions-v1';
const ACCOUNTS = ['Nubank', 'Santander', 'Bradesco', 'Inter'];
const CREDIT_CARDS = ACCOUNTS;
const CATEGORIES = ['Moradia', 'Transporte', 'Alimentação', 'Lazer', 'Saúde', 'Estudos', 'Impostos', 'Salário', 'Outros'];
const IMPORT_COLUMNS = {
  date: ['data', 'date'],
  movement: ['movimento', 'movimentacao', 'tipodemovimento', 'movement'],
  account: ['conta', 'account'],
  description: ['descricao', 'description'],
  amount: ['valor', 'valorr', 'valorrs', 'valorbrl', 'amount'],
  payment: ['formadepagamento', 'pagamento', 'payment'],
  creditCard: ['cartao', 'cartaodecredito', 'creditcard'],
  installments: ['parcelas', 'parcela', 'installments'],
  recurrence: ['tipo', 'recorrencia', 'tipoderecorrencia', 'recurrence'],
  category: ['categoria', 'category']
};
const CATEGORY_COLORS = {
  Moradia: '#6f83d8',
  Transporte: '#f0a755',
  Alimentação: '#36ad87',
  Lazer: '#a47bd4',
  Saúde: '#e57777',
  Estudos: '#59a8c8',
  Impostos: '#d88158',
  Salário: '#32a887',
  Outros: '#9aa5ae'
};
const VIEW_INFO = {
  dashboard: { title: 'Visão geral', subtitle: 'Acompanhe seu dinheiro com mais clareza e tranquilidade.' },
  transactions: { title: 'Lançamentos', subtitle: 'Todas as suas receitas e despesas em um só lugar.' },
  cashflow: { title: 'Fluxo de caixa', subtitle: 'Acompanhe suas movimentações, dia a dia.' }
};

const state = {
  transactions: loadTransactions(),
  view: 'dashboard',
  dashboardMonth: currentMonth(),
  cashflowMonth: currentMonth(),
  transactionCategory: 'all',
  cashflowCategory: 'all',
  pendingExcelImport: null,
  pendingExcelFile: null,
  editingTransactionId: null,
  toastTimer: null
};

const $ = (selector, root = document) => root.querySelector(selector);
const $$ = (selector, root = document) => Array.from(root.querySelectorAll(selector));
const money = new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' });
const shortMonth = new Intl.DateTimeFormat('pt-BR', { month: 'short' });

function currentMonth() {
  const date = new Date();
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
}

function dateFromInput(value) {
  const [year, month, day] = value.split('-').map(Number);
  return new Date(year, month - 1, day);
}

function loadTransactions() {
  const raw = localStorage.getItem(STORAGE_KEY);
  if (!raw) return [];
  const value = JSON.parse(raw);
  if (!Array.isArray(value) || value.some(item =>
    !item || typeof item.id !== 'string' || !['income', 'expense'].includes(item.type) ||
    typeof item.amount !== 'number' || !Number.isFinite(item.amount) ||
    typeof item.date !== 'string' || typeof item.account !== 'string'
  )) {
    throw new Error('Os dados salvos estão em um formato inválido. Exporte ou limpe os dados do navegador para continuar.');
  }
  return value;
}

function saveTransactions() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state.transactions));
    return true;
  } catch (error) {
    showToast(`Não foi possível salvar neste dispositivo: ${error.message}`);
    return false;
  }
}

function normalizeImportText(value) {
  return String(value == null ? '' : value).trim().normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function importColumnIndexes(headers) {
  return Object.fromEntries(Object.entries(IMPORT_COLUMNS).map(([field, aliases]) => [
    field,
    headers.findIndex(header => aliases.includes(normalizeImportText(header)))
  ]));
}

function importedDate(value) {
  let year;
  let month;
  let day;
  if (value instanceof Date && Number.isFinite(value.getTime())) {
    year = value.getUTCFullYear();
    month = value.getUTCMonth() + 1;
    day = value.getUTCDate();
  } else if (typeof value === 'number' && window.XLSX) {
    const date = XLSX.SSF.parse_date_code(value);
    if (date) {
      year = date.y;
      month = date.m;
      day = date.d;
    }
  } else {
    const text = String(value == null ? '' : value).trim();
    let match = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (match) {
      year = Number(match[1]);
      month = Number(match[2]);
      day = Number(match[3]);
    } else {
      match = text.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/);
      if (match) {
        day = Number(match[1]);
        month = Number(match[2]);
        year = Number(match[3]);
        if (year < 100) year += year < 50 ? 2000 : 1900;
      }
    }
  }
  if (!year || !month || !day) return null;
  const date = new Date(Date.UTC(year, month - 1, day));
  if (date.getUTCFullYear() !== year || date.getUTCMonth() + 1 !== month || date.getUTCDate() !== day) return null;
  return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

function importedAmount(value) {
  if (typeof value === 'number') return value;
  let text = String(value == null ? '' : value).trim().replace(/^R\$\s*/i, '').replace(/\s/g, '');
  const isParenthesized = /^\(.*\)$/.test(text);
  if (isParenthesized) text = text.slice(1, -1);
  if (text.includes(',')) text = text.replace(/\./g, '').replace(',', '.');
  else if (/^-?\d{1,3}(\.\d{3})+$/.test(text)) text = text.replace(/\./g, '');
  const amount = Number(text);
  return isParenthesized ? -amount : amount;
}

function importedChoice(value, choices) {
  const normalized = normalizeImportText(value);
  return choices.find(choice => normalizeImportText(choice) === normalized) || null;
}

function allCategories() {
  const customCategories = state.transactions
    .map(transaction => String(transaction.category || '').trim())
    .filter(category => category && !CATEGORIES.includes(category));
  return [...CATEGORIES, ...new Set(customCategories)];
}

function categoriesForMovement(type) {
  const defaults = type === 'income' ? ['Salário', 'Outros'] :
    CATEGORIES.filter(category => category !== 'Salário');
  const customCategories = state.transactions
    .map(transaction => String(transaction.category || '').trim())
    .filter(category => category && !CATEGORIES.includes(category));
  return [...defaults, ...new Set(customCategories.filter(category => !defaults.includes(category)))];
}

function importedCreditCard(value) {
  const normalized = normalizeImportText(value).replace(/^cartao/, '');
  const aliases = {
    nubank: 'Nubank',
    santander: 'Santander',
    satander: 'Santander',
    bradesco: 'Bradesco',
    inter: 'Inter'
  };
  return aliases[normalized] || null;
}

function parseImportedTransaction(row, columns, lineNumber) {
  const cell = field => columns[field] < 0 ? '' : row[columns[field]];
  const date = importedDate(cell('date'));
  if (!date) throw new Error(`Linha ${lineNumber}: data inválida.`);

  const movement = normalizeImportText(cell('movement'));
  const type = ['entrada', 'receita', 'income'].includes(movement) ? 'income' :
    ['saida', 'despesa', 'expense'].includes(movement) ? 'expense' : null;
  if (!type) throw new Error(`Linha ${lineNumber}: Movimento deve ser Entrada ou Saída.`);

  const account = importedChoice(cell('account'), ACCOUNTS);
  if (!account) throw new Error(`Linha ${lineNumber}: conta desconhecida.`);

  const description = String(cell('description') == null ? '' : cell('description')).trim();
  if (!description) throw new Error(`Linha ${lineNumber}: descrição vazia.`);
  if (description.length > 80) throw new Error(`Linha ${lineNumber}: descrição excede 80 caracteres.`);

  const amount = importedAmount(cell('amount'));
  if (!Number.isFinite(amount) || amount === 0) throw new Error(`Linha ${lineNumber}: valor inválido.`);

  const rawCategory = String(cell('category') == null ? '' : cell('category')).trim();
  const category = importedChoice(rawCategory, CATEGORIES) ||
    rawCategory || (type === 'income' ? 'Salário' : 'Outros');

  const paymentText = normalizeImportText(cell('payment'));
  const rawCard = String(cell('creditCard') == null ? '' : cell('creditCard')).trim();
  const payment = rawCard ? 'credit' :
    ['avista', 'dinheiro', 'cash'].includes(paymentText) ? 'cash' :
    ['cartaodecredito', 'cartao', 'credito', 'credit'].includes(paymentText) ? 'credit' : null;
  if (!payment) throw new Error(`Linha ${lineNumber}: forma de pagamento inválida.`);
  if (payment === 'credit' && type !== 'expense') throw new Error(`Linha ${lineNumber}: receita não pode usar cartão de crédito.`);

  const creditCard = payment === 'credit' ? importedCreditCard(rawCard) : '';
  if (payment === 'credit' && !creditCard) throw new Error(`Linha ${lineNumber}: informe um cartão de crédito válido.`);

  const rawInstallments = String(cell('installments') == null ? '' : cell('installments')).trim();
  const recurrenceText = normalizeImportText(cell('recurrence'));
  const recurrence = !recurrenceText ? 'variable' :
    ['variavel', 'variable'].includes(recurrenceText) ? 'variable' :
      ['fixo', 'fixed'].includes(recurrenceText) ? 'fixed' : null;
  if (!recurrence) throw new Error(`Linha ${lineNumber}: Tipo deve ser Fixo ou Variável.`);
  const requestedInstallments = payment === 'credit' && rawInstallments ? Number(rawInstallments) : 1;
  if (!Number.isInteger(requestedInstallments) || requestedInstallments < 1 || requestedInstallments > 24) {
    throw new Error(`Linha ${lineNumber}: parcelas deve ser um número entre 1 e 24.`);
  }
  const installments = payment === 'credit' && recurrence !== 'fixed' ? requestedInstallments : 1;
  const installmentMode = $('#excel-import-installment-mode').value;
  const amountPerInstallment = payment === 'credit' && recurrence !== 'fixed' &&
    installmentMode === 'per-installment';
  const storedAmount = amountPerInstallment ? Math.abs(amount) * installments : Math.abs(amount);

  return {
    id: `${Date.now()}-${lineNumber}-${Math.random().toString(36).slice(2, 8)}`,
    type,
    description,
    amount: Math.round(storedAmount * 100) / 100,
    date,
    account,
    category,
    payment,
    creditCard: payment === 'credit' ? creditCard : '',
    installments,
    recurrence,
    active: true,
    inactivePeriods: []
  };
}

function parseImportRows(rows) {
  const headerIndex = rows.findIndex(row =>
    row.some(value => String(value == null ? '' : value).trim() !== '')
  );
  if (headerIndex < 0) throw new Error('A primeira aba não contém cabeçalhos.');
  const columns = importColumnIndexes(rows[headerIndex]);
  const labels = {
    date: 'Data',
    movement: 'Movimento',
    account: 'Conta',
    description: 'Descrição',
    amount: 'Valor (R$)',
    payment: 'Forma de pagamento',
    creditCard: 'Cartão',
    installments: 'Parcelas',
    recurrence: 'Tipo',
    category: 'Categoria'
  };
  const requiredFields = Object.keys(labels);
  const missing = requiredFields.filter(field => columns[field] < 0).map(field => labels[field]);
  if (missing.length) throw new Error(`Cabeçalhos obrigatórios ausentes: ${missing.join(', ')}.`);

  const transactions = [];
  const errors = [];
  rows.slice(headerIndex + 1).forEach((row, index) => {
    if (row.every(value => String(value == null ? '' : value).trim() === '')) return;
    try {
      transactions.push(parseImportedTransaction(row, columns, headerIndex + index + 2));
    } catch (error) {
      errors.push(error.message);
    }
  });
  return { transactions, errors };
}

function monthOf(dateString) {
  return dateString.slice(0, 7);
}

function monthDate(monthString) {
  const [year, month] = monthString.split('-').map(Number);
  return new Date(year, month - 1, 1);
}

function monthEndDateString(monthString) {
  const date = monthDate(monthString);
  const lastDay = new Date(date.getFullYear(), date.getMonth() + 1, 0).getDate();
  return `${monthString}-${String(lastDay).padStart(2, '0')}`;
}

function addMonths(monthString, count) {
  const date = monthDate(monthString);
  date.setMonth(date.getMonth() + count);
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
}

function formatMonth(monthString, options = { month: 'long', year: 'numeric' }) {
  return new Intl.DateTimeFormat('pt-BR', options).format(monthDate(monthString));
}

function dateLabel(dateString, options = { day: '2-digit', month: 'short', year: 'numeric' }) {
  return new Intl.DateTimeFormat('pt-BR', options).format(dateFromInput(dateString));
}

function isCreditInstallment(transaction, month) {
  if (transaction.type !== 'expense' || transaction.payment !== 'credit') return false;
  const installmentCount = Math.max(1, Number(transaction.installments) || 1);
  const elapsedMonths = monthsBetween(monthOf(transaction.date), month);
  return elapsedMonths >= 0 && elapsedMonths < installmentCount;
}

function monthsBetween(startMonth, endMonth) {
  const start = monthDate(startMonth);
  const end = monthDate(endMonth);
  return (end.getFullYear() - start.getFullYear()) * 12 + end.getMonth() - start.getMonth();
}

function installmentAmount(transaction, month = monthOf(transaction.date)) {
  const count = Math.max(1, Number(transaction.installments) || 1);
  const index = Math.max(0, Math.min(count - 1, monthsBetween(monthOf(transaction.date), month)));
  const totalCents = Math.round(transaction.amount * 100);
  const baseCents = Math.floor(totalCents / count);
  const extraCents = totalCents % count;
  return (baseCents + (index < extraCents ? 1 : 0)) / 100;
}

function expenseAmountForMonth(transaction, month) {
  if (transaction.type !== 'expense') return 0;
  if (transaction.payment === 'credit') {
    return isCreditInstallment(transaction, month) ? installmentAmount(transaction, month) : 0;
  }
  return monthOf(transaction.date) === month ? transaction.amount : 0;
}

function transactionImpact(transaction, month) {
  if (monthOf(transaction.date) === month) {
    if (transaction.type === 'income') return transaction.amount;
    if (transaction.payment === 'credit') return -installmentAmount(transaction, month);
    return -transaction.amount;
  }
  return isCreditInstallment(transaction, month) ? -installmentAmount(transaction, month) : 0;
}

function accountClass(account) {
  return account.toLowerCase().replace(/[^a-z]/g, '');
}

function creditCardFor(transaction) {
  return transaction.creditCard || transaction.account;
}

function installmentDate(dateString, index) {
  const date = dateFromInput(dateString);
  const targetMonth = monthDate(addMonths(monthOf(dateString), index));
  const lastDay = new Date(targetMonth.getFullYear(), targetMonth.getMonth() + 1, 0).getDate();
  const day = Math.min(date.getDate(), lastDay);
  return `${targetMonth.getFullYear()}-${String(targetMonth.getMonth() + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

function baseCashflowOccurrencesForMonth(month) {
  const occurrences = [];
  state.transactions.forEach(transaction => {
    const startMonth = monthOf(transaction.date);
    const monthOffset = monthsBetween(startMonth, month);
    const isFixed = transaction.recurrence === 'fixed';
    if (monthOffset < 0) return;

    if (transaction.type === 'expense' && transaction.payment === 'credit') {
      const installmentCount = Math.max(1, Number(transaction.installments) || 1);
      if (!isFixed) {
        if (monthOffset >= installmentCount) return;
        occurrences.push({
          ...transaction,
          date: installmentDate(transaction.date, monthOffset),
          amount: installmentAmount(transaction, month),
          installmentNumber: monthOffset + 1,
          installmentCount
        });
        return;
      }

      const firstPurchaseOffset = Math.max(0, monthOffset - installmentCount + 1);
      for (let purchaseOffset = firstPurchaseOffset; purchaseOffset <= monthOffset; purchaseOffset += 1) {
        const installmentNumber = monthOffset - purchaseOffset + 1;
        const purchaseDate = installmentDate(transaction.date, purchaseOffset);
        if (!isTransactionActiveOn(transaction, purchaseDate)) continue;
        occurrences.push({
          ...transaction,
          date: installmentDate(transaction.date, monthOffset),
          amount: installmentAmount(transaction, addMonths(startMonth, installmentNumber - 1)),
          purchaseDate,
          installmentNumber,
          installmentCount
        });
      }
      return;
    }
    if (isFixed || monthOffset === 0) {
      const occurrenceDate = isFixed ? installmentDate(transaction.date, monthOffset) : transaction.date;
      if (isFixed && !isTransactionActiveOn(transaction, occurrenceDate)) return;
      occurrences.push({
        ...transaction,
        date: occurrenceDate,
        installmentNumber: null,
        installmentCount: null
      });
    }
  });
  return occurrences;
}

function rateioAmount(source, occurrence, percent) {
  const count = Number(occurrence.installmentCount) || 1;
  const installmentNumber = Number(occurrence.installmentNumber) || 1;
  if (source.payment === 'credit' && count > 1 && installmentNumber <= count) {
    const totalCents = Math.round(source.amount * 100);
    const baseCents = Math.floor(totalCents / count);
    const extraCents = totalCents % count;
    const centsBefore = baseCents * (installmentNumber - 1) + Math.min(installmentNumber - 1, extraCents);
    const installmentCents = baseCents + (installmentNumber - 1 < extraCents ? 1 : 0);
    const shareBefore = Math.round(centsBefore * percent / 100);
    const shareThrough = Math.round((centsBefore + installmentCents) * percent / 100);
    return (shareThrough - shareBefore) / 100;
  }
  return Math.round(Math.round(occurrence.amount * 100) * percent / 100) / 100;
}

function rateioPercentOf(transaction) {
  const value = transaction.rateioPercent != null ? transaction.rateioPercent : transaction.spouseSharePercent;
  const percent = Number(value);
  return Number.isFinite(percent) && percent > 0 && percent <= 100 ? percent : 0;
}

function rateioNameOf(transaction) {
  const name = String(transaction.rateioName || '').trim();
  return name || (transaction.spouseSharePercent ? 'Esposa' : 'Participante');
}

function cashflowOccurrencesForMonth(month) {
  const occurrences = baseCashflowOccurrencesForMonth(month);
  const sources = new Map(state.transactions.map(transaction => [transaction.id, transaction]));
  const sharedIncome = occurrences
    .filter(transaction => transaction.type === 'expense' && rateioPercentOf(transaction) > 0)
    .map(transaction => {
      const percent = rateioPercentOf(transaction);
      const source = sources.get(transaction.id) || transaction;
      return {
        ...transaction,
        id: `${transaction.id}-rateio-${transaction.date}-${transaction.purchaseDate || ''}-${transaction.installmentNumber || ''}`,
        type: 'income',
        description: `Rateio — ${rateioNameOf(transaction)}: ${transaction.description}`,
        amount: rateioAmount(source, transaction, percent),
        category: transaction.category,
        payment: 'cash',
        creditCard: '',
        installments: 1,
        rateioPercent: null,
        rateioName: null,
        rateioGenerated: true,
        rateioSourceId: transaction.id
      };
    });
  return [...occurrences, ...sharedIncome];
}

function isTransactionActiveOn(transaction, date) {
  const inactivePeriods = Array.isArray(transaction.inactivePeriods) ? transaction.inactivePeriods : [];
  if (!inactivePeriods.length) return transaction.active !== false;
  return !inactivePeriods.some(period =>
    period.from <= date && (!period.to || date < period.to)
  );
}

function balanceAtToday(todayString, account = null) {
  const todayMonth = monthOf(todayString);
  const cashBalance = state.transactions.reduce((balance, transaction) => {
    if (account && transaction.account !== account) return balance;
    if (transaction.payment === 'credit') return balance;
    const direction = transaction.type === 'income' ? 1 : -1;
    if (transaction.recurrence !== 'fixed') {
      return transaction.date <= todayString ? balance + direction * transaction.amount : balance;
    }

    const startMonth = monthOf(transaction.date);
    const elapsedMonths = monthsBetween(startMonth, todayMonth);
    if (elapsedMonths < 0) return balance;
    let updatedBalance = balance;
    for (let offset = 0; offset <= elapsedMonths; offset += 1) {
      const occurrenceDate = installmentDate(transaction.date, offset);
      if (occurrenceDate <= todayString && isTransactionActiveOn(transaction, occurrenceDate)) {
        updatedBalance += direction * transaction.amount;
      }
    }
    return updatedBalance;
  }, 0);
  return cashBalance + rateioIncomeThroughDate(todayString, account);
}

function balanceBeforeMonth(targetMonth) {
  const previousBalance = state.transactions.reduce((balance, transaction) => {
    const startMonth = monthOf(transaction.date);
    const monthsBeforeTarget = monthsBetween(startMonth, targetMonth);
    if (monthsBeforeTarget <= 0) return balance;

    if (transaction.type === 'expense' && transaction.payment === 'credit') {
      const installmentCount = Math.max(1, Number(transaction.installments) || 1);
      let totalPaid = 0;
      const purchaseOffsets = transaction.recurrence === 'fixed' ? monthsBeforeTarget : 1;
      for (let purchaseOffset = 0; purchaseOffset < purchaseOffsets; purchaseOffset += 1) {
        if (transaction.recurrence === 'fixed') {
          const purchaseDate = installmentDate(transaction.date, purchaseOffset);
          if (!isTransactionActiveOn(transaction, purchaseDate)) continue;
        }
        const installmentsPaid = Math.min(installmentCount, monthsBeforeTarget - purchaseOffset);
        for (let installmentIndex = 0; installmentIndex < installmentsPaid; installmentIndex += 1) {
          totalPaid += installmentAmount(transaction, addMonths(startMonth, installmentIndex));
        }
      }
      return balance - totalPaid;
    }

    const direction = transaction.type === 'income' ? 1 : -1;
    if (transaction.recurrence === 'fixed') {
      let total = 0;
      for (let offset = 0; offset < monthsBeforeTarget; offset += 1) {
        const occurrenceDate = installmentDate(transaction.date, offset);
        if (isTransactionActiveOn(transaction, occurrenceDate)) total += transaction.amount;
      }
      return balance + direction * total;
    }
    return transaction.date < `${targetMonth}-01` ? balance + direction * transaction.amount : balance;
  }, 0);
  const previousMonthEnd = monthEndDateString(addMonths(targetMonth, -1));
  return previousBalance + rateioIncomeThroughDate(previousMonthEnd);
}

function rateioIncomeThroughDate(endDate, account = null) {
  const sharedStartMonths = state.transactions
    .filter(transaction => transaction.type === 'expense' && rateioPercentOf(transaction) > 0)
    .map(transaction => monthOf(transaction.date))
    .sort();
  if (!sharedStartMonths.length) return 0;

  const firstMonth = sharedStartMonths[0];
  const endMonth = monthOf(endDate);
  const monthCount = monthsBetween(firstMonth, endMonth);
  if (monthCount < 0) return 0;

  let total = 0;
  for (let offset = 0; offset <= monthCount; offset += 1) {
    const month = addMonths(firstMonth, offset);
    total += cashflowOccurrencesForMonth(month)
      .filter(transaction => transaction.rateioGenerated && transaction.date <= endDate &&
        (!account || transaction.account === account))
      .reduce((sum, transaction) => sum + transaction.amount, 0);
  }
  return total;
}

function netForMonth(month) {
  return cashflowOccurrencesForMonth(month).reduce((balance, transaction) =>
    balance + (transaction.type === 'income' ? transaction.amount : -transaction.amount), 0);
}

function balanceAtMonthEnd(month) {
  if (month !== currentMonth()) return balanceBeforeMonth(month) + netForMonth(month);

  const today = todayDateString();
  const realizedCash = cashflowOccurrencesForMonth(month)
    .filter(transaction => transaction.payment !== 'credit' && transaction.date <= today)
    .reduce((balance, transaction) =>
      balance + (transaction.type === 'income' ? transaction.amount : -transaction.amount), 0);
  return balanceAtToday(today) + netForMonth(month) - realizedCash;
}

function setTodayLabel() {
  const today = new Date();
  $('#today-label').textContent = new Intl.DateTimeFormat('pt-BR', {
    weekday: 'short', day: '2-digit', month: 'short'
  }).format(today).replace('.', '');
  const hour = today.getHours();
  $('#greeting').textContent = hour < 12 ? 'BOM DIA, SEU RESUMO FINANCEIRO' : hour < 18 ? 'BOA TARDE, SEU RESUMO FINANCEIRO' : 'BOA NOITE, SEU RESUMO FINANCEIRO';
}

function render() {
  renderView();
  renderDashboard();
  renderTransactions();
  renderCashflow();
}

function renderView() {
  const info = VIEW_INFO[state.view];
  $('#page-title').textContent = info.title;
  $('#page-subtitle').textContent = info.subtitle;
  $('#breadcrumb-current').textContent = info.title;
  $('#dashboard-month-control').hidden = state.view !== 'dashboard';
  $$('.view-panel').forEach(panel => { panel.hidden = panel.id !== `${state.view}-view`; });
  $$('.nav-link').forEach(button => button.classList.toggle('active', button.dataset.view === state.view));
}

function updateDashboardMonth(month) {
  if (!month) return;
  state.dashboardMonth = month;
  $('#dashboard-month').value = month;
  renderDashboard();
}

function renderDashboard() {
  const selectedMonth = state.dashboardMonth;
  const currentBalance = balanceAtToday(monthEndDateString(selectedMonth));
  const monthTransactions = cashflowOccurrencesForMonth(selectedMonth);
  const income = monthTransactions.filter(item => item.type === 'income').reduce((total, item) => total + item.amount, 0);
  const expenses = monthTransactions.filter(item => item.type === 'expense').reduce((total, item) => total + item.amount, 0);
  const monthlyExpenseCount = monthTransactions.filter(item => item.type === 'expense').length;

  const balanceValue = $('#current-balance');
  balanceValue.textContent = money.format(currentBalance);
  balanceValue.classList.toggle('negative-text', currentBalance < 0);
  $('#balance-caption').textContent = `Saldo acumulado à vista até ${formatMonth(selectedMonth)}`;
  $('#balance-chart-description').textContent = `Projeção a partir de ${formatMonth(selectedMonth)} e dos cinco meses seguintes.`;
  $('#month-income').textContent = money.format(income);
  $('#month-expenses').textContent = money.format(expenses);
  $('#income-count').textContent = `${monthTransactions.filter(item => item.type === 'income').length} ${monthTransactions.filter(item => item.type === 'income').length === 1 ? 'lançamento' : 'lançamentos'}`;
  $('#expense-count').textContent = `${monthlyExpenseCount} ${monthlyExpenseCount === 1 ? 'lançamento' : 'lançamentos'}`;

  renderBalanceChart(selectedMonth);
  renderCategoryChart(selectedMonth);
  renderCreditCards(selectedMonth);
  renderAccountBalances(selectedMonth);
  renderRecentTransactions();
}

function renderBalanceChart(selectedMonth) {
  const months = Array.from({ length: 6 }, (_, index) => addMonths(selectedMonth, index));
  const balances = [];
  months.forEach((month, index) => {
    balances.push(index === 0 ? balanceAtMonthEnd(month) : balances[index - 1] + netForMonth(month));
  });
  const width = 620;
  const height = 220;
  const left = 52;
  const right = 12;
  const top = 14;
  const bottom = 31;
  const minValue = Math.min(0, ...balances);
  const maxValue = Math.max(0, ...balances);
  const range = maxValue - minValue || 1;
  const padding = range * 0.14 || 1;
  const low = minValue - padding;
  const high = maxValue + padding;
  const plotHeight = height - top - bottom;
  const plotWidth = width - left - right;
  const points = balances.map((value, index) => ({
    x: left + (plotWidth * index) / (balances.length - 1),
    y: top + ((high - value) / (high - low)) * plotHeight,
    value,
    month: months[index]
  }));
  const yTicks = Array.from({ length: 4 }, (_, index) => {
    const value = high - ((high - low) * index) / 3;
    const y = top + (plotHeight * index) / 3;
    return `<line class="chart-gridline" x1="${left}" y1="${y}" x2="${width - right}" y2="${y}"></line><text x="0" y="${y + 3}">${compactMoney(value)}</text>`;
  }).join('');
  const line = points.map((point, index) => `${index ? 'L' : 'M'} ${point.x} ${point.y}`).join(' ');
  const area = `${line} L ${points[points.length - 1].x} ${height - bottom} L ${points[0].x} ${height - bottom} Z`;
  const circles = points.map((point, index) => `<circle class="chart-dot" cx="${point.x}" cy="${point.y}" r="${index === 0 ? 4 : 3}"><title>${formatMonth(point.month)}: ${money.format(point.value)}</title></circle>`).join('');
  const labels = points.map(point => `<text x="${point.x}" y="${height - 7}" text-anchor="middle">${shortMonth.format(monthDate(point.month)).replace('.', '')}</text>`).join('');
  $('#balance-chart').innerHTML = `<svg viewBox="0 0 ${width} ${height}" preserveAspectRatio="none" aria-hidden="true"><defs><linearGradient id="chart-gradient" x1="0" x2="0" y1="0" y2="1"><stop offset="0%" stop-color="#10a87a" stop-opacity=".16"></stop><stop offset="100%" stop-color="#10a87a" stop-opacity="0"></stop></linearGradient></defs>${yTicks}<path class="chart-area" d="${area}"></path><path class="chart-line" d="${line}"></path>${circles}${labels}</svg>`;
}

function todayDateString() {
  const today = new Date();
  return `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(today.getDate()).padStart(2, '0')}`;
}

function compactMoney(value) {
  const abs = Math.abs(value);
  if (abs >= 1000000) return `${value < 0 ? '-' : ''}R$${(abs / 1000000).toFixed(1)} mi`;
  if (abs >= 1000) return `${value < 0 ? '-' : ''}R$${(abs / 1000).toFixed(1)} mil`;
  return `${value < 0 ? '-' : ''}R$${Math.round(abs)}`;
}

function renderCategoryChart(month) {
  $('#category-month-description').textContent = `Despesas registradas em ${formatMonth(month)}.`;
  const totals = new Map();
  cashflowOccurrencesForMonth(month).filter(item => item.type === 'expense').forEach(item => {
    totals.set(item.category, (totals.get(item.category) || 0) + item.amount);
  });
  const entries = Array.from(totals.entries()).sort((a, b) => b[1] - a[1]);
  const total = entries.reduce((sum, item) => sum + item[1], 0);
  const wrap = $('#category-chart');
  const legend = $('#category-legend');
  if (!total) {
    wrap.innerHTML = `<div class="chart-empty">Nenhuma despesa em ${escapeHtml(formatMonth(month))}</div>`;
    legend.innerHTML = '';
    return;
  }
  const circumference = 2 * Math.PI * 53;
  let offset = 0;
  const segments = entries.map(([category, amount]) => {
    const length = (amount / total) * circumference;
    const segment = `<circle cx="82.5" cy="82.5" r="53" stroke="${CATEGORY_COLORS[category] || CATEGORY_COLORS.Outros}" stroke-dasharray="${length} ${circumference - length}" stroke-dashoffset="${-offset}" transform="rotate(-90 82.5 82.5)"><title>${category}: ${money.format(amount)}</title></circle>`;
    offset += length;
    return segment;
  }).join('');
  const formattedTotal = total >= 1000 ? compactMoney(total) : money.format(total);
  wrap.innerHTML = `<svg class="donut-chart" viewBox="0 0 165 165" aria-hidden="true"><circle cx="82.5" cy="82.5" r="53" stroke="#f0f3f3"></circle>${segments}</svg><div class="donut-center"><span>Total no mês</span><strong>${formattedTotal}</strong></div>`;
  legend.innerHTML = entries.map(([category, amount]) =>
    `<div class="category-key"><i style="background:${CATEGORY_COLORS[category] || CATEGORY_COLORS.Outros}"></i><span>${escapeHtml(category)}</span><span class="category-amount"><strong>${money.format(amount)}</strong><small>${Math.round(amount / total * 100)}%</small></span></div>`
  ).join('');
}

function renderCreditCards(month) {
  $('#card-month-description').textContent = `Fatura prevista em ${formatMonth(month)}; total registrado nas compras, separado da fatura.`;
  const cardTransactions = cashflowOccurrencesForMonth(month).filter(item => item.type === 'expense' && item.payment === 'credit');
  $('#credit-cards').innerHTML = CREDIT_CARDS.map(card => {
    const invoice = cardTransactions.reduce((sum, transaction) =>
      creditCardFor(transaction) === card ? sum + transaction.amount : sum, 0);
    const purchases = state.transactions.reduce((sum, transaction) =>
      transaction.type === 'expense' && transaction.payment === 'credit' && creditCardFor(transaction) === card ?
        sum + transaction.amount : sum, 0);
    return `<article class="credit-card-item">
              <span class="card-logo ${accountClass(card)}" aria-hidden="true">${card === 'Nubank' ? 'NB' : card === 'Santander' ? 'S' : card === 'Bradesco' ? 'B' : 'I'}</span>
                <div class="credit-card-details">
                  <span>Fatura do mês · ${card}</span>
                  <strong class="${invoice ? '' : 'card-empty'}">${money.format(invoice)}</strong>
                  <small class="card-total">Total registrado: ${money.format(purchases)}</small>
                </div>
            </article>`;
  }).join('');
}

function renderAccountBalances(month) {
  const monthEnd = monthEndDateString(month);
  $('#account-month-description').textContent = `Saldo ao fim de ${formatMonth(month)}, sem faturas de cartão.`;
  $('#account-balances').innerHTML = ACCOUNTS.map(account => {
    const balance = balanceAtToday(monthEnd, account);
    return `<article class="account-balance-item">
              <span class="account-balance-dot ${accountClass(account)}"></span>
              <div><span class="account-balance-name">${escapeHtml(account)}</span><strong class="${balance < 0 ? 'negative-text' : ''}">${money.format(balance)}</strong></div>
            </article>`;
  }).join('');
}

function renderRecentTransactions() {
  const items = [...state.transactions].sort((a, b) => b.date.localeCompare(a.date)).slice(0, 5);
  $('#recent-transactions').innerHTML = items.map(transactionRow).join('');
  $('#recent-empty').hidden = items.length > 0;
  $('#recent-transactions').parentElement.hidden = items.length === 0;
}

function transactionRow(transaction, includeActions = false) {
  const isIncome = transaction.type === 'income';
  const paymentMeta = transaction.payment === 'credit' ?
    `Cartão ${escapeHtml(creditCardFor(transaction))} · ${transaction.installments}x de ${money.format(installmentAmount(transaction))}` :
    `${transaction.recurrence === 'fixed' ? `Fixo · ${transaction.active === false ? 'Inativo' : 'Ativo'}` : 'Variável'} · À vista`;
  const sharePercent = rateioPercentOf(transaction);
  const shareMeta = sharePercent > 0 ?
    ` · Rateio ${sharePercent}% — ${escapeHtml(rateioNameOf(transaction))}` : '';
  const descriptionMeta = `${paymentMeta}${shareMeta}`;
  const fixedStatusAction = transaction.recurrence === 'fixed' ?
    `<button class="fixed-status-button ${transaction.active === false ? 'is-inactive' : 'is-active'}" type="button" data-toggle-fixed="${escapeHtml(transaction.id)}" aria-label="${transaction.active === false ? 'Ativar' : 'Desativar'} ${escapeHtml(transaction.description)}">${transaction.active === false ? 'Inativo' : 'Ativo'}</button>` : '';
  return `<tr>
    <td><div class="description-cell"><span class="transaction-symbol ${isIncome ? '' : 'expense-symbol'}" aria-hidden="true">${isIncome ? '↗' : '↘'}</span><div><div class="description-main">${escapeHtml(transaction.description)}</div><div class="description-sub">${descriptionMeta}</div></div></div></td>
    <td><span class="category-pill">${escapeHtml(transaction.category)}</span></td>
    <td>${dateLabel(transaction.date)}</td>
    <td><span class="account-cell"><i class="account-dot ${accountClass(transaction.account)}"></i>${escapeHtml(transaction.account)}</span></td>
    ${includeActions ? `<td>${transaction.payment === 'credit' ? `Cartão ${escapeHtml(creditCardFor(transaction))}` : 'À vista'}</td>` : ''}
    <td class="align-right ${isIncome ? 'amount-income' : 'amount-expense'}">${isIncome ? '+' : '−'} ${money.format(transaction.amount)}</td>
    ${includeActions ? `<td><div class="row-actions">${fixedStatusAction}<button class="row-action edit-action" type="button" data-edit="${escapeHtml(transaction.id)}" aria-label="Editar ${escapeHtml(transaction.description)}" title="Editar">✎</button><button class="row-action" type="button" data-delete="${escapeHtml(transaction.id)}" aria-label="Excluir ${escapeHtml(transaction.description)}" title="Excluir">×</button></div></td>` : ''}
  </tr>`;
}

function renderTransactions() {
  const monthSelect = $('#month-filter');
  const categorySelect = $('#category-filter');
  const months = Array.from(new Set(state.transactions.map(item => monthOf(item.date)))).sort().reverse();
  const currentValue = monthSelect.value || 'all';
  const currentCategory = categorySelect.value || state.transactionCategory;
  monthSelect.innerHTML = '<option value="all">Todos os meses</option>' +
    months.map(month => `<option value="${month}">${escapeHtml(formatMonth(month))}</option>`).join('');
  monthSelect.value = months.includes(currentValue) ? currentValue : 'all';
  const categories = allCategories();
  categorySelect.innerHTML = '<option value="all">Todas as categorias</option>' +
    categories.map(category => `<option value="${escapeHtml(category)}">${escapeHtml(category)}</option>`).join('');
  categorySelect.value = categories.includes(currentCategory) ? currentCategory : 'all';
  state.transactionCategory = categorySelect.value;

  const query = $('#transaction-search').value.trim().toLocaleLowerCase('pt-BR');
  const type = $('#type-filter').value;
  const month = monthSelect.value;
  const category = categorySelect.value;
  const items = [...state.transactions]
    .filter(item => (type === 'all' || item.type === type) &&
      (month === 'all' || monthOf(item.date) === month) &&
      (category === 'all' || item.category === category) &&
      `${item.description} ${item.category} ${item.account} ${creditCardFor(item)}`.toLocaleLowerCase('pt-BR').includes(query))
    .sort((a, b) => b.date.localeCompare(a.date));
  $('#all-transactions').innerHTML = items.map(item => transactionRow(item, true)).join('');
  $('#all-transactions').parentElement.hidden = items.length === 0;
  $('#transactions-empty').hidden = items.length > 0;
  if (state.transactions.length === 0) {
    $('#transactions-empty-title').textContent = 'Você ainda não tem lançamentos';
    $('#transactions-empty-copy').textContent = 'Adicione uma receita ou despesa para começar a acompanhar suas finanças.';
  } else {
    $('#transactions-empty-title').textContent = 'Nenhum lançamento encontrado';
    $('#transactions-empty-copy').textContent = 'Experimente ajustar os filtros da sua busca.';
  }
}

function renderCashflow() {
  $('#cashflow-month').value = state.cashflowMonth;
  const categories = allCategories();
  const categorySelect = $('#cashflow-category');
  categorySelect.innerHTML = '<option value="all">Todas as categorias</option>' +
    categories.map(category => `<option value="${escapeHtml(category)}">${escapeHtml(category)}</option>`).join('');
  if (state.cashflowCategory !== 'all' && !categories.includes(state.cashflowCategory)) {
    state.cashflowCategory = 'all';
  }
  $('#cashflow-category').value = state.cashflowCategory;
  const monthItems = cashflowOccurrencesForMonth(state.cashflowMonth);
  const income = monthItems.filter(item => item.type === 'income').reduce((sum, item) => sum + item.amount, 0);
  const rateioIncome = monthItems
    .filter(item => item.type === 'income' && item.rateioGenerated)
    .reduce((sum, item) => sum + item.amount, 0);
  const expenses = monthItems.filter(item => item.type === 'expense').reduce((sum, item) => sum + item.amount, 0);
  const net = income - expenses;
  const openingBalance = balanceBeforeMonth(state.cashflowMonth);
  $('#cashflow-month-label').textContent = formatMonth(state.cashflowMonth);
  $('#cashflow-income').textContent = money.format(income);
  $('#cashflow-rateio-income').textContent = money.format(rateioIncome);
  $('#cashflow-expenses').textContent = money.format(expenses);
  $('#cashflow-net').textContent = `${net < 0 ? '− ' : ''}${money.format(Math.abs(net))}`;
  $('#cashflow-net').style.color = net < 0 ? '#dc766e' : '#07845d';
  $('#cashflow-opening').textContent = money.format(openingBalance);
  $('#cashflow-closing').textContent = money.format(openingBalance + net);

  const grouped = new Map();
  const visibleItems = state.cashflowCategory === 'all' ? monthItems :
    monthItems.filter(item => item.category === state.cashflowCategory);
  visibleItems.forEach(item => {
    if (!grouped.has(item.date)) grouped.set(item.date, []);
    grouped.get(item.date).push(item);
  });
  const days = Array.from(grouped.keys()).sort((a, b) => b.localeCompare(a));
  $('#cashflow-groups').innerHTML = days.map(day => {
    const items = grouped.get(day).sort((a, b) => a.description.localeCompare(b.description));
    const dayNet = items.reduce((sum, item) => sum + (item.type === 'income' ? item.amount : -item.amount), 0);
    const heading = `<tr class="cashflow-day-heading"><th colspan="9"><span>${dateLabel(day, { day: '2-digit', month: '2-digit', year: 'numeric' })}</span><span class="day-total">${dayNet >= 0 ? '+' : '−'} ${money.format(Math.abs(dayNet))}</span></th></tr>`;
    const rows = items.map(item => {
      const movement = item.type === 'income' ? 'Entrada' : 'Saída';
      const payment = item.payment === 'credit' ? `Cartão ${creditCardFor(item)}` : 'À vista';
      const installment = item.installmentNumber ? `${item.installmentNumber} de ${item.installmentCount}` : '—';
      const recurrence = item.recurrence === 'fixed' ? 'Fixo' : 'Variável';
      return `<tr><td>${dateLabel(item.date, { day: '2-digit', month: '2-digit', year: 'numeric' })}</td><td>${movement}</td><td>${escapeHtml(item.account)}</td><td>${escapeHtml(item.description)}</td><td class="align-right ${item.type === 'income' ? 'amount-income' : 'amount-expense'}">${money.format(item.amount)}</td><td>${escapeHtml(payment)}</td><td>${installment}</td><td>${recurrence}</td><td>${escapeHtml(item.category)}</td></tr>`;
    }).join('');
    return heading + rows;
  }).join('');
  $('#cashflow-empty').hidden = days.length > 0;
  if (!days.length && monthItems.length && state.cashflowCategory !== 'all') {
    $('#cashflow-empty-title').textContent = 'Nenhuma movimentação nesta categoria';
    $('#cashflow-empty-copy').textContent = 'Escolha outra categoria ou selecione “Todas as categorias”.';
  } else {
    $('#cashflow-empty-title').textContent = 'Nenhuma movimentação neste mês';
    $('#cashflow-empty-copy').textContent = 'Quando você adicionar lançamentos, eles aparecerão aqui por dia.';
  }
  $('#cashflow-table-wrap').hidden = days.length === 0;
}

function escapeHtml(value) {
  return String(value).replace(/[&<>"']/g, character => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  })[character]);
}

function showToast(message) {
  const toast = $('#toast');
  toast.textContent = message;
  toast.classList.add('visible');
  clearTimeout(state.toastTimer);
  state.toastTimer = setTimeout(() => toast.classList.remove('visible'), 3200);
}

function openExcelImportDialog() {
  state.pendingExcelImport = null;
  state.pendingExcelFile = null;
  $('#excel-import-installment-mode').value = 'total';
  $('#excel-import-file').value = '';
  $('#excel-import-file-name').textContent = 'Nenhum arquivo selecionado';
  $('#excel-import-status').textContent = 'Selecione uma planilha para validar os lançamentos.';
  $('#excel-import-errors').innerHTML = '';
  $('#excel-import-errors').hidden = true;
  $('#excel-import-preview').innerHTML = '';
  $('#excel-import-preview-wrap').hidden = true;
  $('#confirm-excel-import').disabled = true;
  $('#confirm-excel-import').textContent = 'Importar lançamentos';
  $('#excel-import-dialog').showModal();
}

async function previewExcelFile(file) {
  state.pendingExcelImport = null;
  state.pendingExcelFile = file;
  $('#excel-import-file-name').textContent = file.name;
  $('#excel-import-status').textContent = 'Lendo e validando a planilha...';
  $('#excel-import-errors').innerHTML = '';
  $('#excel-import-errors').hidden = true;
  $('#excel-import-preview').innerHTML = '';
  $('#excel-import-preview-wrap').hidden = true;
  $('#confirm-excel-import').disabled = true;

  try {
    if (typeof XLSX === 'undefined') throw new Error('O leitor de Excel não foi carregado. Recarregue o aplicativo e tente novamente.');
    const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true });
    const sheetName = workbook.SheetNames[0];
    if (!sheetName) throw new Error('A planilha não contém nenhuma aba.');
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1, raw: true, defval: '' });
    const parsed = parseImportRows(rows);
    state.pendingExcelImport = parsed;
    $('#excel-import-status').textContent = `${parsed.transactions.length} lançamento(s) válido(s) na aba "${sheetName}". ${parsed.errors.length} linha(s) inválida(s) serão ignoradas. A importação acrescenta dados; evite importar o mesmo arquivo novamente.`;
    $('#excel-import-errors').innerHTML = parsed.errors.slice(0, 8)
      .map(error => `<li>${escapeHtml(error)}</li>`).join('');
    if (parsed.errors.length > 8) {
      $('#excel-import-errors').innerHTML += `<li>Mais ${parsed.errors.length - 8} linha(s) inválida(s).</li>`;
    }
    $('#excel-import-errors').hidden = parsed.errors.length === 0;
    $('#excel-import-preview').innerHTML = parsed.transactions.slice(0, 5).map(transaction =>
      `<tr><td>${dateLabel(transaction.date)}</td><td>${transaction.type === 'income' ? 'Entrada' : 'Saída'}</td><td>${escapeHtml(transaction.account)}</td><td>${escapeHtml(transaction.description)}</td><td class="align-right">${money.format(transaction.payment === 'credit' ? installmentAmount(transaction) : transaction.amount)}</td><td>${transaction.payment === 'credit' ? 'Cartão de crédito' : 'À vista'}</td><td>${escapeHtml(transaction.creditCard || '—')}</td><td>${transaction.installments}</td><td>${transaction.recurrence === 'fixed' ? 'Fixo' : 'Variável'}</td><td>${escapeHtml(transaction.category)}</td></tr>`
    ).join('');
    $('#excel-import-preview-wrap').hidden = parsed.transactions.length === 0;
    if (parsed.transactions.length) {
      $('#confirm-excel-import').textContent = `Importar ${parsed.transactions.length} lançamento(s) válido(s)`;
      $('#confirm-excel-import').disabled = false;
    } else if (!parsed.errors.length) {
      $('#excel-import-status').textContent = 'Nenhum lançamento foi encontrado após a linha de cabeçalho.';
    }
  } catch (error) {
    state.pendingExcelImport = null;
    $('#excel-import-status').textContent = `Não foi possível ler a planilha: ${error.message}`;
  }
}

function commitExcelImport() {
  const pendingImport = state.pendingExcelImport;
  if (!pendingImport || !pendingImport.transactions.length) return;
  const previousTransactions = state.transactions;
  state.transactions = [...previousTransactions, ...pendingImport.transactions];
  if (!saveTransactions()) {
    state.transactions = previousTransactions;
    return;
  }

  const importedCount = pendingImport.transactions.length;
  const skippedCount = pendingImport.errors.length;
  state.pendingExcelImport = null;
  state.pendingExcelFile = null;
  $('#excel-import-file').value = '';
  $('#excel-import-dialog').close();
  render();
  showToast(`${importedCount} lançamento(s) importado(s)${skippedCount ? `; ${skippedCount} linha(s) inválida(s) ignorada(s).` : '.'}`);
}

function closeExcelImportDialog() {
  state.pendingExcelImport = null;
  state.pendingExcelFile = null;
  $('#excel-import-file').value = '';
  $('#excel-import-dialog').close();
}

function openDialog(transactionId = null) {
  const form = $('#transaction-form');
  form.reset();
  state.editingTransactionId = transactionId;
  const transaction = transactionId ? state.transactions.find(item => item.id === transactionId) : null;
  if (transactionId && !transaction) {
    state.editingTransactionId = null;
    showToast('Não foi possível encontrar esse lançamento.');
    return;
  }
  const movement = transaction ? transaction.type : 'expense';
  updateMovement(movement);
  $('#rateio-enabled').checked = Boolean(transaction && rateioPercentOf(transaction) > 0);
  $('#rateio-name').value = transaction && rateioPercentOf(transaction) > 0 ? rateioNameOf(transaction) : '';
  $('#rateio-percent').value = transaction && rateioPercentOf(transaction) > 0 ?
    String(rateioPercentOf(transaction)) : '50';
  updateRateioFields();
  form.elements.date.value = transaction ? transaction.date : todayDateString();
  form.elements.category.value = transaction ? transaction.category : movement === 'income' ? 'Salário' : 'Moradia';
  form.elements.description.value = transaction ? transaction.description : '';
  form.elements.amount.value = transaction ? transaction.amount : '';
  form.elements.account.value = transaction ? transaction.account : '';
  form.elements.payment.value = transaction ? transaction.payment || 'cash' : 'cash';
  form.elements.creditCard.value = transaction && transaction.payment === 'credit' ? creditCardFor(transaction) : '';
  form.elements.installments.value = transaction ? String(transaction.installments || 1) : '1';
  form.elements.recurrence.value = transaction ? transaction.recurrence || 'variable' : 'variable';
  $('#dialog-title').textContent = transaction ? 'Editar lançamento' : 'Novo lançamento';
  $('#save-transaction').innerHTML = transaction ? 'Salvar alterações <span aria-hidden="true">→</span>' : 'Salvar lançamento <span aria-hidden="true">→</span>';
  updatePaymentHint();
  $('#form-error').hidden = true;
  $('#transaction-dialog').showModal();
  form.elements.description.focus();
}

function updateMovement(type) {
  $('#movement-value').value = type;
  $$('.movement-option').forEach(button => button.classList.toggle('selected', button.dataset.movement === type));
  const categorySelect = $('#category-select');
  const categories = categoriesForMovement(type);
  categorySelect.innerHTML = categories.map(category => `<option value="${escapeHtml(category)}">${escapeHtml(category)}</option>`).join('');
  $('#payment-select').disabled = type === 'income';
  if (type === 'income') $('#payment-select').value = 'cash';
  updatePaymentHint();
  updateRateioFields();
}

function updatePaymentHint() {
  const payment = $('#payment-select').value;
  const type = $('#movement-value').value;
  const needsCreditCard = type === 'expense' && payment === 'credit';
  $('#credit-card-field').hidden = !needsCreditCard;
  $('#credit-card-select').required = needsCreditCard;
  $('#credit-card-select').disabled = !needsCreditCard;
  $('#installments-field').hidden = type === 'income' || payment !== 'credit';
  $('#payment-hint').textContent = type === 'income' ?
    'A receita será somada ao saldo disponível na data informada.' :
    payment === 'credit' ? 'Informe o cartão; o valor total será distribuído entre as parcelas mensais.' :
      'O lançamento à vista entra diretamente no saldo da conta.';
}

function updateRateioFields() {
  const isExpense = $('#movement-value').value === 'expense';
  const enabled = isExpense && $('#rateio-enabled').checked;
  $('#rateio-section').hidden = !isExpense;
  $('#rateio-enabled').disabled = !isExpense;
  $('#rateio-details').hidden = !enabled;
  $('#rateio-name').disabled = !enabled;
  $('#rateio-name').required = enabled;
  $('#rateio-percent').disabled = !enabled;
}

function submitTransaction(event) {
  event.preventDefault();
  const form = event.currentTarget;
  const formData = new FormData(form);
  const amount = Number(String(formData.get('amount')).replace(',', '.'));
  const error = $('#form-error');
  if (!String(formData.get('description')).trim()) {
    error.textContent = 'Informe uma descrição para o lançamento.';
    error.hidden = false;
    return;
  }
  if (!Number.isFinite(amount) || amount <= 0) {
    error.textContent = 'Informe um valor maior que zero.';
    error.hidden = false;
    return;
  }
  const movementType = String(formData.get('type'));
  const shareEnabled = movementType === 'expense' && form.elements.rateioEnabled.checked;
  const shareName = String(formData.get('rateioName') || '').trim();
  const sharePercent = Number(formData.get('rateioPercent'));
  if (shareEnabled && !shareName) {
    error.textContent = 'Informe o nome para identificar este rateio.';
    error.hidden = false;
    return;
  }
  if (shareEnabled && (!Number.isFinite(sharePercent) || sharePercent <= 0 || sharePercent > 100)) {
    error.textContent = 'Informe um percentual de rateio maior que zero e até 100%.';
    error.hidden = false;
    return;
  }
  const payment = String(formData.get('payment') || 'cash');
  const creditCard = String(formData.get('creditCard') || '');
  if (!formData.get('date') || !ACCOUNTS.includes(formData.get('account'))) {
    error.textContent = 'Confira a data e selecione uma conta válida.';
    error.hidden = false;
    return;
  }
  if (payment === 'credit' && !CREDIT_CARDS.includes(creditCard)) {
    error.textContent = 'Selecione qual cartão de crédito foi utilizado.';
    error.hidden = false;
    return;
  }
  const existingIndex = state.transactions.findIndex(item => item.id === state.editingTransactionId);
  if (state.editingTransactionId && existingIndex < 0) {
    error.textContent = 'Esse lançamento não está mais disponível para edição.';
    error.hidden = false;
    return;
  }
  const existingTransaction = existingIndex >= 0 ? state.transactions[existingIndex] : null;
  const transaction = {
    id: state.editingTransactionId || `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
    type: String(formData.get('type')),
    description: String(formData.get('description')).trim(),
    amount: Math.round(amount * 100) / 100,
    date: String(formData.get('date')),
    account: String(formData.get('account')),
    category: String(formData.get('category')),
    payment,
    creditCard: payment === 'credit' ? creditCard : '',
    installments: Number(formData.get('installments')) || 1,
    recurrence: String(formData.get('recurrence')),
    rateioName: shareEnabled ? shareName : null,
    rateioPercent: shareEnabled ? Math.round(sharePercent * 100) / 100 : null,
    active: existingTransaction ? existingTransaction.active !== false : true,
    inactivePeriods: existingTransaction && Array.isArray(existingTransaction.inactivePeriods) ?
      existingTransaction.inactivePeriods : []
  };
  const previousTransactions = [...state.transactions];
  if (existingIndex >= 0) state.transactions[existingIndex] = transaction;
  else state.transactions.push(transaction);
  if (!saveTransactions()) {
    state.transactions = previousTransactions;
    return;
  }
  state.editingTransactionId = null;
  $('#transaction-dialog').close();
  render();
  showToast(existingIndex >= 0 ? 'Lançamento atualizado com sucesso.' : 'Lançamento salvo com sucesso.');
}

function toggleFixedTransaction(id) {
  const index = state.transactions.findIndex(item => item.id === id);
  if (index < 0 || state.transactions[index].recurrence !== 'fixed') return;

  const original = state.transactions[index];
  const inactivePeriods = Array.isArray(original.inactivePeriods) ?
    original.inactivePeriods.map(period => ({ ...period })) : [];
  const updated = { ...original, inactivePeriods };
  if (original.active === false) {
    let openPeriod = null;
    for (let periodIndex = inactivePeriods.length - 1; periodIndex >= 0; periodIndex -= 1) {
      if (!inactivePeriods[periodIndex].to) {
        openPeriod = inactivePeriods[periodIndex];
        break;
      }
    }
    if (!openPeriod) {
      showToast('Não foi possível reativar: o período de inatividade não está salvo.');
      return;
    }
    openPeriod.to = todayDateString();
    updated.active = true;
  } else {
    inactivePeriods.push({ from: todayDateString(), to: null });
    updated.active = false;
  }

  state.transactions[index] = updated;
  if (!saveTransactions()) {
    state.transactions[index] = original;
    return;
  }
  render();
  showToast(updated.active ? 'Lançamento fixo reativado.' : 'Lançamento fixo desativado.');
}

function deleteTransaction(id) {
  const transaction = state.transactions.find(item => item.id === id);
  if (!transaction || !window.confirm(`Excluir o lançamento "${transaction.description}"?`)) return;
  const previous = state.transactions;
  state.transactions = previous.filter(item => item.id !== id);
  if (!saveTransactions()) {
    state.transactions = previous;
    return;
  }
  render();
  showToast('Lançamento excluído.');
}

function initialize() {
  setTodayLabel();
  $('#category-select').innerHTML = categoriesForMovement('expense')
    .map(category => `<option value="${escapeHtml(category)}">${escapeHtml(category)}</option>`).join('');
  $('#credit-card-select').innerHTML = '<option value="">Selecione o cartão</option>' +
    CREDIT_CARDS.map(card => `<option value="${escapeHtml(card)}">${escapeHtml(card)}</option>`).join('');
  $('#installments-select').innerHTML = Array.from({ length: 24 }, (_, index) =>
    `<option value="${index + 1}">${index + 1} ${index === 0 ? 'parcela' : 'parcelas'}</option>`).join('');
  $('#cashflow-category').innerHTML = '<option value="all">Todas as categorias</option>' +
    allCategories().map(category => `<option value="${escapeHtml(category)}">${escapeHtml(category)}</option>`).join('');
  $('#dashboard-month').value = state.dashboardMonth;
  $('#cashflow-month').value = state.cashflowMonth;

  $$('.nav-link').forEach(button => button.addEventListener('click', () => {
    state.view = button.dataset.view;
    renderView();
  }));
  $('#dashboard-month').addEventListener('change', event => updateDashboardMonth(event.target.value));
  $$('[data-dashboard-month-shift]').forEach(button => button.addEventListener('click', () => {
    updateDashboardMonth(addMonths(state.dashboardMonth, Number(button.dataset.dashboardMonthShift)));
  }));
  $('#import-excel-button').addEventListener('click', openExcelImportDialog);
  $('#excel-import-file').addEventListener('change', event => {
    const file = event.target.files[0];
    if (file) previewExcelFile(file);
  });
  $('#excel-import-installment-mode').addEventListener('change', () => {
    if (state.pendingExcelFile) previewExcelFile(state.pendingExcelFile);
  });
  $('#confirm-excel-import').addEventListener('click', commitExcelImport);
  $('#close-excel-import').addEventListener('click', closeExcelImportDialog);
  $('#cancel-excel-import').addEventListener('click', closeExcelImportDialog);
  $('#excel-import-dialog').addEventListener('click', event => {
    if (event.target === $('#excel-import-dialog')) closeExcelImportDialog();
  });
  $('#new-transaction').addEventListener('click', () => openDialog());
  $$('[data-new-transaction]').forEach(button => button.addEventListener('click', () => openDialog()));
  $$('[data-go="transactions"]').forEach(button => button.addEventListener('click', () => {
    state.view = 'transactions';
    renderView();
  }));
  $$('.movement-option').forEach(button => button.addEventListener('click', () => updateMovement(button.dataset.movement)));
  $('#rateio-enabled').addEventListener('change', updateRateioFields);
  $('#payment-select').addEventListener('change', updatePaymentHint);
  $('#transaction-form').addEventListener('submit', submitTransaction);
  $('.dialog-close').addEventListener('click', () => $('#transaction-dialog').close());
  $('.dialog-cancel').addEventListener('click', () => $('#transaction-dialog').close());
  $('#transaction-dialog').addEventListener('click', event => {
    if (event.target === $('#transaction-dialog')) $('#transaction-dialog').close();
  });
  $('#transaction-search').addEventListener('input', renderTransactions);
  $('#type-filter').addEventListener('change', renderTransactions);
  $('#month-filter').addEventListener('change', renderTransactions);
  $('#category-filter').addEventListener('change', event => {
    state.transactionCategory = event.target.value;
    renderTransactions();
  });
  $('#cashflow-month').addEventListener('change', event => {
    if (!event.target.value) return;
    state.cashflowMonth = event.target.value;
    renderCashflow();
  });
  $('#cashflow-category').addEventListener('change', event => {
    state.cashflowCategory = event.target.value;
    renderCashflow();
  });
  $$('[data-month-shift]').forEach(button => button.addEventListener('click', () => {
    state.cashflowMonth = addMonths(state.cashflowMonth, Number(button.dataset.monthShift));
    renderCashflow();
  }));
  $('[data-month-current]').addEventListener('click', () => {
    state.cashflowMonth = currentMonth();
    renderCashflow();
  });
  document.addEventListener('click', event => {
    const fixedToggleButton = event.target.closest('[data-toggle-fixed]');
    if (fixedToggleButton) {
      toggleFixedTransaction(fixedToggleButton.dataset.toggleFixed);
      return;
    }
    const editButton = event.target.closest('[data-edit]');
    if (editButton) {
      openDialog(editButton.dataset.edit);
      return;
    }
    const deleteButton = event.target.closest('[data-delete]');
    if (deleteButton) deleteTransaction(deleteButton.dataset.delete);
  });
  render();
}

initialize();

if ('serviceWorker' in navigator && window.isSecureContext && location.protocol !== 'file:') {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('./service-worker.js').catch(error => {
      console.error('Não foi possível habilitar o uso offline do Meu Bolso.', error);
    });
  });
}
