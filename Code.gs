/**
 * Alertas automáticos de vencimento — Google Apps Script
 *
 * Lê uma planilha de contas a pagar e envia um e-mail com:
 *  - contas em atraso
 *  - contas que vencem hoje
 *  - contas que vencem nos próximos 7 dias
 *
 * Configure os valores abaixo e crie um acionador diário
 * para a função enviarAlertasContas (veja o README).
 */
const CONFIG = {
  NOME_ABA: 'CADASTRO',
  EMAIL_DESTINO: 'seu-email@exemplo.com',
  NOME_REMETENTE: 'Financeiro',
  LINHA_INICIAL: 2
};

function enviarAlertasContas() {
  verificarVencimentosEEnviarEmail();
}

function verificarVencimentosEEnviarEmail() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fuso = ss.getSpreadsheetTimeZone() || "GMT-3";
  const aba = ss.getSheetByName(CONFIG.NOME_ABA) || ss.getSheetByName('FLUXO DE CAIXA') || ss.getSheets()[0];
  const dados = aba.getDataRange().getValues();
  if (dados.length < CONFIG.LINHA_INICIAL) return;

  const cabecalho = dados[0].map(c => String(c).trim().toUpperCase());
  const idxVenc = cabecalho.findIndex(c => c.includes('VENCIMENTO'));
  const idxDesc = cabecalho.findIndex(c => c.includes('DESCRI'));
  const idxValor = cabecalho.findIndex(c => c.includes('VALOR PREVISTO') || c === 'VALOR' || c.includes('VALOR'));
  const idxStatus = cabecalho.findIndex(c => c.includes('STATUS') || c.includes('SITUA'));
  const idxCat = cabecalho.findIndex(c => c.includes('CATEGORIA') || c.includes('CENTRO'));

  if (idxVenc === -1 || idxDesc === -1) return;

  const hojeStr = Utilities.formatDate(new Date(), fuso, 'yyyy-MM-dd');
  const [aH, mH, dH] = hojeStr.split('-').map(Number);
  const dataHoje = new Date(aH, mH - 1, dH);
  const limiteSemana = new Date(aH, mH - 1, dH + 7);

  const contasHoje = [];
  const contasSemana = [];
  const contasAtrasadas = [];
  let totalHoje = 0, totalSemana = 0, totalAtrasadas = 0;

  for (let i = CONFIG.LINHA_INICIAL - 1; i < dados.length; i++) {
    const linha = dados[i];
    const desc = linha[idxDesc];
    if (!desc || String(desc).trim() === '') continue;

    const status = idxStatus !== -1 ? String(linha[idxStatus]).trim().toUpperCase() : '';
    if (status === 'PAGO' || status === 'PAGA' || status === 'LIQUIDADO') continue;

    const rawData = linha[idxVenc];
    if (!rawData) continue;

    let dataVenc;
    if (rawData instanceof Date) {
      const s = Utilities.formatDate(rawData, fuso, 'yyyy-MM-dd');
      const [a, m, d] = s.split('-').map(Number);
      dataVenc = new Date(a, m - 1, d);
    } else {
      const p = String(rawData).trim().split('/');
      if (p.length === 3) dataVenc = new Date(Number(p[2]), Number(p[1]) - 1, Number(p[0]));
    }
    if (!dataVenc || isNaN(dataVenc.getTime())) continue;

    const vRaw = idxValor !== -1 ? linha[idxValor] : 0;
    const vNum = typeof vRaw === 'number' ? vRaw : parseFloat(String(vRaw).replace(/[R$\s]/g, '').replace(/\./g, '').replace(',', '.')) || 0;
    const vFmt = vNum.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
    const cat = idxCat !== -1 && linha[idxCat] ? String(linha[idxCat]).trim() : '';

    const item = {
      desc: desc,
      cat: cat,
      valorFmt: vFmt,
      data: Utilities.formatDate(dataVenc, fuso, 'dd/MM/yyyy')
    };

    if (dataVenc.getTime() === dataHoje.getTime()) {
      contasHoje.push(item);
      totalHoje += vNum;
    } else if (dataVenc > dataHoje && dataVenc <= limiteSemana) {
      contasSemana.push(item);
      totalSemana += vNum;
    } else if (dataVenc < dataHoje) {
      contasAtrasadas.push(item);
      totalAtrasadas += vNum;
    }
  }

  const totalGeral = totalHoje + totalSemana + totalAtrasadas;
  if (contasHoje.length === 0 && contasSemana.length === 0 && contasAtrasadas.length === 0) return;

  const fmtM = (n) => Number(n || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
  const hojeFmt = Utilities.formatDate(new Date(), fuso, 'dd/MM/yyyy');

  let html = '<div style="font-family: Arial, sans-serif; color: #202124; line-height: 1.5; max-width: 600px; margin: 0 auto; padding: 10px;">';
  html += '<h2 style="border-bottom: 2px solid #ddd; padding-bottom: 8px; margin-bottom: 15px;">☕ Resumo Financeiro da Semana</h2>';

  if (contasAtrasadas.length > 0) {
    html += '<div style="background-color: #fce8e6; border-left: 4px solid #c5221f; border-radius: 4px; padding: 12px 14px; margin-bottom: 14px;">';
    html += '<div style="color: #a50e0e; font-weight: bold; margin-bottom: 8px;">🚨 CONTAS URGENTES: ATRASADAS (' + fmtM(totalAtrasadas) + ')</div>';
    html += '<ul style="margin: 0; padding-left: 18px;">';
    contasAtrasadas.forEach(c => {
      const tag = c.cat ? '[' + c.cat + '] ' : '';
      html += '<li style="margin-bottom: 4px;">Venceu em <strong>' + c.data + '</strong>: ' + tag + '<strong>' + c.desc + '</strong> – <span style="font-weight: bold; color: #a50e0e;">' + c.valorFmt + '</span></li>';
    });
    html += '</ul></div>';
  }

  if (contasHoje.length > 0) {
    html += '<div style="background-color: #fef7e0; border-left: 4px solid #f29900; border-radius: 4px; padding: 12px 14px; margin-bottom: 14px;">';
    html += '<div style="color: #b06000; font-weight: bold; margin-bottom: 8px;">⚠️ Contas a Pagar Hoje: (' + fmtM(totalHoje) + ')</div>';
    html += '<ul style="margin: 0; padding-left: 18px;">';
    contasHoje.forEach(c => {
      const tag = c.cat ? '[' + c.cat + '] ' : '';
      html += '<li style="margin-bottom: 4px;">' + tag + '<strong>' + c.desc + '</strong> – <strong>' + c.valorFmt + '</strong></li>';
    });
    html += '</ul></div>';
  } else {
    html += '<div style="background-color: #f8f9fa; border: 1px solid #dadce0; border-radius: 4px; padding: 8px 12px; margin-bottom: 14px; font-style: italic; color: #5f6368; font-size: 13px;">Nenhuma despesa para pagar hoje.</div>';
  }

  if (contasSemana.length > 0) {
    html += '<div style="background-color: #e8f0fe; border-left: 4px solid #1a73e8; border-radius: 4px; padding: 12px 14px; margin-bottom: 14px;">';
    html += '<div style="color: #174ea6; font-weight: bold; margin-bottom: 8px;">📅 Próximos 7 Dias (Semana): (' + fmtM(totalSemana) + ')</div>';
    html += '<ul style="margin: 0; padding-left: 18px;">';
    contasSemana.forEach(c => {
      const tag = c.cat ? '[' + c.cat + '] ' : '';
      html += '<li style="margin-bottom: 4px;">Vence em <strong>' + c.data + '</strong>: ' + tag + '<strong>' + c.desc + '</strong> – <strong>' + c.valorFmt + '</strong></li>';
    });
    html += '</ul></div>';
  } else {
    html += '<div style="background-color: #f8f9fa; border: 1px solid #dadce0; border-radius: 4px; padding: 8px 12px; margin-bottom: 14px; font-style: italic; color: #5f6368; font-size: 13px;">Nenhuma outra despesa prevista para os próximos 7 dias.</div>';
  }

  html += '<div style="background-color: #f1f3f4; border-radius: 4px; padding: 12px 14px; margin-top: 15px;">';
  html += '<div style="font-size: 14px; font-weight: bold; color: #202124;">💰 Total Geral Comprometido: <span style="color: #1a73e8;">' + fmtM(totalGeral) + '</span></div>';
  html += '</div>';

  html += '<div style="margin-top: 20px; font-size: 11px; color: #888; text-align: center;">E-mail automático • ' + CONFIG.NOME_REMETENTE + '</div></div>';

  MailApp.sendEmail({
    to: CONFIG.EMAIL_DESTINO,
    subject: '☕ Resumo Financeiro da Semana [' + hojeFmt + '] - ' + CONFIG.NOME_REMETENTE,
    htmlBody: html
  });
}
