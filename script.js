function onFormSubmit(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Form Responses 1');
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const last = data[data.length - 1];
  const email = last[headers.indexOf('E-mail')];
  // Lista de perguntas com os horários das palestras
  const horarios = [
    'Sexta - 15:00',
    'Sexta - 15:30',
    'Sexta - 16:00',
    'Sábado - 10:30',
    'Sábado - 11:00',
    'Sábado - 11:30',
    'Sábado - 15:00',
    'Sábado - 15:30',
    'Sábado - 16:00',
  ];
  const LIMITE = 3; // novo limite por palestra
  let excedeu = [];
  for (let horario of horarios) {
    const idx = headers.indexOf(horario);
    if (idx === -1) continue;
    const palestraEscolhida = last[idx];
    const totalInscritos = data.reduce((acc, row, i) => {
      if (i === 0) return acc;
      return acc + (row[idx] === palestraEscolhida ? 1 : 0);
    }, 0);
    if (totalInscritos > LIMITE) {
      excedeu.push(`${horario} - ${palestraEscolhida}`);
    }
  }
  if (excedeu.length > 0) {
    // Criar aba "Excedentes" se não existir
    let abaExcedente = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Excedentes');
    if (!abaExcedente) {
      abaExcedente = SpreadsheetApp.getActiveSpreadsheet().insertSheet('Excedentes');
      abaExcedente.appendRow(headers);
    }
    abaExcedente.appendRow(last);
    sheet.deleteRow(data.length);
    // E-mail informando que a inscrição excedeu
    MailApp.sendEmail(email, 'Inscrição NÃO confirmada - Dia de Campo',
      'Olá!\n\nSua inscrição excedeu o número de vagas para as seguintes palestras:\n' +
      excedeu.join('\n') +
      '\n\nPor favor, preencha o formulário novamente escolhendo outras opções com vagas disponíveis.\n\nObrigado!');
  } else {
    // E-mail de confirmação
    MailApp.sendEmail(email, 'Inscrição confirmada - Dia de Campo',
      'Olá!\n\nSua inscrição para o Dia de Campo foi confirmada com sucesso!\n\nNos vemos lá :muda_de_planta:');
  }
}