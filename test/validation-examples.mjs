// ExcelJS 4.4.0 README, Data Validations. Give each A1 example its own cell.
export function validationExamples(date = new Date(2016, 0, 1)) {
  return [
    { type: 'list', allowBlank: true, formulae: ['"One,Two,Three,Four"'] },
    { type: 'list', allowBlank: true, formulae: ['$D$5:$F$5'] },
    {
      type: 'whole',
      operator: 'notEqual',
      showErrorMessage: true,
      formulae: [5],
      errorStyle: 'error',
      errorTitle: 'Five',
      error: 'The value must not be Five',
    },
    {
      type: 'decimal',
      operator: 'between',
      allowBlank: true,
      showInputMessage: true,
      formulae: [1.5, 7],
      promptTitle: 'Decimal',
      prompt: 'The value must between 1.5 and 7',
    },
    {
      type: 'textLength',
      operator: 'lessThan',
      showErrorMessage: true,
      allowBlank: true,
      formulae: [15],
    },
    {
      type: 'date',
      operator: 'lessThan',
      showErrorMessage: true,
      allowBlank: true,
      formulae: [date],
    },
  ];
}
