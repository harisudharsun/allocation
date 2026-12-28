window.APP_CONFIG = {
  requiredFields: ['Segment', 'Account Name', 'Client Service Classification', 'CS Allocation', 'Account Manager'],
  uniqueField: 'Account Name',     // duplicates are blocked
  warnDuplicateField: 'MDM ID',    // duplicates need an extra confirmation
  filterFields: ['Segment', 'Client Service Classification', 'CS Allocation', 'Account Manager', 'Country'],
  refreshSeconds: 60,
};
