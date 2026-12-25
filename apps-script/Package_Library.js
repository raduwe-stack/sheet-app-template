/** Version 1.1.1 - Package LIBRARY: starting tables, fields, rules and sample data for a small library.
 *  A package is only a description. The Loan-Return rules live in LoanFlow.js and are shared by every package
 *  with the same pattern (for example tool rental). To add a package, copy this file, change it, and give it a new name.
 */
var PACKAGES = typeof PACKAGES === 'undefined' ? {} : PACKAGES; // "var" on purpose: package files can load in any order
PACKAGES.LIBRARY = {
  name: 'Library',
  tagline: 'Every book, back on its shelf.',
  scene: 'library',
  theme: 'Terracotta',
  // key, tab name, icon, type, code prefix
  tables: [
    ['books', 'Books', 'book', 'List', 'B-'],
    ['members', 'Members', 'users', 'List', 'M-'],
    ['loans', 'Loans', 'loan', 'Transactions', 'L-']
  ],
  // table key, field key, name, type, required, options / refers to, show in list, private
  fields: [
    ['books', 'title', 'Title', 'Text', 'Yes', '', 'Yes', 'No'],
    ['books', 'author', 'Author', 'Text', 'No', '', 'Yes', 'No'],
    ['books', 'category', 'Category', 'Choice', 'No', 'Fiction, History, Science, Children, Reference', 'Yes', 'No'],
    ['books', 'copies', 'Copies', 'Number', 'Yes', '', 'No', 'No'],
    ['members', 'name', 'Name', 'Text', 'Yes', '', 'Yes', 'No'],
    ['members', 'contact', 'Contact', 'Text', 'No', '', 'No', 'Yes'],
    ['loans', 'member', 'Member', 'Reference', 'Yes', 'Members', 'Yes', 'No'],
    ['loans', 'book', 'Book', 'Reference', 'Yes', 'Books', 'Yes', 'No'],
    ['loans', 'borrowed', 'Borrowed', 'Date', 'Yes', '', 'No', 'No'],
    ['loans', 'due', 'Due date', 'Date', 'Yes', '', 'Yes', 'No'],
    ['loans', 'returned', 'Returned', 'Date', 'No', '', 'No', 'No'],
    ['loans', 'status', 'Status', 'Automatic', 'No', '', 'Yes', 'No'],
    ['loans', 'fine', 'Fine', 'Automatic', 'No', '', 'No', 'No'],
    ['loans', 'finePaid', 'Fine paid', 'Choice', 'No', 'Yes, No', 'No', 'No']
  ],
  // extra rows for the Settings tab: key, name, default, options, help
  settings: [
    ['loanDays', 'Loan period (days)', 7, '', 'The due date is filled in automatically with this number of days.'],
    ['finePerDay', 'Fine per day', 1000, '', 'Counted for every calendar day after the due date. 0 = no fines.'],
    ['maxItems', 'Books per member', 3, '', 'The most books one member can have at the same time. 0 = no limit.']
  ],
  // which tables and fields the Loan-Return rules use
  flow: {
    type: 'LOAN', table: 'loans', items: 'books', people: 'members',
    item: 'book', person: 'member', qty: 'copies', from: 'borrowed', due: 'due', back: 'returned', status: 'status', fine: 'fine', paid: 'finePaid'
  },
  // values by field key; loans use positions in the lists above them and day offsets from today
  sample: {
    books: [
      ['Pride and Prejudice', 'Jane Austen', 'Fiction', 3], ['Max Havelaar', 'Multatuli', 'History', 2],
      ['Sitti Nurbaya', 'Marah Rusli', 'Fiction', 4], ['Frankenstein', 'Mary Shelley', 'Fiction', 1],
      ['On the Origin of Species', 'Charles Darwin', 'Science', 2], ['The Secret Garden', 'Frances Hodgson Burnett', 'Children', 3],
      ['Treasure Island', 'Robert Louis Stevenson', 'Children', 2], ['Relativity', 'Albert Einstein', 'Science', 1],
      ['Little Women', 'Louisa May Alcott', 'Fiction', 2], ['The Time Machine', 'H. G. Wells', 'Fiction', 2]
    ],
    members: [['Ayu Lestari', '555-0101'], ['Bima Pratama', '555-0102'], ['Citra Dewi', '555-0103'], ['Dimas Saputra', '555-0104'], ['Eka Wulandari', '555-0105']],
    // person, item, borrowed, due, returned
    loans: [[2, 6, -40, -33, -30], [0, 0, -34, -27, -28], [1, 2, -30, -23, -23], [3, 0, -26, -19, -14], [4, 8, -21, -14, -15],
      [2, 1, -18, -11, -11], [0, 2, -16, -9, -10], [1, 3, -12, -5, null], [3, 1, -9, -2, null], [0, 0, -5, 2, null], [2, 5, -3, 4, null], [4, 2, -1, 6, null]]
  }
};
