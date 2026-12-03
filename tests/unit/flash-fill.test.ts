import { describe, expect, it } from 'vitest';
import { applyFlashFill, synthesizeFlashFill } from '../../src/core/flash-fill';

describe('Flash Fill PBE synthesis engine', () => {
  it('splits first and last names including multi-word last name generalization', () => {
    const firstProgram = synthesizeFlashFill([{ inputs: ['John Smith'], output: 'John' }]);
    expect(firstProgram).not.toBeNull();
    expect(applyFlashFill(firstProgram!, ['Jane Doe'])).toBe('Jane');
    expect(applyFlashFill(firstProgram!, ['Mary Jane Watson'])).toBe('Mary');

    const lastProgram = synthesizeFlashFill([{ inputs: ['John Smith'], output: 'Smith' }]);
    expect(lastProgram).not.toBeNull();
    expect(applyFlashFill(lastProgram!, ['Mary Jane Watson'])).toBe('Watson');

    const middleProgram = synthesizeFlashFill([
      { inputs: ['John Alan Smith'], output: 'Alan' },
      { inputs: ['Mary Jane Watson'], output: 'Jane' },
    ]);
    expect(middleProgram).not.toBeNull();
    expect(applyFlashFill(middleProgram!, ['Ada Augusta Lovelace'])).toBe('Augusta');
  });

  it('generates initials with and without periods', () => {
    const plain = synthesizeFlashFill([
      { inputs: ['John Smith'], output: 'JS' },
      { inputs: ['ada lovelace'], output: 'AL' },
    ]);
    expect(plain).not.toBeNull();
    expect(applyFlashFill(plain!, ['Grace Hopper'])).toBe('GH');

    const dotted = synthesizeFlashFill([
      { inputs: ['John Smith'], output: 'J.S.' },
      { inputs: ['Mary Watson'], output: 'M.W.' },
    ]);
    expect(dotted).not.toBeNull();
    expect(applyFlashFill(dotted!, ['Alan Turing'])).toBe('A.T.');
  });

  it('combines and reorders multiple columns and builds email addresses', () => {
    const lastFirst = synthesizeFlashFill([
      { inputs: ['John', 'Smith'], output: 'Smith, John' },
    ]);
    expect(lastFirst).not.toBeNull();
    expect(applyFlashFill(lastFirst!, ['Ada', 'Lovelace'])).toBe('Lovelace, Ada');

    const email = synthesizeFlashFill([
      { inputs: ['John', 'Smith'], output: 'jsmith@acme.com' },
      { inputs: ['Jane', 'Doe'], output: 'jdoe@acme.com' },
    ]);
    expect(email).not.toBeNull();
    expect(applyFlashFill(email!, ['Grace', 'Hopper'])).toBe('ghopper@acme.com');
  });

  it('extracts email usernames and domains using delimiter positions', () => {
    const user = synthesizeFlashFill([
      { inputs: ['alice.smith@example.org'], output: 'alice.smith' },
      { inputs: ['bob@company.co.uk'], output: 'bob' },
    ]);
    expect(user).not.toBeNull();
    expect(applyFlashFill(user!, ['carol.jones@acme.io'])).toBe('carol.jones');

    const domain = synthesizeFlashFill([
      { inputs: ['alice.smith@example.org'], output: 'example.org' },
      { inputs: ['bob@company.co.uk'], output: 'company.co.uk' },
    ]);
    expect(domain).not.toBeNull();
    expect(applyFlashFill(domain!, ['carol.jones@acme.io'])).toBe('acme.io');
  });

  it('applies UPPER, lower, and Proper case transformations', () => {
    const upper = synthesizeFlashFill([{ inputs: ['john smith'], output: 'JOHN' }]);
    expect(upper).not.toBeNull();
    expect(applyFlashFill(upper!, ['Ada Lovelace'])).toBe('ADA');

    const lower = synthesizeFlashFill([{ inputs: ['JOHN SMITH'], output: 'smith' }]);
    expect(lower).not.toBeNull();
    expect(applyFlashFill(lower!, ['Ada LOVELACE'])).toBe('lovelace');

    const proper = synthesizeFlashFill([{ inputs: ['jOHN sMITH'], output: 'John Smith' }]);
    expect(proper).not.toBeNull();
    expect(applyFlashFill(proper!, ['mARY wATSON'])).toBe('Mary Watson');
  });

  it('formats 10-digit phone numbers and extracts numbers from mixed text', () => {
    const phone = synthesizeFlashFill([
      { inputs: ['5551234567'], output: '(555) 123-4567' },
    ]);
    expect(phone).not.toBeNull();
    expect(applyFlashFill(phone!, ['8005550199'])).toBe('(800) 555-0199');

    const code = synthesizeFlashFill([
      { inputs: ['Order #4821 - Paid'], output: '4821' },
      { inputs: ['Order #99 - Pending'], output: '99' },
    ]);
    expect(code).not.toBeNull();
    expect(applyFlashFill(code!, ['Invoice #10452 - Paid'])).toBe('10452');
  });

  it('returns null when no non-trivial pattern matches', () => {
    expect(synthesizeFlashFill([
      { inputs: ['abc'], output: 'xyz' },
    ])).toBeNull();
    expect(synthesizeFlashFill([])).toBeNull();
  });
});
