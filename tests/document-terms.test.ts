import { describe, expect, it } from 'vitest';
import { replaceTerm, termIn } from '../src/document/terms';

const replaced = (text: string, find: string, now: string, more = {}) =>
  replaceTerm(text, { find, now, ...more }).text;

describe('one term in the place of another', () => {
  it('takes Chinese words as they stand, but for those that are part of another one', () => {
    expect(
      replaceTerm('客户和客户端的客户。', { find: '客户', now: '用户', except: ['客户端'] }),
    ).toEqual({
      text: '用户和客户端的用户。',
      count: 2,
    });
    expect(replaced('我司与贵司', '我司', '本公司')).toBe('本公司与贵司');
  });

  it('keeps capitals and plurals, and takes whole words only', () => {
    expect(
      replaced(
        'The client pays. Clients sign. CLIENT. A client-side client’s form, clientele.',
        'client',
        'customer',
      ),
    ).toBe(
      'The customer pays. Customers sign. CUSTOMER. A client-side customer’s form, clientele.',
    );
    expect(replaced('The firm and other firms', 'firm', 'company')).toBe(
      'The company and other companies',
    );
    expect(replaced('The company and other companies', 'company', 'firm')).toBe(
      'The firm and other firms',
    );
    expect(replaced('Service Providers, a service provider', 'service provider', 'supplier')).toBe(
      'Suppliers, a supplier',
    );
    expect(replaced('In 2025 and 12025, 2025-26', '2025', '2026')).toBe(
      'In 2026 and 12025, 2025-26',
    );
    expect(replaced('用Word写，Wordy', 'Word', 'Excel')).toBe('用Excel写，Wordy');
  });

  it('puts a and an right', () => {
    expect(replaced('Sign a contract, not an order.', 'contract', 'agreement')).toBe(
      'Sign an agreement, not an order.',
    );
    expect(replaced('An order. A client.', 'order', 'purchase')).toBe('A purchase. A client.');
    expect(replaced('a client', 'client', 'user')).toBe('a user');
    expect(replaced('a client', 'client', 'hourly worker')).toBe('an hourly worker');
  });

  it('can take a word exactly as it is written, or change nothing but its capitals', () => {
    expect(replaced('May we meet in May?', 'May', 'June', { exactly: true })).toBe(
      'June we meet in June?',
    );
    expect(replaced('The Internet, internet. Internet too.', 'Internet', 'internet')).toBe(
      'The internet, internet. Internet too.',
    );
    expect(replaced('E-mail us. By e-mail or E-mail.', 'e-mail', 'email')).toBe(
      'Email us. By email or Email.',
    );
  });

  it('says whether a term is in a text', () => {
    expect(termIn('Clients sign', { find: 'client' })).toBe(1);
    expect(termIn('clientele', { find: 'client' })).toBe(0);
    expect(termIn('客户端', { find: '客户', except: ['客户端'] })).toBe(0);
    expect(replaceTerm('a+b (c)', { find: 'b (c)', now: 'd' })).toEqual({ text: 'a+d', count: 1 });
  });
});
