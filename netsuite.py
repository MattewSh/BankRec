import hashlib, hmac, time, uuid, base64, urllib.parse
import requests


class NetSuiteClient:
    def __init__(self, account_id, consumer_key, consumer_secret, token_id, token_secret):
        self.account_id = account_id.replace('_', '-').lower()
        self.realm      = account_id.replace('-', '_').upper()
        self.base_url   = f"https://{self.account_id}.suitetalk.api.netsuite.com"
        self.consumer_key    = consumer_key
        self.consumer_secret = consumer_secret
        self.token_id        = token_id
        self.token_secret    = token_secret

    # ── OAuth 1.0 TBA ─────────────────────────────────────────────────────────
    def _oauth_header(self, method, url):
        enc = lambda s: urllib.parse.quote(str(s), safe='')
        nonce = uuid.uuid4().hex
        ts    = str(int(time.time()))
        params = {
            'oauth_consumer_key':     self.consumer_key,
            'oauth_nonce':            nonce,
            'oauth_signature_method': 'HMAC-SHA256',
            'oauth_timestamp':        ts,
            'oauth_token':            self.token_id,
            'oauth_version':          '1.0',
        }
        sorted_params = '&'.join(f"{enc(k)}={enc(v)}" for k, v in sorted(params.items()))
        base_str      = f"{method}&{enc(url)}&{enc(sorted_params)}"
        signing_key   = f"{enc(self.consumer_secret)}&{enc(self.token_secret)}"
        sig = base64.b64encode(
            hmac.new(signing_key.encode(), base_str.encode(), hashlib.sha256).digest()
        ).decode()
        params['oauth_signature'] = sig
        return (
            f'OAuth realm="{self.realm}",'
            + ','.join(f'{k}="{enc(v)}"' for k, v in sorted(params.items()))
        )

    # ── SuiteQL ───────────────────────────────────────────────────────────────
    def _page(self, query, offset=0, limit=1000):
        url  = f"{self.base_url}/services/rest/query/v1/suiteql"
        resp = requests.post(
            url,
            json={'q': query, 'offset': offset, 'limit': limit},
            headers={
                'Authorization': self._oauth_header('POST', url),
                'Content-Type':  'application/json',
                'Prefer':        'transient',
            },
            timeout=30,
        )
        resp.raise_for_status()
        return resp.json()

    def suiteql(self, query):
        items, offset = [], 0
        while True:
            page  = self._page(query, offset)
            batch = page.get('items', [])
            items.extend(batch)
            if not page.get('hasMore', False):
                break
            offset += len(batch)
        return items

    # ── Public helpers ────────────────────────────────────────────────────────
    def get_bank_accounts(self):
        """Return [(internal_id, display_name)] for all bank accounts."""
        rows = self.suiteql(
            "SELECT id, acctnumber, fullname FROM Account "
            "WHERE type = 'Bank' ORDER BY acctnumber"
        )
        return [
            (r['id'], f"{r.get('acctnumber', '')} — {r.get('fullname', '')}")
            for r in rows
        ]

    def fetch_gl(self, account_id, as_of_date):
        """
        Returns (balance, error_msg, rows) matching parse_gl() output.
        Rows have data at the same column indices expected by _gl_sheet():
          0=Name  1=Date  3=DocNum  4=Memo  19=Debit  20=Credit  21=Balance
        """
        items = self.suiteql(f"""
            SELECT
                a.fullname                                     AS acctname,
                TO_CHAR(t.trandate, 'YYYY-MM-DD')             AS trandate,
                t.tranid                                       AS docnum,
                tl.memo                                        AS memo,
                CASE WHEN tl.debit  > 0 THEN tl.debit  ELSE 0 END AS debit,
                CASE WHEN tl.credit > 0 THEN tl.credit ELSE 0 END AS credit
            FROM TransactionLine tl
            INNER JOIN Transaction t ON t.id  = tl.transaction
            INNER JOIN Account     a ON a.id  = tl.account
            WHERE tl.account = {account_id}
              AND t.trandate  <= TO_DATE('{as_of_date}', 'YYYY-MM-DD')
              AND t.mainline   = 'F'
              AND (t.voided IS NULL OR t.voided = 'F')
            ORDER BY t.trandate, t.id
        """)

        if not items:
            return None, "No GL transactions found for this account/period.", []

        running = 0.0
        rows = []
        for r in items:
            debit  = float(r.get('debit')  or 0)
            credit = float(r.get('credit') or 0)
            running = round(running + debit - credit, 2)
            row = [None] * 23
            row[0]  = r.get('acctname', '')
            row[1]  = r.get('trandate', '')
            row[3]  = r.get('docnum', '')
            row[4]  = r.get('memo', '')
            row[19] = debit  or None
            row[20] = credit or None
            row[21] = running
            rows.append(row)

        return running, '', rows

    def fetch_rec_detail(self, account_id, as_of_date):
        """
        Returns (balance, as_of, name, rows) matching parse_rec_detail() output.
        Pulls the most recent BankReconciliation on or before as_of_date.
        """
        recs = self.suiteql(f"""
            SELECT
                br.id,
                TO_CHAR(br.endingstatementdate, 'YYYY-MM-DD') AS end_date,
                br.reconciledbalance,
                a.fullname                                     AS acct_name
            FROM BankReconciliation br
            INNER JOIN Account a ON a.id = br.account
            WHERE br.account = {account_id}
              AND br.endingstatementdate <= TO_DATE('{as_of_date}', 'YYYY-MM-DD')
            ORDER BY br.endingstatementdate DESC
        """)

        if not recs:
            return None, as_of_date, '', []

        latest  = recs[0]
        bal     = round(float(latest.get('reconciledbalance') or 0), 2)
        period  = latest.get('end_date', as_of_date)
        acct_nm = latest.get('acct_name', '')
        rec_id  = latest['id']

        txns = self.suiteql(f"""
            SELECT
                t.id,
                t.type,
                TO_CHAR(t.trandate, 'YYYY-MM-DD') AS trandate,
                t.tranid,
                tl.memo,
                tl.amount
            FROM BankStatementMatch bsm
            INNER JOIN Transaction     t  ON t.id  = bsm.transaction
            INNER JOIN TransactionLine tl ON tl.transaction = t.id
                                         AND tl.account = {account_id}
            WHERE bsm.bankreconciliation = {rec_id}
            ORDER BY t.trandate, t.id
        """)

        name = f'Reconciliation Detail — {acct_nm}'
        rows = [
            [name,              None, None, None, None, None, None],
            [f'As of {period}', None, None, None, None, None, None],
            ['ID', 'Transaction Type', 'Date', 'Ref #', 'Memo', '', 'Amount'],
        ]
        for txn in txns:
            rows.append([
                txn.get('id', ''),
                txn.get('type', ''),
                txn.get('trandate', ''),
                txn.get('tranid', ''),
                txn.get('memo', ''),
                '',
                float(txn.get('amount') or 0),
            ])
        rows.append([f'Total as of {period}', None, None, None, None, None, bal])

        return bal, period, name, rows
