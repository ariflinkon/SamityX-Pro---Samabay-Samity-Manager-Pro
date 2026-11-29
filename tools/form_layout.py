"""SamityX Pro 2.0 - one-off layout of the product popups (forms/*.json) on a common grid.

Every popup is as large as a 1366 x 768 screen allows at 100 % zoom (980 x 534 pt; the kit adds 16 pt for
the banner at run time) with the same spacing everywhere: 16 pt margins, a label (24 pt) above its box
(28 pt), 58 pt from one row to the next, white section cards (pnl*) with a numbered dark-blue strip
(lblSec*, caption from Tag "cap:<lang key>") and a light footer band (lblFoot) with the big buttons.
Each control keeps its type and props from the current JSON; only the geometry changes. A control the
layout forgets stops the script, so no control can be lost.

    python tools/form_layout.py            # rewrite forms/*.json
"""
import json, os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
FORMS = os.path.join(HERE, '..', 'forms')
W, H = 980, 534
INNER = H - 28                 # usable height in JSON coordinates (title bar excluded)
FOOT = INNER - 56              # footer band top (450)
BY, BH = FOOT + 10, 34         # footer buttons
M, R = 16, 964                 # left / right content edge
LH, CH, PITCH = 24, 28, 58     # label height, box height, row pitch
SEC = 28                       # strip height


class Form:
    def __init__(self, name):
        self.name = name
        self.path = os.path.join(FORMS, name + '.json')
        self.src = json.load(open(self.path, encoding='utf-8'))
        self.old = {c['name']: c for c in self.src['controls']}
        self.order = [c['name'] for c in self.src['controls']]
        self.geo = {}
        self.new = []            # (name, type, props) of controls this layout adds
        self.back = []           # names drawn first (panels, strips, footer)
        self.props = {}          # name -> props to set (kept with the control's other props)

    def put(self, n, x, y, w, h, typ=None, props=None, back=False):
        if n not in self.old and not any(a[0] == n for a in self.new):
            if typ is None:
                raise SystemExit(f'{self.name}: unknown control {n}')
            self.new.append((n, typ, props or {}))
        self.geo[n] = (x, y, w, h)
        if back and n not in self.back:
            self.back.append(n)

    def prop(self, n, **kv):
        self.props.setdefault(n, {}).update(kv)

    def drop(self, n):
        """A control the form no longer has (its code was removed too)."""
        if n in self.old:
            del self.old[n]
            self.order.remove(n)

    def field(self, lbl, ctl, x, y, w, ch=CH):
        self.put(lbl, x, y, w, LH)
        self.put(ctl, x, y + LH, w, ch)

    def panel(self, n, x, y, w, h, strip=None, key=None):
        self.put('pnl' + n, x, y, w, h, 'Label', {}, back=True)
        if strip:
            props = {'Tag': 'cap:' + key} if key else {}
            self.put(strip, x, y, w, SEC, 'Label', props, back=True)

    def footer(self):
        self.put('lblFoot', 0, FOOT, W, H - FOOT, 'Label', {}, back=True)

    def btn(self, n, x, w, y=BY, h=BH, typ=None, props=None):
        self.put(n, x, y, w, h, typ, props)

    def save(self):
        self.put('lblHead', 0, 0, W, 40)
        missing = [n for n in self.order if n not in self.geo]
        if missing:
            raise SystemExit(f'{self.name}: no place for {missing}')
        ctl = {}
        for n in self.order:
            ctl[n] = dict(self.old[n])
        for n, typ, props in self.new:
            ctl[n] = {'type': typ, 'name': n, 'props': props}
        for n, kv in self.props.items():
            ctl[n]['props'] = dict(ctl[n].get('props') or {}, **kv)
        for n, c in ctl.items():
            x, y, w, h = self.geo[n]
            c['left'], c['top'], c['width'], c['height'] = x, y, w, h
            if c['type'] == 'Label' and n not in self.back and n != 'lblHead':
                pass
        names = ['lblHead'] + self.back + [n for n in self.order if n not in self.back and n != 'lblHead'] + \
                [n for n, _, _ in self.new if n not in self.back]
        out = dict(self.src)
        out['width'], out['height'] = W, H
        out['controls'] = [ctl[n] for n in names]
        open(self.path, 'w', encoding='utf-8').write(json.dumps(out, ensure_ascii=False, indent=1))


def row(f, items, x, y, gap=12):
    """items: (label, control, width) side by side from x; returns the x after the last one."""
    for lbl, c, w in items:
        f.field(lbl, c, x, y, w)
        x += w + gap
    return x


# ------------------------------------------------------------------ Savings
def savings():
    f = Form('frmSavings')
    L, LW, RX, RW = M, 464, 496, 468
    f.panel('1', L, 52, LW, FOOT - 8 - 52, 'lblSec1', 'step.sav1')
    f.field('lblFind', 'txtMember', L + 12, 88, 300)
    f.btn('btnFind', L + 324, 128, 88 + LH, CH)
    f.put('lblMember', L + 12, 144, LW - 24, 42)
    x = [L + 14, L + 94, L + 204, L + 314, L + 394]
    for i, (n, w) in enumerate(zip(['lblH1', 'lblH2', 'lblH3', 'lblH4', 'lblH5'], [80, 110, 110, 80, 56])):
        f.put(n, x[i], 188, w, 20)
    f.put('lstAccounts', L + 12, 208, LW - 24, 82)
    f.put('lblSavTotal', L + 12, 294, LW - 24, 24, 'Label', {})      # total of all the member's accounts
    f.drop('lblProfit')                                                   # v2.0.0: one big info box instead
    f.put('lblMatInfo', L + 12, 322, LW - 24, FOOT - 8 - 4 - 322)
    f.prop('lblMatInfo', WordWrap=True)
    # 2 open an account
    f.panel('2', RX, 52, RW, 194, 'lblOpenHead')
    row(f, [('lblProduct', 'cboProduct', 140), ('lblMonthly', 'txtMonthly', 140), ('lblTenure', 'cboTenure', 140)], RX + 12, 88)
    row(f, [('lblRate', 'txtRate', 100), ('lblFreq', 'cboFreq', 130), ('lblProfitMode', 'cboProfitMode', 196)], RX + 12, 88 + PITCH)
    f.put('chkDepositNow', RX + 12, 88 + 2 * PITCH + 4, 280, 26)
    f.btn('btnOpen', RX + RW - 12 - 150, 150, 88 + 2 * PITCH, 32)
    # 3 withdraw money or profit
    y3 = 254
    f.panel('3', RX, y3, RW, FOOT - 8 - y3, 'lblWdHead')
    row(f, [('lblAmount', 'txtAmount', 120), ('lblCashAcc', 'cboCashAcc', 180), ('lblDate', 'txtDate', 124)], RX + 12, y3 + 36)
    f.field('lblNote', 'txtNote', RX + 12, y3 + 36 + PITCH, 270)
    f.btn('btnWithdraw', RX + RW - 12 - 150, 150, y3 + 36 + PITCH + LH, CH + 2)
    f.put('lblFdrMonth', RX + 12, y3 + 36 + 2 * PITCH - 2, RW - 24, 22)
    f.footer()
    f.put('lblErr', M, FOOT + 4, 300, 46)
    f.btn('btnProfitRun', 330, 210)
    f.btn('btnBreak', 548, 170)
    f.btn('btnCloseAcc', 726, 120)
    f.btn('btnClose', 854, 110)
    f.save()


# ------------------------------------------------------------------ Share
def share():
    f = Form('frmShare')
    f.panel('1', M, 52, R - M, 114, 'lblSec1', 'step.find')
    f.field('lblFind', 'txtMember', M + 12, 88, 300)
    f.btn('btnFind', M + 324, 128, 88 + LH, CH)
    f.put('lblMember', 484, 86, 468, 34)
    f.put('lblHolding', 484, 122, 468, 38)
    y = 176
    f.panel('2', M, y, 464, 196, 'lblTrHead')
    row(f, [('lblTo', 'txtTo', 190), ('lblQty', 'txtQty', 100), ('lblDate', 'txtDate', 124)], M + 12, y + 36)
    f.field('lblRes', 'txtRes', M + 12, y + 36 + PITCH, 200)
    f.btn('btnTransfer', M + 464 - 12 - 150, 150, y + 36 + PITCH + LH, CH + 2)
    f.panel('3', 496, y, 468, 196, 'lblRfHead')
    row(f, [('lblQtyR', 'txtQtyR', 100), ('lblCashAcc', 'cboCashAcc', 220)], 508, y + 36)
    f.field('lblNote', 'txtNote', 508, y + 36 + PITCH, 270)
    f.btn('btnRefund', 964 - 12 - 150, 150, y + 36 + PITCH + LH, CH + 2)
    f.put('lblBuyNote', M, 382, R - M, 56)
    f.footer()
    f.put('lblErr', M, FOOT + 4, 700, 46)
    f.btn('btnClose', 854, 110)
    f.save()


# ------------------------------------------------------------------ Collection
def collect():
    f = Form('frmCollect')
    f.panel('1', M, 52, R - M, 108, 'lblSec1', 'step.find')
    f.field('lblFind', 'txtMember', M + 12, 86, 300)
    f.btn('btnFind', M + 324, 128, 86 + LH, CH)
    f.put('lblMember', 484, 84, 468, 40)
    f.put('lblKind', 484, 124, 468, 32, 'Label', {'WordWrap': True})     # loan / savings of the member
    y = 168
    f.panel('2', M, y, R - M, 174, 'lblSec2', 'step.col2')
    # taller than the strip: a 24 pt button cut the vowel signs under the line (u-kar in "পুরো")
    f.btn('btnPayoff', 512, 160, y, SEC + 3, 'CommandButton', {'Tag': 'role:main'})
    f.btn('btnDues', 676, 136, y, SEC + 3)
    f.btn('btnRemove', 820, 136, y, SEC + 3)
    f.put('lstLines', M + 12, y + 34, R - M - 24, 76)
    x = row(f, [('lblLineType', 'cboLineType', 180), ('lblLineRef', 'cboLineRef', 300), ('lblQty', 'txtQty', 70),
                ('lblAmount', 'txtAmount', 130)], M + 12, y + 114)
    f.btn('btnAddLine', x, R - 12 - x, y + 114 + LH, CH)
    y = 350
    f.panel('3', M, y, R - M, FOOT - 8 - y, 'lblSec3', 'step.col3')
    row(f, [('lblDate', 'txtDate', 120), ('lblPayMode', 'cboPayMode', 140), ('lblCashAcc', 'cboCashAcc', 200),
            ('lblTrxRef', 'txtTrxRef', 140), ('lblNote', 'txtNote', 264)], M + 12, y + 34)
    f.footer()
    f.put('lblTotal', M, FOOT + 4, 480, 46)
    f.put('lblErr', 504, FOOT + 4, 196, 46)
    f.btn('btnSave', 710, 136)
    f.btn('btnClose', 854, 110)
    f.save()


# ------------------------------------------------------------------ Loan application
def loanapply():
    f = Form('frmLoanApply')
    LW = 600
    P = 56                                           # this form is full: 4 pt less between rows
    f.panel('1', M, 52, LW, 94, 'lblSec1', 'step.find')
    f.field('lblFind', 'txtMember', M + 12, 84, 260)
    f.btn('btnFind', M + 284, 120, 84 + LH, CH)
    f.put('lblMember', M + 416, 84, LW - 428, 54)
    y = 152
    f.panel('2', M, y, LW, 262, 'lblSec2', 'step.loan2')
    yy = y + 34
    row(f, [('lblProduct', 'cboProduct', 200), ('lblAmount', 'txtAmount', 120), ('lblN', 'txtN', 96),
            ('lblApplyDate', 'txtApplyDate', 124)], M + 12, yy, 12)
    yy += P
    row(f, [('lblFreq', 'cboFreq', 100), ('lblRateBasis', 'cboRateBasis', 118), ('lblLoanType', 'cboLoanType', 96),
            ('lblSavInst', 'txtSavInst', 152), ('lblWeekDay', 'cboWeekDay', 86)], M + 12, yy, 6)
    yy += P
    f.field('lblMonthDay', 'txtMonthDay', M + 12, yy, 80)
    f.put('lblCollectDays', M + 104, yy, 480, LH)
    dx = M + 104                                    # Thursday is the longest day name in Bangla
    for d, w in zip(['Sat', 'Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri'], [62, 62, 66, 72, 62, 92, 68]):
        f.put('chkD' + d, dx, yy + LH + 2, w - 2, 24)
        dx += w
    yy += P
    row(f, [('lblPurpose', 'txtPurpose', 200), ('lblProdDetails', 'txtProdDetails', 176), ('lblMortgage', 'txtMortgage', 176)],
        M + 12, yy, 12)
    f.put('lblCheck', M, 418, LW, 30)               # v2.0.0: the full result opens in a message window
    f.prop('lblCheck', Visible=False)
    f.put('lblErr', M, 418, LW, 30)
    # guarantors and references (tabs)
    RX, RW = 632, 332
    for i, (n, w) in enumerate([('btnTabG1', 108), ('btnTabG2', 108), ('btnTabRef', 108)]):
        f.btn(n, RX + i * 112, w, 52, 30)
    f.panel('G', RX, 88, RW, FOOT - 8 - 88, 'lblGHead')
    x1, x2, cw = RX + 12, RX + 12 + 154, 142
    gy = 122
    f.field('lblGMember', 'txtGMember', x1, gy, 146)
    f.field('lblGName', 'txtGName', x2, gy, cw)
    f.put('lblGInfo', x1, gy + LH + CH + 2, RW - 24, 20)
    f.field('lblGNID', 'txtGNID', x1, gy + 76, 146)
    f.field('lblGMobile', 'txtGMobile', x2, gy + 76, cw)
    f.field('lblGRel', 'cboGRel', x1, gy + 132, 146)
    f.put('lblGAddr', x2, gy + 132, cw, LH)
    f.put('txtGAddr', x2, gy + 132 + LH, cw, 66)
    f.put('chkG2', x1, 120, RW - 24, 24)
    gy = 148
    f.field('lblG2Member', 'txtG2Member', x1, gy, 146)
    f.field('lblG2Name', 'txtG2Name', x2, gy, cw)
    f.put('lblG2Info', x1, gy + LH + CH + 2, RW - 24, 20)
    f.field('lblG2NID', 'txtG2NID', x1, gy + 76, 146)
    f.field('lblG2Mobile', 'txtG2Mobile', x2, gy + 76, cw)
    f.field('lblG2Rel', 'cboG2Rel', x1, gy + 132, 146)
    f.put('lblG2Addr', x2, gy + 132, cw, LH)
    f.put('txtG2Addr', x2, gy + 132 + LH, cw, 40)
    for k, x in (('1', x1), ('2', x2)):
        f.put(f'lblR{k}Head', x, 122, 146 if k == '1' else cw, 24)
        f.field(f'lblR{k}Name', f'txtR{k}Name', x, 150, 146 if k == '1' else cw)
        f.field(f'lblR{k}Mobile', f'txtR{k}Mobile', x, 206, 146 if k == '1' else cw)
        f.put(f'lblR{k}Addr', x, 262, 146 if k == '1' else cw, LH)
        f.put(f'txtR{k}Addr', x, 262 + LH, 146 if k == '1' else cw, 58)
    f.put('lstG', x1, 354, RW - 24, 52)
    f.btn('btnAddG', x1, RW - 24, 410, 30)
    f.footer()
    f.put('chkApproveNow', M, BY + 6, 236, 24)
    f.put('lblResNow', 258, BY + 7, 112, LH)
    f.put('txtResNow', 372, BY + 4, 120, CH)
    f.btn('btnCheck', 520, 130)
    f.btn('btnApply', 658, 186)
    f.btn('btnClose', 852, 112)
    f.save()


# ------------------------------------------------------------------ Approve / disburse a loan
def loandisburse():
    f = Form('frmLoanDisburse')
    f.panel('1', M, 52, R - M, 186, 'lblSec1', 'step.ld1')
    f.field('lblShow', 'cboShow', M + 12, 86, 200)
    f.put('lstLoans', M + 224, 86, R - M - 236, 90)
    f.put('lblInfo', M + 12, 180, R - M - 24, 54)
    f.prop('lblInfo', WordWrap=True)
    y, ph = 246, FOOT - 8 - 246
    cols = [(M, 308), (M + 316, 308), (M + 632, R - M - 632)]
    f.panel('2', cols[0][0], y, cols[0][1], ph, 'lblApHead')
    x = cols[0][0] + 12
    row(f, [('lblApproved', 'txtApproved', 138), ('lblApDate', 'txtApDate', 138)], x, y + 34, 8)
    f.field('lblRes', 'txtRes', x, y + 34 + PITCH, 284)
    f.btn('btnApprove', x, 138, y + 34 + 2 * PITCH + 2, 32)
    f.btn('btnReject', x + 146, 138, y + 34 + 2 * PITCH + 2, 32)
    f.panel('3', cols[1][0], y, cols[1][1], ph, 'lblDbHead')
    x = cols[1][0] + 12
    row(f, [('lblDbDate', 'txtDbDate', 138), ('lblFirstDue', 'txtFirstDue', 138)], x, y + 34, 8)
    f.field('lblCashAcc', 'cboCashAcc', x, y + 34 + PITCH, 284)
    f.btn('btnDisburse', x, 284, y + 34 + 2 * PITCH + 2, 32)
    f.panel('4', cols[2][0], y, cols[2][1], ph, 'lblRsHead')
    x = cols[2][0] + 12
    row(f, [('lblNewN', 'txtNewN', 88), ('lblNewRate', 'txtNewRate', 88), ('lblNewFirst', 'txtNewFirst', 100)], x, y + 34, 8)
    f.field('lblRes2', 'txtRes2', x, y + 34 + PITCH, 292)
    f.btn('btnReschedule', x, 142, y + 34 + 2 * PITCH + 2, 32)
    f.btn('btnWriteOff', x + 150, 142, y + 34 + 2 * PITCH + 2, 32)
    f.footer()
    f.btn('btnCard', M, 210)
    f.put('lblErr', 238, FOOT + 4, 600, 46)
    f.btn('btnClose', 854, 110)
    f.save()


# ------------------------------------------------------------------ Approvals
def approvals():
    f = Form('frmApprovals')
    f.put('lblHint', M, 52, R - M, 40)
    f.put('lstItems', M, 100, R - M, 266)
    row(f, [('lblCashAcc', 'cboCashAcc', 260), ('lblDate', 'txtDate', 150), ('lblNote', 'txtNote', 514)], M, 376)
    f.footer()
    f.put('lblErr', M, FOOT + 4, 300, 46)
    f.btn('btnApprove', 330, 160)
    f.btn('btnReject', 498, 140)
    f.btn('btnLoanScreen', 646, 200)
    f.btn('btnClose', 854, 110)
    f.save()


# ------------------------------------------------------------------ Salary
def salary():
    f = Form('frmSalary')
    f.field('lblMonth', 'txtMonth', M, 52, 160)
    f.btn('btnPrepare', M + 172, 230, 52 + LH, CH)
    xs = [(M + 3, 360), (M + 363, 150), (M + 513, 150), (M + 663, 150), (M + 813, 130)]
    for n, (x, w) in zip(['lblColName', 'lblColBasic', 'lblColAllow', 'lblColNet', 'lblColStatus'], xs):
        f.put(n, x, 116, w, 22)
    f.put('lstPay', M, 138, R - M, 196)
    x = row(f, [('lblDeduction', 'txtDeduction', 140), ('lblAdvance', 'txtAdvance', 140), ('lblCashAcc', 'cboCashAcc', 240),
                ('lblPayDate', 'txtPayDate', 150)], M, 344)
    f.btn('btnPay', R - 180, 180, 344 + LH, CH + 2)
    f.put('lblAdvInfo', M, 404, R - M, 38)
    f.footer()
    f.put('lblErr', M, FOOT + 4, 780, 46)
    f.btn('btnClose', 854, 110)
    f.save()


# ------------------------------------------------------------------ Exit settlement
def settle():
    f = Form('frmSettle')
    f.put('lblPreview', M, 52, R - M, 300)
    row(f, [('lblStatus', 'cboStatus', 200), ('lblDate', 'txtDate', 150), ('lblCashAcc', 'cboCashAcc', 260),
            ('lblNote', 'txtNote', 302)], M, 366)
    f.footer()
    f.put('lblErr', M, FOOT + 4, 640, 46)
    f.btn('btnSettle', 676, 170)
    f.btn('btnClose', 854, 110)
    f.save()


# ------------------------------------------------------------------ Field officer change
def transfer():
    f = Form('frmTransfer')
    f.put('lblHint', M, 52, R - M, 46)
    f.panel('1', M, 108, R - M, 2 * PITCH + 30)
    row(f, [('lblFrom', 'cboFrom', 300), ('lblTo', 'cboTo', 300), ('lblArea', 'cboArea', 300)], M + 12, 120)
    row(f, [('lblDate', 'txtDate', 160), ('lblNote', 'txtNote', 752)], M + 12, 120 + PITCH)
    f.footer()
    f.put('lblErr', M, FOOT + 4, 600, 46)
    f.btn('btnTransfer', 630, 216)
    f.btn('btnClose', 854, 110)
    f.save()


# ------------------------------------------------------------------ Voucher
def voucher():
    f = Form('frmVoucher')
    row(f, [('lblDate', 'txtDate', 130), ('lblType', 'cboType', 180), ('lblNarr', 'txtNarr', 614)], M, 52)
    x = row(f, [('lblAccount', 'cboAccount', 380), ('lblMember', 'txtMemberNo', 140), ('lblDr', 'txtDr', 140),
                ('lblCr', 'txtCr', 140)], M, 52 + PITCH)
    f.btn('btnAdd', x, R - x, 52 + PITCH + LH, CH)
    f.put('lstLines', M, 172, R - M, 126)
    f.btn('btnRemove', M, 140, 304, 28)
    f.put('lblTotals', M + 152, 306, R - M - 152, 26)
    f.put('lblRevHead', M, 342, R - M, SEC)
    x = row(f, [('lblVNo', 'txtVNo', 170), ('lblReason', 'txtReason', 560)], M, 376)
    f.btn('btnReverse', x, R - x, 376 + LH, CH)
    f.footer()
    f.put('lblErr', M, FOOT + 4, 660, 46)
    f.btn('btnSave', 696, 150)
    f.btn('btnClose', 854, 110)
    f.save()


# ------------------------------------------------------------------ Year end
def yearend():
    f = Form('frmYearEnd')
    f.field('lblFY', 'txtFY', M, 52, 160)
    f.put('chkWeighted', M + 176, 52 + LH + 2, 420, 24)
    f.btn('btnCompute', R - 200, 200, 52 + LH, CH + 2)
    f.put('lstResult', M, 116, R - M, 166)
    f.field('lblAGM', 'txtAGM', M, 290, 240)
    f.btn('btnPost', M + 252, 240, 290 + LH, CH + 2)
    f.put('lblDivHead', M, 354, R - M, SEC)
    x = row(f, [('lblYE', 'cboYE', 200), ('lblPayMode', 'cboPayMode', 180), ('lblCashAcc', 'cboCashAcc', 240),
                ('lblPayDate', 'txtPayDate', 150)], M, 388)
    f.btn('btnPayDiv', x, R - x, 388 + LH, CH)
    f.footer()
    f.put('lblErr', M, FOOT + 4, 800, 46)
    f.btn('btnClose', 854, 110)
    f.save()


# ------------------------------------------------------------------ Monthly bills (colony)
def billgenerate():
    f = Form('frmBillGenerate')
    row(f, [('lblMonth', 'txtMonth', 160), ('lblBillDate', 'txtBillDate', 160)], M, 52)
    f.put('lblHeads', M, 114, R - M, LH)
    f.put('lstHeads', M, 138, R - M, 120)
    f.put('chkLevy', M, 268, 320, 24)
    f.put('lblLevyAmt', 352, 268, 170, LH)
    f.put('txtLevyAmt', 526, 266, 160, CH)
    for i, (n, w) in enumerate([('btnGenerate', 220), ('btnPrint2', 180), ('btnPrint4', 180), ('btnUnits', 180)]):
        f.btn(n, M + [0, 228, 416, 604][i], w, 304, 32)
    f.put('lblVoidHead', M, 348, R - M, SEC)
    x = row(f, [('lblBillNo', 'txtBillNo', 180), ('lblReason', 'txtReason', 540)], M, 382)
    f.btn('btnVoidBill', x, R - x, 382 + LH, CH)
    f.footer()
    f.put('lblErr', M, FOOT + 4, 800, 46)
    f.btn('btnClose', 854, 110)
    f.save()


# ------------------------------------------------------------------ Member (tabs; fields built at run time)
def member():
    f = Form('frmMember')
    f.put('lblFind', M, 56, 120, LH)
    f.put('txtFind', M + 124, 52, 300, CH)
    f.btn('btnFind', M + 432, 120, 52, CH)
    f.put('lstFind', M, 88, 800, 56)
    f.put('mpTabs', M, 150, 800, INNER - 150 - 4)
    f.put('imgPhoto', 672, 186, 136, 160)
    f.btn('btnPhoto', 672, 136, 352, 28)
    bx, bw = 832, R - 832
    for i, n in enumerate(['btnNew', 'btnSave', 'btnCollect', 'btnStatement', 'btnExit']):
        f.btn(n, bx, bw, 150 + i * 52, 46)            # two lines of text fit (long Bangla captions)
        f.prop(n, WordWrap=True)
    f.put('lblErr', bx, 412, bw, 50)
    f.btn('btnClose', bx, bw, INNER - 4 - 34, 34)
    f.save()


if __name__ == '__main__':
    for fn in (savings, share, collect, loanapply, loandisburse, approvals, salary, settle, transfer, voucher,
               yearend, billgenerate, member):
        fn()
    print('forms laid out:', W, 'x', H)
