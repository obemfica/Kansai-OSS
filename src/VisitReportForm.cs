using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Windows.Forms;

namespace Kansai
{
    public class VisitReportForm : Form
    {
        private readonly string _pastaRelatorios;
        private readonly AppConfig _config;
        private readonly string _chaveEscola;
        private readonly string _nomeEscolaExibicao;
        private List<CsvLinha> _todasLinhasCsv;
        private readonly List<CsvLinha> _linhasSelecionadasGrade;

        private DateTimePicker _dtpData;
        private ComboBox _cboDatasSalvas;
        private CheckBox _chkIncluirCsv;
        private CheckBox _chkUsarSomenteSelecao;
        private ComboBox _cboTipo;
        private TextBox _txtLocal;
        private TextBox _txtSerial;
        private NumericUpDown _numQtd;
        private TextBox _txtDetalhe;
        private ListBox _lstAtividades;
        private RadioButton _radFormal;
        private RadioButton _radTopicos;
        private TextBox _txtPreview;
        private Label _lblStatusModelo;
        private Button _btnCopiar;
        private Button _btnCopiarIa;
        private ToolTip _ttOs;
        private Label _lblEscHint;
        private bool _aguardandoSegundoEsc;
        private System.Windows.Forms.Timer _timerEsc;
        private System.Windows.Forms.Timer _timerResetCopiar;
        private System.Windows.Forms.Timer _timerResetIa;

        private RascunhoVisitaOs _rascunho;
        private bool _carregando;

        public VisitReportForm(string pastaRelatorios, AppConfig config, string chaveEscola, string nomeEscolaExibicao, List<CsvLinha> linhasCsv)
            : this(pastaRelatorios, config, chaveEscola, nomeEscolaExibicao, linhasCsv, null)
        {
        }

        public VisitReportForm(string pastaRelatorios, AppConfig config, string chaveEscola, string nomeEscolaExibicao, List<CsvLinha> linhasCsv, List<CsvLinha> linhasSelecionadasGrade)
        {
            _pastaRelatorios = pastaRelatorios;
            _config = config ?? new AppConfig();
            _chaveEscola = chaveEscola ?? "Escola";
            _nomeEscolaExibicao = string.IsNullOrWhiteSpace(nomeEscolaExibicao) ? _chaveEscola : nomeEscolaExibicao;
            _todasLinhasCsv = linhasCsv ?? new List<CsvLinha>();
            _linhasSelecionadasGrade = (linhasSelecionadasGrade != null && linhasSelecionadasGrade.Count > 0) ? linhasSelecionadasGrade : null;

            InicializarLayout();
            CarregarDatasSalvas();
            CarregarDataSelecionada(DateTime.Today);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_timerResetCopiar != null)
                {
                    try { _timerResetCopiar.Stop(); _timerResetCopiar.Dispose(); } catch { }
                    _timerResetCopiar = null;
                }
                if (_timerResetIa != null)
                {
                    try { _timerResetIa.Stop(); _timerResetIa.Dispose(); } catch { }
                    _timerResetIa = null;
                }
                if (_timerEsc != null)
                {
                    try { _timerEsc.Stop(); _timerEsc.Dispose(); } catch { }
                    _timerEsc = null;
                }
                if (_ttOs != null)
                {
                    try { _ttOs.Dispose(); } catch { }
                    _ttOs = null;
                }
            }
            base.Dispose(disposing);
        }

        private void VisitReportForm_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                using (HelpGuideForm h = new HelpGuideForm(TopicoAjudaKansai.GeradorOs))
                    h.ShowDialog(this);
                return;
            }
            if (e.KeyCode != Keys.Escape) return;
            e.Handled = true;
            e.SuppressKeyPress = true;
            if (_aguardandoSegundoEsc)
            {
                if (_timerEsc != null) _timerEsc.Stop();
                Close();
                return;
            }
            _aguardandoSegundoEsc = true;
            if (_lblEscHint != null)
            {
                _lblEscHint.Text = "Pressione Esc novamente para fechar...";
                _lblEscHint.ForeColor = UiTheme.WarningAmber;
                _lblEscHint.Font = new Font("Segoe UI", 8.0f, FontStyle.Bold);
            }
            if (_timerEsc == null)
            {
                _timerEsc = new System.Windows.Forms.Timer();
                _timerEsc.Interval = 2000;
                _timerEsc.Tick += delegate(object s, EventArgs ev)
                {
                    _timerEsc.Stop();
                    _aguardandoSegundoEsc = false;
                    if (_lblEscHint != null && !_lblEscHint.IsDisposed)
                    {
                        _lblEscHint.Text = "Esc 2x para fechar";
                        _lblEscHint.ForeColor = UiTheme.TextMuted;
                        _lblEscHint.Font = new Font("Segoe UI", 8.0f);
                    }
                };
            }
            _timerEsc.Stop();
            _timerEsc.Start();
        }

        private void InicializarLayout()
        {
            Text = "Kansai — Gerador de O.S. / Relatório de Visita Técnica";
            ClientSize = new Size(792, 566);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = UiTheme.BgCanvas;
            Font = new Font("Segoe UI", 8.8f);
            KeyPreview = true;
            KeyDown += VisitReportForm_KeyDown;
            UiTheme.AplicarIcone(this);
            _ttOs = new ToolTip { AutoPopDelay = 12000, InitialDelay = 450, ReshowDelay = 150, ShowAlways = true };

            // Header
            Panel header = new Panel { Dock = DockStyle.Top, Height = 58, BackColor = UiTheme.NavyDeep };
            header.Paint += delegate(object s, PaintEventArgs pe)
            {
                UiTheme.DesenharEmblemaK(pe.Graphics, new Rectangle(14, 10, 38, 38));
            };
            Label lTit = new Label
            {
                UseMnemonic = false,
                Text = "Relatório de Visita Técnica (O.S.)",
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 12.5f, FontStyle.Bold)
            };
            lTit.SetBounds(62, 8, 460, 22);
            Label lSub = new Label
            {
                UseMnemonic = false,
                Text = "Escola: " + _nomeEscolaExibicao + "  •  Rascunho salvo automaticamente por dia no pendrive",
                ForeColor = UiTheme.AccentCyan,
                Font = new Font("Segoe UI", 8.2f)
            };
            lSub.SetBounds(64, 32, 620, 18);
            Button btnAjuda = new Button
            {
                Text = "? Ajuda",
                BackColor = Color.FromArgb(28, 52, 92),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.2f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnAjuda.FlatAppearance.BorderColor = UiTheme.AccentCyan;
            btnAjuda.SetBounds(698, 15, 80, 28);
            btnAjuda.Click += delegate
            {
                using (HelpGuideForm h = new HelpGuideForm(TopicoAjudaKansai.GeradorOs))
                    h.ShowDialog(this);
            };
            _ttOs.SetToolTip(btnAjuda, "Abrir guia animado do Gerador de O.S. (F1).");
            header.Controls.AddRange(new Control[] { lTit, lSub, btnAjuda });
            Controls.Add(header);

            // Barra superior de Data + CSV
            Panel cardTop = UiTheme.CriarCard(14, 66, 764, 42, "");
            Label lDt = new Label { Text = "Data da visita:", Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), ForeColor = UiTheme.NavyDeep };
            lDt.SetBounds(12, 12, 92, 18);
            _dtpData = new DateTimePicker { Format = DateTimePickerFormat.Short, Font = new Font("Segoe UI", 8.8f) };
            _dtpData.SetBounds(106, 9, 104, 24);
            _dtpData.ValueChanged += delegate(object s, EventArgs e)
            {
                if (_carregando) return;
                CarregarDataSelecionada(_dtpData.Value.Date);
            };

            Label lHist = new Label { Text = "Salvos:", Font = new Font("Segoe UI", 8.3f), ForeColor = UiTheme.TextMuted };
            lHist.SetBounds(222, 12, 48, 18);
            _cboDatasSalvas = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Font = new Font("Segoe UI", 8.3f) };
            _cboDatasSalvas.SetBounds(272, 9, 118, 24);
            _cboDatasSalvas.SelectedIndexChanged += delegate(object s, EventArgs e)
            {
                if (_carregando) return;
                string txt = _cboDatasSalvas.SelectedItem as string;
                DateTime dt;
                if (!string.IsNullOrEmpty(txt) && DateTime.TryParseExact(txt, "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
                {
                    _carregando = true;
                    _dtpData.Value = dt;
                    _carregando = false;
                    CarregarDataSelecionada(dt);
                }
            };

            _chkIncluirCsv = new CheckBox
            {
                Text = "Incluir notebooks do CSV desta data (0)",
                Font = new Font("Segoe UI", 8.4f, FontStyle.Bold),
                ForeColor = UiTheme.NavyMid,
                Checked = true
            };
            _chkIncluirCsv.SetBounds(406, _linhasSelecionadasGrade != null ? 2 : 10, 346, 20);
            _ttOs.SetToolTip(_chkIncluirCsv, "Quando marcado, resume automaticamente no texto os equipamentos registrados no CSV nesta data.");
            _chkIncluirCsv.CheckedChanged += delegate(object s, EventArgs e)
            {
                if (_carregando || _rascunho == null) return;
                _rascunho.IncluirNotebooksCsv = _chkIncluirCsv.Checked;
                if (_chkUsarSomenteSelecao != null) _chkUsarSomenteSelecao.Enabled = _chkIncluirCsv.Checked;
                SalvarERegerarTexto();
            };

            if (_linhasSelecionadasGrade != null)
            {
                _chkUsarSomenteSelecao = new CheckBox
                {
                    Text = string.Format("Usar apenas as {0} linha(s) selecionada(s) na grade", _linhasSelecionadasGrade.Count),
                    Font = new Font("Segoe UI", 8.0f, FontStyle.Bold),
                    ForeColor = UiTheme.AccentBlue,
                    Checked = false
                };
                _chkUsarSomenteSelecao.SetBounds(406, 22, 346, 18);
                _ttOs.SetToolTip(_chkUsarSomenteSelecao, "Quando marcado, gera o texto da O.S. usando somente os equipamentos que você selecionou na tabela do CSV.");
                _chkUsarSomenteSelecao.CheckedChanged += delegate(object s, EventArgs e)
                {
                    if (_carregando || _rascunho == null) return;
                    SalvarERegerarTexto();
                };
                cardTop.Controls.Add(_chkUsarSomenteSelecao);
            }

            cardTop.Controls.AddRange(new Control[] { lDt, _dtpData, lHist, _cboDatasSalvas, _chkIncluirCsv });
            Controls.Add(cardTop);

            // Coluna Esquerda: Atividades avulsas
            Panel cardEsq = UiTheme.CriarCard(14, 116, 316, 400, "Atividades da Visita (auto-salvo)");

            Label lTipo = new Label { Text = "Tipo:", Font = new Font("Segoe UI", 8.1f, FontStyle.Bold) };
            lTipo.SetBounds(12, 40, 120, 16);
            _cboTipo = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Font = new Font("Segoe UI", 8.5f) };
            _cboTipo.Items.AddRange(VisitReportService.TiposAtividade);
            _cboTipo.SelectedIndex = 0;
            _cboTipo.SetBounds(12, 57, 212, 23);

            Label lQtd = new Label { Text = "Qtd:", Font = new Font("Segoe UI", 8.1f, FontStyle.Bold) };
            lQtd.SetBounds(232, 40, 60, 16);
            _numQtd = new NumericUpDown { Minimum = 1, Maximum = 999, Value = 1, Font = new Font("Segoe UI", 8.5f) };
            _numQtd.SetBounds(232, 57, 70, 23);

            Label lLoc = new Label { Text = "Sala / Local (ex.: sala 06, secretaria):", Font = new Font("Segoe UI", 8.1f, FontStyle.Bold) };
            lLoc.SetBounds(12, 86, 290, 16);
            _txtLocal = new TextBox { Font = new Font("Segoe UI", 8.6f) };
            _txtLocal.SetBounds(12, 103, 290, 23);

            Label lSn = new Label { Text = "S/N (opcional):", Font = new Font("Segoe UI", 8.1f, FontStyle.Bold) };
            lSn.SetBounds(12, 132, 290, 16);
            _txtSerial = new TextBox { Font = new Font("Consolas", 8.6f) };
            _txtSerial.SetBounds(12, 149, 290, 23);

            Label lDet = new Label { Text = "Detalhe (ou nome do AP, ex.: AP01):", Font = new Font("Segoe UI", 8.1f, FontStyle.Bold) };
            lDet.SetBounds(12, 178, 290, 16);
            _txtDetalhe = new TextBox { Font = new Font("Segoe UI", 8.6f) };
            _txtDetalhe.SetBounds(12, 195, 290, 23);

            Button btnAdd = new Button
            {
                Text = "+ Adicionar",
                BackColor = UiTheme.SuccessGreen,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.4f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnAdd.FlatAppearance.BorderSize = 0;
            btnAdd.SetBounds(12, 226, 142, 28);
            btnAdd.Click += BtnAdicionar_Click;
            _ttOs.SetToolTip(btnAdd, "Adicionar a atividade preenchida acima à lista do dia.");

            Button btnColarRascunho = new Button
            {
                Text = "Colar rascunho...",
                BackColor = UiTheme.SoftBlueBg,
                ForeColor = UiTheme.NavyDeep,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.2f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnColarRascunho.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
            btnColarRascunho.SetBounds(158, 226, 144, 28);
            btnColarRascunho.Click += BtnColarRascunho_Click;
            _ttOs.SetToolTip(btnColarRascunho, "Cole um texto livre (mesmo com emojis e 'quantidade: 3') para o Kansai importar e montar a O.S. offline.");

            _lstAtividades = new ListBox { Font = new Font("Segoe UI", 8.2f), HorizontalScrollbar = true };
            _lstAtividades.SetBounds(12, 262, 290, 96);
            _lstAtividades.KeyDown += delegate(object s, KeyEventArgs ke)
            {
                if (ke.KeyCode == Keys.Delete)
                {
                    BtnRemover_Click(s, EventArgs.Empty);
                    ke.Handled = true;
                }
            };
            _ttOs.SetToolTip(_lstAtividades, "Lista salva automaticamente. Pressione Delete ou clique em Remover para excluir (a seleção sobe para o item anterior).");

            Button btnRem = new Button
            {
                Text = "Remover selecionada",
                BackColor = Color.White,
                ForeColor = UiTheme.DangerRed,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.2f),
                Cursor = Cursors.Hand
            };
            btnRem.FlatAppearance.BorderColor = Color.FromArgb(235, 190, 190);
            btnRem.SetBounds(12, 364, 290, 26);
            btnRem.Click += BtnRemover_Click;

            cardEsq.Controls.AddRange(new Control[] { lTipo, _cboTipo, lQtd, _numQtd, lLoc, _txtLocal, lSn, _txtSerial, lDet, _txtDetalhe, btnAdd, btnColarRascunho, _lstAtividades, btnRem });
            Controls.Add(cardEsq);

            // Coluna Direita: Texto gerado editavel + exportacao .docx
            Panel cardDir = UiTheme.CriarCard(340, 116, 438, 400, "Texto da Ordem de Serviço (editável)");

            _radFormal = new RadioButton { Text = "Texto corrido formal (O.S.)", Font = new Font("Segoe UI", 8.2f, FontStyle.Bold), Checked = true };
            _radFormal.SetBounds(12, 40, 200, 20);
            _radFormal.CheckedChanged += delegate(object s, EventArgs e)
            {
                if (_carregando || !_radFormal.Checked) return;
                RegerarTexto();
            };
            _radTopicos = new RadioButton { Text = "Tópicos resumidos", Font = new Font("Segoe UI", 8.2f) };
            _radTopicos.SetBounds(216, 40, 140, 20);
            _radTopicos.CheckedChanged += delegate(object s, EventArgs e)
            {
                if (_carregando || !_radTopicos.Checked) return;
                RegerarTexto();
            };

            Button btnRegerar = new Button
            {
                Text = "Regerar",
                BackColor = Color.White,
                ForeColor = UiTheme.NavyDeep,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnRegerar.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnRegerar.SetBounds(358, 38, 68, 23);
            btnRegerar.Click += delegate(object s, EventArgs e) { RegerarTexto(); };
            _ttOs.SetToolTip(btnRegerar, "Recriar o texto automaticamente a partir do CSV e da lista de atividades (descarta edições manuais na caixa).");

            _txtPreview = new TextBox
            {
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                Font = new Font("Segoe UI", 9f),
                BackColor = Color.White,
                ForeColor = UiTheme.TextPrimary
            };
            _txtPreview.SetBounds(12, 66, 414, 256);
            _txtPreview.TextChanged += delegate(object s, EventArgs e)
            {
                if (_carregando || _rascunho == null) return;
                _rascunho.TextoEditado = _txtPreview.Text;
                try { VisitReportService.SalvarRascunho(_pastaRelatorios, _rascunho); } catch { }
            };

            _lblStatusModelo = new Label
            {
                UseMnemonic = false,
                Font = new Font("Segoe UI", 7.8f, FontStyle.Italic),
                ForeColor = UiTheme.TextMuted
            };
            _lblStatusModelo.SetBounds(12, 328, 414, 18);

            _btnCopiar = new Button
            {
                Text = "Copiar Texto",
                BackColor = UiTheme.AccentBlue,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.6f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            _btnCopiar.FlatAppearance.BorderSize = 0;
            _btnCopiar.SetBounds(12, 352, 128, 34);
            _btnCopiar.Click += BtnCopiar_Click;

            Button btnExportarDocx = new Button
            {
                Text = "Exportar .docx",
                BackColor = UiTheme.SuccessGreen,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.6f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnExportarDocx.FlatAppearance.BorderSize = 0;
            btnExportarDocx.SetBounds(146, 352, 134, 34);
            btnExportarDocx.Click += BtnExportarDocx_Click;

            Button btnModelo = new Button
            {
                Text = "Modelo .docx...",
                BackColor = UiTheme.SoftBlueBg,
                ForeColor = UiTheme.NavyDeep,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.2f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnModelo.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
            btnModelo.SetBounds(286, 352, 140, 34);
            btnModelo.Click += BtnModeloDocx_Click;
            _ttOs.SetToolTip(btnModelo, "Importar ou remover seu próprio arquivo .docx timbrado (tags: {{ESCOLA}}, {{DATA}}, {{DESCRICAO}}, {{TECNICO}}, {{EMPRESA}}, etc.).");

            cardDir.Controls.AddRange(new Control[] { _radFormal, _radTopicos, btnRegerar, _txtPreview, _lblStatusModelo, _btnCopiar, btnExportarDocx, btnModelo });
            Controls.Add(cardDir);

            // Rodape
            Button btnAbrirPastaOs = new Button
            {
                Text = "Abrir pasta relatorios\\os\\",
                BackColor = Color.White,
                ForeColor = UiTheme.NavyMid,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.2f),
                Cursor = Cursors.Hand
            };
            btnAbrirPastaOs.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnAbrirPastaOs.SetBounds(14, 524, 190, 30);
            btnAbrirPastaOs.Click += delegate(object s, EventArgs e)
            {
                string dir = VisitReportService.ObterPastaOs(_pastaRelatorios);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                try { using (Process p = Process.Start("explorer.exe", dir)) { } } catch { }
            };

            _btnCopiarIa = new Button
            {
                Text = "Copiar p/ IA",
                BackColor = UiTheme.SoftBlueBg,
                ForeColor = UiTheme.NavyDeep,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.3f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            _btnCopiarIa.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
            _btnCopiarIa.SetBounds(212, 524, 152, 30);
            _btnCopiarIa.Click += BtnCopiarParaIa_Click;
            _ttOs.SetToolTip(_btnCopiarIa, "Copia o prompt completo (regras da O.S. + CSV do dia + atividades) pronto para colar no Gemini ou outra IA.");

            _lblEscHint = new Label
            {
                UseMnemonic = false,
                Text = "Esc 2x para fechar",
                Font = new Font("Segoe UI", 8.0f),
                ForeColor = UiTheme.TextMuted,
                TextAlign = ContentAlignment.MiddleRight
            };
            _lblEscHint.SetBounds(374, 530, 300, 18);

            Button btnFechar = new Button
            {
                Text = "Fechar",
                BackColor = Color.White,
                ForeColor = UiTheme.TextPrimary,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.6f, FontStyle.Bold)
            };
            btnFechar.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnFechar.SetBounds(682, 524, 96, 30);
            btnFechar.Click += delegate(object s, EventArgs e) { Close(); };

            Controls.AddRange(new Control[] { btnAbrirPastaOs, _btnCopiarIa, _lblEscHint, btnFechar });
            AtualizarStatusModelo();
        }

        private void AtualizarStatusModelo()
        {
            if (VisitReportService.PossuiModeloCustom(_pastaRelatorios))
            {
                _lblStatusModelo.Text = "Modelo .docx personalizado ativo ({{ESCOLA}}, {{DATA}}, {{DESCRICAO}}...).";
                _lblStatusModelo.ForeColor = UiTheme.SuccessGreen;
                if (_ttOs != null)
                    _ttOs.SetToolTip(_lblStatusModelo, "Arquivo ativo: relatorios\\os\\modelo_os.docx. Tags suportadas: {{ESCOLA}}, {{DATA}}, {{DESCRICAO}}, {{TECNICO}}, {{EMPRESA}}, {{CNPJ_EMPRESA}}, {{CLIENTE}}, {{CNPJ_CLIENTE}}, {{OBJETIVO}}.");
            }
            else
            {
                _lblStatusModelo.Text = "Usando modelo Word padrão neutro (configure na aba Configurações).";
                _lblStatusModelo.ForeColor = UiTheme.TextMuted;
                if (_ttOs != null)
                    _ttOs.SetToolTip(_lblStatusModelo, "Clique em 'Modelo .docx...' para vincular seu próprio documento Word timbrado.");
            }
        }

        private void CarregarDatasSalvas()
        {
            bool ant = _carregando;
            _carregando = true;
            try
            {
                _cboDatasSalvas.Items.Clear();
                List<DateTime> datas = VisitReportService.ListarDatasRascunhos(_pastaRelatorios, _chaveEscola);
                for (int i = 0; i < datas.Count; i++)
                    _cboDatasSalvas.Items.Add(datas[i].ToString("dd/MM/yyyy", CultureInfo.InvariantCulture));
            }
            finally { _carregando = ant; }
        }

        private void CarregarDataSelecionada(DateTime data)
        {
            _carregando = true;
            try
            {
                _rascunho = VisitReportService.CarregarRascunho(_pastaRelatorios, _chaveEscola, data);
                List<CsvLinha> csvDia = VisitReportService.FiltrarCsvPorData(_todasLinhasCsv, data);
                _chkIncluirCsv.Text = string.Format("Incluir notebooks do CSV desta data ({0})", csvDia.Count);
                _chkIncluirCsv.Checked = _rascunho.IncluirNotebooksCsv;

                AtualizarListaAtividades();
                if (!string.IsNullOrWhiteSpace(_rascunho.TextoEditado))
                    _txtPreview.Text = _rascunho.TextoEditado;
                else
                    _txtPreview.Text = VisitReportService.GerarTextoVisita(_rascunho, csvDia, _radTopicos.Checked);
            }
            finally { _carregando = false; }
        }

        private void AtualizarListaAtividades()
        {
            _lstAtividades.Items.Clear();
            if (_rascunho == null || _rascunho.Atividades == null) return;
            for (int i = 0; i < _rascunho.Atividades.Count; i++)
                _lstAtividades.Items.Add(_rascunho.Atividades[i]);
        }

        private void SalvarERegerarTexto()
        {
            string caminhoCsv = Path.Combine(_pastaRelatorios, _chaveEscola + ".csv");
            if (File.Exists(caminhoCsv))
            {
                char delim;
                _todasLinhasCsv = CsvService.LerLinhas(caminhoCsv, out delim);
            }
            List<CsvLinha> csvDia = VisitReportService.FiltrarCsvPorData(_todasLinhasCsv, _dtpData.Value.Date);
            if (_chkIncluirCsv != null)
                _chkIncluirCsv.Text = string.Format("Incluir notebooks do CSV desta data ({0})", csvDia.Count);
            List<CsvLinha> fonteCsv = (_chkUsarSomenteSelecao != null && _chkUsarSomenteSelecao.Checked && _linhasSelecionadasGrade != null)
                ? _linhasSelecionadasGrade
                : csvDia;
            string novo = VisitReportService.GerarTextoVisita(_rascunho, fonteCsv, _radTopicos.Checked);
            _carregando = true;
            try { _txtPreview.Text = novo; }
            finally { _carregando = false; }
            _rascunho.TextoEditado = novo;
            VisitReportService.SalvarRascunho(_pastaRelatorios, _rascunho);
            CarregarDatasSalvas();
        }

        private void RegerarTexto()
        {
            if (_rascunho == null) return;
            SalvarERegerarTexto();
        }

        private void BtnAdicionar_Click(object sender, EventArgs e)
        {
            if (_rascunho == null) return;
            AtividadeExtraVisita a = new AtividadeExtraVisita
            {
                Tipo = Convert.ToString(_cboTipo.SelectedItem) ?? "Outro",
                Quantidade = (int)_numQtd.Value,
                Local = (_txtLocal.Text ?? "").Trim(),
                Serial = (_txtSerial.Text ?? "").Trim().ToUpperInvariant(),
                Detalhe = (_txtDetalhe.Text ?? "").Trim()
            };
            _rascunho.Atividades.Add(a);
            _txtLocal.Clear();
            _txtSerial.Clear();
            _txtDetalhe.Clear();
            _numQtd.Value = 1;
            AtualizarListaAtividades();
            SalvarERegerarTexto();
        }

        private void BtnRemover_Click(object sender, EventArgs e)
        {
            if (_rascunho == null || _lstAtividades.SelectedIndex < 0) return;
            int idx = _lstAtividades.SelectedIndex;
            _rascunho.Atividades.RemoveAt(idx);
            AtualizarListaAtividades();
            if (_lstAtividades.Items.Count > 0)
                _lstAtividades.SelectedIndex = (idx > 0) ? Math.Min(idx - 1, _lstAtividades.Items.Count - 1) : 0;
            SalvarERegerarTexto();
        }

        private void BtnColarRascunho_Click(object sender, EventArgs e)
        {
            if (_rascunho == null) return;
            using (Form dlg = new Form())
            {
                dlg.Text = "Kansai — Importar Rascunho Livre";
                dlg.ClientSize = new Size(520, 340);
                dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                dlg.MaximizeBox = false;
                dlg.MinimizeBox = false;
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.BackColor = UiTheme.BgCanvas;
                dlg.Font = new Font("Segoe UI", 8.8f);
                UiTheme.AplicarIcone(dlg);

                Label lbl = new Label
                {
                    UseMnemonic = false,
                    Text = "Cole suas anotações (uma atividade por linha — emojis e 'quantidade: X' são tratados automaticamente):",
                    Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                    ForeColor = UiTheme.NavyDeep
                };
                lbl.SetBounds(14, 12, 492, 34);

                TextBox txt = new TextBox
                {
                    Multiline = true,
                    ScrollBars = ScrollBars.Vertical,
                    AcceptsReturn = true,
                    Font = new Font("Segoe UI", 9f),
                    BackColor = Color.White,
                    ForeColor = UiTheme.TextPrimary
                };
                txt.SetBounds(14, 50, 492, 200);

                Label lblEx = new Label
                {
                    UseMnemonic = false,
                    Text = "Ex.: Formatar Notebook Positivo Alunos, quantidade: 3  |  Verificar DVR sem imagem  |  AP01 - Sala 06",
                    Font = new Font("Segoe UI", 7.8f, FontStyle.Italic),
                    ForeColor = UiTheme.TextMuted
                };
                lblEx.SetBounds(14, 254, 492, 18);

                CheckBox chkSub = new CheckBox
                {
                    Text = "Substituir atividades atuais da lista",
                    Font = new Font("Segoe UI", 8.4f),
                    ForeColor = UiTheme.TextPrimary
                };
                chkSub.SetBounds(14, 276, 260, 22);

                Button btnImp = new Button
                {
                    Text = "Importar e Gerar O.S.",
                    BackColor = UiTheme.SuccessGreen,
                    ForeColor = Color.White,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 8.6f, FontStyle.Bold),
                    Cursor = Cursors.Hand,
                    DialogResult = DialogResult.OK
                };
                btnImp.FlatAppearance.BorderSize = 0;
                btnImp.SetBounds(254, 294, 162, 34);

                Button btnCanc = new Button
                {
                    Text = "Cancelar",
                    BackColor = Color.White,
                    ForeColor = UiTheme.TextPrimary,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 8.5f),
                    DialogResult = DialogResult.Cancel
                };
                btnCanc.FlatAppearance.BorderColor = UiTheme.CardBorder;
                btnCanc.SetBounds(422, 294, 84, 34);

                dlg.Controls.AddRange(new Control[] { lbl, txt, lblEx, chkSub, btnImp, btnCanc });
                dlg.CancelButton = btnCanc;
                dlg.Shown += delegate { txt.Focus(); };

                if (dlg.ShowDialog(this) != DialogResult.OK) return;

                List<AtividadeExtraVisita> importadas = VisitReportService.ImportarTextoLivre(txt.Text);
                if (importadas.Count == 0)
                {
                    KansaiDialog.Aviso(this, "Kansai — Nenhuma linha válida", "Nenhuma atividade foi encontrada no texto colado.");
                    return;
                }

                if (chkSub.Checked) _rascunho.Atividades.Clear();
                _rascunho.Atividades.AddRange(importadas);
                AtualizarListaAtividades();
                if (_lstAtividades.Items.Count > 0)
                    _lstAtividades.SelectedIndex = _lstAtividades.Items.Count - 1;
                SalvarERegerarTexto();
            }
        }

        private void BtnCopiarParaIa_Click(object sender, EventArgs e)
        {
            List<CsvLinha> csvDia = VisitReportService.FiltrarCsvPorData(_todasLinhasCsv, _dtpData.Value.Date);
            string prompt = VisitReportService.MontarPromptParaIA(_nomeEscolaExibicao, _dtpData.Value.Date, _rascunho, csvDia, _txtPreview.Text);
            try
            {
                if (!FloatingBarForm.DefinirClipboardSeguro(prompt))
                    Clipboard.SetText(prompt);
                _btnCopiarIa.Text = "✓ Copiado p/ IA!";
                _btnCopiarIa.BackColor = Color.FromArgb(236, 253, 245);
                _btnCopiarIa.ForeColor = Color.FromArgb(6, 95, 70);
                _btnCopiarIa.FlatAppearance.BorderColor = Color.FromArgb(52, 211, 153);
                if (_timerResetIa == null)
                {
                    _timerResetIa = new System.Windows.Forms.Timer();
                    _timerResetIa.Interval = 2000;
                    _timerResetIa.Tick += delegate(object ts, EventArgs te)
                    {
                        _timerResetIa.Stop();
                        if (!_btnCopiarIa.IsDisposed)
                        {
                            _btnCopiarIa.Text = "Copiar p/ IA";
                            _btnCopiarIa.BackColor = UiTheme.SoftBlueBg;
                            _btnCopiarIa.ForeColor = UiTheme.NavyDeep;
                            _btnCopiarIa.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
                        }
                    };
                }
                _timerResetIa.Stop();
                _timerResetIa.Start();
            }
            catch (Exception ex)
            {
                KansaiDialog.Erro(this, "Kansai — Erro ao copiar", ex.Message);
            }
        }

        private void BtnCopiar_Click(object sender, EventArgs e)
        {
            string txt = (_txtPreview.Text ?? "").Trim();
            if (string.IsNullOrEmpty(txt)) return;
            try
            {
                if (!FloatingBarForm.DefinirClipboardSeguro(txt))
                    Clipboard.SetText(txt);
                _btnCopiar.Text = "✓ Copiado!";
                _btnCopiar.BackColor = UiTheme.SuccessGreen;
                if (_timerResetCopiar == null)
                {
                    _timerResetCopiar = new System.Windows.Forms.Timer();
                    _timerResetCopiar.Interval = 1800;
                    _timerResetCopiar.Tick += delegate(object ts, EventArgs te)
                    {
                        _timerResetCopiar.Stop();
                        if (!_btnCopiar.IsDisposed)
                        {
                            _btnCopiar.Text = "Copiar Texto";
                            _btnCopiar.BackColor = UiTheme.AccentBlue;
                        }
                    };
                }
                _timerResetCopiar.Stop();
                _timerResetCopiar.Start();
            }
            catch (Exception ex)
            {
                KansaiDialog.Erro(this, "Kansai — Erro ao copiar", ex.Message);
            }
        }

        private void BtnModeloDocx_Click(object sender, EventArgs e)
        {
            if (VisitReportService.PossuiModeloCustom(_pastaRelatorios))
            {
                bool trocar = KansaiDialog.Confirmar(this,
                    "Kansai — Modelo .docx Personalizado",
                    "Já existe um modelo personalizado em relatorios\\os\\modelo_os.docx.\r\n\r\nDeseja importar um novo arquivo .docx (ou clique em Cancelar/Remover abaixo)?",
                    "Trocar Modelo", "Remover Modelo", false);
                if (!trocar)
                {
                    VisitReportService.RemoverModeloCustom(_pastaRelatorios);
                    AtualizarStatusModelo();
                    return;
                }
            }

            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "Selecionar modelo .docx timbrado (tags: {{ESCOLA}}, {{DATA}}, {{DESCRICAO}}, {{TECNICO}})";
                ofd.Filter = "Documento Word (*.docx)|*.docx";
                if (ofd.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    VisitReportService.ImportarModeloCustom(_pastaRelatorios, ofd.FileName);
                    AtualizarStatusModelo();
                    KansaiDialog.Sucesso(this, "Kansai — Modelo Vinculado", "Modelo .docx importado com sucesso!\r\nAs próximas exportações usarão o seu layout e logo originais.");
                }
                catch (Exception ex)
                {
                    KansaiDialog.Erro(this, "Kansai — Erro ao Importar", ex.Message);
                }
            }
        }

        private void BtnExportarDocx_Click(object sender, EventArgs e)
        {
            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Exportar Relatório de Visita Técnica (.docx)";
                sfd.Filter = "Documento Word (*.docx)|*.docx";
                string nomeArqPadrao = string.Format("OS-{0:dd-MM-yyyy}.docx", _dtpData.Value.Date);
                sfd.FileName = nomeArqPadrao;
                if (sfd.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    DadosCabecalhoOs cab = DadosCabecalhoOs.DeConfig(_config);
                    VisitReportService.ExportarDocxVisita(
                        sfd.FileName,
                        _pastaRelatorios,
                        cab,
                        _nomeEscolaExibicao,
                        _dtpData.Value.Date,
                        _txtPreview.Text ?? "");

                    // Espelha automaticamente uma copia no pendrive em: <pastaBase>\O.S\<NomeCompletoDaEscola>\OS-dd-MM-yyyy.docx
                    string copiaInfo = "";
                    try
                    {
                        string pastaBase = Path.GetDirectoryName(_pastaRelatorios.TrimEnd('\\', '/'));
                        if (!string.IsNullOrWhiteSpace(pastaBase))
                        {
                            string nomePastaEsc = SanitizarNomePastaOs(_nomeEscolaExibicao);
                            string dirOsPendrive = Path.Combine(Path.Combine(pastaBase, "O.S"), nomePastaEsc);
                            if (!Directory.Exists(dirOsPendrive))
                                Directory.CreateDirectory(dirOsPendrive);
                            string destinoCopia = Path.Combine(dirOsPendrive, nomeArqPadrao);
                            if (!string.Equals(Path.GetFullPath(sfd.FileName), Path.GetFullPath(destinoCopia), StringComparison.OrdinalIgnoreCase))
                                File.Copy(sfd.FileName, destinoCopia, true);
                            copiaInfo = "\r\n\r\nCópia salva no pendrive:\r\n" + destinoCopia;
                        }
                    }
                    catch { }

                    bool abrir = KansaiDialog.Confirmar(this,
                        "Kansai — O.S. Exportada",
                        "Documento .docx gerado com sucesso!\r\n" + sfd.FileName + copiaInfo,
                        "Abrir no Word", "Fechar", false);
                    if (abrir)
                    {
                        try { Process.Start(new ProcessStartInfo(sfd.FileName) { UseShellExecute = true }); } catch { }
                    }
                }
                catch (Exception ex)
                {
                    KansaiDialog.Erro(this, "Kansai — Erro ao Exportar .docx", ex.Message);
                }
            }
        }

        private static string SanitizarNomePastaOs(string nome)
        {
            string s = (nome ?? "").Trim();
            if (string.IsNullOrEmpty(s)) return "Escola";
            char[] inv = Path.GetInvalidFileNameChars();
            for (int i = 0; i < inv.Length; i++)
                s = s.Replace(inv[i], '_');
            s = s.Trim().TrimEnd('.');
            return string.IsNullOrEmpty(s) ? "Escola" : s;
        }
    }
}
