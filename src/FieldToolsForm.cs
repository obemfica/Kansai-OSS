using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace Kansai
{
    public class FieldToolsForm : Form
    {
        private readonly string _pastaRelatorios;
        private readonly string _chaveEscolaAtiva;

        // Aba Backup
        private CheckBox _chkDesktop;
        private CheckBox _chkDocs;
        private CheckBox _chkDownloads;
        private CheckBox _chkImagens;
        private CheckBox _chkFavoritos;
        private CheckBox _chkVideos;
        private CheckBox _chkMusicas;
        private CheckBox _chkIncremental;
        private TextBox _txtPastaExtra;
        private TextBox _txtDestinoBackup;
        private Label _lblResumoTamanho;
        private ProgressBar _progBackup;
        private Label _lblStatusBackup;
        private Button _btnIniciarBackup;
        private Button _btnCancelarBackup;
        private volatile bool _cancelarBackup;

        // Aba Impressoras
        private ListBox _lstImpressoras;
        private TextBox _txtIpImpressora;
        private Label _lblStatusImp;

        // Aba Rede & Sistema
        private Label _lblInfoWin;
        private Label _lblStatusRede;
        private TextBox _txtDetRede;
        private Button _btnAddOsRede;
        private ResultadoDiagnosticoRede _ultimoDiagRede;
        private Label _lblEscHint;
        private bool _aguardandoSegundoEsc;
        private System.Windows.Forms.Timer _timerEsc;
        private ToolTip _ttTools;

        public FieldToolsForm(string pastaRelatorios, string chaveEscolaAtiva)
        {
            _pastaRelatorios = pastaRelatorios ?? "";
            _chaveEscolaAtiva = chaveEscolaAtiva ?? "";
            InicializarLayout();
            Shown += delegate(object s, EventArgs e)
            {
                AtualizarListaImpressoras();
                CarregarInfoWindowsAsync();
            };
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_timerEsc != null) { try { _timerEsc.Stop(); _timerEsc.Dispose(); } catch { } _timerEsc = null; }
                if (_ttTools != null) { try { _ttTools.Dispose(); } catch { } _ttTools = null; }
            }
            base.Dispose(disposing);
        }

        private void FieldToolsForm_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
                using (HelpGuideForm h = new HelpGuideForm(TopicoAjudaKansai.FerramentasCampo))
                    h.ShowDialog(this);
                return;
            }
            if (e.KeyCode != Keys.Escape) return;
            e.Handled = true;
            e.SuppressKeyPress = true;

            if (_btnCancelarBackup != null && _btnCancelarBackup.Enabled)
            {
                _aguardandoSegundoEsc = false;
                if (_timerEsc != null) _timerEsc.Stop();
                if (_lblEscHint != null)
                {
                    _lblEscHint.Text = "Backup/restauração em andamento — aguarde concluir ou clique em Cancelar.";
                    _lblEscHint.ForeColor = UiTheme.DangerRed;
                    _lblEscHint.Font = new Font("Segoe UI", 8.2f, FontStyle.Bold);
                }
                return;
            }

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
                _lblEscHint.Font = new Font("Segoe UI", 8.3f, FontStyle.Bold);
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
                        _lblEscHint.Text = "Dica: pressione Esc 2x para fechar esta janela.";
                        _lblEscHint.ForeColor = UiTheme.TextMuted;
                        _lblEscHint.Font = new Font("Segoe UI", 8.2f);
                    }
                };
            }
            _timerEsc.Stop();
            _timerEsc.Start();
        }

        private void InicializarLayout()
        {
            Text = "Kansai — Ferramentas de Campo (Backup / Impressoras / Rede)";
            ClientSize = new Size(716, 514);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = UiTheme.BgCanvas;
            Font = new Font("Segoe UI", 8.8f);
            KeyPreview = true;
            KeyDown += FieldToolsForm_KeyDown;
            UiTheme.AplicarIcone(this);
            _ttTools = new ToolTip { AutoPopDelay = 12000, InitialDelay = 450, ReshowDelay = 150, ShowAlways = true };

            Panel header = new Panel { Dock = DockStyle.Top, Height = 58, BackColor = UiTheme.NavyDeep };
            header.Paint += delegate(object s, PaintEventArgs pe)
            {
                UiTheme.DesenharEmblemaK(pe.Graphics, new Rectangle(14, 10, 38, 38));
            };
            Label lTit = new Label
            {
                UseMnemonic = false,
                Text = "Ferramentas de Campo",
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 12.5f, FontStyle.Bold)
            };
            lTit.SetBounds(62, 8, 380, 22);
            Label lSub = new Label
            {
                UseMnemonic = false,
                Text = "Backup da secretaria (somente leitura na origem), impressoras/spooler e diagnóstico simples de rede",
                ForeColor = UiTheme.AccentCyan,
                Font = new Font("Segoe UI", 8.2f)
            };
            lSub.SetBounds(64, 32, 548, 18);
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
            btnAjuda.SetBounds(622, 15, 80, 28);
            btnAjuda.Click += delegate
            {
                using (HelpGuideForm h = new HelpGuideForm(TopicoAjudaKansai.FerramentasCampo))
                    h.ShowDialog(this);
            };
            _ttTools.SetToolTip(btnAjuda, "Abrir guia animado de Ferramentas de Campo (F1).");
            header.Controls.AddRange(new Control[] { lTit, lSub, btnAjuda });
            Controls.Add(header);

            TabControl tabs = new TabControl();
            tabs.SetBounds(12, 66, 692, 398);
            tabs.Font = new Font("Segoe UI", 9f, FontStyle.Bold);

            TabPage tabBackup = new TabPage("Backup & Restauração") { BackColor = UiTheme.BgCanvas };
            TabPage tabImp = new TabPage("Impressoras & Spooler") { BackColor = UiTheme.BgCanvas };
            TabPage tabRede = new TabPage("Rede & Sistema") { BackColor = UiTheme.BgCanvas };

            ConstruirAbaBackup(tabBackup);
            ConstruirAbaImpressoras(tabImp);
            ConstruirAbaRede(tabRede);

            tabs.TabPages.AddRange(new TabPage[] { tabBackup, tabImp, tabRede });
            Controls.Add(tabs);

            _lblEscHint = new Label
            {
                UseMnemonic = false,
                Text = "Dica: pressione Esc 2x para fechar esta janela.",
                Font = new Font("Segoe UI", 8.2f),
                ForeColor = UiTheme.TextMuted
            };
            _lblEscHint.SetBounds(14, 479, 580, 18);
            Controls.Add(_lblEscHint);

            Button btnFechar = new Button
            {
                Text = "Fechar",
                BackColor = Color.White,
                ForeColor = UiTheme.TextPrimary,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold)
            };
            btnFechar.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnFechar.SetBounds(604, 472, 100, 32);
            btnFechar.Click += delegate(object s, EventArgs e) { Close(); };
            _ttTools.SetToolTip(btnFechar, "Fechar Ferramentas de Campo (ou pressione Esc 2x).");
            Controls.Add(btnFechar);
        }

        private void ConstruirAbaBackup(TabPage page)
        {
            Panel cardOrig = UiTheme.CriarCard(10, 10, 664, 148, "1. O que copiar (nunca apaga nada da origem — zero senhas/cookies)");

            _chkDesktop = new CheckBox { Text = "Área de Trabalho (Desktop)", Checked = true, Font = new Font("Segoe UI", 8.6f) };
            _chkDesktop.SetBounds(14, 40, 210, 20);
            _chkDocs = new CheckBox { Text = "Documentos", Checked = true, Font = new Font("Segoe UI", 8.6f) };
            _chkDocs.SetBounds(230, 40, 140, 20);
            _chkDownloads = new CheckBox { Text = "Downloads", Checked = true, Font = new Font("Segoe UI", 8.6f) };
            _chkDownloads.SetBounds(376, 40, 130, 20);
            _chkImagens = new CheckBox { Text = "Imagens", Checked = true, Font = new Font("Segoe UI", 8.6f) };
            _chkImagens.SetBounds(512, 40, 120, 20);

            _chkFavoritos = new CheckBox { Text = "Favoritos Chrome e Edge (somente Bookmarks)", Checked = true, Font = new Font("Segoe UI", 8.6f, FontStyle.Bold), ForeColor = UiTheme.NavyDeep };
            _chkFavoritos.SetBounds(14, 65, 340, 20);
            _ttTools.SetToolTip(_chkFavoritos, "Copia apenas o arquivo Bookmarks (favoritos). Nunca lê senhas, cookies ou histórico.");
            _chkVideos = new CheckBox { Text = "Vídeos", Checked = false, Font = new Font("Segoe UI", 8.6f) };
            _chkVideos.SetBounds(376, 65, 110, 20);
            _chkMusicas = new CheckBox { Text = "Músicas", Checked = false, Font = new Font("Segoe UI", 8.6f) };
            _chkMusicas.SetBounds(512, 65, 110, 20);

            Label lExtra = new Label { Text = "Pasta extra (opcional):", Font = new Font("Segoe UI", 8.4f) };
            lExtra.SetBounds(14, 96, 138, 18);
            _txtPastaExtra = new TextBox { Font = new Font("Segoe UI", 8.5f) };
            _txtPastaExtra.SetBounds(154, 93, 398, 23);
            Button btnProcExtra = new Button { Text = "Procurar...", Font = new Font("Segoe UI", 8.2f), BackColor = Color.White, FlatStyle = FlatStyle.Flat };
            btnProcExtra.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnProcExtra.SetBounds(558, 92, 92, 25);
            btnProcExtra.Click += delegate(object s, EventArgs e)
            {
                using (FolderBrowserDialog fbd = new FolderBrowserDialog())
                {
                    if (fbd.ShowDialog(this) == DialogResult.OK) _txtPastaExtra.Text = fbd.SelectedPath;
                }
            };

            _chkIncremental = new CheckBox { Text = "Modo Incremental (pula arquivos idênticos já copiados — muito mais rápido!)", Checked = true, Font = new Font("Segoe UI", 8.3f, FontStyle.Bold), ForeColor = UiTheme.SuccessGreen };
            _chkIncremental.SetBounds(14, 122, 620, 20);
            _ttTools.SetToolTip(_chkIncremental, "Se o arquivo já existir no destino com o mesmo tamanho e data, pula automaticamente.");

            cardOrig.Controls.AddRange(new Control[] { _chkDesktop, _chkDocs, _chkDownloads, _chkImagens, _chkFavoritos, _chkVideos, _chkMusicas, lExtra, _txtPastaExtra, btnProcExtra, _chkIncremental });
            page.Controls.Add(cardOrig);

            Panel cardDest = UiTheme.CriarCard(10, 166, 664, 192, "2. Destino e Execução");

            Label lDst = new Label { Text = "Pasta de destino (HD externo / pendrive):", Font = new Font("Segoe UI", 8.4f, FontStyle.Bold) };
            lDst.SetBounds(14, 40, 280, 18);
            _txtDestinoBackup = new TextBox { Font = new Font("Segoe UI", 8.6f) };
            _txtDestinoBackup.SetBounds(14, 59, 538, 24);
            Button btnProcDest = new Button { Text = "Escolher...", Font = new Font("Segoe UI", 8.2f, FontStyle.Bold), BackColor = UiTheme.SoftBlueBg, ForeColor = UiTheme.NavyDeep, FlatStyle = FlatStyle.Flat };
            btnProcDest.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
            btnProcDest.SetBounds(558, 58, 92, 26);
            btnProcDest.Click += delegate(object s, EventArgs e)
            {
                using (FolderBrowserDialog fbd = new FolderBrowserDialog())
                {
                    if (fbd.ShowDialog(this) == DialogResult.OK) _txtDestinoBackup.Text = fbd.SelectedPath;
                }
            };

            Button btnCalcular = new Button { Text = "Calcular Tamanho", BackColor = Color.White, ForeColor = UiTheme.NavyMid, FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 8.3f, FontStyle.Bold), Cursor = Cursors.Hand };
            btnCalcular.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnCalcular.SetBounds(14, 92, 138, 28);
            btnCalcular.Click += BtnCalcularBackup_Click;

            _lblResumoTamanho = new Label { UseMnemonic = false, Text = "Clique em 'Calcular Tamanho' para conferir o espaço livre antes de iniciar.", Font = new Font("Segoe UI", 8.3f, FontStyle.Bold), ForeColor = UiTheme.TextMuted };
            _lblResumoTamanho.SetBounds(160, 97, 490, 20);

            _progBackup = new ProgressBar { Minimum = 0, Maximum = 100, Value = 0 };
            _progBackup.SetBounds(14, 127, 636, 16);

            _lblStatusBackup = new Label { UseMnemonic = false, Text = "", Font = new Font("Segoe UI", 8f), ForeColor = UiTheme.TextMuted };
            _lblStatusBackup.SetBounds(14, 146, 330, 18);

            _btnIniciarBackup = new Button { Text = "Iniciar Backup", BackColor = UiTheme.SuccessGreen, ForeColor = Color.White, FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 8.6f, FontStyle.Bold), Cursor = Cursors.Hand };
            _btnIniciarBackup.FlatAppearance.BorderSize = 0;
            _btnIniciarBackup.SetBounds(354, 152, 118, 30);
            _btnIniciarBackup.Click += BtnIniciarBackup_Click;
            _ttTools.SetToolTip(_btnIniciarBackup, "Copia as pastas selecionadas para o destino sem apagar nada na origem e gera resumo_backup.txt.");

            _btnCancelarBackup = new Button { Text = "Cancelar", BackColor = Color.White, ForeColor = UiTheme.DangerRed, FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 8.3f), Enabled = false };
            _btnCancelarBackup.FlatAppearance.BorderColor = Color.FromArgb(235, 190, 190);
            _btnCancelarBackup.SetBounds(478, 152, 76, 30);
            _btnCancelarBackup.Click += delegate(object s, EventArgs e) { _cancelarBackup = true; };

            Button btnRestaurar = new Button { Text = "Restaurar...", BackColor = UiTheme.AccentBlue, ForeColor = Color.White, FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 8.3f, FontStyle.Bold), Cursor = Cursors.Hand };
            btnRestaurar.FlatAppearance.BorderSize = 0;
            btnRestaurar.SetBounds(560, 152, 90, 30);
            btnRestaurar.Click += BtnRestaurarBackup_Click;
            _ttTools.SetToolTip(btnRestaurar, "Restaura uma pasta Backup_<PC>_<Usuario> para este computador (com backup .bak dos favoritos atuais).");

            cardDest.Controls.AddRange(new Control[] { lDst, _txtDestinoBackup, btnProcDest, btnCalcular, _lblResumoTamanho, _progBackup, _lblStatusBackup, _btnIniciarBackup, _btnCancelarBackup, btnRestaurar });
            page.Controls.Add(cardDest);
        }

        private OpcoesBackupSecretaria LerOpcoesBackup()
        {
            return new OpcoesBackupSecretaria
            {
                Desktop = _chkDesktop.Checked,
                Documentos = _chkDocs.Checked,
                Downloads = _chkDownloads.Checked,
                Imagens = _chkImagens.Checked,
                FavoritosNavegadores = _chkFavoritos.Checked,
                Videos = _chkVideos.Checked,
                Musicas = _chkMusicas.Checked,
                PastaExtra = (_txtPastaExtra.Text ?? "").Trim(),
                ModoIncremental = _chkIncremental.Checked,
                PastaDestino = (_txtDestinoBackup.Text ?? "").Trim()
            };
        }

        private void BtnCalcularBackup_Click(object sender, EventArgs e)
        {
            OpcoesBackupSecretaria op = LerOpcoesBackup();
            _lblResumoTamanho.Text = "Calculando arquivos...";
            _lblResumoTamanho.ForeColor = UiTheme.AccentBlue;
            Thread t = new Thread(delegate()
            {
                int arqs; long bytes; long livre;
                FieldToolsService.CalcularTamanhoBackup(op, out arqs, out bytes, out livre);
                try
                {
                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke((MethodInvoker)delegate()
                        {
                            string lTxt = livre >= 0 ? FieldToolsService.FormatarTamanho(livre) : "não informado";
                            bool cabe = (livre < 0 || livre > bytes + (50L * 1024L * 1024L));
                            _lblResumoTamanho.Text = string.Format("{0} arquivo(s) • Total: {1}  |  Livre no destino: {2}",
                                arqs, FieldToolsService.FormatarTamanho(bytes), lTxt);
                            _lblResumoTamanho.ForeColor = cabe ? UiTheme.SuccessGreen : UiTheme.DangerRed;
                        });
                    }
                }
                catch { }
            });
            t.IsBackground = true;
            t.Start();
        }

        private void BtnIniciarBackup_Click(object sender, EventArgs e)
        {
            OpcoesBackupSecretaria op = LerOpcoesBackup();
            if (string.IsNullOrWhiteSpace(op.PastaDestino) || !Directory.Exists(op.PastaDestino))
            {
                KansaiDialog.Aviso(this, "Kansai — Backup", "Escolha uma pasta de destino válida antes de iniciar.");
                return;
            }
            _cancelarBackup = false;
            _btnIniciarBackup.Enabled = false;
            _btnCancelarBackup.Enabled = true;
            _progBackup.Value = 0;
            _lblStatusBackup.Text = "Iniciando cópia segura...";

            Thread t = new Thread(delegate()
            {
                ResultadoBackupSecretaria res = null;
                string err = "";
                try
                {
                    res = FieldToolsService.ExecutarBackup(op,
                        delegate() { return _cancelarBackup; },
                        delegate(int atual, int tot, string arq)
                        {
                            try
                            {
                                if (!IsDisposed && IsHandleCreated)
                                {
                                    BeginInvoke((MethodInvoker)delegate()
                                    {
                                        int pct = tot > 0 ? Math.Min(100, (atual * 100) / tot) : 100;
                                        _progBackup.Value = pct;
                                        _lblStatusBackup.Text = string.Format("{0}/{1}: {2}", atual, tot, arq);
                                    });
                                }
                            }
                            catch { }
                        });
                }
                catch (Exception ex) { err = ex.Message; }

                try
                {
                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke((MethodInvoker)delegate()
                        {
                            _btnIniciarBackup.Enabled = true;
                            _btnCancelarBackup.Enabled = false;
                            if (!string.IsNullOrEmpty(err))
                            {
                                KansaiDialog.Erro(this, "Kansai — Erro no Backup", err);
                                return;
                            }
                            _progBackup.Value = res.Cancelado ? _progBackup.Value : 100;
                            string msg = string.Format("{0}\r\n\r\nCopiados: {1} ({2})\r\nIncremental (iguais): {3}\r\nPulados (em uso/bloqueados): {4}\r\n\r\nPasta: {5}\r\nComprovante: resumo_backup.txt",
                                res.Cancelado ? "Backup cancelado pelo usuário." : "Backup concluído com sucesso!",
                                res.Copiados, FieldToolsService.FormatarTamanho(res.BytesCopiados),
                                res.PuladosSemAlteracao, res.FalhasEmUso, res.PastaCriada);
                            _lblStatusBackup.Text = res.Cancelado ? "Cancelado." : "Concluído!";
                            KansaiDialog.Sucesso(this, "Kansai — Backup da Secretaria", msg);
                        });
                    }
                }
                catch { }
            });
            t.IsBackground = true;
            t.Start();
        }

        private void BtnRestaurarBackup_Click(object sender, EventArgs e)
        {
            using (FolderBrowserDialog fbd = new FolderBrowserDialog())
            {
                fbd.Description = "Selecione a pasta Backup_<PC>_<Usuario> que deseja restaurar para este perfil:";
                if (fbd.ShowDialog(this) != DialogResult.OK) return;
                if (!KansaiDialog.Confirmar(this,
                    "Kansai — Restaurar Backup",
                    "Os arquivos da pasta selecionada serão copiados para as pastas deste usuário (incluindo Favoritos do Chrome/Edge com backup .bak).\r\n\r\nDeseja continuar?",
                    "Restaurar Agora", "Cancelar", false))
                    return;

                _cancelarBackup = false;
                _btnIniciarBackup.Enabled = false;
                _btnCancelarBackup.Enabled = true;
                _lblStatusBackup.Text = "Restaurando arquivos...";
                string origem = fbd.SelectedPath;

                Thread t = new Thread(delegate()
                {
                    ResultadoBackupSecretaria res = null;
                    string err = "";
                    try
                    {
                        res = FieldToolsService.ExecutarRestauracaoBackup(origem,
                            delegate() { return _cancelarBackup; },
                            delegate(int atual, int tot, string arq)
                            {
                                try
                                {
                                    if (!IsDisposed && IsHandleCreated)
                                    {
                                        BeginInvoke((MethodInvoker)delegate()
                                        {
                                            _progBackup.Value = tot > 0 ? Math.Min(100, (atual * 100) / tot) : 100;
                                            _lblStatusBackup.Text = string.Format("Restaurando {0}/{1}: {2}", atual, tot, arq);
                                        });
                                    }
                                }
                                catch { }
                            });
                    }
                    catch (Exception ex) { err = ex.Message; }

                    try
                    {
                        if (!IsDisposed && IsHandleCreated)
                        {
                            BeginInvoke((MethodInvoker)delegate()
                            {
                                _btnIniciarBackup.Enabled = true;
                                _btnCancelarBackup.Enabled = false;
                                if (!string.IsNullOrEmpty(err))
                                {
                                    KansaiDialog.Erro(this, "Kansai — Erro na Restauração", err);
                                    return;
                                }
                                _progBackup.Value = res.Cancelado ? _progBackup.Value : 100;
                                _lblStatusBackup.Text = "Restauração concluída!";
                                KansaiDialog.Sucesso(this, "Kansai — Restauração Concluída",
                                    string.Format("Arquivos restaurados: {0} ({1})\r\nPulados: {2}",
                                        res.Copiados, FieldToolsService.FormatarTamanho(res.BytesCopiados), res.FalhasEmUso));
                            });
                        }
                    }
                    catch { }
                });
                t.IsBackground = true;
                t.Start();
            }
        }

        private void ConstruirAbaImpressoras(TabPage page)
        {
            Panel cardList = UiTheme.CriarCard(10, 10, 664, 210, "Impressoras instaladas / mapeadas neste computador");
            _lstImpressoras = new ListBox { Font = new Font("Segoe UI", 9f) };
            _lstImpressoras.SetBounds(14, 42, 636, 122);
            Button btnAtImp = new Button { Text = "Atualizar Lista", BackColor = Color.White, FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 8.3f, FontStyle.Bold) };
            btnAtImp.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnAtImp.SetBounds(14, 170, 128, 28);
            btnAtImp.Click += delegate(object s, EventArgs e) { AtualizarListaImpressoras(); };

            Button btnSpooler = new Button { Text = "Limpar Fila e Reiniciar Spooler (Admin)", BackColor = UiTheme.AccentBlue, ForeColor = Color.White, FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), Cursor = Cursors.Hand };
            btnSpooler.FlatAppearance.BorderSize = 0;
            btnSpooler.SetBounds(368, 170, 282, 28);
            btnSpooler.Click += BtnLimparSpooler_Click;
            _ttTools.SetToolTip(btnSpooler, "Para o serviço Spooler, apaga documentos travados na fila de impressão e reinicia o serviço.");

            cardList.Controls.AddRange(new Control[] { _lstImpressoras, btnAtImp, btnSpooler });
            page.Controls.Add(cardList);

            Panel cardTcp = UiTheme.CriarCard(10, 228, 664, 128, "Testar Impressora de Rede (Porta TCP 9100)");
            Label lIp = new Label { Text = "IP da impressora (ex.: 192.168.1.50):", Font = new Font("Segoe UI", 8.6f) };
            lIp.SetBounds(14, 44, 250, 18);
            _txtIpImpressora = new TextBox { Font = new Font("Consolas", 10f, FontStyle.Bold) };
            _txtIpImpressora.SetBounds(14, 66, 260, 26);

            Button btnTestarIp = new Button { Text = "Testar Porta 9100", BackColor = UiTheme.SuccessGreen, ForeColor = Color.White, FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 8.8f, FontStyle.Bold), Cursor = Cursors.Hand };
            btnTestarIp.FlatAppearance.BorderSize = 0;
            btnTestarIp.SetBounds(286, 65, 160, 28);
            btnTestarIp.Click += BtnTestarIpImpressora_Click;
            _ttTools.SetToolTip(btnTestarIp, "Testa se a impressora está acessível na rede pela porta padrão TCP 9100.");

            _lblStatusImp = new Label { UseMnemonic = false, Text = "Pronto para testar.", Font = new Font("Segoe UI", 8.6f, FontStyle.Bold), ForeColor = UiTheme.TextMuted };
            _lblStatusImp.SetBounds(14, 98, 636, 22);

            cardTcp.Controls.AddRange(new Control[] { lIp, _txtIpImpressora, btnTestarIp, _lblStatusImp });
            page.Controls.Add(cardTcp);
        }

        private void AtualizarListaImpressoras()
        {
            _lstImpressoras.Items.Clear();
            List<ImpressoraInfo> lista = FieldToolsService.ListarImpressoras();
            if (lista.Count == 0)
                _lstImpressoras.Items.Add("Nenhuma impressora instalada ou serviço Spooler parado.");
            else
                for (int i = 0; i < lista.Count; i++) _lstImpressoras.Items.Add(lista[i]);
        }

        private void BtnLimparSpooler_Click(object sender, EventArgs e)
        {
            _lblStatusImp.Text = "Limpando fila e reiniciando serviço Spooler...";
            _lblStatusImp.ForeColor = UiTheme.AccentBlue;
            string erro;
            if (FieldToolsService.SolicitarLimpezaSpooler(out erro))
            {
                _lblStatusImp.Text = "Fila de impressão limpa e Spooler reiniciado com sucesso!";
                _lblStatusImp.ForeColor = UiTheme.SuccessGreen;
                AtualizarListaImpressoras();
            }
            else
            {
                _lblStatusImp.Text = erro;
                _lblStatusImp.ForeColor = UiTheme.DangerRed;
            }
        }

        private void BtnTestarIpImpressora_Click(object sender, EventArgs e)
        {
            string ip = (_txtIpImpressora.Text ?? "").Trim();
            _lblStatusImp.Text = "Testando conexão na porta 9100...";
            _lblStatusImp.ForeColor = UiTheme.AccentBlue;
            Thread t = new Thread(delegate()
            {
                int ms; string msg;
                bool ok = FieldToolsService.TestarPortaImpressora9100(ip, 2200, out ms, out msg);
                try
                {
                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke((MethodInvoker)delegate()
                        {
                            _lblStatusImp.Text = msg;
                            _lblStatusImp.ForeColor = ok ? UiTheme.SuccessGreen : UiTheme.DangerRed;
                        });
                    }
                }
                catch { }
            });
            t.IsBackground = true;
            t.Start();
        }

        private void ConstruirAbaRede(TabPage page)
        {
            Panel cardWin = UiTheme.CriarCard(10, 10, 664, 92, "Informações do Sistema (Windows)");
            _lblInfoWin = new Label { UseMnemonic = false, Text = "Carregando informações do Windows...", Font = new Font("Segoe UI", 8.8f), ForeColor = UiTheme.TextPrimary };
            _lblInfoWin.SetBounds(14, 42, 420, 40);
            Button btnDiskMgmt = new Button
            {
                Text = "Gerenciamento de Disco (eMMC)",
                BackColor = Color.FromArgb(254, 243, 199),
                ForeColor = Color.FromArgb(146, 64, 14),
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.2f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnDiskMgmt.FlatAppearance.BorderColor = Color.FromArgb(245, 158, 11);
            btnDiskMgmt.SetBounds(442, 44, 208, 32);
            btnDiskMgmt.Click += delegate(object s, EventArgs e)
            {
                try
                {
                    ProcessStartInfo psi = new ProcessStartInfo("diskmgmt.msc");
                    psi.UseShellExecute = true;
                    Process.Start(psi);
                }
                catch (Exception ex)
                {
                    KansaiDialog.Erro(this, "Kansai — Gerenciamento de Disco", "Não foi possível abrir o Gerenciamento de Disco (diskmgmt.msc):\r\n\r\n" + ex.Message);
                }
            };
            _ttTools.SetToolTip(btnDiskMgmt, "Abre o Gerenciamento de Disco nativo do Windows para inspecionar ou formatar manualmente um eMMC secundário.");
            cardWin.Controls.Add(_lblInfoWin);
            cardWin.Controls.Add(btnDiskMgmt);
            page.Controls.Add(cardWin);

            Panel cardRede = UiTheme.CriarCard(10, 110, 664, 248, "Diagnóstico Rápido de Rede & Internet (linguagem simples para a escola)");

            Button btnTestar = new Button { Text = "Testar Rede", BackColor = UiTheme.SuccessGreen, ForeColor = Color.White, FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 8.8f, FontStyle.Bold), Cursor = Cursors.Hand };
            btnTestar.FlatAppearance.BorderSize = 0;
            btnTestar.SetBounds(14, 42, 128, 30);
            btnTestar.Click += BtnTestarRede_Click;
            _ttTools.SetToolTip(btnTestar, "Verifica Gateway, Internet (8.8.8.8), DNS e HTTPS 443 da SED em linguagem simples.");

            Button btnFlush = new Button { Text = "Limpar DNS / Renovar IP", BackColor = UiTheme.SoftBlueBg, ForeColor = UiTheme.NavyDeep, FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 8.5f, FontStyle.Bold), Cursor = Cursors.Hand };
            btnFlush.FlatAppearance.BorderColor = Color.FromArgb(170, 194, 232);
            btnFlush.SetBounds(148, 42, 178, 30);
            btnFlush.Click += delegate(object s, EventArgs e)
            {
                string r = FieldToolsService.LimparDnsERenovarIp();
                _txtDetRede.Text = r;
            };
            _ttTools.SetToolTip(btnFlush, "Limpa o cache DNS do Windows e renova o endereço IP (DHCP) sem precisar abrir o terminal.");

            _btnAddOsRede = new Button { Text = "Adicionar problema à O.S. de hoje", BackColor = UiTheme.WarningAmber, ForeColor = Color.White, FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 8.2f, FontStyle.Bold), Visible = false, Cursor = Cursors.Hand };
            _btnAddOsRede.FlatAppearance.BorderSize = 0;
            _btnAddOsRede.SetBounds(336, 42, 224, 30);
            _btnAddOsRede.Click += delegate(object s, EventArgs e)
            {
                if (_ultimoDiagRede == null || _ultimoDiagRede.TudoOk) return;
                if (string.IsNullOrWhiteSpace(_chaveEscolaAtiva))
                {
                    KansaiDialog.Aviso(this, "Kansai — O.S.", "Nenhuma escola ativa selecionada para salvar na O.S.");
                    return;
                }
                VisitReportService.AdicionarAtividadeRapida(_pastaRelatorios, _chaveEscolaAtiva, DateTime.Today,
                    new AtividadeExtraVisita { Tipo = "Rede", Local = "unidade escolar", Detalhe = _ultimoDiagRede.ResumoLeigo });
                KansaiDialog.Sucesso(this, "Kansai — Adicionado à O.S.", "Resumo em linguagem simples adicionado ao rascunho da O.S. de hoje!");
            };

            _lblStatusRede = new Label
            {
                UseMnemonic = false,
                Text = "Se a rede estiver 100%, nada é copiado. Havendo problema, o resumo simples é copiado automaticamente.",
                Font = new Font("Segoe UI", 8.6f, FontStyle.Bold),
                ForeColor = UiTheme.TextMuted
            };
            _lblStatusRede.SetBounds(14, 80, 636, 36);

            _txtDetRede = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Font = new Font("Consolas", 8.6f), BackColor = Color.White };
            _txtDetRede.SetBounds(14, 122, 636, 112);

            cardRede.Controls.AddRange(new Control[] { btnTestar, btnFlush, _btnAddOsRede, _lblStatusRede, _txtDetRede });
            page.Controls.Add(cardRede);
        }

        private void CarregarInfoWindowsAsync()
        {
            Thread t = new Thread(delegate()
            {
                InfoSistemaWindows info = FieldToolsService.ObterInfoSistemaWindows();
                try
                {
                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke((MethodInvoker)delegate()
                        {
                            _lblInfoWin.Text = string.Format("Sistema: {0}  {1}   •   Ativação: {2}\r\nLigado há (Uptime): {3}   •   PC: {4}   •   Usuário: {5}",
                                info.Edicao, info.VersaoBuild, info.StatusAtivacao, info.Uptime, info.Hostname, info.Usuario);
                        });
                    }
                }
                catch { }
            });
            t.IsBackground = true;
            t.Start();
        }

        private void BtnTestarRede_Click(object sender, EventArgs e)
        {
            _lblStatusRede.Text = "Testando conexão com o roteador, internet e portal SED...";
            _lblStatusRede.ForeColor = UiTheme.AccentBlue;
            _btnAddOsRede.Visible = false;

            Thread t = new Thread(delegate()
            {
                ResultadoDiagnosticoRede res = FieldToolsService.ExecutarDiagnosticoRede();
                try
                {
                    if (!IsDisposed && IsHandleCreated)
                    {
                        BeginInvoke((MethodInvoker)delegate()
                        {
                            _ultimoDiagRede = res;
                            _txtDetRede.Text = res.DetalhesTecnicos;
                            if (res.TudoOk)
                            {
                                _lblStatusRede.Text = "✓ Tudo certo! A rede e o acesso à internet estão funcionando normalmente.";
                                _lblStatusRede.ForeColor = UiTheme.SuccessGreen;
                                _btnAddOsRede.Visible = false;
                            }
                            else
                            {
                                _lblStatusRede.Text = "⚠ " + res.ResumoLeigo + " (Resumo simples copiado automaticamente!)";
                                _lblStatusRede.ForeColor = UiTheme.DangerRed;
                                _btnAddOsRede.Visible = !string.IsNullOrWhiteSpace(_chaveEscolaAtiva);
                                try { FloatingBarForm.DefinirClipboardSeguro(res.ResumoLeigo); } catch { }
                            }
                        });
                    }
                }
                catch { }
            });
            t.IsBackground = true;
            t.Start();
        }
    }
}
