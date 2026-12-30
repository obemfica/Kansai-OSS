using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace Kansai
{
    public enum TopicoAjudaKansai
    {
        Atendimento = 0,
        EscolasEConfig = 1,
        RelatoriosXlsx = 2,
        GeradorOs = 3,
        FerramentasCampo = 4,
        Atalhos = 5
    }

    public class HelpGuideForm : Form
    {
        private class PanelAnimado : Panel
        {
            public PanelAnimado()
            {
                DoubleBuffered = true;
                ResizeRedraw = true;
                SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer, true);
            }
        }

        private readonly Button[] _btnsTopico = new Button[6];
        private readonly Button[] _btnsPasso = new Button[4];
        private Panel _cardAnim;
        private Label _lblTituloCardAnim;
        private PanelAnimado _canvas;
        private Button _btnPausa;
        private TextBox _txtGuia;
        private ToolTip _ttHelp;
        private System.Windows.Forms.Timer _timerAnim;

        private TopicoAjudaKansai _topicoAtual = TopicoAjudaKansai.Atendimento;
        private int _passoAtual;
        private int _tickPasso;
        private float _fase;
        private bool _pausado;

        private const int TicksPorPasso = 62; // ~3,7s por passo (60ms)

        private static readonly string[] NomesTopicos = new string[]
        {
            "Atendimento & Modos",
            "Escolas & Instalador",
            "Relatórios & .xlsx",
            "Gerador de O.S.",
            "Ferramentas de Campo",
            "Atalhos de Teclado"
        };

        private static readonly string[][] TitulosPassos = new string[][]
        {
            new string[] { "Escolha o modo no Painel", "Registre o estado e leia alertas", "Compare os modos de execução", "Conclusão automática" },
            new string[] { "Escola ativa sincronizada", "Qualquer .exe ou .msi", "Cofre de senhas config.dat", "Salve com confirmação" },
            new string[] { "Vincule a planilha .xlsx", "Cores da conferência", "Filtre e ordene por sala", "Ajuste colunas facilmente" },
            new string[] { "Monte com CSV ou extras", "Cole rascunho livre", "Copie pronto para IA", "Exporte em Word (.docx)" },
            new string[] { "Backup sem senhas/cookies", "Modo Incremental rápido", "Spooler e porta TCP 9100", "Diagnóstico simples de rede" },
            new string[] { "Marcação em 1 toque", "Múltiplos defeitos", "Navegação segura", "O.S. e Relatórios" }
        };

        private static readonly string[] TextosGuia = new string[]
        {
            // 0: Atendimento & Modos
            "DIFERENÇA ENTRE OS 3 MODOS\r\n" +
            "• Iniciar Atendimento: grava CSV + planilha .xlsx e executa toda a manutenção marcada (limpeza, instalador, Wi-Fi, conta local, tarefa semanal e ejeção USB).\r\n" +
            "• Apenas CSV (pontual): registra somente ESTE equipamento no CSV + .xlsx e volta ao Painel — sem limpeza, Wi-Fi, instalador ou UAC.\r\n" +
            "• Modo Só Inventário (1 clique): salva esse modo rápido como padrão do pendrive para os próximos notebooks.\r\n\r\n" +
            "SAÚDE DA BATERIA, DISCO E RELÓGIO\r\n" +
            "• Saúde Bat: XX% indica a capacidade máxima atual comparada à original de fábrica (não é a carga atual). Verde ≥ 60% | Amarelo 40–59% | Vermelho < 40%.\r\n" +
            "• Alerta de disco ou relógio CMOS (> 2 min fora) aparece automaticamente; o relógio é corrigido durante a etapa Admin.\r\n" +
            "• Em notebooks SSD + eMMC (ex.: N1110), o eMMC só é limpo se o Windows e a partição EFI estiverem no SSD.",

            // 1: Escolas & Instalador
            "CADASTRO DE ESCOLAS\r\n" +
            "• Na aba 'Escolas', cadastre a chave curta (nome do CSV), o nome completo e e-mail. Ao trocar a escola ativa no Painel, a aba Relatórios pré-seleciona automaticamente a mesma escola.\r\n\r\n" +
            "PROGRAMA / INSTALADOR (.EXE OU .MSI)\r\n" +
            "• Coloque QUALQUER arquivo .exe ou .msi na pasta 'instalador\\' — o modo Auto detecta sempre a maior versão ou data mais recente (sem exigir nome 'Verificador').\r\n" +
            "• Use 'Procurar...' para travar em um arquivo específico, 'Auto (Maior Versão)' para voltar ao automático ou 'Limpar' para rodar sem instalador.\r\n\r\n" +
            "CREDENCIAIS CRIPTOGRAFADAS\r\n" +
            "• Senhas de Wi-Fi e da conta local (.\\suporte) ficam armazenadas somente no config.dat criptografado do pendrive.",

            // 2: Relatórios & .xlsx
            "VINCULAR E CONFERIR PLANILHA OFICIAL (.XLSX)\r\n" +
            "• Clique em 'Vincular .xlsx ▾' para selecionar a planilha da escola. Quando vinculada, o botão fica verde ('Planilha .xlsx ▾'). O Kansai preserva o backup original (.orig.xlsx) e trabalha em cópia segura.\r\n\r\n" +
            "LEGENDA DE CORES (CONFERÊNCIA .XLSX)\r\n" +
            "• Verde (Conferido): S/N localizado e conferido sem alteração.\r\n" +
            "• Amarelo (Mudou): status físico ou hostname mudou em relação à planilha.\r\n" +
            "• Azul (Novo): equipamento coletado que não estava na planilha oficial.\r\n" +
            "• Branco / Cinza (Pendente): equipamento Windows ainda não atendido nesta visita.\r\n\r\n" +
            "DICAS RÁPIDAS\r\n" +
            "• Use o filtro 'Todas as salas' e ordenação 'Sala (A → Z)' para localizar pendências.\r\n" +
            "• Arraste a divisória das colunas para ajustar a largura ou dê duplo clique na divisória para autoajuste.",

            // 3: Gerador de O.S.
            "CONFIGURAÇÃO PERSONALIZÁVEL\r\n" +
            "• Em Configurações → 'Configurar O.S....', cada técnico preenche seus próprios dados (empresa, cliente, CNPJ, objetivo e nome) ou desativa o botão.\r\n" +
            "• Os rascunhos são salvos por dia em 'relatorios\\os\\<Escola>_<data>.json'.\r\n\r\n" +
            "TRÊS FORMAS DE MONTAR A O.S.\r\n" +
            "1) Automático: marque 'Incluir notebooks do CSV desta data' e adicione atividades extras (Educatron, Impressora, Formatação, Reset, Verificação, Garantia, APs, Wi-Fi, Rede).\r\n" +
            "2) Colar rascunho...: cole anotações livres (mesmo com emojis e 'quantidade: 3') — o Kansai limpa, agrupa e gera o texto formal na hora.\r\n" +
            "3) Copiar p/ IA: copia as regras da O.S. + CSV + atividades pronto para colar no Gemini em dias atípicos.\r\n\r\n" +
            "EXPORTAÇÃO .DOCX\r\n" +
            "• Gera documento Word neutro em tabela ou preenche seu próprio modelo timbrado ('Modelo .docx...') usando tags {{ESCOLA}}, {{DATA}}, {{DESCRICAO}}, {{TECNICO}}, etc.",

            // 4: Ferramentas de Campo
            "BACKUP & RESTAURAÇÃO DA SECRETARIA\r\n" +
            "• Copia Área de Trabalho, Documentos, Downloads, Imagens e apenas o arquivo 'Bookmarks' de Chrome/Edge — nunca acessa senhas, cookies ou histórico.\r\n" +
            "• Nunca apaga nada na origem, valida espaço livre antes, pula arquivos temporários/bloqueados e gera 'resumo_backup.txt'.\r\n" +
            "• Com 'Modo Incremental' ativo, reexecuções pulam arquivos idênticos já copiados.\r\n\r\n" +
            "IMPRESSORAS & SPOOLER\r\n" +
            "• Lista impressoras instaladas/mapeadas, testa conectividade na porta TCP 9100 e limpa a fila + reinicia o Spooler em 1 clique.\r\n\r\n" +
            "REDE & SISTEMA\r\n" +
            "• Se a rede estiver 100%, nada é copiado. Havendo falha, o resumo simples é copiado automaticamente e aparece o botão 'Adicionar problema à O.S. de hoje'.",

            // 5: Atalhos de Teclado
            "TELA DE VERIFICAÇÃO (ATENDIMENTO)\r\n" +
            "• Enter  →  Equipamento OK (ou confirma múltiplos marcados)\r\n" +
            "• F      →  Falta tecla(s)\r\n" +
            "• T      →  Problema no teclado\r\n" +
            "• W      →  Webcam com problema / sem webcam\r\n" +
            "• D      →  Mancha na tela\r\n" +
            "• I      →  Equipamento Inservível (destaque + S/N na O.S.)\r\n" +
            "• X      →  Observação livre (com etiquetas rápidas)\r\n" +
            "• M      →  Alternar modo múltiplos defeitos\r\n" +
            "• Esc    →  Cancelar verificação\r\n\r\n" +
            "GERAL, FERRAMENTAS E O.S.\r\n" +
            "• F1            →  Abre esta Central de Ajuda no tópico da aba atual\r\n" +
            "• Esc 2x        →  Fecha Ferramentas de Campo ou Gerador de O.S.\r\n" +
            "• Delete        →  Remove atividade na O.S. (a seleção sobe automaticamente)\r\n" +
            "• Duplo clique  →  Edita linha no Relatório ou autoajusta coluna na divisória"
        };

        public HelpGuideForm(TopicoAjudaKansai topicoInicial)
        {
            _topicoAtual = topicoInicial;
            InicializarLayout();
            SelecionarTopico(topicoInicial);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_timerAnim != null) { try { _timerAnim.Stop(); _timerAnim.Dispose(); } catch { } _timerAnim = null; }
                if (_ttHelp != null) { try { _ttHelp.Dispose(); } catch { } _ttHelp = null; }
            }
            base.Dispose(disposing);
        }

        private void InicializarLayout()
        {
            Text = "Kansai — Central de Ajuda";
            ClientSize = new Size(820, 560);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = UiTheme.BgCanvas;
            Font = new Font("Segoe UI", 8.8f);
            KeyPreview = true;
            KeyDown += delegate(object s, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Escape)
                {
                    e.Handled = true;
                    Close();
                }
            };
            UiTheme.AplicarIcone(this);
            _ttHelp = new ToolTip { AutoPopDelay = 10000, InitialDelay = 400, ReshowDelay = 150, ShowAlways = true };

            // Header limpo e profissional
            Panel header = new Panel { Dock = DockStyle.Top, Height = 58, BackColor = UiTheme.NavyDeep };
            header.Paint += delegate(object s, PaintEventArgs pe)
            {
                UiTheme.DesenharEmblemaK(pe.Graphics, new Rectangle(14, 10, 38, 38));
            };
            Label lTit = new Label
            {
                UseMnemonic = false,
                Text = "Central de Ajuda",
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 13f, FontStyle.Bold)
            };
            lTit.SetBounds(62, 8, 420, 22);
            Label lSub = new Label
            {
                UseMnemonic = false,
                Text = "Guia prático de uso das ferramentas do Kansai",
                ForeColor = UiTheme.AccentCyan,
                Font = new Font("Segoe UI", 8.4f)
            };
            lSub.SetBounds(64, 32, 520, 18);
            header.Controls.AddRange(new Control[] { lTit, lSub });
            Controls.Add(header);

            // Menu lateral esquerdo
            Panel pnlMenu = UiTheme.CriarCard(14, 68, 198, 440, "Tópicos");
            int by = 42;
            for (int i = 0; i < NomesTopicos.Length; i++)
            {
                int idx = i;
                Button b = new Button
                {
                    UseMnemonic = false,
                    Text = "  " + NomesTopicos[i],
                    TextAlign = ContentAlignment.MiddleLeft,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 8.6f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                b.SetBounds(10, by, 178, 38);
                b.Click += delegate { SelecionarTopico((TopicoAjudaKansai)idx); };
                pnlMenu.Controls.Add(b);
                _btnsTopico[i] = b;
                by += 44;
            }

            Label lblVersao = new Label
            {
                UseMnemonic = false,
                Text = "Kansai v" + UpdateConfig.VersaoAtual + "\r\nAtalho: F1",
                Font = new Font("Segoe UI", 8.0f),
                ForeColor = UiTheme.TextMuted
            };
            lblVersao.SetBounds(14, 392, 168, 36);
            pnlMenu.Controls.Add(lblVersao);
            Controls.Add(pnlMenu);

            // Card superior direito: Preview visual realista por topico/passo
            _cardAnim = UiTheme.CriarCard(220, 68, 586, 226, "");
            _lblTituloCardAnim = new Label
            {
                UseMnemonic = false,
                Font = new Font("Segoe UI", 9.0f, FontStyle.Bold),
                ForeColor = UiTheme.NavyDeep
            };
            _lblTituloCardAnim.SetBounds(12, 10, 562, 20);
            _cardAnim.Controls.Add(_lblTituloCardAnim);

            _canvas = new PanelAnimado();
            _canvas.SetBounds(12, 36, 562, 148);
            _canvas.BackColor = Color.FromArgb(245, 248, 253);
            _canvas.Paint += Canvas_Paint;
            _cardAnim.Controls.Add(_canvas);

            // Barra de navegacao limpa (zero texto cortado!)
            Button btnPrev = new Button
            {
                UseMnemonic = false,
                Text = "◀",
                BackColor = Color.White,
                ForeColor = UiTheme.NavyDeep,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.0f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnPrev.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnPrev.SetBounds(12, 191, 34, 26);
            btnPrev.Click += delegate
            {
                _passoAtual = (_passoAtual + 3) % 4;
                _tickPasso = 0;
                _fase = 0f;
                AtualizarBotoesPasso();
                _canvas.Invalidate();
            };
            _ttHelp.SetToolTip(btnPrev, "Passo anterior");
            _cardAnim.Controls.Add(btnPrev);

            int px = 52;
            for (int i = 0; i < 4; i++)
            {
                int passo = i;
                Button bp = new Button
                {
                    UseMnemonic = false,
                    Text = "Passo " + (i + 1),
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 8.1f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                bp.SetBounds(px, 191, 86, 26);
                bp.Click += delegate
                {
                    _passoAtual = passo;
                    _tickPasso = 0;
                    _fase = 0f;
                    AtualizarBotoesPasso();
                    _canvas.Invalidate();
                };
                _cardAnim.Controls.Add(bp);
                _btnsPasso[i] = bp;
                px += 92;
            }

            Button btnNext = new Button
            {
                UseMnemonic = false,
                Text = "▶",
                BackColor = Color.White,
                ForeColor = UiTheme.NavyDeep,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.0f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnNext.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnNext.SetBounds(420, 191, 34, 26);
            btnNext.Click += delegate
            {
                _passoAtual = (_passoAtual + 1) % 4;
                _tickPasso = 0;
                _fase = 0f;
                AtualizarBotoesPasso();
                _canvas.Invalidate();
            };
            _ttHelp.SetToolTip(btnNext, "Próximo passo");
            _cardAnim.Controls.Add(btnNext);

            _btnPausa = new Button
            {
                UseMnemonic = false,
                Text = "Pausar",
                BackColor = Color.White,
                ForeColor = UiTheme.NavyDeep,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.1f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            _btnPausa.FlatAppearance.BorderColor = UiTheme.CardBorder;
            _btnPausa.SetBounds(488, 191, 86, 26);
            _btnPausa.Click += delegate
            {
                _pausado = !_pausado;
                _btnPausa.Text = _pausado ? "Retomar" : "Pausar";
            };
            _ttHelp.SetToolTip(_btnPausa, "Pausar ou retomar a sequência de passos.");
            _cardAnim.Controls.Add(_btnPausa);
            Controls.Add(_cardAnim);

            // Card inferior direito: Guia pratico em texto
            Panel cardGuia = UiTheme.CriarCard(220, 302, 586, 206, "Como funciona");
            _txtGuia = new TextBox
            {
                Multiline = true,
                ReadOnly = true,
                BorderStyle = BorderStyle.None,
                BackColor = Color.White,
                ForeColor = UiTheme.TextPrimary,
                Font = new Font("Segoe UI", 8.6f),
                ScrollBars = ScrollBars.Vertical
            };
            _txtGuia.SetBounds(14, 38, 558, 158);
            cardGuia.Controls.Add(_txtGuia);
            Controls.Add(cardGuia);

            // Rodape
            Label lblDica = new Label
            {
                UseMnemonic = false,
                Text = "Dica: pressione F1 em qualquer janela para abrir o tópico correspondente.",
                Font = new Font("Segoe UI", 8.2f),
                ForeColor = UiTheme.TextMuted
            };
            lblDica.SetBounds(16, 524, 560, 18);
            Controls.Add(lblDica);

            Button btnFechar = new Button
            {
                UseMnemonic = false,
                Text = "Fechar",
                BackColor = Color.White,
                ForeColor = UiTheme.TextPrimary,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.8f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnFechar.FlatAppearance.BorderColor = UiTheme.CardBorder;
            btnFechar.SetBounds(706, 516, 100, 32);
            btnFechar.Click += delegate { Close(); };
            Controls.Add(btnFechar);

            _timerAnim = new System.Windows.Forms.Timer { Interval = 60 };
            _timerAnim.Tick += delegate
            {
                if (_pausado || IsDisposed) return;
                _tickPasso++;
                _fase = (float)_tickPasso / TicksPorPasso;
                if (_tickPasso >= TicksPorPasso)
                {
                    _tickPasso = 0;
                    _fase = 0f;
                    _passoAtual = (_passoAtual + 1) % 4;
                    AtualizarBotoesPasso();
                }
                _canvas.Invalidate();
            };
            _timerAnim.Start();
        }

        private void SelecionarTopico(TopicoAjudaKansai topico)
        {
            _topicoAtual = topico;
            _passoAtual = 0;
            _tickPasso = 0;
            _fase = 0f;
            _pausado = false;
            if (_btnPausa != null) _btnPausa.Text = "Pausar";

            for (int i = 0; i < _btnsTopico.Length; i++)
            {
                bool ativo = (i == (int)topico);
                _btnsTopico[i].BackColor = ativo ? UiTheme.NavyDeep : Color.White;
                _btnsTopico[i].ForeColor = ativo ? Color.White : UiTheme.NavyMid;
                _btnsTopico[i].FlatAppearance.BorderColor = ativo ? UiTheme.NavyDeep : UiTheme.CardBorder;
            }

            _txtGuia.Text = TextosGuia[(int)topico];
            _txtGuia.SelectionStart = 0;
            _txtGuia.SelectionLength = 0;
            AtualizarBotoesPasso();
            _canvas.Invalidate();
        }

        private void AtualizarBotoesPasso()
        {
            string[] titulos = TitulosPassos[(int)_topicoAtual];
            for (int i = 0; i < 4; i++)
            {
                bool ativo = (i == _passoAtual);
                _btnsPasso[i].BackColor = ativo ? UiTheme.SoftBlueBg : Color.White;
                _btnsPasso[i].ForeColor = ativo ? UiTheme.AccentBlue : UiTheme.TextMuted;
                _btnsPasso[i].FlatAppearance.BorderColor = ativo ? UiTheme.AccentBlue : UiTheme.CardBorder;
            }
            _lblTituloCardAnim.Text = string.Format("{0}  —  Passo {1} de 4: {2}",
                NomesTopicos[(int)_topicoAtual], _passoAtual + 1, titulos[_passoAtual]);
        }

        // Metodo publico util para testes/inspecao visual do layout em tempo de execucao
        public void DefinirEstadoPreview(TopicoAjudaKansai topico, int passo, float fase, bool pausado)
        {
            SelecionarTopico(topico);
            _pausado = pausado;
            _btnPausa.Text = _pausado ? "Retomar" : "Pausar";
            _passoAtual = Math.Max(0, Math.Min(3, passo));
            _fase = Math.Max(0f, Math.Min(1f, fase));
            _tickPasso = (int)(_fase * TicksPorPasso);
            AtualizarBotoesPasso();
            _canvas.Invalidate();
        }

        private void Canvas_Paint(object sender, PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
            g.Clear(Color.FromArgb(245, 248, 253));

            int w = _canvas.Width;
            int h = _canvas.Height;

            using (Pen borderPen = new Pen(UiTheme.CardBorder, 1f))
                g.DrawRectangle(borderPen, 0, 0, w - 1, h - 1);

            float p = Math.Max(0f, Math.Min(1f, _fase));
            float pulse = 0.5f + 0.5f * (float)Math.Sin(p * Math.PI * 2.0);

            switch (_topicoAtual)
            {
                case TopicoAjudaKansai.Atendimento: DesenharCenaAtendimento(g, _passoAtual, p, pulse); break;
                case TopicoAjudaKansai.EscolasEConfig: DesenharCenaEscolas(g, _passoAtual, p, pulse); break;
                case TopicoAjudaKansai.RelatoriosXlsx: DesenharCenaRelatorios(g, _passoAtual, p, pulse); break;
                case TopicoAjudaKansai.GeradorOs: DesenharCenaOs(g, _passoAtual, p, pulse); break;
                case TopicoAjudaKansai.FerramentasCampo: DesenharCenaFerramentas(g, _passoAtual, p, pulse); break;
                case TopicoAjudaKansai.Atalhos: DesenharCenaAtalhos(g, _passoAtual, p, pulse); break;
            }

            // Barra de progresso discreta na base do canvas
            using (SolidBrush brTrack = new SolidBrush(Color.FromArgb(224, 232, 244)))
                g.FillRectangle(brTrack, 12, h - 9, w - 24, 4);
            float totalProg = ((float)_passoAtual + p) / 4f;
            using (SolidBrush brFill = new SolidBrush(UiTheme.AccentBlue))
                g.FillRectangle(brFill, 12, h - 9, Math.Max(8, (int)((w - 24) * totalProg)), 4);
        }

        // =================== HELPERS DE DESENHO ===================

        private static void DesenharCaixa(Graphics g, int x, int y, int w, int h, Color fill, Color borda, float espessura)
        {
            using (SolidBrush br = new SolidBrush(fill))
                g.FillRectangle(br, x, y, w, h);
            using (Pen pen = new Pen(borda, espessura))
                g.DrawRectangle(pen, x, y, w, h);
        }

        private static void DesenharBotaoMini(Graphics g, int x, int y, int w, int h, string texto, Color fill, Color borda, Color fg, bool destaque, float pulse)
        {
            if (destaque)
            {
                using (Pen glow = new Pen(Color.FromArgb((int)(55 + 75 * pulse), UiTheme.AccentBlue), 3.5f))
                    g.DrawRectangle(glow, x - 2, y - 2, w + 4, h + 4);
            }
            DesenharCaixa(g, x, y, w, h, fill, borda, destaque ? 1.8f : 1f);
            using (Font f = new Font("Segoe UI", 8.0f, FontStyle.Bold))
            using (SolidBrush bf = new SolidBrush(fg))
            using (StringFormat sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                g.DrawString(texto, f, bf, new RectangleF(x, y, w, h), sf);
        }

        private static void DesenharTexto(Graphics g, string texto, int x, int y, int w, int h, Font fonte, Color cor, StringAlignment align)
        {
            using (SolidBrush br = new SolidBrush(cor))
            using (StringFormat sf = new StringFormat { Alignment = align, LineAlignment = StringAlignment.Center })
                g.DrawString(texto, fonte, br, new RectangleF(x, y, w, h), sf);
        }

        private static void DesenharSeta(Graphics g, int x1, int y1, int x2, int y2, Color cor)
        {
            using (Pen p = new Pen(cor, 2f))
            {
                g.DrawLine(p, x1, y1, x2, y2);
                g.DrawLine(p, x2 - 6, y2 - 4, x2, y2);
                g.DrawLine(p, x2 - 6, y2 + 4, x2, y2);
            }
        }

        private static void DesenharCursor(Graphics g, int x, int y, float p)
        {
            Point[] pts = new Point[]
            {
                new Point(x, y),
                new Point(x, y + 15),
                new Point(x + 4, y + 11),
                new Point(x + 8, y + 17),
                new Point(x + 11, y + 15),
                new Point(x + 7, y + 10),
                new Point(x + 12, y + 9)
            };
            using (Pen ring = new Pen(Color.FromArgb((int)(140 * (1f - (p % 0.5f) * 2f)), UiTheme.AccentBlue), 1.6f))
            {
                int rr = 4 + (int)((p % 0.5f) * 22f);
                g.DrawEllipse(ring, x - rr, y - rr, rr * 2, rr * 2);
            }
            using (SolidBrush br = new SolidBrush(Color.White))
            using (Pen pen = new Pen(UiTheme.NavyDeep, 1.4f))
            {
                g.FillPolygon(br, pts);
                g.DrawPolygon(pen, pts);
            }
        }

        private static void DesenharChip(Graphics g, int x, int y, int w, int h, string texto, Color fill, Color borda, Color fg)
        {
            DesenharCaixa(g, x, y, w, h, fill, borda, 1f);
            using (Font f = new Font("Segoe UI", 7.3f, FontStyle.Bold))
                DesenharTexto(g, texto, x, y, w, h, f, fg, StringAlignment.Center);
        }

        private static void DesenharTecla(Graphics g, int x, int y, int w, int h, string label, Color topo, Color borda, Color fg, bool press, float pulse)
        {
            int dy = press ? 2 : 0;
            // Sombra da tecla
            using (SolidBrush sh = new SolidBrush(Color.FromArgb(40, 15, 23, 42)))
                g.FillRectangle(sh, x, y + 3, w, h);
            if (press)
            {
                using (Pen glow = new Pen(Color.FromArgb((int)(65 + 75 * pulse), borda), 3f))
                    g.DrawRectangle(glow, x - 2, y - 2 + dy, w + 4, h + 4);
            }
            DesenharCaixa(g, x, y + dy, w, h, topo, borda, press ? 2f : 1.3f);
            using (Font f = new Font("Consolas", label.Length > 4 ? 8.0f : 9.6f, FontStyle.Bold))
                DesenharTexto(g, label, x, y + dy, w, h, f, fg, StringAlignment.Center);
        }

        // =================== 1. ATENDIMENTO & MODOS ===================

        private static void DesenharCenaAtendimento(Graphics g, int passo, float p, float pulse)
        {
            if (passo == 0)
            {
                DesenharCaixa(g, 18, 12, 526, 114, Color.White, UiTheme.CardBorder, 1f);
                DesenharCaixa(g, 18, 12, 526, 24, UiTheme.NavyDeep, UiTheme.NavyDeep, 1f);
                using (Font fh = new Font("Segoe UI", 8.0f, FontStyle.Bold))
                    DesenharTexto(g, "Kansai — Painel", 28, 12, 200, 24, fh, Color.White, StringAlignment.Near);

                // Checkbox Modo So Inventario
                DesenharCaixa(g, 32, 48, 13, 13, UiTheme.SoftBlueBg, UiTheme.AccentBlue, 1.3f);
                using (Font fc = new Font("Segoe UI", 8.0f, FontStyle.Bold))
                    DesenharTexto(g, "Modo Só Inventário (1 clique) — salva como padrão no pendrive", 52, 45, 420, 19, fc, UiTheme.AccentBlue, StringAlignment.Near);

                int foco = (int)(p * 3f) % 3;
                DesenharBotaoMini(g, 32, 74, 210, 36, "Iniciar Atendimento", UiTheme.AccentBlue, UiTheme.AccentBlue, Color.White, foco == 0, pulse);
                DesenharBotaoMini(g, 252, 74, 120, 36, "Apenas CSV", Color.White, UiTheme.CardBorder, UiTheme.TextPrimary, foco == 1, pulse);
                DesenharBotaoMini(g, 382, 74, 146, 36, "Ferramentas", UiTheme.NavyDeep, UiTheme.NavyDeep, Color.White, foco == 2, pulse);

                int cx = foco == 0 ? 150 : (foco == 1 ? 314 : 458);
                DesenharCursor(g, cx, 94, p);
            }
            else if (passo == 1)
            {
                DesenharCaixa(g, 36, 12, 490, 114, Color.White, UiTheme.CardBorder, 1f);
                DesenharCaixa(g, 36, 12, 490, 24, UiTheme.NavyDeep, UiTheme.NavyDeep, 1f);
                using (Font fh = new Font("Segoe UI", 8.0f, FontStyle.Bold))
                    DesenharTexto(g, "Kansai — Verificação do Equipamento", 46, 12, 280, 24, fh, Color.White, StringAlignment.Near);

                using (Font f = new Font("Segoe UI", 7.8f, FontStyle.Bold))
                    DesenharTexto(g, "PC: NOTE-SALA06", 48, 42, 130, 18, f, UiTheme.TextPrimary, StringAlignment.Near);

                // Badge Saude Bat em destaque
                DesenharChip(g, 190, 41, 180, 20, "Disco: 256SSD | Saúde Bat: 25%", Color.FromArgb(254, 242, 242), UiTheme.DangerRed, UiTheme.DangerRed);
                using (Font fOk = new Font("Segoe UI", 7.6f, FontStyle.Bold))
                    DesenharTexto(g, "Livre C:\\: 42 GB", 390, 42, 120, 18, fOk, UiTheme.SuccessGreen, StringAlignment.Far);

                using (Font fCall = new Font("Segoe UI", 7.2f, FontStyle.Italic))
                    DesenharTexto(g, "Saúde Bat < 40% indica desgaste alto (não é carga atual)", 188, 61, 324, 15, fCall, UiTheme.DangerRed, StringAlignment.Near);

                DesenharBotaoMini(g, 48, 82, 150, 30, "[Enter] Equip. OK", UiTheme.SuccessGreen, UiTheme.SuccessGreen, Color.White, true, pulse);
                DesenharBotaoMini(g, 206, 82, 142, 30, "[F] Falta tecla", Color.White, UiTheme.CardBorder, UiTheme.TextPrimary, false, pulse);
                DesenharBotaoMini(g, 356, 82, 156, 30, "[I] Inservível", Color.FromArgb(254, 242, 242), Color.FromArgb(245, 180, 180), UiTheme.DangerRed, false, pulse);
            }
            else if (passo == 2)
            {
                // Comparativo lado a lado
                DesenharCaixa(g, 22, 14, 246, 110, Color.White, UiTheme.AccentBlue, 1.6f);
                DesenharCaixa(g, 22, 14, 246, 26, UiTheme.AccentBlue, UiTheme.AccentBlue, 1f);
                using (Font ft = new Font("Segoe UI", 8.2f, FontStyle.Bold))
                    DesenharTexto(g, "Iniciar Atendimento (Completo)", 30, 14, 230, 26, ft, Color.White, StringAlignment.Center);
                using (Font fb = new Font("Segoe UI", 7.9f))
                {
                    DesenharTexto(g, "✓ Grava CSV + Planilha .xlsx", 36, 48, 220, 18, fb, UiTheme.TextPrimary, StringAlignment.Near);
                    DesenharTexto(g, "✓ Limpeza, Wi-Fi e Conta Local", 36, 68, 220, 18, fb, UiTheme.TextPrimary, StringAlignment.Near);
                    DesenharTexto(g, "✓ Executa .exe / .msi + Ejeção USB", 36, 88, 220, 18, fb, UiTheme.TextPrimary, StringAlignment.Near);
                }

                DesenharCaixa(g, 294, 14, 246, 110, Color.White, UiTheme.SuccessGreen, 1.6f);
                DesenharCaixa(g, 294, 14, 246, 26, UiTheme.SuccessGreen, UiTheme.SuccessGreen, 1f);
                using (Font ft = new Font("Segoe UI", 8.2f, FontStyle.Bold))
                    DesenharTexto(g, "Apenas CSV / Só Inventário (~3s)", 302, 14, 230, 26, ft, Color.White, StringAlignment.Center);
                using (Font fb = new Font("Segoe UI", 7.9f))
                {
                    DesenharTexto(g, "✓ Grava CSV + Planilha .xlsx", 308, 48, 220, 18, fb, UiTheme.TextPrimary, StringAlignment.Near);
                    DesenharTexto(g, "— Pula limpeza, Wi-Fi e instalador", 308, 68, 220, 18, fb, UiTheme.TextMuted, StringAlignment.Near);
                    DesenharTexto(g, "— Sem solicitação de Admin (UAC)", 308, 88, 220, 18, fb, UiTheme.TextMuted, StringAlignment.Near);
                }

                using (Font fv = new Font("Segoe UI", 8.2f, FontStyle.Bold))
                    DesenharTexto(g, "VS", 268, 56, 26, 24, fv, UiTheme.TextMuted, StringAlignment.Center);
            }
            else
            {
                string[] cards = new string[] { "CSV Gravado", "Planilha .xlsx", "Pendrive Ejetado" };
                string[] subs = new string[] { "S/N e status salvos", "Linha grifada", "Remoção segura" };
                int ativo = (int)(p * 3f);
                for (int i = 0; i < 3; i++)
                {
                    int x = 26 + i * 178;
                    bool done = i <= ativo;
                    Color fill = done ? Color.FromArgb(236, 253, 245) : Color.White;
                    Color borda = done ? UiTheme.SuccessGreen : UiTheme.CardBorder;
                    DesenharCaixa(g, x, 24, 152, 90, fill, borda, done ? 1.8f : 1f);
                    using (SolidBrush cb = new SolidBrush(done ? UiTheme.SuccessGreen : Color.FromArgb(203, 213, 225)))
                        g.FillEllipse(cb, x + 60, 36, 32, 32);
                    using (Font fck = new Font("Segoe UI", 12f, FontStyle.Bold))
                        DesenharTexto(g, done ? "✓" : (i + 1).ToString(), x + 60, 35, 32, 32, fck, Color.White, StringAlignment.Center);
                    using (Font ft = new Font("Segoe UI", 8.3f, FontStyle.Bold))
                        DesenharTexto(g, cards[i], x + 8, 72, 136, 18, ft, done ? Color.FromArgb(6, 95, 70) : UiTheme.TextMuted, StringAlignment.Center);
                    using (Font fs = new Font("Segoe UI", 7.3f))
                        DesenharTexto(g, subs[i], x + 8, 90, 136, 16, fs, UiTheme.TextMuted, StringAlignment.Center);
                    if (i < 2)
                        DesenharSeta(g, x + 156, 69, x + 174, 69, done ? UiTheme.SuccessGreen : Color.FromArgb(180, 194, 212));
                }
            }
        }

        // =================== 2. ESCOLAS & INSTALADOR ===================

        private static void DesenharCenaEscolas(Graphics g, int passo, float p, float pulse)
        {
            if (passo == 0)
            {
                DesenharCaixa(g, 24, 22, 220, 92, Color.White, UiTheme.AccentBlue, 1.5f);
                using (Font ft = new Font("Segoe UI", 8.0f, FontStyle.Bold))
                    DesenharTexto(g, "Aba Painel", 36, 28, 196, 18, ft, UiTheme.NavyDeep, StringAlignment.Near);
                DesenharCaixa(g, 36, 52, 196, 26, UiTheme.SoftBlueBg, UiTheme.AccentBlue, 1f);
                using (Font fs = new Font("Segoe UI", 7.9f, FontStyle.Bold))
                    DesenharTexto(g, "Escola Ativa: EE Exemplo ▾", 42, 52, 184, 26, fs, UiTheme.NavyDeep, StringAlignment.Near);
                using (Font fd = new Font("Segoe UI", 7.2f))
                    DesenharTexto(g, "Alterou aqui → reflete na hora", 36, 86, 196, 18, fd, UiTheme.TextMuted, StringAlignment.Near);

                DesenharSeta(g, 250, 68, 308, 68, UiTheme.AccentBlue);

                DesenharCaixa(g, 316, 22, 220, 92, Color.White, UiTheme.SuccessGreen, 1.5f);
                using (Font ft = new Font("Segoe UI", 8.0f, FontStyle.Bold))
                    DesenharTexto(g, "Aba Relatórios", 328, 28, 196, 18, ft, UiTheme.NavyDeep, StringAlignment.Near);
                DesenharCaixa(g, 328, 52, 196, 26, Color.FromArgb(236, 253, 245), UiTheme.SuccessGreen, 1f);
                using (Font fs = new Font("Segoe UI", 7.9f, FontStyle.Bold))
                    DesenharTexto(g, "EE Exemplo (pré-selecionada)", 334, 52, 184, 26, fs, Color.FromArgb(6, 95, 70), StringAlignment.Near);
                using (Font fd = new Font("Segoe UI", 7.2f))
                    DesenharTexto(g, "Você ainda pode escolher outras", 328, 86, 196, 18, fd, UiTheme.TextMuted, StringAlignment.Near);
            }
            else if (passo == 1)
            {
                DesenharCaixa(g, 24, 14, 514, 110, Color.White, UiTheme.CardBorder, 1f);
                using (Font ft = new Font("Segoe UI", 8.1f, FontStyle.Bold))
                    DesenharTexto(g, "Pasta instalador\\  (aceita qualquer .exe ou .msi)", 38, 22, 420, 18, ft, UiTheme.NavyDeep, StringAlignment.Near);

                DesenharChip(g, 38, 48, 220, 28, "AgenteNovo_2.1.msi  (Auto ✓)", Color.FromArgb(236, 253, 245), UiTheme.SuccessGreen, Color.FromArgb(6, 95, 70));
                DesenharChip(g, 268, 48, 220, 28, "Verificador_3.9.exe", UiTheme.SoftBlueBg, Color.FromArgb(170, 194, 232), UiTheme.NavyMid);

                DesenharBotaoMini(g, 38, 88, 130, 26, "Procurar...", UiTheme.SoftBlueBg, UiTheme.AccentBlue, UiTheme.NavyDeep, false, pulse);
                DesenharBotaoMini(g, 178, 88, 166, 26, "Auto (Maior Versão)", Color.White, UiTheme.SuccessGreen, UiTheme.SuccessGreen, true, pulse);
                DesenharBotaoMini(g, 354, 88, 134, 26, "Limpar (opcional)", Color.White, UiTheme.CardBorder, UiTheme.TextMuted, false, pulse);
            }
            else if (passo == 2)
            {
                DesenharCaixa(g, 52, 16, 458, 108, Color.White, UiTheme.NavyMid, 1.4f);
                // Cadeado vetorial
                using (Pen shackle = new Pen(UiTheme.SuccessGreen, 3f))
                    g.DrawArc(shackle, 76, 36, 24, 24, 180, 180);
                DesenharCaixa(g, 71, 48, 34, 28, UiTheme.SuccessGreen, UiTheme.SuccessGreen, 1f);
                using (SolidBrush brK = new SolidBrush(Color.White))
                    g.FillEllipse(brK, 84, 57, 8, 8);

                using (Font ft = new Font("Segoe UI", 8.8f, FontStyle.Bold))
                    DesenharTexto(g, "Cofre Criptografado — config.dat", 122, 26, 360, 20, ft, UiTheme.NavyDeep, StringAlignment.Near);
                using (Font fm = new Font("Consolas", 8.2f, FontStyle.Bold))
                {
                    DesenharTexto(g, "Wi-Fi:       ****************", 122, 52, 340, 18, fm, UiTheme.TextPrimary, StringAlignment.Near);
                    DesenharTexto(g, ".\\suporte:   ****************", 122, 72, 340, 18, fm, UiTheme.TextPrimary, StringAlignment.Near);
                }
                DesenharChip(g, 122, 95, 250, 20, "Zero senhas embutidas no Kansai.exe", Color.FromArgb(236, 253, 245), UiTheme.SuccessGreen, Color.FromArgb(6, 95, 70));
            }
            else
            {
                bool salvo = p > 0.45f;
                DesenharCaixa(g, 28, 34, 506, 66, Color.White, salvo ? UiTheme.SuccessGreen : UiTheme.WarningAmber, 1.6f);
                using (Font fs = new Font("Segoe UI", 8.5f, FontStyle.Bold))
                    DesenharTexto(g,
                        salvo ? "● Configurações salvas e sincronizadas em config.dat." : "● Alterações pendentes — clique em Salvar Configurações.",
                        44, 54, 340, 24, fs, salvo ? UiTheme.SuccessGreen : UiTheme.WarningAmber, StringAlignment.Near);
                DesenharBotaoMini(g, 392, 48, 128, 36, salvo ? "Salvo ✓" : "Salvar Config.", UiTheme.SuccessGreen, UiTheme.SuccessGreen, Color.White, !salvo, pulse);
            }
        }

        // =================== 3. RELATORIOS & .XLSX ===================

        private static void DesenharCenaRelatorios(Graphics g, int passo, float p, float pulse)
        {
            if (passo == 0)
            {
                bool vinc = p > 0.45f;
                DesenharCaixa(g, 28, 18, 506, 102, Color.White, UiTheme.CardBorder, 1f);
                DesenharBotaoMini(g, 48, 42, 138, 34, "Vincular .xlsx ▾", UiTheme.SoftBlueBg, Color.FromArgb(170, 194, 232), UiTheme.NavyDeep, !vinc, pulse);
                DesenharSeta(g, 196, 59, 254, 59, UiTheme.SuccessGreen);
                DesenharBotaoMini(g, 264, 42, 148, 34, "Planilha .xlsx ▾", Color.FromArgb(236, 253, 245), Color.FromArgb(52, 211, 153), Color.FromArgb(6, 95, 70), vinc, pulse);
                DesenharChip(g, 422, 46, 98, 26, ".orig.xlsx salvo", Color.FromArgb(248, 250, 252), UiTheme.CardBorder, UiTheme.TextMuted);
                using (Font fd = new Font("Segoe UI", 7.8f))
                    DesenharTexto(g, "O arquivo original fica preservado em backup; a conferência acontece em cópia segura.", 46, 88, 470, 20, fd, UiTheme.TextMuted, StringAlignment.Center);
            }
            else if (passo == 1)
            {
                DesenharCaixa(g, 24, 12, 514, 114, Color.White, UiTheme.CardBorder, 1f);
                DesenharCaixa(g, 24, 12, 514, 22, Color.FromArgb(241, 245, 249), UiTheme.CardBorder, 1f);
                using (Font fh = new Font("Segoe UI", 7.5f, FontStyle.Bold))
                {
                    DesenharTexto(g, "Status", 32, 12, 82, 22, fh, UiTheme.NavyDeep, StringAlignment.Near);
                    DesenharTexto(g, "Sala / Descrição", 120, 12, 160, 22, fh, UiTheme.NavyDeep, StringAlignment.Near);
                    DesenharTexto(g, "Antes → Agora", 290, 12, 140, 22, fh, UiTheme.NavyDeep, StringAlignment.Near);
                    DesenharTexto(g, "S/N", 440, 12, 90, 22, fh, UiTheme.NavyDeep, StringAlignment.Near);
                }
                string[][] rows = new string[][]
                {
                    new string[] { "Conferido", "Sala 06", "Bom", "1PC237I..." },
                    new string[] { "Mudou", "Sala 06", "Bom → Falta tecla", "1PC2367..." },
                    new string[] { "Novo", "Sala PAAC", "Não constava", "4AB53BJ..." },
                    new string[] { "Pendente", "Secretaria", "Aguardando visita", "PE06ZAZ..." }
                };
                Color[] fills = new Color[]
                {
                    Color.FromArgb(220, 252, 231),
                    Color.FromArgb(254, 249, 195),
                    Color.FromArgb(219, 234, 254),
                    Color.White
                };
                for (int r = 0; r < 4; r++)
                {
                    int ry = 34 + r * 23;
                    DesenharCaixa(g, 24, ry, 514, 23, fills[r], Color.FromArgb(226, 232, 240), 0.8f);
                    using (Font fr = new Font("Segoe UI", 7.4f, r == (int)(p * 4f) % 4 ? FontStyle.Bold : FontStyle.Regular))
                    {
                        DesenharTexto(g, rows[r][0], 32, ry, 82, 23, fr, UiTheme.TextPrimary, StringAlignment.Near);
                        DesenharTexto(g, rows[r][1], 120, ry, 160, 23, fr, UiTheme.TextPrimary, StringAlignment.Near);
                        DesenharTexto(g, rows[r][2], 290, ry, 140, 23, fr, UiTheme.TextPrimary, StringAlignment.Near);
                        DesenharTexto(g, rows[r][3], 440, ry, 90, 23, fr, UiTheme.TextMuted, StringAlignment.Near);
                    }
                }
            }
            else if (passo == 2)
            {
                DesenharCaixa(g, 24, 14, 514, 110, Color.White, UiTheme.CardBorder, 1f);
                DesenharChip(g, 38, 24, 150, 24, "Sala PAAC ▾", UiTheme.SoftBlueBg, UiTheme.AccentBlue, UiTheme.NavyDeep);
                DesenharChip(g, 196, 24, 150, 24, "Sala (A → Z) ▾", Color.White, UiTheme.CardBorder, UiTheme.TextPrimary);
                DesenharChip(g, 354, 24, 168, 24, "Pendentes: 02 nesta sala", Color.FromArgb(254, 242, 242), Color.FromArgb(245, 180, 180), UiTheme.DangerRed);

                DesenharCaixa(g, 38, 58, 484, 24, Color.White, UiTheme.CardBorder, 1f);
                using (Font fr = new Font("Segoe UI", 7.6f))
                    DesenharTexto(g, "Pendente   •   Sala PAAC   •   N1110 (128 GB)   •   4AB53BJ8F", 48, 58, 464, 24, fr, UiTheme.TextPrimary, StringAlignment.Near);
                DesenharCaixa(g, 38, 86, 484, 24, Color.White, UiTheme.CardBorder, 1f);
                using (Font fr = new Font("Segoe UI", 7.6f))
                    DesenharTexto(g, "Pendente   •   Sala PAAC   •   ThinkCentre      •   PE06AZAJ", 48, 86, 464, 24, fr, UiTheme.TextPrimary, StringAlignment.Near);
            }
            else
            {
                DesenharCaixa(g, 24, 18, 514, 98, Color.White, UiTheme.CardBorder, 1f);
                int shift = (int)(Math.Sin(p * Math.PI * 2.0) * 34);
                int splitX = 240 + shift;

                DesenharCaixa(g, 24, 18, splitX - 24, 30, Color.FromArgb(241, 245, 249), UiTheme.CardBorder, 1f);
                DesenharCaixa(g, splitX, 18, 390 - splitX, 30, Color.FromArgb(241, 245, 249), UiTheme.CardBorder, 1f);
                DesenharCaixa(g, 390, 18, 148, 30, Color.FromArgb(241, 245, 249), UiTheme.CardBorder, 1f);

                using (Font fh = new Font("Segoe UI", 7.9f, FontStyle.Bold))
                {
                    DesenharTexto(g, "Sala / Descrição", 34, 18, splitX - 48, 30, fh, UiTheme.NavyDeep, StringAlignment.Near);
                    DesenharTexto(g, "Modelo", splitX + 10, 18, 376 - splitX, 30, fh, UiTheme.NavyDeep, StringAlignment.Near);
                    DesenharTexto(g, "Antes → Agora", 400, 18, 130, 30, fh, UiTheme.NavyDeep, StringAlignment.Near);
                }
                using (Pen div = new Pen(UiTheme.AccentBlue, 2.2f))
                    g.DrawLine(div, splitX, 16, splitX, 118);

                // Setas ↔ na divisoria
                DesenharChip(g, splitX - 14, 56, 28, 22, "↔", UiTheme.AccentBlue, UiTheme.AccentBlue, Color.White);
                using (Font fd = new Font("Segoe UI", 7.8f))
                    DesenharTexto(g, "Arraste a divisória para redimensionar ou dê duplo clique para ajustar automaticamente", 34, 86, 494, 22, fd, UiTheme.TextMuted, StringAlignment.Center);
            }
        }

        // =================== 4. GERADOR DE O.S. ===================

        private static void DesenharCenaOs(Graphics g, int passo, float p, float pulse)
        {
            if (passo == 0)
            {
                DesenharCaixa(g, 24, 14, 514, 110, Color.White, UiTheme.CardBorder, 1f);
                DesenharChip(g, 38, 24, 116, 24, "24/12/2026 ▾", Color.White, UiTheme.CardBorder, UiTheme.NavyDeep);
                DesenharChip(g, 162, 24, 240, 24, "✓ Incluir notebooks do CSV (12)", Color.FromArgb(236, 253, 245), UiTheme.SuccessGreen, Color.FromArgb(6, 95, 70));
                DesenharChip(g, 410, 24, 114, 24, "Auto-salvo", UiTheme.SoftBlueBg, Color.FromArgb(170, 194, 232), UiTheme.AccentBlue);

                DesenharCaixa(g, 38, 56, 486, 56, Color.FromArgb(248, 250, 252), UiTheme.CardBorder, 1f);
                bool del = p > 0.5f;
                if (!del)
                {
                    DesenharCaixa(g, 42, 60, 478, 22, Color.White, Color.Transparent, 0f);
                    DesenharCaixa(g, 42, 84, 478, 22, UiTheme.AccentBlue, UiTheme.AccentBlue, 1f);
                    using (Font f = new Font("Segoe UI", 7.8f))
                    {
                        DesenharTexto(g, "[Educatron] sala 06", 50, 60, 380, 22, f, UiTheme.TextPrimary, StringAlignment.Near);
                        DesenharTexto(g, "[Impressora] secretaria (selecionada)", 50, 84, 380, 22, f, Color.White, StringAlignment.Near);
                    }
                }
                else
                {
                    DesenharCaixa(g, 42, 60, 478, 22, UiTheme.AccentBlue, UiTheme.AccentBlue, 1f);
                    using (Font f = new Font("Segoe UI", 7.8f, FontStyle.Bold))
                        DesenharTexto(g, "[Educatron] sala 06 (seleção subiu ↑)", 50, 60, 380, 22, f, Color.White, StringAlignment.Near);
                }
            }
            else if (passo == 1)
            {
                // Transformacao rascunho livre -> texto formal
                DesenharCaixa(g, 18, 16, 226, 108, Color.FromArgb(255, 251, 235), UiTheme.WarningAmber, 1.3f);
                using (Font ft = new Font("Segoe UI", 7.7f, FontStyle.Bold))
                    DesenharTexto(g, "Colar rascunho (texto livre):", 28, 22, 206, 18, ft, Color.FromArgb(146, 64, 14), StringAlignment.Near);
                using (Font fb = new Font("Consolas", 7.0f))
                {
                    DesenharTexto(g, "Formatar Positivo, qtd: 3", 28, 44, 206, 16, fb, UiTheme.TextPrimary, StringAlignment.Near);
                    DesenharTexto(g, "Formatar Multilaser, qtd: 4", 28, 61, 206, 16, fb, UiTheme.TextPrimary, StringAlignment.Near);
                    DesenharTexto(g, "Reset de Tablets, qtd: 1", 28, 78, 206, 16, fb, UiTheme.TextPrimary, StringAlignment.Near);
                    DesenharTexto(g, "Favor verificar DVR...", 28, 95, 206, 16, fb, UiTheme.TextPrimary, StringAlignment.Near);
                }

                DesenharSeta(g, 250, 70, 286, 70, UiTheme.SuccessGreen);

                DesenharCaixa(g, 294, 16, 248, 108, Color.White, UiTheme.SuccessGreen, 1.4f);
                using (Font ft = new Font("Segoe UI", 7.7f, FontStyle.Bold))
                    DesenharTexto(g, "Texto formal pronto para O.S.:", 304, 22, 228, 18, ft, Color.FromArgb(6, 95, 70), StringAlignment.Near);
                using (Font fb = new Font("Segoe UI", 7.1f))
                {
                    DesenharTexto(g, "Em ida até a unidade escolar foi", 304, 42, 228, 16, fb, UiTheme.TextPrimary, StringAlignment.Near);
                    DesenharTexto(g, "realizada a formatação de 07", 304, 57, 228, 16, fb, UiTheme.TextPrimary, StringAlignment.Near);
                    DesenharTexto(g, "equipamentos (03 Positivo e 04", 304, 72, 228, 16, fb, UiTheme.TextPrimary, StringAlignment.Near);
                    DesenharTexto(g, "Multilaser). Realizado o reset...", 304, 87, 228, 16, fb, UiTheme.TextPrimary, StringAlignment.Near);
                }
            }
            else if (passo == 2)
            {
                bool cop = p > 0.45f;
                DesenharBotaoMini(g, 28, 44, 152, 40, cop ? "✓ Copiado p/ IA!" : "Copiar p/ IA",
                    cop ? Color.FromArgb(236, 253, 245) : UiTheme.SoftBlueBg,
                    cop ? UiTheme.SuccessGreen : UiTheme.AccentBlue,
                    cop ? Color.FromArgb(6, 95, 70) : UiTheme.NavyDeep, !cop, pulse);
                DesenharSeta(g, 190, 64, 238, 64, UiTheme.AccentBlue);
                DesenharCaixa(g, 248, 20, 288, 92, Color.White, UiTheme.AccentBlue, 1.4f);
                using (Font ft = new Font("Segoe UI", 8.0f, FontStyle.Bold))
                    DesenharTexto(g, "Prompt completo na área de transferência", 262, 28, 260, 18, ft, UiTheme.NavyDeep, StringAlignment.Near);
                using (Font fb = new Font("Segoe UI", 7.6f))
                {
                    DesenharTexto(g, "• As 6 regras exatas da sua O.S.", 262, 50, 258, 16, fb, UiTheme.TextPrimary, StringAlignment.Near);
                    DesenharTexto(g, "• Resumo do CSV desta data", 262, 68, 258, 16, fb, UiTheme.TextPrimary, StringAlignment.Near);
                    DesenharTexto(g, "• Lista das atividades — só colar no Gemini", 262, 86, 258, 16, fb, UiTheme.TextPrimary, StringAlignment.Near);
                }
            }
            else
            {
                DesenharCaixa(g, 74, 14, 196, 112, Color.White, UiTheme.NavyMid, 1.3f);
                DesenharCaixa(g, 74, 14, 196, 20, UiTheme.AccentBlue, UiTheme.AccentBlue, 1f);
                using (Font fw = new Font("Segoe UI", 7.2f, FontStyle.Bold))
                    DesenharTexto(g, "OS_Escola_2026-12-24.docx", 82, 14, 180, 20, fw, Color.White, StringAlignment.Near);
                for (int i = 0; i < 4; i++)
                    DesenharCaixa(g, 86, 44 + i * 18, 172, 12, Color.FromArgb(241, 245, 249), UiTheme.CardBorder, 0.8f);

                DesenharBotaoMini(g, 310, 28, 166, 36, "Exportar .docx", UiTheme.SuccessGreen, UiTheme.SuccessGreen, Color.White, true, pulse);
                DesenharChip(g, 310, 76, 166, 28, "Modelo .docx personalizado", UiTheme.SoftBlueBg, Color.FromArgb(170, 194, 232), UiTheme.NavyDeep);
            }
        }

        // =================== 5. FERRAMENTAS DE CAMPO ===================

        private static void DesenharCenaFerramentas(Graphics g, int passo, float p, float pulse)
        {
            if (passo == 0)
            {
                DesenharCaixa(g, 26, 16, 510, 106, Color.White, UiTheme.CardBorder, 1f);
                using (Font ft = new Font("Segoe UI", 8.0f, FontStyle.Bold))
                    DesenharTexto(g, "Backup da Secretaria (somente leitura na origem)", 40, 24, 400, 18, ft, UiTheme.NavyDeep, StringAlignment.Near);

                DesenharChip(g, 40, 50, 110, 24, "✓ Desktop", UiTheme.SoftBlueBg, UiTheme.AccentBlue, UiTheme.NavyDeep);
                DesenharChip(g, 158, 50, 120, 24, "✓ Documentos", UiTheme.SoftBlueBg, UiTheme.AccentBlue, UiTheme.NavyDeep);
                DesenharChip(g, 286, 50, 230, 24, "✓ Favoritos (somente Bookmarks)", UiTheme.SoftBlueBg, UiTheme.AccentBlue, UiTheme.NavyDeep);

                DesenharChip(g, 40, 86, 280, 24, "Zero senhas • Zero cookies • Zero histórico", Color.FromArgb(236, 253, 245), UiTheme.SuccessGreen, Color.FromArgb(6, 95, 70));
            }
            else if (passo == 1)
            {
                DesenharCaixa(g, 26, 16, 510, 106, Color.White, UiTheme.CardBorder, 1f);
                using (Font ft = new Font("Segoe UI", 8.0f, FontStyle.Bold))
                    DesenharTexto(g, "Modo Incremental + resumo_backup.txt", 40, 24, 340, 18, ft, UiTheme.NavyDeep, StringAlignment.Near);
                DesenharCaixa(g, 40, 48, 482, 12, Color.FromArgb(226, 232, 240), UiTheme.CardBorder, 0.8f);
                DesenharCaixa(g, 40, 48, Math.Max(14, (int)(482 * p)), 12, UiTheme.SuccessGreen, UiTheme.SuccessGreen, 0.8f);

                using (Font fr = new Font("Consolas", 7.8f))
                {
                    DesenharTexto(g, "planilha.xlsx   → igual (pulado)", 40, 69, 360, 18, fr, UiTheme.TextMuted, StringAlignment.Near);
                    DesenharTexto(g, "ata_2026.pdf    → copiado ✓", 40, 89, 360, 18, fr, UiTheme.SuccessGreen, StringAlignment.Near);
                }
            }
            else if (passo == 2)
            {
                DesenharCaixa(g, 26, 16, 510, 106, Color.White, UiTheme.CardBorder, 1f);
                DesenharBotaoMini(g, 42, 30, 248, 32, "Limpar Fila e Reiniciar Spooler", UiTheme.AccentBlue, UiTheme.AccentBlue, Color.White, true, pulse);
                DesenharCaixa(g, 42, 74, 248, 30, Color.FromArgb(248, 250, 252), UiTheme.CardBorder, 1f);
                using (Font fi = new Font("Consolas", 8.6f, FontStyle.Bold))
                    DesenharTexto(g, "192.168.1.50 : 9100", 52, 74, 228, 30, fi, UiTheme.NavyDeep, StringAlignment.Center);

                DesenharSeta(g, 302, 89, 344, 89, UiTheme.SuccessGreen);
                DesenharChip(g, 354, 72, 160, 34, "Porta 9100 OK (4 ms) ✓", Color.FromArgb(236, 253, 245), UiTheme.SuccessGreen, Color.FromArgb(6, 95, 70));
            }
            else
            {
                // Rede 2 cenarios
                DesenharCaixa(g, 22, 16, 248, 106, Color.FromArgb(236, 253, 245), UiTheme.SuccessGreen, 1.4f);
                using (Font ft = new Font("Segoe UI", 8.1f, FontStyle.Bold))
                    DesenharTexto(g, "Rede 100% OK ✓", 34, 28, 224, 20, ft, Color.FromArgb(6, 95, 70), StringAlignment.Center);
                using (Font fb = new Font("Segoe UI", 7.6f))
                    DesenharTexto(g, "Não copia nada e não\r\npolui o rascunho da O.S.", 34, 54, 224, 52, fb, UiTheme.TextPrimary, StringAlignment.Center);

                DesenharCaixa(g, 290, 16, 248, 106, Color.FromArgb(255, 251, 235), UiTheme.WarningAmber, 1.4f);
                using (Font ft = new Font("Segoe UI", 8.1f, FontStyle.Bold))
                    DesenharTexto(g, "Problema detectado!", 302, 26, 224, 20, ft, Color.FromArgb(146, 64, 14), StringAlignment.Center);
                using (Font fb = new Font("Segoe UI", 7.4f))
                    DesenharTexto(g, "Copia resumo simples e exibe:", 302, 48, 224, 18, fb, UiTheme.TextPrimary, StringAlignment.Center);
                DesenharBotaoMini(g, 314, 72, 200, 30, "Adicionar à O.S. de hoje", UiTheme.WarningAmber, UiTheme.WarningAmber, Color.White, true, pulse);
            }
        }

        // =================== 6. ATALHOS DE TECLADO ===================

        private static void DesenharCenaAtalhos(Graphics g, int passo, float p, float pulse)
        {
            if (passo == 0)
            {
                using (Font ft = new Font("Segoe UI", 8.1f, FontStyle.Bold))
                    DesenharTexto(g, "Verificação rápida — 1 toque registra e já avança", 24, 16, 514, 20, ft, UiTheme.NavyDeep, StringAlignment.Center);
                int act = (int)(p * 7f) % 7;
                DesenharTecla(g, 36, 48, 92, 42, "Enter", Color.FromArgb(236, 253, 245), UiTheme.SuccessGreen, Color.FromArgb(6, 95, 70), act == 0, pulse);
                string[] ks = new string[] { "F", "T", "W", "D", "I", "X" };
                string[] ds = new string[] { "Falta", "Tecl.", "Cam", "Tela", "Insv.", "Livre" };
                for (int i = 0; i < ks.Length; i++)
                {
                    int kx = 148 + i * 64;
                    bool isI = (ks[i] == "I");
                    DesenharTecla(g, kx, 48, 54, 42, ks[i], isI ? Color.FromArgb(254, 242, 242) : Color.White, isI ? UiTheme.DangerRed : UiTheme.CardBorder, isI ? UiTheme.DangerRed : UiTheme.NavyDeep, act == i + 1, pulse);
                    using (Font fd = new Font("Segoe UI", 7.2f))
                        DesenharTexto(g, ds[i], kx, 96, 54, 16, fd, UiTheme.TextMuted, StringAlignment.Center);
                }
                using (Font fd = new Font("Segoe UI", 7.2f, FontStyle.Bold))
                    DesenharTexto(g, "Equip. OK", 36, 96, 92, 16, fd, UiTheme.SuccessGreen, StringAlignment.Center);
            }
            else if (passo == 1)
            {
                using (Font ft = new Font("Segoe UI", 8.1f, FontStyle.Bold))
                    DesenharTexto(g, "Combinar vários defeitos no mesmo notebook", 24, 18, 514, 20, ft, UiTheme.NavyDeep, StringAlignment.Center);
                DesenharTecla(g, 74, 52, 66, 44, "M", UiTheme.SoftBlueBg, UiTheme.AccentBlue, UiTheme.AccentBlue, true, pulse);
                using (Font fPlus = new Font("Segoe UI", 12f, FontStyle.Bold))
                    DesenharTexto(g, "+", 148, 52, 22, 44, fPlus, UiTheme.TextMuted, StringAlignment.Center);
                DesenharTecla(g, 178, 52, 62, 44, "F", Color.FromArgb(255, 240, 218), UiTheme.WarningAmber, Color.FromArgb(145, 52, 0), true, pulse);
                DesenharTecla(g, 250, 52, 62, 44, "D", Color.FromArgb(255, 240, 218), UiTheme.WarningAmber, Color.FromArgb(145, 52, 0), true, pulse);
                DesenharSeta(g, 326, 74, 368, 74, UiTheme.SuccessGreen);
                DesenharTecla(g, 378, 52, 108, 44, "Enter", Color.FromArgb(236, 253, 245), UiTheme.SuccessGreen, Color.FromArgb(6, 95, 70), false, pulse);
            }
            else if (passo == 2)
            {
                DesenharTecla(g, 64, 40, 88, 46, "Esc", Color.FromArgb(255, 251, 235), UiTheme.WarningAmber, Color.FromArgb(146, 64, 14), p < 0.5f, pulse);
                DesenharTecla(g, 162, 40, 88, 46, "Esc", Color.FromArgb(255, 251, 235), UiTheme.WarningAmber, Color.FromArgb(146, 64, 14), p >= 0.5f, pulse);
                using (Font fd = new Font("Segoe UI", 7.8f))
                    DesenharTexto(g, "Fecha Ferramentas ou O.S.\r\ncom confirmação segura", 60, 94, 194, 30, fd, UiTheme.TextMuted, StringAlignment.Center);

                DesenharTecla(g, 366, 40, 100, 46, "F1", UiTheme.SoftBlueBg, UiTheme.AccentBlue, UiTheme.AccentBlue, true, pulse);
                using (Font fd = new Font("Segoe UI", 7.8f))
                    DesenharTexto(g, "Abre esta ajuda direto\r\nno tópico da aba atual", 320, 94, 194, 30, fd, UiTheme.TextMuted, StringAlignment.Center);
            }
            else
            {
                DesenharTecla(g, 66, 40, 118, 46, "Delete", Color.FromArgb(254, 242, 242), UiTheme.DangerRed, UiTheme.DangerRed, true, pulse);
                using (Font fd = new Font("Segoe UI", 7.8f))
                    DesenharTexto(g, "Remove item na lista da O.S.\r\n(seleção sobe automaticamente)", 34, 94, 184, 30, fd, UiTheme.TextMuted, StringAlignment.Center);

                DesenharTecla(g, 336, 40, 146, 46, "2× Clique", UiTheme.SoftBlueBg, UiTheme.AccentBlue, UiTheme.NavyDeep, true, pulse);
                using (Font fd = new Font("Segoe UI", 7.8f))
                    DesenharTexto(g, "Edita linha no Relatório ou\r\nautoajusta coluna na divisória", 316, 94, 186, 30, fd, UiTheme.TextMuted, StringAlignment.Center);
            }
        }
    }
}
