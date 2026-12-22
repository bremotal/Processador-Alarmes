using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;

namespace ProcessadorAlarmes
{
    public class Form1 : Form
    {
        private string? arquivoEntrada;

        private Panel pnlLogo = null!;
        private PictureBox picLogo = null!;
        private Panel pnlDrop = null!;
        private Label lblDrop = null!;
        private Label lblStatus = null!;
        private Button btnSelecionar = null!;
        private Button btnProcessar = null!;
        private Button btnLimpar = null!;
        private ProgressBar progressBar = null!;
        private TextBox txtLog = null!;

        private static readonly Dictionary<string, string> SectorMap = new Dictionary<string, string>
        {
            { "DF10A", "RPE" }, { "DF10B", "VLC" }, { "DF20B", "RPE" },
            { "DF30A", "EVAP/COZ" }, { "DF30B", "EVAP/COZ" }, { "DF30C", "EVAP/COZ" },
            { "DF40A", "EVAP/COZ" }, { "DF40B", "EVAP/COZ" },
            { "DF60A", "FERM/DEST" }, { "DF60C", "FERM/DEST" }, { "DF60D", "FERM/DEST" }, { "DF60E", "FERM/DEST" },
            { "DF70A", "GVAP" }, { "DF70B", "GVAP" }, { "DF70C", "GVAP" },
            { "DF80A", "GEN" }, { "DF80C", "GEN" }, { "DF80D", "GEN" },
            { "DF90A", "ETA" }, { "DF90B", "ETA" }, { "DF90C", "ETA" }, { "DF90D", "ETA" }
        };

        public Form1()
        {
            this.Text = "ALE GROUP - Processador de Alarmes";
            this.Size = new Size(780, 680);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.AllowDrop = true;
            this.BackColor = Color.White;

            var icone = CarregarIconeEmbutido();
            if (icone != null) this.Icon = icone;

            pnlLogo = new Panel();
            pnlLogo.Dock = DockStyle.Top;
            pnlLogo.Height = 110;
            pnlLogo.BackColor = Color.FromArgb(5, 15, 30);

            picLogo = new PictureBox();
            picLogo.Dock = DockStyle.Fill;
            picLogo.SizeMode = PictureBoxSizeMode.Zoom;
            picLogo.BackColor = Color.FromArgb(5, 15, 30);
            picLogo.Image = CarregarLogoEmbutido();

            pnlLogo.Controls.Add(picLogo);

            pnlDrop = new Panel();
            pnlDrop.Dock = DockStyle.Top;
            pnlDrop.Height = 120;
            pnlDrop.BackColor = Color.FromArgb(200, 230, 255);
            pnlDrop.BorderStyle = BorderStyle.FixedSingle;
            pnlDrop.AllowDrop = true;

            lblDrop = new Label();
            lblDrop.Text = "ARRASTE O ARQUIVO .XLSX AQUI\n\nOu clique em 'Selecionar Arquivo'";
            lblDrop.AutoSize = false;
            lblDrop.Dock = DockStyle.Fill;
            lblDrop.TextAlign = ContentAlignment.MiddleCenter;
            lblDrop.Font = new Font("Segoe UI", 14, FontStyle.Bold);
            lblDrop.ForeColor = Color.DarkBlue;
            pnlDrop.Controls.Add(lblDrop);

            pnlDrop.DragEnter += (s, e) =>
            {
                if (e.Data != null && e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                    if (files.Length == 1 && files[0].EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                        e.Effect = DragDropEffects.Copy;
                    else
                        e.Effect = DragDropEffects.None;
                }
            };

            pnlDrop.DragDrop += (s, e) =>
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files.Length > 0) ReceberArquivo(files[0]);
            };

            lblStatus = new Label();
            lblStatus.Dock = DockStyle.Top;
            lblStatus.Height = 35;
            lblStatus.Text = "Aguardando arquivo...";
            lblStatus.TextAlign = ContentAlignment.MiddleCenter;
            lblStatus.Font = new Font("Segoe UI", 10);
            lblStatus.ForeColor = Color.Gray;
            lblStatus.BackColor = Color.WhiteSmoke;

            FlowLayoutPanel pnlBotoes = new FlowLayoutPanel();
            pnlBotoes.Dock = DockStyle.Top;
            pnlBotoes.Height = 55;
            pnlBotoes.FlowDirection = FlowDirection.LeftToRight;
            pnlBotoes.Padding = new Padding(15, 10, 0, 0);

            btnSelecionar = new Button();
            btnSelecionar.Text = "Selecionar Arquivo";
            btnSelecionar.Size = new Size(160, 35);
            btnSelecionar.Click += (s, e) => SelecionarArquivo();

            btnProcessar = new Button();
            btnProcessar.Text = "Processar";
            btnProcessar.Size = new Size(120, 35);
            btnProcessar.Enabled = false;
            btnProcessar.Click += (s, e) => ProcessarArquivo();

            btnLimpar = new Button();
            btnLimpar.Text = "Limpar";
            btnLimpar.Size = new Size(80, 35);
            btnLimpar.Click += (s, e) =>
            {
                arquivoEntrada = null;
                lblStatus.Text = "Aguardando arquivo...";
                lblStatus.ForeColor = Color.Gray;
                btnProcessar.Enabled = false;
                Log("Seleção limpa. Selecione outro arquivo.");
            };

            pnlBotoes.Controls.Add(btnSelecionar);
            pnlBotoes.Controls.Add(btnProcessar);
            pnlBotoes.Controls.Add(btnLimpar);

            progressBar = new ProgressBar();
            progressBar.Dock = DockStyle.Top;
            progressBar.Height = 25;
            progressBar.Style = ProgressBarStyle.Continuous;
            progressBar.Minimum = 0;
            progressBar.Maximum = 100;

            txtLog = new TextBox();
            txtLog.Dock = DockStyle.Fill;
            txtLog.Multiline = true;
            txtLog.ScrollBars = ScrollBars.Vertical;
            txtLog.ReadOnly = true;
            txtLog.Font = new Font("Consolas", 10);
            txtLog.BackColor = Color.WhiteSmoke;

            this.Controls.Add(txtLog);
            this.Controls.Add(progressBar);
            this.Controls.Add(pnlBotoes);
            this.Controls.Add(lblStatus);
            this.Controls.Add(pnlDrop);
            this.Controls.Add(pnlLogo);

            this.DragEnter += (s, e) =>
            {
                if (e.Data != null && e.Data.GetDataPresent(DataFormats.FileDrop))
                    e.Effect = DragDropEffects.Copy;
            };
            this.DragDrop += (s, e) =>
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files.Length > 0) ReceberArquivo(files[0]);
            };
        }

        private static Stream? AbrirRecurso(string sufixoNome)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            string? nome = asm.GetManifestResourceNames()
                .FirstOrDefault(n => n.EndsWith(sufixoNome, StringComparison.OrdinalIgnoreCase));
            return nome != null ? asm.GetManifestResourceStream(nome) : null;
        }

        private static Image? CarregarLogoEmbutido()
        {
            using Stream? s = AbrirRecurso("logo.png");
            if (s == null) return null;

            using MemoryStream ms = new MemoryStream();
            s.CopyTo(ms);
            ms.Position = 0;
            return Image.FromStream(ms);
        }

        private static Icon? CarregarIconeEmbutido()
        {
            using Stream? s = AbrirRecurso("app.ico");
            if (s == null) return null;
            return new Icon(s);
        }

        private void ReceberArquivo(string caminho)
        {
            arquivoEntrada = caminho;
            lblStatus.Text = "Arquivo: " + Path.GetFileName(arquivoEntrada);
            lblStatus.ForeColor = Color.DarkGreen;
            btnProcessar.Enabled = true;
            Log("Arquivo recebido: " + arquivoEntrada);
        }

        private void SelecionarArquivo()
        {
            using (OpenFileDialog dialog = new OpenFileDialog())
            {
                dialog.Filter = "Arquivos Excel (*.xlsx)|*.xlsx";
                dialog.Title = "Selecione o arquivo de alarmes";
                if (dialog.ShowDialog() == DialogResult.OK)
                    ReceberArquivo(dialog.FileName);
            }
        }

        private string SugerirNomeSaida(string caminhoEntrada)
        {
            string nome = Path.GetFileNameWithoutExtension(caminhoEntrada);
            var match = System.Text.RegularExpressions.Regex.Match(nome, @"^\d+_ALARMES_(.+)$", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            if (match.Success)
                return "ALARMES_PROCESSADO_" + match.Groups[1].Value + ".xlsx";

            return "ALARMES_PROCESSADO_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".xlsx";
        }

        private void ProcessarArquivo()
        {
            if (string.IsNullOrEmpty(arquivoEntrada) || !File.Exists(arquivoEntrada))
            {
                MessageBox.Show("Arquivo nao encontrado!", "Erro", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            string? outputPath = null;
            using (SaveFileDialog dialog = new SaveFileDialog())
            {
                dialog.Filter = "Arquivos Excel (*.xlsx)|*.xlsx";
                dialog.Title = "Salvar arquivo processado";
                dialog.FileName = SugerirNomeSaida(arquivoEntrada);
                dialog.InitialDirectory = Path.GetDirectoryName(arquivoEntrada);
                if (dialog.ShowDialog() != DialogResult.OK) return;
                outputPath = dialog.FileName;
            }

            try
            {
                btnProcessar.Enabled = false;
                btnSelecionar.Enabled = false;
                btnLimpar.Enabled = false;
                progressBar.Value = 10;
                Application.DoEvents();

                Log("Iniciando processamento...");
                Dictionary<string, ResumoItem> agrupado = new Dictionary<string, ResumoItem>(StringComparer.OrdinalIgnoreCase);

                Log("Lendo arquivo de entrada...");
                using (XLWorkbook workbookIn = new XLWorkbook(arquivoEntrada))
                {
                    IXLWorksheet wsIn = workbookIn.Worksheets.FirstOrDefault(w => w.Name.Equals("Alarmes", StringComparison.OrdinalIgnoreCase))!;
                    if (wsIn == null) wsIn = workbookIn.Worksheet(1);

                    bool primeiraLinha = true;
                    foreach (IXLRow row in wsIn.RowsUsed())
                    {
                        if (primeiraLinha) { primeiraLinha = false; continue; }

                        string dataHora = row.Cell(1).GetValue<string>();
                        string alGroup = row.Cell(2).GetValue<string>();
                        string alTag = row.Cell(3).GetValue<string>();
                        string alMsg = row.Cell(4).GetValue<string>();
                        string ocorrStr = row.Cell(5).GetValue<string>();

                        dataHora = (dataHora ?? "").Trim();
                        alGroup = (alGroup ?? "").Trim();
                        alTag = (alTag ?? "").Trim();
                        alMsg = (alMsg ?? "").Trim();
                        ocorrStr = (ocorrStr ?? "1").Trim();

                        if (string.IsNullOrEmpty(dataHora) || dataHora == "DATA_HORA") continue;

                        DateTime dt = DateTime.MinValue;
                        DateTime.TryParseExact(dataHora, new[] { "dd/MM/yyyy HH:mm:ss", "dd/MM/yyyy HH:mm", "yyyy-MM-dd HH:mm:ss" },
                            CultureInfo.InvariantCulture, DateTimeStyles.None, out dt);
                        if (dt == DateTime.MinValue)
                            DateTime.TryParse(dataHora, out dt);

                        int ocorrencias = 1;
                        int.TryParse(ocorrStr, out ocorrencias);
                        if (ocorrencias <= 0) ocorrencias = 1;

                        string chaveGeral = alGroup + "|" + alTag + "|" + alMsg;
                        if (agrupado.TryGetValue(chaveGeral, out ResumoItem? item))
                        {
                            item.TotalOcorrencias += ocorrencias;
                            if (dt != DateTime.MinValue && (item.PrimeiraOcorrencia == DateTime.MinValue || dt < item.PrimeiraOcorrencia))
                                item.PrimeiraOcorrencia = dt;
                        }
                        else
                        {
                            ResumoItem novo = new ResumoItem();
                            novo.AlGroup = alGroup;
                            novo.AlTag = alTag;
                            novo.AlMessage = alMsg;
                            novo.TotalOcorrencias = ocorrencias;
                            novo.PrimeiraOcorrencia = dt;
                            novo.Setor = InferirSetor(alTag);
                            agrupado[chaveGeral] = novo;
                        }
                    }
                }

                Log("Registros unicos: " + agrupado.Count);
                progressBar.Value = 40;
                Application.DoEvents();

                Log("Gerando arquivo de saida...");
                using (XLWorkbook workbookOut = new XLWorkbook())
                {
                    List<ResumoItem> listaOrdenada = agrupado.Values.OrderByDescending(x => x.TotalOcorrencias).ToList();

                    XLColor headerBg = XLColor.FromArgb(0, 79, 0);
                    XLColor headerFont = XLColor.FromArgb(155, 255, 0);
                    XLColor leituraBg = XLColor.FromArgb(0, 176, 240);
                    XLColor cinzaPreenchido = XLColor.FromArgb(191, 191, 191);

                    IXLWorksheet wsAlarmes = workbookOut.Worksheets.Add("Alarmes");
                    wsAlarmes.ShowGridLines = true;

                    wsAlarmes.Cell(1, 1).Value = "DATA_HORA";
                    wsAlarmes.Cell(1, 2).Value = "AL_GROUP";
                    wsAlarmes.Cell(1, 3).Value = "AL_TAG";
                    wsAlarmes.Cell(1, 4).Value = "AL_MESSAGE";
                    wsAlarmes.Cell(1, 5).Value = "OCORRÊNCIAS";

                    IXLRange header1 = wsAlarmes.Range(1, 1, 1, 5);
                    header1.Style.Font.Bold = true;
                    header1.Style.Fill.BackgroundColor = headerBg;
                    header1.Style.Font.FontColor = headerFont;
                    header1.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    header1.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                    header1.Style.Alignment.WrapText = true;

                    int rowIdx = 2;
                    foreach (ResumoItem item in listaOrdenada)
                    {
                        wsAlarmes.Cell(rowIdx, 1).Value = item.PrimeiraOcorrencia != DateTime.MinValue
                            ? item.PrimeiraOcorrencia.ToString("dd/MM/yyyy HH:mm:ss") : "";
                        wsAlarmes.Cell(rowIdx, 2).Value = item.AlGroup;
                        wsAlarmes.Cell(rowIdx, 3).Value = item.AlTag;
                        wsAlarmes.Cell(rowIdx, 4).Value = item.AlMessage;
                        wsAlarmes.Cell(rowIdx, 5).Value = item.TotalOcorrencias;
                        rowIdx++;
                    }

                    int ultAlarmes = rowIdx - 1;

                    wsAlarmes.Columns(1, 5).AdjustToContents();
                    wsAlarmes.Range(1, 1, ultAlarmes, 5).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                    wsAlarmes.Range(1, 1, ultAlarmes, 5).SetAutoFilter();
                    wsAlarmes.SheetView.FreezeRows(1);
                    wsAlarmes.Range(1, 1, ultAlarmes, 5).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    wsAlarmes.Range(1, 1, ultAlarmes, 5).Style.Border.InsideBorder = XLBorderStyleValues.Thin;

                    progressBar.Value = 60;
                    Application.DoEvents();

                    IXLWorksheet wsGeral = workbookOut.Worksheets.Add("Resumo Alarmes Geral");
                    wsGeral.ShowGridLines = true;

                    string[] headersGeral = { "AL_GROUP", "AL_TAG", "AL_MESSAGE", "TOTAL OCORRÊNCIAS", "PRIMEIRA OCORRÊNCIA" };
                    for (int c = 0; c < headersGeral.Length; c++)
                        wsGeral.Cell(1, c + 1).Value = headersGeral[c];

                    IXLRange header2 = wsGeral.Range(1, 1, 1, 5);
                    header2.Style.Font.Bold = true;
                    header2.Style.Fill.BackgroundColor = headerBg;
                    header2.Style.Font.FontColor = headerFont;
                    header2.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    header2.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                    header2.Style.Alignment.WrapText = true;

                    rowIdx = 2;
                    foreach (ResumoItem item in listaOrdenada)
                    {
                        wsGeral.Cell(rowIdx, 1).Value = item.AlGroup;
                        wsGeral.Cell(rowIdx, 2).Value = item.AlTag;
                        wsGeral.Cell(rowIdx, 3).Value = item.AlMessage;
                        wsGeral.Cell(rowIdx, 4).Value = item.TotalOcorrencias;
                        wsGeral.Cell(rowIdx, 5).Value = item.PrimeiraOcorrencia != DateTime.MinValue
                            ? item.PrimeiraOcorrencia.ToString("dd/MM/yyyy HH:mm:ss") : "";
                        rowIdx++;
                    }

                    int ultGeral = rowIdx - 1;

                    wsGeral.Columns(1, 5).AdjustToContents();
                    wsGeral.Range(1, 1, ultGeral, 5).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                    wsGeral.Range(1, 1, ultGeral, 5).SetAutoFilter();
                    wsGeral.SheetView.FreezeRows(1);
                    wsGeral.Range(1, 1, ultGeral, 5).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    wsGeral.Range(1, 1, ultGeral, 5).Style.Border.InsideBorder = XLBorderStyleValues.Thin;

                    progressBar.Value = 80;
                    Application.DoEvents();

                    IXLWorksheet wsResumo = workbookOut.Worksheets.Add("Resumo Alarmes");
                    wsResumo.ShowGridLines = true;

                    string[] headersResumo = {
                        "AL_TAG", "AL_MESSAGE",
                        "LLL\nSDL_L", "LL\nSOL_L", "L\nNOL_L", "H\nNOL_H", "HH\nSOL_H", "HHH\nSDL_H",
                        "LEITURA", "SETOR", "RESPONSÁVEL", "AÇÃO", "ÚLTIMA\nAÇÃO",
                        "TOTAL\nOCORRÊNCIAS", "PRIMEIRA\nOCORRÊNCIA"
                    };

                    for (int c = 0; c < headersResumo.Length; c++)
                        wsResumo.Cell(1, c + 1).Value = headersResumo[c];

                    IXLRange header3 = wsResumo.Range(1, 1, 1, headersResumo.Length);
                    header3.Style.Font.Bold = true;
                    header3.Style.Fill.BackgroundColor = headerBg;
                    header3.Style.Font.FontColor = headerFont;
                    header3.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    header3.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                    header3.Style.Alignment.WrapText = true;

                    rowIdx = 2;
                    foreach (ResumoItem item in listaOrdenada)
                    {
                        wsResumo.Cell(rowIdx, 1).Value = item.AlTag;
                        wsResumo.Cell(rowIdx, 2).Value = item.AlMessage;
                        wsResumo.Cell(rowIdx, 9).Value = "";
                        wsResumo.Cell(rowIdx, 10).Value = item.Setor;
                        wsResumo.Cell(rowIdx, 11).Value = "";
                        wsResumo.Cell(rowIdx, 12).Value = "";
                        wsResumo.Cell(rowIdx, 13).Value = "";
                        wsResumo.Cell(rowIdx, 14).Value = item.TotalOcorrencias;
                        wsResumo.Cell(rowIdx, 15).Value = item.PrimeiraOcorrencia != DateTime.MinValue
                            ? item.PrimeiraOcorrencia.ToString("dd/MM/yyyy HH:mm:ss") : "";
                        rowIdx++;
                    }

                    int ultimaLinha = rowIdx - 1;

                    wsResumo.Columns(1, 15).AdjustToContents();
                    wsResumo.Column(12).Width = 57;
                    wsResumo.Column(12).Style.Alignment.WrapText = true;
                    wsResumo.Row(1).Height = 30;

                    wsResumo.Range(1, 1, ultimaLinha, headersResumo.Length).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

                    int[] colunasCentralizadas = { 3, 4, 5, 6, 7, 8, 9, 10, 13, 14, 15 };
                    foreach (int col in colunasCentralizadas)
                    {
                        wsResumo.Range(1, col, Math.Max(ultimaLinha, 1), col)
                            .Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    }

                    wsResumo.Range(2, 3, Math.Max(ultimaLinha, 2), 9)
                        .Style.NumberFormat.Format = "0.00";

                    wsResumo.Range(1, 1, ultimaLinha, headersResumo.Length).SetAutoFilter();
                    wsResumo.SheetView.FreezeRows(1);
                    wsResumo.Range(1, 1, ultimaLinha, headersResumo.Length).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    wsResumo.Range(1, 1, ultimaLinha, headersResumo.Length).Style.Border.InsideBorder = XLBorderStyleValues.Thin;

                    if (ultimaLinha >= 2)
                    {
                        var rangeCH = wsResumo.Range(2, 3, ultimaLinha, 8);
                        rangeCH.AddConditionalFormat().WhenNotBlank().Fill.SetBackgroundColor(cinzaPreenchido);

                        var rangeI = wsResumo.Range(2, 9, ultimaLinha, 9);
                        rangeI.AddConditionalFormat().WhenNotBlank().Fill.SetBackgroundColor(leituraBg);
                    }

                    progressBar.Value = 95;
                    Application.DoEvents();

                    workbookOut.SaveAs(outputPath);
                }

                progressBar.Value = 100;
                Log("SUCESSO! Arquivo salvo em: " + outputPath);
                Log("Total de registros unicos: " + agrupado.Count);
                Log("Total de ocorrencias: " + agrupado.Values.Sum(x => x.TotalOcorrencias));

                MessageBox.Show(
                    "Processamento concluido!\n\nRegistros unicos: " + agrupado.Count + "\nArquivo salvo em:\n" + outputPath,
                    "Sucesso", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Log("ERRO: " + ex.Message);
                MessageBox.Show("Erro:\n" + ex.Message, "Erro", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                btnProcessar.Enabled = true;
                btnSelecionar.Enabled = true;
                btnLimpar.Enabled = true;
            }
        }

        private string InferirSetor(string tag)
        {
            if (string.IsNullOrEmpty(tag)) return "";
            string prefixo = tag.Split('_')[0].ToUpperInvariant();
            if (SectorMap.TryGetValue(prefixo, out string? setor))
                return setor;

            foreach (KeyValuePair<string, string> kv in SectorMap)
            {
                if (prefixo.StartsWith(kv.Key, StringComparison.OrdinalIgnoreCase))
                    return kv.Value;
            }
            return "";
        }

        private void Log(string mensagem)
        {
            txtLog.AppendText("[" + DateTime.Now.ToString("HH:mm:ss") + "] " + mensagem + Environment.NewLine);
            txtLog.ScrollToCaret();
        }
    }

    public class ResumoItem
    {
        public string AlGroup { get; set; } = "";
        public string AlTag { get; set; } = "";
        public string AlMessage { get; set; } = "";
        public int TotalOcorrencias { get; set; }
        public DateTime PrimeiraOcorrencia { get; set; }
        public string Setor { get; set; } = "";
    }
}