unit DBGridExport;

interface

uses
  Winapi.Windows
, Winapi.Messages
, System.SysUtils
, System.Classes
, System.Types
, Vcl.Controls
, Vcl.ExtCtrls
, Vcl.StdCtrls
, Vcl.Buttons
, Vcl.Grids
, Vcl.DBGrids
, Vcl.Graphics
, Vcl.Printers
, Vcl.ComCtrls
, Data.DB
, FireDAC.Comp.Client
, FireDAC.Stan.Option
, Vcl.Dialogs
, UExcelService;

type
  TDBGridExport = class(TPanel)
  private
    FDataSource: TDataSource;

    // Controles internos
    FPanelBotoes: TPanel;
    FPanelGrid: TPanel;
    FGrid: TDBGrid;

    FBtnExportarExcel: TBitBtn;
    FBtnImprimir: TBitBtn;

    // Controles de Filtro/Pesquisa (Usando TDateTimePicker nativo)
    FDateEditInicio: TDateTimePicker;
    FDateEditFim: TDateTimePicker;
    FEditPesquisa: TEdit;
    FBtnConsultar: TBitBtn;

    // Botão de Minimizar / Expandir Grid
    FBtnToggleGrid: TSpeedButton;

    // Configurações de Visibilidade
    FExibirExportarExcel: Boolean;
    FExibirImprimir: Boolean;
    FExibirDataInicio: Boolean;
    FExibirDataFim: Boolean;
    FExibirPesquisa: Boolean;
    FExibirBtnConsultar: Boolean;
    FExibirBtnToggleGrid: Boolean;

    FTituloRelatorio: string;
    FTagExportacao: Integer;
    FAlturaExpandido: Integer;

    // Guardador do procedimento original de mensagens da grid
    FGridOldWndProc: TWndMethod;

    // Eventos personalizados
    FOnConsultar: TNotifyEvent;
    FOnDrawColumnCell: TDrawColumnCellEvent;
    FOnGridDblClick: TNotifyEvent;

    procedure SetDataSource(const Value: TDataSource);
    procedure SetExibirExportarExcel(const Value: Boolean);
    procedure SetExibirImprimir(const Value: Boolean);
    procedure SetExibirDataInicio(const Value: Boolean);
    procedure SetExibirDataFim(const Value: Boolean);
    procedure SetExibirPesquisa(const Value: Boolean);
    procedure SetExibirBtnConsultar(const Value: Boolean);
    procedure SetExibirBtnToggleGrid(const Value: Boolean);

    function GetDataInicio: TDateTime;
    procedure SetDataInicio(const Value: TDateTime);
    function GetDataFim: TDateTime;
    procedure SetDataFim(const Value: TDateTime);
    function GetTextoPesquisa: string;
    procedure SetTextoPesquisa(const Value: string);

    function GetTabStopConsultar: Boolean;
    procedure SetTabStopConsultar(const Value: Boolean);

    procedure CriarControles;
    procedure AjustarVisibilidadeBotoes;
    procedure OnBtnExcelClick(Sender: TObject);
    procedure OnBtnImprimirClick(Sender: TObject);
    procedure OnBtnConsultarClick(Sender: TObject);
    procedure OnBtnToggleGridClick(Sender: TObject);
    procedure OnGridTitleClick(Column: TColumn);
    procedure OnGridDrawColumnCell(Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
    procedure GridWndProc(var Message: TMessage);
    procedure OrdenarGrid(Column: TColumn);
    procedure ImprimirGrid;
    procedure AtualizarCaptionToggle;
    function GetTituloComPeriodo: string;
  protected
    procedure Notification(AComponent: TComponent; Operation: TOperation); override;
    procedure Resize; override;
    procedure Paint; override;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    procedure CarregarEAutoAjustarColunas;
    procedure SetGridVisible(AVisible: Boolean);

    property Grid: TDBGrid read FGrid;
    property DateEditInicio: TDateTimePicker read FDateEditInicio;
    property DateEditFim: TDateTimePicker read FDateEditFim;
    property EditPesquisa: TEdit read FEditPesquisa;
  published
    property DataSource: TDataSource read FDataSource write SetDataSource;

    // Visibilidade dos botões padrão
    property ExibirExportarExcel: Boolean read FExibirExportarExcel write SetExibirExportarExcel default True;
    property ExibirImprimir: Boolean read FExibirImprimir write SetExibirImprimir default True;

    // Visibilidade dos componentes de Filtro
    property ExibirDataInicio: Boolean read FExibirDataInicio write SetExibirDataInicio default False;
    property ExibirDataFim: Boolean read FExibirDataFim write SetExibirDataFim default False;
    property ExibirPesquisa: Boolean read FExibirPesquisa write SetExibirPesquisa default False;
    property ExibirBtnConsultar: Boolean read FExibirBtnConsultar write SetExibirBtnConsultar default False;

    // Visibilidade do Botão de Minimizar / Expandir Grid
    property ExibirBtnToggleGrid: Boolean read FExibirBtnToggleGrid write SetExibirBtnToggleGrid default True;

    // Valores dos Filtros
    property DataInicio: TDateTime read GetDataInicio write SetDataInicio;
    property DataFim: TDateTime read GetDataFim write SetDataFim;
    property TextoPesquisa: string read GetTextoPesquisa write SetTextoPesquisa;

    // Propriedades de Navegação por Tab
    property TabStopConsultar: Boolean read GetTabStopConsultar write SetTabStopConsultar default True;

    property TituloRelatorio: string read FTituloRelatorio write FTituloRelatorio;
    property TagExportacao: Integer read FTagExportacao write FTagExportacao default 0;

    // Eventos
    property OnConsultar: TNotifyEvent read FOnConsultar write FOnConsultar;
    property OnDrawColumnCell: TDrawColumnCellEvent read FOnDrawColumnCell write FOnDrawColumnCell;
    property OnGridDblClick: TNotifyEvent read FOnGridDblClick write FOnGridDblClick;

    property Align;
    property Anchors;
    property Visible;
  end;

procedure Register;

implementation

procedure Register;
begin
  RegisterComponents('Meus Componentes', [TDBGridExport]);
end;

{ TDBGridExport }

constructor TDBGridExport.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  Width := 850;
  Height := 400;
  FAlturaExpandido := 400;
  Caption := '';
  BevelOuter := bvNone;
  BevelInner := bvNone;
  ShowCaption := False;

  FExibirExportarExcel := True;
  FExibirImprimir := True;
  FExibirDataInicio := False;
  FExibirDataFim := False;
  FExibirPesquisa := False;
  FExibirBtnConsultar := False;
  FExibirBtnToggleGrid := True;

  FTituloRelatorio := 'Relatório de Dados';
  FTagExportacao := 0;

  CriarControles;
end;

destructor TDBGridExport.Destroy;
begin
  if Assigned(FGrid) and Assigned(FGridOldWndProc) then
    FGrid.WindowProc := FGridOldWndProc;
  inherited Destroy;
end;

procedure TDBGridExport.Paint;
begin
  Caption := '';
  inherited Paint;
end;

procedure TDBGridExport.Resize;
begin
  inherited Resize;
  if Assigned(FBtnToggleGrid) and Assigned(FPanelBotoes) then
  begin
    FBtnToggleGrid.Left := FPanelBotoes.Width - FBtnToggleGrid.Width - 6;
  end;
end;

procedure TDBGridExport.SetDataSource(const Value: TDataSource);
begin
  if FDataSource <> Value then
  begin
    FDataSource := Value;
    if Assigned(FGrid) then
    begin
      FGrid.DataSource := FDataSource;
      CarregarEAutoAjustarColunas;
    end;
  end;
end;

procedure TDBGridExport.SetExibirExportarExcel(const Value: Boolean);
begin
  if FExibirExportarExcel <> Value then
  begin
    FExibirExportarExcel := Value;
    AjustarVisibilidadeBotoes;
  end;
end;

procedure TDBGridExport.SetExibirImprimir(const Value: Boolean);
begin
  if FExibirImprimir <> Value then
  begin
    FExibirImprimir := Value;
    AjustarVisibilidadeBotoes;
  end;
end;

procedure TDBGridExport.SetExibirDataInicio(const Value: Boolean);
begin
  if FExibirDataInicio <> Value then
  begin
    FExibirDataInicio := Value;
    AjustarVisibilidadeBotoes;
  end;
end;

procedure TDBGridExport.SetExibirDataFim(const Value: Boolean);
begin
  if FExibirDataFim <> Value then
  begin
    FExibirDataFim := Value;
    AjustarVisibilidadeBotoes;
  end;
end;

procedure TDBGridExport.SetExibirPesquisa(const Value: Boolean);
begin
  if FExibirPesquisa <> Value then
  begin
    FExibirPesquisa := Value;
    AjustarVisibilidadeBotoes;
  end;
end;

procedure TDBGridExport.SetExibirBtnConsultar(const Value: Boolean);
begin
  if FExibirBtnConsultar <> Value then
  begin
    FExibirBtnConsultar := Value;
    AjustarVisibilidadeBotoes;
  end;
end;

procedure TDBGridExport.SetExibirBtnToggleGrid(const Value: Boolean);
begin
  if FExibirBtnToggleGrid <> Value then
  begin
    FExibirBtnToggleGrid := Value;
    AjustarVisibilidadeBotoes;
  end;
end;

function TDBGridExport.GetDataInicio: TDateTime;
begin
  Result := FDateEditInicio.Date;
end;

procedure TDBGridExport.SetDataInicio(const Value: TDateTime);
begin
  FDateEditInicio.Date := Value;
end;

function TDBGridExport.GetDataFim: TDateTime;
begin
  Result := FDateEditFim.Date;
end;

procedure TDBGridExport.SetDataFim(const Value: TDateTime);
begin
  FDateEditFim.Date := Value;
end;

function TDBGridExport.GetTextoPesquisa: string;
begin
  Result := FEditPesquisa.Text;
end;

procedure TDBGridExport.SetTextoPesquisa(const Value: string);
begin
  FEditPesquisa.Text := Value;
end;

function TDBGridExport.GetTabStopConsultar: Boolean;
begin
  if Assigned(FBtnConsultar) then
    Result := FBtnConsultar.TabStop
  else
    Result := True;
end;

procedure TDBGridExport.SetTabStopConsultar(const Value: Boolean);
begin
  if Assigned(FBtnConsultar) then
    FBtnConsultar.TabStop := Value;
end;

function TDBGridExport.GetTituloComPeriodo: string;
var
  vBaseTitulo: string;
begin
  if Trim(FTituloRelatorio) <> '' then
    vBaseTitulo := FTituloRelatorio
  else
    vBaseTitulo := 'Relatório de Dados';

  if FExibirDataInicio and FExibirDataFim then
    Result := Format('%s - Período: %s a %s', [vBaseTitulo, FormatDateTime('dd/mm/yyyy', FDateEditInicio.Date), FormatDateTime('dd/mm/yyyy', FDateEditFim.Date)])
  else if FExibirDataInicio then
    Result := Format('%s - A partir de: %s', [vBaseTitulo, FormatDateTime('dd/mm/yyyy', FDateEditInicio.Date)])
  else if FExibirDataFim then
    Result := Format('%s - Até: %s', [vBaseTitulo, FormatDateTime('dd/mm/yyyy', FDateEditFim.Date)])
  else
    Result := vBaseTitulo;
end;

procedure TDBGridExport.Notification(AComponent: TComponent; Operation: TOperation);
begin
  inherited Notification(AComponent, Operation);
  if (Operation = opRemove) and (AComponent = FDataSource) then
  begin
    FDataSource := nil;
    if Assigned(FGrid) then
    begin
      FGrid.DataSource := nil;
    end;
  end;
end;

procedure TDBGridExport.CriarControles;
begin
  // Panel Superior para Botões e Filtros
  FPanelBotoes := TPanel.Create(Self);
  FPanelBotoes.Parent := Self;
  FPanelBotoes.Align := alTop;
  FPanelBotoes.Height := 38;
  FPanelBotoes.BevelOuter := bvLowered;
  FPanelBotoes.Caption := '';
  FPanelBotoes.ShowCaption := False;

  // Data Início (TDateTimePicker)
  FDateEditInicio := TDateTimePicker.Create(Self);
  FDateEditInicio.Parent := FPanelBotoes;
  FDateEditInicio.Top := 6;
  FDateEditInicio.Width := 100;
  FDateEditInicio.Height := 24;
  FDateEditInicio.Format := 'dd/MM/yyyy';
  FDateEditInicio.Date := Date;

  // Data Fim (TDateTimePicker)
  FDateEditFim := TDateTimePicker.Create(Self);
  FDateEditFim.Parent := FPanelBotoes;
  FDateEditFim.Top := 6;
  FDateEditFim.Width := 100;
  FDateEditFim.Height := 24;
  FDateEditFim.Format := 'dd/MM/yyyy';
  FDateEditFim.Date := Date;

  // Campo Texto Pesquisa
  FEditPesquisa := TEdit.Create(Self);
  FEditPesquisa.Parent := FPanelBotoes;
  FEditPesquisa.Top := 6;
  FEditPesquisa.Width := 150;
  FEditPesquisa.Height := 24;

  // Botão Consultar
  FBtnConsultar := TBitBtn.Create(Self);
  FBtnConsultar.Parent := FPanelBotoes;
  FBtnConsultar.Top := 6;
  FBtnConsultar.Width := 90;
  FBtnConsultar.Height := 26;
  FBtnConsultar.Caption := 'Consultar';
  FBtnConsultar.OnClick := OnBtnConsultarClick;

  // Botão Exportar Excel
  FBtnExportarExcel := TBitBtn.Create(Self);
  FBtnExportarExcel.Parent := FPanelBotoes;
  FBtnExportarExcel.Top := 6;
  FBtnExportarExcel.Width := 110;
  FBtnExportarExcel.Height := 26;
  FBtnExportarExcel.Caption := 'Exportar Excel';
  FBtnExportarExcel.TabStop := False;
  FBtnExportarExcel.OnClick := OnBtnExcelClick;

  // Botão Imprimir
  FBtnImprimir := TBitBtn.Create(Self);
  FBtnImprimir.Parent := FPanelBotoes;
  FBtnImprimir.Top := 6;
  FBtnImprimir.Width := 100;
  FBtnImprimir.Height := 26;
  FBtnImprimir.Caption := 'Imprimir / PDF';
  FBtnImprimir.TabStop := False;
  FBtnImprimir.OnClick := OnBtnImprimirClick;

  // Botão Toggle (Minimizar / Expandir Grid)
  FBtnToggleGrid := TSpeedButton.Create(Self);
  FBtnToggleGrid.Parent := FPanelBotoes;
  FBtnToggleGrid.Top := 6;
  FBtnToggleGrid.Width := 26;
  FBtnToggleGrid.Height := 26;
  FBtnToggleGrid.Anchors := [akTop, akRight];
  FBtnToggleGrid.Flat := True;
  FBtnToggleGrid.OnClick := OnBtnToggleGridClick;
  AtualizarCaptionToggle;

  // Panel para Grid
  FPanelGrid := TPanel.Create(Self);
  FPanelGrid.Parent := Self;
  FPanelGrid.Align := alClient;
  FPanelGrid.BevelOuter := bvNone;
  FPanelGrid.ShowCaption := False;

  // DBGrid
  FGrid := TDBGrid.Create(Self);
  FGrid.Parent := FPanelGrid;
  FGrid.Align := alClient;
  FGrid.Options := [dgTitles, dgIndicator, dgColumnResize, dgColLines, dgRowLines, dgTabs, dgRowSelect, dgAlwaysShowSelection, dgTitleClick];
  FGrid.ReadOnly := True;

  FGrid.OnTitleClick := OnGridTitleClick;
  FGrid.OnDrawColumnCell := OnGridDrawColumnCell;

  // Intercepta as mensagens diretamente no controle de janelas da grid
  FGridOldWndProc := FGrid.WindowProc;
  FGrid.WindowProc := GridWndProc;

  AjustarVisibilidadeBotoes;
end;

procedure TDBGridExport.GridWndProc(var Message: TMessage);
begin
  // Processa normalmente as mensagens padrão da grid
  if Assigned(FGridOldWndProc) then
    FGridOldWndProc(Message);

  // Captura mensagem do Windows de duplo clique com o botão esquerdo do rato
  if Message.Msg = WM_LBUTTONDBLCLK then
  begin
    if Assigned(FOnGridDblClick) then
      FOnGridDblClick(Self);
  end;
end;

procedure TDBGridExport.AtualizarCaptionToggle;
begin
  if Assigned(FPanelGrid) and FPanelGrid.Visible then
  begin
    FBtnToggleGrid.Caption := '▲';
    FBtnToggleGrid.Hint := 'Recolher Grid';
  end
  else
  begin
    FBtnToggleGrid.Caption := '▼';
    FBtnToggleGrid.Hint := 'Expandir Grid';
  end;
  FBtnToggleGrid.ShowHint := True;
end;

procedure TDBGridExport.OnBtnToggleGridClick(Sender: TObject);
begin
  SetGridVisible(not FPanelGrid.Visible);
end;

procedure TDBGridExport.SetGridVisible(AVisible: Boolean);
var
  vParentControl: TWinControl;
begin
  if FPanelGrid.Visible <> AVisible then
  begin
    FPanelGrid.Visible := AVisible;
    vParentControl := Parent;

    if Assigned(vParentControl) then
      vParentControl.DisableAlign;

    try
      if AVisible then
      begin
        Constraints.MinHeight := 0;
        Constraints.MaxHeight := 0;
        Self.Height := FAlturaExpandido;
      end
      else
      begin
        if Self.Height > FPanelBotoes.Height then
          FAlturaExpandido := Self.Height;

        Constraints.MinHeight := FPanelBotoes.Height;
        Constraints.MaxHeight := FPanelBotoes.Height;
        Self.Height := FPanelBotoes.Height;
      end;
    finally
      if Assigned(vParentControl) then
      begin
        vParentControl.EnableAlign;
        vParentControl.Realign;
      end;
    end;

    AtualizarCaptionToggle;
  end;
end;

procedure TDBGridExport.AjustarVisibilidadeBotoes;
var
  vPosEsquerda: Integer;
begin
  vPosEsquerda := 8;

  // Data Início
  FDateEditInicio.Visible := FExibirDataInicio;
  if FExibirDataInicio then
  begin
    FDateEditInicio.Left := vPosEsquerda;
    vPosEsquerda := vPosEsquerda + FDateEditInicio.Width + 6;
  end;

  // Data Fim
  FDateEditFim.Visible := FExibirDataFim;
  if FExibirDataFim then
  begin
    FDateEditFim.Left := vPosEsquerda;
    vPosEsquerda := vPosEsquerda + FDateEditFim.Width + 6;
  end;

  // Texto Pesquisa
  FEditPesquisa.Visible := FExibirPesquisa;
  if FExibirPesquisa then
  begin
    FEditPesquisa.Left := vPosEsquerda;
    vPosEsquerda := vPosEsquerda + FEditPesquisa.Width + 6;
  end;

  // Botão Consultar
  FBtnConsultar.Visible := FExibirBtnConsultar;
  if FExibirBtnConsultar then
  begin
    FBtnConsultar.Left := vPosEsquerda;
    vPosEsquerda := vPosEsquerda + FBtnConsultar.Width + 6;
  end;

  // Botão Exportar Excel
  FBtnExportarExcel.Visible := FExibirExportarExcel;
  if FExibirExportarExcel then
  begin
    FBtnExportarExcel.Left := vPosEsquerda;
    vPosEsquerda := vPosEsquerda + FBtnExportarExcel.Width + 6;
  end;

  // Botão Imprimir
  FBtnImprimir.Visible := FExibirImprimir;
  if FExibirImprimir then
  begin
    FBtnImprimir.Left := vPosEsquerda;
  end;

  // Botão Toggle (Alinhado no canto direito)
  FBtnToggleGrid.Visible := FExibirBtnToggleGrid;
  FBtnToggleGrid.Left := FPanelBotoes.Width - FBtnToggleGrid.Width - 6;

  FPanelBotoes.Visible := FExibirDataInicio or FExibirDataFim or FExibirPesquisa or
                          FExibirBtnConsultar or FExibirExportarExcel or FExibirImprimir or FExibirBtnToggleGrid;
end;

procedure TDBGridExport.OnBtnConsultarClick(Sender: TObject);
begin
  if Assigned(FOnConsultar) then
    FOnConsultar(Self);
end;

procedure TDBGridExport.CarregarEAutoAjustarColunas;
const
  MARGEM_TITULO = 5;
  MARGEM_DADOS  = 5;
  MAX_LINHAS_AMOSTRA = 500;
var
  i, vLarguraTitulo, vLarguraDados, vLarguraTextoDados, vLarguraFinal, vLarguraDisplay: Integer;
  vField: TField;
  vColuna: TColumn;
  vDataSet: TDataSet;
  vBookmark: TBookmark;
  vContadorLinhas: Integer;
  vLarguraTitulos: array of Integer;
  vLarguraColunas: array of Integer;
  vIndiceColuna: Integer;
  vAvgCharWidth: Integer;
begin
  if not Assigned(FDataSource) or not Assigned(FDataSource.DataSet) then Exit;

  vDataSet := FDataSource.DataSet;

  FGrid.Columns.Clear;
  FGrid.Canvas.Font.Assign(FGrid.Font);

  // 1. Filtra estritamente os campos onde vField.Tag = FTagExportacao
  FGrid.Canvas.Font.Style := [fsBold];
  for i := 0 to vDataSet.FieldCount - 1 do
  begin
    vField := vDataSet.Fields[i];

    // REGRA DA TAG MANTIDA: Exibe apenas se a Tag do Field for IGUAL a FTagExportacao (ex: 0 = 0)
    if (vField.Tag = FTagExportacao) and vField.Visible then
    begin
      vColuna := FGrid.Columns.Add;
      vColuna.FieldName := vField.FieldName;
      vColuna.Title.Caption := vField.DisplayLabel;
      vColuna.Alignment := vField.Alignment;

      SetLength(vLarguraTitulos, FGrid.Columns.Count);

      vLarguraTitulo := FGrid.Canvas.TextWidth(vField.DisplayLabel) + MARGEM_TITULO;
      vColuna.Width := vLarguraTitulo;
      vLarguraTitulos[FGrid.Columns.Count - 1] := vLarguraTitulo;
    end;
  end;

  if FGrid.Columns.Count = 0 then Exit;

  SetLength(vLarguraColunas, FGrid.Columns.Count);
  for vIndiceColuna := 0 to FGrid.Columns.Count - 1 do
    vLarguraColunas[vIndiceColuna] := vLarguraTitulos[vIndiceColuna];

  // 2. Mede a amostra de dados
  FGrid.Canvas.Font.Style := [];
  if vDataSet.Active and (not vDataSet.IsEmpty) then
  begin
    vDataSet.DisableControls;
    vBookmark := vDataSet.Bookmark;
    try
      vDataSet.First;
      vContadorLinhas := 0;
      while (not vDataSet.Eof) and (vContadorLinhas < MAX_LINHAS_AMOSTRA) do
      begin
        for vIndiceColuna := 0 to FGrid.Columns.Count - 1 do
        begin
          vColuna := FGrid.Columns[vIndiceColuna];
          if Assigned(vColuna.Field) then
          begin
            vLarguraTextoDados := FGrid.Canvas.TextWidth(vColuna.Field.DisplayText) + MARGEM_DADOS;
            if vLarguraTextoDados > vLarguraColunas[vIndiceColuna] then
              vLarguraColunas[vIndiceColuna] := vLarguraTextoDados;
          end;
        end;

        Inc(vContadorLinhas);
        vDataSet.Next;
      end;
    finally
      if vDataSet.BookmarkValid(vBookmark) then
        vDataSet.GotoBookmark(vBookmark);
      vDataSet.FreeBookmark(vBookmark);
      vDataSet.EnableControls;
    end;
  end;

  // 3. Aplica a largura final garantindo que o DisplayWidth (ex: 50 do NOME) seja respeitado
  vAvgCharWidth := (FGrid.Canvas.TextWidth('0123456789') div 10);

  for vIndiceColuna := 0 to FGrid.Columns.Count - 1 do
  begin
    vColuna := FGrid.Columns[vIndiceColuna];
    vLarguraTitulo := vLarguraTitulos[vIndiceColuna];
    vLarguraDados  := vLarguraColunas[vIndiceColuna];

    vLarguraDisplay := 0;
    if Assigned(vColuna.Field) and (vColuna.Field.DisplayWidth > 0) then
    begin
      // Calcula a largura equivalente ao DisplayWidth do TField + margem
      vLarguraDisplay := (vColuna.Field.DisplayWidth * vAvgCharWidth) + MARGEM_DADOS;
    end;

    // Define a maior largura entre Título, Amostra e DisplayWidth
    vLarguraFinal := vLarguraTitulo;
    if vLarguraDados > vLarguraFinal then
      vLarguraFinal := vLarguraDados;
    if vLarguraDisplay > vLarguraFinal then
      vLarguraFinal := vLarguraDisplay;

    vColuna.Width := vLarguraFinal;
  end;
end;

procedure TDBGridExport.OnBtnExcelClick(Sender: TObject);
var
  vTituloExportacao: string;
begin
  if not Assigned(FDataSource) or not Assigned(FDataSource.DataSet) then
  begin
    ShowMessage('Não há fonte de dados conectada para exportação.');
    Exit;
  end;

  if FDataSource.DataSet.IsEmpty then
  begin
    ShowMessage('O conjunto de dados está vazio.');
    Exit;
  end;

  CarregarEAutoAjustarColunas;

  vTituloExportacao := GetTituloComPeriodo;

  TExcelService.ExportarDataSet(FDataSource.DataSet, FTagExportacao, vTituloExportacao);
end;

procedure TDBGridExport.OnBtnImprimirClick(Sender: TObject);
begin
  ImprimirGrid;
end;

procedure TDBGridExport.OnGridTitleClick(Column: TColumn);
begin
  OrdenarGrid(Column);
end;

procedure TDBGridExport.OrdenarGrid(Column: TColumn);
var
  vDataset: TDataSet;
  vFieldName: string;
  vFDQuery: TFDQuery;
begin
  if not Assigned(Column) or not Assigned(Column.Field) then Exit;

  vDataset := Column.Field.DataSet;
  vFieldName := Column.Field.FieldName;

  if vDataset is TFDQuery then
  begin
    vFDQuery := TFDQuery(vDataset);
    try
      vFDQuery.DisableControls;
      try
        if vFDQuery.FetchOptions.Mode <> fmAll then
        begin
          vFDQuery.FetchOptions.Mode := fmAll;
          vFDQuery.FetchAll;
        end;

        if SameText(vFDQuery.IndexFieldNames, vFieldName) then
        begin
          vFDQuery.IndexFieldNames := vFieldName + ':D';
        end
        else
        begin
          vFDQuery.IndexFieldNames := vFieldName;
        end;

        vFDQuery.First;
      finally
        vFDQuery.EnableControls;
      end;
    except
      ShowMessage('Não foi possível ordenar pelo campo: ' + Column.Title.Caption);
    end;
  end;
end;

procedure TDBGridExport.OnGridDrawColumnCell(Sender: TObject; const Rect: TRect; DataCol: Integer; Column: TColumn; State: TGridDrawState);
begin
  if not (gdSelected in State) then
  begin
    if Assigned(FDataSource) and Assigned(FDataSource.DataSet) and Odd(FDataSource.DataSet.RecNo) then
      FGrid.Canvas.Brush.Color := clWindow
    else
      FGrid.Canvas.Brush.Color := $00F4F4F4;

    FGrid.Canvas.Font.Color := clWindowText;
  end;

  if Assigned(FOnDrawColumnCell) then
    FOnDrawColumnCell(Sender, Rect, DataCol, Column, State);

  FGrid.DefaultDrawColumnCell(Rect, DataCol, Column, State);
end;

procedure TDBGridExport.ImprimirGrid;
var
  i, vPosY, vPosX: Integer;
  vAlturaLinha: Integer;
  vScaleX, vScaleY: Double;
  vLarguraColuna: Integer;
  vBookmark: TBookmark;
  vTituloImpressao: string;
begin
  if not Assigned(FDataSource) or not Assigned(FDataSource.DataSet) or FDataSource.DataSet.IsEmpty then
  begin
    ShowMessage('Não há dados disponíveis para impressão.');
    Exit;
  end;

  vTituloImpressao := GetTituloComPeriodo;

  Printer.Orientation := poLandscape;
  Printer.Title := vTituloImpressao;
  Printer.BeginDoc;
  try
    vScaleX := GetDeviceCaps(Printer.Handle, LOGPIXELSX) / 96.0;
    vScaleY := GetDeviceCaps(Printer.Handle, LOGPIXELSY) / 96.0;

    vAlturaLinha := Round(22 * vScaleY);
    vPosY := Round(40 * vScaleY);

    Printer.Canvas.Font.Name := 'Arial';
    Printer.Canvas.Font.Size := 14;
    Printer.Canvas.Font.Style := [fsBold];
    Printer.Canvas.TextOut(Round(30 * vScaleX), vPosY, vTituloImpressao);

    vPosY := vPosY + Round(35 * vScaleY);

    Printer.Canvas.Font.Size := 9;
    Printer.Canvas.Font.Style := [fsBold];

    vPosX := Round(30 * vScaleX);
    for i := 0 to FGrid.Columns.Count - 1 do
    begin
      if FGrid.Columns[i].Visible then
      begin
        vLarguraColuna := Round((FGrid.Columns[i].Width + 15) * vScaleX);
        Printer.Canvas.TextOut(vPosX, vPosY, FGrid.Columns[i].Title.Caption);
        vPosX := vPosX + vLarguraColuna;
      end;
    end;

    vPosY := vPosY + vAlturaLinha;

    Printer.Canvas.Pen.Width := Round(1 * vScaleY);
    Printer.Canvas.MoveTo(Round(30 * vScaleX), vPosY);
    Printer.Canvas.LineTo(vPosX, vPosY);
    vPosY := vPosY + Round(8 * vScaleY);

    Printer.Canvas.Font.Style := [];
    FDataSource.DataSet.DisableControls;
    vBookmark := FDataSource.DataSet.Bookmark;
    try
      FDataSource.DataSet.First;
      while not FDataSource.DataSet.Eof do
      begin
        vPosX := Round(30 * vScaleX);
        for i := 0 to FGrid.Columns.Count - 1 do
        begin
          if FGrid.Columns[i].Visible then
          begin
            vLarguraColuna := Round((FGrid.Columns[i].Width + 15) * vScaleX);
            if Assigned(FGrid.Columns[i].Field) then
              Printer.Canvas.TextOut(vPosX, vPosY, FGrid.Columns[i].Field.DisplayText);
            vPosX := vPosX + vLarguraColuna;
          end;
        end;

        vPosY := vPosY + vAlturaLinha;

        if vPosY > (Printer.PageHeight - Round(50 * vScaleY)) then
        begin
          Printer.NewPage;
          vPosY := Round(40 * vScaleY);
        end;

        FDataSource.DataSet.Next;
      end;
    finally
      if FDataSource.DataSet.BookmarkValid(vBookmark) then
        FDataSource.DataSet.GotoBookmark(vBookmark);
      FDataSource.DataSet.FreeBookmark(vBookmark);
      FDataSource.DataSet.EnableControls;
    end;

  finally
    Printer.EndDoc;
  end;
end;

end.
