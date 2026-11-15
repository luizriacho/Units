unit uDBGridCongelado;

{ Classe interposer do TDBGrid com suporte a colunas congeladas (FrozenCols).
  USO: coloque esta unit no uses da INTERFACE do formulario, DEPOIS de Vcl.DBGrids.
  Com FrozenCols = 0 (padrao) o grid se comporta exatamente como o TDBGrid original.
  O uses nao e transitivo: so as units que listarem uDBGridCongelado enxergam esta classe. }

interface

uses
  System.Types, System.Classes, Vcl.Grids, Vcl.DBGrids;

type
  TDBGrid = class(Vcl.DBGrids.TDBGrid)
  private
    FFrozenCols: Integer;
    FAplicandoCongelamento: Boolean;
    procedure SetFrozenCols(Value: Integer);
    procedure AplicarColunasCongeladas;
  protected
    procedure SetColumnAttributes; override;
    function SelectCell(ACol, ARow: Longint): Boolean; override;
  public
    function IsColunaCongelada(Column: TColumn): Boolean;
    function IsLinhaAtual(const ARect: TRect): Boolean;
    property FrozenCols: Integer read FFrozenCols write SetFrozenCols;
  end;

implementation


procedure TDBGrid.SetFrozenCols(Value: Integer);
begin
  if Value < 0 then
    Value := 0;
  if FFrozenCols <> Value then
  begin
    FFrozenCols := Value;
    // Refaz o layout: o TDBGrid volta FixedCols ao padrão e o
    // SetColumnAttributes (abaixo) reaplica as colunas congeladas.
    if not (csLoading in ComponentState) then
      LayoutChanged;
  end;
end;

procedure TDBGrid.AplicarColunasCongeladas;
var
  Fix, I: Integer;
begin
  if (FFrozenCols <= 0) or FAplicandoCongelamento then
    Exit;
  if (csLoading in ComponentState) or (csDesigning in ComponentState) then
    Exit;
  if (DataLink = nil) or not DataLink.Active then
    Exit;

  Fix := IndicatorOffset + FFrozenCols;
  if Fix > ColCount - 1 then // precisa sobrar ao menos 1 coluna rolável
    Fix := ColCount - 1;
  if Fix <= IndicatorOffset then
    Exit;

  FAplicandoCongelamento := True;
  try
    if FixedCols <> Fix then
      FixedCols := Fix;
    // Tab/Setas não devem parar nas colunas congeladas
    for I := IndicatorOffset to Fix - 1 do
      TabStops[I] := False;
  finally
    FAplicandoCongelamento := False;
  end;
end;

procedure TDBGrid.SetColumnAttributes;
begin
  inherited SetColumnAttributes;
  // O InternalLayout do TDBGrid sempre volta FixedCols := IndicatorOffset;
  // SetColumnAttributes é o gancho virtual chamado logo depois (mesma técnica do JvDBGrid).
  AplicarColunasCongeladas;
end;

function TDBGrid.SelectCell(ACol, ARow: Longint): Boolean;
begin
  // Impede que o cursor (Home, clique, etc.) caia dentro das colunas congeladas
  if (FFrozenCols > 0) and (ACol >= IndicatorOffset) and (ACol < FixedCols) then
    Result := False
  else
    Result := inherited SelectCell(ACol, ARow);
end;

function TDBGrid.IsColunaCongelada(Column: TColumn): Boolean;
begin
  Result := (FFrozenCols > 0) and Assigned(Column) and
    (Column.Index + IndicatorOffset < FixedCols);
end;

function TDBGrid.IsLinhaAtual(const ARect: TRect): Boolean;
var
  R: TRect;
begin
  Result := False;
  if (DataLink = nil) or not DataLink.Active or (Row < FixedRows) then
    Exit;
  R := CellRect(0, Row); // coluna 0 (indicador/congelada) está sempre visível
  Result := (ARect.Top < R.Bottom) and (ARect.Bottom > R.Top);
end;

end.
