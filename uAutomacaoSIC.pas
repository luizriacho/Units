//unit uAutomacaoSIC;
//
//interface
//
//uses
//  System.SysUtils
//, System.Classes
//, Winapi.Windows
//, Winapi.ShellAPI
//, System.NetEncoding
//, Data.DB
//, Vcl.Forms
//, System.TypInfo
//;
//
//type
//  TAutomacaoSIC = class
//  private
//    class function Pad(const S: string; Len: Integer): string;
//    class function ObterSaudacao: string;
//  public
//    class procedure EnviarRelatorioOperador(
//      ANumero: string;
//      ANomeOperador: string;
//      ADesempenho: string;
//      AMediaPontuacao: Double;
//      ATotalOcorrencias: Integer;
//      ARanking: Integer;
//      APeriodoStr: string;
//      ADiasDirecao: Integer;
//      ADataSetDetalhe: TDataSet;
//      ACampoPontuacao: string = 'PONTUACAO_MOVIMENTO'
//    );
//
//    class procedure EnviarEscalaOperador(
//      ANumero: string;
//      ANomeOperador: string;
//      ADataEscala: TDate;
//      ADataSetEscala: TDataSet
//    );
//
//    class procedure EnviarEscalasEmLote(
//      ADataEscala: TDate;
//      ADataSetFuncionarios: TDataSet;
//      ADataSetItinerario: TDataSet
//    );
//  end;
//
//implementation
//
//{ TAutomacaoSIC }
//
//class function TAutomacaoSIC.Pad(const S: string; Len: Integer): string;
//begin
//  Result := S + StringOfChar(' ', Len - Length(S));
//end;
//
//class function TAutomacaoSIC.ObterSaudacao: string;
//var
//  LHora: Word;
//begin
//  LHora := StrToIntDef(FormatDateTime('hh', Now), 12);
//  if (LHora >= 5) and (LHora < 12) then
//    Result := 'Bom dia'
//  else if (LHora >= 12) and (LHora < 18) then
//    Result := 'Boa tarde'
//  else
//    Result := 'Boa noite';
//end;
//
//class procedure TAutomacaoSIC.EnviarRelatorioOperador(
//  ANumero: string;
//  ANomeOperador: string;
//  ADesempenho: string;
//  AMediaPontuacao: Double;
//  ATotalOcorrencias: Integer;
//  ARanking: Integer;
//  APeriodoStr: string;
//  ADiasDirecao: Integer;
//  ADataSetDetalhe: TDataSet;
//  ACampoPontuacao: string = 'PONTUACAO_MOVIMENTO'
//);
//var
//  LMsg: string;
//  LUrl: string;
//  LNumeroLimpo: string;
//  LParametros: string;
//  LEmojiSelo: string;
//  i: Integer;
//begin
//  LNumeroLimpo := '';
//  for i := 1 to Length(ANumero) do
//    if ANumero[i] in ['0'..'9'] then
//      LNumeroLimpo := LNumeroLimpo + ANumero[i];
//
//  if (Length(LNumeroLimpo) = 11) then
//    LNumeroLimpo := '55' + LNumeroLimpo;
//
//  LMsg := '📊 *RELATÓRIO DE OPERAÇÃO - SIC*' + sLineBreak +
//          '--------------------------------------------' + sLineBreak +
//          '👤 *Operador:* ' + ANomeOperador + sLineBreak +
//          '🏆 *Ranking:* ' + IntToStr(ARanking) + 'º Lugar' + sLineBreak +
//          '📅 *Período:* ' + UpperCase(APeriodoStr) + sLineBreak + sLineBreak +
//          '⭐ *Desempenho:* ' + ADesempenho + sLineBreak +
//          '📈 *Média Pontuação:* ' + FormatFloat('0.00', AMediaPontuacao) + sLineBreak +
//          '☸️ *Dias na Direção:* ' + IntToStr(ADiasDirecao) + ' dias' + sLineBreak +
//          '⚠️ *Total de Ocorrências:* ' + IntToStr(ATotalOcorrencias) + sLineBreak +
//          '--------------------------------------------' + sLineBreak +
//          '📝 *DETALHE DIÁRIO:*' + sLineBreak +
//          '   `   Dia   |    Veic    |    Pts`' + sLineBreak;
//
//  ADataSetDetalhe.First;
//  while not ADataSetDetalhe.Eof do
//  begin
//    LEmojiSelo := '⚪';
//    if ADataSetDetalhe.FieldByName('COR_SELO').AsString = 'VERDE' then
//      LEmojiSelo := '🟢'
//    else if ADataSetDetalhe.FieldByName('COR_SELO').AsString = 'VERMELHO' then
//      LEmojiSelo := '🔴'
//    else if ADataSetDetalhe.FieldByName('COR_SELO').AsString = 'AMARELO' then
//      LEmojiSelo := '🟡'
//    else if ADataSetDetalhe.FieldByName('COR_SELO').AsString = 'DOURADO' then
//      LEmojiSelo := '⭐';
//
//    LMsg := LMsg + LEmojiSelo + ' `' +
//            FormatDateTime('dd', ADataSetDetalhe.FieldByName('DATA').AsDateTime) + '  | ' +
//            Pad(ADataSetDetalhe.FieldByName('ID_VEICULO').AsString, 4) + ' | ' +
//            FormatFloat('0.00', ADataSetDetalhe.FieldByName(ACampoPontuacao).AsFloat) + '`' + sLineBreak;
//
//    ADataSetDetalhe.Next;
//  end;
//
//  LMsg := LMsg + sLineBreak + '_Gerado pelo Sistema SIC_';
//
//  LUrl := 'https://web.whatsapp.com/send?phone=' + LNumeroLimpo + '&text=' + TNetEncoding.URL.Encode(LMsg);
//  LParametros := '--profile-directory="Default" --ignore-profile-directory-if-not-exists --app=' + LUrl;
//
//  ShellExecute(0, 'open', PChar('C:\Program Files\Google\Chrome\Application\chrome_proxy.exe'),
//                 PChar(LParametros), nil, SW_SHOWNORMAL);
//
//  Sleep(15000);
//  keybd_event(VK_RETURN, 0, 0, 0);
//  keybd_event(VK_RETURN, 0, KEYEVENTF_KEYUP, 0);
//end;
//
//class procedure TAutomacaoSIC.EnviarEscalaOperador(
//  ANumero: string;
//  ANomeOperador: string;
//  ADataEscala: TDate;
//  ADataSetEscala: TDataSet
//);
//var
//  LMsg: string;
//  LUrl: string;
//  LNumeroLimpo: string;
//  LParametros: string;
//  LLinha: string;
//  LInicio: string;
//  LFim: string;
//  LSaida: string;
//  LRetorno: string;
//  LPartida: string;
//  i: Integer;
//  vBM: TBookmark;
//begin
//  if (ANumero = '') or (ADataSetEscala = nil) or (ADataSetEscala.IsEmpty) then
//    Exit;
//
//  LNumeroLimpo := '';
//  for i := 1 to Length(ANumero) do
//    if ANumero[i] in ['0'..'9'] then
//      LNumeroLimpo := LNumeroLimpo + ANumero[i];
//
//  if (Length(LNumeroLimpo) = 11) then
//    LNumeroLimpo := '55' + LNumeroLimpo;
//
//  LMsg := ObterSaudacao + ', ' + ANomeOperador + '! 👋' + sLineBreak + sLineBreak +
//          ' *ESCALA PROGRAMADA*' + sLineBreak +
//          '📆 *' + FormatDateTime('dd mmm yyyy', ADataEscala) + ' · ' + FormatDateTime('dddd', ADataEscala) + '*' + sLineBreak +
//          '--------------------------------------------' + sLineBreak;
//
//  vBM := ADataSetEscala.GetBookmark;
//  try
//    if IsPublishedProp(ADataSetEscala, 'IndexFieldNames') then
//      SetStrProp(ADataSetEscala, 'IndexFieldNames', 'HORA_INICIO;INICIO_VIAGEM');
//
//    ADataSetEscala.First;
//    while not ADataSetEscala.Eof do
//    begin
//      LLinha := Trim(ADataSetEscala.FieldByName('LINHA').AsString);
//
//      if SameText(LLinha, 'FOLGA') then
//      begin
//        LMsg := LMsg + '🏖️ *LINHA: FOLGA*' + sLineBreak +
//                '--------------------------------------------' + sLineBreak;
//      end
//      else
//      begin
//        LInicio  := Trim(ADataSetEscala.FieldByName('HORA_INICIO').AsString);
//        LSaida   := Trim(ADataSetEscala.FieldByName('INICIO_VIAGEM').AsString);
//        LFim     := Trim(ADataSetEscala.FieldByName('HORA_FIM').AsString);
//        LPartida := Trim(ADataSetEscala.FieldByName('PONTO_PARTIDA').AsString);
//        LRetorno := Trim(ADataSetEscala.FieldByName('PONTO_RETORNO').AsString);
//
//        LMsg := LMsg + '🚌 *LINHA: ' + LLinha + '*' + sLineBreak;
//
//  if (LInicio <> '') and (LInicio <> '-') then
//  LMsg := LMsg + '⏱️ Início: `' + LInicio + '`' + sLineBreak;
//
//// Negrito apenas aqui, sem crases: o WhatsApp não aninha negrito dentro de monoespaçado
//if (LSaida <> '') and (LSaida <> '-') then
//  LMsg := LMsg + '*Saída Viagem: ' + LSaida + '*' + sLineBreak;
//
//if (LFim <> '') and (LFim <> '-') then
//  LMsg := LMsg + 'Fim Viagem: `' + LFim + '`' + sLineBreak;
//        if (LPartida <> '') and (LPartida <> '-') then
//          LMsg := LMsg + '📍 Partida: ' + LPartida + sLineBreak;
//
//        if (LRetorno <> '') and (LRetorno <> '-') then
//          LMsg := LMsg + '🔄 Retorno: ' + LRetorno + sLineBreak;
//
//        LMsg := LMsg + '--------------------------------------------' + sLineBreak;
//      end;
//
//      ADataSetEscala.Next;
//    end;
//  finally
//    if ADataSetEscala.BookmarkValid(vBM) then
//      ADataSetEscala.GotoBookmark(vBM);
//    ADataSetEscala.FreeBookmark(vBM);
//  end;
//
//  LMsg := LMsg + '_Gerado pelo Gerenciador de Escalas - SIC_';
//
//  LUrl := 'https://web.whatsapp.com/send?phone=' + LNumeroLimpo + '&text=' + TNetEncoding.URL.Encode(LMsg);
//  LParametros := '--profile-directory="Default" --ignore-profile-directory-if-not-exists --app=' + LUrl;
//
//  ShellExecute(0, 'open', PChar('C:\Program Files\Google\Chrome\Application\chrome_proxy.exe'),
//                 PChar(LParametros), nil, SW_SHOWNORMAL);
//
//  Sleep(12000);
//  keybd_event(VK_RETURN, 0, 0, 0);
//  keybd_event(VK_RETURN, 0, KEYEVENTF_KEYUP, 0);
//end;
//
//class procedure TAutomacaoSIC.EnviarEscalasEmLote(
//  ADataEscala: TDate;
//  ADataSetFuncionarios: TDataSet;
//  ADataSetItinerario: TDataSet
//);
//var
//  LChaveFun: Integer;
//  LNomeOperador: string;
//  LWhatsApp: string;
//  LTempoPausa: Integer;
//begin
//  if (ADataSetFuncionarios = nil) or (ADataSetFuncionarios.IsEmpty) then
//    Exit;
//
//  Randomize;
//  ADataSetFuncionarios.First;
//  while not ADataSetFuncionarios.Eof do
//  begin
//    LChaveFun     := ADataSetFuncionarios.FieldByName('CHAVE_FUN').AsInteger;
//    LNomeOperador := ADataSetFuncionarios.FieldByName('NOME').AsString;
//    LWhatsApp     := Trim(ADataSetFuncionarios.FieldByName('WHATSAPP').AsString);
//
//    if LWhatsApp <> '' then
//    begin
//      ADataSetItinerario.Filter   := 'CHAVE_FUN = ' + IntToStr(LChaveFun);
//      ADataSetItinerario.Filtered := True;
//
//      if not ADataSetItinerario.IsEmpty then
//      begin
//        EnviarEscalaOperador(
//          LWhatsApp,
//          LNomeOperador,
//          ADataEscala,
//          ADataSetItinerario
//        );
//
//        LTempoPausa := 8000 + Random(7000);
//        Sleep(LTempoPausa);
//      end;
//    end;
//
//    ADataSetFuncionarios.Next;
//  end;
//
//  ADataSetItinerario.Filtered := False;
//end;
//
//end.

unit uAutomacaoSIC;

{
  ============================================================================
  uAutomacaoSIC - Automação de envio de mensagens WhatsApp (Sistema SIC)
  ============================================================================

  Relatório do operador: cabeçalho -> detalhe diário (pontos) ->
  eventos de telemetria do período (OP_TEL_ANAL, soma por evento, somente
  EVENTOS_TELEMETRIA.VISUALIZAR = 'S') -> rodapé.
  A consulta dos eventos está em SQL_EVENTOS_OPERADOR (implementation) e
  usa a mesma conexão FireDAC do dataset de detalhe.

  Índice recomendado (se ainda não houver equivalente):
    CREATE INDEX IDX_OP_TEL_ANAL_FUN_DATA ON OP_TEL_ANAL (CHAVE_FUN, DATA);

  Chamada (frmConsulta.btnWhatsappClick):
    TAutomacaoSIC.EnviarRelatorioOperador(..., dmDados.qryDetalhe, 'NPONTO',
      dmDados.qryMestre.FieldByName('CHAVE_FUN').AsInteger);
}

interface

uses
  System.SysUtils
, System.Classes
, Winapi.Windows
, Winapi.ShellAPI
, System.NetEncoding
, Data.DB
, Vcl.Forms
, System.TypInfo
;

type
  TAutomacaoSIC = class
  private
    class function Pad(const S: string; Len: Integer): string;
    class function AlinharDir(const S: string; Len: Integer): string;
    class function ObterSaudacao: string;
    class function CampoExiste(ADataSet: TDataSet; const ACampo: string): Boolean;
    class function LerStr(ADataSet: TDataSet; const ACampo: string): string;
    class function LerInt(ADataSet: TDataSet; const ACampo: string): Integer;
    class function EmojiEvento(const ATipo: string): string;
    class function MontarBlocoTelemetria(ADataSetEventos: TDataSet;
      const ACampoTipo: string = 'TIPO_EVENTO';
      const ACampoQtd: string = 'QTDE'): string;
    class function LimparNumero(const ANumero: string): string;
    class function MontarBlocoEventosOperador(ADataSetDetalhe: TDataSet;
      AChaveFun: Integer; ADataIni, ADataFim: TDate): string;
  public
    { Os eventos de telemetria são buscados aqui dentro (OP_TEL_ANAL +
      EVENTOS_TELEMETRIA, VISUALIZAR = 'S', soma do período por evento),
      usando a mesma conexão FireDAC do ADataSetDetalhe.
      AChaveFun = 0  -> lê CHAVE_FUN do próprio ADataSetDetalhe.
      ADataIni/ADataFim = 0 -> usa a menor/maior DATA do ADataSetDetalhe. }
    class procedure EnviarRelatorioOperador(
      ANumero: string;
      ANomeOperador: string;
      ADesempenho: string;
      AMediaPontuacao: Double;
      ATotalOcorrencias: Integer;
      ARanking: Integer;
      APeriodoStr: string;
      ADiasDirecao: Integer;
      ADataSetDetalhe: TDataSet;
      ACampoPontuacao: string = 'PONTUACAO_MOVIMENTO';
      AChaveFun: Integer = 0;
      ADataIni: TDate = 0;
      ADataFim: TDate = 0
    );

    class procedure EnviarEscalaOperador(
      ANumero: string;
      ANomeOperador: string;
      ADataEscala: TDate;
      ADataSetEscala: TDataSet
    );

    class procedure EnviarEscalasEmLote(
      ADataEscala: TDate;
      ADataSetFuncionarios: TDataSet;
      ADataSetItinerario: TDataSet
    );
  end;

implementation

uses
  FireDAC.Stan.Param
, FireDAC.DApt
, FireDAC.Comp.Client
;

const
  CHROME_PROXY = 'C:\Program Files\Google\Chrome\Application\chrome_proxy.exe';
  SEPARADOR    = '--------------------------------------------';

  // Movimentos diários somados no período, por ID_EVENTO (inteiro);
  // a descrição entra só depois, sobre uma linha por evento.
  SQL_EVENTOS_OPERADOR =
    'SELECT E.DSC_EVENTO AS TIPO_EVENTO, '                      +
    '       T.QTDE '                                            +
    '  FROM (SELECT A.ID_EVENTO, '                              +
    '               SUM(A.QTDE) AS QTDE '                       +
    '          FROM OP_TEL_ANAL A '                             +
    '         WHERE A.CHAVE_FUN = :CHAVE_FUN '                  +
    '           AND A.DATA BETWEEN :DATA_INI AND :DATA_FIM '    +
    '         GROUP BY A.ID_EVENTO) T '                         +
    '  JOIN EVENTOS_TELEMETRIA E ON E.ID_EVENTO = T.ID_EVENTO '  +
 //   ' WHERE E.VISUALIZAR = ''S'' '                              +
    ' where   T.QTDE > 0 '                                        +
    ' ORDER BY T.QTDE DESC';

{ TAutomacaoSIC }

class function TAutomacaoSIC.Pad(const S: string; Len: Integer): string;
begin
  if Length(S) >= Len then
    Result := S
  else
    Result := S + StringOfChar(' ', Len - Length(S));
end;

class function TAutomacaoSIC.AlinharDir(const S: string; Len: Integer): string;
begin
  if Length(S) >= Len then
    Result := S
  else
    Result := StringOfChar(' ', Len - Length(S)) + S;
end;

class function TAutomacaoSIC.ObterSaudacao: string;
var
  LHora: Integer;
begin
  LHora := StrToIntDef(FormatDateTime('hh', Now), 12);
  if (LHora >= 5) and (LHora < 12) then
    Result := 'Bom dia'
  else if (LHora >= 12) and (LHora < 18) then
    Result := 'Boa tarde'
  else
    Result := 'Boa noite';
end;

class function TAutomacaoSIC.CampoExiste(ADataSet: TDataSet; const ACampo: string): Boolean;
begin
  Result := (ADataSet <> nil) and (ADataSet.FindField(ACampo) <> nil);
end;

class function TAutomacaoSIC.LerStr(ADataSet: TDataSet; const ACampo: string): string;
begin
  if CampoExiste(ADataSet, ACampo) then
    Result := Trim(ADataSet.FieldByName(ACampo).AsString)
  else
    Result := '';
end;

class function TAutomacaoSIC.LerInt(ADataSet: TDataSet; const ACampo: string): Integer;
begin
  if CampoExiste(ADataSet, ACampo) then
    Result := ADataSet.FieldByName(ACampo).AsInteger
  else
    Result := 0;
end;

class function TAutomacaoSIC.LimparNumero(const ANumero: string): string;
var
  i: Integer;
begin
  Result := '';
  for i := 1 to Length(ANumero) do
    if CharInSet(ANumero[i], ['0'..'9']) then
      Result := Result + ANumero[i];
  if Length(Result) = 11 then
    Result := '55' + Result;
end;

class function TAutomacaoSIC.EmojiEvento(const ATipo: string): string;
var
  LT: string;
begin
  LT := UpperCase(ATipo);
  // 'PARADO' vem antes de 'ACELERA' para "PARADO ACELERANDO" não colidir
  if Pos('PARADO', LT) > 0 then Result := '🚦'
  else if Pos('ACELERA', LT) > 0 then Result := '🚀'
  else if (Pos('FREADA', LT) > 0) or (Pos('FRENAGEM', LT) > 0) then Result := '🛑'
  else if Pos('CURVA', LT) > 0 then Result := '↩️'
  else if Pos('ROTACAO', LT) > 0 then Result := '⚙️'
  else if Pos('VELOCIDADE', LT) > 0 then Result := '🔥'
  else if Pos('FAIXA', LT) > 0 then Result := '🟩'
  else if Pos('TRANSMISSAO', LT) > 0 then Result := '🔧'
  else if Pos('INERCIA', LT) > 0 then Result := '🎢'
  else if Pos('MARCHA', LT) > 0 then Result := '🐢'
  else Result := '⚪';
end;

class function TAutomacaoSIC.MontarBlocoTelemetria(ADataSetEventos: TDataSet;
  const ACampoTipo: string; const ACampoQtd: string): string;
const
  LARGURA_TIPO = 23;
  LARGURA_QTD  = 5;
var
  LLista: TStringList;
  LMsg: string;
  LTipo: string;
  LQtd: Integer;
  LTotal: Int64;
  i: Integer;
  vBM: TBookmark;
begin
  Result := '';
  if (ADataSetEventos = nil) or ADataSetEventos.IsEmpty then
    Exit;

  LTotal := 0;
  LLista := TStringList.Create;
  try
    ADataSetEventos.DisableControls;
    vBM := ADataSetEventos.GetBookmark;
    try
      ADataSetEventos.First;
      while not ADataSetEventos.Eof do
      begin
        LTipo := LerStr(ADataSetEventos, ACampoTipo);
        LQtd  := LerInt(ADataSetEventos, ACampoQtd);
        if (LTipo <> '') and (LQtd > 0) then
        begin
          Inc(LTotal, LQtd);
          // Prefixo numérico de largura fixa permite ordenar por quantidade
          LLista.Add(Format('%.10d', [LQtd]) + #1 + LTipo);
        end;
        ADataSetEventos.Next;
      end;
    finally
      if (vBM <> nil) and ADataSetEventos.BookmarkValid(vBM) then
        ADataSetEventos.GotoBookmark(vBM);
      ADataSetEventos.FreeBookmark(vBM);
      ADataSetEventos.EnableControls;
    end;

    if LLista.Count = 0 then
      Exit;

    LLista.Sort;

    LMsg := '📡 *TELEMETRIA DO PERÍODO*' + sLineBreak +
            SEPARADOR + sLineBreak +
            '   `' + Pad('TIPO DE EVENTO', LARGURA_TIPO) +
            AlinharDir('QTDE', LARGURA_QTD) + '`' + sLineBreak;

    // Percorre de trás para frente: maior quantidade primeiro
    for i := LLista.Count - 1 downto 0 do
    begin
      LQtd  := StrToIntDef(Copy(LLista[i], 1, 10), 0);
      LTipo := Copy(LLista[i], 12, MaxInt);
      LMsg := LMsg + EmojiEvento(LTipo) + ' `' + Pad(LTipo, LARGURA_TIPO) +
              AlinharDir(IntToStr(LQtd), LARGURA_QTD) + '`' + sLineBreak;
    end;

    LMsg := LMsg + SEPARADOR + sLineBreak +
            '📊 *Total de Eventos:* ' + FormatFloat('#,##0', LTotal) + sLineBreak +
            SEPARADOR + sLineBreak;

    Result := LMsg;
  finally
    LLista.Free;
  end;
end;

class function TAutomacaoSIC.MontarBlocoEventosOperador(ADataSetDetalhe: TDataSet;
  AChaveFun: Integer; ADataIni, ADataFim: TDate): string;
var
  LQry: TFDQuery;
  LOrigem: TFDRdbmsDataSet;
  LData: TDateTime;
  vBM: TBookmark;
begin
  Result := '';

  // A conexão vem do próprio dataset de detalhe (TFDQuery do dmDados)
  if not (ADataSetDetalhe is TFDRdbmsDataSet) then
    Exit;
  LOrigem := TFDRdbmsDataSet(ADataSetDetalhe);
  if (LOrigem.Connection = nil) and (LOrigem.ConnectionName = '') then
    Exit;

  // Operador e período: usa o que veio por parâmetro; senão, deriva do detalhe
  if ((AChaveFun = 0) or (ADataIni = 0) or (ADataFim = 0)) and
     (not ADataSetDetalhe.IsEmpty) then
  begin
    if AChaveFun = 0 then
    begin
      ADataSetDetalhe.First;
      AChaveFun := LerInt(ADataSetDetalhe, 'CHAVE_FUN');
    end;

    if ((ADataIni = 0) or (ADataFim = 0)) and CampoExiste(ADataSetDetalhe, 'DATA') then
    begin
      ADataSetDetalhe.DisableControls;
      vBM := ADataSetDetalhe.GetBookmark;
      try
        ADataSetDetalhe.First;
        while not ADataSetDetalhe.Eof do
        begin
          LData := Trunc(ADataSetDetalhe.FieldByName('DATA').AsDateTime);
          if (ADataIni = 0) or (LData < ADataIni) then
            ADataIni := LData;
          if (ADataFim = 0) or (LData > ADataFim) then
            ADataFim := LData;
          ADataSetDetalhe.Next;
        end;
      finally
        if (vBM <> nil) and ADataSetDetalhe.BookmarkValid(vBM) then
          ADataSetDetalhe.GotoBookmark(vBM);
        ADataSetDetalhe.FreeBookmark(vBM);
        ADataSetDetalhe.EnableControls;
      end;
    end;
  end;

  if (AChaveFun = 0) or (ADataIni = 0) or (ADataFim = 0) then
    Exit;

  LQry := TFDQuery.Create(nil);
  try
    if LOrigem.Connection <> nil then
      LQry.Connection := LOrigem.Connection
    else
      LQry.ConnectionName := LOrigem.ConnectionName;

    LQry.SQL.Text := SQL_EVENTOS_OPERADOR;
    LQry.ParamByName('CHAVE_FUN').AsInteger := AChaveFun;
    LQry.ParamByName('DATA_INI').AsDate     := ADataIni;
    LQry.ParamByName('DATA_FIM').AsDate     := ADataFim;
    LQry.Open;

    Result := MontarBlocoTelemetria(LQry, 'TIPO_EVENTO', 'QTDE');
  finally
    LQry.Free;
  end;
end;

class procedure TAutomacaoSIC.EnviarRelatorioOperador(
  ANumero: string;
  ANomeOperador: string;
  ADesempenho: string;
  AMediaPontuacao: Double;
  ATotalOcorrencias: Integer;
  ARanking: Integer;
  APeriodoStr: string;
  ADiasDirecao: Integer;
  ADataSetDetalhe: TDataSet;
  ACampoPontuacao: string;
  AChaveFun: Integer;
  ADataIni: TDate;
  ADataFim: TDate
);
var
  LMsg: string;
  LUrl: string;
  LNumeroLimpo: string;
  LParametros: string;
  LEmojiSelo: string;
  LCor: string;
begin
  LNumeroLimpo := LimparNumero(ANumero);
  if LNumeroLimpo = '' then
    Exit;

  // 1. Cabeçalho
  LMsg := '📊 *RELATÓRIO DE OPERAÇÃO - SIC*' + sLineBreak +
          SEPARADOR + sLineBreak +
          '👤 *Operador:* ' + ANomeOperador + sLineBreak +
          '🏆 *Ranking:* ' + IntToStr(ARanking) + 'º Lugar' + sLineBreak +
          '📅 *Período:* ' + UpperCase(APeriodoStr) + sLineBreak + sLineBreak +
          '⭐ *Desempenho:* ' + ADesempenho + sLineBreak +
          '📈 *Média Pontuação:* ' + FormatFloat('0.00', AMediaPontuacao) + sLineBreak +
          '☸️ *Dias na Direção:* ' + IntToStr(ADiasDirecao) + ' dias' + sLineBreak +
          '⚠️ *Total de Ocorrências:* ' + IntToStr(ATotalOcorrencias) + sLineBreak +
          SEPARADOR + sLineBreak;

  // 2. Detalhe diário (pontos)
  if (ADataSetDetalhe <> nil) and not ADataSetDetalhe.IsEmpty then
  begin
    LMsg := LMsg + '📝 *DETALHE DIÁRIO:*' + sLineBreak +
            '   `   Dia   |    Veic    |    Pts`' + sLineBreak;

    ADataSetDetalhe.First;
    while not ADataSetDetalhe.Eof do
    begin
      LCor := UpperCase(LerStr(ADataSetDetalhe, 'COR_SELO'));
      if LCor = 'VERDE' then LEmojiSelo := '🟢'
      else if LCor = 'VERMELHO' then LEmojiSelo := '🔴'
      else if LCor = 'AMARELO' then LEmojiSelo := '🟡'
      else if LCor = 'DOURADO' then LEmojiSelo := '⭐'
      else LEmojiSelo := '⚪';

      LMsg := LMsg + LEmojiSelo + ' `' +
              FormatDateTime('dd', ADataSetDetalhe.FieldByName('DATA').AsDateTime) + '  | ' +
              Pad(ADataSetDetalhe.FieldByName('ID_VEICULO').AsString, 4) + ' | ' +
              FormatFloat('0.00', ADataSetDetalhe.FieldByName(ACampoPontuacao).AsFloat) +
              '`' + sLineBreak;
      ADataSetDetalhe.Next;
    end;
    LMsg := LMsg + SEPARADOR + sLineBreak;
  end;

  // 3. Eventos de telemetria do operador, logo abaixo dos pontos
  LMsg := LMsg + MontarBlocoEventosOperador(ADataSetDetalhe, AChaveFun,
                                            ADataIni, ADataFim);

  // 4. Rodapé
  LMsg := LMsg + sLineBreak + '_Gerado pelo Sistema SIC_';

  LUrl := 'https://web.whatsapp.com/send?phone=' + LNumeroLimpo +
          '&text=' + TNetEncoding.URL.Encode(LMsg);
  LParametros := '--profile-directory="Default" --ignore-profile-directory-if-not-exists --app=' + LUrl;

  ShellExecute(0, 'open', PChar(CHROME_PROXY), PChar(LParametros), nil, SW_SHOWNORMAL);

  Sleep(15000);
  keybd_event(VK_RETURN, 0, 0, 0);
  keybd_event(VK_RETURN, 0, KEYEVENTF_KEYUP, 0);
end;

class procedure TAutomacaoSIC.EnviarEscalaOperador(
  ANumero: string;
  ANomeOperador: string;
  ADataEscala: TDate;
  ADataSetEscala: TDataSet
);
var
  LMsg: string;
  LUrl: string;
  LNumeroLimpo: string;
  LParametros: string;
  LLinha, LInicio, LFim, LSaida, LRetorno, LPartida: string;
  vBM: TBookmark;
begin
  if (ANumero = '') or (ADataSetEscala = nil) or ADataSetEscala.IsEmpty then
    Exit;

  LNumeroLimpo := LimparNumero(ANumero);
  if LNumeroLimpo = '' then
    Exit;

  LMsg := ObterSaudacao + ', ' + ANomeOperador + '! 👋' + sLineBreak + sLineBreak +
          '*  ESCALA PROGRAMADA  *' + sLineBreak +
          '📆 *' + FormatDateTime('dd mmm yyyy', ADataEscala) + ' · ' +
          FormatDateTime('dddd', ADataEscala) + '*' + sLineBreak +
          SEPARADOR + sLineBreak;

  vBM := ADataSetEscala.GetBookmark;
  try
    if IsPublishedProp(ADataSetEscala, 'IndexFieldNames') then
      SetStrProp(ADataSetEscala, 'IndexFieldNames', 'HORA_INICIO;INICIO_VIAGEM');

    ADataSetEscala.First;
    while not ADataSetEscala.Eof do
    begin
      LLinha := Trim(ADataSetEscala.FieldByName('LINHA').AsString);
      if SameText(LLinha, 'FOLGA') then
        LMsg := LMsg + '🏖️ *LINHA: FOLGA*' + sLineBreak + SEPARADOR + sLineBreak
      else
      begin
        LInicio  := Trim(ADataSetEscala.FieldByName('HORA_INICIO').AsString);
        LSaida   := Trim(ADataSetEscala.FieldByName('INICIO_VIAGEM').AsString);
        LFim     := Trim(ADataSetEscala.FieldByName('HORA_FIM').AsString);
        LPartida := Trim(ADataSetEscala.FieldByName('PONTO_PARTIDA').AsString);
        LRetorno := Trim(ADataSetEscala.FieldByName('PONTO_RETORNO').AsString);

        LMsg := LMsg + '🚌 *LINHA: ' + LLinha + '*' + sLineBreak;
        if (LInicio <> '') and (LInicio <> '-') then
          LMsg := LMsg + '⏱️ Início: `' + LInicio + '`' + sLineBreak;
        // Saída Viagem: negrito simples, sem crases
        if (LSaida <> '') and (LSaida <> '-') then
          LMsg := LMsg + '*Saída Viagem: ' + LSaida + '*' + sLineBreak;
        if (LFim <> '') and (LFim <> '-') then
          LMsg := LMsg + 'Fim Viagem: `' + LFim + '`' + sLineBreak;
        if (LPartida <> '') and (LPartida <> '-') then
          LMsg := LMsg + '📍 Partida: ' + LPartida + sLineBreak;
        if (LRetorno <> '') and (LRetorno <> '-') then
          LMsg := LMsg + '🔄 Retorno: ' + LRetorno + sLineBreak;
        LMsg := LMsg + SEPARADOR + sLineBreak;
      end;
      ADataSetEscala.Next;
    end;
  finally
    if (vBM <> nil) and ADataSetEscala.BookmarkValid(vBM) then
      ADataSetEscala.GotoBookmark(vBM);
    ADataSetEscala.FreeBookmark(vBM);
  end;

  LMsg := LMsg + '_Gerado pelo Gerenciador de Escalas - SIC_';

  LUrl := 'https://web.whatsapp.com/send?phone=' + LNumeroLimpo +
          '&text=' + TNetEncoding.URL.Encode(LMsg);
  LParametros := '--profile-directory="Default" --ignore-profile-directory-if-not-exists --app=' + LUrl;

  ShellExecute(0, 'open', PChar(CHROME_PROXY), PChar(LParametros), nil, SW_SHOWNORMAL);

  Sleep(12000);
  keybd_event(VK_RETURN, 0, 0, 0);
  keybd_event(VK_RETURN, 0, KEYEVENTF_KEYUP, 0);
end;

class procedure TAutomacaoSIC.EnviarEscalasEmLote(
  ADataEscala: TDate;
  ADataSetFuncionarios: TDataSet;
  ADataSetItinerario: TDataSet
);
var
  LChaveFun: Integer;
  LNomeOperador: string;
  LWhatsApp: string;
  LTempoPausa: Integer;
begin
  if (ADataSetFuncionarios = nil) or ADataSetFuncionarios.IsEmpty then
    Exit;
  if ADataSetItinerario = nil then
    Exit;

  Randomize;
  try
    ADataSetFuncionarios.First;
    while not ADataSetFuncionarios.Eof do
    begin
      LChaveFun     := ADataSetFuncionarios.FieldByName('CHAVE_FUN').AsInteger;
      LNomeOperador := ADataSetFuncionarios.FieldByName('NOME').AsString;
      LWhatsApp     := Trim(ADataSetFuncionarios.FieldByName('WHATSAPP').AsString);

      if LWhatsApp <> '' then
      begin
        ADataSetItinerario.Filtered := False;
        ADataSetItinerario.Filter   := 'CHAVE_FUN = ' + IntToStr(LChaveFun);
        ADataSetItinerario.Filtered := True;

        if not ADataSetItinerario.IsEmpty then
        begin
          EnviarEscalaOperador(LWhatsApp, LNomeOperador, ADataEscala, ADataSetItinerario);
          LTempoPausa := 8000 + Random(7000);
          Sleep(LTempoPausa);
        end;
      end;
      ADataSetFuncionarios.Next;
    end;
  finally
    ADataSetItinerario.Filtered := False;
  end;
end;

end.

