unit EmailInvoiceUnit;

interface

uses
  MConnect, ULogUtils, SysUtils, DBClient, BEReport, ToolsUnit, IdSMTP, IdMessage, IdSSLOpenSSL,
  IdExplicitTLSClientServerBase, IdAttachmentFile, IniFiles, CommonUtilities, Variants;

//TODO SET INTO CONFIG FILE
var
  ReportID: String = '09100714000002';
  ExportFolder: String = 'C:\Temp\';
  EHost: String = 'imap.tea.bg';
  EPort: Integer = 465;
  EUser: String = 'info@profiplus.bg';
  EPass: String = 'R#nJ7H#nZV';
  EFrom: String = 'info@profiplus.bg';
  ESubject: String = 'Нова фактура от ПРОФИ ПЛЮС ООД';
  EBody: String = 'Ф-ра номер: %s от дата: %s';
  ETest: Boolean = False;

const
  InvoiceSelectSQL = 'SELECT ie.id, ie.invoice_id, i.invoicedate, i.invoiceno, i.totalvat, c.name, c.e_mail FROM invoice_email ie, invoice i, client c ' +
     'WHERE ie.invoice_id=i.id AND i.client_id = c.id AND ie.status=1';
     
procedure SendPdfInvoice();

implementation

function ExportPdf(cdsMq: TClientDataSet; ServerData: TDispatchConnection): String;
var
  F: TfBEPrint;
  TotalVat: Double;
  ID, SQLs: String;
begin
  Result := ExportFolder + FormatDateTime('yyyymmdd', cdsMq.FieldByName('INVOICEDATE').AsDateTime) + '_' + cdsMq.FieldByName('INVOICENO').AsString + '.pdf';

  F := TfBEPrint.Create(nil);
  try
    SQLs := ServerData.AppServer.GetFieldValue('SYS_PRINTFORMS', ReportID, 'SQLSTRING');

    TotalVat := 0;
    ID := cdsMq.FieldByName('INVOICE_ID').AsString;
    if cdsMq.FindField('TOTALVAT') <> nil then
      TotalVat := cdsMq.FieldByName('TOTALVAT').AsFloat;

    F.DesignReport := 0;
    F.BuildCdsSQL(ServerData, SQLs, ID, TotalVat);

    F.ShowForm(ExecDir + 'AutoMail.rtm', Result);
  except
    on E: Exception do
      WriteToLog(E.Message, 'ExportPdf');
  end;
  FreeAndNil(F);
end;

function SendEmail(FName, Email, Body: String): Boolean;
var
  SMTP: TIdSMTP;
  Msg: TIdMessage;
  SSL: TIdSSLIOHandlerSocketOpenSSL;
begin
  Result := False;
  SMTP := TIdSMTP.Create(nil);
  Msg := TIdMessage.Create(nil);
  SSL := TIdSSLIOHandlerSocketOpenSSL.Create(nil);
  try
    SMTP.Host := EHost;
    SMTP.Port := EPort;
    SMTP.Username := EUser;
    SMTP.Password := EPass;

    SSL.SSLOptions.Method := sslvTLSv1;
    SSL.SSLOptions.SSLVersions := [sslvTLSv1];

    SMTP.IOHandler := SSL;
    SMTP.UseTLS := utUseExplicitTLS;

    { Add attachment }
    TIdAttachmentFile.Create(
      Msg.MessageParts,
      FName
    );

    Msg.From.Address := EFrom;
    if not ETest then
      Msg.Recipients.Add.Address := Email
    else begin
      Msg.Recipients.Add.Address := 'dragomirior@yahoo.com'; //TODO change with email
      Msg.Recipients.Add.Address := 'jolianmilev@gmail.com'; //TODO change with email
    end;

    Msg.CharSet := 'windows-1251';

    Msg.Body.Clear;
    Msg.Body.Add(Body);
    Msg.Subject := ESubject;

    SMTP.Connect;
    try
      SMTP.Send(Msg);
      Result := True;
    finally
      SMTP.Disconnect;
    end;
  except
    on E: Exception do
      WriteToLog(E.Message, 'SendEmail');
  end;
  FreeAndNil(Msg);
  FreeAndNil(SSL);
  FreeAndNil(SMTP);
end;

procedure SendPdfInvoice();
var
  ServerData: TDispatchConnection;
  cdsMq, cdsMq1: TClientDataSet;
  AStatus, s, InvoicePdf, Body, Descr: String;
  Ini: TMemIniFile;
begin
  try
    s := Encode21('R#nJ7H#nZV');
    Ini := TMemIniFile.Create(ExecDir + 'Config.ini');
    ReportID := Ini.ReadString('Options', 'ReportID', '09100714000002');
    ExportFolder := Ini.ReadString('Options', 'ExportFolder', 'C:\Temp\');
    EHost := Ini.ReadString('Options', 'Host', 'imap.tea.bg');
    EPort := Ini.ReadInteger('Options', 'Port', 465);
    EUser := Ini.ReadString('Options', 'User', 'info@profiplus.bg');
    EPass := Decode21(Ini.ReadString('Options', 'Pass', ''));
    EFrom := Ini.ReadString('Options', 'From', 'info@profiplus.bg');
    ESubject := Ini.ReadString('Options', 'Subject', 'Нова фактура от ПРОФИ ПЛЮС ООД');
    EBody := Ini.ReadString('Options', 'Body', 'Ф-ра номер: %s от дата: %s');
    ETest := Ini.ReadString('Options', 'Test', '0') = '1';

    s := 'Connect to KAMI Server....';
    ServerData := TDCOMConnection.Create(nil);
    ServerData.ServerName := 'ServerX64.mtKAMIx64_SL';

    try
      ServerData.Connected := True;
    except
      on E: Exception do begin
        WriteToLog(E.Message, 'SetupRemoteConnection');
        FreeAndNil(ServerData);
        Exit;
      end;
    end;

    cdsMq := TClientDataSet.Create(nil);
    cdsMq.ProviderName := 'MiscQueryEx';
    cdsMq.RemoteServer := ServerData;

    cdsMq1 := TClientDataSet.Create(nil);
    cdsMq1.ProviderName := 'MiscQuery2';
    cdsMq1.RemoteServer := ServerData;

    s := 'Execute SQL ....';
    cdsMq.CommandText := InvoiceSelectSQL;
    cdsMq.Open;

    WriteToLog('', 'Invoice count: ' +IntToStr(cdsMq.RecordCount));
    if cdsMq.RecordCount > 0 then begin
      cdsMq.First;
      while not cdsMq.Eof do begin
        AStatus := '3';
        Descr := '';
        Sleep(50);
        InvoicePdf := ExportPdf(cdsMq, ServerData);

        Sleep(50);
        Body := Format(EBody, [cdsMq.FieldByName('INVOICENO').AsString, FormatDateTime('dd.mm.yyyy', cdsMq.FieldByName('INVOICEDATE').AsDateTime)]);
        if SendEmail(InvoicePdf, cdsMq.FieldByName('E_MAIL').AsString, Body) then begin
          AStatus := '2' ;
          Descr := FormatDateTime('yyyy-mm-dd hh:nn:ss', Now) + ' ' + cdsMq.FieldByName('E_MAIL').AsString;
        end;

        cdsMq1.CommandText := 'UPDATE invoice_email SET status = ' + AStatus + ', Description = ' + QuotedStr(Descr) +
          ' WHERE ID = ' +  cdsMq.FieldByName('ID').AsString;
        cdsMq1.Execute;

        cdsMq.Next;
      end;
    end;
  except
    on E: Exception do
      WriteToLog(E.Message, 'SendPdfInvoice', s);
  end;
  FreeAndNil(Ini);

  if Assigned(cdsMq) then begin
    if cdsMq.Active then
      cdsMq.Active := False;

    FreeAndNil(cdsMq);
  end;

  if Assigned(cdsMq1) then begin
    if cdsMq1.Active then
      cdsMq1.Active := False;

    FreeAndNil(cdsMq1);
  end;

  if Assigned(ServerData) then begin
    if ServerData.Connected then
      ServerData.Connected := False;

    FreeAndNil(ServerData);
  end;
end;

end.
