unit BEReport;

interface

uses
  Windows, SysUtils, Forms, Dialogs, db, ToolWin, DBClient, ImgList,
  ExtCtrls, Classes, Controls, ComCtrls, StdCtrls, Mask, Menus, ppViewr,
  ppComm, ppProd, ppClass, ppReport, ppBands, ppRelatv, ppCache, ppDBBDE,
  ActnList, ppEndUsr, ppTypes, ppPrnabl, ppCtrls, ppVar, ppModule, daDatMod,
  ppSubRpt, ppArchiv, Buttons, XPMenu, Graphics, MConnect, Variants,
  System.Actions, ppDesignLayer, ppParameter;

const
   cPipelinesCount = 5;

type
  TfBEPrint = class(TForm)
    sbList: TStatusBar;
    ilList: TImageList;
    pmList: TPopupMenu;
    N1: TMenuItem;
    N3: TMenuItem;
    N4: TMenuItem;
    N5: TMenuItem;
    N6: TMenuItem;
    N7: TMenuItem;
    N8: TMenuItem;
    N9: TMenuItem;
    N10: TMenuItem;
    N11: TMenuItem;
    N12: TMenuItem;
    N13: TMenuItem;
    CoolBar1: TCoolBar;
    tbList: TToolBar;
    tbPrint: TToolButton;
    ToolButton9: TToolButton;
    ToolButton10: TToolButton;
    ToolButton11: TToolButton;
    ToolButton12: TToolButton;
    tbarPage: TToolBar;
    eZoomPercent: TMaskEdit;
    ToolButton2: TToolButton;
    tbZoom: TToolButton;
    alMain: TActionList;
    acClose: TAction;
    acFirstPage: TAction;
    acPriorPage: TAction;
    acNextPage: TAction;
    acLastPage: TAction;
    acZoomWholePage: TAction;
    ToolButton13: TToolButton;
    acPrint: TAction;
    pmZoom: TPopupMenu;
    miZoomWholePage: TMenuItem;
    miZoomPageWidth: TMenuItem;
    miZoom100Percent: TMenuItem;
    Designer: TppDesigner;
    Report: TppReport;
    ppHeaderBand1: TppHeaderBand;
    ppDetailBand1: TppDetailBand;
    ppFooterBand1: TppFooterBand;
    AddMenu: TMainMenu;
    miTables: TMenuItem;
    miSelectTables: TMenuItem;
    ToolButton4: TToolButton;
    tbClose: TToolButton;
    acZoomPageWidth: TAction;
    acZoom100Percent: TAction;
    pDocumentName: TPanel;
    RepViewer: TppViewer;
    pmPrint: TPopupMenu;
    miPrint: TMenuItem;
    miMatrixPrint: TMenuItem;
    acMatrixPrint: TAction;
    repArchive: TppArchiveReader;
    pFormCaption: TPanel;
    iFormImage: TImage;
    XPMenu: TXPMenu;
    tbarZoom: TToolBar;
    ePageNo: TMaskEdit;
    procedure RepViewerPageChange(Sender: TObject);
    procedure RepViewerStatusChange(Sender: TObject);
    procedure RepViewerPrintStateChange(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure acCloseExecute(Sender: TObject);
    procedure acPrintExecute(Sender: TObject);
    procedure ePageNoKeyPress(Sender: TObject; var Key: Char);
    procedure eZoomPercentKeyPress(Sender: TObject; var Key: Char);
    procedure acFirstPageExecute(Sender: TObject);
    procedure acPriorPageExecute(Sender: TObject);
    procedure acNextPageExecute(Sender: TObject);
    procedure acLastPageExecute(Sender: TObject);
    procedure acZoomWholePageExecute(Sender: TObject);
    procedure acZoomPageWidthExecute(Sender: TObject);
    procedure acZoom100PercentExecute(Sender: TObject);
    procedure tbZoomClick(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure VariableCalc(Sender: TObject; var Value: Variant);
  private
    { Private declarations }
    Prms : OleVariant;
    ArchiveCreated: Boolean;
    procedure GetPipelines;
    procedure DestroyPipelines;
    function CreateArchive: Boolean;
    procedure CompressArchiveFile;
    procedure DeCompressArchiveFile;
  public
    { Public declarations }
    DesignReport: Integer;
    MakeArchiveFile: Boolean;
    AddParams: OleVariant;

    Pipelines: array [1..cPipelinesCount] of TppBDEPipeline;
    DataSources: array [1..cPipelinesCount] of TDataSource;
    CustomDataSets: array of TClientDataSet;

    procedure ShowFormDesigner; //: TModalResult;
    procedure LoadReportStreamEvent(Sender: TObject; Stream: TStream);
    procedure SaveReportStreamEvent(Sender: TObject; Stream: TStream);
    procedure BuildCdsSQL(ServerData: TDispatchConnection; SQLs, ID: String; TotalVat: Double);
    function CreateCDS(ServerData: TDispatchConnection; ProvName: String): TClientDataSet;
    procedure ShowForm(RtmFN, InvoiceFileName: String);
    function ShowFormArchive: TModalResult;
  end;

  TDSInfo = array [1..cPipelinesCount] of String[64];
  
var
  fBEPrint: TfBEPrint;
  DSInfo: TDSInfo;

implementation

uses
  //SelectRepTables, UDM, FormConstants, DataModule
  Utilities, CommonUtilities,
  Mess, SysUnit, ULogUtils;

{$R *.DFM}

procedure TfBEPrint.FormCreate(Sender: TObject);
begin
  LoadFormPosition(Self);
  DesignReport := 0;

  repViewer.GotoPage(1);
  with Report.Template do begin
    Format := ftBinary; {ftASCII;}
    Offset := SizeOf(DSInfo);
    OnLoadStart := LoadReportStreamEvent;
    OnSaveEnd := SaveReportStreamEvent;
  end;

  ArchiveCreated := False;

  Caption := ClientVersion;
end;

procedure TfBEPrint.RepViewerPageChange(Sender: TObject);
begin
  ePageNo.Text := IntToStr(repViewer.AbsolutePageNo);
  eZoomPercent.Text := IntToStr(repViewer.CalculatedZoom);
end;

procedure TfBEPrint.RepViewerStatusChange(Sender: TObject);
begin
  sbList.SimpleText := repViewer.Status;
end;

procedure TfBEPrint.RepViewerPrintStateChange(Sender: TObject);
var lPosition: TPoint;
begin
  if repViewer.Busy then begin
    ePageNo.Enabled := False;
    eZoomPercent.Enabled := False;
    tbList.Cursor := crHourGlass;
    tbarPage.Cursor := crHourGlass;
    tbarZoom.Cursor := crHourGlass;
    pDocumentName.Cursor := crHourGlass;
    repViewer.Cursor := crHourGlass;
    sbList.Cursor := crHourGlass;
  end
  else begin
    ePageNo.Enabled := True;
    eZoomPercent.Enabled := True;
    tbList.Cursor := crDefault;
    tbarPage.Cursor := crDefault;
    tbarZoom.Cursor := crDefault;
    pDocumentName.Cursor := crDefault;
    repViewer.Cursor := crDefault;
    sbList.Cursor := crDefault;
  end;
  GetCursorPos(lPosition);
  SetCursorPos(lPosition.X, lPosition.Y);
end;

procedure TfBEPrint.acCloseExecute(Sender: TObject);
begin
  Close;
end;

function TfBEPrint.CreateArchive: Boolean;
begin
  with Report do
  try
    AllowPrintToArchive := True;

    DeviceType := 'ArchiveFile';
    ShowPrintDialog := False;
    ShowCancelDialog := False;
    ArchiveFileName := ExtractFilePath(Application.ExeName) + 'prnTemp.arh';
    Print;
    Result := FileExists(ArchiveFileName);
    CompressArchiveFile;

    DeleteFile(ArchiveFileName);
  finally
    AllowPrintToArchive := False;
    DeviceType := 'Screen';      
    ArchiveFileName := '';
    PrintToDevices;
    ShowPrintDialog := True;
    ShowCancelDialog := True;
  end;
end;

procedure TfBEPrint.acPrintExecute(Sender: TObject);
begin
  repViewer.Print;

  if MakeArchiveFile then
    ArchiveCreated := CreateArchive;
end;

procedure TfBEPrint.ePageNoKeyPress(Sender: TObject; var Key: Char);
begin
  if Key = #13 then repViewer.GotoPage(StrToIntDef(ePageNo.Text, 1));
end;

procedure TfBEPrint.eZoomPercentKeyPress(Sender: TObject; var Key: Char);
begin
  if Key = #13 then begin
    repViewer.ZoomPercentage := StrToIntDef(eZoomPercent.Text, 100);
    eZoomPercent.Text := IntToStr(repViewer.CalculatedZoom);
  end;
end;

procedure TfBEPrint.acFirstPageExecute(Sender: TObject);
begin
  repViewer.FirstPage;
end;

procedure TfBEPrint.acPriorPageExecute(Sender: TObject);
begin
  repViewer.PriorPage;
end;

procedure TfBEPrint.acNextPageExecute(Sender: TObject);
begin
  repViewer.NextPage;
end;

procedure TfBEPrint.acLastPageExecute(Sender: TObject);
begin
  repViewer.LastPage;
end;

procedure TfBEPrint.acZoomWholePageExecute(Sender: TObject);
begin
  repViewer.ZoomSetting := zsWholePage;
  eZoomPercent.Text := IntToStr(repViewer.CalculatedZoom);
end;

procedure TfBEPrint.acZoomPageWidthExecute(Sender: TObject);
begin
  repViewer.ZoomSetting := zsPageWidth;
  eZoomPercent.Text := IntToStr(repViewer.CalculatedZoom);
end;

procedure TfBEPrint.acZoom100PercentExecute(Sender: TObject);
begin
  repViewer.ZoomSetting := zs100Percent;
  eZoomPercent.Text := IntToStr(repViewer.CalculatedZoom);
end;

procedure TfBEPrint.ShowFormDesigner; //: TModalResult;
begin
end;

procedure TfBEPrint.ShowForm(RtmFN, InvoiceFileName: String);
var
  S, ComponentName, SysQueryListName, SearchFieldName, PipelineName, SearchFieldValue, ResultFieldName: String;
  i, j, VarType, SFVType, SQLID: Integer;
  StrL: TStringList;

  function GetFirstParam(var S: String) : String;
  begin
    Result := System.Copy(S, 1, Pos(';', S) - 1);
    System.Delete(S, 1, Pos(';', S));
    S := Trim(S);
  end;

begin
  if RtmFN <> '' then
    if FileExists(RtmFN) then begin
      Report.Template.FileName := RtmFN;
      Report.Template.LoadFromFile;

      //TEST WITH VARIABLES
      //LOADING PRMS ARRAY
      StrL := nil;
      try
        StrL := TStringList.Create;
        if FileExists(ChangeFileExt(RtmFN, '.prm')) then
          StrL.LoadFromFile(ChangeFileExt(RtmFN, '.prm'));

        Prms := VarArrayCreate([0, 0], varVariant);
        j := 0;
        for i := 0 to StrL.Count - 1 do begin
          S := StrL[i];
          if S[1] <> '*' then begin
            ComponentName := GetFirstParam(S);
            VarType := StrToInt(GetFirstParam(S));
            SysQueryListName := GetFirstParam(S);
            SearchFieldName := GetFirstParam(S);
            SFVType := StrToInt(GetFirstParam(S));
            PipelineName := GetFirstParam(S);
            SearchFieldValue := GetFirstParam(S);
            ResultFieldName := GetFirstParam(S);
            SQLID := StrToInt(GetFirstParam(S));

            VarArrayRedim(Prms, VarArrayHighBound(Prms, 1) + 1);
            Prms[j] := VarArrayOf([ComponentName, VarType, SysQueryListName, SearchFieldName,
                                   SFVType, PipelineName, SearchFieldValue, ResultFieldName, SQLID{, ParamsType, ParamsStr}]);
            Inc(j);
          end;
        end;
      finally
        FreeAndNil(StrL);
      end;

      Application.ProcessMessages;

      for i := 0 to Self.ComponentCount - 1 do begin
        if (Self.Components[i] is TppVariable) then begin
          with (Self.Components[i] as TppVariable) do begin
            OnCalc := VariableCalc;
          end;
        end;
      end;
      //TEST

      Application.ProcessMessages;

      Report.AllowPrintToFile := True;
      Report.ShowPrintDialog := False;
      Report.DeviceType := dtPDF;
      Report.TextFileName := InvoiceFileName;
      Report.Print;
    end;
end;

procedure TfBEPrint.DestroyPipelines;
var
  i: Integer;
begin
  for i := cPipelinesCount downto 1 do begin
    if Pipelines[i] <> nil then
      FreeAndNil(Pipelines[i]);
    if DataSources[i] <> nil then
      FreeAndNil(DataSources[i]);
  end;
end;

procedure TfBEPrint.GetPipelines;
var
  i: Integer;
  cdsName: String;
  CDS: TClientDataSet;
begin
  for i := 1 to cPipelinesCount do begin
    if Trim(DSInfo[i]) <> '' then begin
      cdsName := 'cds' + DSInfo[i];
      case DesignReport of
        0, 1, 2: CDS := CustomDataSets[i-1];
        else CDS := nil;
      end;

      if CDS <> nil then begin
        Pipelines[i] := TppBDEPipeline.Create(Self);
        DataSources[i] := TDataSource.Create(Self);
        DataSources[i].DataSet := CDS;
        System.Delete(cdsName, Pos('CDS', AnsiUpperCase(cdsName)), 3);
        Pipelines[i].Name := cdsName;
        Pipelines[i].UserName := cdsName;
        Pipelines[i].DataSource := DataSources[i];
        if (i = 1) and (Trim(DSInfo[2]) <> '') then begin
          Pipelines[i].RangeBegin := rbCurrentRecord;
          Pipelines[i].RangeEnd := reCurrentRecord;
        end
        else begin
          Pipelines[i].RangeBegin := rbFirstRecord;
          Pipelines[i].RangeEnd := reLastRecord;
        end;
      end;
    end;
  end;
end;

procedure TfBEPrint.LoadReportStreamEvent(Sender: TObject; Stream: TStream);
begin
  DestroyPipelines;
  {read string stored in template header }
  Stream.Seek(0, soFromBeginning);
  Stream.Read(DSInfo, SizeOf(TDSInfo));
  GetPipelines;
  Report.Template.Offset := SizeOf(TDSInfo);
end;

procedure TfBEPrint.SaveReportStreamEvent(Sender: TObject; Stream: TStream);
begin
  {write info to template header}
  Stream.Seek(0, soFromBeginning);
  Stream.Write(DSInfo, SizeOf(TDSInfo));
end;

procedure TfBEPrint.tbZoomClick(Sender: TObject);
begin
  with tbZoom do
    case tbZoom.Tag of
      1 : begin //ZoomWholePage
            acZoomWholePage.Execute;
            ImageIndex := 0;
            Tag    := 2;
            Hint   := acZoomPageWidth.Hint;
            miZoomPageWidth.Default := True;
          end;
      2 : begin //ZoomPageWidth
            acZoomPageWidth.Execute;
            ImageIndex := 0;
            Tag := 3;
            Hint := acZoom100Percent.Hint;
            miZoom100Percent.Default := True;
          end;
      3 : begin //Zoom100%
            acZoom100Percent.Execute;
            ImageIndex := 0;
            Tag := 1;
            Hint := acZoomWholePage.Hint;
            miZoomWholePage.Default := True;
          end;
    end;
end;

procedure TfBEPrint.FormDestroy(Sender: TObject);
begin
  DestroyPipelines;
  SaveFormPosition(Self);
end;

procedure TfBEPrint.VariableCalc(Sender: TObject; var Value: Variant);
var
  i, j: integer;
  Found: Boolean;
  SV: String;
  P: OleVariant;
begin
  Found := False;

  // Calcs the Variables
  with (Sender as TppVariable) do
  try
    Visible := True;
    //ComponentName, VarType, SysQueryListName, SearchFieldName,
    //SFVType, PipelineName, SearchFieldValue, ResultFieldName
    if (not VarIsNull(AddParams)) and (not VarIsEmpty(AddParams)) then 
      for i := 0 to VarArrayHighBound(AddParams, 1) - 1 do begin
        if VarToStr(AddParams[i][0]) = UserName then begin
          Value := AddParams[i][1];
          Found := True;
        end;
      end;

    if (not Found) then begin
      for i := 0 to VarArrayHighBound(Prms, 1) - 1 do begin
        if VarToStr(Prms[i][0]) = UserName then begin
          if Prms[i][1] = 0 then begin//Const
            Value := VarToStr(Prms[i][2]);
            Found := True;
          end
          else begin
            if (Prms[i][4] = 0) then
              SV := VarToStr(Prms[i][6])
            else begin
             for j := 1 to cPipelinesCount do
               if (Pipelines[j] <> nil) and (AnsiUpperCase(Pipelines[j].Name) = AnsiUpperCase(VarToStr(Prms[i][5]))) then begin
                 SV := VarToStr(Pipelines[j].DataSource.DataSet.FieldByName(VarToStr(Prms[i][6])).Value);
                 Break;
               end;
            end;

            {TODO
            if (Trim(SV) <> '') and (DM.ServerData.AppServer.GetValueEx(Prms[i][8], VarToStr(Prms[i][2]), VarToStr(Prms[i][3]), VarArrayOf([SV]),
            VarToStr(Prms[i][7]), P, '', null, True) = 1) then begin
              Value := P;
              Found := True;
            end; }
          end; //else
        end; //if
      end; //for
    end; //if

    if not Found then
      Abort;
  except
    Visible := False;
  end; //with
end;

function TfBEPrint.ShowFormArchive: TModalResult;
begin
  DecompressArchiveFile;
  DeleteFile(ExtractFilePath(Application.ExeName) + 'prnTemp.cab');
  repArchive.ArchiveFileName := ExtractFilePath(Application.ExeName) + 'prnTemp.arh';
  repViewer.Report := repArchive;
  repArchive.PrintToDevices;
  Result := ShowModal;
  DeleteFile(ExtractFilePath(Application.ExeName) + 'prnTemp.arh');
end;

procedure TfBEPrint.CompressArchiveFile;
begin

end;

procedure TfBEPrint.DeCompressArchiveFile;
begin
end;

procedure TfBEPrint.BuildCdsSQL(ServerData: TDispatchConnection; SQLs, ID: String; TotalVat: Double);
var
  slSQL: TStringList;
  i: Integer;
  s, _SQL, cdsName: String;
  c: TClientDataSet;
begin
  if Trim(SQLs) = '' then
    Exit;

  slSQL := TStringList.Create;
  try
    slSQL.Text := SQLs;
    s := ServerData.AppServer.PrepareReportBase(slSQL.Count);
    for i := 0 to slSQL.Count - 1 do begin
      _SQL := slSQL[i];
      if Trim(_SQL) = '' then
        Continue;

      cdsName := GetField(s, ';', i+1);
      c := CreateCDS(ServerData, cdsName);
      DSInfo[i+1] := cdsName;
      if (Pos(':ID', _SQL) <> 0) and (ID <> '') then
        _SQL := StringReplace(_SQL, ':ID', ''''+ID+'''', [rfReplaceAll, rfIgnoreCase]);
      //if (Pos(':_SPELLNUMBER', _SQL) <> 0) then
        //_SQL := StringReplace(_SQL, ':_SPELLNUMBER', QuotedStr(SpellNumber(TotalVat)), [rfReplaceAll, rfIgnoreCase]);;
      if c.Active then
        c.Close;
      c.CommandText := _SQL;
      c.Open;
    end;
  except
    on E: Exception do
      MessageDlg(E.Message, mtError, [mbOk], 0);
  end;
  FreeAndNil(slSQL);
end;

function TfBEPrint.CreateCDS(ServerData: TDispatchConnection; ProvName: String): TClientDataSet;
var
  i: Integer;
begin
  i := Length(CustomDataSets);
  SetLength(CustomDataSets, i + 1);
  Result := TClientDataSet.Create(nil);
  Result.RemoteServer := ServerData;
  Result.ProviderName := ProvName;
  Result.Name := 'cds'+ProvName;
  Result.Tag := 10;
  CustomDataSets[i] := Result;
end;

end.
