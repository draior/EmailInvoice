unit BaseEntityPrint;

interface

uses
  Windows, Messages, SysUtils, Classes, Graphics, Controls, Forms, Dialogs,
  Grids, DBGrids, ImgList, Db, ComCtrls, ToolWin, ExtCtrls, DBCtrls, StdCtrls,
  Mask, Buttons, Menus, DBClient, ppViewr, ppReport, ppPrnabl, ppCtrls, ppBands,
  ppRelatv, ppCache, ppVar, ppModule, daDatMod, ppDB, ppDBPipe, ppDBBDE, ppStrtch,
  ppSubRpt, DBTables, ppMemo, ppRegion, ppEndUsr, ppTmplat, ppTypes, contnrs,
  ExtDlgs, jpeg, ppDsgnDB, ppClass, ppComm, ppProd, XPMenu, RzLaunch, ppArchiv,
  ppParameter, ppDesignLayer, System.Actions, Vcl.ActnList;

const cArrayElementsCount = 5;

type
  TfBaseEntityPrint = class(TForm)
    sbList: TStatusBar;
    tbList: TToolBar;
    tbPrint: TToolButton;
    ToolButton3: TToolButton;
    tbFirst: TToolButton;
    tbPrevious: TToolButton;
    tbNext: TToolButton;
    tbLast: TToolButton;
    ToolButton1: TToolButton;
    tbZoomWhole: TToolButton;
    tbZoomPage: TToolButton;
    ToolButton5: TToolButton;
    tbClose: TToolButton;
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
    repViewer: TppViewer;
    ePage: TMaskEdit;
    eZoom: TMaskEdit;
    tbZoomNormal: TToolButton;
    repList: TppReport;
    ppTitleBand2: TppTitleBand;
    pTitle: TppLabel;
    ppHeaderBand3: TppHeaderBand;
    ppShape4: TppShape;
    ppSystemTime: TppSystemVariable;
    ppLabel13: TppLabel;
    ppDetailBand3: TppDetailBand;
    ppFooterBand3: TppFooterBand;
    ppLabel15: TppLabel;
    pSystemPage: TppSystemVariable;
    pPage: TppLabel;
    ppLabel17: TppLabel;
    pSystemPageCount: TppSystemVariable;
    ppLine2: TppLine;
    pUserName: TppVariable;
    AddMenu: TMainMenu;
    Tables1: TMenuItem;
    miSelectTables1: TMenuItem;
    pList: TPanel;
    sdPicture: TSavePictureDialog;
    tbDesigner: TToolButton;
    ToolButton4: TToolButton;
    ppBDEPipeline1: TppBDEPipeline;
    procedure tbPrintClick(Sender: TObject);
    procedure tbFirstClick(Sender: TObject);
    procedure tbPreviousClick(Sender: TObject);
    procedure tbNextClick(Sender: TObject);
    procedure tbLastClick(Sender: TObject);
    procedure ePageKeyPress(Sender: TObject; var Key: Char);
    procedure tbZoomWholeClick(Sender: TObject);
    procedure tbZoomPageClick(Sender: TObject);
    procedure tbZoomNormalClick(Sender: TObject);
    procedure tbCloseClick(Sender: TObject);
    procedure eZoomKeyPress(Sender: TObject; var Key: Char);
    procedure repViewerPageChange(Sender: TObject);
    procedure repViewerStatusChange(Sender: TObject);
    procedure repViewerPrintStateChange(Sender: TObject);
    procedure rvUserNameCalc(Sender: TObject; var Value: Variant);
    procedure FormCreate(Sender: TObject);
    procedure FormShow(Sender: TObject);
    procedure FormDestroy(Sender: TObject);
    procedure tbToBmpClick(Sender: TObject);
    procedure tbToJpegClick(Sender: TObject);
    procedure repListPrintDialogCreate(Sender: TObject);
  private
    { Private declarations }
    PipeLines:   array [1..cArrayElementsCount] of TppBDEPipeLine;
    DataSources: array [1..cArrayElementsCount] of TDataSource;
    prTradeMark : TppLabel;
    procedure GetPipeLines;
    procedure DestroyPipeLines;
    procedure AddKamiTM;
  public
    { Public declarations }
    pbl_bolNewSql: Boolean;
    DesignReport: Integer;
    function ShowFormDesigner: TModalResult;
    function ShowForm(FileName: String; DirectPrint: Boolean=False): TModalResult;
    procedure ShowFormAndPrint(FileName: String);
    procedure LoadReportStreamEvent(Sender: TObject; Stream: TStream);
    procedure SaveReportStreamEvent(Sender: TObject; Stream: TStream);
  end;

  TDSInfo = array [1..cArrayElementsCount] of string[64];

var
  fBaseEntityPrint: TfBaseEntityPrint;
  DSInfo: TDSInfo;
  
implementation

uses
  Utilities, //FormConstants, RegistryKeys,
  ULogUtils, Mess, ppPDlg, ppPrintr;

{$R *.DFM}

procedure TfBaseEntityPrint.FormCreate(Sender: TObject);
begin
  try
    repViewer.FirstPage;
    with repList.Template do begin
      Format := ftBinary;
      Offset := SizeOf(DSInfo);
      OnLoadStart := LoadReportStreamEvent;
      OnSaveEnd := SavereportStreamEvent;
    end;//with
    pbl_bolNewSql := False;
    repList.PrintToDevices;
    prTradeMark := nil;
  except
    on E: Exception do
      WriteToLog(E.Message, 'BASEENTITYPRINT.FormCreate', '', '');
  end;
end;

procedure TfBaseEntityPrint.tbPrintClick(Sender: TObject);
begin
  AddKamiTM;
  repViewer.Print;
end;

procedure TfBaseEntityPrint.tbFirstClick(Sender: TObject);
begin
  repViewer.FirstPage;
end;

procedure TfBaseEntityPrint.tbPreviousClick(Sender: TObject);
begin
  repViewer.PriorPage;
end;

procedure TfBaseEntityPrint.tbNextClick(Sender: TObject);
begin
  repViewer.NextPage;
end;

procedure TfBaseEntityPrint.tbLastClick(Sender: TObject);
begin
  repViewer.LastPage;
end;

procedure TfBaseEntityPrint.ePageKeyPress(Sender: TObject; var Key: Char);
begin
  if Key = #13 then repViewer.GotoPage(StrToIntDef(ePage.Text, 1));
end;

procedure TfBaseEntityPrint.tbZoomWholeClick(Sender: TObject);
begin
  repViewer.ZoomSetting := zsWholePage;
  eZoom.Text := IntToStr(repViewer.CalculatedZoom);
end;

procedure TfBaseEntityPrint.tbZoomPageClick(Sender: TObject);
begin
  repViewer.ZoomSetting := zsPageWidth;
  eZoom.Text := IntToStr(repViewer.CalculatedZoom);
end;

procedure TfBaseEntityPrint.tbZoomNormalClick(Sender: TObject);
begin
  repViewer.ZoomSetting := zs100Percent;
  eZoom.Text := IntToStr(repViewer.CalculatedZoom);
end;

procedure TfBaseEntityPrint.eZoomKeyPress(Sender: TObject; var Key: Char);
begin
  if Key = #13 then begin
    repViewer.ZoomPercentage := StrToIntDef(eZoom.Text, 100);
    tbZoomWhole.Down := False;
    tbZoomPage.Down := False;
    tbZoomNormal.Down := False;
    eZoom.Text := IntToStr(repViewer.CalculatedZoom);
  end;
end;

procedure TfBaseEntityPrint.tbCloseClick(Sender: TObject);
begin
  Close;
end;

procedure TfBaseEntityPrint.repViewerPageChange(Sender: TObject);
begin
  ePage.Text := IntToStr(repViewer.AbsolutePageNo);
  eZoom.Text := IntToStr(repViewer.CalculatedZoom);
end;

procedure TfBaseEntityPrint.repViewerStatusChange(Sender: TObject);
begin
  sbList.SimpleText := repViewer.Status;
end;

procedure TfBaseEntityPrint.repViewerPrintStateChange(Sender: TObject);
var lPosition: TPoint;
begin
  if repViewer.Busy then begin
    ePage.Enabled := False;
    eZoom.Enabled := False;
    tbList.Cursor := crHourGlass;
    pList.Cursor := crHourGlass;
    repViewer.Cursor := crHourGlass;
    sbList.Cursor := crHourGlass;
  end
  else begin
    ePage.Enabled := True;
    eZoom.Enabled := True;
    tbList.Cursor := crDefault;
    pList.Cursor := crDefault;
    repViewer.Cursor := crDefault;
    sbList.Cursor := crDefault;
  end;
  GetCursorPos(lPosition);
  SetCursorPos(lPosition.X, lPosition.Y);
end;

procedure TfBaseEntityPrint.rvUserNameCalc(Sender: TObject; var Value: Variant);
begin
  Value := 'CurrentUserNaame'; //TODO DM.CurrentUserName;
end;

procedure TfBaseEntityPrint.FormShow(Sender: TObject);
begin
  Screen.Cursor := crDefault;
end;

procedure TfBaseEntityPrint.FormDestroy(Sender: TObject);
begin
  DestroyPipeLines;
end;

procedure TfBaseEntityPrint.DestroyPipeLines;
var
  i: Integer;
begin
  for i := cArrayElementsCount downto 1 do begin
    if Pipelines[i] <> nil then begin
      Pipelines[i].Free;
      PipeLines[i] := nil;
    end;
    if DataSources[i] <> nil then begin
      DataSources[i].Free;
      DataSources[i] := nil;
    end;
  end;//for
end;

procedure TfBaseEntityPrint.GetPipeLines;
var
  i: Integer;
  cdsName: String;
  CDS: TClientDataSet;
begin
  for i := 1 to cArrayElementsCount do begin
    cdsName := 'cds' + DSInfo[i];
    if Trim(cdsName) <> '' then begin //DRAGO 2 reda SD i PD da se otpechatvat taka kakto sa sortirani 14.03.2005
      ShowMessage('TODO: ' + cdsName);
      CDS := nil; //DM.GetCDSByName(cdsName);
      if CDS <> nil then begin
        Pipelines[i]   := TppBDEPipeline.Create(Self);
        DataSources[i] := TDataSource.Create(Self);
        DataSources[i].DataSet  := CDS;
        Pipelines[i].Name       := DSInfo[i];
        Pipelines[i].UserName   := DSInfo[i];
        Pipelines[i].DataSource := DataSources[i];
        if (i = 1) and (Trim(DSInfo[2]) <> '') then begin
          Pipelines[i].RangeBegin := rbCurrentRecord;
          Pipelines[i].RangeEnd   := reCurrentRecord;
        end
        else begin
          Pipelines[i].RangeBegin := rbFirstRecord;
          Pipelines[i].RangeEnd   := reLastRecord;
        end;
      end;
    end;
  end;
end;

procedure TfBaseEntityPrint.LoadReportStreamEvent(Sender: TObject;
  Stream: TStream);
begin
  DestroyPipelines;
  {read string stored in template header }
  Stream.Seek(0, soFromBeginning);
  Stream.Read(DSInfo, SizeOf(TDSInfo));
  GetPipelines;
  repList.Template.Offset := SizeOf(TDSInfo);
end;

procedure TfBaseEntityPrint.SaveReportStreamEvent(Sender: TObject;
  Stream: TStream);
begin
  {write info to template header}
  Stream.Seek(0, soFromBeginning);
  Stream.Write(DSInfo, SizeOf(TDSInfo));
end;

function TfBaseEntityPrint.ShowForm(FileName: String; DirectPrint: Boolean=False): TModalResult;
begin
  if FileName <> '' then begin
    if FileExists(FileName) then begin
      repList.Template.FileName := FileName;
      repList.Template.LoadFromFile;
      repList.PrintToDevices;
      {$IFDEF BV}
      Result := mrNone;
      if DirectPrint then begin
        repList.OnPrintDialogCreate := repListPrintDialogCreate;
        try
          tbPrintClick(tbPrint);
        finally
          repList.OnPrintDialogCreate := nil;
        end;
        Exit;
      end;
      {$ENDIF}
    end //if FileExist
    else MessageDlg(Format(err_FileNotFound, [FileName]), mtError, [mbOK], HelpContext);
  end;  
  Result := ShowModal;
end;

function TfBaseEntityPrint.ShowFormDesigner: TModalResult;
begin
  Result := ShowModal;
end;

procedure TfBaseEntityPrint.tbToBmpClick(Sender: TObject);
var
  lcSourcePath: String;
  lcPrintBmp: TBitmap;
begin
  if sdPicture.Execute then begin
    lcSourcePath := sdPicture.FileName;
    lcPrintBmp := TBitmap.Create;
    try
      lcPrintBmp.Canvas.Assign( repList.Printer.Canvas );
      lcPrintBmp.SaveToFile( lcSourcePath );
    finally
      lcPrintBmp.Free;
    end;
  end;
end;

procedure TfBaseEntityPrint.tbToJpegClick(Sender: TObject);
var
  lcSourcePath: String;
  lcBitmap: TBitmap;
  lcJpegImg: TJpegImage;
begin
 if sdPicture.Execute then begin
    lcSourcePath := sdPicture.FileName;
    lcBitmap := TBitmap.Create;
    try
      lcBitmap.Canvas.Assign( repList.Printer.Canvas );
      lcJpegImg := TJpegImage.Create;
      try
        lcJpegImg.Assign( lcBitmap );
        lcJpegImg.SaveToFile( lcSourcePath );
      finally
        lcJpegImg.Free;
      end;
    finally
      lcBitmap.Free;
    end;
  end;
end;

procedure TfBaseEntityPrint.AddKamiTM;
var
  i: Integer;
  lcTop, lcHeight: Single;
begin
  lcTop := 0;
  lcHeight := 0;

  if ppFooterBand3 = nil then begin
    ppFooterBand3 := TppFooterBand.Create(Self);
    ppFooterBand3.Report  := repList;
    ppFooterBand3.Height  := 6.35;
    ppFooterBand3.Visible := TRUE;

    if ppLine2 = nil then begin
      ppLine2 := TppLine.Create(Self);
      ppLine2.Band    := ppFooterBand3;
      ppLine2.Top     := 0;
      ppLine2.Left    := 0;
      ppLine2.Width   := repList.PrinterSetup.PaperWidth;
      ppLine2.Height  := 2;
      ppLine2.Visible := TRUE;
    end;
  end;

  if not ppFooterBand3.Visible then begin //if FOOTER isn't Visible
    if pPage            <> nil then pPage.Visible            := FALSE;
    if pUserName        <> nil then pUserName.Visible        := FALSE;
    if ppLabel15        <> nil then ppLabel15.Visible        := FALSE;
    if ppLabel17        <> nil then ppLabel17.Visible        := FALSE;
    if pSystemPage      <> nil then pSystemPage.Visible      := FALSE;
    if pSystemPageCount <> nil then pSystemPageCount.Visible := FALSE;

    ppFooterBand3.Visible := TRUE;
  end
  else begin //if FOOTER is Visible
    if pPage            <> nil then pPage.Visible            := TRUE;
    if pUserName        <> nil then pUserName.Visible        := TRUE;
    if ppLabel15        <> nil then ppLabel15.visible        := TRUE;
    if ppLabel17        <> nil then ppLabel17.Visible        := TRUE;
    if pSystemPage      <> nil then pSystempage.Visible      := TRUE;
    if pSystemPageCount <> nil then pSystemPageCount.Visible := TRUE;

    for i := 0 to ppFooterBand3.ObjectCount - 1 do
      if ppFooterBand3.Objects[i].Top >= lcTop then begin
        lcTop := ppFooterBand3.Objects[i].Top;
        if ppFooterBand3.Objects[i].Height > lcHeight then
          lcHeight := ppFooterBand3.Objects[i].Height;
      end;
  end;

  if prTradeMark = nil then begin
    prTradeMark := TppLabel.Create(Self);
    prTradeMark.Band     := ppFooterBand3;
    prTradeMark.Caption  := 'Printed by KAMI SL, a product of Enicomp Ltd.';
    prTradeMark.Left     := 1.588;
    prTradeMark.Top      := 1.058 + lcTop + lcHeight;
    prTradeMark.Visible  := TRUE;
  end;

  ppFooterBand3.PrintOnFirstPage := TRUE;
  ppFooterBand3.PrintOnLastPage  := TRUE;
end;

procedure TfBaseEntityPrint.ShowFormAndPrint(FileName: string);
var
  i: Integer;
begin
  if (FileName <> '') and FileExists(FileName) then begin
    repList.Template.FileName := FileName;
    repList.Template.LoadFromFile;

    for i := 0 to High( PipeLines ) do
      if Assigned( PipeLines[i] ) and (PipeLines[i].Name = 'TEMPCALC') then
        ShowMessage('TODO 222');
        {if not DM.cdsTempCalc.Active then begin
          MessageDlg( 'Избрана е некоректна форма!', mtError, [mbOk], 0);
          Exit;
        end;}

    repList.PrintToDevices;

    tbPrintClick(tbPrint);
  end//if FileExist
  else
    MessageDlg(Format(err_FileNotFound, [FileName]), mtError, [mbOK], HelpContext);
end;

procedure TfBaseEntityPrint.repListPrintDialogCreate(Sender: TObject);
begin
  if TppReport(Sender).PrintDialog is TppPrintDialog then 
    TppPrintDialog(TppReport(Sender).PrintDialog).Caption := 'Приемо-предавателен протокол.';
end;

end.
