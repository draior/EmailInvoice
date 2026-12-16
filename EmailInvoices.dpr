program EmailInvoices;

uses
  Forms,
  EmailInvoiceUnit in 'EmailInvoiceUnit.pas';

{$R *.RES}

begin
  Application.Initialize;
  EmailInvoiceUnit.SendPdfInvoice();
  //Application.CreateForm(TForm1, Form1);
  Application.Run;
end.
