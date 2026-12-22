unit Unit1;

{$mode objfpc}{$H+}

interface

uses
  Classes, SysUtils, SQLite3Conn, SQLDB, oracleconnection, odbcconn, Forms,
  Controls, Graphics, Dialogs, StdCtrls, comobj, csvdataset, DB, Variants,FileUtil;

type

  { TForm1 }

  TForm1 = class(TForm)
    CSVDataset1: TCSVDataset;
    ODBCConnection1: TODBCConnection;
    OracleConnection1: TOracleConnection;
    OracleConnection2: TOracleConnection;
    SQLite3Connection1: TSQLite3Connection;
    SQLQuery1: TSQLQuery;
    SQLQuery2: TSQLQuery;
    SQLTransaction1: TSQLTransaction;
    SQLTransaction2: TSQLTransaction;
    procedure FormShow(Sender: TObject);
    procedure proCargaETLResultado();
    procedure proCargaTrenesLlamados();
    procedure proCargaTrenesLlamados_sicall();
    procedure generaCSVs2();
    procedure proLimpiaTablas();
    procedure proCargaEventosDistrito();
    procedure proCargaLocomotorasTrenes();
    procedure proCargaLecturasHistoricas();
    procedure proCargaLocomotoras();
    procedure proCargaConsists();
    procedure proOrdenamientos();
    procedure SendEmail(strDestinatarios, strAsunto, strCuerpo, strAdjunto : String);
  private

  public

  end;

var
  Form1: TForm1;
  Excel: Variant;
  Workbook: Variant;
  Sheet: Variant;
  Table : Variant;

implementation

{$R *.lfm}

{ TForm1 }


procedure TForm1.FormShow(Sender: TObject);
begin
    CopyFile('\\10.10.76.150\Ftp_laboratorio\incoming\bd_tablero_demora_centro.xlsx', ExtractFilePath(ParamStr(0)) + 'files\bd_tablero_demora_centro.xlsx');
    Sleep(2500);
    generaCSVs2();
    proLimpiaTablas();
    proCargaTrenesLlamados_sicall();
    //proCargaTrenesLlamados();
    proCargaEventosDistrito();
    proCargaLocomotorasTrenes();
    proCargaLecturasHistoricas();
    proCargaETLResultado();
    Application.Terminate;
end;

procedure TForm1.proCargaTrenesLlamados();
var
  intContador : Integer;
  strDatos,strSQL,strRespaldoSQL : String;
begin
  OracleConnection1.Connected:=True;
  OracleConnection2.Connected:=True;
//RESPALDO DE CADENAS SQL
  strRespaldoSQL := SQLQuery2.SQL.Text;
  SQLQuery2.SQL.Text := 'SELECT a.num_propuesta,a.corrida tren,a.f_propuesta,a.origen,a.distrito FROM TO_CALL_TRAIN_FXE a where F_PROPUESTA >= SYSDATE -(1/24*120) and not((a.CORRIDA like ''%ITOGD%'' OR a.CORRIDA like ''%IGDTO%'' OR a.CORRIDA like ''%IPNMX%'' OR a.CORRIDA like ''%RMXTO%'' OR a.CORRIDA like ''%DMXPN%'' OR a.CORRIDA like ''%AMXPN%'' OR a.CORRIDA like ''%IIRPN%'') and a.distrito = ''LEO'') and distrito in(''CAM'',''ZAC'',''VIB'',''LEO'') and (a.CORRIDA like ''A%'' OR a.CORRIDA like ''C%'' OR a.CORRIDA like ''2C%'' OR a.CORRIDA like ''XC%'' OR a.CORRIDA like ''D%'' OR a.CORRIDA like ''2D%'' OR a.CORRIDA like ''XD%'' OR a.CORRIDA like ''F%'' OR a.CORRIDA like ''2F%'' OR a.CORRIDA like ''XF%'' OR a.CORRIDA like ''G%'' OR a.CORRIDA like ''2G%'' OR a.CORRIDA like ''XG%'' OR a.CORRIDA like ''I%'' OR a.CORRIDA like ''2I%'' OR a.CORRIDA like ''XI%'' OR a.CORRIDA like ''Q%'' OR a.CORRIDA like ''2Q%'' OR a.CORRIDA like ''XQ%'' OR a.CORRIDA like ''R%'' OR a.CORRIDA like ''2R%'' OR a.CORRIDA like ''XR%'' )';

//******CODIGO PARA INSERTAR EN BLOQUES DE 10000 TUPLAS (BULK)******
  strDatos := '';
  SQLQuery2.Open;
  intContador := 0;
  while not SQLQuery2.Eof do
  begin
  //Variable que controla el volumen de los paquetes, cuando se llega al volumen deseado se ejecuta el paquete y se reinician las variables
  //al finalizar el ciclo se ejecuta el residuo
       if trim(SQLQuery2.FieldByName('TREN').AsString.Trim) = '' then
       begin
          Break;
          SQLQuery2.Next;
       end;

       if intContador = 10000 Then
       begin
            strDatos := 'INSERT ALL ' + strDatos + ' SELECT * FROM dual';
            SQLQuery1.SQL.Text := strDatos;
            SQLQuery1.ExecSQL;
            SQLQuery1.Close;
            SQLQuery1.Clear;
            intContador := 0;
            strDatos := '';
            SQLQuery1.SQL.Text := 'INSERT ALL ';
       end;
       SQLQuery1.SQL.Text := 'INSERT ALL ';

       strSQL := Format('INTO tb_trenes_sicall(tren,fecha_llamado,origen,distrito) VALUES (%s,to_date(%s,''DD/MM/YYYY HH24:MI:SS''),%s,%s) ',
       [quotedstr(SQLQuery2.FieldByName('tren').AsString),
       quotedstr(formatdatetime('dd/mm/yyyy HH:mm:ss',SQLQuery2.FieldByName('f_propuesta').AsDateTime)),
       quotedstr(SQLQuery2.FieldByName('ORIGEN').AsString),
       quotedstr(SQLQuery2.FieldByName('DISTRITO').AsString)]);
       strDatos := strDatos +  strSQL;
       intContador := intContador+1;
       SQLQuery2.Next;
  end;
  strDatos := 'INSERT ALL ' + strDatos + ' SELECT * FROM dual';
  SQLQuery1.SQL.Text := strDatos;
  SQLQuery1.ExecSQL;
  SQLQuery1.Close;
  SQLQuery1.Clear;
  SQLQuery2.Close;
  SQLQuery2.Clear;
  SQLQuery2.SQL.Text := strRespaldoSQL;
  intContador := 0;
  SQLTransaction1.Commit;

//*****************************************************************

  OracleConnection1.Connected:=False;
  OracleConnection2.Connected:=False;
end;

procedure TForm1.proCargaTrenesLlamados_sicall();
var
  intContador : Integer;
  strDatos,strSQL,strRespaldoSQL : String;
begin
  OracleConnection2.UserName:= 'sical2';
  OracleConnection2.Password:= 'sic';
  OracleConnection2.DatabaseName:='SICFXPRO';

  OracleConnection1.Connected:=True;
  OracleConnection2.Connected:=True;
//RESPALDO DE CADENAS SQL
  strRespaldoSQL := SQLQuery2.SQL.Text;
  SQLQuery2.SQL.Text := 'SELECT a.numero num_propuesta, a.tren tren_tag, a.corrida tren, to_char(fecha, ''DD/MM/YYYY'') || '' '' || substr(a.hora, 1, 2) || '':'' || substr(a.hora, 3, 2) f_propuesta, b.origen, CASE WHEN b.distrito = ''ZAC'' THEN ''CAM'' ELSE b.distrito END distrito FROM sct14propuestas a INNER JOIN scc08trenes b ON a.tren = b.n_viaje WHERE a.fecha >= sysdate - 7 AND tipo_tren = ''C'' AND a.descripcion NOT LIKE ''%elevo%'' AND NOT( ( a.corrida LIKE ''%ITOGD%'' OR a.corrida LIKE ''%IGDTO%'' OR a.corrida LIKE ''%IPNMX%'' OR a.corrida LIKE ''%RMXTO%'' OR a.corrida LIKE ''%DMXPN%'' OR a.corrida LIKE ''%AMXPN%'' OR a.corrida LIKE ''%IIRPN%'') AND b.distrito = ''LEO'' ) AND b.distrito IN ( ''CAM'', ''ZAC'', ''VIB'', ''LEO'' ,''YUL'',''BAR'',''TEP'',''MZA'',''PAR'',''BAC'',''MOC'',''EMP'',''NOG'',''PPE'') AND ( a.corrida LIKE ''A%'' OR a.corrida LIKE ''C%'' OR a.corrida LIKE ''2C%'' OR a.corrida LIKE ''XC%'' OR a.corrida LIKE ''D%'' OR a.corrida LIKE ''2D%'' OR a.corrida LIKE ''XD%'' OR a.corrida LIKE ''F%'' OR a.corrida LIKE ''2F%'' OR a.corrida LIKE ''XF%'' OR a.corrida LIKE ''G%'' OR a.corrida LIKE ''2G%'' OR a.corrida LIKE ''XG%'' OR a.corrida LIKE ''I%'' OR a.corrida LIKE ''2I%'' OR a.corrida LIKE ''XI%'' OR a.corrida LIKE ''Q%'' OR a.corrida LIKE ''2Q%'' OR a.corrida LIKE ''XQ%'' OR a.corrida LIKE ''R%'' OR a.corrida LIKE ''2R%'' OR a.corrida LIKE ''XR%'' ) AND a.sta_tus NOT IN ( ''X'' )';

//******CODIGO PARA INSERTAR EN BLOQUES DE 10000 TUPLAS (BULK)******
  strDatos := '';
  SQLQuery2.Open;
  intContador := 0;
  while not SQLQuery2.Eof do
  begin
  //Variable que controla el volumen de los paquetes, cuando se llega al volumen deseado se ejecuta el paquete y se reinician las variables
  //al finalizar el ciclo se ejecuta el residuo
       if trim(SQLQuery2.FieldByName('TREN').AsString.Trim) = '' then
       begin
          Break;
          SQLQuery2.Next;
       end;

       if intContador = 10000 Then
       begin
            strDatos := 'INSERT ALL ' + strDatos + ' SELECT * FROM dual';
            SQLQuery1.SQL.Text := strDatos;
            SQLQuery1.ExecSQL;
            SQLQuery1.Close;
            SQLQuery1.Clear;
            intContador := 0;
            strDatos := '';
            SQLQuery1.SQL.Text := 'INSERT ALL ';
       end;
       SQLQuery1.SQL.Text := 'INSERT ALL ';

       strSQL := Format('INTO tb_trenes_sicall(tren,fecha_llamado,origen,distrito) VALUES (%s,to_date(%s,''DD/MM/YYYY HH24:MI:SS''),%s,%s) ',
       [quotedstr(SQLQuery2.FieldByName('tren').AsString.Trim),
       quotedstr(formatdatetime('dd/mm/yyyy HH:mm:ss',SQLQuery2.FieldByName('f_propuesta').AsDateTime)),
       quotedstr(SQLQuery2.FieldByName('ORIGEN').AsString),
       quotedstr(SQLQuery2.FieldByName('DISTRITO').AsString)]);
       strDatos := strDatos +  strSQL;
       intContador := intContador+1;
       SQLQuery2.Next;
  end;
  strDatos := 'INSERT ALL ' + strDatos + ' SELECT * FROM dual';
  SQLQuery1.SQL.Text := strDatos;
  SQLQuery1.ExecSQL;
  SQLQuery1.Close;
  SQLQuery1.Clear;
  SQLQuery2.Close;
  SQLQuery2.Clear;
  SQLQuery2.SQL.Text := strRespaldoSQL;
  intContador := 0;
  SQLTransaction1.Commit;

//*****************************************************************

  OracleConnection1.Connected:=False;
  OracleConnection2.Connected:=False;
end;

procedure TForm1.generaCSVs2();
var
  ExcelApp, Workbook, Worksheet: OLEVariant;
  FilePath,ExecutablePath : String;
  dia_actual : Integer;
begin
     ExecutablePath := ExtractFilePath(ParamStr(0));
     ExcelApp := CreateOleObject('Excel.Application');
     ExcelApp.DisplayAlerts := False;
     //PRO
     Workbook := ExcelApp.Workbooks.Open(ExtractFilePath(ParamStr(0)) + 'files\bd_tablero_demora_centro.xlsx');
     //DEV
     //Workbook := ExcelApp.Workbooks.Open('C:\origenes_datos_bi\CCO\reporte_locomotoras_por_llegar\trenes_activos_reporte_locomotoras.xlsx');
     //Extrae consist
     Worksheet := Workbook.Worksheets['tb_eventos_distrito'];
     FilePath := ExecutablePath + 'files\tb_eventos_distrito.csv';
     Worksheet.SaveAs(FilePath, 6);
     //Extrae trenes ordenamientos
     Worksheet := Workbook.Worksheets['tb_locomotoras_trenes'];
     FilePath := ExecutablePath + 'files\tb_locomotoras_trenes.csv';
     Worksheet.SaveAs(FilePath, 6);
     //Extrae trenes locomotoras
     Worksheet := Workbook.Worksheets['tb_lecturas_historicas'];
     FilePath := ExecutablePath + 'files\tb_lecturas_historicas.csv';
     Worksheet.SaveAs(FilePath, 6);

     Workbook.Close(False);
     ExcelApp.DisplayAlerts := True;
     ExcelApp.Quit;

     // Liberar recursos
     ExcelApp := Unassigned;
end;

procedure TForm1.proLimpiaTablas();
begin
    OracleConnection1.Connected:=True;
    //respalda la tabla scc0002schedule
    SQLQuery1.SQL.Text := 'TRUNCATE TABLE tb_eventos_distrito';
    SQLQuery1.ExecSQL;
    SQLQuery1.Close;
    SQLQuery1.Clear;
    SQLTransaction1.Commit;

    //respalda la tabla sct0001active_trains
    SQLQuery1.SQL.Text := 'TRUNCATE TABLE tb_locomotoras_trenes';
    SQLQuery1.ExecSQL;
    SQLQuery1.Close;
    SQLQuery1.Clear;
    SQLTransaction1.Commit;

    //respalda la tabla sct0001active_trains
    SQLQuery1.SQL.Text := 'TRUNCATE TABLE tb_lecturas_historicas';
    SQLQuery1.ExecSQL;
    SQLQuery1.Close;
    SQLQuery1.Clear;
    SQLTransaction1.Commit;

    SQLQuery1.SQL.Text := 'TRUNCATE TABLE tb_trenes_sicall';
    SQLQuery1.ExecSQL;
    SQLQuery1.Close;
    SQLQuery1.Clear;
    SQLTransaction1.Commit;

    //cierra conexion
    OracleConnection1.Connected:=False;

end;

procedure TForm1.proCargaETLResultado();
begin
    OracleConnection1.Connected:=True;
    //respalda la tabla scc0002schedule
    SQLQuery1.SQL.Text := 'TRUNCATE TABLE vw_tablero_demoras_centro';
    SQLQuery1.ExecSQL;
    SQLQuery1.Close;
    SQLQuery1.Clear;
    SQLTransaction1.Commit;

    //respalda la tabla sct0001active_trains
    SQLQuery1.SQL.Text := 'insert into vw_tablero_demoras_centro(tren, origen, distrito_calc,fecha_llamado,fh_lectura,direccion,tiempo_hrs,fecha_tren,salida_tarde,flag_demorado,ultima_ubicacion,ultima_lectura,tag_detenido, locomotora_lider) select tren, origen, distrito_calc,fecha_llamado,fh_lectura,direccion,tiempo_hrs,fecha_tren,salida_tarde,flag_demorado,ultima_ubicacion,ultima_lectura,tag_detenido, locomotora_lider from vw_tablero_demoras_centro_r041124';
    SQLQuery1.ExecSQL;
    SQLQuery1.Close;
    SQLQuery1.Clear;
    SQLTransaction1.Commit;



    //cierra conexion
    OracleConnection1.Connected:=False;

end;

procedure TForm1.proCargaEventosDistrito();
VAR
    FilePath,ExecutablePath : String;
    intContador : Integer;
    strDatos,strSQL : String;
begin
     ExecutablePath := ExtractFilePath(ParamStr(0));
     FilePath := ExecutablePath + 'files\tb_eventos_distrito.csv';
     CSVDataSet1 := TCSVDataSet.Create(nil);
     CSVDataSet1.CSVOptions.Delimiter := ',';
     CSVDataSet1.CSVOptions.firstLineAsFieldNames := True;
     CSVDataSet1.FileName := FilePath;
     CSVDataSet1.Open;
     OracleConnection1.Connected:=True;

//******************CODIGO PARA INSERTAR EN BLOQUES DE 10000 TUPLAS (BULK)******************
    strDatos := '';
    intContador := 0;

    while not CSVDataSet1.Eof do
    begin
        if trim(CSVDataSet1.FieldByName('locomotora').AsString) = '' then
           Break;
    //Variable que controla el volumen de los paquetes, cuando se llega al volumen deseado se ejecuta el paquete y se reinician las variables
    //al finalizar el ciclo se ejecuta el residuo
         if intContador = 10000 Then
         begin
              strDatos := 'INSERT ALL ' + strDatos + ' SELECT * FROM dual';
              SQLQuery1.SQL.Text := strDatos;
              //SQLQuery1.SQL.Text := SQLQuery1.SQL.Text + strDatos + ' SELECT * FROM dual';
              SQLQuery1.ExecSQL;
              SQLQuery1.Close;
              SQLQuery1.Clear;
              intContador := 0;
              strDatos := '';
              SQLQuery1.SQL.Text := 'INSERT ALL ';
         end;
         SQLQuery1.SQL.Text := 'INSERT ALL ';

         strSQL := Format('INTO tb_eventos_distrito(fh_lectura,fh_actual,locomotora,tren,direccion,aei_name,evento,distrito) VALUES (to_date(%s,''DD/MM/YYYY HH24:MI:SS''),to_date(%s,''DD/MM/YYYY HH24:MI:SS''),%s,%s,%s,%s,%s,%s) ',
         [quotedstr(formatdatetime('DD/MM/YYYY HH:mm:ss',CSVDataSet1.FieldByName('fh_lectura').AsDateTime)),
          quotedstr(formatdatetime('DD/MM/YYYY HH:mm:ss',CSVDataSet1.FieldByName('fh_actual').AsDateTime
          )),
          quotedstr(CSVDataSet1.FieldByName('locomotora').AsString),
          quotedstr(CSVDataSet1.FieldByName('tren').AsString),
          quotedstr(CSVDataSet1.FieldByName('direccion').AsString),
          quotedstr(CSVDataSet1.FieldByName('aei_name').AsString),
          quotedstr(CSVDataSet1.FieldByName('evento').AsString),
          quotedstr(CSVDataSet1.FieldByName('distrito').AsString)]);
         strDatos := strDatos +  strSQL;
         intContador := intContador+1;
         CSVDataSet1.Next;
    end;
    strDatos := 'INSERT ALL ' + strDatos + ' SELECT * FROM dual';
    SQLQuery1.SQL.Text := strDatos;
    SQLQuery1.ExecSQL;
    SQLQuery1.Close;
    SQLQuery1.Clear;
    intContador := 0;
    SQLTransaction1.Commit;
//***********************************************************************************************************************************************
    OracleConnection1.Connected:=False;
    CSVDataSet1.Free;
end;

procedure TForm1.proCargaLocomotorasTrenes();
VAR
    FilePath,ExecutablePath : String;
    intContador : Integer;
    strDatos,strSQL : String;
begin
     ExecutablePath := ExtractFilePath(ParamStr(0));
     FilePath := ExecutablePath + 'files\tb_locomotoras_trenes.csv';
     CSVDataSet1 := TCSVDataSet.Create(nil);
     CSVDataSet1.CSVOptions.Delimiter := ',';
     CSVDataSet1.CSVOptions.firstLineAsFieldNames := True;
     CSVDataSet1.FileName := FilePath;
     CSVDataSet1.Open;
     OracleConnection1.Connected:=True;

//******************CODIGO PARA INSERTAR EN BLOQUES DE 10000 TUPLAS (BULK)******************
    strDatos := '';
    intContador := 0;

    while not CSVDataSet1.Eof do
    begin
        if trim(CSVDataSet1.FieldByName('locomotora').AsString) = '' then
           Break;
    //Variable que controla el volumen de los paquetes, cuando se llega al volumen deseado se ejecuta el paquete y se reinician las variables
    //al finalizar el ciclo se ejecuta el residuo
         if intContador = 10000 Then
         begin
              strDatos := 'INSERT ALL ' + strDatos + ' SELECT * FROM dual';
              SQLQuery1.SQL.Text := strDatos;
              //SQLQuery1.SQL.Text := SQLQuery1.SQL.Text + strDatos + ' SELECT * FROM dual';
              SQLQuery1.ExecSQL;
              SQLQuery1.Close;
              SQLQuery1.Clear;
              intContador := 0;
              strDatos := '';
              SQLQuery1.SQL.Text := 'INSERT ALL ';
         end;
         SQLQuery1.SQL.Text := 'INSERT ALL ';

         strSQL := Format('INTO tb_locomotoras_trenes(fecha_tren,locomotora,tren) VALUES (to_date(%s,''DD/MM/YYYY HH24:MI:SS''),%s,%s) ',
         [quotedstr(formatdatetime('DD/MM/YYYY HH:mm:ss',CSVDataSet1.FieldByName('fecha_tren').AsDateTime)),
          quotedstr(CSVDataSet1.FieldByName('locomotora').AsString),
          quotedstr(CSVDataSet1.FieldByName('tren').AsString)]);
         strDatos := strDatos +  strSQL;
         intContador := intContador+1;
         CSVDataSet1.Next;
    end;
    strDatos := 'INSERT ALL ' + strDatos + ' SELECT * FROM dual';
    SQLQuery1.SQL.Text := strDatos;
    SQLQuery1.ExecSQL;
    SQLQuery1.Close;
    SQLQuery1.Clear;
    intContador := 0;
    SQLTransaction1.Commit;
//***********************************************************************************************************************************************
    OracleConnection1.Connected:=False;
    CSVDataSet1.Free;
end;

procedure TForm1.proCargaLecturasHistoricas();
VAR
    FilePath,ExecutablePath : String;
    intContador : Integer;
    strDatos,strSQL : String;
begin
     ExecutablePath := ExtractFilePath(ParamStr(0));
     FilePath := ExecutablePath + 'files\tb_lecturas_historicas.csv';
     CSVDataSet1 := TCSVDataSet.Create(nil);
     CSVDataSet1.CSVOptions.Delimiter := ',';
     CSVDataSet1.CSVOptions.firstLineAsFieldNames := True;
     CSVDataSet1.FileName := FilePath;
     CSVDataSet1.Open;
     OracleConnection1.Connected:=True;

//******************CODIGO PARA INSERTAR EN BLOQUES DE 10000 TUPLAS (BULK)******************
    strDatos := '';
    intContador := 0;

    while not CSVDataSet1.Eof do
    begin
        if trim(CSVDataSet1.FieldByName('locomotora').AsString) = '' then
           Break;
    //Variable que controla el volumen de los paquetes, cuando se llega al volumen deseado se ejecuta el paquete y se reinician las variables
    //al finalizar el ciclo se ejecuta el residuo
         if intContador = 10000 Then
         begin
              strDatos := 'INSERT ALL ' + strDatos + ' SELECT * FROM dual';
              SQLQuery1.SQL.Text := strDatos;
              //SQLQuery1.SQL.Text := SQLQuery1.SQL.Text + strDatos + ' SELECT * FROM dual';
              SQLQuery1.ExecSQL;
              SQLQuery1.Close;
              SQLQuery1.Clear;
              intContador := 0;
              strDatos := '';
              SQLQuery1.SQL.Text := 'INSERT ALL ';
         end;
         SQLQuery1.SQL.Text := 'INSERT ALL ';

         strSQL := Format('INTO tb_lecturas_historicas(fecha_lectura,locomotora,estacion,tren) VALUES (to_date(%s,''DD/MM/YYYY HH24:MI:SS''),%s,%s,%s) ',
         [quotedstr(formatdatetime('DD/MM/YYYY HH:mm:ss',CSVDataSet1.FieldByName('fh_lectura').AsDateTime)),
          quotedstr(CSVDataSet1.FieldByName('locomotora').AsString),
          quotedstr(CSVDataSet1.FieldByName('estacion').AsString),
          quotedstr(CSVDataSet1.FieldByName('tren').AsString)]);
         strDatos := strDatos +  strSQL;
         intContador := intContador+1;
         CSVDataSet1.Next;
    end;
    strDatos := 'INSERT ALL ' + strDatos + ' SELECT * FROM dual';
    SQLQuery1.SQL.Text := strDatos;
    SQLQuery1.ExecSQL;
    SQLQuery1.Close;
    SQLQuery1.Clear;
    intContador := 0;
    SQLTransaction1.Commit;
//***********************************************************************************************************************************************
    OracleConnection1.Connected:=False;
    CSVDataSet1.Free;
end;

procedure TForm1.proCargaConsists();
VAR
    FilePath,ExecutablePath : String;
    intContador : Integer;
    strDatos,strSQL : String;
begin
     ExecutablePath := ExtractFilePath(ParamStr(0));
     FilePath := ExecutablePath + 'files\tb_consist_a_silao.csv';
     CSVDataSet1 := TCSVDataSet.Create(nil);
     CSVDataSet1.CSVOptions.Delimiter := ',';
     CSVDataSet1.CSVOptions.firstLineAsFieldNames := True;
     CSVDataSet1.FileName := FilePath;
     CSVDataSet1.Open;
     ODBCConnection1.Connected:=True;

//******************CODIGO PARA INSERTAR EN BLOQUES DE 10000 TUPLAS (BULK)******************
    strDatos := '';
    intContador := 0;
//    SQLQuery1.SQL.Text := 'INSERT ALL ';
    SQLQuery1.SQL.Text := 'INSERT INTO tb_consist_a_silao(tren,unidad,tipo,le_estatus,peso_tons,longitud_mts,lote_tren,lote_destino,destino,evento) VALUES';
    while not CSVDataSet1.Eof do
    begin
        if trim(CSVDataSet1.FieldByName('tren').AsString.Trim) = '' then
        begin
           Break;
           CSVDataSet1.Next;
        end;
    //Variable que controla el volumen de los paquetes, cuando se llega al volumen deseado se ejecuta el paquete y se reinician las variables
    //al finalizar el ciclo se ejecuta el residuo
         if intContador = 10000 Then
         begin
              SQLQuery1.SQL.Text := SQLQuery1.SQL.Text + leftstr(strDatos,length(strDatos)-2) ;
              SQLQuery1.ExecSQL;
              SQLQuery1.Close;
              SQLQuery1.Clear;
              intContador := 0;
              strDatos := '';
              SQLQuery1.SQL.Text := 'INSERT INTO tb_consist_a_silao(tren,unidad,tipo,le_estatus,peso_tons,longitud_mts,lote_tren,lote_destino,destino,evento) VALUES';
         end;
         strSQL := Format('(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s), ',
         [quotedstr(CSVDataSet1.FieldByName('tren').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('unidad').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('tipo').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('le_estatus').AsString.Trim),
          CSVDataSet1.FieldByName('peso_tons').AsInteger.ToString,
          CSVDataSet1.FieldByName('longitud_mts').AsInteger.ToString,
          quotedstr(CSVDataSet1.FieldByName('lote_tren').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('lote_destino').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('destino').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('evento').AsString.Trim)]);
         strDatos := strDatos +  strSQL;
         intContador := intContador+1;
         CSVDataSet1.Next;
    end;
    SQLQuery1.SQL.Text := SQLQuery1.SQL.Text + leftstr(strDatos,length(strDatos)-2) ;
    //SQLQuery1.SQL.Text := strDatos;

    SQLQuery1.ExecSQL;
    SQLQuery1.Close;
    SQLQuery1.Clear;
    intContador := 0;
    SQLTransaction1.Commit;
//***********************************************************************************************************************************************
    ODBCConnection1.Connected:=False;
    CSVDataSet1.Free;
end;

procedure TForm1.proOrdenamientos();
VAR
    FilePath,ExecutablePath : String;
    intContador : Integer;
    strDatos,strSQL : String;
begin
     ExecutablePath := ExtractFilePath(ParamStr(0));
     FilePath := ExecutablePath + 'files\tb_ordenados_p_tomar.csv';
     CSVDataSet1 := TCSVDataSet.Create(nil);
     CSVDataSet1.CSVOptions.Delimiter := ',';
     CSVDataSet1.CSVOptions.firstLineAsFieldNames := True;
     CSVDataSet1.FileName := FilePath;
     CSVDataSet1.Open;
     ODBCConnection1.Connected:=True;

//******************CODIGO PARA INSERTAR EN BLOQUES DE 10000 TUPLAS (BULK)******************
    strDatos := '';
    intContador := 0;
//    SQLQuery1.SQL.Text := 'INSERT ALL ';
    SQLQuery1.SQL.Text := 'INSERT INTO tb_ordenados_p_tomar(tren,unidad,tipo,le_estatus,estacion_programada,evento_programado,origen,destino,via,ultimo_evento,ultima_estacion,ultimo_tren,peso_tons,longitud_mts) VALUES';
    while not CSVDataSet1.Eof do
    begin
        if trim(CSVDataSet1.FieldByName('tren').AsString.Trim) = '' then
        begin
           Break;
           CSVDataSet1.Next;
        end;
    //Variable que controla el volumen de los paquetes, cuando se llega al volumen deseado se ejecuta el paquete y se reinician las variables
    //al finalizar el ciclo se ejecuta el residuo
         if intContador = 10000 Then
         begin
              SQLQuery1.SQL.Text := SQLQuery1.SQL.Text + leftstr(strDatos,length(strDatos)-2) ;
              SQLQuery1.ExecSQL;
              SQLQuery1.Close;
              SQLQuery1.Clear;
              intContador := 0;
              strDatos := '';
              SQLQuery1.SQL.Text := 'INSERT INTO tb_ordenados_p_tomar(tren,unidad,tipo,le_estatus,estacion_programada,evento_programado,origen,destino,via,ultimo_evento,ultima_estacion,ultimo_tren,peso_tons,longitud_mts) VALUES';
         end;
         strSQL := Format('(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s), ',
         [quotedstr(CSVDataSet1.FieldByName('tren').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('unidad').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('tipo').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('le_estatus').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('estacion_programada').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('evento_programado').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('origen').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('destino').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('via').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('ultimo_evento').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('ultima_estacion').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('ultimo_tren').AsString.Trim),
          CSVDataSet1.FieldByName('peso_tons').AsInteger.ToString,
          CSVDataSet1.FieldByName('longitud_mts').AsInteger.ToString]);
         strDatos := strDatos +  strSQL;
         intContador := intContador+1;
         CSVDataSet1.Next;
    end;
    SQLQuery1.SQL.Text := SQLQuery1.SQL.Text + leftstr(strDatos,length(strDatos)-2) ;
    //SQLQuery1.SQL.Text := strDatos;

    SQLQuery1.ExecSQL;
    SQLQuery1.Close;
    SQLQuery1.Clear;
    intContador := 0;
    SQLTransaction1.Commit;
//***********************************************************************************************************************************************
    ODBCConnection1.Connected:=False;
    CSVDataSet1.Free;
end;

procedure TForm1.proCargaLocomotoras();
VAR
    FilePath,ExecutablePath : String;
    intContador : Integer;
    strDatos,strSQL : String;
begin
     ExecutablePath := ExtractFilePath(ParamStr(0));
     FilePath := ExecutablePath + 'files\tb_locomotoras_trenes.csv';
     CSVDataSet1 := TCSVDataSet.Create(nil);
     CSVDataSet1.CSVOptions.Delimiter := ',';
     CSVDataSet1.CSVOptions.firstLineAsFieldNames := True;
     CSVDataSet1.FileName := FilePath;
     CSVDataSet1.Open;
     ODBCConnection1.Connected:=True;

//******************CODIGO PARA INSERTAR EN BLOQUES DE 10000 TUPLAS (BULK)******************
    strDatos := '';
    intContador := 0;
//    SQLQuery1.SQL.Text := 'INSERT ALL ';
    SQLQuery1.SQL.Text := 'INSERT INTO tb_locomotoras_trenes(locomotora,tren) VALUES';
    while not CSVDataSet1.Eof do
    begin
        if trim(CSVDataSet1.FieldByName('tren').AsString.Trim) = '' then
        begin
           Break;
           CSVDataSet1.Next;
        end;
    //Variable que controla el volumen de los paquetes, cuando se llega al volumen deseado se ejecuta el paquete y se reinician las variables
    //al finalizar el ciclo se ejecuta el residuo
         if intContador = 10000 Then
         begin
              SQLQuery1.SQL.Text := SQLQuery1.SQL.Text + leftstr(strDatos,length(strDatos)-2) ;
              SQLQuery1.ExecSQL;
              SQLQuery1.Close;
              SQLQuery1.Clear;
              intContador := 0;
              strDatos := '';
              SQLQuery1.SQL.Text := 'INSERT INTO tb_locomotoras_trenes(locomotora,tren) VALUES';
         end;
         strSQL := Format('(%s,%s), ',
         [quotedstr(CSVDataSet1.FieldByName('locomotora').AsString.Trim),
          quotedstr(CSVDataSet1.FieldByName('tren').AsString.Trim)]);
         strDatos := strDatos +  strSQL;
         intContador := intContador+1;
         CSVDataSet1.Next;
    end;
    SQLQuery1.SQL.Text := SQLQuery1.SQL.Text + leftstr(strDatos,length(strDatos)-2) ;
    //SQLQuery1.SQL.Text := strDatos;

    SQLQuery1.ExecSQL;
    SQLQuery1.Close;
    SQLQuery1.Clear;
    intContador := 0;
    SQLTransaction1.Commit;
//***********************************************************************************************************************************************
    ODBCConnection1.Connected:=False;
    CSVDataSet1.Free;
end;

procedure TForm1.SendEmail(strDestinatarios, strAsunto, strCuerpo, strAdjunto : String);
const olMailItem = 0;

var  Outlook: OLEVariant;
     MailItem: variant;
begin
  Outlook := CreateOleObject('Outlook.Application');
  MailItem := Outlook.CreateItem(olMailItem);
  MailItem.Cc := strDestinatarios;
  MailItem.Subject := strAsunto;
  MailItem.Body := strCuerpo;
  MailItem.Attachments.Add(strAdjunto);
  MailItem.Send;
  //Outlook.Quit;
  Outlook := Unassigned;
end;


end.
              -+
