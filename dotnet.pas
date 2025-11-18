//-----------------------------------------------------------------------------
//  Проверка наличия нужного фреймворка
//-----------------------------------------------------------------------------
function IsDotNetDetected(version: string; release: cardinal): boolean;

var 
    reg_key: string; // Просматриваемый подраздел системного реестра
    success: boolean; // Флаг наличия запрашиваемой версии .NET
    release45: cardinal; // Номер релиза для версии 4.5.x
    key_value: cardinal; // Прочитанное из реестра значение ключа
    sub_key: string;

begin

    success := false;
    reg_key := 'SOFTWARE\Microsoft\NET Framework Setup\NDP\';
    
    // Вресия 3.0
    if Pos('v3.0', version) = 1 then
      begin
          sub_key := 'v3.0';
          reg_key := reg_key + sub_key;
          success := RegQueryDWordValue(HKLM, reg_key, 'InstallSuccess', key_value);
          success := success and (key_value = 1);
      end;

    // Вресия 3.5
    if Pos('v3.5', version) = 1 then
      begin
          sub_key := 'v3.5';
          reg_key := reg_key + sub_key;
          success := RegQueryDWordValue(HKLM, reg_key, 'Install', key_value);
          success := success and (key_value = 1);
      end;

     // Вресия 4.0 клиентский профиль
     if Pos('v4.0 Client Profile', version) = 1 then
      begin
          sub_key := 'v4\Client';
          reg_key := reg_key + sub_key;
          success := RegQueryDWordValue(HKLM, reg_key, 'Install', key_value);
          success := success and (key_value = 1);
      end;

     // Вресия 4.0 расширенный профиль
     if Pos('v4.0 Full Profile', version) = 1 then
      begin
          sub_key := 'v4\Full';
          reg_key := reg_key + sub_key;
          success := RegQueryDWordValue(HKLM, reg_key, 'Install', key_value);
          success := success and (key_value = 1);
      end;

     // Вресия 4.5
     if Pos('v4.5', version) = 1 then
      begin
          sub_key := 'v4\Full';
          reg_key := reg_key + sub_key;
          success := RegQueryDWordValue(HKLM, reg_key, 'Release', release45);
          success := success and (release45 >= release);
      end;
        
    result := success;

end;
//-----------------------------------------------------------------------------
//===Функция для проверки установки Visual Studio Tools for Office Runtime 2010
//-----------------------------------------------------------------------------
function IsVSToolsDetected(): boolean;
var 
    reg_key: string; // Просматриваемый подраздел системного реестра
    success: boolean; // Флаг наличия запрашиваемого ПО Visual Studio Tools for Office Runtime 2010
    key_value: cardinal; // Прочитанное из реестра значение ключа 
begin
    success := false;
    reg_key := 'SOFTWARE\Wow6432Node\Microsoft\VSTO Runtime Setup\v4R'; 
    
    success := RegQueryDWordValue(HKLM, reg_key, 'VSTORFeature_CLR35', key_value);
    success := success and (key_value = 1);
      
    result := success;   
end;
//-----------------------------------------------------------------------------
//  Функция-обертка для детектирования конкретной нужной нам версии NetFrameWork
//-----------------------------------------------------------------------------
function IsRequiredDotNetDetected(): boolean;
begin
    result := IsDotNetDetected('v4.5', 0);
end;

//-----------------------------------------------------------------------------
//    Callback-функция, вызываемая при инициализации установки
//    и вывод сообщения об установке NetFrameWork нужной версии
//-----------------------------------------------------------------------------
function InitializeSetup(): boolean;
begin

  // Если нет требуемой версии .NET выводим сообщение о том, что инсталлятор
  // попытается установить её на данный компьютер
  if not IsRequiredDotNetDetected() then
    MsgBox('{#MyAppName} требуется  Microsoft .NET Framework 4.5 и выше.'#13#13 
    'Установщик попытается установить Microsoft .NET Framework 4.5.2 на этот компьютер', mbInformation, MB_OK);
    

  result := true;
end;

//-----------------------------------------------------------------------------
//   Callback-функция, вызываемая при инициализации установки
//   и вывод сообщения об установке Visual Studio Tools for Office Runtime 2010
//-----------------------------------------------------------------------------
function InitializeSetupVSTools(): boolean;
begin

  // Если нет Visual Studio Tools for Office Runtime 2010 выводим сообщение о том, 
  // что инсталлятор попытается установить её на данный компьютер
  if not IsVSToolsDetected() then
      MsgBox('{#MyAppName} требуется  Visual Studio Tools for Office Runtime 2010.'#13#13 
      'Установщик попытается установить Visual Studio Tools for Office Runtime 2010 на этот компьютер', mbInformation, MB_OK);
    
  result := true;
end;

//-----------------------------------------------------------------------------
//  Функция для проверки наличия каталога с шаблонами MS Word и  
//  копирования шаблона выписки работ MS Word в нужный каталог
//-----------------------------------------------------------------------------
procedure CopyTemplatesVipiska();
var success: boolean; // Флаг успешности копирования  
begin
    success:=false;
    if DirExists(ExpandConstant('{autodocs}\Настраиваемые шаблоны Office)')) then
    //begin
      if FileCopy(ExpandConstant('{tmp}\Выписка работ.dotx'),ExpandConstant('{autodocs}\Настраиваемые шаблоны Office\Выписка работ.dotx'),false) then
      //begin
        //MsgBox('Файл Выписка работ.dotx скопирован в Настраиваемые шаблоны Office', mbInformation, MB_OK)
        success:=true;
      //end;
      //else
        //MsgBox('Файл Выписка работ.dotx  не скопирован в Настраиваемые шаблоны Office. Файла не существует', mbError, MB_OK);
    //end
    //else
       //MsgBox('Каталога Настраиваемые шаблоны Office не существует', mbError, MB_OK);
    if DirExists(ExpandConstant('{autodocs}\Пользовательские шаблоны Office')) then 
    //begin
      if FileCopy(ExpandConstant('{tmp}\Выписка работ.dotx'),ExpandConstant('{autodocs}\Пользовательские шаблоны Office\Выписка работ.dotx'),false) then
      //begin
        //MsgBox('Файл Выписка работ.dotx скопирован в Пользовательские шаблоны Office', mbInformation, MB_OK)
        success:=true;
      //end
      //else
        //MsgBox('Файл Выписка работ.dotx  не скопирован в Пользовательские шаблоны Office. Файла не существует', mbError, MB_OK);
    //  else
        //success1:=false;
    //end
    //else 
      //MsgBox('Каталога Пользовательские шаблоны Office не существует', mbError, MB_OK);
    if not (success) then
      MsgBox('Ошибка копирования файла "Выписка работ.dotx".' #13#13 ' Каталога ' + ExpandConstant('{autodocs}\Настраиваемые шаблоны Office\') +' или ' + ExpandConstant('{autodocs}\Пользовательские шаблоны Office') + ' не существует, или файла не существует!', mbError, MB_OK);  
end;

//-----------------------------------------------------------------------------
//  Функция для проверки наличия каталога с шаблонами MS Word  
//  и копирования шаблона КХР MS Word в нужный каталог
//-----------------------------------------------------------------------------
procedure CopyTemplatesKHR();
var success: boolean; // Флаг успешности копирования  
begin
    success:=false;
    if DirExists(ExpandConstant('{autodocs}\Настраиваемые шаблоны Office)')) then
    //begin
      if FileCopy(ExpandConstant('{tmp}\Шаблон КХР.dotx'),ExpandConstant('{autodocs}\Настраиваемые шаблоны Office\Шаблон КХР.dotx'),false) then
      //begin
        //MsgBox('Файл Шаблон КХР.dotx скопирован в Настраиваемые шаблоны Office', mbInformation, MB_OK)
        success:=true;
      //end;
      //else
        //MsgBox('Файл Шаблон КХР.dotx не скопирован в Настраиваемые шаблоны Office. Файла не существует', mbError, MB_OK);
    //end
    //else
       //MsgBox('Каталога Настраиваемые шаблоны Office не существует', mbError, MB_OK);
    if DirExists(ExpandConstant('{autodocs}\Пользовательские шаблоны Office')) then 
    //begin
      if FileCopy(ExpandConstant('{tmp}\Шаблон КХР.dotx'),ExpandConstant('{autodocs}\Пользовательские шаблоны Office\Шаблон КХР.dotx'),false) then
      //begin
        //MsgBox('Файл Шаблон КХР.dotx скопирован в Пользовательские шаблоны Office', mbInformation, MB_OK)
        success:=true;
      //end
      //else
        //MsgBox('Файл Шаблон КХР.dotx  не скопирован в Пользовательские шаблоны Office. Файла не существует', mbError, MB_OK);
    //  else
        //success1:=false;
    //end
    //else 
      //MsgBox('Каталога Пользовательские шаблоны Office не существует', mbError, MB_OK);
    if not (success) then
      MsgBox('Ошибка копирования файла "Шаблон КХР.dotx".' #13#13 ' Каталога ' + ExpandConstant('{autodocs}\Настраиваемые шаблоны Office\') +' или ' + ExpandConstant('{autodocs}\Пользовательские шаблоны Office') + ' не существует, или файла не существует!', mbError, MB_OK);  
end;

//-----------------------------------------------------------------------------
//===Функция запуска установки файл надстройки Vega для MS Project
//-----------------------------------------------------------------------------
//procedure RunMSProjectAddInVegaInstaller;
///var
  //ResultCode: Integer;
//begin
  //if not Exec(ExpandConstant('{tmp}\setup.exe'), '', '', SW_SHOWNORMAL, ewWaitUntilTerminated, ResultCode)
  //then
    //MsgBox('Ошибка! Установщик надстройки Vega для MS Project не запущен!' + #13#10 + SysErrorMessage(ResultCode), mbError, MB_OK);
//end;

