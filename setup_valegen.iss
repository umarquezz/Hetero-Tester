; Inno Setup Script — ValeGen Installer
; Requer: Inno Setup 6+ (https://jrsoftware.org/isinfo.php)
; O .exe do PyInstaller deve estar em dist\ValeGen.exe antes de compilar

#define AppName    "ValeGen"
#define AppVersion "1.0"
#define AppPublisher "FFA Infraestrutura"
#define AppURL     "https://www.linkedin.com"
#define AppExeName "ValeGen.exe"

[Setup]
AppId={{A3F2C8B1-44E7-4D9A-B8C3-FFA2026VALEGEN}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher={#AppPublisher}
AppPublisherURL={#AppURL}
AppSupportURL={#AppURL}
AppUpdatesURL={#AppURL}
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
AllowNoIcons=yes
LicenseFile=
OutputDir=installer_output
OutputBaseFilename=ValeGen_Setup_v{#AppVersion}
SetupIconFile=
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
WizardSizePercent=120
DisableWelcomePage=no
DisableDirPage=no
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
UninstallDisplayIcon={app}\{#AppExeName}

; Cores do wizard (roxa VIVO)
WizardImageFile=
WizardSmallImageFile=

[Languages]
Name: "brazilianportuguese"; MessagesFile: "compiler:Languages\BrazilianPortuguese.isl"

[Tasks]
Name: "desktopicon"; Description: "Criar ícone na Área de Trabalho"; GroupDescription: "Ícones adicionais:"; Flags: checkedonce

[Files]
; Executável principal (gerado pelo PyInstaller)
Source: "dist\{#AppExeName}"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\{#AppExeName}"
Name: "{group}\Desinstalar {#AppName}"; Filename: "{uninstallexe}"
Name: "{commondesktop}\{#AppName}"; Filename: "{app}\{#AppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#AppExeName}"; Description: "Abrir {#AppName} agora"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
Type: filesandordirs; Name: "{app}"

[Code]
// Mensagem de boas-vindas personalizada
procedure InitializeWizard();
begin
  WizardForm.WelcomeLabel2.Caption :=
    'Este assistente irá instalar o ' + ExpandConstant('{#AppName}') + ' ' +
    ExpandConstant('{#AppVersion}') + ' no seu computador.' + #13#10 + #13#10 +
    'ValeGen automatiza a geração de comprovantes de dano ao patrimônio e ' +
    'vales de material perdido para a equipe VIVO / FFA Infraestrutura.' + #13#10 + #13#10 +
    'Clique em Avançar para continuar.';
end;
