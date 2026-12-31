# AlwaysIME

[English](README.en.md) | [日本語](README.md)

<div align="center">
  <img
    src="https://github.com/user-attachments/assets/2bab68cb-b733-40d7-9427-7ff4a00c2890"
    alt="AlwaysIME - Four-panel comic"
    width="472"
  />
  <p>Illustration generated with Canva AI</p>
</div>

## Overview

AlwaysIME is a Windows utility that runs in the system tray and automatically switches the IME (Input Method Editor) state depending on the application you are using.

It makes Japanese text input easier by managing IME settings automatically, so you can focus on your work without constantly worrying about switching input modes.

## Key Features

- Automatically turn the IME on or off depending on the application or window title.
- Manually switch the IME on or off from the system tray menu under **IME Mode**. For example, you can keep the IME off during everyday work and turn it on only when writing emails in Japanese.
- Automatically restore the IME to its initial state after a specified period of inactivity.
- Configure Microsoft IME settings, including space width, punctuation, and key assignments (supported IME only).
- Start automatically with Windows, and back up or restore your settings.

## Download

The latest version (.NET 10) is available from GitHub Releases.

[**Download the latest version of AlwaysIME**](https://github.com/jarupxx/AlwaysIME/releases)

The .NET 10 version is the actively maintained version.

### Legacy Version (.NET Framework 4.8)

Development of this version has essentially ended. No further feature additions or bug fixes are planned in principle.

[Download .NET Framework 4.8 version (v0.5.9.1)](https://github.com/jarupxx/AlwaysIME/releases/tag/v0.5.9.1)

## Getting Started

### Installer (Recommended)

1. Download `AlwaysIME-version-x64-setup.exe` from [GitHub Releases](https://github.com/jarupxx/AlwaysIME/releases) and run it. Administrator privileges are not required.
2. On the final installation screen, select **Launch AlwaysIME**.
3. Right-click the AlwaysIME icon in the system tray and select **Show Settings**.

### winget

```powershell
winget install jarupxx.AlwaysIME
```

This command is available after the package has been published to the winget repository.

The .NET 10 Desktop Runtime will also be installed automatically.

### ZIP Package

1. Extract the ZIP file to a **writable location**, such as your Documents or Desktop folder. Avoid locations such as `C:\Program Files\`.
2. Run `AlwaysIME.exe`.
3. Right-click the AlwaysIME icon in the system tray and select **Show Settings**.

`AlwaysIME.dll.config.default` is a template configuration file required for startup. Do not delete or edit it.

## Settings and Detailed Documentation

The settings window lets you configure which applications and window titles trigger IME switching, the IME state after periods of inactivity, automatic startup, and other options.

For more details, see the following documentation (currently available in Japanese only):

- [User Guide](AlwaysIME/Documents/Manual_ja.md): Installation, settings window, and feature descriptions.
- [Configuration Reference](AlwaysIME/Documents/Configuration_ja.md): Configuration keys, values, default settings, and valid ranges.
- [Known Issues and Workarounds](AlwaysIME/Documents/KnownIssues_ja.md): Application-specific issues and configuration-based workarounds.
- [Technical Specification](AlwaysIME/Documents/Specification_ja.md): Detailed software architecture and behavior specifications.

## System Requirements and Limitations

- Windows 10 / 11.
- IME on/off control is supported with Microsoft IME, ATOK, and Google Japanese Input.
- With Microsoft IME, you can assign the **Conversion** key to IME ON and the **Non-Conversion** key to IME OFF.
- IME control may not work in some modern UI applications, such as Microsoft Store.
- To control applications running with administrator privileges, run AlwaysIME with administrator privileges as well.

## Network Communication and Privacy

AlwaysIME does not communicate with external services, collect data, perform analytics, display advertisements, or check for automatic updates.
Information required for its operation is processed locally and is never transmitted externally.

For details, please see the [Privacy Policy](PRIVACY.md#english).

## Runtime

The .NET Desktop Runtime 10.0 (x64) is required.

- winget installs it automatically.
- The installer displays a warning if the required runtime is not found.

[Download .NET 10](https://dotnet.microsoft.com/en-us/download/dotnet/10.0)

## Updates and License

To update AlwaysIME, run the latest installer or use:

```powershell
winget upgrade jarupxx.AlwaysIME
```

For the ZIP version, extract the new ZIP package over the existing installation in the same location.

Your configuration files will be preserved.

AlwaysIME is licensed under the MIT License. See the included `LICENSE.txt` file for details.

[Get the latest version from GitHub Releases](https://github.com/jarupxx/AlwaysIME/releases)

## [Code signing policy](https://github.com/jarupxx/AlwaysIME/blob/main/CODE_SIGNING_POLICY.md)

If accepted into the SignPath Foundation program, this project will use free code signing provided by SignPath.io, with a certificate provided by SignPath Foundation.
