// sharepoint-files.exe. Output is Unicode to a console and UTF-8 when redirected (see ConsoleText).
return SharePointFiles.Cli.Run(args, new SharePointFiles.CliHost { Out = WinBackground.ConsoleText.Out, Err = WinBackground.ConsoleText.Error });
