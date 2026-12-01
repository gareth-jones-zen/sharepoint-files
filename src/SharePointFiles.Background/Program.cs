// sharepoint-files-background.exe: no window, ever. What the scheduled task runs (`run`); its log is the settings' log_file.
return SharePointFiles.Cli.Run(args, new SharePointFiles.CliHost { Out = TextWriter.Null, Err = TextWriter.Null, Interactive = false });
