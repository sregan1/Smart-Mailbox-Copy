using System.Windows;
using System.Windows.Threading;
using SmartMailboxCopy.App.Localization;

namespace SmartMailboxCopy.App;

public partial class MainWindow
{
    private bool _demo;

    /// <summary>Fills the wizard with fictional data and shows one screen (see <see cref="DemoOptions"/>). Makes no network calls and saves nothing.</summary>
    private void ApplyDemo(DemoOptions d)
    {
        Width = 1200; Height = 880;
        var src = DemoData.Source(); var tgt = DemoData.Target();
        SourcePanel.Select(_regs.Registrations[0]); TargetPanel.Select(_regs.Registrations[1]);
        LoadSourceBoxes(src); _sourceOk = true; SourcePanel.SetResult(Loc.T("Conn_Connected", src.Count), true);
        _targetBoxes = tgt; _targetAddrs = tgt.SelectMany(m => new[] { m.Upn, m.Mail }).ToHashSet(StringComparer.OrdinalIgnoreCase); _targetOk = true;
        TargetPanel.SetResult(Loc.T("Conn_Connected", tgt.Count), true);
        SetGranted(SessionRole.Source, new[] { "Mail.Read", "MailboxItem.ImportExport.All", "MailboxItem.Read.All", "MailboxFolder.Read.All", "User.Read.All" });
        SetGranted(SessionRole.Target, d.Variant == "missing"
            ? new[] { "Mail.ReadWrite", "MailboxItem.Read.All", "MailboxFolder.Read.All", "User.Read.All" }
            : new[] { "Mail.ReadWrite", "MailboxItem.ImportExport.All", "MailboxItem.Read.All", "MailboxFolder.Read.All", "User.Read.All", "Calendars.ReadWrite", "Contacts.ReadWrite" });
        foreach (var m in _boxes) m.Selected = DemoData.Picked.Contains(m.Upn, StringComparer.OrdinalIgnoreCase);
        UpdateSelectionText();

        var step = Math.Max(1, int.Parse(d.Step));
        if (step >= 4) BuildMap();

        if (step == 5 && d.Variant == "filters") SetDemoMergeWithLimits();
        if (step == 5 && d.Variant == "calendar") { CopyMail.IsChecked = false; IncludePim.IsChecked = true; Option_Changed(this, (RoutedEventArgs)null!); }
        if (step == 5 && d.Variant == "more") { MoreExpander.IsExpanded = true; IncludeSettings.IsChecked = true; IncludeRules.IsChecked = true; }
        if (step is 6 or 8) SetDemoMergeWithLimits();

        GoTo(step);

        if (step == 6)
        {
            EstimateText.Text = Loc.T("Est_Summary", 41380.ToString("N0"), SizeText(12640), 5) + "\n" + Loc.T("Est_Time", Dur(new TimeSpan(3, 51, 0)) + "–" + Dur(new TimeSpan(8, 40, 0))).Replace("..", ".") + "\n" + Loc.T("Est_Basis");
            ReadyCard.Visibility = Visibility.Visible;
            var none = Enumerable.Range(1, 5).Select(n => new ReadinessFinding(n, false, 0, false, "user"));
            var (text, problem) = ReadinessText(d.Variant == "problem" ? none.Select(r => r.Row switch { 2 => r with { TargetUnreachable = true }, 4 => r with { TargetInboxItems = 12 }, _ => r }).ToList() : none.ToList(), merge: true);
            ShowReadiness(text, problem);
            EstimateBar.Visibility = SkipEstimateButton.Visibility = Visibility.Collapsed; _scanning = false; UpdateNav();
        }
        if (step == 7) ShowDemoCopy();
        if (step == 8) ShowDemoResults(d.Variant == "clean");

        if (d.ScreenshotPath != null)
            ContentRendered += async (_, _) =>
            {
                if (step == 5 && d.Variant == "filters") Step5.ScrollToVerticalOffset(WhereSection.TranslatePoint(new Point(), Step5).Y);
                await Task.Delay(1500);
                await Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle);
                ScreenshotWriter.Save(this, d.ScreenshotPath);
                _running = false; Close();
            };
    }

    private void SetDemoMergeWithLimits()
    {
        ModeMerge.IsChecked = true; IncludePim.IsChecked = true;
        FilterExpander.IsExpanded = true;
        FolderDeleted.IsChecked = true; FolderJunk.IsChecked = true;
        DateFilter.IsChecked = true; SinceDate.SelectedDate = new DateTime(2024, 1, 1);
        SizeFilter.IsChecked = true;
        Option_Changed(this, (RoutedEventArgs)null!);
    }

    private void ShowDemoCopy()
    {
        _running = true; _runStart = DateTime.Now;
        var rows = new (string From, string To, MailboxState State, string Msg)[]
        {
            ("alex.rivera@contoso.com", "alex.rivera@fabrikam.com", MailboxState.Done, "8,420 imported, 0 already done, 8,420 of 8,420 identical"),
            ("priya.shah@contoso.com", "priya.shah@fabrikam.com", MailboxState.Done, "12,115 imported, 0 already done, 12,115 of 12,115 identical"),
            ("morgan.chen@contoso.com", "morgan.chen@fabrikam.com", MailboxState.Running, "Copying…"),
            ("sam.patel@contoso.com", "sam.patel@fabrikam.com", MailboxState.Waiting, ""),
            ("taylor.brooks@contoso.com", "taylor.brooks@fabrikam.com", MailboxState.Waiting, ""),
        };
        _runRows.Clear();
        for (var i = 0; i < rows.Length; i++) _runRows.Add(new RunRow { Index = i + 1, Source = rows[i].From, Target = rows[i].To, State = rows[i].State, Message = rows[i].Msg });

        _folders.Clear();
        void F(string path, string kind, int items, int copied, int already, int failed, string status)
        {
            var name = kind switch { "inbox" => "Inbox", "sentitems" => "Sent Items", "drafts" => "Drafts", "deleteditems" => "Deleted Items", "archive" => "Archive", _ => path == "1.1" ? "Clients" : path == "5" ? "Projects" : "2025 reviews" };
            var r = new FolderRow { Path = path, Display = new string(' ', path.Count(c => c == '.') * 3) + name, WellKnown = kind == "user folder" ? "" : kind, Items = items, Imported = copied, AlreadyDone = already, Failed = failed, Status = status };
            _folders.Add(r);
        }
        F("1", "inbox", 3120, 3120, 0, 0, "Done"); F("1.1", "user folder", 640, 640, 0, 0, "Done"); F("2", "sentitems", 2275, 2275, 0, 0, "Done");
        F("3", "drafts", 18, 18, 0, 0, "Done"); F("4", "deleteditems", 905, 905, 0, 0, "Done"); F("5", "user folder", 1480, 1042, 0, 0, "Copying");
        F("5.1", "user folder", 760, 0, 0, 0, "Waiting"); F("6", "archive", 3900, 0, 0, 0, "Waiting");

        FolderExpander.IsExpanded = true;
        MailboxBar.Value = 420;
        RunHeadline.Text = Loc.T("Run_Headline", 5);
        EtaText.Text = Loc.T("Run_Eta", 0.42, 2, 5, Loc.T("Run_EtaLeft", Dur(new TimeSpan(1, 12, 0))), Dur(new TimeSpan(0, 52, 0)));
        PhaseText.Text = Loc.T("Run_Phase", 3, 5, Loc.T("Phase_4"));
        TotalsText.Text = Loc.T("Run_Totals", 3, 8442.ToString("N0"), 13098.ToString("N0"), 8442.ToString("N0"), 0, 0);
        UpdateNav();
    }

    private void ShowDemoResults(bool clean)
    {
        _finished = true;
        BatchOutcome Make()
        {
            MailboxProgress P(int i, string from, string to, int n, int failed, string note) =>
                new(i, new MapRow(from, to), failed > 0 ? MailboxState.Problems : MailboxState.Done,
                    new TreeOutcome(41, 5, n + failed, 0, n, failed, 0, new VerifyOutcome(n, n, 0, failed), (long)n * 310_000), note);
            return new BatchOutcome(new[]
            {
                P(1, "alex.rivera@contoso.com", "alex.rivera@fabrikam.com", 8420, 0, ""),
                P(2, "priya.shah@contoso.com", "priya.shah@fabrikam.com", 12115, clean ? 0 : 3,
                    clean ? "" : "12,115 imported, 3 failed, 0 folders with different counts, 0 messages differ, 3 not compared"),
                P(3, "morgan.chen@contoso.com", "morgan.chen@fabrikam.com", 9873, 0, ""),
                P(4, "sam.patel@contoso.com", "sam.patel@fabrikam.com", 6210, 0, ""),
                P(5, "taylor.brooks@contoso.com", "taylor.brooks@fabrikam.com", 4762, 0, ""),
            });
        }
        ShowResults(Make(), null, true, Loc.T("Opt_DefaultFolderName"), true, true, new TimeSpan(4, 12, 0));
        FileButtons.Visibility = OpenExcelButton.Visibility = OpenResultsButton.Visibility = OpenLogButton.Visibility = OpenItemsButton.Visibility = Visibility.Visible;
        GoTo(8);
    }
}
