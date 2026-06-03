using Microsoft.Playwright;
using System.Diagnostics;
using System.Text;
using System.Text.Json;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.ExceptionServices;
using System.Windows.Forms;

internal class Program
{
    private const string LoginUrl = "https://stoka.mps.hr/Vetis/login.aspx";
    private const string IzvjestajObjektiUrl = "https://stoka.mps.hr/Vetis/Veti2/frmV2IzvjestajObjekti.aspx";

    private const string ConfigFilePath = "posiljatelji.json";
    private const string IzlazniCsvFilePath = "generirani_izvjestaji.csv";
    private const string LogFilePath = "program_log.txt";

    private static StreamWriter? _logWriter;
    private static bool _sortiranjeVrijemeSlanjaPrimijenjeno;

    private const int MaxBrojPokusajaPoRetku = 3;

    // ZAJEDNIČKI SELEKTORI
    private const string ObjektDropdownSelector = "#ContentPlaceHolder1_ddlTrenutniObjekt";
    private const string VrijemeSlanjaSortLinkSelector = "a[href*=\"Sort$vrijeme_slanja\"]";
    private const string VrijemeSlanjaSortPostBackTarget = "ctl00$ContentPlaceHolder1$grdIzvjestaji";
    private const string VrijemeSlanjaSortPostBackArgument = "Sort$vrijeme_slanja";

    // HR SELEKTORI
    private const string HrNoviUnosButtonSelector = "#ContentPlaceHolder1_btnNovaDolaznaHr";
    private const string HrIdPosiljateljaSelector = "#ContentPlaceHolder1_ddlPosiljateljHr";
    private const string HrVrstaMaterijalaSelector = "#ContentPlaceHolder1_ddlDolaznaVrstaMaterijala";
    private const string HrMaterijalSelector = "#ContentPlaceHolder1_ddlDolaznaMaterijal";
    private const string HrLotSelector = "#ContentPlaceHolder1_txtDolaznaDokument";
    private const string HrKgSelector = "#ContentPlaceHolder1_txtDolaznaKolicina";
    private const string HrDodajDolaznaMaterijalButtonSelector = "#ContentPlaceHolder1_btnDodajDolaznaMaterijal";
    private const string HrDolaznaDodajMaterijalButtonSelector = "#ContentPlaceHolder1_btnDolaznaDodajMaterijal";
    private const string HrDolaznaIzvjestajSpremiButtonSelector = "#ContentPlaceHolder1_btnDolaznaIzvjestajSpremi";
    private const string HrCancelButtonSelector = "#ContentPlaceHolder1_btnCancelDolaznaHr";
    private const string HrBrisanjeButtonSelector = "#ContentPlaceHolder1_btnDolaznaHrBrisanje";
    private const string HrBrojPosiljkeLabelSelector = "#ContentPlaceHolder1_lblDolaznaBrojPosiljke";
    private const string HrPosiljateljNazivLabelSelector = "#ContentPlaceHolder1_lblDolaznaPosiljateljNaziv";

    // EU SELEKTORI
    private const string EuNoviUnosLinkSelector = "#ContentPlaceHolder1_lnkDolaznaPosiljkaEu";
    private const string EuZemljaSelector = "#ContentPlaceHolder1_ddlUnosDrzava";
    private const string EuPosiljateljObjektSelector = "#ContentPlaceHolder1_txtPosiljateljEuObjekt";
    private const string EuPosiljateljObjektAdresaSelector = "#ContentPlaceHolder1_txtPosiljateljEuObjektAdr";
    private const string EuPosiljateljSubjektSelector = "#ContentPlaceHolder1_txtPosiljateljEuSubjekt";
    private const string EuPosiljateljSubjektAdresaSelector = "#ContentPlaceHolder1_txtPosiljateljEuSubjektAdr";
    private const string EuDatumSelector = "#ContentPlaceHolder1_txtUnosEuPrispjeceDat";
    private const string EuSatiSelector = "#ContentPlaceHolder1_txtUnosEuPrispjeceSat";
    private const string EuMinuteSelector = "#ContentPlaceHolder1_txtUnosEuPrispjeceMin";
    private const string EuDodajMaterijalButtonSelector = "#ContentPlaceHolder1_btnUnosEuDodajMaterijal";
    private const string EuVrstaMaterijalaSelector = "#ContentPlaceHolder1_ddlUnosEuMaterijalGrupa";
    private const string EuMaterijalSelector = "#ContentPlaceHolder1_ddlUnosEuMaterijal";
    private const string EuLotSelector = "#ContentPlaceHolder1_txtUnosEuDokument";
    private const string EuKgSelector = "#ContentPlaceHolder1_txtUnosEuKolicina";
    private const string EuDodajStavkuButtonSelector = "#ContentPlaceHolder1_btnUnosEuDodajStavku";
    private const string EuSpremiButtonSelector = "#ContentPlaceHolder1_btnUnosEuSpremi";
    private const string EuOdustaniButtonSelector = "#ContentPlaceHolder1_btnUnosEuOdustani";
    private const string EuPrviIzvjestajPotvrdiButtonSelector = "#ContentPlaceHolder1_grdIzvjestaji_imgPotvrdi_0";
    private const string EuBrojPosiljkeLabelSelector = "#ContentPlaceHolder1_lblUnosEuPosiljke";
    private const string EuBrojPosiljkePrefix = "Pošiljka iz EU - ";

    [STAThread]
    private static async Task Main()
    {
        SakrijKonzolu();

        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        PostaviLogiranjeKonzole(LogFilePath);

        MessageBox.Show(
            "Program se uvijek može prekinuti pritiskom na \"ESC\" tipku.",
            "Panic tipka",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information
        );

        try
        {
            using var panic = new PanicButton();
            var cancellationToken = panic.Token;

            Console.WriteLine("Panic tipka aktivna: pritisni ESC za trenutni prekid izvršavanja.");

            var config = UcitajConfig(ConfigFilePath);

            Console.WriteLine($"Učitano pošiljatelja iz configa: {config.Posiljatelji.Count}");

            var dnevniUnos = DnevniUnosDialog.ShowDnevniUnosDialog(config.Posiljatelji);

            cancellationToken.ThrowIfCancellationRequested();

            if (!dnevniUnos.Confirmed)
            {
                Console.WriteLine("Korisnik je odustao od dnevnog unosa pošiljki. Program se prekida.");
                return;
            }

            var podaci = KreirajPodatkeIzDnevnogUnosa(config, dnevniUnos.Unosi);

            if (podaci.Count == 0)
            {
                MessageBox.Show(
                    "Nije unesen nijedan red za obradu.",
                    "Nema podataka",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );

                return;
            }

            Console.WriteLine($"Učitano redova za obradu iz dnevnog prozora: {podaci.Count}");

            using var playwright = await WaitOrCancelAsync(Playwright.CreateAsync(), cancellationToken);

            await using var browser = await WaitOrCancelAsync(
                playwright.Chromium.LaunchAsync(new BrowserTypeLaunchOptions
                {
                    Headless = false,
                    SlowMo = 300
                }),
                cancellationToken
            );

            using var zatvoriBrowserNaPanic = cancellationToken.Register(() =>
            {
                _ = Task.Run(async () =>
                {
                    try
                    {
                        await browser.CloseAsync();
                    }
                    catch
                    {
                        // Browser je možda već zatvoren ili Playwright više nije dostupan.
                    }
                });
            });

            cancellationToken.ThrowIfCancellationRequested();

            var page = await WaitOrCancelAsync(browser.NewPageAsync(), cancellationToken);

            page.Dialog += async (_, dialog) =>
            {
                Console.WriteLine($"Browser dialog: {dialog.Message}");
                await dialog.AcceptAsync();
            };

            await WaitOrCancelAsync(page.GotoAsync(LoginUrl), cancellationToken);

            var loginOk = await NapraviPrijavuAkoTreba(page, cancellationToken);

            if (!loginOk)
            {
                Console.WriteLine("Korisnik je odustao od prijave. Program se prekida.");
                return;
            }

            var odabraniObjekt = ObjektSelectionDialog.ShowObjectSelectionDialog();

            cancellationToken.ThrowIfCancellationRequested();

            if (!odabraniObjekt.Confirmed)
            {
                Console.WriteLine("Korisnik je odustao od odabira objekta. Program se prekida.");
                return;
            }

            Console.WriteLine($"Odabran objekt u početnom prozoru: {odabraniObjekt.Naziv} / value='{odabraniObjekt.Value}'.");
            Console.WriteLine("Otvaram drugi link...");

            await WaitOrCancelAsync(page.GotoAsync(IzvjestajObjektiUrl), cancellationToken);

            await TryWaitNetworkIdleAsync(page, cancellationToken);

            Console.WriteLine($"Odabirem objekt na stranici: {odabraniObjekt.Naziv}...");

            var objektOdabran = await OdaberiOptionAkoPostoji(
                page,
                ObjektDropdownSelector,
                odabraniObjekt.Value,
                cancellationToken
            );

            if (!objektOdabran)
            {
                MessageBox.Show(
                    $"Odabrani objekt nije pronađen u dropdownu na stranici.\n\n" +
                    $"Objekt: {odabraniObjekt.Naziv}\n" +
                    $"Value: {odabraniObjekt.Value}",
                    "Objekt nije pronađen",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );

                return;
            }

            await CekajAsync(page, 1000, cancellationToken);

            Console.WriteLine($"Odabran objekt: {odabraniObjekt.Naziv} s value='{odabraniObjekt.Value}'.");

            OsigurajIzlazniCsvHeader(IzlazniCsvFilePath);

            foreach (var podatak in podaci)
            {
                cancellationToken.ThrowIfCancellationRequested();

                Console.WriteLine("-----------------------------------");
                Console.WriteLine($"Obrađujem red: {podatak.Tip}");

                if (podatak.Tip == "HR")
                {
                    var rezultat = await ObradiHrUnos(page, podatak, cancellationToken);

                    if (rezultat != null)
                    {
                        SpremiRezultat(IzlazniCsvFilePath, rezultat);

                        Console.WriteLine($"Rezultat spremljen: {rezultat.NazivPosiljatelja} / {rezultat.BrojIzvjestaja}");

                        await KlikniHrCancelNakonUspjesnogSpremanja(page, cancellationToken);
                        await SortirajIzvjestajePoVremenuSlanjaNakonPrvogUnosa(page, cancellationToken);
                    }
                }
                else if (podatak.Tip == "EU")
                {
                    var rezultat = await ObradiEuUnos(page, podatak, cancellationToken);

                    if (rezultat != null)
                    {
                        SpremiRezultat(IzlazniCsvFilePath, rezultat);

                        Console.WriteLine($"EU rezultat spremljen: {rezultat.NazivPosiljatelja} / {rezultat.BrojIzvjestaja}");

                        await KlikniEuOdustaniNakonUspjesnogSpremanja(page, cancellationToken);
                    }
                }
                else
                {
                    Console.WriteLine($"Nepoznat tip unosa: {podatak.Tip}. Red je preskočen.");
                }
            }

            Console.WriteLine("-----------------------------------");
            Console.WriteLine("Svi podaci su obrađeni.");
            Console.WriteLine($"Izlazna tablica: {IzlazniCsvFilePath}");
            Console.WriteLine("Trenutni URL: " + page.Url);

            PrikaziZavrsetakIOtvoriCsv(IzlazniCsvFilePath);
            return;
        }
        catch (OperationCanceledException)
        {
            Console.WriteLine("Izvršavanje je prekinuto panic tipkom ESC.");
            PrikaziProgramPrekinut();
        }
        catch (Exception) when (PanicButton.GlobalCancellationRequested)
        {
            Console.WriteLine("Izvršavanje je prekinuto panic tipkom ESC.");
            PrikaziProgramPrekinut();
        }
        catch (Exception ex)
        {
            Console.WriteLine("Dogodila se greška:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);

            PrikaziProgramskuGresku(ex);
        }
    }

    private static void PostaviLogiranjeKonzole(string logFilePath)
    {
        try
        {
            var fullLogPath = Path.GetFullPath(logFilePath);
            var logDirectory = Path.GetDirectoryName(fullLogPath);

            if (!string.IsNullOrWhiteSpace(logDirectory))
            {
                Directory.CreateDirectory(logDirectory);
            }

            _logWriter = new StreamWriter(fullLogPath, append: true, Encoding.UTF8)
            {
                AutoFlush = true
            };

            var synchronizedWriter = TextWriter.Synchronized(_logWriter);

            Console.SetOut(synchronizedWriter);
            Console.SetError(synchronizedWriter);

            AppDomain.CurrentDomain.ProcessExit += (_, _) =>
            {
                try
                {
                    _logWriter?.Flush();
                    _logWriter?.Dispose();
                }
                catch
                {
                    // Ako se log ne može zatvoriti, program ionako završava.
                }
            };

            Console.WriteLine("===================================");
            Console.WriteLine($"Program pokrenut: {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
            Console.WriteLine($"Log datoteka: {fullLogPath}");
            Console.WriteLine("===================================");
        }
        catch
        {
            // Ako logiranje ne uspije, program nastavlja raditi bez log fajla.
        }
    }

    private static void SakrijKonzolu()
    {
        try
        {
            var consoleWindow = GetConsoleWindow();

            if (consoleWindow != IntPtr.Zero)
            {
                ShowWindow(consoleWindow, SwHide);
            }

            // Potpuno odspaja aplikaciju od konzole.
            // Ovo uklanja konzolu iz prikaza umjesto da ostane minimizirana.
            FreeConsole();
        }
        catch
        {
            // Ako se konzola ne može sakriti/odspojiti, program nastavlja normalno.
        }
    }

    private static void PrikaziProgramskuGresku(Exception ex)
    {
        try
        {
            MessageBox.Show(
                $"Dogodila se greška tijekom rada programa. Detalji su zapisani u log datoteku:\n{Path.GetFullPath(LogFilePath)}\n\nGreška: {ex.Message}",
                "Greška u programu",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
        }
        catch
        {
            // Ako se Windows poruka ne može prikazati, greška je već zapisana u log.
        }
    }

    private static async Task WaitOrCancelAsync(Task task, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        if (task.IsCompleted)
        {
            await task;
            cancellationToken.ThrowIfCancellationRequested();
            return;
        }

        var cancelTask = Task.Delay(Timeout.InfiniteTimeSpan, cancellationToken);
        var completedTask = await Task.WhenAny(task, cancelTask);

        if (completedTask == cancelTask)
        {
            throw new OperationCanceledException(cancellationToken);
        }

        await task;
        cancellationToken.ThrowIfCancellationRequested();
    }

    private static async Task<T> WaitOrCancelAsync<T>(Task<T> task, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        if (task.IsCompleted)
        {
            var result = await task;
            cancellationToken.ThrowIfCancellationRequested();
            return result;
        }

        var cancelTask = Task.Delay(Timeout.InfiniteTimeSpan, cancellationToken);
        var completedTask = await Task.WhenAny(task, cancelTask);

        if (completedTask == cancelTask)
        {
            throw new OperationCanceledException(cancellationToken);
        }

        var finalResult = await task;
        cancellationToken.ThrowIfCancellationRequested();
        return finalResult;
    }

    private static Task CekajAsync(IPage page, int timeoutMs, CancellationToken cancellationToken)
    {
        return WaitOrCancelAsync(page.WaitForTimeoutAsync(timeoutMs), cancellationToken);
    }

    private static void CekajEnterIliPanic(CancellationToken cancellationToken)
    {
        while (!cancellationToken.IsCancellationRequested)
        {
            try
            {
                if (Console.KeyAvailable && Console.ReadKey(true).Key == ConsoleKey.Enter)
                {
                    return;
                }
            }
            catch
            {
                return;
            }

            Thread.Sleep(100);
        }

        throw new OperationCanceledException(cancellationToken);
    }

    private static void PrikaziProgramPrekinut()
    {
        try
        {
            MessageBox.Show(
                "Program prekinut",
                "Panic tipka",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning
            );
        }
        catch
        {
            // Ako se Windows poruka ne može prikazati, prekid je već zapisan u konzolu.
        }
    }

    private static void PrikaziZavrsetakIOtvoriCsv(string csvFilePath)
    {
        try
        {
            MessageBox.Show(
                "Program je završio s radom. Nakon potvrde otvorit će se generirani izvještaj.",
                "Program završen",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information
            );

            if (!File.Exists(csvFilePath))
            {
                MessageBox.Show(
                    $"Program je završio, ali izlazna CSV datoteka nije pronađena:\n{csvFilePath}",
                    "CSV datoteka nije pronađena",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );

                return;
            }

            Process.Start(new ProcessStartInfo
            {
                FileName = Path.GetFullPath(csvFilePath),
                UseShellExecute = true
            });
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                $"Program je završio, ali nije uspjelo automatsko otvaranje CSV datoteke.\n\n{ex.Message}",
                "CSV otvaranje nije uspjelo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning
            );
        }
    }

    private static async Task<bool> NapraviPrijavuAkoTreba(IPage page, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var usernameField = page.Locator("#Login1_UserName");

        if (await usernameField.CountAsync() == 0)
        {
            Console.WriteLine("Login forma ne postoji. Korisnik je vjerojatno već prijavljen.");
            return true;
        }

        while (true)
        {
            cancellationToken.ThrowIfCancellationRequested();

            var credentials = LoginDialog.ShowLoginDialog();

            cancellationToken.ThrowIfCancellationRequested();

            if (!credentials.Confirmed)
            {
                return false;
            }

            Console.WriteLine("Login forma postoji. Radim prijavu...");

            await page.Locator("#Login1_UserName").FillAsync(credentials.Username);
            await page.Locator("#Login1_Password").FillAsync(credentials.Password);
            await page.Locator("#Login1_LoginButton").ClickAsync();

            await TryWaitNetworkIdleAsync(page, cancellationToken);
            await CekajAsync(page, 700, cancellationToken);

            var loginFailed = await page.GetByText("Vaš pokušaj prijave nije uspio.").CountAsync() > 0;

            if (loginFailed)
            {
                MessageBox.Show(
                    "Korisničko ime ili lozinka nisu ispravni. Pokušaj ponovno.",
                    "Prijava nije uspjela",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );

                continue;
            }

            Console.WriteLine("Prijava izvršena.");
            return true;
        }
    }

    private static async Task TryWaitNetworkIdleAsync(IPage page, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        try
        {
            await WaitOrCancelAsync(
                page.WaitForLoadStateAsync(LoadState.NetworkIdle, new PageWaitForLoadStateOptions
                {
                    Timeout = 10000
                }),
                cancellationToken
            );
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch
        {
            // Neke stranice nikad ne dođu u NetworkIdle stanje.
        }

        cancellationToken.ThrowIfCancellationRequested();
    }

    private static AppConfig UcitajConfig(string filePath)
    {
        if (!File.Exists(filePath))
        {
            KreirajPrimjerConfigDatoteke(filePath);

            throw new FileNotFoundException(
                $"Config datoteka nije pronađena: {filePath}.\n" +
                $"Kreirana je primjer datoteka na istoj lokaciji. Popuni je stvarnim podacima i ponovno pokreni program."
            );
        }

        var json = File.ReadAllText(filePath, Encoding.UTF8);

        var config = JsonSerializer.Deserialize<AppConfig>(
            json,
            new JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true,
                ReadCommentHandling = JsonCommentHandling.Skip,
                AllowTrailingCommas = true
            }
        );

        if (config == null)
        {
            throw new Exception("Config datoteka nije ispravna ili je prazna.");
        }

        ValidirajConfig(config);

        return config;
    }

    private static void ValidirajConfig(AppConfig config)
    {
        if (config.Posiljatelji == null || config.Posiljatelji.Count == 0)
        {
            throw new Exception("Config datoteka ne sadrži nijednog pošiljatelja.");
        }

        var dupliciraneSifre = config.Posiljatelji
            .Where(x => !string.IsNullOrWhiteSpace(x.Sifra))
            .GroupBy(x => x.Sifra.Trim(), StringComparer.OrdinalIgnoreCase)
            .Where(g => g.Count() > 1)
            .Select(g => g.Key)
            .ToList();

        if (dupliciraneSifre.Count > 0)
        {
            throw new Exception("Config sadrži duplicirane šifre pošiljatelja: " + string.Join(", ", dupliciraneSifre));
        }

        foreach (var posiljatelj in config.Posiljatelji)
        {
            posiljatelj.TrimAll();

            if (string.IsNullOrWhiteSpace(posiljatelj.Sifra))
                throw new Exception("U configu postoji pošiljatelj bez polja 'sifra'.");

            if (string.IsNullOrWhiteSpace(posiljatelj.Naziv))
                throw new Exception($"Pošiljatelj '{posiljatelj.Sifra}' nema upisan naziv.");

            if (string.IsNullOrWhiteSpace(posiljatelj.Tip))
                throw new Exception($"Pošiljatelj '{posiljatelj.Sifra}' nema upisan tip HR/EU.");

            posiljatelj.Tip = posiljatelj.Tip.ToUpperInvariant();

            if (posiljatelj.Tip != "HR" && posiljatelj.Tip != "EU")
                throw new Exception($"Pošiljatelj '{posiljatelj.Sifra}' ima neispravan tip '{posiljatelj.Tip}'. Dozvoljeno je samo HR ili EU.");
        }
    }

    private static void ValidirajPosiljateljaZaUnos(PosiljateljConfig posiljatelj)
    {
        if (posiljatelj.Tip == "HR" && string.IsNullOrWhiteSpace(posiljatelj.IDPosiljateljaValue))
            throw new Exception($"HR pošiljatelj '{posiljatelj.Naziv}' nema IDPosiljateljaValue u configu.");

        if (posiljatelj.Tip == "EU")
        {
            if (string.IsNullOrWhiteSpace(posiljatelj.ZemljaValue))
                throw new Exception($"EU pošiljatelj '{posiljatelj.Naziv}' nema ZemljaValue u configu.");

            if (string.IsNullOrWhiteSpace(posiljatelj.Adresa))
                throw new Exception($"EU pošiljatelj '{posiljatelj.Naziv}' nema adresu u configu.");
        }

        if (string.IsNullOrWhiteSpace(posiljatelj.VrstaMaterijalaValue))
            throw new Exception($"Pošiljatelj '{posiljatelj.Naziv}' nema VrstaMaterijalaValue u configu.");

        if (string.IsNullOrWhiteSpace(posiljatelj.MaterijalValue))
            throw new Exception($"Pošiljatelj '{posiljatelj.Naziv}' nema MaterijalValue u configu.");
    }

    private static List<PosiljkaPodatak> KreirajPodatkeIzDnevnogUnosa(AppConfig config, List<DnevniUnosRed> unosi)
    {
        var rezultat = new List<PosiljkaPodatak>();
        var datumIzvrsavanja = DateTime.Now.ToString("dd.MM.yyyy", CultureInfo.InvariantCulture);
        var euVrijemeIndex = 0;

        foreach (var unos in unosi)
        {
            var sifra = (unos.SifraPosiljatelja ?? "").Trim();
            var kg = (unos.KG ?? "").Trim();
            var lot = (unos.LOT ?? "").Trim();

            if (string.IsNullOrWhiteSpace(sifra) && string.IsNullOrWhiteSpace(kg) && string.IsNullOrWhiteSpace(lot))
                continue;

            var posiljatelj = config.Posiljatelji.FirstOrDefault(x =>
                string.Equals(x.Sifra, sifra, StringComparison.OrdinalIgnoreCase)
            );

            if (posiljatelj == null)
                throw new Exception($"Pošiljatelj nije pronađen u configu: {sifra}");

            ValidirajPosiljateljaZaUnos(posiljatelj);

            if (string.IsNullOrWhiteSpace(kg))
                throw new Exception($"Nije upisan KG za pošiljatelja: {posiljatelj.Naziv}");

            if (!KgIzgledaIspravno(kg))
                throw new Exception($"KG nije ispravan broj za pošiljatelja '{posiljatelj.Naziv}': {kg}");

            var jeEu = string.Equals(posiljatelj.Tip, "EU", StringComparison.OrdinalIgnoreCase);
            (string Sati, string Minute) vrijemePrispjeca = jeEu
                ? GenerirajEuVrijemePrispjeca(euVrijemeIndex++)
                : ("", "");

            rezultat.Add(new PosiljkaPodatak
            {
                Tip = posiljatelj.Tip.ToUpperInvariant(),
                IDPosiljateljaValue = posiljatelj.IDPosiljateljaValue,
                ZemljaValue = posiljatelj.ZemljaValue,
                NazivPosiljatelja = posiljatelj.Naziv,
                Adresa = posiljatelj.Adresa,
                Datum = jeEu ? datumIzvrsavanja : "",
                Sati = jeEu ? vrijemePrispjeca.Sati : "",
                Minute = jeEu ? vrijemePrispjeca.Minute : "",
                VrstaMaterijalaValue = posiljatelj.VrstaMaterijalaValue,
                MaterijalValue = posiljatelj.MaterijalValue,
                LOT = string.IsNullOrWhiteSpace(lot) ? posiljatelj.DefaultLot : lot,
                KG = kg
            });
        }

        return rezultat;
    }

    private static (string Sati, string Minute) GenerirajEuVrijemePrispjeca(int redniBrojEuPosiljke)
    {
        const int pocetniSat = 8;
        const int zadnjiSat = 11;
        const int korakMinuta = 5;

        var brojSlotova = ((zadnjiSat - pocetniSat + 1) * 60) / korakMinuta;
        var slot = Math.Abs(redniBrojEuPosiljke) % brojSlotova;
        var ukupnoMinuta = (pocetniSat * 60) + (slot * korakMinuta);

        var sati = ukupnoMinuta / 60;
        var minute = ukupnoMinuta % 60;

        return (
            sati.ToString("00", CultureInfo.InvariantCulture),
            minute.ToString("00", CultureInfo.InvariantCulture)
        );
    }

    private static bool KgIzgledaIspravno(string kg)
    {
        if (string.IsNullOrWhiteSpace(kg))
            return false;

        var normalized = kg.Trim().Replace(',', '.');

        return decimal.TryParse(
            normalized,
            NumberStyles.Number,
            CultureInfo.InvariantCulture,
            out _
        );
    }

    private static void KreirajPrimjerConfigDatoteke(string filePath)
    {
        try
        {
            var primjer = new AppConfig
            {
                Postavke = new ConfigPostavke(),
                Posiljatelji = new List<PosiljateljConfig>
                {
                    new PosiljateljConfig
                    {
                        Sifra = "HR_PRIMJER_1",
                        Naziv = "Naziv HR pošiljatelja",
                        Tip = "HR",
                        IDPosiljateljaValue = "OVDJE_UPISI_VALUE_IZ_DROPDOWNA",
                        ZemljaValue = "",
                        Adresa = "",
                        VrstaMaterijalaValue = "OVDJE_UPISI_VALUE_VRSTE_MATERIJALA",
                        MaterijalValue = "OVDJE_UPISI_VALUE_MATERIJALA",
                        DefaultLot = "LOT-001"
                    },
                    new PosiljateljConfig
                    {
                        Sifra = "EU_PRIMJER_1",
                        Naziv = "Naziv EU pošiljatelja",
                        Tip = "EU",
                        IDPosiljateljaValue = "",
                        ZemljaValue = "OVDJE_UPISI_VALUE_ZEMLJE",
                        Adresa = "Adresa EU pošiljatelja",
                        VrstaMaterijalaValue = "OVDJE_UPISI_VALUE_VRSTE_MATERIJALA",
                        MaterijalValue = "OVDJE_UPISI_VALUE_MATERIJALA",
                        DefaultLot = "LOT-001"
                    }
                }
            };

            var json = JsonSerializer.Serialize(
                primjer,
                new JsonSerializerOptions
                {
                    WriteIndented = true
                }
            );

            File.WriteAllText(filePath, json, Encoding.UTF8);
        }
        catch
        {
            // Ako primjer configa nije moguće kreirati, glavna greška će svejedno biti prikazana korisniku.
        }
    }

    private static async Task<bool> SelectOptionValuePostoji(IPage page, string selector, string value, CancellationToken cancellationToken)
    {
        var stvarnaVrijednost = await CekajDaOptionValuePostoji(
            page,
            selector,
            value,
            cancellationToken
        );

        return !string.IsNullOrWhiteSpace(stvarnaVrijednost);
    }

    private static async Task<bool> OdaberiOptionAkoPostoji(IPage page, string selector, string value, CancellationToken cancellationToken)
    {
        var stvarnaVrijednost = await CekajDaOptionValuePostoji(
            page,
            selector,
            value,
            cancellationToken
        );

        if (string.IsNullOrWhiteSpace(stvarnaVrijednost))
            return false;

        var dropdown = page.Locator(selector);

        await WaitOrCancelAsync(
            dropdown.SelectOptionAsync(stvarnaVrijednost),
            cancellationToken
        );

        return true;
    }

    private static async Task<string?> CekajDaOptionValuePostoji(
        IPage page,
        string selector,
        string value,
        CancellationToken cancellationToken,
        int timeoutMs = 20000
    )
    {
        cancellationToken.ThrowIfCancellationRequested();

        var trazenaVrijednost = NormalizirajDropdownValue(value);

        if (string.IsNullOrWhiteSpace(trazenaVrijednost))
            return null;

        var dropdown = page.Locator(selector);

        await WaitOrCancelAsync(
            dropdown.WaitForAsync(new LocatorWaitForOptions
            {
                State = WaitForSelectorState.Attached,
                Timeout = timeoutMs
            }),
            cancellationToken
        );

        var start = DateTime.UtcNow;
        string zadnjeOpcije = "";

        while ((DateTime.UtcNow - start).TotalMilliseconds < timeoutMs)
        {
            cancellationToken.ThrowIfCancellationRequested();

            var stvarnaVrijednost = await WaitOrCancelAsync(
                dropdown.EvaluateAsync<string>(
                    @"(select, value) => {
                        const wanted = String(value ?? '').trim();
                        const options = Array.from(select.options || []);
                        const match = options.find(option => String(option.value ?? '').trim() === wanted);
                        return match ? String(match.value ?? '') : '';
                    }",
                    trazenaVrijednost
                ),
                cancellationToken
            );

            if (!string.IsNullOrWhiteSpace(stvarnaVrijednost))
            {
                return stvarnaVrijednost;
            }

            zadnjeOpcije = await WaitOrCancelAsync(
                dropdown.EvaluateAsync<string>(
                    @"select => Array.from(select.options || [])
                        .map(option => `${String(option.value ?? '').trim()} = ${String(option.textContent ?? '').trim()}`)
                        .filter(x => x.length > 3)
                        .slice(0, 80)
                        .join(' | ')"
                ),
                cancellationToken
            );

            await CekajAsync(page, 250, cancellationToken);
        }

        Console.WriteLine($"Dropdown opcija value='{trazenaVrijednost}' nije pronađena za selector: {selector}");

        if (!string.IsNullOrWhiteSpace(zadnjeOpcije))
        {
            Console.WriteLine("Dostupne dropdown opcije:");
            Console.WriteLine(zadnjeOpcije);
        }
        else
        {
            Console.WriteLine("Dropdown nema učitanih opcija ili ih nije moguće pročitati.");
        }

        return null;
    }

    private static string NormalizirajDropdownValue(string value)
    {
        return (value ?? "").Trim();
    }

    private static async Task SortirajIzvjestajePoVremenuSlanjaNakonPrvogUnosa(IPage page, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        if (_sortiranjeVrijemeSlanjaPrimijenjeno)
        {
            return;
        }

        try
        {
            Console.WriteLine("Nakon prvog uspješnog unosa sortiram izvještaje po stupcu 'Vrijeme slanja najave pošiljke' dva puta, tako da najnoviji izvještaj bude na vrhu...");

            for (var klik = 1; klik <= 2; klik++)
            {
                cancellationToken.ThrowIfCancellationRequested();

                Console.WriteLine($"Sortiranje po vremenu slanja, klik {klik}/2...");

                var sortiranjePokrenuto = await KlikniSortVrijemeSlanjaAsync(page, cancellationToken);

                if (!sortiranjePokrenuto)
                {
                    Console.WriteLine("Upozorenje: nije moguće pokrenuti sortiranje po vremenu slanja.");
                    return;
                }

                await TryWaitNetworkIdleAsync(page, cancellationToken);
                await CekajAsync(page, 1500, cancellationToken);
            }

            _sortiranjeVrijemeSlanjaPrimijenjeno = true;
            Console.WriteLine("Sortiranje po stupcu 'Vrijeme slanja najave pošiljke' je primijenjeno dva puta. Najnoviji izvještaj bi trebao biti na vrhu.");
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            Console.WriteLine("Upozorenje: nije uspjelo sortiranje po stupcu 'Vrijeme slanja najave pošiljke'. Program nastavlja raditi.");
            Console.WriteLine(ex.Message);
        }
    }

    private static async Task<bool> KlikniSortVrijemeSlanjaAsync(IPage page, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var sortLink = page.Locator(VrijemeSlanjaSortLinkSelector);
        var brojLinkova = 0;
        var start = DateTime.UtcNow;

        while ((DateTime.UtcNow - start).TotalMilliseconds < 15000)
        {
            cancellationToken.ThrowIfCancellationRequested();

            brojLinkova = await WaitOrCancelAsync(sortLink.CountAsync(), cancellationToken);

            if (brojLinkova > 0)
            {
                break;
            }

            await CekajAsync(page, 250, cancellationToken);
        }

        if (brojLinkova == 1)
        {
            await WaitOrCancelAsync(
                sortLink.ClickAsync(new LocatorClickOptions
                {
                    Timeout = 10000
                }),
                cancellationToken
            );

            return true;
        }

        if (brojLinkova > 1)
        {
            return await WaitOrCancelAsync(
                page.EvaluateAsync<bool>(
                    @"selector => {
                        const link = document.querySelector(selector);
                        if (link && typeof link.click === 'function') {
                            link.click();
                            return true;
                        }

                        return false;
                    }",
                    VrijemeSlanjaSortLinkSelector
                ),
                cancellationToken
            );
        }

        Console.WriteLine("Sort link nije pronađen preko href selektora. Pokušavam direktni ASP.NET __doPostBack...");

        return await WaitOrCancelAsync(
            page.EvaluateAsync<bool>(
                @"args => {
                    if (typeof __doPostBack === 'function') {
                        __doPostBack(args.target, args.argument);
                        return true;
                    }

                    return false;
                }",
                new
                {
                    target = VrijemeSlanjaSortPostBackTarget,
                    argument = VrijemeSlanjaSortPostBackArgument
                }
            ),
            cancellationToken
        );
    }

    private static async Task KlikniEuOdustaniNakonUspjesnogSpremanja(IPage page, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var odustaniButton = page.Locator(EuOdustaniButtonSelector);

        try
        {
            Console.WriteLine("Zatvaram EU prozorčić nakon spremanja rezultata u CSV...");

            await WaitOrCancelAsync(
                odustaniButton.WaitForAsync(new LocatorWaitForOptions
                {
                    State = WaitForSelectorState.Visible,
                    Timeout = 10000
                }),
                cancellationToken
            );

            await WaitOrCancelAsync(
                odustaniButton.ClickAsync(),
                cancellationToken
            );

            await TryWaitNetworkIdleAsync(page, cancellationToken);
            await CekajAsync(page, 1000, cancellationToken);

            Console.WriteLine("EU prozorčić zatvoren nakon spremanja izvještaja u CSV.");
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            Console.WriteLine("Upozorenje: EU izvještaj je spremljen u CSV, ali EU prozorčić nije automatski zatvoren.");
            Console.WriteLine(ex.Message);
        }
    }

    private static async Task KlikniHrCancelNakonUspjesnogSpremanja(IPage page, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var cancelButton = page.Locator(HrCancelButtonSelector);

        try
        {
            await WaitOrCancelAsync(
                cancelButton.WaitForAsync(new LocatorWaitForOptions
                {
                    State = WaitForSelectorState.Visible,
                    Timeout = 10000
                }),
                cancellationToken
            );

            await WaitOrCancelAsync(
                cancelButton.ClickAsync(),
                cancellationToken
            );

            await TryWaitNetworkIdleAsync(page, cancellationToken);
            await CekajAsync(page, 1000, cancellationToken);

            Console.WriteLine("HR prozorčić zatvoren nakon spremanja izvještaja.");
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            Console.WriteLine("Upozorenje: HR izvještaj je spremljen u CSV, ali prozorčić nije automatski zatvoren.");
            Console.WriteLine(ex.Message);
        }
    }

    private static async Task KlikniHrCancelAkoPostoji(IPage page, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var cancelButton = page.Locator(HrCancelButtonSelector);

        if (await WaitOrCancelAsync(cancelButton.CountAsync(), cancellationToken) > 0 &&
            await WaitOrCancelAsync(cancelButton.IsVisibleAsync(), cancellationToken))
        {
            await cancelButton.ClickAsync();

            await TryWaitNetworkIdleAsync(page, cancellationToken);
            await CekajAsync(page, 500, cancellationToken);
        }
    }

    private static async Task<bool> KlikniHrBrisanjeAkoPostoji(IPage page, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var brisanjeButton = page.Locator(HrBrisanjeButtonSelector);

        if (await WaitOrCancelAsync(brisanjeButton.CountAsync(), cancellationToken) > 0 &&
            await WaitOrCancelAsync(brisanjeButton.IsVisibleAsync(), cancellationToken))
        {
            await brisanjeButton.ClickAsync();

            await TryWaitNetworkIdleAsync(page, cancellationToken);
            await CekajAsync(page, 1000, cancellationToken);

            return true;
        }

        return false;
    }

    private static void PrikaziHrGresku(PosiljkaPodatak podatak, string nazivPolja, string value)
    {
        MessageBox.Show(
            $"Preskačem ovaj HR red jer u dropdownu ne postoji vrijednost za: {nazivPolja}.\n\n" +
            $"ID pošiljatelja: {podatak.IDPosiljateljaValue}\n" +
            $"VrstaMaterijalaValue: {podatak.VrstaMaterijalaValue}\n" +
            $"MaterijalValue: {podatak.MaterijalValue}\n" +
            $"Problematična vrijednost: {value}\n" +
            $"LOT: {podatak.LOT}\n" +
            $"KG: {podatak.KG}\n\n" +
            $"Provjeri posiljatelji.json ili dnevni unos u prozoru.",
            "Nedostaje ili je pogrešan podatak",
            MessageBoxButtons.OK,
            MessageBoxIcon.Warning
        );
    }

    private static void PrikaziEuGresku(PosiljkaPodatak podatak, string nazivPolja, string value)
    {
        MessageBox.Show(
            $"Preskačem ovaj EU red jer u dropdownu ne postoji vrijednost za: {nazivPolja}.\n\n" +
            $"ZemljaValue: {podatak.ZemljaValue}\n" +
            $"Naziv pošiljatelja: {podatak.NazivPosiljatelja}\n" +
            $"Adresa: {podatak.Adresa}\n" +
            $"Datum: {podatak.Datum}\n" +
            $"Sati: {podatak.Sati}\n" +
            $"Minute: {podatak.Minute}\n" +
            $"VrstaMaterijalaValue: {podatak.VrstaMaterijalaValue}\n" +
            $"MaterijalValue: {podatak.MaterijalValue}\n" +
            $"Problematična vrijednost: {value}\n" +
            $"LOT: {podatak.LOT}\n" +
            $"KG: {podatak.KG}\n\n" +
            $"Provjeri posiljatelji.json ili dnevni unos u prozoru.",
            "Nedostaje ili je pogrešan podatak",
            MessageBoxButtons.OK,
            MessageBoxIcon.Warning
        );
    }

    private static async Task<IzvjestajRezultat?> ObradiHrUnos(IPage page, PosiljkaPodatak podatak, CancellationToken cancellationToken)
    {
        for (var pokusaj = 1; pokusaj <= MaxBrojPokusajaPoRetku; pokusaj++)
        {
            cancellationToken.ThrowIfCancellationRequested();

            Console.WriteLine($"Otvaram HR unos. Pokušaj {pokusaj}/{MaxBrojPokusajaPoRetku}...");

            await page.Locator(HrNoviUnosButtonSelector).ClickAsync();

            await CekajAsync(page, 1000, cancellationToken);

            Console.WriteLine("HR unos otvoren.");
            Console.WriteLine("Popunjavam HR unos...");

            await page.Locator(HrIdPosiljateljaSelector)
                .SelectOptionAsync(podatak.IDPosiljateljaValue);

            await page.Locator(HrDodajDolaznaMaterijalButtonSelector).ClickAsync();

            await TryWaitNetworkIdleAsync(page, cancellationToken);
            await CekajAsync(page, 500, cancellationToken);

            Console.WriteLine("Kliknut gumb za dodavanje dolaznog materijala.");

            var vrstaMaterijalaPostoji = await OdaberiOptionAkoPostoji(
                page,
                HrVrstaMaterijalaSelector,
                podatak.VrstaMaterijalaValue,
                cancellationToken
            );

            if (!vrstaMaterijalaPostoji)
            {
                Console.WriteLine($"Greška: ne postoji VrstaMaterijalaValue '{podatak.VrstaMaterijalaValue}'.");

                await KlikniHrCancelAkoPostoji(page, cancellationToken);

                PrikaziHrGresku(
                    podatak,
                    "Vrsta materijala",
                    podatak.VrstaMaterijalaValue
                );

                return null;
            }

            await CekajAsync(page, 300, cancellationToken);

            var materijalPostoji = await OdaberiOptionAkoPostoji(
                page,
                HrMaterijalSelector,
                podatak.MaterijalValue,
                cancellationToken
            );

            if (!materijalPostoji)
            {
                Console.WriteLine($"Greška: ne postoji MaterijalValue '{podatak.MaterijalValue}'.");

                await KlikniHrCancelAkoPostoji(page, cancellationToken);

                PrikaziHrGresku(
                    podatak,
                    "Materijal",
                    podatak.MaterijalValue
                );

                return null;
            }

            await page.Locator(HrLotSelector).FillAsync(podatak.LOT);
            await page.Locator(HrKgSelector).FillAsync(podatak.KG);

            Console.WriteLine($"ID pošiljatelja: {podatak.IDPosiljateljaValue}");
            Console.WriteLine($"Vrsta materijala value: {podatak.VrstaMaterijalaValue}");
            Console.WriteLine($"Materijal value: {podatak.MaterijalValue}");
            Console.WriteLine($"LOT: {podatak.LOT}");
            Console.WriteLine($"KG: {podatak.KG}");

            Console.WriteLine("Klikam dodavanje materijala...");

            await page.Locator(HrDolaznaDodajMaterijalButtonSelector).ClickAsync();

            await TryWaitNetworkIdleAsync(page, cancellationToken);
            await CekajAsync(page, 700, cancellationToken);

            Console.WriteLine("Čekam gumb za spremanje izvještaja...");

            await page.Locator(HrDolaznaIzvjestajSpremiButtonSelector).WaitForAsync(new LocatorWaitForOptions
            {
                State = WaitForSelectorState.Visible,
                Timeout = 20000
            });

            Console.WriteLine("Klikam spremanje izvještaja...");

            await page.Locator(HrDolaznaIzvjestajSpremiButtonSelector).ClickAsync();

            await TryWaitNetworkIdleAsync(page, cancellationToken);
            await CekajAsync(page, 1000, cancellationToken);

            Console.WriteLine("Čekam broj pošiljke...");

            var brojPosiljke = await CekajDaSePojaviBrojPosiljke(page, cancellationToken);

            Console.WriteLine($"Dohvaćen broj pošiljke: {brojPosiljke}");

            if (BrojPosiljkeJeNula(brojPosiljke))
            {
                Console.WriteLine("Broj pošiljke je 0. Unos nije prošao. Brišem HR unos i ponavljam isti red.");

                var obrisano = await KlikniHrBrisanjeAkoPostoji(page, cancellationToken);

                if (!obrisano)
                {
                    Console.WriteLine("Gumb za brisanje nije pronađen. Pokušavam zatvoriti HR unos.");
                    await KlikniHrCancelAkoPostoji(page, cancellationToken);
                }

                if (pokusaj == MaxBrojPokusajaPoRetku)
                {
                    MessageBox.Show(
                        $"HR red nije uspješno spremljen ni nakon {MaxBrojPokusajaPoRetku} pokušaja.\n\n" +
                        $"ID pošiljatelja: {podatak.IDPosiljateljaValue}\n" +
                        $"VrstaMaterijalaValue: {podatak.VrstaMaterijalaValue}\n" +
                        $"MaterijalValue: {podatak.MaterijalValue}\n" +
                        $"LOT: {podatak.LOT}\n" +
                        $"KG: {podatak.KG}\n\n" +
                        $"Zadnji dobiveni broj pošiljke bio je 0.",
                        "Unos nije uspio",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );

                    return null;
                }

                continue;
            }

            var nazivPosiljatelja = await DohvatiTekstAkoPostoji(page, HrPosiljateljNazivLabelSelector, cancellationToken);

            if (string.IsNullOrWhiteSpace(nazivPosiljatelja))
            {
                nazivPosiljatelja = podatak.IDPosiljateljaValue;
            }

            Console.WriteLine($"Naziv pošiljatelja: {nazivPosiljatelja}");
            Console.WriteLine($"Broj izvještaja: {brojPosiljke}");

            return new IzvjestajRezultat(
                nazivPosiljatelja,
                brojPosiljke
            );
        }

        return null;
    }

    private static async Task<IzvjestajRezultat?> ObradiEuUnos(IPage page, PosiljkaPodatak podatak, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        Console.WriteLine("Otvaram EU unos...");

        await page.Locator(EuNoviUnosLinkSelector).ClickAsync();

        Console.WriteLine("Čekam da se otvori EU prozor...");

        await page.Locator(EuZemljaSelector).WaitForAsync(new LocatorWaitForOptions
        {
            State = WaitForSelectorState.Visible,
            Timeout = 20000
        });

        await CekajAsync(page, 500, cancellationToken);

        Console.WriteLine("EU prozor otvoren.");
        Console.WriteLine("Popunjavam EU unos...");

        var zemljaPostoji = await OdaberiOptionAkoPostoji(
            page,
            EuZemljaSelector,
            podatak.ZemljaValue,
            cancellationToken
        );

        if (!zemljaPostoji)
        {
            Console.WriteLine($"Greška: ne postoji ZemljaValue '{podatak.ZemljaValue}'.");

            PrikaziEuGresku(
                podatak,
                "Država / zemlja",
                podatak.ZemljaValue
            );

            return null;
        }

        await page.Locator(EuPosiljateljObjektSelector)
            .FillAsync(podatak.NazivPosiljatelja);

        await page.Locator(EuPosiljateljObjektAdresaSelector)
            .FillAsync(podatak.Adresa);

        await page.Locator(EuPosiljateljSubjektSelector)
            .FillAsync(podatak.NazivPosiljatelja);

        await page.Locator(EuPosiljateljSubjektAdresaSelector)
            .FillAsync(podatak.Adresa);

        await page.Locator(EuDatumSelector)
            .FillAsync(podatak.Datum);

        await page.Locator(EuSatiSelector)
            .FillAsync(podatak.Sati);

        await page.Locator(EuMinuteSelector)
            .FillAsync(podatak.Minute);

        Console.WriteLine("Osnovni EU podaci uneseni.");

        await page.Locator(EuDodajMaterijalButtonSelector).ClickAsync();

        await TryWaitNetworkIdleAsync(page, cancellationToken);
        await CekajAsync(page, 700, cancellationToken);

        Console.WriteLine("Otvorena EU polja za materijal.");

        var vrstaMaterijalaPostoji = await OdaberiOptionAkoPostoji(
            page,
            EuVrstaMaterijalaSelector,
            podatak.VrstaMaterijalaValue,
            cancellationToken
        );

        if (!vrstaMaterijalaPostoji)
        {
            Console.WriteLine($"Greška: ne postoji EU VrstaMaterijalaValue '{podatak.VrstaMaterijalaValue}'.");

            PrikaziEuGresku(
                podatak,
                "Vrsta materijala",
                podatak.VrstaMaterijalaValue
            );

            return null;
        }

        await CekajAsync(page, 300, cancellationToken);

        var materijalPostoji = await OdaberiOptionAkoPostoji(
            page,
            EuMaterijalSelector,
            podatak.MaterijalValue,
            cancellationToken
        );

        if (!materijalPostoji)
        {
            Console.WriteLine($"Greška: ne postoji EU MaterijalValue '{podatak.MaterijalValue}'.");

            PrikaziEuGresku(
                podatak,
                "Materijal",
                podatak.MaterijalValue
            );

            return null;
        }

        await page.Locator(EuLotSelector)
            .FillAsync(podatak.LOT);

        await page.Locator(EuKgSelector)
            .FillAsync(podatak.KG);

        Console.WriteLine("EU materijal popunjen.");

        await page.Locator(EuDodajStavkuButtonSelector).ClickAsync();

        await TryWaitNetworkIdleAsync(page, cancellationToken);
        await CekajAsync(page, 700, cancellationToken);

        Console.WriteLine("EU stavka dodana.");

        Console.WriteLine("Spremam EU izvještaj...");

        await page.Locator(EuSpremiButtonSelector).ClickAsync();

        await TryWaitNetworkIdleAsync(page, cancellationToken);
        await CekajAsync(page, 1000, cancellationToken);

        await TryConfirmPopupWithEnterAsync(page, cancellationToken);

        await CekajAsync(page, 1000, cancellationToken);

        Console.WriteLine("EU izvještaj spremljen.");

        await SortirajIzvjestajePoVremenuSlanjaNakonPrvogUnosa(page, cancellationToken);

        var brojEuIzvjestaja = await DohvatiBrojEuIzvjestajaNakonSpremanja(page, cancellationToken);

        var nazivZaIzlaz = podatak.NazivPosiljatelja;

        if (string.IsNullOrWhiteSpace(nazivZaIzlaz))
        {
            nazivZaIzlaz = await DohvatiValueAkoPostoji(page, EuPosiljateljObjektSelector, cancellationToken);
        }

        return new IzvjestajRezultat(
            nazivZaIzlaz,
            brojEuIzvjestaja
        );
    }

    private static async Task<string> DohvatiBrojEuIzvjestajaNakonSpremanja(IPage page, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        try
        {
            Console.WriteLine("Tražim prvi EU izvještaj u tablici za dohvat broja pošiljke...");

            var potvrdiButton = page.Locator(EuPrviIzvjestajPotvrdiButtonSelector);

            await WaitOrCancelAsync(
                potvrdiButton.WaitForAsync(new LocatorWaitForOptions
                {
                    State = WaitForSelectorState.Visible,
                    Timeout = 20000
                }),
                cancellationToken
            );

            await WaitOrCancelAsync(
                potvrdiButton.ClickAsync(),
                cancellationToken
            );

            await TryWaitNetworkIdleAsync(page, cancellationToken);
            await CekajAsync(page, 1000, cancellationToken);

            Console.WriteLine("Otvoren EU izvještaj iz tablice. Čitam broj pošiljke...");

            var brojLabel = page.Locator(EuBrojPosiljkeLabelSelector);

            await WaitOrCancelAsync(
                brojLabel.WaitForAsync(new LocatorWaitForOptions
                {
                    State = WaitForSelectorState.Visible,
                    Timeout = 20000
                }),
                cancellationToken
            );

            var puniTekst = (await WaitOrCancelAsync(brojLabel.InnerTextAsync(), cancellationToken)).Trim();
            var brojIzvjestaja = IzvuciEuBrojIzvjestaja(puniTekst);

            Console.WriteLine($"EU label tekst: {puniTekst}");
            Console.WriteLine($"Dohvaćen EU broj izvještaja: {brojIzvjestaja}");

            return brojIzvjestaja;
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            Console.WriteLine("Upozorenje: EU izvještaj je spremljen, ali broj izvještaja nije automatski dohvaćen.");
            Console.WriteLine(ex.Message);
            return "";
        }
    }

    private static string IzvuciEuBrojIzvjestaja(string tekst)
    {
        var vrijednost = (tekst ?? "").Trim();

        if (string.IsNullOrWhiteSpace(vrijednost))
            return "";

        if (vrijednost.StartsWith(EuBrojPosiljkePrefix, StringComparison.OrdinalIgnoreCase))
        {
            return vrijednost.Substring(EuBrojPosiljkePrefix.Length).Trim();
        }

        var deuIndex = vrijednost.IndexOf("dEU-", StringComparison.OrdinalIgnoreCase);

        if (deuIndex >= 0)
        {
            return vrijednost.Substring(deuIndex).Trim();
        }

        return vrijednost;
    }

    private static async Task TryConfirmPopupWithEnterAsync(IPage page, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        try
        {
            await page.Keyboard.PressAsync("Enter");
            await CekajAsync(page, 500, cancellationToken);
        }
        catch
        {
            // Ako je popup bio browser alert, page.Dialog handler ga već automatski potvrđuje.
        }
    }

    private static async Task<string> CekajDaSePojaviBrojPosiljke(IPage page, CancellationToken cancellationToken, int timeoutMs = 25000)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var label = page.Locator(HrBrojPosiljkeLabelSelector);

        await WaitOrCancelAsync(
            label.WaitForAsync(new LocatorWaitForOptions
            {
                State = WaitForSelectorState.Visible,
                Timeout = timeoutMs
            }),
            cancellationToken
        );

        var start = DateTime.UtcNow;
        var zadnjiTekst = "";

        while ((DateTime.UtcNow - start).TotalMilliseconds < timeoutMs)
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (await WaitOrCancelAsync(label.CountAsync(), cancellationToken) > 0)
            {
                zadnjiTekst = (await WaitOrCancelAsync(label.InnerTextAsync(), cancellationToken)).Trim();

                if (!string.IsNullOrWhiteSpace(zadnjiTekst) && zadnjiTekst != "0")
                {
                    return zadnjiTekst;
                }
            }

            await CekajAsync(page, 500, cancellationToken);
        }

        return string.IsNullOrWhiteSpace(zadnjiTekst) ? "0" : zadnjiTekst;
    }

    private static bool BrojPosiljkeJeNula(string brojPosiljke)
    {
        return string.Equals(
            brojPosiljke.Trim(),
            "0",
            StringComparison.OrdinalIgnoreCase
        );
    }

    private static async Task<string> DohvatiTekstAkoPostoji(IPage page, string selector, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var element = page.Locator(selector);

        if (await WaitOrCancelAsync(element.CountAsync(), cancellationToken) == 0)
            return "";

        await WaitOrCancelAsync(
            element.WaitForAsync(new LocatorWaitForOptions
            {
                State = WaitForSelectorState.Visible,
                Timeout = 10000
            }),
            cancellationToken
        );

        return (await WaitOrCancelAsync(element.InnerTextAsync(), cancellationToken)).Trim();
    }

    private static async Task<string> DohvatiValueAkoPostoji(IPage page, string selector, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var element = page.Locator(selector);

        if (await WaitOrCancelAsync(element.CountAsync(), cancellationToken) == 0)
            return "";

        return await WaitOrCancelAsync(element.InputValueAsync(), cancellationToken);
    }

    private const string IzlazniCsvHeader = "NazivPosiljatelja;BrojIzvjestaja;DatumVrijemeUnosa";
    private const string StariIzlazniCsvHeader = "NazivPosiljatelja;BrojIzvjestaja";

    private static void OsigurajIzlazniCsvHeader(string filePath)
    {
        var fullPath = Path.GetFullPath(filePath);
        var directory = Path.GetDirectoryName(fullPath);

        if (!string.IsNullOrWhiteSpace(directory))
        {
            Directory.CreateDirectory(directory);
        }

        if (!File.Exists(fullPath) || new FileInfo(fullPath).Length == 0)
        {
            File.WriteAllText(fullPath, IzlazniCsvHeader + Environment.NewLine, Encoding.UTF8);
            return;
        }

        var lines = File.ReadAllLines(fullPath, Encoding.UTF8).ToList();

        if (lines.Count == 0)
        {
            File.WriteAllText(fullPath, IzlazniCsvHeader + Environment.NewLine, Encoding.UTF8);
            return;
        }

        var prviRed = (lines[0] ?? "").Trim().TrimStart('\uFEFF');

        if (string.Equals(prviRed, IzlazniCsvHeader, StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        if (string.Equals(prviRed, StariIzlazniCsvHeader, StringComparison.OrdinalIgnoreCase))
        {
            var migriraniRedovi = new List<string>
            {
                IzlazniCsvHeader
            };

            foreach (var line in lines.Skip(1))
            {
                if (string.IsNullOrWhiteSpace(line))
                    continue;

                // Stari rezultati nisu imali datum/vrijeme, pa zadnji stupac ostaje prazan.
                migriraniRedovi.Add(line + ";");
            }

            File.WriteAllLines(fullPath, migriraniRedovi, Encoding.UTF8);
            return;
        }

        // Ako postoji datoteka s neočekivanim headerom, ne brišemo je.
        // Napravimo backup i krenemo s ispravnim izlaznim CSV-om.
        var backupPath = fullPath + $".backup_{DateTime.Now:yyyyMMdd_HHmmss}";
        File.Copy(fullPath, backupPath, overwrite: false);
        File.WriteAllText(fullPath, IzlazniCsvHeader + Environment.NewLine, Encoding.UTF8);

        Console.WriteLine($"Upozorenje: postojeći izlazni CSV imao je neočekivan header. Napravljen je backup: {backupPath}");
    }

    private static void SpremiRezultat(string filePath, IzvjestajRezultat rezultat)
    {
        OsigurajIzlazniCsvHeader(filePath);

        var datumVrijemeUnosa = DateTime.Now.ToString("dd.MM.yyyy HH:mm:ss");

        var line =
            $"{CsvEscape(rezultat.NazivPosiljatelja)};" +
            $"{CsvEscape(rezultat.BrojIzvjestaja)};" +
            $"{CsvEscape(datumVrijemeUnosa)}";

        File.AppendAllText(
            Path.GetFullPath(filePath),
            line + Environment.NewLine,
            Encoding.UTF8
        );
    }

    private static string CsvEscape(string value)
    {
        value ??= "";

        if (value.Contains(';') || value.Contains('"') || value.Contains('\n') || value.Contains('\r'))
        {
            return "\"" + value.Replace("\"", "\"\"") + "\"";
        }

        return value;
    }

    private const int SwHide = 0;

    [DllImport("kernel32.dll")]
    private static extern IntPtr GetConsoleWindow();

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool FreeConsole();

    [DllImport("user32.dll")]
    private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
}

public record LoginCredentials(bool Confirmed, string Username, string Password);

public record IzvjestajRezultat(string NazivPosiljatelja, string BrojIzvjestaja);

public record ObjektOdabir(bool Confirmed, string Naziv, string Value);

public record DnevniUnosRezultat(bool Confirmed, List<DnevniUnosRed> Unosi);

public class AppConfig
{
    public ConfigPostavke Postavke { get; set; } = new();
    public List<PosiljateljConfig> Posiljatelji { get; set; } = new();
}

public class ConfigPostavke
{
    public string EuDatum { get; set; } = "AUTO_DANAS";
    public string EuVrijeme { get; set; } = "AUTO_08_00_DO_11_55_KORAK_5_MINUTA";
    public string Napomena { get; set; } = "Datum i vrijeme EU pošiljki program generira automatski pri pokretanju programa.";
}

public class PosiljateljConfig
{
    public string Sifra { get; set; } = "";
    public string Naziv { get; set; } = "";
    public string Tip { get; set; } = "";

    public string IDPosiljateljaValue { get; set; } = "";
    public string ZemljaValue { get; set; } = "";
    public string Adresa { get; set; } = "";

    public string VrstaMaterijalaValue { get; set; } = "";
    public string MaterijalValue { get; set; } = "";

    public string DefaultLot { get; set; } = "";
    public string NazivZaPrikaz => $"{Naziv} ({Tip})";

    public void TrimAll()
    {
        Sifra = (Sifra ?? "").Trim();
        Naziv = (Naziv ?? "").Trim();
        Tip = (Tip ?? "").Trim();
        IDPosiljateljaValue = (IDPosiljateljaValue ?? "").Trim();
        ZemljaValue = (ZemljaValue ?? "").Trim();
        Adresa = (Adresa ?? "").Trim();
        VrstaMaterijalaValue = (VrstaMaterijalaValue ?? "").Trim();
        MaterijalValue = (MaterijalValue ?? "").Trim();
        DefaultLot = (DefaultLot ?? "").Trim();
    }
}

public class DnevniUnosRed
{
    public string SifraPosiljatelja { get; set; } = "";
    public string KG { get; set; } = "";
    public string LOT { get; set; } = "";
}

public class DnevniUnosDialog : Form
{
    private readonly DataGridView _grid;
    private readonly List<PosiljateljConfig> _posiljatelji;

    public List<DnevniUnosRed> Unosi { get; private set; } = new();

    public DnevniUnosDialog(List<PosiljateljConfig> posiljatelji)
    {
        _posiljatelji = posiljatelji;

        Text = "Dnevni unos pošiljki";
        Width = 780;
        Height = 500;
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;

        var titleLabel = new Label
        {
            Text = "Odaberi pošiljatelja i upiši KG. LOT može ostati prazan ako postoji default u configu.",
            Left = 20,
            Top = 15,
            Width = 720,
            Height = 25
        };

        _grid = new DataGridView
        {
            Left = 20,
            Top = 45,
            Width = 720,
            Height = 330,
            AllowUserToAddRows = true,
            AllowUserToDeleteRows = true,
            AutoGenerateColumns = false,
            RowHeadersWidth = 35,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = true
        };

        var posiljateljColumn = new DataGridViewComboBoxColumn
        {
            HeaderText = "Pošiljatelj",
            Name = "SifraPosiljatelja",
            DataPropertyName = "SifraPosiljatelja",
            DataSource = _posiljatelji,
            DisplayMember = nameof(PosiljateljConfig.NazivZaPrikaz),
            ValueMember = nameof(PosiljateljConfig.Sifra),
            Width = 390,
            FlatStyle = FlatStyle.Flat,
            AutoComplete = false,
            DisplayStyleForCurrentCellOnly = false
        };

        var kgColumn = new DataGridViewTextBoxColumn
        {
            HeaderText = "KG",
            Name = "KG",
            Width = 120
        };

        var lotColumn = new DataGridViewTextBoxColumn
        {
            HeaderText = "LOT / dokument",
            Name = "LOT",
            Width = 170
        };

        _grid.Columns.Add(posiljateljColumn);
        _grid.Columns.Add(kgColumn);
        _grid.Columns.Add(lotColumn);

        _grid.DataError += (_, e) =>
        {
            // Sprječava zadani DataGridView error dialog kod praznog ili privremeno nevažećeg ComboBox reda.
            Console.WriteLine($"DataGridView upozorenje: {e.Exception?.Message}");
            e.ThrowException = false;
            e.Cancel = false;
        };

        _grid.EditingControlShowing += (_, e) =>
        {
            // AutoComplete na DataGridViewComboBoxCell koristi OLE i može izazvati STA grešku.
            // Zato ga gasimo i ostavljamo običan dropdown.
            if (e.Control is ComboBox comboBox)
            {
                comboBox.DropDownStyle = ComboBoxStyle.DropDownList;
                comboBox.AutoCompleteMode = AutoCompleteMode.None;
                comboBox.AutoCompleteSource = AutoCompleteSource.None;
            }
        };

        var dodajButton = new Button
        {
            Text = "Dodaj red",
            Left = 20,
            Top = 390,
            Width = 100
        };

        dodajButton.Click += (_, _) =>
        {
            _grid.Rows.Add();
        };

        var obrisiButton = new Button
        {
            Text = "Obriši red",
            Left = 130,
            Top = 390,
            Width = 100
        };

        obrisiButton.Click += (_, _) =>
        {
            foreach (DataGridViewRow row in _grid.SelectedRows)
            {
                if (!row.IsNewRow)
                {
                    _grid.Rows.Remove(row);
                }
            }
        };

        var pokreniButton = new Button
        {
            Text = "Pokreni unos",
            Left = 550,
            Top = 390,
            Width = 100,
            DialogResult = DialogResult.OK
        };

        pokreniButton.Click += (_, _) =>
        {
            if (!ValidirajISpremiUnose())
            {
                DialogResult = DialogResult.None;
            }
        };

        var odustaniButton = new Button
        {
            Text = "Odustani",
            Left = 660,
            Top = 390,
            Width = 80,
            DialogResult = DialogResult.Cancel
        };

        Controls.Add(titleLabel);
        Controls.Add(_grid);
        Controls.Add(dodajButton);
        Controls.Add(obrisiButton);
        Controls.Add(pokreniButton);
        Controls.Add(odustaniButton);

        AcceptButton = pokreniButton;
        CancelButton = odustaniButton;

        _grid.Rows.Add();
    }

    private bool ValidirajISpremiUnose()
    {
        try
        {
            _grid.EndEdit();
            Unosi = new List<DnevniUnosRed>();

            foreach (DataGridViewRow row in _grid.Rows)
            {
                if (row.IsNewRow)
                    continue;

                var sifra = Convert.ToString(row.Cells["SifraPosiljatelja"].Value)?.Trim() ?? "";
                var kg = Convert.ToString(row.Cells["KG"].Value)?.Trim() ?? "";
                var lot = Convert.ToString(row.Cells["LOT"].Value)?.Trim() ?? "";

                if (string.IsNullOrWhiteSpace(sifra) && string.IsNullOrWhiteSpace(kg) && string.IsNullOrWhiteSpace(lot))
                    continue;

                if (string.IsNullOrWhiteSpace(sifra))
                {
                    MessageBox.Show(
                        "Odaberi pošiljatelja u svakom popunjenom redu.",
                        "Nedostaje pošiljatelj",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning
                    );

                    return false;
                }

                if (string.IsNullOrWhiteSpace(kg))
                {
                    MessageBox.Show(
                        "Upiši KG u svakom popunjenom redu.",
                        "Nedostaje KG",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning
                    );

                    return false;
                }

                if (!KgIzgledaIspravnoZaProzor(kg))
                {
                    MessageBox.Show(
                        $"KG nije ispravan broj: {kg}",
                        "Neispravan KG",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning
                    );

                    return false;
                }

                Unosi.Add(new DnevniUnosRed
                {
                    SifraPosiljatelja = sifra,
                    KG = kg,
                    LOT = lot
                });
            }

            if (Unosi.Count == 0)
            {
                MessageBox.Show(
                    "Unesi barem jedan red.",
                    "Nema podataka",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );

                return false;
            }

            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                $"Greška kod čitanja dnevnog unosa:\n{ex.Message}",
                "Greška",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );

            return false;
        }
    }

    private static bool KgIzgledaIspravnoZaProzor(string kg)
    {
        var normalized = (kg ?? "").Trim().Replace(',', '.');

        return decimal.TryParse(
            normalized,
            NumberStyles.Number,
            CultureInfo.InvariantCulture,
            out _
        );
    }

    public static DnevniUnosRezultat ShowDnevniUnosDialog(List<PosiljateljConfig> posiljatelji)
    {
        if (Thread.CurrentThread.GetApartmentState() == ApartmentState.STA)
        {
            return ShowDnevniUnosDialogCore(posiljatelji);
        }

        DnevniUnosRezultat? rezultat = null;
        Exception? greska = null;

        var thread = new Thread(() =>
        {
            try
            {
                rezultat = ShowDnevniUnosDialogCore(posiljatelji);
            }
            catch (Exception ex)
            {
                greska = ex;
            }
        })
        {
            IsBackground = true,
            Name = "Dnevni unos pošiljki STA"
        };

        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();

        if (greska != null)
        {
            ExceptionDispatchInfo.Capture(greska).Throw();
        }

        return rezultat ?? new DnevniUnosRezultat(false, new List<DnevniUnosRed>());
    }

    private static DnevniUnosRezultat ShowDnevniUnosDialogCore(List<PosiljateljConfig> posiljatelji)
    {
        using var dialog = new DnevniUnosDialog(posiljatelji);

        var result = dialog.ShowDialog();

        if (result == DialogResult.OK)
        {
            return new DnevniUnosRezultat(true, dialog.Unosi);
        }

        return new DnevniUnosRezultat(false, new List<DnevniUnosRed>());
    }
}

public class ObjektSelectionDialog : Form
{
    private readonly ComboBox _objektComboBox;

    public string SelectedNaziv
    {
        get
        {
            if (_objektComboBox.SelectedItem is ObjektOpcija opcija)
                return opcija.Naziv;

            return "";
        }
    }

    public string SelectedValue
    {
        get
        {
            if (_objektComboBox.SelectedItem is ObjektOpcija opcija)
                return opcija.Value;

            return "";
        }
    }

    public ObjektSelectionDialog()
    {
        Text = "Odabir objekta";
        Width = 390;
        Height = 190;
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;

        var titleLabel = new Label
        {
            Text = "Odaberi objekt:",
            Left = 20,
            Top = 25,
            Width = 330
        };

        _objektComboBox = new ComboBox
        {
            Left = 20,
            Top = 55,
            Width = 330,
            DropDownStyle = ComboBoxStyle.DropDownList
        };

        _objektComboBox.Items.Add(new ObjektOpcija("Rugvica", "262"));
        _objektComboBox.Items.Add(new ObjektOpcija("Vranjic", "432"));
        _objektComboBox.Items.Add(new ObjektOpcija("Rugvica HZŽ", "13157"));
        _objektComboBox.SelectedIndex = 0;

        var potvrdiButton = new Button
        {
            Text = "Potvrdi",
            Left = 180,
            Top = 100,
            Width = 80,
            DialogResult = DialogResult.OK
        };

        var odustaniButton = new Button
        {
            Text = "Odustani",
            Left = 270,
            Top = 100,
            Width = 80,
            DialogResult = DialogResult.Cancel
        };

        Controls.Add(titleLabel);
        Controls.Add(_objektComboBox);
        Controls.Add(potvrdiButton);
        Controls.Add(odustaniButton);

        AcceptButton = potvrdiButton;
        CancelButton = odustaniButton;
    }

    public static ObjektOdabir ShowObjectSelectionDialog()
    {
        using var dialog = new ObjektSelectionDialog();

        var result = dialog.ShowDialog();

        if (result == DialogResult.OK)
        {
            return new ObjektOdabir(
                true,
                dialog.SelectedNaziv,
                dialog.SelectedValue
            );
        }

        return new ObjektOdabir(false, "", "");
    }

    private class ObjektOpcija
    {
        public string Naziv { get; }
        public string Value { get; }

        public ObjektOpcija(string naziv, string value)
        {
            Naziv = naziv;
            Value = value;
        }

        public override string ToString()
        {
            return Naziv;
        }
    }
}

public class LoginDialog : Form
{
    private readonly TextBox _usernameTextBox;
    private readonly TextBox _passwordTextBox;

    public string Username => _usernameTextBox.Text.Trim();
    public string Password => _passwordTextBox.Text;

    public LoginDialog()
    {
        Text = "Prijava";
        Width = 360;
        Height = 210;
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;

        var usernameLabel = new Label
        {
            Text = "Korisničko ime:",
            Left = 20,
            Top = 25,
            Width = 110
        };

        _usernameTextBox = new TextBox
        {
            Left = 140,
            Top = 20,
            Width = 170
        };

        var passwordLabel = new Label
        {
            Text = "Lozinka:",
            Left = 20,
            Top = 65,
            Width = 110
        };

        _passwordTextBox = new TextBox
        {
            Left = 140,
            Top = 60,
            Width = 170,
            UseSystemPasswordChar = true
        };

        var loginButton = new Button
        {
            Text = "Prijava",
            Left = 140,
            Top = 110,
            Width = 80,
            DialogResult = DialogResult.OK
        };

        var cancelButton = new Button
        {
            Text = "Odustani",
            Left = 230,
            Top = 110,
            Width = 80,
            DialogResult = DialogResult.Cancel
        };

        loginButton.Click += (_, _) =>
        {
            if (string.IsNullOrWhiteSpace(_usernameTextBox.Text) ||
                string.IsNullOrWhiteSpace(_passwordTextBox.Text))
            {
                MessageBox.Show(
                    "Unesi korisničko ime i lozinku.",
                    "Nedostaju podaci",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );

                DialogResult = DialogResult.None;
            }
        };

        Controls.Add(usernameLabel);
        Controls.Add(_usernameTextBox);
        Controls.Add(passwordLabel);
        Controls.Add(_passwordTextBox);
        Controls.Add(loginButton);
        Controls.Add(cancelButton);

        AcceptButton = loginButton;
        CancelButton = cancelButton;
    }

    public static LoginCredentials ShowLoginDialog()
    {
        using var dialog = new LoginDialog();

        var result = dialog.ShowDialog();

        if (result == DialogResult.OK)
        {
            return new LoginCredentials(
                true,
                dialog.Username,
                dialog.Password
            );
        }

        return new LoginCredentials(false, "", "");
    }
}

public sealed class PanicButton : IDisposable
{
    private const int WhKeyboardLl = 13;
    private const int WmKeyDown = 0x0100;
    private const int WmSysKeyDown = 0x0104;
    private const int WmQuit = 0x0012;
    private const int VkEscape = 0x1B;

    private readonly CancellationTokenSource _cancellationTokenSource = new();
    private readonly ManualResetEventSlim _hookReady = new(false);
    private readonly Thread _hookThread;

    private LowLevelKeyboardProc? _keyboardProc;
    private IntPtr _hookId = IntPtr.Zero;
    private uint _hookThreadId;
    private bool _disposed;

    private static volatile bool _globalCancellationRequested;

    public static bool GlobalCancellationRequested => _globalCancellationRequested;
    public CancellationToken Token => _cancellationTokenSource.Token;
    public bool IsCancellationRequested => _cancellationTokenSource.IsCancellationRequested;

    public PanicButton()
    {
        _hookThread = new Thread(HookThreadMain)
        {
            IsBackground = true,
            Name = "ESC Panic Hook"
        };

        _hookThread.SetApartmentState(ApartmentState.STA);
        _hookThread.Start();
        _hookReady.Wait();
    }

    private void HookThreadMain()
    {
        _hookThreadId = GetCurrentThreadId();
        _keyboardProc = HookCallback;
        _hookId = SetWindowsHookEx(WhKeyboardLl, _keyboardProc, GetModuleHandle(null), 0);

        if (_hookId == IntPtr.Zero)
        {
            Console.WriteLine("Upozorenje: ESC panic hook nije pokrenut. Provjeri pokretanje aplikacije na Windowsu.");
        }

        _hookReady.Set();
        Application.Run();

        if (_hookId != IntPtr.Zero)
        {
            UnhookWindowsHookEx(_hookId);
            _hookId = IntPtr.Zero;
        }
    }

    private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
    {
        if (nCode >= 0 && ((int)wParam == WmKeyDown || (int)wParam == WmSysKeyDown))
        {
            var vkCode = Marshal.ReadInt32(lParam);

            if (vkCode == VkEscape && !_cancellationTokenSource.IsCancellationRequested)
            {
                _globalCancellationRequested = true;
                Console.WriteLine("ESC pritisnut. Panic prekid je aktiviran.");

                try
                {
                    _cancellationTokenSource.Cancel();
                }
                catch
                {
                    // Token je možda već zatvoren tijekom završavanja programa.
                }
            }
        }

        return CallNextHookEx(_hookId, nCode, wParam, lParam);
    }

    public void Dispose()
    {
        if (_disposed)
            return;

        _disposed = true;

        if (_hookThreadId != 0)
        {
            PostThreadMessage(_hookThreadId, WmQuit, IntPtr.Zero, IntPtr.Zero);
        }

        if (_hookThread.IsAlive)
        {
            _hookThread.Join(1000);
        }

        _hookReady.Dispose();
        _cancellationTokenSource.Dispose();
    }

    private delegate IntPtr LowLevelKeyboardProc(int nCode, IntPtr wParam, IntPtr lParam);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern IntPtr SetWindowsHookEx(
        int idHook,
        LowLevelKeyboardProc lpfn,
        IntPtr hMod,
        uint dwThreadId
    );

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool UnhookWindowsHookEx(IntPtr hhk);

    [DllImport("user32.dll")]
    private static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

    [DllImport("kernel32.dll", CharSet = CharSet.Auto, SetLastError = true)]
    private static extern IntPtr GetModuleHandle(string? lpModuleName);

    [DllImport("kernel32.dll")]
    private static extern uint GetCurrentThreadId();

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PostThreadMessage(uint idThread, int msg, IntPtr wParam, IntPtr lParam);
}

public class PosiljkaPodatak
{
    public string Tip { get; set; } = "";
    public string IDPosiljateljaValue { get; set; } = "";

    public string ZemljaValue { get; set; } = "";
    public string NazivPosiljatelja { get; set; } = "";
    public string Adresa { get; set; } = "";
    public string Datum { get; set; } = "";
    public string Sati { get; set; } = "";
    public string Minute { get; set; } = "";
    public string VrstaMaterijalaValue { get; set; } = "";
    public string MaterijalValue { get; set; } = "";
    public string LOT { get; set; } = "";
    public string KG { get; set; } = "";
}