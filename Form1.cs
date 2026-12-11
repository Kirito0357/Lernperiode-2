using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Windows.Forms;

namespace Elden_Ring
{
    public partial class Form1 : Form
    {
        private readonly string excelDateiPfad = Sprache.ExcelPfad();

        private readonly Dictionary<string, string> gewaehlteRuestung =
            new Dictionary<string, string>();

        private readonly string KeineRuestung = Sprache.T("— Keine —");

        private FavoritenForm? favoritenFenster;
        private VergleichForm? vergleichFenster;
        private int vorgegebeneStufe = -1;

        private Random zufall = new Random();

        public Form1()
        {
            InitializeComponent();
            Sprache.UebersetzeFenster(this);
            Komfort.Einrichten(this, listBox1, listBox2, listBox3, listBox5, listBox6, listBox7, listBox4);

            Button zufallsKnopf = new Button();
            zufallsKnopf.Text = Sprache.T("Zufalls-Build");
            zufallsKnopf.Font = Design.Text;
            float faktor = Komfort.Faktor(listBox2, 380);
            zufallsKnopf.Location = Komfort.Punkt(faktor, 1560, 24);
            zufallsKnopf.Size = Komfort.Groesse(faktor, 200, 46);
            Design.MacheEldenKnopf(zufallsKnopf);
            zufallsKnopf.Click += ZufallsBuild_Click;
            this.Controls.Add(zufallsKnopf);
            zufallsKnopf.BringToFront();

            Button vergleichKnopf = new Button();
            vergleichKnopf.Text = Sprache.T("Waffen vergleichen");
            vergleichKnopf.Font = Design.Text;
            vergleichKnopf.Location = Komfort.Punkt(faktor, 1330, 24);
            vergleichKnopf.Size = Komfort.Groesse(faktor, 215, 46);
            Design.MacheEldenKnopf(vergleichKnopf);
            vergleichKnopf.Click += VergleichKnopf_Click;
            this.Controls.Add(vergleichKnopf);
            vergleichKnopf.BringToFront();

            StelleGrundzustandEin();
            MacheDesign();
            VerbindeEreignisse();
            PruefeExcelDatei();
            LadeKategorien();

            LadeRuestungsListe(comboBox6, "Kopfbedeckungen");
            LadeRuestungsListe(comboBox7, "Torsos");
            LadeRuestungsListe(comboBox8, "Armschützer");
            LadeRuestungsListe(comboBox9, "Beinschützer");

            LadeStats();

            ZeigeLeereRuestung("Kopfbedeckungen");
            ZeigeLeereRuestung("Torsos");
            ZeigeLeereRuestung("Armschützer");
            ZeigeLeereRuestung("Beinschützer");

            AktualisiereGesamtgewicht();
        }

        private void StelleGrundzustandEin()
        {
            button1.Visible = true;

            comboBox1.Visible = true;
            comboBox2.Visible = false;
            listBox1.Visible = false;

            comboBox3.Visible = true;
            comboBox4.Visible = false;
            comboBox5.Visible = false;
            listBox2.Visible = false;

            comboBox6.Visible = true;
            comboBox7.Visible = true;
            comboBox8.Visible = true;
            comboBox9.Visible = true;

            listBox3.Visible = true;
            listBox5.Visible = true;
            listBox6.Visible = true;
            listBox7.Visible = true;

            listBox1.HorizontalScrollbar = true;
            listBox1.SelectionMode = SelectionMode.None;

            listBox2.HorizontalScrollbar = true;
            listBox2.SelectionMode = SelectionMode.None;

            listBox3.HorizontalScrollbar = true;
            listBox3.SelectionMode = SelectionMode.None;

            listBox4.HorizontalScrollbar = true;
            listBox4.SelectionMode = SelectionMode.None;

            listBox5.HorizontalScrollbar = true;
            listBox5.SelectionMode = SelectionMode.None;

            listBox6.HorizontalScrollbar = true;
            listBox6.SelectionMode = SelectionMode.None;

            listBox7.HorizontalScrollbar = true;
            listBox7.SelectionMode = SelectionMode.None;
        }

        // ============================================================
        // DESIGN (Elden-Ring-Stil)
        // ============================================================

        private void MacheDesign()
        {
            this.BackColor = Design.Hintergrund;
            this.DoubleBuffered = true;
            this.ResizeRedraw = true;

            label12.Font = Design.Titel;
            label12.ForeColor = Design.GoldHell;
            label12.BackColor = Color.Transparent;

            linie1.BackColor = Design.GoldDunkel;
            linie2.BackColor = Design.GoldDunkel;
            linie3.BackColor = Design.GoldDunkel;
            linie4.BackColor = Design.GoldDunkel;
            linie5.BackColor = Design.GoldDunkel;
            linie6.BackColor = Design.GoldDunkel;

            label1.Font = Design.Ueberschrift;
            label1.ForeColor = Design.GoldHell;
            label1.BackColor = Color.Transparent;

            label2.Font = Design.Ueberschrift;
            label2.ForeColor = Design.GoldHell;
            label2.BackColor = Color.Transparent;

            label3.Font = Design.Ueberschrift;
            label3.ForeColor = Design.GoldHell;
            label3.BackColor = Color.Transparent;

            label4.Font = Design.Ueberschrift;
            label4.ForeColor = Design.GoldHell;
            label4.BackColor = Color.Transparent;

            label5.Font = Design.Ueberschrift;
            label5.ForeColor = Design.GoldHell;
            label5.BackColor = Color.Transparent;

            label13.Font = Design.Text;
            label13.ForeColor = Design.GoldHell;
            label13.BackColor = Color.Transparent;

            label14.Font = Design.Text;
            label14.ForeColor = Design.GoldHell;
            label14.BackColor = Color.Transparent;

            label15.Font = Design.Text;
            label15.ForeColor = Design.GoldHell;
            label15.BackColor = Color.Transparent;

            label16.Font = Design.Text;
            label16.ForeColor = Design.GoldHell;
            label16.BackColor = Color.Transparent;

            label17.Font = Design.Text;
            label17.ForeColor = Design.GoldHell;
            label17.BackColor = Color.Transparent;

            label18.Font = Design.Text;
            label18.ForeColor = Design.GoldHell;
            label18.BackColor = Color.Transparent;

            label6.Font = Design.Text;
            label6.ForeColor = Design.Gold;
            label6.BackColor = Color.Transparent;

            label7.Font = Design.Text;
            label7.ForeColor = Design.Gold;
            label7.BackColor = Color.Transparent;

            label8.Font = Design.Text;
            label8.ForeColor = Design.Gold;
            label8.BackColor = Color.Transparent;

            label9.Font = Design.Text;
            label9.ForeColor = Design.Gold;
            label9.BackColor = Color.Transparent;

            label10.Font = Design.Text;
            label10.ForeColor = Design.Gold;
            label10.BackColor = Color.Transparent;

            label11.Font = Design.Text;
            label11.ForeColor = Design.GoldHell;
            label11.BackColor = Color.Transparent;

            comboBox1.Font = Design.Text;
            comboBox1.ForeColor = Design.Gold;
            comboBox1.BackColor = Design.Feld;
            Design.MacheEldenAuswahl(comboBox1);

            comboBox2.Font = Design.Text;
            comboBox2.ForeColor = Design.Gold;
            comboBox2.BackColor = Design.Feld;
            Design.MacheEldenAuswahl(comboBox2);

            comboBox3.Font = Design.Text;
            comboBox3.ForeColor = Design.Gold;
            comboBox3.BackColor = Design.Feld;
            Design.MacheEldenAuswahl(comboBox3);

            comboBox4.Font = Design.Text;
            comboBox4.ForeColor = Design.Gold;
            comboBox4.BackColor = Design.Feld;
            Design.MacheEldenAuswahl(comboBox4);

            comboBox5.Font = Design.Text;
            comboBox5.ForeColor = Design.Gold;
            comboBox5.BackColor = Design.Feld;
            Design.MacheEldenAuswahl(comboBox5);

            comboBox6.Font = Design.Text;
            comboBox6.ForeColor = Design.Gold;
            comboBox6.BackColor = Design.Feld;
            Design.MacheEldenAuswahl(comboBox6);

            comboBox7.Font = Design.Text;
            comboBox7.ForeColor = Design.Gold;
            comboBox7.BackColor = Design.Feld;
            Design.MacheEldenAuswahl(comboBox7);

            comboBox8.Font = Design.Text;
            comboBox8.ForeColor = Design.Gold;
            comboBox8.BackColor = Design.Feld;
            Design.MacheEldenAuswahl(comboBox8);

            comboBox9.Font = Design.Text;
            comboBox9.ForeColor = Design.Gold;
            comboBox9.BackColor = Design.Feld;
            Design.MacheEldenAuswahl(comboBox9);

            listBox1.Font = Design.Text;
            listBox1.ForeColor = Design.Gold;
            listBox1.BackColor = Design.Feld;
            Design.MacheEldenListe(listBox1);

            listBox2.Font = Design.Text;
            listBox2.ForeColor = Design.Gold;
            listBox2.BackColor = Design.Feld;
            Design.MacheEldenListe(listBox2);

            listBox3.Font = Design.Text;
            listBox3.ForeColor = Design.Gold;
            listBox3.BackColor = Design.Feld;
            Design.MacheEldenListe(listBox3);

            listBox4.Font = Design.Text;
            listBox4.ForeColor = Design.Gold;
            listBox4.BackColor = Design.Feld;
            Design.MacheEldenListe(listBox4);

            listBox5.Font = Design.Text;
            listBox5.ForeColor = Design.Gold;
            listBox5.BackColor = Design.Feld;
            Design.MacheEldenListe(listBox5);

            listBox6.Font = Design.Text;
            listBox6.ForeColor = Design.Gold;
            listBox6.BackColor = Design.Feld;
            Design.MacheEldenListe(listBox6);

            listBox7.Font = Design.Text;
            listBox7.ForeColor = Design.Gold;
            listBox7.BackColor = Design.Feld;
            Design.MacheEldenListe(listBox7);

            button1.Font = Design.Text;
            Design.MacheEldenKnopf(button1);

            button2.Font = Design.Text;
            Design.MacheEldenKnopf(button2);

            button3.Font = Design.Text;
            Design.MacheEldenKnopf(button3);

            button4.Font = Design.Text;
            Design.MacheEldenKnopf(button4);

            numericUpDown1.Font = Design.Text;
            numericUpDown1.ForeColor = Design.Gold;
            numericUpDown1.BackColor = Design.Feld;
            Design.MacheEldenZahlenfeld(numericUpDown1);

            numericUpDown2.Font = Design.Text;
            numericUpDown2.ForeColor = Design.Gold;
            numericUpDown2.BackColor = Design.Feld;
            Design.MacheEldenZahlenfeld(numericUpDown2);

            numericUpDown3.Font = Design.Text;
            numericUpDown3.ForeColor = Design.Gold;
            numericUpDown3.BackColor = Design.Feld;
            Design.MacheEldenZahlenfeld(numericUpDown3);

            numericUpDown4.Font = Design.Text;
            numericUpDown4.ForeColor = Design.Gold;
            numericUpDown4.BackColor = Design.Feld;
            Design.MacheEldenZahlenfeld(numericUpDown4);

            numericUpDown5.Font = Design.Text;
            numericUpDown5.ForeColor = Design.Gold;
            numericUpDown5.BackColor = Design.Feld;
            Design.MacheEldenZahlenfeld(numericUpDown5);

            numericUpDown6.Font = Design.Text;
            numericUpDown6.ForeColor = Design.GoldHell;
            numericUpDown6.BackColor = Design.Feld;
            Design.MacheEldenZahlenfeld(numericUpDown6);

            numericUpDown7.Font = Design.Text;
            numericUpDown7.ForeColor = Design.GoldHell;
            numericUpDown7.BackColor = Design.Feld;
            Design.MacheEldenZahlenfeld(numericUpDown7);

            numericUpDown8.Font = Design.Text;
            numericUpDown8.ForeColor = Design.GoldHell;
            numericUpDown8.BackColor = Design.Feld;
            Design.MacheEldenZahlenfeld(numericUpDown8);
        }

        private void VerbindeEreignisse()
        {
            this.Paint += Form1_Paint;
            this.FormClosing += Form1_FormClosing;

            comboBox5.SelectedIndexChanged += comboBox5_SelectedIndexChanged;
            comboBox7.SelectedIndexChanged += comboBox7_SelectedIndexChanged;
            comboBox8.SelectedIndexChanged += comboBox8_SelectedIndexChanged;
            comboBox9.SelectedIndexChanged += comboBox9_SelectedIndexChanged;

            numericUpDown1.ValueChanged += StatsGeaendert;
            numericUpDown2.ValueChanged += StatsGeaendert;
            numericUpDown3.ValueChanged += StatsGeaendert;
            numericUpDown4.ValueChanged += StatsGeaendert;
            numericUpDown5.ValueChanged += StatsGeaendert;

            numericUpDown6.ValueChanged += AusdauerGeaendert;

            numericUpDown7.ValueChanged += StatsGeaendert;
            numericUpDown8.ValueChanged += StatsGeaendert;

            numericUpDown1.TextChanged += StatEingabePruefen;
            numericUpDown2.TextChanged += StatEingabePruefen;
            numericUpDown3.TextChanged += StatEingabePruefen;
            numericUpDown4.TextChanged += StatEingabePruefen;
            numericUpDown5.TextChanged += StatEingabePruefen;
            numericUpDown6.TextChanged += StatEingabePruefen;
            numericUpDown7.TextChanged += StatEingabePruefen;
            numericUpDown8.TextChanged += StatEingabePruefen;
        }

        // ============================================================
        // EXCEL-DATEI PRÜFEN
        // ============================================================

        private void PruefeExcelDatei()
        {
            if (File.Exists(excelDateiPfad))
                return;

            MessageBox.Show(
                Sprache.T("Die Excel-Datei wurde nicht gefunden.") + "\n\n" +
                Sprache.T("Gesuchter Pfad:") + "\n" +
                excelDateiPfad +
                "\n\n" +
                Sprache.T("Stelle in Visual Studio bei der Excel-Datei \"Kopieren, wenn neuer\" ein."),
                Sprache.T("Excel-Datei fehlt"),
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
        }

        // ============================================================
        // KATEGORIEN
        // ============================================================

        private void LadeKategorien()
        {
            comboBox1.Items.AddRange(new string[]
            {
                "Dolche",
                "Gerade Schwerter",
                "Grossschwerter",
                "Riesenschwerter",
                "Stossschwerter",
                "Schwere Stossschwerter",
                "Krummschwerter",
                "Krumme Grossschwerter",
                "Katanas",
                "Doppelklingen",
                "Äxte",
                "Grossäxte",
                "Hämmer",
                "Flegel",
                "Kriegshämmer",
                "Gigantische Waffen",
                "Speere",
                "Grosse Speere",
                "Hellebarden",
                "Schnitter",
                "Peitschen",
                "Fäuste",
                "Krallen",
                "Fackeln"
            });
            Sprache.UebersetzeListe(comboBox1);
            Komfort.Sortiere(comboBox1, false);

            comboBox3.Items.AddRange(new string[]
            {
                "Fernkampf",
                "Katalysatoren"
            });
            Sprache.UebersetzeListe(comboBox3);
            Komfort.Sortiere(comboBox3, false);
        }

        // ============================================================
        // NAHKAMPF
        // ============================================================

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            comboBox2.Items.Clear();
            comboBox2.SelectedIndex = -1;
            comboBox2.Text = "";

            listBox1.Items.Clear();
            AktualisiereGesamtgewicht();

            if (comboBox1.SelectedIndex == -1)
            {
                comboBox2.Visible = false;
                return;
            }

            comboBox2.Visible = true;

            switch (Sprache.Deutsch(comboBox1.Text))
            {
                case "Dolche":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Dolch", "Parierdolch", "Misericordia", "Grosses Messer",
                        "Blutbefleckter Dolch", "Erdenstahldolch", "Wakizashi",
                        "Zelebrantensichel", "Elfenbeinsichel", "Kristallmesser",
                        "Skorpionstachel", "Cinqueda", "Schimmersteinkris",
                        "Reduvia", "Klinge des Rufs", "Schwarzes Messer"
                    });
                    break;

                case "Gerade Schwerter":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Kurzschwert", "Langschwert", "Breitschwert", "Altes Schwert",
                        "Schwert der Getreuen", "Feines Adligenschwert", "Stockschwert",
                        "Kriegsfalkenkralle", "Lazuli-Schimmersteinschwert",
                        "Carianisches Ritterschwert", "Kristallschwert",
                        "Fäulniskristallschwert", "Miquella-Ritterschwert",
                        "Ornamentales Schwert", "Goldenes Epitaphium",
                        "Schwert von St. Trina", "Eochaids Zierde",
                        "Schwert der geheimen Worte", "Schwert der Nacht und der Flamme"
                    });
                    break;

                case "Grossschwerter":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Bastardschwert", "Claymore", "Eisengrossschwert",
                        "Grossschwert der Getreuen", "Rittergrossschwert",
                        "Grossschwert der Exilritter", "Gegabeltes Grossschwert",
                        "Flamberge", "Gargoyle-Grossschwert", "Gargoyle-Schwarzschwert",
                        "Unzertrennliches Schwert", "Milos-Schwert",
                        "Henkerschwert der Marais", "Ordovis' Grossschwert",
                        "Alabasterfürstenschwert", "Schüreisen des Todes",
                        "Helphens Spitzturm", "Blasphemische Klinge",
                        "Grossschwert der Goldenen Ordnung", "Dunkelmondgrossschwert",
                        "Heiliges Reliktschwert"
                    });
                    break;

                case "Riesenschwerter":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Zweihänder", "Grossschwert", "Grossschwert des Bewachers",
                        "Goldenes Trollschwert", "Trollritterschwert",
                        "Königliches Grossschwert", "Grossschwert der Verpflanzung",
                        "Trümmergrossschwert", "Grossschwerter der Sternengeissel",
                        "Grossschwert der Gottestöterin", "Malikeths schwarze Klinge"
                    });
                    break;

                case "Stossschwerter":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Rapier", "Panzerbrecher", "Adeligenpanzerbrecher",
                        "Schwert des Reinfäule-Ritters", "Rogiers Rapier",
                        "Ameisenstachel-Rapier", "Eisnadel"
                    });
                    break;

                case "Schwere Stossschwerter":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Grosser Degen", "Götterskalpnadel", "Blutige Helix",
                        "Felsklinge des Drachenkönigs"
                    });
                    break;

                case "Krummschwerter":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Krummsäbel", "Falchion", "Shamshir", "Grossmesser",
                        "Banditenkrummschwert", "Shotel", "Plündererkrummschwert",
                        "Mantisklinge", "Bestienkrummschwert", "Fliessendes Krummschwert",
                        "Schlangengottkrummschwert", "Magmaklinge",
                        "Fliessendes Noxschwert", "Schwinge von Astel", "Shotel der Eklipse"
                    });
                    break;

                case "Krumme Grossschwerter":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Reitergeissel", "Malbeil", "Mönchsflammenschwert",
                        "Beil des Bestienmenschen", "Bluthundreisszahn",
                        "Onyxfürstengrossschwert", "Zamorkrummschwert",
                        "Magmalindwurm-Schuppenschwert", "Morgotts verfluchtes Schwert"
                    });
                    break;

                case "Katanas":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Uchigatana", "Nagakiba", "Schlangenknochenklinge",
                        "Meteorklinge", "Mondschleier", "Blutige Ströme",
                        "Drachenschuppenklinge", "Malenias Hand"
                    });
                    break;

                case "Doppelklingen":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Doppelklinge", "Ritter-Zwillingsschwerter", "Götterskalphäuter",
                        "Gargoyle-Doppelklinge", "Gargoyle-Doppelschwarzklinge",
                        "Eleonoras Stangenwaffe"
                    });
                    break;

                case "Äxte":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Handaxt", "Gespaltene Sichel", "Streitaxt", "Verformte Axt",
                        "Kieferknochen-Axt", "Eisenbeil", "Hochlandaxt",
                        "Zelebrantenbeil", "Opferpriesteraxt", "Eisiges Beil",
                        "Wellenklinge", "Sturmfalkenaxt", "Rosus'Axt"
                    });
                    break;

                case "Grossäxte":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Grossaxt", "Halbmondaxt", "Langstielbeil", "Henkergrossaxt",
                        "Maltöter-Grossbeil", "Rostiger Anker", "Fleischermesser",
                        "Gargoyle-Grossaxt", "Gargoyle-Schwarzaxt",
                        "Schwingengrosshorn", "Godricks Axt"
                    });
                    break;

                case "Hämmer":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Keule", "Geschwungene Keule", "Stachelkeule", "Steinkeule",
                        "Streitkolben", "Morgenstern", "Spaltaxt", "Hammer",
                        "Mönchsflammenstreitkolben", "Varrés Blumenstrauss",
                        "Horn des Gesandten", "Fliessender Noxhammer",
                        "Beringter Finger", "Zepter des Allwissenden",
                        "Marikas Hammer"
                    });
                    break;

                case "Flegel":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Bastardsterne", "Flegel", "Flegel der Dunkelkavallerie",
                        "Kettenflegel", "Köpfe der Familie"
                    });
                    break;

                case "Kriegshämmer":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Grosse Keule", "Geschwungene Grosskeule", "Grossstreitkolben",
                        "Spitzhacke", "Ziegelhammer", "Streithammer",
                        "Fäulnisstreithammer", "Zelebrantenschädel", "Grosssterne",
                        "Grosshornhammer", "Langhorn des Gesandten",
                        "Schädelkerzenständer", "Bestienklauengrosshammer",
                        "Verschlingerzepter"
                    });
                    break;

                case "Gigantische Waffen":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Duellantengrossaxt", "Fäulnisgrossaxt", "Golemhellebarde",
                        "Riesenbrecher", "Infernalischer Prälatenstab", "Grosskeule",
                        "Trollhammer", "Grosse Drachenkralle", "Stab des Bewachers",
                        "Stab des Avatars", "Fäulnisstab", "Grosshorn des Gesandten",
                        "Ghizas Rad", "Sternenfallbestienkiefer", "Godfreys Axt"
                    });
                    break;

                case "Speere":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Kurzspeer", "Eisenspeer", "Speer", "Partisane", "Pike",
                        "Stachelspeer", "Kreuz-Naginata", "Tonmenschenharpune",
                        "Zelebrantenrippenharke", "Stabfackel",
                        "Girandole des Inquisitors", "Kristallspeer",
                        "Fäulniskristallspeer", "Reinfäule-Speer",
                        "Todesritualspeer", "Blitz von Gransax"
                    });
                    break;

                case "Grosse Speere":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Lanze", "Baumspeer", "Schlangenjäger", "Silurias Baum",
                        "Vykes Kriegsspeer", "Mohgwyns heiliger Speer"
                    });
                    break;

                case "Hellebarden":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Hellebarde", "Hellebarde der Exilritter", "Falkenschnabel",
                        "Gleve", "Shotel der Niederen Soldaten",
                        "Säge der Niederen Soldaten", "Wächter-Schwertspeer",
                        "Gargoyle-Hellebarde", "Gargoyle-Schwarzhellebarde",
                        "Gleve der Dunkelkavallerie", "Seuchengleve",
                        "Wellenhellebarde", "Goldene Hellebarde", "Drachenhellebarde",
                        "Lorettas Kriegssichel", "Kommandantenstandarte"
                    });
                    break;

                case "Schnitter":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Sense", "Grabsense", "Aureolensense", "Schwingensense"
                    });
                    break;

                case "Peitschen":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Peitsche", "Dornenpeitsche", "Urumi", "Hoslows Blütenpeitsche",
                        "Magmapeitschenleuchter", "Roter Riesenhaarzopf"
                    });
                    break;

                case "Fäuste":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Caestus", "Stachelcaestus", "Katar", "Eisenkugel",
                        "Sternfaust", "Greifende Knochenhand", "Veteranenprothese",
                        "Verschlüsseltes Pata", "Verpflanzter Drache"
                    });
                    break;

                case "Krallen":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Hakenkrallen", "Bluthundkrallen", "Schlangenzahn",
                        "Raptorkrallen"
                    });
                    break;

                case "Fackeln":
                    comboBox2.Items.AddRange(new string[]
                    {
                        "Fackel"
                    });
                    break;
            }

            Sprache.UebersetzeNamen(comboBox2);
            Komfort.Sortiere(comboBox2, false);
        }

        // ============================================================
        // WAFFE AUS EXCEL LADEN
        // ============================================================

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            listBox1.Items.Clear();

            if (comboBox2.SelectedIndex == -1)
            {
                AktualisiereGesamtgewicht();
                return;
            }

            string waffe = comboBox2.SelectedItem?.ToString() ?? "";

            LadeWaffeAusExcel(waffe, listBox1);
            listBox1.Visible = true;

            AktualisiereGesamtgewicht();
        }

        private void LadeWaffeAusExcel(string waffe, ListBox zielListBox)
        {
            zielListBox.Items.Clear();

            if (!File.Exists(excelDateiPfad))
            {
                zielListBox.Items.Add(Sprache.T("Excel-Datei wurde nicht gefunden."));
                zielListBox.Items.Add("");
                zielListBox.Items.Add(Sprache.T("Gesuchter Pfad:"));
                zielListBox.Items.Add(excelDateiPfad);
                return;
            }

            try
            {
                using (XLWorkbook workbook = OeffneExcel())
                {
                    foreach (var blatt in workbook.Worksheets)
                    {
                        string kopf = blatt.Cell(3, 1).GetString().Trim();

                        if (!string.Equals(kopf, "Waffe", StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        int letzteZeile = blatt.LastRowUsed()?.RowNumber() ?? 3;

                        for (int zeile = 4; zeile <= letzteZeile; zeile++)
                        {
                            string name = blatt.Cell(zeile, 1).GetString().Trim();

                            if (NormalisiereName(name) != NormalisiereName(waffe))
                            {
                                continue;
                            }

                            int letzteSpalte = blatt.Row(3).LastCellUsed()?.Address.ColumnNumber ?? 1;

                            zielListBox.Items.Add("——————————  ·  ——————————");
                            zielListBox.Items.Add(Sprache.T("Waffe") + ": " + name);
                            zielListBox.Items.Add("——————————  ·  ——————————");

                            for (int spalte = 2; spalte <= letzteSpalte; spalte++)
                            {
                                if (blatt.Cell(3, spalte).GetString().Trim() == "Kriegsasche")
                                {
                                    string asche = blatt.Cell(zeile, spalte).GetString().Trim();

                                    if (string.IsNullOrWhiteSpace(asche))
                                        asche = Sprache.T("Keine Angabe");

                                    zielListBox.Items.Add(Sprache.T("Kriegsasche") + ": " + asche);
                                    zielListBox.Items.Add("--------------------------------");
                                    break;
                                }
                            }

                            for (int spalte = 2; spalte <= letzteSpalte; spalte++)
                            {
                                string bezeichnung = blatt.Cell(3, spalte).GetString().Trim();
                                string wert = blatt.Cell(zeile, spalte).GetFormattedString();

                                if (string.IsNullOrWhiteSpace(bezeichnung))
                                    continue;

                                if (bezeichnung == "Kriegsasche")
                                    continue;

                                if (bezeichnung == "Bild")
                                {
                                    if (!string.IsNullOrWhiteSpace(wert))
                                        zielListBox.Items.Insert(0, "Bild: " + wert);

                                    continue;
                                }

                                if (string.IsNullOrWhiteSpace(wert))
                                    wert = Sprache.T("Keine Angabe");

                                zielListBox.Items.Add(
                                    Sprache.T(bezeichnung) + ": " + wert
                                );
                            }

                            ZeigeWaffeMitStats(blatt, zeile, zielListBox);

                            return;
                        }
                    }
                }

                zielListBox.Items.Add(Sprache.T("Keine Daten gefunden für: ") + waffe);
            }
            catch (Exception ex)
            {
                zielListBox.Items.Clear();
                zielListBox.Items.Add(Sprache.T("Fehler beim Lesen der Excel-Datei:"));
                zielListBox.Items.Add("");
                zielListBox.Items.Add(ex.Message);
            }
        }

        // ============================================================
        // FERNKAMPF / KATALYSATOREN
        // ============================================================

        private void comboBox3_SelectedIndexChanged(object sender, EventArgs e)
        {
            comboBox4.Items.Clear();
            comboBox5.Items.Clear();

            comboBox4.SelectedIndex = -1;
            comboBox5.SelectedIndex = -1;

            comboBox4.Text = "";
            comboBox5.Text = "";

            comboBox5.Visible = false;
            listBox2.Items.Clear();
            AktualisiereGesamtgewicht();

            if (comboBox3.SelectedIndex == -1)
            {
                comboBox4.Visible = false;
                return;
            }

            comboBox4.Visible = true;

            string art = Sprache.Deutsch(comboBox3.Text);

            if (art == "Fernkampf")
            {
                comboBox4.Items.AddRange(new string[]
                {
                    "Leichte Bögen",
                    "Bögen",
                    "Grossbögen",
                    "Armbrüste",
                    "Ballisten"
                });
            }
            else if (art == "Katalysatoren")
            {
                comboBox4.Items.AddRange(new string[]
                {
                    "Schimmersteinstäbe",
                    "Heilige Siegel"
                });
            }

            Sprache.UebersetzeListe(comboBox4);
            Komfort.Sortiere(comboBox4, false);
        }

        private void comboBox4_SelectedIndexChanged(object sender, EventArgs e)
        {
            comboBox5.Items.Clear();
            comboBox5.SelectedIndex = -1;
            comboBox5.Text = "";
            listBox2.Items.Clear();
            AktualisiereGesamtgewicht();

            if (comboBox4.SelectedIndex == -1)
            {
                comboBox5.Visible = false;
                return;
            }

            comboBox5.Visible = true;

            switch (Sprache.Deutsch(comboBox4.Text))
            {
                case "Leichte Bögen":
                    comboBox5.Items.AddRange(new string[]
                    {
                        "Kurzbogen", "Kompositbogen", "Rotholzkurzbogen",
                        "Scheusalkurzbogen", "Harfenbogen"
                    });
                    break;

                case "Bögen":
                    comboBox5.Items.AddRange(new string[]
                    {
                        "Langbogen", "Bogen der Albinaurics", "Schwarzer Bogen",
                        "Flaschenzugbogen", "Hornbogen", "Schlangenbogen",
                        "Erdenbaum-Bogen"
                    });
                    break;

                case "Grossbögen":
                    comboBox5.Items.AddRange(new string[]
                    {
                        "Grossbogen", "Golemgrossbogen", "Erdenbaum-Grossbogen",
                        "Löwengrossbogen"
                    });
                    break;

                case "Armbrüste":
                    comboBox5.Items.AddRange(new string[]
                    {
                        "Soldatenarmbrust", "Leichte Armbrust", "Schwere Armbrust",
                        "Arbalest", "Crepus' Schwarzschlüsselarmbrust",
                        "Flaschenzugarmbrust", "Vollmondarmbrust"
                    });
                    break;

                case "Ballisten":
                    comboBox5.Items.AddRange(new string[]
                    {
                        "Handballiste", "Gefässkanone"
                    });
                    break;

                case "Schimmersteinstäbe":
                    comboBox5.Items.AddRange(new string[]
                    {
                        "Astrologenstab", "Schimmersteinstab",
                        "Akademie-Schimmersteinstab", "Gräberstab",
                        "Stab der Halbmenschenkönigin", "Azurner Schimmersteinstab",
                        "Lusats Schimmersteinstab", "Carianischer Schimmersteinstab",
                        "Carianischer Schimmerklingenstab",
                        "Carianisches Königliches Zepter", "Albinauric-Stab",
                        "Stab des Verlusts", "Schimmersteinstab vom Gelmir",
                        "Kristallstab", "Fäulniskristallstab", "Meteoritenstab",
                        "Stab der Schuldigen", "Stab des Todesprinzen"
                    });
                    break;

                case "Heilige Siegel":
                    comboBox5.Items.AddRange(new string[]
                    {
                        "Finger-Siegel", "Siegel des Erdenbaums",
                        "Siegel der Goldenen Ordnung", "Schottersteinsiegel",
                        "Siegel des Riesen", "Siegel des Gottestöters",
                        "Klauenzeichen-Siegel", "Siegel der Rasenden Flamme",
                        "Siegel der Drachenkommunion"
                    });
                    break;
            }

            Sprache.UebersetzeNamen(comboBox5);
            Komfort.Sortiere(comboBox5, false);
        }

        private void comboBox5_SelectedIndexChanged(object sender, EventArgs e)
        {
            listBox2.Items.Clear();

            if (comboBox5.SelectedIndex == -1)
            {
                AktualisiereGesamtgewicht();
                return;
            }

            string waffe = comboBox5.SelectedItem?.ToString() ?? "";

            LadeWaffeAusExcel(waffe, listBox2);
            listBox2.Visible = true;

            AktualisiereGesamtgewicht();
        }
        private void LadeRuestungsListe(ComboBox box, string blattName)
        {
            box.DropDownStyle = ComboBoxStyle.DropDownList;
            box.Items.Clear();

            box.Items.Add(KeineRuestung);

            if (!File.Exists(excelDateiPfad))
                return;

            try
            {
                using (XLWorkbook workbook = OeffneExcel())
                {
                    if (!workbook.TryGetWorksheet(blattName, out IXLWorksheet blatt))
                        return;

                    int letzteZeile = blatt.LastRowUsed()?.RowNumber() ?? 3;

                    for (int zeile = 4; zeile <= letzteZeile; zeile++)
                    {
                        string name = blatt.Cell(zeile, 1).GetString().Trim();

                        if (!string.IsNullOrWhiteSpace(name))
                            box.Items.Add(name);
                    }

                    Komfort.Sortiere(box, true);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    Sprache.T("Fehler beim Lesen der Excel-Datei:") + "\n\n" + ex.Message,
                    Sprache.T("Fehler"),
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }

        private void comboBox6_SelectedIndexChanged(object sender, EventArgs e)
        {
            RuestungGewaehlt(comboBox6, "Kopfbedeckungen");
        }

        private void comboBox7_SelectedIndexChanged(object sender, EventArgs e)
        {
            RuestungGewaehlt(comboBox7, "Torsos");
        }

        private void comboBox8_SelectedIndexChanged(object? sender, EventArgs e)
        {
            RuestungGewaehlt(comboBox8, "Armschützer");
        }

        private void comboBox9_SelectedIndexChanged(object? sender, EventArgs e)
        {
            RuestungGewaehlt(comboBox9, "Beinschützer");
        }
        private void RuestungGewaehlt(ComboBox box, string blattName)
        {
            if (box.SelectedIndex == -1)
                return;

            string ruestung = box.SelectedItem?.ToString() ?? "";

            ListBox? ziel = ListBoxFuerRuestung(blattName);

            if (ziel == null)
                return;

            if (ruestung == KeineRuestung)
            {
                gewaehlteRuestung.Remove(blattName);
                ZeigeLeereRuestung(blattName);
            }
            else
            {
                LadeRuestungAusExcel(ruestung, blattName, ziel);
                gewaehlteRuestung[blattName] = ruestung;
            }

            AktualisiereGesamtgewicht();
        }

        private void LadeRuestungAusExcel(string ruestung, string blattName, ListBox zielListBox)
        {
            zielListBox.Items.Clear();

            if (!File.Exists(excelDateiPfad))
            {
                zielListBox.Items.Add(Sprache.T("Excel-Datei wurde nicht gefunden."));
                zielListBox.Items.Add("");
                zielListBox.Items.Add(Sprache.T("Gesuchter Pfad:"));
                zielListBox.Items.Add(excelDateiPfad);
                return;
            }

            try
            {
                using (XLWorkbook workbook = OeffneExcel())
                {
                    if (!workbook.TryGetWorksheet(blattName, out IXLWorksheet blatt))
                    {
                        zielListBox.Items.Add(Sprache.T("Blatt nicht gefunden: ") + blattName);
                        return;
                    }

                    int letzteZeile = blatt.LastRowUsed()?.RowNumber() ?? 3;
                    int letzteSpalte = blatt.Row(3).LastCellUsed()?.Address.ColumnNumber ?? 15;

                    for (int zeile = 4; zeile <= letzteZeile; zeile++)
                    {
                        string name = blatt.Cell(zeile, 1).GetString().Trim();

                        if (NormalisiereName(name) != NormalisiereName(ruestung))
                        {
                            continue;
                        }

                        zielListBox.Items.Add("——————————  ·  ——————————");
                        zielListBox.Items.Add(blattName + ": " + name);
                        zielListBox.Items.Add("——————————  ·  ——————————");

                        for (int spalte = 2; spalte <= letzteSpalte; spalte++)
                        {
                            string bezeichnung = blatt.Cell(3, spalte).GetString().Trim();
                            string wert = blatt.Cell(zeile, spalte).GetFormattedString();

                            if (string.IsNullOrWhiteSpace(bezeichnung))
                                continue;

                            if (bezeichnung == "Bild")
                            {
                                if (!string.IsNullOrWhiteSpace(wert))
                                    zielListBox.Items.Insert(0, "Bild: " + wert);

                                continue;
                            }

                            if (string.IsNullOrWhiteSpace(wert))
                                wert = Sprache.T("Keine Angabe");

                            zielListBox.Items.Add(
                                Sprache.T(bezeichnung) + ": " + wert
                            );
                        }

                        return;
                    }
                }

                zielListBox.Items.Add(Sprache.T("Keine Daten gefunden für: ") + ruestung);
            }
            catch (Exception ex)
            {
                zielListBox.Items.Clear();
                zielListBox.Items.Add(Sprache.T("Fehler beim Lesen der Excel-Datei:"));
                zielListBox.Items.Add("");
                zielListBox.Items.Add(ex.Message);
            }
        }
        private ListBox? ListBoxFuerRuestung(string blattName)
        {
            switch (blattName)
            {
                case "Kopfbedeckungen": return listBox3;
                case "Torsos": return listBox5;
                case "Armschützer": return listBox6;
                case "Beinschützer": return listBox7;
                default: return null;
            }
        }

        private void ZeigeLeereRuestung(string blattName)
        {
            ListBox? ziel = ListBoxFuerRuestung(blattName);

            if (ziel == null)
                return;

            ziel.Items.Clear();
            ziel.Items.Add("——————————  ·  ——————————");
            ziel.Items.Add(Sprache.T(blattName));
            ziel.Items.Add("——————————  ·  ——————————");
            ziel.Items.Add(Sprache.T("Noch nichts ausgewählt."));
        }

        private void AktualisiereGesamtgewicht()
        {
            listBox4.Items.Clear();
            listBox4.Visible = true;

            var auswahl = new List<(string Anzeige, string Name, string? Blatt)>();

            if (comboBox2.SelectedIndex != -1)
                auswahl.Add((Sprache.T("Nahkampfwaffe"), comboBox2.SelectedItem?.ToString() ?? "", null));

            if (comboBox5.SelectedIndex != -1)
                auswahl.Add((Sprache.T("Fernkampf / Katalysator"), comboBox5.SelectedItem?.ToString() ?? "", null));

            string[,] ruestungsTeile =
            {
                { "Kopfbedeckungen", Sprache.T("Kopfbedeckung") },
                { "Torsos", Sprache.T("Brustschutz") },
                { "Armschützer", Sprache.T("Armpanzerung") },
                { "Beinschützer", Sprache.T("Beinschutz") }
            };

            for (int i = 0; i < ruestungsTeile.GetLength(0); i++)
            {
                string blatt = ruestungsTeile[i, 0];

                if (gewaehlteRuestung.TryGetValue(blatt, out string? teil))
                    auswahl.Add((ruestungsTeile[i, 1], teil, blatt));
            }

            listBox4.Items.Add("——————————  ·  ——————————");
            listBox4.Items.Add(Sprache.T("Gewicht der Ausrüstung"));
            listBox4.Items.Add("——————————  ·  ——————————");

            if (auswahl.Count == 0)
            {
                listBox4.Items.Add(Sprache.T("Noch keine Ausrüstung ausgewählt."));
                return;
            }

            if (!File.Exists(excelDateiPfad))
            {
                listBox4.Items.Add(Sprache.T("Excel-Datei wurde nicht gefunden."));
                return;
            }

            try
            {
                double gesamt = 0;

                using (XLWorkbook workbook = OeffneExcel())
                {
                    foreach (var eintrag in auswahl)
                    {
                        double? gewicht = HoleGewicht(workbook, eintrag.Name, eintrag.Blatt);

                        if (gewicht.HasValue)
                        {
                            gesamt += gewicht.Value;
                            listBox4.Items.Add(
                                eintrag.Anzeige + ": " + eintrag.Name +
                                " (" + gewicht.Value.ToString("0.0") + ")"
                            );
                        }
                        else
                        {
                            listBox4.Items.Add(
                                eintrag.Anzeige + ": " + eintrag.Name +
                                " (" + Sprache.T("Gewicht nicht gefunden") + ")"
                            );
                        }
                    }
                }

                listBox4.Items.Add("--------------------------------");
                listBox4.Items.Add(Sprache.T("Gesamtgewicht: ") + gesamt.ToString("0.0"));

                ZeigeGewichtsklasse(gesamt);
            }
            catch (Exception ex)
            {
                listBox4.Items.Add(Sprache.T("Fehler beim Lesen der Excel-Datei:"));
                listBox4.Items.Add(ex.Message);
            }
        }
        private static double? HoleGewicht(XLWorkbook workbook, string name, string? blattName)
        {
            foreach (var blatt in workbook.Worksheets)
            {
                if (blattName != null)
                {
                    if (blatt.Name != blattName)
                        continue;
                }
                else
                {
                    string kopf = blatt.Cell(3, 1).GetString().Trim();

                    if (!string.Equals(kopf, "Waffe", StringComparison.OrdinalIgnoreCase))
                        continue;
                }
                int letzteSpalte = blatt.Row(3).LastCellUsed()?.Address.ColumnNumber ?? 0;
                int gewichtSpalte = -1;

                for (int spalte = 1; spalte <= letzteSpalte; spalte++)
                {
                    if (blatt.Cell(3, spalte).GetString().Trim() == "Gewicht")
                    {
                        gewichtSpalte = spalte;
                        break;
                    }
                }

                if (gewichtSpalte == -1)
                    continue;

                int letzteZeile = blatt.LastRowUsed()?.RowNumber() ?? 3;

                for (int zeile = 4; zeile <= letzteZeile; zeile++)
                {
                    string zellName = blatt.Cell(zeile, 1).GetString().Trim();

                    if (NormalisiereName(zellName) != NormalisiereName(name))
                        continue;

                    if (blatt.Cell(zeile, gewichtSpalte).TryGetValue(out double gewicht))
                        return gewicht;

                    return null;
                }
            }

            return null;
        }
        private XLWorkbook OeffneExcel()
        {
            using (FileStream stream = new FileStream(excelDateiPfad, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                return new XLWorkbook(stream);
            }
        }
        private void StatEingabePruefen(object? sender, EventArgs e)
        {
            NumericUpDown? feld = sender as NumericUpDown;

            if (feld == null)
                return;

            int zahl;

            if (int.TryParse(feld.Text, out zahl))
            {
                if (zahl > feld.Maximum)
                {
                    feld.Value = feld.Maximum;
                    feld.Text = feld.Maximum.ToString();

                    feld.Select(feld.Text.Length, 0);
                }
            }
        }

        private void StatsGeaendert(object? sender, EventArgs e)
        {
            if (comboBox2.SelectedIndex != -1)
            {
                string waffe = comboBox2.SelectedItem?.ToString() ?? "";
                LadeWaffeAusExcel(waffe, listBox1);
            }

            if (comboBox5.SelectedIndex != -1)
            {
                string waffe = comboBox5.SelectedItem?.ToString() ?? "";
                LadeWaffeAusExcel(waffe, listBox2);
            }

            if (favoritenFenster != null && !favoritenFenster.IsDisposed)
            {
                favoritenFenster.AktualisiereAnzeige();
            }

            if (vergleichFenster != null && !vergleichFenster.IsDisposed)
            {
                vergleichFenster.AktualisiereAnzeige();
            }
        }
        private void ZeigeWaffeMitStats(IXLWorksheet blatt, int zeile, ListBox zielListBox)
        {
            int staerke = (int)numericUpDown1.Value;
            int geschick = (int)numericUpDown2.Value;
            int intelligenz = (int)numericUpDown3.Value;
            int glaube = (int)numericUpDown4.Value;
            int arkan = (int)numericUpDown5.Value;

            double phys = HoleZahl(blatt, zeile, "Phys.");
            double nebenSchaden = HoleZahl(blatt, zeile, "Neben-Schaden");

            int stufe = (int)numericUpDown7.Value;

            if (zielListBox == listBox2)
                stufe = (int)numericUpDown8.Value;

            if (vorgegebeneStufe >= 0)
                stufe = vorgegebeneStufe;

            string steinArt = HoleText(blatt, zeile, "Verbesserung");
            int maxStufe = 25;

            if (steinArt.StartsWith("Dunkle") || steinArt.StartsWith("Somber"))
                maxStufe = 10;

            if (steinArt.StartsWith("Nicht") || steinArt.StartsWith("Cannot"))
                maxStufe = 0;

            bool zuHoch = false;

            if (stufe > maxStufe)
            {
                stufe = maxStufe;
                zuHoch = true;
            }

            double anteil = 0;

            if (maxStufe > 0)
                anteil = (double)stufe / maxStufe;

            double schadenFaktor = 1 + 1.45 * anteil;
            double skalierungFaktor = 1 + 0.5 * anteil;

            phys = phys * schadenFaktor;
            nebenSchaden = nebenSchaden * schadenFaktor;

            string skalStaerke = HoleText(blatt, zeile, "Skal. STR");
            string skalGeschick = HoleText(blatt, zeile, "Skal. DEX");
            string skalIntelligenz = HoleText(blatt, zeile, "Skal. INT");
            string skalGlaube = HoleText(blatt, zeile, "Skal. GLA");
            string skalArkan = HoleText(blatt, zeile, "Skal. ARK");

            int anfStaerke = (int)HoleZahl(blatt, zeile, "Anf. STR");
            int anfGeschick = (int)HoleZahl(blatt, zeile, "Anf. DEX");
            int anfIntelligenz = (int)HoleZahl(blatt, zeile, "Anf. INT");
            int anfGlaube = (int)HoleZahl(blatt, zeile, "Anf. GLA");
            int anfArkan = (int)HoleZahl(blatt, zeile, "Anf. ARK");

            zielListBox.Items.Add("--------------------------------");
            zielListBox.Items.Add(Sprache.T("Mit deinen Stats (geschätzt):"));

            if (maxStufe == 0)
                zielListBox.Items.Add(Sprache.T("Verbesserung: nicht möglich"));
            else
                zielListBox.Items.Add(Sprache.T("Verbesserung: +") + stufe + " (" + Sprache.T("höchstens +") + maxStufe + ")");

            if (zuHoch)
                zielListBox.Items.Add(Sprache.T("Diese Waffe geht nur bis +") + maxStufe + ".");

            bool alleErfuellt = true;

            if (staerke < anfStaerke)
            {
                zielListBox.Items.Add(Sprache.T("STR") + Sprache.T(" zu tief: ") + staerke + Sprache.T(" von ") + anfStaerke);
                alleErfuellt = false;
            }

            if (geschick < anfGeschick)
            {
                zielListBox.Items.Add(Sprache.T("DEX") + Sprache.T(" zu tief: ") + geschick + Sprache.T(" von ") + anfGeschick);
                alleErfuellt = false;
            }

            if (intelligenz < anfIntelligenz)
            {
                zielListBox.Items.Add(Sprache.T("INT") + Sprache.T(" zu tief: ") + intelligenz + Sprache.T(" von ") + anfIntelligenz);
                alleErfuellt = false;
            }

            if (glaube < anfGlaube)
            {
                zielListBox.Items.Add(Sprache.T("GLA") + Sprache.T(" zu tief: ") + glaube + Sprache.T(" von ") + anfGlaube);
                alleErfuellt = false;
            }

            if (arkan < anfArkan)
            {
                zielListBox.Items.Add(Sprache.T("ARK") + Sprache.T(" zu tief: ") + arkan + Sprache.T(" von ") + anfArkan);
                alleErfuellt = false;
            }

            if (alleErfuellt)
            {
                zielListBox.Items.Add(Sprache.T("Anforderungen: alle erfüllt"));
            }

            double bonusPhys = 0;
            bonusPhys = bonusPhys + phys * Skalierungsfaktor(skalStaerke) * skalierungFaktor * StatKurve(staerke);
            bonusPhys = bonusPhys + phys * Skalierungsfaktor(skalGeschick) * skalierungFaktor * StatKurve(geschick);

            double bonusNeben = 0;
            bonusNeben = bonusNeben + nebenSchaden * Skalierungsfaktor(skalIntelligenz) * skalierungFaktor * StatKurve(intelligenz);
            bonusNeben = bonusNeben + nebenSchaden * Skalierungsfaktor(skalGlaube) * skalierungFaktor * StatKurve(glaube);
            bonusNeben = bonusNeben + nebenSchaden * Skalierungsfaktor(skalArkan) * skalierungFaktor * StatKurve(arkan);

            double gesamtPhys = phys + bonusPhys;
            double gesamtNeben = nebenSchaden + bonusNeben;
            double gesamt = gesamtPhys + gesamtNeben;

            if (!alleErfuellt)
            {
                gesamt = gesamt * 0.6;
            }

            zielListBox.Items.Add("Phys.: " + phys.ToString("0") + " + " + bonusPhys.ToString("0") + " = " + gesamtPhys.ToString("0"));

            if (nebenSchaden > 0)
            {
                zielListBox.Items.Add(Sprache.T("Neben-Schaden") + ": " + nebenSchaden.ToString("0") + " + " + bonusNeben.ToString("0") + " = " + gesamtNeben.ToString("0"));
            }

            if (!alleErfuellt)
            {
                zielListBox.Items.Add(Sprache.T("Abzug, weil Anforderungen fehlen: -40%"));
            }

            zielListBox.Items.Add(Sprache.T("Angriffskraft gesamt: ") + gesamt.ToString("0"));
        }

        private static double Skalierungsfaktor(string buchstabe)
        {
            switch (buchstabe.Trim().ToUpper())
            {
                case "S": return 1.8;
                case "A": return 1.5;
                case "B": return 1.1;
                case "C": return 0.75;
                case "D": return 0.4;
                case "E": return 0.15;
                default: return 0;
            }
        }

        private static double StatKurve(int stat)
        {
            double prozent;

            if (stat <= 1)
            {
                prozent = 0;
            }
            else if (stat <= 18)
            {
                prozent = 25.0 * (stat - 1) / 17;
            }
            else if (stat <= 60)
            {
                prozent = 25 + 50.0 * (stat - 18) / 42;
            }
            else if (stat <= 80)
            {
                prozent = 75 + 15.0 * (stat - 60) / 20;
            }
            else
            {
                prozent = 90 + 10.0 * (stat - 80) / 19;
            }

            return prozent / 100;
        }

        private static string HoleText(IXLWorksheet blatt, int zeile, string ueberschrift)
        {
            int letzteSpalte = blatt.Row(3).LastCellUsed()?.Address.ColumnNumber ?? 1;

            for (int spalte = 1; spalte <= letzteSpalte; spalte++)
            {
                if (blatt.Cell(3, spalte).GetString().Trim() == ueberschrift)
                {
                    return blatt.Cell(zeile, spalte).GetString().Trim();
                }
            }

            return "";
        }
        private static double HoleZahl(IXLWorksheet blatt, int zeile, string ueberschrift)
        {
            int letzteSpalte = blatt.Row(3).LastCellUsed()?.Address.ColumnNumber ?? 1;

            for (int spalte = 1; spalte <= letzteSpalte; spalte++)
            {
                if (blatt.Cell(3, spalte).GetString().Trim() == ueberschrift)
                {
                    double zahl;

                    if (blatt.Cell(zeile, spalte).TryGetValue(out zahl))
                    {
                        return zahl;
                    }

                    return 0;
                }
            }

            return 0;
        }

        private void AusdauerGeaendert(object? sender, EventArgs e)
        {
            AktualisiereGesamtgewicht();
        }

        private static double MaximalesGewicht(int ausdauer)
        {
            double maximum;

            if (ausdauer <= 8)
            {
                maximum = 45;
            }
            else if (ausdauer <= 25)
            {
                maximum = 45 + 27.0 * (ausdauer - 8) / 17;
            }
            else if (ausdauer <= 60)
            {
                double anteil = (ausdauer - 25) / 35.0;
                maximum = 72 + 48 * (1 - Math.Pow(1 - anteil, 1.2));
            }
            else
            {
                maximum = 120 + 40.0 * (ausdauer - 60) / 39;
            }

            return maximum;
        }

        private void ZeigeGewichtsklasse(double gesamt)
        {
            int ausdauer = (int)numericUpDown6.Value;
            double maximum = MaximalesGewicht(ausdauer);

            double prozent = gesamt / maximum * 100;

            string klasse;

            if (prozent < 30)
            {
                klasse = Sprache.T("Niedriges Gewicht (schnelle Ausweichrolle)");
            }
            else if (prozent < 70)
            {
                klasse = Sprache.T("Mittleres Gewicht (normale Ausweichrolle)");
            }
            else if (prozent <= 100)
            {
                klasse = Sprache.T("Hohes Gewicht (langsame Ausweichrolle)");
            }
            else
            {
                klasse = Sprache.T("Überladen (kein Ausweichen, nur gehen)");
            }

            listBox4.Items.Add(Sprache.T("Max. Gewicht (Ausdauer ") + ausdauer + "): " + maximum.ToString("0.0"));
            listBox4.Items.Add(Sprache.T("Belastung: ") + prozent.ToString("0.0") + " %");
            listBox4.Items.Add("--------------------------------");
            listBox4.Items.Add(klasse);
        }

        private static string NormalisiereName(string name)
        {
            if (string.IsNullOrWhiteSpace(name))
                return "";

            return name
                .Trim()
                .ToLowerInvariant()
                .Replace("ß", "ss")
                .Replace(" ", "")
                .Replace("-", "");
        }

        private void Form1_Paint(object? sender, PaintEventArgs e)
        {
            Design.MaleHintergrund(e.Graphics, this.ClientRectangle);
        }

        private void label1_Click(object sender, EventArgs e)
        {
        }

        private void label2_Click(object sender, EventArgs e)
        {
        }

        private void listBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
        }

        // ============================================================
        // STATS SPEICHERN
        // ============================================================

        private readonly string statsDateiPfad =
            Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "Elden Ring Datenbank",
                "stats.txt"
            );

        private void Form1_FormClosing(object? sender, FormClosingEventArgs e)
        {
            SpeichereStats();
        }

        private void SpeichereStats()
        {
            string[] zeilen =
            {
                numericUpDown1.Value.ToString(),
                numericUpDown2.Value.ToString(),
                numericUpDown3.Value.ToString(),
                numericUpDown4.Value.ToString(),
                numericUpDown5.Value.ToString(),
                numericUpDown6.Value.ToString(),
                numericUpDown7.Value.ToString(),
                numericUpDown8.Value.ToString()
            };

            try
            {
                string? ordner = Path.GetDirectoryName(statsDateiPfad);

                if (ordner != null)
                {
                    Directory.CreateDirectory(ordner);
                }

                File.WriteAllLines(statsDateiPfad, zeilen);
            }
            catch (Exception ex)
            {
                MessageBox.Show(Sprache.T("Stats konnten nicht gespeichert werden:") + "\n\n" + ex.Message);
            }
        }

        private void LadeStats()
        {
            if (!File.Exists(statsDateiPfad))
                return;

            try
            {
                string[] zeilen = File.ReadAllLines(statsDateiPfad);

                if (zeilen.Length < 6)
                    return;

                numericUpDown1.Value = StatAusText(zeilen[0]);
                numericUpDown2.Value = StatAusText(zeilen[1]);
                numericUpDown3.Value = StatAusText(zeilen[2]);
                numericUpDown4.Value = StatAusText(zeilen[3]);
                numericUpDown5.Value = StatAusText(zeilen[4]);
                numericUpDown6.Value = StatAusText(zeilen[5]);

                if (zeilen.Length >= 8)
                {
                    numericUpDown7.Value = StufeAusText(zeilen[6]);
                    numericUpDown8.Value = StufeAusText(zeilen[7]);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(Sprache.T("Stats konnten nicht geladen werden:") + "\n\n" + ex.Message);
            }
        }

        private static decimal StufeAusText(string text)
        {
            int zahl;

            if (!int.TryParse(text.Trim(), out zahl))
                return 0;

            if (zahl < 0)
                zahl = 0;

            if (zahl > 25)
                zahl = 25;

            return zahl;
        }

        private static decimal StatAusText(string text)
        {
            int zahl;

            if (!int.TryParse(text.Trim(), out zahl))
                return 10;

            if (zahl < 1)
                zahl = 1;

            if (zahl > 99)
                zahl = 99;

            return zahl;
        }

        private void button1_Click_1(object sender, EventArgs e)
        {
            this.Close();
        }

        private void listBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (comboBox2.SelectedIndex == -1)
            {
                MessageBox.Show(Sprache.T("Bitte zuerst eine Nahkampfwaffe auswählen."));
                return;
            }

            string kategorie = Sprache.Deutsch(comboBox1.Text);
            string waffe = comboBox2.SelectedItem?.ToString() ?? "";

            SpeichereFavorit("Nahkampf", kategorie, waffe);
        }

        private void button3_Click(object sender, EventArgs e)
        {
            if (comboBox5.SelectedIndex == -1)
            {
                MessageBox.Show(Sprache.T("Bitte zuerst eine Fernkampfwaffe oder einen Katalysator auswählen."));
                return;
            }

            string art = Sprache.Deutsch(comboBox3.Text);
            string kategorie = Sprache.Deutsch(comboBox4.Text);
            string waffe = comboBox5.SelectedItem?.ToString() ?? "";

            SpeichereFavorit(art, kategorie, waffe);
        }

        private void SpeichereFavorit(string art, string kategorie, string waffe)
        {
            try
            {
                bool neu = Favoriten.Hinzufuegen(art, kategorie, Sprache.DeutscherName(waffe));

                if (neu)
                {
                    MessageBox.Show(waffe + Sprache.T(" wurde zu den Favoriten hinzugefügt."), Sprache.T("Favoriten"));
                }
                else
                {
                    MessageBox.Show(waffe + Sprache.T(" ist schon in den Favoriten."), Sprache.T("Favoriten"));
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(Sprache.T("Favorit konnte nicht gespeichert werden:") + "\n\n" + ex.Message);
            }
        }
        private void button4_Click(object sender, EventArgs e)
        {
            if (favoritenFenster != null && !favoritenFenster.IsDisposed)
            {
                favoritenFenster.Activate();
                return;
            }

            favoritenFenster = new FavoritenForm(this);
            favoritenFenster.Show(this);
        }
        // ============================================================
        // ZUFALLS-BUILD
        // ============================================================

        private void ZufallsBuild_Click(object? sender, EventArgs e)
        {
            comboBox1.SelectedIndex = zufall.Next(comboBox1.Items.Count);

            if (comboBox2.Items.Count > 0)
                comboBox2.SelectedIndex = zufall.Next(comboBox2.Items.Count);

            comboBox3.SelectedIndex = zufall.Next(comboBox3.Items.Count);

            if (comboBox4.Items.Count > 0)
                comboBox4.SelectedIndex = zufall.Next(comboBox4.Items.Count);

            if (comboBox5.Items.Count > 0)
                comboBox5.SelectedIndex = zufall.Next(comboBox5.Items.Count);

            WaehleZufaelligeRuestung(comboBox6);
            WaehleZufaelligeRuestung(comboBox7);
            WaehleZufaelligeRuestung(comboBox8);
            WaehleZufaelligeRuestung(comboBox9);

            List<string> talismane = ZufaelligeNamen("Talismane", 4);
            List<string> geisterasche = ZufaelligeNamen("Geisteraschen", 1);

            string text = "";
            text = text + Sprache.T("Nahkampfwaffe") + ": " + comboBox2.Text + "\n";
            text = text + Sprache.T("Fernkampf / Katalysator") + ": " + comboBox5.Text + "\n";
            text = text + "\n";
            text = text + Sprache.T("Kopfbedeckung") + ": " + comboBox6.Text + "\n";
            text = text + Sprache.T("Brustschutz") + ": " + comboBox7.Text + "\n";
            text = text + Sprache.T("Armpanzerung") + ": " + comboBox8.Text + "\n";
            text = text + Sprache.T("Beinschutz") + ": " + comboBox9.Text + "\n";
            text = text + "\n";
            text = text + Sprache.T("Talismane") + ": " + string.Join(", ", talismane) + "\n";
            text = text + Sprache.T("Geisterasche") + ": " + string.Join(", ", geisterasche);

            MessageBox.Show(text, Sprache.T("Dein Zufalls-Build"));
        }

        private void WaehleZufaelligeRuestung(ComboBox box)
        {
            if (box.Items.Count > 1)
                box.SelectedIndex = zufall.Next(1, box.Items.Count);
        }

        private List<string> ZufaelligeNamen(string blattName, int anzahl)
        {
            List<string> alleNamen = new List<string>();
            List<string> gewaehlt = new List<string>();

            if (!File.Exists(excelDateiPfad))
                return gewaehlt;

            try
            {
                using (XLWorkbook workbook = OeffneExcel())
                {
                    if (!workbook.TryGetWorksheet(blattName, out IXLWorksheet blatt))
                        return gewaehlt;

                    int letzteZeile = blatt.LastRowUsed()?.RowNumber() ?? 3;

                    for (int zeile = 4; zeile <= letzteZeile; zeile++)
                    {
                        string name = blatt.Cell(zeile, 1).GetString().Trim();

                        if (name != "")
                            alleNamen.Add(name);
                    }
                }
            }
            catch
            {
                return gewaehlt;
            }

            while (gewaehlt.Count < anzahl && alleNamen.Count > 0)
            {
                int nummer = zufall.Next(alleNamen.Count);
                gewaehlt.Add(alleNamen[nummer]);
                alleNamen.RemoveAt(nummer);
            }

            return gewaehlt;
        }

        // ============================================================
        // WAFFENVERGLEICH
        // ============================================================

        private void VergleichKnopf_Click(object? sender, EventArgs e)
        {
            if (vergleichFenster != null && !vergleichFenster.IsDisposed)
            {
                vergleichFenster.Activate();
                return;
            }

            vergleichFenster = new VergleichForm(this);
            vergleichFenster.Show(this);
        }

        public void ZeigeWaffeMitStufe(string waffe, ListBox zielListBox, int stufe)
        {
            vorgegebeneStufe = stufe;
            LadeWaffeAusExcel(waffe, zielListBox);
            vorgegebeneStufe = -1;
        }

        public void ZeigeWaffe(string waffe, ListBox zielListBox)
        {
            LadeWaffeAusExcel(Sprache.Name(waffe), zielListBox);
        }

        private void listBox3_SelectedIndexChanged(object sender, EventArgs e)
        {
        }
    }
}
