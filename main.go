package main

import (
	"encoding/csv"
	"encoding/json"
	"errors"
	"flag"
	"fmt"
	"math"
	"os"
	"path/filepath"
	"sort"
	"strconv"
	"strings"
	"text/template"
	"time"

	"github.com/xuri/excelize/v2"
)

var allowedLocations = []string{
	"Goddelijke Verlosser",
	"De Heer die wederkomt",
	"H. Andreas",
	"H. Paulus",
}

type Config struct {
	InputPath       string
	OutDir          string
	AgeBin          int
	ProjectionYears int
	LifeExpectancy  float64
	LifeSD          float64
	ReferenceDate   time.Time
	MaxAge          int
}

type Member struct {
	Location string
	Birth    time.Time
	Age      int
}

type ParseStats struct {
	RowsRead                 int
	IncludedRows             int
	SkippedNoStatus          int
	SkippedWrongStatus       int
	SkippedNoParishMatch     int
	SkippedUnknownLocation   int
	SkippedMissingBirthDate  int
	SkippedUnparseableBirth  int
	GenderMan                int
	GenderWoman              int
	GenderUnknown            int
	GenderBlank              int
	IncludedByParishNumber   int
	IncludedByLocationName   int
	IncludedByBothIndicators int
}

func main() {
	cfg, err := parseFlags()
	if err != nil {
		exitWithError(err)
	}

	if err := os.MkdirAll(cfg.OutDir, 0o755); err != nil {
		exitWithError(fmt.Errorf("create output directory: %w", err))
	}

	members, stats, err := loadMembers(cfg)
	if err != nil {
		exitWithError(err)
	}

	if len(members) == 0 {
		exitWithError(errors.New("no members matched the filters; check column names and input data"))
	}

	byLocation := groupMembersByLocation(members)
	labels := ageBinLabels(cfg.AgeBin, cfg.MaxAge)

	if err := writeDemographicsCSV(filepath.Join(cfg.OutDir, "demographics_summary.csv"), byLocation, labels, cfg.AgeBin, cfg.MaxAge); err != nil {
		exitWithError(err)
	}

	projection := projectPopulation(byLocation, cfg)
	projectionOptimistic := projectPopulationWithLE(byLocation, cfg, cfg.LifeExpectancy+3, cfg.LifeSD)

	if err := writeProjectionCSV(filepath.Join(cfg.OutDir, "projection_summary.csv"), projection, cfg); err != nil {
		exitWithError(err)
	}

	if err := writeHTML(filepath.Join(cfg.OutDir, "index.html"), members, byLocation, labels, cfg, projection, projectionOptimistic, stats); err != nil {
		exitWithError(err)
	}

	printSummary(stats, members, byLocation, cfg)
}

func parseFlags() (Config, error) {
	input := flag.String("input", "./ledenadministratie_2026-05.xlsx", "Path to Excel file")
	outDir := flag.String("out", "./output", "Output directory")
	ageBin := flag.Int("age-bin", 5, "Age group width (years)")
	projectionYears := flag.Int("projection-years", 10, "Projection horizon in years")
	lifeExpectancy := flag.Float64("life-expectancy", 82.0, "Average life expectancy in years")
	lifeSD := flag.Float64("life-sd", 10.0, "Standard deviation for lifespan distribution")
	referenceDate := flag.String("reference-date", time.Now().Format("2006-01-02"), "Reference date for age calculation (YYYY-MM-DD)")
	maxAge := flag.Int("max-age", 100, "Maximum age bucket cap (last bucket is max-age+)")
	flag.Parse()

	if *ageBin <= 0 {
		return Config{}, errors.New("-age-bin must be > 0")
	}
	if *projectionYears <= 0 {
		return Config{}, errors.New("-projection-years must be > 0")
	}
	if *lifeExpectancy <= 0 {
		return Config{}, errors.New("-life-expectancy must be > 0")
	}
	if *lifeSD <= 0 {
		return Config{}, errors.New("-life-sd must be > 0")
	}
	if *maxAge < *ageBin {
		return Config{}, errors.New("-max-age must be >= -age-bin")
	}

	ref, err := time.Parse("2006-01-02", *referenceDate)
	if err != nil {
		return Config{}, fmt.Errorf("invalid -reference-date: %w", err)
	}

	return Config{
		InputPath:       *input,
		OutDir:          *outDir,
		AgeBin:          *ageBin,
		ProjectionYears: *projectionYears,
		LifeExpectancy:  *lifeExpectancy,
		LifeSD:          *lifeSD,
		ReferenceDate:   ref,
		MaxAge:          *maxAge,
	}, nil
}

func loadMembers(cfg Config) ([]Member, ParseStats, error) {
	f, err := excelize.OpenFile(cfg.InputPath)
	if err != nil {
		return nil, ParseStats{}, fmt.Errorf("open excel file: %w", err)
	}
	defer func() { _ = f.Close() }()

	sheets := f.GetSheetList()
	if len(sheets) == 0 {
		return nil, ParseStats{}, errors.New("no sheets in workbook")
	}

	rows, err := f.GetRows(sheets[0])
	if err != nil {
		return nil, ParseStats{}, fmt.Errorf("read rows: %w", err)
	}
	if len(rows) < 2 {
		return nil, ParseStats{}, errors.New("sheet has no data rows")
	}

	headers := mapHeaders(rows[0])
	required := []string{"Relatiestatus", "Geografisch locatienaam", "Geografisch parochienummer", "Geboortedatum", "Geslacht"}
	for _, col := range required {
		if _, ok := headers[normalize(col)]; !ok {
			return nil, ParseStats{}, fmt.Errorf("missing required column: %s", col)
		}
	}

	statusIdx := headers[normalize("Relatiestatus")]
	locIdx := headers[normalize("Geografisch locatienaam")]
	parIdx := headers[normalize("Geografisch parochienummer")]
	birthIdx := headers[normalize("Geboortedatum")]
	genderIdx := headers[normalize("Geslacht")]

	allowed := make(map[string]string)
	for _, loc := range allowedLocations {
		allowed[normalize(loc)] = loc
	}

	members := make([]Member, 0, len(rows)-1)
	stats := ParseStats{}

	for _, row := range rows[1:] {
		stats.RowsRead++

		status := cell(row, statusIdx)
		if strings.TrimSpace(status) == "" {
			stats.SkippedNoStatus++
			continue
		}
		if normalize(status) != normalize("Parochiaan") {
			stats.SkippedWrongStatus++
			continue
		}

		locationNameRaw := strings.TrimSpace(cell(row, locIdx))
		locationName := ""
		if canonical, ok := allowed[normalize(locationNameRaw)]; ok {
			locationName = canonical
		}

		parishNum := normalize(cell(row, parIdx))
		matchesParishNum := parishNum == "12493"
		matchesLoc := locationName != ""

		// Strict parish filter: both parish number and location must match.
		if !matchesParishNum {
			stats.SkippedNoParishMatch++
			continue
		}
		if !matchesLoc {
			stats.SkippedUnknownLocation++
			continue
		}

		stats.IncludedByParishNumber++
		stats.IncludedByLocationName++
		stats.IncludedByBothIndicators++

		birthRaw := strings.TrimSpace(cell(row, birthIdx))
		if birthRaw == "" {
			stats.SkippedMissingBirthDate++
			continue
		}
		birthDate, err := parseBirthDate(birthRaw)
		if err != nil {
			stats.SkippedUnparseableBirth++
			continue
		}

		age := ageAt(birthDate, cfg.ReferenceDate)
		if age < 0 {
			continue
		}

		gender := normalize(cell(row, genderIdx))
		switch gender {
		case normalize("Man"):
			stats.GenderMan++
		case normalize("Vrouw"):
			stats.GenderWoman++
		case normalize("Onbekend"):
			stats.GenderUnknown++
		case "":
			stats.GenderBlank++
		}

		members = append(members, Member{
			Location: locationName,
			Birth:    birthDate,
			Age:      age,
		})
		stats.IncludedRows++
	}

	return members, stats, nil
}

func mapHeaders(headerRow []string) map[string]int {
	headers := make(map[string]int, len(headerRow))
	for idx, h := range headerRow {
		headers[normalize(h)] = idx
	}
	return headers
}

func normalize(s string) string {
	s = strings.TrimSpace(strings.ToLower(s))
	s = strings.Join(strings.Fields(s), " ")
	return s
}

func cell(row []string, idx int) string {
	if idx < 0 || idx >= len(row) {
		return ""
	}
	return row[idx]
}

func parseBirthDate(v string) (time.Time, error) {
	layouts := []string{
		"2006-01-02",
		"02-01-2006",
		"2-1-2006",
		"02/01/2006",
		"2/1/2006",
		"01/02/2006",
		"1/2/2006",
		"02.01.2006",
		"2.1.2006",
		"2006/01/02",
		"02 Jan 2006",
		"2 Jan 2006",
		"02-01-06",
		"2-1-06",
	}
	for _, layout := range layouts {
		if t, err := time.Parse(layout, v); err == nil {
			return t, nil
		}
	}

	if serial, err := strconv.ParseFloat(strings.ReplaceAll(v, ",", "."), 64); err == nil {
		if t, err := excelize.ExcelDateToTime(serial, false); err == nil {
			return t, nil
		}
	}

	return time.Time{}, fmt.Errorf("unsupported date format: %q", v)
}

func ageAt(birth, ref time.Time) int {
	age := ref.Year() - birth.Year()
	birthdayThisYear := time.Date(ref.Year(), birth.Month(), birth.Day(), 0, 0, 0, 0, ref.Location())
	if ref.Before(birthdayThisYear) {
		age--
	}
	return age
}

func groupMembersByLocation(members []Member) map[string][]Member {
	out := make(map[string][]Member, len(allowedLocations))
	for _, loc := range allowedLocations {
		out[loc] = []Member{}
	}
	for _, m := range members {
		out[m.Location] = append(out[m.Location], m)
	}
	return out
}

func ageBinLabels(binSize, maxAge int) []string {
	labels := make([]string, 0, (maxAge/binSize)+2)
	for start := 0; start <= maxAge-binSize+1; start += binSize {
		end := start + binSize - 1
		if end > maxAge {
			end = maxAge
		}
		labels = append(labels, fmt.Sprintf("%d-%d", start, end))
	}
	labels = append(labels, fmt.Sprintf("%d+", maxAge+1))
	return labels
}

func ageBinCounts(members []Member, binSize, maxAge int, labels []string) []float64 {
	counts := make([]float64, len(labels))
	for _, m := range members {
		idx := m.Age / binSize
		maxRegularBins := len(labels) - 1
		if idx >= maxRegularBins || m.Age > maxAge {
			idx = len(labels) - 1
		}
		if idx < 0 {
			continue
		}
		counts[idx]++
	}
	return counts
}

func buildAgeDistributionSeries(allMembers []Member, byLocation map[string][]Member, cfg Config, labels []string) []ageDistributionSeries {
	series := make([]ageDistributionSeries, 0, 2)
	current := ageDistributionSeries{
		Year:       cfg.ReferenceDate.Year(),
		Label:      fmt.Sprintf("%d", cfg.ReferenceDate.Year()),
		ByLocation: make(map[string][]float64, len(allowedLocations)+1),
	}
	current.ByLocation["totaal"] = ageBinCounts(allMembers, cfg.AgeBin, cfg.MaxAge, labels)
	for _, loc := range allowedLocations {
		current.ByLocation[sanitizeFileName(loc)] = ageBinCounts(byLocation[loc], cfg.AgeBin, cfg.MaxAge, labels)
	}
	series = append(series, current)

	futureYear := cfg.ReferenceDate.Year() + cfg.ProjectionYears
	future := ageDistributionSeries{
		Year:       futureYear,
		Label:      fmt.Sprintf("%d", futureYear),
		ByLocation: make(map[string][]float64, len(allowedLocations)+1),
	}
	future.ByLocation["totaal"] = projectedAgeBinCounts(allMembers, cfg.ProjectionYears, cfg.AgeBin, cfg.MaxAge, labels, cfg.LifeExpectancy, cfg.LifeSD)
	for _, loc := range allowedLocations {
		future.ByLocation[sanitizeFileName(loc)] = projectedAgeBinCounts(byLocation[loc], cfg.ProjectionYears, cfg.AgeBin, cfg.MaxAge, labels, cfg.LifeExpectancy, cfg.LifeSD)
	}
	series = append(series, future)

	return series
}

func projectedAgeBinCounts(members []Member, yearsAhead, binSize, maxAge int, labels []string, lifeExpectancy, lifeSD float64) []float64 {
	counts := make([]float64, len(labels))
	for _, m := range members {
		futureAge := m.Age + yearsAhead
		idx := futureAge / binSize
		if idx >= len(labels)-1 || futureAge > maxAge {
			idx = len(labels) - 1
		}
		if idx < 0 {
			continue
		}
		counts[idx] += survivalProbability(float64(m.Age), float64(yearsAhead), lifeExpectancy, lifeSD)
	}
	return counts
}

// ── HTML report ──────────────────────────────────────────────────────────────

type htmlData struct {
	GeneratedAt           string
	ReferenceYear         int
	TotalMembers          int
	AgeBin                int
	LifeExpectancy        float64
	LifeSDLabel           float64
	OptimisticLE          float64
	RowsRead              int
	IncludedRows          int
	ExcludedNoStatus      int
	ExcludedWrongStatus   int
	ExcludedOutsideParish int
	ExcludedUnknownLoc    int
	ExcludedMissingBirth  int
	ExcludedBadBirth      int
	GenderMan             int
	GenderWoman           int
	GenderUnknown         int
	GenderBlank           int
	Labels                string // JSON
	Tabs                  string // JSON
	AgeDistributionSeries string // JSON
	ProjectionYears       string // JSON
	ProjectionYearsVal    int
	ProjectionBase        string // JSON map[loc][]float64
	ProjectionOpt         string // JSON map[loc][]float64
	CalendarYears         string // JSON []int
}

func mustJSON(v any) string {
	b, err := json.Marshal(v)
	if err != nil {
		panic(err)
	}
	return string(b)
}

type tabData struct {
	ID     string
	Label  string
	Counts []float64
}

type ageDistributionSeries struct {
	Year       int                  `json:"year"`
	Label      string               `json:"label"`
	ByLocation map[string][]float64 `json:"byLocation"`
}

func writeHTML(path string, allMembers []Member, byLocation map[string][]Member,
	labels []string, cfg Config, proj, projOpt ProjectionResult, stats ParseStats) error {

	ageSeries := buildAgeDistributionSeries(allMembers, byLocation, cfg, labels)
	tabs := make([]tabData, 0, len(allowedLocations)+1)
	totalCounts := ageSeries[0].ByLocation["totaal"]
	tabs = append(tabs, tabData{ID: "totaal", Label: "Totaal", Counts: totalCounts})
	for _, loc := range allowedLocations {
		tabs = append(tabs, tabData{
			ID:     sanitizeFileName(loc),
			Label:  loc,
			Counts: ageSeries[0].ByLocation[sanitizeFileName(loc)],
		})
	}

	calYears := make([]int, len(proj.Years))
	for i, y := range proj.Years {
		calYears[i] = cfg.ReferenceDate.Year() + y
	}

	d := htmlData{
		GeneratedAt:           time.Now().Format("02-01-2006 15:04"),
		ReferenceYear:         cfg.ReferenceDate.Year(),
		TotalMembers:          len(allMembers),
		AgeBin:                cfg.AgeBin,
		LifeExpectancy:        cfg.LifeExpectancy,
		LifeSDLabel:           cfg.LifeSD,
		OptimisticLE:          cfg.LifeExpectancy + 3,
		RowsRead:              stats.RowsRead,
		IncludedRows:          stats.IncludedRows,
		ExcludedNoStatus:      stats.SkippedNoStatus,
		ExcludedWrongStatus:   stats.SkippedWrongStatus,
		ExcludedOutsideParish: stats.SkippedNoParishMatch,
		ExcludedUnknownLoc:    stats.SkippedUnknownLocation,
		ExcludedMissingBirth:  stats.SkippedMissingBirthDate,
		ExcludedBadBirth:      stats.SkippedUnparseableBirth,
		GenderMan:             stats.GenderMan,
		GenderWoman:           stats.GenderWoman,
		GenderUnknown:         stats.GenderUnknown,
		GenderBlank:           stats.GenderBlank,
		Labels:                mustJSON(labels),
		Tabs:                  mustJSON(tabs),
		AgeDistributionSeries: mustJSON(ageSeries),
		ProjectionYears:       mustJSON(proj.Years),
		ProjectionYearsVal:    cfg.ProjectionYears,
		ProjectionBase:        mustJSON(proj.Data),
		ProjectionOpt:         mustJSON(projOpt.Data),
		CalendarYears:         mustJSON(calYears),
	}

	f, err := os.Create(path)
	if err != nil {
		return err
	}
	defer func() { _ = f.Close() }()

	return htmlTemplate.Execute(f, d)
}

var htmlTemplate = template.Must(template.New("report").Parse(htmlTpl))

const htmlTpl = `<!DOCTYPE html>
<html lang="nl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Clara van Assisi Parochie Demografisch Overzicht</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
<style>
  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: 'Segoe UI', Arial, sans-serif; background: #f4f6f9; color: #1a1a2e; }
  header { background: #1a3a5c; color: #fff; padding: 1.4rem 2rem; }
  header h1 { font-size: 1.5rem; font-weight: 600; }
  header p  { font-size: .85rem; opacity: .75; margin-top: .25rem; }
  .meta { display: flex; gap: 1.5rem; flex-wrap: wrap; padding: .9rem 2rem; background: #fff;
          border-bottom: 1px solid #dde3ec; font-size: .82rem; color: #555; }
  .meta strong { color: #1a3a5c; }
	.meta-info {
		margin-left: auto;
		position: relative;
		display: inline-flex;
		align-items: center;
		gap: .4rem;
		border: 1px solid #c5cfe0;
		border-radius: 18px;
		padding: .26rem .72rem;
		background: #f8fbff;
		color: #1a3a5c;
		cursor: help;
		transition: background .16s ease, border-color .16s ease, color .16s ease;
	}
	.meta-info:hover,
	.meta-info:focus-within {
		background: #eef5ff;
		border-color: #9fb5d7;
		color: #102a43;
	}
	.meta-info .dot {
		width: 16px;
		height: 16px;
		border-radius: 50%;
		display: inline-flex;
		align-items: center;
		justify-content: center;
		background: #1a3a5c;
		color: #fff;
		font-size: .72rem;
		font-weight: 700;
		transition: transform .16s ease;
	}
	.meta-info:hover .dot,
	.meta-info:focus-within .dot {
		transform: scale(1.05);
	}
	.meta-tooltip {
		position: absolute;
		top: calc(100% + 10px);
		right: 0;
		width: min(860px, calc(100vw - 3rem));
		opacity: 0;
		pointer-events: none;
		transform: translateY(8px) scale(.985);
		transform-origin: top right;
		transition: opacity .18s ease, transform .18s ease;
		background: rgba(17, 24, 39, .97);
		color: #e5e7eb;
		border-radius: 8px;
		border: 1px solid rgba(148, 163, 184, .25);
		box-shadow: 0 12px 30px rgba(15, 23, 42, .34);
		backdrop-filter: blur(2px);
		padding: .9rem 1rem;
		z-index: 20;
	}
	.meta-tooltip::before {
		content: "";
		position: absolute;
		top: -6px;
		right: 18px;
		width: 10px;
		height: 10px;
		background: rgba(17, 24, 39, .97);
		border-left: 1px solid rgba(148, 163, 184, .25);
		border-top: 1px solid rgba(148, 163, 184, .25);
		transform: rotate(45deg);
	}
	.meta-info:hover .meta-tooltip,
	.meta-info:focus-within .meta-tooltip {
		opacity: 1;
		transform: translateY(0) scale(1);
	}
	.meta-tooltip h3 {
		font-size: .88rem;
		margin-bottom: .45rem;
		color: #fff;
	}
	.meta-tooltip ul {
		margin: 0 0 .65rem 1.05rem;
	}
	.meta-tooltip li {
		margin-bottom: .2rem;
	}
	.meta-tooltip strong {
		color: #f8fafc;
		font-weight: 700;
	}
	.meta-tooltip-grid {
		display: grid;
		grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
		gap: .25rem .8rem;
		font-size: .78rem;
		color: #e5e7eb;
	}
	.meta-tooltip-note {
		margin-top: .55rem;
		padding-top: .55rem;
		border-top: 1px solid rgba(148, 163, 184, .18);
		font-size: .76rem;
		color: #cbd5e1;
	}
	.proj-title-info {
		margin-left: 0;
		border-radius: 8px;
		padding: .22rem .6rem;
		font-size: 1.02rem;
		font-weight: 600;
	}
	.proj-title-info .meta-tooltip {
		left: 0;
		right: auto;
		width: min(760px, calc(100vw - 3rem));
		transform-origin: top left;
	}
	.proj-title-info .meta-tooltip::before {
		left: 18px;
		right: auto;
	}
  main { padding: 1.5rem 2rem; max-width: 1300px; margin: 0 auto; }
  section { background: #fff; border-radius: 8px; box-shadow: 0 1px 4px rgba(0,0,0,.08);
            margin-bottom: 2rem; padding: 1.5rem; }
  h2 { font-size: 1.1rem; font-weight: 600; color: #1a3a5c; margin-bottom: 1rem; }
  /* Tabs */
  .tab-bar { display: flex; flex-wrap: wrap; gap: .4rem; margin-bottom: 1.2rem; }
  .tab-btn { padding: .45rem .9rem; border: 1px solid #c5cfe0; border-radius: 20px;
             background: #f4f6f9; font-size: .82rem; cursor: pointer; transition: background .15s; }
  .tab-btn:hover  { background: #dde7f5; }
  .tab-btn.active { background: #1a3a5c; color: #fff; border-color: #1a3a5c; }
  .tab-panel { display: none; }
  .tab-panel.active { display: block; }
  .chart-wrap { position: relative; height: 380px; }
  /* Projection selectors */
  .sel-row { display: flex; flex-wrap: wrap; gap: .6rem; margin-bottom: 1rem; align-items: center; }
  .sel-row label { font-size: .82rem; }
  .sel-row input[type=checkbox] { accent-color: #1a3a5c; }
  .proj-wrap { position: relative; height: 400px; }
  /* Footer */
  footer { text-align: center; padding: 1rem; font-size: .75rem; color: #888; }
</style>
</head>
<body>
<header>
  <h1>Clara van Assisi Parochie Demografisch Overzicht</h1>
  <p>Gegenereerd op {{.GeneratedAt}}</p>
</header>
<div class="meta">
  <span><strong>Referentiejaar:</strong> {{.ReferenceYear}}</span>
  <span><strong>Totaal parochianen:</strong> {{.TotalMembers}}</span>
  <span><strong>Leeftijdsgroepen:</strong> {{.AgeBin}} jaar</span>
  <span><strong>Levensverwachting (basis):</strong> {{.LifeExpectancy}} jaar</span>
  <span><strong>Levensverwachting (optimistisch):</strong> {{.OptimisticLE}} jaar</span>
	<span class="meta-info" tabindex="0" aria-label="Informatie over filters">
		<span class="dot">i</span> Informatie
		<span class="meta-tooltip" role="tooltip">
			<h3>Gebruikte filterregels</h3>
			<ul>
				<li>Relatiestatus moet exact "Parochiaan" zijn.</li>
				<li>Parochie-match: Geografisch parochienummer = 12493 en Geografisch locatienaam is een geldige locatie.</li>
				<li>Voor locatiegrafieken is alleen Geografisch locatienaam toegestaan: Goddelijke Verlosser, De Heer die wederkomt, H. Andreas, H. Paulus.</li>
				<li>Geboortedatum mag niet leeg zijn en moet parsebaar zijn als datum.</li>
			</ul>
			<h3>Filtering resultaat (deze run)</h3>
			<span class="meta-tooltip-grid">
				<span><strong>Ingelezen:</strong> {{.RowsRead}}</span>
				<span><strong>Meegenomen:</strong> {{.IncludedRows}}</span>
				<span><strong>Uitgesloten lege status:</strong> {{.ExcludedNoStatus}}</span>
				<span><strong>Uitgesloten status != Parochiaan:</strong> {{.ExcludedWrongStatus}}</span>
				<span><strong>Uitgesloten buiten parochie:</strong> {{.ExcludedOutsideParish}}</span>
				<span><strong>Uitgesloten onbekende locatie:</strong> {{.ExcludedUnknownLoc}}</span>
				<span><strong>Uitgesloten lege geboortedatum:</strong> {{.ExcludedMissingBirth}}</span>
				<span><strong>Uitgesloten onparseerbare geboortedatum:</strong> {{.ExcludedBadBirth}}</span>
			</span>
			<h3 style="margin-top: .7rem;">Geslacht binnen selectie</h3>
			<div class="meta-tooltip-grid">
				<span><strong>Man:</strong> {{.GenderMan}}</span>
				<span><strong>Vrouw:</strong> {{.GenderWoman}}</span>
				<span><strong>Onbekend:</strong> {{.GenderUnknown}}</span>
				<span><strong>Blanks:</strong> {{.GenderBlank}}</span>
			</div>
			<div class="meta-tooltip-note">De gender-telling is alleen gebaseerd op de rijen die na de filterregels zijn meegenomen.</div>
		</span>
	</span>
</div>
<main>

<!-- ── Leeftijdsverdeling ───────────────────────────────────────────────── -->
<section>
	<h2>
		<span class="meta-info proj-title-info" tabindex="0" aria-label="Uitleg leeftijdsverdeling projectie">
			Leeftijdsverdeling per locatie
			<span class="meta-tooltip" role="tooltip">
				<h3>Uitleg 2036-extrapolatie</h3>
				<ul>
					<li>Voor 2026 toont de grafiek de feitelijke aantallen per leeftijdsgroep.</li>
					<li>Voor 2036 wordt iedereen 10 jaar ouder geplaatst in de passende leeftijdsgroep.</li>
					<li>Daarna wordt per persoon een overlevingskans toegepast; de bijdrage is dus vaak een fractie.</li>
					<li>Iemand uit 95-99 schuift richting 101+, maar niet automatisch als volledig 1 persoon.</li>
				</ul>
				<div class="meta-tooltip-note">De 2036-balken zijn verwachte aantallen (som van kansen), geen harde persoonsaantallen.</div>
			</span>
		</span>
	</h2>
	<div class="sel-row" id="age-year-toggles"></div>
	<div id="age-year-note" style="margin-bottom: 1rem; font-size: .82rem; color: #666;"></div>
	<div id="age-location-total" style="margin: -.4rem 0 1rem 0; font-size: .84rem; color: #1a3a5c; font-weight: 600;"></div>
  <div class="tab-bar" id="age-tabs"></div>
  <div id="age-panels"></div>
</section>

<!-- ── 10-jaars verwachting ────────────────────────────────────────────── -->
<section>
	<h2>
		<span class="meta-info proj-title-info" tabindex="0" aria-label="Uitleg projectiemodel">
			Verwachte ontwikkeling — projectie komende {{.ProjectionYearsVal}} jaar
			<span class="meta-tooltip" role="tooltip">
				<h3>Uitleg van dit projectiemodel</h3>
				<ul>
					<li>Deze projectie is sterfte-gebaseerd en gebruikt de huidige leeftijd per persoon.</li>
					<li>Er is geen harde leeftijdsgrens: boven 82 of 85 jaar wordt iemand niet automatisch verwijderd.</li>
					<li>Per jaar wordt een overlevingskans berekend op basis van levensverwachting en spreiding.</li>
					<li>De grafiek toont het verwachte aantal (som van kansen), niet een exacte persoonslijst.</li>
				</ul>
				<div class="meta-tooltip-note">Doorgetrokken lijn: basis (82 jaar). Gestippelde lijn: optimistisch (85 jaar).</div>
			</span>
		</span>
	</h2>
  <div class="sel-row" id="proj-toggles"></div>
  <div class="proj-wrap"><canvas id="projChart"></canvas></div>
</section>

</main>
<footer>Bron: ledenadministratie DocBase · model o.b.v. Nederlandse levensverwachting</footer>

<script>
// ── data ────────────────────────────────────────────────────────────────────
const LABELS      = {{.Labels}};
const TABS        = {{.Tabs}};
const AGE_SERIES  = {{.AgeDistributionSeries}};
const PROJ_YEARS  = {{.ProjectionYears}};
const PROJ_BASE   = {{.ProjectionBase}};
const PROJ_OPT    = {{.ProjectionOpt}};
const CAL_YEARS   = {{.CalendarYears}};
const AGE_BIN     = {{.AgeBin}};

// Split label e.g. "40-44" into two lines ["40","44"] for X ticks
function splitLabel(l) {
  if (l.includes('+')) return [l, ''];
  const parts = l.split('-');
  return parts.length === 2 ? [parts[0], parts[1]] : [l, ''];
}

// ── palette ─────────────────────────────────────────────────────────────────
const PALETTE = {
  'totaal':                  '#1a3a5c',
  'goddelijke_verlosser':    '#2c7fb8',
  'de_heer_die_wederkomt':   '#74c476',
  'h_andreas':               '#fd8d3c',
  'h_paulus':                '#9e9ac8',
};
function colorFor(id) { return PALETTE[id] || '#888'; }

// Location display names for projection legend
const LOC_NAMES = {
  'Goddelijke Verlosser':  'Goddelijke Verlosser',
  'De Heer die wederkomt': 'De Heer die wederkomt',
  'H. Andreas':            'H. Andreas',
  'H. Paulus':             'H. Paulus',
  'Totaal':                'Totaal',
};
const LOC_COLORS = {
  'Totaal':                '#1a3a5c',
  'Goddelijke Verlosser':  '#2c7fb8',
  'De Heer die wederkomt': '#41ab5d',
  'H. Andreas':            '#fd8d3c',
  'H. Paulus':             '#807dba',
};

// ── age distribution year toggles and tabs ─────────────────────────────────
const ageYearBar = document.getElementById('age-year-toggles');
const ageYearNote = document.getElementById('age-year-note');
const ageLocationTotal = document.getElementById('age-location-total');
const tabBar    = document.getElementById('age-tabs');
const tabPanels = document.getElementById('age-panels');
const ageCharts = {};
const ageTabButtons = {};
let activeAgeYear = AGE_SERIES[0].year;
let activeAgeTabID = TABS[0].ID;

function sumValues(values) {
	return (values || []).reduce((acc, v) => acc + Number(v || 0), 0);
}

function formatTotal(total, year) {
	return year === {{.ReferenceYear}} ? Math.round(total).toString() : total.toFixed(1);
}

function updateAgeTabTotals(year, activeSeries) {
	TABS.forEach(tab => {
		const btn = ageTabButtons[tab.ID];
		if (!btn) return;
		btn.textContent = tab.Label;
	});
}

function updateActiveLocationTotal(year, activeSeries) {
	const activeTab = TABS.find(t => t.ID === activeAgeTabID) || TABS[0];
	const total = sumValues(activeSeries.byLocation[activeTab.ID]);
	ageLocationTotal.textContent = 'Totaal ' + activeTab.Label + ': ' + formatTotal(total, year);
}

function setAgeYear(year) {
	activeAgeYear = year;
	ageYearBar.querySelectorAll('.tab-btn').forEach(b => b.classList.toggle('active', Number(b.dataset.year) === year));
	const activeSeries = AGE_SERIES.find(s => s.year === year);
	ageYearNote.textContent = year === {{.ReferenceYear}} ? 'Weergave: 2026 actuals' : 'Weergave: 2036 projectie op basis van sterfte alleen';
	updateAgeTabTotals(year, activeSeries);
	updateActiveLocationTotal(year, activeSeries);

	TABS.forEach(tab => {
		const chart = ageCharts[tab.ID];
		if (!chart) return;
		chart.data.datasets[0].data = activeSeries.byLocation[tab.ID] || [];
		chart.options.plugins.title.text = tab.Label + ' — ' + year;
		chart.update();
	});
}

AGE_SERIES.forEach((series, i) => {
	const btn = document.createElement('button');
	btn.className = 'tab-btn' + (i === 0 ? ' active' : '');
	btn.textContent = String(series.year);
	btn.dataset.year = series.year;
	btn.addEventListener('click', () => setAgeYear(series.year));
	ageYearBar.appendChild(btn);
});

TABS.forEach((tab, i) => {
  // button
  const btn = document.createElement('button');
  btn.className = 'tab-btn' + (i === 0 ? ' active' : '');
	btn.textContent = tab.Label;
  btn.dataset.idx = i;
  tabBar.appendChild(btn);
	ageTabButtons[tab.ID] = btn;

  // panel
  const panel = document.createElement('div');
  panel.className = 'tab-panel' + (i === 0 ? ' active' : '');
  panel.id = 'panel-' + tab.ID;
  const wrap = document.createElement('div');
  wrap.className = 'chart-wrap';
  const canvas = document.createElement('canvas');
  canvas.id = 'chart-' + tab.ID;
  wrap.appendChild(canvas);
  panel.appendChild(wrap);
  tabPanels.appendChild(panel);

  // chart
	const chart = new Chart(canvas, {
    type: 'bar',
    data: {
      labels: LABELS.map(splitLabel),
      datasets: [{
        label: tab.Label,
        data: tab.Counts,
        backgroundColor: colorFor(tab.ID),
        borderColor: 'transparent',
        borderWidth: 0,
        borderRadius: 3,
        categoryPercentage: 0.92,
        barPercentage: 0.95,
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
				title: { display: true, text: tab.Label + ' — ' + activeAgeYear, color: '#1a3a5c', font: { size: 14, weight: '600' } },
        legend: { display: false },
        tooltip: {
          callbacks: {
            title: ctx => 'Leeftijd ' + LABELS[ctx[0].dataIndex],
						label: ctx => ' ' + Number(ctx.parsed.y).toFixed(activeAgeYear === {{.ReferenceYear}} ? 0 : 1) + ' personen',
          }
        }
      },
      scales: {
        x: {
          ticks: {
            maxRotation: 0,
            minRotation: 0,
            font: { size: 11 },
            color: '#555',
          },
          grid: { display: false },
          title: { display: true, text: 'Leeftijdsgroep (jaren)', font: { size: 12 }, color: '#1a3a5c' }
        },
        y: {
          beginAtZero: true,
          ticks: { font: { size: 11 }, color: '#555' },
          grid: { color: '#edf0f5' },
          title: { display: true, text: 'Aantal personen', font: { size: 12 }, color: '#1a3a5c' }
        }
      }
    }
  });

	ageCharts[tab.ID] = chart;
});

setAgeYear(activeAgeYear);

// tab switching
tabBar.addEventListener('click', e => {
  const btn = e.target.closest('.tab-btn');
  if (!btn) return;
  tabBar.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
  tabPanels.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
  btn.classList.add('active');
	const tab = TABS[btn.dataset.idx];
	activeAgeTabID = tab.ID;
	document.getElementById('panel-' + tab.ID).classList.add('active');
	const activeSeries = AGE_SERIES.find(s => s.year === activeAgeYear);
	updateActiveLocationTotal(activeAgeYear, activeSeries);
});

// ── projection chart ────────────────────────────────────────────────────────
const projToggles = document.getElementById('proj-toggles');
const allLocKeys  = Object.keys(PROJ_BASE);

// build toggle checkboxes
allLocKeys.forEach(loc => {
  const id = 'chk-' + loc.replace(/\W/g,'_');
  const wrap = document.createElement('label');
  wrap.style.cssText = 'display:flex;align-items:center;gap:.3rem;cursor:pointer;font-size:.82rem;';
  const chk = document.createElement('input');
  chk.type = 'checkbox';
  chk.id   = id;
  chk.value = loc;
  chk.checked = true;
  wrap.appendChild(chk);
  const dot = document.createElement('span');
  dot.style.cssText = 'display:inline-block;width:12px;height:12px;border-radius:2px;background:' + (LOC_COLORS[loc]||'#888');
  wrap.appendChild(dot);
  wrap.appendChild(document.createTextNode(' ' + loc));
  projToggles.appendChild(wrap);
  chk.addEventListener('change', rebuildProjChart);
});

// label for scenario
const scenLabel = document.createElement('span');
scenLabel.style.cssText = 'margin-left:auto;font-size:.8rem;color:#888;';
scenLabel.textContent = '— doorgetrokken: basis · gestippeld: optimistisch (+3 jaar)';
projToggles.appendChild(scenLabel);

function buildProjDatasets() {
  const ds = [];
  allLocKeys.forEach(loc => {
    const chk = document.querySelector('input[value="' + CSS.escape(loc) + '"]');
    if (!chk || !chk.checked) return;
    const col = LOC_COLORS[loc] || '#888';
    ds.push({
      label: loc + ' (basis)',
      data: PROJ_BASE[loc],
      borderColor: col,
      backgroundColor: 'transparent',
      borderWidth: loc === 'Totaal' ? 3 : 2,
      pointRadius: 3,
      tension: 0.3,
      borderDash: [],
    });
    ds.push({
      label: loc + ' (optimistisch)',
      data: PROJ_OPT[loc],
      borderColor: col,
      backgroundColor: 'transparent',
      borderWidth: loc === 'Totaal' ? 2 : 1.5,
      pointRadius: 2,
      tension: 0.3,
      borderDash: [6, 4],
    });
  });
  return ds;
}

const projCtx = document.getElementById('projChart').getContext('2d');
const projChart = new Chart(projCtx, {
  type: 'line',
  data: { labels: CAL_YEARS, datasets: buildProjDatasets() },
  options: {
    responsive: true,
    maintainAspectRatio: false,
    interaction: { mode: 'index', intersect: false },
    plugins: {
      legend: { display: false },
      tooltip: {
        callbacks: { label: ctx => ' ' + ctx.dataset.label + ': ' + Math.round(ctx.parsed.y) }
      }
    },
    scales: {
      x: {
        ticks: { font: { size: 11 }, color: '#555' },
        grid: { color: '#edf0f5' },
        title: { display: true, text: 'Jaar', font: { size: 12 }, color: '#1a3a5c' }
      },
      y: {
        beginAtZero: false,
        ticks: { font: { size: 11 }, color: '#555' },
        grid: { color: '#edf0f5' },
        title: { display: true, text: 'Verwacht aantal parochianen', font: { size: 12 }, color: '#1a3a5c' }
      }
    }
  }
});

function rebuildProjChart() {
  projChart.data.datasets = buildProjDatasets();
  projChart.update();
}
</script>
</body>
</html>
`

type ProjectionResult struct {
	Years []int
	Data  map[string][]float64
}

func projectPopulation(byLocation map[string][]Member, cfg Config) ProjectionResult {
	return projectPopulationWithLE(byLocation, cfg, cfg.LifeExpectancy, cfg.LifeSD)
}

func projectPopulationWithLE(byLocation map[string][]Member, cfg Config, le, sd float64) ProjectionResult {
	years := make([]int, cfg.ProjectionYears+1)
	for i := range years {
		years[i] = i
	}

	data := make(map[string][]float64)
	data["Totaal"] = make([]float64, len(years))

	for _, loc := range allowedLocations {
		series := make([]float64, len(years))
		for yi, y := range years {
			expected := 0.0
			for _, m := range byLocation[loc] {
				expected += survivalProbability(float64(m.Age), float64(y), le, sd)
			}
			series[yi] = expected
			data["Totaal"][yi] += expected
		}
		data[loc] = series
	}

	return ProjectionResult{Years: years, Data: data}
}

func survivalProbability(currentAge, yearsAhead, lifeExpectancy, lifeSD float64) float64 {
	if yearsAhead < 0 {
		return 0
	}
	nowAge := currentAge
	futureAge := currentAge + yearsAhead
	if nowAge >= 120 {
		return 0
	}
	if futureAge >= 130 {
		return 0
	}

	sNow := survivalTail(nowAge, lifeExpectancy, lifeSD)
	sFuture := survivalTail(futureAge, lifeExpectancy, lifeSD)
	if sNow <= 0 {
		return 0
	}
	p := sFuture / sNow
	if p < 0 {
		return 0
	}
	if p > 1 {
		return 1
	}
	return p
}

func survivalTail(age, mean, sd float64) float64 {
	if age <= 0 {
		return 1
	}
	z := (age - mean) / (sd * math.Sqrt2)
	cdf := 0.5 * (1 + math.Erf(z))
	tail := 1 - cdf
	if tail < 1e-8 {
		return 1e-8
	}
	return tail
}

func writeDemographicsCSV(path string, byLocation map[string][]Member, labels []string, binSize, maxAge int) error {
	f, err := os.Create(path)
	if err != nil {
		return fmt.Errorf("create demographics csv: %w", err)
	}
	defer func() { _ = f.Close() }()

	w := csv.NewWriter(f)
	defer w.Flush()

	head := []string{"Locatie", "Leeftijdsgroep", "Aantal"}
	if err := w.Write(head); err != nil {
		return err
	}

	totalMembers := make([]Member, 0)
	for _, loc := range allowedLocations {
		totalMembers = append(totalMembers, byLocation[loc]...)
	}

	for _, loc := range append([]string{"Totaal"}, allowedLocations...) {
		var members []Member
		if loc == "Totaal" {
			members = totalMembers
		} else {
			members = byLocation[loc]
		}

		counts := ageBinCounts(members, binSize, maxAge, labels)
		for i, label := range labels {
			record := []string{loc, label, strconv.Itoa(int(counts[i]))}
			if err := w.Write(record); err != nil {
				return err
			}
		}
	}

	return w.Error()
}

func writeProjectionCSV(path string, projection ProjectionResult, cfg Config) error {
	f, err := os.Create(path)
	if err != nil {
		return fmt.Errorf("create projection csv: %w", err)
	}
	defer func() { _ = f.Close() }()

	w := csv.NewWriter(f)
	defer w.Flush()

	head := []string{"Jaar", "Kalenderjaar", "Locatie", "VerwachtAantal"}
	if err := w.Write(head); err != nil {
		return err
	}

	series := append([]string{"Totaal"}, allowedLocations...)
	for _, loc := range series {
		vals := projection.Data[loc]
		for i, y := range projection.Years {
			record := []string{
				strconv.Itoa(y),
				strconv.Itoa(cfg.ReferenceDate.Year() + y),
				loc,
				fmt.Sprintf("%.2f", vals[i]),
			}
			if err := w.Write(record); err != nil {
				return err
			}
		}
	}

	return w.Error()
}

func sanitizeFileName(v string) string {
	replacer := strings.NewReplacer(
		" ", "_",
		".", "",
		"/", "_",
		"\\", "_",
	)
	v = replacer.Replace(strings.ToLower(v))
	return v
}

func printSummary(stats ParseStats, members []Member, byLocation map[string][]Member, cfg Config) {
	rowsMatchingRules123 := stats.IncludedByBothIndicators
	birthdateExcluded := stats.SkippedMissingBirthDate + stats.SkippedUnparseableBirth
	rowsAfterBirthdate := rowsMatchingRules123 - birthdateExcluded

	fmt.Printf("Input: %s\n", cfg.InputPath)
	fmt.Printf("Output: %s\n", cfg.OutDir)
	fmt.Printf("Reference date: %s\n", cfg.ReferenceDate.Format("2006-01-02"))
	fmt.Printf("Rows read: %d\n", stats.RowsRead)
	fmt.Printf("Included rows: %d\n", stats.IncludedRows)
	fmt.Printf("Skipped (empty status): %d\n", stats.SkippedNoStatus)
	fmt.Printf("Skipped (status != Parochiaan): %d\n", stats.SkippedWrongStatus)
	fmt.Printf("Skipped (outside parish): %d\n", stats.SkippedNoParishMatch)
	fmt.Printf("Skipped (unknown location): %d\n", stats.SkippedUnknownLocation)
	fmt.Printf("Skipped (missing birthdate): %d\n", stats.SkippedMissingBirthDate)
	fmt.Printf("Skipped (unparseable birthdate): %d\n", stats.SkippedUnparseableBirth)
	fmt.Printf("Matched by location name: %d\n", stats.IncludedByLocationName)
	fmt.Printf("Matched by parish number 12493: %d\n", stats.IncludedByParishNumber)
	fmt.Printf("Matched by both indicators: %d\n", stats.IncludedByBothIndicators)
	fmt.Printf("Rules 1-3 matched (status + parish + location): %d\n", rowsMatchingRules123)
	fmt.Printf("Birthdate excluded after rules 1-3 (empty + unparseable): %d (%d + %d)\n", birthdateExcluded, stats.SkippedMissingBirthDate, stats.SkippedUnparseableBirth)
	fmt.Printf("Rows after birthdate requirement: %d\n", rowsAfterBirthdate)

	fmt.Println("\nIncluded members per location:")
	ordered := append([]string{}, allowedLocations...)
	sort.Strings(ordered)
	for _, loc := range ordered {
		fmt.Printf("- %s: %d\n", loc, len(byLocation[loc]))
	}
	fmt.Printf("- Totaal: %d\n", len(members))
}

func exitWithError(err error) {
	fmt.Fprintf(os.Stderr, "Error: %v\n", err)
	os.Exit(1)
}
