// Run this inside a checkout of the pinned xlflow repository. See tools/rebuild-packed.sh.
package main

import (
	"fmt"
	"os"
	"path/filepath"

	"github.com/harumiWeb/xlflow/internal/pack"
	"github.com/harumiWeb/xlflow/internal/pack/vbaproject"
	"github.com/harumiWeb/xlflow/internal/vba/userforms/spec"
	"github.com/xuri/excelize/v2"
)

func must(e error) {
	if e != nil {
		panic(e)
	}
}
func read(path string) []byte { b, e := os.ReadFile(path); must(e); return b }

func main() {
	if len(os.Args) != 4 {
		panic("usage: pack <project directory> <form spec> <output>")
	}
	projectRoot, specPath, output := os.Args[1], os.Args[2], os.Args[3]
	f, e := excelize.OpenFile(filepath.Join(projectRoot, "Clinic-Desk-Preview.xlsx"))
	must(e)
	defer f.Close()
	const workbook = "ThisWorkbook"
	workbookName := workbook
	must(f.SetWorkbookProps(&excelize.WorkbookPropsOptions{CodeName: &workbookName}))
	w, e := vbaproject.NewDocumentModule(workbook, "Option Explicit\n", false)
	must(e)
	modules := []vbaproject.Module{w}
	for i, title := range f.GetSheetList() {
		sheet := fmt.Sprintf("Sheet%d", i+1)
		must(f.SetSheetProps(title, &excelize.SheetPropsOptions{CodeName: &sheet}))
		mod, e := vbaproject.NewDocumentModule(sheet, "Option Explicit\n", true)
		must(e)
		modules = append(modules, mod)
	}
	skeleton, e := vbaproject.NewProject(vbaproject.NewProjectSpec{Name: "ClinicDesk", CodePage: 1252, Modules: modules})
	must(e)
	baseline, e := vbaproject.Write(skeleton)
	must(e)
	designer, e := spec.ParseFormSpec(spec.SpecInput{Path: specPath, Format: "json"}, read(specPath))
	must(e)
	built, e := pack.GenerateVBAProject(baseline, []pack.SourceModule{
		{Name: "ClinicStore", Type: pack.ModuleTypeStandard, Source: string(read(filepath.Join(projectRoot, "src", "ClinicStore.bas")))},
		{Name: "frmDesk", Type: pack.ModuleTypeForm, FormSpec: &designer, Source: string(read(filepath.Join(projectRoot, "src", "frmDesk.code.txt")))},
	})
	must(e)
	must(f.AddVBAProject(built))
	must(f.SaveAs(output))
	fmt.Printf("Packed %d document modules, ClinicStore VBA and frmDesk MSForms. No Excel execution.\n", len(modules))
}
