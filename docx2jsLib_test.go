package docx2jsLib

import (
	"testing"
)


func TestInit(t *testing.T) {

	inFilnam := "/home/peter/go/src/goDemo/goDocx/docx/PlainTextTest.docx"
	err := initDocx(inFilnam)
	if err != nil {t.Errorf("cannot read doc: %v", err)}

	if pState.pBold {t.Errorf("pState not initialized!")}

	if len(ordMarkMap) != 3 {t.Errorf("ordered Map len %d", len(ordMarkMap))}

	if len(unordMarkMap) != 9 {t.Errorf("unordered Map len %d", len(unordMarkMap))}

}

func TestGetimgFile(t *testing.T) {

	inFilnam := "/home/peter/go/src/goDemo/goDocx/docx/ImgText.docx"
	err := initDocx(inFilnam)
	if err != nil {t.Errorf("cannot read doc: %v", err)}

	err = pState.getImgFiles("../imgTest/")
	if err != nil {t.Errorf("getImgFiles: %v", err)}

	printLists()
}

func TestCreDomFile(t *testing.T) {
    inFilnam := "/home/peter/go/src/goDemo/goDocx/docx/PlainTextTest.docx"
    err := initDocx(inFilnam)
    if err != nil {t.Errorf("cannot read doc: %v", err)}

	err = pState.creDomFile("PlainTextTest")
    if err != nil {t.Errorf("cannot create Dom File: %v", err)}


}
