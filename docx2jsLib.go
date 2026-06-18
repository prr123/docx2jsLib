package docx2jsLib


import (
	"fmt"
	"os"
	"strings"

    "github.com/prr123/godocx"
    "github.com/prr123/godocx/docx"
    "github.com/prr123/godocx/common/constants"
//  "github.com/prr123/godocx/dml/dmlct"

)


type docPState struct {
	pBold bool
	pItalic bool
	pUline bool
	dbg bool
	elCnt int
	imgCnt int
}

var imgFiles []string

var rdoc *docx.RootDoc
var pState docPState

var ordMarkMap map[string]string
var unordMarkMap map[int]string

var imgIdMap map[string]string
var numIdMap map[string]string


func initDocx(inFilnam string) (err error){

    ordMarkMap = make(map[string]string)
    ordMarkMap["decimal"] = "decimal"
    ordMarkMap["lowerLetter"] = "lower-alpha"
    ordMarkMap["lowerRoman"] = "lower-roman"

    unordMarkMap = make(map[int]string)
    unordMarkMap[0] = "disc"
    unordMarkMap[1] = "circle"
    unordMarkMap[2] = "square"
    unordMarkMap[3] = "disc"
    unordMarkMap[4] = "circle"
    unordMarkMap[5] = "square"
    unordMarkMap[6] = "disc"
    unordMarkMap[7] = "circle"
    unordMarkMap[8] = "square"


    pState.pBold = false
    pState.pItalic = false
    pState.pUline = false
	pState.elCnt = 0
	pState.imgCnt = 0

	pState.dbg = true

	imgFiles = make([]string, 0, 64)
	imgIdMap = make(map[string]string)
	numIdMap = make(map[string]string)

    rdoc, err = godocx.OpenDocument(inFilnam)
    if err !=nil {return fmt.Errorf("opening doc: %v\n", err)}

	return nil
}

func (ps *docPState) getImgFiles(imgFilDir string) (err error) {

   	imgFilNum:= -1
	rdoc.FileMap.Range(func(key, value interface{}) bool {
        filIdx :=  strings.Index(key.(string),"word/media/")
        if filIdx>=0 {
            if ps.dbg {fmt.Printf("key: %s\n", key.(string))}
                imgFilNum++
                imgFilnam := key.(string)
                imgFiles = append(imgFiles, strings.TrimPrefix(imgFilnam, "word/media/"))
		}
        return true
	})

	info, err := os.Stat(imgFilDir)
	if err != nil {return fmt.Errorf("no imgfilDir %v", err)}
	if !info.IsDir() {return fmt.Errorf("imgfilDir not a directory!")}

    for i:=0; i<imgFilNum+1; i++ {
        fmt.Printf("  --%d: %s\n",i, imgFiles[i])
        key := "word/media/" + imgFiles[i]
        imgval, ok := rdoc.FileMap.Load(key)
        if !ok {return fmt.Errorf("cannot find image for %s!\n", imgFiles[i])}
        fmt.Printf("size: %d\n", len(imgval.([]byte)))
        imgDest := imgFilDir + imgFiles[i]
        err = os.WriteFile(imgDest, imgval.([]byte), 0660)
        if err != nil {return fmt.Errorf("writing img file %s: %v\n", imgFiles[i], err)}
    }

	relLen :=len(rdoc.Document.DocRels.Relationships)
	for i:=0; i<relLen; i++ {
        rel := rdoc.Document.DocRels.Relationships[i]
//        fmt.Printf("  ID: %s Type: %s Target: %s\n", rel.ID, rel.Type, rel.Target)
        if rel.Type == constants.SourceRelationshipImage {
//            fmt.Printf(" image  ID: %s Target: %s\n", rel.ID, rel.Target)
            imgNam :=  strings.TrimPrefix(rel.Target, "media/")
            imgIdMap[rel.ID] = imgNam
        }
        if rel.Type == constants.NumberingType {
 //           fmt.Printf(" number ID: %s Target: %s\n", rel.ID, rel.Target)
            numIdMap[rel.ID] = rel.Target
        }
    }


	return nil
}



func printLists() {
        fmt.Printf("**** img list ****\n")
        for k, v:= range imgIdMap {
            fmt.Printf("Id: %s Img: %s\n",k, v)
        }
        fmt.Printf("**********************************\n")

        fmt.Printf("**** numbering list ****\n")
        for k, v:= range numIdMap {
            fmt.Printf("Id: %s Num: %s\n",k, v)
        }
        fmt.Printf("**********************************\n")
}

func (ps *docPState) creDomFile(jsFileShort string) (err error) {

	dbg := ps.dbg
	// need to open jsFil
	jsFilnam := "../jsTest/"+jsFileShort + ".js"

    jsFil, err := os.Create(jsFilnam)
    if err != nil {return fmt.Errorf("could not create js file: %v\n", err)}
    defer jsFil.Close()

	DLists := rdoc.DLists

	//start parsing
    body := rdoc.Document.Body
    if body == nil {return fmt.Errorf("no document body!")}

    jsFil.WriteString("let jsdoc= {\n")

    jsFil.WriteString("render() {\n")
    jsFil.WriteString("  const artDiv = document.createElement('div');\n")
    jsFil.WriteString("  artDiv.style.margin='10px';\n")
    jsFil.WriteString("  artDiv.style.border='1px dashed purple';\n")

    jsFil.WriteString("  let txtel={};\n")
    jsFil.WriteString("  let eltxt={};\n")

    liLCnt := make([]int,128)
    licnt :=0
    runcount := 0
    chParCount := 0
    isPrevList := false
    Ilvl := -1

    for _, child := range body.Children {

        if child.Para != nil {
            Cilvl := -1
            CnumId := -1
            chParCount++
            if dbg {jsFil.WriteString("// *** Para begin ***\n")}
            p:=child.Para
            // get Paragraph
            cpar := p.GetCT()
            if dbg {jsFil.WriteString("// *** Par Property *** \n")}

            prop:= cpar.Property
            if prop != nil {
            // https://github.com/gomutex/godocx/blob/main/wml/ctypes/pPr.go#L12
                // NumProp
                if prop.NumProp != nil {
                    if dbg {jsFil.WriteString("// ** Par Property NumPr: \n")}
                    Cilvl = prop.NumProp.ILvl.Val
                    CnumId = prop.NumProp.NumID.Val
                    if dbg {fmt.Fprintf(jsFil,"//lEV: %d cLevel: %d NumId: %d\n", Ilvl, Cilvl, CnumId)}
                }
                // bold

                //style
                styl := prop.Style
                if dbg {jsFil.WriteString("// *** Par Property Style ***\n ")}
                if styl != nil  {
                    if dbg {fmt.Fprintf(jsFil,"// styl: %s\n", styl.Val)}

                    switch styl.Val {
                    // normal paragraph
                    case "":
                        jsFil.WriteString("  txtel = document.createElement('p');\n")

                    case "Title":
                        jsFil.WriteString("  txtel = document.createElement('p');\n")
                        jsFil.WriteString("  txtel.className= 'artTitle';\n")

                    case "Heading1":
                        jsFil.WriteString("  txtel = document.createElement('h1');\n")

                    case "Heading2":
                        jsFil.WriteString("  txtel = document.createElement('h2');\n")

                    case "Heading3":
                        jsFil.WriteString("  txtel = document.createElement('h3');\n")

                    case "Heading4":
                        jsFil.WriteString("  txtel = document.createElement('h4');\n")

                    case "Heading5":
                        jsFil.WriteString("  txtel = document.createElement('h5');\n")

                    case "Heading6":
                        jsFil.WriteString("  txtel = document.createElement('h6');\n")
                        jsFil.WriteString("  txtel.className='h6';\n")

                    case "Heading7":
                        jsFil.WriteString("  txtel = document.createElement('h6');\n")
                        jsFil.WriteString("  txtel.className='h7';\n")

                    case "Heading8":
                        jsFil.WriteString("  txtel = document.createElement('h6');\n")
                        jsFil.WriteString("  txtel.className='h8';\n")

                    case "Heading9":
                        jsFil.WriteString("  txtel = document.createElement('h6');\n")
                        jsFil.WriteString("  txtel.className='h9';\n")

                    case "ListParagraph":
                        if !isPrevList {
                            dl := DLists[CnumId-1]
                            if dbg {fmt.Fprintf(jsFil,"// list numId: %d abs: %d Ord: %t\n", CnumId, dl.AbId , dl.Ord)}

                            if Cilvl>Ilvl {
                                for il:=Ilvl +1; il< Cilvl+1; il++ {
                                    if dl.Ord {
                                        fmt.Fprintf(jsFil,"const list_%d_%d = document.createElement('ol');\n",il, licnt)
                                        mark:=ordMarkMap[dl.Mark[il]]
                                        fmt.Fprintf(jsFil,"  list_%d_%d.style.listStyleType = '%s';\n",il, licnt, mark)
                                    } else {
                                        fmt.Fprintf(jsFil,"const list_%d_%d = document.createElement('ul');\n",il, licnt)
                                        mark:=unordMarkMap[il]
                                        fmt.Fprintf(jsFil,"  list_%d_%d.style.listStyleType = '%s';\n",il, licnt, mark)
                                    }
                                    fmt.Fprintf(jsFil,"  list_%d_%d.style.listStylePosition = 'inside';\n",il, licnt)
                                    pad := 20 * il +20
                                    fmt.Fprintf(jsFil, "  list_%d_%d.style.paddingInlineStart = '%dpx';\n", il, licnt, pad)

                                    liLCnt[il]=licnt
                                    licnt++
                                }
                            }
                            if Cilvl<Ilvl {
                                for il:=Ilvl; il>Cilvl; il-- {
                                    fmt.Fprintf(jsFil,"  list_%d_%d.appendChild(list_%d_%d);\n", il-1, liLCnt[il-1], il, liLCnt[il])
                                }
                            }
                            Ilvl = Cilvl
                        }
                        isPrevList = true
                        jsFil.WriteString(" txtel = document.createElement('li');\n")

                    default:
						outStr := fmt.Sprintf("// *** error -- unknown style: %s\n", styl.Val)
						jsFil.WriteString(outStr)
                        return fmt.Errorf("unknown style: %s\n", styl.Val)
                    } // end switch

                   if styl.Val != "ListParagraph" {
                        if isPrevList {
                            for il:=Ilvl; il>0; il-- {
                                fmt.Fprintf(jsFil,"  list_%d_%d.appendChild(list_%d_%d);\n", il-1, liLCnt[il-1], il, liLCnt[il])
                            }
                            fmt.Fprintf(jsFil,"  artDiv.appendChild(list_0_%d);\n", liLCnt[0])
                            isPrevList = false
                        }
                    } // if styl.val
				} //styl

			//keepnext

			//Border

			//Justification

            } else  { // no prop
                // could be either an empty line or a simple paragraph
                if dbg {jsFil.WriteString("//  no prop\n")}
                if isPrevList {
                    for il:=Ilvl; il>0; il-- {
                        fmt.Fprintf(jsFil,"  list_%d_%d.appendChild(list_%d_%d);\n", il-1, liLCnt[il-1], il, liLCnt[il])
                    }
                    fmt.Fprintf(jsFil,"  artDiv.appendChild(list_0_%d);\n", liLCnt[0])
                    isPrevList = false
                    Ilvl = -1
                }
                if len(cpar.Children) == 0 {
                    jsFil.WriteString("  const brel = document.createElement('br');\n")
                    jsFil.WriteString("  artDiv.appendChild(brel);\n")
                    continue
                }
                jsFil.WriteString("  let txtel = document.createElement('p');\n")
			} //end else prop

			if dbg { fmt.Fprintf(jsFil, "// children: %d\n", len(cpar.Children))}
            count:=0
//              jsFil.WriteString("  txtel = document.createElement('p');\n")
                for _, pch := range cpar.Children {
                    count++
                    if dbg {fmt.Fprintf(jsFil, "// child %d:\n", count)}
                    if pch.Link != nil {
                        if dbg {jsFil.WriteString("//   has Link\n")}
                    }
                    if pch.Run != nil {
                        prop := pch.Run.Property
					//	single := false
					//  if (prop == nil) & (len(cpar.Children) == 1) {single = true}
                        ps.elCnt++
						el := "txtel"
						if len(cpar.Children) > 1 {
							el = fmt.Sprintf("spEl%d", ps.elCnt)
                        	fmt.Fprintf(jsFil,"  const %s = document.createElement('span');\n", el)
						}
//                  fmt.Fprintf(jsFil,"  spEl%d.textContent='%s';\n", runcount, rch.Text.Text)
                        if prop != nil {
                            if  prop.Bold != nil {
                                ps.pBold = !ps.pBold
                                if dbg {fmt.Fprintf(jsFil,"//     Bold %t\n", ps.pBold)}
                        		if !ps.pBold {
									fmt.Fprintf(jsFil,"  %s.style.fontWeight='normal';\n", el)
                        		} else {
									fmt.Fprintf(jsFil,"  %s.style.fontWeight='bold';\n", el)
								}
                            }
                            if prop.Italic != nil {
                                ps.pItalic = !ps.pItalic
                                if dbg {fmt.Fprintf(jsFil,"//     Italic %t\n", ps.pItalic)}
                        		if !ps.pItalic {
									fmt.Fprintf(jsFil,"  %s.style.fontStyle='normal';\n", el)
								} else {
									fmt.Fprintf(jsFil,"  %s.style.fontStyle='italic';\n", el)
								}
                            }
                        }

						if dbg { fmt.Fprintf(jsFil, "// pch.run.children: %d\n", len(pch.Run.Children))}
                        for  _, rch := range pch.Run.Children {
                            runcount++
                            //fmt.Fprintf(jsFil,"//   RunChild %d\n", runcount)
                            if rch.Text != nil {
                            	fmt.Fprintf(jsFil,"  eltxt = document.createTextNode('%s');\n", rch.Text.Text)
 								if len(cpar.Children) > 1 {
									fmt.Fprintf(jsFil,"  %s.appendChild(eltxt);\n", el)
								} else {
                        			fmt.Fprintf(jsFil,"  txtel.appendChild(eltxt);\n")
								}
							}
                        	if rch.Drawing != nil {
                            	jsFil.WriteString("  const imgel = document.createElement('img');\n")
                            	fmt.Fprintf(jsFil,"//   Found drawing %d\n", runcount)
                            	draw:= rch.Drawing
                            	fmt.Fprintf(jsFil,"//   Inline %d Anchor %d\n", len(draw.Inline), len(draw.Anchor))
                            	for inl:=0; inl<len(draw.Inline); inl++ {
                                	inlSt := draw.Inline[inl]
                                	inlprop := inlSt.DocProp
                                	fmt.Fprintf(jsFil,"// inline docpro: Id %d Name: %s Desc: %s\n", inlprop.ID, inlprop.Name, inlprop.Description)
                                	fmt.Fprintf(jsFil,"// DistT: %d DistB %d DistL %d DistR: %d\n", inlSt.DistT, inlSt.DistB, inlSt.DistL, inlSt.DistR)
                                	graphic := inlSt.Graphic
                                	grdat := graphic.Data
                                	fmt.Fprintf(jsFil,"// URI: %s\n",grdat.URI)
                                	pic := grdat.Pic
                                	picShPr := pic.PicShapeProp
                                	picTG := picShPr.TransformGroup
	fmt.Fprintf(jsFil,"// FlipH: %t FlipV %t Rot %d Extend W %d H %d Offset:%d %d\n", picTG.FlipH, picTG.FlipV, picTG.Rotation, picTG.Extent.Width, picTG.Extent.Height , picTG.Offset.X, picTG.Offset.Y)

                                	blipfill:= grdat.Pic.BlipFill
                                	blip := blipfill.Blip
                                	imgFilnam, ok := imgIdMap[blip.EmbedID]
                                	if !ok {
                                    	fmt.Fprintf(jsFil, "// cannot find img file for %s\n", blip.EmbedID)
                                	} else {
                                    	fmt.Fprintf(jsFil, "// embedId: %s File: %s\n", blip.EmbedID, imgFilnam)
                                	}
                           	 	} // inl
									fmt.Fprintf(jsFil,"  artDiv.appendChild(imgel);\n\n")
                        	} // drawing
                        } // pch.run.children
                    } // pch.run


                } //cpar.children
     
           if isPrevList {
                fmt.Fprintf(jsFil,"  list_%d_%d.appendChild(txtel);\n\n",Ilvl, liLCnt[Ilvl])
            } else {
                fmt.Fprintf(jsFil,"  artDiv.appendChild(txtel);\n\n")
            }
        } //par


        if child.Table != nil {
            if dbg {jsFil.WriteString("// has table:\n")}
        }
    } // body


    if Ilvl> 0 {
        for il:=Ilvl; il>0; il-- {
            fmt.Fprintf(jsFil,"  list_%d_%d.appendChild(list_%d_%d);\n", il-1, liLCnt[il-1], il, liLCnt[il])
        }
        fmt.Fprintf(jsFil,"  artDiv.appendChild(list_0_%d);\n", liLCnt[0])
    }

	return nil
}
