import { VbRuntimeError } from '../vba/values';
/** Word / Office enumeration constants available to macros (keys are lower-case). */
const C: Record<string, number> = {
  // WdUnits
  wdcharacter: 1, wdword: 2, wdsentence: 3, wdparagraph: 4, wdline: 5, wdstory: 6, wdscreen: 7, wdsection: 8,
  wdcolumn: 9, wdrow: 10, wdwindow: 11, wdcell: 12, wdcharacterformatting: 13, wdparagraphformatting: 14, wdtable: 15, wditem: 16,
  // WdMovementType / collapse
  wdmove: 0, wdextend: 1, wdcollapseend: 0, wdcollapsestart: 1,
  // alignment
  wdalignparagraphleft: 0, wdalignparagraphcenter: 1, wdalignparagraphright: 2, wdalignparagraphjustify: 3,
  wdalignparagraphdistribute: 4, wdalignparagraphjustifymed: 5, wdalignparagraphjustifyhi: 7, wdalignparagraphjustifylow: 8,
  wdalignparagraphthaijustify: 9,
  // find
  wdfindstop: 0, wdfindcontinue: 1, wdfindask: 2, wdreplacenone: 0, wdreplaceone: 1, wdreplaceall: 2,
  // breaks
  wdsectionbreaknextpage: 2, wdsectionbreakcontinuous: 3, wdsectionbreakevenpage: 4, wdsectionbreakoddpage: 5,
  wdlinebreak: 6, wdpagebreak: 7, wdcolumnbreak: 8, wdlinebreakclearleft: 9, wdlinebreakclearright: 10, wdtextwrappingbreak: 11,
  // special values
  wdundefined: 9999999, wdtoggle: 9999998, wdforward: 1073741823, wdbackward: -1073741823,
  // colors (WdColor, BGR)
  wdcolorautomatic: -16777216, wdcolorblack: 0, wdcolorwhite: 16777215, wdcolorred: 255, wdcolorgreen: 32768,
  wdcolorblue: 16711680, wdcoloryellow: 65535, wdcolorbrightgreen: 65280, wdcolorturquoise: 16776960, wdcolorpink: 16711935,
  wdcolordarkred: 128, wdcolordarkblue: 8388608, wdcolorteal: 8421376, wdcolorviolet: 8388736, wdcolorgray50: 8421504,
  wdcolorgray25: 12632256, wdcolororange: 26367, wdcolorlightorange: 39423, wdcolorgold: 52479, wdcolorbrown: 13209,
  wdcolorlightblue: 16737843, wdcolorindigo: 10040115, wdcolorplum: 6697881, wdcolorrose: 13408767, wdcolortan: 10079487,
  wdcolorlime: 52377, wdcolorseagreen: 6723891, wdcoloraqua: 13421619, wdcolorlightgreen: 13434828,
  wdcolorlightyellow: 10092543, wdcolorlightturquoise: 16777164, wdcolorpaleblue: 16764057, wdcolorlavender: 16751052,
  wdcolorolivegreen: 13107, wdcolordarkgreen: 13056, wdcolordarkteal: 6697728, wdcolordarkyellow: 32896, wdcolorgray80: 3355443,
  wdcolorgray40: 10066329, wdcolorgray10: 15132390, wdcolorgray05: 15987699, wdcolorskyblue: 16763904, wdcolorbluegray: 10053222,
  // WdColorIndex
  wdauto: 0, wdnohighlight: 0, wdblack: 1, wdblue: 2, wdturquoise: 3, wdbrightgreen: 4, wdpink: 5, wdred: 6, wdyellow: 7,
  wdwhite: 8, wddarkblue: 9, wdteal: 10, wdgreen: 11, wdviolet: 12, wddarkred: 13, wddarkyellow: 14, wdgray50: 15, wdgray25: 16,
  wdbyauthor: -1,
  // underline
  wdunderlinenone: 0, wdunderlinesingle: 1, wdunderlinewords: 2, wdunderlinedouble: 3, wdunderlinedotted: 4,
  wdunderlinethick: 6, wdunderlinedash: 7, wdunderlinedotdash: 9, wdunderlinedotdotdash: 10, wdunderlinewavy: 11,
  // line spacing
  wdlinespacesingle: 0, wdlinespace1pt5: 1, wdlinespacedouble: 2, wdlinespaceatleast: 3, wdlinespaceexactly: 4, wdlinespacemultiple: 5,
  // header/footer
  wdheaderfooterprimary: 1, wdheaderfooterfirstpage: 2, wdheaderfooterevenpages: 3,
  // orientation, paper
  wdorientportrait: 0, wdorientlandscape: 1,
  wdpaper10x14: 0, wdpaper11x17: 1, wdpaperletter: 2, wdpaperlettersmall: 3, wdpaperlegal: 4, wdpaperexecutive: 5,
  wdpapera3: 6, wdpapera4: 7, wdpapera4small: 8, wdpapera5: 9, wdpaperb4: 10, wdpaperb5: 11, wdpapercustom: 41,
  // file formats
  wdformatdocument: 0, wdformatdocument97: 0, wdformattemplate: 1, wdformattemplate97: 1, wdformattext: 2, wdformattextlinebreaks: 3,
  wdformatdostext: 4, wdformatdostextlinebreaks: 5, wdformatrtf: 6, wdformatunicodetext: 7, wdformatencodedtext: 7,
  wdformathtml: 8, wdformatwebarchive: 9, wdformatfilteredhtml: 10, wdformatxml: 11, wdformatxmldocument: 12,
  wdformatxmldocumentmacroenabled: 13, wdformatxmltemplate: 14, wdformatxmltemplatemacroenabled: 15, wdformatdocumentdefault: 16,
  wdformatpdf: 17, wdformatxps: 18, wdformatflatxml: 19, wdformatflatxmlmacroenabled: 20, wdformatflatxmltemplate: 21,
  wdformatflatxmltemplatemacroenabled: 22, wdformatopendocumenttext: 23, wdformatstrictopenxmldocument: 24,
  wdexportformatpdf: 17, wdexportformatxps: 18, wdexportoptimizeforprint: 0, wdexportoptimizeforonscreen: 1,
  wdexportalldocument: 0, wdexportselection: 1, wdexportcurrentpage: 2, wdexportfromto: 3,
  wdexportdocumentcontent: 0, wdexportdocumentwithmarkup: 7, wdexportcreatenobookmarks: 0, wdexportcreateheadingbookmarks: 1,
  wdopenformatauto: 0, wdopenformatdocument: 1, wdopenformattemplate: 2, wdopenformatrtf: 3, wdopenformattext: 4,
  wdopenformatunicodetext: 5, wdopenformatallword: 6, wdopenformatwebpages: 7, wdopenformatxml: 8, wdopenformatxmldocument: 9,
  wdopenformatxmldocumentmacroenabled: 10, wdopenformatopendocumenttext: 18,
  // save / close
  wddonotsavechanges: 0, wdsavechanges: -1, wdprompttosavechanges: -2,
  wdoriginaldocumentformat: 1, wdwordddocument: 0, wdpromptuser: 2,
  // goto
  wdgotobookmark: -1, wdgotosection: 0, wdgotopage: 1, wdgototable: 2, wdgotoline: 3, wdgotofootnote: 4, wdgotoendnote: 5,
  wdgotocomment: 6, wdgotofield: 7, wdgotographic: 8, wdgotoobject: 9, wdgotoequation: 10, wdgotoheading: 11, wdgotopercent: 12,
  wdgotospellingerror: 13, wdgotogrammaticalerror: 14, wdgotoproofreadingerror: 15,
  wdgotofirst: 1, wdgotolast: -1, wdgotonext: 2, wdgotoprevious: 3, wdgotoabsolute: 1, wdgotorelative: 2,
  // Information
  wdactiveendadjustedpagenumber: 1, wdactiveendsectionnumber: 2, wdactiveendpagenumber: 3, wdnumberofpagesindocument: 4,
  wdhorizontalpositionrelativetopage: 5, wdverticalpositionrelativetopage: 6, wdhorizontalpositionrelativetotextboundary: 7,
  wdverticalpositionrelativetotextboundary: 8, wdfirstcharactercolumnnumber: 9, wdfirstcharacterlinenumber: 10, wdframeisselected: 11,
  wdwithintable: 12, wdstartofrangerownumber: 13, wdendofrangerownumber: 14, wdmaximumnumberofrows: 15,
  wdstartofrangecolumnnumber: 16, wdendofrangecolumnnumber: 17, wdmaximumnumberofcolumns: 18, wdzoompercentage: 19,
  wdselectionmode: 20, wdcapslock: 21, wdnumlock: 22, wdoverType: 23, wdovertype: 23, wdrevisionmarking: 24, wdinfootnoteendnotepane: 25,
  wdincommentpane: 26, wdinheaderfooter: 28, wdatendofrowmarker: 31, wdreferenceoffootnote: 32, wdreferenceofendnote: 33,
  wdheaderfootertype: 33, wdinmasterdocument: 34, wdinfootnote: 35, wdinendnote: 36, wdinwordmail: 37, wdinclipboard: 38,
  wdincontentcontrol: 46, wdinbibliography: 42, wdincitation: 43, wdinfieldcode: 44, wdinfieldresult: 45,
  // statistics
  wdstatisticwords: 0, wdstatisticlines: 1, wdstatisticpages: 2, wdstatisticcharacters: 3, wdstatisticparagraphs: 4,
  wdstatisticcharacterswithspaces: 5, wdstatisticfareastcharacters: 6,
  // story types
  wdmaintextstory: 1, wdfootnotesstory: 2, wdendnotesstory: 3, wdcommentsstory: 4, wdtextframestory: 5,
  wdevenpagesheaderstory: 6, wdprimaryheaderstory: 7, wdevenpagesfooterstory: 8, wdprimaryfooterstory: 9,
  wdfirstpageheaderstory: 10, wdfirstpagefooterstory: 11, wdfootnoteseparatorstory: 12,
  // seek view / view types
  wdseekmaindocument: 0, wdseekprimaryheader: 1, wdseekfirstpageheader: 2, wdseekevenpagesheader: 3, wdseekprimaryfooter: 4,
  wdseekfirstpagefooter: 5, wdseekevenpagesfooter: 6, wdseekfootnotes: 7, wdseekendnotes: 8, wdseekcurrentpageheader: 9,
  wdseekcurrentpagefooter: 10,
  wdnormalview: 1, wdoutlineview: 2, wdprintview: 3, wdprintpreview: 4, wdmasterview: 5, wdwebview: 6, wdreadingview: 7, wdconflictview: 8,
  wdpanenone: 0, wdpaneprimaryheader: 1, wdpaneprimaryfooter: 4, wdpanefootnotes: 7,
  // selection types
  wdnoselection: 0, wdselectionip: 1, wdselectionnormal: 2, wdselectionframe: 3, wdselectioncolumn: 4, wdselectionrow: 5,
  wdselectionblock: 6, wdselectioninlineshape: 7, wdselectionshape: 8,
  // fields
  wdfieldempty: -1, wdfieldref: 3, wdfieldindexentry: 4, wdfieldfootnoteref: 5, wdfieldset: 6, wdfieldif: 7, wdfieldindex: 8,
  wdfieldtocentry: 9, wdfieldstyleref: 10, wdfieldrefdoc: 11, wdfieldsequence: 12, wdfieldtoc: 13, wdfieldinfo: 14,
  wdfieldtitle: 15, wdfieldsubject: 16, wdfieldauthor: 17, wdfieldkeyword: 18, wdfieldcomments: 19, wdfieldlastsavedby: 20,
  wdfieldcreatedate: 21, wdfieldsavedate: 22, wdfieldprintdate: 23, wdfieldrevisionnum: 24, wdfieldedittime: 25,
  wdfieldnumpages: 26, wdfieldnumwords: 27, wdfieldnumchars: 28, wdfieldfilename: 29, wdfieldtemplate: 30, wdfielddate: 31,
  wdfieldtime: 32, wdfieldpage: 33, wdfieldexpression: 34, wdfieldformula: 34, wdfieldquote: 35, wdfieldinclude: 36,
  wdfieldpageref: 37, wdfieldask: 38, wdfieldfillin: 39, wdfielddata: 40, wdfieldnext: 41, wdfieldnextif: 42,
  wdfieldskipif: 43, wdfieldmergerec: 44, wdfieldddeauto: 46, wdfieldsectionpages: 47, wdfieldsymbol: 57, wdfieldmergefield: 59,
  wdfieldmacrobutton: 51, wdfieldautonum: 54, wdfieldsection: 65, wdfielddocvariable: 64, wdfieldseq: 12, wdfielddocproperty: 85,
  wdfieldhyperlink: 88, wdfieldlistnum: 90, wdfieldformtextinput: 70, wdfieldformcheckbox: 71, wdfieldformdropdown: 83,
  wdfieldusername: 60, wdfielduserinitials: 61, wdfielduseraddress: 62, wdfieldcomparison: 80, wdfieldbarcode: 63,
  // document properties
  wdpropertytitle: 1, wdpropertysubject: 2, wdpropertyauthor: 3, wdpropertykeywords: 4, wdpropertycomments: 5,
  wdpropertytemplate: 6, wdpropertylastauthor: 7, wdpropertyrevision: 8, wdpropertyappname: 9, wdpropertytimelastprinted: 10,
  wdpropertytimecreated: 11, wdpropertytimelastsaved: 12, wdpropertyvbatotaledit: 13, wdpropertypages: 14, wdpropertywords: 15,
  wdpropertycharacters: 16, wdpropertysecurity: 17, wdpropertycategory: 18, wdpropertyformat: 19, wdpropertymanager: 20,
  wdpropertycompany: 21, wdpropertybytes: 22, wdpropertylines: 23, wdpropertyparas: 24, wdpropertyslides: 25, wdpropertynotes: 26,
  wdpropertyhiddenslides: 27, wdpropertymmclips: 28, wdpropertyhyperlinkbase: 29, wdpropertycharswspaces: 30,
  msopropertytypenumber: 1, msopropertytypeboolean: 2, msopropertytypedate: 3, msopropertytypestring: 4, msopropertytypefloat: 5,
  // case
  wdlowercase: 0, wduppercase: 1, wdtitleword: 2, wdtitlesentence: 4, wdtogglecase: 5, wdnextcase: -1, wdhalfwidth: 6, wdfullwidth: 7,
  // lists
  wdlistnonumbering: 0, wdlistlistnumonly: 1, wdlistbullet: 2, wdlistsimplenumbering: 3, wdlistoutlinenumbering: 4,
  wdlistmixednumbering: 5, wdlistpicturebullet: 6,
  wdnumberparagraph: 1, wdnumberlistnum: 2, wdnumberallnumbers: 3,
  wdbulletgallery: 1, wdnumbergallery: 2, wdoutlinenumbergallery: 3,
  wdlistapplytowholelist: 0, wdlistapplytothispointforward: 1, wdlistapplytoselection: 2,
  wdlistnumberstylearabic: 0, wdlistnumberstyleuppercaseroman: 1, wdlistnumberstylelowercaseroman: 2,
  wdlistnumberstyleuppercaseletter: 3, wdlistnumberstylelowercaseletter: 4, wdlistnumberstylebullet: 23,
  // tables
  wdword8tablebehavior: 0, wdword9tablebehavior: 1, wdautofitfixed: 0, wdautofitcontent: 1, wdautofitwindow: 2,
  wdcellalignverticaltop: 0, wdcellalignverticalcenter: 1, wdcellalignverticalbottom: 3,
  wdpreferredwidthauto: 1, wdpreferredwidthpercent: 2, wdpreferredwidthpoints: 3,
  wdseparatebyparagraphs: 0, wdseparatebytabs: 1, wdseparatebycommas: 2, wdseparatebydefaultlistseparator: 3,
  wddeletecellsshiftleft: 0, wddeletecellsshiftup: 1, wddeletecellsentirerow: 2, wddeletecellsentirecolumn: 3,
  wdrowalignmentleft: 0, wdrowalignmentcenter: 1, wdrowalignmentright: 2,
  wdtablepositioncenter: -999995, wdtablepositionleft: -999998, wdtablepositionright: -999996,
  // borders / shading
  wdlinestylenone: 0, wdlinestylesingle: 1, wdlinestyledot: 2, wdlinestyledashsmallgap: 3, wdlinestyledouble: 7,
  wdlinewidth025pt: 2, wdlinewidth050pt: 4, wdlinewidth075pt: 6, wdlinewidth100pt: 8, wdlinewidth150pt: 12,
  wdlinewidth225pt: 18, wdlinewidth300pt: 24, wdlinewidth450pt: 36, wdlinewidth600pt: 48,
  wdbordertop: -1, wdborderleft: -2, wdborderbottom: -3, wdborderright: -4, wdborderhorizontal: -5, wdbordervertical: -6,
  wdborderdiagonaldown: -7, wdborderdiagonalup: -8,
  wdtexturenone: 0, wdtexturesolid: 1000,
  // styles
  wdstyletypeparagraph: 1, wdstyletypecharacter: 2, wdstyletypetable: 3, wdstyletypelist: 4, wdstyletypeparagraphonly: 5, wdstyletypelinked: 6,
  // protection, alerts, window state
  wdnoprotection: -1, wdallowonlyrevisions: 0, wdallowonlycomments: 1, wdallowonlyformfields: 2, wdallowonlyreading: 3,
  wdalertsnone: 0, wdalertsmessagebox: -2, wdalertsall: -1,
  wdwindowstatenormal: 0, wdwindowstatemaximize: 1, wdwindowstateminimize: 2,
  wdnewblankdocument: 0, wdnewwebpage: 1, wdnewemailmessage: 2, wdnewframeset: 3, wdnewxmldocument: 4,
  wdtypedocument: 0, wdtypetemplate: 1, wdtypeframeset: 2,
  // inline shapes
  wdinlineshapeembeddedoleobject: 1, wdinlineshapelinkedoleobject: 2, wdinlineshapepicture: 3, wdinlineshapelinkedpicture: 4,
  wdinlineshapeownercreated: 5, wdinlineshapepicturebullet: 6, wdinlineshapescriptanchor: 7, wdinlineshapehorizontalline: 8,
  wdinlineshapechart: 12, wdinlineshapesmartart: 15,
  // wrap / relative
  wdwrapsquare: 0, wdwraptight: 1, wdwrapthrough: 2, wdwraptopbottom: 3, wdwrapnone: 3, wdwrapinline: 7, wdwrapbehind: 5, wdwrapfront: 3,
  // revisions / track changes / misc
  wdrevisionsview: 0, wdrevisionsviewfinal: 0, wdrevisionsvieworiginal: 1,
  wdnotrevision: 0, wdrevisioninsert: 1, wdrevisiondelete: 2,
  wdcomparetargetcurrent: 1, wdcomparetargetnew: 2, wdcomparetargetselected: 0,
  wdpastedefault: 0, wdformatoriginalformatting: 16, wdformatplaintext: 22, wdformatsurroundingformattingwithemphasis: 20,
  wdpastetext: 2, wdpasterTF: 1, wdpastertf: 1, wdpastehtml: 10,
  wdkeyreturn: 13, wdkeyescape: 27, wdkeytab: 9, wdkeyspacebar: 32,
  wdlanguagenone: 0, wdnoproofing: 1024, wdenglishus: 1033, wdenglishuk: 2057, wdturkish: 1055, wdgerman: 1031, wdfrench: 1036,
  wdspanish: 1034, wditalian: 1040,
  wdcountryus: 1, wdturkey: 90,
  wddecimalseparator: 18, wdthousandsseparator: 19, wdlistseparator: 17, wdcurrencycode: 20, wddateseparator: 25, wdtimeseparator: 26,
  wdproductlanguageid: 26, wdinternationalindex: 0,
  wdsortbyname: 0, wdsortbylocation: 1,
  wdsortfieldalphanumeric: 2, wdsortfieldnumeric: 0, wdsortfielddate: 1, wdsortorderascending: 0, wdsortorderdescending: 1,
  wdcharacterformatting1: 13,
  wdstorylength: 0,
  wdfieldkindnone: 0, wdfieldkindhot: 1, wdfieldkindwarm: 2, wdfieldkindcold: 3,
  wdcontentcontroltext: 1, wdcontentcontrolrichtext: 0, wdcontentcontrolcheckbox: 8, wdcontentcontroldate: 6,
  wdcontentcontroldropdownlist: 4, wdcontentcontrolcombobox: 3, wdcontentcontrolpicture: 2,
  wdsendertype: 0,
  wdpageNumberstylearabic: 0, wdpagenumberstylearabic: 0, wdalignpagenumbercenter: 1, wdalignpagenumberleft: 0, wdalignpagenumberright: 2,
  wdalignpagenumberinside: 3, wdalignpagenumberoutside: 4,
  wdcolumnbreakatpage: 0,
  wdcaptionpositionabove: 0, wdcaptionpositionbelow: 1,
  wdmainstory: 1,
  wdprintalldocument: 0, wdprintselection: 1, wdprintcurrentpage: 2, wdprintfromto: 3, wdprintrangeofpages: 4,
  wdprintdocumentcontent: 0, wdprintalldocument0: 0,
  wdnolinenumbering: 0,
  wdoutlinelevel1: 1, wdoutlinelevel2: 2, wdoutlinelevel3: 3, wdoutlinelevel4: 4, wdoutlinelevel5: 5, wdoutlinelevel6: 6,
  wdoutlinelevel7: 7, wdoutlinelevel8: 8, wdoutlinelevel9: 9, wdoutlineleveltext: 10,
  wdheadingseparatornone: 0,
  wdtrue: -1, wdfalse: 0,
  // Office
  msotrue: -1, msofalse: 0, msoctrue: 1, msotristatemixed: -2, msotristatetoggle: -3,
  msofiledialogopen: 1, msofiledialogsaveas: 2, msofiledialogfilepicker: 3, msofiledialogfolderpicker: 4,
  msofiledialogviewdetails: 2, msofiledialogviewlist: 1,
  msoautomationsecuritylow: 1, msoautomationsecuritybyui: 2, msoautomationsecurityforcedisable: 3,
  msoencodingutf8: 65001, msoencodingturkish: 1254, msoencodingwestern: 1252, msoencodingunicodelittleendian: 1200,
  msoshaperectangle: 1, msotextorientationhorizontal: 1, msoanchortop: 1,
  msothemecolorbackground1: 14, msothemecolortext1: 13, msothemecoloraccent1: 5,
  // WdBuiltinStyle
  wdstylenormal: -1, wdstyleheading1: -2, wdstyleheading2: -3, wdstyleheading3: -4, wdstyleheading4: -5, wdstyleheading5: -6,
  wdstyleheading6: -7, wdstyleheading7: -8, wdstyleheading8: -9, wdstyleheading9: -10, wdstyletoc1: -20, wdstyletoc2: -21,
  wdstyletoc3: -22, wdstylefootnotetext: -30, wdstyleheader: -32, wdstylefooter: -33, wdstylecaption: -35,
  wdstylefootnotereference: -38, wdstylelistbullet: -49, wdstylelistnumber: -50, wdstyletitle: -63,
  wdstyledefaultparagraphfont: -66, wdstylebodytext: -67, wdstylesubtitle: -75, wdstylehyperlink: -86, wdstylestrong: -88,
  wdstyleemphasis: -89, wdstylenormaltable: -106, wdstyletablelightgrid: -160, wdstyletablegrid: -155, wdstylenospacing: -158,
  wdstylelistparagraph: -180, wdstylequote: -181, wdstyleintensequote: -182, wdstylesubtleemphasis: -260,
  wdstyleintenseemphasis: -261, wdstylebooktitle: -265,
  // dialogs
  wddialogfileopen: 80, wddialogfilesaveas: 84, wddialogfilenew: 79, wddialogfileprint: 88, wddialogfilepagesetup: 178,
  wddialogformatfont: 174, wddialogformatparagraph: 175, wddialoginsertpicture: 163, wddialogeditfind: 112, wddialogeditreplace: 117,
  wddialoginsertsymbol: 162, wddialogtoolsmacro: 215, wddialogfilesummaryinfo: 86, wddialoginsertfile: 164,
};

export const WD_CONSTANTS: Record<string, number> = C;

export const UNDEFINED = 9999999;
export const TOGGLE = 9999998;

/** WdColorIndex ↔ highlight / color names */
export const COLOR_INDEX_HIGHLIGHT: Record<number, string> = {
  0: 'none', 1: 'black', 2: 'blue', 3: 'cyan', 4: 'green', 5: 'magenta', 6: 'red', 7: 'yellow', 8: 'white',
  9: 'darkBlue', 10: 'darkCyan', 11: 'darkGreen', 12: 'darkMagenta', 13: 'darkRed', 14: 'darkYellow', 15: 'darkGray', 16: 'lightGray',
};
export const COLOR_INDEX_HEX: Record<number, string> = {
  0: 'auto', 1: '000000', 2: '0000FF', 3: '00FFFF', 4: '00FF00', 5: 'FF00FF', 6: 'FF0000', 7: 'FFFF00', 8: 'FFFFFF',
  9: '000080', 10: '008080', 11: '008000', 12: '800080', 13: '800000', 14: '808000', 15: '808080', 16: 'C0C0C0',
};

/** VBA color (BGR long) → hex RRGGBB; -16777216 = automatic. */
export function bgrToHex(v: number): string {
  if (v === -16777216 || v === UNDEFINED) return 'auto';
  v = v & 0xffffff;
  const r = v & 255, g = (v >> 8) & 255, b = (v >> 16) & 255;
  return [r, g, b].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase();
}
export function hexToBgr(hex: string | undefined | null): number {
  if (!hex || hex === 'auto') return -16777216;
  const n = parseInt(hex, 16);
  const r = (n >> 16) & 255, g = (n >> 8) & 255, b = n & 255;
  return r + g * 256 + b * 65536;
}

export const UNDERLINE_TO_WD: Record<string, number> = {
  none: 0, single: 1, words: 2, double: 3, dotted: 4, thick: 6, dash: 7, dotDash: 9, dotDotDash: 10, wave: 11,
};
export const WD_TO_UNDERLINE: Record<number, string> = Object.fromEntries(Object.entries(UNDERLINE_TO_WD).map(([k, v]) => [v, k]));

export const ALIGN_TO_WD: Record<string, number> = { left: 0, center: 1, right: 2, justify: 3, both: 3, distribute: 4 };
export const WD_TO_ALIGN: Record<number, 'left' | 'center' | 'right' | 'justify'> = { 0: 'left', 1: 'center', 2: 'right', 3: 'justify', 4: 'justify', 5: 'justify', 7: 'justify', 8: 'justify', 9: 'justify' };

/** Word run-time errors (number → message) raised by the object model. */
const WD_ERRORS: Record<number, string> = {
  4120: 'Bad parameter',
  4198: 'Command failed',
  4248: 'This command is not available because no document is open.',
  4605: 'This method or property is not available because the object refers to a protected area of the document.',
  5101: 'This bookmark does not exist.',
  5174: "Sorry, we couldn't find your file. Was it moved, renamed, or deleted?",
  5825: 'Object has been deleted.',
  5828: 'Bookmark name is not valid.',
  5834: 'Item with specified name does not exist.',
  5843: 'One of the values passed to this method or property is out of range.',
  5891: 'That property is not available on that object.',
  5941: 'The requested member of the collection does not exist.',
  5991: 'Cannot access individual rows in this collection because the table has vertically merged cells.',
  5992: 'Cannot access individual columns in this collection because the table has mixed cell widths.',
  6028: 'The range cannot be deleted.',
  6124: 'You are not allowed to edit this selection because it is protected.',
};
export function wdError(n: number, msg?: string): VbRuntimeError {
  return new VbRuntimeError(n, msg || WD_ERRORS[n] || 'Application-defined or object-defined error');
}
