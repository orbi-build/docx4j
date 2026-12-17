package org.docx4j.convert.out.pdf;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertFalse;
import static org.junit.Assert.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.nio.charset.StandardCharsets;

import org.docx4j.Docx4J;
import org.docx4j.convert.out.FOSettings;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.junit.Test;

/**
 * PDF (XSL-FO) math: equations are emitted as MathML in
 * fo:instream-foreign-object, which the jeuclid-fop plugin renders. See
 * CR-008-math-pdf-fo. jeuclid is a dependency of docx4j-export-fo, so it is on the
 * test classpath here.
 */
public class MathMLPdfTest {

	private WordprocessingMLPackage load() throws Exception {
		String path = System.getProperty("user.dir")
				+ "/src/test/resources/math/equation-sample.docx";
		return WordprocessingMLPackage.load(new File(path));
	}

	private String toFO(int flag) throws Exception {
		FOSettings foSettings = Docx4J.createFOSettings();
		foSettings.setWmlPackage(load());
		foSettings.setApacheFopMime(FOSettings.INTERNAL_FO_MIME);
		ByteArrayOutputStream baos = new ByteArrayOutputStream();
		Docx4J.toFO(foSettings, baos, flag);
		return new String(baos.toByteArray(), StandardCharsets.UTF_8);
	}

	private void assertForeignObjectMathML(int flag) throws Exception {
		String fo = toFO(flag);
		assertTrue("FO should wrap the equation in fo:instream-foreign-object:\n" + fo,
				fo.contains("instream-foreign-object"));
		assertTrue("the equation should be MathML (<math>) inside the foreign object",
				fo.contains("http://www.w3.org/1998/Math/MathML"));
		assertTrue("the fraction should be an <mfrac>", fo.contains("<mfrac>"));
	}

	@Test
	public void visitorPathwayEmitsMathMLForeignObject() throws Exception {
		assertForeignObjectMathML(Docx4J.FLAG_EXPORT_PREFER_NONXSL);
	}

	@Test
	public void xsltPathwayEmitsMathMLForeignObject() throws Exception {
		assertForeignObjectMathML(Docx4J.FLAG_EXPORT_PREFER_XSL);
	}

	@Test
	public void rendersToPdfWithTheEquation() throws Exception {
		// jeuclid-fop is on the classpath, so the equation renders as vector paths;
		// the PDF is meaningfully larger than the text-only baseline (~12 KB).
		ByteArrayOutputStream os = new ByteArrayOutputStream();
		Docx4J.toPDF(load(), os);
		assertTrue("a PDF should be produced", os.size() > 3000);
		assertTrue("the PDF should carry the rendered equation (not just text): " + os.size()
				+ " bytes", os.size() > 13000);
	}

	private static final String NS =
			"xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" "
			+ "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

	private static final String REPRO_P_XML =
			"<w:p " + NS + ">"
			+ "<w:del w:id=\"1\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">"
			+   "<w:r><w:delText xml:space=\"preserve\">Case 1: </w:delText></w:r>"
			+ "</w:del>"
			+ "<m:oMath>"
			+   "<m:r><w:del w:id=\"2\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">"
			+     "<w:rPr><w:rFonts w:ascii=\"Cambria Math\" w:hAnsi=\"Cambria Math\"/></w:rPr>"
			+     "<m:t>a+b</m:t>"
			+   "</w:del></m:r>"
			+ "</m:oMath>"
			+ "</w:p>";

	private WordprocessingMLPackage reproduction() throws Exception {
		WordprocessingMLPackage pkg = WordprocessingMLPackage.createPackage();
		pkg.getMainDocumentPart().getContent().add(
				(org.docx4j.wml.P) org.docx4j.XmlUtils.unmarshalString(REPRO_P_XML,
						org.docx4j.jaxb.Context.jc, org.docx4j.wml.P.class));
		return pkg;
	}

	private String fo(WordprocessingMLPackage pkg, int flag, String colour,
			org.docx4j.model.text.TextView view) throws Exception {
		FOSettings settings = Docx4J.createFOSettings();
		settings.setWmlPackage(pkg);
		settings.setRevisionColour(colour);
		if (view != null) settings.setView(view);
		settings.setApacheFopMime(FOSettings.INTERNAL_FO_MIME);
		ByteArrayOutputStream baos = new ByteArrayOutputStream();
		Docx4J.toFO(settings, baos, flag);
		return new String(baos.toByteArray(), StandardCharsets.UTF_8);
	}

	private static String text(String fo) {
		return fo.replaceAll("<[^>]*>", "").replaceAll("\\s", "");
	}

	/** Renders the FO's MathML with JEuclid (as jeuclid-fop does), returning the SVG. */
	private static String jeuclidSvg(String fo) throws Exception {
		return jeuclidSvg(fo, null);
	}

	/** Renders the MathML equation containing {@code requiredText} (or the first), as JEuclid SVG. */
	private static String jeuclidSvg(String fo, String requiredText) throws Exception {
		javax.xml.parsers.DocumentBuilderFactory dbf = javax.xml.parsers.DocumentBuilderFactory.newInstance();
		dbf.setNamespaceAware(true);
		org.w3c.dom.Document doc = dbf.newDocumentBuilder().parse(
				new ByteArrayInputStream(fo.getBytes(StandardCharsets.UTF_8)));
		org.w3c.dom.NodeList maths = doc.getElementsByTagNameNS(
				"http://www.w3.org/1998/Math/MathML", "math");
		org.w3c.dom.Element math = null;
		for (int i = 0; i < maths.getLength() && math == null; i++) {
			org.w3c.dom.Element m = (org.w3c.dom.Element) maths.item(i);
			if (requiredText == null || m.getTextContent().contains(requiredText)) {
				math = m;
			}
		}
		assertTrue("the FO carries the equation's MathML"
				+ (requiredText == null ? "" : " containing " + requiredText), math != null);
		ByteArrayOutputStream svg = new ByteArrayOutputStream();
		net.sourceforge.jeuclid.converter.Converter.getInstance().convert(math, svg,
				net.sourceforge.jeuclid.converter.Converter.TYPE_SVG,
				net.sourceforge.jeuclid.context.LayoutContextImpl.getDefaultLayoutContext());
		return svg.toString("UTF-8");
	}

	/** Renders the FO's MathML with JEuclid (as jeuclid-fop does) and checks the strike is drawn in red. */
	private static void assertJEuclidDrawsTheStrike(String fo) throws Exception {
		String svgText = jeuclidSvg(fo);
		assertTrue("JEuclid draws the deleted formula's strike:\n" + svgText, svgText.contains("<line"));
		assertTrue("the strike is in red: " + svgText, svgText.contains("stroke=\"red\""));
	}

	/** JEuclid draws the inserted formula's underline as one horizontal line (not underscore glyphs). */
	private static void assertJEuclidDrawsTheUnderline(String fo, String equationText) throws Exception {
		String svgText = jeuclidSvg(fo, equationText);
		javax.xml.parsers.DocumentBuilderFactory dbf = javax.xml.parsers.DocumentBuilderFactory.newInstance();
		dbf.setNamespaceAware(true);
		org.w3c.dom.Document svg = dbf.newDocumentBuilder().parse(
				new ByteArrayInputStream(svgText.getBytes(StandardCharsets.UTF_8)));
		org.w3c.dom.NodeList lines = svg.getElementsByTagNameNS("http://www.w3.org/2000/svg", "line");
		boolean horizontal = false;
		for (int i = 0; i < lines.getLength(); i++) {
			org.w3c.dom.Element line = (org.w3c.dom.Element) lines.item(i);
			if (line.getAttribute("y1").equals(line.getAttribute("y2"))
					&& !line.getAttribute("x1").equals(line.getAttribute("x2"))) {
				horizontal = true;
			}
		}
		assertTrue("JEuclid draws the inserted formula's underline as a horizontal line:\n" + svgText,
				horizontal);
		assertTrue("the underline is in the insertion colour: " + svgText,
				svgText.contains("stroke=\"blue\"") || svgText.contains("stroke=\"#0000ff\""));
	}

	/** The upstream issue's reproduction paragraph, in FO and PDF, both routes, and the views. */
	@Test
	public void trackedDeletedMathIsDrawnInFoAndPdf() throws Exception {
		for (int flag : new int[] { Docx4J.FLAG_EXPORT_PREFER_NONXSL, Docx4J.FLAG_EXPORT_PREFER_XSL }) {
			String fo = fo(reproduction(), flag, null, null);
			String text = text(fo);
			assertTrue("deleted text drawn: " + text, text.contains("Case1:"));
			assertTrue("deleted formula drawn: " + text, text.contains("a+b"));
			assertTrue("deleted formula struck through: " + fo, fo.contains("horizontalstrike"));
			assertTrue("deleted formula in red: " + fo, fo.contains("mathcolor=\"#FF0000\""));
			assertJEuclidDrawsTheStrike(fo);

			String byAuthor = fo(reproduction(), flag, "byAuthor", null);
			assertTrue("deleted formula in author's ink: " + byAuthor,
					byAuthor.contains("mathcolor=\"#D13438\"") && !byAuthor.contains("mathcolor=\"#FF0000\""));

			String accepted = fo(reproduction(), flag, null, org.docx4j.model.text.TextView.ACCEPTED);
			assertTrue("accepted view omits the deleted text: " + text(accepted),
					!text(accepted).contains("Case1:") && !text(accepted).contains("a+b"));

			String original = fo(reproduction(), flag, null, org.docx4j.model.text.TextView.ORIGINAL);
			String originalText = text(original);
			assertTrue("original view keeps the deleted text and formula: " + originalText,
					originalText.contains("Case1:") && originalText.contains("a+b"));
			assertTrue("original view has no mark: " + original, !original.contains("horizontalstrike"));
		}
		ByteArrayOutputStream pdf = new ByteArrayOutputStream();
		Docx4J.toPDF(reproduction(), pdf);
		assertTrue("a PDF should be produced", pdf.size() > 3000);
	}

	// ------------------------------------------------- whole equation in an outer revision

	private static final String OUTER_XML =
			"<w:p " + NS + ">"
			+ "<w:del w:id=\"1\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">"
			+   "<m:oMathPara><m:oMath>"
			+     "<m:r><m:t>DEL</m:t></m:r><m:r><m:t>MATH</m:t></m:r>"
			+     "<m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f>"
			+   "</m:oMath></m:oMathPara>"
			+ "</w:del>"
			+ "<w:ins w:id=\"2\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">"
			+   "<m:oMath>"
			+     "<m:r><m:t>INS</m:t></m:r><m:r><m:t>MATH</m:t></m:r>"
			+     "<m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f>"
			+   "</m:oMath>"
			+ "</w:ins>"
			+ "</w:p>";

	private static final String OUTER_MOVES_XML =
			"<w:p " + NS + ">"
			+ "<w:moveFrom w:id=\"3\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">"
			+   "<m:oMath><m:r><m:t>MOVEFROM</m:t></m:r></m:oMath>"
			+ "</w:moveFrom>"
			+ "<w:moveTo w:id=\"4\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">"
			+   "<m:oMath><m:r><m:t>MOVETO</m:t></m:r></m:oMath>"
			+ "</w:moveTo>"
			+ "</w:p>";

	private static final String OUTER_AND_INNER_XML =
			"<w:p " + NS + ">"
			+ "<w:del w:id=\"5\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">"
			+   "<m:oMath><m:r><w:ins w:id=\"6\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">"
			+     "<m:t>BOTHDEL</m:t></w:ins></m:r></m:oMath>"
			+ "</w:del>"
			+ "<w:ins w:id=\"7\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">"
			+   "<m:oMath><m:r><w:del w:id=\"8\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">"
			+     "<m:t>BOTHINS</m:t></w:del></m:r></m:oMath>"
			+ "</w:ins>"
			+ "</w:p>";

	private static final String OUTER_AND_INNER_VIEWS_XML =
			"<w:p " + NS + ">"
			+ "<w:del w:id=\"9\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">"
			+   "<m:oMath>"
			+     "<m:r><m:t>DELKEPT</m:t></m:r>"
			+     "<m:r><w:ins w:id=\"10\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">"
			+       "<m:t>DELINNERINS</m:t></w:ins></m:r>"
			+   "</m:oMath>"
			+ "</w:del>"
			+ "<w:ins w:id=\"11\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">"
			+   "<m:oMath>"
			+     "<m:r><m:t>INSKEPT</m:t></m:r>"
			+     "<m:r><w:del w:id=\"12\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">"
			+       "<m:t>INSINNERDEL</m:t></w:del></m:r>"
			+   "</m:oMath>"
			+ "</w:ins>"
			+ "</w:p>";

	private WordprocessingMLPackage paragraphPackage(String pXml) throws Exception {
		WordprocessingMLPackage pkg = WordprocessingMLPackage.createPackage();
		pkg.getMainDocumentPart().getContent().add(
				(org.docx4j.wml.P) org.docx4j.XmlUtils.unmarshalString(pXml,
						org.docx4j.jaxb.Context.jc, org.docx4j.wml.P.class));
		return pkg;
	}

	private static int count(String s, String needle) {
		int n = 0, i = 0;
		while ((i = s.indexOf(needle, i)) >= 0) {
			n++;
			i += needle.length();
		}
		return n;
	}

	/** A whole equation in an outer w:del/w:ins, in FO and PDF, both routes, three views and byAuthor. */
	@Test
	public void outerRevisionsAreDrawnInFoAndPdf() throws Exception {
		for (int flag : new int[] { Docx4J.FLAG_EXPORT_PREFER_NONXSL, Docx4J.FLAG_EXPORT_PREFER_XSL }) {
			String fo = fo(paragraphPackage(OUTER_XML), flag, null, null);
			String text = text(fo);
			assertTrue("deleted formula drawn: " + text, text.contains("DELMATH"));
			assertTrue("inserted formula drawn: " + text, text.contains("INSMATH"));
			assertEquals("one deletion mark: " + fo, 1, count(fo, "horizontalstrike"));
			assertEquals("one insertion mark: " + fo, 1, count(fo, "notation=\"bottom\""));
			assertTrue("deleted formula in red: " + fo, fo.contains("mathcolor=\"#FF0000\""));
			assertTrue("inserted formula in blue: " + fo, fo.contains("mathcolor=\"#0000FF\""));
			assertFalse("insertion underline leaves no underscore in FO text: " + text,
					text.contains("_"));
			assertJEuclidDrawsTheStrike(fo);
			assertJEuclidDrawsTheUnderline(fo, "INSMATH");

			String byAuthor = fo(paragraphPackage(OUTER_XML), flag, "byAuthor", null);
			assertTrue("both formulas in the author's ink: " + byAuthor,
					count(byAuthor, "mathcolor=\"#D13438\"") == 2
					&& !byAuthor.contains("mathcolor=\"#FF0000\"")
					&& !byAuthor.contains("mathcolor=\"#0000FF\""));

			String accepted = fo(paragraphPackage(OUTER_XML), flag, null, org.docx4j.model.text.TextView.ACCEPTED);
			String acceptedText = text(accepted);
			assertTrue("accepted keeps the inserted formula: " + acceptedText, acceptedText.contains("INSMATH"));
			assertFalse("accepted hides the deleted formula: " + acceptedText, acceptedText.contains("DELMATH"));
			assertFalse("accepted formula is plain: " + accepted,
					accepted.contains("horizontalstrike") || accepted.contains("mathcolor"));

			String original = fo(paragraphPackage(OUTER_XML), flag, null, org.docx4j.model.text.TextView.ORIGINAL);
			String originalText = text(original);
			assertTrue("original keeps the deleted formula: " + originalText, originalText.contains("DELMATH"));
			assertFalse("original hides the inserted formula: " + originalText, originalText.contains("INSMATH"));
			assertFalse("original formula is plain: " + original,
					original.contains("horizontalstrike") || original.contains("mathcolor"));
		}
		ByteArrayOutputStream pdf = new ByteArrayOutputStream();
		Docx4J.toPDF(paragraphPackage(OUTER_XML), pdf);
		assertTrue("a PDF should be produced", pdf.size() > 3000);
	}

	@Test
	public void outerMovesAreDrawnInFoAndPdf() throws Exception {
		for (int flag : new int[] { Docx4J.FLAG_EXPORT_PREFER_NONXSL, Docx4J.FLAG_EXPORT_PREFER_XSL }) {
			String fo = fo(paragraphPackage(OUTER_MOVES_XML), flag, null, null);
			String text = text(fo);
			assertTrue("moved-from formula drawn: " + text, text.contains("MOVEFROM"));
			assertTrue("moved-to formula drawn: " + text, text.contains("MOVETO"));
			assertEquals("moved-from formula struck through: " + fo, 1, count(fo, "horizontalstrike"));
			assertEquals("moved-to formula underlined: " + fo, 1, count(fo, "notation=\"bottom\""));
			assertFalse("move underline leaves no underscore in FO text: " + text,
					text.contains("_"));
			assertTrue("move colours: " + fo,
					fo.contains("mathcolor=\"#FF0000\"") && fo.contains("mathcolor=\"#0000FF\""));

			String accepted = text(fo(paragraphPackage(OUTER_MOVES_XML), flag, null,
					org.docx4j.model.text.TextView.ACCEPTED));
			assertTrue("accepted keeps the moved-to formula: " + accepted, accepted.contains("MOVETO"));
			assertFalse("accepted hides the moved-from formula: " + accepted, accepted.contains("MOVEFROM"));

			String original = text(fo(paragraphPackage(OUTER_MOVES_XML), flag, null,
					org.docx4j.model.text.TextView.ORIGINAL));
			assertTrue("original keeps the moved-from formula: " + original, original.contains("MOVEFROM"));
			assertFalse("original hides the moved-to formula: " + original, original.contains("MOVETO"));
		}
	}

	private static final String INSERTED_P_XML =
			"<w:p " + NS + ">"
			+ "<m:oMath>"
			+   "<m:r><w:ins w:id=\"2\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">"
			+     "<w:rPr><w:rFonts w:ascii=\"Cambria Math\" w:hAnsi=\"Cambria Math\"/></w:rPr>"
			+     "<m:t>a+b</m:t>"
			+   "</w:ins></m:r>"
			+ "</m:oMath>"
			+ "</w:p>";

	/** Inserted math is underlined by menclose bottom/one JEuclid line, with no underscore text. */
	@Test
	public void insertedMathUnderlineIsContinuousAndHasNoUnderscoreText() throws Exception {
		for (int flag : new int[] { Docx4J.FLAG_EXPORT_PREFER_NONXSL, Docx4J.FLAG_EXPORT_PREFER_XSL }) {
			String fo = fo(paragraphPackage(INSERTED_P_XML), flag, null, null);
			assertTrue("inserted formula underlined: " + fo, fo.contains("notation=\"bottom\""));
			assertFalse("no underscore character in MathML: " + fo, fo.contains(">_<"));
			assertFalse("no stray underscore in FO text: " + text(fo), text(fo).contains("_"));
			assertJEuclidDrawsTheUnderline(fo, "a+b");

			String byAuthor = fo(paragraphPackage(INSERTED_P_XML), flag, "byAuthor", null);
			assertTrue("inserted formula in author's ink: " + byAuthor,
					byAuthor.contains("mathcolor=\"#D13438\"")
					&& !byAuthor.contains("mathcolor=\"#0000FF\""));
			assertFalse("no stray underscore in byAuthor FO text: " + text(byAuthor),
					text(byAuthor).contains("_"));

			String accepted = fo(paragraphPackage(INSERTED_P_XML), flag, null,
					org.docx4j.model.text.TextView.ACCEPTED);
			assertTrue("accepted keeps inserted formula: " + text(accepted),
					text(accepted).contains("a+b"));
			assertFalse("accepted formula is plain: " + accepted,
					accepted.contains("notation=\"bottom\"") || accepted.contains("mathcolor"));

			String original = fo(paragraphPackage(INSERTED_P_XML), flag, null,
					org.docx4j.model.text.TextView.ORIGINAL);
			assertFalse("original hides inserted formula: " + text(original),
					text(original).contains("a+b"));
			assertFalse("original has no mark: " + original,
					original.contains("notation=\"bottom\"") || original.contains("mathcolor"));
		}
		ByteArrayOutputStream pdf = new ByteArrayOutputStream();
		Docx4J.toPDF(paragraphPackage(INSERTED_P_XML), pdf);
		assertTrue("a PDF should be produced", pdf.size() > 3000);
		try (org.apache.pdfbox.pdmodel.PDDocument doc =
				org.apache.pdfbox.Loader.loadPDF(pdf.toByteArray())) {
			String extracted = new org.apache.pdfbox.text.PDFTextStripper().getText(doc);
			assertFalse("PDF extracted text has no stray underscore: " + extracted,
					extracted.contains("_"));
		}
	}

	@Test
	public void outerAndInnerRevisionsDoNotDoubleMarkInFoAndPdf() throws Exception {
		for (int flag : new int[] { Docx4J.FLAG_EXPORT_PREFER_NONXSL, Docx4J.FLAG_EXPORT_PREFER_XSL }) {
			String fo = fo(paragraphPackage(OUTER_AND_INNER_XML), flag, null, null);
			String text = text(fo);
			assertTrue("both formulas drawn: " + text, text.contains("BOTHDEL") && text.contains("BOTHINS"));
			assertEquals("a deletion wins over an insertion inside or outside: " + fo,
					2, count(fo, "horizontalstrike"));
			assertEquals("no insertion mark where deletion wins: " + fo, 0, count(fo, "notation=\"bottom\""));
			assertEquals("both in the deletion colour: " + fo,
					2, count(fo, "mathcolor=\"#FF0000\""));
			assertFalse("no insertion colour where deletion wins: " + fo,
					fo.contains("mathcolor=\"#0000FF\""));

			String accepted = fo(paragraphPackage(OUTER_AND_INNER_VIEWS_XML), flag, null,
					org.docx4j.model.text.TextView.ACCEPTED);
			String acceptedText = text(accepted);
			assertTrue("accepted keeps the insertion outside the deletion: " + acceptedText,
					acceptedText.contains("INSKEPT"));
			assertFalse("accepted hides the deletion and everything inside it: " + acceptedText,
					acceptedText.contains("DELKEPT") || acceptedText.contains("DELINNERINS"));
			assertFalse("accepted hides the deletion inside an insertion: " + acceptedText,
					acceptedText.contains("INSINNERDEL"));
			assertFalse("accepted result is plain: " + accepted,
					accepted.contains("horizontalstrike") || accepted.contains("mathcolor"));

			String original = fo(paragraphPackage(OUTER_AND_INNER_VIEWS_XML), flag, null,
					org.docx4j.model.text.TextView.ORIGINAL);
			String originalText = text(original);
			assertTrue("original keeps the deletion outside the insertion: " + originalText,
					originalText.contains("DELKEPT"));
			assertFalse("original hides the insertion and everything inside it: " + originalText,
					originalText.contains("INSKEPT") || originalText.contains("INSINNERDEL"));
			assertFalse("original hides the insertion inside a deletion: " + originalText,
					originalText.contains("DELINNERINS"));
			assertFalse("original result is plain: " + original,
					original.contains("horizontalstrike") || original.contains("mathcolor"));
		}
	}
}
