package org.docx4j.convert.out.pdf;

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

	/** Renders the FO's MathML with JEuclid (as jeuclid-fop does) and checks the strike is drawn in red. */
	private static void assertJEuclidDrawsTheStrike(String fo) throws Exception {
		javax.xml.parsers.DocumentBuilderFactory dbf = javax.xml.parsers.DocumentBuilderFactory.newInstance();
		dbf.setNamespaceAware(true);
		org.w3c.dom.Document doc = dbf.newDocumentBuilder().parse(
				new ByteArrayInputStream(fo.getBytes(StandardCharsets.UTF_8)));
		org.w3c.dom.Element math = (org.w3c.dom.Element) doc.getElementsByTagNameNS(
				"http://www.w3.org/1998/Math/MathML", "math").item(0);
		assertTrue("the FO carries the equation's MathML", math != null);
		ByteArrayOutputStream svg = new ByteArrayOutputStream();
		net.sourceforge.jeuclid.converter.Converter.getInstance().convert(math, svg,
				net.sourceforge.jeuclid.converter.Converter.TYPE_SVG,
				net.sourceforge.jeuclid.context.LayoutContextImpl.getDefaultLayoutContext());
		String svgText = svg.toString("UTF-8");
		assertTrue("JEuclid draws the deleted formula's strike:\n" + svgText, svgText.contains("<line"));
		assertTrue("the strike is in red: " + svgText, svgText.contains("stroke=\"red\""));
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
}
