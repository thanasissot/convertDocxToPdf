package com.asot;

import org.apache.fop.apps.FOUserAgent;
import org.apache.fop.apps.FopFactory;
import org.apache.fop.apps.FopFactoryBuilder;
import org.docx4j.Docx4J;
import org.docx4j.XmlUtils;
import org.docx4j.convert.out.FOSettings;
import org.docx4j.convert.out.fo.renderers.FORendererApacheFOP;
import org.docx4j.fonts.IdentityPlusMapper;
import org.docx4j.fonts.Mapper;
import org.docx4j.fonts.PhysicalFont;
import org.docx4j.fonts.PhysicalFonts;
import org.docx4j.jaxb.Context;
import org.docx4j.model.fields.FieldUpdater;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;

import java.io.File;
import java.io.OutputStream;



/**
 * Demo of PDF output.
 *
 * PDF output is via XSL FO.
 * First XSL FO is created, then FOP
 * is used to convert that to PDF.
 *
 * Don't worry if you get a class not
 * found warning relating to batik. It
 * doesn't matter.
 *
 * If you don't have logging configured,
 * your PDF will say "TO HIDE THESE MESSAGES,
 * TURN OFF debug level logging for
 * org.docx4j.convert.out.pdf.viaXSLFO".  The thinking is
 * that you need to be able to be warned if there
 * are things in your docx which the PDF output
 * doesn't support...
 *
 * docx4j used to also support creating
 * PDF via iText and via HTML. As of docx4j 2.5.0,
 * only viaXSLFO is supported.  The viaIText and
 * viaHTML source code can be found in src/docx4j-extras directory
 *
 */

/*
 * NOT WORKING?
 *
 * If you are getting:
 *
 *   "fo:layout-master-set" must be declared before "fo:page-sequence"
 *
 * please check:
 *
 * 1.  the jaxb-xslfo jar is on your classpath
 *
 * 2.  that there is no stack trace earlier in the logs
 *
 * 3.  your JVM has adequate memory, eg
 *
 *           -Xmx1G -XX:MaxPermSize=128m
 *
 */


public class WordToPdf {
    public static void main(String[] args) throws Exception {
        // Font regex (optional)
        // Set regex if you want to restrict to some defined subset of fonts
        // Here we have to do this before calling createContent,
        // since that discovers fonts
        String regex = null;
        // Windows:
        // String
        // regex=".*(calibri|camb|cour|arial|symb|times|Times|zapf).*";
        //regex=".*(calibri|camb|cour|arial|times|comic|georgia|impact|LSANS|pala|tahoma|trebuc|verdana|symbol|webdings|wingding).*";
        // Mac
        // String
        // regex=".*(Courier New|Arial|Times New Roman|Comic Sans|Georgia|Impact|Lucida Console|Lucida Sans Unicode|Palatino Linotype|Tahoma|Trebuchet|Verdana|Symbol|Webdings|Wingdings|MS Sans Serif|MS Serif).*";
        PhysicalFonts.setRegex(regex);

        // Document loading (required)
        WordprocessingMLPackage wordMLPackage = WordprocessingMLPackage.load(
                new File(args[0]));

        FieldUpdater updater = null;
        Mapper fontMapper = new IdentityPlusMapper();
        wordMLPackage.setFontMapper(fontMapper);
        PhysicalFont font
                = PhysicalFonts.get("Arial Unicode MS");

        // Config - step 1
        // FO exporter setup (required)
        // .. the FOSettings object
        FOSettings foSettings = new FOSettings(wordMLPackage);
        // Now you can inspect generated font settings in case of any issues
        System.out.println(XmlUtils.marshaltoString(foSettings.getFopConfig(), Context.getFopConfigContext()));
        // You can also alter that Fop config object if you wish
//        if (true) {
//            foSettings.setFoDumpFile(new java.io.File(inputfilepath + ".fo"));
//        }

        // Config - step 2
        // Get FopFactoryBuilder, then its standard FOP config stuff
        FopFactoryBuilder fopFactoryBuilder = FORendererApacheFOP.getFopFactoryBuilder(foSettings) ;
        // or specify your own resolver.
        // FopFactoryBuilder fopFactoryBuilder = FORendererApacheFOP.getFopFactoryBuilder(foSettings, new ClasspathResolverURIAdapter()) ;
        // Either way, defaultBaseURI can be set at property "docx4j.Convert.Out.fop.FopConfParser.defaultBaseURI"

        FopFactory fopFactory = fopFactoryBuilder.build();

        // Config - step 3
        FOUserAgent foUserAgent = FORendererApacheFOP.getFOUserAgent(foSettings, fopFactory);
        // configure foUserAgent as desired
        foUserAgent.setTitle("my title");

//	    foUserAgent.getRendererOptions().put("pdf-a-mode", "PDF/A-1b");

        // PDF/A-1a, PDF/A-2a and PDF/A-3a require accessibility to be enabled
        // see further https://stackoverflow.com/a/54587413/1031689
//	    foUserAgent.setAccessibility(true); // suppress "missing language information" messages from FOUserAgent .processEvent


        // Document format:
        // The default implementation of the FORenderer that uses Apache Fop will output
        // a PDF document if nothing is passed via
        // foSettings.setApacheFopMime(apacheFopMime)
        // apacheFopMime can be any of the output formats defined in org.apache.fop.apps.MimeConstants eg org.apache.fop.apps.MimeConstants.MIME_FOP_IF or
        // FOSettings.INTERNAL_FO_MIME if you want the fo document as the result.
        //foSettings.setApacheFopMime(FOSettings.INTERNAL_FO_MIME);

        // exporter writes to an OutputStream.
        String outputfilepath = args[0].replace(".docx", "_OUT_FontContent.pdf");

        OutputStream os = new java.io.FileOutputStream(outputfilepath);

        // Specify whether PDF export uses XSLT or not to create the FO
        // (XSLT takes longer, but is more complete).

        // Don't care what type of exporter you use
        Docx4J.toFO(foSettings, os, Docx4J.FLAG_EXPORT_PREFER_XSL);

        // Prefer the exporter, that uses a xsl transformation
        // Docx4J.toFO(foSettings, os, Docx4J.FLAG_EXPORT_PREFER_XSL);

        // Prefer the exporter, that doesn't use a xsl transformation (= uses a visitor)
        // .. faster, but not yet at feature parity
        // Docx4J.toFO(foSettings, os, Docx4J.FLAG_EXPORT_PREFER_NONXSL);

        System.out.println("Saved: " + outputfilepath);

        // Clean up, so any ObfuscatedFontPart temp files can be deleted
        if (wordMLPackage.getMainDocumentPart().getFontTablePart()!=null) {
            wordMLPackage.getMainDocumentPart().getFontTablePart().deleteEmbeddedFontTempFiles();
        }
        // This would also do it, via finalize() methods
        updater = null;
        foSettings = null;
        wordMLPackage = null;

        System.out.println("Conversion complete! Check output.pdf");


    }
}