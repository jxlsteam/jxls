package org.jxls.transform.poi;

import org.apache.poi.ss.usermodel.HeaderFooter;
import org.apache.poi.ss.usermodel.PageMargin;
import org.apache.poi.ss.usermodel.PrintSetup;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.PaneInformation;
import org.apache.poi.xssf.usermodel.XSSFHeaderFooterProperties;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jxls.builder.SheetCreator;

public class PoiSheetCreator implements SheetCreator {
    private boolean cloneSheet = true;
    
    /**
     * @return true: use cloneSheet(), false: use createSheet()
     */
    public boolean isCloneSheet() {
        return cloneSheet;
    }

    /**
     * @param cloneSheet true: use cloneSheet(), false: use createSheet()
     */
    public void setCloneSheet(boolean cloneSheet) {
        this.cloneSheet = cloneSheet;
    }

    @Override
    public Object createSheet(Object workbook, String sourceSheetName, String targetSheetName) {
        Sheet src;
        Sheet dest;
        if (cloneSheet && workbook instanceof XSSFWorkbook w) {
            src = w.getSheet(sourceSheetName);
            dest = w.cloneSheet(w.getSheetIndex(sourceSheetName), targetSheetName); // since JXLS 3.0
        } else if (workbook instanceof Workbook w) {
            src = w.getSheet(sourceSheetName);
            dest = w.createSheet(targetSheetName);
        } else {
            throw new IllegalArgumentException("Parameter workbook must be of type Workbook");
        }
        copySheetSetup(src, dest);
        copyPrintSetup(src, dest);
        return dest;
    }

    protected void copySheetSetup(Sheet src, Sheet dest) {
        int srcIndex = src.getWorkbook().getSheetIndex(src);
        String area = src.getWorkbook().getPrintArea(srcIndex);
        if (area != null) {
            int destIndex = dest.getWorkbook().getSheetIndex(dest);
            dest.getWorkbook().setPrintArea(destIndex, area.substring(area.indexOf("!") + 1));
        }
        dest.setAutobreaks(src.getAutobreaks());
        for (int i : src.getColumnBreaks()) {
            dest.setColumnBreak(i);
        }
        for (int i : src.getRowBreaks()) {
            dest.setRowBreak(i);
        }
        dest.setDefaultColumnWidth(src.getDefaultColumnWidth());
        dest.setDefaultRowHeight(src.getDefaultRowHeight());
        dest.setDefaultRowHeightInPoints(src.getDefaultRowHeightInPoints());
        dest.setDisplayGuts(src.getDisplayGuts());
        dest.setFitToPage(src.getFitToPage());
        dest.setForceFormulaRecalculation(src.getForceFormulaRecalculation());
        dest.setHorizontallyCenter(src.getHorizontallyCenter());
        dest.setMargin(PageMargin.LEFT, src.getMargin(PageMargin.LEFT));
        dest.setMargin(PageMargin.RIGHT, src.getMargin(PageMargin.RIGHT));
        dest.setMargin(PageMargin.TOP, src.getMargin(PageMargin.TOP));
        dest.setMargin(PageMargin.BOTTOM, src.getMargin(PageMargin.BOTTOM));
        dest.setMargin(PageMargin.HEADER, src.getMargin(PageMargin.HEADER));
        dest.setMargin(PageMargin.FOOTER, src.getMargin(PageMargin.FOOTER));
        dest.setPrintGridlines(src.isPrintGridlines());
        dest.setRowSumsBelow(src.getRowSumsBelow());
        dest.setRowSumsRight(src.getRowSumsRight());
        dest.setVerticallyCenter(src.getVerticallyCenter());
        dest.setDisplayFormulas(src.isDisplayFormulas());
        dest.setDisplayGridlines(src.isDisplayGridlines());
        dest.setDisplayZeros(src.isDisplayZeros());
        dest.setPrintGridlines(src.isPrintGridlines());
        dest.setDisplayRowColHeadings(src.isDisplayRowColHeadings());
        dest.setRightToLeft(src.isRightToLeft());
        dest.setRepeatingColumns(src.getRepeatingColumns());
        dest.setRepeatingRows(src.getRepeatingRows());
        copyFreezePane(src, dest);
        copyHeaderOrFooter(src.getHeader(), dest.getHeader());
        copyHeaderOrFooter(src.getFooter(), dest.getFooter());
        if (src instanceof XSSFSheet xs && dest instanceof XSSFSheet xd) {
            XSSFHeaderFooterProperties hfs = xs.getHeaderFooterProperties();
            XSSFHeaderFooterProperties hfd = xd.getHeaderFooterProperties();
            if (hfs.getDifferentOddEven()) {
                copyHeaderOrFooter(xs.getEvenHeader(), xd.getEvenHeader());
                copyHeaderOrFooter(xs.getEvenFooter(), xd.getEvenFooter());
                copyHeaderOrFooter(xs.getOddHeader(), xd.getOddHeader());
                copyHeaderOrFooter(xs.getOddFooter(), xd.getOddFooter());
            }
            hfd.setDifferentOddEven(hfs.getDifferentOddEven());
            hfd.setDifferentFirst(hfs.getDifferentFirst());
            hfd.setAlignWithMargins(hfs.getAlignWithMargins());
            hfd.setScaleWithDoc(hfs.getScaleWithDoc());
        }
        dest.setZoom(100);
    }
    
    /**
     * Issue 420: preserve the freeze pane state of the template sheet, e.g. for .xls
     * workbooks where the target sheet cannot be created using cloneSheet().
     */
    protected final void copyFreezePane(Sheet src, Sheet dest) {
        if (dest.getPaneInformation() != null) {
            // cloneSheet() has already copied the pane; don't overwrite it
            return;
        }
        PaneInformation pane = src.getPaneInformation();
        if (pane != null && pane.isFreezePane()) {
            // The split positions are the frozen column/row counts (xSplit/ySplit).
            // The left column and top row are the scrolled viewport position (topLeftCell).
            dest.createFreezePane(
                    pane.getVerticalSplitPosition(),
                    pane.getHorizontalSplitPosition(),
                    pane.getVerticalSplitLeftColumn(),
                    pane.getHorizontalSplitTopRow());
        }
    }

    protected final void copyHeaderOrFooter(HeaderFooter src, HeaderFooter dest) {
        dest.setLeft(src.getLeft());
        dest.setCenter(src.getCenter());
        dest.setRight(src.getRight());
    }
    
    protected void copyPrintSetup(Sheet src, Sheet dest) {
        PrintSetup srcPrintSetup = src.getPrintSetup();
        PrintSetup destPrintSetup = dest.getPrintSetup();
        destPrintSetup.setCopies(srcPrintSetup.getCopies());
        destPrintSetup.setDraft(srcPrintSetup.getDraft());
        destPrintSetup.setFitHeight(srcPrintSetup.getFitHeight());
        destPrintSetup.setFitWidth(srcPrintSetup.getFitWidth());
        destPrintSetup.setFooterMargin(srcPrintSetup.getFooterMargin());
        destPrintSetup.setHeaderMargin(srcPrintSetup.getHeaderMargin());
        destPrintSetup.setHResolution(srcPrintSetup.getHResolution());
        destPrintSetup.setLandscape(srcPrintSetup.getLandscape());
        destPrintSetup.setLeftToRight(srcPrintSetup.getLeftToRight());
        destPrintSetup.setNoColor(srcPrintSetup.getNoColor());
        destPrintSetup.setNoOrientation(srcPrintSetup.getNoOrientation());
        destPrintSetup.setNotes(srcPrintSetup.getNotes());
        destPrintSetup.setPageStart(srcPrintSetup.getPageStart());
        destPrintSetup.setPaperSize(srcPrintSetup.getPaperSize());
        destPrintSetup.setScale(srcPrintSetup.getScale());
        destPrintSetup.setUsePage(srcPrintSetup.getUsePage());
        destPrintSetup.setValidSettings(srcPrintSetup.getValidSettings());
        destPrintSetup.setVResolution(srcPrintSetup.getVResolution());
    }
}
