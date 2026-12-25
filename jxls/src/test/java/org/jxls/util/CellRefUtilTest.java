package org.jxls.util;

import static org.junit.Assert.assertEquals;

import org.junit.Test;
import org.jxls.common.CellRef;

public class CellRefUtilTest {

    @Test
    public void sheetNameWithMoreDigitsThanAnInt() {
        assertEquals("AB20231231235959!B2", new CellRef("AB20231231235959", 1, 1).getCellName());
    }

    @Test
    public void sheetNameThatLooksLikeCellReference() {
        assertEquals("'AB65536'!B2", new CellRef("AB65536", 1, 1).getCellName());
        assertEquals("AB65537!B2", new CellRef("AB65537", 1, 1).getCellName());
        assertEquals("AB0!B2", new CellRef("AB0", 1, 1).getCellName());
    }
}
