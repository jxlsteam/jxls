package org.jxls.util;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertThrows;
import static org.junit.Assert.assertTrue;

import org.junit.Test;
import org.jxls.common.AreaRef;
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

    @Test
    public void validCellReferencesAreUnchanged() {
        assertEquals("A1", new CellRef("A1").getCellName());
        assertEquals("$A$1", new CellRef("$A$1").getCellName());
        assertEquals("XFD1048576", new CellRef("XFD1048576").getCellName());
        assertEquals("'My Sheet'!B2", new CellRef("'My Sheet'!B2").getCellName());
        assertTrue(new CellRef("a1").isValid());
    }

    @Test
    public void invalidColumnCharactersAreRejected() {
        // These used to be silently mapped to a different column (e.g. "A-1" -> "P1").
        assertThrows(IllegalArgumentException.class, () -> new CellRef("A-1"));
        assertThrows(IllegalArgumentException.class, () -> new CellRef("A_1"));
        assertThrows(IllegalArgumentException.class, () -> new CellRef("A.1"));
        assertThrows(IllegalArgumentException.class, () -> new AreaRef("A1:A-1"));
    }

    @Test
    public void outOfSheetBoundsAreRejected() {
        assertThrows(IllegalArgumentException.class, () -> new CellRef("A0"));
        assertThrows(IllegalArgumentException.class, () -> new CellRef("XFE1"));
        assertThrows(IllegalArgumentException.class, () -> new CellRef("A1048577"));
        assertThrows(IllegalArgumentException.class, () -> new CellRef("ZZZZZZZ1"));
    }
}
