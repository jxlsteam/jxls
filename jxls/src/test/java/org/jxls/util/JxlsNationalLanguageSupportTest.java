package org.jxls.util;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.nio.charset.StandardCharsets;
import java.nio.file.FileSystems;
import java.nio.file.Files;
import java.nio.file.attribute.PosixFilePermission;
import java.util.EnumSet;
import java.util.Set;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

import org.junit.Assume;
import org.junit.Test;

public class JxlsNationalLanguageSupportTest {

    /** The temp template file can contain confidential data and must not be readable by other users. */
    @Test
    public void tempFileIsOnlyAccessibleByItsOwner() throws Exception {
        Assume.assumeTrue(FileSystems.getDefault().supportedFileAttributeViews().contains("posix"));
        JxlsNationalLanguageSupport nls = new JxlsNationalLanguageSupport() {
            @Override
            protected String translate(String name, String fallback) {
                return fallback;
            }
        };

        File temp = nls.process(new ByteArrayInputStream(createXlsx()));
        try {
            Set<PosixFilePermission> permissions = Files.getPosixFilePermissions(temp.toPath());
            assertEquals(EnumSet.of(PosixFilePermission.OWNER_READ, PosixFilePermission.OWNER_WRITE), permissions);
            assertTrue(temp.length() > 0);
        } finally {
            temp.delete();
        }
    }

    private byte[] createXlsx() throws Exception {
        ByteArrayOutputStream bos = new ByteArrayOutputStream();
        try (ZipOutputStream zip = new ZipOutputStream(bos)) {
            zip.putNextEntry(new ZipEntry("xl/worksheets/sheet1.xml"));
            zip.write("<t>R{greeting}</t>".getBytes(StandardCharsets.UTF_8));
            zip.closeEntry();
        }
        return bos.toByteArray();
    }
}
