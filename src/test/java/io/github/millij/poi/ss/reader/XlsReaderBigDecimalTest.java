package io.github.millij.poi.ss.reader;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.math.BigDecimal;
import java.util.List;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.junit.Assert;
import org.junit.Test;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import io.github.millij.poi.ss.model.annotations.SheetColumn;


/**
 * Reproduces empty-cell mapping for {@link java.math.BigDecimal} fields
 * (https://github.com/millij/poi-object-mapper/issues/26).
 */
public class XlsReaderBigDecimalTest {

    private static final Logger LOGGER = LoggerFactory.getLogger(XlsReaderBigDecimalTest.class);


    @Test
    public void test_read_xls_empty_bigdecimal_cell_is_null() throws Exception {
        final byte[] xlsBytes = createSampleWorkbook();

        final XlsReader reader = new XlsReader();
        final List<Account> rows = reader.read(Account.class, new ByteArrayInputStream(xlsBytes), 1);
        Assert.assertNotNull(rows);

        Account emptyAmount = null;
        Account populatedAmount = null;
        for (final Account row : rows) {
            LOGGER.info("test_read_xls_empty_bigdecimal_cell_is_null :: Output - {}", row);
            if ("foo".equals(row.getName())) {
                emptyAmount = row;
            } else if ("bar".equals(row.getName())) {
                populatedAmount = row;
            }
        }

        Assert.assertNotNull(emptyAmount);
        Assert.assertNull(emptyAmount.getAmount());

        Assert.assertNotNull(populatedAmount);
        Assert.assertEquals(new BigDecimal("12.34"), populatedAmount.getAmount());
    }


    // Helpers
    // ------------------------------------------------------------------------

    private static byte[] createSampleWorkbook() throws Exception {
        try (Workbook workbook = new HSSFWorkbook(); ByteArrayOutputStream out = new ByteArrayOutputStream()) {
            final Sheet sheet = workbook.createSheet("accounts");

            final Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("Name");
            header.createCell(1).setCellValue("Amount");

            final Row emptyAmountRow = sheet.createRow(1);
            emptyAmountRow.createCell(0).setCellValue("foo");
            emptyAmountRow.createCell(1).setCellValue("");

            final Row populatedAmountRow = sheet.createRow(2);
            populatedAmountRow.createCell(0).setCellValue("bar");
            populatedAmountRow.createCell(1).setCellValue("12.34");

            workbook.write(out);
            return out.toByteArray();
        }
    }


    // Test Bean
    // ------------------------------------------------------------------------

    public static class Account {

        @SheetColumn("Name")
        private String name;

        @SheetColumn("Amount")
        private BigDecimal amount;

        public Account() {
            // Default
        }

        public String getName() {
            return name;
        }

        public void setName(String name) {
            this.name = name;
        }

        public BigDecimal getAmount() {
            return amount;
        }

        public void setAmount(BigDecimal amount) {
            this.amount = amount;
        }

        @Override
        public String toString() {
            return "Account [name=" + name + ", amount=" + amount + "]";
        }

    }

}
