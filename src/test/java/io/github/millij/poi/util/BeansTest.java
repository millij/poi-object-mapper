package io.github.millij.poi.util;

import java.math.BigDecimal;

import org.junit.Assert;
import org.junit.Test;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import io.github.millij.poi.ss.model.DateTimeType;


/**
 * Tests for {@link Beans} property conversion, including empty Excel cell values mapped to
 * {@link BigDecimal} (https://github.com/millij/poi-object-mapper/issues/26).
 */
public class BeansTest {

    private static final Logger LOGGER = LoggerFactory.getLogger(BeansTest.class);


    // Tests
    // ------------------------------------------------------------------------

    @Test
    public void test_setProperty_bigDecimal_empty_string_is_skipped() throws Exception {
        final AmountBean bean = new AmountBean();
        bean.setName("row-with-empty-amount");

        LOGGER.info("test_setProperty_bigDecimal_empty_string_is_skipped :: setting empty cell value");
        Beans.setProperty(bean, "amount", "", null, DateTimeType.NONE);

        Assert.assertNull(bean.getAmount());
        Assert.assertEquals("row-with-empty-amount", bean.getName());
    }

    @Test
    public void test_setProperty_bigDecimal_blank_string_is_skipped() throws Exception {
        final AmountBean bean = new AmountBean();

        Beans.setProperty(bean, "amount", "   ", null, DateTimeType.NONE);

        Assert.assertNull(bean.getAmount());
    }

    @Test
    public void test_setProperty_bigDecimal_null_is_skipped() throws Exception {
        final AmountBean bean = new AmountBean();

        Beans.setProperty(bean, "amount", null, null, DateTimeType.NONE);

        Assert.assertNull(bean.getAmount());
    }

    @Test
    public void test_setProperty_bigDecimal_non_empty_value_is_converted() throws Exception {
        final AmountBean bean = new AmountBean();

        Beans.setProperty(bean, "amount", "12.34", null, DateTimeType.NONE);

        Assert.assertEquals(new BigDecimal("12.34"), bean.getAmount());
    }

    @Test
    public void test_setProperty_bigDecimal_typed_empty_string_is_skipped() throws Exception {
        final AmountBean bean = new AmountBean();

        Beans.setProperty(bean, "amount", BigDecimal.class, "");

        Assert.assertNull(bean.getAmount());
    }

    @Test
    public void test_setProperty_bigDecimal_typed_non_empty_value_is_converted() throws Exception {
        final AmountBean bean = new AmountBean();

        Beans.setProperty(bean, "amount", BigDecimal.class, "99.50");

        Assert.assertEquals(new BigDecimal("99.50"), bean.getAmount());
    }

    @Test
    public void test_setProperty_string_blank_value_is_assigned() throws Exception {
        final AmountBean bean = new AmountBean();
        bean.setName("placeholder");

        Beans.setProperty(bean, "name", "   ", null, DateTimeType.NONE);

        Assert.assertEquals("   ", bean.getName());
    }

    @Test
    public void test_setProperty_string_empty_value_is_assigned() throws Exception {
        final AmountBean bean = new AmountBean();
        bean.setName("placeholder");

        Beans.setProperty(bean, "name", "", null, DateTimeType.NONE);

        Assert.assertEquals("", bean.getName());
    }

    @Test
    public void test_setProperty_string_typed_empty_value_is_assigned() throws Exception {
        final AmountBean bean = new AmountBean();
        bean.setName("placeholder");

        Beans.setProperty(bean, "name", String.class, "");

        Assert.assertEquals("", bean.getName());
    }


    // Test Bean
    // ------------------------------------------------------------------------

    public static class AmountBean {

        private String name;
        private BigDecimal amount;

        public AmountBean() {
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

    }

}
