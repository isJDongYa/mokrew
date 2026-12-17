// Optional integration test against an isolated, headless LibreOffice process.
// This is an external editor. It never reads or rewrites package XML.
import com.sun.star.beans.PropertyValue;
import com.sun.star.bridge.UnoUrlResolver;
import com.sun.star.chart.XChartDataArray;
import com.sun.star.chart.XChartDocument;
import com.sun.star.comp.helper.Bootstrap;
import com.sun.star.connection.NoConnectException;
import com.sun.star.document.MacroExecMode;
import com.sun.star.document.UpdateDocMode;
import com.sun.star.beans.XPropertySet;
import com.sun.star.drawing.XShape;
import com.sun.star.drawing.XDrawPagesSupplier;
import com.sun.star.drawing.XShapes;
import com.sun.star.frame.XComponentLoader;
import com.sun.star.frame.XDesktop;
import com.sun.star.frame.XStorable;
import com.sun.star.lang.XComponent;
import com.sun.star.uno.UnoRuntime;
import com.sun.star.uno.XComponentContext;
import java.nio.file.Path;
import java.util.Arrays;

public class PptxChartRoundtrip {
    private static <T> T require(Class<T> type, Object object) {
        T value = UnoRuntime.queryInterface(type, object);
        if (value == null) throw new IllegalStateException("Missing " + type.getSimpleName());
        return value;
    }

    private static PropertyValue option(String name, Object value) {
        PropertyValue property = new PropertyValue();
        property.Name = name;
        property.Value = value;
        return property;
    }

    private static XComponentContext connect(String address) throws Exception {
        var resolver = UnoUrlResolver.create(Bootstrap.createInitialComponentContext(null));
        for (int attempt = 0; ; attempt++) {
            try {
                return require(XComponentContext.class, resolver.resolve(address));
            } catch (NoConnectException error) {
                if (attempt >= 80) throw error;
                Thread.sleep(100);
            }
        }
    }

    private static XChartDataArray dataOf(XComponent doc) throws Exception {
        var pages = require(XDrawPagesSupplier.class, doc).getDrawPages();
        var shapes = require(XShapes.class, pages.getByIndex(1));
        for (int i = 0; i < shapes.getCount(); i++) {
            var shape = require(XShape.class, shapes.getByIndex(i));
            var attrs = require(XPropertySet.class, shape);
            if (!attrs.getPropertySetInfo().hasPropertyByName("Model")) continue;
            var chart = UnoRuntime.queryInterface(XChartDocument.class, attrs.getPropertyValue("Model"));
            if (chart != null) return require(XChartDataArray.class, chart.getData());
        }
        throw new IllegalStateException("Slide 2 has no native chart");
    }

    private static void check(XChartDataArray data, int expected) {
        double[][] values = data.getData();
        System.out.println(Arrays.deepToString(values));
        if (!Arrays.deepEquals(values, new double[][]{{137,40},{83,expected},{50,46}})) {
            throw new IllegalStateException("Data editor did not retain the expected native series");
        }
        if (!Arrays.equals(data.getColumnDescriptions(), new String[]{"QA readings", "Prior period"})) {
            throw new IllegalStateException("Unexpected chart series");
        }
    }

    private static void run(String[] args) throws Exception {
        var context = connect("uno:socket,host=127.0.0.1,port=" + Integer.parseInt(args[0])
                + ";urp;StarOffice.ComponentContext");
        Object desktop = context.getServiceManager().createInstanceWithContext("com.sun.star.frame.Desktop", context);
        try {
            var loader = require(XComponentLoader.class, desktop);
            String target = Path.of(args[2]).toUri().toASCIIString();
            for (int index = 1; index <= 2; index++) {
                XComponent doc = loader.loadComponentFromURL(Path.of(args[index]).toUri().toASCIIString(),
                    "_blank", 0, new PropertyValue[]{option("Hidden", true),
                    option("MacroExecutionMode", MacroExecMode.NEVER_EXECUTE),
                    option("UpdateDocMode", UpdateDocMode.NO_UPDATE)});
                if (doc == null) throw new IllegalStateException("Impress could not open V13");
                try {
                    var data = dataOf(doc);
                    check(data, index == 1 ? 35 : 67);
                    if (index == 2) continue;
                    double[][] values = data.getData();
                    values[1][1] = 67;
                    data.setData(values);
                    check(data, 67);
                    require(XStorable.class, doc).storeToURL(target, new PropertyValue[]{
                        option("FilterName", "Impress MS PowerPoint 2007 XML"), option("Overwrite", false)});
                } finally {
                    doc.dispose();
                }
            }
        } finally {
            require(XDesktop.class, desktop).terminate();
        }
    }

    public static void main(String[] args) {
        try {
            run(args);
            System.exit(0);
        } catch (Throwable failure) {
            failure.printStackTrace();
            System.exit(1);
        }
    }
}
