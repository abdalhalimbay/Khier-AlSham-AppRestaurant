import javax.imageio.ImageIO;
import javax.swing.*;
import javax.swing.table.DefaultTableModel;
import java.awt.*;
import java.awt.image.BufferedImage;
import java.io.*;
import java.net.HttpURLConnection;
import java.net.URL;
import java.nio.charset.StandardCharsets;
import java.security.MessageDigest;
import java.time.Duration;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/**
 * Restaurant Management System
 * - Menu (with approximate photos) + cart + order button
 * - A customer can place more than one order
 * - Each order has its own 10 minute preparation timer
 * - Notification when an order is placed and when it is ready
 * - Orders + customer names are saved to orders.xlsx
 * - Manager-only screen (login) to see full details and open the Excel file
 * - When an order is placed, an event switches the UI to the waiting queue
 *
 * No external libraries needed (the .xlsx file is written with java.util.zip).
 */
public class RestaurantApp {

    static final int PREP_SECONDS = 10 * 60;
    static final String PREPARING = "Preparing";
    static final String READY = "Ready";
    static final DateTimeFormatter FMT = DateTimeFormatter.ISO_LOCAL_DATE_TIME;
    static final File EXCEL_FILE = new File("orders.xlsx");

    // ------------------------------------------------------------------ Menu
    enum MenuItem {
        PIZZA("Pizza", 10, "Eq_it-na_pizza-margherita_sep2005_sml.jpg"),
        SHAWRMA("Shawrma", 12, "Shawarma_stand_in_central_Aleppo,_Syria.jpg"),
        RICE("Rice", 5, "Meshi_001.jpg"),
        FRIED_CHICKEN("Fried Chicken", 18, "Fried-Chicken-Set.jpg"),
        BBQ_CHICKEN("Barbique Chicken", 18, "Ayam_bakar_khas_Taliwang_2.JPG"),
        BOTATO("Botato", 5, "French_Fries.JPG"),
        ORIENTAL("Oriental Meals", 18, "Shish_Kebab.jpg");

        final String label;
        final double price;
        final String imageFile; // file name on Wikimedia Commons

        MenuItem(String label, double price, String imageFile) {
            this.label = label;
            this.price = price;
            this.imageFile = imageFile;
        }
    }

    // ----------------------------------------------------------------- Order
    static class Order {
        final int id;
        final String customer;
        final String items;
        final double total;
        final LocalDateTime orderedAt;
        String status;

        Order(int id, String customer, String items, double total, LocalDateTime orderedAt, String status) {
            this.id = id;
            this.customer = customer;
            this.items = items;
            this.total = total;
            this.orderedAt = orderedAt;
            this.status = status;
        }

        /** Remaining preparation time (each order has its own timer). */
        long remainingSeconds() {
            if (READY.equals(status)) return 0;
            long left = PREP_SECONDS - Duration.between(orderedAt, LocalDateTime.now()).getSeconds();
            return Math.max(0, left);
        }
    }

    /** Events fired by the order service. */
    interface OrderListener {
        void onOrderPlaced(Order order);

        default void onOrderReady(Order order) {
        }
    }

    // ------------------------------------------------------------- Manager auth
    /** Manager credentials are not stored in clear text: only a salted SHA-256 hash is kept. */
    static class ManagerAuth {
        private static final String SALT = "RestaurantApp-v1";
        private static final String HASH = "7c0b38cd51f9ef5785c4544e780d0b5f83d6b00030a6407055994207d18045db";
        private int failures = 0;
        private long lockedUntil = 0;

        static String hash(String user, String pass) {
            try {
                MessageDigest md = MessageDigest.getInstance("SHA-256");
                byte[] d = md.digest((SALT + ":" + user + ":" + pass).getBytes(StandardCharsets.UTF_8));
                StringBuilder sb = new StringBuilder();
                for (byte b : d) sb.append(String.format("%02x", b));
                return sb.toString();
            } catch (Exception e) {
                throw new IllegalStateException(e);
            }
        }

        /** Seconds the login is still locked after too many wrong attempts (0 = not locked). */
        long lockedSeconds() {
            return Math.max(0, (lockedUntil - System.currentTimeMillis() + 999) / 1000);
        }

        boolean login(String user, String pass) {
            if (lockedSeconds() > 0) return false;
            boolean ok = MessageDigest.isEqual(
                hash(user, pass).getBytes(StandardCharsets.UTF_8), HASH.getBytes(StandardCharsets.UTF_8));
            if (ok) {
                failures = 0;
            } else if (++failures >= 3) {
                failures = 0;
                lockedUntil = System.currentTimeMillis() + 30_000;
            }
            return ok;
        }
    }

    // ----------------------------------------------------------- Notifications
    static class Notifier {
        private static int active = 0;

        /** Small pop-up in the bottom-right corner of the screen + a beep. */
        static void notify(String title, String message) {
            if (GraphicsEnvironment.isHeadless()) {
                System.out.println("[NOTIFICATION] " + title + " - " + message);
                return;
            }
            Toolkit.getDefaultToolkit().beep();
            JWindow w = new JWindow();
            w.setAlwaysOnTop(true);
            JPanel p = new JPanel(new BorderLayout(4, 4));
            p.setBackground(new Color(40, 40, 40));
            p.setBorder(BorderFactory.createCompoundBorder(
                BorderFactory.createLineBorder(new Color(255, 170, 0), 2),
                BorderFactory.createEmptyBorder(8, 12, 8, 12)));
            JLabel t = new JLabel(title);
            t.setForeground(new Color(255, 170, 0));
            t.setFont(t.getFont().deriveFont(Font.BOLD, 14f));
            JLabel m = new JLabel("<html><body style='width:240px'>" + html(message) + "</body></html>");
            m.setForeground(Color.WHITE);
            p.add(t, BorderLayout.NORTH);
            p.add(m, BorderLayout.CENTER);
            w.setContentPane(p);
            w.pack();
            Rectangle b = GraphicsEnvironment.getLocalGraphicsEnvironment().getMaximumWindowBounds();
            int offset = active * (w.getHeight() + 8);
            w.setLocation(b.x + b.width - w.getWidth() - 16, b.y + b.height - w.getHeight() - 16 - offset);
            active++;
            w.setVisible(true);
            javax.swing.Timer timer = new javax.swing.Timer(5000, e -> {
                w.dispose();
                active = Math.max(0, active - 1);
            });
            timer.setRepeats(false);
            timer.start();
        }

        private static String html(String s) {
            return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;");
        }
    }

    // --------------------------------------------------------------- Images
    /** Loads an approximate photo of each meal from the internet (Wikimedia Commons) and caches it in ./images. */
    static class ImageLoader {
        static final int SIZE = 72;

        static ImageIcon placeholder(String label) {
            BufferedImage img = new BufferedImage(SIZE, SIZE, BufferedImage.TYPE_INT_RGB);
            Graphics2D g = img.createGraphics();
            g.setRenderingHint(RenderingHints.KEY_TEXT_ANTIALIASING, RenderingHints.VALUE_TEXT_ANTIALIAS_ON);
            g.setColor(new Color(235, 225, 205));
            g.fillRect(0, 0, SIZE, SIZE);
            g.setColor(new Color(120, 90, 40));
            g.setFont(new Font(Font.SANS_SERIF, Font.BOLD, 30));
            String ch = label.substring(0, 1);
            FontMetrics fm = g.getFontMetrics();
            g.drawString(ch, (SIZE - fm.stringWidth(ch)) / 2, (SIZE + fm.getAscent() - fm.getDescent()) / 2);
            g.dispose();
            return new ImageIcon(img);
        }

        static void load(MenuItem item, JLabel target) {
            target.setIcon(placeholder(item.label));
            new SwingWorker<BufferedImage, Void>() {
                @Override
                protected BufferedImage doInBackground() throws Exception {
                    File dir = new File("images");
                    File cache = new File(dir, item.name() + ".img");
                    BufferedImage img = cache.exists() ? ImageIO.read(cache) : null;
                    if (img == null) {
                        URL url = new URL("https://commons.wikimedia.org/wiki/Special:FilePath/"
                            + item.imageFile + "?width=240");
                        HttpURLConnection c = (HttpURLConnection) url.openConnection();
                        c.setRequestProperty("User-Agent", "RestaurantApp/1.0 (student project)");
                        c.setConnectTimeout(8000);
                        c.setReadTimeout(12000);
                        c.setInstanceFollowRedirects(true);
                        byte[] bytes;
                        try (InputStream in = c.getInputStream()) {
                            bytes = in.readAllBytes();
                        }
                        img = ImageIO.read(new ByteArrayInputStream(bytes));
                        if (img == null) throw new IOException("Not an image");
                        dir.mkdirs();
                        try (FileOutputStream out = new FileOutputStream(cache)) {
                            out.write(bytes);
                        }
                    }
                    return cover(img);
                }

                @Override
                protected void done() {
                    try {
                        target.setIcon(new ImageIcon(get()));
                    } catch (Exception ex) {
                        // offline or blocked: keep the placeholder
                    }
                }
            }.execute();
        }

        /** Scales and center-crops to a SIZE x SIZE square. */
        private static BufferedImage cover(BufferedImage src) {
            double scale = Math.max((double) SIZE / src.getWidth(), (double) SIZE / src.getHeight());
            int w = (int) Math.ceil(src.getWidth() * scale);
            int h = (int) Math.ceil(src.getHeight() * scale);
            BufferedImage out = new BufferedImage(SIZE, SIZE, BufferedImage.TYPE_INT_RGB);
            Graphics2D g = out.createGraphics();
            g.setRenderingHint(RenderingHints.KEY_INTERPOLATION, RenderingHints.VALUE_INTERPOLATION_BILINEAR);
            g.drawImage(src, (SIZE - w) / 2, (SIZE - h) / 2, w, h, null);
            g.dispose();
            return out;
        }
    }

    // ----------------------------------------------------------- Excel store
    static class ExcelStore {
        private final File file;
        static final String[] HEADERS = {"Order ID", "Customer", "Items", "Total ($)", "Ordered At", "Status"};

        ExcelStore(File file) {
            this.file = file;
        }

        File getFile() {
            return file;
        }

        void save(List<Order> orders) throws IOException {
            StringBuilder sb = new StringBuilder();
            sb.append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>")
              .append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">")
              .append("<cols>")
              .append("<col min=\"1\" max=\"1\" width=\"10\" customWidth=\"1\"/>")
              .append("<col min=\"2\" max=\"2\" width=\"22\" customWidth=\"1\"/>")
              .append("<col min=\"3\" max=\"3\" width=\"50\" customWidth=\"1\"/>")
              .append("<col min=\"4\" max=\"4\" width=\"12\" customWidth=\"1\"/>")
              .append("<col min=\"5\" max=\"5\" width=\"22\" customWidth=\"1\"/>")
              .append("<col min=\"6\" max=\"6\" width=\"12\" customWidth=\"1\"/>")
              .append("</cols><sheetData>");

            sb.append("<row r=\"1\">");
            for (int c = 0; c < HEADERS.length; c++) sb.append(strCell(c, 1, HEADERS[c]));
            sb.append("</row>");

            int r = 2;
            for (Order o : orders) {
                sb.append("<row r=\"").append(r).append("\">")
                  .append("<c r=\"A").append(r).append("\"><v>").append(o.id).append("</v></c>")
                  .append(strCell(1, r, o.customer))
                  .append(strCell(2, r, o.items))
                  .append("<c r=\"D").append(r).append("\"><v>")
                  .append(String.format(Locale.US, "%.2f", o.total)).append("</v></c>")
                  .append(strCell(4, r, o.orderedAt.format(FMT)))
                  .append(strCell(5, r, o.status))
                  .append("</row>");
                r++;
            }
            sb.append("</sheetData></worksheet>");

            try (ZipOutputStream zip = new ZipOutputStream(new FileOutputStream(file))) {
                put(zip, "[Content_Types].xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                    + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                    + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                    + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                    + "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
                    + "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
                    + "</Types>");
                put(zip, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                    + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>"
                    + "</Relationships>");
                put(zip, "xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                    + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
                    + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                    + "<sheets><sheet name=\"Orders\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
                put(zip, "xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                    + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
                    + "</Relationships>");
                put(zip, "xl/worksheets/sheet1.xml", sb.toString());
            }
        }

        /** Loads orders saved by a previous run, so timers and history survive a restart. */
        List<Order> load() {
            List<Order> result = new ArrayList<>();
            if (!file.exists()) return result;
            try (java.util.zip.ZipFile zf = new java.util.zip.ZipFile(file)) {
                ZipEntry e = zf.getEntry("xl/worksheets/sheet1.xml");
                if (e == null) return result;
                String xml = new String(zf.getInputStream(e).readAllBytes(), StandardCharsets.UTF_8);
                Matcher rowM = Pattern.compile("<row r=\"(\\d+)\">(.*?)</row>", Pattern.DOTALL).matcher(xml);
                Pattern cellP = Pattern.compile(
                    "<c r=\"([A-Z])\\d+\"[^>]*>(?:<is><t[^>]*>(.*?)</t></is>|<v>(.*?)</v>)</c>", Pattern.DOTALL);
                while (rowM.find()) {
                    if (Integer.parseInt(rowM.group(1)) == 1) continue; // header
                    String[] v = new String[6];
                    Matcher cm = cellP.matcher(rowM.group(2));
                    while (cm.find()) {
                        int col = cm.group(1).charAt(0) - 'A';
                        if (col < 6) v[col] = unescape(cm.group(2) != null ? cm.group(2) : cm.group(3));
                    }
                    try {
                        result.add(new Order(Integer.parseInt(v[0]), v[1], v[2], Double.parseDouble(v[3]),
                            LocalDateTime.parse(v[4], FMT), v[5]));
                    } catch (Exception ignored) {
                        // skip malformed rows
                    }
                }
            } catch (IOException ex) {
                System.err.println("Could not read existing Excel file: " + ex.getMessage());
            }
            return result;
        }

        private static String strCell(int col, int row, String text) {
            return "<c r=\"" + (char) ('A' + col) + row + "\" t=\"inlineStr\"><is><t xml:space=\"preserve\">"
                + escape(text) + "</t></is></c>";
        }

        private static void put(ZipOutputStream zip, String name, String content) throws IOException {
            zip.putNextEntry(new ZipEntry(name));
            zip.write(content.getBytes(StandardCharsets.UTF_8));
            zip.closeEntry();
        }

        private static String escape(String s) {
            return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\"", "&quot;");
        }

        private static String unescape(String s) {
            return s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", "\"").replace("&amp;", "&");
        }
    }

    // --------------------------------------------------------- Order service
    static class OrderService {
        private final List<Order> orders = new ArrayList<>();
        private final List<OrderListener> listeners = new ArrayList<>();
        private final ExcelStore store;
        private int nextId = 1;

        OrderService(ExcelStore store) {
            this.store = store;
            orders.addAll(store.load());
            boolean changed = false;
            for (Order o : orders) {
                nextId = Math.max(nextId, o.id + 1);
                // Orders whose 10 minutes ended while the app was closed: mark Ready silently
                if (PREPARING.equals(o.status) && o.remainingSeconds() == 0) {
                    o.status = READY;
                    changed = true;
                }
            }
            if (changed || !store.getFile().exists()) {
                try {
                    store.save(orders);
                } catch (IOException ex) {
                    System.err.println("Could not write Excel file: " + ex.getMessage());
                }
            }
        }

        void addListener(OrderListener l) {
            listeners.add(l);
        }

        List<Order> getOrders() {
            return orders;
        }

        ExcelStore getStore() {
            return store;
        }

        static double totalOf(Map<MenuItem, Integer> cart) {
            double t = 0;
            for (Map.Entry<MenuItem, Integer> e : cart.entrySet()) t += e.getKey().price * e.getValue();
            return t;
        }

        /** Creates the order, saves it to Excel, then fires the "order placed" event. */
        Order placeOrder(String customer, Map<MenuItem, Integer> cart) throws IOException {
            StringBuilder items = new StringBuilder();
            for (Map.Entry<MenuItem, Integer> e : cart.entrySet()) {
                if (items.length() > 0) items.append(", ");
                items.append(e.getValue()).append("x ").append(e.getKey().label);
            }
            Order order = new Order(nextId, customer, items.toString(), totalOf(cart),
                LocalDateTime.now().withNano(0), PREPARING);
            orders.add(order);
            try {
                store.save(orders);
            } catch (IOException ex) {
                orders.remove(order);
                throw ex;
            }
            nextId++;
            for (OrderListener l : listeners) l.onOrderPlaced(order);
            return order;
        }

        /** Called every second: moves orders whose 10 minutes are over to "Ready" and fires the event. */
        void refreshStatuses() {
            List<Order> nowReady = new ArrayList<>();
            for (Order o : orders) {
                if (PREPARING.equals(o.status) && o.remainingSeconds() == 0) {
                    o.status = READY;
                    nowReady.add(o);
                }
            }
            if (nowReady.isEmpty()) return;
            try {
                store.save(orders);
            } catch (IOException ex) {
                System.err.println("Could not update Excel file: " + ex.getMessage());
            }
            for (Order o : nowReady) for (OrderListener l : listeners) l.onOrderReady(o);
        }
    }

    // ------------------------------------------------------------------- UI
    static class MainFrame extends JFrame {
        private static final String CARD_MENU = "menu";
        private static final String CARD_QUEUE = "queue";
        private static final String CARD_MANAGER = "manager";

        private final OrderService service;
        private final ManagerAuth auth = new ManagerAuth();
        private final CardLayout cards = new CardLayout();
        private final JPanel root = new JPanel(cards);

        private final Map<MenuItem, Integer> cart = new LinkedHashMap<>();
        private final DefaultTableModel cartModel = new DefaultTableModel(
            new String[]{"Item", "Qty", "Price", "Subtotal"}, 0) {
            @Override
            public boolean isCellEditable(int r, int c) {
                return false;
            }
        };
        private final JTable cartTable = new JTable(cartModel);
        private final JLabel totalLabel = new JLabel("Total: $0.00");
        private final JTextField nameField = new JTextField(15);

        // Public waiting queue (no prices)
        private final DefaultTableModel queueModel = new DefaultTableModel(
            new String[]{"Order #", "Customer", "Items", "Time left", "Status"}, 0) {
            @Override
            public boolean isCellEditable(int r, int c) {
                return false;
            }
        };
        // Manager view (full details)
        private final DefaultTableModel managerModel = new DefaultTableModel(
            ExcelStore.HEADERS, 0) {
            @Override
            public boolean isCellEditable(int r, int c) {
                return false;
            }
        };
        private boolean managerLoggedIn = false;

        MainFrame(OrderService service) {
            super("Restaurant Management System");
            this.service = service;

            root.add(buildMenuPanel(), CARD_MENU);
            root.add(buildQueuePanel(), CARD_QUEUE);
            root.add(buildManagerPanel(), CARD_MANAGER);
            add(root);

            // Events: order placed -> notification + go to the waiting queue; order ready -> notification
            service.addListener(new OrderListener() {
                @Override
                public void onOrderPlaced(Order order) {
                    SwingUtilities.invokeLater(() -> {
                        refreshTables();
                        if (!managerLoggedIn) cards.show(root, CARD_QUEUE);
                        Notifier.notify("Order placed",
                            "Order #" + order.id + " for " + order.customer + " received. Ready in 10 minutes.");
                    });
                }

                @Override
                public void onOrderReady(Order order) {
                    SwingUtilities.invokeLater(() -> {
                        refreshTables();
                        Notifier.notify("Order ready!",
                            "Order #" + order.id + " (" + order.customer + ") is ready.");
                    });
                }
            });

            // Ticks every second, updating every order's own countdown
            new javax.swing.Timer(1000, e -> {
                service.refreshStatuses();
                refreshTables();
            }).start();

            setDefaultCloseOperation(EXIT_ON_CLOSE);
            setSize(980, 620);
            setLocationRelativeTo(null);
            refreshTables();
        }

        private JButton managerButton() {
            JButton b = new JButton("Manager");
            b.addActionListener(e -> managerLogin());
            return b;
        }

        private JPanel buildMenuPanel() {
            JPanel panel = new JPanel(new GridLayout(1, 2, 10, 0));
            panel.setBorder(BorderFactory.createEmptyBorder(10, 10, 10, 10));

            // Left: menu with photos
            JPanel menu = new JPanel();
            menu.setLayout(new BoxLayout(menu, BoxLayout.Y_AXIS));
            menu.setBorder(BorderFactory.createTitledBorder("Menu"));
            for (MenuItem item : MenuItem.values()) {
                JPanel row = new JPanel(new FlowLayout(FlowLayout.LEFT, 8, 2));
                JLabel pic = new JLabel();
                pic.setPreferredSize(new Dimension(ImageLoader.SIZE, ImageLoader.SIZE));
                ImageLoader.load(item, pic);
                JLabel lbl = new JLabel(String.format(Locale.US, "<html><b>%s</b><br>$%.0f</html>",
                    item.label, item.price));
                lbl.setPreferredSize(new Dimension(120, 40));
                JSpinner qty = new JSpinner(new SpinnerNumberModel(1, 1, 50, 1));
                JButton add = new JButton("Add to cart");
                add.addActionListener(e -> {
                    cart.merge(item, (Integer) qty.getValue(), Integer::sum);
                    qty.setValue(1);
                    refreshCart();
                });
                row.add(pic);
                row.add(lbl);
                row.add(qty);
                row.add(add);
                menu.add(row);
            }
            panel.add(menu);

            // Right: cart
            JPanel cartPanel = new JPanel(new BorderLayout(5, 5));
            cartPanel.setBorder(BorderFactory.createTitledBorder("Your cart"));
            cartPanel.add(new JScrollPane(cartTable), BorderLayout.CENTER);

            JButton remove = new JButton("Remove selected");
            remove.addActionListener(e -> {
                int row = cartTable.getSelectedRow();
                if (row >= 0) {
                    cart.remove(new ArrayList<>(cart.keySet()).get(row));
                    refreshCart();
                }
            });
            JButton clear = new JButton("Clear cart");
            clear.addActionListener(e -> {
                cart.clear();
                refreshCart();
            });
            JButton order = new JButton("Order");
            order.setFont(order.getFont().deriveFont(Font.BOLD, 15f));
            order.addActionListener(e -> placeOrder());

            JButton queueBtn = new JButton("Waiting queue");
            queueBtn.addActionListener(e -> cards.show(root, CARD_QUEUE));

            totalLabel.setFont(totalLabel.getFont().deriveFont(Font.BOLD, 16f));

            JPanel bottom = new JPanel(new GridLayout(4, 1, 5, 5));
            JPanel namePanel = new JPanel(new FlowLayout(FlowLayout.LEFT));
            namePanel.add(new JLabel("Customer name:"));
            namePanel.add(nameField);
            JPanel btns = new JPanel(new FlowLayout(FlowLayout.LEFT));
            btns.add(remove);
            btns.add(clear);
            btns.add(order);
            JPanel extra = new JPanel(new FlowLayout(FlowLayout.LEFT));
            extra.add(queueBtn);
            extra.add(managerButton());
            bottom.add(totalLabel);
            bottom.add(namePanel);
            bottom.add(btns);
            bottom.add(extra);
            cartPanel.add(bottom, BorderLayout.SOUTH);

            panel.add(cartPanel);
            return panel;
        }

        private JPanel buildQueuePanel() {
            JPanel panel = new JPanel(new BorderLayout(5, 5));
            panel.setBorder(BorderFactory.createEmptyBorder(10, 10, 10, 10));
            JLabel title = new JLabel("Waiting Queue", SwingConstants.CENTER);
            title.setFont(title.getFont().deriveFont(Font.BOLD, 20f));
            panel.add(title, BorderLayout.NORTH);

            JTable table = new JTable(queueModel);
            table.getColumnModel().getColumn(2).setPreferredWidth(300);
            panel.add(new JScrollPane(table), BorderLayout.CENTER);

            JButton newOrder = new JButton("New order");
            newOrder.addActionListener(e -> cards.show(root, CARD_MENU));
            JPanel south = new JPanel(new FlowLayout(FlowLayout.CENTER));
            south.add(newOrder);
            south.add(managerButton());
            panel.add(south, BorderLayout.SOUTH);
            return panel;
        }

        private JPanel buildManagerPanel() {
            JPanel panel = new JPanel(new BorderLayout(5, 5));
            panel.setBorder(BorderFactory.createEmptyBorder(10, 10, 10, 10));
            JLabel title = new JLabel("Manager - All orders", SwingConstants.CENTER);
            title.setFont(title.getFont().deriveFont(Font.BOLD, 20f));
            panel.add(title, BorderLayout.NORTH);

            JTable table = new JTable(managerModel);
            table.getColumnModel().getColumn(2).setPreferredWidth(300);
            panel.add(new JScrollPane(table), BorderLayout.CENTER);

            JButton open = new JButton("Open orders.xlsx");
            open.addActionListener(e -> {
                try {
                    Desktop.getDesktop().open(service.getStore().getFile().getAbsoluteFile());
                } catch (Exception ex) {
                    JOptionPane.showMessageDialog(this,
                        "Could not open the file automatically.\nIt is saved at:\n"
                            + service.getStore().getFile().getAbsolutePath());
                }
            });
            JButton logout = new JButton("Log out");
            logout.addActionListener(e -> {
                managerLoggedIn = false;
                cards.show(root, CARD_MENU);
            });
            JPanel south = new JPanel(new FlowLayout(FlowLayout.CENTER));
            south.add(open);
            south.add(logout);
            panel.add(south, BorderLayout.SOUTH);
            return panel;
        }

        private void managerLogin() {
            long locked = auth.lockedSeconds();
            if (locked > 0) {
                JOptionPane.showMessageDialog(this, "Too many failed attempts. Try again in " + locked + " s.");
                return;
            }
            JTextField user = new JTextField(12);
            JPasswordField pass = new JPasswordField(12);
            JPanel p = new JPanel(new GridLayout(2, 2, 5, 5));
            p.add(new JLabel("Username:"));
            p.add(user);
            p.add(new JLabel("Password:"));
            p.add(pass);
            int res = JOptionPane.showConfirmDialog(this, p, "Manager login",
                JOptionPane.OK_CANCEL_OPTION, JOptionPane.PLAIN_MESSAGE);
            if (res != JOptionPane.OK_OPTION) return;
            char[] pw = pass.getPassword();
            boolean ok = auth.login(user.getText().trim(), new String(pw));
            java.util.Arrays.fill(pw, '\0');
            if (ok) {
                managerLoggedIn = true;
                refreshTables();
                cards.show(root, CARD_MANAGER);
            } else {
                JOptionPane.showMessageDialog(this, "Wrong username or password.", "Access denied",
                    JOptionPane.ERROR_MESSAGE);
            }
        }

        private void placeOrder() {
            String name = nameField.getText().trim();
            if (name.isEmpty()) {
                JOptionPane.showMessageDialog(this, "Please enter the customer name.");
                return;
            }
            if (cart.isEmpty()) {
                JOptionPane.showMessageDialog(this, "Your cart is empty.");
                return;
            }
            try {
                service.placeOrder(name, new LinkedHashMap<>(cart));
                cart.clear();
                refreshCart();
            } catch (IOException ex) {
                JOptionPane.showMessageDialog(this,
                    "Could not save to orders.xlsx (is it open in Excel?)\n" + ex.getMessage(),
                    "Save error", JOptionPane.ERROR_MESSAGE);
            }
        }

        private void refreshCart() {
            cartModel.setRowCount(0);
            for (Map.Entry<MenuItem, Integer> e : cart.entrySet()) {
                cartModel.addRow(new Object[]{
                    e.getKey().label, e.getValue(),
                    String.format(Locale.US, "$%.2f", e.getKey().price),
                    String.format(Locale.US, "$%.2f", e.getKey().price * e.getValue())});
            }
            totalLabel.setText(String.format(Locale.US, "Total: $%.2f", OrderService.totalOf(cart)));
        }

        private void refreshTables() {
            queueModel.setRowCount(0);
            managerModel.setRowCount(0);
            for (Order o : service.getOrders()) {
                long s = o.remainingSeconds();
                queueModel.addRow(new Object[]{
                    o.id, o.customer, o.items,
                    String.format("%02d:%02d", s / 60, s % 60),
                    o.status});
                if (managerLoggedIn) {
                    managerModel.addRow(new Object[]{
                        o.id, o.customer, o.items,
                        String.format(Locale.US, "%.2f", o.total),
                        o.orderedAt.format(FMT), o.status});
                }
            }
        }
    }

    public static void main(String[] args) {
        SwingUtilities.invokeLater(() -> {
            OrderService service = new OrderService(new ExcelStore(EXCEL_FILE));
            new MainFrame(service).setVisible(true);
        });
    }
}
