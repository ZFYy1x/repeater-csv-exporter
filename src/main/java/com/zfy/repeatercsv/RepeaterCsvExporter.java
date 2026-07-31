package com.zfy.repeatercsv;

import burp.api.montoya.BurpExtension;
import burp.api.montoya.MontoyaApi;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import javax.swing.JButton;
import javax.swing.JCheckBox;
import javax.swing.JLabel;
import javax.swing.JSpinner;
import javax.swing.JTextField;
import javax.swing.SpinnerNumberModel;
import javax.swing.JFileChooser;
import javax.swing.JPanel;
import javax.swing.JScrollPane;
import javax.swing.JSplitPane;
import javax.swing.JTable;
import javax.swing.JTabbedPane;
import javax.swing.JTextArea;
import javax.swing.SwingUtilities;
import javax.swing.table.DefaultTableModel;
import javax.swing.text.JTextComponent;
import java.awt.BorderLayout;
import java.awt.Component;
import java.awt.Container;
import java.awt.FlowLayout;
import java.awt.Window;
import java.io.File;
import java.io.FileOutputStream;
import java.lang.reflect.Method;
import java.lang.reflect.Modifier;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.HashSet;
import java.util.IdentityHashMap;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Locale;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

public class RepeaterCsvExporter implements BurpExtension {
    private MontoyaApi api;
    private DefaultTableModel tableModel;
    private JTextArea logArea;
    private JButton scanButton;
    private JButton exportExcelButton;
    private JCheckBox smartGroupingCheckBox;
    private JTextField ungroupedNameField;
    private JSpinner waitMsSpinner;

    private final List<EndpointRow> rows = new ArrayList<>();

    private static final int EXCEL_CELL_SAFE_LIMIT = 32000;

    private static final Pattern REQUEST_LINE_PATTERN = Pattern.compile(
            "(?m)^\\s*(GET|POST|PUT|DELETE|PATCH|HEAD|OPTIONS|TRACE|CONNECT)\\s+(\\S+)\\s+HTTP/(?:1\\.0|1\\.1|2|3)\\b"
    );

    private static final Pattern RESPONSE_LINE_PATTERN = Pattern.compile(
            "(?m)^\\s*HTTP/(?:1\\.0|1\\.1|2|3)\\s+(\\d{3})\\b.*$"
    );

    private static final Pattern HEADER_PATTERN = Pattern.compile("(?m)^([^:\\r\\n]+):\\s*(.*)$");

    private static final Set<String> INTERNAL_TAB_NAMES = new HashSet<>(Arrays.asList(
            "request", "response", "pretty", "raw", "hex", "render",
            "params", "headers", "cookies", "inspector", "notes",
            "search", "issues", "message", "messages",
            "请求", "响应", "美化", "原始", "十六进制", "页面渲染",
            "参数", "头", "标头", "cookie", "cookies", "检查器", "备注", "搜索", "问题", "消息",
            "burp ai", "secretfilter"
    ));

    @Override
    public void initialize(MontoyaApi api) {
        this.api = api;
        api.extension().setName("Repeater CSV Exporter v9 General");

        SwingUtilities.invokeLater(() -> {
            JPanel panel = buildPanel();
            api.userInterface().registerSuiteTab("Repeater CSV Exporter", panel);
            log("插件 v9 通用版已加载。默认只扫描 Repeater；智能分组可开关，未分组名称和刷新等待时间可配置。");
        });
    }

    private JPanel buildPanel() {
        JPanel root = new JPanel(new BorderLayout(8, 8));
        JPanel top = new JPanel(new FlowLayout(FlowLayout.LEFT));

        JButton diagnoseButton = new JButton("0. 主 Pane 诊断");
        scanButton = new JButton("1. 扫描 Repeater 主标签");
        exportExcelButton = new JButton("2. 导出 Excel");
        JButton clearButton = new JButton("清空结果");

        diagnoseButton.addActionListener(e -> diagnoseMainPane());
        scanButton.addActionListener(e -> scanMainPaneAsync());
        exportExcelButton.addActionListener(e -> exportExcel());
        clearButton.addActionListener(e -> clearRows());

        smartGroupingCheckBox = new JCheckBox("启用智能分组", true);
        ungroupedNameField = new JTextField("未分组", 8);
        waitMsSpinner = new JSpinner(new SpinnerNumberModel(320, 50, 5000, 50));

        top.add(diagnoseButton);
        top.add(scanButton);
        top.add(exportExcelButton);
        top.add(clearButton);
        top.add(smartGroupingCheckBox);
        top.add(new JLabel("未分组名称:"));
        top.add(ungroupedNameField);
        top.add(new JLabel("标签刷新等待(ms):"));
        top.add(waitMsSpinner);

        tableModel = new DefaultTableModel(
                new String[]{
                        "index",
                        "first_menu",
                        "trigger_path",
                        "url",
                        "host",
                        "path",
                        "status_code",
                        "response_line",
                        "request_raw",
                        "response_raw",
                        "request_truncated",
                        "response_truncated"
                },
                0
        ) {
            @Override
            public boolean isCellEditable(int row, int column) {
                return false;
            }
        };

        JTable table = new JTable(tableModel);
        table.setAutoResizeMode(JTable.AUTO_RESIZE_OFF);

        logArea = new JTextArea(12, 150);
        logArea.setEditable(false);
        logArea.setLineWrap(true);

        JSplitPane splitPane = new JSplitPane(
                JSplitPane.VERTICAL_SPLIT,
                new JScrollPane(table),
                new JScrollPane(logArea)
        );
        splitPane.setResizeWeight(0.72);

        root.add(top, BorderLayout.NORTH);
        root.add(splitPane, BorderLayout.CENTER);
        return root;
    }

    private void diagnoseMainPane() {
        log("========== 主 Pane 诊断开始 ==========");
        List<RepeaterRoot> roots = findRepeaterRoots(true);
        log("命中 Repeater Root 数量：" + roots.size());
        log("");

        log("--- 所有 JTabbedPane 列表（含 tab 标题）---");
        int totalPanes = 0;
        for (Window window : Window.getWindows()) {
            if (!window.isShowing()) continue;
            List<JTabbedPane> allPanes = findComponents(window, JTabbedPane.class, Collections.newSetFromMap(new IdentityHashMap<>()));
            for (JTabbedPane pane : allPanes) {
                int tc = safeTabCount(pane);
                if (tc == 0) continue;
                totalPanes++;
                StringBuilder sb = new StringBuilder();
                sb.append("  Pane#").append(totalPanes)
                  .append(" [").append(pane.getClass().getName()).append("]")
                  .append(" tabCount=").append(tc)
                  .append(" selected=").append(safeSelectedIndex(pane))
                  .append(" tabs:");
                int limit = Math.min(tc, 80);
                for (int j = 0; j < limit; j++) {
                    if (j > 0) sb.append(" | ");
                    sb.append(j).append("=").append(safeTabTitle(pane, j));
                }
                if (tc > limit) sb.append(" | ...");
                log(sb.toString());
            }
        }
        log("共发现 " + totalPanes + " 个非空 JTabbedPane");
        log("");

        for (int r = 0; r < roots.size(); r++) {
            RepeaterRoot root = roots.get(r);
            log("Root[" + r + "] tabTitle=" + root.tabTitle + ", componentClass=" + root.component.getClass().getName());

            List<JTabbedPane> panes = findComponents(root.component, JTabbedPane.class, Collections.newSetFromMap(new IdentityHashMap<>()));
            log("  Repeater 内部 JTabbedPane 数量：" + panes.size());

            for (int i = 0; i < panes.size(); i++) {
                JTabbedPane pane = panes.get(i);
                int tabCount = safeTabCount(pane);
                int businessCount = countPotentialBusinessTitles(pane);

                StringBuilder sb = new StringBuilder();
                sb.append("  Pane[").append(i)
                        .append("] selected=").append(safeSelectedIndex(pane))
                        .append(" tabCount=").append(tabCount)
                        .append(" potentialBusinessTitleCount=").append(businessCount)
                        .append(" tabs=");

                int limit = Math.min(tabCount, 160);
                for (int j = 0; j < limit; j++) {
                    if (j > 0) {
                        sb.append(" | ");
                    }
                    sb.append(j).append(":").append(cleanTitle(safeTabTitle(pane, j)));
                }
                if (tabCount > limit) {
                    sb.append(" | ...");
                }
                log(sb.toString());
            }

            JTabbedPane mainPane = findMainBusinessPane(root.component);
            if (mainPane != null) {
                log("  选中的 Repeater 主 Pane：tabCount=" + safeTabCount(mainPane)
                        + ", selected=" + safeSelectedIndex(mainPane));
            } else {
                log("  没找到 Repeater 主 Pane。");
            }
        }

        log("========== 主 Pane 诊断结束 ==========");
    }

    private void clearRows() {
        rows.clear();
        tableModel.setRowCount(0);
        log("已清空当前扫描结果。");
    }

    private void scanMainPaneAsync() {
        clearRows();
        scanButton.setEnabled(false);
        exportExcelButton.setEnabled(false);

        Thread worker = new Thread(() -> {
            try {
                scanMainPane();
            } finally {
                SwingUtilities.invokeLater(() -> {
                    scanButton.setEnabled(true);
                    exportExcelButton.setEnabled(true);
                });
            }
        }, "repeater-csv-exporter-v9-scan");
        worker.setDaemon(true);
        worker.start();
    }

    private void scanMainPane() {
        List<RepeaterRoot> roots = findRepeaterRoots(true);

        if (roots.isEmpty()) {
            log("没有找到 Repeater 顶层组件。请先打开 Burp 的 Repeater 页面。");
            return;
        }

        LinkedHashSet<String> seen = new LinkedHashSet<>();

        boolean smartGroupingEnabled = callOnEdt(() -> smartGroupingCheckBox != null && smartGroupingCheckBox.isSelected(), true);
        String ungroupedLabel = callOnEdt(() -> ungroupedNameField == null ? "未分组" : ungroupedNameField.getText(), "未分组");
        if (ungroupedLabel == null || ungroupedLabel.trim().isEmpty()) {
            ungroupedLabel = "未分组";
        }
        int waitMs = callOnEdt(() -> waitMsSpinner == null ? 320 : ((Number) waitMsSpinner.getValue()).intValue(), 320);

        log("通用扫描设置：智能分组=" + smartGroupingEnabled
                + "，未分组名称=" + ungroupedLabel
                + "，标签刷新等待=" + waitMs + "ms");

        for (int r = 0; r < roots.size(); r++) {
            RepeaterRoot root = roots.get(r);
            JTabbedPane mainPane = findMainBusinessPane(root.component);

            if (mainPane == null) {
                log("Root[" + r + "] 没找到主标签 Pane。");
                continue;
            }

            int tabCount = safeTabCount(mainPane);
            int oldIndex = safeSelectedIndex(mainPane);
            log("开始扫描 Repeater 主 Pane：tabCount=" + tabCount + "，selected=" + oldIndex);

            String currentFirstMenu = "";
            int exportedCountBefore = rows.size();

            for (int i = 0; i < tabCount; i++) {
                final int idx = i;
                String title = cleanTitle(safeTabTitle(mainPane, idx));

                if (shouldSkipTitleCompletely(title)) {
                    log("跳过内部标签 index=" + i + " title=" + title);
                    continue;
                }

                callOnEdtVoid(() -> {
                    try {
                        mainPane.setSelectedIndex(idx);
                    } catch (Exception ignored) {
                    }
                });

                // 给 Burp 时间刷新当前 Repeater tab 的请求/响应编辑器。
                sleepQuietly(waitMs);

                Component currentTabComponent = callOnEdt(() -> mainPane.getComponentAt(idx), null);

                String requestText = findBestHttpRequestText(currentTabComponent);
                String responseText = findBestHttpResponseOrBodyText(currentTabComponent, requestText);

                // 先看有没有请求。有请求就导出，哪怕标题是 14 这种纯数字。
                if (requestText != null) {
                    String firstMenu;
                    if (smartGroupingEnabled) {
                        firstMenu = currentFirstMenu == null || currentFirstMenu.trim().isEmpty()
                                ? ungroupedLabel
                                : currentFirstMenu.trim();
                    } else {
                        firstMenu = ungroupedLabel;
                    }

                    String triggerPath = title == null || title.trim().isEmpty()
                            ? "未命名-" + i
                            : title.trim();

                    EndpointRow row = parseEndpoint(i, firstMenu, triggerPath, requestText, responseText);

                    if (row.method.length() == 0 || row.host.length() == 0 || row.path.length() == 0) {
                        log("发现请求但解析不完整，跳过：index=" + i + " title=" + title);
                        continue;
                    }

                    String key = row.index + "\u0001"
                            + row.firstMenu + "\u0001"
                            + row.triggerPath + "\u0001"
                            + row.method + "\u0001"
                            + row.host + "\u0001"
                            + row.path + "\u0001"
                            + row.requestLine;

                    if (!seen.contains(key)) {
                        seen.add(key);
                        rows.add(row);
                        log("提取成功：index=" + i
                                + " first_menu=" + row.firstMenu
                                + " trigger_path=" + row.triggerPath
                                + " url=" + row.url
                                + " response_len=" + lengthOf(row.responseRaw));
                    }
                    continue;
                }

                // 没有请求的标签才可能是分组/一级菜单。
                if (smartGroupingEnabled && shouldTreatAsGroupTitle(title)) {
                    currentFirstMenu = title;
                    log("识别为一级菜单/分组：index=" + i + " first_menu=" + currentFirstMenu);
                } else {
                    if (smartGroupingEnabled) {
                        log("无请求且不作为分组：index=" + i + " title=" + title);
                    } else {
                        log("无请求，智能分组关闭，忽略标签：index=" + i + " title=" + title);
                    }
                }
            }

            if (oldIndex >= 0 && oldIndex < tabCount) {
                final int restore = oldIndex;
                callOnEdtVoid(() -> {
                    try {
                        mainPane.setSelectedIndex(restore);
                    } catch (Exception ignored) {
                    }
                });
            }

            log("Root[" + r + "] 扫描结束，新增接口数：" + (rows.size() - exportedCountBefore));
        }

        SwingUtilities.invokeLater(() -> {
            tableModel.setRowCount(0);
            for (EndpointRow row : rows) {
                tableModel.addRow(new Object[]{
                        row.index,
                        row.firstMenu,
                        row.triggerPath,
                        row.url,
                        row.host,
                        row.path,
                        row.statusCode,
                        row.responseLine,
                        previewText(row.requestRaw),
                        previewText(row.responseRaw),
                        row.requestRaw != null && row.requestRaw.length() > EXCEL_CELL_SAFE_LIMIT ? "true" : "false",
                        row.responseRaw != null && row.responseRaw.length() > EXCEL_CELL_SAFE_LIMIT ? "true" : "false"
                });
            }
        });

        log("全部扫描完成，提取接口数：" + rows.size());
        if (rows.isEmpty()) {
            log("结果为 0。请点「0. 主 Pane 诊断」并把日志发我。");
        }
    }

    private JTabbedPane findMainBusinessPane(Component repeaterRoot) {
        List<JTabbedPane> panes = findComponents(repeaterRoot, JTabbedPane.class, Collections.newSetFromMap(new IdentityHashMap<>()));

        JTabbedPane best = null;
        int bestScore = -1;

        for (JTabbedPane pane : panes) {
            int tabCount = safeTabCount(pane);
            int titleCount = countPotentialBusinessTitles(pane);

            int score = tabCount * 10 + titleCount * 20;
            if (tabCount < 8) {
                score -= 1000;
            }

            if (score > bestScore) {
                bestScore = score;
                best = pane;
            }
        }

        return best;
    }

    private int countPotentialBusinessTitles(JTabbedPane pane) {
        int count = 0;
        int tabCount = safeTabCount(pane);

        for (int i = 0; i < tabCount; i++) {
            String title = cleanTitle(safeTabTitle(pane, i));
            if (!shouldSkipTitleCompletely(title)) {
                count++;
            }
        }

        return count;
    }

    private String findBestHttpRequestText(Component component) {
        if (component == null) {
            return null;
        }

        List<String> texts = collectTexts(component);
        String bestRequest = null;
        int bestScore = 0;

        for (String text : texts) {
            String request = extractHttpRequestBlock(text);
            if (request == null) {
                continue;
            }

            int score = request.length();
            if (score > bestScore) {
                bestScore = score;
                bestRequest = request;
            }
        }

        return bestRequest;
    }

    private String findBestHttpResponseOrBodyText(Component component, String requestText) {
        if (component == null) {
            return "";
        }

        List<String> texts = collectTexts(component);

        // 优先找带 HTTP/1.1 200 OK 这种响应行的完整响应。
        String bestResponse = null;
        int bestResponseScore = 0;

        for (String text : texts) {
            String response = extractHttpResponseBlock(text);
            if (response == null) {
                continue;
            }

            int score = response.length();
            if (score > bestResponseScore) {
                bestResponseScore = score;
                bestResponse = response;
            }
        }

        if (bestResponse != null) {
            return bestResponse;
        }

        // 如果响应窗口当前在“美化”模式，可能只有 JSON/XML/HTML body，没有 HTTP 状态行。
        // 这里选择最大的非请求文本作为 response_raw。
        String requestNorm = normalizeForCompare(requestText);
        String bestBody = "";
        int bestBodyScore = 0;

        for (String text : texts) {
            if (text == null) {
                continue;
            }

            String normalized = text.replace("\r\n", "\n").replace('\r', '\n').trim();
            if (normalized.length() < 30) {
                continue;
            }

            if (REQUEST_LINE_PATTERN.matcher(normalized).find()) {
                continue;
            }

            String compare = normalizeForCompare(normalized);
            if (compare.length() == 0 || compare.equals(requestNorm)) {
                continue;
            }

            String lower = normalized.toLowerCase(Locale.ROOT);
            if (INTERNAL_TAB_NAMES.contains(lower)) {
                continue;
            }

            int score = normalized.length();
            if (looksLikeResponseBody(normalized)) {
                score += 5000;
            }

            if (score > bestBodyScore) {
                bestBodyScore = score;
                bestBody = normalized;
            }
        }

        return bestBody == null ? "" : bestBody;
    }

    private boolean looksLikeResponseBody(String s) {
        String trimmed = s.trim();
        if (trimmed.startsWith("{") || trimmed.startsWith("[") || trimmed.startsWith("<!DOCTYPE") || trimmed.startsWith("<html") || trimmed.startsWith("<?xml")) {
            return true;
        }

        String lower = trimmed.toLowerCase(Locale.ROOT);
        return lower.contains("\"code\"")
                || lower.contains("\"data\"")
                || lower.contains("\"success\"")
                || lower.contains("\"message\"")
                || lower.contains("application/json")
                || lower.contains("<body")
                || lower.contains("<xml");
    }

    private EndpointRow parseEndpoint(int index, String firstMenu, String triggerPath, String requestText, String responseText) {
        RequestMeta requestMeta = parseRequestMeta(requestText);
        ResponseMeta responseMeta = parseResponseMeta(responseText);

        String url = "";
        if (requestMeta.requestTarget.startsWith("http://") || requestMeta.requestTarget.startsWith("https://")) {
            url = requestMeta.requestTarget;
        } else if (requestMeta.host.length() > 0 && requestMeta.path.length() > 0) {
            url = "https://" + requestMeta.host + requestMeta.path;
        }

        return new EndpointRow(
                index,
                firstMenu == null ? "" : firstMenu,
                triggerPath == null ? "" : triggerPath,
                url,
                requestMeta.method,
                requestMeta.host,
                requestMeta.path,
                responseMeta.statusCode,
                requestMeta.requestLine,
                responseMeta.responseLine,
                requestMeta.contentType,
                responseMeta.contentType,
                requestText == null ? "" : requestText,
                responseText == null ? "" : responseText
        );
    }

    private RequestMeta parseRequestMeta(String requestText) {
        String normalized = requestText == null ? "" : requestText.replace("\r\n", "\n").replace('\r', '\n').trim();
        String[] lines = normalized.split("\\n", -1);

        String requestLine = lines.length > 0 ? lines[0].trim() : "";
        Matcher requestLineMatcher = REQUEST_LINE_PATTERN.matcher(requestLine);

        String method = "";
        String requestTarget = "";
        if (requestLineMatcher.find()) {
            method = requestLineMatcher.group(1).trim();
            requestTarget = requestLineMatcher.group(2).trim();
        }

        String host = "";
        String contentType = "";

        for (int i = 1; i < lines.length; i++) {
            String line = lines[i];
            if (line == null) {
                continue;
            }

            String trimmed = line.trim();
            if (trimmed.length() == 0) {
                break;
            }

            Matcher hm = HEADER_PATTERN.matcher(trimmed);
            if (hm.find()) {
                String headerName = hm.group(1).trim();
                String headerValue = hm.group(2).trim();

                if ("host".equalsIgnoreCase(headerName)) {
                    host = headerValue;
                } else if ("content-type".equalsIgnoreCase(headerName)) {
                    contentType = headerValue;
                }
            }
        }

        String path;
        if (requestTarget.startsWith("http://") || requestTarget.startsWith("https://")) {
            host = host.length() == 0 ? extractHostFromAbsoluteUrl(requestTarget) : host;
            path = extractPathFromAbsoluteUrl(requestTarget);
        } else {
            path = requestTarget;
        }

        return new RequestMeta(method, requestTarget, host, path, requestLine, contentType);
    }

    private ResponseMeta parseResponseMeta(String responseText) {
        String normalized = responseText == null ? "" : responseText.replace("\r\n", "\n").replace('\r', '\n').trim();
        if (normalized.length() == 0) {
            return new ResponseMeta("", "", "");
        }

        String[] lines = normalized.split("\\n", -1);
        String responseLine = "";
        String statusCode = "";
        String contentType = "";

        if (lines.length > 0) {
            String firstLine = lines[0].trim();
            Matcher m = RESPONSE_LINE_PATTERN.matcher(firstLine);
            if (m.find()) {
                responseLine = firstLine;
                statusCode = m.group(1);
            }
        }

        if (responseLine.length() > 0) {
            for (int i = 1; i < lines.length; i++) {
                String line = lines[i];
                if (line == null) {
                    continue;
                }

                String trimmed = line.trim();
                if (trimmed.length() == 0) {
                    break;
                }

                Matcher hm = HEADER_PATTERN.matcher(trimmed);
                if (hm.find()) {
                    String headerName = hm.group(1).trim();
                    String headerValue = hm.group(2).trim();

                    if ("content-type".equalsIgnoreCase(headerName)) {
                        contentType = headerValue;
                    }
                }
            }
        }

        return new ResponseMeta(statusCode, responseLine, contentType);
    }

    private List<RepeaterRoot> findRepeaterRoots(boolean selectRepeaterTab) {
        List<RepeaterRoot> result = new ArrayList<>();
        Set<Component> seenPanes = Collections.newSetFromMap(new IdentityHashMap<>());

        for (Window window : Window.getWindows()) {
            if (!window.isShowing()) {
                continue;
            }

            // 先扫描当前 Window 内所有 JTabbedPane，找出嵌套的 Repeater 请求列表 pane
            List<JTabbedPane> allPanesInWindow = findComponents(window, JTabbedPane.class, Collections.newSetFromMap(new IdentityHashMap<>()));
            JTabbedPane nestedRepeaterPane = null;
            int nestedRepeaterTabCount = 0;

            for (JTabbedPane pane : allPanesInWindow) {
                if (seenPanes.contains(pane)) {
                    continue;
                }
                int tc = safeTabCount(pane);
                if (tc >= 3 && pane.getClass().getName().startsWith("burp.")) {
                    if (tc > nestedRepeaterTabCount) {
                        nestedRepeaterTabCount = tc;
                        nestedRepeaterPane = pane;
                    }
                }
            }

            // 如果找到嵌套的 Repeater 请求列表，直接用它
            if (nestedRepeaterPane != null) {
                seenPanes.add(nestedRepeaterPane);
                result.add(new RepeaterRoot("重发器", nestedRepeaterPane));
                log("命中 Repeater Tab：重发器（嵌套 pane, tabCount=" + nestedRepeaterTabCount + ", class=" + nestedRepeaterPane.getClass().getName() + ")");
                continue;
            }

            // Fallback: 用原有逻辑匹配顶层 tab 名
            for (JTabbedPane pane : allPanesInWindow) {
                if (seenPanes.contains(pane)) {
                    continue;
                }
                seenPanes.add(pane);

                int tabCount = safeTabCount(pane);
                for (int i = 0; i < tabCount; i++) {
                    String title = cleanTitle(safeTabTitle(pane, i));

                    if (!isRepeaterToolTitle(title)) {
                        continue;
                    }

                    final int idx = i;
                    if (selectRepeaterTab) {
                        callOnEdtVoid(() -> {
                            try {
                                pane.setSelectedIndex(idx);
                            } catch (Exception ignored) {
                            }
                        });
                        sleepQuietly(150);
                    }

                    Component component = callOnEdt(() -> pane.getComponentAt(idx), null);
                    if (component != null) {
                        result.add(new RepeaterRoot(title, component));
                        log("命中 Repeater Tab：" + title);
                    }
                }
            }
        }

        return result;
    }

    private boolean isRepeaterToolTitle(String title) {
        if (title == null) {
            return false;
        }

        String t = cleanTitle(title);
        String lower = t.toLowerCase(Locale.ROOT);

        if (lower.contains("exporter")) {
            return false;
        }

        if (lower.equals("repeater") || lower.contains("repeater(") || lower.contains("repeater")) {
            return true;
        }

        return t.equals("重放器") || t.contains("重放器");
    }

    private List<String> collectTexts(Component root) {
        ArrayList<String> texts = new ArrayList<>();

        List<JTextComponent> textComponents = findComponents(root, JTextComponent.class, Collections.newSetFromMap(new IdentityHashMap<>()));
        for (JTextComponent textComponent : textComponents) {
            try {
                String text = textComponent.getText();
                if (text != null && text.length() > 0) {
                    texts.add(text);
                }
            } catch (Exception ignored) {
            }
        }

        collectTextsByReflection(root, texts, Collections.newSetFromMap(new IdentityHashMap<>()), 0);
        return texts;
    }

    private void collectTextsByReflection(Object obj, List<String> out, Set<Object> seen, int depth) {
        if (obj == null || depth > 3 || seen.contains(obj)) {
            return;
        }

        seen.add(obj);

        if (obj instanceof CharSequence) {
            String s = obj.toString();
            if (s.length() > 0) {
                out.add(s);
            }
            return;
        }

        if (obj instanceof byte[]) {
            String s = new String((byte[]) obj, StandardCharsets.UTF_8);
            if (s.length() > 0) {
                out.add(s);
            }
            return;
        }

        Class<?> cls = obj.getClass();
        String className = cls.getName().toLowerCase(Locale.ROOT);

        if (!className.contains("burp") && !(obj instanceof Component) && !className.contains("http")) {
            return;
        }

        String[] methodNames = new String[]{
                "getText", "text", "getPlainText",
                "getRequest", "request", "getHttpRequest", "httpRequest",
                "getResponse", "response", "getHttpResponse", "httpResponse",
                "getMessage", "message", "getContent", "content",
                "getBytes", "toByteArray"
        };

        for (String name : methodNames) {
            try {
                Method m = cls.getMethod(name);
                if (m.getParameterCount() != 0 || Modifier.isStatic(m.getModifiers())) {
                    continue;
                }

                if (!m.canAccess(obj)) {
                    try {
                        m.setAccessible(true);
                    } catch (Exception ignored) {
                    }
                }

                Object value = m.invoke(obj);
                if (value == null) {
                    continue;
                }

                if (value instanceof CharSequence) {
                    out.add(value.toString());
                } else if (value instanceof byte[]) {
                    out.add(new String((byte[]) value, StandardCharsets.UTF_8));
                } else {
                    String s = value.toString();
                    if (s != null && (REQUEST_LINE_PATTERN.matcher(s).find() || RESPONSE_LINE_PATTERN.matcher(s).find() || looksLikeResponseBody(s))) {
                        out.add(s);
                    }
                    collectTextsByReflection(value, out, seen, depth + 1);
                }
            } catch (Throwable ignored) {
            }
        }
    }

    private String extractHttpRequestBlock(String text) {
        if (text == null) {
            return null;
        }

        String normalized = text.replace("\r\n", "\n").replace('\r', '\n');
        Matcher matcher = REQUEST_LINE_PATTERN.matcher(normalized);
        if (!matcher.find()) {
            return null;
        }

        String sub = normalized.substring(matcher.start()).trim();

        Matcher second = REQUEST_LINE_PATTERN.matcher(sub);
        if (second.find()) {
            if (second.find()) {
                sub = sub.substring(0, second.start()).trim();
            }
        }

        return sub;
    }

    private String extractHttpResponseBlock(String text) {
        if (text == null) {
            return null;
        }

        String normalized = text.replace("\r\n", "\n").replace('\r', '\n');
        Matcher matcher = RESPONSE_LINE_PATTERN.matcher(normalized);
        if (!matcher.find()) {
            return null;
        }

        String sub = normalized.substring(matcher.start()).trim();

        Matcher second = RESPONSE_LINE_PATTERN.matcher(sub);
        if (second.find()) {
            if (second.find()) {
                sub = sub.substring(0, second.start()).trim();
            }
        }

        return sub;
    }

    private boolean shouldSkipTitleCompletely(String title) {
        if (title == null) {
            return true;
        }

        String t = cleanTitle(title);
        if (t.length() == 0) {
            return true;
        }

        String lower = t.toLowerCase(Locale.ROOT);

        if (INTERNAL_TAB_NAMES.contains(lower)) {
            return true;
        }

        if (lower.contains("exporter")) {
            return true;
        }

        if (lower.equals("repeater") || lower.contains("repeater(") || t.equals("重放器")) {
            return true;
        }

        if (t.equals("×") || t.equals("x") || t.equals("<") || t.equals(">") || t.equals("›") || t.equals("‹")) {
            return true;
        }

        return false;
    }

    private boolean shouldTreatAsGroupTitle(String title) {
        if (shouldSkipTitleCompletely(title)) {
            return false;
        }

        String t = cleanTitle(title);

        // 纯数字标签如果没有请求，不作为分组；如果有请求，前面已经导出了。
        if (t.matches("^\\d+$")) {
            return false;
        }

        return true;
    }

    private String cleanTitle(String title) {
        if (title == null) {
            return "";
        }

        String cleaned = title
                .replaceAll("<[^>]+>", "")
                .replace('\u00A0', ' ')
                .replace("×", "")
                .trim();

        cleaned = cleaned.replaceAll("\\s+[<>‹›]$", "").trim();
        cleaned = cleaned.replaceAll("\\s+\\d+\\s*[<>‹›]?$", "").trim();
        cleaned = cleaned.replaceAll("\\s*\\(\\d+\\)\\s*$", "").trim();

        return cleaned;
    }

    private String normalizeForCompare(String s) {
        if (s == null) {
            return "";
        }

        return s.replace("\r\n", "\n")
                .replace('\r', '\n')
                .trim();
    }

    private String extractPathFromAbsoluteUrl(String url) {
        try {
            java.net.URI uri = java.net.URI.create(url);
            String p = uri.getRawPath();

            if (p == null || p.length() == 0) {
                p = "/";
            }

            if (uri.getRawQuery() != null) {
                p += "?" + uri.getRawQuery();
            }

            return p;
        } catch (Exception e) {
            return url;
        }
    }

    private String extractHostFromAbsoluteUrl(String url) {
        try {
            java.net.URI uri = java.net.URI.create(url);
            String h = uri.getHost();

            if (h == null) {
                return "";
            }

            if (uri.getPort() > 0) {
                return h + ":" + uri.getPort();
            }

            return h;
        } catch (Exception e) {
            return "";
        }
    }

    private int lengthOf(String s) {
        return s == null ? 0 : s.length();
    }

    private int safeTabCount(JTabbedPane pane) {
        return callOnEdt(() -> pane.getTabCount(), 0);
    }

    private int safeSelectedIndex(JTabbedPane pane) {
        return callOnEdt(() -> pane.getSelectedIndex(), -1);
    }

    private String safeTabTitle(JTabbedPane pane, int index) {
        return callOnEdt(() -> pane.getTitleAt(index), "");
    }

    private <T extends Component> List<T> findComponents(Component root, Class<T> clazz, Set<Component> seen) {
        ArrayList<T> result = new ArrayList<>();
        if (root == null || seen.contains(root)) {
            return result;
        }

        seen.add(root);

        if (clazz.isAssignableFrom(root.getClass())) {
            result.add(clazz.cast(root));
        }

        if (root instanceof Container) {
            Component[] children;
            try {
                children = ((Container) root).getComponents();
            } catch (Exception e) {
                return result;
            }

            for (Component child : children) {
                result.addAll(findComponents(child, clazz, seen));
            }
        }

        return result;
    }

    private void exportExcel() {
        if (rows.isEmpty()) {
            log("当前没有扫描结果，请先点击「1. 扫描 Repeater 主标签」。");
            return;
        }

        JFileChooser chooser = new JFileChooser();
        chooser.setDialogTitle("保存 Repeater 接口 Excel");
        chooser.setSelectedFile(new File("repeater-endpoints-general.xlsx"));

        int ret = chooser.showSaveDialog(null);
        if (ret != JFileChooser.APPROVE_OPTION) {
            log("已取消导出。");
            return;
        }

        File file = chooser.getSelectedFile();
        if (!file.getName().toLowerCase(Locale.ROOT).endsWith(".xlsx")) {
            file = new File(file.getParentFile(), file.getName() + ".xlsx");
        }

        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("Repeater接口");

            Font headerFont = workbook.createFont();
            headerFont.setBold(true);
            headerFont.setColor(IndexedColors.WHITE.getIndex());

            CellStyle headerStyle = workbook.createCellStyle();
            headerStyle.setFont(headerFont);
            headerStyle.setFillForegroundColor(IndexedColors.DARK_BLUE.getIndex());
            headerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
            headerStyle.setWrapText(true);
            headerStyle.setVerticalAlignment(VerticalAlignment.CENTER);

            CellStyle wrapStyle = workbook.createCellStyle();
            wrapStyle.setWrapText(true);
            wrapStyle.setVerticalAlignment(VerticalAlignment.TOP);

            CellStyle normalStyle = workbook.createCellStyle();
            normalStyle.setVerticalAlignment(VerticalAlignment.TOP);

            String[] headers = new String[]{
                    "index",
                    "first_menu",
                    "trigger_path",
                    "url",
                    "host",
                    "path",
                    "status_code",
                    "response_line",
                    "request_raw",
                    "response_raw",
                    "request_truncated",
                    "response_truncated"
            };

            Row headerRow = sheet.createRow(0);
            headerRow.setHeightInPoints(24);

            for (int i = 0; i < headers.length; i++) {
                Cell cell = headerRow.createCell(i);
                cell.setCellValue(headers[i]);
                cell.setCellStyle(headerStyle);
            }

            int rowIndex = 1;
            for (EndpointRow endpoint : rows) {
                Row row = sheet.createRow(rowIndex++);
                row.setHeightInPoints(72);

                boolean requestTruncated = endpoint.requestRaw != null && endpoint.requestRaw.length() > EXCEL_CELL_SAFE_LIMIT;
                boolean responseTruncated = endpoint.responseRaw != null && endpoint.responseRaw.length() > EXCEL_CELL_SAFE_LIMIT;

                setCell(row, 0, String.valueOf(endpoint.index), normalStyle);
                setCell(row, 1, endpoint.firstMenu, normalStyle);
                setCell(row, 2, endpoint.triggerPath, normalStyle);
                setCell(row, 3, endpoint.url, normalStyle);
                setCell(row, 4, endpoint.host, normalStyle);
                setCell(row, 5, endpoint.path, normalStyle);
                setCell(row, 6, endpoint.statusCode, normalStyle);
                setCell(row, 7, endpoint.responseLine, normalStyle);
                setCell(row, 8, excelSafeText(endpoint.requestRaw), wrapStyle);
                setCell(row, 9, excelSafeText(endpoint.responseRaw), wrapStyle);
                setCell(row, 10, requestTruncated ? "true" : "false", normalStyle);
                setCell(row, 11, responseTruncated ? "true" : "false", normalStyle);
            }

            sheet.createFreezePane(0, 1);
            sheet.setAutoFilter(new org.apache.poi.ss.util.CellRangeAddress(0, Math.max(0, rows.size()), 0, headers.length - 1));

            int[] widths = new int[]{
                    8, 24, 42, 58, 30, 46, 12, 42,
                    90, 110, 18, 18
            };

            for (int i = 0; i < widths.length; i++) {
                sheet.setColumnWidth(i, Math.min(widths[i] * 256, 255 * 256));
            }

            try (FileOutputStream fos = new FileOutputStream(file)) {
                workbook.write(fos);
            }

            log("Excel 导出成功：" + file.getAbsolutePath());
            log("提示：request_raw / response_raw 已写入 Excel。超长单元格会截断，并在 *_truncated 列标记 true。");
        } catch (Exception e) {
            log("Excel 导出失败：" + e.getClass().getSimpleName() + ": " + e.getMessage());
        }
    }

    private void setCell(Row row, int index, String value, CellStyle style) {
        Cell cell = row.createCell(index);
        cell.setCellValue(value == null ? "" : value);
        if (style != null) {
            cell.setCellStyle(style);
        }
    }

    private String previewText(String s) {
        if (s == null) {
            return "";
        }

        String normalized = s.replace("\u0000", "");
        int limit = 2000;
        if (normalized.length() <= limit) {
            return normalized;
        }

        return normalized.substring(0, limit) + "\n\n[PREVIEW TRUNCATED] 界面预览已截断，Excel 导出列会按 Excel 限制写入。";
    }

    private String excelSafeText(String s) {
        if (s == null) {
            return "";
        }

        String normalized = s.replace("\u0000", "");
        if (normalized.length() <= EXCEL_CELL_SAFE_LIMIT) {
            return normalized;
        }

        return normalized.substring(0, EXCEL_CELL_SAFE_LIMIT)
                + "\n\n[TRUNCATED] 原始长度=" + normalized.length()
                + "，Excel 单元格长度限制，已截断。";
    }

    private void log(String message) {
        SwingUtilities.invokeLater(() -> {
            if (logArea != null) {
                logArea.append(message + "\n");
                logArea.setCaretPosition(logArea.getDocument().getLength());
            }
        });

        try {
            api.logging().logToOutput("[Repeater CSV Exporter v9 General] " + message);
        } catch (Exception ignored) {
        }
    }

    private void sleepQuietly(long ms) {
        try {
            Thread.sleep(ms);
        } catch (InterruptedException ignored) {
            Thread.currentThread().interrupt();
        }
    }

    private void callOnEdtVoid(Runnable runnable) {
        if (SwingUtilities.isEventDispatchThread()) {
            runnable.run();
            return;
        }

        try {
            SwingUtilities.invokeAndWait(runnable);
        } catch (Exception ignored) {
        }
    }

    private <T> T callOnEdt(CallableValue<T> callable, T fallback) {
        if (SwingUtilities.isEventDispatchThread()) {
            try {
                return callable.call();
            } catch (Exception e) {
                return fallback;
            }
        }

        final Object[] box = new Object[1];
        final boolean[] ok = new boolean[]{false};

        try {
            SwingUtilities.invokeAndWait(() -> {
                try {
                    box[0] = callable.call();
                    ok[0] = true;
                } catch (Exception ignored) {
                }
            });
        } catch (Exception ignored) {
        }

        if (!ok[0]) {
            return fallback;
        }

        try {
            return (T) box[0];
        } catch (Exception e) {
            return fallback;
        }
    }

    private interface CallableValue<T> {
        T call() throws Exception;
    }

    private static class RepeaterRoot {
        final String tabTitle;
        final Component component;

        RepeaterRoot(String tabTitle, Component component) {
            this.tabTitle = tabTitle;
            this.component = component;
        }
    }

    private static class RequestMeta {
        final String method;
        final String requestTarget;
        final String host;
        final String path;
        final String requestLine;
        final String contentType;

        RequestMeta(String method, String requestTarget, String host, String path, String requestLine, String contentType) {
            this.method = method;
            this.requestTarget = requestTarget;
            this.host = host;
            this.path = path;
            this.requestLine = requestLine;
            this.contentType = contentType;
        }
    }

    private static class ResponseMeta {
        final String statusCode;
        final String responseLine;
        final String contentType;

        ResponseMeta(String statusCode, String responseLine, String contentType) {
            this.statusCode = statusCode;
            this.responseLine = responseLine;
            this.contentType = contentType;
        }
    }

    private static class EndpointRow {
        final int index;
        final String firstMenu;
        final String triggerPath;
        final String url;
        final String method;
        final String host;
        final String path;
        final String statusCode;
        final String requestLine;
        final String responseLine;
        final String requestContentType;
        final String responseContentType;
        final String requestRaw;
        final String responseRaw;

        EndpointRow(int index,
                    String firstMenu,
                    String triggerPath,
                    String url,
                    String method,
                    String host,
                    String path,
                    String statusCode,
                    String requestLine,
                    String responseLine,
                    String requestContentType,
                    String responseContentType,
                    String requestRaw,
                    String responseRaw) {
            this.index = index;
            this.firstMenu = firstMenu;
            this.triggerPath = triggerPath;
            this.url = url;
            this.method = method;
            this.host = host;
            this.path = path;
            this.statusCode = statusCode;
            this.requestLine = requestLine;
            this.responseLine = responseLine;
            this.requestContentType = requestContentType;
            this.responseContentType = responseContentType;
            this.requestRaw = requestRaw;
            this.responseRaw = responseRaw;
        }
    }
}
