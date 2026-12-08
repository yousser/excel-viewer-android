package com.hyv.excelviewer;

import java.util.ArrayList;
import java.util.List;
import java.util.Locale;

/**
 * The recent files shown on the start screen: newest first, at most MAX, each with a favourite flag that is
 * only a screen mark (it is never written into the file). Kept as plain text in the app's own storage.
 * Pure Java, so it is checked on the host JVM.
 */
public final class RecentList {

    public static final int MAX = 20;

    /** One recent file: where it is, its name, its folder, and whether it is starred. */
    public static final class Entry {
        public final String uri, name, folder;
        public final boolean favourite;

        Entry(String uri, String name, String folder, boolean favourite) {
            this.uri = uri;
            this.name = name;
            this.folder = folder;
            this.favourite = favourite;
        }
    }

    private final List<Entry> items = new ArrayList<>();

    /** A copy of the list, newest first. */
    public List<Entry> all() {
        return new ArrayList<>(items);
    }

    /** A file was opened: it moves to the top and keeps its favourite flag. */
    public void opened(String uri, String name, String folder) {
        boolean fav = false;
        for (int i = items.size() - 1; i >= 0; i--) {
            if (items.get(i).uri.equals(uri)) {
                fav = items.get(i).favourite;
                items.remove(i);
            }
        }
        items.add(0, new Entry(uri, name, folder, fav));
        while (items.size() > MAX) items.remove(items.size() - 1);
    }

    /** Flips the favourite star of one file. Nothing else changes. */
    public void toggleFavourite(String uri) {
        for (int i = 0; i < items.size(); i++) {
            Entry e = items.get(i);
            if (e.uri.equals(uri)) {
                items.set(i, new Entry(e.uri, e.name, e.folder, !e.favourite));
                return;
            }
        }
    }

    /** Takes one file off the list, for example when it can no longer be opened. */
    public void remove(String uri) {
        for (int i = items.size() - 1; i >= 0; i--) {
            if (items.get(i).uri.equals(uri)) items.remove(i);
        }
    }

    /**
     * The files whose name contains the query, ignoring case and spaces around it, in the same order.
     * An empty query gives the whole list.
     */
    public List<Entry> filter(String query) {
        String q = query == null ? "" : query.trim().toLowerCase(Locale.ROOT);
        List<Entry> out = new ArrayList<>();
        for (Entry e : items) {
            if (q.isEmpty() || e.name.toLowerCase(Locale.ROOT).contains(q)) out.add(e);
        }
        return out;
    }

    /** One line per file: uri, name, folder and a 1 or 0 for the star, separated by tabs. */
    public String toStored() {
        StringBuilder sb = new StringBuilder();
        for (Entry e : items) {
            sb.append(esc(e.uri)).append('\t').append(esc(e.name)).append('\t')
                    .append(esc(e.folder)).append('\t').append(e.favourite ? '1' : '0').append('\n');
        }
        return sb.toString();
    }

    /** Reads the stored text. Broken lines are skipped; a longer list than MAX is cut to MAX. */
    public static RecentList fromStored(String text) {
        RecentList r = new RecentList();
        if (text == null || text.isEmpty()) return r;
        for (String line : text.split("\n")) {
            String[] f = line.split("\t", -1);
            if (f.length != 4 || f[0].isEmpty()) continue;
            if (r.items.size() >= MAX) break;
            r.items.add(new Entry(unesc(f[0]), unesc(f[1]), unesc(f[2]), "1".equals(f[3])));
        }
        return r;
    }

    /**
     * The folder shown for a file, from its document id such as "primary:Download/sub/report.xlsx": the
     * folders in the path without the device prefix and the file name, e.g. "Download/sub". Empty when none.
     */
    public static String folderOf(String docId) {
        if (docId == null) return "";
        String path = docId;
        int colon = path.indexOf(':');
        if (colon >= 0) path = path.substring(colon + 1);
        String[] parts = path.split("/");
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < parts.length - 1; i++) {
            if (parts[i].isEmpty()) continue;
            if (sb.length() > 0) sb.append('/');
            sb.append(parts[i]);
        }
        return sb.toString();
    }

    static String esc(String s) {
        return s.replace("\\", "\\\\").replace("\t", "\\t").replace("\n", "\\n");
    }

    static String unesc(String s) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            if (c == '\\' && i + 1 < s.length()) {
                char n = s.charAt(++i);
                sb.append(n == 't' ? '\t' : n == 'n' ? '\n' : n);
            } else {
                sb.append(c);
            }
        }
        return sb.toString();
    }
}
