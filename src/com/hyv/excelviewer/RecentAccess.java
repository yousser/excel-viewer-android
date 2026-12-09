package com.hyv.excelviewer;

import java.io.FileNotFoundException;
import java.util.ArrayList;
import java.util.List;

/**
 * The decisions behind opening a file from the recent list again, without picking it: which saved addresses
 * can keep read access (provider addresses only), which failures mean the file is gone or no longer allowed,
 * and which addresses drop off the list when it changes. A file that is gone stays in the list with a short
 * note, so the member can remove it. Pure Java, so it is checked on the host JVM.
 */
public final class RecentAccess {

    /** The short note shown when a recent file cannot be opened. The entry stays in the list until the member removes it. */
    public static final String GONE_MESSAGE =
            "تعذر فتح هذا الملف. ربما نُقل أو حُذف، أو لم يعد التطبيق يملك إذن فتحه. يمكنك إزالته من الملفات الأخيرة.";

    private static final String PROVIDER_PREFIX = "content://";

    private RecentAccess() {}

    /** True when the address is a provider address (content://), the only kind the system lets the app keep access to. */
    public static boolean canKeep(String uri) {
        return uri != null && uri.regionMatches(true, 0, PROVIDER_PREFIX, 0, PROVIDER_PREFIX.length());
    }

    /** True when a failure to read a file means the file is gone or the app no longer has permission for it. */
    public static boolean isGone(Throwable e) {
        return e instanceof FileNotFoundException || e instanceof SecurityException;
    }

    /** The addresses listed before a change that are not listed after it, e.g. the last one pushed off a full list. */
    public static List<String> dropped(List<RecentList.Entry> before, List<RecentList.Entry> after) {
        List<String> out = new ArrayList<>();
        for (RecentList.Entry b : before) {
            boolean still = false;
            for (RecentList.Entry a : after) {
                if (a.uri.equals(b.uri)) {
                    still = true;
                    break;
                }
            }
            if (!still) out.add(b.uri);
        }
        return out;
    }
}
