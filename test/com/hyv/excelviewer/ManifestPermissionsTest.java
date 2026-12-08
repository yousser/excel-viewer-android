package com.hyv.excelviewer;

import org.w3c.dom.Element;
import org.w3c.dom.NodeList;

import javax.xml.parsers.DocumentBuilderFactory;
import java.io.ByteArrayInputStream;
import java.io.File;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;

/**
 * Host-JVM check that the app asks for no network access. The app does not use the network, so no manifest
 * in the project may declare INTERNET, ACCESS_NETWORK_STATE or another network permission.
 * It checks AndroidManifest.xml and any other manifest under the project folder (build/ and .git are skipped).
 * Run with test.sh; the argument is the project folder, default ".".
 */
public final class ManifestPermissionsTest {
    static int failures = 0, passes = 0;
    static final String ANDROID_NS = "http://schemas.android.com/apk/res/android";

    /** Permissions that give network or Wi-Fi access. None may appear in any manifest of this app. */
    static final List<String> NETWORK_PERMISSIONS = Arrays.asList(
            "INTERNET", "ACCESS_NETWORK_STATE", "ACCESS_WIFI_STATE", "CHANGE_WIFI_STATE",
            "CHANGE_NETWORK_STATE", "CHANGE_WIFI_MULTICAST_STATE");

    static final String SAMPLE_WITH_INTERNET =
            "<manifest xmlns:android=\"http://schemas.android.com/apk/res/android\" package=\"x.y\">"
            + "<uses-permission android:name=\"android.permission.INTERNET\"/></manifest>";
    static final String SAMPLE_WITH_NETWORK_STATE =
            "<manifest xmlns:android=\"http://schemas.android.com/apk/res/android\" package=\"x.y\">"
            + "<uses-permission android:name=\"android.permission.ACCESS_NETWORK_STATE\"/></manifest>";
    static final String SAMPLE_CLEAN =
            "<manifest xmlns:android=\"http://schemas.android.com/apk/res/android\" package=\"x.y\">"
            + "<application android:label=\"x\"/></manifest>";

    static void check(String name, boolean ok, String detail) {
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": " + detail);
        }
    }

    /** Returns the network permission names this manifest text declares. Throws if the XML is broken. */
    static List<String> networkUses(String xml) throws Exception {
        List<String> found = new ArrayList<>();
        // Any mention of the full permission name counts, including a line that is only commented out.
        for (String p : NETWORK_PERMISSIONS) {
            if (xml.contains("android.permission." + p)) found.add(p);
        }
        // Also read the declared names, so a permission written with the android namespace is caught too.
        DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
        f.setNamespaceAware(true);
        org.w3c.dom.Document doc = f.newDocumentBuilder()
                .parse(new ByteArrayInputStream(xml.getBytes(StandardCharsets.UTF_8)));
        for (String tag : new String[] {"uses-permission", "uses-permission-sdk-23"}) {
            NodeList nodes = doc.getElementsByTagName(tag);
            for (int i = 0; i < nodes.getLength(); i++) {
                String name = ((Element) nodes.item(i)).getAttributeNS(ANDROID_NS, "name");
                String short_ = name.startsWith("android.permission.") ? name.substring(19) : name;
                if (NETWORK_PERMISSIONS.contains(short_) && !found.contains(short_)) found.add(short_);
            }
        }
        return found;
    }

    static void findManifests(File dir, List<File> out) {
        File[] kids = dir.listFiles();
        if (kids == null) return;
        for (File k : kids) {
            if (k.isDirectory()) {
                if (!k.getName().equals("build") && !k.getName().equals(".git")) findManifests(k, out);
            } else if (k.getName().equals("AndroidManifest.xml")) {
                out.add(k);
            }
        }
    }

    public static void main(String[] args) throws Exception {
        File root = new File(args.length > 0 ? args[0] : ".");
        File appManifest = new File(root, "AndroidManifest.xml");
        check("app manifest present", appManifest.isFile(), "no AndroidManifest.xml in " + root.getPath());

        // The detector itself must catch the permissions and pass a clean manifest, or the real check means nothing.
        check("detector finds INTERNET", networkUses(SAMPLE_WITH_INTERNET).contains("INTERNET"), "not found");
        check("detector finds ACCESS_NETWORK_STATE",
                networkUses(SAMPLE_WITH_NETWORK_STATE).contains("ACCESS_NETWORK_STATE"), "not found");
        check("detector passes a clean manifest", networkUses(SAMPLE_CLEAN).isEmpty(),
                "reported " + networkUses(SAMPLE_CLEAN));

        List<File> manifests = new ArrayList<>();
        findManifests(root, manifests);
        check("manifests found", !manifests.isEmpty(), "no AndroidManifest.xml under " + root.getPath());

        for (File m : manifests) {
            String rel = root.toPath().toAbsolutePath().normalize().relativize(m.toPath().toAbsolutePath().normalize()).toString();
            String xml = new String(Files.readAllBytes(m.toPath()), StandardCharsets.UTF_8);
            List<String> found;
            try {
                found = networkUses(xml);
            } catch (Exception e) {
                check(rel + " is well formed", false, e.toString());
                continue;
            }
            check(rel + " is well formed", true, "");
            check(rel + " asks for no network access", found.isEmpty(), "declares " + found);
        }

        System.out.println("manifest permissions passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
