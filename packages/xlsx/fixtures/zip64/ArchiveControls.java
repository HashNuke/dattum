import java.nio.file.Files;
import java.nio.file.Path;
import java.util.zip.ZipFile;
import org.apache.commons.compress.archivers.zip.Zip64Mode;
import org.apache.commons.compress.archivers.zip.ZipArchiveEntry;
import org.apache.commons.compress.archivers.zip.ZipArchiveOutputStream;

/** Independent stream and random-access controls for the same Orders parts. */
class ArchiveControls {
    public static void main(String[] args) throws Exception {
        Path directory = Path.of("packages/xlsx/fixtures");
        for (Zip64Mode mode : new Zip64Mode[] {
                Zip64Mode.Always, Zip64Mode.AlwaysWithCompatibility, Zip64Mode.AsNeeded }) {
            for (boolean stream : new boolean[] { true, false }) {
                String name = mode.name() + (stream ? "-stream" : "-seek") + ".xlsx";
                Path output = directory.resolve("zip64").resolve(name);
                try (ZipFile source = new ZipFile(directory.resolve("dialect-transitional.xlsx").toFile());
                     var target = stream ? new ZipArchiveOutputStream(Files.newOutputStream(output))
                                         : new ZipArchiveOutputStream(output)) {
                    target.setUseZip64(mode);
                    target.setUseLanguageEncodingFlag(false);
                    var entries = source.entries();
                    while (entries.hasMoreElements()) {
                        var old = entries.nextElement();
                        var entry = new ZipArchiveEntry(old.getName());
                        entry.setTime(946684800000L);
                        target.putArchiveEntry(entry);
                        try (var body = source.getInputStream(old)) {
                            body.transferTo(target);
                        }
                        target.closeArchiveEntry();
                    }
                }
            }
        }
    }
}
