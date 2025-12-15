    package ru.coursework;

    import org.apache.logging.log4j.LogManager;
    import org.apache.logging.log4j.Logger;

    import java.nio.file.AccessDeniedException;
    import java.nio.file.FileSystemException;
    import java.nio.file.Files;
    import java.nio.file.Path;

    public class Main {

        private static final Logger log = LogManager.getLogger(Main.class);

        private static final int DEFAULT_MAX_GRADE = 5;

        public static void main(String[] args) {
            if (args == null || args.length < 2) {
                printUsage();
                return;
            }

            Path input = Path.of(args[0]);
            Path output = Path.of(args[1]);

            int maxGrade = DEFAULT_MAX_GRADE;
            if (args.length >= 3) {
                maxGrade = parsePositiveInt(args[2], DEFAULT_MAX_GRADE);
            }

            if (!Files.exists(input) || !Files.isRegularFile(input)) {
                String msg = "input file not found: " + input.toAbsolutePath();
                log.error(msg);
                System.err.println("Error: " + msg);
                return;
            }

            if (maxGrade < 1) {
                maxGrade = DEFAULT_MAX_GRADE;
            }

            try {
                if (output.getParent() != null) {
                    Files.createDirectories(output.getParent());
                }

                ExcelGradeReader reader = new ExcelGradeReader();
                AnalysisResult result = reader.readAndAnalyze(input, maxGrade);

                ExcelReportWriter writer = new ExcelReportWriter();
                writer.write(output, result);

                log.info("Done. Output saved to: {}", output.toAbsolutePath());
                System.out.println("Done. Output saved to: " + output.toAbsolutePath());
            } catch (AccessDeniedException e) {
                String msg = output + ": нет доступа к файлу/папке (возможно, открыт Excel или нет прав)";
                log.error(msg, e);
                System.err.println("Error: " + msg);
            } catch (FileSystemException e) {
                String msg = output + ": " + e.getMessage();
                log.error("Error while writing output: {}", msg, e);
                System.err.println("Error while writing output: " + msg);
            } catch (Exception e) {
                String msg = e.getMessage() == null ? e.getClass().getSimpleName() : e.getMessage();
                log.error("Fatal error: {}", msg, e);
                System.err.println("Error: " + msg);
            }
        }

        private static void printUsage() {
            System.out.println("Usage: <input.xlsx> <output.xlsx> [maxGrade]");
            System.out.println("Example: data\\vedomost.xlsx data\\result.xlsx 5");
        }

        private static int parsePositiveInt(String s, int fallback) {
            if (s == null) return fallback;
            try {
                int v = Integer.parseInt(s.trim());
                return v > 0 ? v : fallback;
            } catch (NumberFormatException e) {
                return fallback;
            }
        }
    }
