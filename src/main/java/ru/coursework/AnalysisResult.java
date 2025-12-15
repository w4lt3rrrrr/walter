package ru.coursework;

import java.util.ArrayList;
import java.util.List;

public class AnalysisResult {

    public static final class Person {
        public final String surname;
        public final String name;
        public final String patronymic;
        public final String fioOriginal;

        public Person(String surname, String name, String patronymic, String fioOriginal) {
            this.surname = surname;
            this.name = name;
            this.patronymic = patronymic;
            this.fioOriginal = fioOriginal;
        }
    }

    public final int maxGrade;

    public int count5;
    public int count4;
    public int count3;
    public int countNd;

    public double avg345;

    public final List<Person> fives = new ArrayList<>();
    public final List<Person> fours = new ArrayList<>();
    public final List<Person> threes = new ArrayList<>();
    public final List<Person> nd = new ArrayList<>();

    public final List<String> warnings = new ArrayList<>();

    public AnalysisResult(int maxGrade) {
        this.maxGrade = maxGrade;
    }

    public int maxListSize() {
        return Math.max(Math.max(fives.size(), fours.size()), Math.max(threes.size(), nd.size()));
    }
}
