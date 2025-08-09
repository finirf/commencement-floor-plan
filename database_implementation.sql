-- CEREMONY: Master list of commencement events
CREATE TABLE ceremony (
    ceremony_id     INT PRIMARY KEY AUTO_INCREMENT,
    name            VARCHAR(255) NOT NULL,
    ceremony_date   DATE NOT NULL,
    venue           VARCHAR(255)
) ENGINE=InnoDB;

-- COLLEGE: Academic units participating in ceremonies
CREATE TABLE college (
    college_id  INT PRIMARY KEY AUTO_INCREMENT,
    code        VARCHAR(20) NOT NULL UNIQUE,
    name        VARCHAR(255) NOT NULL,
    degree_type VARCHAR(50),
    color_hex   CHAR(7)  -- e.g., "#123ABC"
) ENGINE=InnoDB;

-- SECTION: Seating sections for specific ceremonies
CREATE TABLE section (
    section_id    INT PRIMARY KEY AUTO_INCREMENT,
    ceremony_id   INT NOT NULL,
    section_code  VARCHAR(50) NOT NULL,
    capacity      INT NOT NULL,
    seats_filled  INT DEFAULT 0,
    location_note TEXT,
    CONSTRAINT fk_section_ceremony
        FOREIGN KEY (ceremony_id) REFERENCES ceremony(ceremony_id)
        ON UPDATE CASCADE
        ON DELETE CASCADE
) ENGINE=InnoDB;

-- ALLOCATION: Seat assignments from colleges to sections
CREATE TABLE allocation (
    allocation_id   INT PRIMARY KEY AUTO_INCREMENT,
    ceremony_id     INT NOT NULL,
    college_id      INT NOT NULL,
    section_id      INT NOT NULL,
    allocated_seats INT NOT NULL,
    CONSTRAINT fk_alloc_ceremony
        FOREIGN KEY (ceremony_id) REFERENCES ceremony(ceremony_id)
        ON UPDATE CASCADE
        ON DELETE CASCADE,
    CONSTRAINT fk_alloc_college
        FOREIGN KEY (college_id) REFERENCES college(college_id)
        ON UPDATE CASCADE
        ON DELETE CASCADE,
    CONSTRAINT fk_alloc_section
        FOREIGN KEY (section_id) REFERENCES section(section_id)
        ON UPDATE CASCADE
        ON DELETE CASCADE
) ENGINE=InnoDB;

-- COLLEGE HEADCOUNT: Expected graduate counts per college per ceremony
CREATE TABLE collegeheadcount (
    ceremony_id    INT NOT NULL,
    college_id     INT NOT NULL,
    expected_grads INT NOT NULL,
    PRIMARY KEY (ceremony_id, college_id),
    CONSTRAINT fk_headcount_ceremony
        FOREIGN KEY (ceremony_id) REFERENCES ceremony(ceremony_id)
        ON UPDATE CASCADE
        ON DELETE CASCADE,
    CONSTRAINT fk_headcount_college
        FOREIGN KEY (college_id) REFERENCES college(college_id)
        ON UPDATE CASCADE
        ON DELETE CASCADE
) ENGINE=InnoDB;

*********************************SAMPLE DATA USED*********************************
START TRANSACTION;
SET FOREIGN_KEY_CHECKS = 0;

-- 1) CEREMONY
INSERT INTO ceremony (ceremony_id, name, ceremony_date, venue) VALUES
(1, 'Commencement Summer 2025', '2025-08-08', 'Main Arena'),
(2, 'Commencement Winter 2025', '2025-12-15', 'Conference Hall');

-- 2) COLLEGE
INSERT INTO college (college_id, code, name, degree_type, color_hex) VALUES
(1,  'A&S',       'Arts & Sciences',          'UG/Masters', '#FF5733'),
(2,  'BUS',       'Business',                 'UG/Masters', '#33C1FF'),
(3,  'CECH',      'Education & Human',        'UG/Masters', '#33FF57'),
(4,  'CEAS',      'Engineering & Applied',    'UG/Masters', '#FF33A1'),
(5,  'CAHS',      'Allied Health',            'UG/Masters', '#FFD700'),
(6,  'CLERM',     'Clermont College',         'UG/Masters', '#8A2BE2'),
(7,  'CCM',       'Conservatory of Music',    'UG/Masters', '#FF8C00'),
(8,  'DAAP',      'Design, Art, Arch.',       'UG/Masters', '#00CED1'),
(9,  'LAW',       'Law School',               'Doctoral',   '#DC143C'),
(10, 'MED',       'Medicine',                 'Doctoral',   '#006400'),
(11, 'NUR',       'Nursing',                  'UG/Masters', '#FF1493'),
(12, 'PHARM',     'Pharmacy',                 'Doctoral',   '#1E90FF'),
(13, 'UCBA',      'UC Blue Ash',              'UG/Masters', '#20B2AA'),
(14, 'CCPS',      'Professional Studies',     'UG/Masters', '#A52A2A'),
(15, 'DOCTORAL',  'Doctoral Programs',        'Doctoral',   '#FF0000');

-- 3) SECTION
INSERT INTO section (section_id, ceremony_id, section_code, capacity, seats_filled, location_note) VALUES
(1, 1, '108', 197, 0,   'North'),
(2, 1, '109', 195, 159, 'East'),
(3, 1, '110', 230, 214, 'South'),
(4, 1, '111', 195, 159, 'West'),
(5, 1, '112', 174, 137, 'Overflow'),
(6, 1, 'A',   520, 499, 'Main A'),
(7, 1, 'B',   521, 506, 'Main B');

-- 4) COLLEGEHEADCOUNT
INSERT INTO collegeheadcount (ceremony_id, college_id, expected_grads) VALUES
(1,  1, 128),
(1,  2, 222),
(1,  3, 245),
(1,  4,  69),
(1,  5, 164),
(1,  6,  79),
(1,  7,   7),
(1,  8,   7),
(1,  9,   8),
(1, 10,  34),
(1, 11, 113),
(1, 12,  15),
(1, 13,  23),
(1, 14,   8),
(1, 15, 305),
(2,  1, 142),
(2,  2, 256),
(2,  3, 219),
(2,  4,  63),
(2,  5, 178),
(2,  6, 113),
(2,  7,   5),
(2,  8,   5),
(2,  9,  22),
(2, 10,  68),
(2, 11,  87),
(2, 12,   9),
(2, 13,  37),
(2, 14,  42),
(2, 15, 279);

-- 5) ALLOCATION
INSERT INTO allocation (allocation_id, ceremony_id, college_id, section_id, allocated_seats) VALUES
(1,  1,  1, 1, 128),
(2,  1,  2, 1, 222),
(3,  1,  3, 1, 245),
(4,  1,  4, 1,  69),
(5,  1,  5, 2, 164),
(6,  1,  6, 2,  79),
(7,  1,  7, 2,   7),
(8,  1,  8, 2,   7),
(9,  1,  9, 2,   8),
(10, 1, 10, 2,  34),
(11, 1, 11, 2, 113),
(12, 1, 12, 2,  15),
(13, 1, 13, 4,  23),
(14, 1, 14, 4,   8),
(15, 1, 15, 6, 305),
(16, 2,  1, 1, 142),
(17, 2,  2, 1, 256),
(18, 2,  3, 1, 219),
(19, 2,  4, 1,  63),
(20, 2,  5, 2, 178),
(21, 2,  6, 2, 113),
(22, 2,  7, 2,   5),
(23, 2,  8, 2,   5),
(24, 2,  9, 2,  22),
(25, 2, 10, 2,  68),
(26, 2, 11, 2,  87),
(27, 2, 12, 2,   9),
(28, 2, 13, 4,  37),
(29, 2, 14, 4,  42),
(30, 2, 15, 6, 279);

SET FOREIGN_KEY_CHECKS = 1;
COMMIT;
