# Automated-Scheduling-Engine
An automated multi-city scheduling system in Google Apps Script to generate conflict-free daily class matrices across six periods. 



 * =====================================================================
 *  JOINT MASTER SCHEDULE ENGINE  (Google Apps Script, V8)
 *  Middle school + Elementary school solved TOGETHER in one pass
 *  
 *  Inputs (never modified) :  InputData            A: City | B: Grade/Section | C: Subject | D: Teacher   (middle)
 *                             ElementaryInputData  same four columns                                       (elementary)
 *  Outputs                 :  MasterDailySchedule, SchedulingErrors            (middle)
 *                             MasterElementarySchedule, ElementarySchedulingErrors
 *                             TeacherDaySchedule, CoreSyncBackup (sync partners / backups)            (every teacher, both levels)
 *
 *  HARD RULES (never relaxed)
 *    - Every class has exactly 6 lessons in 6 periods (4 core + 2 specials).
 *    - No teacher is in two places at once, across BOTH levels. No class has two lessons at once.
 *     
 *
 *  WHY A CELL CAN STILL BE OPEN (the log's "OPEN CELL SUMMARY" says which)
 *    A class's lessons can always be placed when every teacher has <= 6 lessons in total (König edge-colouring
 *    theorem; the engine uses Kempe-chain relocation, so this is guaranteed). So a cell is open ONLY if
 *      (a) a teacher has more than 6 lessons across both levels and nothing legal can be moved, or
 *      (b) a class has fewer than 6 mapped lessons (missing Special / Core row).
 *    Before placing, the engine therefore minimises (a) with augmenting paths over the data's own choices:
 *      - a class with more than 2 mapped Special rows may use any 2 of them (middle AND elementary),
 *      - an elementary class with 2+ Core rows may shift a block from one of its core teachers to another.
 *
 *  OBJECTIVE (after completeness)
 *    combined = WEIGHT_MIDDLE * middleScore + WEIGHT_ELEMENTARY * elementaryScore
 *      Core "covered" = synchronized with another section/class, OR has a free same-grade backup teacher.
 *      Covered Cores weigh 5, synchronized ones 1 more; elementary also rewards same-grade alignment pairs.
 *    then: Core early in the day, Specials late.
 *  COLORS  green = synchronized/aligned | purple = independent WITH backup teacher | yellow = independent, no
 *          backup | blue = Special | red = OPEN
 *  METHOD
 *    Lessons are edges of a bipartite graph (classes <-> teachers), periods are colours. Construction by
 *    alternating-path (Kempe) colouring with ejection. Search by simulated annealing using Kempe-chain swaps
 *    (complete and conflict-free at every step), with sync-, alignment-, coverage- and grade-shift moves and
 *    seeded (mulberry32) restarts.
 * =====================================================================
