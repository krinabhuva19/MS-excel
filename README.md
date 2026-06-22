# Excel Functions and Formulas Project


## Question 1 - Relative & Absolute Cell Reference
Sheet: Employee Data
Cell: K1 = 10%
Cell: H2
Formula:
=D2*$K$1
Dragged from H2 to H21.

---

## Question 2 - IF Function
Sheet: Students Grade
Cell: G2
Formula:
=IF(AVERAGE(C2:E2)>=80,"A",IF(AVERAGE(C2:E2)>=60,"B",IF(AVERAGE(C2:E2)>=40,"C","Fail")))
Dragged from G2 to G21.

---

## Question 3 - Nested IF
Sheet: Sales Data
Cell: G2
Formula:
=IF(E2>=40000,"20%",IF(E2>=20000,"10%","5%"))
Dragged from G2 to G21.

---

## Question 4 - IF with AND
Sheet: Students Grade
Cell: H2
Formula:
=IF(AND(C2>80,D2>80),"Yes","No")
Dragged from H2 to H21.

---

## Question 5 - IF with OR
Sheet: Sales Data
Cell: H2
Formula:
=IF(OR(E2>30000,C2="North"),"Eligible","Not Eligible")
Dragged from H2 to H21.

---

## Question 6 - COUNTIFS
Sheet: Students Grade
Cell: i2
Formula:
=COUNTIFS(C2:C21,">50")

---

## Question 7 - SUMIFS
Sheet: Sales Data
Cell: i2
Formula:
=SUMIFS(E2:E21,C2:C21,"North",B2:B21,"Keyboard")

---

## Question 8 - AVERAGEIFS
Sheet: Students Grade
Cell: j2
Formula:
=AVERAGEIFS(C2:C21,C2:C21,">60")

---

## Question 9 - VLOOKUP
Sheet: Students Grade
Cell: k2
Formula:
=VLOOKUP(1005,A2:B21,2,FALSE)

---

## Question 10 - VLOOKUP
Sheet: Sales Data
Cell: j2
Formula:
=VLOOKUP(2010,A2:E21,5,FALSE)

---

## Question 11 - INDEX + MATCH
Sheet: Sales Data
Cell: J25
Formula:
=INDEX(E2:E21,MATCH("Person 5",D2:D21,0))

---

## Question 12 - INDEX + MATCH
Sheet: Employee Data
Cell: k2
Formula:
=INDEX(D2:D21,MATCH(3005,A2:A21,0))

---

## Question 13 - TEXT Function
Sheet: Students Grade
Cell: l2
Formula:
=LEFT(B2,FIND(" ",B2)-1)
Dragged from I2 to I21.

---

## Question 14 - UPPER
Sheet: Sales Grade
Cell: l2
Formula:
=UPPER(B2)
Dragged from J2 to J21.

---

## Question 15 - LOWER
Sheet: Employees Grade
Cell: i2
Formula:
=LOWER(B2)
Dragged from K2 to K21.

---

## Question 16 - XLOOKUP
Sheet: Employee Data
Cell: j2
Formula:
=XLOOKUP(3008,A2:A21,D2:D21)

---

## Question 17 - XMATCH
Sheet: Sales Data
Cell: m2
Formula:
=XMATCH("Laptop",B2:B21)

---

## Question 18 - INDIRECT
Sheet: Employee Data
Cell: J25
Formula:
=SUM(INDIRECT("D2:D21"))

---

## Question 19 - OFFSET
Sheet: Sales Data
Cell: N2
Formula:
=SUM(OFFSET(E2,0,0,5,1))

---

## Question 20 - Date & Time Function
Sheet: Employee Data
Cell: M2
Formula:
=IFERROR(DATEDIF(E2,TODAY(),"Y"),"")
Dragged from F2 to F21.

---

## Question 21 - ROUND
Sheet: Sales Data
Cell: o2
Formula:
=ROUND(E2,0)

---

## Question 22 - CEILING
Sheet: Sales Data
Cell: p2
Formula:
=CEILING(E2,1000)

---

## Question 23 - FLOOR
Sheet: Sales Data
Cell: Q2
Formula:
=FLOOR(E2,1000)

---

## Question 24 - FILTER
Sheet: Students Grade
Cell: o2
Formula:
=FILTER(A2:F21,C2:C21>80)

---
