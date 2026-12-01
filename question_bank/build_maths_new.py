import docx,re,shutil
SRC=r"C:\Users\angel\Documents\Exceptional Academics\London\SET 1\MATHS\MATHS_1.docx"
OUT=r"C:\Users\angel\Downloads\NVR_1_NEW.docx"
def Q(n,stem,opts,ans,expl):
    ls="ABCDE"; assert len(opts)==5 and ans in ls
    q=f"Q{n}. {stem}\n"+"\n".join(f"{l}. {o}" for l,o in zip(ls,opts))
    k=f"Q{n}. {ans}. {opts[ls.index(ans)]}\n{expl}"
    return q,k
NEW={
1:Q(1,"Two bags of crisps and five chocolate biscuits cost £1.76. Each bag of crisps costs 4p more than a chocolate biscuit. What is the cost of one chocolate biscuit?",
  ["22p","32p","20p","28p","24p"],"E","Let a biscuit cost b pence. Then crisps cost b + 4. 2(b + 4) + 5b = 176, so 7b + 8 = 176 and 7b = 168. b = 24p."),
2:Q(2,"Zonia's rabbit weighs 3 kg. She buys a bag of pellets weighing 2½ kg. The bag says: 'Every day give your rabbit about 30 g of pellets for each 500 g that it weighs.' About how many weeks should the bag last?",
  ["about one week","about two weeks","about three weeks","about four weeks","about five weeks"],"B","3 kg = 6 × 500 g, so the rabbit needs 6 × 30 g = 180 g a day. 2500 g ÷ 180 g ≈ 14 days, which is about two weeks."),
3:Q(3,"The original price of a backpack was £81. In a sale its price is reduced by £9 each week. After how many weeks is the price less than half of the original price?",
  ["5","7","9","11","13"],"A","Half of £81 is £40.50. After 4 weeks the price is £81 − £36 = £45, which is still more than half. After 5 weeks it is £81 − £45 = £36, which is less than half."),
4:Q(4,"Mr Firat is building a fence 8.5 m long. The panels are 2 m wide and the posts are 10 cm wide. There is a post between every pair of panels and one at each end of the fence. How many panels and how many posts does he need?",
  ["4 panels and 4 posts","4 panels and 5 posts","5 panels and 5 posts","5 panels and 6 posts","6 panels and 6 posts"],"B","With p panels there are p + 1 posts. 4 panels = 8 m and 5 posts = 5 × 0.1 m = 0.5 m, and 8 + 0.5 = 8.5 m."),
5:Q(5,"A group of children chose their favourite subject out of English, Maths and Science. A pie chart shows English as 120°, Maths as 100° and Science as 140°. The number who chose English was 2 more than the number who chose Maths. How many children were asked altogether?",
  ["30","24","48","16","36"],"E","English is 120° − 100° = 20° bigger than Maths, and that is 2 children, so 10° stands for 1 child. 360° ÷ 10° = 36 children."),
7:Q(7,"A swimming pool charges £2.50 for entry. A membership card saves 1/5 of the entry fee on each visit. Briony buys a membership card for £3. After how many visits will she have saved the price of the card?",
  ["5","4","6","3","7"],"C","1/5 of £2.50 = 50p saved on each visit. £3 ÷ 50p = 6 visits."),
9:Q(9,"Anna and Ben won some money and shared it equally, so they each got £12. Carla, David, Ella and Fran won three times as much money as Anna and Ben and shared it equally. How much did each of them get?",
  ["£18","£6","£8","£4","£9"],"A","Anna and Ben won 2 × £12 = £24. The other four won 3 × £24 = £72. £72 ÷ 4 = £18 each."),
13:Q(13,"Marcus multiplies a number by 96 and then divides the answer by 4. Sanjit does a different calculation that gives the same result. Which of these could be Sanjit's calculation?",
  ["Multiply the number by 4, then multiply the answer by 8.","Multiply the number by 52, then divide the answer by 2.","Multiply the number by 8, then multiply the answer by 3.","Multiply the number by 155, then divide the answer by 5.","Multiply the number by 21, then multiply the answer by 3."],"C","Marcus's calculation is the same as multiplying by 96 ÷ 4 = 24. Multiplying by 8 and then by 3 is also × 24."),
14:Q(14,"On a large weighing balance at Chester Zoo, the zookeepers find that 5 rhinos on one side balance 6 zebras and 3 rhinos on the other side. How many zebras are needed to balance 9 rhinos?",
  ["18","36","9","27","24"],"D","Take 3 rhinos from each side: 2 rhinos balance 6 zebras, so 1 rhino balances 3 zebras. 9 rhinos balance 9 × 3 = 27 zebras."),
16:Q(16,"Mrs Woods orders some school textbooks. Science books cost £3 each. She orders 3 History books at £4 each (£12) and 8 Maths books at £3.50 each (£28). Postage is £3 and the total of her order is £58. How many science books did she order?",
  ["3","5","11","12","15"],"B","£58 − £3 postage − £12 − £28 = £15 spent on science books. £15 ÷ £3 = 5 books."),
17:Q(17,"John and Ali start counting on from 0, each in steps of a different size. The first number that both of them reach is 120. What step sizes could they have been counting in?",
  ["10 and 12","11 and 13","9 and 14","8 and 15","6 and 20"],"D","The first number both reach is the lowest common multiple. The lowest common multiple of 8 and 15 is 120. The other pairs give 60, 143, 126 and 60."),
}
d=docx.Document(SRC); P=d.paragraphs
def settext(p,t):
    for ch in list(p._p):
        if not ch.tag.endswith('}pPr'): p._p.remove(ch)
    if t: p.add_run(t)
a=next(i for i,p in enumerate(P) if p.text.strip().upper().startswith("ANSWERS AND EXPLANATION"))
def find(n,lo,hi):
    return next(i for i in range(lo,hi) if re.match(rf"^Q{n}\.\s",P[i].text))
for n,(q,k) in NEW.items():
    qi=find(n,0,a); settext(P[qi],q)
    if n==16:                       # old Q16 spread over 3 paragraphs incl. the cuboid image
        settext(P[qi+1],""); settext(P[qi+2],"")
    settext(P[find(n,a,len(P))],k)
# Q8 key was misaligned (described a different question); the Venn answer is D = 13+4+18+8
settext(P[find(8,a,len(P))],"Q8. D. 43\nPupils who have not played cricket: 13 (golf only) + 4 (golf and netball) + 18 (netball only) + 8 (none) = 43.")
d.save(OUT); print("saved",OUT)
