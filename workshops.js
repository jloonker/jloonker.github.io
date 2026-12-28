/* ===== Workshops: edit this list to update the site =====
   Used by the homepage (upcoming + past workshops) and by /feedback
   (past classes show up in its "Which class did you take?" dropdown). */
const WORKSHOPS = [
  /* checkout: the Stripe Payment Link for this class. Leave "" until it's ready.
     price / spots: set to null to hide them. cap: total spots (shown as "Only N spots"; Stripe stops sales at the cap).
     flyer: a 4:5 image (1080x1350) in /flyers/. flyerSmall: optional 720x900 copy for phones. Leave flyer out to show the date instead.
     video: optional 4:5 recap clip in /videos/. Plays on the class's tile under "Past workshops" (hover = muted preview, click = opens a window with sound).
     Once a class's end time passes it moves to "Past workshops" (grayed-out flyer only). */
  {id:"bollywood-hiphop-2027-01-10", day:"10", mon:"Jan", wk:"Sun", year:2027,
   start:"15:30", end:"17:30", title:"Bollywood Hip Hop", style:"Bollywood × Hip Hop", level:"Beginner",
   time:"3:30–5:30 PM", place:"Smuin Center for Dance", address:"1830 17th St, San Francisco, CA 94103",
   placeUrl:"https://www.smuinballet.org/", price:25, spots:null, cap:null,
   checkout:"https://buy.stripe.com/14A4gs7EK3gaeEF9OE5Vu01",
   flyer:"/flyers/bollywood-hiphop-2027-01-10.jpg", flyerSmall:"/flyers/bollywood-hiphop-2027-01-10-720.jpg"},
  {id:"bollywood-hiphop-2026-12-06", day:"06", mon:"Dec", wk:"Sun", year:2026, /* leave day "" while the date is TBD */
   start:"13:00", end:"15:00", title:"Bollywood Hip Hop", style:"Bollywood × Hip Hop", level:"Beginner / Intermediate",
   time:"1:00–3:00 PM", place:"Smuin Center for Dance", address:"1830 17th St, San Francisco, CA 94103",
   placeUrl:"https://www.smuinballet.org/", price:25, spots:null, cap:null,
   checkout:"https://buy.stripe.com/dRmdR29MS1829klgd25Vu00",
   flyer:"/flyers/bollywood-hiphop-2026-12-06.jpg", flyerSmall:"/flyers/bollywood-hiphop-2026-12-06-720.jpg",
   video:"/videos/bollywood-hiphop-2026-12-06.mp4"}
];
/* ========================================== */
