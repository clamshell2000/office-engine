// The names of months and days in the languages a number format can name (`[$-410]`), but for those of ./numfmt.ts: the
// months, short, the days from Sunday, short. Kept here and not asked of `Intl`: browsers have other names (Chromium has
// none for Kazakh: `M03`; `Μαρτίου` where Safari has `Μάρτιος`), and a text replaced in a date is read by them, in every
// copy of a room alike.
// They are those of the Unicode CLDR, but for short ones that Excel is known to have otherwise. So this file is not under
// the library's MIT license alone but under Unicode's:

/*
UNICODE LICENSE V3

COPYRIGHT AND PERMISSION NOTICE

Copyright © 1991-2026 Unicode, Inc.

NOTICE TO USER: Carefully read the following legal agreement. BY
DOWNLOADING, INSTALLING, COPYING OR OTHERWISE USING DATA FILES, AND/OR
SOFTWARE, YOU UNEQUIVOCALLY ACCEPT, AND AGREE TO BE BOUND BY, ALL OF THE
TERMS AND CONDITIONS OF THIS AGREEMENT. IF YOU DO NOT AGREE, DO NOT
DOWNLOAD, INSTALL, COPY, DISTRIBUTE OR USE THE DATA FILES OR SOFTWARE.

Permission is hereby granted, free of charge, to any person obtaining a
copy of data files and any associated documentation (the "Data Files") or
software and any associated documentation (the "Software") to deal in the
Data Files or Software without restriction, including without limitation
the rights to use, copy, modify, merge, publish, distribute, and/or sell
copies of the Data Files or Software, and to permit persons to whom the
Data Files or Software are furnished to do so, provided that either (a)
this copyright and permission notice appear with all copies of the Data
Files or Software, or (b) this copyright and permission notice appear in
associated Documentation.

THE DATA FILES AND SOFTWARE ARE PROVIDED "AS IS", WITHOUT WARRANTY OF ANY
KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF
MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT OF
THIRD PARTY RIGHTS.

IN NO EVENT SHALL THE COPYRIGHT HOLDER OR HOLDERS INCLUDED IN THIS NOTICE
BE LIABLE FOR ANY CLAIM, OR ANY SPECIAL INDIRECT OR CONSEQUENTIAL DAMAGES,
OR ANY DAMAGES WHATSOEVER RESULTING FROM LOSS OF USE, DATA OR PROFITS,
WHETHER IN AN ACTION OF CONTRACT, NEGLIGENCE OR OTHER TORTIOUS ACTION,
ARISING OUT OF OR IN CONNECTION WITH THE USE OR PERFORMANCE OF THE DATA
FILES OR SOFTWARE.

Except as contained in this notice, the name of a copyright holder shall
not be used in advertising or otherwise to promote the sale, use or other
dealings in these Data Files or Software without prior written
authorization of the copyright holder.
*/

export const DATE_NAMES: Record<string, [months: string, monthsShort: string, days: string, daysShort: string]> = {
  ar: ['يناير,فبراير,مارس,أبريل,مايو,يونيو,يوليو,أغسطس,سبتمبر,أكتوبر,نوفمبر,ديسمبر', 'يناير,فبراير,مارس,أبريل,مايو,يونيو,يوليو,أغسطس,سبتمبر,أكتوبر,نوفمبر,ديسمبر', 'الأحد,الاثنين,الثلاثاء,الأربعاء,الخميس,الجمعة,السبت', 'الأحد,الاثنين,الثلاثاء,الأربعاء,الخميس,الجمعة,السبت'],
  bg: ['януари,февруари,март,април,май,юни,юли,август,септември,октомври,ноември,декември', 'яну,фев,мар,апр,май,юни,юли,авг,сеп,окт,ное,дек', 'неделя,понеделник,вторник,сряда,четвъртък,петък,събота', 'нд,пн,вт,ср,чт,пт,сб'],
  ca: ['gener,febrer,març,abril,maig,juny,juliol,agost,setembre,octubre,novembre,desembre', 'gen.,febr.,març,abr.,maig,juny,jul.,ag.,set.,oct.,nov.,des.', 'diumenge,dilluns,dimarts,dimecres,dijous,divendres,dissabte', 'dg,dl,dt,dc,dj,dv,ds'],
  cs: ['leden,únor,březen,duben,květen,červen,červenec,srpen,září,říjen,listopad,prosinec', 'led,úno,bře,dub,kvě,čvn,čvc,srp,zář,říj,lis,pro', 'neděle,pondělí,úterý,středa,čtvrtek,pátek,sobota', 'ne,po,út,st,čt,pá,so'],
  da: ['januar,februar,marts,april,maj,juni,juli,august,september,oktober,november,december', 'jan,feb,mar,apr,maj,jun,jul,aug,sep,okt,nov,dec', 'søndag,mandag,tirsdag,onsdag,torsdag,fredag,lørdag', 'sø,ma,ti,on,to,fr,lø'],
  el: ['Ιανουάριος,Φεβρουάριος,Μάρτιος,Απρίλιος,Μάιος,Ιούνιος,Ιούλιος,Αύγουστος,Σεπτέμβριος,Οκτώβριος,Νοέμβριος,Δεκέμβριος', 'Ιαν,Φεβ,Μαρ,Απρ,Μαϊ,Ιουν,Ιουλ,Αυγ,Σεπ,Οκτ,Νοε,Δεκ', 'Κυριακή,Δευτέρα,Τρίτη,Τετάρτη,Πέμπτη,Παρασκευή,Σάββατο', 'Κυρ,Δευ,Τρι,Τετ,Πεμ,Παρ,Σαβ'],
  fi: ['tammikuu,helmikuu,maaliskuu,huhtikuu,toukokuu,kesäkuu,heinäkuu,elokuu,syyskuu,lokakuu,marraskuu,joulukuu', 'tammi,helmi,maalis,huhti,touko,kesä,heinä,elo,syys,loka,marras,joulu', 'sunnuntai,maanantai,tiistai,keskiviikko,torstai,perjantai,lauantai', 'su,ma,ti,ke,to,pe,la'],
  he: ['ינואר,פברואר,מרץ,אפריל,מאי,יוני,יולי,אוגוסט,ספטמבר,אוקטובר,נובמבר,דצמבר', 'ינו׳,פבר׳,מרץ,אפר׳,מאי,יוני,יולי,אוג׳,ספט׳,אוק׳,נוב׳,דצמ׳', 'יום ראשון,יום שני,יום שלישי,יום רביעי,יום חמישי,יום שישי,יום שבת', 'יום א׳,יום ב׳,יום ג׳,יום ד׳,יום ה׳,יום ו׳,שבת'],
  hu: ['január,február,március,április,május,június,július,augusztus,szeptember,október,november,december', 'jan.,febr.,márc.,ápr.,máj.,jún.,júl.,aug.,szept.,okt.,nov.,dec.', 'vasárnap,hétfő,kedd,szerda,csütörtök,péntek,szombat', 'V,H,K,Sze,Cs,P,Szo'],
  is: ['janúar,febrúar,mars,apríl,maí,júní,júlí,ágúst,september,október,nóvember,desember', 'jan.,feb.,mar.,apr.,maí,jún.,júl.,ágú.,sep.,okt.,nóv.,des.', 'sunnudagur,mánudagur,þriðjudagur,miðvikudagur,fimmtudagur,föstudagur,laugardagur', 'sun.,mán.,þri.,mið.,fim.,fös.,lau.'],
  it: ['gennaio,febbraio,marzo,aprile,maggio,giugno,luglio,agosto,settembre,ottobre,novembre,dicembre', 'gen,feb,mar,apr,mag,giu,lug,ago,set,ott,nov,dic', 'domenica,lunedì,martedì,mercoledì,giovedì,venerdì,sabato', 'dom,lun,mar,mer,gio,ven,sab'],
  nl: ['januari,februari,maart,april,mei,juni,juli,augustus,september,oktober,november,december', 'jan,feb,mrt,apr,mei,jun,jul,aug,sep,okt,nov,dec', 'zondag,maandag,dinsdag,woensdag,donderdag,vrijdag,zaterdag', 'zo,ma,di,wo,do,vr,za'],
  nb: ['januar,februar,mars,april,mai,juni,juli,august,september,oktober,november,desember', 'jan,feb,mar,apr,mai,jun,jul,aug,sep,okt,nov,des', 'søndag,mandag,tirsdag,onsdag,torsdag,fredag,lørdag', 'søn,man,tir,ons,tor,fre,lør'],
  pl: ['styczeń,luty,marzec,kwiecień,maj,czerwiec,lipiec,sierpień,wrzesień,październik,listopad,grudzień', 'sty,lut,mar,kwi,maj,cze,lip,sie,wrz,paź,lis,gru', 'niedziela,poniedziałek,wtorek,środa,czwartek,piątek,sobota', 'niedz.,pon.,wt.,śr.,czw.,pt.,sob.'],
  pt: ['janeiro,fevereiro,março,abril,maio,junho,julho,agosto,setembro,outubro,novembro,dezembro', 'jan,fev,mar,abr,mai,jun,jul,ago,set,out,nov,dez', 'domingo,segunda-feira,terça-feira,quarta-feira,quinta-feira,sexta-feira,sábado', 'dom,seg,ter,qua,qui,sex,sáb'],
  rm: ['schaner,favrer,mars,avrigl,matg,zercladur,fanadur,avust,settember,october,november,december', 'schan.,favr.,mars,avr.,matg,zercl.,fan.,avust,sett.,oct.,nov.,dec.', 'dumengia,glindesdi,mardi,mesemna,gievgia,venderdi,sonda', 'du,gli,ma,me,gie,ve,so'],
  ro: ['ianuarie,februarie,martie,aprilie,mai,iunie,iulie,august,septembrie,octombrie,noiembrie,decembrie', 'ian.,feb.,mar.,apr.,mai,iun.,iul.,aug.,sept.,oct.,nov.,dec.', 'duminică,luni,marți,miercuri,joi,vineri,sâmbătă', 'dum.,lun.,mar.,mie.,joi,vin.,sâm.'],
  ru: ['январь,февраль,март,апрель,май,июнь,июль,август,сентябрь,октябрь,ноябрь,декабрь', 'янв.,фев.,март,апр.,май,июнь,июль,авг.,сен.,окт.,ноя.,дек.', 'воскресенье,понедельник,вторник,среда,четверг,пятница,суббота', 'Вс,Пн,Вт,Ср,Чт,Пт,Сб'],
  hr: ['siječanj,veljača,ožujak,travanj,svibanj,lipanj,srpanj,kolovoz,rujan,listopad,studeni,prosinac', 'sij,velj,ožu,tra,svi,lip,srp,kol,ruj,lis,stu,pro', 'nedjelja,ponedjeljak,utorak,srijeda,četvrtak,petak,subota', 'ned,pon,uto,sri,čet,pet,sub'],
  sk: ['január,február,marec,apríl,máj,jún,júl,august,september,október,november,december', 'jan,feb,mar,apr,máj,jún,júl,aug,sep,okt,nov,dec', 'nedeľa,pondelok,utorok,streda,štvrtok,piatok,sobota', 'ne,po,ut,st,št,pi,so'],
  sq: ['janar,shkurt,mars,prill,maj,qershor,korrik,gusht,shtator,tetor,nëntor,dhjetor', 'jan,shk,mar,pri,maj,qer,korr,gush,sht,tet,nën,dhj', 'e diel,e hënë,e martë,e mërkurë,e enjte,e premte,e shtunë', 'die,hën,mar,mër,enj,pre,sht'],
  sv: ['januari,februari,mars,april,maj,juni,juli,augusti,september,oktober,november,december', 'jan,feb,mar,apr,maj,jun,jul,aug,sep,okt,nov,dec', 'söndag,måndag,tisdag,onsdag,torsdag,fredag,lördag', 'sön,mån,tis,ons,tor,fre,lör'],
  th: ['มกราคม,กุมภาพันธ์,มีนาคม,เมษายน,พฤษภาคม,มิถุนายน,กรกฎาคม,สิงหาคม,กันยายน,ตุลาคม,พฤศจิกายน,ธันวาคม', 'ม.ค.,ก.พ.,มี.ค.,เม.ย.,พ.ค.,มิ.ย.,ก.ค.,ส.ค.,ก.ย.,ต.ค.,พ.ย.,ธ.ค.', 'วันอาทิตย์,วันจันทร์,วันอังคาร,วันพุธ,วันพฤหัสบดี,วันศุกร์,วันเสาร์', 'อา.,จ.,อ.,พ.,พฤ.,ศ.,ส.'],
  tr: ['Ocak,Şubat,Mart,Nisan,Mayıs,Haziran,Temmuz,Ağustos,Eylül,Ekim,Kasım,Aralık', 'Oca,Şub,Mar,Nis,May,Haz,Tem,Ağu,Eyl,Eki,Kas,Ara', 'Pazar,Pazartesi,Salı,Çarşamba,Perşembe,Cuma,Cumartesi', 'Paz,Pzt,Sal,Çar,Per,Cum,Cmt'],
  ur: ['جنوری,فروری,مارچ,اپریل,مئی,جون,جولائی,اگست,ستمبر,اکتوبر,نومبر,دسمبر', 'جنوری,فروری,مارچ,اپریل,مئی,جون,جولائی,اگست,ستمبر,اکتوبر,نومبر,دسمبر', 'اتوار,پیر,منگل,بدھ,جمعرات,جمعہ,ہفتہ', 'اتوار,پیر,منگل,بدھ,جمعرات,جمعہ,ہفتہ'],
  id: ['Januari,Februari,Maret,April,Mei,Juni,Juli,Agustus,September,Oktober,November,Desember', 'Jan,Feb,Mar,Apr,Mei,Jun,Jul,Agu,Sep,Okt,Nov,Des', 'Minggu,Senin,Selasa,Rabu,Kamis,Jumat,Sabtu', 'Min,Sen,Sel,Rab,Kam,Jum,Sab'],
  uk: ['січень,лютий,березень,квітень,травень,червень,липень,серпень,вересень,жовтень,листопад,грудень', 'Січ,Лют,Бер,Кві,Тра,Чер,Лип,Сер,Вер,Жов,Лис,Гру', 'неділя,понеділок,вівторок,середа,четвер,пʼятниця,субота', 'Нд,Пн,Вт,Ср,Чт,Пт,Сб'],
  be: ['студзень,люты,сакавік,красавік,май,чэрвень,ліпень,жнівень,верасень,кастрычнік,лістапад,снежань', 'сту,лют,сак,кра,май,чэр,ліп,жні,вер,кас,ліс,сне', 'нядзеля,панядзелак,аўторак,серада,чацвер,пятніца,субота', 'нд,пн,аў,ср,чц,пт,сб'],
  sl: ['januar,februar,marec,april,maj,junij,julij,avgust,september,oktober,november,december', 'jan.,feb.,mar.,apr.,maj,jun.,jul.,avg.,sep.,okt.,nov.,dec.', 'nedelja,ponedeljek,torek,sreda,četrtek,petek,sobota', 'ned.,pon.,tor.,sre.,čet.,pet.,sob.'],
  et: ['jaanuar,veebruar,märts,aprill,mai,juuni,juuli,august,september,oktoober,november,detsember', 'jaan,veebr,märts,apr,mai,juuni,juuli,aug,sept,okt,nov,dets', 'pühapäev,esmaspäev,teisipäev,kolmapäev,neljapäev,reede,laupäev', 'P,E,T,K,N,R,L'],
  lv: ['janvāris,februāris,marts,aprīlis,maijs,jūnijs,jūlijs,augusts,septembris,oktobris,novembris,decembris', 'janv.,febr.,marts,apr.,maijs,jūn.,jūl.,aug.,sept.,okt.,nov.,dec.', 'Svētdiena,Pirmdiena,Otrdiena,Trešdiena,Ceturtdiena,Piektdiena,Sestdiena', 'Svētd.,Pirmd.,Otrd.,Trešd.,Ceturtd.,Piektd.,Sestd.'],
  lt: ['sausis,vasaris,kovas,balandis,gegužė,birželis,liepa,rugpjūtis,rugsėjis,spalis,lapkritis,gruodis', 'saus.,vas.,kov.,bal.,geg.,birž.,liep.,rugp.,rugs.,spal.,lapkr.,gruod.', 'sekmadienis,pirmadienis,antradienis,trečiadienis,ketvirtadienis,penktadienis,šeštadienis', 'sk,pr,an,tr,kt,pn,št'],
  fa: ['ژانویه,فوریه,مارس,آوریل,مه,ژوئن,ژوئیه,اوت,سپتامبر,اکتبر,نوامبر,دسامبر', 'ژانویه,فوریه,مارس,آوریل,مه,ژوئن,ژوئیه,اوت,سپتامبر,اکتبر,نوامبر,دسامبر', 'یکشنبه,دوشنبه,سه‌شنبه,چهارشنبه,پنجشنبه,جمعه,شنبه', 'یکشنبه,دوشنبه,سه‌شنبه,چهارشنبه,پنجشنبه,جمعه,شنبه'],
  hy: ['հունվար,փետրվար,մարտ,ապրիլ,մայիս,հունիս,հուլիս,օգոստոս,սեպտեմբեր,հոկտեմբեր,նոյեմբեր,դեկտեմբեր', 'հնվ,փտվ,մրտ,ապր,մյս,հնս,հլս,օգս,սեպ,հոկ,նոյ,դեկ', 'կիրակի,երկուշաբթի,երեքշաբթի,չորեքշաբթի,հինգշաբթի,ուրբաթ,շաբաթ', 'կիր,երկ,երք,չրք,հնգ,ուր,շբթ'],
  az: ['yanvar,fevral,mart,aprel,may,iyun,iyul,avqust,sentyabr,oktyabr,noyabr,dekabr', 'yan,fev,mar,apr,may,iyn,iyl,avq,sen,okt,noy,dek', 'bazar,bazar ertəsi,çərşənbə axşamı,çərşənbə,cümə axşamı,cümə,şənbə', 'B.,B.E.,Ç.A.,Ç.,C.A.,C.,Ş.'],
  eu: ['urtarrila,otsaila,martxoa,apirila,maiatza,ekaina,uztaila,abuztua,iraila,urria,azaroa,abendua', 'urt.,ots.,mar.,api.,mai.,eka.,uzt.,abu.,ira.,urr.,aza.,abe.', 'igandea,astelehena,asteartea,asteazkena,osteguna,ostirala,larunbata', 'ig.,al.,ar.,az.,og.,or.,lr.'],
  hsb: ['januar,februar,měrc,apryl,meja,junij,julij,awgust,september,oktober,nowember,december', 'jan,feb,měr,apr,mej,jun,jul,awg,sep,okt,now,dec', 'njedźela,póndźela,wutora,srjeda,štwórtk,pjatk,sobota', 'nje,pón,wut,srj,štw,pja,sob'],
  mk: ['јануари,февруари,март,април,мај,јуни,јули,август,септември,октомври,ноември,декември', 'јан.,фев.,мар.,апр.,мај,јун.,јул.,авг.,сеп.,окт.,ное.,дек.', 'недела,понеделник,вторник,среда,четврток,петок,сабота', 'нед.,пон.,вто.,сре.,чет.,пет.,саб.'],
  af: ['Januarie,Februarie,Maart,April,Mei,Junie,Julie,Augustus,September,Oktober,November,Desember', 'Jan.,Feb.,Mrt.,Apr.,Mei,Jun.,Jul.,Aug.,Sep.,Okt.,Nov.,Des.', 'Sondag,Maandag,Dinsdag,Woensdag,Donderdag,Vrydag,Saterdag', 'So.,Ma.,Di.,Wo.,Do.,Vr.,Sa.'],
  ka: ['იანვარი,თებერვალი,მარტი,აპრილი,მაისი,ივნისი,ივლისი,აგვისტო,სექტემბერი,ოქტომბერი,ნოემბერი,დეკემბერი', 'იან,თებ,მარ,აპრ,მაი,ივნ,ივლ,აგვ,სექ,ოქტ,ნოე,დეკ', 'კვირა,ორშაბათი,სამშაბათი,ოთხშაბათი,ხუთშაბათი,პარასკევი,შაბათი', 'კვი,ორშ,სამ,ოთხ,ხუთ,პარ,შაბ'],
  hi: ['जनवरी,फ़रवरी,मार्च,अप्रैल,मई,जून,जुलाई,अगस्त,सितंबर,अक्तूबर,नवंबर,दिसंबर', 'जन॰,फ़र॰,मार्च,अप्रैल,मई,जून,जुल॰,अग॰,सित॰,अक्तू॰,नव॰,दिस॰', 'रविवार,सोमवार,मंगलवार,बुधवार,गुरुवार,शुक्रवार,शनिवार', 'रवि,सोम,मंगल,बुध,गुरु,शुक्र,शनि'],
  ga: ['Eanáir,Feabhra,Márta,Aibreán,Bealtaine,Meitheamh,Iúil,Lúnasa,Meán Fómhair,Deireadh Fómhair,Samhain,Nollaig', 'Ean,Feabh,Márta,Aib,Beal,Meith,Iúil,Lún,MFómh,DFómh,Samh,Noll', 'Dé Domhnaigh,Dé Luain,Dé Máirt,Dé Céadaoin,Déardaoin,Dé hAoine,Dé Sathairn', 'Domh,Luan,Máirt,Céad,Déar,Aoine,Sath'],
  ms: ['Januari,Februari,Mac,April,Mei,Jun,Julai,Ogos,September,Oktober,November,Disember', 'Jan,Feb,Mac,Apr,Mei,Jun,Jul,Ogo,Sep,Okt,Nov,Dis', 'Ahad,Isnin,Selasa,Rabu,Khamis,Jumaat,Sabtu', 'Ahd,Isn,Sel,Rab,Kha,Jum,Sab'],
  kk: ['Қаңтар,Ақпан,Наурыз,Сәуір,Мамыр,Маусым,Шілде,Тамыз,Қыркүйек,Қазан,Қараша,Желтоқсан', 'қаң.,ақп.,нау.,сәу.,мам.,мау.,шіл.,там.,қыр.,қаз.,қар.,жел.', 'жексенбі,дүйсенбі,сейсенбі,сәрсенбі,бейсенбі,жұма,сенбі', 'жс,дс,сс,ср,бс,жм,сб'],
  ky: ['Январь,Февраль,Март,Апрель,Май,Июнь,Июль,Август,Сентябрь,Октябрь,Ноябрь,Декабрь', 'Янв,Фев,Мар,Апр,Май,Июн,Июл,Авг,Сен,Окт,Ноя,Дек', 'жекшемби,дүйшөмбү,шейшемби,шаршемби,бейшемби,жума,ишемби', 'жек.,дүй.,шейш.,шарш.,бейш.,жума,ишм.'],
  sw: ['Januari,Februari,Machi,Aprili,Mei,Juni,Julai,Agosti,Septemba,Oktoba,Novemba,Desemba', 'Jan,Feb,Mac,Apr,Mei,Jun,Jul,Ago,Sep,Okt,Nov,Des', 'Jumapili,Jumatatu,Jumanne,Jumatano,Alhamisi,Ijumaa,Jumamosi', 'Jumapili,Jumatatu,Jumanne,Jumatano,Alhamisi,Ijumaa,Jumamosi'],
  uz: ['Yanvar,Fevral,Mart,Aprel,May,Iyun,Iyul,Avgust,Sentabr,Oktabr,Noyabr,Dekabr', 'Yan,Fev,Mar,Apr,May,Iyn,Iyl,Avg,Sen,Okt,Noy,Dek', 'yakshanba,dushanba,seshanba,chorshanba,payshanba,juma,shanba', 'Yak,Dush,Sesh,Chor,Pay,Jum,Shan'],
  bn: ['জানুয়ারি,ফেব্রুয়ারি,মার্চ,এপ্রিল,মে,জুন,জুলাই,আগস্ট,সেপ্টেম্বর,অক্টোবর,নভেম্বর,ডিসেম্বর', 'জানু,ফেব,মার্চ,এপ্রিল,মে,জুন,জুলাই,আগস্ট,সেপ্ট,অক্টো,নভেম্বর,ডিসে', 'রবিবার,সোমবার,মঙ্গলবার,বুধবার,বৃহস্পতিবার,শুক্রবার,শনিবার', 'রবি,সোম,মঙ্গল,বুধ,বৃহস্পতি,শুক্র,শনি'],
  pa: ['ਜਨਵਰੀ,ਫ਼ਰਵਰੀ,ਮਾਰਚ,ਅਪ੍ਰੈਲ,ਮਈ,ਜੂਨ,ਜੁਲਾਈ,ਅਗਸਤ,ਸਤੰਬਰ,ਅਕਤੂਬਰ,ਨਵੰਬਰ,ਦਸੰਬਰ', 'ਜਨ,ਫ਼ਰ,ਮਾਰਚ,ਅਪ੍ਰੈ,ਮਈ,ਜੂਨ,ਜੁਲਾ,ਅਗ,ਸਤੰ,ਅਕਤੂ,ਨਵੰ,ਦਸੰ', 'ਐਤਵਾਰ,ਸੋਮਵਾਰ,ਮੰਗਲਵਾਰ,ਬੁੱਧਵਾਰ,ਵੀਰਵਾਰ,ਸ਼ੁੱਕਰਵਾਰ,ਸ਼ਨੀਵਾਰ', 'ਐਤ,ਸੋਮ,ਮੰਗਲ,ਬੁੱਧ,ਵੀਰ,ਸ਼ੁੱਕਰ,ਸ਼ਨੀ'],
  gu: ['જાન્યુઆરી,ફેબ્રુઆરી,માર્ચ,એપ્રિલ,મે,જૂન,જુલાઈ,ઑગસ્ટ,સપ્ટેમ્બર,ઑક્ટોબર,નવેમ્બર,ડિસેમ્બર', 'જાન૰,ફેબ૰,માર્ચ,એપ્રિલ,મે,જૂન,જુલાઈ,ઑગ૰,સપ્ટ૰,ઑક્ટ૰,નવ૰,ડિસ૰', 'રવિવાર,સોમવાર,મંગળવાર,બુધવાર,ગુરુવાર,શુક્રવાર,શનિવાર', 'રવિ,સોમ,મંગળ,બુધ,ગુરુ,શુક્ર,શનિ'],
  ta: ['ஜனவரி,பிப்ரவரி,மார்ச்,ஏப்ரல்,மே,ஜூன்,ஜூலை,ஆகஸ்ட்,செப்டம்பர்,அக்டோபர்,நவம்பர்,டிசம்பர்', 'ஜன.,பிப்.,மார்.,ஏப்.,மே,ஜூன்,ஜூலை,ஆக.,செப்.,அக்.,நவ.,டிச.', 'ஞாயிறு,திங்கள்,செவ்வாய்,புதன்,வியாழன்,வெள்ளி,சனி', 'ஞாயி.,திங்.,செவ்.,புத.,வியா.,வெள்.,சனி'],
  te: ['జనవరి,ఫిబ్రవరి,మార్చి,ఏప్రిల్,మే,జూన్,జులై,ఆగస్టు,సెప్టెంబర్,అక్టోబర్,నవంబర్,డిసెంబర్', 'జన,ఫిబ్ర,మార్చి,ఏప్రి,మే,జూన్,జులై,ఆగ,సెప్టెం,అక్టో,నవం,డిసెం', 'ఆదివారం,సోమవారం,మంగళవారం,బుధవారం,గురువారం,శుక్రవారం,శనివారం', 'ఆది,సోమ,మంగళ,బుధ,గురు,శుక్ర,శని'],
  kn: ['ಜನವರಿ,ಫೆಬ್ರವರಿ,ಮಾರ್ಚ್,ಏಪ್ರಿಲ್,ಮೇ,ಜೂನ್,ಜುಲೈ,ಆಗಸ್ಟ್,ಸೆಪ್ಟೆಂಬರ್,ಅಕ್ಟೋಬರ್,ನವೆಂಬರ್,ಡಿಸೆಂಬರ್', 'ಜನ,ಫೆಬ್ರ,ಮಾರ್ಚ್,ಏಪ್ರಿ,ಮೇ,ಜೂನ್,ಜುಲೈ,ಆಗ,ಸೆಪ್ಟೆಂ,ಅಕ್ಟೋ,ನವೆಂ,ಡಿಸೆಂ', 'ಭಾನುವಾರ,ಸೋಮವಾರ,ಮಂಗಳವಾರ,ಬುಧವಾರ,ಗುರುವಾರ,ಶುಕ್ರವಾರ,ಶನಿವಾರ', 'ಭಾನು,ಸೋಮ,ಮಂಗಳ,ಬುಧ,ಗುರು,ಶುಕ್ರ,ಶನಿ'],
  ml: ['ജനുവരി,ഫെബ്രുവരി,മാർച്ച്,ഏപ്രിൽ,മേയ്,ജൂൺ,ജൂലൈ,ഓഗസ്റ്റ്,സെപ്റ്റംബർ,ഒക്‌ടോബർ,നവംബർ,ഡിസംബർ', 'ജനു,ഫെബ്രു,മാർ,ഏപ്രി,മേയ്,ജൂൺ,ജൂലൈ,ഓഗ,സെപ്റ്റം,ഒക്ടോ,നവം,ഡിസം', 'ഞായറാഴ്‌ച,തിങ്കളാഴ്‌ച,ചൊവ്വാഴ്‌ച,ബുധനാഴ്‌ച,വ്യാഴാഴ്‌ച,വെള്ളിയാഴ്‌ച,ശനിയാഴ്‌ച', 'ഞായർ,തിങ്കൾ,ചൊവ്വ,ബുധൻ,വ്യാഴം,വെള്ളി,ശനി'],
  mr: ['जानेवारी,फेब्रुवारी,मार्च,एप्रिल,मे,जून,जुलै,ऑगस्ट,सप्टेंबर,ऑक्टोबर,नोव्हेंबर,डिसेंबर', 'जाने,फेब्रु,मार्च,एप्रि,मे,जून,जुलै,ऑग,सप्टें,ऑक्टो,नोव्हें,डिसें', 'रविवार,सोमवार,मंगळवार,बुधवार,गुरुवार,शुक्रवार,शनिवार', 'रवि,सोम,मंगळ,बुध,गुरु,शुक्र,शनि'],
  mn: ['Нэгдүгээр сар,Хоёрдугаар сар,Гуравдугаар сар,Дөрөвдүгээр сар,Тавдугаар сар,Зургаадугаар сар,Долоодугаар сар,Наймдугаар сар,Есдүгээр сар,Аравдугаар сар,Арван нэгдүгээр сар,Арван хоёрдугаар сар', '1-р сар,2-р сар,3-р сар,4-р сар,5-р сар,6-р сар,7-р сар,8-р сар,9-р сар,10-р сар,11-р сар,12-р сар', 'Ням,Даваа,Мягмар,Лхагва,Пүрэв,Баасан,Бямба', 'Ня,Да,Мя,Лх,Пү,Ба,Бя'],
  cy: ['Ionawr,Chwefror,Mawrth,Ebrill,Mai,Mehefin,Gorffennaf,Awst,Medi,Hydref,Tachwedd,Rhagfyr', 'Ion,Chw,Maw,Ebr,Mai,Meh,Gor,Awst,Medi,Hyd,Tach,Rhag', 'Dydd Sul,Dydd Llun,Dydd Mawrth,Dydd Mercher,Dydd Iau,Dydd Gwener,Dydd Sadwrn', 'Sul,Llun,Maw,Mer,Iau,Gwe,Sad'],
  gl: ['xaneiro,febreiro,marzo,abril,maio,xuño,xullo,agosto,setembro,outubro,novembro,decembro', 'xan.,feb.,mar.,abr.,maio,xuño,xul.,ago.,set.,out.,nov.,dec.', 'domingo,luns,martes,mércores,xoves,venres,sábado', 'dom.,luns,mar.,mér.,xov.,ven.,sáb.'],
  lb: ['Januar,Februar,Mäerz,Abrëll,Mee,Juni,Juli,August,September,Oktober,November,Dezember', 'Jan,Feb,Mäe,Abr,Mee,Jun,Jul,Aug,Sep,Okt,Nov,Dez', 'Sonndeg,Méindeg,Dënschdeg,Mëttwoch,Donneschdeg,Freideg,Samschdeg', 'Son,Méi,Dën,Mët,Don,Fre,Sam'],
  nn: ['januar,februar,mars,april,mai,juni,juli,august,september,oktober,november,desember', 'jan,feb,mar,apr,mai,jun,jul,aug,sep,okt,nov,des', 'søndag,måndag,tysdag,onsdag,torsdag,fredag,laurdag', 'søn,mån,tys,ons,tor,fre,lau'],
  dsb: ['januar,februar,měrc,apryl,maj,junij,julij,awgust,september,oktober,nowember,december', 'jan,feb,měr,apr,maj,jun,jul,awg,sep,okt,now,dec', 'njeźela,pónjeźele,wałtora,srjoda,stwórtk,pětk,sobota', 'nje,pón,wał,srj,stw,pět,sob'],
  bs: ['januar,februar,mart,april,maj,juni,juli,august,septembar,oktobar,novembar,decembar', 'jan,feb,mar,apr,maj,jun,jul,aug,sep,okt,nov,dec', 'nedjelja,ponedjeljak,utorak,srijeda,četvrtak,petak,subota', 'ned,pon,uto,sri,čet,pet,sub'],
  'bs-Cyrl': ['јануар,фебруар,март,април,мај,јуни,јули,аугуст,септембар,октобар,новембар,децембар', 'јан,феб,мар,апр,мај,јун,јул,ауг,сеп,окт,нов,дец', 'недјеља,понедјељак,уторак,сриједа,четвртак,петак,субота', 'нед,пон,уто,сри,чет,пет,суб'],
  sr: ['јануар,фебруар,март,април,мај,јун,јул,август,септембар,октобар,новембар,децембар', 'јан,феб,мар,апр,мај,јун,јул,авг,сеп,окт,нов,дец', 'недеља,понедељак,уторак,среда,четвртак,петак,субота', 'нед,пон,уто,сре,чет,пет,суб'],
  'sr-Latn': ['januar,februar,mart,april,maj,jun,jul,avgust,septembar,oktobar,novembar,decembar', 'jan,feb,mar,apr,maj,jun,jul,avg,sep,okt,nov,dec', 'nedelja,ponedeljak,utorak,sreda,četvrtak,petak,subota', 'ned,pon,uto,sre,čet,pet,sub'],
}
