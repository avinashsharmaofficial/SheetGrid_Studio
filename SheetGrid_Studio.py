"""SheetGrid Studio with a web interface. Requires Python 3.15.
Install: py -3.15 -m pip install pywebview customtkinter openpyxl pillow pyinstaller
Run:     py -3.15 Splitter_V8_0_Glass.py
Build:   py -3.15 -m PyInstaller --onefile --windowed --collect-all customtkinter Splitter_V8_0_Glass.py
The original program is embedded unchanged (_CORE); it runs hidden and this page drives it."""
import base64, zlib, marshal, os, sys, time, json, tkinter as tk
import customtkinter as ctk
from PIL import Image, ImageDraw, ImageFilter, ImageTk
# listed so PyInstaller bundles what core.pyc imports
import colorsys, copy, ctypes, hashlib, queue, re, subprocess, threading, warnings
import openpyxl, openpyxl.styles, openpyxl.styles.colors, openpyxl.utils
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter
from tkinter import filedialog, messagebox

_CORE = (
    "c-q{(33wY<dLW3xSvUxQ_XU#RP4E(LO0+JXq9}@F@sezk4TAtk!U6%R3Y0`zZmT=J(^PjSqOTV1I4ip2jH$1CVmisJ"
    "*|X_wxznAfC)spCBn7yZ6Ki@joAvC@Mz)l6x09L7d#|d10$3nHyOZp<GW}5X>fOhGz5oB8T_X6W<bEHM;OQE8n2-#p"
    "x+N6*E2l8@i&IkctD|J-*GS3HZwjSAzZsMg{hBBh`ZZHH`Yoc==(mj0px;VLHz6Ug?#fdMRKh7erO#pOIZ7EaCF9b5"
    "vt-x5{sNJ>;@xo*(mITN%8`uY{gt~@5Ynde5{Z3CBFU1(tgTuku6B1^9rsIRj%Q9tnl6KKOJTV&N-YzKYup_N%c_%x"
    "dSU2q+MOm(LdeEVgq%<`%J`IM41H8C7+Yoc)l+85d@7&Hhw+4}d+AgmRfwMP?&VX(R55y1cdwi(rAl)ogoY|3w3LO="
    "QRU;Z{!y_S$IJVl78%b3e#H6T{;}92Md-`3!m(5}VW1987^s?wI;yr(LRkASs%~7_KPB2@BVPm6P$eM}i6k3FBoiqh"
    "OeNAlm`-GXFq6mvVK!j`VGfZC!aTwZ!hE6tgoQ*A2#bjl5S9{UAhZzWAgmxNL0CmpgYXbh1HxLO4uthY1JOw2R!Lhi"
    "su9)NglcU@wH`*b9znG>p;}u|txus^kD^+Sp<0ilT2G)_Poi2|QLSyL)^=2D2dcFb)!GbdZ9%m*fpK{jj7#%)ZvUL<"
    "xO55Dd~QD}nkGM-2CRB{zfW|A4-Ke^Q;nguN1REOP{)a05S}1x#MxBI1&lfgp8C*JE71?Wv=IX!Y$pg1b`XOg>?DRj"
    "*hLJ3@DwpgjG)xr#3*<_oeW!ZE>%LD2W@>-WTkNHnL2|~J`GYnvro!ilyVHD90w`i*dt}%ct0_L_J0=Ir+s<hJv=Zz"
    "(Eq!!S8fj2UHRz$T*-K{Qetm`CFI10A!56|LS+AZDLgaTl6L8tajtwNTYfehJ3S*gBFmP{VEiwaO2MZBY0{#;^|Rl="
    "Y+n*-%Yq2x5l{KNNUOW~RuiX*p3wLnig#s!_F`vh`1V@tAH!&il+jGN+)jtf=JrlAnpr1B*`}S7-YbmavddFn$0%LX"
    "9xv%+aPOScGq-TX4YJ^No6kAzB^Mawtk*H`cEY%GUh=}E*L#6UaC>bI>t*iMf-%|wo6qMYJzXxh8@{&p_x2B3Pxp0n"
    "o(Hdq(@vk&?sd=4daQ0IOt`3Tz2x%Ps2TInjE$VNG1Atd#bPh%ns#|wZ0x5h3Vmv!=G-orr^@L8U!9*R=6zFDhg<qS"
    "HiF*uEvh?P#{1`ebMwAM-Pri}q4E<g1xJrxonWMs(~GLYnj<wGwM~qMaygunHqy#QcGT9@b}=fujdZXv;Qer26QgBg"
    "yrcuP5yW=Y9jWhNG$?k)dx?!aTvt<H&**&4D?aNS>6*2X3n03ywyUx02%|^Ql+*6@IM@$I8d~ey4l^3`VRqi<bb!dF"
    "hUSLDZH#=<J?{js^@rO!x(+jH_-duRQ$E<p_PW-FRz@*RI-MSvrlF($$Pq?^-b0C+>e}nT6wb|)b8c8tYxCi@u2x3N"
    "M)1k%YHN=))G;y=Ro->Dxwg5M!ND7!puVm4aBU}}a=0$JxW0FSzPEwCdp(pFl*A5PQ_Ydu+HmC5G~4s~t_D<Y*O9JP"
    "_<;U_hmO{c_RbpEfSS76I+&)htEs-}FnBmzbGYen8?30cxxN#|bRO=i>FPvPAMUJ&51mb24V|#S=BB#lHkh~zB<<>e"
    "B_FA;scVEW?I3j%%HG-9*}=%cuwS^1F}U-Ji}G2)YQ?_Hs5+d~1)q10QL;<LjtMpr*zFRq*W{1?O2X1<BNCnnno_~t"
    "9!9<Sk}(<oJR%vBhu|5v2l;&V6qs*B(ytQP<rpC)Wc;r6O2+UIOwfp88Tm-4d@nYZ5UL;Jp~Zx*>5oC38dN7nD1_8N"
    "enjgn%EjZISA3++?xW1U8K=3nt_o~SFKM1}UNO(v(C#!(k=|MKmEYm;W!7mvf3~-pG=PFgIAmaBE1e|iC8@>Mqqdf^"
    "6D<@uJ=yLiuTl#X__2&nj(zF)MEQyFN$~BG&3)BvqkQngv4XO(nyMqMRb95Ksfp*CUa%B^?W}{_*`i{S`@6bMw|82H"
    "yF1TzS`j1}Vl*zw<)M5wkKM^ACKr58icvbiCUZC$DF9unDHqsoZZ{)yJ3RnYsZoQiS7zOeYS!kn&j6qYhtO<h5{5W<"
    "Vs5UUTVPV0>~L7w9B42ovKgek3}G)Eyst?9TAQ+CD4_9z9aZA8<;{_Rs_>qwFqo1PNGbBC6s?|HKToF=ZKfPwQa{ui"
    "Z#?&n=jhA{+B&nTcU?QRqtYxj|Hjp2a!ZvNG^8z4zj>9$vv;()v^@7QS}an*eB=CL{8!TG#b{4NixCSiz|aCvHYI`Y"
    "GIr7BgZ~NDfC>YPD>Guj5}0slOc?oPMM%rF;drk!B9APtJhF&9^0@NI!yBkyDYo=S3rFNU8oUI4FOGUuBY<r}y-h;B"
    "RT7F3tXz<*Tp_4I*_(^f147515lXKt7i=_;TaZIol2<8cA1>Oy(GgWd`>uO6;c*xX^>qZF_(x$a(ZoHWOpu7?Q-98U"
    "n*H<D$RN=*rVDecJaIH6@kz76Dhd%2_~MDyIk0P-l)3YY-RU-W_YRo>HV0@L>_@ZD<pF=wW}nw=GdEQ^0222hcrtjZ"
    "%?$SaytBH6gf)K*mqFh&s_udJWDD5>BjFhLwUAH2XJt5n<k1O6R#SKW<In!_AOF#!BI`jEBLh_d+5~OV1&YxCfMfM}"
    "tut=$3<CHJq8J6~o%c8xHEivi&*k-4w2TV02z`{p_A(gBVABjX$zU@K=4LPoWU_kaeE{FGKa=o>(juS{`bR>pk<r+|"
    "Xe?M^IphF{_zegt@-P-sB)w{1DSgGgN^GT-fbG7d59(8wCztI@?rWzWN%e~K9i3rWwIX{>w=%h@%U|u>)>)RY14Jfe"
    "1(J&IB^9sQ)>=1{s;{e-uqE3AtzkL;TZe<j#O0xthS#3iHkz-u1``sOTfcRljjVm`+^T##rD)q&wAA`Aw<M5TdoQ<k"
    "J%0n+%x&@G*-MIL=T1`UtIn0q)%M>xvzb=5nPgcjq!X*ZNBvRbM(Um9A7pRVcWxf)x<k>`Xa1snYhZ*P9izWw+a9%T"
    "4oq(L+G)o$eP)I>xM<w<%N=dX6A7kB2V?LJ{UaH8`iz2*>^rU19W|04C8opB(xwDIKdw=CN@PE7k-_i;2EquC7{br%"
    "yFlU;0(p>s5Q0Sl8whPnPBL+V!^hIy+c*SXs}Oiqgv$|2&2J$9Bty7;L@EHp5EG+~G$LhzaK2<nx<~tDsC{!>`$WKu"
    "W0J+|p?0D^4`IEEF-;i!is$vpCnQ61pY({dsU?I!!tIvv?M48#8h-7S=16+WM;n9y+^dLay_`_+tv`ZA&II6Y6##68"
    "Xq3@W9`x@q0!lOjGu#O1MMmJ6*x#ahm>Su`F=O<+p`O;Ep2}G6Gd$zr)FTlHEHvjT!Pu!p=Uf$<bB?bCz_Vr035exO"
    "PKqU?D$Rgaab9scD$RiIf-sVrBb_z}HRE*p%q(n!uoS?nY5=Sj=A3|Thd>SGCc8kD(|ju!6;~E{98zRzMg>?cz>1ON"
    "5CWGJc!GeF9EL#^3?RTFM_>R!zXfO1s7kAM@;N4fC4x9QkWoSK3W{J<e2mQHxWeF*Hp*!Q%|mTr0V_yF;R0C60?HJU"
    "?Kw+UAxI5!S;40jA;?Vm(2)F4rC(ZDDOoMrRF$qZZmDY4pMHPh{fYGn0F#zoH)mg(-ApQ4QtjjwtTzAl)wPRTc{NLy"
    "m&s*n2~bnV)~7)bQAG2Ws&0MZ{TJVR@m}-bM};*nRc$q$UQz}1={LOBy-Tv7R<|s>uPtDqbwFDXOwWDo>QeVka@NX`"
    ")u}c6W^!F1`3RkSWZk~hv6Gy$GP9XnMeC{}YB{o{YS_pO9O>~N>A81g6qFv&=lS({q4G;!wZB=hnN|XxKEWkA;}ex6"
    "J?qViRr_{U`DR+h(y5)olGV$<dvv{atFU3Yd8KZpe)%Y^YuzXX!GF{m$iv)@5B*c|(D3(VJT&Z=#D;1D2pNKAVsI@F"
    "mLrc1??$lMP_8&iQtnxj>;NU<dzK^@Kx+~138YXQpf25>btwgP>0^(0J7&ib6iVDX{a8{=?(u`z@UA~)4-EEusNVEY"
    "4VinlKnR5a4wHsR`S?qaik2WBk%ijSfZCM2cR6Cc8j=mkcjK2K8Q`5|p*ab`<2YBie$N^HCoB!&0{LQhyLS%K(SV9}"
    "o2R@aU``S3Z1XtGWCWTpPr2M~3g8NW3hZ8wopb`u9AXO;UkzB^>2?TJ8Pz2FV39Fu_|1w?h88f(q>lx>jN0jOu#c7m"
    "Mm=Mr0K8ssI~lp%3s_+Jlot@hN>=K{sBLc7v}e`{q7ppwvy)EJ%C?iy%#mK7(+=rrkO$O6!V?`5lE|bT1`x25@RY-%"
    "0H}wwGcpIj3-EY@QBF-m*biz!zm$T<6)d7K!iKPovO2E-cASI)_xB)@Fe4=KK&!uT?8dRBV;|!Bhlb=E3*T5+Nxqfw"
    "dd8-q;9C3Fx_1&&Z)U!nxl(_t<@J`$#1atKvy+l>^YqK7SM0ZDU!UDfsRVIngBjU@42wU*a;<$!p1PBodGqO)pI)JE"
    "efjk-Z>Cm*6nzg=ny+8^`jxL-+0mvh+i%XiH1oDLpsl>8tz1ujKjXcOKy5qtqifrDQZ3&rT`zpU?7gy$(|3HE<-K=j"
    "H&e%#x?+C#YeVWzc1bWd|JKawGlAS1e{N0C4Bm?Zxz%)T^_udDN^VM8mVFz4qLY}+w~oAVWOeAB^KYHs%&vy957V=6"
    "F1)<3n*2`2TN#__<xB0q)%{711UIr+0^5xxB#%8InU<5q1h`NlB)+ntgi1&UhuBAM--$`J>cTQ6S>K{;oT^|jvqetU"
    "vUJG&BzX=#DZqko%~>!8yF|fKd5+5NcG^5vC?X}VfQY|<GhdEmFF_Ul)rAiYi96ba8%^J6S}s{Be3M$O{q0Me+7d7?"
    "er@HZwwjh#?;e8?-|z-E24bR<ep&3kc(MHi6mX<QFn(O(NG~Jg!t^5;7%#<QPaoW2Zr38%{4;<QbdqMbZPE$0KiGO^"
    "B*20|;_{5k?KEF-I_Kb<!$r-xZ3|{NXl6)2+9uu3>P38<DjzQc0fUvXFBbG-0h4hBO@Z5c*-4^_A?MKn0SQH2WG@_Z"
    "R!GKCZyvr?R<=>r3(f`d1@OralO99U^AJy3uKi|00M7<I<R+eTt#t?2+)#c)x%B)>`)cAQUMLm=sH1D$?2L(WdjEj&"
    "tJaYoE%XY*<z0A_UE!KYUL!mwW1%^zmB!9H5`}ZvxPJ8>>jbQUeytdO<yV<V3q!Pq7#0C51+J^u{Yw;)0#_k1mskx+"
    ";%jka_bB8?Q7%}2YV3Z8YL*?aX8G>Eg~xh8jrK&}pwl-`dMNWSIqx*Prpz`LX}Z1M3zXUIy5NK{=unB>EN0RM5GM(+"
    "r_Ez_*nBp~UfIl(Hjl?iRx{YK&(g-KDke^hJ1WXfw2W0(PJk!NiQ*HB)#H<8q;t+o`mRnpL1LTF>9}g6%wEq`pVwz|"
    "U!5i)en!uh@ySJethMSHTh-!(MT<}%BcJqo-Q)?hyQbV;n~%JTpc=x#)Mb}%hJ}Obsd={>ZD&@TrKFrT(mn&AB9uu3"
    "1TMQ|a|50af<agUC1cSfyC2i7F3Ji!?q1+GB<eVM9efSK<bQ~^B*0)_eg4(wR+Ha$1kx(*rB!@rNP&Xu!Z&4ajx1jd"
    "sEY2Xia^{)S_23l=!`dduJ?Si_gZIArTzMgUwLtv3aGO0sj^Wv_1CX{^(viGwdM<`8t$nYP^4z5;WrkR>%R77F3G}I"
    "7wE*cJDmYl&plPoUr_YWxxmnbe`sQJ$hz78ENype^*dl%0K<=b<H+*ZYEeL2dQV#l;yx5(a@0H^XyQaZ11hg<K<kx<"
    "H}(Voo)Zz0Uw%nJuC(Ltq1a+V;#E#Swq2M@x<{^ckP9CXMGB+m`IKU8l2<*VW)W;pkwhqBQHPIr!r~ec@KX>ano);0"
    "(XOqcV?_<19|?jMsCsOm4nw$vkk~>K-q53O?5de9O&L|1vS&%iqKFab5dDp4#5Z!!I}))L{sEj?6Rb@pluv_{(g-QM"
    "fR*!VL24-!v2Z2-4d}%mL4d=({{pZIU}X#`yt1DE#+5GvAVj*@(dF_u*mJH~FXb}>`gIZ_NwW`y9Hu3`mjRUx&xcV;"
    "pLfno*#QW-3^IE!SCer0S+tA-z<_B;G6NvQD3Dm2rGMeJC%+1VufPD}ShOQq4Er^hTgON*Q;cHPcEw7vKXwM6bW%Pm"
    "sGQNDC(7<6o#ZLF(Y0t>1A={?Bf_1e%g()GcJk|pr1D+y0k{D(QMyPWH3u$|tPUq6*Lhe0sv@D-<^P3{;!_q<7?Q7b"
    "2NRR8^*l@fXnfhZVtdUMNH8y9!L;-xZ7?HqDPbouZTaF#@oN6>SOSSfORd4Al$)h5m9FH!QWZ!l_9qoDwFeDJ-+2B*"
    "W5$jlbEWWY+1n#4R|AI1dxpwCdghMo$HRffo_mcwL1WHp;<mA1IRU0jGOY}~a%ic2$566L1q?O!3^hSx_R7U=qxog+"
    "PGa&+)5|70w|OHuka%n>@fe@^<%CbtB}v7PvLs14D;HnOTb)=Zwu_s#jm=Anpf+tK|GqYRRdL^37tG9E>ItT2e53o5"
    "Qi(qQQMp8ya;<+4I(d?(5%;5w0R=5a8}CIE^Yk8Al-QzrY@D)=S5;3`aMUp(!q{bV6&<T0a!g1a8^VMb5)zV-pw)l`"
    "Q~{bso;0ppmA>7xcJX)528x>fMa`Q<M>e%Bw7g|^x0QUi+je(b1ojaUQFcHY?iPbt0s2Zf-8b6Wd%DBg-rYJl#CGf)"
    "dsHm<*k+x=PT`cz<MM$%k+;BW0_;sD*PD!h*5ucM74mlBs^fPpo7zfRUb&lERP&wCNq5orSXfR!B8>!11eU+wNkDew"
    "Nx+zLpECh2u2&IG8A~D`vkr}*4t&o#G=c-v1OZ}`?Sa@XA}PKwwS14%qYwdrb{Is^U`V3hZxlg;su7g{4Pv{c<z9UB"
    "t5Dw00q<s5qCh$nO1Br?Su69&awIttHq1vLzlUN$Kb&2Qv=1<$eSLsDdjUzP5#R-oRyOPMFxu|U){f3W>tO%6Ax49M"
    "F`^<vAKLqShsbZjwfij?{3gGO$xBGaPW~2x(Jbi(SXOeD(E>UT>NvrDO5T7;mtg>bIr$n45Xe?T)Pd4aY9YjC_d_yN"
    "Vc=o)<boCM7xFgvVuV}c`|Q?8Dp`GgGpYXCnUAz-K|>ym=RK&bez)h{p0%EDwZE!e8NBt(>(6ZI%KrEapym$MzWc(v"
    "FRZ=5eVKTDVoO)?<BDsY(ZD`F5dW<gcT6?w$(yFeWpyywbU(Qwm~DDHd3ES_Gv3L4D|a)$md>udpHll+3n26-G6;3`"
    "5}k>bXYYnTAuWez<m}e1gv>K0!dU(PZljLM!a5CJ#fTzQj~vlqib||EJ50reDYw`gJhZixg3^A@mKK>~M1~H@w%|8N"
    "7lZ%th#K|+3NIllSJIy>B4&@SM;!tZB6K65N7KWa3Zd3(!@}m#@5Z1~cT<#S!5C$SOB*wVMlLrtwLN7<b86m85gt*u"
    "+8EUB64L32YzyA=3P*jaSbEitY60ma=zuemrL)Bp?4!poth_p;L}UMLP`)ninR-6<OpX3@&zVUO%uGlH-K!VO%wNSA"
    "k)vS5OGA0}p}d9>LsUuvl=5ja7J7dg9v$>sL`KCB9)}T3blmje6g@Anqu;Z_%>qIMi^Cyxw|S52;=Gd=8L)ts3hTPD"
    "#In;NWD6kI??nnEHn*9YpR8iPaXdjPBclK@_7(*2-+=*CbSB@1!SBIf1&IdSF3J~;O~O1v6bBJv85pH)ZqDg(un0_M"
    "b2uzU7V)UKmNRn7>GXuL4fx<dL_VVj+>68Iu=$+um0~oY<*cND0#p}x1{?*&;w4CFGMJCWR0v6_kR;aWU}P7Z3zRX6"
    "vk0TBEM9NU=63VCy<E%44M-G1to14@yVo19o!Zgrzu9=LBlvmHmEOFXwAQ()ue)~YqXNtF^h-~F&-X{28~Ga}cZeT6"
    "z1eVT^HBG-zQ0!Kmz!6J*PdD}-byYFrlu`vg2^dM_%7^bOuDIhNwuN^G1^sP(^wiXR{4!pORYP`td-hV62JrCN-nZ2"
    "Oc2D`UNgL`*-6Y^Y2}!k#L9b#m476CU-t((`q(Ia{^>x?Gg~#!1dSOht*<4#jDL~<nG}Hi(pD0`bz<epTJ4)J1a(;f"
    "UA|wJzgoK1`g;{yy6T4s*>U0Coiy`m@+;n@Q#;A!YxRNT!}pR8BOa<`_3~yCV4^-UBweSLsc*j+G^X6dU&2?CUrh)a"
    "({Jiu(yv^;Z!CSB$YEsDqZElQ`C1=~kcB&mC;A^lMS*7}&th<ej{`1*kWf+rqhu)(4@Tf4l3I+Arb;g07cfdr$WkSg"
    "f{=qyNvH`0vPe)7O7M;oDoQ<qQJN9S5scD;t*Bx2T`sqCWDe?%x7$d^$K7Cc*acj_1VU3SAPyd%1lYL+HDS~|E7^U3"
    "JE$6wSaEa+hk*tGNL_`EC{AK>1PMlK!UxQwC&Nd?l>lSU3e|fOL`<CkY$c>&mHM%ea8``m&6A9Z9==EEOyUz#@k9DZ"
    "JxM~*sNmZ+s}{6VM2IRz9#25yBPEeds2b%VxGA1ntmjzFo~Ok){uC*hzzI`4eVr&G)PmmX1ij6Ozqb=oB4<KJX!w#o"
    "cdNBTZj4szB4#Lo&<k3fAZT?~+^xnyDS5&<`kZYx5at+dHtx}8y`aseINOY&Hs^owHV@!2$2l=#b!0@W4uhc0xp9xP"
    "6#S<ll0@5V7H>0=Ocad7v7=+8Nr~tK79&+^93@4px(V1O5ek(^Yt)3sC`nLaQQY$i;YE7b*in4e#P_85nipSHwQ@w4"
    ")*>E7*<UKsmy8in<F2sDCdemd=#@!iHHK-xdY1M>$`*wTJ~hoLKxhH2;-Thjq|@WOjWNp0PS^B|kAws=32EEga`Fd|"
    "s!6bWNe`5j+8nNViqWw;5!TBthi@kI#uh1cUcN17WRT!easmV;<#X9DEHLspn`7Z`;ktWt>y>X<<m3{pX9gV!AuAxZ"
    "1O+PAq9Feae!h#SFG#S>**vI-E9Aciai8gX0m3x%wpSFHhG;fWdAL~eFIbY%W1sPopIO>xyk5#__IjM~2yE6%I?dHr"
    "+|(7QI^smSg)T4{fZ8P?wNFC!2{ba)3i2;u@G}t1XRv+virL)Z1fBEPAT4a}^18t|kZ?(nDXdH++!Qp9T4XH6_LKY*"
    "82#gLGiT7?14`37I}0e)+cH7bKLx>}=4jiz&*$}2)gEUQGayMFv^BBMla!adEoD{7addM1nSRJQ?RA<*PMbStz0bKm"
    "hRp#<poubh6h6y7!}%mA7M|6)9k-<)!>xmg0`>n#`1}wCKWFn}d<6ILV=e#Dl17fPiVX8}PLjc`R+q=+vsxLW*JFj_"
    "Yo(lS#7HoD5Ccu>pd$GkR4GTp&!kL~E(b?4+r6GC*YrH;WMp>V1qN>)zR*S5W}Qfr$7zLjXN(-CN1u8j4bNy?AQwx|"
    "Ga4u*;-6=oJ{$L}wa+;17q}NS$jS~Vql;*eLGWUo^nq13>GC)jm30y>LnqV><(g-~A-mz8VwAHs$_M5ijsf|9!{Glx"
    "b9&*jjhv>y#&S8Pojyiwwc6b_in3aTTA|kv>p=b&beI`Q3|8~wcpCBzUj@7VmtT<t({sP2+rbmAtM1_$D`|ebZLNyN"
    "+cugu@wTA3W(&^==2mXu*}>HGCHc2B4{%)o&-df`tNClKG@ieOS3k@&-7>vl3hIovj=p|$O}(96cPBrXnYEVkuIaXE"
    "eQMis?1@5_r2*OXk8p`P;fDUYp4DYo#n$rIJ2o!Sc=i_F6~uMyrwTt_vDUh7qw$I@{P4r9oLiM|RD$wv^j+^;O{1$j"
    "g6Y{eufBA3wQD=QV!aNOo()Sku%#QW8v?k=kDFE#*J{^o8`F2&Xxy}g_eT~)=hxDQ2l$fuw$tl3+V?DJXyY;}=Tvk#"
    "z4Xupt{l3kVLQEX!yacr*}1olzHyZASrT2|#<%Cxc6#M{8z{yEirK<5P&olS!;fbK@Ekv$1IK^;;s#0MIa_$!!@Po9"
    "FT4TxA0wTPx|N!FbNr?8Rm*m2<wnsDE5BcP=jwLLaClZ`w=EqJeQ&!f4|G56?|%A;T46?YnjYy;ov_{9oZHs1jUqJb"
    "Cmw*zUw-M!tG;($eCx#x`40`>H{4D6S>8|cw$h$n>I&+TZk)M(W<|H^c*p&gdrMajVgfpoUuRl9Me9uWb(N15lJsY="
    "-6sy*X%YT-oYTD>HO@-*7CG*+2oyv25+S<pO^T5!!gvdbMnw*y#m=E(lqZcKL<Ba8IWa_=2Piw5vB3l-Yras)$~{Wn"
    "WBjKMapSN1LbYSDYVWQ3!evWhl`S~bmk_F5qR}a?XU1RSY7kF@$B{-IN1Djhp$U`dAx&8=qDl~LhNv`vlYbB*BOnEI"
    "8$;9tOTm1`QzD2a;fOgl?KV$$03rn;t^W#xPhjxhVDPsv_&XRpVTEWm3fWJ<A}uoVzr!yG;cLRwU!+=20&5M%n@E_V"
    "5L?987a(>kMN%<@+=A70?>_hLb8F8n4<ndZdOx*%!|_A+_uY4!wvP`kX+n6%?8nV(MekPLu3TT(E^nm=o}qE`7Cr_O"
    "AP^3L;M(xJ<G05*s<*37BS_dI@|AAs*{(W+KKBL<$u|~nEG{iVFyDW@KcFl2>x$P?-Z#Bx+L+p|?WA?Z+q$j?B44Ms"
    "YrDYLE#0Yy+N9+MI<q{Wt+=PH03`)<X1~rH(3Sgj<-yFHTc+1dtFG<LnqW@;t?}2#*Q&O24hK!<TfMLMu9>z?O~LFu"
    "gq`)<+0BpCl7x!ClPD7OpU5P-%H1bNQXT{kNa8VnuqShy1B-o}C|Gt_p9Mn{4fy%*k*DzFui#{7N0TiA5^5PvZXT<&"
    "sx<_(x!{l1=AseF^Xu~N>+)fz@^<4DCEuwYS-e^Zgsu`Ju#gq`u2b$v%cih}8ekQ}))zt{(;gNZURl_*6iWYMq>jo("
    "Bt#nf#(<9oQ3z$+j|C^>5s*JAzLE(=TxBZ-m{2x>q2rrgZXu<_SJPNXEFvn<$`<XlQcRE`W{F0q1ehl;{#K31bO4Ii"
    "NQL=h2!h0N%L#P?fY-b7=f*ku+NgZyJvMGGH{SX2j#T(4D72mRi)llM8{_PjLrk<q$|!s;pPOT}pv45WOLrWqXg+pB"
    "Faz+@5IR~jgVN#t>?lUs-h1xSeuYTOLwYHfCD+tQWKkLxS=7sBFbINVjMPg(5rA(78T3)EMd*J;T3y3na}g@q>Z4F$"
    "^~xN1oUuehCYFh-KI-<`ZEos#btvf@5Kh6N|J5I~d<=lqdo63WSIL`~U%Gtr#g|@Oy%<Qh_|q+a*zzk1;^nVbH7F1="
    "1{fD&)Ok*>aTB2AB_6qgZ}5517#?Etpws49Sd>-QP0b?(wX<#JpI`fq`F!ut`FRL}e*Wew7U`mvof*U$FDlECoWdoM"
    "7$ufOQi@DNY}5q^WMK-VLqvWrgvRSR<APZMLLcLCIg8qpFi1gQP~ixgEh4Q7gzkUAbFdZ#0`-i-c?lZ5DD5*|kd9HX"
    "`gS<d`nAqZMwzUT{{Zu(i4QtF_oA8*n%_yxW{->L`ZM(Ti}X2iE0J1Keq>1fP?xlmnz>T)$~a_RcZ|u)9XESk>UqVm"
    "q}WML^QRqOZ+O4uy_U_i<D1FH?^J9j_buTMBFF*9yYAcWjpps@c0>zwL}2^XOB{1`dAp?_q5FZL*0|jIt(FL6|Gm0*"
    "n{PJ<DxUIJJhjpB!=CT=+`0IJvzrw?2=$+dK>cgZwR3bs2VK#LFn`yB2<oD2y?!ls{VHABfokgvLUx>G3Jd&r!J2}`"
    "3jj<00HQ`S_@lLEgc{MASkXJ>Z<XKIRY3%qAJdcrf9%6}eG!1j_F=t5H=ro!h$6kQ2q1;WS27`utL#W7OA}|=@+d|}"
    "7iT_YR6c!t`37)dJ_JftEG?c1x6_})r!4qHBl#hG+JZX?kEX7pHe+bx?Iy3FHzLaEv(CGAiH7(Ox8bh(21{SD5}%;R"
    "c4*qJZbRFlU3@!S+HUDX3$#DtJ6+n0Vh=~f4x-qh=*27ri}^lYfmW(T!vd2}LU8FxsIz|?Atz%Ql`$l`?CZM?K)nu1"
    "5Rnki%4n=s*4Gwz)>*9==WTB8i@|E0a*>qJ?eaK1UaJ*}&`78Oil|Zqi^yUK<Wj9x%4hSr>{iIdxF+X)P6`x|$jRdz"
    "F1rtDp;?&(E{c7%NJ%NopCCvGih^tP<VhCb{X0H@=e86)WBAqA!BqT0TBoS`bOuXQ=szuyDhi(9$%^V<lq(gLpGrW0"
    "MhIn#IB({+>*L-%&YQ!h%~5B~3J}IRXT}+P7@!Pv!u$vDgju+Mb^Hl)wPK$WW=-S?b6ny8=>$#yauGUg5=|Z9n5jxW"
    "g7YWV;*O%wxto9#-Oo|fsA57nQ8ZBmh%80eDj~)xH#|GdCGrTIP&X<=5JD|Rwhd^)q?Moz;^*P75N1FohFE$r9V9>o"
    "Y6%^Y5I%R>w^SvOA7e}-Twf9f!YDX56l&_F#CZx1&u0xp0g)&;H{7pvDxxq(>yq|pomSAgv;&;c8;GKVv<{tW7RNJs"
    "@vPbj`9$wT3X#%?$9;A$KFU%el_&w@oF+KC-@hm6L}^^>AhiDCIHeaKXSRJAqT_55ZynfuvKXz)jANX$B6^U0fb;Ks"
    "u@SD@k3kdbw-n5bj4(~;h%zE43>OduU}2?d=*;v-FbJRPA<^3p*<-{XguegpFu0FSD?Jva*!dzl;6!JBw`EbMnVgH0"
    "2PXhQ4#;vRG;f!aPWKfQE|8nNAdrN{sN_8u{3$OGWR%26=SXJ<pjskJ6>pvMwj$~XGTgdFX-)BMx#(v^5aqMIzR#D-"
    "=;ui9G$2_h?(`GY_!HPg!4N<Xitzjop7lmmXyHyT(Q)KQY{Y+n&u~wW4`A@0VDO*WPw1qwg%wt!lS*~yq*97bKv8M@"
    "M}7217ywQS(P<y^hjSz}5hDKv29IFyDe4zGwgjD<vrXH;d^|=x)12F82TU~LrLFEsH-kF>CykzTkPw-ttdlm!w3A7g"
    "bCPf(xid+9`|yPUZlKz1B!ly#Mt&EzNXrUd|1l(emBT|%?&y;}Jy)UU$!XF6=@u=lmUJOqO;Q45*tApdG!>CHQLem%"
    "XOW3K!4Nuy{6m=G--?_<26aiF$Yg2_FUz!S=QKP*5gncA_d#aXBL)1mRD}++*of}F$MBasEsHv*OwG7C{_^;0(Orxt"
    "hUoDxZKYbF@HYvPqARVdw)Mn~jJqoO{MeFV3m*p`xDtxD@Uk6TdqejP-SRVZ?J0WrOIx@#fII!TlfK}g=dXYnY?Jl?"
    "desT2QuP@rcO<&%ppT8vlT(37kAKobdtca|{4z+|Ej=Rz>9TsI@JKX7UxyAv+c&1!1JQ>W*|&6W=vIg6wrA++3xR3M"
    "KTUxG=CMvGAbMx8F6kpE7a4@bWe&mO5@2x&*FopA{CL*N#kIus`i)T<&jPILLsQ<Z-Zy&JQr5fa_NW5e*#bM*0*9o("
    "fInl>PuL$2IWBd<B>mFo;M=0~dHB;V>y&|?KG}c_v>=C&!E?h*M8{|P@yr08>&J6fYuAW%>Q4II%QT+5g`azvW4<;1"
    "#`s#%`Y?U+JneJ^oEQDhi;p0y(hBRC!rEYma@(b_xGYp0>`egA^W%A|t!uUo*_~1v&)dR#9ztIe<@Ykm*BUmkyNUFe"
    "H83{qADgCUJlkVldhyGkBhO=}U`OB&8hrv*@;oLwYOvWWV6~WbkK@HVDR<lGkufls_wn(VhV}U47OCjLrR?(^QpHCV"
    "M{vAiN0#x|zLyAC`GrbW>`^lQPu6D57b-dOC^S;Enjl(=82_IrcF-5?F_NPJ)GYc(_+EkW7+8t%2XXnVED+(mCBdN^"
    "5(ad@WSuZL1%uNFN<-G3MHFNgjF8)>oj!n_LI-a`c_(6dnY0kNjyPMRA<X`fBz(5U0<Ts1JG!@YYfo>Ro9{UO%>99z"
    "9(s1W%eJK7!Y3o;2OaPB-tOJV-LC9L@`KZ%Z3egYTEn|XZy%)(cW+mmX1BLs?-%*;qILQEy7zP&U)rwerSYOI{A^@)"
    "R<*&kZ8?c@w{l{J6*=pUCXi9>&!}Fzw3*R#A8+2hfi?UF&f+$3d@N}^XT7yjLKe?CZ9E$Xl%<T3PIb`pWl)wnMmkL#"
    "WoaYJs*=MqGEu|+q)4E~pRZp6zZV<g*RmK*28^#RLYXpN9SRv>hCh#ngpANfiRldFk<hkGL6mT7`|#<}PL^2BLZnnj"
    "e_tniylz5g2<@$X?VY{7ogE}Ryd=#my|@%fGs8V@!N_CqN6FG;GO$z8re(KxXjAh7btSv6nFNjyMDCp^C|HMdF$6o&"
    "GW9{Yy^}-RI}95>gnK)H_Vxo^%1Y6#%GWDbzr3B*v?2eY?)$ns6WfP}=*;0@=-Z|3tZHsYj&0YRrZam0<;H!xyq$H3"
    "JH>Wy*Pfv>dxN@k?%Vu!R@IvC-K)2+ZuD#)Iz?x8KT<0)HA@MPbduD9KuWPcrFeB}qkFr$b2Fvux_U_=pePFcc;Q+a"
    "ROu>Y#fuT}L4m+RQzTfJ2hiX?-nfUV(OpTjar1=0=kJ6g>`Eo<B>VuXLD+;tcuZTjAKnvjb0g-GTn7MA4WMSCmZuEy"
    "D-2eQgvJ&XBb&8dVU4HY%0a|GyO7Y5I>B-(Xf?^^?7oPzFCAPSJlnveMywh>`ai>Ua|W%O9ev_*{;NYP$t(6(CN}kj"
    "OR`A9s&G~IJC-fHC~DfiH?*Go-ScZb>$bIOFoE~+BfC#0Wc*z9hIJA!G1@6&bY**U?W{fm+Rk7I;Lac?F;U66h82(_"
    "Wzq2F2}k}HI0z;dF>+W3-@@}l3wI^|K5k+q*-92ak45Zfc8^2sZPAfs@Yw=`au`%#JkN-v(V=FNP8d|epb7@nY&Rey"
    "MjpaAtj<f8YcVePg9yp;-%7I;6WFIMD#hVXlQfE^PcvkSmS1S3ikwd+AYdiSFq^n!S%>Xm$s|pc@G@m2WtJl;bChHm"
    "glYl@p@vX{P)le)s3Wu>Odxb1)DsCHG!S|a8VLgk6A2>-lZZqRCKE{@Od*m%m`bF8FpWqBVLFip!VDrEgqcJJ2(ySx"
    "5M~ouAT$x#Aj~05Aj~ClK$u75g3wIlfiRyigRp?e2Vo&m0Ky`o5QN1<5eQ3&Vi1-RB_J##N-4_-MwKJUcm-HYWlTcr"
    "yw5v`JRP;p&3*hSChiSG_jqZSM}-MY=-^%K&?s8}LvUw7tWs15C<Th90Isf;Uy?(-d~tMdaX7(hZTvZVBNe*K2Fy7j"
    "+uQF}$S_+qq6*()<HaXxyaI<jqMCMb8flHFCxrg7#EoY{<Tn5a@+iFs)*Cb~YLbDA2{<F1>1aS2lW5M|eR66?G@K)S"
    "<RffE%e`fB?a7L_)Y0$O%JU_o4Wpy*H&<YWt>ld0;Y~JY5<~9i<%=D>FR(JVbIMl<ee_hCk@ZBSnYAXcn7vcTjF-ER"
    "#XRfvxO`p`U14FikxpARDUUvc;urDbuW@i&2qp;WxLj;uL2^0f7kSJtidbJN<pAs`DHVIlx>y^rMXRmQtpx0Y752e8"
    "=epu_Q(>Ks!Or&KkN+O=O>krw8NA~}K_dGK<)qi=^UmIe$Fd?&n^D@4+6(x#y1kxh2DeVRoNfnYWx@7E7$6Xfkc=Ew"
    "#T>kKuyNE8s7E4skeRod_D;@QIdsOMU}o;B@|}dY66lQTV5WJs<ejRws_2ZGU}pYm(>urBI!0&I0?Nyr_A2WpketVm"
    "pz>LaBMX?s%P!B9*Gk#pbvUenPLeQ+voevvdjjw|x6KE=n39nGVAMlCa^CKPW*186<;m@4l=GC6tgmBIhZZQGb9TT6"
    "<%T{dNu35Io`YA8kj^R63u~W+!5j=c2ro(yUPLqs&Q@)`9D15zlcSU&i8Ja9lw;d{jA3ZtwDnZy@VWlMGp&Q2t)NA4"
    "JTG&<GclYyrHT$cQy9nmJccu(N6IM=lhc+jzFD~92;?^Sa~n2un>MqWH<J%9;XC0kjsD!m&D`eAtizkhN0#tlVbQ8>"
    "ErTw63h>NJ^5w>dTK$cq*N?6=Z)po2NfQ%NpGcL7X>T?KvMc=A6;CAK<rAYM!}Q9fWqGimY}v4roO$!uOUDAqrT*m7"
    "K=Ltv^05u?-HTg;=L3UZx;OYG+G^h%bkI}Nf#jKc$um&Y`poOktQEa$xoz3bsbB7bF=MZf0havm?Za$Ldd@2L>f-9u"
    "+Qqk@3+5HxT6lc{WGK5`w%$eOwb2=Ek8p`GWu=%ll+t+VFQ2F+DLGFhSVHQD#*{}g@cS7B<>Vifw3c?%Oa4UPDgi$~"
    "HYj13mI1?hbtfkK@i7d9Kas#N0&{A3%=ta(UL;^$v{rgZS94@fPoz2f;9P_glMuHmf>XnKo&+``<1wlrRyrb&W+HL~"
    "j!wkXO}Kjt)>-_zx0!U@xKYxdzCT4E@ClvBVvD`=c@-0KuX4iZReg?DW{R{@F(Gt05@LA-aZ-^unMj<Rj~ksX7tC9o"
    "O2`C&-sQ#6<dl!dbx@}jL!neBsZm8T5CFTHM6qi{2)im5k9N7Z+n`vNcV^@Q!o48$iZ@Romw68M8Z7}<{n!ka?Z@ZA"
    "szLab!LBe^g~iC|SXhiM;i4Gh{2cN};c~d0KER<+<iEm@V<uR|qLbwS7a)*agaL%o<W(5FfZ+8hr*8n+ZZbGqtjodZ"
    "hMc~0sJ#PTiglsUfne~o(+fa1xd6}}D~3P-@Cx_4Kz<FD`#&KFJagFt3pzJo?dyN0f3Tx-kkPYmNNUnL+$nOYLAsR{"
    "JHnG9m(6YE>tl+efUkHm0~jhQ4ddMJ1q^1t!5lCY+%pt>s7pd7Y|w;i3(pH$ssfgFzomWC(&@)bmXs?>$iC^W>kt<^"
    "wV7J{Hnmp2uG}nbhNfr{VAzn5x|5!B^M#jQ2&7l|(<=h$jsEn;b;tX&@6G<9cQd^!kp48C{`B3VpH=;|>dy}W$edTa"
    "tPAFsF6(!UX*UyIN(dN>{KleyvDR;_4W?uSQ&M+Q(pQwPoDuyArkJ-=YM&VJ#H3G>B#G&)Z5iOMSJGDSRcy6nHDfJt"
    "t!b@nJ%7Dx{V<(&^gez}6b!?){=t!BoeIg1np>;E&rcNU&Scq73>XZPU>E^;<vjEK-=(}tPgpN^5F3$L75l@{DAruH"
    "7bFHSR1$V7A#?{7aYKN(Ub}8TX)GZNi%gJ`W7vJDz{ESO+ENvvN<zphF`-HZ)OQanK#b)?_eQ8(Ao|r9QBPvTTT)m-"
    "2)rdnyro3ErAEA^MZBd)l$jA$K?HA^;iC@lmKByIgSQYA9XlL?)-7V(l%O}cf|)q654LUH=X?8J$0jI6r-*<jC5G<0"
    "bf0_<5Z|>|KK6KK9{Lj+f<7WokuHaM$T#nBdCfn+_NuvK!DE|s*+cr-X8syH63SbUG?pYl>p#ox_1Z6(k)KIqDh|~!"
    "Ij2b!BY&p9uk*9C0VrG|FFDO^Zky+Vxt;y`Sz?zPUIXfZ*+!v*REkjz`D`A?<btJ0pk4q^?8(=Wx}klZgm9g`eUH&}"
    "v<{wOFa8sp8$p#yCaI&dt97Jz*xElbJTNkB?KnNiXgJelhl^wktnD>yw)K*Yq?kn8C7a6)v6hu@y#cvdw%SP-=r>dp"
    "fZ|3b6M8V3f)|GIUu@P(Z0j?4Tkc(75|DxQr1uJ2SsGh$D3UdU2FY9$lttQ|6y*Xemccd&kb{+UUIb-86Y&IgoB;!7"
    "zW`r(x6bTqVmK=w6>brilk(W+s2Q&h-pLA6a88(*MCa_BZ-MvBGz%|E)Iknt-fd&w6rc_B;D<mz_`J)?M(C}R^DZ|i"
    "pS>`ZN#x#VZ7z=$4Iq=iVRKHtudq$|V2ylFt$bPhF`kqc_(f=4q(z}iPW7S^;>QyhQoTT07k)g0J!!w8xvrs;+gU|-"
    "Ryw<dmpsTRL`U&E>G@0Y=u^MpZF3zw>8pRhDh%&rRYJ?>U|v45A`TXupz}|{$J_^b#VBgWQu*Cf_*Ak}R`Fd0d@2s+"
    "<gusyC1vopFql)ozULLO#>h%ZF58IEm;4g8)Uxu(67r9r_@L<!Qb%~0k#kG?hW57;;6Xn^{!r5b8n(k{sG+chn?n-m"
    "l_Q|22kbyB*Dd=3>Gl5f`YpVH8=U2Oc$^3i67S=OVmf`*J>KAy=rh58;-_bO---aQRE)Ak#-gl~Wh2r&K%?eKLJF>u"
    "_*BosFt%qv0_oQfv=lpz5Yn{0a-OCg5<RAf=DqBB=pHq3MYy^larvM$+QukX5@&6>U!=B~@MVnB#UmXqYL30s)Qt9-"
    "1JUD7(rgEyY|>`G0A1H3vVHi18SY!~3@?bN{&ye4_0ZP`NaOd>={xJR^s)_XYBi+Gtq!lpN&Z{-P0<Mf2>F{3R{yUs"
    "_+t!dx*?ic4ihu-sd<l`kwec9$W$nNkO$K;c~KiY8a#}^o&NjiT;h>jt8NY^r9rcQM6(|9rytr(uLX2zdiF}|YnR!F"
    "w%4vK%K@pl?07{BeVrjPwbXAcy>GPqa>tNz<N52)19DQG_@T}S$VqkLXJBg@Q-nk|%%*usvr@O>3*<HW^BV6Pn?8|A"
    "jD^2k^6i;!+t~C7ru&Sl0ZsmmR%2_j<b&ko)(Y7Nr5Fs$q-{l#56aPVg$z9Zs3@&HQ}&~$azPkzwkKyr?fBy^$zC?B"
    "qM9HWAn>GpSiLg(q^J)-TQsRMfD(Dj<)6Tb`%^6XCIP*JTS4$jws{w0ikzv)uMRj(S)t>j@QGQ&O4Vx7>s9yhvX}}-"
    "y2rni?7n-2z{KyJh~JE74>?Nso<#E=Ws2R)EQPnTG)kj*?|5@72xW9`i)yhQQd1Ok!!z%3qer+cd!cCZP=^gN(Q|W7"
    "8_C|I>YbhjJT`mFOBnT6^S2p84=p&D8%WbQ7L!^-Ia|!V2=_y)Mu?N0=<uFVvTnma%MhkSl^$YS0CqEu1d}lMP5#uC"
    "KX6sD1VzM|YlambDzeRCo68d>B~hC_M!IRZn9iZa^w5yD>{}TN7%cY;mi3hPbKlDi)b{#odjqw7_iFn9H~f({k@G(i"
    "&=vW0MQbhe(E(albYDk2h=@N-w+y5Bk=<BN$Mc83uZhpLdQ|lAJlaHT0xGtJmCR*(8<>gR9)sNV!4)UlM~O|lk4c7P"
    "FF9ST+xWnGtrAxg*riq$?xpJUsFF<>iE2VEF!uO-?bQ&6VzgHqv%UK{QH<5znuzwM?mf5Str9ot5I2z^bO$h35NmS+"
    "YO`K+j1O=_BQj74E0JI^>#B`Wm$+dBMkL0ZyQC;hF0nMpaiob@vlFI?lj24XL`tK2w`@b)5?!?SsYD%-CNRm`zwhb)"
    "B7HB|r|<i@3;gx;J>#Ff@4p4omF&~^6hWC~arZs5Q4Hdi$G^K`^dKwBRV)_Ih((wOr3q@NjI%$c0X2ddIRXQxFAg)H"
    "hGkqZ1Ef17lCFLNBXSS0!lXnV5ko_hFh`7Q2}o5Vk}97!auP}#LE5?l;P5)4fG89l$5^c{irMPoU9E1|r`6elRyW1n"
    "YG~kg&{mhkY<20bRv+G{)j5Jzx5V9QDbX0S)d!#@#*T)GL!xZ#c&LRIVLx<|8X3_PqsQeDyRm|(6zoT{pl>HXF9t{a"
    "Lo*5C^vA;((#S=6xJZcr8JfvGl=CtP?|oY|MvHt|1z-rVka--)jO^vYR&51m=iNS6RY)4#%{sjwu#r9&w4nlg2h!*V"
    "%s|+B{hJsv)SHbciu~Vr(J>=yb-M*_xbP^ipkZHJtQG|73RLPvIuf^~j2y}wQOS(F&+BpiEyU1|ZoT?4;&05TlhkdD"
    "+`)J|#1AB_M^E1j;ALhJ*W$b~XY)7&?SpoS^YFan=imNc%$-*thk~@BEsE&&-48Vg+3N|d{!nqyP>)fxy8$yr=AfE~"
    "eBL>vHI2NYn1A%Xxup-;)b){&&Ldke&Nh)Vz+;X0I0HQN3>QDL<s<)3N!a!1QNi<5Y<Bc~2jjE+HJbu{WWAV5*$Q@G"
    ">U@Fm9#Yj-anf95%15@rQXcar8PL&;{Q{E!Zw3h2@ga+SCdtY<HKoE{O_PL9L#J3zu*mZP<n$RMD+p&(!@B{Pl;{}5"
    "#~L_+IUGxrEIBFyrAp*@NA?@!AQ^r586`<-AHFbTC%tYY>Svv&@=|pQ#UpD*CY8MpdCoQGgkBV^tVE1av(czBR$~^P"
    "+Pdt>(JiB9qu^H~E4mj5^VMt&{HU>7ZS%evFKM+hdTZ;*aCiTpwd3@u&Y@vYgKL^KdgO#M{21ANq?@%*Wc276l*GPA"
    "2x~|vt&Nt@M9S#rAX9x*j<lT9vu<8}`RZ!N`$yk9dPlcif0iCOPtUlv(x2m{<GSm--mh&9TQ8yU%q{##=mXSYU+vt&"
    "%fqfyZ}eX8rSocoiI#Q8`|kJLcaCp24aRhvTE8~9&e{kb=d9^MMYM;CpxcMGn}$IdxyYSo7H1SGu%x5blQvj8y0(Xz"
    "rCbrLl728JKakVl&uIu|=LNFs{MmI+RC2B{n#jf^uhp%eLXA1fIW%39zpJ~g+jwCs`z(!T1Vb)MVY8=@!_s39i%Q=)"
    "`<=5vooTg^K6HxrS6a25TEqF~JGy=Re58lcJCpR_Xkc*KKR68<Q;d3*k6ObTY6kEUKVGudwUI{SC0qE(hlM5Y9Q)2O"
    "SVt3G(|wRSru>6bppGI`hncGb8ZZU$Vn1HI*0iCd@!~D~#KYYDTeEM>f;#BJM*8S*e3jVI<()47kPB3jhbqbDDuF}F"
    "R<$~XOr)y73<q-R@8#5U6SUg!&e6AyuB*2TTkhsZdUV}uvPaiDHpsgwG~ELs16Amqbz@>H^URVyh^Gl=v<uDXQz#Po"
    "<2}8>`r|zb^X9yf6Vzp`n&^gJzQ-losh0JE4M*VkdH?bAdwTpWxs$>fxQ2^L7p#J^?bM3(wmb5`$x;8w(LIaG-{?R^"
    "wF-(#qpQ34qKdau%fKoh4jdcw9~+FXRZo<XtQ^6<+)2q@KDy$2yKlX2yQqmSY^D<r2NTWwoc3;~*9Mc*o@kX^*?RH)"
    "aUVarTXLr7C1=viy>!};Qwl7?$Wtaxa|%=KcT@JL=y}gBT?uK3>Jnb;A!a`n%h`u~!U$+DMc55RjQrUCeL6r+EUuig"
    "{d4X&j^ZVY8}~$U(=0D4mM+4UkH7`A?|u?Oac3LQ!Bq#Lj<~i&|GDQtALmHQ4m^^2QMsfnLS`1j-43Ch&=Z{z>kNx$"
    "We8ejj3H&w5nVCnDIsE>^aqfP#_B}};`ikutxFMaowyv7I5iT-{*Gt$#nbZ%Gm%In9l&KxwwN?3LboU501!qSxwd}|"
    ">kP_SV(lcj&N_taOi*7e&OU|c{sLp2df@pmO?1SN&!!zfK3gb~Kb<&DWQgvbSbfj@7wLP^K7CIXlv(mm*7vM`_P&2j"
    "T;>|lcj0+UdE9-^7RYD6_zshe$YME2+P%X-S}}9a9<cXKM2_I3WItFgBXVQTNJ5k=vAmFzH~EM>CcHKfX9)8F;I)j%"
    "CkiU1F<YVhCxOqoL}8;UZh5vCbk2`}&XotCJhWifh(qUCb5!&>=14K3*u&l2LFcHLDESwjqjW*u>Nw}9Bw~)L<DMgk"
    "L3?A&ktxOqmByrr%Hrs`<-ns;5aWEITtIc~cfJtIA)6HR|141<iqRY5hi~yvTocOALG$l-0+Ap}djpyuz|p=Kl*$2k"
    "nFzQIuNRB8isVFp1dpMNi=R-6@($7i@(#*~R;or+vH1jIAO<uLU+XHOGUi%W?z)if*F;apIN_-hVDbG<cn*TajWK#&"
    "9kb_$Vsbu08-Sy6wyOs0zl_g4+xQ5+2lgR^vkg+lu_nhtwhN=zM0;Nw&#1&mQx`FE^+ZFRD(;i5*lW5YVomSY{>EPy"
    ">?WFsW<mS&1$o;JL?av)rQ+h4eNbzGpw^D~;XZ&@ha+^uIzG2Vq~o7Vw$!l?Jl?|rF`~T82cW#v#F3c$y(Q*;FBFV^"
    "*B69CrWoydDn4553qjz6b6Z&xuvOh6>5evPL*r8{D6=PScz7^wtK*+h0$C!cq4z)%$jIH+`?+^pZ=Aa=8mjk&QV+x!"
    "$KJTd@mL(I<#@yx4x&AIf;cIl@-2cA1`h!5<rA6-O$^G;7(Zn<HXLf*P>epbM)aXA%yEI%R|r}^dLVkcZ9)z>j`k=A"
    "$iwXMJJcr#+slyw7(5lyNJ!z;63C+%uN(oj2^JGWx)q$gTuYRa2KjUN^p~t(EG27aCb&{nH;JzB<h%-pwJ3fDbG-=z"
    "=p>E3l$8njsrWx&@E<@BrAxs!f&2)WSHnYXt9Q;vS)}A0q%JV;aY19TMSX;UUyH!a^8XBN1(OHJd5_bKEJgT479}Z@"
    "MyOTDr9!ojMRgZzhDNn~W*Bt(pm_=(L*9Zd&E#9!?wy@=`M?i*3n@C2M~W9DB;q2RJB#U;1Xv}Huo4HfDr3DZBgGIu"
    "hOVrLDkSo@+HgsWh9P9`)?(&N8d;Zm&?N|WCC;nAi5%=LW`hLNPIGOG`LxI3ykagfpCY~UbLKP71!}Rn-R85oz0;K0"
    ";et2n+I?nrs?A`)k#PWf{|skxIS-fM&)@v&-)!9A%dKk(tLZo$oJPxH`8jBzNSR%f*KPB0CPC~)JabOc%&TvhFE|%i"
    "ogo7<aX&r$w0UTFu(S0n>%j9rVdy@Km}3%Cg$EKjWFb<D0W~|oDu7#rkxoss7avO}9Zb@UYkI~FEf0J%F8c)!^xG!C"
    "OxorI$}-2%s+DlQuaTMy>-3t{k-@@FukWzWEg>zMzs5M<*dP|F!H}(3_!(t^?%<G~jYY=bU|GSjqQV#dlK&UXP{}Hc"
    "BqD#;r1x^@65ME|8VxduWIaqH7umXymFT4R3hN+SJL4d&V9b$6?1c8=3;oDN^;xH9p8VGs>&4DS+GngzkB?kn{of%)"
    "nncbNRG>+d1j~xlqamShH^#`N4QtaR!laS9G)bH;jljf|F$i8zB7Mke)H(~AC@>j?Zw7%W2dYNLKcTifLH(J7u5&om"
    "8%D?FK$alL&Lrd(9I3=0_ic;@nVx}+l#_dA?MxHFJ^>xJ!x7^&WsES2Yc+R)7u!t`&m@E%QD@Zffz2lMU0~$H&MQ7f"
    "Ye&-#J26fE19BbC-T6IhBQJoZk5qK{Sz&YYb0N^!F@#_y7m*MiIXKl?e&Emxa>xWa=z&)=`@C~(6K(Kba_9_$*8&ps"
    "4Sb|D5~1fGRvGB~Vup3m2D*O=^?}AUoW)kOukny+DfAqT++J63w+65Jka|zUc2oCO)@fuY%U^~Qx*&M;PQl$ebVYDq"
    "=wqcHuUsS6FVc7=r%JR}w8f8G*7DauYb;xM(-Wm6#|&M6bGK5lY9H%Iwo8uPC3b0$<RA@_OiqI&%8&P@J6)(dX9O-e"
    "tNnQO+Qkjf&uXMG68aEzk29|}6)0--7d75V*h=qP(gpDpfu>Z^#^9Z4q%GBlK1B8-bYF4?omWR6A%t2r`(2gXb*CO_"
    "9-Vq<$_tpP?wP7UF~Q{YK(fW3YzZb>c#V;w?bK5KM$Osn%m!g4!Q|9nlIcmJnjfPS!5G1+=-j8a@S|c5(0zAG(7>Gz"
    "d0`J&TKtxlI}=-`AsRYOk4#-~w+W>md{|KYPStlnYjajR52(d7;~$)PqLLS)#^!MfMo<}uHSAt1S-*t*r5=BnU-VAS"
    "cXD7IU3Bf~&!LS~fa=KQ>VW;=UA01uuR^Ht#a~gKLl-sC$3_mKDfOIx=s8dce=oHr`d;cw?5+dr9IOzu$pWQ^{iTQR"
    "9NWqwmcR~67woR#JJP#pXm<^u4`>UGZnWNc9&Mr_&g*_qmrWN$uQGH+IC51B7Fn98ll|QMK<=S?xradhU`i!j-A*TW"
    "2$mPTk$aEj^~8Yl`d~={eK0s_wD~Z*#Uqr&2(a@~;HET#P5Ce_^QQY{H>i5G0;*<3w>(|5q=hX{VYkN$v3hYmc>^r8"
    "45$Ja-WZ_e#dK*4o&3~+TF&o^q+PqBb_=iDcUPQ!<18BVV|2&3P!((=<%g#4o9@hR9~s_#W%;<jdmJnczG{sK(AucI"
    "GfWShLlvDzy{x-uszdkU<@j|uthVC%@OGJ)KHWahu<b5e?g&_W0KS32Uu}5j#9JpeCbrVfENO#yvS6swHm1-}ccSPr"
    "KVAk_PA!d>ZQ+e53hEZZOV*KYVI4P{t50p@Y^9xwE-YoE3l-KL(tJy&a}U!e&PCk)UVFFUXGec}ls@m=J~I{L!uME;"
    "ooPrNu8ad%sQg28Qy*VS*LHfvUITP$y%Y^i%YOYhh5FGUGAIwT3P81J#a-e&Mt5x=YQHo5XX77?(}NS+onH#-EOf=#"
    "V}&dm_QAj^_C=!8;X6vS-A@UMyTUoAp4qNFbvNZ_rk|SVQTz632P*E|-o>H9S|H3ceaEzR;m+Bu{6W^^1dsJO*oUp>"
    "!$~S+@5$po)%)@K^;W1&S-*v!6nv=h<2CDv8=&ts5MJ^snt_s|{*t42Uf9YU5h`gymBo&YOPnI5x$qs`cL2=FqVokX"
    "i!N%|PHzO0l#eDUhnpn0C%HTJl<309Lr{x&;*E)DMNE+;lwrE1dtJ9WzMWCG;rrp$?_a&!w|!y^?EjTPuyJy4=RQ#@"
    "cpX$-v<~Vyq<vZyR(lTU3jDeP?n-UTc2x&GJhE#G##Y%3DXDT-3`7zfq3EbZm7Q~|`Hg1I>UqU?>+0)Q*Lt_}jtH?("
    "qGio?r}b{veq_beojT}?91s@$00MxWg6I=OW$h$pi)xAT<>^Jr+sMDue%D5ij)Nla;}d&a%{?cH=W6aL{%Y<${T^~w"
    "_=^3~pnG%4-$xGQSq6nO0<a<Wfl0Np2KbTDBG-I>DneoJGDG+_X!BzzX#^BDbmEo|{%Au!S~buj{l2c`0emj;>q_qH"
    "%65;Hnjfn{d0b<KyzGXrCls?uLbrlrkseB_SZDBYTBP$M3dQ6d9o!8Fg(I@P(hkdq6+T&|#3x0$^0-``BZ_#uqOg7&"
    "dUBvI#Iv%VeD*G6pUkW9%14u+l2lI@8yEJOd;}YipO)CmS-&snK5|UV+ge@JZ=R$>x2tB*Mw4Vf-J6T<VAk|z<sG0z"
    "UZ3H>vm}f1Bcm4jc^frGXlIIDTqxr05?wkeW?Qa^d9%5=eYsfKDgxj4zVLYR#d%M7#5zpnPWAUKzbBntDKWGK#qz5w"
    "F;IpkVoc)IG*m}uvlNS@&<cDsgia;IwBPb#Xu1uk2_4_I{;K^Tpii2^?VK5jCE>Fq_U3aaZyt1BoOh8<$6{?SbmnIB"
    "ncYqs<uiLd&XAbUJn5YBl1?*(ZZ6L>=K!u+{8DsyP9$<EdP=0T_poc!2}#q}1XrG?MPGT&TCid0K5vVZOhx{OC^vK+"
    "D!lzC9mY3A2|soNb&)I2e-G?-3hJr+>fWJ~@XmApp_8l5SL>JOUujvzZXVw}bn;h^(QW6ZLd9Y^cWL~tfkM?l?{;>t"
    "$LI3QJFDlDSkdn*<`INmI3q>&!gTI}bR<HBa(&Q4D6Ri2^|XhYgL4DMne$CoU0n^5Bf&XLg8cX)88};>nf0Dh%}SKR"
    "`OK`ih|SI@eKvC1>0^`*n{yT*w{-S4Vu)WEH8tbC>?BDqN&X%hUYE}~OOa0_yG@&Cfvp?jPx3uv9*9NU;ruu7^%HbO"
    "2fANI%3apM$e`d&&05nzt2pH_Ygkumg^mMx*L&6}(mTt!fZ->L^;v~H){s7niua(+`?Hfy%`r+gDM$k^LS|%_Y$PMK"
    "Pg1I|WQ<)I@LDq_f8UkyCR_$@VjSAOv3O%~X>muF7SNgR>CAL~Bi;PmmhJ-d!<wABga@;716kGntm;5kgFmYwkkxd("
    "XQ?gN(DHuod%b_yx0OBchkb87x9YrO|Fh{2rvJ=!t8=CEy}o<d154fC?EOS0$!`9IQesU0Cgo3RUAyw`i??3{%WN~L"
    "^#*l=+7%fvwB9qcMmEO2rE|c><m9u?<H~BFE4eU}4Oud};>6vepH=>}l0NsP?H()Q&YlfP{aCVdy&Msp$51qDDOT>s"
    "%h$7LynG8k`XDJSkW}SQstP1E_>&p}Nll=aIz2MDTU_eBuPX<gNp60m6mU_HhoCFl>57iKJ&21qCt#sjzPgdS>;}J%"
    "(}}H+iN_NGO?eN`Sd|CNy?%2qJ@WJx{!9RW){j4XAD{fy<5G!<z>vrD5Asdjg_<8pl^_&zw2eQ$FGbgTXdvXNlz22@"
    "xD$3%H+W!&QV8Yzn=t7UMJ@njHK6j!GbLkTLl-Fk)1hNruY5>`%9w>ppQFQKhnCIo+6}fmfZWDHWYTD7#5GiyphayE"
    "2@3An33>m5s$@}Z1Vq5-MOX*-ZkEI#XGR3hq6al%X6YjWFJnC&EY$Ata%ff_a<s(~@^UdZ)dF{ZU{rhF<??Dq&}|9u"
    "(iN|IFvdk0yIfg^3{{j8dk?JBi;L$S6gN7Nj)e#$QPL-8cifOvaHElI2-it!<YD418?FZY7=GsK?C%W5yXni7428!h"
    "3Az5;XM6-M{uF(;F-GmM`D|9N$Gxza&ROSEcALjMWplZm4s=@hnY6_maiImI^WiD<V<TvEixh5+L2OUHBIGv>q?3sa"
    "q+p3)V)SgNq(iVIkVd&jnj9`ooEJ+GnD7FrK~dW(LN;dD-CF1yy+#)0B2Upr(&#!PFn{w22*JMcO%|hq0bR`HaB3N4"
    "F++64;ar{)vfwOtnQ5K#&dtL!R{pHUL3-yL-pd~HU0C|}LiiD3PY8fGx`r`0T$J5=$w@j9Vx(B!6RxIf*Z6B4Sf}9}"
    "rsN&h4)4Nj@u1c)9VA*R4Uyq<684T;c-T-3{^;c54~=Pvk1hA>%GXY8>7EjPTyq4fPl7+X`ee|U5-{fbjrjp%h2L1Q"
    "UPc=$wv10f2}Aew?&TNW9$L%WEIvXPwa_i+>C~t1>z-jRnKH7+oQTXg3x`L8PE%3aA)cqm4fy>97(n-s<iC+{&fUp>"
    "kMTpAgfuQ-kc-F}yW2}SxqE{Fu><ekKtl|jOfrTjuepr$@+5f<e!<~^9U?BU3+w^(BrM$~<t_|<Hgx{R-BmRRb2Wah"
    "`PhI14)0(26&Ua=(~@B)CH<AoCG~^C(m>%!f8ohMVVA$KD^S?&*X1p>eUx1Ap)n(vn7Y*VNUBfB+es~0ty@poN^M$}"
    "?&MT1cLvi<@0@+>>{fd1hZ*LbqT?In4;BJNr&sVDQ_XtDrm1BG`zYJ=dhKfB{rvi%src5}*UzryZ<#8Criy^6&Tpz)"
    "KYZVG^s!n}+=G3hlH^wXB2AK#7EDRI+5J-Yw|fBAPf7cvP*QXn`@1rwdJKDH42k_|Q|*1c?w3z;I0x=d3@wL3zp-$&"
    "<DKrey6Kuze<A&u>Zhte_j!N!dHU(G&F*pf)C4_YrJuFY)=9eB9xyumM#tYn$L~(;?*XwCs{FN{N3inGs8e9fe^Aig"
    "B>%u%3c?@hWH3xA2jQPIsXH~QA4@P8VkbHks-H*{oeA=vC=?*(CmI=iPQW|MR6j{e0-=~MT>SC3rSZsL?1}Nns>FT8"
    ">?&hV@AAkedZ?7DXv=0@d>l0NQ7@)x70Z4)Czc(kSlMzy5y91`e9n9#C|c~kja||JOq`sFET5MK5K80`U+7iO6kmJA"
    "<s(SuAl*k6k|(Cw7$Gmn-&>-9@Rg>E{40!CDeHt_DTKaQg)hiclHCxSrSe=T$1bw6PQWl)63KNIYjNUFflG0gCqh^&"
    "EFR@>8uu+;eh@K_|2l#*L|~ft0RFTz>LTB#AQ+9ltw>Bl%Rr#1VOch<A)w6%f3!9~grT-{l_)+3{L$K+ATM>@(v^jr"
    "aq~{NqdBKzcjZ6R{ZvPfOm27E5$EKH=A6n9=k!!G=ahjsr<T1qrz?<iD&sk)!jl;9X*~ME(1t)otG}Z4ZWiLBhIjE%"
    "+^IdwN0r^jE&rdCyuT}uyhpAfk5uf|N-`U+0JEr^U7(fpUqKVeV^Z!avR%?B)M+{{5I$8LCkT&=T#o;S)w(zY?hvGf"
    "&;*X!i4odn34gub-d8c@AwpS1q^uH%lyL!Ai}N}rbS<<P9~E&eGyuB$-R~||wleCz@{G@!FY9yW6XEp;TpVcvW<o7w"
    "CdNWyY%yUm66O|&3Ufn(W-)Pb)TYw)EgD#j+OYVxv3<r1s9duRs*JiE=DCnYF((Z~7coSOaCeC)Io;pv5L)@m5Lc8Q"
    "R=q_9ax9R~Yc5^PDy=pT0S*-Uh64!3b#dMawMn7ukvz@9dW4lu!RKTabwIfsixQxqk-Wr<BgtMEhxjFU=PPNFMqrl="
    "_zG`2XKDQb7!VL%WLu$od#8uL=E4eDVvf8fhopkrf@d6L1j4x(Q$iR4tsX;klZC}R*xS;TMDa=w^hp7Io?o9A&=>mk"
    "g`4`~fWE@7uh`UAEy+GIBrV(NoRO`x5rJs0j&8WHrE?2KdpTzIjtgFO2zra6D^K#r+t%$f&mzZBwrK28j<7}}ie}ZP"
    "pkCU#25F@|B{;!H2hEG<n7M^VC&}dy`yBIE9HYyR)5p)#iBKRHA*Va(H=n$lvW52r@L@kbd><d(0}>m5jl?t}ghSFh"
    "bRCdvZ-WML5kj1oF74w$Ce-#CuI<J>utYAGCMnJ~Mi8#OrUT?u#zBf}KPM?3Prghs0y&C|#k)ww|ETUw0NXgOG~sR>"
    "1PC+<@DT3<B*6n9c%R}S-lTX)6c0$UD4BvtNTNg%RD;w($zvy*N$80;lH*KF<rqPUGlCL3qBofpl1YBcv-VhtlMPw`"
    "*$B+6xmnL<vpbVev>YeS?#xzIHyRDF2||)HJHJg8s=KSJ>#kSteeXTd7Gx}3dHlpHyXg3d*C<51l2aiUi*E;VT>{q*"
    "0m5TC1nC*D7RbR~X8q4tNYc|sV*32M1kd1Id;kxc!Dc?W3K2B5;Ln*?%VEA~BA+7i?I)c?{xVUs7Iga*xa}r(2G4gn"
    "n(sS<=lgjy-)sNvlaJ_-qUMn0KH70gxC=937p4o+j=mfcVCV4=8oA)lsmevIoJA2?D@4wkuOn9oLx@FfMf|5kXb7V-"
    "HW96n+Yqf0;SjBUGLpqmRPrzsVe=Lq3Rh9U;wrS6kNFi&;K3u6kLw>EZ($U)zq@JJ#)fE5-}bd*n?6Yhr%w=}PK4$;"
    "2obA79{jdIFNA(OW}9#4hOrH39`U`rFyD*V!fH^k7AU`$3&Y{CkWJu~`K%DIh~pEab@pEq20^xnI1mKc8q7CA5Qs7%"
    "GS<Ip3g92|Bpm*sY6RgQsz&S`Ux`~ZemTWvx|ZRp8u<g+4%?!<*KD2%YzqeUfPCA5vjB?|8AG~x5W-N*J3l0EI%@D$"
    "_qY>>AKnm<z?UfmIt+rH_yRn5n2~;4u`a<6W?)Va{sYEdk&jD-_)zs6xd4fNhGsx?L^^j6`3@2sz{~G)d@YU0M^W%N"
    "S6+o_`U1<53h0P=xCLc|?uazl>gG^zgF|j&1RevzJ8JxDN74&JRMO$4VY+INsv4xLo}j9p0Db35I{f0$i$hyJbnQ62"
    "pm<l69Qbi~2I2F|LKK95A12GnWms8RxpY<~l~qY+)lyltuB<xNyPbwkE27eh=(I8_t<05HfneBcf&4dn4`R91ggVji"
    "zy`YZyR$#L^rK78!(+?+<0y@Jje{4g$Xi2f;jyg4J9MT9I2%my+){<h(SeSl0+uoPBfh5y^F7HHXP8jXK2>;>IaK52"
    "(c=mjq;u0W%}<&0r>UPnmopRVJKXF-GYL(spy{-kh=a79H(!_z-^8Vc)~&5)7;=vFt;qRO3>sFu(Xa|0KlTDNWGc2E"
    "R^!Y4W|ZbQM=qDF$V)f-HWT}X6*M1n6g!GD)S(eC6AfSp(jXcXv=!j@3+^L*1Elv7pY;B_m`{4|-$e$YkK$mjY3)d!"
    "{>Wa_#<D}aFEkMGL7c!!MSQ8e&krK1kC@DXdx+epDNUv_J_C`LG5Bb+moX))4mxW-KN}zlmyI%BM!kl>Arjzwlqce5"
    "?svm+(#r_7SCNCUCux=8p31NkPnWe)Wvz5sKULOGmkr!28wi$Q*E)I~jn1-er@C-O4aJ}3gE*yP&IUJeBz*Qc*86i<"
    "nNN#Y$9hMPvSa%DaC=S-QQ+OMd~lci!zZxciA0gTI18(S19-7(MXuevjLCiD?LR8RVz0z+eLUm)x!#(MJ%Cpq#8`y&"
    "fQZkA8R2=j7V?3;1$&w|?)wVRvg^+=`jK+P1Egs&VcW$J2P~PAfaN$$4`GjxbNplFEDe!!!eiwe?CEVghJ5%r%R}Ux"
    "@>n@XZk6*0&*IpCV$)h#%+898Kh4*}_aXKOeUbfGIV;1k1w#aUJt}~d(0+XLBAl;>)jrVywtDjZbxRo3J_Y|zdq@BO"
    "^y`Ml`noENud4&T9>cSj#Gmi6Th905KiN7aVDGcPBHWw<_OHs1EvM>_EvH(+x9SA%HVEF`C3v@4@UDP0zOo2}`03f&"
    "7v*EDCUFnF;>7z`oSr^T)2RJlclL!<(j7coh5R{^uxXBrvvZ{L-$X4QzE2VZJVxw(tXd?6nCZRSaC-M_E96L?Yw)qW"
    "S~hunp781SZ1VjKAHf6gS#vQ7w_&donNQ-GAA>|IV@NClULqq-$eL2ID8M9{l;=avZ;*?#+60bcC{F@D$``SQ#C$Js"
    "R-b$~{PwYQFs%%J8u?VqXC!e*Y=0eD*Xir-+C4lvyt`vh2MZm8^@w9#ZLuveI%OF*lV9U_ak21y=&T-jC?o$D4E`Ag"
    "=p>1%7LV%3;R~{0@Bw_Php{5A9>_Nt1dx$hc$ph0BlP3g-seP%$Q?GS7d*0hV@dNgf*LTev{}+@_U>TsA!A48SqN5|"
    "u+DPegJZMP0nEZ|m`{qJyb4)H+6zyGFGx5^qaVx$q14VDLvCUivfa=#N||m;a4YjYSp^I2ZX#nfHE*H)xxQ6GMH4yq"
    "h#XtjGGSQD%4Z+u20rX`6NPJx^0`fNgSbxEhnF?w3(*W~gfS-o@o)CZTMaiG9Fpb2Mr6Qb7v~`iiWgbC6o;1!T9F-v"
    "Hcp=%g5>P&xB71OIWm?FyOHgWZp3t9bnT&WmnF$<;#I=gxM#U^FEaAdFZ6oavVk!j(zU9Ly;8Xd8YTapG9R%e(<ma1"
    ";ae_gZyR1UI4&)h_c<XKa}W9!qq&Z(2#nvFygBLEwOrhT%n9_a1@VP=`u)(H%P2K8>O4BNJT#4XK^Bi-a_w?a)7|l("
    "P5x-oIdXD&?}YR0{D&BJ4sR3PXMWbf&LtWYeE_e9L?EjNV9OX5g_#@t@~NOkV=J<AxwykQe2^YKN(~=%nx>bBEvN}+"
    "0-I2K%W%`MbYWTF;@me(?>kKGJM27iYI)yj)S{C?jl>#VYFN%|_Svs^a=Bv^HP}(q`p)D+T4}haG;jh`nkb}*!ll{U"
    "mtMW(Y#&~(F*=DtH?e=sR}NTc+whIU*AFuWR+zDc%!r`R@kd<1-Sr48Dh3Q!3Jlj_I=7z6tw&$YrHEW;J*SDvZ$dXR"
    "DI(JrPiIw8Syc~Yl6b{J+qwdaQeWQl>>kz=S=4gQuDk6&>-$lk^9l2E-*Kn)9BqA?vOWzus72HdJ7^Z)CtBF^I}D2&"
    "5ZzaTTzF2hwrR`rmq4#yz&l{C!yk}or)U^vdI2|rUe~~0-!EduZziqO-BapN$ulS-gC+_nqJSO07naMrod*xo2gj*{"
    "<4!ZVe9#IqYZY~hK7>De;TPb~I`qyv0>98IIt;HSL{l)yglG;Xfj{d|d#zpk0lexEJBb2Nh^S6+@X+&{EJ4Gqea(j`"
    "aLcn$S~xHS`B5BpUcpMnlegnYHEb`Z72-Dv=NhbaKNiJOF#>7(q$Av3Z^5_aDnZyK&iAsjSzfze;};<CY81T%5D*gt"
    "0*b1(kw+uwB_;$#Eamai{0ebG9Hs#Y;^O55wS7YPB@N^iZu2!M`WnJ3gjTc5WaPO5-!la9$G6Q#7G6FX*hrdx@Q&pn"
    ")j{!gFwOz_K;)1ZwRoVypSV%XaJ*s6ukxo;%qOz|&2}?1?a2sBI+2T1KpLo!sl$osiP;I$<oE<h!of9{fXKoZJ`wN^"
    "Adc!ZB%CEsmzz8{G3}K=x2yB=^W!IqP%MU@z60uY&*vDYp$}9jG=)ht<Gd7%qt-fwE{1#w=c`Xahq+MCp8Ptz11st!"
    "OxDw&eCDxP3wgmSpE3c;bb_=pMBN3LY#y17MT*<dJFHh>ojb-7tzPLq_;E&EixbxBBrLa|t^O#;(5ql9ox(U$y|N-7"
    "x|~k;KjE7J;+uWXeiD*SQY2$t7pWqT;hy61Tb5fEyXB4SxAI@lf2;WQV&{O79ym%39Hm=L_gYPh+G{0WDsi8jU+7&;"
    "&Y_b_?<JQyYX+U8r`*Y>7kb`}ONT0O83oVvuM*Lhd;g+$QF2XnRkfsDCTe^nSz-~`k1aPX&Z1q;9Zhbcc~upA`O>qO"
    "7SFj=d8_K!7m3dki^JDOua2&$i&kUeUrc*G&6ebj(XFaeXtm~^T4T!t8%xQ}5@%N3in{(i?zW!IIBVC6y6N|;s-y=P"
    "4ywfy-Bvnl!3OlC^YEy%`Y279?hz)aLj@8s`cnTcrXv>n%VH3`E-8ayZA%LH`A=~g7*@rD@C`*a42xm-W^81qNc?6R"
    "4#V`6jz;mDjZzR77Ny!lLc~Hr!q92Hj8(0UHHw5JRQm$0YJ_RG#>kTf^i=p!6*_!aCndkh=@}xml$$uKR_GJud<F&w"
    "eWDz0_$7)q+X32Sll2R5^ffSI$)q$oNlzu|>7-IBsgzDCe|Gmmn}<+c?s~TCO8awr(8jN$2pvrnQACk_Y=tO)Uy3DH"
    "gb-Z+iCbIo@wRrSaBF*IQ18`5j&IZA$pVmyV9T~w!)@@6=l1d%yo@5smU32z>Ma^v=4<f3e!K=R<u&+rX%pDAaYpfW"
    "QvvGqBi;M*fWduJjBI)Mo10x`$*;g*zsT3hf$QpT@XgH}?4$dyU^CY-&77Q0Cl^u4MRalnm0Uq5S3TRk(BetaKv&Gy"
    "il2|Tf_v0)FUp>mElR!^^}ZNO)qx<T`u`t|tk|xRJIQZ|!fe=ed^0LF$gBC+AE{lXUyKgbuH0&|E`fLi1ayfU<N;mw"
    "DF%5!mqBd1mKfYdM|E%;JnA48%Jvs}{*Wk8^p5%w-idvLcj6!6orFhtCrr<y0pmH2<%Xw+${U&$fg^ZOSlan<e?#*K"
    "b<YkD`RRXW05{-+JinNO!g4nO)aRg}d=P=LM7$CS<yItwjquNt0m&fG6W*Y(L`WzPX~0}75A!Xa2Jt`y_;L#G%R+LW"
    "o!j(5-6OoyxXtsX(6BR*qD4r`7LcM%NbYXL%J2aNL{|mk=XJ{AAZ2Lst2pbQ0=bj$%G%)SYaaJ0w|z=;0GjfeF^!ou"
    "W6Y!CUqjpV0bne#4~zxJMIC~834^-)kQ%sMkTx8F-M)_pV%}I#le}TlG<9s;v@00HOPX1R_~gWxDG0>NzVe^p-l1lo"
    "O;9tdoYIsp?R0Az8LJxE<SU#ajEmEnndSho|AaASGC+kHs=<!?s9~hS4SDC@XmHd#ZW$drIWaj-nx_Hf2F{SA<pRTA"
    "N3<Q{r|04U`re3VkLbM{91_rvu0?!z2!myq?*$?jD8(Eo{}%VFi9<Iih;i=2Q~h4R80V&@vcraf7)EHwBr^xu;pP-`"
    "ASVlP7tL<D0r9w?Vvbv0!11`;axFg&`Im}k6%2bcP^E{T8s@^-=k}S@hhJf|#@+HFbO-X;82uc#yl^dM2OX0`#pKX2"
    "<y1^L9a9N*dm`#`_p{xf>%A|=VyjS!Y$_(3jwz#J%IKJipcIvBewHxgOuFUS9JiI_+^uCdJ(iw%CIa@R@u0dv=Djyr"
    "&Q2@wfqNNNuD_8sU4w$U<w;y67I!jA`3%-l58BAXwEdL|cT(eueAi}Dhl5_K@vxw9#}L~tG6?4@4ZW;~e-z>a+qS^-"
    "ZvU2`QKL;TJ)ts7f(;xEd*ws3mYJD}=@aBZs9Fa%q+fo?_FKng4Sb*>&1dGojD`UF&WY&>>q%rvaE=6XeO3eR&p>5f"
    "w1ml+l?1IR-{)rWAUBJ*0QG((aJVoX0}&pi*9qtA7`92;m4if98jeA}IPWI(tifVN*kilsCMtyQAURpr3bA{Qd;P)+"
    "p$iwiiz9<%kAvQo`!<XOzU?i1dlYVf4X!YeynY;}pe!2?ACU>onhi4cvZVf<b&Hay9=0T#EO2@8k$HLU?z-GPb-6?H"
    "q9YnFuF%ODSTK~?dLt&Lt!8qTEQA;0j=k+($?U|G*((S8&~X$KTg_&j$Sa!yqser_yxEAB3<;K}$GzEs<8ab)BG4oj"
    "Nb?RHizdu(1WQZBY3aDUdvSR_J6MdY5lW+8YQ52Uz0+>`uH<&qe~5CNa+P*FOM32R-#u`*+i5)DG#qpjPw?K+P=w~C"
    "*c%Dg6MQzH$pw+0@$?#;M|U=1h+)fnV>T7t3rh-*3<x<aiPW+F1VR9ZxuIT*`3{DNjADj4zQr)d!vm@Rn4^of0jc*t"
    "CP=;LVL|GCk&n=d9AqcM2VEDT;WsZXD=yVVFffB6A7I@ZF>aoOQvO0ju!sany9nl#AFR>9xg_EZJ#_EC!T#*Rcu4gl"
    "w5sr)s&Gj{mo`(S&2;G=s&o%s+JCRKA0gE>lv+cp^C@+{UHUS4>+H?5E9z=M7nJS8DODkFe6iHj-;08%DM)#F6SpYe"
    "FMZ<+l;;DHD6)nROz&Kg=WJd|CBE^sAB0CG%tFd7YZ3$>#|*dy->;tH3-umyB!pr{OiQ-NFEU(l;sDMwG3dA1csbDS"
    "3ac=yV-#kM5-^KIa29PLIO7)D5UR21tZHm>X4v^{5`8j)Rljj7n2$L8d@Q0ZT2Hn8_P42R@>peJ$qwu>S|x>Tm4wVN"
    "a@y1$I|JKeKpJii7V$&0#AfO&+&2Zwas(5y`^v7q5%Y0-Ej}yJnsKlSK|6+E{eh~Eo5b=+E%ixeW!|iqnjWZ_I>_~?"
    "kg{s^Zl0=YX0WR2-kUfw&<OT2q^SCrNV>;TlA~wAI>)f~pW&&k)&=Q$ZDmJOK!5c&K5hPw?wKzl{Z;ct=TVb8vtp^&"
    "mD%iWKj?hokgI)!&Kz->Fa7~BW*2gcq{0n!YO4my*-CR)sL`Ojn;pCvFfG?uxtkh`d|MRQROC<m(hpt}kv|2ue+%oX"
    "M|I6>Ky}S)u*JBWhn>d#uI2;o5sP!?qHE+5)qLq%*_X>)c@2NC!X0lRwL)rFR!Bb{UFCtm0kBC|*(;g1Oq-dCiToAY"
    "q^yjpbRSj;vLgR*uVD~XsbO&Gj5{XRW^%<8*gL_I*wrw|Xdnw0f4^|?Q$iHq-#t45x+iUu+BGyF7G_O0U`@2BCWS4i"
    "CWS3Fle^;y=b;f-$6@Eu<5b7-8~E38S78g&EuV?iN&iZzlL9K&&oJ>@Lqe<*sKD%%fT2Fih;gKhv|Q%1|0<g@&5oTk"
    "k9!F=GKv}>4I(KkgJA8G9u?B6+-j!%4_KQ_hI8_+D#4Rza3&Njba}E0ApamCg-*z)67uPULMoxql~6<{R8R>Ou7oP+"
    "CrOaGfLIHy?<y0nReZU^opH%&o}kSa!DMx1T)I{vaFb5GbT9SNYC?)T<td*#Ay>*%u7syRG5n@aAmGfFze4EWjZ%Mh"
    "h*A$Z+UbTtFp6C2q08X^;Cpn`(7mXk)znNX^MtQ#uFMmz)DsJR!Py#Ch?2FSds;fXmddVm#4KmmuMiEJNgqz;atZg5"
    ")`MXfJsRB3{2b(Qi+Ft9hxFW%jtH(np3TtkWi5k(<TA3sEZRnL6BCLpn$8?L#LU?`G>RybF{du!45cM*i>#Igv3~<j"
    "D@xyKC0-1de1=9Hl!oTxro$8hJ311M`~a*t5c-2BV<SAntosx^;22&6bBGYy|Fvk95;`iQ+%1rz-9%aC1XG=UXE<Te"
    "REaE26_*(@4?k7tSIXSNT{lmYeXE-CX_`R^a^-V|Rhz(rEXU(Q=1_T}CeY?R{~s%Ek_y^;mkJ4#0{RmVEtn9nFyGI>"
    "#Du>%!U_BYo$g2mq$6DY!!;2*#5Z3afuLuSa&a*9tk)I{Jj=j_@E}|B+q5Xp*1UW^mh&mXxr_$ednEMYfy~bf(@;HI"
    "(NLgEXJUltC1}o)+k|&)qLIKp{3RYic?xcm(BHiPA=w+Wy+QB56O(4^sL#wd@2q|71Y?~WB@m!2<x<u%%18IwhtY=K"
    "KI}O2vdV$G3hL;bI#>HJOHQWdNCDCN??H4v`hd?o41>H=buvczeaJiVNmzQsM~!8;r^t2*oY#!(W!z`B#H(&G4)>1^"
    "b@X+#4UhJAJTb&@z7(w%3pkli?>CV=%jbUMCxPbANi)3nIY_}oAdBbZNkmbYKszy3&0$M2EQ<&qy}<G<q63@ATl=Vu"
    "3-?58C2QW?$AooeR=9~uKuWxL>Mu`S5qWkbUlFZ~6frrg$$2(%$>>h5ztZX{DZA26#}`oX1@>4f-rz~kymsWPM;7sS"
    "Gqb;Jb!Qvh?Zd8Y<2CCwEAP^kX<U@7R@dI1`VUigweITvMG2i`ppp#s!R4gVr5IOI#eFH3QTQQ&C8c<hQm)Cb%Ku7n"
    "UktA9Ct`_N>uCsPjzHuRT2n)5YTQJvCxCtY`v)p4DeD1-$2^UD;*;q3d@4TwWd&W(KovANckOi!n%u|6>0=Yru?hMZ"
    "NgX4d);ZU)vrf}F=eY~c`HRjAmz?{aqT~OJivKeR(gXQGL+4z9zN%P<1^UPeg`W26cD3a7%p@4rwJ5;P8|ugoo$QSi"
    "9EPbak`Arx%}i;BLGq?n3U0lr6T`Sc-YJv4SrrRH#u6vN7{}q{e$1e|CE7x0$Jy6pOlXQ(%QsB7L&X+yjpI`KDB^z<"
    "Kxb|qD<2}o7M8ubm6_%pnG2HV6asR#$CG7!Ac=|8Kgh!(V_9pK(Mz-7HZ5<Z<gF|6_RaiK!bjBoM)X(!B_Du78V-QM"
    "_y|Pa7P6+O(B*2w+hsn_Hrwv-!o0F=K;S~;nvo}JC>3qtqz(^IzEdD@hIDJV%7EmEWI#C}<tc%Sx2t{or+lsnd38?<"
    "zwY}x!Yq4)ujI&WonYw)L`R4tq5+v-eR2O$p;543TPD&n<1l0EqXkRtk<ed{pkaCWKqSvF{->F7*M|2fctAH|PRbzB"
    "Kc!*R2`L6oxWH-porHl42A_p%hzIAMd*x?M<OIZ?`%~VOkW<_XKSMhh#y2%g{sW_R2&Hf&M55?o81=m+WXwzCgC(Fv"
    "%a3w|%7f(l*ybG&sTTfEq;c3be7X%9D{Hl!XVyVvZ${>a7%*ETg7F>jVfh#n^_v`veNMni`DT5<9dPT@FowRi7xQn1"
    "25fRP=45=0trDuseSgu1xc}LdI@@0L-PqfSuO`xEEmT>{oorWGhqJWPsq6BjW?pN!+F*}fPOWk7+V31a_CP9*iUvE4"
    "D(>0wMX@c*p0_aWjxO_LXs=CPoxC>vyyA*<bw|>Rqn{r|8(SU~pJz9EGINm2*}cn|_0HBqAd`exuwl!w7zT+rWRF`a"
    "ceGrQxz)Qo^^J_(9Q&ZXmr~bq#>(!+<w7?eeb4vV=CAav#Fsya!7_{9S7NC(o7Y^<pV#pSB#w;@2WgYO#X)*dP_<}Z"
    "WVvYD_k`A9LDA|X=A{tg`}*_p^Q<|^M(ki{OT-C?*B!(AZuHh?pg#Nvj?S!c;iYHy3*VZVBMgh=$|7Y>sOjLHzNx{m"
    "U3(bC2CfY(62C_=c13GN-qxg`)T#bA`07&@>5v4i?JID#-ES6J&jY=!?cdK|tu3+<?i^;62}2ou<vR=VIP<JUVU!1z"
    "vKjg+3%UnRM<blmP^0_^&bQKGlnI$s2~6YrDyrQWD5(;>l`pVEe9xCs2*79|jD(pf5%}T=2aYrn+*v=$7!}I3s3qDM"
    "6;!uwq@EVd^Ds9EMpJBmi9r8G@!-{F7GCXP=^km2J#cA%eMp)|6x52io(D2MGOp)QTNd@>&P}7*KR3Zn`5Bh`0OsTr"
    "w-fv4>|m^~p5VEEM8zUdNd#hi#R!+k81sm0nj%n+oq>&%@^}}FcRbaWIhG4iB_o^}l5pXqLt-AsLOP@p@Q$ZyRQ3Lj"
    "`3>M$NP{>Q+w{JlW0CR5?ZojsWb;v+BLnEcfZPwMgu`&Fmk#$2xAe_N!{-|0E>$zZp63G?i!vW$F?t(Md)rxI+u|*O"
    "qr;K$fVV;;^l?Gp8SZyB8Q?2V1kwxebs;vWR2uMARX8v-@&Lr1DH*u!zt?nH=BCFr^9eks5zxop9HgQ&`SYTD7IG%%"
    "Va$%f;IfGCK#wuxih#8uFL4}Z3I&aGW&uBXao`*Z;ca|35#G+A)9Ti)BzP>2&G{UJ#NH%(rd7wksCr&StM!yxZ?AT%"
    "%egxSN^P(Yxz%NedV|m1Y6E;Ke_p;=|B}_-;L5Lc=IwOu>_=+l$EbbBoc&|YF|#xIxLbXKBl>JRSJXue##h5IlYY!$"
    "e1jSco#xSjA2ygb(mXvkWhPCtW(LQHOynZb6XHZ6Ce%%?Wj_mJ*J1D+3?QS6JdZ%bb2BqwDj-*U?U=9wK86FuL5g*8"
    "tiI>0W!5ywFa^lN9O-?6V^K*F6-|B)CKjC}!M`y^$p#{0kfNAZ2_Y)eX4Ki<h-nKsHF_2?wY<a(X*offt=7?*v03t;"
    "V5a{FsrWdI@3=3>f!{3rtS;=Kpo6`APQ-AvIOJ**16F0xG3|8PPAYAuqtY#J=H0#4f3=@ZtESSb9dft4Wz&;dDy`O$"
    "<(4<RmzeUx+yddz72Qg?m10l%!q}qrn*OT(3l>Mrf^uC_64{Bbrb1&1hpr!@Q%jwxrO(T*h!Me^5B{8S`R~LhuVv@a"
    "*-cb-6P?{gWw+gFy(@BM_g+!Go0#|W__Q^K^A_*pybZgP>#nq}W|b~VJ*k>oQ8%O9sZ~Eu(|Xb~zxu?YXjNO|5J7?3"
    "UaDcQOWS`na#3W%f0dekwfsi*_3YJLy}f)1f2De<{C3@|b$9T;*+u8J+Hg-^!HpBwPuNXgpQiKbsJuFx*prj@QqyXA"
    "gJbABCAMBqQ7v7xiz?dXDr&ZMzMEfu{o>NOJI7aQ`aA`dbU`guQ0qutDd>1V3d?K5@2jxvvJbQU?6R*Y*0Qv=Gv7$G"
    "_bzK{92Lu%yRHy?&x8Hf`)O@6rER`rpw<2NTW~C`Y`q=Fit8Y@RKIE{St4A9MtGt7okSW{ydKSQ0i7Dit6bwOOGs!<"
    "Bc*9{%&ia|zkg83G6IkK8G&}mE%{CP(%v`9->P}NhHe|8+J>CN`(14ZoUI3)2M;+%4m%GWah5+x$B$C+qlo`^RFMDo"
    "$8~K0Gm`o4GSTso6&%;Gzbh;1i^cv^W<ChtkV#-jWcQ>?-Y6*m;hSkv80NJ|z|Y^8Xh8T@JdD4Uo(#ik8F=BXU9C9y"
    "`Ehz=Z<*}J`8W&<ntBbgxAUdFm6Ep&QgG+(GBJ!-%KKEZw;N+Y_!E^Fy!DgVjJ{H_Ft6;tY$E{uc)4YdA`<m)dOV6P"
    "<mo5C_wq#~5#zXILMmmM81ez_#}bK!%V|X1oDuFMC2WjAxE=TB2&;?*d9so3&nXl61+J&@0ZCPa|AZyTkCF~V9FZRp"
    "^Z8LdPw{v|k;CMwh&3~{2>=+ZBqI_!y6@+X&5Xkj+^ZaA4IqJ4T_+~bp$*_H$!z5TBA-_TJgy3wU)roPGcEP2%s|hz"
    "yQtz_jx+A!4rV)*GTg0y5CyQfXpY5&ct!u6V^&2oS}=YF)i-?%DsO}p6wEwMzKr>HK?D{3FC5G2S0X--iUoKuAK<j1"
    "85We(w|OzOzbxRbMzHqq3~v1{OO`x>Cdqqo$zRbf&eEBURA!?qWfvXSw9vL18~<X_=ZkFP?%2YGHcy^zp`DeESScb0"
    "+BL}hd?sf`*)9&^LwT~aD@h#>WRlqEg;r>q2kB-n#@UAKXO_+^bgd9O-;crKn{kFOBo@Lhzl5>8cu_cD`Z1sHr7$t3"
    "!Dwe=*f`_OIO)AQ2}50RCI-l_iMF*f@JHCe$wBmpe{PVlTdP=QiRjBU&(>Vt`4>BdYzeFhsJn+y!u~WX<1oP0H?(V;"
    "SXN3e-VWvw(m{BrT(;G|2`iUCy&Cx==E6gF@{kIpVfkT{z_nBm`N`E#za<uZ8?R#Fd4iM;$OSw>M*7dg;7Y;6qb3US"
    "OZ_H>wlTpY>;M<+hLIeECv#f}j{-Rw_~kQS)AT{7A&~H9e2y?;#0kqZaxB6n2=;q8r(vJAA^#!ZF5g>$Wd{CO=W^LZ"
    "LnzZg7bpH4!QpgXJ!GDpo6&Snk6ET>An<>_ppA`bW>1=}W~3@*^|?Y}Jd{jKpQuwP$nU|09C?*V-P)@R>o8Hxh$oPH"
    "^IM#klA8gNey`+|Wn!8+)cG~C(BaST7E#SASB=h0%$O%9rp*Dq5M@&nNbf2D(fB)j^S*)%`fz!S&YpxAkV|j@T4xrZ"
    "*!Trmpj*Va%X^>Q>rCD0Ch7zqRJ)0qK>u6pgGM*83q3G^Kc~vTJ!o|kZNE~+^6cGIIIB#~@ssrU6g58OoSt)ypIxpx"
    ">n6@I4oigmstmgcBj3GZrk2qP<+MS^!2xcS@8__J(o{LX-8Nd@P071g<h`5M&N$!NDbE6X^zNhGtc)1nc3l+MQ_!j_"
    "uwEiezQ77Ny<6A~SkT%jsBdV*5i3W$ZAytz6lO~4;BJAGN<qxK5M(eq6kcn~oYWs%PC{i8pzH@CcruzDy!R8f{;EYh"
    "k{n)2biSDK$)$x&<8wQZ#3y6vJK#5GCL|Zm3_!LSB|&_1aR|P7#6z{0fV9NOYp)&)hj0i{uj6}JitX|GNgm+h?Xl``"
    "WZa)uU*2PvEHaFesULnc3cCdumd%QauvrlrS$RmpmFt%~`9_71B+0iY3#B)SdkUDow8$+ozXXiY`3ZMk@X~PxANZpW"
    "$tWX_U=~I47C9lQq_Ukt^03ge#V?Um_Wf{#lZ^?Q%NLM;ZS#hZtV<cpJqXn6u@EC={<QlPes9p0sDLLtKhc(Gqp*39"
    "DxvT5WT`5nyuW4}G?21g&a6BZwIwF()>QPZkL=teC5$!33dwK4-G)%B^T;k<%I3`}r#LjrNc%P^Ice)YnI&$d+b@9}"
    "P;Syl?LaF|RDVy18dso^-N&`~UP0<tFb`k-jImSxxg?m<64z%8C@UfC;t9OHFGN|(!z}B*kYz34m35y`Sx1Jr6mi^M"
    "7avgms7>XsWy?PtqWpPbmVY>8`St!Yj%CM?3XO4j``>{wCWJk@<$bRh6Tp}Dhr|&S!MYj~0%mujF*@i@(#R8B%Oo0c"
    "K90bWY)P?5jmcaIB2g=)1WDRW=yaYsGQ#DP9JH4w^&fsHBmt<GB@MhaDlk{mj42$J;HW_VryJ8*EJ1F-E|DJ2u3}X4"
    "^s&JFGp6>B36+6|7dXgL52-<|@{ec@Fblk$Fc2NU3srF(*$iW1|8aqJ^kj%pQ5Q5S`vga2*!glJHACo)sY?G?=|3gV"
    "`k6)8boYRI2WHV2cbDM<F$h(V<sTbI@ZixA(DN^YJhF}1gWbk#E%TL0ffmdT7{NK9tlOv38gu%m1yX6JxE%<jm=R3D"
    "IT;D4M`nn6fc4Ol3ra6Eg0qde+zyxr%D!Eid}9{uL1PlS%bvxI`BNN{V#Lb5muJj3#{0D~dOBG&%eUE48r1fdf}vDY"
    "-oF8Hov{G4yDmh#>%waHf`6m!t_!2x3k2I;_o(e|EC6MV;<tCtZT3lG|Lhi&Bi?QYDfM7YEi~%;&kD@j^IN{D0B;&b"
    "=6!cr&8&7-GpifS$XKLR<zK4}{g(vV!4Uq69hPoaEvwsAnfWI!1-IiD8H<9-@;rtOb_>#^!e8HFow5|8Uge>&EG5Qb"
    "V@Y)#_ocrFW8-OF?$3lcg_j1T{A7rfWyV6m-KdnnjKu^t5N9j{u@VB~gJIh6o+x(26$aY808eV5!=U~@7dTgZhKnt5"
    "qwcc;-!2S3O>m_x2V?g+;c?mys8&k_n1KQ_p#QSKSIW1gx+=Ku`_J`N9D@8?+?>1eP_yY%a5f2#j=}C4|Hw+*YODsN"
    "(nF53rSjt(^{6#F5w(;Cz6G(4h#mmzcv^sFW4G|P0$drTZIOmI()nemKF8Ip4N<d|i0dOlEnOKj_w3=7!BT}%9o{BY"
    "H5fZD2((<4@LV%i3(u^99X!WO!h6P6JtQ=ved|LFuZOFQ)ggMWAEd4g7!S_~e(jSFH6An|*PXn*sb-74uGYBI_g=u>"
    "mCe!&1Kj*!aiwAJ!l&Ra%v;xTxmBSKwDT7P%2F55zxANR+ox(U)(cV=4Lr)CzW<9MczVp(d}6C~ASceHR?lSkZ7`h6"
    "<8DPDiUj;`68Fei?o=bVBN|A6XN@)-LKRZr32GN_BxD}J_9=aRg7SGD<^yI~Q;2g`#zU?gyV1&#vBfznH{?01+1SiG"
    "XI=H(KhVsbv%b9bIcuMsw|aD-b+L)JdNgsT8zu#q6~<kHdtWZ^B=!Q+x<k8A-Jr>k7ErgZ3cS_Ady6$0GIEW3x{DjF"
    "two@(j^LKIutz?$^wDl?KhVm<odc@qK%24gKs%zW+kz;<HlL-B!QBIi$T`VvbfV*b@nQS*3$R~<aya!+IatuBeYBC0"
    "K62fE>K<7P&Od1O)xcE!Ul&-NlY;Fgv2W}HZ)m`tpAPnlM&BISzN~(_-KXK-^F<at6lvMfChvKZr4n{<qi>$&`G=AV"
    "oJ76#4epCEJiu}??>@o1pHeEZbQoj%Z#*<d_s<3S@^*o{9UNu6os2Bi*b(Tk2bAnvp`_tPMbH>l?7ta8TGRPZ@&qAi"
    "O(##wK?%<ksGp*?DP?r%=O8CHlT-3GeLObvvB-WtP6<n3UP6-HjBWcpljrXI`~NDEE%nEk*CR;D9(NoD<t5bWnr&M>"
    "i-*U8D3=4gatN1hY4hD+y_#83I{0Uio%F?WPeNUrmwo9Y*tN{kH6&cBw4tuRHDE}vG((RxLWhLgDxKdFL%f#Q^4r_A"
    "1k&W`YV2a&UV#|T?NzonvcrdfnS&6CUw-jFYM473geWnO*UiDoX*3!JqysTKb((xHo<A28eBTNl%*Fcec3Q}(xk(ee"
    "jns5bT#WyA*MFV=R1;D%K~|0#%^d<-qA-s$4mG_I?5}+M{BZ=2tlRr*2t<NrMpSqZ){uj-j)UMReiW(mjQD#&By=(!"
    ";M)!q8SygF0FHRF5@A;(`<r<XSkb(u;IOu7q^0PPsc8Pl#WF+1Q}DX1Xy=iUQV{5Mn^1eGgr5}o)QyDa$q^0>V!=Z@"
    "+ygbh{Za|Ry!aM@w#!Qtc3xtmpz@L*cW03dfHVUV{+R?GJS@^95TPInh4$vSATndbkre)J=|_S4<=XyxewPgVQ+XgA"
    "7r@_*@Nq$S);Ik%kPk)+p#b+UaA(=b!6?BL$GH>=zizLQbIxK>?vq=HgKq@V@dM&Me4jjkav=7<9e924&F$YY5`O()"
    "BZmSEP6Mq{l6Szv`AFXYE}V}*!?w_iYsuFjv<z?2DZJ7Xq-Ab~gwkyi5?JKFgTXp7?Q9{(N$4$tfy}~BkZ_&Ssk~BT"
    "<jyN5&Bu`myiw~c>6MX|b0`vh(qtWlcgHQ0lP2~WK4h=a8`E=BUdh-=a4ENt6DQzvuWZ_U&L07(yh=8L@&%u>dZlBd"
    "Q>GcOl!QN46~<WuVE*%|mnli}%%o||JPM0A5D20RhT`#b$>wIpp%K30%#sFQ=2;}-W%&_=+(}r626=@yPG3L0l=by#"
    "n|M`kxTX81ZmI81j!WN3>-#8u-`xS1zTYPEJ?eH?UHUd!-%aVe?`FC5eKy%zS>^4FS2OO2U1jaIXir(CL+oh%q3qQR"
    "TlAW~&?fU3DsJt$x#w2Dt=&^x<q*9x`Gc`L+P|InNzUD|w+ohc4LXhcmv`-7E<W(JuKQxFsNq2bW+<_r`&NTZ?$MXr"
    "(%sZ8?RM$AKu+vcmrLIPid5WmN9HQtZBwr071+ccP0qKcuUqeAFKgP-)v~5s;O<LSd(GD`Eo&;kRleS)V4(V9G>Bm5"
    "PR&eAn#nnMQ|eXv+7k32nJtEXpvBOp(U^I161F7xcfx$0%n|zxB_8z|u<^zVb%(d%aXRxuDQmg&51+tRi%M=C`sN{L"
    "?TD-B@Z#RzNfOcv*Gn;NIh|8Q<y0-5cIEUt)A|{Zp+smi`V{8VsW1xKk>8)gEx1DPLdl?%F@niVccUb0i!CE`KFF!b"
    "HO5B=rx&P;@Ji2FL8E&kzz@{R12bk~{5+gL=m*>yJ?rls%giiicZyZ(@Tx{nK+jmPqmUM-w<heS4}38`g7v8dXNy*U"
    "qxX96lGLSbq_u67wr#P)lc{$Wx41J~JoyG2;mIkuQFp!0Zg%C=(>X0vPKz_GWi!+h_5!kVR*P+6=S%_ZoDGTsteO#<"
    "Ex(?@{Wi_I&=7`e6<l35+chf-w*@%sWp%Lb5LWfky*>-FUe;&1bH-6~d(zcsVeOX1rbxYb9SKDOItlBw6Rm>;6J;>e"
    "UK!MXgtrwi!rUa~5Mmq&1ITln7i)?%^U~t;lh*U|vLVx1K-p;!vG&WaKIbF(kkWLW#w$gp(Y%pu(7*fSq<MU9M_|G+"
    "--BYW+y}3ogN?C%?Q_p^iP#6lnwH5)KTO*^u0cAb8WU;OK$P-@V%-yraxBti{SNMPK7({se=OjJ25HSAy<&u|{;kM|"
    "t^NU{mpW-S&oElG2#|f=w{!7ar^>A}lM}PhYHJ3kRO{EVMfPeSsp5?w%~O`MfG9PM%}$&(lm8oef(6|>V+QpB+m37u"
    ")M3^_lK%(2$T_-)4wlIiFbnxOD9)H=<^rjN_u!}_32}fDuaN#OgqC{=l)ITRSmRYQF6nq*m(QAx0pc5c9_re7qtRwM"
    "F=d{%LfpJJ;^f5mxOtjfff<r8MZ%b6dK~ow)a?ax+%yY`f6!=W;D#7Mnx;>ft&Dv;+0?`|99C$DXRhGZE1NQ%hY?Z?"
    "D*=yFUdi~x*sNE6oU}|qrF^iY%t5W;Z=)(qnaLA?xQ7GA>Q$mE_9BKEs=N}DKlKq4$i%K!$yo1)pR+P5(#0Gtat(di"
    "3WhS{7Z<59BPD0fk&>>5h0&iJCr3faywT>Vnb`{{JGiou_u)H8xfy9Lo8XH`pG^Vg7hJ0#Nx^DDBgFyGBdnopc<GIV"
    "LwR(@G<y;e7SLJBv<aSF&K&~@E=)2pwALZbX>TN4UXfC^S9umW(**<3bio^8nVTIwcZ{q=WEHA9B#zFJ6SK3R12^Ei"
    "a<pzUnOfOQ--i`=0G~!7(hKw@>@q8}V99+;Et|iUglaQn0SwCEZYw>B7X1h-IW|g;dn3lJV0{^9>|8@J0%?KSNa4$*"
    "S2P9wjUD$Y5H*Gd3Lw3};8DS%PC>66Xc@A4qnPChy#|&gC0v$#7YaCzK&Q@vCQ!hk#Kt4h2t@Rp1P&jx6HSbJW$dcw"
    "m7-P7OUznkz&po550GPI5v)ovtcn6sgKS=?K4WZsz%L>!VOK_@o}aahGULiChb0HZfQivp2YVoR;2U-0qgF8KRK5=P"
    "k)9EVEFJR_utu=|QIAKW1qErdBdd+2uwa#tc<BiyMIYn8W>ynkBHrw)CwR~K0wig?M3DM>y<48Y7MnoFYN=T5f(*H`"
    "ETNK17NR+$(F@8opJ%5$klN?wDK5v>W!q_QamEz8<t5x*t?fytwsHyFu6E07xZAn5)3zf^S<aYBx4ddiNVA?vEqH%z"
    "OHKUMgk(m+{sqf|ay22-Cb^-wuAmbNpY2>|LrN(*;LoYb@v3*M66(u6f6;Sg)=i{&;u9CM{<3TF;&PncKDHcN2Hnka"
    "+Tu4<*HyHpfzmWM##V^d`${a)upW)6<GJiMC9b11b&gIqu~jz9MC+R1JH2jV_ty3EwC|?dO;o$dwd0tp-Q+m)g;Tbe"
    "7pCY09hIPSB^17V$bo<B$i0L*kYqvO+;QyP`VODXffp<<i|sw%QmrJ^+$~#BdJ>Zsh;_*cab%n)J?q+`zdCd!GRW@0"
    "YKG?8iK{2*jAAOI_+|3extr(ck|wI8=}x4pq{o%fd$(mdWA7E^d#MHXWQW<E+I~g8isIw$)V3?~V7mp~cS%?F;1$(c"
    "aV?{<OBXjgi<_x<{gv*;i=M<(I<XM^ITH)tNlIT$&;9bDE1jPBlo$6rzsHt$qv(2(JHB+awC+kL9iL0Z=epyIRx4Zm"
    "S7mD&?UnA;#EixB_6$0)_FiJG;~?EQ2>zUngR8~mx2C>1<=9O(3{VXNuHwPP2zOGUM{A(9J1OnXtC6e88e5XRmQJp`"
    "mt5&cdM)#{Oh@Kwf#FuvH=~wL-nP7IaTRnfMtmg-yaUY<EJnVkt#u^3v~5@RyobJ;LMK+<O9b!IJA1&Nb7#-0zW7$r"
    "H;Wu{y0)9D?RM#VKnAL{?EEXe|G-#i$fQ$Cz@Ia<<ejuEPpZZ)rwi(-f_isq{m;|1YdMAXj&C$A%00fwd)gX@{7$}0"
    "+XF2(EVkP4cQdnY#lo}&`o*Z#tUMcOZ~4Yq`+2snvX)EQ=&bfdKqZ&lc<TC7O9Kv(E5Dx3Z=v#A7I%9x^WB*hKTzDM"
    "b=CIKwS!dcpsRM+dC;^{Yw~D{XiX)hsazUZ(bU|RVc8w{hYCzn1izM*PiIw9S(T2eJ8?g(b7ob#vOw#srRLD7l~iga"
    "o!SWgoT-hgO>M7T`2K~vNp$xys{0t-eVXb%?P{7_?4;8wsI&@qTEkklp3bhKva1$lo^0)+Y(tWoybu4NPLkY;KOnHY"
    "LVKD0*izXm$LZWEK=v1vFLv2FuI}~Z7SXv4RBnUAxSZRz*y+hFq;u=2+&V|qa&8N_Hk8BT?_%dy_VA+b<?2CpCmi@I"
    "r$K6H*`oNy)b**Q4o8_QuMwP0^9<-*p6iHl<<;B7KR47ncHcSa+-GziIOsAwVH3X;xvD8$id!0UG_Gj6-;c!d>hG(t"
    "yz2E7EGx%0@QsK?>1uY#Vk<Z_gMzkR?e!OQa5=a6aSPh&z+K4x##RL#bPgL`hW)_>y$=hzPGITTwt=tqe5vDpDwb2a"
    "o`K~Q(%CI5*)5>Jy28aCPrmNP`RnIzJpI>C+r;mdSA8ePT{ZKQ4(Fhe9y~$~9&wHyqeo9sqo<rx)61jN;5g!{nz@~G"
    "J14A!uJRe1>fQY6pKA?kr8T#euPPmFul0Vf_ipT6(@zszrTc7Ap5lrn(<>7;<yubZQtwJm(`s4kor<^WU$1wS_1k&^"
    "uRPjfT3bbFs~jl~;?9vf{m!9br*YIdeAH>0bRL~@R!`Gf%l$;GpytCAOr!tOyvI;-Yxm9F-yQye_O+t#72Q?1>V{lZ"
    "!!Co-7U?k*-`f4kZd*GzZqnKoO4~wfJ1A|(oeB4Vksf&R-oTU2(J|M+_=?v2K#Ubt-Os^tTJiM)3@jr#wNy?moznzL"
    "yx8W+%)WN<>P7pBmCPzf&TEC=E4-VyQn$}jV6aJ7b;Wk;t&2A=vQ^LeVLz?wvw;a(uq1Qm*EnkKl>M;oZlZHwm>xJx"
    "4IEzXKH@YTbDB@m<{8R7vuv7K?mn|pf5uZ<WtVyjiond&@4-KmV_MzyDo=6M(%9|Ouby5mZnbrJ3>8alw|ighT{bk^"
    "I#9K$DQ&f<e5a?X_V&oDBOnh?MfL6aSL@d!vD}&mm^3#J43f%*+l{X_-idoF_4U-dV?R6nqtmX6L$<!vvg)OCccgdm"
    "HzVn?9=mk4s?JgITK)Ix?}~q>{E^bR|G-aGbk#w7$Eu;harkca&+30v?>unW`Q(_Zcieg0x?-4pUyM~hfrHj7@5Mp$"
    "X`Ar}dMrENcE+B+)bdIpomIWqvZ|{Cvr*RwMkAa$O;m2v9mR5PFFSP_soX}#spZ`6z^Rj&d+pM-OJBO=DXF@3>E<O{"
    "#9tHlqp<9n2WqUmX6cM0|4z#f3teTMuIw%l+FNX8Hq+NCsj|*RnKQd<Emh|%YF$ok^%RvX?uB-6YL;4-NM`C4mfGa7"
    "+elEvvrA`h|Jkd5b{Ai+>85o(px^YRw+e3-E}6hY)YsGc7E0e@YxCsmUwZln6%Om)*1opud%Ilqy?4o#`T<Wxja?4="
    "EE3cA!qv2(^!j;^ww&3899b*chWjyKqCSYn^tCprN0Y}ogsoc9?7S}qHy=b`g~j%1m%eea*OOPU*ySlMS?picmn`8+"
    "HI9M50VQa%MR;;_OQ|b44W8-_TbI4_dcQ|ov2<oxTl=+sFkA|o@pT23mhaTVjb;_CG{<jE-<)=wSuSp-b6adUtnQhm"
    "Ji5G%DsQ`ES}yORb-O`jLF2-qTjnsiN}B1CPO7BSwtF?dY^mS}ZFGLKJHPqPLAv80)p5}I#9_MQh`Zy+&s+C94~#lZ"
    "C!MFxxLQej#4Y7bC1~6;u7aH_1x@dR;oFUay5)hXL}2-aUsm29l|lnS$D~*ivI*S;{+xwPtNQY#dY8V*scXI?eq;CD"
    "5m);Y&bC9&L!-|8ql<(mDdU>*s`91Q8(r7CZuDL6TZ+G(`D*4JgG<}*PTJ>5N`sbpY&G@<d$BWXr#q=`4UiXo&-Z;{"
    "?^?XZ*0LO*d!^5lRkWN{@31awTCa5TEdr@-s_24ts-XSO1RcNc{#XQ7(t@uakHBJ*UyOb}+O5`j)JZT#t2G->MPL~P"
    ">-%IFpz@TN;LoYd^lVA-ZSw@#<+$i33ORq6hGn8?EqtPLJ95-bv~Kexz-=cg!X7uVca86iH^5?6)r!334;$xXSi%_o"
    "hmBKGEN3_V`v*sHOr87yivTnyn@yt5o@I}7?kI8-#o@HVIX98-$;yLfo-#a}4LZ4rj$aV5e_W3OpZLgH3XWPoiYk7("
    "Lh|F1?57*Cw_`;xOlXA{Ki%1q2Y!C0iGg8xix~VktKkJDZ;1jw_Y&a6y@DnXx(ec9*jNZcw@wDbvX)5jv)q&l!j;T4"
    "7&cUckgnJb-&>RJ1mS<hQNF*Fmcy{2B^vy^r*6#zKmWZFUi?Z{0mJ%A5dM!!0))SocEF5(6Q_e=L-f<N>fb8ho!`c{"
    "q=29G3i!qQaWL(DExPr-I0=SnEoI>6gIHM94+^V5_`57vl;2gf!4LjRtrUihku9yb`1NKP&iu+-id$M5#ILtBNZ}1#"
    "HTg%*8iAej28}G@=tMr}iN!F8gTZyqFZ6dfC(_^G93%LBMW?`6JPeXxkS6k(MnLQsjmXE~)5BOk4Dt|94hAoAcAyzM"
    "J@E1moVoj(oCQ2&SNc8--iN_&k+l||3vBY&F!*QO=gay-805eV{ujqYMEt{_!pn9T+=fgd16hFTjtYki0KwqXFt`eX"
    "{|U?WgFx$j4j6n71{*M_Lu^UTVRtGF&Tvk=Ghr|<@;UZKyv}T7;2*{kVJsO2zk!$QIO{wcIpk%Spvdp`Q4wpqA6d3W"
    "#_$+3i_i=WG75p%0;B;sz=T0D!}}M(cnQwhS@f|GPU36;D`53P(Z^@7PhcCO6luXmZK`zF2X*<<(v3kpN?Nm#flGB8"
    "5i;q1d?R)kmo{!pih9J-C-IG=5fbo(NRf`=8?_o~#YQ_GBh_!@p}TR?1NerX0M}^}Y0(CeA#KAqn(+u}*+!B?n!7=i"
    "gWx2tmL9`5v|{kGLJYnIf(#gBZYc7kO&j}gImjSB0wh&Sq}mN43Vc2zP1=EPG{k~;3TmaD_{J<KX5B`H1iT-gAnn6H"
    "EIlNVw&EKY`e7Vwo<xk_(a|Z>#PsOsumAa9{^ehE3a@Ai@`=o*Ni*q{T20W8hSWN189VKj&5#pQCh~$e(rSimQy7(5"
    "=cdp-sf8Q|Z-~!X#*q^;9pR1WME`jsO3{Dbh>n_$>W*q}L}g`FWp#@;qN;UgYkL*A-(J&RQRa<kse=E*_u5eU%F3GZ"
    "wn}eAO=(MeWev!us=A^Lq}y3l*;!Lg<};4zzY2c_NvKJS7|bMzBNnI0dUA5&7{lZK8yFzj?U&%-xWL&QK^$_~?CFW="
    "Su@F4x`KlO87=Y3&zVSQS=CBjLatM-C&w(L*_$wAp54bVm)d70T0kQ6G>9|2)~8^~bm0_jmTAOdpGOUU+DuNHCo9Um"
    ">Mrvvcx1Iqnh#7&k6X@pBd0Emo@1hlp_7(#?Ct2|6O*8rzEXLWMyr`Tz+8Ew#^yjbP5G*VOm#s)72?|?hQ3z?J-W<X"
    "I6qm8*rrxeiCEx4cZ<g$1Kmmzh=a~OoSU7Pv@*hN#PladM<=EyW+zOO*3nU~a<qT2yQ_Qe=x|FHY$#KC73gU5^q6Jb"
    "?2SBWK0iKj!fc&oqyk?@0a`a<@C&pM!Kn&yxa8O1)928_i<tk&)2r1yJ34MYZkn4!QXUJ*fMUo+k<WCe7%@G~=VwgQ"
    "<8z>07{LP6{v}6!?0!b{0i8XP&%$64jR+s}oRK{^kaPqF--kgNtgE<f_%yRX6rfAf%#2qKr_H3rGK1t|%#1?PKzYNI"
    "WqfYZyo>x>P$Vdcv$jbv?7kSs@pmxQJDBnvEb1LB`W-Ct9gIL>%sZIk9ZZcL#lMT`L9%s81Rmv)C_c026MJY$5+zBZ"
    "B_)&uki2e5`MMgD$Uf8XiH0jRZgI-GNGgqD*+z7{o{HDg@%2=Ey(_+PA=0CaU&No=<so7(?|F6)<H(sN3Mrz{-o13j"
    "P3&BkV|XNuCEmjl7v=VP$NVzZ^WU)4cQL~+u>4<O#lOG|fJBYXct+t-#XUoKqN|=!dSa4Z%=mnUP03Q~H7-rPE2e>t"
    ">7-&hT`{}w#x2L}c_w;oN0t+d^+c<|8!+(3%{Vc&M;-g3;`55dCYQSKnW%M1e6+|Tkzbiu7lYWEL=9q65L=JHq|qQQ"
    "gK;?~jRo;Y7*}A@7!X&&IDtvyKs*Y@qcQ0Y5Ldytnn@D_<FS}j3F2`u9*;?3{yShi0h1CSo(SVfO!{OPPr;;7Af5{2"
    "Y0P)iVLStqDnL9F#x<B!1>#vSp3Rgq2gbE19}ld={d{oa8O6FGUd7c<#nn&6tDlNjKNYWjDqj6my!xql^;7Zcr{dL5"
    "#jBr+S3ec6ekxx5RJ{7Bc=c29>Zb~>pGx$Ma>F1=6gjatP*hyP4x<P+mg&L7G?sb~OI_@AV>#;*30~omM0}?Alf6!L"
    "wtaY6Qoa$Zz%w_J;_$==`b1p)pgb8b+^81gB^wGU9<>o2kE=HfDR}%wEsoc3MBsSQg9sI#wvnBM$357KpTKd$m7y08"
    "KY#cE2ICKg#dUc4g7xyHXD>a#K=eVg=u#}+ieG7avFrJ+2N=3ozm$tfh=qB#IQi#_#Lt#I)8+v)sqYhgpWb_4ib+y_"
    "zy4GuCXac5N${w3kr>P?dGzI|XQO=neCjB9ouizV@A^HMSPw8<8ugBxSQmrekJe@2oj-!6CU&3)UiQHs*N=%%mLkvu"
    "$*I>8uO?ngyP9S@2F=UTd9_qtts~Br*XX!#x4@M=<dh`v8;X{cJHdpPf|ox+rkY>N?NMW|SL=J@u)oX71L0d`@x58t"
    "kJZv%wfM&gI1H0=doj`5n6#IWz8!(XPzLY6tweD`0^@Pg-VE{E$v6ztQJ5v|s}{eV-=YLRKdHh&_<sTK?L+D"
)

core = {"__name__": "core", "__file__": os.path.abspath(sys.argv[0])}
exec(marshal.loads(zlib.decompress(base64.b85decode(_CORE))), core)

# ---------- no conditional formatting on blank cells ----------
def has_data(value):
    return value is not None and not (isinstance(value, str) and not value.strip())

def filled_blocks(cells, cf):
    """The parts of one rule's ranges that hold data, as rectangles."""
    columns = {}
    for (r, c), cell in cells.items():
        if has_data(cell.value) and any(
                a.min_row <= r <= a.max_row and a.min_col <= c <= a.max_col for a in cf.sqref.ranges):
            columns.setdefault(c, []).append(r)
    blocks, open_blocks = [], {}                    # (top, bottom) -> block still growing
    for c in sorted(columns):
        runs = []
        for r in sorted(columns[c]):
            if runs and r == runs[-1][1] + 1:
                runs[-1][1] = r
            else:
                runs.append([r, r])
        for top, bottom in runs:
            block = open_blocks.get((top, bottom))
            if block and block[3] == c - 1:
                block[3] = c                        # same rows in the next column: widen
            else:
                block = open_blocks[top, bottom] = [top, c, bottom, c]
                blocks.append(block)
    return blocks

def strip_blank_formatting(ws):
    old = ws.conditional_formatting
    new = type(old)()
    for cf in old:
        blocks = filled_blocks(ws._cells, cf)
        if not blocks:
            continue                                # nothing but blanks: drop the rule
        # rule formulas are relative to the top-left corner, so shift them if it moves
        start = f"{get_column_letter(min(a.min_col for a in cf.sqref.ranges))}{min(a.min_row for a in cf.sqref.ranges)}"
        moved = f"{get_column_letter(min(b[1] for b in blocks))}{min(b[0] for b in blocks)}"
        sqref = " ".join(f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}"
                         for r1, c1, r2, c2 in blocks)
        for rule in cf.rules:
            rule = copy.deepcopy(rule)
            if start != moved:
                rule.formula = [Translator("=" + f, origin=start).translate_formula(moved)[1:]
                                for f in rule.formula]
            new.add(sqref, rule)
    ws.conditional_formatting = new

class CleanWorkbook(core["Workbook"]):
    """The output workbook: blank cells lose conditional formatting just before saving."""
    def save(self, filename):
        for ws in self.worksheets:
            strip_blank_formatting(ws)
        super().save(filename)

core["Workbook"] = CleanWorkbook                    # module level, so the worker process has it too

# ---- heavy work runs in a second process, so it can never stall the animation
# (a thread shares Python's interpreter lock with the window; a process does not)
import multiprocessing as mp, types

JOBS = ("process_pipeline", "_backend_header_scan_worker",
        "_load_columns_from_locked_sheets_worker", "_bg_load_files")
SNAPSHOT = ("files", "selected_sheets_snapshot", "selected_criteria_values",
            "locked_header", "empty_column_mode", "formula_mode", "output_dir",
            "sheets_locked", "header_locked", "is_processing")

class Remote:
    """Inside the worker: records a UI call so the window process can run it."""
    def __init__(self, out, path): self.out, self.path = out, path
    def __getattr__(self, name): return Remote(self.out, self.path + (name,))
    def __call__(self, *a, **k): self.out.put(("call", self.path, a, k))

class Stand:
    """Inside the worker: takes the place of the app object."""
    def __init__(self, out, stop, state):
        self.__dict__.update(state, _out=out, _stop=stop)
    def __getattr__(self, name): return Remote(self._out, (name,))
    def __setattr__(self, name, value):
        self.__dict__[name] = value
        self._out.put(("set", name, value))
    @property
    def abort_requested(self): return self._stop.is_set()
    def dispatch_to_ui(self, func, *args): func(*args)

def worker_main(inbox, out, stop):
    name, state = inbox.get()                       # waits until there is work
    try:
        if name == "_bg_load_files":
            for fp in state["files"]:
                wb = None
                try:
                    wb = core["load_workbook"](fp, read_only=True)
                    out.put(("sheets", fp, list(wb.sheetnames)))
                except Exception as e:
                    out.put(("bad_file", fp, str(e)))
                finally:
                    if wb:
                        wb.close()
        else:
            core["AutoReportApp"].__dict__[name](Stand(out, stop, state))
        out.put(("done",))
    except BaseException as e:
        out.put(("crash", f"{type(e).__name__}: {e}"))

class Worker:
    def __init__(self):
        self.inbox, self.out, self.stop = mp.Queue(), mp.Queue(), mp.Event()
        self.proc = mp.Process(target=worker_main, daemon=True,
                               args=(self.inbox, self.out, self.stop))
        self.proc.start()

spare = []                                          # one worker kept warm

def warm_up():
    if not spare:
        spare.append(Worker())

def run_job(app, name):
    # Reset and Stop leave this flag on, and only Export turned it off, so later
    # value scans stopped at once. A new job must always start with it off.
    app.abort_requested = False
    w = spare.pop() if spare else Worker()
    epoch = getattr(app, "_epoch", 0)               # changes on Clear
    state = {k: getattr(app, k, None) for k in SNAPSHOT}
    lock = state["selected_sheets_snapshot"]
    live = app.selected_sheets_snapshot if hasattr(app, "selected_sheets_snapshot") else None
    files = app.files
    if name == "_bg_load_files":
        app.update_status("Indexing workbooks")
    w.inbox.put((name, state))

    def stale():
        if getattr(app, "_epoch", 0) != epoch:
            return True
        if name == "_bg_load_files":
            return app.files is not files
        if name == "_load_columns_from_locked_sheets_worker":
            return not app.sheets_locked or app.selected_sheets_snapshot is not live
        return False

    def handle(msg):
        kind = msg[0]
        if kind == "call":
            _, path, a, k = msg
            target = app
            for part in path:
                target = getattr(target, part)
            target(*a, **k)
        elif kind == "set":
            setattr(app, msg[1], msg[2])
        elif kind == "sheets":
            keys, norm = core["AUTO_SELECT_KEYS"], core["normalize_sheet"]
            app.file_sheet_vars[msg[1]] = {
                s: tk.BooleanVar(value=any(key in norm(s) for key in keys)) for s in msg[2]}
        elif kind == "bad_file":
            messagebox.showerror("Workbook Error",
                                 f"Failed to open {os.path.basename(msg[1])}: {msg[2]}")

    def finish(error=None):
        if name == "_bg_load_files" and not stale():
            app.render_sheets_tree()
            app.update_status("Standby")
        if error and not stale():
            app.log(f"Background task failed: {error}")
            app.update_status("Standby")
            if name in ("process_pipeline", "_backend_header_scan_worker"):
                app.is_processing = False
                app._set_theme_toggle_locked(False)
        app.after(300, lambda: threading.Thread(target=warm_up, daemon=True).start())

    def pump():
        if app.abort_requested or stale():
            w.stop.set()
        began, alive = time.perf_counter(), w.proc.is_alive()
        while time.perf_counter() - began < .004:   # never hog a frame
            try:
                msg = w.out.get_nowait()
            except queue.Empty:
                if not alive:
                    return finish("the worker process stopped unexpectedly")
                break
            if msg[0] == "done":
                return finish()
            if msg[0] == "crash":
                return finish(msg[1])
            if not stale():
                try:
                    handle(msg)
                except Exception as e:
                    app.log(f"Display error: {e}")
        app.after(10, pump)
    pump()

class JobThread:
    """What the core sees as threading.Thread: heavy jobs go to the worker."""
    def __init__(self, *a, **k):
        self.target, self.args, self.kwargs = k.get("target"), a, k
    def start(self):
        name = getattr(self.target, "__name__", "")
        if name not in JOBS:
            return threading.Thread(*self.args, **self.kwargs).start()
        app = getattr(self.target, "__self__", None)
        if app is None:                             # _bg_load_files is a closure
            app = self.target.__closure__[0].cell_contents
        run_job(app, name)

original_reset = core["AutoReportApp"].reset_application
def reset_application(self):
    self._epoch = getattr(self, "_epoch", 0) + 1
    original_reset(self)
    self._values_ready = self._values_locked = False

# ---------- partition values: their own Select all, Clear selection and Lock ----------
# Locking the column only lists the values. They stay editable until "Lock values".
original_render_values = core["AutoReportApp"].render_parameter_list
original_lock_column = core["AutoReportApp"]._lock_header_action
original_unlock_column = core["AutoReportApp"]._unlock_header_action

def render_parameter_list(self):
    original_render_values(self)
    # the program redraws every box ticked (also on a theme change); show the real choice
    for value, var in self.checkbox_vars.items():
        var.set(value in self.selected_criteria_values)
    self._values_ready = True

def lock_column(self):
    self._values_ready = self._values_locked = False      # a new list is on its way
    original_lock_column(self)

def unlock_column(self):
    self._values_ready = self._values_locked = False
    original_unlock_column(self)

def values_state(app):
    """(values are listed for the locked column, values are locked)"""
    ready = bool(app.header_locked and getattr(app, "_values_ready", False) and app.checkbox_vars)
    return ready, ready and getattr(app, "_values_locked", False)

def sync_values(app):
    ready, locked = values_state(app)
    state = "normal" if ready and not locked and not app.is_processing else "disabled"
    boxes = [w for w in checklist(app.param_scroll) if isinstance(w, ctk.CTkCheckBox)]
    for widget in [app.hdr_select_all_btn, app.hdr_clear_all_btn] + boxes:
        if widget.cget("state") != state:
            widget.configure(state=state)

def toggle_values_lock(app):
    ready, locked = values_state(app)
    if not ready or app.is_processing:
        return
    if not locked and not app.selected_criteria_values:
        core["messagebox"].showerror("Selection Required", "Select at least one value to continue.")
        return
    app._values_locked = not locked
    app.log("Partition values unlocked." if locked else
            f"Partition values locked: {len(app.selected_criteria_values)} selected.")

def choose_output_folder(self):
    """Select output folder: only selects. "Open output folder" is what opens it."""
    try:
        start = self.output_dir if self.output_dir and os.path.exists(self.output_dir) else core["DEFAULT_OUTPUT_DIR"]
        chosen = core["filedialog"].askdirectory(title="Choose Destination Folder", initialdir=start)
        if not chosen:
            return
        self.output_dir = chosen
        os.makedirs(self.output_dir, exist_ok=True)
        self.log(f"📁 Destination set: {self.output_dir}")
    except Exception as e:
        core["messagebox"].showerror("Destination Error", f"Unable to set destination folder:\n{e}")

def install_workers():
    core["threading"] = types.SimpleNamespace(**{**vars(threading), "Thread": JobThread})
    core["AutoReportApp"].reset_application = reset_application
    core["AutoReportApp"].open_output_folder = choose_output_folder
    core["AutoReportApp"].render_parameter_list = render_parameter_list
    core["AutoReportApp"]._lock_header_action = lock_column
    core["AutoReportApp"]._unlock_header_action = unlock_column

# ---------- wording ----------
BUTTONS = {"Lock Sheets": "Lock worksheets", "Unlock Sheets": "Unlock worksheets",
           "Lock Column": "Lock column", "Unlock Column": "Unlock column",
           "Commit Configuration": "Lock configuration", "Unlock Configuration": "Unlock configuration",
           "Export": "Export files", "Clear": "Reset", "Stop": "Stop export",
           "All": "Select all", "None": "Clear selection", "Destination Folder": "Select output folder"}
PHRASES = {"Selection Required": "Selection required", "Column Required": "Column required",
           "Setup Incomplete": "Setup incomplete", "Workbook Error": "Workbook error",
           "Load at least one workbook before locking sheets.": "Add at least one workbook before you lock worksheets.",
           "Select at least one worksheet to continue.": "Select at least one worksheet.",
           "Load at least one workbook first.": "Add at least one workbook first.",
           "Complete these steps before exporting:": "Complete the following steps before you export:",
           "Commit configuration options": "Lock the export configuration",
           "Scanning unique keys": "Reading distinct values", "Configuration committed. Ready to export.": "Configuration locked. Ready to export.",
           "Stop requested. Finishing current step": "Stop requested. Completing the current step",
           "Destination set:": "Output folder:", "Export started:": "Export started."}
EMOJI = re.compile("[\u2190-\u21ff\u2300-\u27bf\u2b00-\u2bff\ufe0f\U0001f000-\U0001faff]\\s?")


def clean(text):
    text = EMOJI.sub("", str(text))
    for old, new in PHRASES.items():
        text = text.replace(old, new)
    return text.strip()


class Dialogs:
    """The program's own dialogs, shown with clearer wording."""
    def __getattr__(self, name):
        show = getattr(messagebox, name)
        return lambda title, message, **k: show(clean(title), clean(message), **k)


# ---------- reading and operating the hidden program ----------
BUTTON_NAMES = ("sheet_select_all_btn", "sheet_clear_all_btn", "sheet_lock_btn", "hdr_select_all_btn",
                "hdr_clear_all_btn", "header_lock_btn", "lock_all_btn", "start_btn", "reset_btn",
                "abort_btn", "clear_log_btn", "theme_btn")
MENUS = ("search_entry", "empty_col_menu", "formula_menu")
commands = queue.Queue()


def descendants(widget):
    for child in widget.winfo_children():
        yield child
        if not isinstance(child, (ctk.CTkCheckBox, ctk.CTkLabel, ctk.CTkButton)):
            yield from descendants(child)


def checklist(frame):
    return [w for w in descendants(frame) if isinstance(w, (ctk.CTkCheckBox, ctk.CTkLabel))]


def rows(frame):
    out = []
    for w in checklist(frame):
        check = isinstance(w, ctk.CTkCheckBox)
        out.append([clean(w.cget("text")), bool(w.get()) if check else None,
                    check and w.cget("state") == "disabled"])
    return out


def button(widget):
    text = EMOJI.sub("", widget.cget("text")).strip()
    return [BUTTONS.get(text, text), widget.cget("state") == "disabled"]


def card(widget):
    texts = [str(w.cget("text")) for w in descendants(widget) if isinstance(w, ctk.CTkLabel)]
    state = next((t for t in texts if t.isupper() and len(t) > 3), "QUEUED")
    percent = next((t for t in texts if t.endswith("%")), "0%")
    return [{"QUEUED": "Waiting", "ACTIVE": "In progress"}.get(state, state.capitalize()), percent]


def snapshot(app):
    status = clean(app.status_label.cget("text")).replace("Status:", "").strip()
    buttons = {n: button(getattr(app, n)) for n in BUTTON_NAMES}
    buttons["output"] = button(app.file_card.open_output_btn)
    buttons["clear_log_btn"][0] = "Clear log"
    ready, locked = values_state(app)
    buttons["values_lock_btn"] = ["Unlock values" if locked else "Lock values",
                                  not ready or app.is_processing]
    return {"theme": app.current_theme, "status": "Ready" if status == "Standby" else status,
            "files": [os.path.basename(f) for f in app.files], "folder": app.output_dir or "",
            "buttons": buttons,
            "menus": {n: [getattr(app, n).get(), list(getattr(app, n).cget("values")),
                          getattr(app, n).cget("state") == "disabled"] for n in MENUS},
            "sheets": rows(app.sheets_scroll), "keys": rows(app.param_scroll),
            "parse": card(app.task_parse), "split": card(app.task_split),
            "log": clean(app.console_log.get("1.0", "end"))[-20000:]}


def open_folder(app):
    """Shows the output folder in File Explorer, without asking to choose one."""
    folder = app.output_dir or core["DEFAULT_OUTPUT_DIR"]
    try:
        os.makedirs(folder, exist_ok=True)          # nothing exported there yet
        os.startfile(os.path.normpath(folder))
    except Exception as e:
        core["messagebox"].showerror("Destination Error", f"Unable to open destination folder:\n{e}")


def operate(app, action, name=None, value=None):
    if action in ("press", "add", "output"):
        app.lift()
        app.focus_force()                      # keeps file dialogs in front
    if action == "press" and name == "values_lock_btn":
        toggle_values_lock(app)
    elif action == "press" and name in BUTTON_NAMES:
        getattr(app, name).invoke()            # disabled buttons ignore this
    elif action == "add":
        app.file_card._browse(None)
    elif action == "open_folder":
        open_folder(app)
    elif action == "output":
        app.file_card.open_output_btn.invoke()
    elif action == "menu" and name in MENUS:
        menu = getattr(app, name)
        if menu.cget("state") != "disabled":
            menu._dropdown_callback(value)
    elif action == "check":
        items = checklist(app.sheets_scroll if name == "sheets" else app.param_scroll)
        if 0 <= value < len(items) and isinstance(items[value], ctk.CTkCheckBox):
            items[value].toggle()


def keep_off_taskbar(app):
    """Keeps the hidden program out of the taskbar and Alt+Tab, so it cannot be closed by itself."""
    if os.name != "nt":
        return
    from ctypes import wintypes as w
    u = ctypes.WinDLL("user32")                     # private copy; argtypes stay local
    u.GetAncestor.restype, u.GetAncestor.argtypes = w.HWND, (w.HWND, w.UINT)
    u.IsWindowVisible.argtypes = (w.HWND,)
    u.GetWindowLongW.argtypes = (w.HWND, ctypes.c_int)
    u.SetWindowLongW.argtypes = (w.HWND, ctypes.c_int, w.LONG)
    u.SetWindowPos.argtypes = (w.HWND, w.HWND, ctypes.c_int, ctypes.c_int,
                               ctypes.c_int, ctypes.c_int, w.UINT)
    hwnd = u.GetAncestor(app.winfo_id(), 2)         # the real top-level window
    style = u.GetWindowLongW(hwnd, -20)             # extended window style
    wanted = (style | 0x80) & ~0x40000              # tool window, not app window
    if style == wanted:
        return
    shown = u.IsWindowVisible(hwnd)
    if shown:                                       # hide and show refreshes the taskbar
        u.SetWindowPos(hwnd, None, 0, 0, 0, 0, 0x97)
    u.SetWindowLongW(hwnd, -20, wanted)
    if shown:
        u.SetWindowPos(hwnd, None, 0, 0, 0, 0, 0x57)


def run_program(window, ready, closed):
    """Runs the original program, invisible, on its own thread."""
    install_workers()
    core["messagebox"] = Dialogs()
    app = core["AutoReportApp"]()
    app.overrideredirect(True)
    app.attributes("-alpha", 0.0)
    app.attributes("-topmost", True)
    app.minsize(1, 1)
    app.protocol("WM_DELETE_WINDOW", window.destroy)   # Alt+F4 closes the whole app, not half
    app.update_idletasks()
    keep_off_taskbar(app)
    app.geometry(f"1x1+{app.winfo_screenwidth() // 2 - 200}+{app.winfo_screenheight() // 2 - 150}")
    app.after(600, lambda: threading.Thread(target=warm_up, daemon=True).start())
    last = [None]

    def pump():
        if closed.is_set():
            app.destroy()
            return
        try:
            keep_off_taskbar(app)              # re-applied if the window is rebuilt
            sync_values(app)
            while not commands.empty():
                operate(app, *commands.get())
                sync_values(app)
            if ready.is_set():
                state = json.dumps(snapshot(app))
                if state != last[0]:
                    window.evaluate_js(f"render({state})")
                    last[0] = state
        except Exception as e:
            app.log(f"Interface error: {e}")
        app.after(150, pump)

    pump()
    app.mainloop()


class Api:
    def send(self, action, name=None, value=None):
        commands.put((action, name, value))

    _before = None

    def win(self, what):
        """Title bar buttons, window dragging and corner resizing."""
        import webview
        from ctypes import wintypes as w
        window = webview.windows[0]
        if what == "close":
            return window.destroy()
        u = ctypes.WinDLL("user32")
        hwnd = w.HWND(window.native.Handle.ToInt64())
        if what == "min":
            u.ShowWindow(hwnd, 6)
            return
        r, start, p = w.RECT(), w.POINT(), w.POINT()
        u.GetWindowRect(hwnd, ctypes.byref(r))
        now = (r.left, r.top, r.right, r.bottom)
        info = (ctypes.c_long * 10)(40)             # MONITORINFO; 5:9 is the work area
        u.GetMonitorInfoW(u.MonitorFromWindow(hwnd, 2), info)
        work = tuple(info[5:9])
        if what == "max":
            if now != work:
                self._before, new = now, work
            else:
                new = self._before or now
            u.SetWindowPos(hwnd, None, new[0], new[1], new[2] - new[0], new[3] - new[1], 0x14)
            return
        if what == "move" and now == work:
            return
        u.GetCursorPos(ctypes.byref(start))
        button = 2 if u.GetSystemMetrics(23) else 1     # respects swapped mouse buttons
        while u.GetAsyncKeyState(button) & 0x8000:
            u.GetCursorPos(ctypes.byref(p))
            dx, dy = p.x - start.x, p.y - start.y
            if what == "move":
                u.SetWindowPos(hwnd, None, r.left + dx, r.top + dy, 0, 0, 0x15)
            else:
                u.SetWindowPos(hwnd, None, 0, 0, max(1000, r.right - r.left + dx),
                               max(640, r.bottom - r.top + dy), 0x16)
            time.sleep(1 / 60)


HTML = r"""<!doctype html><meta charset="utf-8"><style>
:root{--bg:#0b1a2a;--bg2:#12324a;--fg:#f2f8fb;--mut:#b4c8d6;--glass:rgba(255,255,255,.07);--line:rgba(255,255,255,.17);--a:#2dd4bf;--on:#04211d;--off:#2a4054;--solid:#12283b}
.light{--bg:#e6eef3;--bg2:#fff;--fg:#10222f;--mut:#3d5465;--glass:rgba(255,255,255,.74);--line:rgba(16,34,47,.2);--a:#0f766e;--on:#fff;--off:#d3dee5;--solid:#fff}
*{box-sizing:border-box;margin:0;font-family:"Segoe UI",sans-serif}
body{height:100vh;overflow:hidden;color:var(--fg);background:linear-gradient(135deg,var(--bg2),var(--bg));font-size:12px}
canvas{position:fixed;inset:0;z-index:-1}
main{height:100vh;display:grid;grid-template-rows:auto minmax(0,1fr) auto;gap:10px;padding:12px 18px}
header,.row{display:flex;gap:8px;align-items:center;flex-wrap:wrap}h1{font-size:26px}header p{color:var(--mut);margin-right:auto}
.work{display:grid;grid-template-columns:1fr 1fr 1.25fr;gap:12px;min-height:0}
.col{display:flex;flex-direction:column;gap:10px;min-height:0}
.glass{background:var(--glass);border:1px solid var(--line);border-radius:14px;backdrop-filter:blur(14px);padding:10px 12px}
.grow{flex:1;display:flex;flex-direction:column;min-height:0}
h3{font-size:13px;margin-bottom:7px;color:var(--a)}
.source{display:grid;grid-template-columns:1fr 1fr;gap:8px}.source button{min-height:32px;padding:6px 8px}.source .y{grid-column:1/-1}
.list,pre{flex:1;overflow:auto;min-height:0;margin-top:7px}pre{white-space:pre-wrap;font:11px Consolas,monospace}
.list label{display:flex;gap:7px;padding:3px 0}.list b{display:block;padding:6px 0 2px}.empty{color:var(--mut)}
button{border:1.5px solid var(--line);background:none;color:var(--fg);border-radius:18px;padding:6px 13px;font-weight:700;font-size:11px;cursor:pointer}
button.y{background:var(--a);border-color:var(--a);color:var(--on)}
button:disabled,button.y:disabled{background:var(--off);border-color:var(--line);color:var(--mut);cursor:default}
select{width:100%;margin:3px 0 7px;padding:6px;border-radius:10px;background:var(--solid);color:var(--fg);border:1px solid var(--line)}
input{accent-color:var(--a)}.mut{color:var(--mut);margin:5px 0;overflow-wrap:anywhere}
.stage{display:flex;justify-content:space-between;padding:4px 0}.bar{height:8px;border-radius:4px;background:var(--off);overflow:hidden;margin-bottom:6px}.bar i{display:block;height:100%;width:0;background:var(--a);transition:width .2s}footer{text-align:right;color:var(--mut)}
body::before{content:"";position:fixed;top:4px;left:50%;width:90px;height:5px;margin-left:-45px;border-radius:3px;background:var(--a)}
#bar{position:fixed;top:0;left:0;right:0;height:32px;display:flex;background:#fff;color:#111;z-index:9;user-select:none;transform:translateY(-100%);transition:transform .25s cubic-bezier(.2,.8,.2,1);will-change:transform}
#bar.on{transform:none}#bar span{flex:1;padding-left:12px;line-height:32px}
#bar button{width:46px;border:0;border-radius:0;padding:0;color:#111;font:14px "Segoe UI Symbol"}
#bar button:hover{background:#e5e5e5}#bar button.x:hover{background:#e81123;color:#fff}
#grip{position:fixed;right:0;bottom:0;width:16px;height:16px;cursor:nwse-resize;z-index:8}
</style><div id="bar"><span onmousedown="if(event.button==0)win('move')" ondblclick="win('max')">SheetGrid Studio</span><button onclick="win('min')">&#8211;</button><button onclick="win('max')">&#9633;</button><button class="x" onclick="win('close')">&#10005;</button></div>
<div id="grip" onmousedown="win('size')"></div><canvas id="c"></canvas><main>
<header><h1>SheetGrid Studio</h1><p>Split Excel workbooks by column value</p><span id="status">Starting...</span><button onclick="press('theme_btn')" id="theme">Change theme</button></header>
<section class="work">
<div class="col"><div class="glass"><h3>Source workbooks</h3><div class="source"><button class="y" onclick="send('add')">Add workbooks</button><button id="output" onclick="send('output')">Select output folder</button><button onclick="send('open_folder')">Open output folder</button></div><p class="mut" id="files">No workbooks added</p><p class="mut" id="folder"></p></div>
<div class="glass grow"><h3>Worksheets</h3><div class="row"><button id="sheet_select_all_btn"></button><button id="sheet_clear_all_btn"></button><button class="y" id="sheet_lock_btn"></button></div><div class="list" id="sheets"></div></div></div>
<div class="col"><div class="glass"><h3>Partition column</h3><select id="search_entry"></select><button class="y" id="header_lock_btn"></button></div>
<div class="glass grow"><h3>Partition values</h3><div class="row"><button id="hdr_select_all_btn"></button><button id="hdr_clear_all_btn"></button><button class="y" id="values_lock_btn"></button></div><div class="list" id="keys"></div></div></div>
<div class="col"><div class="glass"><h3>Export settings</h3>Blank columns<select id="empty_col_menu"></select>Formulas<select id="formula_menu"></select><button class="y" id="lock_all_btn"></button></div>
<div class="glass"><h3>Export</h3><div class="stage"><span>Index and group values</span><span id="parse"></span></div><div class="bar"><i id="parse_bar"></i></div><div class="stage"><span>Create split workbooks</span><span id="split"></span></div><div class="bar"><i id="split_bar"></i></div><div class="row"><button class="y" id="start_btn"></button><button id="abort_btn"></button><button id="reset_btn"></button></div></div>
<div class="glass grow"><div class="row"><h3 style="margin:0 auto 0 0">Activity log</h3><button id="clear_log_btn"></button></div><pre id="log"></pre></div></div>
</section><footer>Avinash Sharma</footer></main>
<script>
const $=i=>document.getElementById(i);
function send(a,n,v){pywebview.api.send(a,n,v)}
function press(n){send('press',n)}
function win(w){pywebview.api.win(w)}
let hideT=0;
function bar(on){if(on){clearTimeout(hideT);hideT=0;$('bar').classList.add('on')}else if(!hideT)hideT=setTimeout(()=>{$('bar').classList.remove('on');hideT=0},700)}
addEventListener('mousemove',e=>bar(e.clientY<($('bar').classList.contains('on')?48:14)));
document.documentElement.addEventListener('mouseleave',e=>bar(e.clientY<14));
const seen={};
function changed(k,v){const s=JSON.stringify(v);if(seen[k]===s)return false;seen[k]=s;return true}
function el(tag,text){const e=document.createElement(tag);e.textContent=text;return e}
function list(id,items){const box=$(id),top=box.scrollTop;box.replaceChildren();
items.forEach(([text,on,off],i)=>{if(on===null){box.append(el('b',text));return}const l=el('label',''),c=document.createElement('input');c.type='checkbox';c.checked=on;c.disabled=off;c.onchange=()=>{delete seen[id];send('check',id,i)};l.append(c,text);box.append(l)});
if(!items.length){const p=el('p',id=='sheets'?'Add workbooks to list their worksheets.':'Lock a column to list its values.');p.className='empty';box.append(p)}box.scrollTop=top}
function render(s){
document.body.className=s.theme=='light'?'light':'';
$('status').textContent=s.status;
$('files').textContent=s.files.length?`${s.files.length} added: ${s.files.join(', ')}`:'No workbooks added';
$('folder').textContent=s.folder?`Output folder: ${s.folder}`:'';
for(const[n,[text,off]]of Object.entries(s.buttons)){const b=$(n);if(!b||n=='theme_btn')continue;if(n!='output'){b.textContent=text;b.onclick=()=>press(n)}b.disabled=off}
$('theme').disabled=s.buttons.theme_btn[1];
for(const[n,[value,values,off]]of Object.entries(s.menus)){const m=$(n);if(changed(n,values))m.replaceChildren(...values.map(v=>new Option(v,v)));m.value=value;m.disabled=off;m.onchange=()=>send('menu',n,m.value)}
for(const id of['sheets','keys'])if(changed(id,s[id])||!$(id).children.length)list(id,s[id]);
for(const id of['parse','split']){$(id).textContent=s[id].join(', ');$(id+'_bar').style.width=s[id][1]}
if(changed('log',s.log)){$('log').textContent=s.log;$('log').scrollTop=1e9}}
const c=$('c'),g=c.getContext('2d');let W,H,last=0;
function size(){const r=devicePixelRatio;W=innerWidth;H=innerHeight;c.width=W*r;c.height=H*r;c.style.width=W+'px';c.style.height=H+'px';g.setTransform(r,0,0,r,0,0)}
addEventListener('resize',size);size();
const R=Math.random,P=Array.from({length:90},()=>({x:R()*W,y:R()*H,u:R()*40-20,v:R()*40-20,r:R()*2+1}));
function frame(t){const d=Math.min((t-last)/1000,.05);last=t;g.clearRect(0,0,W,H);
g.fillStyle=g.strokeStyle=getComputedStyle(document.body).getPropertyValue('--a');
P.forEach((p,i)=>{p.x=(p.x+p.u*d+W)%W;p.y=(p.y+p.v*d+H)%H;g.globalAlpha=.7;g.beginPath();g.arc(p.x,p.y,p.r,0,7);g.fill();
for(let j=i+1;j<P.length;j++){const q=P[j],k=Math.hypot(p.x-q.x,p.y-q.y);if(k<100){g.globalAlpha=(1-k/100)*.35;g.beginPath();g.moveTo(p.x,p.y);g.lineTo(q.x,q.y);g.stroke()}}});
g.globalAlpha=1;requestAnimationFrame(frame)}
requestAnimationFrame(frame);
</script>"""


def hide_console():
    if os.name == "nt":
        hwnd = ctypes.windll.kernel32.GetConsoleWindow()
        if hwnd:
            ctypes.windll.user32.ShowWindow(hwnd, 0)


def main():
    import webview
    hide_console()
    ready, closed = threading.Event(), threading.Event()
    window = webview.create_window("SheetGrid Studio", html=HTML, js_api=Api(), width=1180,
                                   height=720, min_size=(1000, 640), background_color="#0b1a2a",
                                   frameless=True, easy_drag=False)
    window.events.loaded += ready.set
    window.events.closed += closed.set
    program = threading.Thread(target=run_program, args=(window, ready, closed))
    program.start()
    webview.start()
    closed.set()
    program.join(timeout=5)


if __name__ == "__main__":
    mp.freeze_support()                             # needed for the PyInstaller exe
    main()
