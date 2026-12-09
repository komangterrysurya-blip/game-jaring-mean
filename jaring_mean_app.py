"""
JARING MEAN: game statistika (Streamlit)
Task 2 Statistika Matematika: panjang pensil 1000 siswa, sampel berukuran 100,
histogram semua sampel, dan selang kepercayaan (CI) 95% untuk mean.

Isi aplikasi (dua tab):
  1) Game   : ambil 100 pensil dari kotak, lalu lempar jaring selebar yang kamu pilih untuk
              menangkap rata-rata sebenarnya (pensil emas) yang tersembunyi.
  2) Analisis K sampel : bagian laporan tugas. K sampel, histogram SEMUA sampel,
              CI untuk setiap sampel, grafik CI, dan sebaran mean sampel. Semua bisa diubah lewat slider.

Data panjang pensil 1000 siswa sudah tertanam di file ini (tidak perlu file Excel atau unggahan).
Jalankan:
    streamlit run jaring_mean_app.py
"""


import numpy as np
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from matplotlib.figure import Figure
from scipy import stats

# ----------------------------------------------------------------------------
# PENGATURAN
# ----------------------------------------------------------------------------
# Data panjang pensil 1000 siswa (disalin utuh dari data_tugas_2_stat_mat.xlsx, urutan baris sama).
DATA_PENSIL = (
    10.165041456057224, 13.604127414291725, 9.800390924065141, 8.562134351232089, 11.129924385168124, 10.36702431316371, 9.968711108522257, 10.583679593546549,
    13.776040102820843, 7.796248862869106, 8.838347892160527, 9.589006165479077, 8.959774529794231, 8.358384800667409, 4.814570527523756, 6.853539414587431,
    7.340119080035947, 8.852986209385563, 11.117382453230675, 8.778230292373337, 3.502860888838768, 8.766411408723798, 10.295979134534718, 10.001912212610478,
    9.768997440696694, 7.600789356511086, 9.97452505340334, 14.047997208544984, 5.971957105211914, 11.831908775784541, 12.619308361317962, 12.787483026622795,
    9.807309905008879, 9.605242919642478, 8.631410562666133, 11.205030457640532, 11.08994527181494, 7.950280885561369, 8.42935267224675, 10.71188196670846,
    10.450140760221984, 9.537767507717945, 9.820370248926338, 10.967511368799023, 10.3162585926475, 10.974569047684781, 9.529436536249705, 9.455326360475738,
    8.511145804513944, 7.956479091953952, 7.941463334427681, 7.713807715626899, 12.835977284121327, 14.730973159894347, 7.105096554150805, 9.937031134322751,
    8.025400600454304, 8.232315192581154, 7.142531356075779, 10.811746758699883, 8.509733813989442, 12.878427949326579, 6.921824276796542, 7.553304638131522,
    10.822224137664307, 8.363737176987343, 10.755740074964706, 10.449042545369593, 13.219747668481432, 12.690949258976616, 10.80460949902772, 11.375751708110329,
    8.333832991193049, 12.505298652977217, 9.581971223960863, 9.594474502373487, 7.408222043304704, 9.100391505635343, 9.486067281395663, 11.45176727528451,
    11.90384525922127, 12.451229192956816, 8.416201378859114, 9.761139406473376, 9.593067059322493, 6.104652382200584, 10.142945282277651, 6.080932760378346,
    7.552008608181495, 12.168435457861051, 12.492943167453632, 10.153991095430683, 7.936001818743534, 14.225839802529663, 6.70474608137738, 11.30167109091417,
    11.311329924646998, 11.145390342571773, 11.15477632789407, 12.5882400223054, 9.715155354351737, 6.906226442661136, 9.605399807478534, 9.427645889227279,
    11.54144800035283, 13.059803930227645, 9.286976617440814, 8.370140019687824, 9.462784217030276, 12.665447027538903, 12.313759068783838, 11.272501322091557,
    9.827741703484207, 6.253554854774848, 10.172258296515793, 10.47276671466534, 11.095986590371467, 14.018766048830003, 9.274573383445386, 6.8171596265165135,
    11.179628270620015, 7.61174876766745, 8.62172899156576, 13.30001967085991, 14.217308742227033, 10.870752501214156, 7.3559670252143405, 9.437045516970102,
    8.578923623426817, 10.666259438730776, 10.895377070264658, 8.818002495681867, 10.593265667703236, 10.500031092087738, 11.521757440059446, 15.427427822723985,
    8.285948095144704, 8.005123416078277, 10.890477167558856, 8.074622453714255, 9.21525841273251, 16.4680352807045, 9.457709236594383, 12.548804332036525,
    10.578891103941714, 9.468334408447845, 12.6017323762062, 9.62488118399051, 9.542324076173827, 8.541254626616137, 10.80162408266915, 10.269089923676802,
    9.096326064318419, 8.451130522880703, 10.439163159171585, 11.69184659171151, 9.066744749143254, 9.689473497710424, 7.094146237941459, 10.811746758699883,
    10.371226178685902, 12.664328349055722, 12.35548668570118, 12.12462055060314, 8.896005308779422, 8.95469045441132, 10.72216153057525, 7.072882251814008,
    8.53826011531055, 9.835727066965774, 12.392625901848078, 13.294062480563298, 8.703428900626022, 13.204750100849196, 7.996551428514067, 12.266601768496912,
    10.808922777650878, 7.250406522653066, 8.766779754078016, 9.264432517520618, 10.256743533100234, 13.467648639343679, 8.08117536304053, 10.117493073048536,
    7.971121956652496, 11.144489942817017, 10.149848347064108, 9.989520347298821, 8.082389538467396, 10.150766936712898, 10.136349171953043, 8.210960256983526,
    7.254335539764725, 11.629218786547426, 12.225215212092735, 9.015426510595717, 11.024145603878424, 11.19276364785037, 10.461288891528966, 7.776203599642031,
    10.390546119888313, 6.6654741001548246, 10.976465344137978, 11.259040800505318, 11.943453753483482, 12.301549102412537, 6.430251485435292, 9.005049176048487,
    12.396072886767797, 9.90411197359208, 11.251776211574906, 9.091580775711918, 10.335794538841583, 7.470713424263522, 8.961875462555327, 4.198587955906987,
    9.238175405480433, 9.671651949029183, 12.006481736316346, 14.470784915611148, 13.080676833633333, 13.559252945706248, 10.764621290727518, 10.729023668100126,
    5.659018168225884, 11.715379767119884, 9.031801962701138, 12.05256583285518, 9.84539499564562, 8.384178070409689, 12.160741132684052, 11.243597580469213,
    11.866392267402261, 9.329370439227205, 12.910255716415122, 8.560747371811885, 8.236157807696145, 11.035673449223395, 10.259365151578095, 12.535080056986772,
    9.959377419145312, 8.634116309403908, 10.302011358144227, 11.687476469669491, 8.930234141880646, 9.47356400298304, 7.609561432909686, 6.829574229195714,
    13.554050636012107, 9.91544427757617, 9.736776317149634, 11.330549821432214, 9.724886947660707, 10.177940364665119, 8.881723968224833, 11.214584699482657,
    10.062968865677249, 11.34202309709508, 6.890956026618369, 8.320590748335235, 10.793506842455827, 12.311967364221346, 9.154742909013294, 9.771462171338499,
    9.871317868382903, 8.164598764560651, 10.537847881787457, 11.01891600934323, 12.003193912969436, 7.481236277963035, 12.345414031879045, 9.238505097309826,
    10.408494997827802, 9.112058048922336, 8.028638401592616, 11.578155206516385, 14.42720192950219, 9.22401002550032, 9.110200405993965, 11.58610419020988,
    13.113664206466638, 8.659318407590035, 9.631263563060202, 11.586940925335512, 12.717279130592942, 11.911562321765814, 13.306004145997576, 8.130533640505746,
    10.677268872095738, 11.111664005293278, 7.4261845636647195, 10.70064743340481, 11.04987066151807, 10.641405222268077, 10.328502665070118, 12.709984983084723,
    12.99862222163938, 10.051948063628515, 12.372407834627666, 12.420074451947585, 11.158755367214326, 10.331294813804561, 12.117908479704056, 9.592910171486437,
    8.00839304953115, 13.297036528238095, 7.580875970015768, 11.758880898705684, 8.89190576141118, 8.674220478278585, 9.018016296759015, 9.06964603724191,
    7.886907294741832, 9.547503648500424, 5.725902408594266, 10.744580574973952, 13.764289431273937, 8.38629719306482, 11.679843535384862, 11.32159129861975,
    9.153908447624417, 6.834403646062128, 10.413338057114743, 13.389195626368746, 9.81345581545611, 7.851555235683918, 11.337812136625871, 11.361440808977932,
    10.068021108745597, 10.898421603778843, 7.056711436016485, 7.629756762762554, 7.948466443631332, 9.15507942205295, 13.735021891770884, 12.340248101972975,
    7.861341398674995, 10.610075403528754, 7.856998561474029, 13.121394911431707, 8.743196556461044, 8.197454260662198, 7.391832948778756, 11.848025021899957,
    9.193896655924618, 12.719980329857208, 10.552299752598628, 9.469127942575142, 10.783584255259484, 11.813136805139948, 10.78540324466303, 8.550224518112373,
    9.953715814626776, 9.6694805304287, 11.795669959392399, 9.918507000984391, 8.346356733236462, 12.422302713966928, 11.304888428421691, 10.773848114477005,
    9.671651949029183, 8.721873453177977, 10.72738885137369, 8.491698534053285, 12.363467501709238, 9.74927050061524, 9.325000317185186, 10.203453964786604,
    9.228462002065498, 7.702007021871395, 7.7796096573001705, 11.482603693148121, 9.373073933384148, 15.012188921682537, 9.321273662644671, 9.913452484179288,
    8.363523445732426, 14.881876520812511, 11.370326572214253, 10.714489942765795, 9.500441845157184, 10.397722033085302, 14.360554157756269, 9.831120476301294,
    12.253564161946997, 11.494918251410127, 8.729372236994095, 7.24369899922749, 10.467105110146804, 7.527229425031692, 6.944625308969989, 9.044680407678243,
    11.846151462814305, 7.916356733185239, 8.479675014095847, 10.390700733987615, 6.710675986832939, 11.181815605377778, 12.112824404321145, 8.618623067159206,
    10.043071395339211, 10.182549229066353, 7.73659510537982, 9.630952061124844, 9.986612237989902, 9.065209976834012, 9.833885340194684, 10.131901742861373,
    9.026463228801731, 8.044986568856984, 7.972913661214989, 10.059294507082086, 6.972346707480028, 8.313833202701062, 12.929346010205336, 8.943274022167316,
    7.96137217344949, 8.844318724877667, 10.216377884498797, 7.907648321415763, 11.05936578620458, 11.91906565305544, 12.34511389862746, 9.94468453223817,
    11.087460077542346, 9.954632130538812, 10.501136128150392, 7.103350324323401, 8.384600985446014, 11.355851964035537, 12.437027433188632, 12.201504685217515,
    8.662378857261501, 8.343769220809918, 9.096835381351411, 10.334241576638306, 12.604947439976968, 10.402246769226622, 9.46040588838514, 8.373336893564556,
    7.908971636206843, 8.480898284469731, 10.915720193006564, 10.921158971323166, 12.534397935960442, 8.072430571482982, 8.771218088222668, 10.605427885602694,
    12.934730218839832, 9.764067979413085, 9.659239620086737, 10.495454060001066, 5.569232851266861, 12.200663402618375, 5.802281773649156, 13.092754923272878,
    6.131828083889559, 11.19422566058347, 11.092962520488072, 7.886375240341295, 9.05033746472327, 12.724227670114487, 10.429295141657349, 8.967646206438076,
    7.637764863611665, 11.411244738847017, 7.16151251050178, 9.379017481260234, 8.832183791819261, 13.793466021306813, 11.697103471087757, 11.787670953490306,
    7.453951436909847, 8.643374965467956, 9.1440245139529, 9.136475707928184, 10.297061433229828, 11.358935151074547, 9.758365447632968, 9.21079506748356,
    10.97405063570477, 6.880669641541317, 12.181982381443959, 12.43960130319465, 9.564911377092358, 11.658386281633284, 13.531276888679713, 9.841559201740893,
    10.640920916339383, 10.34355480238446, 10.747531885281205, 11.375942701997701, 11.268194864678662, 9.33131221041549, 11.140888343797997, 9.974065758578945,
    10.276966147794155, 7.625118339783512, 12.51033270615153, 10.413963334722212, 11.139087544288486, 9.869323801249266, 4.386598700657487, 10.839904714666773,
    9.85536760505056, 10.495926997245988, 8.969046828278806, 8.360312929435167, 7.613931554951705, 4.099198374897242, 10.381660356651992, 9.656756699550897,
    11.883727236418054, 7.967279341537505, 12.825981937348843, 4.969912222586572, 8.292564669100102, 15.751790013164282, 12.05905507755233, 12.688680069695693,
    8.677649273304269, 5.912039594259113, 10.853963229019428, 9.461833795066923, 8.57438979233848, 6.869782989961095, 11.100788722396828, 9.526446572417626,
    12.712286004680209, 9.858130195207195, 9.719170773460064, 9.643550836481154, 11.09225311462069, 12.067649802484084, 13.560744517017156, 7.461841303447727,
    9.800543264427688, 12.694732756935991, 12.72113538812846, 10.281909251498291, 6.556180121842772, 11.342791620118078, 9.476731318281963, 12.13054590858519,
    10.790860212873667, 7.109889591229148, 12.10083271667827, 9.831427430763142, 6.907745298813097, 10.613119937042939, 9.871929503569845, 7.746435838053003,
    10.346503838954959, 9.294959707185626, 8.129819687164854, 7.307158992043696, 15.397669156081975, 11.074713509296998, 10.763798198022414, 6.376300259726122,
    9.743872649560217, 8.940456862328574, 10.236393589148065, 11.06289007817395, 7.996551428514067, 10.714653651812114, 8.980213149479823, 10.064651430875529,
    8.157127265585586, 7.539339346985798, 10.77598997449968, 8.114367372181732, 8.432267602765933, 10.53927578846924, 9.107665189512772, 10.68326698965393,
    9.381745965365553, 9.669325916329399, 6.875494616688229, 9.054443833301775, 7.577056092268322, 10.489776539325248, 8.89885657466948, 5.9812339511699975,
    7.765958141826559, 7.970353433629498, 11.281505319639109, 9.470237526111305, 10.480008566228207, 11.750788669596659, 8.80723635214963, 9.540282260568347,
    9.115434548002668, 9.250171640596818, 8.18963260622695, 11.13710939331213, 9.37114580461639, 8.0760821927106, 9.007472979428712, 8.98613168625161,
    10.724774054106092, 9.467859197466169, 8.006132955197245, 9.380142980953678, 12.862998371711, 13.683762770378962, 9.682968336855993, 11.735802470648196,
    7.639915818581358, 7.773079485341441, 7.38789028924657, 7.845006873831153, 12.197302819695324, 10.722325239621568, 9.52188318275148, 10.072918737714645,
    9.55989551381208, 8.60148136576754, 7.176919350749813, 9.496180862479378, 5.950820448342711, 10.812246980785858, 14.395842552185059, 10.447787442681147,
    10.628051566309296, 10.919799276744016, 9.93044866641867, 9.022156771388836, 7.157310644979589, 10.19822437025141, 12.714969014050439, 12.872407094400842,
    11.488047018938232, 8.663720361946616, 8.571629475918598, 6.078840922564268, 12.125430000887718, 5.081161614507437, 9.74634192767553, 9.763144842290785,
    12.5467397790635, 9.221038251562277, 10.914869815460406, 6.594615367939696, 8.540256456180941, 8.642219907196704, 10.414277110394323, 10.327572706737556,
    11.590506144566461, 11.334942680841777, 7.074219209025614, 11.180358140118187, 10.886591351445531, 9.03815933066653, 11.934640749823302, 10.849272510095034,
    8.998118826420978, 10.44371063268045, 11.34029960463522, 12.257902451674454, 9.402896264655283, 10.716447630111361, 11.080550191545626, 12.005472197197378,
    9.477997789654182, 9.72365230860305, 11.994876583921723, 9.98508201315417, 7.558143149944954, 10.945042302191723, 11.326352503383532, 10.919117155717686,
    10.755576365918387, 10.209145127882948, 10.880349944054615, 10.885916051629465, 10.218531113205245, 11.026762674882775, 8.59208855923498, 8.037569639564026,
    10.175944023794727, 7.152262949384749, 11.353737388853915, 10.054701558838133, 9.2026846484805, 10.658988028590102, 10.133129560708767, 11.406342562404461,
    8.75658886594465, 10.971467670751736, 9.584003944619326, 8.932880771462806, 11.825401341193356, 7.807726686005481, 13.053901309613138, 10.320442268275656,
    8.666967258031946, 5.903363014804199, 7.196264303056523, 11.104706370824715, 8.266648617573082, 11.220109879795928, 9.309268332581269, 10.599984559812583,
    8.324724401754793, 9.76761046127649, 7.468330548144877, 8.274211066018324, 10.135275968204951, 6.532351360656321, 9.788856257509906, 9.119818312465213,
    12.034776116488501, 12.777414920274168, 8.984044395911042, 9.732917785877362, 8.652988324465696, 8.503867573163006, 9.653496161045041, 6.109745552530512,
    8.888335994706722, 12.117908479704056, 7.4018282955512404, 6.240203472552821, 9.072201717353892, 9.888943875703262, 10.053173607739154, 10.64188952819677,
    14.065950633957982, 8.980388227209914, 8.486814547504764, 7.540971889975481, 5.512298482935876, 10.867894414113835, 16.04602973908186, 9.72102614265168,
    8.966948169254465, 7.5199807522585616, 7.980057742097415, 9.051192389742937, 9.065380507090595, 7.686841197719332, 13.66146196029149, 7.6204662743839435,
    11.771531970007345, 8.565103851433378, 7.224190337874461, 11.301859811064787, 3.3695653453469276, 10.095735686045373, 10.348213688994292, 10.770055521570612,
    7.048107616137713, 8.697383034595987, 10.234235812968109, 6.504502632888034, 8.515381776087452, 12.492274688847829, 14.532412276603281, 10.487411853100639,
    7.682953107869253, 12.659135134308599, 11.033226908475626, 10.902994088392006, 12.409610715403687, 11.668981894908939, 15.662150215357542, 9.269177806127118,
    10.510613062942866, 11.732682903821114, 8.08093434694456, 8.818184394622222, 9.830661181476898, 10.31858235161053, 7.9695849106065, 10.54800693760626,
    9.673359525331762, 8.855691956123337, 10.422251105192117, 7.84910414746264, 10.586553596804151, 11.022401647787774, 10.601264673605328, 12.047650013992097,
    8.397079252754338, 9.162432686716784, 10.951376932789572, 11.89759703062009, 8.884050000924617, 9.46627440294833, 10.437596554547781, 7.10291376686655,
    7.831564542138949, 11.161834006779827, 7.1727720549097285, 12.717279130592942, 10.181626091944054, 8.323200998129323, 9.324838881875621, 10.445591012976365,
    10.771210579841863, 7.811905814160127, 10.686834482621634, 11.988596523005981, 12.741353455348872, 11.423441062797792, 7.0316366670886055, 12.77140316029545,
    10.616648776485818, 10.45108208723832, 9.835265498404624, 12.775809662125539, 10.104928403743543, 11.213848008774221, 12.713823050726205, 12.202909854531754,
    8.465541466430295, 11.844746293500066, 10.39444330468541, 9.63499703881098, 10.783420546213165, 11.501803126302548, 8.160865288809873, 10.982674919214332,
    9.41999249131186, 12.679271347005852, 7.4993897922104225, 12.213600964751095, 7.349723344086669, 11.281318873225246, 11.488451744080521, 9.492231381736929,
    12.705774022615515, 13.608020051615313, 8.34506297702319, 8.972189132473432, 5.94485416309908, 12.584006324468646, 9.542480964009883, 8.245166352717206,
    8.189400685077999, 13.627646947279572, 10.241170710069127, 12.323945409443695, 10.248878677666653, 9.337619556172285, 9.712526914663613, 14.165067366557196,
    10.07261405698955, 11.147373041021638, 9.805772858962882, 9.49807488519582, 12.345718712604139, 10.525485575053608, 8.920866346452385, 7.455324773909524,
    7.742970663239248, 12.980850695166737, 10.883385382621782, 7.487648215610534, 7.324102878337726, 6.828501025447622, 10.138495579449227, 7.274226188892499,
    11.37245933728991, 9.681572262488771, 10.960294528340455, 9.989061052474426, 10.240861481870525, 13.24859684042167, 10.173331500263885, 10.528496002516476,
    11.980083652597386, 10.021955202100798, 11.662056092754938, 9.27277485767263, 13.102913979091682, 7.981076376163401, 12.12273789657047, 10.034501681511756,
    9.549859239778016, 9.015599314589053, 11.150081061496167, 12.018414306803606, 13.03054548567161, 8.58403953112429, 7.648792486870661, 4.980680639855564,
    10.211914539249847, 10.097115844255313, 11.85342287295498, 11.236735442944337, 9.856750036997255, 10.392728907172568, 10.561999513593037, 13.875156835420057,
    9.74418187775882, 14.241646820446476, 6.470896803657524, 11.564822014188394, 10.840407210489502, 10.743923465051921, 9.788240074849455, 9.322894836950582,
    8.421844793483615, 10.410057054978097, 9.182932697294746, 8.508724274870474, 9.153071712498786, 9.504545939998934, 9.769768237456447, 11.56025407704874,
    7.8188498062081635, 8.126977516221814, 12.426772880426142, 9.398096406366676, 8.247417352104094, 11.809676177799702, 9.982023837219458, 7.704667293874081,
    11.061480361386202, 10.974741851678118, 11.46374077303335, 9.398096406366676, 10.421782715420704, 10.048580659495201, 10.780446498538367, 9.585879777441733,
    8.154316926957108, 9.02766830928158, 9.423660028696759, 6.7300482239807025, 13.117265805485658, 10.100790202850476, 12.069741640298162, 11.162738954008091,
    12.01002876565326, 12.083379513351247, 9.822980498720426, 12.41816906054737, 11.610951585462317, 8.348507688206155, 8.298285390774254, 8.16948729858268,
    11.891844476631377, 7.98997123434674, 10.87580247054575, 8.114367372181732, 9.611793555231998, 8.676316863566171, 12.845208655344322, 8.423518263734877,
    10.476386503578397, 11.23155587061774, 12.224360287073068, 8.452162799367215, 8.174598658806644, 11.985085873457137, 13.084687705268152, 11.736916601657867,
    6.136775735067204, 9.593067059322493, 4.566460372880101, 11.195871845993679, 9.291051153704757, 12.358247002121061, 6.408987499307841, 12.966526153613813,
    8.004118424432818, 8.657590367656667, 10.540862856723834, 8.74487230044906, 11.399885150021873, 9.705878508393653, 11.05444087239448, 7.476493263093289,
    10.10385519999545, 9.452468273375416, 12.763035809039138, 12.63089077634504, 11.806683940230869, 8.641255842812825, 10.266002189164283, 6.916312738903798,
    7.535423972294666, 8.513767422991805, 10.706343143974664, 13.138575266348198, 9.614133230352309, 9.153908447624417, 9.566948645224329, 10.308050402964,
    14.487701517064124, 10.371383066521958, 9.06964603724191, 11.408500338584417, 9.025085344328545, 11.80323695531115, 3.4056540951132774, 8.973935362300836,
)
POIN_A, POIN_B = 50, 80            # jaring kena: +A/lebar poin; meleset: -B poin
BIRU, MERAH, HIJAU, ABU, INK = "#2a7de1", "#d64545", "#2e9e5b", "#9aa0a6", "#2b2b2b"


def f2(x):
    """F.S.: bilangan dengan 2 desimal bergaya Indonesia (koma)."""
    return f"{x:.2f}".replace(".", ",")


# ----------------------------------------------------------------------------
# BAGIAN 1: DATA DAN PERHITUNGAN STATISTIK (tanpa Streamlit, mudah diuji)
# ----------------------------------------------------------------------------
def ambil_sampel(pop, n, rng, tanpa_pengembalian=True):
    """
    I.S.: pop = populasi, n = ukuran sampel, rng = pembangkit acak numpy.
    F.S.: mengembalikan (indeks pensil terambil, nilai panjangnya).
    """
    idx = rng.choice(len(pop), size=n, replace=not tanpa_pengembalian)
    return idx, pop[idx]


def mean_dan_galat(s):
    """F.S.: (rata-rata sampel, galat baku s/akar(n))."""
    return float(s.mean()), float(s.std(ddof=1) / np.sqrt(len(s)))


def kritis(n, tingkat=0.95, pakai_t=True):
    """F.S.: nilai kritis dua sisi: t dengan derajat bebas n-1, atau z (normal baku)."""
    p = 1 - (1 - tingkat) / 2
    return float(stats.t.ppf(p, n - 1)) if pakai_t else float(stats.norm.ppf(p))


def poin(kena, c):
    """F.S.: poin satu lemparan. Kena: A dibagi lebar (jaring sempit bernilai besar). Meleset: -B."""
    return int(round(POIN_A / c)) if kena else -POIN_B


def nilai_lemparan(m, se, c, mu, n):
    """
    I.S.: m, se = rata-rata dan galat baku sampel; c = lebar jaring (kali galat baku); mu = rata-rata populasi.
    F.S.: kamus hasil lemparan jaring pemain dan jaring 95% komputer pada sampel yang sama.
    """
    lo, hi = m - c * se, m + c * se
    kena = bool(lo <= mu <= hi)
    kt = kritis(n)
    blo, bhi = m - kt * se, m + kt * se
    bkena = bool(blo <= mu <= bhi)
    return dict(m=m, se=se, c=c, lo=lo, hi=hi, kena=kena, poin=poin(kena, c),
                blo=blo, bhi=bhi, bkena=bkena, poin_bot=poin(bkena, kt))


def selang_untuk_sampel(daftar_sampel, mu, tingkat, pakai_t):
    """
    I.S.: daftar_sampel = daftar array sampel.
    F.S.: DataFrame satu baris per sampel: rata-rata, simpangan baku, batas CI, dan apakah memuat mu.
    """
    baris = []
    for k, s in enumerate(daftar_sampel, start=1):
        m, se = mean_dan_galat(s)
        kt = kritis(len(s), tingkat, pakai_t)
        lo, hi = m - kt * se, m + kt * se
        baris.append(dict(sampel=k, n=len(s), rata_rata=m, simpangan_baku=float(s.std(ddof=1)),
                          batas_bawah=lo, batas_atas=hi, memuat_mu=bool(lo <= mu <= hi)))
    return pd.DataFrame(baris)


# ----------------------------------------------------------------------------
# BAGIAN 2: GAMBAR PENSIL DAN JARING (SVG dalam HTML)
# ----------------------------------------------------------------------------
CSS = """
body{margin:0;background:transparent;font-family:system-ui,sans-serif}
svg text{font-family:system-ui,sans-serif;fill:#2b2b2b}
.p rect{fill:#F2C14E}.p .u{fill:#C98B4B}
.a rect{fill:#F28C28}.a .u{fill:#8d4b10}
.d rect{fill:#cfd2d6}.d .u{fill:#b9bcc1}
.x rect{fill:#F28C28;stroke:#8d4b10;stroke-width:1}.x .u{fill:#8d4b10}
.g rect{fill:#E0A800;stroke:#8a6d00;stroke-width:1.5}.g .u{fill:#8a6d00}
.ambil{animation:angkat .6s ease-out both;animation-delay:var(--d)}
@keyframes angkat{from{transform:translateY(0)}to{transform:translateY(-6px)}}
.jatuh{animation:jatuh .9s ease-in both}
@keyframes jatuh{from{transform:translateY(-110px);opacity:0}to{transform:translateY(0);opacity:1}}
.muncul{animation:muncul .5s ease-out 1s both}
.muncul2{animation:muncul .5s ease-out 1.5s both}
@keyframes muncul{from{opacity:0}to{opacity:1}}
"""


def bungkus(isi_svg, lebar, tinggi):
    """F.S.: dokumen HTML lengkap berisi satu SVG dengan latar kertas."""
    return (f"<style>{CSS}</style>"
            f'<svg viewBox="0 0 {lebar} {tinggi}" width="100%" xmlns="http://www.w3.org/2000/svg">'
            f'<rect width="{lebar}" height="{tinggi}" rx="12" fill="#FBF8F1"/>{isi_svg}</svg>')


def pensil(x, y_dasar, tinggi, lebar, kelas, gaya=""):
    """F.S.: string SVG satu pensil (badan dan ujung) yang berdiri di y_dasar."""
    yt = y_dasar - tinggi
    ujung = min(lebar * 0.9, tinggi * 0.4)
    return (f'<g class="{kelas}"{gaya}><rect x="{x:.1f}" y="{yt:.1f}" width="{lebar:.1f}" height="{tinggi:.1f}"/>'
            f'<polygon class="u" points="{x:.1f},{yt:.1f} {x + lebar / 2:.1f},{yt - ujung:.1f} {x + lebar:.1f},{yt:.1f}"/></g>')


def html_kotak_pensil(pop, terambil=None):
    """
    I.S.: pop = 1000 panjang pensil; terambil = himpunan indeks pensil yang diambil (atau None).
    F.S.: HTML kotak berisi 1000 pensil; pensil yang diambil menyala oranye dan terangkat, sisanya meredup.
    """
    kolom, sel_w, sel_h, kiri, atas = 50, 16.4, 21, 20, 36
    skala = 17.0 / float(pop.max())
    baris = int(np.ceil(len(pop) / kolom))
    isi = ['<text x="20" y="22" font-size="14" font-weight="600">Kotak pensil: '
           f'{len(pop)} pensil siswa (tinggi pensil = panjang)</text>']
    for i, v in enumerate(pop):
        r, k = divmod(i, kolom)
        x = kiri + k * sel_w + 4
        y_dasar = atas + (r + 1) * sel_h - 1
        if terambil is None:
            isi.append(pensil(x, y_dasar, max(3.0, v * skala), 8, "p"))
        elif i in terambil:
            gaya = f' style="--d:{(i % 100) * 9}ms"'
            isi.append(pensil(x, y_dasar, max(3.0, v * skala), 8, "a ambil", gaya))
        else:
            isi.append(pensil(x, y_dasar, max(3.0, v * skala), 8, "d"))
    tinggi = atas + baris * sel_h + 30
    ket = "oranye = pensil yang kamu ambil" if terambil is not None else "ambil sampel untuk memilih pensil secara acak"
    isi.append(f'<text x="20" y="{tinggi - 10}" font-size="12">{ket}</text>')
    return bungkus("".join(isi), 860, tinggi)


def html_meja_ukur(sampel):
    """
    I.S.: sampel = panjang pensil yang terambil.
    F.S.: HTML pensil sampel berdiri urut dari terpendek, garis rata-rata sampel, dan histogramnya.
    """
    n = len(sampel)
    urut = np.sort(sampel)
    m = float(sampel.mean())
    skala = 130.0 / 17.0
    lebar_pensil = min(7.6, 800.0 / n - 0.8)
    langkah = lebar_pensil + 0.8
    x0 = (860 - n * langkah) / 2
    dasar = 175
    isi = [f'<text x="20" y="24" font-size="14" font-weight="600">Meja ukur: {n} pensil terambil, urut dari terpendek</text>']
    for i, v in enumerate(urut):
        isi.append(pensil(x0 + i * langkah, dasar, v * skala, lebar_pensil, "p"))
    ym = dasar - m * skala
    isi.append(f'<line x1="14" x2="846" y1="{ym:.1f}" y2="{ym:.1f}" stroke="{MERAH}" stroke-width="1.5" stroke-dasharray="6 4"/>'
               f'<text x="20" y="{ym - 6:.1f}" font-size="12" font-weight="600" style="fill:{MERAH}">rata-rata sampel {f2(m)}</text>')
    isi.append(f'<line x1="14" x2="846" y1="{dasar}" y2="{dasar}" stroke="#bbb"/>')
    # histogram (lebar kelas 1)
    tepi = np.arange(3, 18, 1)
    cacah, _ = np.histogram(np.clip(sampel, 3, 16.999), bins=tepi)
    mx = max(1, int(cacah.max()))
    hx0, hw, hdasar = 40, 780 / len(cacah), 325
    isi.append('<text x="20" y="214" font-size="14" font-weight="600">Histogram sampel (lebar kelas 1)</text>')
    for k, cnt in enumerate(cacah):
        h = cnt / mx * 80
        isi.append(f'<rect x="{hx0 + k * hw + 1:.1f}" y="{hdasar - h:.1f}" width="{hw - 2:.1f}" height="{h:.1f}" rx="2" fill="{BIRU}" opacity="0.65"/>')
        if cnt:
            isi.append(f'<text x="{hx0 + k * hw + hw / 2:.1f}" y="{hdasar - h - 4:.1f}" font-size="11" text-anchor="middle">{cnt}</text>')
        isi.append(f'<text x="{hx0 + k * hw:.1f}" y="{hdasar + 15}" font-size="11" text-anchor="middle">{tepi[k]}</text>')
    isi.append(f'<line x1="{hx0}" x2="{hx0 + 780}" y1="{hdasar}" y2="{hdasar}" stroke="#bbb"/>')
    xm = hx0 + (m - 3) / 14 * 780
    isi.append(f'<line x1="{xm:.1f}" x2="{xm:.1f}" y1="224" y2="{hdasar}" stroke="{MERAH}" stroke-width="2"/>')
    return bungkus("".join(isi), 860, 352)


def html_jaring(m, se, c, mu=None, hasil=None, animasi=False):
    """
    I.S.: m, se = rata-rata dan galat baku sampel; c = lebar jaring; mu = rata-rata sebenarnya (hanya diberikan
          setelah lemparan, agar tidak bocor); hasil = kamus dari nilai_lemparan (atau None).
    F.S.: HTML garis bilangan dengan pensil rata-rata sampel dan jaring. Setelah lemparan, jaring jatuh
          dan pensil emas (rata-rata sebenarnya) muncul: tertangkap atau meleset.
    """
    lo, hi = m - c * se, m + c * se
    a, b = 8.6, 11.4

    def xs(v):
        return 50 + (min(max(v, a - 0.05), b + 0.05) - a) / (b - a) * 760

    warna, pola = BIRU, "mesh_b"
    if hasil is not None:
        warna, pola = (HIJAU, "mesh_h") if hasil["kena"] else (MERAH, "mesh_m")
    dasar = 190
    isi = ["<defs>"]
    for pid, w in (("mesh_b", BIRU), ("mesh_h", HIJAU), ("mesh_m", MERAH)):
        isi.append(f'<pattern id="{pid}" width="9" height="9" patternUnits="userSpaceOnUse">'
                   f'<path d="M0 0L9 9M9 0L0 9" stroke="{w}" stroke-width="1" opacity="0.7"/></pattern>')
    isi.append("</defs>")
    isi.append(f'<line x1="40" x2="820" y1="{dasar}" y2="{dasar}" stroke="#999" stroke-width="1.5"/>')
    for v in (9.0, 9.5, 10.0, 10.5, 11.0):
        isi.append(f'<line x1="{xs(v):.1f}" x2="{xs(v):.1f}" y1="{dasar}" y2="{dasar + 6}" stroke="#999"/>'
                   f'<text x="{xs(v):.1f}" y="{dasar + 20}" font-size="12" text-anchor="middle">{f2(v)}</text>')
    kelas_net = "jatuh" if (animasi and hasil is not None) else ""
    isi.append(f'<g class="{kelas_net}">'
               f'<path d="M{xs(lo):.1f} 120 L{xs(m):.1f} 40 L{xs(hi):.1f} 120" fill="none" stroke="{warna}" stroke-width="1.5"/>'
               f'<circle cx="{xs(m):.1f}" cy="36" r="5" fill="{warna}"/>'
               f'<rect x="{xs(lo):.1f}" y="120" width="{max(4.0, xs(hi) - xs(lo)):.1f}" height="66" rx="10" '
               f'fill="url(#{pola})" stroke="{warna}" stroke-width="2"/></g>')
    isi.append(pensil(xs(m) - 5, dasar, 44, 10, "x"))
    isi.append(f'<text x="{xs(m):.1f}" y="{dasar + 38}" font-size="12" text-anchor="middle" style="fill:{INK}">rata-rata sampel {f2(m)}</text>')
    isi.append(f'<text x="20" y="22" font-size="14" font-weight="600">Jaring: {f2(lo)} sampai {f2(hi)} '
               f'(lebar {f2(hi - lo)}, c = {f2(c)} kali galat baku)</text>')
    if hasil is not None and mu is not None:
        anim = "muncul" if animasi else ""
        anim2 = "muncul2" if animasi else ""
        isi.append(f'<g class="{anim}">{pensil(xs(mu) - 8, dasar, 62, 16, "g")}'
                   f'<text x="{xs(mu):.1f}" y="{dasar + 54}" font-size="12" font-weight="600" text-anchor="middle" style="fill:#8a6d00">pensil emas: rata-rata sebenarnya {f2(mu)}</text></g>')
        kata, wk = ("KENA! Jaringmu menangkap pensil emas.", HIJAU) if hasil["kena"] else ("MELESET. Pensil emas di luar jaring.", MERAH)
        isi.append(f'<g class="{anim2}"><text x="840" y="22" font-size="15" font-weight="700" text-anchor="end" style="fill:{wk}">{kata}</text></g>')
        yb = 266
        isi.append(f'<line x1="{xs(hasil["blo"]):.1f}" x2="{xs(hasil["bhi"]):.1f}" y1="{yb}" y2="{yb}" stroke="{ABU}" stroke-width="3" stroke-dasharray="5 3"/>'
                   f'<text x="{xs(hasil["bhi"]) + 8:.1f}" y="{yb + 4}" font-size="12" style="fill:#555">jaring 95% komputer: '
                   f'{"kena" if hasil["bkena"] else "meleset"}</text>')
    return bungkus("".join(isi), 860, 282)


# ----------------------------------------------------------------------------
# BAGIAN 3: GRAFIK MATPLOTLIB (dipakai game dan tab analisis)
# ----------------------------------------------------------------------------
def fig_forest(baris, mu, judul, tampil_bot=False):
    """
    I.S.: baris = daftar kamus dengan m, lo, hi, kena (dan blo, bhi bila tampil_bot).
    F.S.: Figure 'plot ulat': satu garis CI per sampel; biru memuat mu, merah tidak.
    """
    k = len(baris)
    tinggi = max(3.2, 0.34 * k + 1.6) if k <= 60 else min(0.13 * k + 2, 45)
    fig = Figure(figsize=(8, tinggi))
    ax = fig.subplots()
    tebal, ukuran = (2.4, 4) if k <= 60 else (1.1, 1.8)
    for i, r in enumerate(baris):
        w = BIRU if r["kena"] else MERAH
        ax.hlines(i, r["lo"], r["hi"], color=w, lw=tebal)
        ax.plot(r["m"], i, "o", color=w, ms=ukuran)
        if tampil_bot:
            ax.hlines(i + 0.3, r["blo"], r["bhi"], color=ABU, lw=1)
    ax.axvline(mu, color="#111", lw=1.8)
    ax.invert_yaxis()
    ax.set_ylim(k, -1)
    if k <= 40:
        ax.set_yticks(range(k))
        ax.set_yticklabels([str(i + 1) for i in range(k)], fontsize=8)
    else:
        ax.set_yticks([])
    ax.set_xlabel(f"rata-rata sampel dan selang (garis hitam = rata-rata populasi {f2(mu)})")
    ax.set_ylabel("sampel ke-")
    ax.set_title(judul, fontsize=11)
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    return fig


def fig_histogram_sampel(daftar_sampel, mu, mulai=0, per_halaman=12, kolom=4):
    """
    I.S.: daftar_sampel = semua sampel; mulai = indeks sampel pertama pada halaman ini.
    F.S.: Figure kotak-kotak kecil, satu histogram per sampel (sumbu x dan y seragam), garis hitam = mu.
    """
    bagian = daftar_sampel[mulai:mulai + per_halaman]
    baris = int(np.ceil(len(bagian) / kolom))
    gabung = np.concatenate(daftar_sampel)
    tepi = np.arange(np.floor(gabung.min()), np.ceil(gabung.max()) + 1, 1.0)
    ymaks = max(np.histogram(s, bins=tepi)[0].max() for s in bagian) + 2
    fig = Figure(figsize=(3.0 * kolom, 2.1 * baris))
    axes = fig.subplots(baris, kolom, squeeze=False)
    for a in axes.ravel():
        a.axis("off")
    for i, s in enumerate(bagian):
        ax = axes[i // kolom][i % kolom]
        ax.axis("on")
        ax.hist(s, bins=tepi, color=BIRU, alpha=0.7, edgecolor="white")
        ax.axvline(mu, color="#111", lw=1.3)
        ax.axvline(s.mean(), color=MERAH, lw=1.3, ls="--")
        ax.set_ylim(0, ymaks)
        ax.set_title(f"Sampel {mulai + i + 1} (rata-rata {f2(s.mean())})", fontsize=9)
        ax.tick_params(labelsize=8)
        ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    return fig


def fig_tumpang_tindih(daftar_sampel, pop, mu):
    """F.S.: Figure satu histogram populasi (abu) dengan kerangka histogram setiap sampel ditumpuk di atasnya."""
    tepi = np.arange(np.floor(pop.min()), np.ceil(pop.max()) + 1, 1.0)
    fig = Figure(figsize=(8, 4))
    ax = fig.subplots()
    ax.hist(pop, bins=tepi, density=True, color="#e3e6ea", edgecolor="white", label="populasi")
    for s in daftar_sampel:
        ax.hist(s, bins=tepi, density=True, histtype="step", lw=0.8, alpha=0.55, color=BIRU)
    ax.axvline(mu, color="#111", lw=1.8, label="rata-rata populasi")
    ax.set_xlabel("panjang pensil")
    ax.set_ylabel("kepadatan")
    ax.set_title(f"Histogram semua sampel ({len(daftar_sampel)} garis biru) di atas populasi", fontsize=11)
    ax.legend(frameon=False)
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    return fig


def fig_mean_sampel(rata2, mu, sd, n):
    """F.S.: Figure histogram rata-rata sampel dengan kurva normal N(mu, sd/akar(n)) (Teorema Limit Pusat)."""
    fig = Figure(figsize=(8, 3.6))
    ax = fig.subplots()
    ax.hist(rata2, bins=min(25, max(5, len(rata2) // 3)), density=True, color=BIRU, alpha=0.6, edgecolor="white")
    g = np.linspace(mu - 4 * sd / np.sqrt(n), mu + 4 * sd / np.sqrt(n), 300)
    ax.plot(g, stats.norm.pdf(g, mu, sd / np.sqrt(n)), color="#111", lw=2, label="normal(mu, sd/akar(n))")
    ax.axvline(mu, color="#111", lw=1, ls="--")
    ax.set_xlabel("rata-rata sampel")
    ax.set_ylabel("kepadatan")
    ax.set_title("Sebaran rata-rata sampel mendekati normal (Teorema Limit Pusat)", fontsize=11)
    ax.legend(frameon=False)
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    return fig


# ----------------------------------------------------------------------------
# BAGIAN 4: ALUR GAME (keadaan disimpan di st.session_state)
# ----------------------------------------------------------------------------
def mulai_game(total_ronde, n, seed=None):
    """
    I.S.: total_ronde dan n (ukuran sampel) dipilih pemain.
    F.S.: kamus keadaan game baru, fase 'ambil'.
    Fase: 'ambil' -> 'jaring' -> 'hasil' -> (ulang) ... -> 'selesai'.
    """
    return dict(fase="ambil", ronde=1, total=total_ronde, n=n, rng=np.random.default_rng(seed),
                idx=None, sampel=None, m=0.0, se=0.0, riwayat=[], skor=0, skor_bot=0)


def aksi_ambil(g, pop):
    """I.S.: fase 'ambil'.  F.S.: n pensil terambil acak tanpa pengembalian; fase 'jaring'."""
    g["idx"], g["sampel"] = ambil_sampel(pop, g["n"], g["rng"])
    g["m"], g["se"] = mean_dan_galat(g["sampel"])
    g["fase"] = "jaring"


def aksi_lempar(g, mu, c):
    """I.S.: fase 'jaring', c = lebar jaring.  F.S.: lemparan dinilai, skor diperbarui, fase 'hasil'."""
    h = nilai_lemparan(g["m"], g["se"], c, mu, g["n"])
    h["sampel"], h["ronde"] = g["sampel"], g["ronde"]
    g["riwayat"].append(h)
    g["skor"] += h["poin"]
    g["skor_bot"] += h["poin_bot"]
    g["fase"] = "hasil"


def aksi_lanjut(g):
    """I.S.: fase 'hasil'.  F.S.: ronde berikutnya (fase 'ambil'), atau fase 'selesai' bila ronde habis."""
    if len(g["riwayat"]) >= g["total"]:
        g["fase"] = "selesai"
    else:
        g["ronde"] += 1
        g["fase"] = "ambil"
        g["idx"] = g["sampel"] = None


# ----------------------------------------------------------------------------
# BAGIAN 5: TAMPILAN STREAMLIT
# ----------------------------------------------------------------------------
def tampil_ringkasan(g, mu):
    """I.S.: fase 'selesai'.  F.S.: skor akhir, nilai mu terbuka, grafik semua jaring dan histogram semua sampel."""
    r = g["riwayat"]
    kena = sum(1 for x in r if x["kena"])
    st.success(f"Selesai! Skormu {g['skor']}, jaring 95% komputer {g['skor_bot']}. "
               f"Rata-rata sebenarnya (pensil emas) = {f2(mu)}.")
    k1, k2, k3 = st.columns(3)
    k1.metric("Tangkapanmu", f"{kena} dari {len(r)}")
    k2.metric("Lebar rata-rata jaringmu", f2(np.mean([x["hi"] - x["lo"] for x in r])))
    k3.metric("Lebar rata-rata jaring 95%", f2(np.mean([x["bhi"] - x["blo"] for x in r])))
    st.pyplot(fig_forest(r, mu, "Semua jaringmu (biru kena, merah meleset) dan jaring 95% komputer (abu)", tampil_bot=True))
    st.pyplot(fig_histogram_sampel([x["sampel"] for x in r], mu, 0, per_halaman=12))


def tab_game(pop, mu):
    """
    I.S.: pop dan mu tersedia.
    F.S.: layar game sesuai fase ditampilkan; tombol memajukan fase dan memuat ulang halaman.
    """
    g = st.session_state.game
    st.caption("Tujuan: tangkap pensil emas (rata-rata panjang seluruh 1000 pensil, disembunyikan) dengan jaring "
               "x̄ ± c × (s/√n). Jaring kena: +50 dibagi c poin. Meleset: −80 poin. Jaring terlalu sempit sering meleset, "
               "terlalu lebar bernilai kecil.")
    if g["fase"] == "selesai":
        tampil_ringkasan(g, mu)
        if st.button("Main lagi", type="primary", key="main_lagi"):
            st.session_state.game = mulai_game(g["total"], g["n"])
            st.rerun()
        return

    a, b, c_ = st.columns(3)
    a.metric("Ronde", f"{g['ronde']} dari {g['total']}")
    b.metric("Skormu", g["skor"])
    c_.metric("Jaring 95% komputer", g["skor_bot"])

    terambil = set(int(i) for i in g["idx"]) if g["idx"] is not None else None
    components.html(html_kotak_pensil(pop, terambil), height=520)

    if g["fase"] == "ambil":
        if st.button(f"Ambil {g['n']} pensil", type="primary", key="ambil"):
            aksi_ambil(g, pop)
            st.rerun()
        return

    components.html(html_meja_ukur(g["sampel"]), height=385)

    if g["fase"] == "jaring":
        c = st.slider("Lebar jaring (kali galat baku)", 0.5, 3.5, 1.0, 0.05, key="slider_c")
        st.caption(f"Galat baku sampel = {f2(g['se'])}. Jaring = {f2(g['m'])} ± {f2(c * g['se'])}.")
        components.html(html_jaring(g["m"], g["se"], c), height=305)
        if st.button("Lempar jaring", type="primary", key="lempar"):
            aksi_lempar(g, mu, c)
            st.rerun()
    else:  # fase 'hasil'
        h = g["riwayat"][-1]
        components.html(html_jaring(h["m"], h["se"], h["c"], mu=mu, hasil=h, animasi=True), height=305)
        teks = f"Jaringmu {'+' if h['poin'] > 0 else ''}{h['poin']} poin. Jaring 95% komputer: " \
               f"{'kena' if h['bkena'] else 'meleset'} ({'+' if h['poin_bot'] > 0 else ''}{h['poin_bot']} poin)."
        (st.success if h["kena"] else st.error)(("Kena! " if h["kena"] else "Meleset. ") + teks)
        label = "Lihat hasil akhir" if len(g["riwayat"]) >= g["total"] else "Ronde berikutnya"
        if st.button(label, type="primary", key="lanjut"):
            aksi_lanjut(g)
            st.rerun()


def tab_analisis(pop, mu):
    """
    I.S.: pop dan mu tersedia.
    F.S.: bagian laporan tugas: K sampel, histogram semua sampel, CI untuk mean, dan sebaran rata-rata sampel.
    """
    st.subheader("Analisis K sampel")
    st.caption("Program dinamis: ubah K, ukuran sampel, tingkat kepercayaan, dan cara pengambilan, "
               "semua grafik langsung menyesuaikan.")
    c1, c2, c3 = st.columns(3)
    K = c1.slider("Jumlah sampel (K)", 1, 500, 30)
    n = c2.slider("Ukuran sampel (n)", 10, 300, 100)
    tingkat = c3.select_slider("Tingkat kepercayaan", options=[0.90, 0.95, 0.99], value=0.95,
                               format_func=lambda v: f"{int(round(v * 100))}%")
    d1, d2, d3 = st.columns(3)
    metode = d1.radio("Nilai kritis", ["t (derajat bebas n−1)", "z (normal baku)"])
    cara = d2.radio("Pengambilan sampel", ["Tanpa pengembalian", "Dengan pengembalian"])
    if "seed_analisis" not in st.session_state:
        st.session_state.seed_analisis = 1
    if d3.button("Ambil sampel baru"):
        st.session_state.seed_analisis += 1
    pakai_t = metode.startswith("t")
    rng = np.random.default_rng(st.session_state.seed_analisis)
    daftar = [ambil_sampel(pop, n, rng, cara.startswith("Tanpa"))[1] for _ in range(K)]
    tabel = selang_untuk_sampel(daftar, mu, tingkat, pakai_t)

    m1, m2, m3 = st.columns(3)
    m1.metric("Rata-rata populasi", f2(mu))
    m2.metric(f"CI {int(round(tingkat * 100))}% yang memuat rata-rata populasi",
              f"{int(tabel.memuat_mu.sum())} dari {K}", f"{100 * tabel.memuat_mu.mean():.1f}%")
    m3.metric("Lebar CI rata-rata", f2((tabel.batas_atas - tabel.batas_bawah).mean()))
    if cara.startswith("Tanpa"):
        st.caption("Catatan: mengambil n dari populasi berhingga tanpa pengembalian membuat galat baku sebenarnya "
                   "lebih kecil dari rumus biasa, sehingga cakupan sedikit di atas tingkat kepercayaan nominal.")

    st.markdown("**Histogram semua sampel**")
    tampilan = st.radio("Tampilan histogram", ["Kotak kecil (satu per sampel)", "Tumpang tindih (semua sampel)"],
                        horizontal=True)
    if tampilan.startswith("Kotak"):
        per = 12
        halaman_maks = int(np.ceil(K / per))
        hal = st.slider("Halaman", 1, halaman_maks, 1) if halaman_maks > 1 else 1
        st.pyplot(fig_histogram_sampel(daftar, mu, (hal - 1) * per, per))
    else:
        st.pyplot(fig_tumpang_tindih(daftar, pop, mu))

    st.markdown("**Selang kepercayaan untuk mean setiap sampel**")
    baris = [dict(m=r.rata_rata, lo=r.batas_bawah, hi=r.batas_atas, kena=r.memuat_mu) for r in tabel.itertuples()]
    st.pyplot(fig_forest(baris, mu, f"CI {int(round(tingkat * 100))}% untuk {K} sampel berukuran {n}"))

    st.markdown("**Sebaran rata-rata sampel**")
    st.pyplot(fig_mean_sampel(tabel.rata_rata.to_numpy(), mu, float(pop.std(ddof=1)), n))

    st.markdown("**Tabel CI**")
    st.dataframe(tabel)
    st.download_button("Unduh tabel CI (CSV)", tabel.to_csv(index=False).encode("utf-8"),
                       file_name="tabel_ci.csv", mime="text/csv")


def muat_data():
    """
    I.S.: aplikasi berjalan.
    F.S.: mengembalikan array populasi (1000 panjang pensil) dari data yang sudah tertanam di file ini.
    """
    return np.array(DATA_PENSIL, dtype=float)


def main():
    """
    I.S.: Streamlit menjalankan skrip dari atas ke bawah setiap ada interaksi.
    F.S.: halaman lengkap (sidebar, tab Game, tab Analisis) tampil.
    """
    st.set_page_config(page_title="Jaring Mean", layout="wide")
    st.title("Jaring Mean")
    pop = muat_data()
    mu = float(pop.mean())

    st.sidebar.header("Pengaturan game")
    total = st.sidebar.number_input("Jumlah ronde", min_value=3, max_value=30, value=10, step=1)
    n_game = st.sidebar.number_input("Ukuran sampel (n)", min_value=20, max_value=300, value=100, step=10)
    if "game" not in st.session_state:
        st.session_state.game = mulai_game(int(total), int(n_game))
    if st.sidebar.button("Mulai ulang game"):
        st.session_state.game = mulai_game(int(total), int(n_game))
        st.rerun()
    st.sidebar.caption(f"Data: {len(pop)} pensil, panjang {f2(pop.min())} sampai {f2(pop.max())}.")

    tab1, tab2 = st.tabs(["Game", "Analisis K sampel (laporan)"])
    with tab1:
        tab_game(pop, mu)
    with tab2:
        tab_analisis(pop, mu)


main()
