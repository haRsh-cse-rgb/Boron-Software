Attribute VB_Name = "Module2"
'THIS PROGRAM IS WITH solid-gas diffusion mechanism IN RATE EQUATION, VALUES OF HEAT OF REACTION ARE FROM "HANDBOOK ON MATERIAL AND ENERGY BALANCE CALCULATIONS IN METALLURGICAL PROCESSES".
Option Explicit
'program global variables
Global si1, si2, si3 As Double
Global intra, graexpi, pora, powr, gred, fractu, saviour, valcou, direct, angrad, inpucou1, view, inpucou2, inpucou3, inpucou4, inpucou5, mode As Integer
Global m, n, p As Long
Global nodes() As Long
Global r2, r1, l, wsio2, sicon, t, dr3, dr4, dtempi, wc, power, dtempss, sysx, sysy, clx, cly As Double
Global epsln0, angl, temperature() As Double
Global boolt, boolx, runcomp As Boolean
'following variables span in more than 1 function so make them form global
 Global temper(50), fracti(50), timer(50), radii(35), fracti1(35), temper1(35), gratype, gphx(1, 501), gphy(4, 501), gphdata() As Double
Global path11, path12, path1, path2, tima, fracta, tempra, dista As String
Dim pi, mwsio, epslnsic, cdt, di As Double
'dynamic allocation of array variables for SiC()
Global X1() As Double
Global X() As Double
Global temp() As Double
Global dtemp() As Double
Global ri(), dri(), re(), kc(), ksio2(), ksic(), cpc(), cpsio2(), cpsic(), cps(), ks(), cpco(), rowe(), cpe(), ke(), epsln(), k(), row(), cp(), alfa(), ta(), tb(), tc(), td(), totaltime(), frac() As Double
'dynamic allocation of array variables for Tridag()
Dim a(), b(), c(), d(), prop(), beta(), gamma() As Double

Public Sub sic()
    ReDim ri(m + 1), dri(m + 1), temp(m + 1), X1(m + 1), X(m + 1), re(m + 1), dtemp(m + 1), kc(m + 1), ksio2(m + 1), ksic(m + 1), cpc(m + 1), cpsio2(m + 1), cpsic(m + 1), cps(m + 1), ks(m + 1), cpco(m + 1), rowe(m + 1), cpe(m + 1), ke(m + 1), epsln(m + 1), k(m + 1), row(m + 1), cp(m + 1), alfa(m + 1), ta(m + 1), tb(m + 1), tc(m + 1), td(m + 1), totaltime(p + 1), temperature(p + 1, m + 1) As Double
   ReDim frac(p + 1, m + 1) As Double
   ReDim temp(m + 1) As Double
   ReDim X1(m + 1) As Double
   ReDim X(m + 1) As Double
   ReDim re(m + 1), dtemp(m + 1) As Double
    Dim i, j, node As Long
    Dim mytime, mwc, mwsi, mwo, mwsio2, mwco, tpower, reg, currentt, r, dr, ddr, kci, ksio2i, ksici, ki, rowi, cpi, rowc, rowsio2, rowsic, cpci, cpsio2i, cpsici, tt, r3, r4, kss, kref, tempss, h, tdt, ct, mwsic, totpow, rows, dh, p1, q, tre, total, max As Double
    Dim path1, path2, path3 As String
    'power is in watts

 For i = 1 To p
 For j = 1 To m
 temperature(i, j) = 0
 frac(i, j) = 0
 Next j
 Next i

 For i = 1 To m
 X1(j) = 0
 X(j) = 0
 dtemp(j) = 0
 temp(j) = 0
 Next i
    tpower = power
    power = power * 1000000 / p
     pi = 22# / 7#
    'reg=resistance of graphite electrode ohms(resistivity=1000 micro ohm-cm)
    reg = 0.00028 * l / (pi * r1 ^ 2)
    'currentt=current passing through the core
    currentt = (power / reg) ^ 0.5
    'r=non dimensional radius magnitude
    r = (r2 - r1) / r2
    'dr=each grid length in r direction
    dr = r / m
    'ddr=dimensional grid length in r direction
    ddr = (r2 - r1) / m
    'mwc=molecular weight of carbon in kgs/mole
    mwc = 0.0120111
    'mwsi=molecular weight of silicon in kgs/mole
    mwsi = 0.028086
    'mwo=molecular weight of oxygen in kgs/mole
    mwo = 0.0159994
    'mwsio=molecular weight of SiO in kgs/mole
    mwsio = mwsi + mwo
    'mwsio2=molecular weight of silica in kgs/mole
    mwsio2 = mwsi + 2 * mwo
    'mwco=molecular weight of CO in kgs/mole
    mwco = mwc + mwo
    'kci=initial Thermal conductivity of petroleum coke in watts/m/k
    'kci=108.738708 of graphite from curves in watt/m/k
    kci = (120.3)
    'kci=3.4 btu/hr/ft/F of petroleum coke from perry's handbook
    'kci = 3.4 * 4.1868 * 100 / 242
    'ksio2i=initial Thermal conductivity of silica in watts/m/k
    'ksio2i=8.037947 from curves in watt/m/k
    'ksio2i = 8.037947
    'ksio2i=1.34 watts/m/k in perry's handbook
    'ksio2=1.105-1.396 in 373.15-1273.15k in watts/m/k from refractories ref book
    ksio2i = 8.22
    'ksici=104 at 888.8k,13.5 at 1801k in watt/m/k of SiC
    ksici = 150#
    'epsln0=initial porosity 0.26 max in text books
    '0.39 from paper Power consumption in Acheson process for SiC formation
    'epsln0 = 0.39
    
    'epslnsic=final porosity=0.476 max in text books
    '0.62 from paper Power Consumption in Acheson Process for SiC formation
    epslnsic = 0.62
    'ki=initial thermal conductivity of mixture in watts/m/k
    ki = (kci * 3 + ksio2i) * (1 - epsln0) / 4
    'rowc=density of graphite in kg/m*m*m
    rowc = 1600#
    'rowsio2=density of silica in kg/m*m*m
    rowsio2 = 2098.7
    'rowsic=density of sic in kg/m*m*m
    rowsic = 3190#
    'rowi=initial density of mixture in kg/m*m*m
    rowi = (rowc * 3 + rowsio2) * (1 - epsln0) / 4
    'cpci=initial specific heat of carbon in joules/kg/k
    cpci = 712.7
    'cpsio2i=initial specific heat of silica in joules/kg/k
    cpsio2i = 624.8
    'cpsici=initial specific heat of silicon carbide in joules/kg/k
    cpsici = 670.659
    'cpi= inital specific heat of mixture in joules/kg/k
    cpi = (cpci * 3 + cpsio2i) * (1 - epsln0) / 4
    'tt=nondimensional time scale for heat transfer equation
    tt = ki * t * 3600 / (rowi * cpi * r2 ^ 2)
    'print*,tt
    'r3=r2+dr3 cms
    r3 = r2 + dr3
    'r4=r3+dr4
    r4 = r3 + dr4
    'kref=thermal conductivity of refractory=2.2 btu/hr/ft/F
    kref = 2.2 * 4.1868 * 100 / 242
    'kss=thermal conductivity of steel shell=22 btu/hr/ft/F
    kss = 22 * 4.1868 * 100 / 242
    'h=convective heat transfer coefficient between steel shell and air from heat transfer by holoman
    h = (1.32 * ((dtempss - dtempi) / (2 * r4)) ^ 0.25) * 1
    'tdt=timestep for heat transfer equation
    tdt = tt / p
    'loop for calculating radius for each node
    For i = 1 To m + 1
        'ri(i)=instantaneous radius in r direction
        ri(i) = r1 / r2 + (i - 1) * dr
        'dimensional instantaneous radius in r direction
        dri(i) = r1 + (i - 1) * ddr
    Next
    'assigning the temperature initial value=1
    For i = 1 To m + 1
        temp(i) = dtempi / dtempi
    Next
    'di=initial diffusivity
    'di=3.15e-9*dtempi^1.57/(epsln0*1*exp(113.6/dtempi))
    di = 0.00000000000315 / epsln0
    'print*,di
    'initialising time for rate equation
    mytime = 0#
    'ct=time scale for mass transfer equation
    ct = t * 3600 * di / (r2 ^ 2)
    'print*,ct
    'cdt=timestep for mass transfer equation
    cdt = ct / p
    'x1=initial value of fraction reacted
    
    For i = 1 To m + 1
        If (i <= 40) Then
            X1(i) = sicon
            X(i) = sicon
        Else
            X1(i) = sicon
            X(i) = sicon
        End If
    Next
    For i = 1 To m + 1
        temperature(1, i) = dtempi
        frac(1, i) = X1(i)
    Next
    'mwsic=molecular weight of sic in kgs/mole
    mwsic = mwsi + mwc
    'time loop is starting
    For n = 2 To p + 1
       
        node = 0
        totpow = power
        For i = 1 To m + 1
            If (X1(i) < 1#) Then
                'no action
            Else
                'resistivity of SiC=2.5e6 micro ohm-cm (Source:Dr.Gupta)
                '1-50 Ohm-cm Source:www.mortoncvd.com/sicprop1.htm
                '0.08-0.14 Ohm-cm Source:paper- power consumption in Acheson process
                're(i)=resistance in ohms
                re(i) = 0.0002 * l / (pi * (dri(i) ^ 2 - dri(i - 1) ^ 2))
                node = i
                reg = 0.0002 * l / (pi * r1 ^ 2)
                'actpow = power
                If (node <= m) Then
                    totpow = power * 1#
                End If
            End If
        Next
        'distane loop is starting for temperature
        For i = 1 To m + 1
            dtemp(i) = temp(i) * dtempi
            'kc=thermal conductivity of graphite in watt/m/k
            'from curves
            If (dtemp(i) < 3000) Then
                kc(i) = 4308.2 * (dtemp(i) ^ (-0.6273))
            Else
                kc(i) = 28#
            End If
            'kc=3.4*4.1868*100/242 in watt/m/k of petroleum coke from perry's hand book
            'kc = 3.4 * 4.1868 * 100 / 242
            'ksio2=thermal conductivity of silica in watt/m/k
            'ksio2=1.105-1.396 in 373.15-1273.15k in watts/m/k from refractories ref book
            If (dtemp(i) < 2000) Then
                ksio2(i) = 1921.8 * (dtemp(i) ^ (-0.9562))
            Else
                ksio2(i) = 1.2505
            End If
            'ksio2=1.34-2.6 in perry's handbook
            'if(dtemp(i)<1000)then
                'ksio2 = 0.8021 + 0.0018 * dtemp(i)
            'else
                'ksio2 = 2.6
            'endif
            'ksic=thermal conductivity of SiC in watt/m/k
            If (dtemp(i) < 1525) Then
                ksic(i) = ((-129.25 * Log(dtemp(i)) + 977.37)) * 1#
            Else
                ksic(i) = 29.8 * 1#
            End If
            'cpc=specific heat of carbon in joules/kg/k
            cpc(i) = (1430.49 + 0.36 * dtemp(i) - 73269000 * dtemp(i) ^ (-2)) * 1#
            'cpsio2=specific heat of SiO2 in joules/kg/k
            cpsio2(i) = 731.99 + 0.02 * dtemp(i) - 10048320 * dtemp(i) ^ (-2)
            'cpsic=specific heat of SiC in joules/kg/k
            cpsic(i) = 934.7 + 0.31 * dtemp(i) - 32133690 * dtemp(i) ^ (-2)
            cpco(i) = 2369.03 + 0.34 * dtemp(i) - 1644814.29 * dtemp(i) ^ (-2)
            'ks=thermal conductivity of whole solid mixture in watts/m/k
            ks(i) = (ksio2(i) + kc(i) * 3) / 4
            'rows=density of whole solid mixture in kg/(m*m*m)
            rows = (rowsio2 + rowc * 3) / 4
            'cps=specific heat of whole solid mixture in joules/kg/k
            cps(i) = (cpsio2(i) + cpc(i) * 3) / 4
            'epsln=instantaneous porosity
            epsln(i) = epsln0 + (epslnsic - epsln0) * X1(i)
            If (i <= node) Then
                'rowe=effective density in kg/(m*m*m)
                rowe(i) = rowsic * (1 - epsln(i))
                'cpe=effective specific heat in joules/kg/k
                cpe(i) = cpsic(i) * (1 - epsln(i))
                'ke=effective thermal conductivity
                ke(i) = ksic(i) * (1 - epsln(i))
            Else
                rowe(i) = rows * (1 - epsln(i)) * (1 - X1(i)) + (rowsic * (1 - epsln(i)) * X1(i))
                cpe(i) = cps(i) * (1 - epsln(i)) * (1 - X1(i)) + (cpsic(i) * (1 - epsln(i)) * X1(i))
                ke(i) = ks(i) * (1 - epsln(i)) * (1 - X1(i)) + (ksic(i) * (1 - epsln(i)) * X1(i))
            End If
            'k=nondimensional thermal conductivity
            k(i) = ke(i) / ki
            'row=nondimensional density
            row(i) = rowe(i) / rowi
            'cp=nondimensional specific heat
            cp(i) = cpe(i) / cpi
            'alfa=nondimensional thermal diffusivity
            alfa(i) = k(i) / (row(i) * cp(i))
            'dh=heat of reaction in joule/mole
            If (dtemp(i) < 848) Then
                dh = 3308170.6 - 2058.15 * (dtemp(i) - 298) - 0.239185 * (dtemp(i) ^ 2 - 298 ^ 2) - 194432000# * (1 / dtemp(i) - 1# / 298)
            ElseIf (dtemp(i) < 1700) Then
                dh = 3308170.6 - 859567.46 - 2308.6 * (dtemp(i) - 848) - 0.31455 * (dtemp(i) ^ 2 - 848 ^ 2) - 184383700# * (1 / dtemp(i) - 1# / 848)
            ElseIf (dtemp(i) < 2300) Then
                dh = 3308170.6 - 3400367.72 - 1785.97 * (dtemp(i) - 1700) - 0.47155 * (dtemp(i) ^ 2 - 1700 ^ 2) - 216517000# * (1 / dtemp(i) - 1# / 1700)
            ElseIf (dtemp(i) < 2500) Then
                dh = 3308170.6 - 55570444.54 - 4199.98 * (dtemp(i) - 2300) + 0.062265 * (dtemp(i) ^ 2 - 2300 ^ 2) + 3289600# * (1 / dtemp(i) - 1# / 2300)
            Else
                dh = 3308170.6 - 6350810.57 - 3886.498 * (dtemp(i) - 2500)
            End If
            If (mytime >= 3600# * 40#) Then
                totpow = 0
            End If
            If (i = 1) Then
                p1 = totpow * r2 / (2 * pi * r1 * l * ke(i) * dtempi)
                ta(i) = 0
                tb(i) = 1
                tc(i) = -1
                td(i) = p1 * dr
            ElseIf (i = m + 1) Then
                ta(i) = ki * k(i) * dtempi
                tb(i) = -ki * k(i) * dtempi
                tc(i) = 0
                'q=for boundary condition
                q = 2 * pi * l * (dtemp(i) - dtempi) / (Log(r3 / r2) / kref + Log(r4 / r3) / kss + 1 / (h * r4))
                td(i) = q * dr / (2 * pi * l)
            Else
                'current = (currentt * tre / re(i))
                ta(i) = alfa(i) / (ri(i) * 2 * dr) - alfa(i) / (dr ^ 2)
                tb(i) = 1 / tdt + 2 * alfa(i) / (dr ^ 2)
                tc(i) = -alfa(i) / (dr ^ 2) - alfa(i) / (ri(i) * 2 * dr)
                If (i <= node) Then
                    td(i) = temp(i) / tdt
                Else
                    td(i) = temp(i) / tdt + (X1(i) - X(i)) * (dh) * rowsio2 / (tdt * dtempi * rowe(i) * cpe(i) * mwsio2)
                End If
            End If
        Next
        Call Tridag(ta, tb, tc, td, m + 1, 1, temp)
        'time=time for rate equation
        mytime = mytime + t * 3600 / p
        totaltime(n) = mytime
        'updating dimensional temperature
        For i = 1 To m + 1
            dtemp(i) = temp(i) * dtempi
            'updating global for graphs
            temperature(n, i) = dtemp(i)
        Next
        'updating fraction reacted
        For i = 1 To m + 1
            X(i) = X1(i)
        Next
        Call Fraction(X, X1, m + 1)
        total = 0
        For i = 1 To m + 1
            total = total + X1(i)
            'updating global for graphs
            frac(n, i) = X1(i)
        Next
        total = total / (m + 1)
        If (n = p + 1) Then
            For i = 1 To m + 1
                If (X(i) = 1#) Then
                    max = i
                End If
            Next
        End If
        
    Next
End Sub
Private Sub Tridag(a, b, c, d, l, f, prop)
    ReDim Preserve a(m + 1), b(m + 1), c(m + 1), d(m + 1), prop(m + 1), beta(m + 1), gamma(m + 1) As Double
    Dim k, f1, i, last As Long
    beta(f) = b(f)
    gamma(f) = d(f) / beta(f)
    f1 = f + 1
    For i = f1 To l
        beta(i) = b(i) - a(i) * c(i - 1) / beta(i - 1)
        gamma(i) = (d(i) - a(i) * gamma(i - 1)) / beta(i)
    Next
    prop(l) = gamma(l)
    last = l - f
    For k = 1 To last
        i = l - k
        prop(i) = gamma(i) - c(i) * prop(i + 1) / beta(i)
    Next
End Sub
Private Sub Fraction(X, X1, lkm)
    Dim cnst, kaba, k2, k4, pco, psio, ds, area, rate, de As Double
    Dim i As Integer
    For i = 1 To lkm
        'kaba=reaction parameter
        kaba = 0.00000002
        'k2=equilibriumconstant of reaction CO2+C=2CO
        k2 = Exp((0.169 * dtemp(i) - 161.273) * 1000 / (8.314 * dtemp(i)))
        'k4=equilibrium constant of reaction SiO2+CO=SiO+CO2
        k4 = Exp((0.331 * dtemp(i) - 668.481) * 1000 / (8.314 * dtemp(i)))
        'pco=partial pressure of CO
        If (X(i) < 1#) Then
            pco = 0.95
        Else
            pco = 0
        End If
        'psio=partial pressure of SiO
        If (X(i) < 1#) Then
            psio = -(pco ^ 2) / (2 * kaba * k2) + ((pco ^ 2 / (2 * kaba * k2)) ^ 2 + k4 * pco / kaba) ^ 0.5
        Else
            psio = 0#
        End If
        'ds=diffusion distance
        If (X(i) > 0.7) Then
            ds = (r2 - r1) / 3
        ElseIf (X(i) > 0.8) Then
            ds = (r2 - r1) / 2
        Else
            ds = (r2 - r1) / 4
        End If
        'A=diffusion area calculated by logarithmic mean
        If (i <> lkm) Then
            area = 2 * pi * l * (dri(i + 1) - dri(i)) / (Log(dri(i + 1) / dri(i)))
        ElseIf (i = lkm) Then
            area = 2 * pi * r2 * l
        End If
        'cnst=a constant
        cnst = 1.635 * area * mwsio / (8.314 * dtemp(i) * ds)
        'epsln=instantaneous porosity
        epsln(i) = epsln0 + (epslnsic - epsln0) * X(i)
        'de=diffusion coefficient
        de = (0.0000315 * dtemp(i) ^ (1.57)) / (1# * epsln(i) * Exp(113.6 / dtemp(i)))
        'rate=rate of reaction
        If (X(i) < 1) Then
            rate = cnst * de * 0.0001 * psio * 101325#
        Else
            rate = 0
        End If
        X1(i) = X(i) + cdt * rate * r2 ^ 2 / (di * wsio2)
        If (X1(i) > 1#) Then
            X1(i) = 1#
        End If
    Next
 End Sub

