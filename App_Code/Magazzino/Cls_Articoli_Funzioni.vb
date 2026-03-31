Imports System.Data

Public Class Cls_Articoli_Funzioni
    Public Function Converti_Qta_in_UMisura(articolo$, um_partenza$, qta_partenza#, um_risultato$, numdec%, umbase$, coeff_deriv_umpart#, coeff_deriv_umrisu#) As Double

        Dim qta_partenza_base#, qta_risultato#
        Dim ret As Double

        '//////////////////////////////////////////////////
        If um_partenza = um_risultato Then
            ret = Cls_GF.Arrotonda_Qta(qta_partenza, numdec)
            Return ret
        End If
        '//////////////////////////////////////////////////
        If um_risultato = Cls_Magazzino_Costanti.BASE Then
            um_risultato = umbase
            If um_partenza = um_risultato Then
                ret = Cls_GF.Arrotonda_Qta(qta_partenza, numdec)
                Return ret
            End If
        End If

        '//////////////////////////////////////////////////


        If um_partenza = Cls_Magazzino_Costanti.BASE Then
            um_partenza = umbase
        End If

        '//////////////////////////////////////////////////
        If um_partenza = um_risultato Then
            ret = Cls_GF.Arrotonda_Qta(qta_partenza, numdec)
            Return ret
        End If

        '//////////////////////////////////////////////////
        qta_partenza_base = -1
        If umbase <> um_partenza Then
            'converto UMpartenza in UMbase
            qta_partenza_base = qta_partenza * coeff_deriv_umpart
        Else
            qta_partenza_base = qta_partenza
        End If



        qta_risultato = -1
        If umbase <> um_risultato Then
            'converto UMbase in UMrisultato

            qta_risultato = qta_partenza_base * coeff_deriv_umrisu
        Else
            qta_risultato = qta_partenza_base
        End If
        ret = Cls_GF.Arrotonda_Qta(qta_risultato, numdec)
        Return ret
    End Function
End Class
