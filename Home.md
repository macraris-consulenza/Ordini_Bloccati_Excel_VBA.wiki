Benvenuti al Progetto Excel VBA Gestione Ordini Bloccati wiki!

> La gestione degli ordini nel processo di recupero crediti contribuisce all’obiettivo di minimizzazione di eventuali 
> effetti negativi legati al rischio di ritardato pagamento oppure di insolvenza.
> [Riferimento](https://goo.gl/iPfxKP)

Questo articolo guida nell’implementazione di un prospetto di segnalazione settimanale dei clienti con relativi ordini in blocco. Il focus è posto su l’automazione con VBA Excel ovvero dell’elaborazione con una procedura automatica dei dati e la successiva comunicazione via mail (_Farà oggetto di un'altra documentazione Wiki_).

Illustro da prima l’operatività manuale per poi, passo dopo passo entrare nel merito dell’automazione con le macro VBA

In questo contesto, uso SAP R3 Transazione VKM1 (con la quale vengono visualizzati tutti gli ordini da analizzare). 
In fine settimana solitamente il venerdì, estraggo un elenco da SAP che ha una configurazione di colonne predefinita
La configurazione dovrà rimanere la stessa ai fini di automazione. 

***
> L’utente abituale del sistema SAP R3 sa come salvare una variante di visualizzazione che può essere richiamata per aver sempre gli attributi (colonne) e il loro ordinamento personalizzato.
***
## Il lavoro si articola nei seguenti punti
1. Estrazione del file e salvataggio in una cartella scelta all’uopo,
1. Formattazione del file (rimozione e aggiunta di colonne, riorganizzazione elementi presenti)
1. Integrazione con il precedente prospetto settimanale utilizzo della funzione _**CERCA.VERT**_  per recuperare i 
   commenti fatti sui clienti già bloccati nella settimana precedente; copia nel nuovo prospetto di eventuali altri fogli 
   di lavoro; apertura e chiusura di altri file che serviranno a recuperare sempre tramite _Funzione **CERCA.VERT** oppure 
   **INDICE**_ informazioni utili per l’elaborazione del prospetto _L’utente che non ha dimestichezza con questa formula può accedere all’aiuto in Excel e digitare nella casella di ricerca CERCA.VERT._

1. Integrazione di commenti per clienti che si presentano per la prima volta
1. Utilizzo della funzionalità Unisci e allinea del Menu HOME gruppo Allineamento
1. Inviare una mail degli ordini bloccati a tutte le funzioni aziendali interessate dallo stato di blocco di un cliente (Servizio vendita, Servizio clienti ecc.)
   1. Elaborazione (automatica) di una Tabella pivot che riassume per ogni cliente il valore complessivo degli ordini bloccati in ordine Decrescente di Importo
   1. La macro allega il file Excel nella creazione della mail
1. Inviare una mail personalizzata a ogni agente di recupero Credito sul territorio. Ogni agente riceve esclusivamente i clienti delle zone a lui assegnate.
    *	La macro utilizza filtri, cicli e matrici per creare delle mail personalizzate

Il processo di implementazione in VBA prevede i seguenti passaggi
La configurazione può essere simile a questa figura di seguito illustrata

[[https://github.com/macraris-consulenza/ordinibloccati_excelvba/blob/master/ob_IMG_SAP_transazione_VKM1.PNG|alt=Esempio Transazione SAP VKM1]]
 
1. Estrarre in file Excel un elenco dei clienti bloccati e salvare in una cartella predefinita sovrascrivendo quella esistente
Il file più recente sarà sempre denominato OB_C.xlsx mentre il prospetto precedente che servirà per integrare dati nel nuovo prospetto sarà denominato OB_P.xlsx

[[https://github.com/macraris-consulenza/ordinibloccati_excelvba/blob/master/ob_IMG_CartellaLavoro.PNG|alt=Cartella di lavoro]]
 
> Riporto qui di seguito i codici con commento delle relative azioni
> Vedasi File Readme di questo progetto VBA Excel Ordini Bloccati

2. Una volta salvato il file, l’utente apre il file OB_C.xlsx e esegue la macro.

