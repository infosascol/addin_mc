Office.onReady((info) => {
    if (info.host === Office.HostType.Word || info.host === Office.HostType.Excel || info.host === Office.HostType.Outlook) {
        document.getElementById("run").onclick = run;
        
        // Intentar registrar eventos automáticos si el host lo permite
        registerEvents(info.host);
    }
});

function run() {
    const statusDiv = document.getElementById("status");
    statusDiv.innerText = "Enviando señal a la app de Mac...";
    
    // Llamar al servidor local de la app de Python (asumiendo puerto 5000)
    fetch('http://localhost:5000/open')
        .then(response => {
            statusDiv.innerText = "¡App abierta!";
            console.log('App opened');
        })
        .catch(error => {
            statusDiv.innerText = "No se pudo conectar con la app. Asegúrate de que SFA Mac esté abierta.";
            console.error('Error opening app:', error);
        });
}

function registerEvents(host) {
    // Aquí se podrían registrar eventos específicos de guardado o envío
    // dependiendo de las APIs disponibles en cada Host.
    console.log("Registrando eventos para:", host);
}
