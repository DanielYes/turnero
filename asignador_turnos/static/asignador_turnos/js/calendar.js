// Calendario Interactivo con Festivos
(function() {
    let currentDate = new Date();
    
    // Obtener los días festivos desde Django
    const diasFestivosElement = document.getElementById('dias-festivos');
    const holidays = diasFestivosElement ? JSON.parse(diasFestivosElement.textContent) : [];

    const monthNames = [
        'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
        'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'
    ];

    function formatDate(date) {
        const year = date.getFullYear();
        const month = String(date.getMonth() + 1).padStart(2, '0');
        const day = String(date.getDate()).padStart(2, '0');
        return `${year}-${month}-${day}`;
    }

    function isHoliday(date) {
        const dateStr = formatDate(date);
        return holidays.includes(dateStr);
    }

    function isSunday(date) {
        return date.getDay() === 0; // 0 = Domingo
    }

    function isToday(date) {
        const today = new Date();
        return date.getDate() === today.getDate() &&
               date.getMonth() === today.getMonth() &&
               date.getFullYear() === today.getFullYear();
    }

    function renderCalendar() {
        const year = currentDate.getFullYear();
        const month = currentDate.getMonth();
        
        // Actualizar título
        document.getElementById('currentMonth').textContent = 
            `${monthNames[month]} ${year}`;

        // Obtener primer y último día del mes
        const firstDay = new Date(year, month, 1);
        const lastDay = new Date(year, month + 1, 0);
        const daysInMonth = lastDay.getDate();
        const startingDayOfWeek = firstDay.getDay();

        // Limpiar calendario
        const calendarDays = document.getElementById('calendarDays');
        calendarDays.innerHTML = '';

        // Agregar días vacíos al inicio
        for (let i = 0; i < startingDayOfWeek; i++) {
            const emptyDay = document.createElement('div');
            emptyDay.classList.add('calendar-day', 'empty');
            calendarDays.appendChild(emptyDay);
        }

        // Agregar días del mes
        for (let day = 1; day <= daysInMonth; day++) {
            const date = new Date(year, month, day);
            const dayElement = document.createElement('div');
            dayElement.classList.add('calendar-day');
            dayElement.textContent = day;

            // Marcar si es domingo
            if (isSunday(date)) {
                dayElement.classList.add('sunday');
                dayElement.title = 'Domingo';
            }

            // Marcar si es festivo
            if (isHoliday(date)) {
                dayElement.classList.add('holiday');
                dayElement.title = 'Día Festivo';
            }

            // Marcar si es hoy
            if (isToday(date)) {
                dayElement.classList.add('today');
            }

            // Agregar evento click
            dayElement.addEventListener('click', function() {
                // Remover selección anterior
                document.querySelectorAll('.calendar-day.selected').forEach(el => {
                    el.classList.remove('selected');
                });
                // Agregar selección actual
                this.classList.add('selected');
            });

            calendarDays.appendChild(dayElement);
        }
    }

    // Eventos de navegación
    document.getElementById('prevMonth').addEventListener('click', function() {
        currentDate.setMonth(currentDate.getMonth() - 1);
        renderCalendar();
    });

    document.getElementById('nextMonth').addEventListener('click', function() {
        currentDate.setMonth(currentDate.getMonth() + 1);
        renderCalendar();
    });

    // Renderizar calendario inicial
    renderCalendar();
    
    // Exponer función para re-renderizar desde otros scripts
    window.rerenderCalendar = renderCalendar;
})();

// Highlight de período en calendario al hover sobre cards de período
(function() {
    function initPeriodHighlight() {
        const periodoCards = document.querySelectorAll('.periodo-card');
        
        if (periodoCards.length === 0) return; // No hay cards en esta vista
        
        function parseDate(dateStr) {
            // Asume formato YYYY-MM-DD
            const parts = dateStr.split('-');
            return new Date(parts[0], parseInt(parts[1]) - 1, parts[2]);
        }
        
        function formatDate(date) {
            const year = date.getFullYear();
            const month = String(date.getMonth() + 1).padStart(2, '0');
            const day = String(date.getDate()).padStart(2, '0');
            return `${year}-${month}-${day}`;
        }
        
        function highlightPeriodInCalendar(fechaInicio, fechaFin) {
            // Remover highlights previos
            document.querySelectorAll('.calendar-day.period-highlight').forEach(el => {
                el.classList.remove('period-highlight');
            });
            
            if (!fechaInicio || !fechaFin) {
                console.log('Fechas no válidas:', fechaInicio, fechaFin);
                return;
            }
            
            const startDate = parseDate(fechaInicio);
            const endDate = parseDate(fechaFin);
            
            // Normalizar fechas a medianoche para comparación
            startDate.setHours(0, 0, 0, 0);
            endDate.setHours(23, 59, 59, 999);
            
            console.log('Resaltando período:', fechaInicio, 'a', fechaFin);
            
            // Obtener todos los días del calendario
            const calendarDays = document.querySelectorAll('.calendar-day:not(.empty)');
            
            if (calendarDays.length === 0) {
                console.log('No se encontraron días del calendario');
                return;
            }
            
            // Obtener el mes y año actual del calendario
            const currentMonthEl = document.getElementById('currentMonth');
            if (!currentMonthEl) {
                console.log('No se encontró el elemento currentMonth');
                return;
            }
            
            const monthYearText = currentMonthEl.textContent.trim();
            const [monthName, year] = monthYearText.split(' ');
            const monthNames = [
                'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
                'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'
            ];
            const monthIndex = monthNames.indexOf(monthName);
            
            if (monthIndex === -1) {
                console.log('Mes no encontrado:', monthName);
                return;
            }
            
            let highlightedCount = 0;
            
            calendarDays.forEach(dayElement => {
                const dayNumber = parseInt(dayElement.textContent.trim());
                if (!dayNumber || isNaN(dayNumber)) return;
                
                const dayDate = new Date(parseInt(year), monthIndex, dayNumber);
                dayDate.setHours(0, 0, 0, 0);
                
                // Verificar si está dentro del período
                if (dayDate >= startDate && dayDate <= endDate) {
                    dayElement.classList.add('period-highlight');
                    highlightedCount++;
                }
            });
            
            console.log(`Se resaltaron ${highlightedCount} días en el calendario`);
        }
        
        function clearPeriodHighlight() {
            document.querySelectorAll('.calendar-day.period-highlight').forEach(el => {
                el.classList.remove('period-highlight');
            });
        }
        
        // Agregar eventos a cada card de período
        periodoCards.forEach(card => {
            // Remover listeners previos si existen (usando una marca)
            if (card.dataset.highlightInitialized) return;
            card.dataset.highlightInitialized = 'true';
            
            card.addEventListener('mouseenter', function() {
                const fechaInicio = this.getAttribute('data-fecha-inicio');
                const fechaFin = this.getAttribute('data-fecha-fin');
                console.log('Mouse enter en período:', fechaInicio, 'a', fechaFin);
                highlightPeriodInCalendar(fechaInicio, fechaFin);
            });
            
            card.addEventListener('mouseleave', function() {
                console.log('Mouse leave en período');
                clearPeriodHighlight();
            });
        });
        
        console.log(`Se inicializaron ${periodoCards.length} cards de período`);
    }
    
    // Ejecutar cuando el DOM esté listo y el calendario se haya renderizado
    function initWhenReady() {
        // Verificar que el calendario esté renderizado
        const calendarDays = document.querySelectorAll('.calendar-day:not(.empty)');
        const currentMonth = document.getElementById('currentMonth');
        
        if (calendarDays.length > 0 && currentMonth && currentMonth.textContent.trim()) {
            console.log('Calendario encontrado, inicializando resaltado de períodos');
            initPeriodHighlight();
        } else {
            console.log('Calendario no está listo, reintentando...');
            setTimeout(initWhenReady, 100);
        }
    }
    
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', function() {
            // Esperar a que el calendario se renderice
            setTimeout(initWhenReady, 200);
        });
    } else {
        // Esperar a que el calendario se renderice
        setTimeout(initWhenReady, 200);
    }
})();

