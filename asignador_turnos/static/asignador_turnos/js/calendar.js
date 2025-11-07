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
        
        if (!fechaInicio || !fechaFin) return;
        
        const startDate = parseDate(fechaInicio);
        const endDate = parseDate(fechaFin);
        
        // Obtener todos los días del calendario
        const calendarDays = document.querySelectorAll('.calendar-day:not(.empty)');
        
        calendarDays.forEach(dayElement => {
            const dayNumber = parseInt(dayElement.textContent);
            if (!dayNumber) return;
            
            // Obtener el mes y año actual del calendario
            const monthYearText = document.getElementById('currentMonth').textContent;
            const [monthName, year] = monthYearText.split(' ');
            const monthNames = [
                'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
                'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'
            ];
            const monthIndex = monthNames.indexOf(monthName);
            
            const dayDate = new Date(parseInt(year), monthIndex, dayNumber);
            
            // Verificar si está dentro del período
            if (dayDate >= startDate && dayDate <= endDate) {
                dayElement.classList.add('period-highlight');
            }
        });
    }
    
    function clearPeriodHighlight() {
        document.querySelectorAll('.calendar-day.period-highlight').forEach(el => {
            el.classList.remove('period-highlight');
        });
    }
    
    // Agregar eventos a cada card de período
    periodoCards.forEach(card => {
        card.addEventListener('mouseenter', function() {
            const fechaInicio = this.getAttribute('data-fecha-inicio');
            const fechaFin = this.getAttribute('data-fecha-fin');
            highlightPeriodInCalendar(fechaInicio, fechaFin);
        });
        
        card.addEventListener('mouseleave', function() {
            clearPeriodHighlight();
        });
    });
})();

